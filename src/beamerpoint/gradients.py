"""PDF shadings and soft-mask transparency as native DrawingML shapes.

Used by shapes.py for `--shapes`.  Three kinds of paint become native:

* `sh` operators and fills with a shading pattern (PatternType 2);
* paths painted under a luminosity soft mask whose group holds only solid
  gray paths and shadings (TikZ blur/drop shadows, fadings, Beamer block
  shadows);
* constant fill opacity on any of these (alpha on the colour or stops).

A paint is described by a `Fill` (solid colour, axial or radial shading in
page coordinates, every stop with its own alpha) and the `Region` it covers
(the clip path(s) in effect, the painted path, the shading's /BBox and, for
a shading without /Extend, the part of the plane the shading reaches).

Two ways to write a shaded paint (gradients="native" or "bands"):

native  An axial shading whose function is piecewise linear (exponential
        N = 1, stitching of those, sampled of order 1; colour space
        conversion checked to 0.5/255 by svg.Shading's stop thinning) and
        that needs at most MAX_NATIVE_STOPS stops becomes one shape with
        <a:gradFill rotWithShape="1"><a:gsLst/><a:lin ang scaled="0"/>.
        ECMA-376 Part 1, 20.1.8.41 (lin): ang is the direction of colour
        change, clockwise from +x, and with scaled="0" it is not distorted by
        the shape's aspect ratio.  The gradient spans the shape's box from the
        corner that comes first along that direction (position 0) to the one
        that comes last (100000); for 0/90/180/270 degrees that is edge to
        edge.  20.1.8.36/37 (gs, gsLst): colours at positions, interpolated
        linearly between stops, end colours beyond the first and last stop.
        PDF stops (parameter t along the shading's Coords) are remapped to
        positions of that box, ends beyond the axis get the clamped end
        colours (/Extend) or are cut off geometrically (no /Extend), and the
        box is made the true extent of the outline (an outline whose curve
        control points reach beyond the curve is written as a polygon).
        The box-corner convention for angles other than multiples of 90
        degrees is how PowerPoint and LibreOffice draw such gradients; the
        standard itself does not spell it out.
bands   Everything else (radial shadings, other functions, soft-mask alpha
        ramps), and every shading in mode "bands", becomes solid shapes: the
        shading's parameter range is cut where the colour (and alpha)
        rounded to 8 bits changes, so neighbouring bands differ by at most
        1/255 per channel and each band has the 8-bit colour of the shading
        inside it.  Bands narrower than 2 TOL on the page are merged (colour
        at their middle): every point then shows the exact colour of a point
        at most TOL away, the same tolerance as the curve flattening.  Axial
        bands are strips across the axis; radial bands are the shading's
        circles painted from the outermost inwards (for nested circles every
        point lies on exactly one circle, so the innermost disk covering a
        point carries its colour); each is intersected with the region.
        Opaque bands reach slightly under their successor so renderers show
        no hairline seams.  Translucent ramps of one colour are nested layers
        of 1 % alpha (stack_alphas, composite within 0.5 % of the target);
        translucent bands of varying colour are disjoint and at least
        TRANSLUCENT_BAND wide.  Curves are flattened with a tolerance of TOL
        (0.01 pt) where geometry has to be intersected; outlines that need no
        intersection keep their exact Bezier curves, disks inside the region
        are preset ellipses.
"""
import copy
import math

from lxml import etree
from pptx.oxml.ns import qn
from shapely.geometry import LinearRing, LineString, MultiPolygon, Polygon, box as sbox
from shapely.geometry.polygon import orient
from shapely.ops import polygonize, unary_union

from . import svg

__all__ = ["Fill", "Region", "Unsupported", "analyse", "shape_specs"]

TOL = 0.01                 # pt: curve flattening tolerance
MAX_NATIVE_STOPS = 10      # PowerPoint's gradient UI handles up to 10 stops
BAND_OVERLAP = 0.5         # pt an opaque band reaches under its successor
BIG = 2.0e4                # pt: "infinite" extent of strips
MIN_AREA = 1e-6            # pt^2: pieces smaller than this are dropped
# Translucent ramps of one colour (shadows, fadings) are drawn as nested
# layers of alpha STEP (see stack_alphas); off: disjoint bands.
STACK_TRANSLUCENT = True
STEP = 0.01
# Translucent bands of varying colour must be disjoint, and renderers show
# faint seams at their anti-aliased edges, the more the thinner the bands:
# those bands are at least this wide (pt; colour at the band's middle).
TRANSLUCENT_BAND = 0.25


class Unsupported(Exception):
    """This paint cannot be made native; it stays in a picture."""


# ============================================================ PDF access
_CTX = {}


def context(doc):
    c = _CTX.get(id(doc))
    if c is None or c.doc is not doc:
        c = _CTX[id(doc)] = svg.Context(doc)
    return c


def resource(ctx, res_xref, category, name):
    """(object, resource dict) of /Resources/category/name of object res_xref."""
    holder = ctx.obj(res_xref)
    resd = ctx.deref(holder.get("Resources")) if isinstance(holder, dict) else None
    resd = resd if isinstance(resd, dict) else {}
    cat = ctx.deref(resd.get(category))
    obj = ctx.deref(cat.get(str(name))) if isinstance(cat, dict) else None
    if obj is None:
        raise Unsupported(f"missing {category} {name}")
    return obj, resd


def luminance(rgb):
    """PDF luminosity (non-separable blend modes, 11.3.5.3)."""
    return 0.3 * rgb[0] + 0.59 * rgb[1] + 0.11 * rgb[2]


def mapply(m, x, y):
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


def mmul(m, n):
    a, b, c, d, e, f = m
    A, B, C, D, E_, F = n
    return (a * A + b * C, a * B + b * D, c * A + d * C, c * B + d * D,
            e * A + f * C + E_, e * B + f * D + F)


def minv(m):
    a, b, c, d, e, f = m
    det = a * d - b * c
    if abs(det) < 1e-18:
        raise Unsupported("singular matrix")
    return (d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det)


# ================================================================== fills
class Fill:
    """A paint in page coordinates.

    kind 'solid': stops = [(0, rgb, alpha)].
    kind 'axial': t(p) = a . p + b is the shading parameter of page point p
                  (0 and 1 at the ends of the axis), stops [(t, rgb, alpha)]
                  piecewise linear in t, ext = /Extend.
    kind 'radial': circles (x0 y0 r0 x1 y1 r1) in shading space, mapped to
                  the page by matrix M; the circles are nested.
    rgb in 0..1.  `linear`: stops reproduce the PDF function exactly (to
    0.5/255), so a native gradient may be written.
    """

    def __init__(self, kind, stops, ext=(True, True), linear=True):
        self.kind, self.stops, self.ext, self.linear = kind, stops, ext, linear
        self.a = self.b = self.M = self.coords = None
        self.name = None

    @classmethod
    def solid(cls, rgb, alpha):
        return cls("solid", [(0.0, tuple(rgb), alpha)])

    def at(self, s):
        """(rgb, alpha) at parameter s (clamped to the stop range)."""
        st = self.stops
        if s <= st[0][0] or len(st) == 1:
            return st[0][1], st[0][2]
        for (s0, c0, a0), (s1, c1, a1) in zip(st, st[1:]):
            if s <= s1:
                u = 0.0 if s1 <= s0 else (s - s0) / (s1 - s0)
                return (tuple(p + u * (q - p) for p, q in zip(c0, c1)), a0 + u * (a1 - a0))
        return st[-1][1], st[-1][2]

    def with_alpha(self, f):
        """Copy with every alpha multiplied by f (number or Fill of factors)."""
        out = copy.copy(self)
        if isinstance(f, Fill):                  # alpha ramp: needs a solid self
            rgb, a = self.at(0)
            out = copy.copy(f)
            out.stops = [(s, rgb, a * fa) for s, _, fa in f.stops]
            return out
        out.stops = [(s, c, a * f) for s, c, a in self.stops]
        return out

    def t_of(self, p):
        return self.a[0] * p[0] + self.a[1] * p[1] + self.b


def from_shading(ctx, shd, resd, M, alpha=1.0, lum=False):
    """Fill for a shading dictionary painted with shading-space matrix M.

    lum=True: the shading is a soft-mask luminosity ramp: colour is white and
    alpha is alpha * luminosity.
    """
    try:
        sh = svg.Shading(ctx, shd, resd, bbox_ok=True)
        raw = sh.stops()
    except (svg.Unsupported, KeyError, TypeError, ValueError, IndexError,
            AttributeError, ZeroDivisionError) as e:
        raise Unsupported(f"shading: {e}")
    if lum:
        stops = [(s, (1.0, 1.0, 1.0), alpha * luminance([v / 255 for v in c])) for s, c in raw]
    else:
        stops = [(s, tuple(v / 255 for v in c), alpha) for s, c in raw]
    f = Fill("axial" if sh.type == 2 else "radial", stops, sh.ext, sh.piecewise_linear())
    if sh.type == 2:
        x0, y0, x1, y1 = sh.coords[:4]
        dx, dy = x1 - x0, y1 - y0
        L2 = dx * dx + dy * dy
        if L2 < 1e-18:
            raise Unsupported("degenerate axis")
        Mi = minv(M)

        def t(p):
            q = mapply(Mi, *p)
            return ((q[0] - x0) * dx + (q[1] - y0) * dy) / L2
        b = t((0.0, 0.0))
        f.a, f.b = (t((1.0, 0.0)) - b, t((0.0, 1.0)) - b), b
    else:
        f.M, f.coords = M, list(sh.coords[:6])
    f.bbox = None
    if sh.bbox:
        x0, y0, x1, y1 = sh.bbox
        f.bbox = Polygon([mapply(M, x, y) for x, y in ((x0, y0), (x1, y0), (x1, y1), (x0, y1))])
    return f


# ================================================================ geometry
def _bez(p0, p1, p2, p3, t):
    u = 1 - t
    return (u ** 3 * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t ** 3 * p3[0],
            u ** 3 * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t ** 3 * p3[1])


def flatten(sub, tol=TOL):
    """Polyline of a subpath; chords stay within tol of the curves."""
    pts = [sub["start"]]
    cur = sub["start"]
    for seg in sub["segs"]:
        if seg[0] == "l":
            pts.append(seg[1])
        else:
            p1, p2, p3 = seg[1], seg[2], seg[3]
            L = max(math.hypot(cur[0] - 2 * p1[0] + p2[0], cur[1] - 2 * p1[1] + p2[1]),
                    math.hypot(p1[0] - 2 * p2[0] + p3[0], p1[1] - 2 * p2[1] + p3[1]))
            n = min(2000, max(1, math.ceil(math.sqrt(3 * L / (4 * tol)))))
            pts.extend(_bez(cur, p1, p2, p3, i / n) for i in range(1, n + 1))
        cur = seg[-1]
    return pts


def _winding(pt, rings):
    x, y = pt
    w = 0
    for ring in rings:
        n = len(ring)
        for i in range(n):
            (x1, y1), (x2, y2) = ring[i - 1], ring[i]
            if y1 <= y < y2 and (x2 - x1) * (y - y1) - (x - x1) * (y2 - y1) > 0:
                w += 1
            elif y2 <= y < y1 and (x2 - x1) * (y - y1) - (x - x1) * (y2 - y1) < 0:
                w -= 1
    return w


def _valid(g):
    return g if g.is_valid else g.buffer(0)


def fill_area(subs, evenodd):
    """Area a fill of these subpaths paints, with the PDF fill rule."""
    rings = []
    for sp in subs:
        r = flatten(sp)
        if len(r) >= 3:
            rings.append(r)
    if not rings:
        return Polygon()
    if len(rings) == 1:
        p = Polygon(rings[0])
        if p.is_valid:
            return p
    lines = unary_union([LineString(r + [r[0]]) for r in rings])
    keep = []
    for face in polygonize(lines):
        w = _winding(face.representative_point().coords[0], rings)
        if (w % 2) if evenodd else w:
            keep.append(face)
    return _valid(unary_union(keep)) if keep else Polygon()


def stroke_area(subs, lw, cap, join, miter, dash):
    """Area a stroke paints (round joins/caps flattened within TOL)."""
    if dash and any(v > 0 for v in dash):
        raise Unsupported("dashed stroke")
    r = lw / 2
    if r <= 0:
        raise Unsupported("hairline")
    q = 2 if r <= TOL else max(2, math.ceil(math.pi / (4 * math.acos(1 - TOL / r))))
    parts = []
    for sp in subs:
        pts = flatten(sp)
        if len(pts) < 2:
            continue
        if join == 0:
            for i in range(1, len(pts) - 1 + (1 if sp["closed"] else 0)):
                a, b, c = pts[i - 1], pts[i % len(pts)], pts[(i + 1) % len(pts)]
                v1 = (a[0] - b[0], a[1] - b[1])
                v2 = (c[0] - b[0], c[1] - b[1])
                n1, n2 = math.hypot(*v1), math.hypot(*v2)
                if n1 < 1e-9 or n2 < 1e-9:
                    continue
                cos = max(-1.0, min(1.0, (v1[0] * v2[0] + v1[1] * v2[1]) / (n1 * n2)))
                phi = math.acos(cos)
                if phi < 1e-9 or 1 / math.sin(phi / 2) > miter:
                    raise Unsupported("miter beyond limit")
        js = {0: "mitre", 1: "round", 2: "bevel"}.get(join, "mitre")
        if sp["closed"]:
            if pts[0] == pts[-1]:
                pts = pts[:-1]
            if len(pts) < 3:
                continue
            g = LinearRing(pts).buffer(r, quad_segs=q, join_style=js, mitre_limit=miter)
        else:
            cs = {0: "flat", 1: "round", 2: "square"}.get(cap, "flat")
            g = LineString(pts).buffer(r, quad_segs=q, cap_style=cs, join_style=js,
                                       mitre_limit=miter)
        parts.append(g)
    return _valid(unary_union(parts)) if parts else Polygon()


def clip_area(c):
    if "area" not in c:
        c["area"] = fill_area(c["subs"], c["evenodd"]) if c.get("subs") else Polygon()
    return c["area"]


def _ctrl_points(subs):
    return [p for sp in subs for p in [sp["start"]] + [q for s in sp["segs"] for q in s[1:]]]


class Region:
    """What a paint covers: shapely geometry, and when possible the exact
    outline (subpaths with Bezier curves) it equals."""

    def __init__(self, geom, exact=None):
        self.geom = geom
        self.exact = exact          # list of subpath dicts, or None


def make_region(base, clips, extra=None, page_box=None):
    """Region painted: base (subs, evenodd) or None (the whole plane),
    intersected with every clip and with the shapely polygon `extra`."""
    areas = [clip_area(c) for c in clips]
    geom = fill_area(*base) if base is not None else None
    for a in areas + ([extra] if extra is not None else []):
        geom = a if geom is None else geom.intersection(a)
    if geom is None:
        geom = sbox(*page_box)
    elif page_box is not None:
        geom = geom.intersection(sbox(*page_box).buffer(50))
    geom = _valid(geom)
    # exact outline: one subpath that every other area contains
    exact = None
    cands = []
    if base is not None:
        if len(base[0]) == 1:
            cands.append(base[0])
    else:
        nonrect = [c for c in clips if not c["rect"] and c.get("subs")]
        rects = [c for c in clips if c["rect"] and c.get("subs")]
        if nonrect:
            best = min(nonrect, key=lambda c: clip_area(c).area)
            if len(best["subs"]) == 1:
                cands.append(best["subs"])
        elif rects:
            x0, y0, x1, y1 = geom.bounds if not geom.is_empty else (0, 0, 0, 0)
            cands.append([dict(start=(x0, y0), segs=[("l", (x1, y0)), ("l", (x1, y1)),
                                                     ("l", (x0, y1))], closed=True)])
    if cands and not geom.is_empty:
        subs = cands[0]
        own = fill_area(subs, False)
        if abs(own.area - geom.area) <= max(1e-6, 1e-6 * own.area) or \
                own.symmetric_difference(geom).area <= 2 * TOL * max(own.length, 1e-9):
            exact = subs
    return Region(geom, exact)


# ================================================================ analysis
def analyse(it, page, page_box):
    """Native paint for a shading item, a pattern-filled path or a path under
    a soft mask.  Returns a list of (Region, Fill); raises Unsupported."""
    doc = page.parent
    ctx = context(doc)
    if it.blend:
        raise Unsupported("blend mode")
    # what is painted: region + fill
    if it.kind == "shading":
        shd, resd = resource(ctx, it.res.xref, "Shading", it.sh_name)
        fill = from_shading(ctx, shd, resd, it.ctm, it.ca)
        fill.name = f"Shading {it.sh_name}"
        extra = fill.bbox
        objs = [(make_region(None, it.clips, extra, page_box), fill)]
    else:
        objs = []
        if it.do_fill:
            if it.fill_pat is not None:
                name, res, base = it.fill_pat
                pat, presd = resource(ctx, res.xref, "Pattern", name)
                if pat.get("PatternType") != 2:
                    raise Unsupported("tiling pattern")
                shd = ctx.deref(pat.get("Shading"))
                pm = tuple(float(v) for v in ctx.deref(pat.get("Matrix", [1, 0, 0, 1, 0, 0])))
                fill = from_shading(ctx, shd, presd, mmul(pm, base), it.ca)
                fill.name = f"Pattern {name}"
            elif it.fill_rgb is not None:
                fill = Fill.solid(it.fill_rgb, it.ca)
            else:
                raise Unsupported("fill colour space")
            objs.append((make_region((it.subpaths, it.evenodd), it.clips, fill.bbox
                                     if fill.kind != "solid" else None, page_box), fill))
        if it.do_stroke:
            if it.stroke_rgb is None or getattr(it, "stroke_pat", None):
                raise Unsupported("stroke colour space")
            if not it.smask:
                raise Unsupported("pattern fill with stroke")
            g = stroke_area(it.subpaths, it.lw, it.cap, it.join, it.miter, it.dash[0])
            for c in it.clips:
                g = g.intersection(clip_area(c))
            objs.append((Region(_valid(g)), Fill.solid(it.stroke_rgb, it.CA)))
    for region, fill in objs:
        if fill.kind != "solid":
            restrict(region, fill)
    if not it.smask:
        return [o for o in objs if not o[0].geom.is_empty]
    layers = mask_layers(it, page, page_box)
    out = []
    for region, fill in objs:
        for vis, lum in layers:
            g = _valid(region.geom.intersection(vis))
            if g.is_empty or g.area < MIN_AREA:
                continue
            if isinstance(lum, Fill):
                if fill.kind != "solid":
                    raise Unsupported("shading under a shaded soft mask")
                f = fill.with_alpha(lum)
            else:
                if lum * max(a for _, _, a in fill.stops) < 0.5 / 255:
                    continue
                f = fill.with_alpha(lum)
            f.name = "Soft shadow" if fill.kind == "solid" else fill.name
            exact = region.exact if g.equals(region.geom) else None
            out.append((Region(g, exact), f))
    return out


def restrict(region, fill):
    """Cut a region to where the shading paints (no /Extend)."""
    if fill.kind == "axial":
        cut = None
        a, b = fill.a, fill.b
        n2 = a[0] * a[0] + a[1] * a[1]
        for side, s in ((0, 0.0), (1, 1.0)):
            if fill.ext[side]:
                continue
            p = ((s - b) * a[0] / n2, (s - b) * a[1] / n2)
            d = (a[0] / math.sqrt(n2), a[1] / math.sqrt(n2))
            v = (-d[1], d[0])
            sign = 1 if side == 0 else -1               # keep t >= 0 / t <= 1
            q = [(p[0] + v[0] * BIG, p[1] + v[1] * BIG), (p[0] - v[0] * BIG, p[1] - v[1] * BIG)]
            q += [(q[1][0] + sign * d[0] * BIG, q[1][1] + sign * d[1] * BIG),
                  (q[0][0] + sign * d[0] * BIG, q[0][1] + sign * d[1] * BIG)]
            hp = Polygon(q)
            cut = hp if cut is None else cut.intersection(hp)
        if cut is not None:
            g = _valid(region.geom.intersection(cut))
            if region.exact is not None:
                ts = [fill.t_of(p) for p in _ctrl_points(region.exact)]
                if (not fill.ext[0] and min(ts) < -1e-6) or (not fill.ext[1] and max(ts) > 1 + 1e-6):
                    region.exact = None
            region.geom = g
    else:
        x0, y0, r0, x1, y1, r1 = fill.coords
        big_end = 1 if r1 >= r0 else 0
        if not fill.ext[big_end]:
            c = (x1, y1, r1) if big_end else (x0, y0, r0)
            region.geom = _valid(region.geom.intersection(disk(fill.M, *c)))
            region.exact = None


def disk(M, cx, cy, r):
    """Polygon of the image of a circle under M, chords within TOL."""
    a, b, c, d = M[:4]
    S = a * a + b * b + c * c + d * d
    det = a * d - b * c
    smax = math.sqrt(max((S + math.sqrt(max(S * S - 4 * det * det, 0))) / 2, 0))
    R = r * smax
    if R <= 0:
        return Polygon()
    n = 16 if R <= TOL else max(16, math.ceil(math.pi / math.acos(max(-1.0, 1 - TOL / R))))
    return Polygon([mapply(M, cx + r * math.cos(2 * math.pi * i / n),
                           cy + r * math.sin(2 * math.pi * i / n)) for i in range(n)])


def mask_layers(it, page, page_box):
    """Visible pieces of a luminosity soft mask: [(geometry, L or Fill)].

    The mask group is interpreted like page content; it may hold only solid
    paths (gray or RGB, opaque, normal blending, undashed) and shadings.
    Each later painting operation covers earlier ones (opaque paint inside
    the group), outside of everything the backdrop /BC (default black) holds.
    """
    from . import shapes as S
    info = it.smask_info
    if not info:
        raise Unsupported("soft mask")
    if info.get("S") != "Luminosity":
        raise Unsupported("alpha soft mask")
    tr = info.get("TR")
    if tr is not None and tr != "Identity":
        raise Unsupported("soft mask transfer function")
    doc = page.parent
    gx = info["G"]
    if gx is None:
        raise Unsupported("soft mask group")
    obj = S.parse_object(doc.xref_object(gx, compressed=True))
    if not isinstance(obj, dict) or obj.get("Subtype") != "Form":
        raise Unsupported("soft mask group")
    obj["__xref__"] = gx
    res = S.Resources(form=gx, parent=it.res)
    data = doc.xref_stream(gx) or b""
    st = S.State(S.mul(tuple(float(v) for v in obj.get("Matrix", [1, 0, 0, 1, 0, 0])),
                       info["ctm"]))
    bb = [float(v) for v in obj.get("BBox", [0, 0, 0, 0])]
    box = dict(start=S.apply(st.ctm, bb[0], bb[1]),
               segs=[("l", S.apply(st.ctm, bb[2], bb[1])), ("l", S.apply(st.ctm, bb[2], bb[3])),
                     ("l", S.apply(st.ctm, bb[0], bb[3]))], closed=True, re=True)
    S.add_clip(st, [box], False)
    streams = [S.Stream(data, xref=gx, res=res)]
    items = []
    S.run_stream(0, st, streams, items, page_box, [gx])
    ctx = context(doc)
    layers = []
    bc = info.get("BC")
    if bc:
        vals = [float(v) for v in bc]
        rgb = vals * 3 if len(vals) == 1 else vals[:3] if len(vals) == 3 else None
        if rgb is None:
            raise Unsupported("soft mask backdrop")
        layers.append((sbox(*page_box).buffer(50), luminance(rgb)))
    for m in items:
        if m.kind == "shading":
            if m.ca < 0.999 or m.smask or m.blend:
                raise Unsupported("translucent soft-mask content")
            shd, resd = resource(ctx, m.res.xref, "Shading", m.sh_name)
            f = from_shading(ctx, shd, resd, m.ctm, 1.0, lum=True)
            region = make_region(None, m.clips, f.bbox, page_box)
            restrict(region, f)
            layers.append((region.geom, f))
            continue
        if m.kind != "path":
            raise Unsupported(f"soft-mask content: {m.kind}")
        if m.empty:
            continue
        if m.smask or m.blend or m.ca < 0.999 or m.CA < 0.999:
            raise Unsupported("translucent soft-mask content")
        if m.do_fill:
            if m.fill_rgb is None:
                raise Unsupported("soft-mask colour space")
            g = fill_area(m.subpaths, m.evenodd)
            for c in m.clips:
                g = g.intersection(clip_area(c))
            layers.append((_valid(g), luminance(m.fill_rgb)))
        if m.do_stroke:
            if m.stroke_rgb is None:
                raise Unsupported("soft-mask colour space")
            g = stroke_area(m.subpaths, m.lw, m.cap, m.join, m.miter, m.dash[0])
            for c in m.clips:
                g = g.intersection(clip_area(c))
            layers.append((_valid(g), luminance(m.stroke_rgb)))
    out = []
    above = Polygon()
    for g, lum in reversed(layers):
        if g.is_empty:
            continue
        vis = _valid(g.difference(above)) if not above.is_empty else g
        above = _valid(unary_union([above, g]))
        if vis.is_empty or vis.area < MIN_AREA:
            continue
        if not isinstance(lum, Fill) and lum < 0.5 / 255:
            continue
        out.append((vis, lum))
    out.reverse()
    return out


# ================================================================ emission
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def E(tag, attrib=None, *children):
    el = etree.Element(qn(tag), {k: str(v) for k, v in (attrib or {}).items()})
    for c in children:
        if c is not None:
            el.append(c)
    return el


def color_el(rgb, alpha):
    hexv = "".join(f"{max(0, min(255, round(c * 255))):02X}" for c in rgb)
    c = E("a:srgbClr", {"val": hexv})
    if alpha < 0.999:
        c.append(E("a:alpha", {"val": int(round(max(0.0, min(1.0, alpha)) * 100000))}))
    return c


def solid_el(rgb, alpha):
    return E("a:solidFill", None, color_el(rgb, alpha))


def grad_el(stops, ang):
    """<a:gradFill> with stops [(pos 0..1, rgb, alpha)] along angle ang (deg)."""
    lst = E("a:gsLst")
    last = None
    for q, rgb, a in stops:
        pos = int(round(min(max(q, 0.0), 1.0) * 100000))
        key = (pos, tuple(round(c * 255) for c in rgb), round(a * 100000))
        if key == last:
            continue
        last = key
        lst.append(E("a:gs", {"pos": pos}, color_el(rgb, a)))
    return E("a:gradFill", {"rotWithShape": "1"}, lst,
             E("a:lin", {"ang": int(round(ang * 60000)) % 21600000, "scaled": "0"}))


class Spec:
    """A shape to emit: geometry in pt (page coords), fill element."""

    def __init__(self, kind, box, fill_xml, geom=None, name="Freeform"):
        self.kind, self.box, self.fill_xml = kind, box, fill_xml
        self.geom, self.name = geom, name


def _subs_of(g):
    """Subpaths (start, segs, closed) of a shapely (Multi)Polygon, exteriors
    and holes in opposite orientations so both fill rules agree."""
    if g.is_empty:
        return []
    polys = [g] if isinstance(g, Polygon) else [p for p in getattr(g, "geoms", [])
                                                if isinstance(p, (Polygon, MultiPolygon))]
    out = []
    for p in polys:
        if isinstance(p, MultiPolygon):
            out += _subs_of(p)
            continue
        if p.area < MIN_AREA:
            continue
        p = orient(p, 1.0)
        for ring in [p.exterior] + list(p.interiors):
            pts = list(ring.coords)[:-1]
            if len(pts) >= 3:
                out.append((pts[0], [("l", q) for q in pts[1:]], True))
    return out


def _bounds_of(subs):
    pts = [s[0] for s in subs] + [q for s in subs for seg in s[1] for q in seg[1:]]
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    return (min(xs), min(ys), max(xs), max(ys))


def _solid_spec(geom, rgb, alpha, name):
    subs = _subs_of(geom)
    if not subs:
        return None
    return Spec("custom", _bounds_of(subs), solid_el(rgb, alpha), geom=subs, name=name)


def shape_specs(pieces, mode="native"):
    """Specs for [(Region, Fill)]; mode 'native' or 'bands'."""
    out = []
    for region, fill in pieces:
        if region.geom.is_empty:
            continue
        name = fill.name or "Shading"
        if fill.kind == "solid":
            rgb, a = fill.at(0)
            if region.exact is not None:
                out.append(Spec("custom", _bounds_of(_exact_subs(region.exact)), solid_el(rgb, a),
                                geom=_exact_subs(region.exact), name=name))
            else:
                sp = _solid_spec(region.geom, rgb, a, name)
                if sp:
                    out.append(sp)
            continue
        if fill.kind == "axial" and mode == "native" and fill.linear:
            sp = native_axial(region, fill, name)
            if sp is not None:
                out.append(sp)
                continue
        out += axial_bands(region, fill, name) if fill.kind == "axial" else \
            radial_bands(region, fill, name)
    return out


def _exact_subs(subs):
    return [(sp["start"], sp["segs"], sp["closed"]) for sp in subs]


def native_axial(region, fill, name):
    """One shape with <a:lin>, or None if it would not be exact.

    The lin angle is the PDF axis direction on the page; the gradient spans
    the shape's box from the corner that comes first along that direction
    to the one that comes last (for 0/90/180/270 degrees: edge to edge).
    PDF parameters at those two corners give the stop positions."""
    ax, ay = fill.a
    n = math.hypot(ax, ay)
    if n < 1e-12:
        return None
    if region.exact is not None:
        subs = _exact_subs(region.exact)
        # the box must be the outline's true extent along the axis: control
        # points beyond the curve would make renderers disagree about it
        poly = fill_area(region.exact, False)
    else:
        subs = _subs_of(region.geom)
        poly = None
    if not subs:
        return None
    x0, y0, x1, y1 = box = _bounds_of(subs)
    if poly is not None:
        # the box must be the outline's true extent: control points beyond
        # the curve would make renderers disagree about it
        pb = poly.bounds
        if max(abs(pb[i] - box[i]) for i in range(4)) > TOL:
            region.exact = None
            return native_axial(region, fill, name)
    geom_subs = subs
    # direction of colour change, clockwise from +x (y points down)
    ang = math.degrees(math.atan2(ay, ax)) % 360
    for q in (0, 90, 180, 270, 360):            # axis-aligned within 1e-5 of t
        r = math.radians(q)
        if abs(-ax * math.sin(r) + ay * math.cos(r)) * math.hypot(x1 - x0, y1 - y0) < 1e-5:
            ang = q % 360
            break
    # the gradient runs from the box corner that comes first along the
    # direction to the one that comes last
    u = (math.cos(math.radians(ang)), math.sin(math.radians(ang)))
    corners = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
    proj = [c[0] * u[0] + c[1] * u[1] for c in corners]
    t_lo = fill.t_of(corners[proj.index(min(proj))])
    t_hi = fill.t_of(corners[proj.index(max(proj))])
    if abs(t_hi - t_lo) < 1e-12:
        rgb, a = fill.at(t_lo)
        return Spec("custom", box, solid_el(rgb, a), geom=geom_subs, name=name)
    lo, hi = min(t_lo, t_hi), max(t_lo, t_hi)
    seq = [(lo,) + fill.at(lo)] + [v for v in fill.stops if lo < v[0] < hi] + [(hi,) + fill.at(hi)]
    if t_lo > t_hi:
        seq.reverse()
    stops = [((t - t_lo) / (t_hi - t_lo), c_, a_) for t, c_, a_ in seq]
    stops = _merge_stops(stops, fill, t_lo, t_hi)
    if len(stops) > MAX_NATIVE_STOPS:
        return None
    q8 = {(tuple(round(v * 255) for v in c_), round(a_ * 100000)) for _, c_, a_ in stops}
    if len(q8) == 1:                              # constant after all
        _, c_, a_ = stops[0]
        return Spec("custom", box, solid_el(c_, a_), geom=geom_subs, name=name)
    if len(stops) == 2 and len({tuple(round(v * 255) for v in c_) for _, c_, _ in stops}) == 1:
        # LibreOffice drops the alpha of a two-stop gradient whose stops have
        # the same colour; an interpolated middle stop changes nothing else
        (q0, c0, a0), (q1, c1, a1) = stops
        stops.insert(1, ((q0 + q1) / 2, c0, (a0 + a1) / 2))
    kind = "custom"
    spec = Spec(kind, box, grad_el(stops, ang), geom=geom_subs, name=name)
    return spec


def _merge_stops(stops, fill, t_lo, t_hi):
    """Sorted, de-duplicated stops (a kink keeps its left and right colour)."""
    out = []
    for q, c, a in stops:
        key = (round(q, 7), tuple(round(v, 6) for v in c), round(a, 6))
        if out and out[-1][0] == key:
            continue
        out.append((key, (q, c, a)))
    res = [v for _, v in out]
    # drop stops that are a linear interpolation of their neighbours
    keep = [res[0]]
    for i in range(1, len(res) - 1):
        q0, c0, a0 = keep[-1]
        q1, c1, a1 = res[i]
        q2, c2, a2 = res[i + 1]
        if q2 - q0 > 1e-12 and q1 > q0 and q2 > q1:
            u = (q1 - q0) / (q2 - q0)
            if all(abs(x + u * (z - x) - y) < 0.1 / 255 for x, y, z in zip(c0 + (a0,), c1 + (a1,),
                                                                         c2 + (a2,))):
                continue
        keep.append(res[i])
    if len(res) > 1:
        keep.append(res[-1])
    return keep


# ------------------------------------------------------------------ bands
def bands(fill, s_lo, s_hi, min_ds=0.0):
    """[(sa, sb, rgb, alpha)] covering [s_lo, s_hi]: maximal intervals over
    which the colour and alpha rounded to 8 bits stay the same.

    min_ds: bands narrower than this (in s) are merged with their
    neighbours and get the colour at the merged band's middle, so every
    point shows the exact colour of a point at most min_ds / 2 away (the
    callers choose min_ds so that this is TOL on the page, like the curve
    flattening).  Without it a 5 pt ball bullet needs 750 bands."""
    cuts = {s_lo, s_hi}
    st = fill.stops
    for (s0, c0, a0), (s1, c1, a1) in zip(st, st[1:]):
        lo, hi = max(s0, s_lo), min(s1, s_hi)
        if hi <= lo or s1 <= s0:
            if s_lo < s0 < s_hi:
                cuts.add(s0)
            continue
        cuts.update((lo, hi))
        for v0, v1 in zip(c0 + (a0,), c1 + (a1,)):
            x0, x1 = v0 * 255, v1 * 255
            if abs(x1 - x0) < 1e-9:
                continue
            for k in range(math.floor(min(x0, x1) - 0.5), math.ceil(max(x0, x1) + 0.5) + 1):
                th = k + 0.5
                u = (th - x0) / (x1 - x0)
                s = s0 + u * (s1 - s0)
                if lo < s < hi:
                    cuts.add(s)
    cuts = sorted(cuts)
    out = []
    for sa, sb in zip(cuts, cuts[1:]):
        if sb - sa <= 1e-12:
            continue
        rgb, a = fill.at((sa + sb) / 2)
        q = tuple(round(v * 255) for v in rgb) + (round(a * 255),)
        if out and out[-1][3] == q:
            out[-1][1] = sb
        else:
            out.append([sa, sb, None, q])
    if min_ds > 0 and len(out) > 1:
        merged = []
        i = 0
        while i < len(out):
            j = i
            while out[j][1] - out[i][0] < min_ds and j + 1 < len(out):
                j += 1
            sa, sb = out[i][0], out[j][1]
            if j > i:
                rgb, a = fill.at((sa + sb) / 2)
                q = tuple(round(v * 255) for v in rgb) + (round(a * 255),)
            else:
                q = out[i][3]
            if merged and merged[-1][3] == q:
                merged[-1][1] = sb
            else:
                merged.append([sa, sb, None, q])
            i = j + 1
        out = merged
    for b in out:
        q = b[3]
        b[2] = (tuple(v / 255 for v in q[:3]), q[3] / 255)
    return [(sa, sb, rgb_a[0], rgb_a[1]) for sa, sb, rgb_a, _ in out]


def _min_width(fill):
    """Narrowest band (pt): 2 TOL, or TRANSLUCENT_BAND for translucent fills
    whose colour varies (those cannot be stacked, see stack_alphas)."""
    if any(a < 1 - 1e-9 for _, _, a in fill.stops) and \
            len({tuple(round(v * 255) for v in c) for _, c, _ in fill.stops}) > 1:
        return TRANSLUCENT_BAND
    return 2 * TOL


def _strip(fill, sa, sb):
    a = fill.a
    n2 = a[0] * a[0] + a[1] * a[1]
    n = math.sqrt(n2)
    d = (a[0] / n, a[1] / n)
    v = (-d[1], d[0])
    pa = ((sa - fill.b) * a[0] / n2, (sa - fill.b) * a[1] / n2)
    pb = ((sb - fill.b) * a[0] / n2, (sb - fill.b) * a[1] / n2)
    return Polygon([(pa[0] + v[0] * BIG, pa[1] + v[1] * BIG), (pb[0] + v[0] * BIG, pb[1] + v[1] * BIG),
                    (pb[0] - v[0] * BIG, pb[1] - v[1] * BIG), (pa[0] - v[0] * BIG, pa[1] - v[1] * BIG)])


def stack_alphas(targets):
    """Alphas for stacked layers of one colour, each covering the next one's
    area, so that point by point the composite alpha matches the target.

    Translucent bands side by side leave light seams where renderers
    anti-alias both edges (and the bands are usually thinner than a pixel);
    nested layers do not.  n layers of alpha STEP composite to
    1 - (1 - STEP)^n; each band gets the n closest to its target, so the
    composite is within STEP / 2 of it.  Every layer alpha is a whole
    percent (LibreOffice rounds fill transparency to whole percent; tiny
    exact alphas would vanish there).  Needs non-decreasing targets (None
    otherwise).  0 means: no layer for this band."""
    out, n_prev = [], 0
    for A in targets:
        n = round(math.log(1 - min(A, 0.999)) / math.log(1 - STEP))
        if n < n_prev - 1:
            return None
        n = max(n, n_prev)
        out.append(0.0 if n == n_prev else round(1 - (1 - STEP) ** (n - n_prev), 5))
        n_prev = n
    return out


def _one_colour(bl):
    return len({tuple(round(v * 255) for v in b[2]) for b in bl}) == 1


def axial_bands(region, fill, name):
    """Strips across the axis, one per 8-bit colour step."""
    g = region.geom
    ts = [fill.t_of(p) for p in _all_points(g)]
    if not ts:
        return []
    lo_t, hi_t = min(ts) - 1.0, max(ts) + 1.0
    bl = bands(fill, min(ts), max(ts), _min_width(fill) * math.hypot(*fill.a))
    opaque = all(a >= 1 - 1e-9 for _, _, _, a in bl)
    out = []
    if not opaque and STACK_TRANSLUCENT and _one_colour(bl):
        alphas = [b[3] for b in bl]
        up = stack_alphas(alphas)
        down = None if up is not None else stack_alphas(alphas[::-1])
        if up is not None or down is not None:
            order = list(zip(bl, up)) if up is not None else list(zip(bl[::-1], down))
            for (sa, sb, rgb, _), a in order:
                if a < 1e-5:
                    continue
                strip = _strip(fill, sa, hi_t) if up is not None else _strip(fill, lo_t, sb)
                sp = _solid_spec(_valid(g.intersection(strip)), rgb, a, name)
                if sp:
                    out.append(sp)
            return out
    unit = math.hypot(*fill.a)                  # t per pt
    for i, (sa, sb, rgb, a) in enumerate(bl):
        lo, hi = sa, sb
        if opaque and i + 1 < len(bl):          # reach under the next band: no seams
            nxt = bl[i + 1]
            hi = sb + min(BAND_OVERLAP * unit, (nxt[1] - nxt[0]) * 0.999)
        if i == 0:
            lo = lo_t
        if i == len(bl) - 1:
            hi = hi_t
        if a < 0.5 / 255:
            continue
        sp = _solid_spec(_valid(g.intersection(_strip(fill, lo, hi))), rgb, a, name)
        if sp:
            out.append(sp)
    return out


def _all_points(g):
    if g.is_empty:
        return []
    polys = [g] if isinstance(g, Polygon) else [p for p in getattr(g, "geoms", [])
                                                if isinstance(p, Polygon)]
    return [p for poly in polys for p in poly.exterior.coords]


def radial_bands(region, fill, name):
    """Nested circles painted outermost first (see the module docstring)."""
    x0, y0, r0, x1, y1, r1 = fill.coords
    M = fill.M
    g = region.geom
    big = 1.0 if r1 >= r0 else 0.0
    small = 1.0 - big

    def circ(s):
        return (x0 + s * (x1 - x0), y0 + s * (y1 - y0), r0 + s * (r1 - r0))
    a_, b_, c_, d_ = M[:4]
    S = a_ * a_ + b_ * b_ + c_ * c_ + d_ * d_
    det = a_ * d_ - b_ * c_
    smax = math.sqrt(max((S + math.sqrt(max(S * S - 4 * det * det, 0))) / 2, 0))
    speed = (abs(r1 - r0) + math.hypot(x1 - x0, y1 - y0)) * smax    # pt per unit s
    bl = bands(fill, 0.0, 1.0, _min_width(fill) / speed if speed > 0 else 0.0)
    if big == 1.0:
        bl = list(reversed(bl))             # outermost (largest radius) first
    layers = []                             # (outer s, inner s or None, rgb, alpha)
    if fill.ext[int(big)]:                  # beyond the outer circle: end colour
        rgb, a = fill.at(big)
        layers.append((None, big, rgb, a))
    for sa, sb, rgb, a in bl:
        layers.append((sb, sa, rgb, a) if big == 1.0 else (sa, sb, rgb, a))
    opaque = all(L[3] >= 1 - 1e-9 for L in layers)
    stacked = None
    if not opaque and STACK_TRANSLUCENT and _one_colour([(0, 0, L[2], L[3]) for L in layers]):
        stacked = stack_alphas([L[3] for L in layers])
    nested = opaque or stacked is not None
    rs = circ(small)[2]
    hole = disk(M, *circ(small)) if (rs > 0 and not fill.ext[int(small)]) else None
    axis_ok = abs(M[1]) < 1e-9 and abs(M[2]) < 1e-9
    out = []
    for i, (outer, inner, rgb, a) in enumerate(layers):
        if stacked is not None:
            a = stacked[i]
        if a < (1e-5 if stacked is not None else 0.5 / 255):
            continue
        if outer is None:
            d = None
            shape = g if nested else g.difference(disk(M, *circ(inner)))
        else:
            cx, cy, r = circ(outer)
            if r <= 0:
                continue
            d = disk(M, cx, cy, r)
            shape = d
            if not nested and circ(inner)[2] > 0:
                shape = d.difference(disk(M, *circ(inner)))
        if hole is not None:
            shape = shape.difference(hole)
        if d is not None and hole is None and nested and axis_ok and g.buffer(TOL).contains(d):
            ex, ey = mapply(M, cx, cy)
            w, h = abs(M[0]) * r, abs(M[3]) * r
            out.append(Spec("ellipse", (ex - w, ey - h, ex + w, ey + h), solid_el(rgb, a),
                            name=name))
            continue
        sp = _solid_spec(_valid(g.intersection(shape)), rgb, a, name)
        if sp:
            out.append(sp)
    return out
