"""Native PowerPoint shapes for the vector graphics of a PDF page.

Works on the text-free copy of the document (the converter's `bare`).
Layered model (what the converter uses):

    repeated = repeated_paths(bare)          # once, before planning any page
    plans = [plan_layers(bare[n], repeated) for each page n]
    for plan in plans:
        isolate_layers(plan)                 # appends one page per picture layer
    pictures = svg.layer_pictures(bare, [L.page for picture layers L])
    for each layer L of plan.layers, bottom to top:
        "shapes":  insert_shapes(...)        # native shapes, in painting order
        "picture": a cropped picture of the kept items (SVG + PNG)
        "image":   image_picture(...)        # a raster image as a plain picture

Single-background model (strip_vectors): converted paths are removed from the
page in place, the rest is rendered as one picture under all native shapes.

How it works.  Content streams are interpreted directly (not via
get_drawings), so every painting operator is known exactly, with its
graphics state, clip and painting order.  Form XObjects that paint like inline
content are followed.  To keep an operator from painting, paths become `n`
(end the path without painting; a pending clip still applies), shadings,
images and forms are removed and glyphs made invisible; forms holding such
operators are copied first, so other users of the form are unaffected.  So a
page can be rendered with exactly a chosen subset of its painting operators.

Converted: fills and strokes in DeviceGray/RGB/CMYK (or ICC/Cal equivalents)
with constant opacity and normal blending, unclipped or under rectangular
clips (fills are clipped geometrically).  Axial/radial shadings (`sh` and
shading-pattern fills) and paths under luminosity soft masks made of solid
paths and shadings become gradient fills or colour bands (gradients.py).
Kept as pictures: other shadings and soft masks, images, forms that are
transparency groups with group alpha/knockout, paths with blend modes,
tiling-pattern fills, paths under
non-rectangular clips they cross, strokes cut by a clip, fills whose winding
PowerPoint could not reproduce, and paths repeated on most pages (theme
chrome).

Painting order is kept exactly.  In the layered model every item lies above
all earlier items it overlaps (bounding boxes; the boxes of shadings, forms
and glyphs are measured by rendering them alone), and kept items that touch
share a picture.  Pages with blend modes fall back to the single-background
model, where a path is converted only if no kept item painted later visibly
overlaps it.
"""
import copy
import math
import re

from lxml import etree
from pptx.oxml.ns import qn

__all__ = ["repeated_paths", "strip_vectors", "remaining_pdf", "add_vector_shapes", "VectorPlan",
           "plan_layers", "isolate_layers", "insert_shapes", "image_picture", "Layer",
           "interpret", "rewrite", "suppressible"]

EMU_PER_PT = 12700
HAIRLINE = 0.25          # PDF width 0 means "thinnest line": use 0.25 pt
MAX_SPILL_WIDTH = 1.5    # pt: see eligible()
CLUSTER_GAP = 1.5        # pt: shapes closer than this share a group


# ===================================================================== parsing
class Name(str):
    pass


class Ref:
    def __init__(self, num):
        self.num = num

    def __repr__(self):
        return f"Ref({self.num})"


WS = b" \t\r\n\x0c\x00"
DELIMS = b"()<>[]{}/%"
_NUM = re.compile(rb"^[+-]?(\d+\.?\d*|\.\d+)$")


class Lexer:
    def __init__(self, data):
        self.d = data
        self.i = 0
        self.n = len(data)

    def skip(self):
        d, n = self.d, self.n
        while self.i < n:
            c = d[self.i]
            if c in WS:
                self.i += 1
            elif c == 0x25:                       # % comment
                while self.i < n and d[self.i] not in b"\r\n":
                    self.i += 1
            else:
                break

    def token(self):
        """Next (kind, value, start, end); kind in val/op/open/close/eof."""
        self.skip()
        d, i = self.d, self.i
        if i >= self.n:
            return ("eof", None, i, i)
        c = d[i]
        if c == 0x28:                             # ( literal string
            depth, j, out = 0, i, bytearray()
            j += 1
            depth = 1
            while j < self.n:
                ch = d[j]
                if ch == 0x5C:
                    out.append(d[j + 1] if j + 1 < self.n else 0)
                    j += 2
                    continue
                if ch == 0x28:
                    depth += 1
                elif ch == 0x29:
                    depth -= 1
                    if depth == 0:
                        break
                out.append(ch)
                j += 1
            self.i = j + 1
            return ("val", bytes(out), i, self.i)
        if d.startswith(b"<<", i):
            self.i = i + 2
            return ("open", "<<", i, self.i)
        if d.startswith(b">>", i):
            self.i = i + 2
            return ("close", ">>", i, self.i)
        if c == 0x3C:                             # <hex>
            j = d.index(b">", i)
            self.i = j + 1
            return ("val", bytes.fromhex(re.sub(rb"\s", b"", d[i + 1:j]).decode()
                                         + ("0" if (j - i - 1) % 2 else "")), i, self.i)
        if c in b"[{":
            self.i = i + 1
            return ("open", chr(c), i, self.i)
        if c in b"]}":
            self.i = i + 1
            return ("close", chr(c), i, self.i)
        if c == 0x2F:                             # /name
            j = i + 1
            while j < self.n and d[j] not in WS and d[j] not in DELIMS:
                j += 1
            self.i = j
            name = re.sub(rb"#([0-9A-Fa-f]{2})", lambda m: bytes([int(m.group(1), 16)]),
                          d[i + 1:j])
            return ("val", Name(name.decode("latin1")), i, j)
        j = i
        while j < self.n and d[j] not in WS and d[j] not in DELIMS:
            j += 1
        if j == i:                                # stray delimiter
            j += 1
        self.i = j
        w = d[i:j]
        if _NUM.match(w):
            return ("val", float(w), i, j)
        if w in (b"true", b"false"):
            return ("val", w == b"true", i, j)
        if w == b"null":
            return ("val", None, i, j)
        return ("op", w.decode("latin1"), i, j)

    def value_after(self, kind, val):
        """Complete a composite value whose opening token was just read."""
        if kind != "open":
            return val
        if val == "[":
            out = []
            while True:
                k, v, *_ = self.token()
                if k in ("close", "eof"):
                    return out
                if k == "op" and v == "R" and len(out) >= 2:
                    out[-2:] = [Ref(int(out[-2]))]
                    continue
                out.append(self.value_after(k, v))
        if val == "<<":
            items = []
            while True:
                k, v, *_ = self.token()
                if k in ("close", "eof"):
                    break
                if k == "op" and v == "R" and len(items) >= 2:
                    items[-2:] = [Ref(int(items[-2]))]
                    continue
                items.append(self.value_after(k, v))
            return {items[j]: items[j + 1] for j in range(0, len(items) - 1, 2)}
        return val                                 # '{' (PostScript calc): ignore


def parse_object(text):
    lx = Lexer(text.encode("latin1") if isinstance(text, str) else text)
    k, v, *_ = lx.token()
    return lx.value_after(k, v)


def content_ops(data):
    """Yield (op, operands, start, end, operands_start) for a content stream."""
    lx = Lexer(data)
    operands = []
    ostart = None
    while True:
        k, v, s, e = lx.token()
        if k == "eof":
            return
        if k == "op":
            if v == "BI":                           # inline image: skip its data
                m = re.compile(rb"\sID\s").search(data, e)
                if not m:
                    return
                end = re.compile(rb"\sEI(?=[\s]|$)").search(data, m.end())
                stop = end.end() if end else len(data)
                yield ("BI", [], s, stop, s)
                lx.i = stop
                operands, ostart = [], None
                continue
            yield (v, operands, s, e, s if ostart is None else ostart)
            operands, ostart = [], None
        else:
            if ostart is None:
                ostart = s
            operands.append(lx.value_after(k, v))


# ============================================================== resources
class Resources:
    """Lookups in a page's resource dictionary (inherited if necessary)."""

    def __init__(self, page=None, form=None, parent=None):
        if form is not None:                 # a form XObject's own resources
            self.doc = parent.doc
            has = self.doc.xref_get_key(form, "Resources")[0] != "null"
            self.xref = form if has else parent.xref
            self.cache = {} if has else parent.cache
            return
        self.doc = page.parent
        x = page.xref
        while self.doc.xref_get_key(x, "Resources")[0] == "null":
            t, v = self.doc.xref_get_key(x, "Parent")
            if t != "xref":
                break
            x = int(v.split()[0])
        self.xref = x                        # the object holding /Resources
        self.cache = {}

    def get(self, category, name):
        key = (category, name)
        if key not in self.cache:
            t, v = self.doc.xref_get_key(self.xref, f"Resources/{category}/{name}")
            self.cache[key] = self._value(t, v)
        return self.cache[key]

    def _value(self, t, v):
        if t == "xref":
            num = int(v.split()[0])
            obj = parse_object(self.doc.xref_object(num, compressed=True))
            if isinstance(obj, dict):
                obj["__xref__"] = num
            return obj
        if t in ("dict", "array"):
            return parse_object(v)
        if t == "name":
            return Name(v.lstrip("/"))
        if t in ("int", "float"):
            return float(v)
        if t == "null":
            return None
        return v

    def deref(self, v):
        if isinstance(v, Ref):
            obj = parse_object(self.doc.xref_object(v.num, compressed=True))
            if isinstance(obj, dict):
                obj["__xref__"] = v.num
            return obj
        return v


# =============================================================== geometry
def mul(m, n):
    """Matrix product m*n for PDF row-vector matrices (a b c d e f)."""
    a, b, c, d, e, f = m
    A, B, C, D, E, F = n
    return (a * A + b * C, a * B + b * D, c * A + d * C, c * B + d * D,
            e * A + f * C + E, e * B + f * D + F)


IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def apply(m, x, y):
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


def bez(p0, p1, p2, p3, t):
    u = 1 - t
    return (u ** 3 * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t ** 3 * p3[0],
            u ** 3 * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t ** 3 * p3[1])


def flatten(sub, steps=16):
    """Polyline of a subpath (start, segs, closed)."""
    pts = [sub["start"]]
    cur = sub["start"]
    for seg in sub["segs"]:
        if seg[0] == "l":
            pts.append(seg[1])
        else:
            pts.extend(bez(cur, seg[1], seg[2], seg[3], t / steps) for t in range(1, steps + 1))
        cur = seg[-1]
    return pts


def bbox_of(pts):
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    return (min(xs), min(ys), max(xs), max(ys))


def union(a, b):
    if a is None:
        return b
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def intersect(a, b):
    r = (max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3]))
    return r if r[0] <= r[2] and r[1] <= r[3] else None


def overlaps(a, b, eps=0.05):
    return (a[0] < b[2] - eps and b[0] < a[2] - eps and a[1] < b[3] - eps and b[1] < a[3] - eps)


def inside(a, b, eps=0.05):
    """bbox a within bbox b."""
    return (a[0] >= b[0] - eps and a[1] >= b[1] - eps and a[2] <= b[2] + eps
            and a[3] <= b[3] + eps)


def signed_area(pts):
    return 0.5 * sum(pts[i][0] * pts[i - 1][1] - pts[i - 1][0] * pts[i][1]
                     for i in range(len(pts)))


def point_in_poly(p, poly):
    x, y = p
    inside_ = False
    for i in range(len(poly)):
        x1, y1 = poly[i - 1]
        x2, y2 = poly[i]
        if (y1 > y) != (y2 > y):
            if x < x1 + (y - y1) * (x2 - x1) / (y2 - y1):
                inside_ = not inside_
    return inside_


def clip_polygon(pts, r):
    """Sutherland-Hodgman against rect r (keeps winding inside r)."""
    def clip(poly, inside_, cut):
        out = []
        for i in range(len(poly)):
            p, q = poly[i - 1], poly[i]
            if inside_(q):
                if not inside_(p):
                    out.append(cut(p, q))
                out.append(q)
            elif inside_(p):
                out.append(cut(p, q))
        return out

    def cx(x):
        return lambda p, q: (x, p[1] + (q[1] - p[1]) * (x - p[0]) / (q[0] - p[0]))

    def cy(y):
        return lambda p, q: (p[0] + (q[0] - p[0]) * (y - p[1]) / (q[1] - p[1]), y)

    x0, y0, x1, y1 = r
    poly = pts
    for ins, cut in ((lambda p: p[0] >= x0, cx(x0)), (lambda p: p[0] <= x1, cx(x1)),
                     (lambda p: p[1] >= y0, cy(y0)), (lambda p: p[1] <= y1, cy(y1))):
        if not poly:
            break
        poly = clip(poly, ins, cut)
    return poly


def clip_polyline(pts, r):
    """Pieces of a polyline inside rect r (Liang-Barsky per segment)."""
    x0, y0, x1, y1 = r
    pieces, cur = [], None
    for i in range(1, len(pts)):
        (ax, ay), (bx, by) = pts[i - 1], pts[i]
        dx, dy = bx - ax, by - ay
        t0, t1 = 0.0, 1.0
        ok = True
        for p, q in ((-dx, ax - x0), (dx, x1 - ax), (-dy, ay - y0), (dy, y1 - ay)):
            if p == 0:
                if q < 0:
                    ok = False
                    break
            else:
                t = q / p
                if p < 0:
                    t0 = max(t0, t)
                else:
                    t1 = min(t1, t)
        if not ok or t0 > t1:
            cur = None
            continue
        a = (ax + t0 * dx, ay + t0 * dy)
        b = (ax + t1 * dx, ay + t1 * dy)
        if cur is not None and t0 == 0.0:
            cur.append(b)
        else:
            cur = [a, b]
            pieces.append(cur)
        if t1 < 1.0:
            cur = None
    return pieces


# ====================================================== graphics state & items
class State:
    def __init__(self, ctm):
        self.ctm = ctm
        self.fill = (0.0, 0.0, 0.0)
        self.stroke = (0.0, 0.0, 0.0)
        self.fill_cs = self.stroke_cs = "DeviceGray"
        self.ca = self.CA = 1.0
        self.smask = False
        self.blend = False
        self.lw = 1.0
        self.cap = 0
        self.join = 0
        self.miter = 10.0
        self.dash = ([], 0.0)
        self.tr = 0                     # text rendering mode
        self.clips = []                 # list of dict(bbox, rect, poly)
        self.gs = ()                    # ExtGState dicts applied (identity)
        self.fpat = self.spat = None    # pattern colour (identity)
        self.font = None                # (font identity, size)
        self.tc = self.tw = self.tl = self.ts = 0.0
        self.tz = 100.0
        self.tr = 0
        self.fill_pat = None            # (pattern name, Resources, base ctm)
        self.smask_info = None          # luminosity soft mask: dict(G, S, BC, TR, ctm)
        self.base = ctm                 # pattern space of the current stream

    def copy(self):
        s = State.__new__(State)
        s.__dict__ = dict(self.__dict__)
        s.clips = list(self.clips)
        return s

    def scale(self):
        a, b, c, d = self.ctm[:4]
        return math.sqrt(abs(a * d - b * c))


def to_rgb(cs, vals):
    if vals is None:
        return None
    vals = [v for v in vals if isinstance(v, float)]
    if cs in ("DeviceGray", "G", "CalGray") and len(vals) == 1:
        return (vals[0],) * 3
    if cs in ("DeviceRGB", "RGB", "CalRGB") and len(vals) == 3:
        return tuple(vals)
    if cs in ("DeviceCMYK", "CMYK") and len(vals) == 4:
        return cmyk_to_rgb(tuple(vals))
    return None


_CMYK = {}


def cmyk_to_rgb(cmyk):
    """CMYK -> sRGB the way MuPDF renders it (so shapes match the background)."""
    if cmyk not in _CMYK:
        import pymupdf
        try:
            pix = pymupdf.Pixmap(pymupdf.csCMYK, pymupdf.IRect(0, 0, 1, 1), False)
            pix.set_pixel(0, 0, [max(0, min(255, round(v * 255))) for v in cmyk])
            rgb = pymupdf.Pixmap(pymupdf.csRGB, pix)
            _CMYK[cmyk] = tuple(v / 255 for v in rgb.pixel(0, 0)[:3])
        except Exception:
            c, m, y, k = cmyk
            _CMYK[cmyk] = ((1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k))
    return _CMYK[cmyk]


class Item:
    """One painting operation, in painting order."""

    def __init__(self, kind, bbox, op_index=None):
        self.kind = kind          # 'path' or a keep reason ('shading', 'form', ...)
        self.bbox = bbox
        self.op_index = op_index
        self.convert = False
        self.why = kind
        self.sig = (kind, tuple(round(v, 1) for v in bbox)) if bbox else None
        self.ident = None         # exact identity of the operation (state_ident etc.)


class PathItem(Item):
    def full_of(self):
        x0, y0, x1, y1 = self.geom
        return (x0 - self.ext, y0 - self.ext, x1 + self.ext, y1 + self.ext)

    def __init__(self, op_index, subpaths, fill, stroke, evenodd, st, page_rect):
        self.subpaths = subpaths
        self.do_fill = fill
        self.do_stroke = stroke
        self.evenodd = evenodd
        self.fill_rgb = st.fill if fill else None
        self.stroke_rgb = st.stroke if stroke else None
        self.ca, self.CA = st.ca, st.CA
        self.lw = (st.lw if st.lw > 0 else HAIRLINE / max(st.scale(), 1e-9)) * st.scale()
        self.cap, self.join, self.miter = st.cap, st.join, st.miter
        self.dash = ([abs(v) * st.scale() for v in st.dash[0]], st.dash[1] * st.scale())
        self.clips = st.clips
        self.smask, self.blend = st.smask, st.blend
        self.fill_pat = st.fill_pat if fill else None
        self.smask_info = st.smask_info
        self.polys = [flatten(s) for s in subpaths]
        pts = [p for poly in self.polys for p in poly]
        geom = bbox_of(pts) if pts else (0, 0, 0, 0)
        self.geom = geom
        ext = self.lw / 2 * (1.5 if self.join == 0 else 1.0) if stroke else 0
        full = (geom[0] - ext, geom[1] - ext, geom[2] + ext, geom[3] + ext)
        self.full = full                        # unclipped painted extent
        self.ext = ext
        vis = full
        for c in self.clips:
            vis = intersect(vis, c["bbox"]) if vis else None
        super().__init__("path", vis or (0, 0, 0, 0), op_index)
        self.empty = vis is None or not pts
        self.sig = (tuple((round(x, 1), round(y, 1)) for x, y in pts), self.fill_rgb,
                    self.stroke_rgb, round(self.ca, 3), round(self.CA, 3), self.do_fill,
                    self.do_stroke, round(self.lw, 2))


# ================================================================ identity
def _r(v, nd=3):
    return round(float(v), nd) + 0.0


def res_id(obj):
    """Identity of a resource: its object number, or its value if direct."""
    if isinstance(obj, dict) and obj.get("__xref__") is not None:
        return ("xref", obj["__xref__"])
    return ("value", repr(obj))


def ctm_ident(m):
    # coordinates to 0.01 pt: the same theme element can come out 1e-4 pt
    # apart through different matrix products; verification renders compare
    return tuple(_r(v, 4) for v in m[:4]) + tuple(_r(v, 2) for v in m[4:])


def state_ident(st):
    """Everything in the graphics state that can change how an operation paints."""
    return (ctm_ident(st.ctm), tuple(c["sig"] for c in st.clips),
            st.fill_cs, st.fill, st.fpat, st.stroke_cs, st.stroke, st.spat,
            _r(st.ca), _r(st.CA), st.smask, st.blend, st.gs, _r(st.lw, 4), st.cap,
            st.join, _r(st.miter), (tuple(_r(v) for v in st.dash[0]), _r(st.dash[1])))


def path_geom(subs):
    return tuple((tuple(_r(v, 2) for v in sp["start"]),
                  tuple((sg[0],) + tuple(_r(v, 2) for p in sg[1:] for v in p)
                        for sg in sp["segs"]), sp["closed"]) for sp in subs)


def path_ident(op, subs, st):
    return ("path", op, path_geom(subs), state_ident(st))


def text_box(tm, st, raw, operands):
    """Generous device bbox of a text-showing operation (no font metrics:
    every byte is taken as up to 1.5 em wide; kerning can only shift left)."""
    size = st.font[1] if st.font else 12.0
    n = sum(len(v) for v in operands if isinstance(v, (bytes, bytearray)))
    for v in operands:
        if isinstance(v, list):
            n += sum(len(x) for x in v if isinstance(x, (bytes, bytearray)))
    width = max(1, n) * 1.5 * size * st.tz / 100 + abs(st.tc) * n + abs(st.tw) * n
    m = mul(tm, st.ctm)
    pts = [apply(m, x, y) for x in (-size, width + size) for y in (-size, 1.5 * size)]
    return bbox_of(pts)


# ============================================================= interpreter
PAINT = {"S": (False, True, False, False), "s": (False, True, False, True),
         "f": (True, False, False, False), "F": (True, False, False, False),
         "f*": (True, False, True, False), "B": (True, True, False, False),
         "B*": (True, True, True, False), "b": (True, True, False, True),
         "b*": (True, True, True, True), "n": None}


class Stream:
    """A content stream: the page's, or a form XObject's (inlined)."""

    def __init__(self, data, xref=None, parent=None, call=None, res=None):
        self.data = data
        self.ops = list(content_ops(data))
        self.xref = xref            # form XObject xref (None: the page)
        self.parent = parent        # index of the calling stream
        self.call = call            # op index of the `Do` in the parent stream
        self.res = res


MAX_FORM_DEPTH = 6


def interpret(page):
    """Return (streams, items): streams[0] is the page, items in painting order.

    Form XObjects that paint like inline content (no transparency group with
    knockout, no group alpha/soft mask at the `Do`) are interpreted in place,
    so paths in included figures can be converted too.
    """
    res0 = Resources(page)
    streams = [Stream(page.read_contents(), res=res0)]
    tm = page.transformation_matrix
    st0 = State((tm.a, tm.b, tm.c, tm.d, tm.e, tm.f))
    page_bbox = (page.rect.x0, page.rect.y0, page.rect.x1, page.rect.y1)
    items = []
    run_stream(0, st0, streams, items, page_bbox, [])
    return streams, items


def run_stream(sid, st, streams, items, page_bbox, active):
    stream = streams[sid]
    res = stream.res
    stack = []
    path = []                   # subpaths
    cur = None                  # current point (device)
    sub = None
    pending_clip = None
    in_text = False

    def clip_bbox():
        b = page_bbox
        for c in st.clips:
            b = intersect(b, c["bbox"]) if b else None
        return b

    def keep(kind, bbox, idx, ident=None, **extra):
        if bbox is not None:
            it = Item(kind, bbox, idx)
            it.stream = sid
            it.ident = ident
            it.smask, it.blend, it.ca, it.tr = st.smask, st.blend, st.ca, st.tr
            it.clips = st.clips
            it.__dict__.update(extra)
            items.append(it)
            return it

    tm = tlm = None                 # text (line) matrix; None: not known exactly

    def td(tx, ty):
        nonlocal tm, tlm
        tlm = mul((1.0, 0.0, 0.0, 1.0, tx, ty), tlm) if tlm is not None else None
        tm = tlm

    def new_sub(p):
        nonlocal sub
        sub = dict(start=p, segs=[], closed=False, re=False)
        path.append(sub)

    def pt(x, y):
        return apply(st.ctm, x, y)

    for idx, (op, a, s, e, os_) in enumerate(stream.ops):
        try:
            if op == "q":
                stack.append(st.copy())
            elif op == "Q":
                if stack:
                    st = stack.pop()
            elif op == "cm" and len(a) == 6:
                st.ctm = mul(tuple(a), st.ctm)
            elif op == "w":
                st.lw = a[0]
            elif op == "J":
                st.cap = int(a[0])
            elif op == "j":
                st.join = int(a[0])
            elif op == "M":
                st.miter = a[0]
            elif op == "d":
                st.dash = (list(a[0]), a[1])
            elif op in ("g", "G", "rg", "RG", "k", "K"):
                cs = {"g": "DeviceGray", "rg": "DeviceRGB", "k": "DeviceCMYK"}[op.lower()]
                if op.islower():
                    st.fill_cs, st.fill, st.fill_pat = cs, to_rgb(cs, a), None
                else:
                    st.stroke_cs, st.stroke = cs, to_rgb(cs, a)
            elif op in ("cs", "CS"):
                cs = colorspace(res, a[0])
                if op == "cs":
                    st.fpat = None
                else:
                    st.spat = None
                init = {"DeviceGray": (0.0, 0.0, 0.0), "DeviceRGB": (0.0, 0.0, 0.0),
                        "DeviceCMYK": (0.0, 0.0, 0.0)}.get(cs)
                if op == "cs":
                    st.fill_cs, st.fill, st.fill_pat = cs, init, None
                else:
                    st.stroke_cs, st.stroke = cs, init
            elif op in ("sc", "scn"):
                st.fill = to_rgb(st.fill_cs, a) if not any(isinstance(v, Name) for v in a) else None
                pat = [v for v in a if isinstance(v, Name)]
                st.fpat = ((res_id(res.get("Pattern", pat[0])), tuple(a[:-1]))
                           if pat else None)
                st.fill_pat = ((a[-1], res, st.base) if st.fill_cs == "Pattern" and a
                               and isinstance(a[-1], Name) and len(a) == 1 else None)
            elif op in ("SC", "SCN"):
                st.stroke = (to_rgb(st.stroke_cs, a)
                             if not any(isinstance(v, Name) for v in a) else None)
                pat = [v for v in a if isinstance(v, Name)]
                st.spat = ((res_id(res.get("Pattern", pat[0])), tuple(a[:-1]))
                           if pat else None)
            elif op == "gs":
                gs = res.get("ExtGState", a[0]) or {}
                st.gs = st.gs + (res_id(gs),)
                if "CA" in gs:
                    st.CA = float(gs["CA"])
                if "ca" in gs:
                    st.ca = float(gs["ca"])
                if "SMask" in gs:
                    sm = res.deref(gs["SMask"])
                    st.smask = not (isinstance(sm, str) and sm == "None")
                    st.smask_info = None
                    if isinstance(sm, dict):
                        g = sm.get("G")
                        st.smask_info = dict(G=g.num if isinstance(g, Ref) else None,
                                             S=sm.get("S"), BC=sm.get("BC"),
                                             TR=res.deref(sm.get("TR")), ctm=st.ctm)
                if "BM" in gs:
                    bm = gs["BM"]
                    bm = bm[0] if isinstance(bm, list) and bm else bm
                    st.blend = bm not in ("Normal", "Compatible")
                if "LW" in gs:
                    st.lw = float(gs["LW"])
                if "LC" in gs:
                    st.cap = int(gs["LC"])
                if "LJ" in gs:
                    st.join = int(gs["LJ"])
                if "ML" in gs:
                    st.miter = float(gs["ML"])
                if "D" in gs:
                    st.dash = (list(gs["D"][0]), gs["D"][1])
                if "TR" in gs or "TR2" in gs:
                    st.blend = True             # transfer functions: leave alone
            elif op == "m":
                cur = pt(a[0], a[1])
                new_sub(cur)
            elif op == "l":
                if sub is None or sub["closed"]:
                    new_sub(cur)
                cur = pt(a[0], a[1])
                sub["segs"].append(("l", cur))
            elif op in ("c", "v", "y"):
                if sub is None or sub["closed"]:
                    new_sub(cur)
                if op == "c":
                    p1, p2, p3 = pt(a[0], a[1]), pt(a[2], a[3]), pt(a[4], a[5])
                elif op == "v":
                    p1, p2, p3 = cur, pt(a[0], a[1]), pt(a[2], a[3])
                else:
                    p1, p2, p3 = pt(a[0], a[1]), pt(a[2], a[3]), pt(a[2], a[3])
                sub["segs"].append(("c", p1, p2, p3))
                cur = p3
            elif op == "h":
                if sub is not None and not sub["closed"]:
                    sub["closed"] = True
                    cur = sub["start"]
            elif op == "re":
                x, y, w, h = a
                p0 = pt(x, y)
                new_sub(p0)
                sub["segs"] += [("l", pt(x + w, y)), ("l", pt(x + w, y + h)),
                                ("l", pt(x, y + h))]
                sub["closed"] = True
                sub["re"] = True
                cur = p0
            elif op in ("W", "W*"):
                pending_clip = op
            elif op in PAINT:
                spec = PAINT[op]
                if spec is not None and path:
                    fill, stroke, eo, close = spec
                    if close and path and not path[-1]["closed"]:
                        path[-1]["closed"] = True
                    subs = [sp for sp in path if sp["segs"]]
                    if subs:
                        if in_text:
                            keep("text-path", clip_bbox(), idx)
                        else:
                            it = PathItem(idx, subs, fill, stroke, eo, st, page_bbox)
                            it.stream = sid
                            it.ident = path_ident(op, subs, st)
                            it.res = res
                            items.append(it)
                if pending_clip:
                    add_clip(st, [sp for sp in path if sp["segs"]], pending_clip == "W*")
                pending_clip = None
                path, sub = [], None
            elif op == "sh":
                keep("shading", clip_bbox(), idx,
                     ("sh", res_id(res.get("Shading", a[0])), state_ident(st)),
                     res=res, sh_name=a[0], ctm=st.ctm, smask_info=st.smask_info, ext=0.0)
            elif op == "Do":
                xo = res.get("XObject", a[0]) or {}
                if xo.get("Subtype") == "Image":
                    corners = [pt(0, 0), pt(1, 0), pt(0, 1), pt(1, 1)]
                    b = clip_bbox()
                    keep("image", intersect(bbox_of(corners), b) if b else None, idx,
                         ("image", res_id(xo), state_ident(st)), ctm=st.ctm, xobj=xo)
                elif inlinable(xo, st, active):
                    run_form(sid, idx, xo, st, streams, items, page_bbox, active)
                else:
                    bb = xo.get("BBox", [0, 0, 0, 0])
                    mat = tuple(xo.get("Matrix", [1, 0, 0, 1, 0, 0]))
                    m = mul(mat, st.ctm)
                    corners = [apply(m, bb[0], bb[1]), apply(m, bb[2], bb[1]),
                               apply(m, bb[0], bb[3]), apply(m, bb[2], bb[3])]
                    b = clip_bbox()
                    keep("form", intersect(bbox_of(corners), b) if b else None, idx,
                         ("form", res_id(xo), state_ident(st)))
            elif op == "BI":
                corners = [pt(0, 0), pt(1, 0), pt(0, 1), pt(1, 1)]
                b = clip_bbox()
                keep("image", intersect(bbox_of(corners), b) if b else None, idx,
                     ("BI", stream.data[s:e], state_ident(st)))
            elif op == "BT":
                in_text = True
                tm = tlm = IDENTITY
            elif op == "ET":
                in_text = False
                tm = tlm = None
            elif op == "Tf":
                st.font = (res_id(res.get("Font", a[0])), _r(a[1], 4))
            elif op in ("Tc", "Tw", "Tz", "TL", "Ts"):
                setattr(st, op.lower(), float(a[0]))
            elif op == "Tr":
                st.tr = int(a[0])
            elif op == "Td":
                td(a[0], a[1])
            elif op == "TD":
                st.tl = -a[1]
                td(a[0], a[1])
            elif op == "Tm":
                tm = tlm = tuple(float(v) for v in a)
            elif op == "T*":
                td(0.0, -st.tl)
            elif op in ("Tj", "TJ", "'", '"'):
                if op == '"':
                    st.tw, st.tc = float(a[0]), float(a[1])
                if op in ("'", '"'):
                    td(0.0, -st.tl)
                if st.tr == 3:
                    pass                            # invisible: paints nothing
                elif tm is None:
                    keep("text", clip_bbox(), idx)
                    if items and items[-1].op_index == idx and items[-1].stream == sid:
                        items[-1].tr = st.tr
                else:
                    b = clip_bbox()
                    box = text_box(tm, st, stream.data[os_:e], a)
                    ident = ("text", op, repr(a), st.font, ctm_ident(tm),
                             _r(st.tc), _r(st.tw), _r(st.tz), _r(st.ts), st.tr,
                             state_ident(st))
                    keep("text", intersect(box, b) if b else None, idx, ident)
                    if items and items[-1].op_index == idx and items[-1].stream == sid:
                        items[-1].tr = st.tr
                        if st.tr >= 4:              # text clip: never moved
                            items[-1].ident = None
                tm = None                           # advanced by unknown glyph widths
        except (IndexError, TypeError, ValueError, KeyError, ZeroDivisionError):
            # malformed operands: be safe, everything so far stays in the picture
            keep("unparsed", page_bbox, idx)


def add_clip(st, subs, evenodd):
    polys = [flatten(sp) for sp in subs]
    sig = (path_geom(subs), evenodd)
    if polys:
        b = bbox_of([p for poly in polys for p in poly])
        rect = len(subs) == 1 and is_axis_rect(subs[0])
        st.clips = st.clips + [dict(bbox=b, rect=rect, polys=polys, evenodd=evenodd, sig=sig,
                                    subs=subs)]
    else:
        st.clips = st.clips + [dict(bbox=(0, 0, 0, 0), rect=True, polys=[], evenodd=False,
                                    sig=sig)]


def inlinable(xo, st, active):
    """Can this form XObject be treated as if its content were inline?"""
    xref = xo.get("__xref__")
    if xo.get("Subtype") != "Form" or xref is None or xref in active:
        return False
    if len(active) >= MAX_FORM_DEPTH:
        return False
    group = xo.get("Group")
    if isinstance(group, dict) and group.get("S") == "Transparency":
        # A group is composited as a whole: only equivalent to inline painting
        # with normal blending, full alpha, no soft mask and no knockout.
        if group.get("K") is True or st.ca < 0.999 or st.CA < 0.999 or st.smask or st.blend:
            return False
    elif group is not None and not isinstance(group, dict):
        return False                            # indirect group dict: be safe
    return True


def run_form(sid, idx, xo, st, streams, items, page_bbox, active):
    import pymupdf  # noqa: F401  (doc access goes through Resources)
    parent = streams[sid]
    doc = parent.res.doc
    xref = xo["__xref__"]
    data = doc.xref_stream(xref) or b""
    res = Resources(form=xref, parent=parent.res)
    child = Stream(data, xref=xref, parent=sid, call=idx, res=res)
    streams.append(child)
    cst = st.copy()
    mat = tuple(float(v) for v in xo.get("Matrix", [1, 0, 0, 1, 0, 0]))
    cst.ctm = mul(mat, st.ctm)
    cst.base = cst.ctm
    bb = [float(v) for v in xo.get("BBox", [0, 0, 0, 0])]
    box = dict(start=apply(cst.ctm, bb[0], bb[1]),
               segs=[("l", apply(cst.ctm, bb[2], bb[1])), ("l", apply(cst.ctm, bb[2], bb[3])),
                     ("l", apply(cst.ctm, bb[0], bb[3]))], closed=True, re=True)
    add_clip(cst, [box], False)
    run_stream(len(streams) - 1, cst, streams, items, page_bbox, active + [xref])


def colorspace(res, name):
    if name in ("DeviceGray", "DeviceRGB", "DeviceCMYK", "Pattern"):
        return str(name)
    cs = res.get("ColorSpace", name)
    cs = res.deref(cs)
    if isinstance(cs, list) and cs:
        kind = cs[0]
        if kind == "ICCBased" and len(cs) > 1:
            d = res.deref(cs[1])
            n = int(d.get("N", 0)) if isinstance(d, dict) else 0
            return {1: "DeviceGray", 3: "DeviceRGB", 4: "DeviceCMYK"}.get(n, "?")
        if kind in ("CalRGB", "CalGray"):
            return "DeviceRGB" if kind == "CalRGB" else "DeviceGray"
    if isinstance(cs, str) and cs in ("DeviceGray", "DeviceRGB", "DeviceCMYK"):
        return str(cs)
    return "?"                                  # Separation, Indexed, Lab, Pattern...


def is_axis_rect(sub, tol=0.02):
    """Closed subpath of straight lines forming an axis-aligned rectangle."""
    if any(s[0] != "l" for s in sub["segs"]):
        return False
    pts = [sub["start"]] + [s[1] for s in sub["segs"]]
    if len(pts) == 5 and abs(pts[0][0] - pts[4][0]) < tol and abs(pts[0][1] - pts[4][1]) < tol:
        pts = pts[:4]
    if len(pts) != 4:
        return False
    for i in range(4):
        p, q = pts[i - 1], pts[i]
        if abs(p[0] - q[0]) > tol and abs(p[1] - q[1]) > tol:
            return False
    xs = sorted(p[0] for p in pts)
    ys = sorted(p[1] for p in pts)
    return xs[1] - xs[0] < tol and xs[3] - xs[2] < tol and ys[1] - ys[0] < tol \
        and ys[3] - ys[2] < tol


# ================================================================ decisions
class VectorPlan:
    """Result of strip_vectors/plan_layers: converted items and statistics."""

    def __init__(self, page, items, counts):
        self.page_rect = page.rect
        self.items = items
        self.converted = [it for it in items if it.convert]
        self.counts = counts
        self.layers = None        # plan_layers(): stacking layers, bottom to top
        self.fallback = False     # plan_layers() used the single-background model

    def __repr__(self):
        return f"VectorPlan({len(self.converted)} converted, kept: {self.counts})"

    def leftovers(self):
        """What is not a native shape, one entry per picture/image layer:
        dict(kind, reasons {why: count}, bbox)."""
        return [dict(kind=L.kind, reasons=L.reasons(), bbox=L.bbox)
                for L in self.layers or [] if L.kind != "shapes"]


def eligible(it):
    """Why a path cannot be a native shape (or None if it can)."""
    if it.empty:
        return "empty"
    if it.smask:
        return "soft mask"
    if it.blend:
        return "blend mode"
    if it.do_fill and it.fill_rgb is None:
        return "fill colour space"
    if it.do_stroke and it.stroke_rgb is None:
        return "stroke colour space"
    # clipping
    rect = None
    for c in it.clips:
        if c["rect"]:
            rect = c["bbox"] if rect is None else intersect(rect, c["bbox"])
            if rect is None:
                return "empty"
        elif not inside_clip(it.full, c):
            return "non-rectangular clip"
    it.cliprect = rect if rect is not None and not inside(it.full, rect, 0.01) else None
    if it.cliprect is not None and it.do_stroke and not solid_rect(it):
        # DrawingML cannot clip a stroke.  Cutting the centre line leaves up to
        # half a line width beyond the clip edge, so keep such strokes in the
        # background; a stroke whose centre line stays inside and only its
        # outer half-width reaches over the edge is accepted for thin lines.
        if not inside(it.geom, it.cliprect, 0.01):
            return "stroke crosses clip"
        if it.lw > MAX_SPILL_WIDTH:
            return "stroke crosses clip"
    if it.do_fill and not fill_rule_ok(it):
        return "fill rule"
    return None


def solid_rect(it):
    """Axis rectangle filled and stroked in one opaque colour, miter joins."""
    return (len(it.subpaths) == 1 and is_axis_rect(it.subpaths[0]) and it.do_fill
            and it.do_stroke and it.fill_rgb == it.stroke_rgb and it.ca >= 0.999
            and it.CA >= 0.999 and it.join == 0 and not any(v > 0 for v in it.dash[0]))


def inside_clip(b, clip):
    """bbox b entirely inside a (convex, single-subpath) clip path."""
    if len(clip["polys"]) != 1:
        return False
    poly = clip["polys"][0]
    if not inside(b, clip["bbox"]):
        return False
    if not is_convex(poly):
        return False
    return all(point_in_poly(p, poly) for p in ((b[0], b[1]), (b[2], b[1]), (b[0], b[3]),
                                                 (b[2], b[3])))


def is_convex(poly):
    sign = 0
    n = len(poly)
    for i in range(n):
        (ax, ay), (bx, by), (cx, cy) = poly[i - 2], poly[i - 1], poly[i]
        z = (bx - ax) * (cy - by) - (by - ay) * (cx - bx)
        if abs(z) > 1e-9:
            if sign and (z > 0) != (sign > 0):
                return False
            sign = z
    return True


def fill_rule_ok(it):
    """Make the fill render the same whatever rule PowerPoint applies.

    DrawingML has no fill rule.  With non-overlapping subpaths both rules
    agree; with properly nested subpaths they agree when orientations
    alternate with depth; we reverse subpaths to achieve that when the PDF
    rule says so.  Anything else is kept in the picture.
    """
    polys = it.polys
    n = len(polys)
    if n == 1:
        return True
    boxes = [bbox_of(p) for p in polys]
    depth = [0] * n
    container = [[] for _ in range(n)]
    for i in range(n):
        for j in range(n):
            if i != j and overlaps(boxes[i], boxes[j], 0):
                inner_in = all(point_in_poly(p, polys[j]) for p in polys[i][::max(1, len(polys[i]) // 8)])
                if inner_in and inside(boxes[i], boxes[j], 0):
                    container[i].append(j)
                elif not (inside(boxes[j], boxes[i], 0)):
                    return False                       # crossing subpaths
    for i in range(n):
        depth[i] = len(container[i])
    if not any(depth):
        return True
    areas = [signed_area(p) for p in polys]
    if it.evenodd:
        # fill = odd nesting; force alternating orientation so nonzero agrees
        it.reverse = [((areas[i] > 0) != (depth[i] % 2 == 0)) for i in range(n)]
        return True
    # nonzero: winding of the region just inside subpath i
    for i in range(n):
        w = sum(1 if areas[j] > 0 else -1 for j in container[i] + [i])
        if (w != 0) != (depth[i] % 2 == 0):
            return False
    return True


def repeated_paths(pages, min_share=0.5, min_pages=3):
    """Signatures of paths drawn identically on many pages (theme chrome).

    Pass the result to strip_vectors(..., repeated=...) so the logo, title-bar
    highlights and footline decoration stay in the background picture instead
    of becoming loose shapes on every slide.  Kept items (shadings, images)
    drawn at the same place on many pages are included too, as (kind, box):
    plan_layers() puts them in theme-chrome pictures.
    """
    pages = list(pages)
    count = {}
    for page in pages:
        _, items = interpret(page)
        for sig in {it.sig for it in items if it.sig is not None}:
            count[sig] = count.get(sig, 0) + 1
    need = max(min_pages, min_share * len(pages))
    return {sig for sig, c in count.items() if c >= need}


def needs_paint(it):
    """Shadings, shading-pattern fills and soft-masked paths: gradients.py."""
    return it.kind == "shading" or (it.kind == "path" and not it.empty and (
        it.fill_pat is not None or it.smask))


def native_paint(it, page):
    """Set it.pieces (regions + fills, see gradients.py) or return why the
    item stays in a picture.  A converted item's box shrinks to its pieces."""
    from . import gradients
    what = ("shading" if it.kind == "shading" else "soft mask" if it.smask
            else "pattern fill")
    r = page.rect
    try:
        pieces = gradients.analyse(it, page, (r.x0, r.y0, r.x1, r.y1))
    except gradients.Unsupported as e:
        return f"{what} ({e})"
    except (ValueError, TypeError, KeyError, IndexError, ZeroDivisionError, AttributeError) as e:
        return f"{what} (error: {type(e).__name__})"
    it.pieces = pieces
    box = None
    for region, _ in pieces:
        if not region.geom.is_empty:
            box = union(box, region.geom.bounds)
    if box is None:
        return "empty"
    it.bbox = intersect(it.bbox, box) or box
    return None


def _one_stream(page):
    """Merge a page's content streams into one (ops are addressed by offset)."""
    doc = page.parent
    xrefs = page.get_contents()
    if len(xrefs) > 1:
        doc.update_stream(xrefs[0], page.read_contents())
        page.set_contents(xrefs[0])


def _decide(items, repeated, under=None, page=None):
    """Mark convertible paths (it.convert) and give kept items a reason (it.why).

    under: None for the layered model (painting order is reproduced exactly,
    so nothing blocks a conversion), or a function (path, [kept items painted
    later]) -> bool for the single-background model, where a path painted
    under a kept item must stay in the background too.
    page: needed to convert shadings and soft masks (native_paint()).
    Returns {reason: count} for the kept items.
    """
    reasons = {}
    kept_after = []
    for it in reversed(items):
        paint = page is not None and needs_paint(it)
        if it.kind != "path" and not paint:
            why = it.kind
        elif it.sig in repeated:
            why = "repeated on many pages"
        else:
            it.reverse = None
            it.pieces = None
            why = native_paint(it, page) if paint else eligible(it)
            if why is None and under is not None and under(it, kept_after):
                why = "under background item"
        if why is None:
            it.convert = True
        else:
            it.convert = False
            it.why = why
            if why != "empty":
                kept_after.append(it)
            reasons[why] = reasons.get(why, 0) + 1
    return reasons


def strip_vectors(page, repeated=frozenset(), exact_overlap=True):
    """Analyse a text-free page, remove what becomes native shapes.

    The single-background model: native shapes all go above one picture of
    everything else (see plan_layers() for the layered model).  The page (and
    any form XObject holding converted paths, via private copies) is
    rewritten so that converted path-painting operators become `n`;
    rendering the page afterwards gives the background without them.
    `repeated`: signatures from repeated_paths(); those paths stay in the
    background.  exact_overlap: when a kept item's bounding box overlaps a
    candidate path, render the page with and without the kept item to see
    whether it really paints there (soft-mask shadows have loose boxes).
    Returns a VectorPlan for add_vector_shapes.
    """
    _one_stream(page)
    streams, items = interpret(page)
    fp = Footprints(page, streams) if exact_overlap else None

    def under(it, kept_after):
        return any(overlaps(it.bbox, b.bbox) and (fp is None or fp.touches(b, it.bbox))
                   for b in kept_after)

    reasons = _decide(items, repeated, under, page)
    rewrite(page, streams, [it for it in items if it.convert])
    return VectorPlan(page, items, reasons)


# ============================================================ stacking layers
BACKDROP_SHARE = 0.5      # a kept item covering this share of the page is a backdrop
MERGE_GAP = 0.5           # pt: kept items this close (and in one z-band) share a picture
TIGHTEN_AREA = 400        # pt^2: loose kept boxes larger than this are measured


class Layer:
    """One z-position of the slide: native shapes, a picture of kept items, or
    a raster image that becomes a native picture.  `items` in painting order."""

    def __init__(self, kind, chrome=False, backdrop=False):
        self.kind = kind          # "shapes" | "picture" | "image"
        self.items = []
        self.chrome = chrome      # only theme chrome (repeated on many pages)
        self.backdrop = backdrop  # holds a page-size item
        self.page = None          # page number of its isolated copy (isolate_layers)

    @property
    def bbox(self):
        box = None
        for it in self.items:
            box = union(box, it.box)
        return box

    def reasons(self):
        out = {}
        for it in self.items:
            out[it.why] = out.get(it.why, 0) + 1
        return out

    def __repr__(self):
        return f"Layer({self.kind}, {len(self.items)} items)"


def plan_layers(page, repeated=frozenset()):
    """The layered model: analyse a text-free page into stacking layers.

    Every painting operation is either converted to a native shape or kept.
    Kept items are grouped into pictures placed at their exact z-position
    among the native shapes, so a converted path is never blocked by a kept
    item painted later.  Raster images that PowerPoint can show as they are
    get their own "image" layer (see native_image()).

    The page itself is not modified (except that several content streams are
    merged into one).  Use isolate_layers() to get one page per picture layer.
    Pages with non-normal blend modes (which mix with whatever is below them)
    or unparsable operators fall back to the single-background model: one
    picture of all kept items at the bottom, and only paths that no kept item
    paints over are converted.  Returns a VectorPlan with .layers.
    """
    _one_stream(page)
    streams, items = interpret(page)
    fallback = any(it.kind == "unparsed" or getattr(it, "blend", False) for it in items)
    if fallback:
        fp = Footprints(page, streams)

        def under(it, kept_after):
            return any(overlaps(it.bbox, b.bbox) and fp.touches(b, it.bbox)
                       for b in kept_after)

        reasons = _decide(items, repeated, under, page)
        pic, shp = Layer("picture"), Layer("shapes")
        for it in items:
            it.box = it.bbox
            (shp if it.convert else pic).items.append(it)
        layers = [l for l in (pic, shp) if l.items]
    else:
        reasons = _decide(items, repeated, page=page)
        plan_bg = _page_fill(items, page.rect)
        doc, pno = page.parent, page.number
        _tighten(page, streams, items)
        page = doc[pno]                         # page objects go stale on page edits
        layers = build_layers(items, page.rect, repeated)
    plan = VectorPlan(page, items, reasons)
    plan.streams, plan.layers, plan.fallback = streams, layers, fallback
    plan.background = None if fallback else plan_bg
    plan.page_no, plan.doc = page.number, page.parent
    return plan


def _page_fill(items, rect):
    """The slide background colour, if the page starts with an opaque solid
    fill covering it (Beamer paints a white page first).  That fill, and
    anything before it, is taken out of the layers (marked .background)."""
    for i in range(len(items) - 1, -1, -1):
        it = items[i]
        if (it.kind == "path" and it.do_fill and not it.do_stroke and it.fill_rgb is not None
                and it.ca >= 0.999 and not it.smask and not it.blend
                and len(it.subpaths) == 1 and is_axis_rect(it.subpaths[0])
                and inside((rect.x0, rect.y0, rect.x1, rect.y1), it.bbox, 0.01)
                and eligible(it) is None):
            for o in items[:i + 1]:
                o.background, o.convert = True, False
                o.why = "slide background"
            return it.fill_rgb
    return None


def build_layers(items, page_rect, repeated=frozenset()):
    """Assign items (with .convert, .box) to layers, bottom to top.

    An item must lie above every earlier item it overlaps; items that do not
    overlap may be reordered freely.  Each item goes into the lowest layer of
    its kind that keeps this true (so the slide has few layers), and a kept
    item joins a picture only if it overlaps or touches the picture's box
    (so separate objects stay separate pictures).  Page-size backdrops and
    theme chrome get pictures of their own.
    """
    page_area = page_rect.width * page_rect.height
    layers = []
    for it in items:
        box = getattr(it, "box", None)
        if box is None or (it.kind == "path" and it.empty) or getattr(it, "background", False):
            continue
        h = -1
        for i in range(len(layers) - 1, -1, -1):
            if any(overlaps(box, o.box) for o in layers[i].items):
                h = i
                break
        if it.convert:
            kind = "shapes"
        elif getattr(it, "native", False):
            kind = "image"
        else:
            kind = "picture"
        area = (box[2] - box[0]) * (box[3] - box[1])
        backdrop = kind == "picture" and area >= BACKDROP_SHARE * page_area
        chrome = it.why == "repeated on many pages" or it.sig in repeated
        target = None
        for i in range(max(h, 0), len(layers)):
            L = layers[i]
            if L.kind != kind or kind == "image":
                continue
            if kind == "shapes":
                target = L
                break
            if L.chrome != chrome or L.backdrop != backdrop:
                continue
            if overlaps(grow(box, MERGE_GAP), L.bbox, 0):
                target = L
                break
        if target is None:
            target = Layer(kind, chrome=chrome, backdrop=backdrop)
            layers.insert(h + 1, target)
        target.items.append(it)
    return layers


def grow(b, d):
    return (b[0] - d, b[1] - d, b[2] + d, b[3] + d)


def _tighten(page, streams, items):
    """Give every item a box (.box) for overlap tests.

    Paths and images have exact boxes.  Shadings, forms and glyphs only know
    their clip's box (often the whole page), so those are rendered alone and
    measured.  An item that paints nothing gets box None.
    """
    loose = [it for it in items if not it.convert and not getattr(it, "background", False)
             and it.kind in
             ("shading", "form", "text", "text-path")
             and (it.bbox[2] - it.bbox[0]) * (it.bbox[3] - it.bbox[1]) > TIGHTEN_AREA]
    for it in items:
        it.box = None if (it.kind == "path" and it.empty) else it.bbox
        if it.convert:      # a shape drawn unclipped may reach half a line width further
            it.box = grow(it.bbox, it.ext)
        if it.kind == "image" and not it.convert:
            it.why = "raster image"
            reason = native_image(it, page.parent)
            it.native = reason is None
            if reason:
                it.why = f"raster image ({reason})"
    if not loose:
        return
    doc, pno = page.parent, page.number
    doc.fullcopy_page(pno)
    page, scratch = doc[pno], doc[-1]
    try:
        for it in loose:
            rewrite(page, streams, [o for o in items if o is not it], target=scratch)
            x0, y0, x1, y1 = it.bbox
            clip = (scratch.rect & (x0 - 1, y0 - 1, x1 + 1, y1 + 1))
            it.box = alpha_bbox(scratch, clip, Footprints.ZOOM)
    finally:
        doc.delete_page(scratch.number)


def alpha_bbox(page, clip=None, zoom=4):
    """Bounding box (pt) of what a page paints, from a transparent render."""
    import pymupdf
    from PIL import Image
    pm = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=True,
                         annots=False)
    if pm.width == 0 or pm.height == 0:
        return None
    im = Image.frombytes("RGBA", (pm.width, pm.height), pm.samples)
    b = im.getchannel("A").getbbox()
    if b is None:
        return None
    ox, oy = pm.x / zoom, pm.y / zoom
    return (ox + (b[0] - 1) / zoom, oy + (b[1] - 1) / zoom,
            ox + (b[2] + 1) / zoom, oy + (b[3] + 1) / zoom)


def isolate_layers(plan):
    """Append to the plan's document one page per picture layer, painting
    only that layer's items (everything else suppressed; graphics state,
    clips and soft masks intact), and set layer.page to its page number.
    Export those pages (svg.layer_pictures) to get the layers' pictures."""
    doc = plan.doc
    for L in plan.layers:
        if L.kind != "picture":
            continue
        mine = set(map(id, L.items))
        doc.fullcopy_page(plan.page_no)
        page, copy = doc[plan.page_no], doc[-1]
        rewrite(page, plan.streams, [it for it in plan.items if id(it) not in mine],
                target=copy)
        L.page = copy.number


def suppress_edit(stream, it):
    """(start, end, replacement) that keeps item `it` from painting."""
    _, _, s, e, os_ = stream.ops[it.op_index]
    if it.kind in ("path", "text-path"):
        return (s, e, b" n ")                   # a pending clip still applies
    if it.kind == "text":                       # invisible, but advances and clips
        tr = getattr(it, "tr", 0)
        return (os_, e, b" %d Tr " % (7 if tr >= 4 else 3) + stream.data[os_:e]
                + b" %d Tr " % tr)
    return (os_, e, b" ")                       # sh, Do, inline image


def rewrite(page, streams, items, target=None):
    """Keep `items` from painting: paths become `n`, other operators are
    removed (glyphs are made invisible).

    A form XObject that holds such items is copied (it may be used
    elsewhere), the copy is edited, and its caller is pointed at the copy
    under a new resource name.  Adding a name to a shared resource
    dictionary does not affect anybody else.  target: write the result into
    this page (a fullcopy_page() of `page`) instead of `page` itself.
    """
    doc = page.parent
    target = page if target is None else target
    edits = {}
    for it in items:
        edits.setdefault(it.stream, []).append(suppress_edit(streams[it.stream], it))
    need = set(edits)
    for sid in list(need):
        while sid:
            sid = streams[sid].parent
            need.add(sid)
    pending = {}                                # caller sid -> [(name, xref)]
    for sid in sorted(need, reverse=True):
        stream = streams[sid]
        data = apply_edits(stream.data, edits.get(sid, []))
        if sid == 0:
            doc.update_stream(target.get_contents()[0], data)
            new = target.xref
        else:
            new = doc.get_new_xref()
            doc.update_object(new, doc.xref_object(stream.xref, compressed=True))
            for key in ("Filter", "DecodeParms"):
                doc.xref_set_key(new, key, "null")
            doc.update_stream(new, data)
        for name, x in pending.get(sid, []):
            owner = stream.res.xref
            if sid and owner == stream.xref:
                owner = new                     # resources live in the form copy
            elif owner == page.xref:
                owner = target.xref
            set_xobject(doc, owner, name, x)
        if sid:
            name = f"PPTXv{new}"
            pending.setdefault(stream.parent, []).append((name, new))
            _, _, s, e, os_ = streams[stream.parent].ops[stream.call]
            edits.setdefault(stream.parent, []).append(
                (os_, e, f" /{name} Do ".encode()))


def apply_edits(data, edits):
    out, pos = [], 0
    for s, e, rep in sorted(edits):
        out += [data[pos:s], rep]
        pos = e
    out.append(data[pos:])
    return b"".join(out)


def suppressible(it):
    """Can rewrite() keep this item from painting?"""
    return it.kind in ("path", "text-path", "text", "shading", "image", "form")


# ============================================================== raster images
def native_image(it, doc):
    """None if image item `it` can be a plain PowerPoint picture with its own
    pixels (no skew, not cut by a clip, normal blending, no soft mask in the
    graphics state, not a stencil mask or colour-key mask), else the reason."""
    xo = it.xobj
    if it.smask:
        return "soft mask"
    if it.blend:
        return "blend mode"
    if xo.get("ImageMask") is True:
        return "stencil mask"
    if isinstance(xo.get("Mask"), list):
        return "colour-key mask"
    a, b, c, d = it.ctm[:4]
    if abs(a * c + b * d) > 1e-6 * max(a * a + b * b, c * c + d * d, 1e-12):
        return "skewed"
    corners = [apply(it.ctm, x, y) for x, y in ((0, 0), (1, 0), (0, 1), (1, 1))]
    full = bbox_of(corners)
    for cl in it.clips:
        if cl["rect"]:
            if not inside(full, cl["bbox"], 0.01):
                return "cropped by a clip"
        elif not inside_clip(full, cl):
            return "cropped by a clip"
    if xo.get("__xref__") is None:
        return "no image object"
    return None


def image_picture(it, doc):
    """(image bytes, extension, (cx, cy), (w, h), rotation deg clockwise, flipH)
    for a native image item, in PDF points of the page."""
    import pymupdf
    xref = it.xobj["__xref__"]
    info = doc.extract_image(xref) or {}
    smask = info.get("smask") or 0
    ext = info.get("ext")
    if ext in ("jpeg", "jpg", "png") and not smask and info.get("colorspace") in (1, 3) \
            and it.xobj.get("Mask") is None and it.xobj.get("Decode") is None:
        data, ext = info["image"], "jpg" if ext in ("jpeg", "jpg") else "png"
    else:
        pix = pymupdf.Pixmap(doc, xref)
        if pix.colorspace is None or pix.colorspace.n not in (1, 3):
            pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
        mask = smask or (it.xobj["Mask"].num if hasattr(it.xobj.get("Mask"), "num") else 0)
        if mask:
            m = pymupdf.Pixmap(doc, mask)
            if (m.width, m.height) != (pix.width, pix.height):
                raise ValueError("mask size differs from image")
            if pix.alpha:
                pix = pymupdf.Pixmap(pix, 0)
            pix = pymupdf.Pixmap(pix, m)
        data, ext = pix.tobytes("png"), "png"
    m = it.ctm
    p00, p10, p01 = apply(m, 0, 1), apply(m, 1, 1), apply(m, 0, 0)   # image top-left etc.
    ax, ay = p10[0] - p00[0], p10[1] - p00[1]          # along the image's rows
    bx, by = p01[0] - p00[0], p01[1] - p00[1]          # down its columns
    w, h = math.hypot(ax, ay), math.hypot(bx, by)
    flip = ax * by - ay * bx < 0
    rot = math.degrees(math.atan2(-ay, -ax) if flip else math.atan2(ay, ax)) % 360
    cx, cy = apply(m, 0.5, 0.5)
    return data, ext, (cx, cy), (w, h), rot, flip


def set_xobject(doc, owner, name, xref):
    """Add /name -> xref to the XObject resources of object `owner`, following
    indirect /Resources and /XObject dictionaries."""
    t, v = doc.xref_get_key(owner, "Resources")
    if t == "xref":
        owner, path = int(v.split()[0]), "XObject"
    else:
        path = "Resources/XObject"
    t, v = doc.xref_get_key(owner, path)
    if t == "xref":
        doc.xref_set_key(int(v.split()[0]), name, f"{xref} 0 R")
    else:
        doc.xref_set_key(owner, f"{path}/{name}", f"{xref} 0 R")


class Footprints:
    """Where a kept item really changes pixels (render with and without it).

    The stream holding the item is edited temporarily in the document and
    restored right after rendering.
    """

    ZOOM = 4                 # 288 dpi
    THRESHOLD = 2            # levels out of 255 that count as "paints here"

    def __init__(self, page, streams):
        import pymupdf
        self.pymupdf = pymupdf
        self.page = page
        self.doc = page.parent
        self.streams = streams
        self.cache = {}

    def _xref(self, sid):
        return self.page.get_contents()[0] if sid == 0 else self.streams[sid].xref

    def _render(self, clip):
        z = self.ZOOM
        pm = self.page.get_pixmap(matrix=self.pymupdf.Matrix(z, z), clip=clip, alpha=False)
        import numpy as np
        return np.frombuffer(pm.samples, dtype=np.uint8).reshape(pm.height, pm.width, pm.n)

    def mask(self, item):
        key = (item.stream, item.op_index)
        if key not in self.cache:
            import numpy as np
            x0, y0, x1, y1 = item.bbox
            clip = self.pymupdf.Rect(x0 - 1, y0 - 1, x1 + 1, y1 + 1) & self.page.rect
            stream = self.streams[item.stream]
            _, _, s, e, os_ = stream.ops[item.op_index]
            cut = (stream.data[:s] + b" n " + stream.data[e:] if item.kind == "path"
                   else stream.data[:os_] + b" " + stream.data[e:])
            xref = self._xref(item.stream)
            a = self._render(clip)
            self.doc.update_stream(xref, cut)
            try:
                b = self._render(clip)
            finally:
                self.doc.update_stream(xref, stream.data)
            m = None if a.shape != b.shape else (
                np.abs(a.astype(np.int16) - b).max(axis=2) > self.THRESHOLD)
            self.cache[key] = (clip, m)
        return self.cache[key]

    def touches(self, item, box):
        """Does kept `item` visibly paint inside bbox `box` (pt)?"""
        clip, m = self.mask(item)
        if m is None:
            return True
        z = self.ZOOM
        c0 = max(0, int((box[0] - clip.x0) * z) - 1)
        r0 = max(0, int((box[1] - clip.y0) * z) - 1)
        c1 = min(m.shape[1], int(math.ceil((box[2] - clip.x0) * z)) + 1)
        r1 = min(m.shape[0], int(math.ceil((box[3] - clip.y0) * z)) + 1)
        if c0 >= c1 or r0 >= r1:
            return False
        return bool(m[r0:r1, c0:c1].any())


def remaining_pdf(page):
    """A one-page PDF of what strip_vectors left on `page` (the background).

    Call after strip_vectors(page); the page itself is already modified in
    place, so rendering `page` directly works too.
    """
    import pymupdf
    out = pymupdf.open()
    out.insert_pdf(page.parent, from_page=page.number, to_page=page.number)
    return out


# ================================================================ DrawingML
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"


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
        c.append(E("a:alpha", {"val": int(round(max(0.0, alpha) * 100000))}))
    return c


def fill_el(rgb, alpha):
    if rgb is None:
        return E("a:noFill")
    return E("a:solidFill", None, color_el(rgb, alpha))


def line_el(it, k, stroke=True):
    if not stroke or it.stroke_rgb is None:
        return E("a:ln", None, E("a:noFill"))
    w = max(1, int(round(it.lw * k * EMU_PER_PT)))
    ln = E("a:ln", {"w": w, "cap": {0: "flat", 1: "rnd", 2: "sq"}.get(it.cap, "flat")})
    ln.append(fill_el(it.stroke_rgb, it.CA))
    arr = [v for v in it.dash[0]]
    if arr and any(v > 0 for v in arr):
        if len(arr) % 2:
            arr = arr * 2
        lw = max(it.lw, 1e-6)
        cd = E("a:custDash")
        for i in range(0, len(arr), 2):
            cd.append(E("a:ds", {"d": max(1, int(round(arr[i] / lw * 100000))),
                                 "sp": max(1, int(round(arr[i + 1] / lw * 100000)))}))
        ln.append(cd)
    else:
        ln.append(E("a:prstDash", {"val": "solid"}))
    if it.join == 1:
        ln.append(E("a:round"))
    elif it.join == 2:
        ln.append(E("a:bevel"))
    else:
        ln.append(E("a:miter", {"lim": int(round(max(it.miter, 1) * 100000))}))
    return ln


class Shape:
    """A native shape: geometry (preset or custom) + fill + line, in pt."""

    def __init__(self, item, kind, box, fill, stroke, geom=None, adj=None, line=None,
                 name=None):
        self.item, self.kind, self.box = item, kind, box
        self.fill, self.stroke = fill, stroke
        self.geom, self.adj, self.line = geom, adj, line
        self.name = name
        self.fill_xml = None        # fill element overriding the item's colour


def emu(v, k):
    return int(round(v * k * EMU_PER_PT))


def shape_xml(sh, k, sid):
    it = sh.item
    x0, y0, x1, y1 = sh.box
    off = (emu(x0, k), emu(y0, k))
    ext = (max(1, emu(x1, k) - off[0]), max(1, emu(y1, k) - off[1]))
    if sh.kind == "line":
        (ax, ay), (bx, by) = sh.line
        xf = {}
        if bx < ax - 1e-6:
            xf["flipH"] = 1
        if by < ay - 1e-6:
            xf["flipV"] = 1
        el = E("p:cxnSp", None,
               E("p:nvCxnSpPr", None, E("p:cNvPr", {"id": sid, "name": f"{sh.name} {sid}"}),
                 E("p:cNvCxnSpPr"), E("p:nvPr")))
        geom = E("a:prstGeom", {"prst": "line"}, E("a:avLst"))
    else:
        el = E("p:sp", None,
               E("p:nvSpPr", None, E("p:cNvPr", {"id": sid, "name": f"{sh.name} {sid}"}),
                 E("p:cNvSpPr"), E("p:nvPr")))
        xf = {}
        if sh.kind == "custom":
            geom = cust_geom(sh.geom, off, ext, k, sh.fill)
        else:
            av = E("a:avLst")
            if sh.adj is not None:
                av.append(E("a:gd", {"name": "adj", "fmla": f"val {sh.adj}"}))
            geom = E("a:prstGeom", {"prst": sh.kind}, av)
    sppr = E("p:spPr", None,
             E("a:xfrm", xf, E("a:off", {"x": off[0], "y": off[1]}),
               E("a:ext", {"cx": ext[0], "cy": ext[1]})),
             geom,
             sh.fill_xml if sh.fill_xml is not None
             else fill_el(it.fill_rgb if sh.fill else None, it.ca),
             line_el(it, k, sh.stroke))
    el.append(sppr)
    return el, (off[0], off[1], off[0] + ext[0], off[1] + ext[1])


def cust_geom(subs, off, ext, k, filled):
    """subs: list of (points-or-segments, closed). Coordinates in pt."""
    path = E("a:path", {"w": ext[0], "h": ext[1]})
    if not filled:
        path.set("fill", "none")

    def P_(p):
        return E("a:pt", {"x": emu(p[0], k) - off[0], "y": emu(p[1], k) - off[1]})

    for start, segs, closed in subs:
        path.append(E("a:moveTo", None, P_(start)))
        for s in segs:
            if s[0] == "l":
                path.append(E("a:lnTo", None, P_(s[1])))
            else:
                path.append(E("a:cubicBezTo", None, P_(s[1]), P_(s[2]), P_(s[3])))
        if closed:
            path.append(E("a:close"))
    return E("a:custGeom", None, E("a:avLst"), E("a:gdLst"), E("a:ahLst"), E("a:cxnLst"),
             E("a:rect", {"l": 0, "t": 0, "r": "r", "b": "b"}),
             E("a:pathLst", None, path))


def reversed_sub(sp):
    """Reverse a subpath (start, segs, closed)."""
    pts = [sp["start"]]
    for s in sp["segs"]:
        pts.append(s[-1])
    segs = []
    for i in range(len(sp["segs"]) - 1, -1, -1):
        s = sp["segs"][i]
        to = pts[i]
        segs.append(("l", to) if s[0] == "l" else ("c", s[2], s[1], to))
    return dict(start=pts[-1], segs=segs, closed=sp["closed"])


def recognise(it):
    """Preset geometry for simple single-subpath items, else None."""
    if len(it.subpaths) != 1:
        return None
    if it.do_stroke and any(v > 0 for v in it.dash[0]):
        return None             # a preset starts its outline elsewhere: dash phase
    sp = it.subpaths[0]
    if it.cliprect is not None:
        if is_axis_rect(sp) and it.do_fill:
            # a filled rectangle cut by the clip rectangle is still a rectangle
            if not it.do_stroke:
                return ("rect", intersect(it.geom, it.cliprect))
            # fill and stroke in one opaque colour with miter joins paint the
            # rectangle grown by half the line width (pgfplots heatmap cells)
            if solid_rect(it):
                e = it.lw / 2
                x0, y0, x1, y1 = it.geom
                return ("rect", intersect((x0 - e, y0 - e, x1 + e, y1 + e), it.cliprect))
        if not inside(it.geom, it.cliprect, 0.01):
            return None
        # Only the stroke's outer half-width crosses the clip edge: draw the
        # path unclipped (differs by at most half a line width at the edge).
        it.cliprect = None
    segs = sp["segs"]
    x0, y0, x1, y1 = it.geom
    w, h = x1 - x0, y1 - y0
    tol = 0.02 + 0.002 * max(w, h)
    if (sp["closed"] or (it.do_fill and not it.do_stroke)) and is_axis_rect(sp):
        return ("rect", None)
    if len(segs) == 1 and segs[0][0] == "l" and not sp["closed"] and not it.do_fill:
        return ("line", (sp["start"], segs[0][1]))
    if not sp["closed"] and it.do_stroke:
        return None
    curves = [s for s in segs if s[0] == "c"]
    lines = [s for s in segs if s[0] == "l"]
    pts = [sp["start"]] + [s[-1] for s in segs]
    if len(curves) == 4 and not [l for l in lines if
                                 math.dist(l[1], pts[pts.index(l[1]) - 1]) > tol]:
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        ends = {(round(p[0] - cx, 1), round(p[1] - cy, 1)) for p in pts}
        want = {(0.0, round(y0 - cy, 1)), (round(x1 - cx, 1), 0.0), (0.0, round(y1 - cy, 1)),
                (round(x0 - cx, 1), 0.0)}
        if ends == want or ends <= {(round(a, 1), round(b, 1)) for a, b in want} and len(ends) == 4:
            if ellipse_like(sp, (x0, y0, x1, y1), tol):
                return ("ellipse", None)
    if len(curves) == 4 and len(lines) in (3, 4):
        r = rounded_radius(sp, (x0, y0, x1, y1), tol)
        if r is not None:
            adj = int(round(min(50000, r / max(min(w, h), 1e-9) * 100000)))
            return ("roundRect", adj)
    return None


def ellipse_like(sp, box, tol):
    x0, y0, x1, y1 = box
    rx, ry = (x1 - x0) / 2, (y1 - y0) / 2
    cx, cy = x0 + rx, y0 + ry
    if rx < 1e-6 or ry < 1e-6:
        return False
    for p in flatten(sp, 8):
        d = ((p[0] - cx) / rx) ** 2 + ((p[1] - cy) / ry) ** 2
        if abs(d - 1) > 0.02:
            return False
    return True


def rounded_radius(sp, box, tol):
    x0, y0, x1, y1 = box
    cur = sp["start"]
    radii = []
    for s in sp["segs"]:
        if s[0] == "l":
            if abs(s[1][0] - cur[0]) > tol and abs(s[1][1] - cur[1]) > tol:
                return None
        else:
            dx, dy = abs(s[3][0] - cur[0]), abs(s[3][1] - cur[1])
            if abs(dx - dy) > tol:
                return None
            radii.append(dx)
            # the corner control point must be near a bbox corner direction
            for q in (cur, s[3]):
                if not (abs(q[0] - x0) < tol or abs(q[0] - x1) < tol
                        or abs(q[1] - y0) < tol or abs(q[1] - y1) < tol):
                    return None
        cur = s[-1]
    if not radii or max(radii) - min(radii) > tol:
        return None
    r = sum(radii) / len(radii)
    # check against the flattened outline of a true rounded rectangle
    for p in flatten(sp, 6):
        if not (x0 - tol <= p[0] <= x1 + tol and y0 - tol <= p[1] <= y1 + tol):
            return None
    return r


def split_disjoint(it):
    """Separate items for subpaths that are painted apart (e.g. bar charts).

    Only when every pair of subpaths is apart, including the stroke width, so
    painting them one by one gives the same pixels; dash patterns restart at
    each subpath in PDF anyway.
    """
    if len(it.subpaths) < 2 or len(it.subpaths) > 2000:
        return [it]
    e = it.lw / 2 * 1.5 if it.do_stroke else 0
    boxes = []
    for poly in it.polys:
        x0, y0, x1, y1 = bbox_of(poly)
        boxes.append((x0 - e, y0 - e, x1 + e, y1 + e))
    order = sorted(range(len(boxes)), key=lambda i: boxes[i][0])
    for a, i in enumerate(order):
        for j in order[a + 1:]:
            if boxes[j][0] >= boxes[i][2]:
                break
            if overlaps(boxes[i], boxes[j], 0):
                return [it]
    out = []
    for sp, poly in zip(it.subpaths, it.polys):
        c = copy.copy(it)
        c.subpaths, c.polys, c.reverse = [sp], [poly], None
        c.geom = bbox_of(poly)
        if it.cliprect is not None and inside(c.full_of(), it.cliprect, 0.01):
            c.cliprect = None
        out.append(c)
    return out


def shapes_for(it, gradients="native"):
    """Native shapes for one converted item (usually one)."""
    if getattr(it, "pieces", None) is not None:      # shading / soft mask
        from . import gradients as gr
        out = []
        for spec in gr.shape_specs(it.pieces, gradients):
            sh = Shape(it, spec.kind, spec.box, True, False, geom=spec.geom, name=spec.name)
            sh.fill_xml = spec.fill_xml
            out.append(sh)
        return out
    parts = split_disjoint(it)
    if len(parts) > 1:
        return [sh for p in parts for sh in shapes_for(p)]
    rec = recognise(it)
    name = "Freeform"
    if rec is not None:
        kind, extra = rec
        if kind == "line":
            return [Shape(it, "line", it.geom, False, True, line=extra, name="Line")]
        if kind == "rect" and extra is not None:          # clipped rectangle
            sh = Shape(it, "rect", extra, True, False, name="Rectangle")
            return [sh]
        return [Shape(it, kind, it.geom, it.do_fill, it.do_stroke, adj=extra,
                      name={"rect": "Rectangle", "roundRect": "Rounded Rectangle",
                            "ellipse": "Oval"}[kind])]
    out = []
    subs = []
    for i, sp in enumerate(it.subpaths):
        if getattr(it, "reverse", None) and it.reverse[i]:
            sp = reversed_sub(sp)
        subs.append(sp)
    if it.cliprect is None:
        geom = [(sp["start"], sp["segs"], sp["closed"]) for sp in subs]
        return [Shape(it, "custom", it.geom, it.do_fill, it.do_stroke, geom=geom, name=name)]
    r = it.cliprect
    if it.do_fill:
        geom = []
        for sp in subs:
            poly = clip_polygon(flatten(sp), r)
            if len(poly) >= 3:
                geom.append((poly[0], [("l", p) for p in poly[1:]], True))
        if geom:
            box = bbox_of([g[0] for g in geom] + [s[1] for g in geom for s in g[1]])
            out.append(Shape(it, "custom", box, True, False, geom=geom, name=name))
    if it.do_stroke:
        geom = []
        for sp in subs:
            pts = flatten(sp)
            if sp["closed"]:
                pts = pts + [pts[0]]
            for piece in clip_polyline(pts, r):
                geom.append((piece[0], [("l", p) for p in piece[1:]], False))
        if geom:
            box = bbox_of([g[0] for g in geom] + [s[1] for g in geom for s in g[1]])
            out.append(Shape(it, "custom", box, False, True, geom=geom, name=name))
    return out


def add_vector_shapes(slide, plan, k, after=None, group=True, items=None, gradients="native"):
    """Add the plan's shapes to the slide, directly above `after`.

    k: slide points per PDF point.  `after` is the background picture's
    shape (default: the shape named "Slide graphics", else the back of the
    z-order).  items: the converted items to add (default: all of the
    plan's).  Shapes keep PDF painting order; shapes whose bounding boxes
    touch (within CLUSTER_GAP pt) form one group, so a whole diagram or plot
    moves as one.  gradients: see insert_shapes().
    Returns the number of native shapes added.
    """
    tree = slide.shapes._spTree
    if after is None:
        after = next((s for s in slide.shapes if s.name == "Slide graphics"), None)
    anchor = after._element if after is not None else tree[1]   # after grpSpPr
    return insert_shapes(tree, anchor, plan.converted if items is None else items, k,
                         group, gradients=gradients)[0]


def insert_shapes(tree, anchor, items, k, group=True, gnum=None, gradients="native"):
    """Insert native shapes for converted `items` into the slide's shape tree
    `tree`, right after element `anchor`, in painting order.  gnum: a
    one-element list numbering the "Graphic N" groups across calls.
    gradients: "native" (axial shadings as <a:gradFill> where exact) or
    "bands" (every shading as solid bands; see gradients.py).  A shading or
    soft shadow drawn as several shapes forms a group of its own.
    Returns (shapes added, last element inserted or anchor)."""
    ids = [int(v) for v in tree.xpath(".//p:cNvPr/@id")] or [1]
    next_id = [max(ids) + 1]
    gnum = [0] if gnum is None else gnum

    def new_id():
        next_id[0] += 1
        return next_id[0] - 1

    shapes = [shapes_for(it, gradients) for it in items]
    # clusters by bbox proximity (union-find)
    n = len(items)
    parent = list(range(n))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    boxes = [it.bbox for it in items]
    order = sorted(range(n), key=lambda i: boxes[i][0])
    for a_i, i in enumerate(order):               # sweep on x
        bi = boxes[i]
        for j in order[a_i + 1:]:
            bj = boxes[j]
            if bj[0] > bi[2] + CLUSTER_GAP:
                break
            if bj[1] <= bi[3] + CLUSTER_GAP and bi[1] <= bj[3] + CLUSTER_GAP:
                parent[find(i)] = find(j)
    clusters = {}
    for i in range(n):
        clusters.setdefault(find(i), []).append(i)
    count = 0
    pos = anchor
    for root in sorted(clusters, key=lambda r: min(clusters[r])):
        members = sorted(clusters[root])
        els = []
        a = 0
        while a < len(members):
            run = arrow_run(items, members, a) if group else 1
            part = []
            for i in members[a:a + run]:
                own = [shape_xml(sh, k, new_id()) for sh in shapes[i]]
                count += len(own)
                if len(own) > 1 and getattr(items[i], "pieces", None):
                    own = [(group_el(own, new_id(), shapes[i][0].name), group_box(own))]
                part += own
            if run > 1 and len(part) > 1:
                g = group_el(part, new_id(), "Arrow")
                els.append((g, group_box(part)))
            else:
                els.extend(part)
            a += run
        if not els:
            continue
        if group and len(els) > 1:
            gnum[0] += 1
            g = group_el(els, new_id(), f"Graphic {gnum[0]}")
            pos.addnext(g)
            pos = g
        else:
            for el, _ in els:
                pos.addnext(el)
                pos = el
    return count, pos


def arrow_run(items, members, a):
    """1 + number of arrow tips painted right after an open line at members[a].

    TikZ draws an arrow as the (shortened) line followed by one filled path
    per tip; grouping them lets the arrow move as one.  The tips stay exact
    filled shapes rather than PowerPoint line ends, whose shapes and sizes
    differ from TikZ's.
    """
    line = items[members[a]]
    if (line.kind != "path" or getattr(line, "pieces", None) is not None
            or len(line.subpaths) != 1 or line.subpaths[0]["closed"] or not line.do_stroke
            or line.do_fill):
        return 1
    sp = line.subpaths[0]
    ends = [sp["start"], sp["segs"][-1][-1]]
    run = 1
    for b in members[a + 1:a + 3]:
        if b != members[a] + run:
            break
        tip = items[b]
        if tip.kind != "path" or getattr(tip, "pieces", None) is not None:
            break
        x0, y0, x1, y1 = tip.geom
        size = max(x1 - x0, y1 - y0)
        colour = tip.fill_rgb if tip.do_fill else tip.stroke_rgb
        if (len(tip.subpaths) != 1 or size > max(8.0, 12 * line.lw)
                or colour != line.stroke_rgb):
            break
        reach = 2 * line.lw + 0.5
        if not any(x0 - reach <= ex <= x1 + reach and y0 - reach <= ey <= y1 + reach
                   for ex, ey in ends):
            break
        run += 1
    return run


def group_box(els):
    box = None
    for _, b in els:
        box = union(box, b)
    return box


def group_el(els, gid, name):
    x0, y0, x1, y1 = group_box(els)
    g = E("p:grpSp", None,
          E("p:nvGrpSpPr", None, E("p:cNvPr", {"id": gid, "name": name}),
            E("p:cNvGrpSpPr"), E("p:nvPr")),
          E("p:grpSpPr", None,
            E("a:xfrm", None, E("a:off", {"x": x0, "y": y0}),
              E("a:ext", {"cx": x1 - x0, "cy": y1 - y0}),
              E("a:chOff", {"x": x0, "y": y0}),
              E("a:chExt", {"cx": x1 - x0, "cy": y1 - y0}))))
    for el, _ in els:
        g.append(el)
    return g
