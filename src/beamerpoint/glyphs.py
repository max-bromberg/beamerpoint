"""Text drawn as exact glyph outlines, as native PowerPoint freeform shapes.

Used for text that must stay geometric rather than editable: TeX's display
math operators (CMEX sums, integrals, radicals, big delimiters) and, with
text="vector", every glyph on the page. Outlines come from MuPDF, which
writes each glyph as an SVG <path> in font units plus a <use> with the
glyph's transform; the outline is mapped into page points exactly (cubic
and quadratic Béziers are kept as curves, quadratics raised to cubics).

    runs = glyph_runs(page)                 # page should hold only the text to convert
    add_glyph_shapes(slide, runs, k)        # one freeform per run of same-colour glyphs

Glyph outlines are wound for the nonzero rule with holes in the opposite
direction, so they fill the same under even-odd, which is how PowerPoint
fills a multi-contour freeform.
"""
import re

import pymupdf
from lxml import etree

from .shapes import E, EMU_PER_PT, fill_el

SVG = "{http://www.w3.org/2000/svg}"
XLINK = "{http://www.w3.org/1999/xlink}href"


# ------------------------------------------------------------ SVG parsing
def parse_matrix(s):
    m = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]
    for name, args in re.findall(r"(\w+)\s*\(([^)]*)\)", s or ""):
        v = [float(x) for x in re.split(r"[\s,]+", args.strip()) if x]
        if name == "matrix":
            t = v
        elif name == "translate":
            t = [1, 0, 0, 1, v[0], v[1] if len(v) > 1 else 0]
        elif name == "scale":
            t = [v[0], 0, 0, v[1] if len(v) > 1 else v[0], 0, 0]
        else:
            raise ValueError(f"unsupported transform {name}")
        m = mul(t, m)
    return m


def mul(a, b):
    """a then b (row-vector convention, as in PDF)."""
    return [a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
            a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
            a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]]


def apply(m, x, y):
    return (x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5])


TOKEN = re.compile(r"[MmLlHhVvCcSsQqTtZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")


def parse_path(d):
    """SVG path data -> list of (start, segments, closed); segments are
    ('l', p) or ('c', p1, p2, p3), absolute coordinates."""
    toks = TOKEN.findall(d)
    subs, segs, start, cur, cmd = [], None, None, (0.0, 0.0), None
    last_ctrl = None
    i = 0

    def num():
        nonlocal i
        v = float(toks[i])
        i += 1
        return v

    def finish(closed):
        nonlocal segs
        if segs is not None and (segs or closed):
            subs.append((start, segs, closed))
        segs = None

    while i < len(toks):
        if re.match(r"[A-Za-z]", toks[i]):
            cmd = toks[i]
            i += 1
            if cmd in "Zz":
                finish(True)
                cur = start
                last_ctrl = None
                continue
        rel = cmd.islower()
        c = cmd.upper()
        ox, oy = cur if rel else (0.0, 0.0)
        if c == "M":
            finish(False)
            cur = (ox + num(), oy + num())
            start, segs = cur, []
            cmd = "l" if rel else "L"            # implicit lineto after moveto
            last_ctrl = None
        elif c == "L":
            cur = (ox + num(), oy + num())
            segs.append(("l", cur))
            last_ctrl = None
        elif c == "H":
            cur = ((ox if rel else 0) + num(), cur[1])
            segs.append(("l", cur))
            last_ctrl = None
        elif c == "V":
            cur = (cur[0], (oy if rel else 0) + num())
            segs.append(("l", cur))
            last_ctrl = None
        elif c == "C":
            p1 = (ox + num(), oy + num())
            p2 = (ox + num(), oy + num())
            p3 = (ox + num(), oy + num())
            segs.append(("c", p1, p2, p3))
            cur, last_ctrl = p3, p2
        elif c == "S":
            p1 = (2 * cur[0] - last_ctrl[0], 2 * cur[1] - last_ctrl[1]) if last_ctrl else cur
            p2 = (ox + num(), oy + num())
            p3 = (ox + num(), oy + num())
            segs.append(("c", p1, p2, p3))
            cur, last_ctrl = p3, p2
        elif c in "QT":
            if c == "Q":
                q = (ox + num(), oy + num())
            else:
                q = (2 * cur[0] - last_ctrl[0], 2 * cur[1] - last_ctrl[1]) if last_ctrl else cur
            p3 = (ox + num(), oy + num())
            p1 = (cur[0] + 2 / 3 * (q[0] - cur[0]), cur[1] + 2 / 3 * (q[1] - cur[1]))
            p2 = (p3[0] + 2 / 3 * (q[0] - p3[0]), p3[1] + 2 / 3 * (q[1] - p3[1]))
            segs.append(("c", p1, p2, p3))
            cur, last_ctrl = p3, q
        else:
            raise ValueError(f"unsupported path command {cmd}")
    finish(False)
    return subs


def color(s):
    s = (s or "#000000").strip()
    if s.startswith("#") and len(s) == 7:
        return tuple(int(s[i:i + 2], 16) / 255 for i in (1, 3, 5))
    if s.startswith("#") and len(s) == 4:
        return tuple(int(c * 2, 16) / 255 for c in s[1:])
    m = re.match(r"rgb\(([^)]*)\)", s)
    if m:
        return tuple(float(v.strip().rstrip("%")) / (100 if "%" in v else 255)
                     for v in m.group(1).split(","))
    return (0.0, 0.0, 0.0)


# ------------------------------------------------------------- extraction
def text_only(page):
    """A one-page copy holding only the page's text (no paths, no images)."""
    doc = pymupdf.open()
    doc.insert_pdf(page.parent, from_page=page.number, to_page=page.number)
    p = doc[0]
    p.add_redact_annot(p.rect)
    p.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_REMOVE,
                       graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED,
                       text=pymupdf.PDF_REDACT_TEXT_NONE)
    return doc


def glyph_runs(page):
    """Glyph outlines of all text on `page`, in page points, grouped into runs.

    Returns a list of dicts: subs (path subpaths), rgb, alpha, text, bbox.
    A run is a sequence of consecutive glyphs with the same colour and
    opacity; it becomes one freeform shape.
    """
    doc = text_only(page)
    root = etree.fromstring(doc[0].get_svg_image(text_as_path=True).encode())
    defs = {el.get("id"): el.get("d") for el in root.iter(SVG + "path") if el.get("id")}
    parsed = {}
    runs = []
    for use in root.iter(SVG + "use"):
        ref = (use.get(XLINK) or use.get("href") or "").lstrip("#")
        if ref not in defs:
            continue
        m = parse_matrix(use.get("transform"))
        rgb, alpha = color(use.get("fill")), float(use.get("fill-opacity", 1))
        for anc in use.iterancestors():                 # <g transform/fill/opacity>
            if anc.tag == SVG + "svg":
                break
            m = mul(m, parse_matrix(anc.get("transform")))
            if use.get("fill") is None and anc.get("fill"):
                rgb = color(anc.get("fill"))
            alpha *= float(anc.get("fill-opacity", 1)) * float(anc.get("opacity", 1))
        if ref not in parsed:
            parsed[ref] = parse_path(defs[ref])
        subs = []
        for start, segs, closed in parsed[ref]:
            subs.append((apply(m, *start),
                         [(s[0],) + tuple(apply(m, *p) for p in s[1:]) for s in segs],
                         closed))
        if not subs:
            continue
        pts = [p for st, sg, _ in subs for p in (st,) + tuple(q for s in sg for q in s[1:])]
        box = (min(p[0] for p in pts), min(p[1] for p in pts),
               max(p[0] for p in pts), max(p[1] for p in pts))
        ch = use.get("data-text", "")
        last = runs[-1] if runs else None
        if last and last["rgb"] == rgb and last["alpha"] == alpha \
                and abs(box[3] - last["bbox"][3]) < 0.6 * max(1.0, box[3] - box[1]) \
                and box[0] - last["bbox"][2] < (box[3] - box[1]):
            last["subs"] += subs
            last["text"] += ch
            lb = last["bbox"]
            last["bbox"] = (min(lb[0], box[0]), min(lb[1], box[1]),
                            max(lb[2], box[2]), max(lb[3], box[3]))
        else:
            runs.append(dict(subs=subs, rgb=rgb, alpha=alpha, text=ch, bbox=box))
    return runs


# ---------------------------------------------------------------- emission
def _shape(run, k, sid):
    emu = lambda v: int(round(v * k * EMU_PER_PT))
    x0, y0, x1, y1 = run["bbox"]
    off = (emu(x0), emu(y0))
    ext = (max(1, emu(x1) - off[0]), max(1, emu(y1) - off[1]))
    path = E("a:path", {"w": ext[0], "h": ext[1]})

    def P(p):
        return E("a:pt", {"x": emu(p[0]) - off[0], "y": emu(p[1]) - off[1]})

    for start, segs, closed in run["subs"]:
        path.append(E("a:moveTo", None, P(start)))
        for s in segs:
            if s[0] == "l":
                path.append(E("a:lnTo", None, P(s[1])))
            else:
                path.append(E("a:cubicBezTo", None, P(s[1]), P(s[2]), P(s[3])))
        if closed:
            path.append(E("a:close"))
    geom = E("a:custGeom", None, E("a:avLst"), E("a:gdLst"), E("a:ahLst"), E("a:cxnLst"),
             E("a:rect", {"l": 0, "t": 0, "r": "r", "b": "b"}), E("a:pathLst", None, path))
    label = run["text"].strip() or "glyphs"
    sp = E("p:sp", None,
           E("p:nvSpPr", None,
             E("p:cNvPr", {"id": sid, "name": f"Glyphs {label[:30]}", "descr": label}),
             E("p:cNvSpPr"), E("p:nvPr")),
           E("p:spPr", None,
             E("a:xfrm", None, E("a:off", {"x": off[0], "y": off[1]}),
               E("a:ext", {"cx": ext[0], "cy": ext[1]})),
             geom, fill_el(run["rgb"], run["alpha"]), E("a:ln", None, E("a:noFill"))))
    return sp


def add_glyph_shapes(slide, runs, k, before=None):
    """Add one freeform per run; insert before element `before` (keeps
    z-order below text boxes and hotspots), else append. Returns count."""
    tree = slide.shapes._spTree
    ids = [int(e.get("id")) for e in tree.iter() if e.tag.endswith("}cNvPr") and e.get("id")]
    nid = max(ids + [1]) + 1
    for run in runs:
        el = _shape(run, k, nid)
        nid += 1
        if before is not None:
            before.addprevious(el)
        else:
            tree.append(el)
    return len(runs)
