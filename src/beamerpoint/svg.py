"""PDF page -> PowerPoint-safe SVG, with shadings as exact vector gradients.

    page_to_svg(pdf, page_index, **options) -> bytes
    pages_to_svg(pdf, pages=None, workers=None, **options) -> list[bytes]
    layer_pictures(pdf, pages, zoom=3, ...) -> list[(rect, svg, png) | None]
    crop_svg(svg, rect) -> bytes

`layer_pictures` is for pages that paint only part of a slide (the stacking
layers of shapes.isolate_layers): each page becomes an SVG and an RGBA PNG
fallback, both cropped to the area the page actually paints.

`pdf` is a path, the PDF as bytes, or an open pymupdf.Document.

How it works
------------
MuPDF's SVG writer (page.get_svg_image) is exact for paths, clips, strokes,
glyph outlines and images, but rasterises every shading into a small image
and writes soft masks as SVG <mask>.  So before MuPDF sees the page, the
content streams are rewritten by a small PDF content interpreter that tracks
the CTM, the graphics-state stack, form XObjects, soft masks and pattern
colours:

* Each `sh` operator (and each fill with a shading pattern) whose shading is
  axial or radial (types 2/3) with sampled, exponential or stitching
  functions (types 0/2/3) is replaced by a fill of exactly the area the
  shading paints (respecting /Extend), in a unique "marker" colour.  In
  MuPDF's SVG that fill is a <path> inside the right clip; the marker colour
  is then replaced by an SVG <linearGradient>/<radialGradient> in the
  shading's own coordinate space (gradientUnits="userSpaceOnUse").  Stops
  are sampled from the PDF function, including exact breakpoints, and
  thinned: a stop is dropped when it is a linear interpolation of the kept
  neighbours within 0.5/255 per channel.  For functions that are piecewise
  linear (all of TikZ/pgf/Beamer) the result is exact.  Radial shadings with
  nested circles (any r0, focal point inside the outer circle) map exactly
  onto an SVG 1.1 focal gradient; other radial geometry is rasterised.
* Everything painted under a soft mask (TikZ fadings, drop shadows), and the
  few things SVG cannot express safely (other shading types, PostScript
  functions, tiling patterns, stencil image masks), is cut out as a "raster
  island": a maximal run of such paint operations is rendered alone by MuPDF
  at `dpi` (default 300) with a transparent background, cropped to its
  visible bounding box and placed as an RGBA PNG <image> at the exact spot in
  the drawing order.  No <mask>, no <filter>, no full-page images.  With
  masks="vector" soft masks are kept as MuPDF's luminance <mask> elements
  instead (their shadings also become gradients).
* The SVG is then compacted: clip paths deduplicated and moved into <defs>,
  gradients deduplicated, path coordinates rounded so the error stays below
  ~0.0005 pt after transforms, empty or attribute-less groups flattened.

Needs: pymupdf, lxml, pillow.
CLI:   python -m beamerpoint.svg in.pdf outdir [--pages 1,5-7] [--masks raster|vector] [--dpi 300]
"""
import argparse
import base64
import io
import math
import os
import re
import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import pymupdf
from lxml import etree
from PIL import Image

SVG = "http://www.w3.org/2000/svg"
XLINK = "http://www.w3.org/1999/xlink"
NSMAP = {None: SVG, "xlink": XLINK}
TOL = 0.5                          # stop thinning tolerance, in 1/255 units
SAMPLES = 512                      # function samples per shading
PREFIX = "P2S"                     # prefix of resource names we add


class Unsupported(Exception):
    """Something we do not convert to vector; it becomes a raster island."""


# =============================================================== PDF objects
class Name(str):
    pass


class Ref:
    __slots__ = ("num",)

    def __init__(self, num):
        self.num = num

    def __repr__(self):
        return f"Ref({self.num})"


class PDFDict(dict):
    xref = 0                        # set when the dict is a stream's dictionary


_WS = b"\x00\t\n\x0c\r "
_TOKEN = re.compile(rb"""
    (?P<ws>[\x00\t\n\x0c\r ]+|%[^\r\n]*)
  | (?P<dl><<|>>|\[|\]|\{|\})
  | (?P<hex><[0-9A-Fa-f\x00\t\n\x0c\r ]*>)
  | (?P<name>/[^\x00\t\n\x0c\r ()<>\[\]{}/%]*)
  | (?P<reg>[^\x00\t\n\x0c\r ()<>\[\]{}/%]+)
  | (?P<str>\()
""", re.X)
_NUM = re.compile(rb"[+-]?(?:\d+\.?\d*|\.\d+)$")


def _string_end(data, pos):
    """Index just past the literal string starting with '(' at pos."""
    depth, i, n = 0, pos, len(data)
    while i < n:
        ch = data[i]
        if ch == 0x5C:              # backslash
            i += 2
            continue
        if ch == 0x28:
            depth += 1
        elif ch == 0x29:
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1
    return n


def _tokens(data, pos=0):
    """Yield (kind, start, end); kinds: dl hex name reg str."""
    n = len(data)
    match = _TOKEN.match
    while pos < n:
        m = match(data, pos)
        if m is None:               # stray byte (e.g. ')'): skip it
            pos += 1
            continue
        kind = m.lastgroup
        if kind == "ws":
            pos = m.end()
            continue
        if kind == "str":
            end = _string_end(data, pos)
            yield "str", pos, end
            pos = end
            continue
        yield kind, pos, m.end()
        pos = m.end()


def _decode_name(raw):
    s = raw[1:]
    if b"#" in s:
        s = re.sub(rb"#([0-9A-Fa-f]{2})", lambda m: bytes([int(m.group(1), 16)]), s)
    return Name(s.decode("latin-1"))


def _number(raw):
    try:
        if b"." in raw:
            return float(raw)
        return int(raw)
    except ValueError:
        try:
            return float(raw.replace(b"--", b"-"))
        except ValueError:
            return 0


def _unescape(raw):
    """Literal string bytes (with parens) -> bytes."""
    s, out, i = raw[1:-1], bytearray(), 0
    esc = {ord("n"): 10, ord("r"): 13, ord("t"): 9, ord("b"): 8, ord("f"): 12}
    while i < len(s):
        c = s[i]
        if c == 0x5C and i + 1 < len(s):
            d = s[i + 1]
            if d in esc:
                out.append(esc[d]); i += 2
            elif 0x30 <= d <= 0x37:
                j = i + 1
                while j < len(s) and j < i + 4 and 0x30 <= s[j] <= 0x37:
                    j += 1
                out.append(int(s[i + 1:j], 8) & 255); i = j
            elif d in (10, 13):
                i += 2 + (d == 13 and i + 2 < len(s) and s[i + 2] == 10)
            else:
                out.append(d); i += 2
        else:
            out.append(c); i += 1
    return bytes(out)


def parse_object(data):
    """Parse PDF object text (bytes or str) into Python objects."""
    if isinstance(data, str):
        data = data.encode("latin-1")
    toks = list(_tokens(data))
    pos = 0

    def value():
        nonlocal pos
        kind, s, e = toks[pos]
        pos += 1
        raw = data[s:e]
        if kind == "dl":
            if raw == b"<<":
                d = PDFDict()
                while pos < len(toks) and data[toks[pos][1]:toks[pos][2]] != b">>":
                    k = value()
                    d[str(k)] = value() if pos < len(toks) else None
                pos += 1
                return d
            if raw == b"[" or raw == b"{":
                close = b"]" if raw == b"[" else b"}"
                lst = []
                while pos < len(toks) and data[toks[pos][1]:toks[pos][2]] != close:
                    lst.append(value())
                pos += 1
                return lst
            return None
        if kind == "name":
            return _decode_name(raw)
        if kind == "hex":
            h = re.sub(rb"[^0-9A-Fa-f]", b"", raw)
            return bytes.fromhex((h + b"0" * (len(h) % 2)).decode())
        if kind == "str":
            return _unescape(raw)
        # regular token
        if _NUM.match(raw):
            # "n g R" reference?
            if (pos + 1 < len(toks) and toks[pos][0] == "reg" and toks[pos + 1][0] == "reg"
                    and data[toks[pos + 1][1]:toks[pos + 1][2]] == b"R"
                    and _NUM.match(data[toks[pos][1]:toks[pos][2]])):
                pos += 2
                return Ref(int(raw))
            return _number(raw)
        if raw == b"true":
            return True
        if raw == b"false":
            return False
        if raw == b"null":
            return None
        return Name(raw.decode("latin-1"))   # stray keyword

    return value() if toks else None


def _fmt_num(v):
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, int):
        return str(v)
    s = f"{v:.6f}".rstrip("0").rstrip(".")
    return s if s not in ("", "-0", "-") else "0"


_NAME_OK = re.compile(r"[!-~]")


def serialize(obj):
    if isinstance(obj, Name):
        return "/" + "".join(c if (_NAME_OK.match(c) and c not in "()<>[]{}/%#")
                             else "#%02X" % ord(c) for c in obj)
    if isinstance(obj, Ref):
        return f"{obj.num} 0 R"
    if isinstance(obj, dict):
        return "<<" + "".join(f"/{k} {serialize(v)}" for k, v in obj.items()) + ">>"
    if isinstance(obj, list):
        return "[" + " ".join(serialize(v) for v in obj) + "]"
    if obj is None:
        return "null"
    if isinstance(obj, (bytes, bytearray)):
        return "<" + bytes(obj).hex() + ">"
    if isinstance(obj, str):
        return "/" + obj
    return _fmt_num(obj)


# ============================================================ content streams
_PATH_OPS = {b"m", b"l", b"c", b"v", b"y", b"h", b"re"}
_PAINT_OPS = {b"S", b"s", b"f", b"F", b"f*", b"B", b"B*", b"b", b"b*", b"n"}
_FILL_OPS = {b"f", b"F", b"f*", b"B", b"B*", b"b", b"b*"}
_STROKE_OPS = {b"S", b"s", b"B", b"B*", b"b", b"b*"}
_TEXT_SHOW = {b"Tj", b"TJ", b"'", b'"'}


def parse_content(data):
    """Content stream -> list of (op, operands, raw).  operands are raw bytes."""
    ops, operands, stack = [], [], []
    op_start = None
    it = _tokens(data)
    for kind, s, e in it:
        if op_start is None:
            op_start = s
        if kind == "dl":
            tok = data[s:e]
            if tok in (b"[", b"<<", b"{"):
                stack.append(s)
            elif stack:
                start = stack.pop()
                if not stack:
                    operands.append(data[start:e])
            continue
        if stack:
            continue
        if kind != "reg":
            operands.append(data[s:e])
            continue
        tok = data[s:e]
        if _NUM.match(tok) or tok in (b"true", b"false", b"null"):
            operands.append(tok)
            continue
        if tok == b"BI":
            # inline image: BI <dict> ID <data> EI
            idm = re.compile(rb"[\x00\t\n\x0c\r ]ID[\x00\t\n\x0c\r ]").search(data, e)
            if idm is None:
                break
            dstart = idm.end()
            eim = re.compile(rb"[\x00\t\n\x0c\r ]EI(?=[\x00\t\n\x0c\r ]|$)").search(data, dstart)
            end = eim.end() if eim else len(data)
            ops.append((b"BI", [data[e:idm.start()]], data[op_start:end]))
            operands, op_start = [], None
            it = _tokens(data, end)
            continue
        ops.append((tok, operands, data[op_start:e]))
        operands, op_start = [], None
    return ops


# ================================================================== geometry
def mmul(m, n):
    a, b, c, d, e, f = m
    A, B, C, D, E, F = n
    return (a * A + b * C, a * B + b * D, c * A + d * C, c * B + d * D,
            e * A + f * C + E, e * B + f * D + F)


def minv(m):
    a, b, c, d, e, f = m
    det = a * d - b * c
    if abs(det) < 1e-300:
        raise ZeroDivisionError
    ia, ib, ic, id_ = d / det, -b / det, -c / det, a / det
    return (ia, ib, ic, id_, -(e * ia + f * ic), -(e * ib + f * id_))


def mapply(m, x, y):
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


IDENT = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _circle(cx, cy, r):
    k = 0.5522847498 * r
    return (f"{cx + r:.4f} {cy:.4f} m "
            f"{cx + r:.4f} {cy + k:.4f} {cx + k:.4f} {cy + r:.4f} {cx:.4f} {cy + r:.4f} c "
            f"{cx - k:.4f} {cy + r:.4f} {cx - r:.4f} {cy + k:.4f} {cx - r:.4f} {cy:.4f} c "
            f"{cx - r:.4f} {cy - k:.4f} {cx - k:.4f} {cy - r:.4f} {cx:.4f} {cy - r:.4f} c "
            f"{cx + k:.4f} {cy - r:.4f} {cx + r:.4f} {cy - k:.4f} {cx + r:.4f} {cy:.4f} c h")


def _poly(pts):
    s = f"{pts[0][0]:.4f} {pts[0][1]:.4f} m "
    s += " ".join(f"{x:.4f} {y:.4f} l" for x, y in pts[1:])
    return s + " h"


# ============================================================ shading model
class Shading:
    """An axial/radial shading converted to an SVG gradient description."""

    def __init__(self, ctx, sh, res, bbox_ok=False):
        self.ctx = ctx
        st = sh.get("ShadingType")
        if st not in (2, 3):
            raise Unsupported(f"ShadingType {st}")
        if "BBox" in sh and not bbox_ok:
            raise Unsupported("shading BBox")
        self.bbox = [float(v) for v in ctx.deref(sh["BBox"])] if "BBox" in sh else None
        self.type = st
        self.coords = [float(v) for v in ctx.deref(sh["Coords"])]
        dom = ctx.deref(sh.get("Domain", [0, 1]))
        self.t0, self.t1 = float(dom[0]), float(dom[1])
        ext = ctx.deref(sh.get("Extend", [False, False]))
        self.ext = (bool(ext[0]), bool(ext[1]))
        self.to_rgb = ctx.color_converter(sh.get("ColorSpace"), res)
        self.fn = ctx.deref(sh["Function"])
        self._check_fn(self.fn)
        if st == 3:
            x0, y0, r0, x1, y1, r1 = self.coords[:6]
            rb, rs = max(r0, r1), min(r0, r1)
            if rs < 0:
                raise Unsupported("negative radius")
            if rb > 0 and (math.hypot(x1 - x0, y1 - y0) + rs > rb * (1 + 1e-7) + 1e-9
                           or (rb - rs) <= 1e-12 * rb):
                raise Unsupported("non-nested radial shading")
        self.key = None

    # ---- functions
    def _check_fn(self, fn):
        fn = self.ctx.deref(fn)
        if isinstance(fn, list):
            for f in fn:
                self._check_fn(f)
            return
        t = fn.get("FunctionType")
        if t == 3:
            for f in self.ctx.deref(fn["Functions"]):
                self._check_fn(f)
        elif t == 0:
            self.ctx.sampled(fn)
        elif t != 2:
            raise Unsupported(f"FunctionType {t}")

    def piecewise_linear(self):
        """Is the colour a piecewise-linear function of t (before the colour
        space conversion)?  Exponential functions with N = 1, stitching of
        such, and sampled functions of order 1 are."""
        def lin(fn):
            fn = self.ctx.deref(fn)
            if isinstance(fn, list):
                return all(lin(f) for f in fn)
            t = fn.get("FunctionType")
            if t == 2:
                return float(fn.get("N", 1)) == 1
            if t == 3:
                return all(lin(f) for f in self.ctx.deref(fn["Functions"]))
            return t == 0 and int(fn.get("Order", 1)) == 1
        return lin(self.fn)

    def breakpoints(self):
        """Parameter values (in Domain) where the function may have kinks."""
        out = []

        def walk(fn, lo, hi, enc):     # enc maps the fn's input to Domain
            fn = self.ctx.deref(fn)
            if isinstance(fn, list):
                for f in fn:
                    walk(f, lo, hi, enc)
                return
            t = fn.get("FunctionType")
            if t == 3:
                d = [float(v) for v in self.ctx.deref(fn["Domain"])]
                bounds = [float(v) for v in self.ctx.deref(fn.get("Bounds", []))]
                for b in bounds:
                    out.append(enc(b))
            elif t == 0:
                d = [float(v) for v in self.ctx.deref(fn["Domain"])]
                size = int(self.ctx.deref(fn["Size"])[0])
                for i in range(1, size - 1):
                    out.append(enc(d[0] + (d[1] - d[0]) * i / (size - 1)))

        walk(self.fn, self.t0, self.t1, lambda x: x)
        return out

    def color(self, s):
        t = self.t0 + s * (self.t1 - self.t0)
        return self.to_rgb(self.ctx.eval_fn(self.fn, t))

    def stops(self):
        """[(s, (r,g,b) in 0..255 floats)] thinned, for s in [0,1]."""
        span = self.t1 - self.t0
        ss = {i / SAMPLES for i in range(SAMPLES + 1)}
        kinks = []
        if span:
            for b in self.breakpoints():
                s = (b - self.t0) / span
                if 0 < s < 1:
                    kinks.append(s)
        pts = []
        for s in sorted(ss | set(kinks)):
            if s in kinks:              # left limit, then the value itself
                pts.append((s, self.color(max(0.0, s - 1e-9))))
            pts.append((s, self.color(s)))
        return thin(pts)


def thin(pts):
    """Drop points that are a linear interpolation of the kept neighbours."""
    if len(pts) <= 2:
        return pts
    keep = [pts[0]]
    i, n = 0, len(pts)
    while i < n - 1:
        j = i + 1
        # extend j while every point between i and j+1 is within tolerance
        while j + 1 < n:
            s0, c0 = pts[i]
            s1, c1 = pts[j + 1]
            ok = True
            if s1 - s0 <= 0:
                ok = False
            else:
                for k in range(i + 1, j + 1):
                    sk, ck = pts[k]
                    u = (sk - s0) / (s1 - s0)
                    if any(abs(c0[q] + u * (c1[q] - c0[q]) - ck[q]) > TOL for q in range(3)):
                        ok = False
                        break
            if not ok:
                break
            j += 1
        keep.append(pts[j])
        i = j
    return keep


def _cmyk_to_rgb(c):
    """CMYK (0..1) -> RGB (0..255) with MuPDF's own colour conversion."""
    c = [min(max(v, 0.0), 1.0) for v in (list(c) + [0, 0, 0, 0])[:4]]
    try:
        pix = pymupdf.Pixmap(pymupdf.csCMYK, 1, 1,
                             bytes(int(round(v * 255)) for v in c), False)
        return tuple(float(v) for v in pymupdf.Pixmap(pymupdf.csRGB, pix).pixel(0, 0)[:3])
    except Exception:
        k = c[3]
        return tuple(255 * (1 - v) * (1 - k) for v in c[:3])


def _hex(c):
    return "#%02x%02x%02x" % tuple(max(0, min(255, int(round(v)))) for v in c)


# ================================================================== context
class Context:
    """Per-document helpers: object access, functions, colour spaces."""

    def __init__(self, doc):
        self.doc = doc
        self.cache = {}
        self.sample_cache = {}
        self.serial = 0

    def obj(self, num):
        if num not in self.cache:
            o = parse_object(self.doc.xref_object(num, compressed=True))
            if isinstance(o, PDFDict) and self.doc.xref_is_stream(num):
                o.xref = num
            self.cache[num] = o
        return self.cache[num]

    def deref(self, v):
        seen = 0
        while isinstance(v, Ref) and seen < 32:
            v = self.obj(v.num)
            seen += 1
        return v

    def new_name(self, kind):
        self.serial += 1
        return f"{PREFIX}{kind}{self.serial}"

    def new_object(self, obj, stream=None):
        x = self.doc.get_new_xref()
        self.doc.update_object(x, serialize(obj))
        if stream is not None:
            self.doc.update_stream(x, stream, new=True, compress=True)
        return x

    # ---- functions
    def sampled(self, fn):
        key = id(fn)
        if key in self.sample_cache:
            return self.sample_cache[key]
        size = [int(v) for v in self.deref(fn["Size"])]
        if len(size) != 1:
            raise Unsupported("sampled function with >1 input")
        bps = int(fn["BitsPerSample"])
        rng = [float(v) for v in self.deref(fn["Range"])]
        nout = len(rng) // 2
        dec = [float(v) for v in self.deref(fn.get("Decode", rng))]
        data = self.doc.xref_stream(fn.xref) if fn.xref else b""
        total = size[0] * nout
        vals = []
        if bps == 8:
            raw = list(data[:total])
        elif bps == 16:
            raw = [data[2 * i] << 8 | data[2 * i + 1] for i in range(min(total, len(data) // 2))]
        else:
            bits = int.from_bytes(data, "big")
            nbits = len(data) * 8
            raw = [(bits >> (nbits - (i + 1) * bps)) & ((1 << bps) - 1) for i in range(total)]
        if len(raw) < total:
            raise Unsupported("short sampled function")
        mx = (1 << bps) - 1
        for i in range(size[0]):
            vals.append([dec[2 * j] + raw[i * nout + j] * (dec[2 * j + 1] - dec[2 * j]) / mx
                         for j in range(nout)])
        self.sample_cache[key] = (size[0], vals)
        return self.sample_cache[key]

    def eval_fn(self, fn, x):
        fn = self.deref(fn)
        if isinstance(fn, list):
            out = []
            for f in fn:
                out += self.eval_fn(f, x)
            return out
        t = fn.get("FunctionType")
        dom = [float(v) for v in self.deref(fn.get("Domain", [0, 1]))]
        x = min(max(x, dom[0]), dom[1])
        if t == 2:
            c0 = [float(v) for v in self.deref(fn.get("C0", [0]))]
            c1 = [float(v) for v in self.deref(fn.get("C1", [1]))]
            n = float(fn.get("N", 1))
            try:
                xn = x if n == 1 else math.pow(x, n)
            except (ValueError, OverflowError):
                xn = 0.0
            out = [a + xn * (b - a) for a, b in zip(c0, c1)]
        elif t == 3:
            fns = self.deref(fn["Functions"])
            bounds = [float(v) for v in self.deref(fn.get("Bounds", []))]
            enc = [float(v) for v in self.deref(fn.get("Encode", []))]
            k = 0
            while k < len(bounds) and x >= bounds[k]:
                k += 1
            lo = dom[0] if k == 0 else bounds[k - 1]
            hi = dom[1] if k == len(bounds) else bounds[k]
            e0, e1 = (enc[2 * k], enc[2 * k + 1]) if len(enc) > 2 * k + 1 else (0.0, 1.0)
            y = e0 if hi == lo else e0 + (x - lo) * (e1 - e0) / (hi - lo)
            out = self.eval_fn(fns[k], y)
        elif t == 0:
            size, vals = self.sampled(fn)
            enc = [float(v) for v in self.deref(fn.get("Encode", [0, size - 1]))]
            e = enc[0] + (x - dom[0]) * (enc[1] - enc[0]) / ((dom[1] - dom[0]) or 1)
            e = min(max(e, 0), size - 1)
            i = min(int(e), size - 2) if size > 1 else 0
            f = e - i
            if size == 1:
                out = list(vals[0])
            else:
                out = [a + f * (b - a) for a, b in zip(vals[i], vals[i + 1])]
        else:
            raise Unsupported(f"FunctionType {t}")
        rng = fn.get("Range")
        if rng is not None:
            rng = [float(v) for v in self.deref(rng)]
            out = [min(max(v, rng[2 * i]), rng[2 * i + 1]) if 2 * i + 1 < len(rng) else v
                   for i, v in enumerate(out)]
        return out

    # ---- colour spaces -> function returning 0..255 RGB floats
    def color_converter(self, cs, res):
        cs = self.deref(cs)
        if isinstance(cs, Name) and cs not in ("DeviceRGB", "RGB", "DeviceGray", "G",
                                               "DeviceCMYK", "CMYK", "Pattern"):
            csd = self.deref(self.deref(res.get("ColorSpace", {})) or {})
            if cs in csd:
                return self.color_converter(csd[cs], res)
        if isinstance(cs, list) and len(cs) == 1:
            cs = self.deref(cs[0])
        if cs in ("DeviceRGB", "RGB", "CalRGB"):
            return lambda c: tuple(255 * min(max(v, 0), 1) for v in (c + [0, 0, 0])[:3])
        if cs in ("DeviceGray", "G", "CalGray"):
            return lambda c: (255 * min(max(c[0], 0), 1),) * 3
        if cs in ("DeviceCMYK", "CMYK"):
            return _cmyk_to_rgb
        if isinstance(cs, list) and cs:
            fam = self.deref(cs[0])
            if fam in ("CalRGB", "CalGray"):
                return self.color_converter(Name(fam), res)
            if fam == "ICCBased":
                d = self.deref(cs[1])
                n = int(d.get("N", 3))
                alt = d.get("Alternate")
                if alt is not None:
                    return self.color_converter(alt, res)
                return self.color_converter(
                    Name({1: "DeviceGray", 3: "DeviceRGB", 4: "DeviceCMYK"}.get(n, "?")), res)
            if fam in ("Separation", "DeviceN"):
                names = self.deref(cs[1])
                if fam == "DeviceN" and len(self.deref(names)) != 1:
                    raise Unsupported("DeviceN with several colorants")
                alt = self.color_converter(cs[2], res)
                tint = cs[3]
                return lambda c: alt(self.eval_fn(tint, c[0]))
        raise Unsupported(f"colour space {cs!r}")


# =================================================================== rewrite
class GState:
    __slots__ = ("ctm", "smask", "smask_vec", "fill_pat", "stroke_pat", "tr", "base")

    def __init__(self, ctm):
        self.ctm = ctm
        self.smask = None           # activation id of the current soft mask
        self.smask_vec = False      # soft mask is being kept as a vector <mask>
        self.fill_pat = None        # (pattern dict, base ctm, res) or None
        self.stroke_pat = None
        self.tr = 0
        self.base = ctm             # pattern space base (default space of the stream)

    def copy(self):
        g = GState.__new__(GState)
        for k in GState.__slots__:
            setattr(g, k, getattr(self, k))
        return g


class PageRewriter:
    """One pass over a page's content.

    mode "vector": supported shadings -> marker fills; raster-island operations
                   suppressed, a marker fill at the start of each island.
    mode "island": only the operations of island `target` are painted.
    """

    def __init__(self, ctx, page, mode, target=None, masks="raster", avoid=()):
        self.ctx, self.doc, self.page = ctx, ctx.doc, page
        self.mode, self.target, self.masks = mode, target, masks
        self.islands = []           # island keys in traversal order
        self.island_open = False
        self.activations = 0
        self.uniq = 0
        self.grad_markers = {}      # hex colour -> (Shading, local->PDF matrix)
        self.island_markers = {}    # hex colour -> island index
        self.colors_used = set()    # colour values seen in the content
        self.avoid = set(avoid)
        self.color_serial = 0
        self.depth = 0
        F = tuple(page.transformation_matrix)
        self.cover = [mapply(minv(F), x, y) for x, y in
                      ((page.rect.x0 - 20, page.rect.y0 - 20), (page.rect.x1 + 20, page.rect.y0 - 20),
                       (page.rect.x1 + 20, page.rect.y1 + 20), (page.rect.x0 - 20, page.rect.y1 + 20))]

    # ---------------------------------------------------------- utilities
    def marker_color(self):
        while True:
            self.color_serial += 1
            n = self.color_serial
            rgb = (1 + (n * 37) % 254, 3 + (n // 254) % 250, 0xED - (n // 63500) % 64)
            h = "#%02x%02x%02x" % rgb
            if h not in self.avoid:
                return h, rgb

    def local_cover(self, ctm):
        """Page-covering quadrilateral in the coordinates of `ctm`."""
        inv = minv(ctm)
        return [mapply(inv, x, y) for x, y in self.cover]

    def page_resources(self):
        doc, x = self.doc, self.page.xref
        while x:
            t, v = doc.xref_get_key(x, "Resources")
            if t == "xref":
                return self.ctx.deref(Ref(int(v.split()[0])))
            if t == "dict":
                return parse_object(v)
            t, v = doc.xref_get_key(x, "Parent")
            x = int(v.split()[0]) if t == "xref" else 0
        return PDFDict()

    # ---------------------------------------------------------- entry
    def run(self, data):
        res = self.page_resources()
        ctm = IDENT
        out, new_res = self.stream(data, res, GState(ctm))
        return out, new_res

    def stream(self, data, res, gs):
        """Rewrite one content stream. Returns (bytes, resources dict)."""
        self.depth += 1
        if self.depth > 40:
            raise RecursionError("form nesting too deep")
        new_res = PDFDict(res)
        added = {}                  # category -> dict of added entries

        def add(cat, name, value):
            added.setdefault(cat, {})[name] = value

        out = []
        stack = []
        path = []
        clip = None
        for op, operands, raw in parse_content(data):
            if op in _PATH_OPS:
                path.append(raw)
                continue
            if op in (b"W", b"W*"):
                clip = op
                continue
            if op in _PAINT_OPS:
                self.paint_path(op, path, clip, gs, out, add, res)
                path, clip = [], None
                continue
            if path:                # stray path construction: flush as-is
                out.extend(path)
                path = []
            if op == b"q":
                stack.append(gs.copy())
            elif op == b"Q":
                if stack:
                    gs = stack.pop()
            elif op == b"cm" and len(operands) == 6:
                gs.ctm = mmul(tuple(float(_number(v)) for v in operands), gs.ctm)
            elif op == b"gs" and operands:
                raw = self.set_gstate(operands[0], gs, res, add) or raw
            elif op in (b"cs", b"CS") and operands:
                if op == b"cs":
                    gs.fill_pat = None
                else:
                    gs.stroke_pat = None
            elif op in (b"scn", b"SCN"):
                pat = None
                if operands and operands[-1].startswith(b"/"):
                    pd = self.ctx.deref(self.ctx.deref(res.get("Pattern", {})) or {})
                    pat = self.ctx.deref(pd.get(_decode_name(operands[-1])))
                    if not isinstance(pat, dict):
                        pat = None
                    else:
                        pat = (pat, gs.base, res)
                else:
                    self.note_color(op, operands)
                if op == b"scn":
                    gs.fill_pat = pat
                else:
                    gs.stroke_pat = pat
            elif op in (b"rg", b"RG", b"g", b"G", b"k", b"K", b"sc", b"SC"):
                self.note_color(op, operands)
                if op.islower():
                    gs.fill_pat = None
                else:
                    gs.stroke_pat = None
            elif op == b"Tr" and operands:
                gs.tr = int(_number(operands[0]))
            elif op in _TEXT_SHOW:
                raster = gs.fill_pat is not None and gs.tr in (0, 2, 4, 6)
                raster = raster or (gs.stroke_pat is not None and gs.tr in (1, 2, 5, 6))
                visible = gs.tr not in (3, 7)
                self.paint_generic(raw, gs, out, add, raster=raster, visible=visible,
                                   suppress=b"%d Tr " % (7 if gs.tr >= 4 else 3) + raw
                                   + b" %d Tr" % gs.tr)
                continue
            elif op == b"sh" and operands:
                self.paint_shading(operands[0], raw, gs, out, add, res)
                continue
            elif op == b"Do" and operands:
                self.do_xobject(operands[0], raw, gs, out, add, res)
                continue
            elif op == b"BI":
                d = operands[0] if operands else b""
                stencil = re.search(rb"/(IM|ImageMask)\s*true", d) is not None
                self.paint_generic(raw, gs, out, add, raster=stencil, visible=True,
                                   suppress=b"")
                continue
            out.append(raw)
        if path:
            out.extend(path)
        for cat, entries in added.items():
            sub = PDFDict(self.ctx.deref(res.get(cat)) or {})
            sub.update(entries)
            new_res[cat] = sub
        self.depth -= 1
        return b"\n".join(out) + b"\n", new_res

    def note_color(self, op, operands):
        try:
            v = [float(_number(o)) for o in operands]
        except Exception:
            return
        if len(v) == 1:
            v = v * 3
        elif len(v) == 4:
            k = v[3]
            v = [(1 - c) * (1 - k) for c in v[:3]]
        if len(v) == 3:
            self.avoid.add(_hex([255 * min(max(c, 0), 1) for c in v]))

    # ---------------------------------------------------------- islands
    def raster_key(self, gs):
        if gs.smask is not None and not gs.smask_vec:
            return ("sm", gs.smask)
        self.uniq += 1
        return ("op", self.uniq)

    def enter_island(self, gs, out, add):
        """Register a raster op; return True if it should be painted now."""
        key = self.raster_key(gs)
        if not (self.island_open and self.islands and self.islands[-1] == key):
            self.islands.append(key)
            self.island_open = True
            if self.mode == "vector":
                self.emit_island_marker(gs, out, add, len(self.islands) - 1)
        return self.mode == "island" and len(self.islands) - 1 == self.target

    def emit_island_marker(self, gs, out, add, index):
        h, rgb = self.marker_color()
        self.island_markers[h] = index
        name = f"{PREFIX}reset"
        add("ExtGState", name, PDFDict(Type=Name("ExtGState"), SMask=Name("None"),
                                       ca=1, CA=1, BM=Name("Normal")))
        quad = self.local_cover(gs.ctm)
        out.append(f"q /{name} gs {rgb[0] / 255:.6f} {rgb[1] / 255:.6f} {rgb[2] / 255:.6f} rg "
                   f"{_poly(quad)} f Q".encode())

    def in_raster_context(self, gs):
        return gs.smask is not None and not gs.smask_vec

    def paint_generic(self, raw, gs, out, add, raster, visible, suppress):
        """Paint op that we either keep, suppress, or put into an island."""
        raster = raster or (self.in_raster_context(gs) and visible)
        if raster and self.mode == "vector" and getattr(self, "in_mask", False):
            out.append(raw)         # inside a vector soft mask: leave to MuPDF
            return
        if raster:
            if self.enter_island(gs, out, add):
                out.append(raw)
            elif suppress:
                out.append(suppress)
            return
        if visible:
            self.island_open = False
        if self.mode == "vector":
            out.append(raw)
        elif suppress:
            out.append(suppress)

    def paint_path(self, op, path, clip, gs, out, add, res):
        body = b"\n".join(path)
        clipop = clip or b""
        if op == b"n":
            out.append(body + b"\n" + clipop + b" n" if clip else body + b"\nn")
            return
        fills, strokes = op in _FILL_OPS, op in _STROKE_OPS
        raw = body + b"\n" + clipop + b" " + op
        sup = body + b"\n" + clipop + b" n"
        pat_fill = gs.fill_pat if fills else None
        pat_stroke = gs.stroke_pat if strokes else None
        if pat_stroke is not None or (pat_fill is not None and strokes):
            self.paint_generic(raw, gs, out, add, raster=True, visible=True, suppress=sup)
            return
        if pat_fill is not None:
            pat, base, pres = pat_fill
            shading = None
            if pat.get("PatternType") == 2 and not self.in_raster_context(gs):
                try:
                    sh = self.ctx.deref(pat.get("Shading"))
                    shading = Shading(self.ctx, sh, pres)
                except (Unsupported, KeyError, TypeError, ValueError, IndexError):
                    shading = None
            if shading is None:
                self.paint_generic(raw, gs, out, add, raster=True, visible=True, suppress=sup)
                return
            pm = tuple(float(v) for v in self.ctx.deref(pat.get("Matrix", list(IDENT))))
            pspace = mmul(pm, base)
            self.island_open = False
            eo = op in (b"f*", b"B*", b"b*")
            if self.mode == "vector":
                cm = mmul(pspace, minv(gs.ctm))
                out.append(body + b"\n" + (b"W* n" if eo else b"W n"))
                out.append(b"q " + " ".join(_fmt_num(v) for v in cm).encode() + b" cm")
                self.emit_gradient(shading, pspace, out)
                out.append(b"Q")
                if clip:
                    out.append(body + b"\n" + clip + b" n")
            else:
                out.append(sup)
            return
        self.paint_generic(raw, gs, out, add, raster=False, visible=True, suppress=sup)

    # ---------------------------------------------------------- shadings
    def paint_shading(self, name_raw, raw, gs, out, add, res):
        shading = None
        if not self.in_raster_context(gs):
            try:
                shd = self.ctx.deref(self.ctx.deref(res.get("Shading", {})) or {})
                sh = self.ctx.deref(shd.get(_decode_name(name_raw)))
                shading = Shading(self.ctx, sh, res)
            except (Unsupported, KeyError, TypeError, ValueError, IndexError, AttributeError):
                shading = None
        if shading is None:
            self.paint_generic(raw, gs, out, add, raster=True, visible=True, suppress=b"")
            return
        self.island_open = False
        if self.mode == "vector":
            out.append(b"q")
            self.emit_gradient(shading, gs.ctm, out)
            out.append(b"Q")

    def emit_gradient(self, shading, ctm, out):
        """Fill the area `shading` paints (in coordinates of ctm) with a marker."""
        try:
            geom, eo, spec = self.gradient_geometry(shading, ctm)
        except Unsupported:
            # Should not happen (checked earlier); paint nothing rather than fail.
            return
        if geom is None:
            return
        h, rgb = self.marker_color()
        self.grad_markers[h] = (spec, ctm)
        out.append(f"{rgb[0] / 255:.6f} {rgb[1] / 255:.6f} {rgb[2] / 255:.6f} rg "
                   f"{geom} {'f*' if eo else 'f'}".encode())

    def gradient_geometry(self, sh, ctm):
        cover = self.local_cover(ctm)
        c = sh.coords
        stops = sh.stops()
        if sh.type == 2:
            x0, y0, x1, y1 = c[:4]
            dx, dy = x1 - x0, y1 - y0
            L2 = dx * dx + dy * dy
            if L2 < 1e-18:
                return None, False, None
            nx, ny = -dy, dx
            ts = [((x - x0) * dx + (y - y0) * dy) / L2 for x, y in cover]
            ws = [((x - x0) * nx + (y - y0) * ny) / L2 for x, y in cover]
            tlo = min(ts) if sh.ext[0] else 0.0
            thi = max(ts) if sh.ext[1] else 1.0
            if thi <= tlo:
                return None, False, None
            wlo, whi = min(ws), max(ws)
            pts = [(x0 + t * dx + w * nx, y0 + t * dy + w * ny)
                   for t, w in ((tlo, wlo), (thi, wlo), (thi, whi), (tlo, whi))]
            spec = ("linear", (x0, y0, x1, y1), [(s, col) for s, col in stops])
            return _poly(pts), False, spec
        # radial
        x0, y0, r0, x1, y1, r1 = c[:6]
        if r0 < 0 or r1 < 0:
            raise Unsupported("negative radius")
        if r1 >= r0:
            (bx, by, rb, eb), (sx, sy, rs, es) = (x1, y1, r1, sh.ext[1]), (x0, y0, r0, sh.ext[0])
        else:
            (bx, by, rb, eb), (sx, sy, rs, es) = (x0, y0, r0, sh.ext[0]), (x1, y1, r1, sh.ext[1])
        if rb <= 0:
            return None, False, None
        dist = math.hypot(bx - sx, by - sy)
        if dist + rs > rb * (1 + 1e-7) + 1e-9 or (rb - rs) <= 1e-12 * rb:
            raise Unsupported("non-nested radial shading")
        k = rb / (rb - rs)
        fx, fy = bx + (sx - bx) * k, by + (sy - by) * k
        geom = _poly(cover) if eb else _circle(bx, by, rb)
        eo = False
        if rs > 0 and not es:
            geom += " " + _circle(sx, sy, rs)
            eo = True
        stops = [((r0 + s * (r1 - r0)) / rb, col) for s, col in stops]
        if r1 < r0:
            stops.reverse()
        spec = ("radial", (bx, by, rb, fx, fy), stops)
        return geom, eo, spec

    # ---------------------------------------------------------- gstate / xobjects
    def set_gstate(self, name_raw, gs, res, add):
        """Apply an ExtGState; may return replacement bytes for the op."""
        egs = self.ctx.deref(self.ctx.deref(res.get("ExtGState", {})) or {})
        d = self.ctx.deref(egs.get(_decode_name(name_raw)))
        if not isinstance(d, dict) or "SMask" not in d:
            return None
        sm = self.ctx.deref(d["SMask"])
        if not isinstance(sm, dict):
            gs.smask, gs.smask_vec = None, False
            return None
        self.activations += 1
        gs.smask = self.activations
        gs.smask_vec = False
        if self.masks != "vector":
            return None
        tr = self.ctx.deref(sm.get("TR"))
        if ((tr is not None and tr != "Identity") or sm.get("S") != "Luminosity"
                or "BC" in sm):
            return None              # kept raster
        g = self.ctx.deref(sm.get("G"))
        if not isinstance(g, PDFDict) or not g.xref:
            return None
        gs.smask_vec = True
        if self.mode != "vector":
            return None
        # rewrite the mask group so its shadings become gradients
        gstate = GState(gs.ctm)
        new_g = self.copy_form(g, gstate, res, in_mask=True)
        if new_g is None:
            return None
        nsm = PDFDict(sm)
        nsm["G"] = Ref(new_g)
        nd = PDFDict(d)
        nd["SMask"] = nsm
        name = self.ctx.new_name("gs")
        add("ExtGState", name, nd)
        return f"/{name} gs".encode()

    def copy_form(self, form, gs, parent_res, in_mask=False):
        """Rewritten copy of a form XObject, entered with gstate gs."""
        m = tuple(float(v) for v in self.ctx.deref(form.get("Matrix", list(IDENT))))
        gs.ctm = mmul(m, gs.ctm)
        gs.base = gs.ctm
        fres = self.ctx.deref(form.get("Resources"))
        if not isinstance(fres, dict):
            fres = parent_res
        data = self.doc.xref_stream(form.xref) or b""
        prev = getattr(self, "in_mask", False)
        self.in_mask = prev or in_mask
        try:
            out, new_res = self.stream(data, fres, gs)
        finally:
            self.in_mask = prev
        nd = PDFDict({k: v for k, v in form.items()
                      if k not in ("Length", "Filter", "DecodeParms")})
        nd["Resources"] = new_res
        return self.ctx.new_object(nd, out)

    def do_xobject(self, name_raw, raw, gs, out, add, res):
        xd = self.ctx.deref(self.ctx.deref(res.get("XObject", {})) or {})
        name = _decode_name(name_raw)
        xo = self.ctx.deref(xd.get(name))
        if not isinstance(xo, PDFDict):
            return
        st = xo.get("Subtype")
        if st == "Form" and xo.xref:
            new = self.copy_form(xo, gs.copy(), res)
            nn = self.ctx.new_name("fm")
            add("XObject", nn, Ref(new))
            out.append(f"/{nn} Do".encode())
            return
        if st == "Image":
            stencil = bool(self.ctx.deref(xo.get("ImageMask", False)))
            self.paint_generic(raw, gs, out, add, raster=stencil, visible=True, suppress=b"")
            return
        self.paint_generic(raw, gs, out, add, raster=False, visible=True, suppress=b"")


# ===================================================================== SVG
def _q(tag):
    return f"{{{SVG}}}{tag}"


_TRANSFORM = re.compile(r"(matrix|translate|scale|rotate|skewX|skewY)\s*\(([^)]*)\)")


def parse_transform(s):
    m = IDENT
    if not s:
        return m
    for kind, args in _TRANSFORM.findall(s):
        v = [float(a) for a in re.split(r"[\s,]+", args.strip()) if a]
        if kind == "matrix" and len(v) == 6:
            t = tuple(v)
        elif kind == "translate":
            t = (1, 0, 0, 1, v[0], v[1] if len(v) > 1 else 0)
        elif kind == "scale":
            t = (v[0], 0, 0, v[1] if len(v) > 1 else v[0], 0, 0)
        elif kind == "rotate":
            a = math.radians(v[0])
            t = (math.cos(a), math.sin(a), -math.sin(a), math.cos(a), 0, 0)
            if len(v) == 3:
                t = mmul(mmul((1, 0, 0, 1, -v[1], -v[2]), t), (1, 0, 0, 1, v[1], v[2]))
        elif kind == "skewX":
            t = (1, 0, math.tan(math.radians(v[0])), 1, 0, 0)
        else:
            t = (1, math.tan(math.radians(v[0])), 0, 1, 0, 0)
        # SVG: transform list applies right-to-left to points
        m = mmul(t, m)
    return m


def _num(v, digits):
    s = f"{v:.{digits}f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    if s.startswith("0."):
        s = s[1:]
    elif s.startswith("-0."):
        s = "-" + s[2:]
    return "0" if s in ("", "-0", "-") else s


def _matrix_str(m):
    def f(v, sig):
        s = f"{v:.{sig}g}"
        if "e" in s:
            s = f"{v:.8f}".rstrip("0").rstrip(".")
        return s
    return "matrix(" + ",".join([f(v, 6) for v in m[:4]] + [_num(v, 4) for v in m[4:]]) + ")"


_PATH_TOK = re.compile(r"[A-Za-z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")


def round_path(d, digits):
    if re.search(r"[Aa]", d):
        return d
    out = []
    prev_num = False
    for tok in _PATH_TOK.findall(d):
        if tok[0].isalpha() and tok[0] not in "eE":
            out.append(tok)
            prev_num = False
        else:
            s = _num(float(tok), digits)
            if prev_num and not s.startswith("-"):
                out.append(" ")
            out.append(s)
            prev_num = True
    return "".join(out)


def _scale(m):
    a, b, c, d = m[:4]
    S = a * a + b * b + c * c + d * d
    det = a * d - b * c
    return math.sqrt(max((S + math.sqrt(max(S * S - 4 * det * det, 0))) / 2, 0))


def _gradient_element(gid, spec, gt):
    kind, geo, stops = spec
    if kind == "linear":
        el = etree.Element(_q("linearGradient"))
        for k, v in zip(("x1", "y1", "x2", "y2"), geo):
            el.set(k, _num(v, 4))
    else:
        el = etree.Element(_q("radialGradient"))
        cx, cy, r, fx, fy = geo
        for k, v in (("cx", cx), ("cy", cy), ("r", r)):
            el.set(k, _num(v, 4))
        if abs(fx - cx) > 1e-6 or abs(fy - cy) > 1e-6:
            el.set("fx", _num(fx, 4))
            el.set("fy", _num(fy, 4))
    el.set("gradientUnits", "userSpaceOnUse")
    if gt is not None:
        el.set("gradientTransform", _matrix_str(gt))
    last = None
    for off, col in stops:
        off = min(max(off, 0.0), 1.0)
        h = _hex(col)
        o = _num(off, 5)
        if (o, h) == last:
            continue
        last = (o, h)
        st = etree.SubElement(el, _q("stop"))
        st.set("offset", o)
        st.set("stop-color", h)
    el.set("id", gid)
    return el


def _ancestor_matrix(el):
    m = IDENT
    p = el.getparent()
    chain = []
    while p is not None:
        chain.append(p.get("transform"))
        p = p.getparent()
    for t in chain:               # innermost first
        if t:
            m = mmul(m, parse_transform(t))
    return m


def postprocess(svg_text, page, grad_markers, island_images, dpi, stats):
    parser = etree.XMLParser(huge_tree=True, remove_blank_text=True)
    root = etree.fromstring(svg_text.encode() if isinstance(svg_text, str) else svg_text,
                            parser)
    W, H = page.rect.width, page.rect.height
    F = tuple(page.transformation_matrix)
    defs = root.find(_q("defs"))
    if defs is None:
        defs = etree.Element(_q("defs"))
    root.insert(0, defs)

    # ---- gradients
    grad_ids, n_grad = {}, 0
    marker_set = {h.lower() for h in grad_markers}
    island_set = {h.lower(): i for h, i in island_images.items()}
    for el in list(root.iter(_q("path"))):
        fill = (el.get("fill") or "").lower()
        if fill in marker_set:
            spec, ctm = grad_markers[fill]
            T = mmul(parse_transform(el.get("transform")), _ancestor_matrix(el))
            G = mmul(mmul(ctm, F), minv(T))
            near = (max(abs(a - b) for a, b in zip(G[:4], IDENT[:4])) < 2e-5
                    and max(abs(G[4]), abs(G[5])) < 1e-3)
            gt = None if near else G
            key = repr((spec, None if gt is None else tuple(round(v, 7) for v in gt)))
            if key not in grad_ids:
                gid = f"g{len(grad_ids) + 1}"
                grad_ids[key] = gid
                defs.append(_gradient_element(gid, spec, gt))
            el.set("fill", f"url(#{grad_ids[key]})")
            n_grad += 1
        elif fill in island_set:
            img = island_set[fill]
            if img is None:
                el.getparent().remove(el)
                continue
            x, y, w, h, png = img
            im = etree.Element(_q("image"))
            for k, v in (("x", x), ("y", y), ("width", w), ("height", h)):
                im.set(k, _num(v, 4))
            im.set("preserveAspectRatio", "none")
            im.set(f"{{{XLINK}}}href", "data:image/png;base64," + base64.b64encode(png).decode())
            parent = el.getparent()
            parent.replace(el, im)
            _hoist(im, root)
            island_set[fill] = None     # place each island once
    stats["gradients"] = n_grad
    stats["gradient_defs"] = len(grad_ids)

    # ---- MuPDF starts each luminance mask with a white full-viewport rect,
    # but a PDF luminosity mask's backdrop is black (we only keep masks
    # without /BC as vectors): outside the mask group nothing may show.
    for g in root.iter(_q("g")):
        if (g.get("id") or "").endswith("_contents") and len(g):
            r = g[0]
            if (r.tag == _q("rect") and r.get("width") == "100%"
                    and (r.get("fill") or "").lower() in ("white", "#ffffff", "#fff")):
                g.remove(r)

    # ---- clip paths: move to defs, dedupe
    clip_map = {}
    seen = {}
    for cp in list(root.iter(_q("clipPath"))):
        for ch in cp.iter():
            if ch.tag == _q("path") and ch.get("d"):
                T = parse_transform(ch.get("transform"))
                ch.set("d", round_path(ch.get("d"), _digits(T)))
                if ch.get("transform"):
                    ch.set("transform", _matrix_str(T))
        cid = cp.get("id")
        key = etree.tostring(cp).replace(f'id="{cid}"'.encode(), b"")
        if key in seen:
            clip_map[cid] = seen[key]
            cp.getparent().remove(cp)
        else:
            seen[key] = cid
            if cp.getparent() is not defs:
                defs.append(cp)
    if clip_map:
        for el in root.iter():
            v = el.get("clip-path")
            if v:
                m = re.match(r"url\(#([^)]+)\)", v)
                if m and m.group(1) in clip_map:
                    el.set("clip-path", f"url(#{clip_map[m.group(1)]})")
    stats["clip_paths"] = len(seen)

    # ---- round drawing paths
    for el in root.iter(_q("path")):
        if el.getparent() is not None and el.getparent().tag == _q("clipPath"):
            continue
        d = el.get("d")
        if not d:
            continue
        T = mmul(parse_transform(el.get("transform")), _ancestor_matrix(el))
        el.set("d", round_path(d, _digits(T)))
        if el.get("transform"):
            el.set("transform", _matrix_str(parse_transform(el.get("transform"))))

    # ---- flatten trivial groups, drop empty ones
    changed = True
    while changed:
        changed = False
        for g in list(root.iter(_q("g"))):
            parent = g.getparent()
            if parent is None:
                continue
            if len(g) == 0 and g.get("id") is None:
                parent.remove(g)
                changed = True
            elif not g.attrib and parent.tag != _q("mask"):
                idx = parent.index(g)
                for i, ch in enumerate(list(g)):
                    parent.insert(idx + i, ch)
                parent.remove(g)
                changed = True

    # ---- root attributes
    for k in list(root.attrib):
        if k not in ("viewBox",):
            del root.attrib[k]
    root.set("version", "1.1")
    root.set("width", f"{_num(W, 3)}pt")
    root.set("height", f"{_num(H, 3)}pt")
    root.set("viewBox", f"0 0 {_num(W, 3)} {_num(H, 3)}")
    root.set("preserveAspectRatio", "none")
    if len(defs) == 0:
        root.remove(defs)
    etree.cleanup_namespaces(root, top_nsmap=NSMAP, keep_ns_prefixes=["xlink"])
    out = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
    if b"<filter" in out:
        raise RuntimeError("SVG contains a <filter>")
    stats["masks"] = out.count(b"<mask")
    stats["images"] = out.count(b"<image")
    return out


def _digits(T):
    s = _scale(T)
    if s <= 0:
        return 3
    return max(0, min(8, math.ceil(3 + math.log10(s))))


def _hoist(el, root):
    """Move el out of its ancestor groups, splitting them, keeping z-order."""
    while True:
        parent = el.getparent()
        if parent is None or parent is root or parent.tag != _q("g"):
            return
        gp = parent.getparent()
        if gp is None or parent.get("id") is not None:
            return
        idx = parent.index(el)
        after = list(parent)[idx + 1:]
        parent.remove(el)
        pos = gp.index(parent)
        gp.insert(pos + 1, el)
        if after:
            twin = etree.Element(parent.tag, dict(parent.attrib))
            for ch in after:
                twin.append(ch)
            gp.insert(pos + 2, twin)
        if len(parent) == 0:
            gp.remove(parent)


# ============================================================== page driver
def _set_page_content(doc, page, data, res, ctx):
    rx = ctx.new_object(res)
    cx = ctx.new_object(PDFDict(), data)
    doc.xref_set_key(page.xref, "Contents", f"{cx} 0 R")
    doc.xref_set_key(page.xref, "Resources", f"{rx} 0 R")
    return doc.reload_page(page)


def _convert(doc, pno, masks="raster", dpi=300, stats=None):
    stats = {} if stats is None else stats
    ctx = Context(doc)
    page = doc[pno]
    data = b"\n".join(doc.xref_stream(x) or b"" for x in page.get_contents())

    # pass 1: vector rewrite
    rw = PageRewriter(ctx, page, "vector", masks=masks)
    rw.run(data)                              # first run collects colours in use
    avoid = rw.avoid
    rw = PageRewriter(ctx, page, "vector", masks=masks, avoid=avoid)
    out, res = rw.run(data)
    n_islands = len(rw.islands)
    grad_markers = rw.grad_markers
    island_markers = rw.island_markers

    # raster islands
    islands = {}
    zoom = dpi / 72.0
    for k in range(n_islands):
        rk = PageRewriter(ctx, page, "island", target=k, masks=masks, avoid=avoid)
        kout, kres = rk.run(data)
        page = _set_page_content(doc, page, kout, kres, ctx)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=True, annots=False)
        im = Image.open(io.BytesIO(pix.tobytes("png")))
        im.load()
        box = im.getchannel("A").getbbox()
        if box is None:
            islands[k] = None
            continue
        x0, y0, x1, y1 = box
        x0, y0 = max(0, x0 - 1), max(0, y0 - 1)
        x1, y1 = min(im.width, x1 + 1), min(im.height, y1 + 1)
        crop = im.crop((x0, y0, x1, y1))
        r, g, b, a = crop.split()
        if r.tobytes() == g.tobytes() == b.tobytes():
            crop = Image.merge("LA", (r, a))     # grey + alpha: smaller PNG
        buf = io.BytesIO()
        crop.save(buf, "PNG", optimize=True)
        sx, sy = page.rect.width / pix.width, page.rect.height / pix.height
        islands[k] = (x0 * sx, y0 * sy, (x1 - x0) * sx, (y1 - y0) * sy, buf.getvalue())
        stats.setdefault("island_px", []).append((x1 - x0, y1 - y0))

    page = _set_page_content(doc, page, out, res, ctx)
    svg = page.get_svg_image(matrix=pymupdf.Identity, text_as_path=True)
    island_images = {h: islands.get(i) for h, i in island_markers.items()}
    stats["islands"] = n_islands
    stats["mupdf_bytes"] = len(svg)
    result = postprocess(svg, page, grad_markers, island_images, dpi, stats)
    stats["bytes"] = len(result)
    return result


def _open(pdf):
    if isinstance(pdf, pymupdf.Document):
        return pymupdf.open("pdf", pdf.tobytes())
    if isinstance(pdf, (bytes, bytearray)):
        return pymupdf.open("pdf", bytes(pdf))
    return pymupdf.open(str(pdf))


def page_to_svg(pdf, page_index, masks="raster", dpi=300, stats=None):
    """One page of `pdf` as SVG bytes.

    masks: "raster" (default) puts soft-masked content into cropped RGBA images
           at `dpi`; "vector" keeps it as SVG luminance <mask>.
    stats: optional dict, filled with counts and sizes.
    """
    doc = _open(pdf)
    try:
        return _convert_safe(doc, page_index, masks, dpi, stats)
    finally:
        doc.close()


def _convert_safe(doc, pno, masks, dpi, stats):
    """_convert, falling back to MuPDF's plain SVG (shadings as its low-res
    images) if the rewrite fails on some unexpected PDF construct."""
    stats = {} if stats is None else stats
    px = doc[pno].xref
    saved = {k: doc.xref_get_key(px, k) for k in ("Contents", "Resources")}
    try:
        return _convert(doc, pno, masks=masks, dpi=dpi, stats=stats)
    except Exception as e:                    # pragma: no cover - safety net
        for k, (t, v) in saved.items():       # undo our edits to the page
            doc.xref_set_key(px, k, v if t != "null" else "null")
        stats.clear()
        stats["fallback"] = f"{type(e).__name__}: {e}"
        print(f"pdf2svg: page {pno + 1}: rewrite failed ({stats['fallback']}); "
              "using MuPDF's SVG", file=sys.stderr)
        with _open(doc.tobytes()) as fresh:
            page = fresh[pno]
            svg = page.get_svg_image(matrix=pymupdf.Identity, text_as_path=True)
            stats["islands"] = 0
            stats["mupdf_bytes"] = len(svg)
            out = postprocess(svg, page, {}, {}, dpi, stats)
        stats["bytes"] = len(out)
        return out


def _worker(args):
    src, pages, masks, dpi = args
    doc = _open(src)
    out = []
    for p in pages:
        st = {}
        out.append((p, _convert_safe(doc, p, masks, dpi, st), st))
    doc.close()
    return out


def pages_to_svg(pdf, pages=None, workers=None, masks="raster", dpi=300, stats=None):
    """SVGs for `pages` (default: all), in order. Runs pages in parallel.

    stats: optional list; receives one stats dict per page.
    """
    if isinstance(pdf, pymupdf.Document):
        src = pdf.tobytes()
    elif isinstance(pdf, (bytes, bytearray)):
        src = bytes(pdf)
    else:
        src = str(pdf)
    with _open(src) as d:
        n = d.page_count
    pages = list(range(n)) if pages is None else list(pages)
    workers = workers or min(len(pages), os.cpu_count() or 1, 16)
    chunks = [pages[i::workers] for i in range(workers)]
    results = {}
    if workers <= 1:
        for p, svg, st in _worker((src, pages, masks, dpi)):
            results[p] = (svg, st)
    else:
        with ProcessPoolExecutor(workers) as ex:
            for part in ex.map(_worker, [(src, c, masks, dpi) for c in chunks if c]):
                for p, svg, st in part:
                    results[p] = (svg, st)
    if stats is not None:
        stats.extend(results[p][1] for p in pages)
    return [results[p][0] for p in pages]


def crop_svg(svg, rect):
    """Crop an SVG of a page to rect (x0, y0, x1, y1) in PDF points: the
    viewBox and size become the rect's; nothing else changes."""
    parser = etree.XMLParser(huge_tree=True, remove_blank_text=True)
    root = etree.fromstring(svg, parser)
    x0, y0, x1, y1 = rect
    root.set("width", f"{_num(x1 - x0, 4)}pt")
    root.set("height", f"{_num(y1 - y0, 4)}pt")
    root.set("viewBox", f"{_num(x0, 4)} {_num(y0, 4)} {_num(x1 - x0, 4)} {_num(y1 - y0, 4)}")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8")


def _painted(page, zoom):
    """(rect in pt, cropped RGBA PNG) of what a page paints, or None."""
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=True, annots=False)
    im = Image.frombytes("RGBA", (pix.width, pix.height), pix.samples)
    box = im.getchannel("A").getbbox()
    if box is None:
        return None
    x0, y0 = max(0, box[0] - 1), max(0, box[1] - 1)          # 1 px margin
    x1, y1 = min(im.width, box[2] + 1), min(im.height, box[3] + 1)
    buf = io.BytesIO()
    im.crop((x0, y0, x1, y1)).save(buf, "PNG", optimize=True)
    sx, sy = page.rect.width / pix.width, page.rect.height / pix.height
    return (x0 * sx, y0 * sy, x1 * sx, y1 * sy), buf.getvalue()


def _layer_worker(args):
    src, pages, zoom, vector, masks, dpi = args
    doc = _open(src)
    out = []
    for p in pages:
        found = _painted(doc[p], zoom)
        if found is None:
            out.append((p, None))
            continue
        rect, png = found
        svg = crop_svg(_convert_safe(doc, p, masks, dpi, {}), rect) if vector else None
        out.append((p, (rect, svg, png)))
    doc.close()
    return out


def layer_pictures(pdf, pages, zoom=3, vector=True, workers=None, masks="raster", dpi=300):
    """Cropped pictures of pages that paint only part of the page.

    For each page: None if it paints nothing, else (rect, svg, png).  rect
    (x0, y0, x1, y1, PDF points) is the painted area from a transparent
    render at `zoom` with a one-pixel margin; png is that render cropped to
    rect (RGBA, the fallback for viewers without SVG); svg is the page as by
    page_to_svg (exact gradients, raster islands only for soft masks) with
    its viewBox cropped to rect, or None if vector=False.  Runs in parallel.
    """
    if isinstance(pdf, pymupdf.Document):
        src = pdf.tobytes()
    elif isinstance(pdf, (bytes, bytearray)):
        src = bytes(pdf)
    else:
        src = str(pdf)
    pages = list(pages)
    if not pages:
        return []
    workers = workers or min(len(pages), os.cpu_count() or 1, 16)
    chunks = [pages[i::workers] for i in range(workers)]
    jobs = [(src, c, zoom, vector, masks, dpi) for c in chunks if c]
    results = {}
    if len(jobs) <= 1:
        parts = [_layer_worker(j) for j in jobs]
    else:
        with ProcessPoolExecutor(len(jobs)) as ex:
            parts = list(ex.map(_layer_worker, jobs))
    for part in parts:
        results.update(part)
    return [results[p] for p in pages]


def _page_list(spec, n):
    if not spec:
        return list(range(n))
    out = []
    for part in spec.split(","):
        if "-" in part:
            a, b = part.split("-")
            out += range(int(a) - 1, int(b))
        else:
            out.append(int(part) - 1)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("pdf")
    ap.add_argument("outdir")
    ap.add_argument("--pages", help="1-based, e.g. 1,4-6")
    ap.add_argument("--masks", choices=("raster", "vector"), default="raster")
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--workers", type=int)
    a = ap.parse_args()
    out = Path(a.outdir)
    out.mkdir(parents=True, exist_ok=True)
    with pymupdf.open(a.pdf) as d:
        pages = _page_list(a.pages, d.page_count)
    stats = []
    svgs = pages_to_svg(a.pdf, pages, workers=a.workers, masks=a.masks, dpi=a.dpi, stats=stats)
    total = 0
    for p, svg, st in zip(pages, svgs, stats):
        (out / f"page-{p + 1:03d}.svg").write_bytes(svg)
        total += len(svg)
        print(f"page {p + 1:3d}: {len(svg) / 1024:8.1f} KiB  (MuPDF {st['mupdf_bytes'] / 1024:7.1f})"
              f"  gradients {st['gradients']:3d}/{st['gradient_defs']:3d} defs"
              f"  islands {st['islands']:2d}  masks {st['masks']}  images {st['images']}")
    print(f"total {total / 1024:.1f} KiB")


if __name__ == "__main__":
    sys.exit(main())
