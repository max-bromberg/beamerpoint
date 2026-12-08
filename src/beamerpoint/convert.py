"""PDF -> PPTX conversion.

Every PDF page becomes one slide with
  * a full-slide vector picture (SVG, with a PNG fallback for viewers that
    lack SVG support) holding everything except text: theme, diagrams and
    plots, as in the PDF;
  * native PowerPoint text boxes for all text, at the positions the PDF uses,
    with manual line breaks where LaTeX broke lines (or, with text="vector",
    the text kept as exact outlines in the picture). The frame title fills the
    slide's title placeholder, so titles show in the outline and slide sorter;
  * clickable links: every PDF link annotation becomes an invisible hotspot
    with the matching PowerPoint action (jump to slide, open URL, or
    next/previous/first/last/last-viewed slide);
  * optionally (shapes=True) diagrams and plots as native, editable shapes.
    The slide is then a stack of layers in exact PDF painting order (see
    add_layers): native shapes, cropped pictures of what could not be
    converted, and raster images as plain pictures.  No full-slide picture
    remains unless something really paints the whole page.

check() verifies the result against the PDF: same characters per slide,
same line breaks, every box on the slide, every link converted.
"""

import math
import re
import tempfile
from collections import Counter
from pathlib import Path

import pymupdf
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

import io

from .svg import layer_pictures, pages_to_svg

SLIDE_W = 12192000            # 13.333 in, the PowerPoint 16:9 default
FALLBACK_ZOOM = 3             # PNG fallback for SVG: 453 pt -> 1361 px
RASTER_ZOOM = 6               # --raster: 453 pt -> 2721 px, about 200 dpi
SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
SVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
TEXT_FLAGS = (pymupdf.TEXT_PRESERVE_IMAGES | pymupdf.TEXT_MEDIABOX_CLIP)
HORIZONTAL = (1.0, 0.0)

# Helvetica (Nimbus Sans in TeX) and Arial share widths, so Base-14 metrics
# predict how PowerPoint will wrap.
METRICS = {(f, b, i): pymupdf.Font(n) for (f, b, i), n in {
    ("Arial", 0, 0): "helv", ("Arial", 1, 0): "hebo",
    ("Arial", 0, 1): "heit", ("Arial", 1, 1): "hebi",
    ("Times New Roman", 0, 0): "tiro", ("Times New Roman", 1, 0): "tibo",
    ("Times New Roman", 0, 1): "tiit", ("Times New Roman", 1, 1): "tibi",
    ("Courier New", 0, 0): "cour", ("Courier New", 1, 0): "cobo",
    ("Courier New", 0, 1): "coit", ("Courier New", 1, 1): "cobi"}.items()}


# ------------------------------------------------------------------ reading
def span_style(s):
    f = re.sub(r"^[A-Z]{6}\+", "", s["font"])          # drop subset prefix
    if f.startswith(("SFTT", "CMTT", "LMMono", "NimbusMono", "Courier")) or re.search(
            r"Mono|Typewriter|Code", f):
        face = "Courier New"
    elif f.startswith(("CMR", "SFRM", "LMRoman", "NimbusRom", "Times", "CMBX",
                       "CMTI", "SFTI", "SFBX")):
        face = "Times New Roman"
    else:                                              # Nimbus Sans, CMSS, math
        face = "Arial"
    bold = bool(re.search(r"Bold|Bd|Black|Heavy|Semibold", f)) or f.startswith(
        ("CMBX", "CMSSBX", "SFBX", "SFSX"))
    italic = bool(re.search(r"Ital|Obli|Slant", f)) or f.startswith(
        ("CMMI", "CMSSI", "CMTI", "SFTI", "SFSI"))
    return dict(face=face, bold=bold, italic=italic, size=s["size"],
                color=s["color"] & 0xFFFFFF, alpha=s.get("alpha", 255))


def along(bbox, d):
    """Extent of a bbox along text direction d."""
    xs = (bbox[0], bbox[2])
    ys = (bbox[1], bbox[3])
    proj = [x * d[0] + y * d[1] for x in xs for y in ys]
    return min(proj), max(proj)


# TeX font glyph names that the Adobe glyph list does not know.
TEX_GLYPHS = {
    "summation": "\u2211", "product": "\u220f", "coproduct": "\u2210",
    "integral": "\u222b", "contintegral": "\u222e", "union": "\u22c3",
    "intersection": "\u22c2", "unionmulti": "\u228e", "unionsq": "\u2294",
    "logicaland": "\u22c0", "logicalor": "\u22c1", "circledot": "\u2a00",
    "circleplus": "\u2a01", "circlemultiply": "\u2a02", "radical": "\u221a",
    "parenleft": "(", "parenright": ")", "bracketleft": "[", "bracketright": "]",
    "braceleft": "{", "braceright": "}", "angbracketleft": "\u27e8",
    "angbracketright": "\u27e9", "floorleft": "\u230a", "floorright": "\u230b",
    "ceilingleft": "\u2308", "ceilingright": "\u2309", "slash": "/",
    "backslash": "\\", "bar": "|", "bardbl": "\u2016", "hatwide": "\u0302",
    "tildewide": "\u0303", "arrowup": "\u2191", "arrowdown": "\u2193",
    "minus": "\u2212", "multiply": "\u00d7", "lessequal": "\u2264",
    "greaterequal": "\u2265", "negationslash": "\u0338", "infinity": "\u221e",
    "openbullet": "\u25e6", "triangleright": "\u25b8", "circlecopyrt": "\u25cb",
    "ff": "ff", "fi": "fi", "fl": "fl", "ffi": "ffi", "ffl": "ffl",
}
_glyph_cache = {}


def type1_glyph_names(doc, xref):
    """Glyph names of an embedded Type 1 font, in glyph-index order."""
    if xref in _glyph_cache:
        return _glyph_cache[xref]
    names = []
    try:
        name, ext, kind, buf = doc.extract_font(xref)
        if kind == "Type1" and b"eexec" in buf:
            i = buf.index(b"eexec") + 5
            while buf[i:i + 1] in b"\r\n \t":
                i += 1
            data = buf[i:]
            if re.fullmatch(rb"[0-9A-Fa-f\s]{16,}", data[:64]):     # hex eexec
                data = bytes.fromhex(re.sub(rb"[^0-9A-Fa-f]", b"",
                                            data.split(b"0000000000")[0]).decode())
            r, out = 55665, bytearray()
            for c in data:
                out.append(c ^ (r >> 8))
                r = ((c + r) * 52845 + 22719) & 0xFFFF
            plain = bytes(out[4:]).decode("latin-1")
            if "/CharStrings" in plain:
                names = re.findall(r"/([^\s/{}()<>\[\]]+) \d+ (?:RD|-\|)",
                                   plain.split("/CharStrings", 1)[1])
    except Exception:
        names = []
    _glyph_cache[xref] = names
    return names


def glyph_to_unicode(name):
    if name in TEX_GLYPHS:
        return TEX_GLYPHS[name]
    base = re.sub(r"(text|display|big+|Big+|bigg|Bigg|ex|bt|tp|mid|bot|top)$", "", name)
    if base in TEX_GLYPHS:
        return TEX_GLYPHS[base]
    u = pymupdf.glyph_name_to_unicode(name)
    return chr(u) if u and u != 0xFFFD else None


def repair_unmapped(page, lines):
    """Replace U+FFFD (glyphs without a ToUnicode entry) using glyph names."""
    if not any("\ufffd" in l["text"] for l in lines):
        return
    xrefs = {re.sub(r"^[A-Z]{6}\+", "", f[3]): f[0] for f in page.get_fonts()}
    fixes = []                                   # (x, y, replacement)
    for t in page.get_texttrace():
        font = re.sub(r"^[A-Z]{6}\+", "", t["font"])
        for uni, gid, origin, bbox in t["chars"]:
            if uni == 0xFFFD and font in xrefs:
                names = type1_glyph_names(page.parent, xrefs[font])
                rep = glyph_to_unicode(names[gid]) if 0 <= gid < len(names) else None
                if rep:
                    fixes.append((origin[0], origin[1], rep))
    for l in lines:
        for s in l["spans"]:
            if "\ufffd" not in s["text"]:
                continue
            x0, y0, x1, y1 = s["bbox"]
            mine = sorted(f for f in fixes if x0 - 1 <= f[0] <= x1 + 1 and y0 - 2 <= f[1] <= y1 + 2)
            chars = list(s["text"])
            for i, c in enumerate(chars):
                if c == "\ufffd" and mine:
                    chars[i] = mine.pop(0)[2]
            s["text"] = "".join(chars)
        l["text"] = "".join(s["text"] for s in l["spans"])


def read_page(page):
    """Text lines (with spans) and small images, which Beamer uses as bullets."""
    lines, balls = [], []
    for b in page.get_text("dict", flags=TEXT_FLAGS)["blocks"]:
        if b["type"] == 1:
            x0, y0, x1, y1 = b["bbox"]
            if x1 - x0 < 9 and y1 - y0 < 9:
                balls.append(b["bbox"])
            continue
        for l in b["lines"]:
            d = tuple(round(v, 3) for v in l["dir"])
            for spans in split_baselines([s for s in l["spans"]
                                          if s["text"] and not vector_font(s)], d):
                for s in spans:
                    s["text"] = fix_symbols(s)
                text = "".join(s["text"] for s in spans)
                if not text.strip():
                    continue
                # the baseline is the largest text's, not the longest run's:
                # in "T_wait" the subscript is the longer run
                main = max(spans, key=lambda s: (round(s["size"], 1), len(s["text"].strip())))
                bbox = (min(s["bbox"][0] for s in spans), min(s["bbox"][1] for s in spans),
                        max(s["bbox"][2] for s in spans), max(s["bbox"][3] for s in spans))
                lines.append(dict(bbox=bbox, dir=d, spans=spans, size=main["size"],
                                  base=main["origin"][1], origin=main["origin"],
                                  text=text))
    repair_unmapped(page, lines)
    return drop_shadows(lines), balls


VECTOR_FONTS = ("CMEX",)      # big operators, radicals, big delimiters: kept as outlines


def vector_font(span):
    return span["font"].split("+")[-1].startswith(VECTOR_FONTS)


def strip_text(page):
    """Delete the page's glyphs, except fonts in VECTOR_FONTS.

    TeX's math-extension glyphs (display sums, integrals, radicals, big
    delimiters) are drawn far larger than their font size and hang from
    their origin; as text they come out small and misplaced, so they stay
    in the graphics layer. Redactions are tiny probes at each glyph (center,
    then near the baseline), since a glyph is removed if any probe hits it
    and these glyphs' boxes overlap their neighbours."""
    if not any(vector_font(s) for b in page.get_text("dict", flags=TEXT_FLAGS)["blocks"]
               for l in b.get("lines", []) for s in l["spans"]):
        page.add_redact_annot(page.rect)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                              graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                              text=pymupdf.PDF_REDACT_TEXT_REMOVE)
        return
    probes = (lambda c: ((c["bbox"][0] + c["bbox"][2]) / 2, (c["bbox"][1] + c["bbox"][3]) / 2),
              lambda c: (c["origin"][0] + 0.6, c["origin"][1] - 0.7),
              lambda c: ((c["bbox"][0] + c["bbox"][2]) / 2,
                         c["origin"][1] - 0.25 * (c["bbox"][3] - c["bbox"][1])))
    for probe in probes:
        chars = [c for b in page.get_text("rawdict", flags=TEXT_FLAGS)["blocks"]
                 for l in b.get("lines", []) for s in l["spans"] if not vector_font(s)
                 for c in s["chars"] if not c["c"].isspace()]
        if not chars:
            return
        for c in chars:
            x, y = probe(c)
            page.add_redact_annot(pymupdf.Rect(x - 0.3, y - 0.3, x + 0.3, y + 0.3))
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                              graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                              text=pymupdf.PDF_REDACT_TEXT_REMOVE)


def split_baselines(spans, d):
    """MuPDF puts text that merely overlaps vertically on one line: stacked axis
    labels ("2" above "1" read as "12"), a fraction's numerator next to the
    previous denominator. Keep sub/superscripts; split off everything else
    whose baseline differs."""
    if not spans or d != HORIZONTAL:
        return [spans]
    main = max(spans, key=lambda s: len(s["text"].strip()) * s["size"])
    y0, size = main["origin"][1], main["size"]
    keep, rest = [], []
    for s in spans:
        dy = abs(s["origin"][1] - y0)
        script = s["size"] < 0.85 * size and dy < 0.7 * size
        (keep if dy <= 0.45 * size or script else rest).append(s)
    out = [keep]
    if rest:
        out += split_baselines(rest, d)
    return out


DOUBLE_STRUCK = {"C": "\u2102", "H": "\u210d", "N": "\u2115", "P": "\u2119",
                 "Q": "\u211a", "R": "\u211d", "Z": "\u2124"}


def fix_symbols(span):
    """Glyphs that extract as the wrong character, or render as emoji."""
    t, f = span["text"], span["font"]
    if re.search(r"MSBM|bbold|dsrom", f, re.I):           # \mathbb{R} reads as "R"
        t = "".join(DOUBLE_STRUCK.get(c) or (chr(0x1D538 + ord(c) - 65) if "A" <= c <= "Z"
                                             else c) for c in t)
    # U+25B6 (Beamer's \blacktriangleright bullet) is an emoji: LibreOffice and
    # some PowerPoint fonts draw a colored button. U+25BA has no emoji form.
    return t.replace("\u25b6", "\u25ba")


def drop_shadows(lines):
    """Shadowed text is drawn twice, slightly offset; keep the copy on top."""
    out = []
    for i, a in enumerate(lines):
        top = next((b for b in lines[i + 1:] if b["text"] == a["text"]
                    and abs(a["bbox"][0] - b["bbox"][0]) < 2
                    and abs(a["bbox"][1] - b["bbox"][1]) < 2), None)
        if top is not None:
            top["shadow"] = True
        else:
            out.append(a)
    return out


def starts_item(line, balls):
    x0, y0, x1, y1 = line["bbox"]
    return any(bx1 <= x0 + 1 and x0 - bx1 < 12 and by0 < y1 and by1 > y0
               for bx0, by0, bx1, by1 in balls)


def group_paragraphs(lines, balls):
    """Join consecutive lines that belong to one paragraph."""
    groups = []
    for l in lines:
        g = groups[-1] if groups else None
        if g and l["dir"] == HORIZONTAL and g[0]["dir"] == HORIZONTAL:
            p = g[-1]
            pitch = l["base"] - p["base"]
            left = abs(l["bbox"][0] - p["bbox"][0]) < 1.5
            center = abs((l["bbox"][0] + l["bbox"][2]) - (p["bbox"][0] + p["bbox"][2])) < 3
            kind = "l" if left else "c" if center else None
            if (kind and abs(l["size"] - p["size"]) < 0.3
                    and span_style(l["spans"][0])["color"] == span_style(p["spans"][0])["color"]
                    and 0.9 * l["size"] < pitch < 1.45 * l["size"]
                    and (len(g) < 2 or abs(pitch - (p["base"] - g[-2]["base"])) < 0.5)
                    and not starts_item(l, balls)
                    and g[0].setdefault("align", kind) == kind):
                g.append(l)
                continue
        groups.append([l])
    for g in groups:
        g[0].setdefault("align", "l")
    return groups


# ------------------------------------------------------------- text layout
def line_runs(line):
    """(text, style, baseline-shift) runs for one line, with TeX gaps as spaces."""
    runs, prev = [], None
    for s in line["spans"]:
        st = span_style(s)
        t = s["text"]
        lo, hi = along(s["bbox"], line["dir"])
        if prev is not None:
            plo, phi = prev
            if (lo - phi > 0.12 * line["size"] and not runs[-1][0][-1:].isspace()
                    and not t[:1].isspace()):
                t = " " + t                    # math spacing has no space glyph
        prev = (lo, hi)
        # Substitute fonts (Arial for CM Sans, Courier New for CM Typewriter)
        # are wider or narrower: letter-space the run to the PDF's width.
        n = len(s["text"])
        if n > 1 and line["dir"] == HORIZONTAL:
            font = METRICS[(st["face"], int(st["bold"]), int(st["italic"]))]
            natural = font.text_length(s["text"], fontsize=s["size"])
            if natural > 0 and abs((hi - lo) / natural - 1) > 0.02:
                st["spc"] = ((hi - lo) - natural) / n
        shift = 0
        dy = s["origin"][1] - line["base"]
        if line["dir"] == HORIZONTAL and s["size"] < 0.85 * line["size"] \
                and abs(dy) > 0.15 * line["size"]:
            shift = 30000 if dy < 0 else -25000
        runs.append([t, st, shift])
    return runs


BREAK = "\v"                  # run text that stands for a manual line break
OPTIONS = {"breaks": "pdf"}   # set by convert()


def paragraph_runs(group, breaks=None):
    """Runs for a whole paragraph.

    breaks="pdf": lines end with manual line breaks where the PDF breaks them,
    hyphens included. breaks="auto": lines are joined with spaces (TeX
    hyphenation undone) and PowerPoint wraps the paragraph itself.
    """
    breaks = breaks or OPTIONS["breaks"]
    out = []
    for i, line in enumerate(group):
        runs = line_runs(line)
        if i and breaks == "pdf":
            out[-1][0] = out[-1][0].rstrip()
            runs[0][0] = runs[0][0].lstrip()
            out.append([BREAK, runs[0][1], 0])
        elif i:
            prev = out[-1][0].rstrip()
            out[-1][0] = prev
            if prev.endswith("-") and prev[-2:-1].isalpha() and runs[0][0][:1].islower():
                out[-1][0] = prev[:-1]               # hyphenated word
            elif not prev.endswith(("-", "/", "–")):
                runs[0][0] = " " + runs[0][0].lstrip()
        out.extend(runs)
    if out:
        out[-1][0] = out[-1][0].rstrip()
    return out


def text_width(runs):
    w = 0.0
    for t, st, shift in runs:
        font = METRICS[(st["face"], int(st["bold"]), int(st["italic"]))]
        size = st["size"] * (0.7 if shift else 1)
        w += font.text_length(t, fontsize=size) + st.get("spc", 0) * len(t)
    return w


def wrap_count(runs, width):
    """Lines PowerPoint needs for these runs at this width (greedy wrapping)."""
    words, cur = [], []
    for t, st, shift in runs:
        for piece in re.split(r"( )", t):
            if piece == " ":
                words.append(cur)
                cur = []
            elif piece:
                cur.append((piece, st, shift))
    words.append(cur)
    space = METRICS[("Arial", 0, 0)].text_length(" ", fontsize=runs[0][1]["size"])
    n, used = 1, 0.0
    for wd in words:
        w = text_width(wd)
        if used and used + space + w > width + 0.01:
            n, used = n + 1, w
        else:
            used += (space if used else 0) + w
    return n


def wrap_width(group):
    """A box width that reproduces the PDF's line breaks, with some slack."""
    widths = [text_width(line_runs(l)) for l in group]
    need = max(max(widths), max(l["bbox"][2] - l["bbox"][0] for l in group))
    limit = math.inf
    for i in range(len(group) - 1):           # the next word must not fit
        nxt = paragraph_runs(group[i + 1:i + 2])[0][0].split(" ")[0]
        st = group[i + 1]["spans"][0]
        font = METRICS[(span_style(st)["face"], int(span_style(st)["bold"]),
                        int(span_style(st)["italic"]))]
        limit = min(limit, widths[i] + font.text_length(" " + nxt, fontsize=st["size"]))
    slack = 0.02 * need + 2
    return min(need + slack, max(need + 0.5, limit - 0.5))


# --------------------------------------------------------------- pptx output
def add_background(slide, png_path, svg_bytes, idx, w, h, descr):
    pic = slide.shapes.add_picture(str(png_path), 0, 0, w, h)
    pic.name = "Slide graphics"
    pic._element.find(qn("p:nvPicPr")).find(qn("p:cNvPr")).set("descr", descr)
    if svg_bytes is not None:
        _attach_svg(slide, pic, svg_bytes)
    # Lock it so clicks and drags while editing text do not move it.
    nv = pic._element.find(qn("p:nvPicPr")).find(qn("p:cNvPicPr"))
    locks = nv.find(qn("a:picLocks"))
    if locks is None:
        locks = etree.SubElement(nv, qn("a:picLocks"))
    for key in ("noGrp", "noMove", "noResize"):
        locks.set(key, "1")
    tree = slide.shapes._spTree                 # send to back
    tree.remove(pic._element)
    tree.insert(2, pic._element)


def add_shadow(run):
    rpr = run._r.get_or_add_rPr()
    eff = etree.Element(qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"), blurRad="0", dist="19050",
                          dir="2700000", algn="tl", rotWithShape="0")
    clr = etree.SubElement(sh, qn("a:srgbClr"), val="000000")
    etree.SubElement(clr, qn("a:alpha"), val="55000")
    # schema order in rPr: ln, fill, effectLst, ..., latin, ea, cs
    anchor = next((rpr.find(qn(t)) for t in ("a:highlight", "a:latin", "a:ea", "a:cs",
                                             "a:sym", "a:hlinkClick")
                   if rpr.find(qn(t)) is not None), None)
    if anchor is not None:
        anchor.addprevious(eff)
    else:
        rpr.append(eff)


def fill_frame(tf, group, k, wrap):
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    par = tf.paragraphs[0]
    for r in list(par.runs):
        r._r.getparent().remove(r._r)
    par.alignment = PP_ALIGN.CENTER if group[0]["align"] == "c" else PP_ALIGN.LEFT
    if len(group) > 1:
        pitch = (group[-1]["base"] - group[0]["base"]) / (len(group) - 1)
        par.line_spacing = Pt(round(pitch * k, 1))
    shadow = any(l.get("shadow") for l in group)
    for t, st, shift in paragraph_runs(group):
        if t == BREAK:
            par.add_line_break()
            continue
        r = par.add_run()
        r.text = t
        f = r.font
        f.name = st["face"]
        f.size = Pt(round((group[0]["size"] if shift else st["size"]) * k * 2) / 2)
        f.bold, f.italic = st["bold"], st["italic"]
        f.color.rgb = RGBColor.from_string(f"{st['color']:06X}")
        rpr = r._r.get_or_add_rPr()
        if st.get("alpha", 255) < 250:      # TikZ opacity, faded text
            clr = rpr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
            etree.SubElement(clr, qn("a:alpha"), val=str(round(st["alpha"] / 255 * 100000)))
        if st.get("spc") and not shift:     # hundredths of a point
            rpr.set("spc", str(round(st["spc"] * k * 100)))
        rpr.set("lang", "en-US")
        rpr.set("kern", "0")        # wrap with plain advance widths, as measured
        if shift:
            r._r.get_or_add_rPr().set("baseline", str(shift))
        if shadow:
            add_shadow(r)


def place_group(slide, group, k, title_ph=None):
    emu = lambda v: Emu(int(round(v * k * 12700)))
    first, last = group[0], group[-1]
    size = first["size"]

    if first["dir"] != HORIZONTAL:              # rotated, e.g. y-axis titles
        bx0, by0, bx1, by1 = first["bbox"]
        cx, cy = (bx0 + bx1) / 2, (by0 + by1) / 2
        angle = math.degrees(math.atan2(-first["dir"][1], first["dir"][0]))
        length = text_width(line_runs(first)) + 0.5 * size
        w, h = (length, 1.2 * size)
        box = slide.shapes.add_textbox(emu(cx - w / 2), emu(cy - h / 2), emu(w), emu(h))
        box.rotation = (-angle) % 360
        first["align"] = "c"
        fill_frame(box.text_frame, group, k, wrap=False)
        box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        return box

    x0 = min(l["bbox"][0] for l in group)
    x1 = max(l["bbox"][2] for l in group)
    multi = len(group) > 1
    pitch = (last["base"] - first["base"]) / (len(group) - 1) if multi else 1.2 * size
    # First baseline below the frame top: the Arial ascent (0.905 em) with
    # single spacing; with exact spacing PowerPoint keeps the descent
    # (0.212 em) below the baseline and gives the rest of the pitch to the top.
    asc = (pitch - 0.212 * size) if multi else 0.905 * size
    top = first["base"] - asc
    height = (last["base"] - first["base"]) + asc + 0.25 * size
    if multi and OPTIONS["breaks"] == "pdf":
        widest = max(max(text_width(line_runs(l)), l["bbox"][2] - l["bbox"][0]) for l in group)
        width = widest * 1.06 + 0.5 * size      # room for kerning/metric differences
        page_w = SLIDE_W / 12700 / k
        width = max(widest + 0.5, min(width, page_w - x0 - 2))
    elif multi:
        width = wrap_width(group)
    else:
        width = max(x1 - x0, text_width(line_runs(first))) + 0.5 * size
    left = x0 - (width - (x1 - x0)) / 2 if first["align"] == "c" else x0

    if title_ph is not None:
        shape = title_ph
        shape.left, shape.top = emu(left), emu(top)
        shape.width, shape.height = emu(width), emu(height)
    else:
        shape = slide.shapes.add_textbox(emu(left), emu(top), emu(width), emu(height))
    fill_frame(shape.text_frame, group, k, wrap=multi)
    shape._layout = dict(group=group, width=width, k=k)
    return shape


JUMPS = {"nextpage": "nextslide", "prevpage": "previousslide",
         "firstpage": "firstslide", "lastpage": "lastslide",
         "goback": "lastslideviewed"}    # GoForward/Find: no PowerPoint equivalent


def link_action(link, npages):
    """('slide', index) | ('url', address) | ('jump', name) | None."""
    target = link.get("page")
    if isinstance(target, int) and 0 <= target < npages and link["kind"] in (
            pymupdf.LINK_GOTO, pymupdf.LINK_NAMED):
        return "slide", target
    if link["kind"] == pymupdf.LINK_URI and link.get("uri"):
        return "url", link["uri"]
    if link["kind"] in (pymupdf.LINK_GOTOR, pymupdf.LINK_LAUNCH) and link.get("file"):
        return "url", link["file"]
    name = (link.get("name") or link.get("nameddest") or "").lower()
    if link["kind"] == pymupdf.LINK_NAMED and name in JUMPS:
        return "jump", JUMPS[name]
    return None


def page_links(page):
    """get_links(), but Named actions keep their name: PyMuPDF turns
    NextPage/PrevPage/FirstPage/LastPage into fixed page numbers and drops
    GoBack/GoForward/Find (the default Beamer navigation bar uses them)."""
    doc, links = page.parent, page.get_links()
    out = []
    for xref, kind, _ in page.annot_xrefs():
        if kind != pymupdf.PDF_ANNOT_LINK or doc.xref_get_key(xref, "A/S")[1] != "/Named":
            continue
        rect = pymupdf.Rect([float(v) for v in
                             doc.xref_get_key(xref, "Rect")[1].strip("[]").split()])
        rect = (rect * page.transformation_matrix).normalize()
        links = [l for l in links if not (abs(l["from"].x0 - rect.x0) < 0.5
                                          and abs(l["from"].y0 - rect.y0) < 0.5)]
        out.append(dict(kind=pymupdf.LINK_NAMED, from_=rect, page=-1,
                        name=doc.xref_get_key(xref, "A/N")[1].lstrip("/")))
        out[-1]["from"] = out[-1].pop("from_")
    return links + out


def add_hotspot(slide, rect, action, slides, k):
    """An invisible rectangle carrying a click action.

    It is filled at 0.001% opacity: shapes without fill are not reliably
    clickable during a slide show.
    """
    emu = lambda v: Emu(int(round(v * k * 12700)))
    x0, y0, x1, y1 = rect
    if x1 - x0 < 0.5 or y1 - y0 < 0.5:
        return None
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, emu(x0), emu(y0),
                                 emu(x1 - x0), emu(y1 - y0))
    sppr = shp._element.spPr
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    clr = sppr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    etree.SubElement(clr, qn("a:alpha"), val="1000")      # 1%: invisible, clickable
    shp.line.fill.background()
    shp.shadow.inherit = False
    # no text style from the theme
    style = shp._element.find(qn("p:style"))
    if style is not None:
        shp._element.remove(style)
    kind, value = action
    if kind == "slide":
        shp.click_action.target_slide = slides[value]
        shp.name = f"Link to slide {value + 1}"
    elif kind == "url":
        shp.click_action.hyperlink.address = value
        shp.name = f"Link to {value}"[:250]
    else:
        cnv = shp._element.find(qn("p:nvSpPr")).find(qn("p:cNvPr"))
        h = etree.SubElement(cnv, qn("a:hlinkClick"))
        h.set(qn("r:id"), "")
        h.set("action", f"ppaction://hlinkshowjump?jump={value}")
        shp.name = f"Link: {value}"
    shp._element.find(qn("p:nvSpPr")).find(qn("p:cNvPr")).set(
        "descr", "Invisible link area")
    return shp


P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
SECTION_EXT = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"


def add_sections(prs, toc):
    """PowerPoint sections from the PDF outline's top level (Beamer sections)."""
    starts = []
    for level, title, page in toc:
        if level == 1 and 1 <= page <= len(prs.slides):
            if starts and starts[-1][1] == page - 1:
                starts[-1] = (title, page - 1)          # same slide: keep the last
            else:
                starts.append((title, page - 1))
    if not starts:
        return
    if starts[0][1] != 0:
        starts.insert(0, ("Title", 0))
    ids = [s.slide_id for s in prs.slides]
    pres = prs.part._element
    ext_lst = pres.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(pres, qn("p:extLst"))
    ext = etree.SubElement(ext_lst, qn("p:ext"), uri=SECTION_EXT)
    lst = etree.SubElement(ext, f"{{{P14}}}sectionLst", nsmap={"p14": P14})
    import uuid
    for i, (title, first) in enumerate(starts):
        last = starts[i + 1][1] if i + 1 < len(starts) else len(ids)
        sec = etree.SubElement(lst, f"{{{P14}}}section", name=title,
                               id="{" + str(uuid.uuid4()).upper() + "}")
        sl = etree.SubElement(sec, f"{{{P14}}}sldIdLst")
        for sid in ids[first:last]:
            etree.SubElement(sl, f"{{{P14}}}sldId", id=str(sid))


def find_title(groups, page_h):
    """The largest horizontal text in the top half of the page (>= 12 pt)."""
    cands = [g for g in groups if g[0]["dir"] == HORIZONTAL
             and g[0]["bbox"][1] < 0.55 * page_h and g[0]["size"] >= 12]
    return max(cands, key=lambda g: (g[0]["size"], -g[0]["bbox"][1])) if cands else None


def run_style(st):
    return (round(st["size"] * 2) / 2, st["face"], st["bold"], st["color"])


def layered_graphics(doc, pages, k, raster=False, gradients="native"):
    """Graphics as in --shapes mode (glyph outlines; stacking layers of native
    shapes, cropped pictures and images) for slides or slide layouts.
    pages: [(host, page number in doc)]. Returns [(native shapes, leftovers)]."""
    from . import shapes as vs
    from .glyphs import add_glyph_shapes, glyph_runs
    glyphs = {}
    for host_, pno in pages:
        p = doc[pno]
        if p.get_text("text").strip():
            glyphs[pno] = glyph_runs(p)
            p.add_redact_annot(p.rect)
            p.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                               graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                               text=pymupdf.PDF_REDACT_TEXT_REMOVE)
    plans = [vs.plan_layers(doc[pno]) for _, pno in pages]
    for plan in plans:
        vs.isolate_layers(plan)
    lpages = [L.page for plan in plans for L in plan.layers if L.kind == "picture"]
    pictures = dict(zip(lpages, layer_pictures(
        doc, lpages, zoom=RASTER_ZOOM if raster else FALLBACK_ZOOM, vector=not raster)))
    out = []
    for (host_, pno), plan in zip(pages, plans):
        out.append(add_layers(host_, plan, pictures, k, gradients))
        if glyphs.get(pno):
            add_glyph_shapes(host_, glyphs[pno], k)
    return out


def build_layouts(prs, plan, k, raster, gradients="native"):
    """One slide layout per chrome set, its chrome built exactly like slide
    graphics in --shapes mode (native shapes, cropped pictures only for what
    cannot be a shape, the background canvas as the layout background), plus
    theme text boxes. Also a plain layout without chrome; returns it."""
    from . import layouts as lay
    hosts = []
    for L in plan.layouts:
        L.slide_layout = lay.new_layout(prs, L.name)
        hosts.append((L.slide_layout, L.rep))
    results = layered_graphics(plan.chrome_doc, hosts, k, raster, gradients) if hosts else []
    for L, (nshapes, leftovers) in zip(plan.layouts, results):
        host = lay._Host(L.slide_layout)
        groups = group_paragraphs(L.text_lines, L.balls) if L.text_lines else []
        for g in groups:
            place_group(host, g, k)
        L.stats = dict(items=len(L.keys), shapes=nshapes, text=len(L.text_lines),
                       pictures=[l["reasons"] for l in leftovers])
    return lay.new_layout(prs, "Beamer plain")


# ------------------------------------------------------- layered (--shapes)
def _lock(pic):
    nv = pic._element.find(qn("p:nvPicPr")).find(qn("p:cNvPicPr"))
    locks = nv.find(qn("a:picLocks"))
    if locks is None:
        locks = etree.SubElement(nv, qn("a:picLocks"))
    for key in ("noGrp", "noMove", "noResize"):
        locks.set(key, "1")


def _add_picture(host, image, x, y, cx, cy):
    """host.shapes.add_picture for slides and slide layouts alike (python-pptx
    cannot add pictures to layouts)."""
    from pptx.oxml.shapes.picture import CT_Picture
    from pptx.shapes.picture import Picture
    _, rid = host.part.get_or_add_image_part(image)
    tree = host.shapes._spTree
    sid = max([int(v) for v in tree.xpath(".//p:cNvPr/@id")] or [1]) + 1
    el = CT_Picture.new_pic(sid, f"Picture {sid}", "", rid, x, y, cx, cy)
    tree.append(el)
    return Picture(el, host.shapes)


def _attach_svg(slide, pic, svg_bytes):
    """Add an SVG version to a picture (PowerPoint shows it, others the PNG)."""
    pkg = slide.part.package
    part = Part(pkg.next_image_partname("svg"), "image/svg+xml", pkg, svg_bytes)
    rid = slide.part.relate_to(part, RT.IMAGE)
    blip = pic._element.find(".//" + qn("a:blip"))
    ext = etree.SubElement(etree.SubElement(blip, qn("a:extLst")), qn("a:ext"), uri=SVG_EXT)
    etree.SubElement(ext, f"{{{SVG_NS}}}svgBlip", nsmap={"asvg": SVG_NS}).set(qn("r:embed"), rid)


def layer_name(reasons, chrome=False):
    """Shape name for a picture of kept items, from their reasons."""
    text = " ".join(reasons)
    if chrome:
        return "Theme graphics"
    if "raster image" in text:
        return "Image"
    if "soft mask" in text:
        return "Soft shadow"
    if "shading" in text:
        return "Gradient"
    if reasons and all(r == "text" for r in reasons):
        return "Math symbol"
    return "Graphics"


def add_layers(slide, plan, pictures, k, gradients="native"):
    """Build the slide's graphics from a shapes.plan_layers() plan, bottom up.

    pictures: {isolated page number: (rect, svg, png) or None} from
    svg.layer_pictures.  Native shapes, cropped pictures and native images
    are inserted at the back of the slide in the plan's layer order, so text
    boxes and link hotspots added later stay on top.  Returns (number of
    native shapes, leftovers): one dict(kind, name, reasons, bbox) per
    picture, i.e. everything that is not a native shape.
    """
    from . import shapes as vs
    tree = slide.shapes._spTree
    pos = tree[1]                               # grpSpPr: insert above it = bottom
    emu = lambda v: Emu(int(round(v * k * 12700)))
    W, H = plan.page_rect.width, plan.page_rect.height
    gnum, count, leftovers = [0], 0, []
    if plan.background is not None:             # the page's opaque base fill
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(
            *(max(0, min(255, round(c * 255))) for c in plan.background))
    for L in plan.layers:
        if L.kind == "shapes":
            n, pos = vs.insert_shapes(tree, pos, L.items, k, gnum=gnum, gradients=gradients)
            count += n
            continue
        reasons = L.reasons()
        name = layer_name(reasons, L.chrome)
        if L.kind == "image":
            it = L.items[0]
            data, ext, (cx, cy), (w, h), rot, flip = vs.image_picture(it, plan.doc)
            pic = _add_picture(slide, io.BytesIO(data), emu(cx - w / 2), emu(cy - h / 2),
                               emu(w), emu(h))
            if abs(rot) > 1e-3 and abs(rot - 360) > 1e-3:
                pic.rotation = rot
            if flip:
                pic._element.spPr.find(qn("a:xfrm")).set("flipH", "1")
            if it.ca < 0.999:
                etree.SubElement(pic._element.find(".//" + qn("a:blip")), qn("a:alphaModFix"),
                                 amt=str(int(round(it.ca * 100000))))
            box = L.bbox
        else:
            found = pictures.get(L.page)
            if found is None:
                continue                        # paints nothing
            box, svg_bytes, png = found
            x0, y0, x1, y1 = box
            pic = _add_picture(slide, io.BytesIO(png), emu(x0), emu(y0),
                               emu(x1) - emu(x0), emu(y1) - emu(y0))
            if svg_bytes is not None:
                _attach_svg(slide, pic, svg_bytes)
            if (x1 - x0) * (y1 - y0) > 0.9 * W * H:
                _lock(pic)                      # a backdrop: not moved by accident
        pic.name = name
        pic._element.find(qn("p:nvPicPr")).find(qn("p:cNvPr")).set(
            "descr", "Raster image from the PDF (original pixels)" if L.kind == "image"
            else "Not converted to shapes: " + ", ".join(
                f"{r} ({c})" if c > 1 else r for r, c in reasons.items()))
        tree.remove(pic._element)
        pos.addnext(pic._element)
        pos = pic._element
        leftovers.append(dict(kind=L.kind, name=name, reasons=reasons, bbox=box))
    return count, leftovers


def convert(src, dst, text="native", raster=False, links=True, breaks="pdf",
            shapes=False, workdir=None, layouts=True, gradients="native"):
    if gradients not in ("native", "bands"):
        raise ValueError("gradients must be 'native' or 'bands'")
    OPTIONS["breaks"] = breaks
    doc = pymupdf.open(src)
    pw, ph = doc[0].rect.width, doc[0].rect.height
    slide_w, slide_h = Emu(SLIDE_W), Emu(int(round(SLIDE_W * ph / pw)))
    k = (slide_w / 12700) / pw                  # PDF pt -> slide pt

    bare = pymupdf.open(src)                    # graphics layer
    for p in bare:
        for a in list(p.annots()):              # links etc. are rebuilt natively
            p.delete_annot(a)
        for l in p.get_links():
            p.delete_link(l)
        if text == "native":                    # delete all glyphs ...
            strip_text(p)                       # ... except display-math symbols
    chrome = None
    if layouts:                                 # theme chrome -> slide layouts
        from . import layouts as lay
        saved = bare.tobytes()
        try:
            chrome = lay.find_chrome(bare)
        except Exception as e:                  # safety net: keep chrome on the slides
            print(f"warning: theme layouts skipped ({type(e).__name__}: {e})")
            bare = pymupdf.open("pdf", saved)
    page_lines = [read_page(p) if text == "native" else ([], []) for p in doc]
    if chrome is not None and text == "native":
        lay.text_chrome(chrome, [pl[0] for pl in page_lines], ph)
        for L in chrome.layouts:
            L.balls = page_lines[L.rep][1]
    if shapes:
        from . import shapes as vs

    prs = Presentation()
    prs.slide_width, prs.slide_height = slide_w, slide_h
    meta = doc.metadata or {}
    prs.core_properties.title = meta.get("title") or Path(src).stem
    prs.core_properties.author = meta.get("author") or ""
    report = []

    tmp = Path(workdir or tempfile.mkdtemp())
    if chrome is not None:
        plain = build_layouts(prs, chrome, k, raster, gradients)
        page_layout = [L.slide_layout if L else plain for L in chrome.page_layout]
    else:
        page_layout = [prs.slide_layouts[5]] * len(doc)       # "Title Only"
    slides = [prs.slides.add_slide(page_layout[n]) for n in range(len(doc))]
    for slide in slides:                        # body placeholders stay on layouts
        for shp in list(slide.placeholders):
            if shp.placeholder_format.idx != 0:
                shp._element.getparent().remove(shp._element)
    layout_info = {}
    descr = ("Slide graphics: theme, diagrams and plots" if text == "native"
             else "Slide content as vector graphics")
    # Text still in the graphics layer (display-math operators; all text with
    # text="vector") becomes native glyph-outline shapes in shapes mode. It is
    # taken out first, so leftover text never blocks or splits path layers.
    glyphs = [None] * len(doc)
    if shapes:
        from .glyphs import glyph_runs
        for i, p in enumerate(bare):
            if p.get_text("text").strip():
                glyphs[i] = glyph_runs(p)
                p.add_redact_annot(p.rect)
                p.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                                   graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                                   text=pymupdf.PDF_REDACT_TEXT_REMOVE)
    if shapes:
        repeated = vs.repeated_paths(bare)      # theme chrome gets its own layers
        # Stacking layers: native shapes and cropped pictures in painting order.
        plans = [vs.plan_layers(bare[n], repeated) for n in range(len(doc))]
        for plan in plans:
            vs.isolate_layers(plan)             # appends one page per picture layer
        lpages = [L.page for plan in plans for L in plan.layers if L.kind == "picture"]
        pictures = dict(zip(lpages, layer_pictures(
            bare, lpages, zoom=RASTER_ZOOM if raster else FALLBACK_ZOOM, vector=not raster)))
    else:
        # One full-slide picture per page, as SVG with exact gradients (svg.py).
        plans = [None] * len(doc)
        svgs = [None] * len(doc) if raster else pages_to_svg(bare)
    for n, page in enumerate(doc):
        if abs(page.rect.width / page.rect.height - pw / ph) > 0.01:
            print(f"warning: page {n + 1} has a different size; it is scaled to fit")
        kp = (slide_w / 12700) / page.rect.width
        slide = slides[n]
        plan = plans[n]
        leftovers = None
        if plan is not None:
            nshapes, leftovers = add_layers(slide, plan, pictures, kp, gradients)
        else:
            png = tmp / f"bg-{n + 1:03d}.png"
            zoom = RASTER_ZOOM if raster else FALLBACK_ZOOM
            on_layout = chrome is not None and chrome.page_layout[n] is not None
            bare[n].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=on_layout).save(png)
            add_background(slide, png, svgs[n], n + 1, slide_w, slide_h, descr)
        if glyphs[n]:                           # glyph outlines above graphics
            from .glyphs import add_glyph_shapes
            add_glyph_shapes(slide, glyphs[n], kp)

        hotspots = []
        if links:
            for l in page_links(page):
                act = link_action(l, len(doc))
                r = l.get("from")
                if act and r is not None and not r.is_empty and not r.is_infinite:
                    r = r & page.rect
                    hs = add_hotspot(slide, tuple(r), act, slides, kp)
                    if hs is not None:
                        hotspots.append((tuple(r), act))
        if text == "vector":
            slide.shapes.title._element.getparent().remove(slide.shapes.title._element)
            report.append(dict(page=page, lines=[], shapes=[], links=hotspots,
                               pdf_links=page_links(page), leftovers=leftovers))
            continue

        lines, balls = page_lines[n]
        mine = [l for l in lines if not l.get("layout")]     # the rest is on the layout
        groups = group_paragraphs(mine, balls)
        title = find_title(groups, page.rect.height)
        ph_shape = slide.shapes.title
        boxes = [place_group(slide, g, kp, ph_shape if g is title else None)
                 for g in groups]
        if title is None:
            ph_shape._element.getparent().remove(ph_shape._element)
        for g, box in zip(groups, boxes):
            if len(g) == 1 and g[0].get("number"):
                lay.make_placeholder(box, "sldNum", n)
            elif len(g) == 1 and g[0].get("footer"):
                lay.make_placeholder(box, "ftr")
        if chrome is not None:
            L = chrome.page_layout[n]
            info = layout_info.setdefault(id(page_layout[n]), dict(titles=[], bodies=[]))
            if title is not None:
                info["titles"].append((ph_shape.left, ph_shape.top, ph_shape.width,
                                       ph_shape.height,
                                       run_style(span_style(title[0]["spans"][0]))))
            info["bodies"] += [run_style(span_style(g[0]["spans"][0])) for g in groups
                               if g is not title and g[0]["dir"] == HORIZONTAL
                               and not g[0].get("number") and not g[0].get("footer")]
            if L is not None and L.number_slot and "number" not in info:
                num = next((g[0] for g in groups if g[0].get("number")), None)
                if num is not None:
                    b = next(b for g, b in zip(groups, boxes) if g[0] is num)
                    info["number"] = (b.left + b.width, b.top, b.height,
                                      run_style(span_style(num["spans"][0])))
            if L is not None and L.footer_slot is not None and "footer" not in info:
                b = next((b for g, b in zip(groups, boxes) if g[0].get("footer")), None)
                if b is not None:
                    g = next(g for g, bb in zip(groups, boxes) if bb is b)
                    info["footer"] = (b.left + b.width // 2, b.top, b.height,
                                      run_style(span_style(g[0]["spans"][0])))
        tree = slide.shapes._spTree             # hotspots above the text
        for el in [e for e in tree if e.tag == qn("p:sp")
                   and (e.find(qn("p:nvSpPr")).find(qn("p:cNvPr")).get("descr")
                        == "Invisible link area")]:
            tree.remove(el)
            tree.append(el)
        report.append(dict(page=page, lines=lines, shapes=boxes, links=hotspots,
                           pdf_links=page_links(page), leftovers=leftovers,
                           native_shapes=nshapes if plan is not None else 0,
                           fallback=plan.fallback if plan is not None else None))

    if chrome is not None:
        made = [L.slide_layout for L in chrome.layouts] + [plain]
        for layout in made:
            info = layout_info.get(id(layout), dict(titles=[], bodies=[]))
            L = next((L for L in chrome.layouts if L.slide_layout is layout), None)
            boxes = [chrome.ops[L.rep].keys[key].bbox for key in L.keys] if L else []
            lay.configure_placeholders(layout, k, pw, ph, info["titles"], info["bodies"],
                                       boxes, info.get("number"), info.get("footer"))
        lay.remove_default_layouts(prs, keep=made)
        prs.chrome = chrome
    add_sections(prs, doc.get_toc())
    prs.save(dst)
    return prs, report


# ------------------------------------------------------------------ checks
def norm(text):
    return Counter(c for c in text if not c.isspace() and c not in "-­")


def check(prs, report):
    problems = []
    sw, sh = prs.slide_width, prs.slide_height
    for n, (slide, rep) in enumerate(zip(prs.slides, report), start=1):
        wanted = [l for l in rep["pdf_links"] if (l.get("name") or "").lower()
                  not in ("find", "goforward", "gotopage", "fullscreen")]   # viewer-only
        convertible = [l for l in wanted if link_action(l, len(prs.slides))]
        skipped = len(wanted) - len(convertible)
        if skipped:
            kinds = sorted({str(l["kind"]) for l in wanted
                            if not link_action(l, len(prs.slides))})
            problems.append(f"slide {n}: {skipped} PDF link(s) of kind {','.join(kinds)} "
                            "have no PowerPoint equivalent")
        if len(rep["links"]) != len(convertible):
            problems.append(f"slide {n}: {len(convertible)} links in the PDF but "
                            f"{len(rep['links'])} hotspots in the slide")
        pdf_text = norm("".join(l["text"] for l in rep["lines"]))
        ppt_text = norm("".join(s.text_frame.text for s in slide.shapes
                                if s.has_text_frame and s.name.split(" ")[0] != "Link")
                        + "".join(s.text_frame.text for s in slide.slide_layout.shapes
                                  if s.has_text_frame and s.name.startswith("Theme text")))
        if pdf_text != ppt_text:
            miss = pdf_text - ppt_text
            extra = ppt_text - pdf_text
            problems.append(f"slide {n}: text differs (missing {''.join(miss.elements())!r}, "
                            f"extra {''.join(extra.elements())!r})")
        if "�" in "".join(l["text"] for l in rep["lines"]):
            problems.append(f"slide {n}: PDF has glyphs without Unicode mapping (\\ufffd)")
        for s in rep["shapes"]:
            if s.rotation == 0 and (s.left < 0 or s.top < 0 or s.left + s.width > sw + 12700
                                    or s.top + s.height > sh + 12700):
                problems.append(f"slide {n}: text box off the slide: {s.text_frame.text[:40]!r}")
            lay = getattr(s, "_layout", None)
            if lay and OPTIONS["breaks"] == "pdf":
                for l in lay["group"]:
                    if text_width(line_runs(l)) > lay["width"]:
                        problems.append(f"slide {n}: line wider than its box: {l['text'][:40]!r}")
            elif lay and len(lay["group"]) > 1:
                got = wrap_count(paragraph_runs(lay["group"]), lay["width"])
                if got != len(lay["group"]):
                    problems.append(f"slide {n}: paragraph wraps to {got} lines instead of "
                                    f"{len(lay['group'])}: {s.text_frame.text[:40]!r}")
    return problems
