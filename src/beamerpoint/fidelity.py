"""Structural fidelity check: does a PPTX, as rendered, put the PDF's text in place?

The deck is rendered to PDF with LibreOffice; text with positions is extracted
from both PDFs (PyMuPDF rawdict) and every source line is matched to the
rendered characters. Per slide this reports:

  missing   source text that does not appear in the rendered slide
  extra     rendered text that is not in the source slide
  offset    a line starts more than TOL x font size away from where the PDF
            has it (along and across the text direction)
  wrap      a source line ends up on more than one rendered line, or two
            source lines end up on one
  overflow  a line ends more than its tolerance beyond its source extent
  size      a line's font size differs from the PDF by more than 8 %
  color     a line's color differs (e.g. Beamer "covered" text)
  opacity   text drawn with opacity < 1 lacks a matching a:alpha in the PPTX
            (checked on the PPTX: LibreOffice exports text opacity as a mask)
  baseline  characters of a line moved off its baseline (stacked scripts,
            fractions, labels merged into one line)
  glyph-size  symbols drawn at a very different width (display-size operators)
  emoji     characters LibreOffice draws from a color-emoji font
  glyph     glyphs without a Unicode mapping (U+FFFD) reach the slide
  link      a PDF link annotation has no PPTX click target over the same
            area (shape hlinkClick, or a hyperlinked text run whose text is
            under the link), or the target differs (slide number, URL,
            ppaction://hlinkshowjump?jump=... for Named actions); PPTX links
            without a PDF link are reported too. Named actions PowerPoint
            lacks (Find, GoForward, GoToPage, FullScreen) are not reported
  graphics  slides with vector graphics pictures that lack an SVG version
            (svgBlip extension); raster images from the PDF are exempt

Matching is on character streams with whitespace, hyphens and soft hyphens
removed (so re-wrapping, joined hyphenation and TeX's missing spaces do not
matter); ligatures are expanded; coordinates of the rendered PDF are scaled
to the source page (LibreOffice writes 960 x 540 pt for a 13.33 x 7.5 in
slide).

API:  fidelity_report(src_pdf, pptx_path) -> list[str]
      compare_pdfs(src_pdf, rendered_pdf) -> list[str]
CLI:  python fidelity.py SRC.pdf DECK.pptx [--rendered R.pdf] [--images DIR]
"""
import argparse
import difflib
import math
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path

import pymupdf
from pptx.oxml.ns import qn

FLAGS = pymupdf.TEXT_MEDIABOX_CLIP          # same text the converter sees
TOL_OFFSET = 0.3        # x font size, start of line (along and across)
TOL_OVERFLOW = 0.5      # x font size, beyond the source line's right end ...
TOL_OVERFLOW_REL = 0.03  # ... plus this fraction of the line's length
TOL_SIZE = 0.08
TOL_COLOR = 60          # sum of |dR|+|dG|+|dB|
TOL_ALPHA = 0.2
IGNORE = set("-­‐‑")
# Deliberate substitutions a converter may make: compare these as equal.
CANON = {"\u25ba": "\u25b6", "\u25b8": "\u25b6", "\u00b5": "\u03bc",
         **{chr(0x1D538 + i): chr(65 + i) for i in range(26)},
         "\u2102": "C", "\u210d": "H", "\u2115": "N", "\u2119": "P", "\u211a": "Q",
         "\u211d": "R", "\u2124": "Z"}


def _chars(page, scale=1.0):
    """Non-space characters with geometry, grouped by line, in stream order."""
    lines = []
    for b in page.get_text("rawdict", flags=FLAGS)["blocks"]:
        if b["type"]:
            continue
        for l in b["lines"]:
            chars = []
            for s in l["spans"]:
                for ch in s["chars"]:
                    parts = [CANON.get(c, c) for c in (
                        [ch["c"]] if ch["c"] in CANON else unicodedata.normalize("NFKC", ch["c"]))
                        if not c.isspace() and c not in IGNORE]
                    bx0, by0, bx1, by1 = ch["bbox"]
                    step = (bx1 - bx0) / max(len(parts), 1)     # ligatures: split
                    for i, c in enumerate(parts):
                        raw = ch["c"]
                        x0, x1 = bx0 + i * step, bx0 + (i + 1) * step
                        chars.append(dict(c=c, ox=(ch["origin"][0] + i * step) * scale,
                                          oy=ch["origin"][1] * scale,
                                          bbox=(x0 * scale, by0 * scale, x1 * scale, by1 * scale),
                                          size=s["size"] * scale,
                                          color=s["color"] & 0xFFFFFF, font=s["font"],
                                          alpha=s.get("alpha", 255) / 255, raw=raw))
            if not chars:
                continue
            line = dict(dir=tuple(l["dir"]), chars=chars,
                        text="".join(c["c"] for c in chars),
                        size=max(c["size"] for c in chars), id=len(lines))
            for c in chars:
                c["line"] = line["id"]
            lines.append(line)
    return lines


def _drop_shadows(lines):
    """Shadowed text is drawn twice, slightly offset; keep the copy drawn last."""
    out = []
    for i, a in enumerate(lines):
        if any(b["text"] == a["text"] and abs(a["chars"][0]["ox"] - b["chars"][0]["ox"]) < 2
               and abs(a["chars"][0]["oy"] - b["chars"][0]["oy"]) < 2 for b in lines[i + 1:]):
            continue
        out.append(a)
    return out


def _along(c, d):
    """(along, across) coordinates of a char origin for text direction d."""
    x, y = c["ox"], c["oy"]
    return x * d[0] + y * d[1], -x * d[1] + y * d[0]


def _end(c, d):
    x0, y0, x1, y1 = c["bbox"]
    return max(x * d[0] + y * d[1] for x in (x0, x1) for y in (y0, y1))


def _rgb(v):
    return (v >> 16) & 255, (v >> 8) & 255, v & 255


def _short(t, n=40):
    return repr(t if len(t) <= n else t[:n - 1] + "…")


def _match_line(line, R, rstr, used):
    """Pairs (source char, rendered index) for one source line."""
    # Math-extension glyphs may stay in the graphics layer: matched in pass 2.
    chars = [c for c in line["chars"] if not _bigop(c)]
    if not chars:
        return []
    key = "".join(c["c"] for c in chars)
    c0 = chars[0]
    # U+FFFD (no ToUnicode in the PDF) matches any one rendered character:
    # the converter may have repaired it.
    pat = re.compile("(?=(" + "".join("." if c == "\ufffd" else re.escape(c)
                                       for c in key) + "))", re.S)
    best = None
    for m in pat.finditer(rstr):
        start = m.start()
        if not any(used[start:start + len(key)]):
            r0 = R[start]
            dist = math.hypot(r0["ox"] - c0["ox"], r0["oy"] - c0["oy"])
            if best is None or dist < best[0]:
                best = (dist, start)
    if best is not None:
        return [(c, best[1] + i) for i, c in enumerate(chars)]
    # No exact copy: align against the free rendered text near the longest
    # common block.
    masked = "".join("\0" if u else ch for ch, u in zip(rstr, used))
    sm = difflib.SequenceMatcher(None, key, masked, autojunk=False)
    m = sm.find_longest_match(0, len(key), 0, len(masked))
    if m.size < max(1, min(3, len(key))):
        return []
    lo = max(0, m.b - m.a - len(key))
    hi = min(len(masked), m.b + (len(key) - m.a) + len(key))
    sm = difflib.SequenceMatcher(None, key, masked[lo:hi], autojunk=False)
    pairs = []
    for a, b, n in sm.get_matching_blocks():
        pairs += [(chars[a + i], lo + b + i) for i in range(n)]
    return pairs


def _rows(chars, d, size):
    """Cluster characters into visual rows (by across-direction coordinate)."""
    acr = sorted((_along(c, d)[1], i) for i, c in enumerate(chars))
    rows, last = [], None
    for y, i in acr:
        if last is None or y - last > 0.6 * size:
            rows.append([])
        rows[-1].append(i)
        last = y
    return rows


def compare_pages(src, ren, scale):
    """Problems for one slide (strings without the slide prefix)."""
    S = _drop_shadows(_chars(src))
    Rlines = _chars(ren, scale)
    R = [c for l in Rlines for c in l["chars"]]
    rstr = "".join(c["c"] for c in R)
    used = [False] * len(R)
    problems = []

    # Pass 1: whole lines (longest first, so short repeated tokens such as
    # axis labels cannot steal characters from inside long lines).
    for line in sorted(S, key=lambda l: -len(l["text"])):
        pairs = _match_line(line, R, rstr, used)
        for _, j in pairs:
            used[j] = True
        line["pairs"] = pairs
    # Pass 2: leftover characters (LibreOffice draws font-fallback glyphs
    # such as math symbols as separate text runs) by identity and proximity.
    for line in S:
        got = {id(c) for c, _ in line["pairs"]}
        for c in line["chars"]:
            if id(c) in got:
                continue
            cand = [(math.hypot(r["ox"] - c["ox"], r["oy"] - c["oy"]), j)
                    for j, r in enumerate(R) if not used[j]
                    and (r["c"] == c["c"] or c["c"] == "\ufffd" and not r["c"].isalnum())]
            if cand:
                dist, j = min(cand)
                if dist < 1.5 * c["size"]:
                    used[j] = True
                    line["pairs"].append((c, j))
        order = {id(c): i for i, c in enumerate(line["chars"])}
        line["pairs"].sort(key=lambda p: order[id(p[0])])

    for line in S:
        pairs, size, d, text = line["pairs"], line["size"], line["dir"], line["text"]
        bad = [R[j]["c"] for c, j in pairs if c["c"] == "\ufffd" and R[j]["c"] == "\ufffd"]
        lost = [c for c in line["chars"] if c["c"] == "\ufffd" and not _bigop(c)
                and all(c is not p[0] for p in pairs)]
        if bad or lost:
            problems.append(f"glyph: {text.count(chr(0xfffd))} glyph(s) without Unicode "
                            f"shown as U+FFFD in {_short(text)}")
        got = {id(c) for c, _ in pairs}
        if any(id(c) not in got and not _bigop(c) for c in line["chars"]):
            # math-extension glyphs may legitimately stay in the graphics layer
            miss = "".join(c["c"] for c in line["chars"] if id(c) not in got)
            problems.append(f"missing: {_short(miss)} of line {_short(text)}"
                            if pairs else f"missing: line {_short(text)}")
        if not pairs:
            continue
        sc, j = pairs[0]
        rc = R[j]
        rd = Rlines[rc["line"]]["dir"]
        if math.hypot(rd[0] - d[0], rd[1] - d[1]) > 0.05:
            problems.append(f"direction: {_short(text)} drawn at "
                            f"({rd[0]:.2f}, {rd[1]:.2f}), PDF has ({d[0]:.2f}, {d[1]:.2f})")
            continue
        sa, sx = _along(sc, d)
        ra, rx = _along(rc, d)
        if abs(ra - sa) > TOL_OFFSET * size or abs(rx - sx) > TOL_OFFSET * size:
            problems.append(f"offset: {_short(text)} starts {ra - sa:+.1f} pt along, "
                            f"{rx - sx:+.1f} pt across (font {size:.1f} pt)")
        rows = _rows([R[j] for _, j in pairs], d, size)
        wrapped = len(rows) > len(_rows([c for c, _ in pairs], d, size))
        if wrapped:
            parts = ["".join(R[pairs[i][1]]["c"] for i in sorted(r)) for r in rows]
            problems.append(f"wrap: {_short(text)} is split over {len(rows)} lines: "
                            + " | ".join(_short(p, 20) for p in parts))
        else:
            last_s, last_j = pairs[-1]
            over = _end(R[last_j], d) - _end(last_s, d)
            length = _end(last_s, d) - _along(line["chars"][0], d)[0]
            if over > TOL_OVERFLOW * size + TOL_OVERFLOW_REL * length:
                problems.append(f"overflow: {_short(text)} ends {over:.1f} pt beyond the PDF "
                                f"({100 * over / max(length, 1):.0f}% of its length)")
        rsize = sorted(R[j]["size"] for _, j in pairs)[len(pairs) // 2]
        ssize = sorted(c["size"] for c, _ in pairs)[len(pairs) // 2]
        if abs(rsize / ssize - 1) > TOL_SIZE:
            problems.append(f"size: {_short(text)} is {rsize:.1f} pt, PDF has {ssize:.1f} pt")
        # Characters that left the line's baseline (stacked scripts, fractions
        # or neighbouring labels merged into one line).
        base = rx - sx
        moved = [] if wrapped else [(c, R[j]) for c, j in pairs if not _bigop(c)
                 and abs((_along(R[j], d)[1] - _along(c, d)[1]) - base) > TOL_OFFSET * size]
        if moved:
            c, r = max(moved, key=lambda m: abs(_along(m[1], d)[1] - _along(m[0], d)[1] - base))
            problems.append(f"baseline: {_short(''.join(m[0]['c'] for m in moved), 20)} in "
                            f"{_short(text, 30)} moved {_along(r, d)[1] - _along(c, d)[1] - base:+.1f}"
                            " pt across relative to the line")
        # Glyphs drawn at a very different size (display operators, big delimiters).
        odd = []
        for c, j in pairs:
            sw, rw = c["bbox"][2] - c["bbox"][0], R[j]["bbox"][2] - R[j]["bbox"][0]
            if (_bigop(c) or sw > 0.9 * c["size"] and not c["c"].isalnum()) \
                    and not 0.6 < rw / sw < 1.7:
                odd.append(f"{c['c']!r} {rw:.1f}/{sw:.1f} pt")
        if odd:
            problems.append(f"glyph-size: rendered/PDF width {', '.join(odd[:4])} in {_short(text, 30)}")
        emoji = {R[j]["c"] for _, j in pairs if "emoji" in R[j]["font"].lower()}
        if emoji:
            problems.append(f"emoji: {''.join(sorted(emoji))} drawn as color emoji "
                            f"({R[pairs[0][1]]['font']}) in {_short(text, 30)}")
        ascii_sym = {c["c"]: c["font"] for c, j in pairs if R[j]["raw"].isascii()
                     and c["c"].isalpha() and re.search(
                         r"MSBM|BBOLD|DSROM|EUFM|EUSM|RSFS|MSAM|CMEX", c["font"], re.I)}
        if ascii_sym:
            problems.append(f"glyph: {''.join(sorted(ascii_sym))} from symbol font "
                            f"{re.sub(r'^[A-Z]{6}[+]', '', next(iter(ascii_sym.values())))} extracted as "
                            f"plain ASCII (e.g. \\mathbb) in {_short(text, 30)}")
        bad_color = [(c, R[j]) for c, j in pairs
                     if sum(abs(a - b) for a, b in zip(_rgb(c["color"]), _rgb(R[j]["color"])))
                     > TOL_COLOR]       # opacity: LibreOffice exports it as a soft mask,
                                        # so it is checked in the PPTX (compare_alpha)
        if bad_color:
            c, r = bad_color[0]
            problems.append(f"color: {_short(''.join(x['c'] for x, _ in bad_color))} is "
                            f"#{r['color']:06X}, PDF has #{c['color']:06X}")

    # Two source lines with different baselines drawn on one rendered row.
    owner = {}
    for line in S:
        for _, j in line["pairs"]:
            owner[j] = line
    seen = set()
    for line in S:
        if not line["pairs"] or not _horizontal(line) or len(
                _rows(line["chars"], line["dir"], line["size"])) > 1:
            continue
        rys = [R[j]["oy"] for _, j in line["pairs"]]
        ry = sorted(rys)[len(rys) // 2]
        others = {id(o): o for j, o in owner.items() if o is not line and _horizontal(o)
                  and len(_rows(o["chars"], o["dir"], o["size"])) == 1
                  and abs(R[j]["oy"] - ry) < 0.3 * line["size"]
                  and abs(_along(o["chars"][0], o["dir"])[1]
                          - _along(line["chars"][0], line["dir"])[1]) > 0.8 * line["size"]
                  and _overlaps_x(o, line, R)}
        for o in others.values():
            key = frozenset((id(o), id(line)))
            if key not in seen:
                seen.add(key)
                a, b = sorted((line, o), key=lambda l: l["chars"][0]["oy"])
                problems.append(f"wrap: source lines joined on one line: "
                                f"{_short(a['text'], 25)} + {_short(b['text'], 25)}")

    # Rendered text that no source line claimed, by rendered line.
    extra = {}
    for c, u in zip(R, used):
        if not u:
            extra.setdefault(c["line"], []).append(c["c"])
    for k, cs in extra.items():
        problems.append(f"extra: {_short(''.join(cs))}")
    return problems


def _bigop(c):
    """TeX math-extension glyphs hang from their origin; widths are display sizes."""
    return bool(re.search(r"CMEX|LMMathExtension|esint|MnSymbolE", c["font"]))


def _horizontal(line):
    return abs(line["dir"][1]) < 0.05 and line["dir"][0] > 0


def _overlaps_x(a, b, R):
    """Do the rendered copies of lines a and b sit next to each other (same box)?"""
    ax = [R[j]["ox"] for _, j in a["pairs"]]
    bx = [R[j]["ox"] for _, j in b["pairs"]]
    gap = max(min(ax), min(bx)) - min(max(ax), max(bx))
    return gap < 2 * max(a["size"], b["size"])


def compare_pdfs(src_pdf, rendered_pdf):
    src, ren = pymupdf.open(src_pdf), pymupdf.open(rendered_pdf)
    if len(src) != len(ren):
        return [f"rendered deck has {len(ren)} pages, PDF has {len(src)}"]
    problems = []
    for n, (a, b) in enumerate(zip(src, ren), start=1):
        sx, sy = a.rect.width / b.rect.width, a.rect.height / b.rect.height
        if abs(sx / sy - 1) > 0.01:
            problems.append(f"slide {n}: aspect ratio differs ({a.rect} vs {b.rect})")
        problems += [f"slide {n}: {p}" for p in compare_pages(a, b, (sx + sy) / 2)]
    return problems


# ------------------------------------------------------------------ links
NAMED = {"NextPage": "nextslide", "PrevPage": "previousslide", "FirstPage": "firstslide",
         "LastPage": "lastslide", "GoBack": "lastslideviewed", "GoForward": None,
         "Find": None, "FullScreen": None, "GoToPage": None}
SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"


def pdf_links(page):
    """[(rect, target)] for every link annotation (PyMuPDF's get_links drops some
    Named actions such as GoBack and turns others into page numbers, so the
    action is read from the annotation itself). target is ('slide', n),
    ('url', u), ('jump', ppt-jump-name or 'unsupported:Name') or ('other', s)."""
    doc = page.parent
    resolved = [(pymupdf.Rect(l["from"]), l) for l in page.get_links()]
    out = []
    for xref, kind, _ in page.annot_xrefs():
        if kind != pymupdf.PDF_ANNOT_LINK:
            continue
        nums = [float(v) for v in doc.xref_get_key(xref, "Rect")[1].strip("[]").split()]
        rect = pymupdf.Rect(nums) * page.transformation_matrix
        rect.normalize()
        act = doc.xref_get_key(xref, "A/S")[1].lstrip("/")
        if act == "Named":
            name = doc.xref_get_key(xref, "A/N")[1].lstrip("/")
            jump = NAMED.get(name)
            target = ("jump", jump or "unsupported:" + name)
        elif act == "URI":
            target = ("url", doc.xref_get_key(xref, "A/URI")[1])
        else:                                   # GoTo / Dest: PyMuPDF resolves the page
            near = [l for r, l in resolved if abs(r.x0 - rect.x0) < 0.5
                    and abs(r.y0 - rect.y0) < 0.5 and abs(r.x1 - rect.x1) < 0.5]
            pg = near[0].get("page", -1) if near else -1
            target = ("slide", pg + 1) if pg is not None and pg >= 0 else \
                ("other", act or "Dest")
        out.append((tuple(rect), target))
    return out


def _shape_tree(shapes, dx=0, dy=0):
    """(shape, left, top, width, height) for all shapes, descending into groups."""
    for sh in shapes:
        if sh.shape_type == 6:                          # group: child offsets
            xfrm = sh._element.grpSpPr.find(qn("a:xfrm"))
            off, choff = xfrm.find(qn("a:off")), xfrm.find(qn("a:chOff"))
            ddx = int(off.get("x")) - int(choff.get("x"))
            ddy = int(off.get("y")) - int(choff.get("y"))
            yield from _shape_tree(sh.shapes, dx + ddx, dy + ddy)
        elif sh.width is not None:
            yield sh, dx + sh.left, dy + sh.top, sh.width, sh.height


def pptx_links(prs):
    """Per slide: [dict(rect(EMU), target, where='shape'|'run', text)]."""
    index = {s.part.partname: n for n, s in enumerate(prs.slides, start=1)}
    result = []
    for slide in prs.slides:
        rels = slide.part.rels
        found = []

        def target(h):
            action, rid = h.get("action", ""), h.get(qn("r:id"), "")
            if action.startswith("ppaction://hlinkshowjump"):
                return ("jump", action.split("jump=")[-1])
            if action == "ppaction://hlinksldjump" and rid in rels:
                return ("slide", index.get(rels[rid].target_part.partname, -1))
            if rid in rels and rels[rid].is_external:
                return ("url", rels[rid].target_ref)
            return ("other", action or rid)

        for sh, x, y, w, h in _shape_tree(slide.shapes):
            rect = (x, y, x + w, y + h)
            el = sh._element
            for hl in el.iter(qn("a:hlinkClick")):
                parent = hl.getparent()
                if parent.tag == qn("a:rPr"):
                    run = parent.getparent()
                    t = run.find(qn("a:t"))
                    found.append(dict(rect=rect, target=target(hl), where="run",
                                      text=t.text if t is not None else ""))
                else:
                    found.append(dict(rect=rect, target=target(hl), where="shape",
                                      text=sh.text_frame.text if sh.has_text_frame else ""))
        result.append(found)
    return result


def _area(r):
    return max(0, r[2] - r[0]) * max(0, r[3] - r[1])


def _inter(a, b):
    return (max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3]))


def _squash(t):
    return "".join(c for c in unicodedata.normalize("NFKC", t)
                   if not c.isspace() and c not in IGNORE)


def compare_alpha(src_pdf, pptx_path):
    """Text drawn with opacity < 1 must have a matching a:alpha on its PPTX run."""
    from pptx import Presentation
    doc, prs = pymupdf.open(src_pdf), Presentation(str(pptx_path))
    problems = []
    for n, (page, slide) in enumerate(zip(doc, prs.slides), start=1):
        runs = []
        for sh, *_ in _shape_tree(slide.shapes):
            for r in sh._element.iter(qn("a:r")):
                t = r.find(qn("a:t"))
                a = r.find(f"{qn('a:rPr')}/{qn('a:solidFill')}/*/{qn('a:alpha')}")
                runs.append((_squash(t.text or "") if t is not None else "",
                             int(a.get("val")) / 100000 if a is not None else 1.0))
        lines = _drop_shadows(_chars(page))
        for line in lines:
            faded = [c for c in line["chars"] if c["alpha"] < 1 - TOL_ALPHA]
            if not faded:
                continue
            text = "".join(c["c"] for c in faded)
            want = sum(c["alpha"] for c in faded) / len(faded)
            got = [al for t, al in runs if t and (t in line["text"] or text in t)]
            if not got:
                continue                                    # text check reports it
            if min(abs(al - want) for al in got) > TOL_ALPHA:
                problems.append(f"slide {n}: opacity: {_short(text)} has alpha "
                                f"{max(got, key=lambda al: -abs(al - want)):.2f} in the PPTX, "
                                f"PDF has {want:.2f}")
    return problems


def compare_links(src_pdf, pptx_path):
    """Every PDF link must have a PPTX click target over the same area, same target."""
    from pptx import Presentation
    doc, prs = pymupdf.open(src_pdf), Presentation(str(pptx_path))
    problems = []
    plinks = pptx_links(prs)
    svg_slides = 0
    for n, (page, slide, plist) in enumerate(zip(doc, prs.slides, plinks), start=1):
        # every picture except raster images taken from the PDF needs an SVG
        # (with --shapes a slide may need no picture at all)
        if all(any(e.get("uri") == SVG_EXT for e in pic.iter(qn("a:ext")))
               or (pic.find(".//" + qn("p:cNvPr")).get("descr") or "").startswith("Raster image")
               for pic in slide._element.iter(qn("p:pic"))):
            svg_slides += 1
        k = prs.slide_width / page.rect.width               # pt -> EMU
        claimed = set()
        for rect, want in pdf_links(page):
            r = tuple(v * k for v in rect)
            text = _squash(page.get_text("text", clip=pymupdf.Rect(rect) + (-1, -1, 1, 1)))
            cands = []
            for i, pl in enumerate(plist):
                cover = _area(_inter(r, pl["rect"])) / max(_area(r), 1)
                if pl["where"] == "shape":
                    ok = cover > 0.6 and _area(pl["rect"]) < 6 * _area(r) + (k * 4) ** 2
                else:                                   # text run: box overlaps, text agrees
                    rt = _squash(pl["text"])
                    ok = cover > 0 and rt and text and (rt in text or text in rt)
                if ok:
                    cands.append((pl["target"] != want, -cover, i))
            label = f"{want[0]} {want[1]}" + (f" ({_short(text, 25)})" if text else "")
            where = f"at ({rect[0]:.0f},{rect[1]:.0f})-({rect[2]:.0f},{rect[3]:.0f}) pt"
            if want[0] == "jump" and str(want[1]).startswith("unsupported"):
                continue                # Find, GoForward, ...: nothing to map to
            if not cands:
                problems.append(f"slide {n}: link: no click target for PDF link -> {label} {where}")
                continue
            wrong, _, i = min(cands)
            claimed.add(i)
            if wrong:
                got = plist[i]["target"]
                problems.append(f"slide {n}: link: {label} {where} goes to "
                                f"{got[0]} {got[1]} in the PPTX")
        for i, pl in enumerate(plist):
            if i not in claimed:
                problems.append(f"slide {n}: link: PPTX {pl['where']} link -> "
                                f"{pl['target'][0]} {pl['target'][1]} has no PDF link "
                                f"({_short(pl['text'], 25)})")
    if svg_slides < len(prs.slides):
        problems.append(f"graphics: {len(prs.slides) - svg_slides} of {len(prs.slides)} "
                        "slides have graphics without an SVG version")
    return problems


def render(pptx_path, outdir):
    """PPTX -> PDF with LibreOffice; returns the PDF path."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) not found")
    outdir = Path(outdir)
    profile = Path(tempfile.mkdtemp(prefix="lo-profile-"))
    try:
        subprocess.run([soffice, "--headless", f"-env:UserInstallation={profile.as_uri()}",
                        "--convert-to", "pdf", "--outdir", str(outdir), str(pptx_path)],
                       check=True, capture_output=True, timeout=600)
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    return outdir / (Path(pptx_path).stem + ".pdf")


def fidelity_report(src_pdf, pptx_path, rendered_pdf=None):
    """Render pptx_path with LibreOffice and compare its text layout with src_pdf."""
    links = compare_links(src_pdf, pptx_path) + compare_alpha(src_pdf, pptx_path)
    if rendered_pdf:
        return compare_pdfs(src_pdf, rendered_pdf) + links
    with tempfile.TemporaryDirectory() as tmp:
        return compare_pdfs(src_pdf, render(pptx_path, tmp)) + links


def side_by_side(src_pdf, rendered_pdf, outdir, problems=(), zoom=2.0):
    """PNG per slide: PDF on top, rendered deck below (flagged slides only if problems)."""
    from PIL import Image
    flagged = {int(p.split(":")[0].split()[1]) for p in problems if p.startswith("slide ")}
    src, ren = pymupdf.open(src_pdf), pymupdf.open(rendered_pdf)
    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)
    for n, (a, b) in enumerate(zip(src, ren), start=1):
        if problems and n not in flagged:
            continue
        pa = a.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        zb = zoom * a.rect.width / b.rect.width
        pb = b.get_pixmap(matrix=pymupdf.Matrix(zb, zb), alpha=False)
        ia = Image.frombytes("RGB", (pa.width, pa.height), pa.samples)
        ib = Image.frombytes("RGB", (pb.width, pb.height), pb.samples).resize(ia.size)
        pair = Image.new("RGB", (ia.width, 2 * ia.height + 4), (255, 0, 0))
        pair.paste(ia, (0, 0))
        pair.paste(ib, (0, ia.height + 4))
        pair.save(out / f"slide-{n:02d}.png")


def main():  # python -m beamerpoint.fidelity SRC.pdf DECK.pptx
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("pdf")
    ap.add_argument("pptx")
    ap.add_argument("--rendered", help="use this LibreOffice rendering instead of rendering")
    ap.add_argument("--keep", metavar="DIR", help="render into DIR and keep the PDF")
    ap.add_argument("--images", metavar="DIR",
                    help="write PDF-above-render PNGs of flagged slides to DIR")
    a = ap.parse_args()
    rendered = a.rendered
    tmp = None
    if not rendered:
        tmp = a.keep or tempfile.mkdtemp()
        Path(tmp).mkdir(parents=True, exist_ok=True)
        rendered = render(a.pptx, tmp)
    problems = (compare_pdfs(a.pdf, rendered) + compare_links(a.pdf, a.pptx)
                + compare_alpha(a.pdf, a.pptx))
    for p in problems:
        print(p)
    if a.images:
        side_by_side(a.pdf, rendered, a.images, problems)
    if tmp and not a.keep:
        shutil.rmtree(tmp, ignore_errors=True)
    print(f"{len(problems)} fidelity problem(s)" if problems else "fidelity: clean")
    sys.exit(1 if problems else 0)


if __name__ == "__main__":
    main()
