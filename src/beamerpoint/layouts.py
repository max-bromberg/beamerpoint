"""Theme chrome on slide layouts.

Beamer paints the same decoration on most frames: background canvas,
headline and frame-title bar, footline, logos, navigation bars. In a
hand-made PowerPoint deck that decoration lives on the slide layout, so it is
edited once. This module finds it and moves it there, exactly:

1. Every painting operation of every (text-free) page is identified by what
   it paints: geometry in page coordinates, colours, opacity, line style,
   clips, the shading/image/form object, the font and text matrix
   (shapes.interpret gives each item an `ident`). An operation is chrome
   when the same ident occurs on many pages.
2. Moving an operation to the layout puts it below everything on the slide,
   so on each page it may move only if nothing painted before it, and staying
   on the slide, overlaps it (bounding boxes, then a rendered footprint).
3. Pages are grouped by the set of chrome they carry; each set used by
   enough pages becomes one layout ("Beamer frame", "Beamer title page", ...).
   A page uses the largest layout whose operations it paints identically and
   can move. Everything else stays on the slide.
4. Exactness is verified per page: the layout's chrome page with the slide's
   remaining page drawn over it must render like the original page.
   Otherwise the page keeps all its graphics and uses the plain layout.

Text (native mode) works the same way on extracted lines: a line with the
same text, fonts, colours and position on every page of a layout becomes a
text box on the layout; a slide number in the footline becomes the slide's
slide-number placeholder.

The layouts themselves are built by cloning the default template's "Title
and Content" layout part: the chrome becomes native shapes (shapes.py) over
a picture of whatever cannot be a native shape, and the title/body
placeholders are moved to where Beamer puts the frame title and body.
"""
import copy
import re
import statistics
from collections import Counter

import pymupdf
from lxml import etree
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.slide import SlideLayoutPart

from . import shapes as vs

MIN_PAGES = 2            # a layout must serve at least this many pages
SHARE = 0.5              # chrome candidates occur on this share of the pages considered
VERIFY_ZOOM = 2          # 144 dpi
VERIFY_LEVEL = 24        # a pixel differs when a channel changes by more than this
NUMBER = re.compile(r"^\s*\d+(\s*/\s*\d+)?\s*$")


# ================================================================== analysis
def single_contents(page):
    """Make the page use one content stream (so rewrites see all of it)."""
    xrefs = page.get_contents()
    if len(xrefs) > 1:
        page.parent.update_stream(xrefs[0], page.read_contents())
        page.set_contents(xrefs[0])


class PageOps:
    """A page's painting operations, keyed by identity."""

    def __init__(self, page):
        single_contents(page)
        self.page = page
        self.streams, self.items = vs.interpret(page)
        self.keys = {}
        seen = Counter()
        for it in self.items:
            it.key = None
            if it.ident is not None and vs.suppressible(it):
                it.key = (it.ident, seen[it.ident])     # n-th identical operation
                seen[it.ident] += 1
                self.keys[it.key] = it
        self.unparsed = any(not vs.suppressible(it) for it in self.items)
        self._fp = None

    def footprints(self):
        if self._fp is None:
            self._fp = vs.Footprints(self.page, self.streams)
        return self._fp

    def movable(self, keys):
        """The largest subset of `keys` that can move below the slide: no
        operation that stays painted earlier and overlaps."""
        keys = set(keys) & set(self.keys)
        while True:
            drop = None
            for i, it in enumerate(self.items):
                if it.key not in keys:
                    continue
                for y in self.items[:i]:
                    if (y.key not in keys and vs.overlaps(y.bbox, it.bbox)
                            and self.footprints().touches(y, it.bbox)):
                        drop = it.key
                        break
                if drop:
                    break
            if drop is None:
                return frozenset(keys)
            keys.discard(drop)

    def remaining_boxes(self, moved):
        return [it.bbox for it in self.items if it.key not in moved]


class Layout:
    def __init__(self, keys):
        self.keys = frozenset(keys)
        self.pages = []
        self.rep = None             # page whose chrome is drawn on the layout
        self.name = ""
        self.text_keys = set()      # native text lines on the layout
        self.text_lines = []        # those lines, from the representative page
        self.number_slot = None     # (x1, baseline) of the slide number
        self.footer_slot = None     # baseline of the footer text
        self.slide_layout = None    # the pptx SlideLayout


class ChromePlan:
    """Result of find_chrome: layouts and the page -> layout assignment."""

    def __init__(self, layouts, page_layout, ops, chrome_doc):
        self.layouts = layouts
        self.page_layout = page_layout    # page index -> Layout or None
        self.ops = ops
        self.chrome_doc = chrome_doc      # rep pages hold only their layout's chrome

    def stats(self):
        on_layouts = sum(len(L.keys) for L in self.layouts)
        moved = sum(len(L.keys) for L in self.page_layout if L is not None)
        total = sum(len(o.keys) + sum(1 for it in o.items if it.key is None)
                    for o in self.ops)
        return dict(layouts=len(self.layouts), layout_items=on_layouts,
                    moved_items=moved, page_items=total)


def choose_layouts(ops, frames=None, min_pages=MIN_PAGES, share=SHARE, max_layouts=6):
    """Group pages by the chrome they can move; returns (layouts, assignment).

    frames: a frame id per page (Beamer's page labels: overlay steps of one
    frame share it). Counting frames rather than pages keeps a frame's
    content, repeated on each overlay step, from passing for chrome."""
    n = len(ops)
    frames = frames or list(range(n))
    assign = [None] * n
    layouts = []
    todo = list(range(n))
    while todo and len(layouts) < max_layouts:
        count = Counter(k for f in {(frames[p], k) for p in todo for k in ops[p].keys}
                        for k in [f[1]])
        need = max(min_pages, share * len({frames[p] for p in todo}))
        frequent = {k for k, c in count.items() if c >= need}
        if not frequent:
            break
        movable = {p: ops[p].movable(frequent & set(ops[p].keys)) for p in todo}
        cands = Counter(m for m in movable.values() if m)
        if not cands:
            break
        common = cands.most_common(1)[0][0]
        for c in list(cands):
            if c & common:
                cands[c & common] += 0
        best = {p: 0 for p in todo}
        fits = {}

        def fit(p, c):
            if (p, c) not in fits:
                fits[p, c] = c <= movable[p] and ops[p].movable(c) == c
            return fits[p, c]

        chosen = []
        while len(layouts) + len(chosen) < max_layouts:
            scored = []
            for c in cands:
                if c in chosen:
                    continue
                users = [p for p in todo if len(c) > best[p] and fit(p, c)]
                gain = sum(len(c) - best[p] for p in users)
                if len({frames[p] for p in users}) >= min_pages and gain > len(c):
                    scored.append((gain, len(c), c))
            if not scored:
                break
            c = max(scored, key=lambda s: (s[0], s[1]))[2]
            chosen.append(c)
            for p in todo:
                if len(c) > best[p] and fit(p, c):
                    best[p] = len(c)
        if not chosen:
            break
        for c in chosen:
            layouts.append(Layout(c))
        for p in todo:
            fitting = [L for L in layouts[-len(chosen):] if fit(p, L.keys)]
            if fitting:
                assign[p] = max(fitting, key=lambda L: len(L.keys))
        todo = [p for p in todo if assign[p] is None]
    return layouts, assign


def _render(page, zoom=VERIFY_ZOOM):
    pm = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False, annots=False)
    return pm


def _same(a, b):
    import numpy as np
    if (a.width, a.height) != (b.width, b.height):
        return False
    x = np.frombuffer(a.samples, dtype=np.uint8).astype(np.int16)
    y = np.frombuffer(b.samples, dtype=np.uint8).astype(np.int16)
    return int((np.abs(x - y) > VERIFY_LEVEL).sum()) == 0


def find_chrome(bare, min_pages=MIN_PAGES, verify=True):
    """Find theme chrome in `bare` (the text-free graphics copy) and remove it
    from the pages that will show it through a layout (in place).

    Returns a ChromePlan; plan.chrome_doc holds, on each layout's
    representative page, exactly that layout's chrome."""
    ops = [PageOps(p) for p in bare]
    frames = [p.get_label() or str(p.number) for p in bare]
    layouts, assign = choose_layouts(ops, frames, min_pages)
    original = {p: bare[p].read_contents() for p in range(len(ops)) if assign[p]}
    chrome_doc = pymupdf.open("pdf", bare.tobytes())
    renders = {p: _render(bare[p]) for p in original} if verify else {}

    # chrome pages: each layout drawn from one page holding no other paint
    for L in layouts:
        users = [p for p in range(len(ops)) if assign[p] is L]
        L.rep = next((p for p in users if not ops[p].unparsed), None)
        if L.rep is None:
            for p in users:
                assign[p] = None
            continue
        page = chrome_doc[L.rep]
        single_contents(page)
        streams, items = vs.interpret(page)
        po = ops[L.rep]
        drop = [it for it, mine in zip(items, po.items) if mine.key not in L.keys]
        vs.rewrite(page, streams, drop)

    # slides: remove their layout's chrome
    for p, L in enumerate(assign):
        if L is None:
            continue
        po = ops[p]
        vs.rewrite(bare[p], po.streams, [po.keys[k] for k in L.keys])

    if verify:
        for p, L in enumerate(assign):
            if L is None:
                continue
            out = pymupdf.open()
            r = bare[p].rect
            pg = out.new_page(width=r.width, height=r.height)
            pg.show_pdf_page(pg.rect, chrome_doc, L.rep)
            pg.show_pdf_page(pg.rect, bare, p)
            if not _same(_render(pg), renders[p]):
                assign[p] = None
    # layouts too small after verification: their pages keep everything
    for L in layouts:
        users = [p for p, A in enumerate(assign) if A is L]
        if len({frames[p] for p in users}) < min_pages or L.rep not in users:
            for p in users:
                assign[p] = None
    for p in original:
        if assign[p] is None:                   # undo
            bare.update_stream(bare[p].get_contents()[0], original[p])
    layouts = [L for L in layouts if any(A is L for A in assign)]
    for L in layouts:
        L.pages = [p for p, A in enumerate(assign) if A is L]
    name_layouts(layouts)
    return ChromePlan(layouts, assign, ops, chrome_doc)


def name_layouts(layouts):
    layouts.sort(key=lambda L: (-len(L.pages), -len(L.keys), L.pages[0]))
    for i, L in enumerate(layouts):
        if i == 0:
            L.name = "Beamer frame"
        elif L.pages[0] == 0:
            L.name = "Beamer title page"
        else:
            L.name = f"Beamer frame {i + 1}"


# ------------------------------------------------------------------- text
def line_key(l):
    return (l["text"], l["dir"], tuple(round(v, 2) for v in l["bbox"]), bool(l.get("shadow")),
            tuple((s["font"], round(s["size"], 2), s["color"], s.get("alpha", 255),
                   round(s["origin"][0], 2), round(s["origin"][1], 2)) for s in l["spans"]))


def text_chrome(plan, lines, page_h):
    """Choose the native text lines that go on each layout, and the slide
    number slot. `lines[p]` are read_page lines; chrome lines get
    l["layout"] = True, slide numbers l["number"] = True."""
    for L in plan.layouts:
        keyed = {p: {line_key(l): l for l in lines[p]} for p in L.pages}
        common = set.intersection(*(set(k) for k in keyed.values()))
        for p in L.pages:
            boxes = plan.ops[p].remaining_boxes(L.keys)
            common = {k for k in common
                      if not any(vs.overlaps(keyed[p][k]["bbox"], b) for b in boxes)}
        L.text_keys = common
        L.text_lines = [l for l in lines[L.rep] if line_key(l) in common]
        for p in L.pages:
            for k in common:
                keyed[p][k]["layout"] = True
        # slide number: numeric text at the same right edge/baseline in the footline
        slots = Counter()
        for p in L.pages:
            for l in lines[p]:
                if (not l.get("layout") and NUMBER.match(l["text"])
                        and l["bbox"][1] > 0.85 * page_h):
                    slots[round(l["bbox"][2]), round(l["base"])] += 1
        if slots:
            slot, c = slots.most_common(1)[0]
            if c >= max(MIN_PAGES, 0.5 * len(L.pages)):
                L.number_slot = slot
                for p in L.pages:
                    for l in lines[p]:
                        if (not l.get("layout") and NUMBER.match(l["text"])
                                and (round(l["bbox"][2]), round(l["base"])) == slot):
                            l["number"] = True
        # footer: the one other line of the footline that changes (section name)
        rows = Counter()
        for p in L.pages:
            foot = [l for l in lines[p] if not l.get("layout") and not l.get("number")
                    and l["dir"] == (1.0, 0.0) and l["bbox"][1] > 0.85 * page_h]
            if len(foot) == 1:
                rows[round(foot[0]["base"])] += 1
        if rows:
            base, c = rows.most_common(1)[0]
            if c >= max(MIN_PAGES, 0.5 * len(L.pages)):
                L.footer_slot = base
                for p in L.pages:
                    foot = [l for l in lines[p] if not l.get("layout") and not l.get("number")
                            and l["dir"] == (1.0, 0.0) and l["bbox"][1] > 0.85 * page_h]
                    if len(foot) == 1 and round(foot[0]["base"]) == base:
                        foot[0]["footer"] = True


# ============================================================ pptx layouts
class _Host:
    """Just enough of a slide for convert.place_group to add text boxes to a
    layout."""

    def __init__(self, layout):
        self.layout = layout
        self.shapes = self

    @property
    def _spTree(self):
        return self.layout.shapes._spTree

    def add_textbox(self, x, y, cx, cy):
        from pptx.oxml.shapes.autoshape import CT_Shape
        from pptx.shapes.autoshape import Shape
        tree = self._spTree
        sid = next_id(tree)
        sp = CT_Shape.new_textbox_sp(sid, f"Theme text {sid}", x, y, cx, cy)
        tree.append(sp)
        return Shape(sp, self.layout.shapes)


def next_id(tree):
    ids = [int(v) for v in tree.xpath(".//p:cNvPr/@id")] or [1]
    return max(ids) + 1


def new_layout(prs, name):
    """A new slide layout: a copy of the default "Title and Content" layout
    without date and footer placeholders."""
    master = prs.slide_master
    src = next(l for l in master.slide_layouts if l.name == "Title and Content")
    package = prs.part.package
    partname = package.next_partname("/ppt/slideLayouts/slideLayout%d.xml")
    el = copy.deepcopy(src._element)
    el.find(qn("p:cSld")).set("name", name)
    part = SlideLayoutPart.load(partname, CT.PML_SLIDE_LAYOUT, package, etree.tostring(el))
    part.relate_to(master.part, RT.SLIDE_MASTER)
    rid = master.part.relate_to(part, RT.SLIDE_LAYOUT)
    lst = master._element.get_or_add_sldLayoutIdLst()
    ids = [int(v) for v in prs.part._element.xpath("//p:sldMasterId/@id")]
    ids += [int(v) for v in lst.xpath("p:sldLayoutId/@id")]
    e = etree.SubElement(lst, qn("p:sldLayoutId"))
    e.set("id", str(max(ids + [2147483648]) + 1))
    e.set(qn("r:id"), rid)
    layout = part.slide_layout
    for ph in list(layout.placeholders):
        if ph.placeholder_format.idx == 10:                    # date
            ph._element.getparent().remove(ph._element)
    return layout


def remove_default_layouts(prs, keep):
    """Drop the template's own layouts (no slide uses them)."""
    layouts = prs.slide_master.slide_layouts
    for l in list(layouts):
        if l not in keep and not l.used_by_slides:
            layouts.remove(l)


def placeholder(layout, idx):
    return next((p for p in layout.placeholders if p.placeholder_format.idx == idx), None)


def set_xfrm(sp, x, y, cx, cy):
    sppr = sp.find(qn("p:spPr"))
    for old in sppr.findall(qn("a:xfrm")):
        sppr.remove(old)
    xfrm = etree.Element(qn("a:xfrm"))
    etree.SubElement(xfrm, qn("a:off"), x=str(int(x)), y=str(int(y)))
    etree.SubElement(xfrm, qn("a:ext"), cx=str(max(1, int(cx))), cy=str(max(1, int(cy))))
    sppr.insert(0, xfrm)


def set_text_style(sp, size=None, face=None, bold=None, color=None, align=None,
                   anchor="t", bullet=None):
    """Body properties and level-1 text style of a layout placeholder."""
    body = sp.find(qn("p:txBody"))
    bpr = body.find(qn("a:bodyPr"))
    for k in ("lIns", "tIns", "rIns", "bIns"):
        bpr.set(k, "0")
    bpr.set("anchor", anchor)
    for child in list(bpr):
        bpr.remove(child)
    etree.SubElement(bpr, qn("a:noAutofit"))
    lst = body.find(qn("a:lstStyle"))
    for child in list(lst):
        lst.remove(child)
    ppr = etree.SubElement(lst, qn("a:lvl1pPr"))
    if align:
        ppr.set("algn", align)
    if bullet:
        ppr.set("marL", str(bullet[1]))
        ppr.set("indent", str(-bullet[1]))
        bu = etree.SubElement(ppr, qn("a:buFont"))
        bu.set("typeface", "Arial")
        etree.SubElement(ppr, qn("a:buChar"), char=bullet[0])
    rpr = etree.SubElement(ppr, qn("a:defRPr"))
    if size:
        rpr.set("sz", str(int(round(size * 100))))
    if bold is not None:
        rpr.set("b", "1" if bold else "0")
    if color is not None:
        fill = etree.SubElement(rpr, qn("a:solidFill"))
        etree.SubElement(fill, qn("a:srgbClr"), val=f"{color:06X}")
    if face:
        etree.SubElement(rpr, qn("a:latin"), typeface=face)
        etree.SubElement(rpr, qn("a:cs"), typeface=face)


def background_fill(vplan, page_rect):
    """If the layout's chrome starts with an opaque fill of the whole page
    (Beamer's background canvas), take it out of the shapes and return its
    colour: it becomes the layout's background."""
    conv = vplan.converted
    first = next((it for it in vplan.items if it.why != "empty" or it.convert), None)
    if (first is None or not first.convert or first.do_stroke or first.ca < 0.999
            or first.fill_rgb is None or len(first.subpaths) != 1
            or not vs.is_axis_rect(first.subpaths[0]) or first.clips
            and not all(c["rect"] for c in first.clips)):
        return None
    r = page_rect
    if not vs.inside((r.x0, r.y0, r.x1, r.y1), first.bbox, 0.05):
        return None
    conv.remove(first)
    return first.fill_rgb


def set_background(layout, rgb):
    csld = layout._element.find(qn("p:cSld"))
    for old in csld.findall(qn("p:bg")):
        csld.remove(old)
    bg = etree.Element(qn("p:bg"))
    bgpr = etree.SubElement(bg, qn("p:bgPr"))
    fill = etree.SubElement(bgpr, qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr"),
                     val="".join(f"{max(0, min(255, round(c * 255))):02X}" for c in rgb))
    etree.SubElement(bgpr, qn("a:effectLst"))
    csld.insert(0, bg)


def add_layout_picture(layout, png_path, svg_bytes, w, h, add_svg_blip):
    from pptx.oxml.shapes.picture import CT_Picture
    _, rid = layout.part.get_or_add_image_part(str(png_path))
    tree = layout.shapes._spTree
    sid = next_id(tree)
    pic = CT_Picture.new_pic(sid, "Theme graphics", "Theme graphics (not editable as shapes)",
                             rid, 0, 0, w, h)
    tree.insert(2, pic)
    if svg_bytes is not None:
        add_svg_blip(pic, layout.part, svg_bytes)
    return pic


PH_KINDS = {"sldNum": ("Slide Number", "12"), "ftr": ("Footer", "11")}


def make_placeholder(shape, kind, slide_index=None):
    """Turn a footline text box into the slide's slide-number ("sldNum") or
    footer ("ftr") placeholder. The text stays as in the PDF; a slide number
    becomes a field when it equals the slide's number."""
    sp = shape._element
    nv = sp.find(qn("p:nvSpPr"))
    label, idx = PH_KINDS[kind]
    nv.find(qn("p:cNvPr")).set("name", f"{label} {nv.find(qn('p:cNvPr')).get('id')}")
    cnv = nv.find(qn("p:cNvSpPr"))
    cnv.attrib.pop("txBox", None)
    if cnv.find(qn("a:spLocks")) is None:
        etree.SubElement(cnv, qn("a:spLocks"), noGrp="1")
    nvpr = nv.find(qn("p:nvPr"))
    etree.SubElement(nvpr, qn("p:ph"), type=kind, sz="quarter", idx=idx)
    runs = sp.findall(".//" + qn("a:r"))
    if (kind == "sldNum" and len(runs) == 1
            and runs[0].findtext(qn("a:t")).strip() == str(slide_index + 1)):
        r = runs[0]
        fld = etree.Element(qn("a:fld"), id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}",
                            type="slidenum")
        for child in list(r):
            fld.append(child)
        r.addprevious(fld)
        r.getparent().remove(r)


def configure_placeholders(layout, k, page_w, page_h, titles, bodies, chrome_boxes,
                           number=None, footer=None):
    """Put the layout's title and body placeholders where Beamer puts the
    frame title and the frame body, with matching fonts.

    titles: (left, top, width, height, run style) of the slides' titles (EMU);
    bodies: run styles of body text; chrome_boxes: page boxes of the chrome."""
    emu = lambda v: int(round(v * k * 12700))
    title_ph, body_ph = placeholder(layout, 0), placeholder(layout, 1)
    if titles:
        med = lambda i: statistics.median(t[i] for t in titles)
        x, y, w, h = med(0), med(1), med(2), med(3)
        st = Counter(t[4] for t in titles).most_common(1)[0][0]
        set_xfrm(title_ph._element, x, y, max(w, emu(page_w) - 2 * x), h)
        set_text_style(title_ph._element, size=st[0], face=st[1], bold=st[2], color=st[3],
                       align="l", anchor="t")
        top = y + h + h // 3
        left = x
    else:
        left, top = emu(0.05 * page_w), emu(0.2 * page_h)
    foot = [b[1] for b in chrome_boxes if b[1] > 0.7 * page_h and b[3] - b[1] < 0.3 * page_h]
    bottom = emu(min(foot)) - emu(0.02 * page_h) if foot else emu(page_h) - left
    set_xfrm(body_ph._element, left, top, emu(page_w) - 2 * left, max(bottom - top, emu(20)))
    if bodies:
        st = Counter(bodies).most_common(1)[0][0]
        set_text_style(body_ph._element, size=st[0], face=st[1], bold=st[2], color=st[3],
                       align="l", anchor="t", bullet=("▸", int(st[0] * 1.2 * 12700)))
    num_ph = placeholder(layout, 12)
    if num_ph is not None:
        if number is None:
            num_ph._element.getparent().remove(num_ph._element)
        else:
            x1, y, h, st = number
            w = emu(60)
            set_xfrm(num_ph._element, x1 - w, y, w, h)
            set_text_style(num_ph._element, size=st[0], face=st[1], bold=st[2],
                           color=st[3], align="r", anchor="t")
    ftr_ph = placeholder(layout, 11)
    if ftr_ph is not None:
        if footer is None:
            ftr_ph._element.getparent().remove(ftr_ph._element)
        else:
            cx, y, h, st = footer
            w = emu(0.3 * page_w)
            set_xfrm(ftr_ph._element, cx - w // 2, y, w, h)
            set_text_style(ftr_ph._element, size=st[0], face=st[1], bold=st[2],
                           color=st[3], align="ctr", anchor="t")
