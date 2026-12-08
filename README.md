# beamerpoint

Convert LaTeX Beamer slides into PowerPoint decks that keep **exact vector
graphics** and **working navigation**, with text you can edit by hand.

```bash
beamerpoint talk.tex            # compile with latexmk, then convert -> talk.pptx
beamerpoint talk.pdf -o out.pptx
```

## What you get

Every PDF page becomes one slide:

- **Exact vector graphics.** Theme, TikZ diagrams and pgfplots are embedded as
  an SVG picture (with a PNG fallback for viewers without SVG support). PDF
  shadings become real SVG gradients, so glossy title bars, ball bullets and
  shaded nodes stay sharp at any zoom. Only soft-masked effects (blurred drop
  shadows) are embedded as cropped 300 dpi images. The SVG uses no `<mask>`
  or `<filter>`, which PowerPoint does not render reliably.
- **Editable text.** All text becomes native PowerPoint text boxes at the
  positions LaTeX chose, in a matching font (Helvetica/Computer Modern sans →
  Arial, serif → Times New Roman, monospace → Courier New). Letter spacing is
  adjusted where the substitute font is wider, so lines keep their width.
  Each line ends with a manual line break where LaTeX broke it, so every
  viewer shows the same lines (`--breaks auto` gives flowing paragraphs
  instead). Frame titles fill the title placeholder, so they appear in the
  outline view and slide sorter.
- **Clickable navigation.** Every PDF link annotation becomes an invisible
  hotspot with the matching PowerPoint action: `\hyperlink`, `\beamergotobutton`,
  table-of-contents and section-bar entries jump to the target slide; `\href`
  and `\url` open the URL; Beamer's navigation symbols and `\Acrobatmenu`
  actions map to next/previous/first/last/last-viewed slide.
- **Sections.** Beamer `\section`s become PowerPoint sections.
- **Theme on slide layouts.** What the theme draws identically on many
  frames (background, title bar, footline, logos, navigation bars, the
  author/title text in the footline) moves to a slide layout ("Beamer
  frame", "Beamer title page", ...), as native shapes where possible, so it
  is edited once for the whole deck. Slides keep only their own content. The
  slide number and the changing footline text (section name) become the
  slide's slide-number and footer placeholders, and the layout's title and
  body placeholders sit where Beamer puts the frame title and body, so a new
  slide added in PowerPoint looks like a Beamer frame. Only drawing that can
  move below all of a slide's content is moved, and every slide is checked
  by rendering layout plus slide against the PDF page; anything else stays
  on the slide. `--no-layouts` keeps everything on the slides.
- **Optional native shapes** (`--shapes`). Diagram and plot paths (boxes,
  arrows, lines, bars, heatmap cells, legends) become native, editable
  PowerPoint shapes, grouped per figure. Shadings become native too: axial
  shadings (TikZ `top color`/`left color` nodes, Beamer title and block bars)
  are PowerPoint gradient fills with the PDF's stops, at any angle and with
  their opacity; radial shadings (ball bullets, shaded circles) and other
  functions become a group of solid bands, one per 8-bit colour step (exact
  to 1/255 per channel, or to 0.01 pt in position where steps are finer than
  that). Soft shadows and fadings (TikZ `blur shadow`, `drop shadow`,
  `path fading`, Beamer `shadow=true` blocks) become translucent native
  shapes built from their soft mask. `--gradients bands` draws every shading
  as bands, for viewers whose gradient import is unreliable. Anything that
  cannot be reproduced exactly (other soft masks, mesh shadings, strokes cut
  by a clip) becomes a small
  cropped vector picture at its exact place in the stacking order, between
  the shapes painted before and after it, so fidelity does not drop and each
  shadow or gradient can be moved or deleted on its own. Raster images become
  ordinary pictures with their original pixels (rotation, mirroring and
  transparency kept). A page-filling base colour becomes the slide
  background; there is no full-slide picture unless something really paints
  the whole page. The converter lists, per slide, every picture left and why.
- **Vector text** (`--text vector`). Keeps all text as exact outlines inside
  the picture, for a pixel-faithful but non-editable deck.

Math is handled: display operators (∑ ∫ ∏ √) stay as exact outlines, inline
math becomes text with sub/superscripts, glyphs that TeX fonts do not map to
Unicode (CMEX, MSBM ℝ ℕ …) are recovered from glyph names, and stacked
fractions and tick labels are kept on their own baselines.

Overlays (`\pause`, `\only`, `<2->`) already produce one PDF page per step, so
each step becomes its own slide.

## Install

Requires Python 3.10+. For `.tex` input, a TeX distribution with `latexmk`
(or the engine itself). LibreOffice is only needed for `--compare`.

```bash
pip install git+https://github.com/max-bromberg/beamerpoint.git
# or, from a clone:
pip install -e .
```

## Usage

```
beamerpoint INPUT [-o OUTPUT.pptx] [options]

conversion:
  --text {native,vector}  editable text boxes (default) or exact outlines
  --shapes                diagrams and plots as native editable shapes
  --gradients {native,bands}
                          with --shapes: shadings as gradient fills where exact
                          (default) or always as solid colour bands
  --breaks {pdf,auto}     manual line breaks as in the PDF (default) or flowing
  --raster                200 dpi PNG instead of SVG graphics
  --no-links              do not convert links
  --no-layouts            keep the theme decoration on every slide

LaTeX (for .tex input):
  --engine {pdflatex,xelatex,lualatex}
  --build-dir DIR         keep LaTeX output here
  --latex-cwd DIR         run LaTeX in DIR (default: the .tex file's folder)

checks:
  --no-check              skip the built-in checks
  --compare DIR           render with LibreOffice, compare with the PDF,
                          write side-by-side images to DIR
```

Every conversion is checked against the PDF: each slide must contain exactly
the PDF page's characters, every line must fit its box, every box must lie on
the slide, and every PDF link must have a click target. Problems are printed
as `CHECK:` lines and the exit status is 1.

`--compare` goes further: it renders the deck with LibreOffice and matches
every text line against the PDF (position, line breaks, size, colour,
opacity, glyphs) and checks every link's target and area.

The modules can also be used on their own:

```python
from beamerpoint import convert, check
prs, report = convert("talk.pdf", "talk.pptx", shapes=True)
print(check(prs, report))

from beamerpoint.svg import page_to_svg        # PDF page -> SVG with real gradients
```

## How it works

1. A copy of the PDF has all glyphs removed (display-math operators are kept).
   With `--shapes`, `shapes.py` interprets each page's painting operations,
   decides which become native shapes (`gradients.py` turns shadings and
   soft masks into gradient fills or bands), and splits the page into stacking
   layers (native shapes, pictures of what is kept, raster images); each
   picture layer becomes a copy of the page that paints only its own
   operations.
2. `svg.py` exports each page (or picture layer, cropped to what it paints)
   as SVG. A small PDF content-stream interpreter
   first replaces axial/radial shadings with marker fills that become SVG
   gradients in the shading's own coordinates, and cuts soft-masked content
   into cropped raster islands. MuPDF writes the SVG; it is then compacted.
3. `convert.py` reads the text with PyMuPDF, groups lines into paragraphs,
   maps fonts, and writes text boxes, link hotspots, sections and the title
   placeholder with python-pptx.
4. `layouts.py` identifies every painting operation by what it paints
   (geometry, colours, clip, font, shading/image object) and finds those
   drawn identically on many frames, groups pages by that chrome, removes it
   from their slides (verified by rendering) and builds one slide layout per
   group.
5. `check()` and `fidelity.py` verify the result.

## Tests

`tests/cases/` holds small decks for the features above: Computer Modern and
serif fonts, 4:3, Unicode, math, Madrid/Berlin/Warsaw/metropolis themes,
tables, code listings, overlays, TikZ, pgfplots, rotated text, xelatex with
system fonts, every kind of link, shadings and soft shadows, and raw PDF
shadings (angled, non-extended, translucent, shading patterns, radial rings,
non-linear functions) and TikZ fadings.

```bash
python tests/run_tests.py              # all cases
python tests/run_tests.py --args=--shapes
python tests/run_tests.py math links   # cases whose name contains these
python tests/run_tests.py --pdf my.pdf # also check an existing PDF
```

Results go to `tests/out/summary.md`.

## Limitations

- PowerPoint's exact text metrics are not documented. Positions were tuned
  against LibreOffice and published font metrics; please report offsets you
  see in PowerPoint.
- Sub/superscripts are written at the line's size with a baseline shift;
  the viewer decides how much to shrink them.
- Text is mapped to Arial, Times New Roman or Courier New. Other system fonts
  used with xelatex/lualatex are approximated by these.
- Videos and other multimedia annotations are not converted yet.
- Themes whose navigation bars mark the current section or frame (Berlin's
  mini-frames) can get one layout per section, because the marks are drawn
  between pieces of the shared decoration.

## Acknowledgements

Inspired by [beampptx](https://github.com/kocurvik/beampptx) (MIT), which
embeds whole slides as SVG and converts internal Beamer links. Two of its
example decks are included in `tests/cases/` under its licence
(`tests/cases/LICENSE-beampptx`).

## Licence

MIT. See [LICENSE](LICENSE).
