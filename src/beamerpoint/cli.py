"""Command line: beamerpoint SLIDES.tex|SLIDES.pdf [-o OUT.pptx] [options]."""
import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from . import __version__
from .convert import check, convert


def compile_tex(tex, engine, build_dir, cwd):
    """Compile with latexmk (handles bibtex/biber and reruns); return the PDF."""
    latexmk = shutil.which("latexmk")
    flag = {"pdflatex": "-pdf", "xelatex": "-xelatex", "lualatex": "-lualatex"}[engine]
    if latexmk:
        cmd = [latexmk, flag, "-interaction=nonstopmode", "-halt-on-error",
               f"-outdir={build_dir}", str(tex)]
        runs = [cmd]
    else:                                         # plain engine, twice
        exe = shutil.which(engine)
        if not exe:
            sys.exit(f"error: neither latexmk nor {engine} found")
        cmd = [exe, "-interaction=nonstopmode", "-halt-on-error",
               f"-output-directory={build_dir}", str(tex)]
        runs = [cmd, cmd]
    for c in runs:
        r = subprocess.run(c, cwd=cwd, capture_output=True, text=True)
        if r.returncode:
            log = Path(build_dir) / (Path(tex).stem + ".log")
            tail = log.read_text(errors="replace")[-3000:] if log.exists() else r.stdout[-3000:]
            sys.exit(f"error: LaTeX failed ({' '.join(c[:2])})\n{tail}")
    pdf = Path(build_dir) / (Path(tex).stem + ".pdf")
    if not pdf.exists():
        sys.exit(f"error: LaTeX produced no {pdf.name}")
    return pdf


def report_leftovers(report):
    """Print what stayed a picture on each slide (--shapes), and why."""
    total, kinds, native = 0, {}, 0
    for n, rep in enumerate(report, start=1):
        native += rep.get("native_shapes") or 0
        left = rep.get("leftovers") or []
        if rep.get("fallback"):
            print(f"slide {n}: blend mode or unreadable content: single background picture")
        if not left:
            continue
        total += len(left)
        parts = []
        for l in left:
            parts.append(f"{l['name']} (" + ", ".join(
                f"{r} {c}" for r, c in l["reasons"].items()) + ")")
            for r, c in l["reasons"].items():
                kinds[r] = kinds.get(r, 0) + c
        print(f"slide {n}: {len(left)} picture(s): " + "; ".join(parts))
    print(f"{native} native shapes; {total} pictures"
          + (" holding: " + ", ".join(f"{r} {c}" for r, c in
                                      sorted(kinds.items(), key=lambda kv: -kv[1]))
             if kinds else ""))


def main(argv=None):
    ap = argparse.ArgumentParser(
        prog="beamerpoint",
        description="Convert LaTeX Beamer slides (.tex or compiled .pdf) into an "
                    "editable PowerPoint deck with exact vector graphics and "
                    "working links.")
    ap.add_argument("input", help="a .tex file (compiled first) or a .pdf")
    ap.add_argument("-o", "--output", help="output .pptx (default: input name)")
    ap.add_argument("--version", action="version", version=f"beamerpoint {__version__}")
    g = ap.add_argument_group("conversion")
    g.add_argument("--text", choices=("native", "vector"), default="native",
                   help="native: editable text boxes (default); vector: text stays as "
                        "exact outlines in the slide graphics")
    g.add_argument("--shapes", action="store_true",
                   help="turn diagrams and plots into native, editable shapes "
                        "(anything that cannot be matched exactly stays in the picture)")
    g.add_argument("--gradients", choices=("native", "bands"), default="native",
                   help="with --shapes: native: axial shadings become PowerPoint "
                        "gradient fills where exact, others solid bands (default); "
                        "bands: every shading as solid bands, one per 8-bit colour "
                        "step (for viewers with unreliable gradient import)")
    g.add_argument("--breaks", choices=("pdf", "auto"), default="pdf",
                   help="pdf: manual line breaks where LaTeX broke lines, identical in "
                        "every viewer (default); auto: flowing paragraphs")
    g.add_argument("--raster", action="store_true",
                   help="embed slide graphics as a 200 dpi PNG instead of SVG")
    g.add_argument("--no-links", action="store_true",
                   help="do not turn PDF links into click actions")
    g.add_argument("--no-layouts", action="store_true",
                   help="keep the theme's repeated decoration (background, title bar, "
                        "footline, logos) on every slide instead of on slide layouts")
    g = ap.add_argument_group("LaTeX (for .tex input)")
    g.add_argument("--engine", choices=("pdflatex", "xelatex", "lualatex"),
                   default="pdflatex")
    g.add_argument("--build-dir", help="keep LaTeX output here (default: a temp dir)")
    g.add_argument("--latex-cwd", help="directory to run LaTeX in (default: the .tex's)")
    g = ap.add_argument_group("checks")
    g.add_argument("--no-check", action="store_true",
                   help="skip the built-in text, line-break, bounds and link checks")
    g.add_argument("--compare", metavar="DIR",
                   help="render the deck with LibreOffice, compare text positions and "
                        "links with the PDF, and write side-by-side images to DIR")
    a = ap.parse_args(argv)

    src = Path(a.input)
    if not src.exists():
        sys.exit(f"error: {src} not found")
    out = Path(a.output) if a.output else src.with_suffix(".pptx")

    tmp = tempfile.mkdtemp(prefix="beamerpoint-")
    try:
        if src.suffix.lower() == ".tex":
            build = Path(a.build_dir) if a.build_dir else Path(tmp) / "latex"
            build.mkdir(parents=True, exist_ok=True)
            cwd = Path(a.latex_cwd) if a.latex_cwd else src.resolve().parent
            print(f"compiling {src} with {a.engine}")
            pdf = compile_tex(src.resolve(), a.engine, build.resolve(), cwd)
        elif src.suffix.lower() == ".pdf":
            pdf = src
        else:
            sys.exit("error: input must be a .tex or .pdf file")

        work = Path(tmp) / "work"
        work.mkdir()
        prs, report = convert(str(pdf), str(out), text=a.text, raster=a.raster,
                              links=not a.no_links, breaks=a.breaks, shapes=a.shapes,
                              layouts=not a.no_layouts, workdir=str(work),
                              gradients=a.gradients)
        print(f"wrote {out}: {len(prs.slides)} slides")
        if a.shapes:
            report_leftovers(report)

        problems = [] if a.no_check else check(prs, report)
        if a.compare:
            from .fidelity import compare_alpha, compare_links, compare_pdfs, render, \
                side_by_side
            rendered = render(str(out), tmp)
            found = (compare_pdfs(str(pdf), rendered) + compare_links(str(pdf), str(out))
                     + compare_alpha(str(pdf), str(out)))
            side_by_side(str(pdf), rendered, a.compare)
            print(f"side-by-side images (PDF above, PowerPoint below): {a.compare}/")
            problems += found
        for p in problems:
            print("CHECK:", p)
        if problems:
            return 1
        if not a.no_check:
            nlinks = sum(len(r["links"]) for r in report)
            print(f"checks passed: text and line breaks match the PDF, all boxes on the "
                  f"slide, {nlinks} links converted")
        return 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
