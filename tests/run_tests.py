"""Compile every case in cases/, convert it with beamerpoint, render the PPTX
with LibreOffice and run the fidelity checks. Results go to out/<case>/ and
out/summary.md.

Usage:  python tests/run_tests.py [CASE-SUBSTRING ...] [--args "--shapes"] [-j N]
        python tests/run_tests.py --pdf my-deck.pdf   # also check existing PDFs
The first line of a case may name its engine:  % engine: xelatex
"""
import argparse
import re
import shutil
import subprocess
import sys
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from beamerpoint import fidelity

HERE = Path(__file__).resolve().parent
CASES, BUILD, OUT = HERE / "cases", HERE / "build", HERE / "out"


def compile_case(tex):
    first = tex.read_text().splitlines()[0]
    m = re.match(r"%\s*engine:\s*(\w+)", first)
    engine = m.group(1) if m else "pdflatex"
    out = BUILD / tex.stem
    out.mkdir(parents=True, exist_ok=True)
    for _ in range(2):                          # second run: TOC, nav bars, labels
        r = subprocess.run([engine, "-interaction=nonstopmode", "-halt-on-error",
                            f"-output-directory={out}", tex.name],
                           cwd=CASES, capture_output=True, text=True, timeout=300)
        if r.returncode:
            log = (out / (tex.stem + ".log"))
            tail = log.read_text(errors="replace")[-1500:] if log.exists() else r.stdout[-1500:]
            raise RuntimeError(f"{engine} failed:\n{tail}")
    return out / (tex.stem + ".pdf")


def run_case(name, pdf, conv_args):
    out = OUT / name
    shutil.rmtree(out, ignore_errors=True)
    out.mkdir(parents=True)
    res = dict(name=name, pdf=str(pdf), checks=[], fidelity=[], error=None)
    try:
        if pdf is None:
            pdf = compile_case(CASES / f"{name}.tex")
            res["pdf"] = str(pdf)
        pptx = out / f"{name}.pptx"
        r = subprocess.run([sys.executable, "-m", "beamerpoint", str(pdf), "-o", str(pptx),
                            *conv_args],
                           capture_output=True, text=True, timeout=600)
        (out / "convert.log").write_text(r.stdout + r.stderr)
        res["checks"] = [l[7:] for l in r.stdout.splitlines() if l.startswith("CHECK: ")]
        if not pptx.exists():
            raise RuntimeError("converter failed:\n" + r.stderr[-1500:])
        rendered = fidelity.render(pptx, out / "rendered")
        res["fidelity"] = fidelity.compare_pdfs(pdf, rendered) + \
            fidelity.compare_links(pdf, pptx) + fidelity.compare_alpha(pdf, pptx)
        fidelity.side_by_side(pdf, rendered, out / "img", res["fidelity"] or ["slide 0"])
        (out / "fidelity.txt").write_text("\n".join(res["fidelity"]) + "\n")
    except Exception as e:                       # keep going with other cases
        res["error"] = str(e)
    return res


def category(p):
    m = re.match(r"(?:slide \d+: )?(\w[\w-]*):", p)
    return m.group(1) if m else "other"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("only", nargs="*")
    ap.add_argument("--args", default="", help="extra beamerpoint arguments")
    ap.add_argument("--pdf", action="append", default=[], help="also check this PDF")
    ap.add_argument("-j", type=int, default=6)
    a = ap.parse_args()
    jobs = [(t.stem, None) for t in sorted(CASES.glob("*.tex"))
            if not a.only or any(o in t.stem for o in a.only)]
    jobs = [(Path(p).stem, Path(p).resolve()) for p in a.pdf] + jobs
    with ProcessPoolExecutor(a.j) as pool:
        results = list(pool.map(run_case, *zip(*jobs), [a.args.split()] * len(jobs)))
    lines = ["# beamerpoint corpus results", "",
             "| case | converter CHECKs | fidelity problems | by kind |", "|---|---|---|---|"]
    for r in results:
        kinds = Counter(category(p) for p in r["fidelity"])
        status = "ERROR" if r["error"] else str(len(r["fidelity"]))
        lines.append(f"| {r['name']} | {len(r['checks'])} | {status} | "
                     + ", ".join(f"{k} {v}" for k, v in kinds.most_common()) + " |")
    for r in results:
        lines += ["", f"## {r['name']}", ""]
        if r["error"]:
            lines += ["```", r["error"], "```"]
        lines += [f"- CHECK: {c}" for c in r["checks"]]
        lines += [f"- {p}" for p in r["fidelity"]]
        lines.append(f"- images: out/{r['name']}/img/")
    (OUT / "summary.md").write_text("\n".join(lines) + "\n")
    print("\n".join(lines[:len(results) + 4]))
    print(f"\nfull report: {OUT / 'summary.md'}")


if __name__ == "__main__":
    main()
