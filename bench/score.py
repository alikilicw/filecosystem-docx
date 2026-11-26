"""Converts every benchmark PDF and scores the result.

    python bench/score.py OUT_DIR [--baseline OLD.json] [--only NAME,...]

Inputs (all optional, whichever exist):
  /work/corpus/*.pdf  generated cases; the .docx beside each is the answer key
  /work/real/*.pdf    real documents, scored on text and looks only
  test/samples/*.pdf  upstream's samples, for regressions

Scores, each 0..1 (higher is better, "-" when it does not apply):
  text    words of the PDF's text found in the Word file (multiset F1)
  joined  1 - share of output words that are two source words glued together
  bold    bold words, F1 against the answer key
  italic  italic words, F1 against the answer key
  list    list paragraphs that came out as real Word list items
  table   tables that came out as tables
  align   paragraph alignment matching the answer key
  look    rendered pages compared with the PDF's (pages missing or extra count 0)
  pages   1 - relative page-count difference
"""
import argparse
import json
import re
import subprocess
import sys
import time
import unicodedata
from collections import Counter
from pathlib import Path

import cv2 as cv
import numpy as np
import pypdfium2 as pdfium
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn



METRICS = ["text", "joined", "bold", "italic", "list", "table", "align", "look", "pages"]


MARKER = re.compile(r"^(\(?([0-9]{1,3}|[a-zA-Z]|[ivxlcIVXLC]{1,6})[.)]|[•▪■□●○◦➢✓❖·o*–-]|[-])$")


def words(s):
    """Words of `s`, list markers left out: a converter that turns them into
    Word numbering has not lost them."""
    s = unicodedata.normalize("NFKC", s)
    return [w for w in re.split(r"\s+", s) if w and not MARKER.match(w)]


def f1(expected: Counter, got: Counter):
    if not expected and not got:
        return None
    common = sum((expected & got).values())
    if not common:
        return 0.0
    p = common / sum(got.values())
    r = common / sum(expected.values())
    return 2 * p * r / (p + r)


# --- reading Word files ---------------------------------------------------------

def all_text(doc):
    """Every piece of text in the body, headers and footers, text boxes included."""
    parts = [doc.element.body]
    for section in doc.sections:
        for hf in (section.header, section.footer, section.first_page_header, section.first_page_footer):
            if not hf.is_linked_to_previous:
                parts.append(hf._element)
    out = []
    for part in parts:
        for p in part.iter(qn("w:p")):
            out.append("".join(run_text(r) for r in p.iter(qn("w:r"))))
    return "\n".join(out)


def run_text(r):
    """A run's text; a superscript or subscript ("Smith^a", "x^2") counts
    as a word of its own, as a PDF's text extraction gives it."""
    text = "".join(t.text or "" for t in r.iter(qn("w:t")))
    va = r.find(f"{qn('w:rPr')}/{qn('w:vertAlign')}")
    if va is not None and va.get(qn("w:val")) in ("superscript", "subscript"):
        return f" {text} "
    return text


def style_flag(style, attr):
    while style is not None:
        v = getattr(style.font, attr)
        if v is not None:
            return v
        style = style.base_style
    return None


def run_flag(run, paragraph, attr):
    v = getattr(run.font, attr)
    if v is None and run.style is not None and run.style.name != "Default Paragraph Font":
        v = style_flag(run.style, attr)
    if v is None:
        v = style_flag(paragraph.style, attr)
    return bool(v)


def paragraphs(doc):
    """Body paragraphs, table cells included, in document order."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    def walk(container):
        for el in container.iterchildren():
            if el.tag == qn("w:p"):
                yield Paragraph(el, doc.part)
            elif el.tag == qn("w:tbl"):
                for tc in el.iter(qn("w:tc")):
                    for p in tc.iterchildren(qn("w:p")):
                        yield Paragraph(p, doc.part)
            elif el.tag in (qn("w:sdt"), qn("w:sdtContent")):
                yield from walk(el)
    # Text boxes (shapes) hold paragraphs too; the converter uses them for
    # floating text.
    seen = set()
    for p in walk(doc.element.body):
        seen.add(id(p._p))
        yield p
    for el in doc.element.body.iter(qn("w:txbxContent")):
        for p in el.iter(qn("w:p")):
            yield Paragraph(p, doc.part)


def marked_words(doc, attr):
    c = Counter()
    for p in paragraphs(doc):
        for r in p.runs:
            if r.text.strip() and run_flag(r, p, attr):
                c.update(words(r.text))
    return c


def is_list(p):
    ppr = p._p.pPr
    if ppr is not None and ppr.numPr is not None:
        return True
    style = p.style
    while style is not None:
        if style.element.pPr is not None and style.element.pPr.numPr is not None:
            return True
        style = style.base_style
    return False


def alignment(p):
    a = p.paragraph_format.alignment
    style = p.style
    while a is None and style is not None:
        a = style.paragraph_format.alignment
        style = style.base_style
    return WD_ALIGN_PARAGRAPH.LEFT if a in (None, WD_ALIGN_PARAGRAPH.LEFT) else a


def key(s):
    return " ".join(words(s))[:40]


# --- scoring ------------------------------------------------------------------

def matched(key_paras, out_paras):
    """Pairs (answer key paragraph, output paragraph) with the same opening
    words, aligned in document order."""
    import difflib
    a = [key(p.text) for p in key_paras]
    b = [key(p.text) for p in out_paras]
    pairs = []
    for block in difflib.SequenceMatcher(None, a, b, autojunk=False).get_matching_blocks():
        for k in range(block.size):
            pairs.append((key_paras[block.a + k], out_paras[block.b + k]))
    return pairs


def pdf_text(path):
    doc = pdfium.PdfDocument(str(path))
    try:
        return "\n".join(page.get_textpage().get_text_range() for page in doc)
    finally:
        doc.close()


def renders(path, scale=0.5):
    doc = pdfium.PdfDocument(str(path))
    try:
        return [cv.cvtColor(np.array(page.render(scale=scale).to_pil().convert("RGB")), cv.COLOR_RGB2GRAY) for page in doc]
    finally:
        doc.close()


def look(src_pages, out_pages):
    """Mean page similarity; a page only one side has scores 0.

    Similarity compares where the ink is, blurred so that a letter a pixel off
    still counts: 1 - |a - b| / (ink in a + ink in b).
    """
    if not src_pages:
        return None
    total = 0.0
    for a, b in zip(src_pages, out_pages):
        if a.shape != b.shape:
            b = cv.resize(b, (a.shape[1], a.shape[0]), interpolation=cv.INTER_AREA)
        ia = cv.GaussianBlur(255 - a.astype(np.float32), (9, 9), 0)
        ib = cv.GaussianBlur(255 - b.astype(np.float32), (9, 9), 0)
        ink = ia.sum() + ib.sum()
        total += 1.0 if ink == 0 else max(0.0, 1 - np.abs(ia - ib).sum() / ink)
    return float(total / max(len(src_pages), len(out_pages)))


def joined(src_words, out_words):
    vocab = set(src_words)
    bad = 0
    for w in out_words:
        if w in vocab:
            continue
        for i in range(1, len(w)):
            if w[:i] in vocab and w[i:] in vocab:
                bad += 1
                break
    return 1 - bad / max(1, len(out_words))


def score(pdf, docx, rendered, answer):
    src_words = words(pdf_text(pdf))
    out = Document(str(docx))
    out_words = words(all_text(out))
    s = {
        "text": f1(Counter(src_words), Counter(out_words)),
        "joined": joined(src_words, out_words),
    }
    src_pages = renders(pdf)
    out_pages = renders(rendered) if rendered.exists() else []
    s["look"] = look(src_pages, out_pages)
    s["pages"] = max(0.0, 1 - abs(len(out_pages) - len(src_pages)) / len(src_pages)) if src_pages else None
    if answer is not None:
        key_doc = Document(str(answer))
        s["bold"] = f1(marked_words(key_doc, "bold"), marked_words(out, "bold"))
        s["italic"] = f1(marked_words(key_doc, "italic"), marked_words(out, "italic"))
        # Paragraphs paired in document order (the same opening words can
        # start several paragraphs).
        key_paras = [p for p in paragraphs(key_doc) if p.text.strip()]
        out_paras = [p for p in paragraphs(out) if p.text.strip()]
        pairs = matched(key_paras, out_paras)
        want = [p for p in key_paras if is_list(p)]
        s["list"] = sum(1 for a, b in pairs if is_list(a) and is_list(b)) / len(want) if want else None
        n_key = len(key_doc.tables)
        s["table"] = min(n_key, len(out.tables)) / max(n_key, len(out.tables)) if n_key else None
        long = [(a, b) for a, b in pairs if len(words(a.text)) > 8]
        s["align"] = sum(1 for a, b in long if alignment(a) == alignment(b)) / len(long) if long else None
    return s


CONVERT = """
import logging, sys
logging.disable(logging.CRITICAL)
from docx_from_pdf import Converter
c = Converter(sys.argv[1])
try:
    c.convert(sys.argv[2])
finally:
    c.close()
"""


def convert(pdf, docx):
    """Each document in its own process, so one cannot leave state behind
    for the next, and a crash or a hang costs only that document."""
    t = time.time()
    subprocess.run([sys.executable, "-c", CONVERT, str(pdf), str(docx)], check=True, timeout=600,
                   stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)
    return time.time() - t


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("out")
    ap.add_argument("--baseline")
    ap.add_argument("--only")
    ap.add_argument("--skip-samples", action="store_true")
    ap.add_argument("--rescore", action="store_true", help="score the existing output again")
    args = ap.parse_args()

    out = Path(args.out)
    (out / "docx").mkdir(parents=True, exist_ok=True)
    (out / "render").mkdir(parents=True, exist_ok=True)
    cases = []
    for group, folder in (("corpus", Path("/work/corpus")), ("real", Path("/work/real")), ("samples", Path("/src/test/samples"))):
        if group == "samples" and args.skip_samples:
            continue
        for pdf in sorted(folder.glob("*.pdf")) if folder.exists() else []:
            answer = pdf.with_suffix(".docx") if group == "corpus" else None
            cases.append((f"{group}/{pdf.stem}", pdf, answer))
    if args.only:
        names = args.only.split(",")
        cases = [c for c in cases if any((n == c[0]) if "/" in n else (n in c[0]) for n in names)]

    import logging
    logging.disable(logging.CRITICAL)
    seconds = {}
    if args.rescore:
        old = json.loads((out / "score.json").read_text()) if (out / "score.json").exists() else {}
        seconds = {n: old.get(n, {}).get("seconds", 0) for n, _, _ in cases}
    for name, pdf, _ in ([] if args.rescore else cases):
        docx = out / "docx" / (name.replace("/", "__") + ".docx")
        try:
            seconds[name] = convert(pdf, docx)
        except Exception as e:  # a crash scores zero everywhere
            print(f"{name}: conversion failed: {e!r}", file=sys.stderr)
            seconds[name] = None
    done = [str(out / "docx" / (n.replace("/", "__") + ".docx")) for n, _, _ in cases if seconds[n] is not None]
    for i in range(0, 0 if args.rescore else len(done), 20):
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out / "render")] + done[i:i + 20],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=900)

    results = {}
    for name, pdf, answer in cases:
        stem = name.replace("/", "__")
        if seconds[name] is None:
            results[name] = {m: 0.0 for m in METRICS} | {"seconds": None}
            continue
        s = score(pdf, out / "docx" / f"{stem}.docx", out / "render" / f"{stem}.pdf", answer if answer and answer.exists() else None)
        s["seconds"] = round(seconds[name], 2)
        results[name] = s
    (out / "score.json").write_text(json.dumps(results, indent=1))

    base = json.loads(Path(args.baseline).read_text()) if args.baseline else {}
    fmt = lambda v: "   -  " if v is None else f"{v:6.3f}"
    print(f"{'case':34}" + "".join(f"{m:>8}" for m in METRICS))
    for name, s in results.items():
        line = f"{name[:34]:34}"
        for m in METRICS:
            v = s.get(m)
            b = base.get(name, {}).get(m)
            mark = " "
            if v is not None and b is not None:
                mark = "+" if v > b + 0.005 else "!" if v < b - 0.005 else " "
            line += f"  {fmt(v)}{mark}"
        print(line)
    for group in ("corpus", "real", "samples"):
        rows = [s for n, s in results.items() if n.startswith(group)]
        if not rows:
            continue
        line = f"{'MEAN ' + group:34}"
        for m in METRICS:
            vals = [s[m] for s in rows if s.get(m) is not None]
            bvals = [base[n][m] for n, s in results.items() if n.startswith(group) and n in base and base[n].get(m) is not None]
            v = sum(vals) / len(vals) if vals else None
            b = sum(bvals) / len(bvals) if bvals else None
            mark = " " if v is None or b is None else "+" if v > b + 0.002 else "!" if v < b - 0.002 else " "
            line += f"  {fmt(v)}{mark}"
        print(line)


if __name__ == "__main__":
    main()
