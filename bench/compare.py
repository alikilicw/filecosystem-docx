"""Side-by-side picture of a case: the source PDF's pages on the left, the
converted Word file's (rendered by LibreOffice) on the right.

    python bench/compare.py RUN_DIR CASE [PAGES]   e.g. /work/runs/r2 corpus/links 2
"""
import sys
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageDraw

run, case = Path(sys.argv[1]), sys.argv[2]
pages = int(sys.argv[3]) if len(sys.argv) > 3 else 1
group, name = case.split("/")
src = {"corpus": Path("/work/corpus"), "real": Path("/work/real"), "samples": Path("/src/test/samples")}[group] / f"{name}.pdf"
out = run / "render" / f"{group}__{name}.pdf"


def render(path, n):
    if not path.exists():
        return []
    doc = pdfium.PdfDocument(str(path))
    return [doc[i].render(scale=0.8).to_pil() for i in range(min(n, len(doc)))]


left, right = render(src, pages), render(out, pages)
w = max(im.width for im in left + right)
h = max(im.height for im in left + right)
sheet = Image.new("RGB", (2 * w + 12, pages * (h + 12)), "#888")
for i in range(pages):
    for j, side in enumerate((left, right)):
        if i < len(side):
            sheet.paste(side[i], (j * (w + 12), i * (h + 12)))
ImageDraw.Draw(sheet).text((4, 4), "PDF", fill="red")
ImageDraw.Draw(sheet).text((w + 16, 4), "DOCX", fill="red")
target = run / f"cmp-{group}-{name}.png"
sheet.save(target)
print(target)
