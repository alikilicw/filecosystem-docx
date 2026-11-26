# Filecosystem fork of docx-from-pdf

Forked from [michael-provision/docx-from-pdf](https://github.com/michael-provision/docx-from-pdf)
at commit `3e241fe5842b4fb7b3020a6b998093618c495240` (version 0.1.7, 2026-10-21).
The upstream code is MIT-licensed (see `LICENSE`); so are the changes here.
PDFium, which `pypdfium2` bundles, is BSD-3-Clause/Apache-2.0: its license
file must ship with any image or binary built from this package.

## Changes

Fixes, each measured on the benchmark below:

- **Pages after a rotated page came out empty.** The rotation matrix is
  class-level state, and an unrotated page's identity matrix is falsy, so
  it was never reset. A server converting one document after another lost
  every later document's text.
- **Body text marked bold.** Some producers give every face of a family
  the same high descriptor weight (a regular Charis SIL reports 630); now
  weight counts only when it stands above the page's body text.
- **Words glued across line ends** ("aylık ödemeyi" became "aylıködemeyi").
  The space a PDF drops at a wrapped line is put back.
- **Lists.** Bulleted and numbered lists become real Word lists (numbering
  definitions, hanging indents, numbering that continues across pages);
  upstream left bullets as private-use symbol characters that Word cannot
  draw, and merged items into one paragraph.
- **Font names.** Word gets family names ("Liberation Sans"), not PostScript
  names ("LiberationSans-Bold"), and open fonts metric-compatible with
  Office fonts map back to them (Carlito → Calibri, Liberation Serif →
  Times New Roman). For fonts that are not embedded, PDFium's family name is
  that of its own substitute, so the base name is cleaned instead ("Arial,Bold"
  → Arial, "TimesNewRomanPSMT" → Times New Roman). Italic also comes from the
  font descriptor.
- **Hyperlinks were invisible.** The `w:hyperlink` was nested inside a run,
  which is invalid; Word and LibreOffice showed nothing of its text.
- **Two-column pages.** Justified lines were split at their stretched word
  gaps and taken for table cells; column detection ran row by row and fell
  apart when the columns' lines did not line up. Now gaps split a line only
  when they stand out from its word spacing, columns are found per band of
  the page, and columns are separated by a column break instead of a "next
  column" section break (which LibreOffice and Google Docs turn into a page
  break).
- **Whole pages dropped.** A section starting a little above the previous
  one's end got a negative "space before", which Word rejects; upstream then
  skipped the entire page (its body vanished from a two-column paper).
- **URW / TeX Gyre fonts** (LaTeX, Ghostscript output) map to the Office
  fonts they clone (Nimbus Roman → Times New Roman), so the text keeps its
  width and the page count stays put.
- **Images inside Form XObjects** (letterhead logos, journal covers) were
  placed at the page's bottom-left corner; their form's matrix is now applied
  (also to vector paths).
- **Justified two-line paragraphs** were left-aligned; the stretched word
  spacing of the first line now tells.
- **Headings glued to their paragraph** with a line break are split where the
  type size changes.
- **Large tables took minutes** (a 3-page paper timed out after 10 minutes):
  finding a cell scanned the whole table each time; cells are now cached.
- **Tables wider than in the PDF.** The table grid kept python-docx's equal
  columns over the full text width, and Word and LibreOffice size a table from
  its grid; the grid now takes the PDF's column widths, so the text after a
  table no longer looks indented.
- **Lines taken for centred.** A line a little narrower than its column
  counted as centred; now it must stand off both edges by a clear margin.
- **Superscripts.** Upstream set `run.superscript`, which python-docx does
  not have, so no superscript ever reached Word. Raised small characters
  (author affiliations, footnote marks) are now superscript runs, and a row
  whose superscript came first in the content stream is no longer split into
  two lines laid side by side (which became a table).

- **Coloured boxes of text** (a dark title band, a tinted tip box) came out
  as one table per line, each only as wide as its text. Lines inside one fill
  now make one table cell the size and colour of the box.
- **Numbered lists restarting at 1** went on counting from the previous list
  ("4." instead of "1."): a new numbering instance always gets a start value.
- **OCR-ed scans came out as pictures.** An OCR tool draws the words it read
  invisibly over the scan, and only visible text was taken, so the Word file
  got the picture and no text. A page with no visible text but an invisible
  layer now takes that layer as its text, leaving the scan out (it shows the
  same words); Tesseract's glyphless font becomes Arial.

## Service

`service/server.py` is the HTTP service the document worker calls
(`POST /convert` with the PDF, answers the .docx; `GET /health`), built by
the `Dockerfile` at the root. It uses only the standard library. Each
conversion runs in a child process that is killed after `TIMEOUT` seconds;
`CONCURRENCY` run at once, and a request that waits more than `QUEUE_WAIT`
seconds for a slot gets a 429. PDFs over `MAX_PAGES` pages, encrypted ones and
non-PDFs get a 422 with a code. Pages the converter gives up on are counted in
`X-Skipped-Pages`; a document where every page failed is a 422. The image
keeps PDFium's license texts in `/app/licenses`.

## Benchmark

`bench/` holds the tools used to measure every change:

- `bench/corpus.py` builds Word documents with known structure (lists,
  tables, columns, links, fonts, a CV, an invoice...) and exports them to
  PDF with LibreOffice; the .docx is the answer key.
- `bench/score.py` converts every PDF (each in its own process), renders the
  result with LibreOffice and scores text, glued words, bold, italic, lists,
  tables, alignment, page similarity and page count; `--baseline` marks
  changes against an earlier run with `+` and `!`.
- `bench/compare.py` draws a case's source and result side by side.

```sh
docker build -t docx-bench bench          # once (needs bench/requirements.txt, a copy of requirements.txt)
bench/run.sh python bench/corpus.py /work/corpus
bench/run.sh python bench/score.py /work/runs/NAME --baseline /work/runs/OLD/score.json
bench/run.sh python bench/compare.py /work/runs/NAME corpus/lists 1
```

Real documents to score go in `bench/work/real/` (not committed).
