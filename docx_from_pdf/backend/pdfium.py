"""PDFium-backed document and page primitives."""

from __future__ import annotations

from ctypes import byref, c_double, c_float, c_int, c_uint, create_string_buffer
from io import BytesIO
from collections import namedtuple
from math import cos, pi, sin, sqrt
from pathlib import Path

import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_c

from ..common.geometry import Matrix, Point, Rect
from ..common.lists import symbol_char
from ..common.share import RectType

INVISIBLE_TEXT_RENDER_MODE = pdfium_c.FPDF_TEXTRENDERMODE_INVISIBLE
# Open fonts made to the same metrics as Office fonts. A PDF exported on a
# system without the Office fonts names these; Word users have the originals,
# which set the text exactly the same width.
OFFICE_EQUIVALENTS = {
    # Tesseract's OCR layer: a font with no glyphs, which no machine has.
    # The scan's real typeface is unknown, so the text gets a common one.
    "glyphlessfont": "Arial",
    "carlito": "Calibri",
    "caladea": "Cambria",
    "liberation sans": "Arial",
    "liberation serif": "Times New Roman",
    "liberation mono": "Courier New",
    "liberation sans narrow": "Arial Narrow",
    "arimo": "Arial",
    "tinos": "Times New Roman",
    "cousine": "Courier New",
    # URW and TeX Gyre clones of the PostScript core fonts (LaTeX, Ghostscript).
    "nimbus roman no9 l": "Times New Roman",
    "nimbus roman": "Times New Roman",
    "nimbusromno9l": "Times New Roman",
    "nimbus sans l": "Arial",
    "nimbus sans": "Arial",
    "nimbussanl": "Arial",
    "nimbus mono l": "Courier New",
    "nimbus mono ps": "Courier New",
    "nimbusmonl": "Courier New",
    "tex gyre termes": "Times New Roman",
    "tex gyre heros": "Arial",
    "tex gyre cursor": "Courier New",
    "tex gyre pagella": "Palatino Linotype",
    "urw palladio l": "Palatino Linotype",
    "p052": "Palatino Linotype",
}
PdfMatrix6 = namedtuple("PdfMatrix6", "a b c d e f")


def _compose(first, then):
    """The matrix applying `first`, then `then` (PDF row-vector convention)."""
    return PdfMatrix6(
        first.a * then.a + first.b * then.c,
        first.a * then.b + first.b * then.d,
        first.c * then.a + first.d * then.c,
        first.c * then.b + first.d * then.d,
        first.e * then.a + first.f * then.c + then.e,
        first.e * then.b + first.f * then.d + then.f,
    )


# PostScript names of common fonts whose family name has spaces.
POSTSCRIPT_FAMILIES = {
    "TimesNewRoman": "Times New Roman",
    "CourierNew": "Courier New",
    "ArialNarrow": "Arial Narrow",
    "ArialBlack": "Arial Black",
    "ComicSansMS": "Comic Sans MS",
    "TrebuchetMS": "Trebuchet MS",
    "SegoeUI": "Segoe UI",
    "BookAntiqua": "Book Antiqua",
    "CenturyGothic": "Century Gothic",
    "GillSansMT": "Gill Sans MT",
    "LucidaSans": "Lucida Sans",
    "LucidaConsole": "Lucida Console",
    "PalatinoLinotype": "Palatino Linotype",
    "FranklinGothic": "Franklin Gothic",
    "TimesNewRomanPS": "Times New Roman",
    "Times": "Times New Roman",
    "Helvetica": "Arial",
    "Courier": "Courier New",
}

# Descriptor flag: the font is italic (PDF 32000-1, table 123).
FONT_FLAG_ITALIC = 1 << 6

STROKED_FILL_RENDER_MODES = (
    pdfium_c.FPDF_TEXTRENDERMODE_FILL_STROKE,
    pdfium_c.FPDF_TEXTRENDERMODE_FILL_STROKE_CLIP,
)


class PdfiumDocument:
    """Document wrapper exposing the subset of behavior used by the converter."""

    def __init__(self, pdf_file: str | None = None, password: str | None = None, stream: bytes | None = None):
        self._source = stream if stream is not None else Path(pdf_file)
        self.needs_pass = False
        try:
            self._document = pdfium.PdfDocument(self._source, password=password or None)
        except pdfium.PdfiumError:
            self._document = None
            self.needs_pass = True

    def __len__(self):
        return len(self._document)

    def __iter__(self):
        for page_index in range(len(self)):
            yield self[page_index]

    def __getitem__(self, page_index: int):
        return PdfiumPage(self, page_index)

    def authenticate(self, password: str):
        try:
            self._document = pdfium.PdfDocument(self._source, password=password or None)
        except pdfium.PdfiumError:
            return False
        self.needs_pass = False
        return True

    def close(self):
        if self._document is not None:
            self._document.close()


class PdfiumPage:
    """Page wrapper with extraction helpers."""

    def __init__(self, document: PdfiumDocument, page_index: int):
        self.parent = document
        self.page_index = page_index
        self._page = document._document[page_index]
        self._pdf_cropbox = self._page.get_cropbox()
        crop_left, crop_bottom, crop_right, crop_top = self._pdf_cropbox
        unrotated_width = crop_right - crop_left
        unrotated_height = crop_top - crop_bottom
        self._unrotated_height = unrotated_height
        self.rotation = self._page.get_rotation()
        self.rotation_matrix = self._build_rotation_matrix(unrotated_width, unrotated_height)
        if self.rotation in (90, 270):
            self.width, self.height = unrotated_height, unrotated_width
        else:
            self.width, self.height = unrotated_width, unrotated_height
        self.rect = Rect(0.0, 0.0, self.width, self.height)
        self.cropbox = self.rect
        self._fonts = {}

    def _build_rotation_matrix(self, width: float, height: float):
        """Map un-rotated top-left page coordinates to the visible (rotated) page CS."""
        if self.rotation == 90:
            return Matrix(0.0, 1.0, -1.0, 0.0, height, 0.0)
        if self.rotation == 180:
            return Matrix(-1.0, 0.0, 0.0, -1.0, width, height)
        if self.rotation == 270:
            return Matrix(0.0, -1.0, 1.0, 0.0, 0.0, width)
        return Matrix()

    def close(self):
        self._page.close()

    def extract_text_blocks(self, sort=None, include: str = "visible"):
        text_page = self._page.get_textpage()
        invisible_rects = self._invisible_text_object_rects()
        chars = self._extract_chars(text_page, invisible_rects, include)
        if sort:
            chars.sort(key=lambda char: (char["bbox"][1], char["bbox"][0]))
        lines = self._group_chars_into_lines(chars)
        return [{"type": 0, "bbox": self._bbox_for_lines(lines), "lines": lines}] if lines else []

    def extract_images(self, clip_image_res_ratio: float = 3.0):
        images = []
        for image_object, form_matrix in self._objects(pdfium_c.FPDF_PAGEOBJ_IMAGE):
            bbox = self._pdf_bounds_to_page_rect(self._bounds(image_object, form_matrix))
            if bbox.get_area() <= 4:
                continue
            pil_image = image_object.get_bitmap(render=True).to_pil()
            if self.rotation:
                pil_image = pil_image.rotate(-self.rotation, expand=True)
            output = BytesIO()
            pil_image.save(output, format="PNG")
            images.append(
                {
                    "type": 1,
                    "bbox": tuple(bbox),
                    "width": pil_image.width,
                    "height": pil_image.height,
                    "image": output.getvalue(),
                }
            )
        return images

    def extract_hyperlinks(self):
        links = []
        start_position = c_int(0)
        link_annotation = pdfium_c.FPDF_LINK()
        document_handle = self.parent._document.raw
        while pdfium_c.FPDFLink_Enumerate(self._page.raw, byref(start_position), byref(link_annotation)):
            action = pdfium_c.FPDFLink_GetAction(link_annotation)
            if not action or pdfium_c.FPDFAction_GetType(action) != pdfium_c.PDFACTION_URI:
                continue
            length = pdfium_c.FPDFAction_GetURIPath(document_handle, action, None, 0)
            if length <= 1:
                continue
            buffer = create_string_buffer(length)
            pdfium_c.FPDFAction_GetURIPath(document_handle, action, buffer, length)
            uri = buffer.value.decode("utf-8", errors="ignore")
            if not uri:
                continue
            rect = pdfium_c.FS_RECTF()
            if not pdfium_c.FPDFLink_GetAnnotRect(link_annotation, byref(rect)):
                continue
            bbox = self._pdf_bounds_to_page_rect((rect.left, rect.bottom, rect.right, rect.top)) * self.rotation_matrix
            links.append({"type": RectType.HYPERLINK.value, "bbox": tuple(bbox), "uri": uri})
        return links

    def _invisible_text_object_rects(self):
        rects = []
        for text_object, form_matrix in self._objects(pdfium_c.FPDF_PAGEOBJ_TEXT):
            if pdfium_c.FPDFTextObj_GetTextRenderMode(text_object) == INVISIBLE_TEXT_RENDER_MODE:
                rects.append(self._pdf_bounds_to_page_rect(self._bounds(text_object, form_matrix)))
        return rects

    def extract_paths(self):
        paths = []
        for path_object, form_matrix in self._objects(pdfium_c.FPDF_PAGEOBJ_PATH):
            items = self._extract_path_items(path_object, form_matrix)
            if not items:
                continue
            fill_mode = c_int()
            stroke = c_int()
            pdfium_c.FPDFPath_GetDrawMode(path_object, byref(fill_mode), byref(stroke))
            path_type = ""
            if fill_mode.value:
                path_type += "f"
            if stroke.value:
                path_type += "s"
            if not path_type:
                continue
            stroke_width = c_float()
            pdfium_c.FPDFPageObj_GetStrokeWidth(path_object, byref(stroke_width))
            paths.append(
                {
                    "type": path_type,
                    "items": items,
                    "width": max(0.1, float(stroke_width.value)),
                    "color": self._get_object_color(path_object, stroke=True),
                    "fill": self._get_object_color(path_object, stroke=False),
                    "closePath": any(item[0] == "close" for item in items),
                }
            )
        return paths

    def render_clip_to_png(self, bbox=None, zoom: float = 3.0, rm_text: bool = False, rm_image: bool = False):
        clip = Rect(bbox) if bbox is not None else self.rect
        crop = (
            max(0.0, clip.x0),
            max(0.0, self.height - clip.y1),
            max(0.0, self.width - clip.x1),
            max(0.0, clip.y0),
        )
        deactivated_objects = self._deactivate_page_objects(rm_text=rm_text, rm_image=rm_image)
        try:
            bitmap = self._page.render(scale=zoom, crop=crop, rev_byteorder=True)
            pil_image = bitmap.to_pil()
            output = BytesIO()
            pil_image.save(output, format="PNG")
            return output.getvalue(), pil_image.width, pil_image.height
        finally:
            for page_object in deactivated_objects:
                pdfium_c.FPDFPageObj_SetIsActive(page_object, 1)

    def _extract_chars(self, text_page, invisible_rects, include: str):
        chars = []
        body_weight = self._body_font_weight(text_page)
        for char_index in range(text_page.count_chars()):
            character = self._xml_compatible_text(text_page.get_text_range(char_index, 1))
            if not character:
                continue
            bbox = self._pdf_bounds_to_page_rect(text_page.get_charbox(char_index, loose=True))
            if bbox.is_empty:
                continue
            is_hidden = any(self._rect_intersection_ratio(bbox, rect) >= 0.5 for rect in invisible_rects)
            if include == "hidden" and not is_hidden:
                continue
            if include == "visible" and is_hidden:
                continue
            origin_x = c_double()
            origin_y = c_double()
            pdfium_c.FPDFText_GetCharOrigin(text_page, char_index, byref(origin_x), byref(origin_y))
            raw_font_name = self._raw_font_name(text_page, char_index)
            font_name, italic = self._font(text_page, char_index, raw_font_name)
            # A symbol font's bullet is a private code no other font draws.
            unicode_char = symbol_char(character, raw_font_name)
            if unicode_char:
                character, font_name = unicode_char, "Arial"
            font_size = self._effective_font_size(text_page, char_index)
            chars.append(
                {
                    "c": character,
                    "bbox": tuple(bbox),
                    "origin": (float(origin_x.value), self._unrotated_height - float(origin_y.value)),
                    "dir": self._text_direction(text_page, char_index),
                    "font": font_name,
                    "size": font_size,
                    "color": self._text_color(text_page, char_index),
                    "flags": self._font_flags(text_page, char_index, raw_font_name, body_weight) | (2**1 if italic else 0),
                }
            )
        return chars

    def _group_chars_into_lines(self, chars):
        lines = []
        for char in chars:
            for line in reversed(lines[-8:]):
                if line["_dir"] != char["dir"]:
                    continue
                if abs(line["_center"] - self._line_center(char)) <= self._line_grouping_threshold(char):
                    line["_chars"].append(char)
                    line["_center"] = self._weighted_line_center(line["_chars"])
                    break
            else:
                lines.append({"_center": self._line_center(char), "_dir": char["dir"], "_chars": [char]})

        lines = self._merge_rows(lines)
        lines = self._attach_scripts(lines)

        raw_lines = []
        for line in sorted(lines, key=self._line_sort_key):
            line_chars = self._sort_line_chars(line["_chars"], line["_dir"])
            for segment_chars in self._split_line_chars_by_gap(line_chars, line["_dir"]):
                self._add_missing_spaces(segment_chars, line["_dir"])
                spans = self._group_chars_into_spans(segment_chars)
                raw_lines.append({"wmode": 0, "dir": line["_dir"], "bbox": self._bbox_for_spans(spans), "spans": spans})
        return raw_lines

    @staticmethod
    def _merge_rows(lines):
        """Merge lines grouped apart although on the same row.

        Chars join the latest line whose centre is close enough; when a
        superscript comes first in the content stream, the rest of the row
        joins the superscript's line and the row's start stays alone, so the
        row became two lines side by side (and then a table). Only rows with
        smaller characters in them are merged: same-size lines side by side
        are a form's labels and values, or table cells, which the gap split
        keeps apart anyway. Lines that run over each other (labels in a
        figure) stay apart.
        """
        merged = []
        for line in sorted(lines, key=lambda l: (l["_dir"], l["_center"])):
            target = None
            for previous in reversed(merged[-4:]):
                if previous["_dir"] != line["_dir"]:
                    break
                extent = max(PdfiumPage._char_extent(c) for c in previous["_chars"] + line["_chars"])
                sizes = [c["size"] for c in previous["_chars"] + line["_chars"] if not c["c"].isspace()]
                a, b = PdfiumPage._median_size(previous), PdfiumPage._median_size(line)
                # one text size with smaller characters in it, not a label
                # and its value set in two sizes
                if sizes and min(sizes) < 0.85 * max(sizes) and min(a, b) >= 0.85 * max(a, b) \
                        and abs(previous["_center"] - line["_center"]) <= max(1.5, 0.35 * extent) \
                        and not PdfiumPage._overlap_along(previous, line):
                    target = previous
                    break
            if target is None:
                merged.append(line)
            else:
                target["_chars"].extend(line["_chars"])
                target["_center"] = PdfiumPage._weighted_line_center(target["_chars"])
        return merged

    @staticmethod
    def _median_size(line):
        sizes = sorted(c["size"] for c in line["_chars"] if not c["c"].isspace()) or [0.0]
        return sizes[len(sizes) // 2]

    @staticmethod
    def _overlap_along(a, b):
        """Whether characters of two lines lie over each other along the
        text (labels in a figure), rather than side by side in one row."""
        i = 1 if a["_dir"] == (0.0, -1.0) else 0

        def spans(line):
            out = []
            for x0, x1 in sorted((c["bbox"][i], c["bbox"][i + 2]) for c in line["_chars"] if not c["c"].isspace()):
                if out and x0 <= out[-1][1]:
                    out[-1][1] = max(out[-1][1], x1)
                else:
                    out.append([x0, x1])
            return out

        sa, sb = spans(a), spans(b)
        j = 0
        for x0, x1 in sa:
            while j < len(sb) and sb[j][1] <= x0:
                j += 1
            k = j
            while k < len(sb) and sb[k][0] < x1:
                if min(x1, sb[k][1]) - max(x0, sb[k][0]) > 1.0:
                    return True
                k += 1
        return False

    @staticmethod
    def _attach_scripts(lines):
        """Put superscripts back into their line.

        A superscript ("Ogungbemi^a") sits too high to be grouped with its
        line, so it became a line of its own; laid next to its line it was
        taken for the cells of a table. A line of smaller characters, each
        raised above and touching a character of a larger line, joins it.
        Raised small characters are marked superscript and given the line's
        size, which Word scales down again. Subscripts are left alone: most
        are in equations, whose pieces are better left where they are.
        """
        horizontal = [line for line in lines if line["_dir"] == (1.0, 0.0)]

        def size(chars):
            sizes = sorted(c["size"] for c in chars if not c["c"].isspace()) or [0.0]
            return sizes[len(sizes) // 2]

        def body_of(line):
            line_size = size(line["_chars"])
            body = [c for c in line["_chars"] if c["size"] >= 0.85 * line_size and not c["c"].isspace()]
            if not body:
                return None
            baselines = sorted(c["origin"][1] for c in body)
            return (line_size, min(c["bbox"][1] for c in body), max(c["bbox"][3] for c in body),
                    baselines[len(baselines) // 2])

        def raised(char, body):
            line_size, _, _, baseline = body
            return char["size"] < 0.85 * line_size and char["origin"][1] < baseline - 0.2 * line_size

        def host_for(char, candidates):
            x0, y0, x1, y1 = char["bbox"]
            for line, body in candidates:
                line_size, top, bottom, _ = body
                if not raised(char, body) or y1 < top or y0 > bottom:
                    continue
                if any(c["bbox"][0] - line_size <= x1 and x0 <= c["bbox"][2] + line_size for c in line["_chars"]):
                    return line
            return None

        merged = set()
        for small in horizontal:
            small_size = size(small["_chars"])
            candidates = []
            for line in horizontal:
                if line is small or id(line) in merged:
                    continue
                body = body_of(line)
                if body and small_size <= 0.85 * body[0]:
                    candidates.append((line, body))
            if not candidates:
                continue
            hosts = [None if c["c"].isspace() else host_for(c, candidates) for c in small["_chars"]]
            if any(h is None for h, c in zip(hosts, small["_chars"]) if not c["c"].isspace()):
                continue
            previous = next((h for h in hosts if h is not None), None)
            if previous is None:
                continue
            for char, host in zip(small["_chars"], hosts):
                host = host or previous  # a space goes with the character before it
                previous = host
                host["_chars"].append(char)
            merged.add(id(small))

        for line in horizontal:
            if id(line) in merged:
                continue
            body = body_of(line)
            if not body:
                continue
            for char in line["_chars"]:
                if not char["c"].isspace() and raised(char, body):
                    char["flags"] |= 2**0
                    char["size"] = body[0]
        return [line for line in lines if id(line) not in merged]

    @staticmethod
    def _split_line_chars_by_gap(chars, direction):
        """Split a row of text where it jumps a gap (between columns, cells or
        tab stops), but not between the words of justified text.

        Justification stretches every word gap of a line by the same amount,
        however wide, while a column gutter or tab gap stands out from the
        line's word gaps; so a gap splits the row only when it is also much
        wider than the line's typical word gap.
        """
        if not chars:
            return []

        def gap_between(previous_char, char):
            if direction == (0.0, -1.0):
                return previous_char["bbox"][1] - char["bbox"][3]
            return char["bbox"][0] - previous_char["bbox"][2]

        def word_gap(previous_char, char, gap):
            threshold = max(1.5, min(PdfiumPage._char_advance_extent(previous_char), PdfiumPage._char_advance_extent(char)) * 0.35)
            return gap > threshold or previous_char["c"].isspace() or char["c"].isspace()

        gaps = [gap_between(a, b) for a, b in zip(chars, chars[1:])]
        # Word gaps a justified line could have: up to 1.5 em. Wider ones
        # (between table cells, letter-spaced titles) say nothing about the
        # line's word spacing.
        word_gaps = sorted(
            g for (a, b), g in zip(zip(chars, chars[1:]), gaps)
            if word_gap(a, b, g) and 0 < g <= 1.5 * max(a.get("size") or 0, b.get("size") or 0, 1.0)
        )
        typical = word_gaps[len(word_gaps) // 2] if len(word_gaps) >= 2 else 0.0

        groups = [[chars[0]]]
        for char, gap in zip(chars[1:], gaps):
            previous_char = groups[-1][-1]
            threshold = max(8.0, min(PdfiumPage._char_extent(previous_char), PdfiumPage._char_extent(char)) * 1.2)
            if gap > threshold and gap > 2.2 * typical:
                groups.append([char])
            else:
                groups[-1].append(char)
        return groups

    @staticmethod
    def _add_missing_spaces(chars, direction):
        for previous_char, char in zip(chars, chars[1:]):
            if previous_char["c"].isspace() or char["c"].isspace():
                continue
            if (previous_char["flags"] ^ char["flags"]) & 2**0:
                continue  # a superscript is set off its word by a kern, not a space
            if direction == (0.0, -1.0):
                gap = previous_char["bbox"][1] - char["bbox"][3]
            else:
                gap = char["bbox"][0] - previous_char["bbox"][2]
            threshold = max(1.5, min(PdfiumPage._char_advance_extent(previous_char), PdfiumPage._char_advance_extent(char)) * 0.35)
            if gap > threshold:
                previous_char["c"] += " "

    @staticmethod
    def _group_chars_into_spans(chars):
        spans = []
        current = None
        for char in chars:
            key = (char["font"], round(char["size"], 2), char["color"], char["flags"])
            if current is None or current["_key"] != key:
                current = {
                    "_key": key,
                    "font": char["font"],
                    "size": char["size"],
                    "color": char["color"],
                    "flags": char["flags"],
                    "chars": [],
                }
                spans.append(current)
            current["chars"].append({"c": char["c"], "bbox": char["bbox"], "origin": char["origin"]})
        for span in spans:
            span["bbox"] = PdfiumPage._bbox_for_chars(span["chars"])
            del span["_key"]
        return spans

    def _objects(self, object_type, max_depth: int = 3):
        """Page objects of a type, Form XObjects' contents included, each
        with the matrix from its form's space to the page's (None at the top
        level).

        An object inside a form reports its bounds and matrix in the form's
        own space; without the form's matrix it lands in the wrong place (a
        letterhead logo drawn at the page's bottom-left corner).
        """
        def walk(form, form_matrix, level):
            objects = (self._page.get_objects(max_depth=0) if form is None
                       else self._page.get_objects(max_depth=0, form=form, level=level))
            for page_object in objects:
                if page_object.type == pdfium_c.FPDF_PAGEOBJ_FORM:
                    if level < max_depth:
                        m = page_object.get_matrix()
                        matrix = PdfMatrix6(m.a, m.b, m.c, m.d, m.e, m.f)
                        yield from walk(page_object, _compose(matrix, form_matrix) if form_matrix else matrix, level + 1)
                elif page_object.type == object_type:
                    yield page_object, form_matrix
        yield from walk(None, None, 0)

    @staticmethod
    def _bounds(page_object, form_matrix):
        """An object's bounds in page space."""
        left, bottom, right, top = page_object.get_bounds()
        if not form_matrix:
            return left, bottom, right, top
        m = form_matrix
        xs, ys = [], []
        for x, y in ((left, bottom), (left, top), (right, bottom), (right, top)):
            xs.append(x * m.a + y * m.c + m.e)
            ys.append(x * m.b + y * m.d + m.f)
        return min(xs), min(ys), max(xs), max(ys)

    def _extract_path_items(self, path_object, form_matrix=None):
        matrix = path_object.get_matrix()
        if form_matrix:
            matrix = _compose(PdfMatrix6(matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f), form_matrix)
        items = []
        cursor = None
        bezier_points = []
        segment_count = pdfium_c.FPDFPath_CountSegments(path_object)
        for segment_index in range(segment_count):
            segment = pdfium_c.FPDFPath_GetPathSegment(path_object, segment_index)
            segment_type = pdfium_c.FPDFPathSegment_GetType(segment)
            x = c_float()
            y = c_float()
            pdfium_c.FPDFPathSegment_GetPoint(segment, byref(x), byref(y))
            point = self._matrix_point_to_page_point(matrix, x.value, y.value)
            if segment_type == pdfium_c.FPDF_SEGMENT_MOVETO:
                cursor = point
                bezier_points = []
            elif segment_type == pdfium_c.FPDF_SEGMENT_LINETO and cursor is not None:
                items.append(("l", cursor, point))
                cursor = point
                bezier_points = []
            elif segment_type == pdfium_c.FPDF_SEGMENT_BEZIERTO and cursor is not None:
                bezier_points.append(point)
                if len(bezier_points) == 3:
                    items.append(("c", cursor, bezier_points[0], bezier_points[1], bezier_points[2]))
                    cursor = bezier_points[2]
                    bezier_points = []
            if pdfium_c.FPDFPathSegment_GetClose(segment):
                items.append(("close",))
        return items

    def _deactivate_page_objects(self, rm_text: bool, rm_image: bool):
        if not rm_text and not rm_image:
            return []
        filters = []
        if rm_text:
            filters.append(pdfium_c.FPDF_PAGEOBJ_TEXT)
        if rm_image:
            filters.append(pdfium_c.FPDF_PAGEOBJ_IMAGE)
        deactivated_objects = []
        for page_object in self._page.get_objects(filter=filters, max_depth=3):
            active = c_int()
            pdfium_c.FPDFPageObj_GetIsActive(page_object, byref(active))
            if active.value:
                pdfium_c.FPDFPageObj_SetIsActive(page_object, 0)
                deactivated_objects.append(page_object)
        return deactivated_objects

    def _matrix_point_to_page_point(self, matrix, x: float, y: float):
        page_x = x * matrix.a + y * matrix.c + matrix.e
        page_y = x * matrix.b + y * matrix.d + matrix.f
        crop_left, _, _, crop_top = self._pdf_cropbox
        visible_point = Point(float(page_x - crop_left), float(crop_top - page_y)) * self.rotation_matrix
        return (visible_point.x, visible_point.y)

    def _pdf_bounds_to_page_rect(self, bounds):
        left, bottom, right, top = bounds
        crop_left, _, _, crop_top = self._pdf_cropbox
        return Rect(left - crop_left, crop_top - top, right - crop_left, crop_top - bottom)

    @staticmethod
    def _rect_intersection_ratio(source, target):
        source_area = source.get_area()
        if not source_area:
            return 0.0
        return (source & target).get_area() / source_area

    @staticmethod
    def _effective_font_size(text_page, char_index: int):
        font_size = float(pdfium_c.FPDFText_GetFontSize(text_page, char_index) or 12.0)
        matrix = pdfium_c.FS_MATRIX()
        if not pdfium_c.FPDFText_GetMatrix(text_page, char_index, byref(matrix)):
            return font_size
        vertical_scale = sqrt(matrix.c * matrix.c + matrix.d * matrix.d)
        return font_size * vertical_scale if vertical_scale else font_size

    @staticmethod
    def _raw_font_name(text_page, char_index: int):
        buffer = create_string_buffer(512)
        flags = c_int()
        length = pdfium_c.FPDFText_GetFontInfo(text_page, char_index, buffer, len(buffer), byref(flags))
        return buffer.value[:length].decode("utf-8", errors="ignore").split("+")[-1]

    def _font(self, text_page, char_index: int, raw_font_name: str):
        """(family name Word knows, whether the face is italic) for a char.

        The raw name is the PostScript name ("LiberationSans-Bold",
        "ArialMT"), which Word does not match to an installed font; the
        family name ("Liberation Sans", "Arial") it does.
        """
        known = self._fonts.get(raw_font_name)
        if known is not None:
            return known
        family, flags = "", 0
        text_object = pdfium_c.FPDFText_GetTextObject(text_page, char_index)
        font = pdfium_c.FPDFTextObj_GetFont(text_object) if text_object else None
        # Only an embedded font's family name is the PDF's own: for one that
        # is not, PDFium names the substitute it draws with ("Chrom Sans OTF").
        if font and pdfium_c.FPDFFont_GetIsEmbedded(font):
            length = pdfium_c.FPDFFont_GetFamilyName(font, None, 0)
            if length > 1:
                buffer = create_string_buffer(length)
                pdfium_c.FPDFFont_GetFamilyName(font, buffer, length)
                family = buffer.value.decode("utf-8", errors="ignore").strip()
        if font:
            flags = pdfium_c.FPDFFont_GetFlags(font)
        family = family or self._family_from_base_name(raw_font_name) or "Arial"
        family = OFFICE_EQUIVALENTS.get(family.lower(), family)
        known = self._fonts[raw_font_name] = (family, bool(flags & FONT_FLAG_ITALIC))
        return known

    @staticmethod
    def _family_from_base_name(name: str):
        """The family a PostScript base name stands for: "Arial,Bold" and
        "Arial-BoldMT" are Arial, "TimesNewRomanPSMT" is Times New Roman."""
        name = name.split("+")[-1].split(",")[0]
        family = name.split("-")[0] if "-" in name else name
        for suffix in ("PSMT", "MT", "PS"):
            if family.endswith(suffix) and len(family) > len(suffix) + 2:
                family = family[: -len(suffix)]
                break
        return POSTSCRIPT_FAMILIES.get(family, family)

    @staticmethod
    def _normalize_font_name(font_name: str):
        if "-" not in font_name:
            return font_name
        family_name, style_name = font_name.rsplit("-", 1)
        if style_name in {"Regular", "Bold", "Italic", "Oblique", "BoldItalic", "BoldOblique"}:
            return family_name
        return font_name

    @staticmethod
    def _body_font_weight(text_page):
        """The weight most of the page's characters are set in.

        PDFium reads the weight from the font descriptor, which some producers
        fill in with one high value for every face of a family (a regular
        Charis SIL reports 630), so the weight alone cannot tell bold text.
        """
        counts = {}
        for char_index in range(text_page.count_chars()):
            weight = pdfium_c.FPDFText_GetFontWeight(text_page, char_index)
            if weight > 0:
                counts[weight] = counts.get(weight, 0) + 1
        return max(counts, key=counts.get) if counts else 400

    @staticmethod
    def _font_flags(text_page, char_index: int, font_name: str, body_weight: int = 400):
        flags = 0
        if "Italic" in font_name or "Oblique" in font_name:
            flags |= 2**1
        weight = pdfium_c.FPDFText_GetFontWeight(text_page, char_index)
        if (
            "Bold" in font_name
            # Heavier than both a regular face and the page's body text.
            or (weight >= 600 and weight >= body_weight + 150)
            or PdfiumPage._is_stroked_bold(text_page, char_index)
        ):
            flags |= 2**4
        return flags

    @staticmethod
    def _is_stroked_bold(text_page, char_index: int):
        '''Whether a regular font is emboldened by stroking its glyph outlines in the fill colour.

        Spreadsheet and report exporters often draw bold this way instead of
        embedding a bold font, so neither the font name nor its weight says bold.
        '''
        text_object = pdfium_c.FPDFText_GetTextObject(text_page, char_index)
        if not text_object or pdfium_c.FPDFTextObj_GetTextRenderMode(text_object) not in STROKED_FILL_RENDER_MODES:
            return False
        width = c_float()
        if not pdfium_c.FPDFPageObj_GetStrokeWidth(text_object, byref(width)) or width.value <= 0:
            return False
        fill = [c_uint() for _ in range(4)]
        stroke = [c_uint() for _ in range(4)]
        if not (
            pdfium_c.FPDFPageObj_GetFillColor(text_object, *(byref(value) for value in fill))
            and pdfium_c.FPDFPageObj_GetStrokeColor(text_object, *(byref(value) for value in stroke))
        ):
            return False
        return [value.value for value in fill[:3]] == [value.value for value in stroke[:3]]

    @staticmethod
    def _text_direction(text_page, char_index: int):
        angle = float(pdfium_c.FPDFText_GetCharAngle(text_page, char_index)) % (2 * pi)
        if angle <= 0.1 or abs(angle - 2 * pi) <= 0.1:
            return (1.0, 0.0)
        if abs(angle - 1.5 * pi) <= 0.1:
            return (0.0, -1.0)
        return (round(cos(angle), 3), round(sin(angle), 3))

    @staticmethod
    def _text_color(text_page, char_index: int):
        red = c_uint()
        green = c_uint()
        blue = c_uint()
        alpha = c_uint()
        if not pdfium_c.FPDFText_GetFillColor(text_page, char_index, byref(red), byref(green), byref(blue), byref(alpha)):
            return 0
        return (red.value << 16) + (green.value << 8) + blue.value

    @staticmethod
    def _get_object_color(path_object, stroke: bool):
        red = c_uint()
        green = c_uint()
        blue = c_uint()
        alpha = c_uint()
        color_function = pdfium_c.FPDFPageObj_GetStrokeColor if stroke else pdfium_c.FPDFPageObj_GetFillColor
        if not color_function(path_object, byref(red), byref(green), byref(blue), byref(alpha)):
            return None
        return (red.value / 255.0, green.value / 255.0, blue.value / 255.0)

    @staticmethod
    def _xml_compatible_text(text: str):
        return "".join(char for char in text if PdfiumPage._is_xml_compatible_character(char))

    @staticmethod
    def _is_xml_compatible_character(char: str):
        codepoint = ord(char)
        return (
            codepoint in (0x9, 0xA, 0xD)
            or 0x20 <= codepoint <= 0xD7FF
            or 0xE000 <= codepoint <= 0xFFFD
            or 0x10000 <= codepoint <= 0x10FFFF
        )

    @staticmethod
    def _vertical_center(bbox):
        return (bbox[1] + bbox[3]) / 2.0

    @staticmethod
    def _horizontal_center(bbox):
        return (bbox[0] + bbox[2]) / 2.0

    @staticmethod
    def _line_center(char):
        if char["dir"] == (0.0, -1.0):
            return PdfiumPage._horizontal_center(char["bbox"])
        return PdfiumPage._vertical_center(char["bbox"])

    @staticmethod
    def _char_extent(char):
        if char["dir"] == (0.0, -1.0):
            return max(1.0, char["bbox"][2] - char["bbox"][0])
        return max(1.0, char["bbox"][3] - char["bbox"][1])

    @staticmethod
    def _char_advance_extent(char):
        if char["dir"] == (0.0, -1.0):
            return max(1.0, char["bbox"][3] - char["bbox"][1])
        return max(1.0, char["bbox"][2] - char["bbox"][0])

    @staticmethod
    def _line_grouping_threshold(char):
        return max(1.5, PdfiumPage._char_extent(char) * 0.35)

    @staticmethod
    def _weighted_line_center(chars):
        if chars[0]["dir"] == (0.0, -1.0):
            return sum(PdfiumPage._horizontal_center(char["bbox"]) * PdfiumPage._char_extent(char) for char in chars) / sum(
                PdfiumPage._char_extent(char) for char in chars
            )
        return sum(PdfiumPage._vertical_center(char["bbox"]) * PdfiumPage._char_extent(char) for char in chars) / sum(
            PdfiumPage._char_extent(char) for char in chars
        )

    @staticmethod
    def _line_sort_key(line):
        if line["_dir"] == (0.0, -1.0):
            return (min(char["bbox"][0] for char in line["_chars"]), min(char["bbox"][1] for char in line["_chars"]))
        return (line["_center"], min(char["bbox"][0] for char in line["_chars"]))

    @staticmethod
    def _sort_line_chars(chars, direction):
        if direction == (0.0, -1.0):
            return sorted(chars, key=lambda item: (-item["bbox"][1], item["bbox"][0]))
        return sorted(chars, key=lambda item: item["bbox"][0])

    @staticmethod
    def _bbox_for_chars(chars):
        bbox = Rect()
        for char in chars:
            bbox |= Rect(char["bbox"])
        return tuple(bbox)

    @staticmethod
    def _bbox_for_spans(spans):
        bbox = Rect()
        for span in spans:
            bbox |= Rect(span["bbox"])
        return tuple(bbox)

    @staticmethod
    def _bbox_for_lines(lines):
        bbox = Rect()
        for line in lines:
            bbox |= Rect(line["bbox"])
        return tuple(bbox)
