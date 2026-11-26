'''A wrapper of pdf page engine (e.g. PDFium, pdfminer) to do the following work:

* extract source contents
* clean up blocks/shapes, e.g. elements out of page
* calculate page margin
* parse page structure roughly, i.e. section and column
'''

from abc import (ABC, abstractmethod)
from .BasePage import BasePage
from ..layout.Section import Section
from ..layout.Column import Column
from ..shape.Shape import Hyperlink, Shape
from ..shape.Shapes import Shapes
from ..layout.Blocks import Blocks
from ..font.Fonts import Fonts
from ..text.TextSpan import TextSpan
from ..common.share import debug_plot
from ..common import constants
from ..common.Collection import Collection


class RawPage(BasePage, ABC):
    '''A wrapper of page engine.'''

    def __init__(self, page_engine=None):
        ''' Initialize page layout.

        Args:
            page_engine (Object): Source pdf page.
        '''
        BasePage.__init__(self)
        self.page_engine = page_engine
        self.blocks = Blocks(parent=self)
        self.shapes = Shapes(parent=self)


    @abstractmethod
    def extract_raw_dict(self, **settings):
        '''Extract source data with page engine. Return a dict with the following structure:
        ```
            {
                "width" : w,
                "height": h,
                "blocks": [{...}, {...}, ...],
                "shapes" : [{...}, {...}, ...]
            }
        ```
        '''


    @property
    def text(self):
        '''All extracted text in this page, with images considered as ``<image>``.
        Should be run after ``restore()`` data.'''
        return '\n'.join([block.text for block in self.blocks])

    @property
    def raw_text(self):
        '''Extracted raw text in current page. Should be run after ``restore()`` data.'''
        return '\n'.join([block.raw_text for block in self.blocks])


    @debug_plot('Source Text Blocks')
    def restore(self, **settings):
        '''Initialize layout extracted with ``PDFium``.'''
        raw_dict = self.extract_raw_dict(**settings)
        self.blocks.restore(raw_dict.get('blocks', []))
        self.shapes.restore(raw_dict.get('shapes', []))
        return self.blocks


    @debug_plot('Cleaned Shapes')
    def clean_up(self, **settings):
        '''Clean up raw blocks and shapes, e.g.

        * remove negative or duplicated instances,
        * detect semantic type of shapes
        '''
        # clean up blocks first
        self.blocks.clean_up(
            settings['float_image_ignorable_gap'],
            settings['line_overlap_threshold'])
        # clean up shapes
        self.shapes.clean_up(
            settings['max_border_width'],
            settings['shape_min_dimension'])
        return self.shapes


    def process_font(self, fonts:Fonts):
        '''Update font properties, e.g. font name, font line height ratio, of ``TextSpan``.

        Args:
            fonts (Fonts): Fonts parsed by ``fonttools``.
        '''
        # get all text span
        spans = []
        for line in self.blocks:
            spans.extend([span for span in line.spans if isinstance(span, TextSpan)])

        # check and update font name, line height
        for span in spans:
            font = fonts.get(span.font)
            if not font: continue

            # update font properties with font parsed by fonttools
            span.font = font.name
            if font.line_height:
                span.line_height = font.line_height * span.size


    def calculate_margin(self, **settings):
        """Calculate page margin.

        .. note::
            Ensure this method is run right after cleaning up the layout, so the page margin is
            calculated based on valid layout, and stay constant.
        """
        # Exclude hyperlink from shapes because hyperlink might exist out of page unreasonably,
        # while it should always within page since attached to text.
        shapes = Shapes([shape for shape in self.shapes if not isinstance(shape, Hyperlink)])

        # return default margin if no blocks exist
        if not self.blocks and not shapes: return (constants.ITP, ) * 4

        x0, y0, x1, y1 = self.bbox
        u0, v0, u1, v1 = self.blocks.bbox | shapes.bbox

        # margin
        left = max(u0-x0, 0.0)
        right = max(x1-u1-constants.MINOR_DIST, 0.0)
        top = max(v0-y0, 0.0)
        bottom = max(y1-v1, 0.0)

        # reduce calculated top/bottom margin to leave some free space
        top *= settings['page_margin_factor_top']
        bottom *= settings['page_margin_factor_bottom']

        # use normal margin if calculated margin is large enough
        return (
            min(constants.ITP, round(left, 1)),
            min(constants.ITP, round(right, 1)),
            min(constants.ITP, round(top, 1)),
            min(constants.ITP, round(bottom, 1)))


    def parse_section(self, **settings):
        '''Detect and create page sections: runs of single-column and
        two-column layout, top to bottom.

        A page has two columns where a vertical gutter runs between two
        stacks of text lines that each fill their side; anything crossing the
        gutter (a title, a wide figure, a full-width table) ends one section
        and starts the next. Deciding this per band of the page, not per row
        of text, keeps a column whole when its lines do not line up with the
        other column's (they rarely do: headings and paragraph gaps differ).

        .. note::
            - Only two-columns Sections are considered for now.
            - Page margin must be parsed before this step.
        '''
        X0, Y0, X1, _ = self.working_bbox

        elements = Collection()
        elements.extend(self.blocks)
        elements.extend(self.shapes)
        if not elements: return

        bands = self._column_bands(list(elements), X0, X1)

        sections = []
        y_ref = Y0
        for band, gutter in bands:
            if gutter is None:
                band = Collection(band)
                if sections and sections[-1].num_cols == 1:
                    column = sections[-1][0]
                    column.union_bbox(band)
                    column.add_elements(band)
                    continue
                section = self._create_section(1, band, (X0, X1), y_ref)
            else:
                left = Collection([e for e in band if e.bbox[2] <= gutter + 1])
                right = Collection([e for e in band if e.bbox[2] > gutter + 1])
                _, v0, _, v1 = left.bbox
                _, n0, _, n1 = right.bbox
                column_1 = Column().update_bbox((X0, v0, gutter, v1))
                column_1.add_elements(left)
                column_2 = Column().update_bbox((gutter, n0, X1, n1))
                column_2.add_elements(right)
                section = Section(space=0, columns=[column_1, column_2])
                section.before_space = round(min(v0, n0) - y_ref, 1)
            if section:
                # Sections may overlap a little (a column's first line above
                # the previous section's last); a negative space is invalid
                # in Word and cost the whole page.
                section.before_space = max(0.0, section.before_space)
                sections.append(section)
                y_ref = max(column.bbox[3] for column in section)
        return sections


    @staticmethod
    def _column_bands(elements, X0, X1):
        '''Split the page into bands, each with its gutter's x or None.

        Full-width elements (titles, wide paragraphs, figures, rules) cut the
        page first; each part between them then gets its own gutter, as a
        page can switch between layouts (a one-column abstract above a
        two-column body). Within a part, the few elements that still cross
        the gutter (a centred caption, a short wide line) cut it again.
        '''
        width = X1 - X0
        from ..text.Line import Line

        def is_wide(e):
            return e.bbox.width >= 0.55 * width

        def ends_paragraph(e, wide_line):
            # The short last line of a full-width paragraph: right under it,
            # starting where it starts.
            return (wide_line is not None and isinstance(e, Line)
                    and abs(e.bbox[0] - wide_line.bbox[0]) < 3
                    and 0 <= e.bbox[1] - wide_line.bbox[3] < 0.6 * wide_line.bbox.height)

        parts, current, wide_line = [], [], None
        for e in sorted(elements, key=lambda e: (e.bbox[1], e.bbox[0])):
            if is_wide(e) or (not current and ends_paragraph(e, wide_line)):
                if current:
                    parts.append(current)
                    current = []
                if parts and wide_line is not None and parts[-1][-1] is wide_line:
                    parts[-1].append(e)
                else:
                    parts.append([e])
                wide_line = e if isinstance(e, Line) and is_wide(e) else None
            else:
                current.append(e)
        if current:
            parts.append(current)

        bands = []
        for part in parts:
            lines = [e for e in part if isinstance(e, Line) and e.text.strip()]
            gutter = RawPage._gutter(lines, X0, X1) if len(part) > 1 else None
            if gutter is None:
                bands.append((part, None))
                continue
            current = []
            for e in part:
                if e.bbox[0] < gutter - 1 and e.bbox[2] > gutter + 1:
                    if current:
                        bands.append((current, gutter))
                        current = []
                    bands.append(([e], None))
                else:
                    current.append(e)
            if current:
                bands.append((current, gutter))

        result = []
        for band, gutter in bands:
            if gutter is not None and not RawPage._is_two_columns(band, gutter, X0, X1):
                gutter = None
            if result and (result[-1][1] == gutter or (
                    gutter is not None and result[-1][1] is not None and abs(result[-1][1] - gutter) < 3)):
                result[-1][0].extend(band)
            else:
                result.append((list(band), gutter))
        return result


    @staticmethod
    def _gutter(lines, X0, X1):
        '''The middle of the widest vertical strip in the page's middle half
        that (almost) no line crosses, if it is at least a few points wide.
        A tenth of the lines may cross it: the caller splits there.'''
        if len(lines) < 6:
            return None
        width = X1 - X0
        lo, hi = int(X0 + 0.25 * width), int(X1 - 0.25 * width)
        crossing = []
        for x in range(lo, hi + 1):
            crossing.append(sum(1 for e in lines if e.bbox[0] < x < e.bbox[2]))
        least = min(crossing)
        if least > max(1, len(lines) // 10):
            return None
        best, run = None, None
        for i, n in enumerate(crossing + [None]):
            if n == least:
                run = (run[0], i) if run else (i, i)
            else:
                if run and (best is None or run[1] - run[0] > best[1] - best[0]):
                    best = run
                run = None
        if best is None or best[1] - best[0] < 6:
            return None
        return lo + (best[0] + best[1]) / 2.0


    @staticmethod
    def _is_two_columns(band, gutter, X0, X1):
        '''Whether a band's lines form two columns of text at the gutter:
        several lines on each side, which mostly fill their side (unlike
        labels and values of a form, or a date set against a title), with no
        rule drawn down the gutter (a table's cell border).'''
        from ..text.Line import Line
        lines = [e for e in band if isinstance(e, Line) and e.text.strip()]
        left = [e for e in lines if e.bbox[2] <= gutter + 1]
        right = [e for e in lines if e.bbox[0] >= gutter - 1]
        if len(left) < 4 or len(right) < 4:
            return False
        for e in band:
            if isinstance(e, Shape) and not isinstance(e, Hyperlink):
                x0, y0, x1, y1 = e.bbox
                if x1 - x0 < 3 and y1 - y0 > 10 and abs((x0 + x1) / 2 - gutter) < 15:
                    return False

        def fills(side, x0, x1):
            widths = sorted(e.bbox.width for e in side)
            return widths[len(widths) // 2] >= 0.6 * (x1 - x0)

        left_x0 = min(e.bbox[0] for e in left)
        left_x1 = max(e.bbox[2] for e in left)
        right_x0 = min(e.bbox[0] for e in right)
        right_x1 = max(e.bbox[2] for e in right)
        if not 0.4 <= (left_x1 - left_x0) / max(1.0, right_x1 - right_x0) <= 2.5:
            return False
        return fills(left, left_x0, left_x1) and fills(right, right_x0, right_x1)


    @staticmethod
    def _create_section(num_col:int, elements:Collection, h_range:tuple, y_ref:float):
        '''Create section based on column count, candidate elements and horizontal boundary.'''
        if not elements: return
        X0, X1 = h_range

        if num_col==1:
            x0, y0, x1, y1 = elements.bbox
            # Note: do not use Column((X0, y0, X1, y1)) directly here. We have to set final bbox
            # per update_bbox to avoid double rotation in case page rotation exists.
            column = Column().update_bbox((X0, y0, X1, y1)) # this is final bbox, must use update_bbox
            column.add_elements(elements)
            section = Section(space=0, columns=[column])
            before_space = y0 - y_ref
        else:
            cols = elements.group_by_columns()
            u0, v0, u1, v1 = cols[0].bbox
            m0, n0, m1, n1 = cols[1].bbox
            u = (u1+m0)/2.0

            column_1 = Column().update_bbox((X0, v0, u, v1))
            column_1.add_elements(elements)

            column_2 = Column().update_bbox((u, n0, X1, n1))
            column_2.add_elements(elements)

            section = Section(space=0, columns=[column_1, column_2])
            before_space = v0 - y_ref

        section.before_space = round(before_space, 1)
        return section
