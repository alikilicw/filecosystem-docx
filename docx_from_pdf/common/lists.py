"""Bulleted and numbered lists.

A PDF has no lists, only a marker (a bullet or "1.", "a)") drawn on its own,
a gap, and the item's text. Such a paragraph becomes a real Word list item:
the marker is dropped from the text and drawn by Word's numbering instead,
so the list stays a list when edited (new items get a bullet or the next
number, and indents move together).
"""
from __future__ import annotations

import re

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Pt

# Symbol fonts (Symbol, Wingdings, OpenSymbol) draw bullets from Private Use
# Area codes that mean nothing in any other font; these are the ones word
# processors use for list bullets, mapped to their Unicode characters.
SYMBOL_BULLETS = {
    0xF0B7: "•",  # Symbol bullet: Word's and LibreOffice's default
    0xF0A7: "▪",  # Wingdings small square
    0xF06E: "■",  # Wingdings black square
    0xF0A8: "□",  # Wingdings white square (Symbol: also a square)
    0xF06F: "□",
    0xF0D8: "➢",  # Wingdings arrowhead
    0xF0FC: "✓",  # Wingdings check mark
    0xF076: "❖",  # Wingdings diamond
    0xF0A1: "○",  # Wingdings white circle
    0xF09F: "•",
}

BULLETS = set(
    "•‣⁃⁌⁍∙▪▫■□●○◦◆◇"
    "►➢✓✔❖☐☑·–—-*o→"
)

ROMAN = re.compile(r"^(?=[ivxlc])(c{0,3})(xc|xl|l?x{0,3})(ix|iv|v?i{0,3})$")
NUMBER = re.compile(r"^(\()?([0-9]{1,3}|[a-zA-Z]|[ivxlcIVXLC]{1,6})([.)])$")
PAREN = re.compile(r"^\(([0-9]{1,3}|[a-zA-Z]|[ivxlcIVXLC]{1,6})\)$")


def symbol_char(char: str, font_name: str):
    """The Unicode character a symbol font's bullet stands for, or None."""
    code = ord(char)
    if 0xF000 <= code <= 0xF0FF:
        name = font_name.lower()
        if "symbol" in name or "wingding" in name:
            return SYMBOL_BULLETS.get(code)
    return None


def roman_value(s: str):
    s = s.lower()
    if not s or not ROMAN.match(s):
        return None
    values = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100}
    total = 0
    for a, b in zip(s, s[1:] + " "):
        v = values[a]
        total += -v if b != " " and values[b] > v else v
    return total


def marker(text: str):
    """What a list marker means, or None when `text` is not one.

    Returns a dict: kind "bullet" with the character, or kind "number" with
    Word's number format, the value, and the text around the number (the
    "%1." pattern).
    """
    text = text.strip()
    if not text:
        return None
    if len(text) == 1 and text in BULLETS:
        return {"kind": "bullet", "char": text}
    m = PAREN.match(text)
    if m:
        body, pattern = m.group(1), "(%1)"
    else:
        m = NUMBER.match(text)
        if not m:
            return None
        if m.group(1) and m.group(3) != ")":
            return None
        body = m.group(2)
        pattern = ("(" if m.group(1) else "") + "%1" + m.group(3)
    if body.isdigit():
        return {"kind": "number", "format": "decimal", "value": int(body), "pattern": pattern}
    # One letter is a letter, except i/I (the first roman numeral, and rarely
    # the ninth letter); several letters are a roman numeral or nothing.
    if len(body) == 1 and body not in "iI":
        lower = body.islower()
        return {"kind": "number", "format": "lowerLetter" if lower else "upperLetter",
                "value": ord(body.lower()) - 96, "pattern": pattern}
    value = roman_value(body)
    if value is None or not (body.islower() or body.isupper()):
        return None
    return {"kind": "number", "format": "lowerRoman" if body.islower() else "upperRoman",
            "value": value, "pattern": pattern}


def row_marker(lines):
    """The list marker opening a row of text, or None.

    `lines` are the row's lines from left to right. A marker is a first span
    that reads as one, followed by more text after a gap (a bullet glued to
    its word is not a list; "1. Giriş" typed with one space is a heading, not
    a list). The marker may be a span of its own (a bullet in a symbol font)
    or the start of the text's span ("1." in the body font).

    Returns a dict: `info` (the meaning), `x` (where the marker starts),
    `text_x` (where the text starts), `size`, `color`, and `cut`, the
    characters to drop from the row's spans, as (span, count) pairs.
    """
    chars = [(span, c) for line in lines for span in line.spans if hasattr(span, "chars") for c in span.chars]
    start = next((i for i, (_, c) in enumerate(chars) if c.c.strip()), None)
    if start is None:
        return None
    # The first word. A char may carry the space after it (". "), which
    # ends the word too.
    end = start
    while end < len(chars) and chars[end][1].c.strip() and (end == start or chars[end][0] is chars[start][0]):
        end += 1
        if chars[end - 1][1].c != chars[end - 1][1].c.rstrip():
            break
    info = marker("".join(c.c for _, c in chars[start:end]))
    if not info:
        return None
    text = next((i for i in range(end, len(chars)) if chars[i][1].c.strip()), None)
    if text is None:
        return None
    span = chars[start][0]
    size = span.size or 10
    # More than a word space: the marker sits in a column of its own.
    if chars[text][1].bbox.x0 - chars[end - 1][1].bbox.x1 < 0.5 * size:
        return None
    cut = {}
    for s, _ in chars[:text]:
        cut[s] = cut.get(s, 0) + 1
    return {
        "info": info,
        "x": chars[start][1].bbox.x0,
        "text_x": chars[text][1].bbox.x0,
        "size": span.size,
        "color": span.color,
        "font": getattr(span, "font", None),
        "cut": list(cut.items()),
    }


def drop_marker(item):
    """Remove the marker (and the space after it) from the spans: Word draws
    it from the numbering now."""
    for span, count in item["cut"]:
        span.chars = span.chars[count:]
        if not span.chars:
            span.skip_docx = True


def _state(part):
    """Lists made so far in this document: one Word list per kind of marker
    and indent, so a list carries on across paragraphs and pages."""
    state = getattr(part, "_dfp_lists", None)
    if state is None:
        state = {"abstract": {}, "lists": {}}
        part._dfp_lists = state
    return state


def _abstract_num(numbering, state, info, size, color, text_font):
    """The list definition (marker look) for this kind of marker, made once."""
    if info["kind"] == "bullet":
        char = info["char"]
        key = ("bullet", char, size, color)
        fmt, text = "bullet", char
        font = "Courier New" if char == "o" else "Arial"
    else:
        # Numbers are set in the text's own font, as word processors do.
        key = ("number", info["format"], info["pattern"], size, color, text_font)
        fmt, text, font = info["format"], info["pattern"], text_font
    if key in state["abstract"]:
        return state["abstract"][key]
    ids = [int(a.get(_w("abstractNumId"))) for a in numbering.findall(_w("abstractNum"))]
    abstract_id = max(ids, default=-1) + 1
    fonts = f'<w:rFonts w:ascii="{_xml(font)}" w:hAnsi="{_xml(font)}" w:cs="{_xml(font)}"/>' if font else ""
    sz = f'<w:sz w:val="{int(round(size * 2))}"/>' if size else ""
    col = f'<w:color w:val="{color}"/>' if color else ""
    element = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{abstract_id}">'
        '<w:multiLevelType w:val="singleLevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/>'
        f'<w:numFmt w:val="{fmt}"/><w:lvlText w:val="{_xml(text)}"/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>'
        f'<w:rPr>{fonts}{col}{sz}</w:rPr></w:lvl></w:abstractNum>'
    )
    # Every abstractNum must come before the first num.
    first_num = numbering.find(_w("num"))
    if first_num is not None:
        first_num.addprevious(element)
    else:
        numbering.append(element)
    state["abstract"][key] = abstract_id
    return abstract_id


def apply(paragraph, info, indent: float, hanging: float, x: float, size: float = None, color: str = None,
          font: str = None):
    """Make `paragraph` an item of a Word list.

    `indent` is where the item's text starts and `hanging` how far left of it
    the marker sits, in points; `x` (the marker's position) tells lists at
    different depths apart.
    """
    part = paragraph.part
    numbering = part.numbering_part.element
    state = _state(part)
    abstract_id = _abstract_num(numbering, state, info, size, color, font)
    key = (abstract_id, round(x / 6))
    current = state["lists"].get(key)
    value = info.get("value", 1)
    if current is None or (info["kind"] == "number" and value != current["next"]):
        num = numbering.add_num(abstract_id)
        # Always: a second w:num of the same abstractNum without a start
        # override goes on counting from the first ("1." came out as "4.").
        num.add_lvlOverride(ilvl=0).add_startOverride(value)
        current = {"id": num.numId, "next": value}
        state["lists"][key] = current
    current["next"] = value + 1
    num_pr = paragraph._p.get_or_add_pPr().get_or_add_numPr()
    num_pr.get_or_add_ilvl().val = 0
    num_pr.get_or_add_numId().val = current["id"]
    pf = paragraph.paragraph_format
    pf.left_indent = Pt(round(indent, 1))
    pf.first_line_indent = Pt(-round(hanging, 1))


def _w(tag):
    return "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}" + tag


def _xml(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
