# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Word formatting pass applied to the guide after pandoc conversion.

- Page: US Letter, 0.75" margins.
- Text: Calibri body, blue headings.
- Cover, contents and body each start on a new page; footer "<title> | Page X of Y".
- Contents page numbers need Word to lay the pages out first: build with --word, or in Word right-click the
  contents > Update Field > Update entire table. (No "update fields?" prompt on open.)
- Config blocks (pandoc "Source Code" paragraphs): Consolas 8.5 pt in a light-blue box with a blue accent bar;
  commands in deep blue, "!" comments in green italics, prompt answers ("y") in bold orange.
- Tables: column widths sized so the longest word in every column fits on one line; the remaining
  width goes to the columns with the most text. If a table cannot fit, its font steps down (9 → 7 pt).
  Header row shaded and repeated on every page, thin grid borders, light banded rows.
"""
from __future__ import annotations

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

BODY_FONT, CODE_FONT = "Calibri", "Consolas"
ACCENT, HEADER_TEXT, BAND_FILL = "1F4E79", "FFFFFF", "F2F6FA"
CODE_FILL, CODE_BORDER, CODE_ACCENT, GRID = "EEF4FC", "B7CCE8", "2F6FB5", "BFC7D1"
CODE_COMMAND, CODE_COMMENT, CODE_PROMPT = "0B3C8C", "2E7D32", "C45100"
PAGE_WIDTH_IN, MARGIN_IN = 8.5, 0.75
TABLE_SIZES = (9, 8.5, 8, 7.5, 7)
CELL_PAD_PT = 2 * 5.4 + 3  # left + right cell margins (108 twips each) plus a safety margin

# pPr children must follow the schema order or Word reports the file as corrupt
PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
             "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid",
             "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
             "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]
TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
              "textDirection", "tcFitText", "vAlign", "hideMark"]
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW",
               "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
               "tblCaption", "tblDescription"]


def _set_child(parent, tag: str, order: list[str], attrs: dict | None = None):
    """Replace (or create) child w:<tag> of parent, keeping schema order. Returns the new element."""
    for old in parent.findall(qn(f"w:{tag}")):
        parent.remove(old)
    el = OxmlElement(f"w:{tag}")
    for key, value in (attrs or {}).items():
        el.set(qn(f"w:{key}"), str(value))
    rank = order.index(tag)
    for i, child in enumerate(parent):
        name = child.tag.split("}")[-1]
        if name in order and order.index(name) > rank:
            parent.insert(i, el)
            return el
    parent.append(el)
    return el


def _borders(parent, tag: str, order: list[str], sides: dict[str, tuple]):
    box = _set_child(parent, tag, order)
    for side, (val, size, color, space) in sides.items():
        edge = OxmlElement(f"w:{side}")
        edge.set(qn("w:val"), val)
        edge.set(qn("w:sz"), str(size))
        edge.set(qn("w:space"), str(space))
        edge.set(qn("w:color"), color)
        box.append(edge)
    return box


def char_width(text: str, size: float, mono: bool) -> float:
    """Conservative width in points of text set in Calibri (or Consolas when mono)."""
    if mono:
        return len(text) * 0.55 * size
    width = 0.0
    for ch in text:
        if ch in "iljtfrI.,:;|!'()[]/ ":
            width += 0.32
        elif ch in "mwMW@%":
            width += 0.86
        elif ch.isupper() or ch in "_&#":
            width += 0.62
        elif ch.isdigit():
            width += 0.51
        else:
            width += 0.50
    return width * size * 1.05


def _cell_segments(cell) -> list[tuple[str, bool]]:
    segments = []
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            style = run._r.find(qn("w:rPr"))
            mono = style is not None and style.find(qn("w:rStyle")) is not None \
                and "Verbatim" in style.find(qn("w:rStyle")).get(qn("w:val"), "")
            segments.append((run.text, mono))
    return segments


def _fit_table(table, available_pt: float) -> tuple[list[float], float]:
    columns = len(table.columns)
    cells = [[_cell_segments(row.cells[c]) for row in table.rows] for c in range(columns)]
    for size in TABLE_SIZES:
        minimum, natural = [], []
        for col in cells:
            longest_word = max([char_width(word, size, mono) for segs in col for text, mono in segs
                                for word in text.split()] or [0])
            longest_line = max([sum(char_width(text, size, mono) for text, mono in segs) for segs in col] or [0])
            minimum.append(longest_word + CELL_PAD_PT)
            natural.append(max(longest_line, longest_word) + CELL_PAD_PT)
        if sum(minimum) <= available_pt or size == TABLE_SIZES[-1]:
            break
    if sum(natural) <= available_pt:
        widths = natural
        if sum(natural) > 0.6 * available_pt:  # stretch tables that are already wide to the full width
            widths = [w * available_pt / sum(natural) for w in natural]
    else:
        spare = max(available_pt - sum(minimum), 0)
        extra = [n - m for n, m in zip(natural, minimum)]
        total_extra = sum(extra) or 1
        widths = [m + spare * e / total_extra for m, e in zip(minimum, extra)]
    return widths, size


def _format_table(table, available_pt: float) -> None:
    widths, size = _fit_table(table, available_pt)
    tbl = table._tbl
    tblPr = tbl.tblPr
    _set_child(tblPr, "tblW", TBLPR_ORDER, {"w": int(sum(widths) * 20), "type": "dxa"})
    _set_child(tblPr, "tblLayout", TBLPR_ORDER, {"type": "fixed"})
    edge = ("single", 4, GRID, 0)
    _borders(tblPr, "tblBorders", TBLPR_ORDER, {s: edge for s in ("top", "left", "bottom", "right", "insideH", "insideV")})
    grid = tbl.tblGrid
    for col, width in zip(grid.findall(qn("w:gridCol")), widths):
        col.set(qn("w:w"), str(int(width * 20)))
    for r, row in enumerate(table.rows):
        header = r == 0 and row._tr.trPr is not None and row._tr.trPr.find(qn("w:tblHeader")) is not None
        for c, cell in enumerate(row.cells):
            tcPr = cell._tc.get_or_add_tcPr()
            _set_child(tcPr, "tcW", TCPR_ORDER, {"w": int(widths[c] * 20), "type": "dxa"})
            fill = ACCENT if header else (BAND_FILL if r % 2 == 0 else None)
            if fill:
                _set_child(tcPr, "shd", TCPR_ORDER, {"val": "clear", "color": "auto", "fill": fill})
            _set_child(tcPr, "vAlign", TCPR_ORDER, {"val": "center" if header else "top"})
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before = Pt(1)
                paragraph.paragraph_format.space_after = Pt(1)
                for run in paragraph.runs:
                    run.font.size = Pt(size)
                    if header:
                        run.font.bold = True
                        run.font.color.rgb = RGBColor.from_string(HEADER_TEXT)


def _format_code(paragraph) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    thin = ("single", 4, CODE_BORDER, 4)
    _borders(pPr, "pBdr", PPR_ORDER, {"top": thin, "left": ("single", 24, CODE_ACCENT, 6), "bottom": thin, "right": thin})
    _set_child(pPr, "shd", PPR_ORDER, {"val": "clear", "color": "auto", "fill": CODE_FILL})
    _set_child(pPr, "spacing", PPR_ORDER, {"before": 120, "after": 200, "line": 252, "lineRule": "auto"})
    _set_child(pPr, "ind", PPR_ORDER, {"left": 160, "right": 100})
    for run in paragraph.runs:  # pandoc writes one run per line (plus runs holding the line breaks)
        line = run.text.strip()
        run.font.name = CODE_FONT
        run.font.size = Pt(8.5)
        if line.startswith("!"):
            run.font.color.rgb, run.font.italic = RGBColor.from_string(CODE_COMMENT), True
        elif line == "y":
            run.font.color.rgb, run.font.bold = RGBColor.from_string(CODE_PROMPT), True
        else:
            run.font.color.rgb = RGBColor.from_string(CODE_COMMAND)


def _clear_toc_dirty(doc) -> None:
    """Remove pandoc's 'update this field' mark on the contents. It makes Word ask to update fields on open,
    and that early update runs before the pages are laid out, so every entry gets page 1.
    Page numbers are filled in by build_guide.py --word, or in Word: right-click the contents > Update Field."""
    for fld in doc.element.body.iter(qn("w:fldChar")):
        if fld.get(qn("w:dirty")):
            fld.attrib.pop(qn("w:dirty"))


def _field_run(paragraph, instruction: str, size: float) -> None:
    for kind, text in (("begin", None), (None, instruction), ("separate", None), (None, "1"), ("end", None)):
        run = paragraph.add_run()
        run.font.size = Pt(size)
        if kind:
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), kind)
            run._r.append(fld)
        elif text == instruction:
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = f" {instruction} "
            run._r.append(instr)
        else:
            run.text = text


def _footer(doc, title: str) -> None:
    for section in doc.sections:
        paragraph = section.footer.paragraphs[0]
        for run in list(paragraph.runs):
            run._r.getparent().remove(run._r)
        paragraph.alignment = 1  # center
        lead = paragraph.add_run(f"{title}  |  Page " if title else "Page ")
        lead.font.size = Pt(8)
        _field_run(paragraph, "PAGE", 8)
        paragraph.add_run(" of ").font.size = Pt(8)
        _field_run(paragraph, "NUMPAGES", 8)
        for run in paragraph.runs:
            run.font.color.rgb = RGBColor.from_string("6B7785")


def _page_breaks(doc) -> None:
    """Contents on its own page after the cover; body starts on a new page after the contents."""
    body = doc.element.body
    for sdt in body.findall(qn("w:sdt")):
        if not any(i.text and i.text.strip().startswith("TOC") for i in sdt.iter(qn("w:instrText"))):
            continue
        first = next(sdt.iter(qn("w:p")), None)
        following = sdt.getnext()
        for p in (first, following):
            if p is not None and p.tag == qn("w:p"):
                _set_child(p.get_or_add_pPr(), "pageBreakBefore", PPR_ORDER)
        break


def format_docx(path, footer_title: str = "") -> None:
    doc = Document(str(path))
    _clear_toc_dirty(doc)
    _page_breaks(doc)
    _footer(doc, footer_title)
    for section in doc.sections:
        section.page_width, section.page_height = Inches(PAGE_WIDTH_IN), Inches(11)
        section.left_margin = section.right_margin = Inches(MARGIN_IN)
        section.top_margin = section.bottom_margin = Inches(0.8)
    available_pt = (PAGE_WIDTH_IN - 2 * MARGIN_IN) * 72

    styles = doc.styles
    # Theme font references (asciiTheme…) override explicit fonts in Word, so replace them with the body font
    for rfonts in styles.element.iter(qn("w:rFonts")):
        if any(rfonts.get(qn(f"w:{a}")) for a in ("asciiTheme", "hAnsiTheme")):
            for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
                rfonts.attrib.pop(qn(f"w:{attr}"), None)
            for attr in ("ascii", "hAnsi", "cs"):
                rfonts.set(qn(f"w:{attr}"), rfonts.get(qn("w:ascii")) or BODY_FONT)
    for name in ("Normal", "Body Text", "First Paragraph", "Compact"):
        if name in [s.name for s in styles]:
            styles[name].font.name = BODY_FONT
    for name in ("Normal", "Body Text"):
        if name in [s.name for s in styles]:
            styles[name].font.size = Pt(10.5)
    for level, size in ((1, 16), (2, 13), (3, 11.5)):
        name = f"Heading {level}"
        if name in [s.name for s in styles]:
            styles[name].font.name = BODY_FONT
            styles[name].font.size = Pt(size)
            styles[name].font.color.rgb = RGBColor.from_string(ACCENT)
    if "Verbatim Char" in [s.name for s in styles]:  # inline code in running text
        styles["Verbatim Char"].font.name = CODE_FONT
        styles["Verbatim Char"].font.size = Pt(9.5)
        styles["Verbatim Char"].font.color.rgb = RGBColor.from_string("1F4E79")

    for paragraph in doc.paragraphs:
        if paragraph.style is not None and paragraph.style.name == "Source Code":
            _format_code(paragraph)
    for table in doc.tables:
        _format_table(table, available_pt)
    doc.save(str(path))


def check_docx(path) -> int:
    """Print tables whose columns are narrower than their longest word or wider than the page. Returns issue count."""
    doc = Document(str(path))
    available_pt = (PAGE_WIDTH_IN - 2 * MARGIN_IN) * 72
    issues, sizes = 0, []
    for i, table in enumerate(doc.tables):
        widths = [int(g.get(qn("w:w"))) / 20 for g in table._tbl.tblGrid.findall(qn("w:gridCol"))]
        size = next((r.font.size.pt for row in table.rows for c in row.cells for p in c.paragraphs for r in p.runs
                     if r.font.size), TABLE_SIZES[0])
        sizes.append(size)
        header = " | ".join(c.text for c in table.rows[0].cells)[:70]
        if sum(widths) > available_pt + 1:
            issues += 1
            print(f"  table {i} is wider than the page: [{header}]")
        for c in range(len(table.columns)):
            words = [(w, mono) for row in table.rows for text, mono in _cell_segments(row.cells[c]) for w in text.split()]
            longest = max([char_width(w, size, mono) for w, mono in words] or [0])
            if longest + CELL_PAD_PT - 3 > widths[c]:
                issues += 1
                print(f"  table {i} column {c}: longest word may wrap [{header}]")
        if size != TABLE_SIZES[0]:
            print(f"  table {i} uses {size} pt: [{header}]")
    code = [p for p in doc.paragraphs if p.style is not None and p.style.name == "Source Code"]
    print(f"{path}: {len(doc.tables)} tables, {issues} issues, font sizes {sorted(set(sizes))}, {len(code)} config blocks")
    return issues


if __name__ == "__main__":
    import sys

    if sys.argv[1] == "--check":
        sys.exit(1 if sum(check_docx(p) for p in sys.argv[2:]) else 0)
    for p in sys.argv[1:]:
        format_docx(p)
        print(f"formatted {p}")
