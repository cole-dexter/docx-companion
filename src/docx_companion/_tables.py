"""Bulk table construction and conservative plain-text cell updates for python-docx."""

from __future__ import annotations

import re
from typing import Optional, Union, cast

import docx
from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.document import CT_Document
from docx.oxml.ns import nsdecls, nsmap, qn
from docx.oxml.parser import parse_xml
from docx.oxml.table import CT_Tbl
from docx.parts.document import DocumentPart
from docx.parts.styles import StylesPart
from docx.shared import Emu
from docx.styles.style import _TableStyle
from docx.table import Table
from lxml import etree

_BREAKS = re.compile(r"([\r\n\t])")
_START, _END = qn("w:commentRangeStart"), qn("w:commentRangeEnd")
_CONDITIONAL = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
_CELL, _ID = qn("w:tc"), qn("w:id")

# Only the direct grid matters. A table nested inside an untouched cell has its own grid.
_REGULAR = etree.XPath(
    "count(w:tblGrid)=1 and not(w:tblGrid/*[not(self::w:gridCol)])"
    " and not(*[not(self::w:tblPr or self::w:tblGrid or self::w:tr)])"
    " and not(w:tr[count(w:tc)!=$cols or *[not(self::w:tc or self::w:trPr or self::w:tblPrEx)]])"
    " and not(w:tr/w:trPr/*[self::w:gridBefore or self::w:gridAfter or self::w:ins or self::w:del])"
    " and not(w:tr/w:tc/w:tcPr/*[self::w:gridSpan or self::w:vMerge or self::w:hMerge"
    " or self::w:cellIns or self::w:cellDel or self::w:cellMerge])",
    namespaces=nsmap,
)
# Retain tcPr and replace exactly one plain paragraph. Unknown markup is data too.
_PLAIN = etree.XPath(
    "count(w:p)=1 and count(w:tcPr)<=1 and not(*[not(self::w:tcPr or self::w:p)])"
    " and not(w:p/@* or w:p/node()[not(self::w:r)] or w:p/w:r/@*)"
    " and not(w:p/w:r/node()[not(self::w:t or self::w:tab or self::w:br)])"
    " and not(w:p/w:r/w:t/node()[not(self::text())] or w:p/w:r/w:t[count(@*)!=count(@xml:space)])"
    " and not(w:p/w:r/*[self::w:tab or self::w:br][@* or node()])",
    namespaces=nsmap,
)


def _check_version() -> None:
    if docx.__version__ != "1.2.0":
        raise RuntimeError("docx_companion requires the official python-docx 1.2.0")


def _token(text: str) -> str:
    if not text:
        return ""
    if text == "\t":
        return "<w:tab/>"
    if text == "\r" or text == "\n":
        return "<w:br/>"
    escaped = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    if text[0].isspace() or text[-1].isspace():
        return '<w:t xml:space="preserve">' + escaped + "</w:t>"
    return "<w:t>" + escaped + "</w:t>"


def _paragraph(value: str) -> str:
    if type(value) is not str:
        raise TypeError("cell values must be plain strings")
    if "\t" in value or "\n" in value or "\r" in value:
        content = "".join(_token(item) for item in _BREAKS.split(value))
    else:
        content = _token(value)
    return "<w:p><w:r>" + content + "</w:r></w:p>"


def _parse(xml: str):
    try:
        return parse_xml(xml)
    except etree.XMLSyntaxError as error:
        raise ValueError("cell content could not be represented as XML") from error


def add_table(
    document: Document,
    rows: list[list[str]],
    *,
    style: Optional[Union[str, _TableStyle]] = None,
) -> Table:
    """Append a nonempty rectangular table and return an editable stock Table.

    The caller must exclusively own the document and all inputs during this operation.
    """
    _check_version()
    if type(document) is not Document or type(rows) is not list:
        raise TypeError("expected a Document and a built-in list")
    if style is not None and type(style) is not str and type(style) is not _TableStyle:
        raise TypeError("expected a table style name, table style object or None")
    if not rows:
        raise ValueError("expected at least one row")
    if any(type(row) is not list for row in rows):
        raise TypeError("each row must be a built-in list")
    cols = len(rows[0])
    if not cols or any(len(row) != cols for row in rows):
        raise ValueError("expected a rectangular grid with at least one column")

    if cols > 63 or len(rows) > 32767:
        raise ValueError("table exceeds the Word limit of 63 columns or 32767 rows")
    if type(style) is _TableStyle:
        try:
            styles = document.part.part_related_by(RT.STYLES)
        except KeyError:
            raise ValueError("table style must belong to this document") from None
        if (
            type(styles) is not StylesPart
            or style.element is None
            or style.element.getparent() is not styles.element
        ):
            raise ValueError("table style must belong to this document")

    # Reuse the installed version's exact width rounding, grid, look and cell markup.
    width = document._block_width
    head, close, tail = CT_Tbl._tbl_xml(0, cols, width).partition("</w:tbl>")
    before, placeholder, after = CT_Tbl._tcs_xml(1, Emu(width // cols)).partition("<w:p/>")
    if not close or not placeholder:
        raise RuntimeError("unexpected python-docx table format")
    xml = [head]
    for row in rows:
        xml.append("<w:tr>")
        xml.append("".join(before + _paragraph(value) + after for value in row))
        xml.append("</w:tr>")
    xml.extend((close, tail))
    element = cast(CT_Tbl, _parse("".join(xml)))
    table = Table(element, document._body)

    # Stock style lookup can lazily create a missing styles part, even for style=None.
    rels = document.part.rels
    rid = None if any(r.reltype == RT.STYLES for r in rels.values()) else rels._next_rId
    if rid is not None and any(
        part.partname.lower() == "/word/styles.xml" for part in document.part.package.iter_parts()
    ):
        raise ValueError("styles part name already in use")
    prior = rels.related_parts.get(rid) if rid else None
    try:
        table.style = style
        cast(CT_Document, document._element).body._insert_tbl(element)
        return table
    except BaseException:
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)
        if rid is not None:
            rels.pop(rid, None)
            if prior is None:
                rels.related_parts.pop(rid, None)
            else:
                rels.related_parts[rid] = prior
        raise


def _protect_ranges(body, targets) -> None:
    # A range can start in a preceding cell or paragraph and end after this table.
    if next(body.iter(_START, _END), None) is None:
        return
    active = set()
    for node in body.iter(_START, _END, _CELL):
        if node.tag == _START:
            k = node.get(_ID)
            if k is None or k in active:
                raise ValueError("ambiguous comment range")
            active.add(k)
        elif node.tag == _END:
            k = node.get(_ID)
            if k not in active:
                raise ValueError("unpaired comment range")
            active.remove(k)
        elif active and node in targets:
            raise ValueError("an update would alter a comment range")
    if active:
        raise ValueError("unpaired comment range")


def _replace(cell, previous, updated):
    cell.replace(previous, updated)


def set_cells(table: Table, updates: list[tuple[int, int, str]]) -> None:
    """Update distinct zero-based plain cells in an attached rectangular body table.

    Supply an ordinary list of (row, column, text) tuples. The caller must exclusively
    own the table, its document and the update list. All changes share one rollback.
    """
    _check_version()
    if type(table) is not Table or type(updates) is not list:
        raise TypeError("expected a Table and a built-in list")
    if not updates:
        return
    tbl = table._tbl
    # Reading .part on a stale header/footer can mutate its relationships.
    parent = tbl.getparent()
    if parent is None or parent.tag != qn("w:body"):
        raise ValueError("expected an attached top-level document table")
    part = table.part
    if type(part) is not DocumentPart or parent is not cast(CT_Document, part._element).body:
        raise ValueError("expected an attached top-level document table")
    width = table._column_count if tbl.find(qn("w:tblGrid")) is not None else 0
    # An editor may select an alternate branch containing a merge hidden from docx.
    if next(tbl.iter(_CONDITIONAL), None) is not None:
        raise ValueError("conditional table markup is unsupported")
    if not width or not _REGULAR(tbl, cols=width):
        raise ValueError("requires a rectangular table without merges or skipped cells")

    rows = tbl.tr_lst
    by_row = {}
    targets = {}
    paragraphs = [f"<w:body {nsdecls('w')}>"]
    for item in updates:
        if type(item) is not tuple or len(item) != 3:
            raise TypeError("expected a three-item tuple")
        r, c, value = item
        if type(r) is not int or type(c) is not int:
            raise TypeError("row and column must be plain integers")
        if r < 0 or c < 0 or r >= len(rows) or c >= width:
            raise IndexError("cell coordinates outside the table")
        if r not in by_row:
            by_row[r] = rows[r].tc_lst
        cell = by_row[r][c]
        if cell in targets:
            raise ValueError("duplicate cell coordinates")
        if not _PLAIN(cell):
            raise ValueError("target must contain exactly one plain paragraph")
        targets[cell] = cell.p_lst[0]
        paragraphs.append(_paragraph(value))
    _protect_ranges(parent, targets)
    paragraphs.append("</w:body>")
    staged = _parse("".join(paragraphs))
    changes = [(tc, old, new) for (tc, old), new in zip(targets.items(), staged)]
    try:
        for cell, old, new in changes:
            _replace(cell, old, new)
    except BaseException:
        for cell, old, new in reversed(changes):
            if new.getparent() is cell:
                cell.replace(new, old)
        raise
