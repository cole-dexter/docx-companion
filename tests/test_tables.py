"""Check complete XML payloads, marker safety, rejection and reversal of table operations."""

from __future__ import annotations

import asyncio
from io import BytesIO
from random import Random
from zipfile import ZipFile

import docx
import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
from docx.table import Table
from lxml import etree

from docx_companion import _tables, add_table, set_cells


def archive(doc):
    output = BytesIO()
    doc.save(output)
    return output.getvalue()


def members(doc):
    with ZipFile(BytesIO(archive(doc))) as pkg:
        assert pkg.testzip() is None
        return {name: pkg.read(name) for name in pkg.namelist()}


def reopen(doc):
    return Document(BytesIO(archive(doc)))


def stock_table(doc, rows, style=None):
    table = doc.add_table(len(rows), len(rows[0]), style)
    for row, values in zip(table.rows, rows):
        for cell, text in zip(row.cells, values):
            cell.text = text
    return table


@pytest.mark.parametrize("style", [None, "Table Grid", "Normal Table", "custom", "object"])
def test_exact_archive_and_live_proxies(style):
    rows = [
        ["", "  ", "\u00a0z ", "Ａ", "x\r\n\t\ry"],
        ["\t", "a\tb\t", "😀 السلام", "Ζ", " x\ny\r"],
        ["<w:comment/>", "]]>", "&amp;", "e\u0301", "\u2028a\u2029"],
    ]
    initial = Document()
    initial.styles.add_style("Comparison", WD_STYLE_TYPE.TABLE)
    initial.add_paragraph("Prior")
    initial.add_section()
    initial.sections[-1].right_margin = Inches(0.736)
    initial.add_paragraph("Other section")
    raw = archive(initial)
    before = [list(row) for row in rows]
    outcomes = []
    for operation in (stock_table, add_table):
        d = Document(BytesIO(raw))
        value = (
            d.styles["Table Grid"]
            if style == "object"
            else ("Comparison" if style == "custom" else style)
        )
        tab = operation(d, rows, style=value)
        assert type(tab) is Table
        assert d.tables[-1]._tbl is tab._tbl
        assert tab._parent is d._body
        assert tab._tbl.getnext() is d.sections[-1]._sectPr
        snapshots = [members(d), members(reopen(d))]
        tab.cell(0, 0).text = "Updated"
        tab.add_row().cells[2].text = "New"
        tab.add_column(Inches(0.5))
        tab.cell(2, 1).merge(tab.cell(2, 2))
        snapshots.append(members(d))
        outcomes.append(snapshots)
    assert rows == before
    assert outcomes[0] == outcomes[1]


def test_seeded_replacements_match_scalar_and_preserve_cell_properties():
    rng = Random(126)
    alphabet = "abcdefgh\t \r\n\r\u2005\u00a0\u0301<> &;#\"'\u00b5ß‍𝄞🥇中文Δ"
    rows = [
        ["".join(rng.choices(alphabet, k=rng.randint(0, 52))) for _ in range(13)] for _ in range(23)
    ]
    d = Document()
    t = d.add_table(23, 13, "Table Grid")
    t.cell(10, 2).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    t.cell(10, 2).width = Inches(1.75)
    t.cell(2, 1).paragraphs[0].add_run("old")
    t.cell(2, 1).paragraphs[0].add_run(" value")
    raw = archive(d)
    coordinates = [(r, c) for r in range(23) for c in range(13)]
    rng.shuffle(coordinates)
    updates = [(r, c, rows[r][c]) for r, c in coordinates]
    outcomes = []
    for bulk in (False, True):
        d = Document(BytesIO(raw))
        tab = d.tables[0]
        held = tab.cell(10, 2)
        cells = [row.cells for row in tab.rows]
        snapshots = []
        for changes in (updates, updates[::17], [], [(2, 1, "changed again")]):
            if bulk:
                assert set_cells(tab, changes) is None
            else:
                for i, j, text in changes:
                    cells[i][j].text = text
            snapshots.append(members(d))
        assert held._tc is d.tables[0].cell(10, 2)._tc
        assert held.text == rows[10][2].replace("\r", "\n")
        snapshots.append(members(reopen(d)))
        outcomes.append(snapshots)
    assert outcomes[0] == outcomes[1]


def test_input_is_text_even_when_it_looks_like_markup():
    payload = "</w:t></w:r></w:p><w:tbl/><w:p><w:r><w:t>&#128512; &amp;"
    d = Document()
    t = add_table(d, [[payload, "blank"]])
    set_cells(t, [(0, 1, payload)])
    restored = reopen(d)
    assert [cell.text for cell in restored.tables[0].rows[0].cells] == [payload, payload]
    assert len(restored._element.xpath(".//w:tbl")) == 1


@pytest.mark.parametrize(
    "rows,error",
    [
        ([], ValueError),
        ([[]], ValueError),
        ([["a"], ["b", "c"]], ValueError),
        ((["a"],), TypeError),
        ([("a",)], TypeError),
        ([["a"], [1]], TypeError),
        ([[None]], TypeError),
        ([["ordinary"], ["invalid\x00"]], ValueError),
        ([["\ud800"]], ValueError),
        ([["\ufffe"]], ValueError),
    ],
)
def test_reject_bad_input_without_mutation(rows, error):
    d = Document()
    d.add_paragraph("unchanged")
    original = members(d)
    with pytest.raises(error):
        add_table(d, rows)
    assert members(d) == original


@pytest.mark.parametrize(
    "style,error",
    [
        ("No such name", KeyError),
        ("Heading 1", ValueError),
        (object(), TypeError),
    ],
)
def test_style_failure_does_not_leak_a_table(style, error):
    doc = Document()
    original = members(doc)
    with pytest.raises(error):
        add_table(doc, [["x"]], style=style)
    assert members(doc) == original


@pytest.mark.parametrize(
    "update,error",
    [
        ((-1, 0, "x"), IndexError),
        ((0, -1, "x"), IndexError),
        ((0, 2, "x"), IndexError),
        ((2**100, 0, "x"), IndexError),
        ((0.0, 1, "x"), TypeError),
        ((True, 1, "x"), TypeError),
        ((0, 0, None), TypeError),
        ((0, 0), TypeError),
        ([0, 0, "x"], TypeError),
        ((0, 1, "x"), ValueError),
        ((1, 0, "x\x00"), ValueError),
        ((1, 0, "\udc00"), ValueError),
    ],
)
def test_late_bad_update_does_not_modify_prior_cells(update, error):
    d = Document()
    t = add_table(d, [["a", "b"], ["c", "d"]])
    original = members(d)
    with pytest.raises(error):
        set_cells(t, [(0, 1, "would change"), update])
    assert members(d) == original


@pytest.mark.parametrize(
    "change",
    [
        "horizontal",
        "vertical",
        "gridSpan",
        "hMerge",
        "missing",
        "extra",
        "gridBefore",
        "gridAfter",
        "wrapped",
        "missing_grid",
    ],
)
def test_irregular_geometry_rejected_even_on_a_different_row(change):
    d = Document()
    t = d.add_table(3, 3)
    tr = t.rows[1]._tr
    tc = tr.tc_lst[0]
    if change == "horizontal":
        t.cell(1, 0).merge(t.cell(1, 1))
    elif change == "vertical":
        t.cell(1, 0).merge(t.cell(2, 0))
    elif change == "missing":
        tr.remove(tc)
    elif change == "extra":
        tr.add_tc()
    elif change == "missing_grid":
        t._tbl.remove(t._tbl.tblGrid)
    elif change == "wrapped":
        wrapper = OxmlElement("w:sdt")
        tr.addnext(wrapper)
        wrapper.append(tr)
    elif change in ("gridBefore", "gridAfter"):
        tr.get_or_add_trPr().append(OxmlElement("w:" + change, {qn("w:val"): "1"}))
    else:
        tc.tcPr.append(OxmlElement("w:" + change, {qn("w:val"): "1"}))
    original = members(d)
    with pytest.raises(ValueError):
        set_cells(t, [(0, 0, "invalid")])
    assert members(d) == original


@pytest.mark.parametrize(
    "payload",
    [
        "format",
        "paragraph_style",
        "nested",
        "extra_paragraph",
        "break",
        "comment",
        "bookmark",
        "instruction",
        "custom",
        "hyperlink",
        "revision",
        "xml_comment",
    ],
)
def test_data_loss_rejected(payload):
    d = Document()
    t = add_table(d, [["safe", "old"]])
    c = t.cell(0, 1)
    p = c.paragraphs[0]
    r = p.runs[0]
    if payload == "format":
        r.italic = True
    elif payload == "paragraph_style":
        p.style = "Heading 1"
    elif payload == "nested":
        c.add_table(1, 1)
    elif payload == "extra_paragraph":
        c.add_paragraph()
    elif payload == "break":
        r._r.append(OxmlElement("w:br", {qn("w:type"): "page"}))
    elif payload == "comment":
        d.add_comment(r, "keep")
    elif payload == "bookmark":
        p._p.append(OxmlElement("w:bookmarkStart"))
    elif payload == "instruction":
        r._r.append(OxmlElement("w:instrText"))
    elif payload == "custom":
        p._p.append(etree.Element("{urn:case}other"))
    elif payload == "hyperlink":
        p._p.append(OxmlElement("w:hyperlink"))
    elif payload == "xml_comment":
        p._p.append(etree.Comment("retain"))
    else:
        p._p.append(parse_xml(f'<w:ins {nsdecls("w")} w:id="1"><w:r/></w:ins>'))
    original = members(d)
    with pytest.raises(ValueError):
        set_cells(t, [(0, 0, "should roll back"), (0, 1, "loss")])
    assert members(d) == original


def test_comments_outside_and_inside_a_target_span():
    d = Document()
    before = d.add_paragraph("before").runs[0]
    t = add_table(d, [["one", "two", "three", "four"]])
    after = d.add_paragraph("after").runs[0]
    row = t.rows[0].cells
    local = d.add_comment([row[0].paragraphs[0].runs[0], row[2].paragraphs[0].runs[0]], "local")
    expected = members(d)["word/comments.xml"]
    set_cells(d.tables[0], [(0, 3, "unrelated")])
    assert row[3].text == "unrelated"
    assert d.comments.get(local.comment_id).text == "local"
    assert members(d)["word/comments.xml"] == expected
    with pytest.raises(ValueError):
        set_cells(t, [(0, 1, "between markers")])
    d.add_comment([before, after], "whole table")
    original = members(d)
    with pytest.raises(ValueError):
        set_cells(t, [(0, 3, "covered")])
    assert original == members(d)


def test_reject_non_body_and_detached_tables():
    doc = Document()
    outer = doc.add_table(1, 1)
    nested = outer.cell(0, 0).add_table(1, 1)
    header = doc.sections[0].header.add_table(1, 1, Inches(4))
    for t in (nested, header):
        with pytest.raises(ValueError):
            set_cells(t, [(0, 0, "outside")])
    doc._element.body.remove(outer._tbl)
    with pytest.raises(ValueError):
        set_cells(outer, [(0, 0, "detached")])


@pytest.mark.parametrize("exception", [RuntimeError, KeyboardInterrupt, asyncio.CancelledError])
def test_replacement_failure_restores_original_proxies(monkeypatch, exception):
    doc = Document()
    t = add_table(doc, [["one", "two", "three"]])
    kept = [c.paragraphs[0] for c in t.rows[0].cells]
    before = members(doc)
    original = _tables._replace

    def interrupt(cell, old, new):
        original(cell, old, new)
        if old is kept[1]._p:
            raise exception()

    monkeypatch.setattr(_tables, "_replace", interrupt)
    with pytest.raises(exception):
        set_cells(t, [(0, c, "replaced") for c in range(3)])
    assert members(doc) == before
    assert all(c.paragraphs[0]._p is p._p for c, p in zip(t.rows[0].cells, kept))
    kept[1].text = "again"
    assert t.cell(0, 1).text == "again"


@pytest.mark.parametrize("missing_styles", [True, False])
def test_insert_failure_restores_relationships(monkeypatch, missing_styles):
    doc = Document()
    rels = doc.part.rels
    if missing_styles:
        rid = next(k for k, v in rels.items() if v.reltype == RT.STYLES)
        rels.pop(rid)
        rels.related_parts.pop(rid)
    original = members(doc)
    mappings = dict(rels), dict(rels.related_parts)
    cls = type(doc._element.body)
    insert = cls._insert_tbl

    def interrupt(body, tbl):
        insert(body, tbl)
        raise KeyboardInterrupt()

    monkeypatch.setattr(cls, "_insert_tbl", interrupt)
    with pytest.raises(KeyboardInterrupt):
        add_table(doc, [["x"]])
    assert (dict(rels), dict(rels.related_parts)) == mappings
    assert members(doc) == original


def test_exclusive_builtin_contract_and_version(monkeypatch):
    class HostileList(list):
        def __iter__(self):
            raise AssertionError

    class HostileString(str):
        def replace(self, *args):
            raise AssertionError

    d = Document()
    t = d.add_table(1, 1)
    with pytest.raises(TypeError):
        add_table(d, HostileList([["data"]]))
    with pytest.raises(TypeError):
        add_table(d, [[HostileString("value")]])
    with pytest.raises(TypeError):
        set_cells(t, HostileList())
    with pytest.raises(TypeError):
        set_cells(t, [(0, 0, HostileString("value"))])
    monkeypatch.setattr(docx, "__version__", "other")
    with pytest.raises(RuntimeError):
        add_table(d, [["x"]])
    with pytest.raises(RuntimeError):
        set_cells(t, [])


def test_unrelated_rich_content_and_nested_spans_remain_intact():
    d = Document()
    table = d.add_table(1, 3, "Table Grid")
    table.cell(0, 1).paragraphs[0].add_run("important").bold = True
    nested = table.cell(0, 2).add_table(2, 2)
    nested.cell(0, 0).merge(nested.cell(1, 1)).text = "grouped"
    raw = archive(d)
    expected = Document(BytesIO(raw))
    expected.tables[0].cell(0, 0).text = "safe"
    set_cells(d.tables[0], [(0, 0, "safe")])
    assert members(d) == members(expected)


@pytest.mark.parametrize("missing", ["commentRangeStart", "commentRangeEnd"])
def test_incomplete_comment_ranges_fail_closed(missing):
    d = Document()
    t = d.add_table(1, 1)
    d.add_comment(d.add_paragraph("line").runs[0], "incomplete")
    marker = d._element.xpath(".//w:" + missing)[0]
    marker.getparent().remove(marker)
    original = members(d)
    with pytest.raises(ValueError):
        set_cells(t, [(0, 0, "unverified")])
    assert members(d) == original


def test_existing_styles_part_unavailable_on_rejection():
    d = Document()
    rels = d.part.rels
    rid = next(k for k, v in rels.items() if v.reltype == RT.STYLES)
    rels.pop(rid)
    rels.related_parts.pop(rid)
    original = members(d)
    with pytest.raises(KeyError):
        add_table(d, [["entry"]], style="Unavailable label")
    assert members(d) == original
    assert not any(rel.reltype == RT.STYLES for rel in rels.values())
    assert rid not in rels.related_parts


def test_revalidate_grid_and_content_on_each_call():
    doc = Document()
    table = add_table(doc, [["one", "two"], ["three", "four"]])
    set_cells(table, [(0, 0, "first")])
    second = doc.tables[0]
    second.cell(0, 0).paragraphs[0].runs[0].bold = True
    with pytest.raises(ValueError):
        set_cells(table, [(0, 0, "second")])
    second.cell(1, 0).merge(second.cell(1, 1))
    with pytest.raises(ValueError):
        set_cells(table, [(0, 1, "next")])
    assert second.cell(0, 0).text == "first"
    assert second.cell(0, 1).text == "two"
