import random
from io import BytesIO
from zipfile import ZipFile

import docx
import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from docx_companion import _paragraphs, add_comments, add_paragraphs, add_table, set_cells


def save(doc):
    stream = BytesIO()
    doc.save(stream)
    return stream.getvalue()


def parts(doc):
    with ZipFile(BytesIO(save(doc))) as z:
        return {name: z.read(name) for name in z.namelist()}


def base():
    d = Document()
    d.add_paragraph("Already here.")
    d.add_section()
    d.add_table(rows=1, cols=2)
    d.styles.add_style("Test & Notes", WD_STYLE_TYPE.PARAGRAPH)
    return d


@pytest.mark.parametrize("style", [None, "Normal", "Test & Notes", "Heading 2"])
@pytest.mark.parametrize("section", [True, False])
def test_equivalent_output(style, section):
    rows = [
        "",
        "x",
        ("No explicit style", None),
        ("", "Normal"),
        ("x", "Heading 1"),
        " leading ",
        "a\t b \r\nc",
        " \n\n",
        "☃💡 東京\u2028",
        "\u00a0",
        "<w:tab/> & ]]> '",
        " \u2009x\u205f",
        "\t\t\r\n\r",
        ("זמן", "Test & Notes"),
    ]

    def exercise(batch):
        doc = base()
        if not section:
            body = doc._element.body
            body.remove(body.sectPr)
        if batch:
            ps = add_paragraphs(doc, rows, style=style)
        else:
            ps = [doc.add_paragraph(*(r if type(r) is tuple else (r, style))) for r in rows]
        assert len(ps) == len(rows) and all(type(p) is Paragraph and p.part is doc.part for p in ps)
        ps[0].add_run("edit")
        ps[-1].runs[0].bold = True
        if section:
            assert doc._element.body[-1].tag == qn("w:sectPr")
        assert [p.text for p in Document(BytesIO(save(doc))).paragraphs][-len(ps) :] == [
            p.text for p in ps
        ]
        return parts(doc)

    assert exercise(True) == exercise(False)


def test_fixed_seed_text_sequences():
    r = random.Random(9054)
    text = [
        "".join(r.choices("😀日本é &\r\n\t[]<> abc\u200d", k=r.randrange(55))) for _ in range(132)
    ]
    a, b = Document(), Document()
    add_paragraphs(a, text)
    for s in text:
        b.add_paragraph(s)
    assert parts(a) == parts(b)


@pytest.mark.parametrize(
    "row,expected",
    [
        (42, TypeError),
        ((1, None), TypeError),
        (("foo", 3), TypeError),
        (["text", "Normal"], TypeError),
        (("two",), TypeError),
        (("", "missing"), KeyError),
        (("v", "Table Grid"), ValueError),
        ("bad\0", ValueError),
        ("\tbad\x02", ValueError),
        ("\ud800", ValueError),
    ],
)
def test_late_error(row, expected):
    d = Document()
    before = parts(d)
    with pytest.raises(expected):
        add_paragraphs(d, ["first", row])
    assert parts(d) == before


@pytest.mark.parametrize("number", [1, 7, 20])
@pytest.mark.parametrize("failure", [KeyboardInterrupt, RuntimeError])
def test_failure_after_insertion_restores_prior_elements(number, failure, monkeypatch):
    d = base()
    before = parts(d)
    children = list(d._element.body)
    original = _paragraphs._attach
    calls = 0

    def interrupt(*args):
        nonlocal calls
        original(*args)
        calls += 1
        if calls == number:
            raise failure()

    monkeypatch.setattr(_paragraphs, "_attach", interrupt)
    with pytest.raises(failure):
        add_paragraphs(d, ["Review"] * 20)
    assert list(d._element.body) == children
    assert parts(d) == before


def test_missing_styles_no_side_effect():
    d = Document()
    d.part.drop_rel(next(r.rId for r in d.part.rels.values() if r.reltype == RT.STYLES))
    before = parts(d)
    with pytest.raises(ValueError):
        add_paragraphs(d, ["First", ("Second", "Normal")])
    assert parts(d) == before
    add_paragraphs(d, ["No explicit style"])
    assert not any(r.reltype == RT.STYLES for r in d.part.rels.values())


def test_contract_and_version(monkeypatch):
    d = base()
    old = parts(d)
    assert add_paragraphs(d, []) == []
    for args in [(object(), []), (d, iter(["x"])), (d, ("x",))]:
        with pytest.raises(TypeError):
            add_paragraphs(*args)
    with pytest.raises(TypeError):
        add_paragraphs(d, ["alpha"], style=4)
    monkeypatch.setattr(docx, "__version__", "future")
    with pytest.raises(RuntimeError):
        add_paragraphs(d, ["x"])
    assert parts(d) == old


def test_interoperate():
    d = Document()
    p, q = add_paragraphs(d, [("Action items", "Heading 1"), "Ask procurement"])
    table = add_table(d, [["Date", "Owner"], ["Mon", "TBD"]], style="Table Grid")
    set_cells(table, [(1, 1, "Lin")])
    anchor = table.rows[1].cells[1].paragraphs[0].runs[0]
    notes = add_comments(
        d, [([p.runs[0], q.runs[0]], "Scope", "A", None), (anchor, "Check", "B", "B")]
    )
    notes[0].add_paragraph("Revisit.")
    with pytest.raises(ValueError):
        set_cells(table, [(1, 1, "Unknown")])
    set_cells(table, [(1, 0, "Tue")])
    d.add_paragraph("End.")
    copy = Document(BytesIO(save(d)))
    assert len(copy.comments) == 2 and copy.comments.get(0).text.endswith("Revisit.")
    assert [c.text for c in copy.tables[0].rows[1].cells] == ["Tue", "Lin"]
    assert copy.paragraphs[-1].text == "End."
