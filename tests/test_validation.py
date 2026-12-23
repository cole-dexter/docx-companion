"""Adversarial inputs. Failure must leave XML and OPC relationship maps alone."""

from __future__ import annotations

from typing import Optional, get_type_hints

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.parts.comments import CommentsPart
from docx.text.run import Run

from docx_companion import add_comments

from ._support import MARKERS, MAX_ID, WID, anchor, reopen, request, seed, snapshot


@pytest.mark.parametrize(
    "numbers,expected",
    [
        ([], [0, 1, 2]),
        ([2, 9, 4], [10, 11, 12]),
        ([MAX_ID - 1], [MAX_ID, 0, 1]),
        ([MAX_ID, 1], [0, 2, 3]),
        ([MAX_ID + 1, 0, 1], [2, 3, 4]),
        (["002", "009"], [10, 11, 12]),
    ],
)
def test_id_allocation(numbers, expected):
    doc = Document()
    run = anchor(doc)
    seed(doc, numbers)
    comments = add_comments(doc, [request(run)] * 3, chunk_size=1)
    assert [c.comment_id for c in comments] == expected
    assert len({c.comment_id for c in doc.comments}) == len(numbers) + 3


def test_no_persistent_id_state_after_external_mutation():
    doc = Document()
    run = anchor(doc)
    assert add_comments(doc, [request(run)])[0].comment_id == 0
    extra = doc.comments.add_comment("standalone")
    extra._comment_elm.set(WID, "314")
    assert add_comments(doc, [request(run)])[0].comment_id == 315
    doc.comments._comments_elm.remove(extra._comment_elm)
    for node in doc._element.iter():
        if node.get(WID) == "315":
            node.set(WID, "5")
    doc.comments.get(315)._comment_elm.set(WID, "5")
    assert add_comments(doc, [request(run)])[0].comment_id == 6
    assert [c.comment_id for c in reopen(doc).comments] == [0, 5, 6]


def test_consistent_removal_of_highest_id_allows_reuse():
    doc = Document()
    run = anchor(doc)
    out = add_comments(doc, [request(run)] * 3)
    root = doc.comments._comments_elm
    root.remove(out[-1]._comment_elm)
    for name in MARKERS:
        node = doc._element.xpath(f".//{name}[@w:id='2']")[0]
        if name == "w:commentReference":
            node = node.getparent()
        node.getparent().remove(node)
    assert add_comments(doc, [request(run)])[0].comment_id == 2
    assert [c.comment_id for c in reopen(doc).comments] == [0, 1, 2]


def test_empty_is_noop_without_comments_part():
    doc = Document()
    before = snapshot(doc)
    for size in (None, 1, 50):
        assert add_comments(doc, [], chunk_size=size) == []
        assert snapshot(doc) == before
    assert "word/comments.xml" not in before[0]


@pytest.mark.parametrize("bad", [None, "-1", "1_0", "wrong", "", " 1", "²", "٠١", "+1", "000"])
def test_missing_malformed_or_numerically_duplicate_id(bad):
    doc = Document()
    run = anchor(doc)
    seed(doc, [0, 1])
    node = doc.comments.get(1)._comment_elm
    if bad is None:
        del node.attrib[WID]
    else:
        node.set(WID, bad)
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)])
    assert snapshot(doc) == before


@pytest.mark.parametrize("tag", MARKERS)
@pytest.mark.parametrize("bad", [None, "8", "-1", "x"])
def test_missing_dangling_or_invalid_marker_id(tag, bad):
    doc = Document()
    run = anchor(doc)
    doc.add_comment(run, "existing")
    node = doc._element.xpath(".//" + tag)[0]
    if bad is None:
        del node.attrib[WID]
    else:
        node.set(WID, bad)
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)] * 3, chunk_size=1)
    assert snapshot(doc) == before


def test_stale_marker_after_xml_deletion_rejected():
    doc = Document()
    run = anchor(doc)
    added = add_comments(doc, [request(run)])[0]
    doc.comments._comments_elm.remove(added._comment_elm)
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)])
    assert snapshot(doc) == before


@pytest.mark.parametrize(
    "kind",
    [
        "foreign",
        "header",
        "footer",
        "comment",
        "stale-run",
        "stale-paragraph",
        "stale-cell",
        "reparented",
        "reversed",
        "reference",
        "text-box",
        "mixed",
    ],
)
def test_wrong_story_detached_and_reversed_anchors(kind):
    doc = Document()
    run = anchor(doc)
    other = anchor(doc)
    if kind == "foreign":
        invalid = anchor(Document())
    elif kind == "mixed":
        invalid = [run, anchor(Document())]
    elif kind in ("header", "footer"):
        invalid = getattr(doc.sections[0], kind).paragraphs[0].add_run(kind)
    elif kind == "comment":
        invalid = doc.add_comment(other, "existing").paragraphs[0].add_run("comment text")
    elif kind == "stale-run":
        other._parent.clear()
        invalid = other
    elif kind == "stale-paragraph":
        doc._element.body.remove(other._parent._p)
        invalid = other
    elif kind == "stale-cell":
        table = doc.add_table(1, 1)
        invalid = table.cell(0, 0).paragraphs[0].add_run("detached table")
        doc._element.body.remove(table._tbl)
    elif kind == "reparented":
        run._parent._p.append(other._r)
        invalid = other
    elif kind == "reversed":
        invalid = [other, run]
    elif kind == "text-box":
        box = parse_xml(f"<w:txbxContent {nsdecls('w')}/>")
        run._r.append(box)
        box.append(other._parent._p)
        invalid = other
    else:
        doc.add_comment(other, "existing")
        invalid = other._parent.runs[-1]
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)] * 3 + [request(invalid)], chunk_size=2)
    assert snapshot(doc) == before


@pytest.mark.parametrize(
    "value,error",
    [
        (0, ValueError),
        (-10, ValueError),
        (True, TypeError),
        (False, TypeError),
        (1.0, TypeError),
        ("2", TypeError),
        ([1], TypeError),
    ],
)
def test_chunk_size_is_a_positive_integer_or_none(value, error):
    doc = Document()
    run = anchor(doc)
    before = snapshot(doc)
    with pytest.raises(error):
        add_comments(doc, [request(run)], chunk_size=value)
    assert snapshot(doc) == before


def test_keyword_only_chunks_and_document_type():
    doc = Document()
    run = anchor(doc)
    before = snapshot(doc)
    with pytest.raises(TypeError):
        add_comments(doc, [request(run)], 2)
    with pytest.raises(TypeError):
        add_comments(doc.part, [request(run)])
    assert snapshot(doc) == before


def test_public_type_hints_resolve_on_supported_pythons():
    assert get_type_hints(add_comments)["chunk_size"] == Optional[int]


def test_no_callbacks_on_user_collections_or_values():
    def unexpected(*args, **kwargs):
        raise AssertionError("custom operation on untrusted input")

    class List(list):
        __iter__ = __len__ = __getitem__ = unexpected

    class String(str):
        __str__ = split = __eq__ = unexpected

    class Tuple(tuple):
        __iter__ = __len__ = __getitem__ = unexpected

    class Size(int):
        __lt__ = __le__ = __eq__ = __index__ = unexpected

    class CustomRun(Run):
        __getattribute__ = unexpected

    def generator():
        unexpected()
        yield 1

    doc = Document()
    run = anchor(doc)
    before = snapshot(doc)
    for rows in (
        List(),
        [Tuple(request(run))],
        [request(List([run, run]))],
        [(run, String("note"), "A", "")],
        [(run, "note", String("A"), "")],
        [(run, "note", "A", String("X"))],
        [request(CustomRun(run._r, run._parent))],
        generator(),
        (request(run),),
        [(run, "", "", None, "")],
        [(run, 0, "", "")],
        [(run, "t", 1, None)],
        [(run, "t", "", False)],
        [request((run, run))],
        [request([run, object()])],
        [list(request(run))],
    ):
        with pytest.raises(TypeError):
            add_comments(doc, rows)
    with pytest.raises(TypeError):
        add_comments(doc, [request(run)], chunk_size=Size(2))
    for length in [0, 1, 3]:
        with pytest.raises(ValueError):
            add_comments(doc, [request([run] * length)])
    assert snapshot(doc) == before


@pytest.mark.parametrize("kind", ["ambiguous", "name", "different_case"])
def test_conflicting_part_name_or_ambiguous_relationship(kind):
    doc = Document()
    run = anchor(doc)
    shadow = CommentsPart.default(doc.part.package)
    if kind == "ambiguous":
        doc.add_comment(run, "original")
        shadow.partname = PackURI("/word/other-comments.xml")
        doc.part.relate_to(shadow, RT.COMMENTS)
    else:
        if kind == "different_case":
            shadow.partname = PackURI("/WORD/COMMENTS.XML")
        doc.part.relate_to(shadow, RT.CUSTOM_XML)
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)])
    assert snapshot(doc) == before
