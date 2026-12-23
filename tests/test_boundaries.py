"""Isolation between stories and between document parts."""

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.shared import Inches

from docx_companion import add_comments, add_table, set_cells

from ._support import members, reopen


@pytest.mark.parametrize("story", ["header", "footer"])
@pytest.mark.parametrize("foreign", [True, False])
@pytest.mark.parametrize("operation", ["comments", "cells"])
def test_stale_story_is_not_recreated(story, foreign, operation):
    doc = Document()
    origin = Document() if foreign else doc
    container = getattr(origin.sections[0], story)
    run = container.paragraphs[0].add_run("stale")
    table = container.add_table(1, 1, Inches(1))
    container.is_linked_to_previous = True
    before = members(origin), members(doc)
    with pytest.raises(ValueError):
        if operation == "comments":
            add_comments(doc, [(run, "review", "editor", None)])
        else:
            set_cells(table, [(0, 0, "edit")])
    assert container.is_linked_to_previous
    assert (members(origin), members(doc)) == before


@pytest.mark.parametrize("name", ["/word/styles.xml", "/word/Styles.xml"])
def test_settings_using_default_styles_path_survive(name):
    doc = Document()
    rels = doc.part.rels
    key = next(k for k, rel in rels.items() if rel.reltype == RT.STYLES)
    del rels[key]
    rels.related_parts.pop(key, None)
    doc.part.part_related_by(RT.SETTINGS).partname = PackURI(name)
    doc = reopen(doc)
    before = members(doc)
    with pytest.raises(ValueError, match="styles part"):
        add_table(doc, [["text"]])
    assert members(doc) == before


def test_foreign_table_style():
    doc = Document()
    before = members(doc)
    with pytest.raises(ValueError, match="belong"):
        add_table(doc, [["text"]], style=Document().styles["Table Grid"])
    assert members(doc) == before


@pytest.mark.parametrize("rows", [[[""] * 64], [[""]] * 32768])
def test_reject_overlarge_grid(rows):
    doc = Document()
    before = members(doc)
    with pytest.raises(ValueError, match="limit"):
        add_table(doc, rows)
    assert members(doc) == before


def test_compatibility_branch_can_hide_a_merge():
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    doc = Document()
    table = doc.add_table(2, 1)
    cell = table.cell(1, 0)
    cell._tc.get_or_add_tcPr().append(
        parse_xml(
            f"<mc:AlternateContent {nsdecls('w')} "
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice Requires="w"><w:vMerge/></mc:Choice>'
            "<mc:Fallback><w:vMerge/></mc:Fallback></mc:AlternateContent>"
        )
    )
    before = members(doc)
    with pytest.raises(ValueError, match="conditional"):
        set_cells(table, [(1, 0, "changed")])
    assert members(doc) == before
