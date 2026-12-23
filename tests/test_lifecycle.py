"""Ensure that the optional API leaves ordinary python-docx isolated and usable."""

from __future__ import annotations

import gc
import os
import subprocess
import sys
from textwrap import dedent
from weakref import ref

import docx
import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from docx_companion import add_comments

from ._support import anchor, reopen, request, snapshot


def test_fresh_import_and_inflight_calls_leave_stock_implementations_intact():
    # The parent interpreter already imported the companion while collecting tests.
    # Use a clean process only for observing the first import, never for parity.
    program = dedent("""
        import sys
        import docx
        from docx.comments import Comment, Comments
        from docx.document import Document
        from docx.opc.part import PartFactory
        from docx.opc.rel import Relationships
        from docx.oxml import OxmlElement
        from docx.oxml.comments import CT_Comment, CT_Comments
        from docx.oxml.ns import nsmap
        from docx.oxml.text.run import CT_R
        from docx.parts.comments import CommentsPart
        from docx.parts.document import DocumentPart
        from docx.text.run import Run

        assert docx.__version__ == "1.2.0"
        assert "docx_companion" not in sys.modules
        watched = (Document, Comments, Comment, CT_Comments, CT_Comment, CT_R,
                   Run, CommentsPart, DocumentPart, Relationships, PartFactory)
        def state():
            attributes = tuple(
                {k: id(v) for k, v in vars(cls).items() if not k.startswith("__")}
                for cls in watched
            )
            tags = tuple(type(OxmlElement("w:" + s)) for s in ("r", "comment", "comments"))
            return (docx.Document, attributes, tuple(docx.__all__), tags,
                    dict(PartFactory.part_type_for), dict(nsmap))

        d = docx.Document()
        a = d.add_paragraph("Existing").runs[0]
        assert d.add_comment(a, "prior").comment_id == 0
        before = state()
        from docx_companion import _batch, add_comments
        assert state() == before
        original = _batch._attach
        seen = []
        def observe(root, entry):
            assert state() == before
            seen.append(entry.comment.comment_id)
            original(root, entry)
        _batch._attach = observe
        add_comments(d, [(a, "review", "A", None)] * 3, chunk_size=2)
        assert seen == [1, 2, 3]
        assert state() == before
        try:
            add_comments(d, [(a, "ok", "A", None), (a, "bad" + chr(0), "B", "")], chunk_size=1)
        except ValueError:
            pass
        else:
            raise AssertionError("invalid text accepted")
        assert state() == before
        assert d.add_comment(a, "later").comment_id == 4
        assert len(d.comments) == 5
        generated = d.comments._comments_elm._new_comment()
        assert not len(generated) and not len(generated.attrib)
    """)
    environment = dict(os.environ, PYTHONPATH=os.pathsep.join(map(str, sys.path)))
    subprocess.run([sys.executable, "-B", "-c", program], check=True, env=environment, timeout=60)


def test_version_guard_rejects_out_of_range_before_mutation(monkeypatch):
    doc = Document()
    run = anchor(doc)
    before = snapshot(doc)
    with monkeypatch.context() as patch:
        patch.setattr(docx, "__version__", "1.2.1")
        with pytest.raises(RuntimeError):
            add_comments(doc, [request(run)])
    assert snapshot(doc) == before


@pytest.mark.parametrize("foreign", [False, True])
def test_foreign_or_unrecognized_comments_part(foreign):
    doc = Document()
    run = anchor(doc)
    if foreign:
        target = Document().comments._comments_part
    else:
        target = Part(
            PackURI("/word/other.xml"), "application/xml", b"<unknown/>", doc.part.package
        )
    doc.part.relate_to(target, RT.COMMENTS)
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)])
    assert snapshot(doc) == before


def test_rollback_never_removes_noncomment_markup_with_same_id():
    doc = Document()
    run = anchor(doc)
    run._r.addprevious(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="0" w:name="keep"/>'))
    run._r.addnext(parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="0"/>'))
    run._parent._p.append(
        parse_xml(
            f'<w:ins {nsdecls("w")} w:author="Editor" w:id="1"><w:r><w:t>Keep</w:t></w:r></w:ins>'
        )
    )
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)] * 2 + [request(run, "\x00")], chunk_size=1)
    assert snapshot(doc) == before


@pytest.mark.parametrize("size", [None, 1, 4])
def test_packages_do_not_survive_repeated_success_and_failure(size):
    def cycle():
        doc = Document()
        run = anchor(doc)
        results = add_comments(doc, [request(run)] * 6, chunk_size=size)
        with pytest.raises(ValueError):
            add_comments(doc, [request(run)] * 6 + [request(run, "\x00")], chunk_size=size)
        loaded = reopen(doc)
        assert len(loaded.comments) == 6
        return [
            ref(obj)
            for obj in (
                doc.part.package,
                doc.part,
                doc._element,
                run,
                results[0],
                results[-1],
                doc.comments._comments_part,
                doc.comments._comments_elm,
                loaded.part.package,
            )
        ]

    references = [reference for _ in range(4) for reference in cycle()]
    gc.collect()
    assert all(reference() is None for reference in references)
