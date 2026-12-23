"""Exercise cancellation, partial insertion and cleanup across multiple chunks."""

from __future__ import annotations

import asyncio

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.comments import CT_Comments

from docx_companion import _batch, add_comments

from ._support import anchor, reopen, request, seed, snapshot


@pytest.mark.parametrize("existing", [True, False])
@pytest.mark.parametrize("chunk_size", [None, 1, 2])
@pytest.mark.parametrize("exc", [RuntimeError, asyncio.CancelledError, KeyboardInterrupt])
def test_rollback_after_partial_attachment(monkeypatch, existing, chunk_size, exc):
    doc = Document()
    run = anchor(doc)
    last = anchor(doc, "other")
    if existing:
        kept = doc.add_comment(run, "preserved")
        previous = kept._comment_elm
    before = snapshot(doc)
    attach = _batch._attach
    inserted = []
    error = exc("interrupt at the fifth insertion")

    def fail_fifth(root, entry):
        if len(inserted) == 4:
            root.append(entry.comment._comment_elm)
            entry.first.addprevious(entry.start)
            raise error
        attach(root, entry)
        inserted.append(entry)

    rows = [request(run), request([run, last]), request(last)] * 2
    with monkeypatch.context() as m:
        m.setattr(_batch, "_attach", fail_fifth)
        with pytest.raises(exc) as caught:
            add_comments(doc, rows, chunk_size=chunk_size)
    assert caught.value is error
    assert len(inserted) == 4
    assert snapshot(doc) == before
    assert doc.paragraphs[0].runs[0]._r is run._r
    if existing:
        assert doc.comments.get(0)._comment_elm is previous
    for entry in inserted:
        assert entry.comment._comment_elm.getparent() is None
        assert entry.start.getparent() is None
        assert entry.end.getparent() is None
        assert entry.reference.getparent() is None
    assert add_comments(doc, [request(run)])[0].comment_id == int(existing)
    assert len(reopen(doc).comments) == 1 + int(existing)


@pytest.mark.parametrize("step", [0, 1, 2, 3, 4])
def test_partial_final_entry_at_every_attachment_step(monkeypatch, step):
    doc = Document()
    run = anchor(doc)
    seed(doc, [0, 1, 4])
    before = snapshot(doc)
    attach = _batch._attach
    calls = 0

    def interrupt(root, entry):
        nonlocal calls
        calls += 1
        if calls <= 3:
            attach(root, entry)
            return
        actions = [
            (root.append, entry.comment._comment_elm),
            (entry.first.addprevious, entry.start),
            (entry.last.addnext, entry.reference),
            (entry.last.addnext, entry.end),
        ]
        for insert, element in actions[:step]:
            insert(element)
        raise RuntimeError("partial last entry")

    monkeypatch.setattr(_batch, "_attach", interrupt)
    with pytest.raises(RuntimeError, match="partial last entry"):
        add_comments(doc, [request(run)] * 4, chunk_size=3)
    assert calls == 4
    assert snapshot(doc) == before


@pytest.mark.parametrize("index", [1, 2, 3])
@pytest.mark.parametrize("existing", [True, False])
@pytest.mark.parametrize("size", [None, 2])
def test_late_invalid_xml_rolls_back_whole_call(index, existing, size):
    doc = Document()
    run = anchor(doc)
    if existing:
        doc.add_comment(run, "earlier")
    row = list(request(run))
    row[index] = "bad\x00value"
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)] * 5 + [tuple(row)], chunk_size=size)
    assert snapshot(doc) == before
    assert add_comments(doc, [request(run)])[0].comment_id == int(existing)


@pytest.mark.parametrize("existing", [True, False])
def test_cancel_during_staging_after_previous_chunks(monkeypatch, existing):
    doc = Document()
    run = anchor(doc)
    if existing:
        doc.add_comment(run, "unchanged")
    before = snapshot(doc)
    stage = _batch._stage
    seen = 0

    def interrupted(*args, **kwargs):
        nonlocal seen
        seen += 1
        entry = stage(*args, **kwargs)
        if seen == 6:
            raise asyncio.CancelledError("during stage")
        return entry

    monkeypatch.setattr(_batch, "_stage", interrupted)
    with pytest.raises(asyncio.CancelledError, match="during stage"):
        add_comments(doc, [request(run)] * 7, chunk_size=2)
    assert seen == 6
    assert snapshot(doc) == before


@pytest.mark.parametrize("stale_mapping", [True, False])
def test_rollback_after_relationship_creation(monkeypatch, stale_mapping):
    doc = Document()
    run = anchor(doc)
    rels = doc.part.rels
    if stale_mapping:
        # Deleting a relationship can leave a mapping for a now-free ID.
        rels.related_parts[rels._next_rId] = doc.part
    before = snapshot(doc)
    original = rels.add_relationship

    def fail(*args, **kwargs):
        original(*args, **kwargs)
        raise RuntimeError("relationship failed after insertion")

    with monkeypatch.context() as m:
        m.setattr(rels, "add_relationship", fail)
        with pytest.raises(RuntimeError, match="relationship"):
            add_comments(doc, [request(run)] * 5, chunk_size=2)
    assert snapshot(doc) == before
    assert add_comments(doc, [request(run)])[0].comment_id == 0
    assert doc.part.part_related_by(RT.COMMENTS) is doc.comments._comments_part


def test_previous_committed_batch_survives_later_failure():
    doc = Document()
    run = anchor(doc)
    previous = add_comments(doc, [request(run)] * 5, chunk_size=2)
    before = snapshot(doc)
    with pytest.raises(ValueError):
        add_comments(doc, [request(run)] * 3 + [request(run, "\x00")], chunk_size=1)
    assert snapshot(doc) == before
    previous[-1].author = "Still live"
    assert doc.comments.get(4).author == "Still live"


def test_allocator_exhaustion_during_later_chunk(monkeypatch):
    doc = Document()
    run = anchor(doc)
    seed(doc, [0, 2])
    before = snapshot(doc)
    monkeypatch.setattr(_batch, "_MAX_ID", 4)
    with pytest.raises(OverflowError):
        add_comments(doc, [request(run)] * 4, chunk_size=1)
    assert snapshot(doc) == before
    assert [c.comment_id for c in add_comments(doc, [request(run)] * 3, chunk_size=2)] == [3, 4, 1]


@pytest.mark.parametrize("width", [None, 1, 3, 7, 64])
def test_size_controls_staging_and_does_not_restart_the_live_scan(monkeypatch, width):
    doc = Document()
    run = anchor(doc)
    seed(doc, [2, 11, 1])
    root = doc.comments._comments_elm
    before = snapshot(doc)
    scalar = CT_Comments._next_available_comment_id
    validate = _batch._validate
    stage = _batch._stage
    attach = _batch._attach
    events, checks, scans = [], [], []

    def track_scalar(self):
        # A single detached, empty stock skeleton is allowed.
        assert self is not root and len(self) == 0
        scans.append(self)
        return scalar(self)

    def track_validation(*args, **kwargs):
        checks.append(1)
        return validate(*args, **kwargs)

    def track_stage(*args, **kwargs):
        events.append("S")
        return stage(*args, **kwargs)

    def track_attach(*args, **kwargs):
        events.append("A")
        return attach(*args, **kwargs)

    monkeypatch.setattr(CT_Comments, "_next_available_comment_id", track_scalar)
    monkeypatch.setattr(_batch, "_validate", track_validation)
    monkeypatch.setattr(_batch, "_stage", track_stage)
    monkeypatch.setattr(_batch, "_attach", track_attach)
    invalid = [request(run)] * 4 + [request(anchor(Document()))]
    with pytest.raises(ValueError):
        add_comments(doc, invalid, chunk_size=width)
    assert not events
    assert snapshot(doc) == before
    checks.clear()
    count = 17
    result = add_comments(doc, [request(run)] * count, chunk_size=width)
    assert [c.comment_id for c in result] == list(range(12, 12 + count))
    assert len(scans) <= 1
    assert len(checks) == 1
    expected = []
    cap = width or count
    for start in range(0, count, cap):
        n = min(cap, count - start)
        expected.extend("S" * n + "A" * n)
    assert events == expected
