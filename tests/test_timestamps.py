"""Per-request comment instants on the unmodified python-docx 1.2.0 API."""

from __future__ import annotations

from datetime import date, datetime, timedelta, timezone, tzinfo
from io import BytesIO
from types import SimpleNamespace
from zipfile import ZipFile

import pytest
from docx import Document
from docx.comments import Comment, Comments
from docx.document import Document as DocumentProxy
from docx.oxml import parse_xml
from docx.oxml.ns import qn

from docx_companion import _batch, add_comments

from ._support import FIXED, anchor, blob, members, reopen, request, snapshot


@pytest.mark.parametrize(
    "minutes, expected",
    [
        (0, "2024-03-01T00:15:30Z"),
        (480, "2024-02-29T16:15:30Z"),
        (330, "2024-02-29T18:45:30Z"),
        (-300, "2024-03-01T05:15:30Z"),
        (-210, "2024-03-01T03:45:30Z"),
    ],
)
def test_saved_utc_matches_scalar_serializer_and_round_trips(minutes, expected):
    when = datetime(2024, 3, 1, 0, 15, 30, 999999, timezone(timedelta(minutes=minutes)))
    doc, scalar = Document(), Document()
    (note,) = add_comments(doc, [(anchor(doc), "Check\nagain", "Alex", None, when)])
    # The pinned scalar API has no timestamp argument. Its XML setter is the
    # serializer used by the upstream proposal.
    baseline = scalar.add_comment(anchor(scalar), "Check\nagain", "Alex", None)
    baseline._comment_elm.date = when
    assert members(doc) == members(scalar)

    data = blob(doc)
    with ZipFile(BytesIO(data)) as package:
        root = parse_xml(package.read("word/comments.xml"))
        assert root[0].get(qn("w:date")) == expected
    loaded = Document(BytesIO(data)).comments.get(note.comment_id)
    for comment in (note, loaded):
        assert type(comment) is Comment
        assert comment.timestamp == when.replace(microsecond=0)
        assert comment.timestamp.tzinfo is timezone.utc
        assert (comment.text, comment.author, comment.initials) == ("Check\nagain", "Alex", None)


@pytest.mark.parametrize("size", [None, 1, 2])
def test_mixed_batch_reads_clock_once_per_default_at_staging(monkeypatch, size):
    doc = Document()
    first, last = anchor(doc), anchor(doc, "last")
    events = []

    class Clock(datetime):
        @classmethod
        def now(cls, tz):
            assert tz is timezone.utc
            events.append("clock")
            return FIXED + timedelta(seconds=events.count("clock"))

    attach = _batch._attach

    def record(root, entry):
        events.append("attach")
        attach(root, entry)

    when = Clock(2019, 7, 2, tzinfo=timezone.utc)
    monkeypatch.setattr(_batch, "dt", SimpleNamespace(datetime=Clock, timezone=timezone))
    monkeypatch.setattr(_batch, "_attach", record)
    rows = [request(first), ([first, last], "Imported", "B", "BB", when), (*request(last), None)]
    notes = add_comments(doc, rows, chunk_size=size)
    expected = [FIXED + timedelta(seconds=1), when, FIXED + timedelta(seconds=2)]
    assert [n.timestamp for n in notes] == expected
    assert [n.timestamp for n in reopen(doc).comments] == expected
    assert events.count("clock") == 2
    assert events.index("attach") == (2 if size is None else 1)


class CustomDateTime(datetime):
    def utcoffset(self):
        raise AssertionError("should reject subclasses before calling their methods")


class NoOffset(tzinfo):
    def utcoffset(self, value):
        return None


class InvalidOffset(tzinfo):
    def utcoffset(self, value):
        return timedelta(days=1)


@pytest.mark.parametrize("existing", [False, True])
@pytest.mark.parametrize(
    "value, error",
    [
        ("2024-01-02T03:04:05Z", TypeError),
        (0, TypeError),
        (False, TypeError),
        (date(2020, 1, 1), TypeError),
        (CustomDateTime(2020, 1, 1, tzinfo=timezone.utc), TypeError),
        (datetime(2020, 1, 1), ValueError),
        (datetime(2020, 1, 1, tzinfo=NoOffset()), ValueError),
        (datetime(2020, 1, 1, tzinfo=InvalidOffset()), ValueError),
        (datetime.min.replace(tzinfo=timezone(timedelta(hours=1))), ValueError),
        (datetime.max.replace(tzinfo=timezone(timedelta(hours=-1))), ValueError),
    ],
)
def test_late_invalid_time_fails_before_staging(monkeypatch, existing, value, error):
    doc = Document()
    run = anchor(doc)
    if existing:
        doc.add_comment(run, "original")
    before = snapshot(doc)

    def unexpected(*args, **kwargs):
        pytest.fail("started comment creation before validating every timestamp")

    monkeypatch.setattr(_batch.CommentsPart, "default", unexpected)
    monkeypatch.setattr(_batch, "_stage", unexpected)
    rows = [request(run), (*request(run), FIXED), (*request(run), value)]
    with pytest.raises(error):
        add_comments(doc, rows, chunk_size=1)
    assert snapshot(doc) == before


def test_timestamp_does_not_relax_other_tuple_lengths():
    doc = Document()
    run = anchor(doc)
    before = snapshot(doc)
    for invalid in (request(run)[:3], (*request(run), FIXED, None)):
        with pytest.raises(TypeError, match="four- or five-item"):
            add_comments(doc, [request(run), invalid], chunk_size=1)
        assert snapshot(doc) == before


def test_offset_resolved_once_before_first_chunk_and_before_truncation():
    doc = Document()
    run = anchor(doc)
    calls = []

    class FoldZone(tzinfo):
        def utcoffset(self, value):
            calls.append(value.fold)
            assert not doc._element.xpath(".//w:commentReference")
            return timedelta(hours=2 - value.fold, microseconds=500000)

    when = datetime(2024, 10, 27, 2, 30, 0, 100000, FoldZone())
    rows = [(*request(run), when.replace(fold=fold)) for fold in (0, 1)]
    add_comments(doc, rows, chunk_size=1)
    assert calls == [0, 1]
    assert [n.timestamp for n in reopen(doc).comments] == [
        datetime(2024, 10, 27, hour, 29, 59, tzinfo=timezone.utc) for hour in (0, 1)
    ]


def test_early_year_round_trips_with_four_digit_utc_year():
    doc = Document()
    when = datetime.min.replace(tzinfo=timezone.utc)
    add_comments(doc, [(*request(anchor(doc)), when)])
    assert reopen(doc).comments.get(0).timestamp == when


@pytest.mark.parametrize("existing", [False, True])
def test_timestamped_chunk_rolls_back_and_stock_apis_still_work(existing):
    doc = Document()
    run = anchor(doc)
    scalar, collection = DocumentProxy.add_comment, Comments.add_comment
    if existing:
        previous = doc.add_comment(run, "earlier")
        old_time = previous.timestamp
    before = snapshot(doc)
    timed = (*request(run), FIXED)
    with pytest.raises(ValueError):
        add_comments(doc, [timed, (*request(run, "\x00"), FIXED)], chunk_size=1)
    assert snapshot(doc) == before

    (note,) = add_comments(doc, [timed])
    note.add_paragraph("extra")
    assert note.comment_id == int(existing)
    assert doc.add_comment(run, "later").comment_id == note.comment_id + 1
    assert doc.comments.add_comment("standalone").comment_id == note.comment_id + 2
    loaded = reopen(doc)
    assert loaded.comments.get(note.comment_id).timestamp == FIXED
    assert loaded.comments.get(note.comment_id).text == "note\nextra"
    if existing:
        assert loaded.comments.get(0).timestamp == old_time
    assert DocumentProxy.add_comment is scalar
    assert Comments.add_comment is collection
