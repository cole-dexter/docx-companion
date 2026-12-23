"""Small, generated fixtures and strict DOCX comparison helpers."""

from __future__ import annotations

from datetime import datetime, timedelta, timezone
from hashlib import sha256
from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

MAX_ID = 2**31 - 1
WID = qn("w:id")
MARKERS = ("w:commentRangeStart", "w:commentRangeEnd", "w:commentReference")
FIXED = datetime(2021, 1, 2, tzinfo=timezone.utc)


def anchor(document, text="Target"):
    return document.add_paragraph().add_run(text)


def request(run, text="note"):
    return (run, text, "Reviewer", None)


def seed(document, ids):
    """Standalone preexisting comments. Direct XML allows uncommon lexical forms."""
    for i, value in enumerate(ids):
        c = document.comments.add_comment(f"source {i}", author="Source", initials="S")
        c._comment_elm.set(WID, str(value))
        c._comment_elm.date = FIXED - timedelta(days=i + 7)


def normalize_dates(comments):
    """Check the automatic timestamps, then pin only those created by the operation."""
    for i, comment in enumerate(comments):
        timestamp = comment.timestamp
        assert timestamp is not None
        assert timestamp.utcoffset() == timedelta()
        assert timestamp.year > 1970
        comment._comment_elm.date = FIXED + timedelta(seconds=i)


def blob(document):
    out = BytesIO()
    document.save(out)
    return out.getvalue()


def reopen(document):
    return Document(BytesIO(blob(document)))


def members(document):
    """All uncompressed member bytes matter, including relationships and XML order."""
    with ZipFile(BytesIO(blob(document))) as archive:
        assert archive.testzip() is None
        names = archive.namelist()
        assert len(names) == len(set(names))
        return {name: sha256(archive.read(name)).hexdigest() for name in names}


def snapshot(document):
    """Also catch a stale in-memory mapping or a swap of entire document roots."""
    part = document.part
    return (
        members(document),
        document._element,
        part.element,
        tuple(part.rels.items()),
        dict(part.related_parts),
    )
