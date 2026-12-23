"""Allocate from live XML once per call and insert ordinary python-docx comments."""

from __future__ import annotations

import datetime as dt
from collections.abc import Iterator
from copy import deepcopy
from typing import NamedTuple, Optional, Union, cast

import docx
from docx.comments import Comment
from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.comments import CT_Comment, CT_Comments
from docx.oxml.document import CT_Document
from docx.oxml.ns import qn
from docx.oxml.parser import OxmlElement
from docx.oxml.text.run import CT_R
from docx.oxml.xmlchemy import BaseOxmlElement
from docx.parts.comments import CommentsPart
from docx.text.paragraph import Paragraph
from docx.text.run import Run

_Request = tuple[Union[Run, list[Run]], str, str, Optional[str]]
_Row = tuple[CT_R, CT_R, str, str, Optional[str]]
_MAX_ID = 2**31 - 1
_ID = qn("w:id")
_RUN = qn("w:r")
_COMMENT = qn("w:comment")
_HYPERLINK = qn("w:hyperlink")
_TEXTBOX = qn("w:txbxContent")
_REFERENCE = qn("w:commentReference")
_MARKS = (qn("w:commentRangeStart"), qn("w:commentRangeEnd"), _REFERENCE)


class _Staged(NamedTuple):
    first: CT_R
    last: CT_R
    comment: Comment
    start: BaseOxmlElement
    end: BaseOxmlElement
    reference: CT_R


def _identifier(node: BaseOxmlElement) -> int:
    value = node.get(_ID)
    if not value or not value.isascii() or not value.isdecimal():
        raise ValueError("comment IDs must be nonnegative decimal integers")
    return int(value)


def _ids(existing: set[int], size: int) -> Iterator[int]:
    """Fill a contiguous suffix, then walk gaps below that suffix at most once."""
    next_id = max(existing, default=-1) + 1
    gap_limit = min(next_id, _MAX_ID + 1)
    gap = 0
    for _ in range(size):
        if next_id <= _MAX_ID:
            yield next_id
            next_id += 1
        else:
            while gap in existing:
                gap += 1
            if gap >= gap_limit:
                raise OverflowError("no 32-bit comment ID available")
            yield gap
            gap += 1


def _anchor(run: Run, document: Document) -> CT_R:
    if type(run) is not Run or type(run._parent) is not Paragraph:
        raise TypeError("expected a Run belonging to a paragraph")
    r = run._r
    parent = r.getparent()
    if parent is not None and parent.tag == _HYPERLINK:
        parent = parent.getparent()
    # A detached header/footer proxy can silently recreate a part on .part access.
    if (
        parent is not run._parent._p
        or next(r.iterancestors(qn("w:body")), None)
        is not cast(CT_Document, document._element).body
        or run.part is not document.part
    ):
        raise ValueError("foreign or detached comment anchor")
    if r.find(_REFERENCE) is not None:
        raise ValueError("a comment reference run cannot serve as an anchor")
    if next(r.iterancestors(_TEXTBOX), None) is not None:
        raise ValueError("text box anchors are unsupported")
    return r


def _validate(
    document: Document, requests: list[_Request], root: CT_Comments
) -> tuple[list[_Row], set[int]]:
    rows: list[_Row] = []
    positions: dict[CT_R, int] = {}
    for item in requests:
        if type(item) is not tuple or len(item) != 4:
            raise TypeError("expected a four-item tuple")
        anchor, text, author, initials = item
        if (
            type(text) is not str
            or type(author) is not str
            or (initials is not None and type(initials) is not str)
        ):
            raise TypeError("expected plain strings, or None for initials")
        if type(anchor) is list:
            if len(anchor) != 2:
                raise ValueError("range needs exactly two endpoints")
            first, last = (_anchor(r, document) for r in anchor)
        else:
            first = last = _anchor(cast(Run, anchor), document)
        positions[first] = positions[last] = -1
        rows.append((first, last, text, author, initials))

    used: set[int] = set()
    for existing in root.iterchildren(_COMMENT):
        number = _identifier(existing)
        if number in used:
            raise ValueError("duplicate comment ID")
        used.add(number)
    for i, node in enumerate(cast(CT_Document, document._element).body.iter(_RUN, *_MARKS)):
        if node.tag == _RUN:
            if node in positions:
                positions[cast(CT_R, node)] = i
        elif _identifier(node) not in used:
            raise ValueError("dangling comment marker")
    for first, last, *_ in rows:
        if not 0 <= positions[first] <= positions[last]:
            raise ValueError("detached or reversed comment range")
    return rows, used


def _stage(row: _Row, number: int, part: CommentsPart, template: CT_Comment, ref: CT_R) -> _Staged:
    """Reuse stock's blank comment, styles, reference markup and text handling."""
    first, last, text, author, initials = row
    element = deepcopy(template)
    element.id = number
    element.author = author
    element.initials = initials
    element.date = dt.datetime.now(dt.timezone.utc)
    comment = Comment(element, part)
    if text:
        lines = iter(text.split("\n"))
        comment.paragraphs[0].add_run(next(lines))
        for line in lines:
            comment.add_paragraph(text=line)

    key = str(number)
    reference = deepcopy(ref)
    reference[-1].set(_ID, key)
    return _Staged(
        first,
        last,
        comment,
        cast(BaseOxmlElement, OxmlElement("w:commentRangeStart", attrs={_ID: key})),
        cast(BaseOxmlElement, OxmlElement("w:commentRangeEnd", attrs={_ID: key})),
        reference,
    )


def _attach(root: CT_Comments, entry: _Staged) -> None:
    root.append(entry.comment._comment_elm)  # type: ignore[arg-type]  # heterogeneous XML children
    entry.first.addprevious(entry.start)  # type: ignore[arg-type]  # heterogeneous XML children
    entry.last.addnext(entry.reference)
    entry.last.addnext(entry.end)  # type: ignore[arg-type]  # heterogeneous XML children


def _undo(document: Document, root: CT_Comments, attempted: list[Comment]) -> None:
    # Validation ruled out markers for any newly allocated ID. Find them only
    # on failure so completed chunks do not retain three marker proxies per row.
    keys = {str(c.comment_id) for c in attempted}
    if not keys:
        return
    markers = [
        node
        for node in cast(CT_Document, document._element).body.iter(*_MARKS)
        if node.get(_ID) in keys
    ]
    for marker in reversed(markers):
        attached = marker.getparent() if marker.tag == _REFERENCE else marker
        assert attached is not None
        parent = attached.getparent()
        assert parent is not None
        parent.remove(attached)
    for comment in reversed(attempted):
        element = comment._comment_elm
        if element.getparent() is root:
            root.remove(element)  # type: ignore[arg-type]  # heterogeneous XML children


def add_comments(
    document: Document,
    requests: list[_Request],
    *,
    chunk_size: Optional[int] = None,
) -> list[Comment]:
    """Attach (anchor, text, author, initials) tuples in order and return Comment objects.

    Each anchor is a main-story Run or a two-Run list in document order.
    Supply an ordinary list and exclusively own the document for this call.
    A positive chunk_size limits staged entries. All chunks share one ID scan
    and rollback boundary. None stages the full batch before attaching it.
    """
    if docx.__version__ != "1.2.0":
        raise RuntimeError("docx_companion requires the official python-docx 1.2.0")
    if type(document) is not Document or type(requests) is not list:
        raise TypeError("expected a Document and a built-in list")
    if chunk_size is not None:
        if type(chunk_size) is not int:
            raise TypeError("chunk_size must be an integer or None")
        if chunk_size < 1:
            raise ValueError("chunk_size must be positive")
    if not requests:
        return []

    part = document.part
    rels = part.rels
    rid = None
    old_related = None
    try:
        target = part.part_related_by(RT.COMMENTS)
    except KeyError:
        target = CommentsPart.default(part.package)
        if any(p.partname.lower() == target.partname.lower() for p in part.package.iter_parts()):
            raise ValueError("comments part name already in use")
        rid = rels._next_rId
        old_related = rels.related_parts.get(rid)
    if type(target) is not CommentsPart or target.package is not part.package:
        raise ValueError("unrecognized or foreign comments part")
    root = target._comments
    rows, used = _validate(document, requests, root)
    numbers = _ids(used, len(rows))
    # Ask stock for its exact XML skeleton on a detached, empty scratch root.
    template = cast(CT_Comments, OxmlElement("w:comments")).add_comment()
    ref = rows[0][1]._new_comment_reference_run(0)
    if ref[-1].tag != _REFERENCE:
        raise RuntimeError("unexpected python-docx reference format")
    width = chunk_size or len(rows)
    result: list[Comment] = []
    try:
        for start in range(0, len(rows), width):
            staged = [
                _stage(rows[i], next(numbers), target, template, ref)
                for i in range(start, min(len(rows), start + width))
            ]
            result.extend(entry.comment for entry in staged)
            for entry in staged:
                _attach(root, entry)
            del entry, staged
        if rid is not None:
            rels.add_relationship(RT.COMMENTS, target, rid)
    except BaseException:
        if rid is not None:
            rels.pop(rid, None)
            if old_related is None:
                rels.related_parts.pop(rid, None)
            else:
                rels.related_parts[rid] = old_related
        _undo(document, root, result)
        raise
    return result
