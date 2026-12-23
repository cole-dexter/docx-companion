"""Compare actual DOCX payloads with unmodified scalar python-docx in one process."""

from __future__ import annotations

from collections import Counter
from io import BytesIO
from random import Random

import pytest
from docx import Document
from docx.comments import Comment
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from docx_companion import add_comments

from ._support import (
    MARKERS,
    MAX_ID,
    WID,
    anchor,
    blob,
    members,
    normalize_dates,
    reopen,
    request,
    seed,
)


def scalar(document, rows):
    return [document.add_comment(*row) for row in rows]


def exercise(apply, existing):
    doc = Document()
    seed(doc, existing)
    doc.sections[0].header.paragraphs[0].text = "Review packet"
    doc.sections[0].footer.paragraphs[0].text = "Draft"
    doc.add_heading("Consideration", 1)
    first = anchor(doc, "Payment is due ")
    first.bold = True
    middle = first._parent.add_run("within 30 days", "Emphasis")
    last = doc.add_paragraph("Conditional.", style="List Number").runs[0]
    table = doc.add_table(2, 3)
    cell = table.cell(0, 0).merge(table.cell(0, 1))
    merged = cell.paragraphs[0].add_run("Fee")
    nested = table.cell(1, 0).add_table(1, 1).cell(0, 0).paragraphs[0].add_run("Detail")

    # The hyperlink is stored in the document. No network request is needed.
    rid = doc.part.relate_to("https://example.invalid/term", RT.HYPERLINK, is_external=True)
    p = doc.add_paragraph()
    p._p.append(
        parse_xml(
            f'<w:hyperlink {nsdecls("w", "r")} r:id="{rid}"><w:r><w:t>Term</w:t></w:r>'
            "<w:r><w:t> sheet</w:t></w:r></w:hyperlink>"
        )
    )
    link_runs = p.hyperlinks[0].runs
    p._p.append(
        parse_xml(
            f'<w:ins {nsdecls("w")} w:author="A" w:id="42"><w:r><w:t>Tracked</w:t></w:r></w:ins>'
        )
    )
    requests = [
        ([first, last], " 多言語\n\nline\tline\r 🙂 ", "Person", "P"),
        (middle, "Text <>&", "A & B", None),
        (middle, "", "", ""),
        ([merged, merged], "\n", "🌎", "X"),
        (nested, "إيضاح", "法律", "证"),
        ([link_runs[0], link_runs[1]], "see also", "R", "RR"),
        (link_runs[1], "overlap", "Reviewer", ""),
    ]
    rows_before = [(list(a) if type(a) is list else a, t, n, i) for a, t, n, i in requests]
    comments = apply(doc, requests)
    assert requests == rows_before
    assert type(comments) is list
    assert len(comments) == len(requests)
    assert all(type(c) is Comment for c in comments)
    assert len({c.comment_id for c in comments}) == len(requests)
    comments[0].add_paragraph("new paragraph").add_run("bold").bold = True
    comments[1].author = "new"
    comments[2].initials = None
    for comment in comments:
        assert doc.comments.get(comment.comment_id)._comment_elm is comment._comment_elm
    normalize_dates(comments)
    ids = Counter(str(c.comment_id) for c in comments)
    for tag in MARKERS:
        assert Counter(e.get(WID) for e in doc._element.xpath(".//" + tag)) == ids
    first_save = members(doc)
    assert first_save == members(doc)

    doc = reopen(doc)
    run = doc.paragraphs[1].runs[0]
    additions = apply(doc, [request(run)])
    additions.append(doc.add_comment(run, "scalar still works", "Author", "A"))
    normalize_dates(additions)
    second_save = members(doc)
    assert second_save == members(reopen(doc))
    return first_save, second_save


@pytest.mark.parametrize(
    "existing",
    [
        [],
        [9, 4, 38],
        [MAX_ID - 1, 0, 2],
        [0, MAX_ID],
        [MAX_ID + 32, 1, 3],
    ],
)
def test_member_parity_before_and_after_reopening(existing):
    expected = exercise(scalar, existing)
    assert exercise(add_comments, existing) == expected
    assert exercise(lambda d, rows: add_comments(d, rows, chunk_size=2), existing) == expected


@pytest.mark.parametrize("case", [0, 9, 117, 213, 901, 28517])
def test_randomized_ranges_and_chunk_boundaries(case):
    rng = Random(case)
    source = Document()
    existing = rng.sample(range(48), 10)
    if case % 2:
        existing.append(MAX_ID - rng.randrange(3))
    rng.shuffle(existing)
    seed(source, existing)
    for i in range(12):
        p = source.add_paragraph()
        for j in range(5):
            r = p.add_run(f"Clause {i}.{j} – Ω ")
            r.bold = rng.choice((True, False, None))
    raw = blob(source)
    specifications = []
    for i in range(31):
        a, b = sorted((rng.randrange(60), rng.randrange(60)))
        if rng.random() < 0.4:
            b = a
        text = rng.choice(["", " \n\t\n ", "法律", "é", "e\u0301", "\r\n", "\U0001f680", str(i)])
        specifications.append((a, b, text, rng.choice((None, "", "A"))))

    def run(size):
        document = Document(BytesIO(raw))
        runs = [run for p in document.paragraphs for run in p.runs]
        rows = [
            (runs[a] if a == b else [runs[a], runs[b]], text, "Author", initials)
            for a, b, text, initials in specifications
        ]
        if size == "scalar":
            comments = scalar(document, rows)
        else:
            comments = add_comments(document, rows, chunk_size=size)
        normalize_dates(comments)
        return members(document), [(c.comment_id, c.text, c.initials) for c in comments]

    expected = run("scalar")
    for size in (None, 1, 3, 31, 64):
        assert run(size) == expected, (case, size)


def test_nonstandard_existing_part_location_and_prior_dates():
    from docx.opc.packuri import PackURI

    doc = Document()
    original = doc.add_comment(anchor(doc), "preserve me", "Author", None)
    normalize_dates([original])
    original._comment_elm.date = original.timestamp.replace(year=2018)
    doc.part.part_related_by(RT.COMMENTS).partname = PackURI("/word/annotations/existing.xml")
    raw = blob(doc)
    expected, actual = (Document(BytesIO(raw)) for _ in range(2))
    for document, operation in ((expected, scalar), (actual, add_comments)):
        run = document.paragraphs[0].runs[0]
        comments = operation(document, [request(run), request(run, "follow-up")])
        normalize_dates(comments)
        assert document.comments.get(0).timestamp.year == 2018
        assert comments[0].comment_id == 1
    assert members(expected) == members(actual)
    assert len(reopen(actual).comments) == 3
