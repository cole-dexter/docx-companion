# docx-companion for python-docx

[![Tests](https://github.com/cole-dexter/docx-companion/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/cole-dexter/docx-companion/actions/workflows/tests.yml) · [PyPI · 0.3.0rc2](https://pypi.org/project/docx-companion/0.3.0rc2/) · [Examples](https://github.com/cole-dexter/docx-companion/tree/main/examples) · [MIT license](https://github.com/cole-dexter/docx-companion/blob/main/LICENSE)

Build styled paragraphs and tables in batches, then keep editing the same [python-docx](https://python-docx.readthedocs.io/) document. Pass in a list of paragraphs or a grid of values and get ordinary paragraph and table objects back. You can also update simple cells and add review comments in batches.

**Developer preview.** [Share a quick result](https://github.com/cole-dexter/docx-companion/issues/new?template=feedback.yml) or [report a problem](https://github.com/cole-dexter/docx-companion/issues/new/choose). One sentence about your workload is enough. Please leave out real documents and private data.

## Install the preview

Use Python 3.9 or later in a fresh virtual environment. This preview uses the standard python-docx document model. Its API can change before the stable release.

```sh
python -m pip install "docx-companion==0.3.0rc2"
python -m pip check
```

To try a source checkout, run `python -m pip install .` from its root instead.

The package pins **official python-docx 1.2.0** because it uses that version’s internal XML interfaces. It leaves the host package and its methods in place. Avoid installing distributions that compete for the same `docx` or `docx_companion` import path.

## Create a report

Run this in a scratch directory. It writes `orders.docx` and replaces an existing file of the same name.

```python
from docx import Document
from docx_companion import add_paragraphs, add_table

doc = Document()
heading, intro = add_paragraphs(doc, [
    ("Open orders", "Heading 1"),
    "Two shipments are ready for review.",
])
table = add_table(doc, [
    ["Order", "Region", "Status"],
    ["A104", "North", "Packing"],
    ["A105", "West", "Dispatched"],
], style="Table Grid")

# Continue with regular python-docx calls.
intro.runs[0].italic = True
table.rows[0].cells[0].paragraphs[0].runs[0].bold = True
doc.save("orders.docx")
```

**Have desktop Word?** Open `orders.docx` and check for an italic introduction and a bold header row. Edit a cell, save and reopen. [Tell us how it went](https://github.com/cole-dexter/docx-companion/issues/new?template=feedback.yml) with your Word version, even if everything worked. If Word asks to repair the file, [report the steps](https://github.com/cole-dexter/docx-companion/issues/new?template=compatibility.yml).

## When to use it

Try the batch builders if you already know the text of hundreds of styled paragraphs or cells. The paragraph builder resolves each distinct style once per call. The table builder constructs a detached grid and attaches it in one step. Both return ordinary editable objects. The tradeoff is memory for staging and a restricted set of inputs.

For small documents, an occasional comment, a few scattered edits or richly formatted tables, start with stock python-docx. Cache style objects, iterate `table.rows` and reuse each row’s `cells`. Avoid repeatedly indexing `table.cell(r, c)` in a large loop. Measure complete saves on representative copies. Opening, compression and other work can dominate the time saved.

## Try it on your workload

From a [source checkout](https://github.com/cole-dexter/docx-companion) with the package installed, run these examples locally.

```sh
python examples/orders.py
python examples/compare.py --rows 1 200 1000 --rounds 6
```

[The CSV example](https://github.com/cole-dexter/docx-companion/blob/main/examples/orders.py) builds `order-report.docx` with sample data. To use your own rectangular UTF-8 CSV, run `python examples/orders.py orders.csv --output my-report.docx`. Include a header row. Existing output files are protected against overwriting.

[The comparison script](https://github.com/cole-dexter/docx-companion/blob/main/examples/compare.py) generates one paragraph per row and three cells per row. It compares against cached styles and row-wise cell access in stock python-docx. Each run includes creation and saving to memory. The script checks every uncompressed document member before reporting median times. A paired stock/batch ratio above 1 favors batching. It sends no data anywhere.

## Update cells and add comments

```python
from docx import Document
from docx_companion import add_paragraphs, add_table, set_cells, add_comments

doc = Document()
title, summary = add_paragraphs(doc, [
    ("Contract review", "Heading 1"),
    "Resolve the open questions before signing.",
])
table = add_table(doc, [
    ["Task", "Owner", "Due"],
    ["Confirm insurance", "Unassigned", "Friday"],
    ["Check renewal", "Legal", "Monday"],
], style="Table Grid")
set_cells(table, [(1, 1, "Procurement"), (2, 2, "Tuesday")])
owner = table.rows[1].cells[1].paragraphs[0].runs[0]
notes = add_comments(doc, [
    (summary.runs[0], "Flag any remaining exceptions.", "Editor", "E"),
    (owner, "Confirm the responsible team.", "Counsel", None),
], chunk_size=128)
notes[0].add_paragraph("Follow up at the next meeting.")
doc.save("review.docx")
```

### Preserve the time of an imported comment (unreleased)

The development branch accepts a fifth item in each comment request. This example needs a source installation of that branch. The PyPI preview `0.3.0rc2` accepts four items only.

```python
from datetime import datetime, timedelta, timezone
from docx import Document
from docx_companion import add_comments

doc = Document()
run = doc.add_paragraph("Payment terms").runs[0]
when = datetime(2024, 3, 1, 0, 15, tzinfo=timezone(timedelta(hours=8)))
imported, current = add_comments(doc, [
    (run, "Check the date.", "Alex", "A", when),
    (run, "Confirmed.", "Lee", None),
])
assert imported.timestamp == datetime(2024, 2, 29, 16, 15, tzinfo=timezone.utc)
```

Pass a timezone-aware `datetime.datetime` to record the original instant. The companion converts it to UTC and discards fractional seconds and the original offset. Word chooses the display timezone. Omitting the fifth item or passing `None` uses the current UTC time separately for each comment.

All explicit timestamps are checked before the first chunk is staged. A missing UTC offset or a result outside the representable UTC range raises `ValueError`. Use a plain datetime object. Strings, dates and datetime subclasses raise `TypeError`. The stock `Document.add_comment` and `Comments.add_comment` methods are unchanged.

## API and limits

* Use ordinary built-in lists, tuples, plain strings and stock proxies. Own the document exclusively during each call. Concurrent or reentrant edits are unsupported. Each operation stages its work and rolls back its own inserted or replaced elements on an insertion error, assuming cleanup can finish. Calls are separate transactions. Saving, resource exhaustion, process failure and further interruptions during cleanup fall outside that guarantee.
* `add_paragraphs(document, paragraphs, *, style=None)` appends main-story paragraphs in order and returns live Paragraph objects. A string inherits the supplied style name. A two-tuple of text and style name overrides it. Use None inside a tuple to omit explicit styling. A named style requires a styles part. Empty text creates an empty paragraph. Tabs and each CR or LF have stock semantics. Apply more formatting through returned objects.
* `add_table(document, rows, *, style=None)` takes a nonempty rectangular list of lists of strings. It uses stock column sizing and returns a live Table. Use a style name or ordinary table style from the host document. At most 63 columns and 32,767 rows. Values are plain text. All rows are materialized in memory.
* `set_cells(table, updates)` accepts distinct zero-based (row, column, text) tuples and returns None. It requires an attached, regular top-level body table without merged or skipped cells. A target must hold a single plain paragraph. Markup such as Word revision attributes, styling, comments and nested structures can cause rejection. It rejects edits inside comment ranges and tables containing conditional AlternateContent markup. Reacquire paragraph and run proxies in updated cells. For sparse edits, compare with stock row access on your document.
* `add_comments(document, requests, *, chunk_size=None)` takes `(anchor, text, author, initials)` tuples. The development branch also accepts an optional fifth timestamp as described above. Initials can be None. Anchors are a run or two run endpoints in a list in main-body order. Detached, reversed, foreign, reference and text-box anchors are rejected. Attached runs in table cells and hyperlinks are allowed. Return values are live Comment objects. The call validates IDs and body markers, reads current state once, and allocates IDs with gap handling at the signed 32-bit limit. Use a positive integer to limit entries staged together without splitting the rollback boundary. The request and result lists still scale with the batch.
* The annotation helper creates ordinary comments. It does not implement threaded replies, resolved states or tracked changes. Use stock for isolated edits. Test in your target editor on copies before integration.

## Boundaries and recovery

Use trusted, well-formed inputs. The helpers assume ordinary main-story WordprocessingML. They do not validate arbitrary OPC packages, sanitize documents, evaluate fields or preserve every unsupported extension. Avoid tracked revisions, text boxes, content controls and round-trips of externally edited or signed documents unless you have a separate validation process. Desktop Microsoft Word behavior has not been verified. Check your target application before deploying.

Wrong container or scalar types raise `TypeError`. Invalid ranges, duplicate coordinates and unsupported layouts generally raise `ValueError`. Coordinates outside the grid raise `IndexError`. Host errors such as `KeyError` for a missing style propagate. Narrow the input or handle the case explicitly. Never fall back to blindly overwriting a rejected rich cell. Keep the original file separate, save to a new path and reopen before replacing it.

## Share your experience

[Tell us about your use case](https://github.com/cole-dexter/docx-companion/issues/new?template=feedback.yml) or what would prevent you from using this in production. [Share a timing result](https://github.com/cole-dexter/docx-companion/issues/new?template=performance.yml), [report a compatibility problem](https://github.com/cole-dexter/docx-companion/issues/new?template=compatibility.yml) or [request a feature](https://github.com/cole-dexter/docx-companion/issues/new?template=feature.yml).

Slower cases and rejected inputs are especially useful. If you use desktop Word, include whether the file opened, saved and reopened without repair prompts. Use synthetic examples. Keep confidential files and personal details out of public reports.

See [development and validation](https://github.com/cole-dexter/docx-companion/blob/main/CONTRIBUTING.md) and [changes](https://github.com/cole-dexter/docx-companion/blob/main/CHANGELOG.md). This independent project uses the MIT license. See [LICENSE](https://github.com/cole-dexter/docx-companion/blob/main/LICENSE) and [the python-docx notice](https://github.com/cole-dexter/docx-companion/blob/main/LICENSE.upstream).
