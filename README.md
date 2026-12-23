# docx-companion for python-docx

Build a report from a list of paragraphs or a grid of values, then keep working with the same [python-docx](https://python-docx.readthedocs.io/) document. The batch builders return ordinary editable paragraphs and tables. You can also update simple cells and attach review comments in batches.

**Developer preview · 0.3.0rc1** · [Release and checksums](https://github.com/cole-dexter/docx-companion/releases/tag/v0.3.0rc1) · [MIT license](LICENSE)

## Install the preview

Use Python 3.9 or later in a fresh virtual environment. The GitHub release includes a pure Python wheel.

```sh
python -m pip install "https://github.com/cole-dexter/docx-companion/releases/download/v0.3.0rc1/docx_companion-0.3.0rc1-py3-none-any.whl"
python -m pip check
```

The package pins **official python-docx 1.2.0** because it uses that version’s internal XML interfaces. It leaves the host package and its methods in place. Avoid installing distributions that compete for the same `docx` or `docx_companion` import path.

## Create a report

```python
from docx import Document
from docx_companion import add_paragraphs, add_table

doc = Document()
heading, intro = add_paragraphs(doc, [
    ("Open orders", "Heading 1"),
    "Two shipments need a delivery date.",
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

## When to use it

Try the batch builders if you already know the text of hundreds of styled paragraphs or cells. The paragraph builder resolves each distinct style once per call. The table builder constructs a detached grid and attaches it in one step. Both return ordinary editable objects. The tradeoff is memory for staging and a restricted set of inputs.

For small documents, an occasional comment, a few scattered edits or richly formatted tables, start with stock python-docx. Cache style objects, iterate `table.rows` and reuse each row’s `cells`. Avoid repeatedly indexing `table.cell(r, c)` in a large loop. Measure complete saves on representative copies. Opening, compression and other work can dominate the time saved.

From a source checkout, run `python -m pip install .` and then `python examples/compare.py`. The example times a small case and a report using generated data, including document creation and saving. It checks every uncompressed ZIP member against an optimized stock implementation. A ratio over one favors batching. This is a local smoke test. Repeat on your own inputs before adding a dependency.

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

## API and limits

* Use ordinary built-in lists, tuples, plain strings and stock proxies. Own the document exclusively during each call. Concurrent or reentrant edits are unsupported. Each operation stages its work and rolls back its own inserted or replaced elements on an insertion error, assuming cleanup can finish. Calls are separate transactions. Saving, resource exhaustion, process failure and further interruptions during cleanup fall outside that guarantee.
* `add_paragraphs(document, paragraphs, *, style=None)` appends main-story paragraphs in order and returns live Paragraph objects. A string inherits the supplied style name. A two-tuple of text and style name overrides it. Use None inside a tuple to omit explicit styling. A named style requires a styles part. Empty text creates an empty paragraph. Tabs and each CR or LF have stock semantics. Apply more formatting through returned objects.
* `add_table(document, rows, *, style=None)` takes a nonempty rectangular list of lists of strings. It uses stock column sizing and returns a live Table. Use a style name or ordinary table style from the host document. At most 63 columns and 32,767 rows. Values are plain text. All rows are materialized in memory.
* `set_cells(table, updates)` accepts distinct zero-based (row, column, text) tuples and returns None. It requires an attached, regular top-level body table without merged or skipped cells. A target must hold a single plain paragraph. Markup such as Word revision attributes, styling, comments and nested structures can cause rejection. It rejects edits inside comment ranges and tables containing conditional AlternateContent markup. Reacquire paragraph and run proxies in updated cells. For sparse edits, compare with stock row access on your document.
* `add_comments(document, requests, *, chunk_size=None)` takes four-tuples of (anchor, text, author, initials). Initials can be None. Anchors are a run or two run endpoints in a list in main-body order. Detached, reversed, foreign, reference and text-box anchors are rejected. Attached runs in table cells and hyperlinks are allowed. Return values are live Comment objects. The call validates IDs and body markers, reads current state once, and allocates IDs with gap handling at the signed 32-bit limit. Use a positive integer to limit entries staged together without splitting the rollback boundary. The request and result lists still scale with the batch.
* The annotation helper creates ordinary comments. It does not implement threaded replies, resolved states or tracked changes. Use stock for isolated edits. Test in your target editor on copies before integration.

## Boundaries and recovery

Use trusted, well-formed inputs. The helpers assume ordinary main-story WordprocessingML. They do not validate arbitrary OPC packages, sanitize documents, evaluate fields or preserve every unsupported extension. Avoid tracked revisions, text boxes, content controls and round-trips of externally edited or signed documents unless you have a separate validation process. Desktop Microsoft Word behavior has not been verified. Check your target application before deploying.

Wrong container or scalar types raise `TypeError`. Invalid ranges, duplicate coordinates and unsupported layouts generally raise `ValueError`. Coordinates outside the grid raise `IndexError`. Host errors such as `KeyError` for a missing style propagate. Narrow the input or handle the case explicitly. Never fall back to blindly overwriting a rejected rich cell. Keep the original file separate, save to a new path and reopen before replacing it.

## Feedback

[Report an issue](https://github.com/cole-dexter/docx-companion/issues) with a small example made from synthetic data, the expected result and your Python, python-docx and lxml versions. Keep confidential documents and personal details out of public reports.

See [development and validation](CONTRIBUTING.md) and [changes](CHANGELOG.md). This independent project uses the MIT license. See [LICENSE](LICENSE) and [the python-docx notice](LICENSE.upstream).
