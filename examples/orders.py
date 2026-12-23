"""Turn a rectangular CSV with a header row into an editable Word report."""

import argparse
import csv
from io import StringIO
from pathlib import Path

from docx import Document

from docx_companion import add_paragraphs, add_table

SAMPLE = """Order,Region,Status
A104,North,Packing
A105,West,"Dispatched, awaiting receipt"
A106,South,Awaiting payment
"""


def report(source):
    rows = list(csv.reader(source, strict=True))
    if len(rows) < 2 or not rows[0]:
        raise ValueError("Expected a header and at least one record")
    document = Document()
    add_paragraphs(
        document,
        [("Order report", "Heading 1"), f"{len(rows) - 1:,} orders in this export."],
    )
    table = add_table(document, rows, style="Table Grid")
    for cell in table.rows[0].cells:
        for run in cell.paragraphs[0].runs:
            run.bold = True
    return document


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv_path", type=Path, nargs="?", help="UTF-8 CSV (default: sample data)")
    parser.add_argument("--output", type=Path, default=Path("order-report.docx"))
    args = parser.parse_args()
    try:
        if args.csv_path:
            with args.csv_path.open(encoding="utf-8-sig", newline="") as source:
                document = report(source)
        else:
            document = report(StringIO(SAMPLE))
        with args.output.open("xb") as target:
            document.save(target)
    except (OSError, ValueError, csv.Error) as error:
        parser.error(str(error))
    print(f"Saved {args.output}")


if __name__ == "__main__":
    main()
