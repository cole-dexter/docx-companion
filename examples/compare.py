"""Compare two builders on generated data. Run from an installed environment."""

import argparse
import sys
from importlib.metadata import version
from io import BytesIO
from platform import python_version
from statistics import median
from time import perf_counter
from zipfile import ZipFile

from docx import Document

from docx_companion import add_paragraphs, add_table


def positive_int(value):
    number = int(value)
    if number < 1:
        raise argparse.ArgumentTypeError("expected a positive integer")
    return number


def inputs(size):
    lines = [f"Review item {i} & confirm the amount." for i in range(1, size + 1)]
    rows = [[f"R{i}", "Finance", "Pending"] for i in range(1, size + 1)]
    return lines, rows


def build(batch, lines, rows):
    start = perf_counter()
    document = Document()
    if batch:
        add_paragraphs(document, lines, style="List Bullet")
        add_table(document, rows, style="Table Grid")
    else:
        # Resolve the style once and fetch each row's cells once.
        style = document.styles["List Bullet"]
        for line in lines:
            document.add_paragraph(line, style)
        table = document.add_table(len(rows), len(rows[0]), "Table Grid")
        for row, values in zip(table.rows, rows):
            for cell, value in zip(row.cells, values):
                cell.text = value
    output = BytesIO()
    document.save(output)
    return (perf_counter() - start) * 1000, output


def check_members(stock, batch):
    """Compare decompressed bytes outside the timer. Reject duplicate names."""
    with ZipFile(stock) as left, ZipFile(batch) as right:
        names = left.namelist()
        if len(set(names)) != len(names) or sorted(names) != sorted(right.namelist()):
            raise ValueError("Saved documents have duplicate or different ZIP member names")
        if any(left.read(name) != right.read(name) for name in names):
            raise ValueError("Saved document member contents differ")


def pair(lines, rows, batch_first):
    order = (True, False) if batch_first else (False, True)
    results = {batch: build(batch, lines, rows) for batch in order}
    stock_ms, stock = results[False]
    batch_ms, batch = results[True]
    check_members(stock, batch)
    return stock_ms, batch_ms


def compare(size, rounds):
    lines, rows = inputs(size)
    timings = [pair(lines, rows, batch_first=i % 2 == 1) for i in range(rounds)]
    stock, batch = zip(*timings)
    ratio = median(a / b for a, b in timings)
    return (
        f"paragraphs={len(lines)} rows={len(rows)} columns={len(rows[0])} rounds={rounds} "
        f"stock_ms={median(stock):.2f} batch_ms={median(batch):.2f} "
        f"stock/batch={ratio:.2f}x members=identical"
    )


def main():
    parser = argparse.ArgumentParser(
        description="Compare document creation and saving in memory using generated data.",
        epilog="Times and paired ratios are medians. A ratio above 1 favors batching.",
    )
    parser.add_argument(
        "--rows",
        type=positive_int,
        nargs="+",
        default=[1, 200],
        metavar="N",
        help="one or more table sizes, each with as many paragraphs (default 1 200)",
    )
    parser.add_argument(
        "--rounds", type=positive_int, default=6, metavar="N", help="pairs per size (default 6)"
    )
    args = parser.parse_args()
    if max(args.rows) > 32767:
        parser.error("--rows cannot exceed 32767")

    # Warm up both builders once. Check this pair too, but omit it from the medians.
    pair(*inputs(2), batch_first=False)
    results = [compare(size, args.rounds) for size in args.rows]
    packages = ("python-docx", "docx-companion", "lxml")
    versions = " ".join(f"{name}={version(name).split('+')[0]}" for name in packages)
    print(f"Python={python_version()} OS={sys.platform} {versions}")
    print("Generated DOCX | create through save | median times and paired stock/batch ratios")
    print(*results, sep="\n")


if __name__ == "__main__":
    main()
