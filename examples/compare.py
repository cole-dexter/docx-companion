"""Local smoke comparison on generated text. Run from an installed environment."""

from io import BytesIO
from statistics import median
from time import perf_counter
from zipfile import ZipFile

from docx import Document

from docx_companion import add_paragraphs, add_table


def build(batch, lines, rows):
    start = perf_counter()
    document = Document()
    if batch:
        add_paragraphs(document, lines, style="List Bullet")
        add_table(document, rows, style="Table Grid")
    else:
        style = document.styles["List Bullet"]
        for line in lines:
            document.add_paragraph(line, style)
        table = document.add_table(len(rows), len(rows[0]), "Table Grid")
        for row, values in zip(table.rows, rows):
            for cell, value in zip(row.cells, values):
                cell.text = value
    output = BytesIO()
    document.save(output)
    duration = perf_counter() - start
    with ZipFile(output) as archive:
        contents = {name: archive.read(name) for name in archive.namelist()}
    return duration, contents


if __name__ == "__main__":
    for size in (1, 200):
        rows = [[f"R{i}", "Finance", "Pending"] for i in range(size)]
        lines = [f"Review item {i} & check the amount." for i in range(size)]
        ratios = []
        for index in range(6):
            results = {
                batch: build(batch, lines, rows)
                for batch in ((True, False) if index % 2 else (False, True))
            }
            if results[False][1] != results[True][1]:
                raise ValueError("Saved document members differ")
            ratios.append(results[False][0] / results[True][0])
        print(f"{size} paragraphs and rows, median stock/batch time {median(ratios):.2f}x")
