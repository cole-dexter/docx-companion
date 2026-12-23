"""Opt-in operations for the official python-docx 1.2.0 distribution."""

from ._batch import add_comments
from ._paragraphs import add_paragraphs
from ._tables import add_table, set_cells

__all__ = ["add_comments", "add_paragraphs", "add_table", "set_cells"]
