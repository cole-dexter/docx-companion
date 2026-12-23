"""Batch construction of main-story paragraphs on stock python-docx."""

from __future__ import annotations

import re
from copy import deepcopy
from typing import Optional, Union, cast

import docx
from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.document import CT_Body
from docx.oxml.ns import qn
from docx.oxml.parser import OxmlElement
from docx.oxml.text.paragraph import CT_P
from docx.oxml.text.run import CT_R, CT_Text
from docx.text.paragraph import Paragraph

_Item = Union[str, tuple[str, Optional[str]]]
_BREAKS = re.compile(r"([\t\r\n])")
_SPACE = qn("xml:space")


def _attach(body, section, paragraph):
    if section is None:
        body.append(paragraph)
    else:
        section.addprevious(paragraph)


def _content(p: CT_P, text: str) -> None:
    if not text:
        p.remove(p[-1])
        return
    run = cast(CT_R, p[-1])
    if "\r" not in text and "\n" not in text and "\t" not in text:
        node = cast(CT_Text, run[0])
        node.text = text
        if text[0].isspace() or text[-1].isspace():
            node.set(_SPACE, "preserve")
        return
    run.remove(run[0])
    for token in _BREAKS.split(text):
        if token == "\t":
            run.add_tab()
        elif token in ("\r", "\n"):
            run.add_br()
        elif token:
            run.add_t(token)


def add_paragraphs(
    document: Document, paragraphs: list[_Item], *, style: Optional[str] = None
) -> list[Paragraph]:
    """Append text or (text, style name) pairs. Return ordinary editable paragraphs.

    A bare string inherits the keyword style. A pair selects its own style, including
    None for no explicit style. The document and list must be exclusively owned.
    """
    if docx.__version__ != "1.2.0":
        raise RuntimeError("docx_companion requires the official python-docx 1.2.0")
    if type(document) is not Document or type(paragraphs) is not list:
        raise TypeError("expected a Document and a built-in list")
    if style is not None and type(style) is not str:
        raise TypeError("style must be a paragraph style name or None")
    if not paragraphs:
        return []
    parent = document._body
    body = cast(CT_Body, parent._element)
    section = body.sectPr
    templates: dict[Optional[str], CT_P] = {}
    result: list[Paragraph] = []
    for item in paragraphs:
        if type(item) is str:
            text, name = item, style
        elif type(item) is tuple and len(item) == 2:
            text, name = item
        else:
            raise TypeError("expected a string or a (text, style) tuple")
        if type(text) is not str or (name is not None and type(name) is not str):
            raise TypeError("expected plain strings or None for style")
        if name not in templates:
            p = cast(CT_P, OxmlElement("w:p"))
            if name is not None:
                # Avoid creating a styles relationship as a side effect of a failed lookup.
                try:
                    document.part.part_related_by(RT.STYLES)
                except KeyError:
                    raise ValueError("named styles require an existing styles part") from None
                Paragraph(p, parent).style = name
            p.add_r().add_t("x")
            templates[name] = p
        new = deepcopy(templates[name])
        _content(new, text)
        result.append(Paragraph(new, parent))
    try:
        for paragraph in result:
            _attach(body, section, paragraph._p)
    except BaseException:
        for paragraph in reversed(result):
            if paragraph._p.getparent() is body:
                body.remove(paragraph._p)  # type: ignore[arg-type]  # heterogeneous XML children
        raise
    return result
