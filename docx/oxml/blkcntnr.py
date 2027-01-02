# encoding: utf-8

"""
The base of the custom element classes that contain block-level elements.
"""

from .xmlchemy import BaseOxmlElement, ZeroOrMore


class CT_BlockContainer(BaseOxmlElement):
    """
    An element that contains paragraphs, tables and content controls, such as
    ``<w:body>``, ``<w:tc>`` or ``<w:footnote>``. Each is added at the end,
    but the ``<w:sectPr>`` of a ``<w:body>`` stays last.
    """
    p = ZeroOrMore('w:p', successors=('w:sectPr',))
    tbl = ZeroOrMore('w:tbl', successors=('w:sectPr',))
    sdt = ZeroOrMore('w:sdt', successors=('w:sectPr',))
    bookmarkStart = ZeroOrMore('w:bookmarkStart', successors=('w:sectPr',))
    bookmarkEnd = ZeroOrMore('w:bookmarkEnd', successors=('w:sectPr',))
