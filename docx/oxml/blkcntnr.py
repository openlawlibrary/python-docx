# encoding: utf-8

"""
The base of the custom element classes that contain block-level elements.
"""

from .ns import qn
from .xmlchemy import BaseOxmlElement, ZeroOrMore

#: The elements that can be around a row, a cell or a block of a table without
#: a change to its place in the table.
WRAPPERS = (qn('w:sdt'), qn('w:sdtContent'), qn('w:customXml'))


def children_in_wrappers(element, tag):
    """
    Return the children of *element* with the *tag*, and those that a content
    control or custom XML is around, in document order.
    """
    children = []
    for child in element.iterchildren(tag, *WRAPPERS):
        if child.tag == tag:
            children.append(child)
        else:
            children.extend(children_in_wrappers(child, tag))
    return children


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
