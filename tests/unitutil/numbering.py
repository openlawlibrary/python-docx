# encoding: utf-8

"""
Utility functions for tests that add a list definition to a document.
"""

from __future__ import absolute_import, print_function, unicode_literals

from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def add_abstractNum(numbering, abstractNum):
    """
    Add the ``w:abstractNum`` element *abstractNum* to *numbering*, so that
    the document is valid and Word opens it: it goes before every ``w:num``,
    and it gets a ``w:nsid`` of its own, because Word merges the definitions
    that have none, and a ``w:multiLevelType`` if it has none.
    """
    if abstractNum.find(qn('w:multiLevelType')) is None:
        multiLevelType = OxmlElement('w:multiLevelType')
        multiLevelType.set(qn('w:val'), 'multilevel')
        abstractNum.insert(0, multiLevelType)
    nsid = OxmlElement('w:nsid')
    nsid.set(qn('w:val'), '%08X' % (0x10000000 + abstractNum.abstractNumId))
    abstractNum.insert(0, nsid)
    numbering._insert_abstractNum(abstractNum)
