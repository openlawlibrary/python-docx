# encoding: utf-8

"""
Custom element classes related to footnotes and endnotes.
"""

from .blkcntnr import CT_BlockContainer
from .simpletypes import ST_DecimalNumber, ST_String
from .xmlchemy import (
    BaseOxmlElement, OptionalAttribute, RequiredAttribute, ZeroOrMore
)


class CT_Notes(BaseOxmlElement):
    """
    What ``<w:footnotes>`` and ``<w:endnotes>`` have in common. A subclass
    declares `note`, its child element.
    """

    def add_note(self, id):
        """
        Return a new note with the id *id*, added after the others.
        """
        note = self._add_note()
        note.id = id
        return note

    def get_by_id(self, id):
        """
        The first note with the id *id*, or |None|.
        """
        found = self.xpath('*[@w:id=$id]', id=str(id))
        return found[0] if found else None


class CT_Footnotes(CT_Notes):
    """
    ``<w:footnotes>``, the root element of the footnotes part.
    """
    note = ZeroOrMore('w:footnote')


class CT_Endnotes(CT_Notes):
    """
    ``<w:endnotes>``, the root element of the endnotes part.
    """
    note = ZeroOrMore('w:endnote')


class CT_FtnEdn(CT_BlockContainer):
    """
    ``<w:footnote>`` or ``<w:endnote>``, a note or a separator.
    """
    id = RequiredAttribute('w:id', ST_DecimalNumber)
    type = OptionalAttribute('w:type', ST_String)

    @property
    def is_separator(self):
        """
        True for the line that separates the notes from the text, and for
        the text that says that a note goes on.
        """
        return self.type not in (None, 'normal')
