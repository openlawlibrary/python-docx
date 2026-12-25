# encoding: utf-8

"""
Endnotes-related proxy types.
"""

from .notes import Note, Notes


class Endnote(Note):
    """
    Proxy object wrapping ``<w:endnote>`` element.
    """


class Endnotes(Notes):
    """
    Proxy object wrapping ``<w:endnotes>`` element.
    """
    _note_cls = Endnote

    @property
    def _reference_marks(self):
        return self._document.endnote_reference_marks
