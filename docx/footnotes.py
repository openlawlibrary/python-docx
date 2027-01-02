# encoding: utf-8

"""
Footnotes-related proxy types.
"""

from .notes import Note, Notes


class Footnote(Note):
    """
    Proxy object wrapping ``<w:footnote>`` element.
    """


class Footnotes(Notes):
    """
    Proxy object wrapping ``<w:footnotes>`` element.
    """
    _note_cls = Footnote
    _kind = 'footnote'
