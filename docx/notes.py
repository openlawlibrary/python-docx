# encoding: utf-8

"""
What the footnotes and the endnotes of a document have in common.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

from itertools import count

from .oxml.notes import iter_note_references
from .blkcntnr import BlockItemContainer
from .shared import Parented

#: The largest id that a note can have.
_MAX_ID = 2 ** 31 - 1


class Notes(Parented):
    """
    The footnotes or the endnotes of a document.

    A note is part of the document only if the text refers to it. Word can
    leave a deleted note in the part, so the notes come from the references.
    The part also has the separators, which are not notes.
    """

    #: "footnote" or "endnote".
    _kind = None

    #: The class of each note.
    _note_cls = None

    def __init__(self, element, parent):
        super(Notes, self).__init__(parent)
        self._element = element

    def __getitem__(self, reference_id):
        """
        The note with the id *reference_id*, the ``w:id`` of its reference.
        Raises |IndexError| if there is none.
        """
        note = self._element.get_by_id(reference_id)
        if note is None:
            raise IndexError
        return self._note_cls(note, self)

    def __iter__(self):
        """
        Generate the notes that the text refers to, in the order of their
        references.
        """
        notes = {}
        for note in self._element.note_lst:
            notes.setdefault(note.id, note)
        document = self._document
        references = iter_note_references(
            document.element.body, document.settings.element, self._kind)
        for reference_id in dict.fromkeys(ref.id for ref, _, _ in references):
            if reference_id in notes:
                yield self._note_cls(notes[reference_id], self)

    def __reversed__(self):
        return reversed(list(self))

    def __len__(self):
        return sum(1 for _ in self)

    @property
    def _document(self):
        return self.part.package.main_document_part.document

    def add_note(self, reference):
        """
        Return a new note for *reference*, a reference element without an id.
        The ids stay in the order of the references.
        """
        references = list(self._document.element.body.iter(reference.tag))
        used_ids = {note.id for note in self._element.note_lst}
        used_ids.update(ref.id for ref in references if ref is not reference)
        last_id = max(used_ids | {0})
        # a document can have the largest id that is allowed
        has_next = last_id < _MAX_ID
        reference.id = last_id + 1 if has_next else next(
            id_ for id_ in count(1) if id_ not in used_ids)
        note = self._element.add_note(reference.id)
        if reference in references[:-1] or not has_next:
            self._number_in_order(references)
        return self._note_cls(note, self)

    def _number_in_order(self, references):
        """
        Give the notes new ids: 1 for the first of *references*, and so on,
        then the notes without a reference. A separator keeps its id, which
        ``w:settings`` refers to.
        """
        separators = {n.id for n in self._element.note_lst if n.is_separator}
        notes = [n for n in self._element.note_lst if not n.is_separator]
        old_ids = [element.id for element in references + notes]
        free_ids = (id_ for id_ in count(1) if id_ not in separators)
        new_ids = {}
        for old_id in old_ids:
            if old_id not in new_ids:
                new_ids[old_id] = next(free_ids)
        for element in notes + references:
            element.id = new_ids[element.id]


class Note(BlockItemContainer):
    """
    A footnote or an endnote.
    """
    def __init__(self, element, parent):
        super(Note, self).__init__(element, parent)
        self._element = element

    def __eq__(self, other):
        if isinstance(other, Note):
            return self._element is other._element
        return False

    def __ne__(self, other):
        return not self == other

    @property
    def id(self):
        return self._element.id
