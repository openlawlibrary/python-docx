# encoding: utf-8

"""
The reference marks that Word shows for footnotes and endnotes.

A note has an id, not a number. Word calculates the mark of each reference
from the order of the references in the body and from the note properties
(ECMA-376 part 1, 17.11): the number format, the start number, and when the
numbers restart. The properties of the document (``w:settings``) apply,
unless the section of the reference (``w:sectPr``) sets its own.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

from .ns import qn
from .numbering import format_number
from .shared import DELETED

#: Word's defaults: footnotes 1, 2, 3; endnotes i, ii, iii.
DEFAULT_NOTE_PROPERTIES = {
    'footnote': {'numFmt': 'decimal', 'numStart': 1, 'numRestart': 'continuous'},
    'endnote': {'numFmt': 'lowerRoman', 'numStart': 1, 'numRestart': 'continuous'},
}

#: Word does not show a note reference that is in a text box, and does not
#: count it.
TEXT_BOX = qn('w:txbxContent')

def note_properties(notePr, inherited):
    """
    Return the numbering properties of a ``<w:footnotePr>`` or
    ``<w:endnotePr>`` element, with the *inherited* value for each property
    that the element does not set.
    """
    properties = dict(inherited)
    if notePr is not None:
        if notePr.numFmt is not None:
            properties['numFmt'] = notePr.numFmt.val
        elif notePr.find('{*}AlternateContent') is not None:
            # Word writes a custom format, like 001, in it
            properties['numFmt'] = 'custom'
        if notePr.numStart is not None:
            properties['numStart'] = notePr.numStart.val
        if notePr.numRestart is not None:
            properties['numRestart'] = notePr.numRestart.val
    return properties


def custom_mark(reference):
    """
    Return the mark of a reference with ``w:customMarkFollows``: the text
    after the reference in its run, or else the text of the next run. The
    mark can be a symbol (``w:sym``).
    """
    def text_of(elements):
        return ''.join(
            el.readSymbol if el.tag == qn('w:sym') else el.text or ''
            for el in elements)

    tags = qn('w:t'), qn('w:sym')
    text = text_of(reference.itersiblings(*tags))
    if not text:
        run = next(reference.getparent().itersiblings(qn('w:r')), None)
        text = text_of(run.iter(*tags)) if run is not None else ''
    return text


def note_reference_marks(body, settings, kind):
    """
    Return ``{note id: mark}`` for the note references of *kind*, "footnote"
    or "endnote", in *body*, in their order. *settings* is the
    ``<w:settings>`` element, or |None|. Raise ``NotImplementedError`` for a
    number format that is not known.
    """
    return {
        reference.id: (
            custom_mark(reference) if number is None
            else format_number(number, number_format))
        for reference, number, number_format in iter_note_references(
            body, settings, kind)}


def iter_note_references(body, settings, kind):
    """
    Generate ``(reference, number, number format)`` for each note reference
    of *kind* that Word shows, in the order of the text.

    A reference with ``w:customMarkFollows`` shows its own text and takes no
    number: it is |None|. A reference in a deleted revision does not count.
    Word restarts the numbers on each page for ``numRestart="eachPage"``;
    that needs the page layout, so here the numbers continue. The
    ``numStart`` of a section is added to the count of all the notes so far:
    with 5, the third note of the document shows 7. The count starts again in
    a section with ``eachSect``. A reference in a text box does not count:
    Word does not show it.
    """
    document_properties = note_properties(
        getattr(settings, '%sPr' % kind, None), DEFAULT_NOTE_PROPERTIES[kind])

    paragraphs = list(body.iter(qn('w:p')))
    # A section ends at the w:sectPr in its last paragraph; the w:sectPr of
    # the body ends the last section.
    breaks = [p.pPr.sectPr if p.pPr is not None else None for p in paragraphs]
    sections = [sectPr for sectPr in breaks if sectPr is not None]
    sections.append(body.find(qn('w:sectPr')))
    section_properties = (
        note_properties(getattr(sectPr, '%sPr' % kind, None), document_properties)
        for sectPr in sections)

    properties = next(section_properties)
    count = 0
    for paragraph, section_break in zip(paragraphs, breaks):
        for reference in paragraph.iter(qn('w:%sReference' % kind)):
            if any(ancestor.tag in DELETED or ancestor.tag == TEXT_BOX
                   for ancestor in reference.iterancestors()):
                continue
            number = None
            if not reference.customMarkFollows:
                number = count + properties['numStart']
                count += 1
            yield reference, number, properties['numFmt']
        if section_break is not None:
            properties = next(section_properties)
            if properties['numRestart'] == 'eachSect':
                count = 0
