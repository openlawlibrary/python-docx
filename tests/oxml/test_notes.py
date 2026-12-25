# encoding: utf-8

"""
Test suite for ``docx.oxml.notes``. The tests of the marks in a document are
in ``tests/test_notes.py``.
"""

from __future__ import absolute_import, print_function, unicode_literals

import pytest

from docx.oxml import notes, parse_xml
from docx.oxml.ns import nsdecls

from ..unitutil.cxml import element

FN = 'w:p/w:r/w:footnoteReference{w:id=%d}'


def body(*paragraphs):
    return element('w:body/(%s)' % ','.join(paragraphs))


class Describe_note_reference_marks(object):

    @pytest.mark.xfail(
        raises=TypeError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_gives_no_mark_to_a_reference_in_a_text_box(self):
        # Word 16.0.20527 shows no mark for the reference in the text box,
        # and the next number for the reference after it.
        text_box = (
            'w:p/(w:r/w:footnoteReference{w:id=2}'
            ',w:r/w:pict/w:txbxContent/w:p/w:r/w:footnoteReference{w:id=3}'
            ',w:r/w:footnoteReference{w:id=4})')

        cut = notes.note_reference_marks(
            body(text_box, FN % 5), None, 'footnote')

        assert cut == {2: '1', 4: '2', 5: '3'}

    @pytest.mark.xfail(
        raises=TypeError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_gives_no_mark_in_the_two_copies_of_a_text_box(self):
        # Word writes a text box in mc:Choice and again in mc:Fallback.
        paragraph = '<w:p><w:r><w:footnoteReference w:id="%d"/></w:r></w:p>'
        text_box = '<w:txbxContent>%s</w:txbxContent>' % (paragraph % 3)
        mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
        cut = notes.note_reference_marks(parse_xml(
            '<w:body %s xmlns:mc="%s">%s<w:p><w:r><mc:AlternateContent>'
            '<mc:Choice Requires="wps">%s</mc:Choice><mc:Fallback>%s</mc:Fallback>'
            '</mc:AlternateContent></w:r></w:p>%s</w:body>'
            % (nsdecls('w'), mc, paragraph % 2, text_box, text_box, paragraph % 4)), None, 'footnote')

        assert cut == {2: '1', 4: '2'}


class Describe_format_number(object):

    @pytest.mark.parametrize('number, number_format, expected', [
        (1, 'decimal', '1'),
        (19, 'lowerRoman', 'xix'),
        (4, 'upperRoman', 'IV'),
        (28, 'lowerLetter', 'bb'),
        (3, 'upperLetter', 'C'),
        (5, 'chicago', '**'),
        (4, 'chicago', '§'),
    ])
    @pytest.mark.xfail(
        raises=AttributeError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_formats_the_number_as_word_does(self, number, number_format, expected):
        assert notes.format_number(number, number_format) == expected

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_raises_for_a_format_that_is_not_known(self):
        with pytest.raises(NotImplementedError, match='"ordinalText"'):
            notes.format_number(7, 'ordinalText')
