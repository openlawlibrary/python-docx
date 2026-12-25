# encoding: utf-8

"""
Unit test suite for adding and reading the footnotes and endnotes of a
document. Each test runs for both kinds of note.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

import re

import pytest

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.exceptions import XmlchemyError

from .unitutil.cxml import element, xml


@pytest.fixture(params=['footnote', 'endnote'])
def kind(request):
    return request.param


class DescribeNotes(object):

    def it_adds_a_reference_and_a_note_with_its_mark(self, kind):
        paragraph = Document().add_paragraph('a')
        note = _add_note(paragraph, kind)
        style = kind.capitalize()
        assert _xml(paragraph) == _bare(xml(
            'w:p/(w:r/w:t"a",w:r/(w:rPr/w:rStyle{w:val=%sReference},'
            'w:%sReference{w:id=1}))' % (style, kind)))
        assert note.id == 1
        assert [_xml(p) for p in note.paragraphs] == [_bare(xml(
            'w:p/(w:pPr/w:pStyle{w:val=%sText},'
            'w:r/(w:rPr/w:rStyle{w:val=%sReference},w:%sRef))'
            % (style, style, kind)))]

    def it_reads_the_paragraphs_of_a_note(self, kind):
        document = Document()
        paragraph = document.add_paragraph('a')
        note = _add_note(paragraph, kind)
        note.add_paragraph('first ').add_run('bold').bold = True
        note.add_paragraph('second')
        paragraph.add_run('b')
        assert paragraph.text == 'ab'
        assert len(document.paragraphs) == 1
        (read,) = _notes(paragraph, kind)
        assert [p.text for p in read.paragraphs] == ['', 'first bold', 'second']
        assert read == _notes(document, kind)[1]

    def it_gives_a_paragraph_without_a_reference_no_notes(self, kind):
        document = Document()
        _add_note(document.add_paragraph('a'), kind)
        assert _notes(document.add_paragraph('b'), kind) == []

    def it_raises_on_an_id_that_no_note_has(self, kind):
        document = Document()
        _add_note(document.add_paragraph('a'), kind)
        with pytest.raises(IndexError):
            _notes(document, kind)[2]

    @pytest.mark.parametrize('order', [
        (0, 1, 2), (2, 1, 0), (1, 2, 0), (0, 0, 1), (1, 0, 0), (0, 1, 0),
        (0, 0, 0),
    ])
    def it_adds_a_note_before_and_after_the_others(self, order, kind):
        # order: the paragraph that gets the first note, the second, the third
        document = Document()
        paragraphs = [document.add_paragraph() for _ in range(3)]
        for number, idx in enumerate(order):
            _add_note(paragraphs[idx], kind, 'note %d' % number)
        in_order = sorted(range(3), key=lambda number: order[number])
        assert _texts(document, kind) == ['note %d' % n for n in in_order]
        assert len(set(_ids(document, kind))) == 3

    def it_keeps_the_ids_in_the_order_of_the_references(self, kind):
        # 17.11.9 asks only for unique ids, but add_footnote() and
        # add_endnote() promise this order
        document = Document()
        paragraph = document.add_paragraph('b')
        _add_note(paragraph, kind, 'note b')
        _add_note(paragraph.insert_paragraph_before('a'), kind, 'note a')
        assert _texts(document, kind) == ['note a', 'note b']
        assert _ids(document, kind) == [1, 2]


class DescribeNoteProperties(object):

    @pytest.mark.parametrize('notePr, expected', [
        ('', ('pageBottom', 'decimal', 1, 'continuous')),
        ('/w:footnotePr', ('pageBottom', 'decimal', 1, 'continuous')),
        ('/w:footnotePr/w:numFmt{w:val=lowerLetter}',
         ('pageBottom', 'lowerLetter', 1, 'continuous')),
        ('/w:footnotePr/(w:numFmt{w:val=lowerRoman},'
         'w:numRestart{w:val=eachPage})',
         ('pageBottom', 'lowerRoman', 1, 'eachPage')),
        ('/w:footnotePr/(w:pos{w:val=beneathText},w:numStart{w:val=5})',
         ('beneathText', 'decimal', 5, 'continuous')),
    ])
    def it_reads_the_footnote_properties_of_a_section(self, notePr, expected):
        section = _section(notePr)
        assert _footnote_properties(section) == expected

    def it_writes_the_footnote_properties_of_a_section(self):
        section = _section()
        # not in the order that the elements must have
        section.footnote_numbering_start_value = 5
        section.footnote_number_format = 'lowerRoman'
        section.footnote_position = 'beneathText'
        section.footnote_numbering_restart_location = 'continuous'
        assert _bare(section._sectPr.xml) == _bare(xml(
            'w:sectPr/w:footnotePr/(w:pos{w:val=beneathText},'
            'w:numFmt{w:val=lowerRoman},w:numStart{w:val=5},'
            'w:numRestart{w:val=continuous})'))

    @pytest.mark.parametrize('name, value, other, other_value', [
        ('restart_location', 'eachPage', 'start_value', 5),
        ('start_value', 5, 'restart_location', 'eachPage'),
    ])
    def it_raises_on_a_start_number_with_a_restart(
            self, name, value, other, other_value):
        section = _section()
        setattr(section, 'footnote_numbering_' + other, other_value)
        before = section._sectPr.xml
        with pytest.raises(XmlchemyError):
            setattr(section, 'footnote_numbering_' + name, value)
        assert section._sectPr.xml == before


class DescribeNoteReferenceMarks(object):

    @pytest.mark.parametrize('blocks, expected_marks', [
        ('w:p', {}),
        # not the ids, which start at 2 here
        ('{2},{3}', {2: 1, 3: 2}),
        ('{3},{2}', {3: 1, 2: 2}),
        ('{2},w:tbl/(w:tblPr,w:tblGrid/w:gridCol,w:tr/w:tc/{3}),{4}', {2: 1, 3: 2, 4: 3}),
        # the count goes on in the next section
        ('{2},{3},w:p/w:pPr/w:sectPr,{4}', {2: 1, 3: 2, 4: 3}),
        ('w:p/w:del{{w:id=9,w:author=A}}/w:r/w:{kind}Reference{{w:id=2}},{3}',
         {3: 1}),
        ('w:p/w:moveFrom{{w:id=9,w:author=A}}/w:r/w:{kind}Reference{{w:id=2}},'
         '{3}', {3: 1}),
        ('w:p/w:r/w:{kind}Reference{{w:id=2,w:customMarkFollows=0}},{3}',
         {2: 1, 3: 2}),
    ])
    def it_counts_the_references_in_the_order_of_the_text(
            self, blocks, expected_marks, kind):
        marks = {'footnote': '1 2 3', 'endnote': 'i ii iii'}[kind].split()
        document = _document_with(blocks, kind)
        assert _marks(document, kind) == {
            note_id: marks[number - 1]
            for note_id, number in expected_marks.items()}

    def it_counts_footnotes_and_endnotes_apart(self):
        document = Document()
        document.element.body[:] = list(element(
            'w:body/(w:p/w:r/w:footnoteReference{w:id=2},'
            'w:p/w:r/w:endnoteReference{w:id=2},'
            'w:p/w:r/w:footnoteReference{w:id=3},'
            'w:p/w:r/w:endnoteReference{w:id=3})'))
        assert document.footnote_reference_marks == {2: '1', 3: '2'}
        assert document.endnote_reference_marks == {2: 'i', 3: 'ii'}

    @pytest.mark.parametrize('properties, expected_marks', [
        ('w:numFmt{w:val=lowerLetter}', 'a b c d e'),
        ('w:numFmt{w:val=chicago}', '* † ‡ § **'),
        ('(w:numFmt{w:val=lowerRoman},w:numStart{w:val=21})',
         'xxi xxii xxiii xxiv xxv'),
        # there are no roman numerals from 5000
        ('(w:numFmt{w:val=upperRoman},w:numStart{w:val=4998})',
         'MMMMCMXCVIII MMMMCMXCIX 5000 5001 5002'),
    ])
    @pytest.mark.parametrize('place', ['document', 'section'])
    def it_uses_the_format_and_the_start_number(
            self, place, properties, expected_marks, kind):
        notePr = 'w:%sPr/%s' % (kind, properties)
        document = _document_with('{2},{3},{4},{5},{6}', kind)
        if place == 'document':
            _add_settings(document, notePr)
        else:
            document.element.body.append(element('w:sectPr/%s' % notePr))
        assert _marks(document, kind) == dict(
            zip(range(2, 7), expected_marks.split()))

    def it_uses_the_format_of_the_section_with_the_reference(self, kind):
        document = _document_with(
            '{2},w:p/w:pPr/w:sectPr/w:{kind}Pr/w:numFmt{{w:val=upperRoman}},{3}',
            kind)
        _add_settings(document, 'w:%sPr/w:numFmt{w:val=upperLetter}' % kind)
        assert _marks(document, kind) == {2: 'I', 3: 'B'}

    @pytest.mark.parametrize('place', ['document', 'section'])
    def it_restarts_in_each_section_if_asked(self, place, kind):
        notePr = 'w:%sPr/(w:numFmt{w:val=decimal},w:numRestart{w:val=eachSect})' % kind
        document = _document_with('{2},{3},w:p/w:pPr/w:sectPr,{4}', kind)
        if place == 'document':
            _add_settings(document, notePr)
        else:
            (sectPr,) = document.element.body.xpath('.//w:sectPr')
            sectPr.append(element(notePr))
            document.element.body.append(element('w:sectPr/%s' % notePr))
        assert _marks(document, kind) == {2: '1', 3: '2', 4: '1'}

    @pytest.mark.parametrize('before_reference, after_reference', [
        ('', ',w:t"*")'),
        # in the next run
        ('', '),w:r/w:t"*"'),
        ('', '),w:bookmarkStart{{w:id=7,w:name=x}},w:r/w:t"*",'
             'w:bookmarkEnd{{w:id=7}}'),
        ('w:t"before",', ',w:t"*")'),
    ])
    def it_uses_a_custom_mark_and_does_not_count_it(
            self, before_reference, after_reference, kind):
        document = _document_with(
            'w:p/(w:r/(%sw:{kind}Reference{{w:id=2,w:customMarkFollows=1}}%s,'
            'w:r/w:t" text"),{3}' % (before_reference, after_reference), kind)
        first = {'footnote': '1', 'endnote': 'i'}[kind]
        assert _marks(document, kind) == {2: '*', 3: first}

    def it_uses_a_symbol_as_a_custom_mark(self, kind):
        document = _document_with(
            'w:p/(w:r/(w:{kind}Reference{{w:id=2,w:customMarkFollows=1}},'
            'w:sym{{w:font=Symbol,w:char=F0B0}}),w:r/w:t" text")', kind)
        # the degree sign in the Symbol font
        assert _marks(document, kind) == {2: '°'}


class DescribeHyperlinkInNote(object):

    @pytest.fixture(params=['body', 'header', 'footnote', 'endnote'])
    def paragraph(self, request):
        document = Document()
        if request.param == 'header':
            return document.sections[0].header.paragraphs[0]
        paragraph = document.add_paragraph('a')
        if request.param == 'body':
            return paragraph
        return _add_note(paragraph, request.param).paragraphs[0]

    def it_reads_the_url_from_the_part_with_the_hyperlink(self, paragraph):
        # another part has a different url with the same id
        document_part = paragraph.part.package.main_document_part
        rId = _append_hyperlink(paragraph, paragraph.part, 'https://example.com/a')
        if paragraph.part is not document_part:
            document_part.rels.add_relationship(
                RT.HYPERLINK, 'https://example.com/b', rId, is_external=True)
        assert paragraph.hyperlinks[0].link == 'https://example.com/a'

    def it_writes_the_url_to_the_part_with_the_hyperlink(self, paragraph):
        document_part = paragraph.part.package.main_document_part
        rIds_before = set(document_part.rels)
        link = paragraph.add_hyperlink('site', 'https://example.com/a')
        rel = paragraph.part.rels[link._h.relationship_id]
        assert rel.target_ref == 'https://example.com/a'
        if paragraph.part is not document_part:
            assert set(document_part.rels) == rIds_before

    @pytest.mark.parametrize(
        'paragraph', ['header', 'footnote', 'endnote'], indirect=True)
    def it_finds_a_url_that_an_old_version_wrote_to_the_document_part(
            self, paragraph):
        document_part = paragraph.part.package.main_document_part
        assert paragraph.part is not document_part
        _append_hyperlink(paragraph, document_part, 'https://example.com/a')
        assert paragraph.hyperlinks[0].link == 'https://example.com/a'


def _add_note(paragraph, kind, text=None):
    note = getattr(paragraph, 'add_%s' % kind)()
    if text is not None:
        note.add_paragraph(text)
    return note


def _add_settings(document, cxml):
    """Add the note properties *cxml*, which go before ``w:compat``."""
    (compat,) = document.settings.element.xpath('w:compat')
    compat.addprevious(element(cxml))


def _append_hyperlink(paragraph, part, url):
    rId = part.relate_to(url, RT.HYPERLINK, is_external=True)
    paragraph._p.append(element('w:hyperlink{r:id=%s}/w:r/w:t"site"' % rId))
    return rId


def _bare(xml):
    """*xml* without the namespace declarations, which a template adds to."""
    return re.sub(r' xmlns:\w+="[^"]*"', '', xml)


def _document_with(blocks, kind):
    """
    A document with the *blocks*, where ``{2}`` is a paragraph with a
    reference to note 2.
    """
    references = [
        'w:p/w:r/w:%sReference{w:id=%d}' % (kind, idx) for idx in range(7)]
    document = Document()
    document.element.body[:] = list(
        element('w:body/(%s)' % blocks.format(*references, kind=kind)))
    return document


def _document_with_section(notePr=''):
    """A document with one section, which has only the child *notePr*."""
    document = Document()
    body = document.element.body
    body.replace(body.sectPr, element('w:sectPr%s' % notePr))
    return document


def _footnote_properties(section):
    return (
        section.footnote_position, section.footnote_number_format,
        section.footnote_numbering_start_value,
        section.footnote_numbering_restart_location)


def _ids(document, kind):
    """The id of each reference in the text, in order."""
    return [
        ref.id
        for ref in document.element.body.xpath('.//w:%sReference' % kind)]


def _marks(document, kind):
    return getattr(document, '%s_reference_marks' % kind)


def _notes(parent, kind):
    return getattr(parent, '%ss' % kind)


def _section(notePr=''):
    return _document_with_section(notePr).sections[0]


def _texts(document, kind):
    """The last text of the note that each reference leads to."""
    notes = _notes(document, kind)
    return [notes[id_].paragraphs[-1].text for id_ in _ids(document, kind)]


def _xml(paragraph):
    return _bare(paragraph._p.xml)
