# encoding: utf-8

"""
Unit test suite for adding and reading the footnotes and endnotes of a
document. Each test runs for both kinds of note.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

import re
from copy import deepcopy
from io import BytesIO

import pytest

from docx.oxml import parse_xml

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.exceptions import XmlchemyError
from docx.oxml.ns import qn

from .unitutil.cxml import element, xml


@pytest.fixture(params=['footnote', 'endnote'])
def kind(request):
    return request.param


class DescribeNotes(object):

    def it_reads_a_note_with_the_type_normal(self, kind):
        # w:type="normal" is the same as no w:type (17.11.10, 17.18.33)
        document = Document()
        paragraph = document.add_paragraph('b')
        note = _add_note(paragraph, kind, 'note b')
        note._element.set(qn('w:type'), 'normal')
        _add_note(paragraph.insert_paragraph_before('a'), kind, 'note a')
        assert _texts(document, kind) == ['note a', 'note b']
        assert _ids(document, kind) == [1, 2]

    def it_adds_the_first_note_to_a_part_without_separators(self, kind):
        document = Document()
        notes = _notes(document, kind)._element
        for note in list(notes):
            notes.remove(note)
        paragraph = document.add_paragraph('b')
        assert _add_note(paragraph, kind, 'note b').id == 1
        _add_note(paragraph.insert_paragraph_before('a'), kind, 'note a')
        assert _ids(document, kind) == [1, 2]

    def it_gives_an_id_after_that_of_a_note_without_a_reference(self):
        document = Document()
        paragraph = document.add_paragraph('a')
        paragraph.add_footnote(); paragraph.add_footnote()
        refs = paragraph._p.xpath('.//w:footnoteReference')
        refs[1].getparent().remove(refs[1])
        paragraph.add_footnote()
        ids = [int(i) for i in paragraph._p.xpath(
            './/w:footnoteReference/@w:id')]
        assert len(set(ids)) == 2

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the notes read are not those that the text refers to')
    def it_has_the_first_of_two_notes_with_one_id(self, kind):
        document = Document()
        note = _add_note(document.add_paragraph('a'), kind, 'first')
        twin = deepcopy(note._element)
        twin.xpath('.//w:t')[-1].text = 'second'
        note._element.addnext(twin)
        notes = _notes(document, kind)
        assert [n._element for n in notes] == [notes[note.id]._element]
        assert notes[note.id]._element is note._element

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

    @pytest.mark.xfail(raises=AssertionError, reason='reversed() counts the ids')
    def it_can_be_read_in_reverse(self, kind):
        document = Document()
        for text in 'abc':
            _add_note(document.add_paragraph(text), kind, text)
        assert _texts_of(reversed(_notes(document, kind))) == ['c', 'b', 'a']

    def it_keeps_the_ids_of_the_others_when_a_note_is_added_last(self, kind):
        # the ids can have gaps, for example after a deleted note
        document = _document_with('{3},{6},w:p', kind)
        paragraph = document.paragraphs[-1]
        _add_note(paragraph, kind)
        assert _ids(document, kind) == [3, 6, 7]

    def it_keeps_the_ids_in_the_order_of_the_references(self, kind):
        # 17.11.9 asks only for unique ids, but add_footnote() and
        # add_endnote() promise this order
        document = Document()
        paragraph = document.add_paragraph('b')
        _add_note(paragraph, kind, 'note b')
        _add_note(paragraph.insert_paragraph_before('a'), kind, 'note a')
        assert _texts(document, kind) == ['note a', 'note b']
        assert _ids(document, kind) == [1, 2]

    def it_adds_a_note_without_a_paragraph(self, kind):
        paragraph = Document().add_paragraph('a')
        note = getattr(paragraph, 'add_%s' % kind)(auto_paragraph=False)
        assert note.paragraphs == []

    def it_keeps_the_notes_when_the_document_is_saved(self, kind):
        document = Document()
        _add_note(document.add_paragraph('b'), kind, 'note b')
        stream = BytesIO()
        document.save(stream)
        document = Document(stream)
        paragraph = document.paragraphs[0].insert_paragraph_before('a')
        _add_note(paragraph, kind, 'note a')
        assert _texts(document, kind) == ['note a', 'note b']

    def it_compares_notes_by_their_element(self, kind):
        document = Document()
        paragraph = document.add_paragraph('a')
        note, other = _add_note(paragraph, kind), _add_note(paragraph, kind)
        assert note == _notes(document, kind)[1]
        assert not note != _notes(document, kind)[1]
        assert note != other
        assert not note == other
        assert note != 'a'
        assert not note == 'a'

    @pytest.mark.parametrize('parent', [
        'w:ins{w:id=9,w:author=A}', 'w:hyperlink{w:anchor=x}', 'w:smartTag{w:element=x}',
        'w:sdt/w:sdtContent',
        'w:fldSimple{w:instr=X}',
        'w:del{w:id=9,w:author=A}',
        'w:moveFrom{w:id=9,w:author=A}',
        'w:moveTo{w:id=9,w:author=A}', 'w:customXml{w:element=x}',
        'w:bdo{w:val=rtl}', 'w:dir{w:val=rtl}',
        'w:fldSimple{w:instr=X}/w:hyperlink{w:anchor=x}',
        'w:hyperlink{w:anchor=x}/w:ins{w:id=9,w:author=A}',
        'w:sdt/w:sdtContent/w:ins{w:id=9,w:author=A}',
        # a text box, without its VML
        'w:r/w:pict/w:txbxContent/w:p',
    ])
    @pytest.mark.fails_for(
        but_not=[
            'endnote-w:hyperlink{w:anchor=x}/w:ins{w:id=9,w:author=A}',
            'endnote-w:hyperlink{w:anchor=x}', 'endnote-w:ins{w:id=9,w:author=A}',
            'endnote-w:moveTo{w:id=9,w:author=A}',
            'endnote-w:sdt/w:sdtContent/w:ins{w:id=9,w:author=A}',
            'endnote-w:sdt/w:sdtContent', 'endnote-w:smartTag{w:element=x}',
            'footnote-w:hyperlink{w:anchor=x}/w:ins{w:id=9,w:author=A}',
            'footnote-w:hyperlink{w:anchor=x}', 'footnote-w:ins{w:id=9,w:author=A}',
            'footnote-w:moveTo{w:id=9,w:author=A}',
            'footnote-w:sdt/w:sdtContent/w:ins{w:id=9,w:author=A}',
            'footnote-w:sdt/w:sdtContent', 'footnote-w:smartTag{w:element=x}',
        ],
        raises=AssertionError, reason='the notes are found by counting ids')
    def it_keeps_the_note_of_a_reference_inside_another_element(
            self, parent, kind):
        document = Document()
        first, second = document.add_paragraph(), document.add_paragraph()
        _add_note(second, kind, 'note b')
        wrapper = element('w:p/%s' % parent)[0]
        reference = second._p.r_lst[-1]
        reference.addprevious(wrapper)
        list(wrapper.iter())[-1].append(reference)
        _add_note(first, kind, 'note a')
        assert _texts(document, kind) == ['note a', 'note b']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a paragraph in a table is not in document.paragraphs')
    def it_keeps_the_note_of_a_reference_in_a_table(self, kind):
        document = Document()
        paragraph = document.add_paragraph('a')
        cell = document.add_table(1, 1).cell(0, 0)
        _add_note(cell.paragraphs[0], kind, 'note in cell')
        _add_note(paragraph, kind, 'note a')
        assert _texts(document, kind) == ['note a', 'note in cell']

    @pytest.mark.parametrize('order', [
        (0, 1, 2), (1, 2, 0), (2, 1, 0), (1, 0, 2),
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='the notes are found by counting ids')
    def it_keeps_the_notes_of_two_cells_apart(self, order, kind):
        document = Document()
        paragraphs = [document.add_paragraph()]
        table = document.add_table(1, 2)
        paragraphs += [table.cell(0, idx).paragraphs[0] for idx in (0, 1)]
        for idx in order:
            _add_note(paragraphs[idx], kind, 'note %d' % idx)
        assert _texts(document, kind) == ['note 0', 'note 1', 'note 2']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a paragraph in a content control is not in document.paragraphs')
    def it_keeps_the_note_of_a_reference_in_a_content_control(self, kind):
        document = Document()
        first, second = document.add_paragraph(), document.add_paragraph()
        _add_note(second, kind, 'note b')
        control = element('w:body/w:sdt/w:sdtContent')[0]
        second._p.addprevious(control)
        control[0].append(second._p)
        _add_note(first, kind, 'note a')
        assert _texts(document, kind) == ['note a', 'note b']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the ids are expected to be in the order of the text')
    def it_keeps_the_notes_of_paragraphs_that_moved(self, kind):
        document = Document()
        first, second = document.add_paragraph(), document.add_paragraph()
        _add_note(first, kind, 'note a')
        _add_note(second, kind, 'note b')
        first._p.addprevious(second._p)
        _add_note(document.add_paragraph(), kind, 'note c')
        assert _texts(document, kind) == ['note b', 'note a', 'note c']

    @pytest.mark.xfail(
        raises=AssertionError, reason='the new note takes the id of a separator')
    def it_keeps_the_ids_of_the_separators(self, kind):
        # w:settings refers to a separator by its id (17.11.9), and the
        # standard's own example uses 0 and 1
        document = Document()
        notes = _notes(document, kind)._element
        notes[0].id, notes[1].id = 0, 1
        separators = list(notes)
        paragraph = document.add_paragraph('b')
        _add_note(paragraph, kind, 'note b')
        _add_note(paragraph.insert_paragraph_before('a'), kind, 'note a')
        assert [separator.id for separator in separators] == [0, 1]
        ids = [note.id for note in notes.note_lst]
        assert len(set(ids)) == len(ids) == 4
        assert _texts(document, kind) == ['note a', 'note b']

    @pytest.mark.xfail(
        raises=AttributeError, reason='the notes are found by counting ids')
    def it_has_the_notes_in_the_order_of_their_references(self, kind):
        # a document converted from .doc has ids in another order, with gaps
        document = _document_with('{2},{6},{4}', kind)
        for id_ in (6, 4, 2):
            _add_to_part(document, kind, id_)
        assert [note.id for note in _notes(document, kind)] == [2, 6, 4]
        assert len(_notes(document, kind)) == 3

    @pytest.mark.xfail(
        raises=AssertionError, reason='the notes are found by counting ids')
    def it_leaves_out_the_separators(self, kind):
        document = Document()
        assert list(_notes(document, kind)) == []
        assert len(_notes(document, kind)) == 0
        assert len(_notes(document, kind)._element) == 2

    @pytest.mark.xfail(
        raises=AssertionError, reason='the notes are found by counting ids')
    def it_leaves_out_a_deleted_note(self, kind):
        # Word can leave the note in the part when its reference is deleted
        document = Document()
        paragraphs = [document.add_paragraph(text) for text in 'abc']
        for paragraph in paragraphs:
            _add_note(paragraph, kind, 'note %s' % paragraph.text)
        paragraphs[1]._p.getparent().remove(paragraphs[1]._p)
        assert _texts_of(_notes(document, kind)) == ['note a', 'note c']
        for paragraph in (paragraphs[0], paragraphs[2]):
            paragraph._p.getparent().remove(paragraph._p)
        assert _texts_of(_notes(document, kind)) == []

    @pytest.mark.parametrize('parent', [
        'w:del{w:id=9,w:author=A}', 'w:moveFrom{w:id=9,w:author=A}',
        'w:ins{w:id=9,w:author=A}/w:del{w:id=8,w:author=A}',
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='the notes are found by counting ids')
    def it_leaves_out_a_note_whose_deletion_is_tracked(self, parent, kind):
        document = Document()
        paragraph = document.add_paragraph()
        _add_note(paragraph, kind, 'note a')
        _add_note(paragraph, kind, 'note b')
        deleted = element('w:p/%s' % parent)[0]
        reference = paragraph._p.r_lst[0]
        reference.addprevious(deleted)
        list(deleted.iter())[-1].append(reference)
        assert _texts_of(_notes(document, kind)) == ['note b']
        assert _texts_of(_notes(paragraph, kind)) == ['note b']

    @pytest.mark.xfail(
        raises=AttributeError, reason='the notes are found by counting ids')
    def it_leaves_out_a_reference_to_a_note_that_is_not_there(self, kind):
        document = _document_with('{2},{4}', kind)
        _add_to_part(document, kind, 4)
        assert [note.id for note in _notes(document, kind)] == [4]

    @pytest.mark.xfail(
        raises=AttributeError, reason='the notes are found by counting ids')
    def it_has_a_note_with_two_references_once(self, kind):
        document = _document_with('{2},{2}', kind)
        _add_to_part(document, kind, 2)
        assert [note.id for note in _notes(document, kind)] == [2]

    @pytest.mark.parametrize('place', ['first', 'last'])
    @pytest.mark.xfail(
        raises=AttributeError, reason='the notes are found by counting ids')
    def it_gives_a_new_note_no_id_of_a_deleted_one(self, place, kind):
        document = Document()
        paragraphs = [document.add_paragraph(text) for text in 'abc']
        for paragraph in paragraphs:
            _add_note(paragraph, kind, 'note %s' % paragraph.text)
        paragraphs[2]._p.getparent().remove(paragraphs[2]._p)
        if place == 'first':
            paragraph = paragraphs[0].insert_paragraph_before()
            expected = ['new', 'note a', 'note b']
        else:
            paragraph = document.add_paragraph()
            expected = ['note a', 'note b', 'new']
        _add_note(paragraph, kind, 'new')
        assert _texts(document, kind) == expected
        ids = [note.id for note in _notes(document, kind)._element.note_lst]
        assert len(set(ids)) == len(ids) == 6

    @pytest.mark.xfail(
        raises=AttributeError, reason='the notes are found by counting ids')
    def it_gives_a_missing_note_no_id_of_another(self, kind):
        document = _document_with('{2},{1}', kind)
        _add_to_part(document, kind, 1)
        paragraph = document.paragraphs[0].insert_paragraph_before()
        _add_note(paragraph, kind, 'new')
        new, missing, old = _ids(document, kind)
        notes = _notes(document, kind)
        assert notes[new].paragraphs[-1].text == 'new'
        assert notes[old].paragraphs[-1].text == ''
        with pytest.raises(IndexError):
            notes[missing]

    @pytest.mark.xfail(
        raises=AssertionError, reason='the notes are found by counting ids')
    def it_adds_no_part_to_read_a_paragraph_without_notes(self, kind):
        document = Document()
        before = len(document.part.rels)
        assert _notes(document.add_paragraph('a'), kind) == []
        assert len(document.part.rels) == before

    def it_adds_one_part_however_often_the_notes_are_read(self, kind):
        document = Document()
        reltype = {'footnote': RT.FOOTNOTES, 'endnote': RT.ENDNOTES}[kind]
        for _ in range(3):
            list(_notes(document, kind))
        parts = [
            rel for rel in document.part.rels.values() if rel.reltype == reltype]
        assert len(parts) == 1

    @pytest.mark.xfail(
        raises=KeyError, reason='the style is looked up after the reference is added')
    def it_adds_a_note_to_a_document_without_the_style(self, kind):
        document = Document()
        style = document.styles['%s Text' % kind.capitalize()].element
        style.getparent().remove(style)
        paragraph = document.add_paragraph('a')
        note = _add_note(paragraph, kind, 'note a')
        assert _texts(document, kind) == ['note a']
        assert note._element.xpath('.//w:pStyle') == []

    def it_finds_the_style_of_the_text_by_its_name(self, kind):
        # the ids of the styles depend on the language of Word
        document = Document()
        document.styles['%s Text' % kind.capitalize()].element.styleId = 'X'
        note = _add_note(document.add_paragraph(), kind)
        assert note._element.xpath('w:p/w:pPr/w:pStyle/@w:val') == ['X']

    @pytest.mark.xfail(
        raises=AssertionError, reason=(
            'the id of the style is always FootnoteReference or EndnoteReference'))
    def it_finds_the_style_of_the_reference_by_its_name(self, kind):
        document = Document()
        style = document.styles['%s Reference' % kind.capitalize()]
        style.element.styleId = 'X'
        paragraph = document.add_paragraph()
        note = _add_note(paragraph, kind)
        assert paragraph._p.xpath('w:r/w:rPr/w:rStyle/@w:val') == ['X']
        assert note._element.xpath('w:p/w:r/w:rPr/w:rStyle/@w:val') == ['X']

    def it_gives_the_ids_of_the_references_in_a_run(self, kind):
        paragraph = _document_with(
            'w:p/w:r/(w:{kind}Reference{{w:id=3}},w:t"a",'
            'w:{kind}Reference{{w:id=2}})', kind).paragraphs[0]
        other = {'footnote': 'endnote', 'endnote': 'footnote'}[kind]
        (run,) = paragraph.runs
        assert getattr(run, '%s_reference_ids' % kind) == [3, 2]
        assert getattr(run, '%s_reference_ids' % other) == []

    @pytest.mark.xfail(
        raises=AttributeError, reason='the element of a note only knows paragraphs')
    def it_reads_a_table_in_a_note(self, kind):
        note = _add_note(Document().add_paragraph('a'), kind)
        note._element.append(element(
            'w:tbl/(w:tblPr,w:tblGrid/w:gridCol,w:tr/w:tc/w:p)'))
        assert len(note.tables) == 1

    @pytest.mark.xfail(
        raises=AttributeError, reason='the element of a note only knows paragraphs')
    def it_adds_a_table_to_a_note(self, kind):
        note = _add_note(Document().add_paragraph('a'), kind)
        note.add_table(1, 2, 914400)
        assert len(note._element.xpath('w:tbl/w:tr/w:tc')) == 2

    @pytest.mark.xfail(
        raises=AttributeError, reason='the element is added at the end of its parent')
    def it_adds_a_content_control_to_a_note(self, kind):
        note = _add_note(Document().add_paragraph('a'), kind)
        note.add_sdt('x').add_paragraph('in the control')
        assert list(note.sdts) == ['x']
        assert [p.text for p in note.sdts['x'].paragraphs] == ['in the control']

    @pytest.mark.xfail(
        raises=AttributeError, reason='it looks for the sections of the note')
    def it_has_all_the_content_controls_of_a_note(self, kind):
        note = _add_note(Document().add_paragraph('a'), kind)
        note.add_sdt('x')
        assert list(note.sdts_all) == ['x']

    @pytest.mark.xfail(
        raises=AttributeError, reason='it looks for the styles in the part of the note')
    def it_adds_a_list_item_to_a_note(self, kind):
        def add_item(container):
            return container.add_paragraph('a', style='List Number', ilvl=0)
        note = _add_note(Document().add_paragraph('a'), kind)
        assert _xml(add_item(note)) == _xml(add_item(Document()))


class DescribeNotes_with_an_unknown_number_format(object):

    @pytest.mark.xfail(
        raises=(AssertionError, pytest.fail.Exception),
        reason='a list in a header or a note, or without a definition, is not read')
    def it_raises_only_for_the_marks_of_that_kind(self):
        document = Document()
        paragraph = document.add_paragraph('a')
        paragraph.add_footnote()
        paragraph.add_endnote()
        document.sections[0].footnote_number_format = 'ordinal'
        assert (len(document.footnotes), len(document.endnotes)) == (1, 1)
        assert list(document.endnote_reference_marks.values()) == ['i']
        with pytest.raises(NotImplementedError, match='ordinal'):
            document.footnote_reference_marks

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_raises_for_a_custom_format(self):
        document = Document()
        document.add_paragraph('a').add_footnote()
        document.sections[0].footnote_number_format = 'decimal'
        (numFmt,) = document.element.xpath('.//w:footnotePr/w:numFmt')
        numFmt.getparent().replace(numFmt, parse_xml(
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/'
            'markup-compatibility/2006"/>'))
        with pytest.raises(NotImplementedError, match='custom'):
            document.footnote_reference_marks


class DescribeNoteProperties(object):

    def it_marks_the_section_of_a_section_endnote(self):
        document = Document()
        document.add_paragraph('a').add_endnote(section_endnote=True)
        assert document.sections[0]._sectPr.endnote_position == 'sectEnd'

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

    @pytest.mark.parametrize('names', [
        ('start_value', 'restart_location'),
        ('restart_location', 'start_value'),
    ])
    @pytest.mark.xfail(
        raises=XmlchemyError,
        reason='a restart is allowed only with the start number 1')
    def it_writes_a_start_number_with_a_restart(self, names, kind):
        # Word shows "Seventh" for the first note of such a section
        values = {'start_value': 7, 'restart_location': 'eachSect'}
        document = _document_with('{2},w:p/w:pPr/w:sectPr,{3},w:sectPr', kind)
        sectPr = document.element.body.sectPr
        for name in names:
            setattr(sectPr, '%s_numbering_%s' % (kind, name), values[name])
        assert _bare(sectPr.xml) == _bare(xml(
            'w:sectPr/w:%sPr/(w:numStart{w:val=7},w:numRestart{w:val=eachSect})'
            % kind))
        setattr(sectPr, '%s_number_format' % kind, 'decimal')
        assert _marks(document, kind)[3] == '7'

    @pytest.mark.parametrize('starts, expected', [
        # (start numbers of three sections with two notes each)
        ((None, 5, None), ['1', '2', '7', '8', '5', '6']),
        ((None, 5, 3),    ['1', '2', '7', '8', '7', '8']),
        ((5, None, None), ['5', '6', '3', '4', '5', '6']),
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='the start number is used only with a restart')
    def it_adds_the_start_number_of_each_section_to_the_count(
            self, starts, expected):
        # Word shows 7 for the third note if its section starts at 5. The
        # sections after that are as Aspose shows them.
        document = Document()
        for idx, start in enumerate(starts):
            section = document.add_section() if idx else document.sections[0]
            section.footnote_numbering_start_value = start
            for _ in range(2):
                document.add_paragraph('a').add_footnote()
        assert list(document.footnote_reference_marks.values()) == expected

    @pytest.mark.parametrize('name, value, default', [
        ('position', 'beneathText', 'pageBottom'),
        ('number_format', 'upperRoman', 'decimal'),
        ('numbering_start_value', 5, 1),
        ('numbering_restart_location', 'eachPage', 'continuous'),
    ])
    def it_goes_back_to_the_default_when_a_property_is_set_to_None(
            self, name, value, default):
        section = _section()
        setattr(section, 'footnote_' + name, value)
        setattr(section, 'footnote_' + name, None)
        assert getattr(section, 'footnote_' + name) == default

    @pytest.mark.parametrize('name, tag, value', [
        ('number_format', 'numFmt', 'upperRoman'),
        ('numbering_start_value', 'numStart', 3),
        ('numbering_restart_location', 'numRestart', 'continuous'),
    ])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='it writes the default, which overrides the document')
    def it_uses_the_document_again_when_a_property_is_set_to_None(
            self, name, tag, value, kind):
        # 17.11.5 and 17.11.11
        document = _document_with('{2},w:sectPr', kind)
        _add_settings(
            document, 'w:%sPr/(w:numFmt{w:val=upperLetter},'
            'w:numStart{w:val=5})' % kind)
        assert _marks(document, kind) == {2: 'E'}
        sectPr = document.element.body.sectPr
        setattr(sectPr, '%s_%s' % (kind, name), value)
        setattr(sectPr, '%s_%s' % (kind, name), None)
        assert sectPr.xpath('w:%sPr/w:%s' % (kind, tag)) == []
        assert _marks(document, kind) == {2: 'E'}

    @pytest.mark.xfail(raises=AssertionError, reason='it writes the start number 1 too')
    def it_keeps_the_start_number_of_the_document_with_continuous_numbers(
            self, kind):
        document = _document_with('{2},w:sectPr', kind)
        _add_settings(
            document, 'w:%sPr/(w:numFmt{w:val=upperLetter},'
            'w:numStart{w:val=5})' % kind)
        setattr(document.element.body.sectPr,
                '%s_numbering_restart_location' % kind, 'continuous')
        assert _marks(document, kind) == {2: 'E'}

    @pytest.mark.parametrize('kinds', [
        ('footnote', 'endnote'), ('endnote', 'footnote')])
    def it_writes_the_properties_of_a_section_where_the_schema_allows(
            self, kinds):
        cxml = (
            'w:sectPr/(w:headerReference{w:type=default,r:id=rId1},'
            '%sw:type{w:val=nextPage},w:pgSz{w:w=12240,w:h=15840})')
        sectPr = element(cxml % '')
        for kind in kinds:
            setattr(sectPr, '%s_number_format' % kind, 'upperRoman')
        assert sectPr.xml == xml(
            cxml % ('w:footnotePr/w:numFmt{w:val=upperRoman},'
                    'w:endnotePr/w:numFmt{w:val=upperRoman},'))

    @pytest.mark.parametrize('kinds', [
        ('footnote', 'endnote'), ('endnote', 'footnote')])
    def it_writes_the_positions_of_a_document_where_the_schema_allows(
            self, kinds):
        settings = Document().settings
        positions = {'footnote': 'beneathText', 'endnote': 'sectEnd'}
        assert settings.footnote_position is settings.endnote_position is None
        for kind in kinds:
            setattr(settings, '%s_position' % kind, positions[kind])
        assert settings.footnote_position == 'beneathText'
        assert settings.endnote_position == 'sectEnd'
        children = [
            child.tag.split('}')[1] for child in settings.element][4:8]
        assert children == [
            'savePreviewPicture', 'footnotePr', 'endnotePr', 'compat']

    def it_reads_and_writes_the_endnote_properties_of_a_section(self):
        sectPr = element('w:sectPr')
        names = [
            'endnote_position', 'endnote_number_format',
            'endnote_numbering_start_value',
            'endnote_numbering_restart_location']
        values = ['sectEnd', 'upperRoman', 3, 'continuous']
        assert sectPr.endnote_position == 'docEnd'
        assert sectPr.endnote_numbering_start_value == 1
        assert sectPr.endnote_numbering_restart_location == 'continuous'
        for name, value in reversed(list(zip(names, values))):
            setattr(sectPr, name, value)
        assert [getattr(sectPr, name) for name in names] == values
        assert sectPr.xml == xml(
            'w:sectPr/w:endnotePr/(w:pos{w:val=sectEnd},'
            'w:numFmt{w:val=upperRoman},w:numStart{w:val=3},'
            'w:numRestart{w:val=continuous})')

    @pytest.mark.xfail(
        raises=AssertionError, reason='the default of a footnote is given')
    def it_has_lowerRoman_as_the_default_format_of_endnotes(self):
        # Word shows this, and the marks have it; 17.11.17 has decimal
        assert element('w:sectPr').endnote_number_format == 'lowerRoman'

    @pytest.mark.xfail(
        raises=AssertionError, reason='the start number is used only with a restart')
    def it_adds_a_start_number_to_numbers_that_do_not_restart(self):
        # Word shows 7 for the third note if its section starts at 5
        document = Document()
        for text in 'ab':
            document.add_paragraph(text).add_footnote()
        document.add_section().footnote_numbering_start_value = 5
        document.add_paragraph('c').add_footnote()
        marks = document.footnote_reference_marks
        assert list(marks.values()) == ['1', '2', '7']

    def it_puts_the_endnotes_of_every_section_at_its_end_if_asked(self):
        # Only w:settings can say so, for the whole document: w:pos in a
        # section "shall be ignored" (17.11.22).
        document = Document()
        first = document.add_paragraph('a')
        document.add_section()
        last = document.add_paragraph('b')
        first.add_endnote()
        last.add_endnote()
        assert document.settings.endnote_position is None
        first.add_endnote(section_endnote=True)
        assert document.settings.endnote_position == 'sectEnd'

    @pytest.mark.parametrize('idx', [
        0, 1, 2,
    ])
    @pytest.mark.fails_for(
        but_not=['endnote-2', 'footnote-2'], raises=AssertionError,
        reason='it changes the next section')
    def it_sets_the_number_format_of_the_section_of_the_paragraph(
            self, idx, kind):
        document = Document()
        paragraphs = []
        for text in 'abc':
            if paragraphs:
                document.add_section()
            paragraphs.append(document.add_paragraph(text))
        expected = _number_formats(document, kind)
        expected[idx] = 'upperLetter'
        getattr(paragraphs[idx], 'add_%s' % kind)(num_format='upperLetter')
        assert _number_formats(document, kind) == expected

    def it_writes_no_properties_without_a_number_format(self, kind):
        document = Document()
        before = document.sections[0]._sectPr.xml
        _add_note(document.add_paragraph('a'), kind)
        assert document.sections[0]._sectPr.xml == before

    def it_sets_the_number_format_and_the_position_of_an_endnote(self):
        document = Document()
        document.add_paragraph('a').add_endnote(
            section_endnote=True, num_format='upperLetter')
        assert document.sections[0]._sectPr.endnote_number_format == 'upperLetter'
        assert document.settings.endnote_position == 'sectEnd'

    @pytest.mark.xfail(
        raises=ValueError,
        reason='the notes read are not those that the text refers to')
    def it_adds_a_note_when_the_largest_id_is_used(self, kind):
        document = Document()
        _add_note(document.add_paragraph('a'), kind)
        reference = document.element.body.xpath('.//w:%sReference' % kind)[0]
        notes = getattr(document, kind + 's')
        note = notes[reference.id]._element
        note.id = reference.id = 2147483647
        paragraph = document.add_paragraph('b')
        added = _add_note(paragraph, kind)
        assert [n.id for n in notes] == [1, 2]
        assert added.id == 2
        assert getattr(paragraph, kind + 's') == [added]

    @pytest.mark.parametrize('number_format', [
        'chicago', 'lowerLetter', 'upperLetter'])
    @pytest.mark.xfail(raises=AssertionError, reason='the loop does not end', run=False)
    def it_shows_a_number_beyond_the_largest_of_word_in_decimal(
            self, kind, number_format):
        document = Document()
        _add_note(document.add_paragraph('a'), kind)
        section = document.sections[0]._sectPr
        setattr(section, kind + '_number_format', number_format)
        setattr(section, kind + '_numbering_start_value', 2000000000)
        marks = getattr(document, kind + '_reference_marks')
        assert list(marks.values()) == ['2000000000']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the notes read are not those that the text refers to')
    def it_sets_the_number_format_of_the_section_that_the_paragraph_ends(
            self, kind):
        document = Document()
        document.add_paragraph('a')
        document.add_section()
        (paragraph,) = [
            p for p in document.paragraphs if p._p.xpath('w:pPr/w:sectPr')]
        _, last = _number_formats(document, kind)
        getattr(paragraph, 'add_%s' % kind)(num_format='upperLetter')
        assert _number_formats(document, kind) == ['upperLetter', last]

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the last section is used for a paragraph in a table')
    def it_sets_the_number_format_of_the_section_of_a_table(self, kind):
        document = Document()
        paragraph = document.add_table(1, 1).cell(0, 0).paragraphs[0]
        document.add_section()
        _, last = _number_formats(document, kind)
        getattr(paragraph, 'add_%s' % kind)(num_format='upperLetter')
        assert _number_formats(document, kind) == ['upperLetter', last]

    @pytest.mark.parametrize('notePr, in_settings, name, expected', [
        ('', 'w:numFmt{w:val=upperLetter}', 'number_format', 'upperLetter'),
        ('', 'w:numStart{w:val=5}', 'numbering_start_value', 5),
        ('', 'w:numRestart{w:val=eachSect}',
         'numbering_restart_location', 'eachSect'),
        ('', 'w:pos{w:val=beneathText}', 'position', 'beneathText'),
        ('/w:footnotePr/w:numStart{w:val=3}',
         'w:numFmt{w:val=upperLetter}', 'number_format', 'upperLetter'),
        ('/w:footnotePr/w:numFmt{w:val=lowerRoman}',
         'w:numFmt{w:val=upperLetter}', 'number_format', 'lowerRoman'),
    ])
    @pytest.mark.fails_for(
        but_not=[
            '/w:footnotePr/w:numFmt{w:val=lowerRoman}-w:numFmt{w:val=upperLetter}-numb'
            'er_format-lowerRoman',
        ],
        raises=AssertionError, reason='only the section is read')
    def it_uses_the_properties_of_the_document_that_a_section_does_not_set(
            self, notePr, in_settings, name, expected):
        # 17.11.11
        document = _document_with_section(notePr)
        _add_settings(document, 'w:footnotePr/%s' % in_settings)
        assert getattr(document.sections[0], 'footnote_' + name) == expected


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

    def it_uses_the_format_of_each_of_three_sections(self, kind):
        # the first reference is in the paragraph that ends its section
        sectPr = 'w:sectPr/w:{kind}Pr/w:numFmt{{w:val=%s}}'
        document = _document_with(
            'w:p/(w:pPr/%s,w:r/w:{kind}Reference{{w:id=2}}),'
            '{3},w:p/w:pPr/%s,{4},%s' % (
                sectPr % 'upperRoman', sectPr % 'upperLetter',
                sectPr % 'decimal'), kind)
        assert _marks(document, kind) == {2: 'I', 3: 'B', 4: '3'}

    def it_goes_on_counting_if_the_numbers_restart_on_each_page(self, kind):
        # Word restarts them, but the pages are not known here
        document = _document_with('{2},w:p/w:pPr/w:sectPr,{3}', kind)
        _add_settings(
            document, 'w:%sPr/(w:numFmt{w:val=decimal},'
            'w:numRestart{w:val=eachPage})' % kind)
        assert _marks(document, kind) == {2: '1', 3: '2'}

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

    @pytest.mark.xfail(
        raises=(AttributeError, TypeError), reason='w:char is taken as required')
    def it_has_the_note_of_a_custom_mark_with_an_invalid_symbol(self, kind):
        # w:char is optional (17.3.3.30), so the symbol shows nothing
        document = _document_with('{2}', kind)
        _add_to_part(document, kind, 2)
        (reference,) = document.element.body.iter(qn('w:%sReference' % kind))
        reference.set(qn('w:customMarkFollows'), '1')
        reference.addnext(OxmlElement('w:sym'))
        assert _marks(document, kind) == {2: ''}
        assert len(_notes(document, kind)) == 1

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='only the text of the next run is read, not its symbols')
    def it_uses_a_symbol_in_the_next_run_as_a_custom_mark(self, kind):
        document = _document_with(
            'w:p/(w:r/w:{kind}Reference{{w:id=2,w:customMarkFollows=1}},'
            'w:r/w:sym{{w:font=Symbol,w:char=F0B0}},w:r/w:t" text")', kind)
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


def _add_to_part(document, kind, id_):
    """Add a note with the id *id_*, but no reference to it."""
    _notes(document, kind)._element.add_note(id_).add_p()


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


def _number_formats(document, kind):
    return [
        getattr(section._sectPr, '%s_number_format' % kind)
        for section in document.sections]


def _section(notePr=''):
    return _document_with_section(notePr).sections[0]


def _texts(document, kind):
    """The last text of the note that each reference leads to."""
    notes = _notes(document, kind)
    return [notes[id_].paragraphs[-1].text for id_ in _ids(document, kind)]


def _texts_of(notes):
    return [note.paragraphs[-1].text for note in notes]


def _xml(paragraph):
    return _bare(paragraph._p.xml)
