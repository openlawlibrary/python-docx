# encoding: utf-8

"""Unit test suite for the docx.text.paragraph module"""

from __future__ import absolute_import, division, print_function, unicode_literals

import gc
import re
import weakref
from copy import deepcopy

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.text.paragraph import CT_P
from docx.oxml.text.run import CT_R
from docx.oxml.xmlchemy import BaseOxmlElement, ChangeTrackingElement
from docx.oxml.text.font import CT_RPr
from docx.parts.document import DocumentPart
from docx.text.paragraph import Paragraph
from docx.text.parfmt import ParagraphFormat
from docx.text.run import Run

import pytest

from ..unitutil.cxml import element, xml
from ..unitutil.memory import class_state, no_cycle_collector
from ..unitutil.mock import (
    call, class_mock, instance_mock, method_mock, property_mock
)
from ..unitutil.numbering import add_abstractNum


PAGE_FIELD = (
    'w:p/(w:r/w:t"Page ",w:r/w:fldChar{w:fldCharType=begin},'
    'w:r/w:instrText" PAGE ",'
    'w:r/(w:fldChar{w:fldCharType=separate},w:t"1"),'
    'w:r/(w:t"0",w:fldChar{w:fldCharType=end}))'
)


_FORMATTED_MARK = 'w:r/(w:rPr/w:b,w:fldChar{w:fldCharType=%s})'


_FIELD_MARK = 'w:r/w:fldChar{w:fldCharType=%s}'


class DescribeParagraph(object):

    @pytest.mark.parametrize('wrapper', [
        'w:hyperlink{w:anchor=x}', 'w:sdt/w:sdtContent',
        'w:smartTag{w:element=x}', 'w:ins{w:id=1,w:author=x}',
    ])
    @pytest.mark.parametrize('inside, expected', [
        # begin, code, separate, result, end: which of them are inside
        ((2, 5), 'arb'), ((3, 5), 'arb'), ((0, 2), 'arb'), ((0, 4), 'arb'),
        ((1, 2), 'arb'), ((0, 5), 'arb'),
    ])
    @pytest.mark.fails_for(
        cases=[
            'inside0-arb-w:hyperlink{w:anchor=x}', 'inside0-arb-w:sdt/w:sdtContent',
            'inside0-arb-w:smartTag{w:element=x}',
            'inside4-arb-w:hyperlink{w:anchor=x}', 'inside4-arb-w:sdt/w:sdtContent',
            'inside4-arb-w:smartTag{w:element=x}',
        ],
        raises=AssertionError,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_reads_a_field_that_crosses_the_edge_of_another_element(
            self, wrapper, inside, expected):
        start, end = inside
        field = [_FIELD_MARK % 'begin', 'w:r/w:t"code"',
                 _FIELD_MARK % 'separate', 'w:r/w:t"r"', _FIELD_MARK % 'end']
        inner = '%s/(%s)' % (wrapper, ','.join(field[start:end]))
        parts = field[:start] + [inner] + field[end:]
        paragraph = Paragraph(
            element('w:p/(w:r/w:t"a",%s,w:r/w:t"b")' % ','.join(parts)), None)
        assert paragraph.run_text == expected
        last = list(paragraph._p.iter_r_and_hyperlinks(True))[-1]
        assert last.xpath('string(.)') == 'b'

    def it_yields_a_hyperlink_without_runs_beside_a_field(self):
        paragraph = Paragraph(element(
            'w:p/(%s,%s,w:hyperlink{w:anchor=x})' % (
                _FIELD_MARK % 'begin', _FIELD_MARK % 'end')), None)
        hyperlink = list(paragraph._p.iter_r_and_hyperlinks(True))[-1]
        assert hyperlink.tag == qn('w:hyperlink')

    def it_reads_the_text_again_when_a_loop_over_the_runs_changes_a_field(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"a",%s,w:r/w:t"code",%s)' % (
                _FIELD_MARK % 'begin', _FIELD_MARK % 'end')), None)
        assert paragraph.run_text == 'a'
        for _ in paragraph._p.iter_r_and_hyperlinks():
            for mark in paragraph._p.xpath('.//w:fldChar'):
                mark.getparent().remove(mark)
        assert paragraph.run_text == 'acode'

    def it_lets_its_document_be_collected_once_nothing_holds_it(self):
        document = _document_with_fields()
        paragraphs = [_read(paragraph) for paragraph in document.paragraphs]
        refs = [weakref.ref(document)] + [
            weakref.ref(e)
            for part in document.part.package.iter_parts()
            if hasattr(part, '_element')
            for e in part._element.iter()
        ]
        del document, paragraphs
        gc.collect()
        assert [ref() for ref in refs] == [None] * len(refs)

    def it_is_freed_with_its_caches_once_nothing_holds_it(self):
        document = _document_with_fields()
        paragraph = _read(document.paragraphs[0])
        refs = [weakref.ref(e) for e in paragraph._p.iter()]
        with no_cycle_collector():
            del paragraph
            assert [ref() for ref in refs] == [None] * len(refs)

    def it_keeps_its_caches_out_of_its_classes(self):
        classes = (
            Paragraph, Run, CT_P, CT_R, BaseOxmlElement, ChangeTrackingElement
        )
        before = class_state(*classes)
        for paragraph in _document_with_fields().paragraphs:
            _read(paragraph).strip()
        assert class_state(*classes) == before

    def it_does_not_carry_its_caches_into_a_copy_of_its_element(self):
        paragraph = Paragraph(element(PAGE_FIELD), None)
        paragraph.text, [run.text for run in paragraph.runs]
        copy = Paragraph(deepcopy(paragraph._p), None)
        copy.runs[0].text = 'Side '
        assert (paragraph.text, copy.text) == ('Page 10', 'Side 10')

    def it_knows_its_paragraph_style(self, style_get_fixture):
        paragraph, style_id_, style_ = style_get_fixture
        style = paragraph.style
        paragraph.part.get_style.assert_called_once_with(
            style_id_, WD_STYLE_TYPE.PARAGRAPH
        )
        assert style is style_

    def it_can_change_its_paragraph_style(self, style_set_fixture):
        paragraph, value, expected_xml = style_set_fixture

        paragraph.style = value

        paragraph.part.get_style_id.assert_called_once_with(
            value, WD_STYLE_TYPE.PARAGRAPH
        )
        assert paragraph._p.xml == expected_xml

    def it_knows_the_text_it_contains(self, text_get_fixture):
        paragraph, expected_text = text_get_fixture
        assert paragraph.text == expected_text

    def it_can_replace_the_text_it_contains(self, text_set_fixture):
        paragraph, text, expected_text = text_set_fixture
        paragraph.text = text
        assert paragraph.text == expected_text

    def it_reads_its_text_again_after_a_change_to_it(self, text_change_fixture):
        paragraph, change, expected_text = text_change_fixture
        assert paragraph.text == '  abc  '
        change(paragraph)
        assert paragraph.text == expected_text

    def it_reads_the_text_of_its_runs_once_until_they_change(self, request):
        text_ = property_mock(request, CT_R, 'text', return_value='ab')
        paragraph = Paragraph(element('w:p/w:r/w:t"ab"'), None)
        paragraph.text, paragraph.text
        reads_before_change = text_.call_count
        paragraph._p[0].set(qn('w:rsidR'), '00000001')
        paragraph.text
        assert (reads_before_change, text_.call_count) == (1, 2)

    def it_reads_its_text_again_after_a_change_to_its_xml(
            self, xml_change_fixture):
        paragraph, change, expected_text = xml_change_fixture
        assert paragraph.text == 'abcd'
        change(paragraph._p)
        assert paragraph.text == expected_text

    def it_reads_its_text_again_after_a_change_to_one_of_its_runs(self):
        paragraph = Paragraph(element('w:p/(w:r/w:t"ab",w:r/w:t"cd")'), None)
        run = paragraph.runs[0]
        assert paragraph.text == 'abcd'
        run.text = 'x'
        assert paragraph.text == 'xcd'

    def it_reads_its_text_again_after_a_change_to_a_symbol(
            self, symbol_change_fixture):
        paragraph, change, expected_text = symbol_change_fixture
        assert paragraph.text == '\u2022'
        change(paragraph._p.xpath('.//w:sym')[0])
        assert paragraph.text == expected_text

    def it_reads_its_text_again_after_a_run_moves_to_another_paragraph(self):
        body = element(
            'w:body/(w:p/(w:r/w:t"ab",w:r/w:t"cd"),w:p/w:r/w:t"ef")'
        )
        first, second = [Paragraph(p, None) for p in body.xpath('./w:p')]
        assert (first.text, second.text) == ('abcd', 'ef')
        second._p.append(first._p.xpath('./w:r')[0])
        assert (first.text, second.text) == ('cd', 'efab')

    def it_reads_its_text_again_after_a_change_in_a_tag_with_no_class(self):
        # neither w:smartTag nor w:ins has a class of its own
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:smartTag/w:r/w:t"cd",w:ins/w:r/w:t"ef")'
        ), None)
        assert paragraph.text == 'abcdef'
        paragraph._p.xpath('./w:smartTag')[0].append(_new_r('g'))
        paragraph._p.xpath('./w:ins')[0].insert(0, _new_r('h'))
        assert paragraph.text == 'abcdghef'

    def it_reads_its_number_again_after_it_is_set_to_None(self, request):
        method_mock(request, CT_P, 'number', side_effect=['1.', '2.'])
        paragraph = Document().add_paragraph('x')
        paragraph.number
        paragraph.number = None
        assert paragraph.number == '2.'

    def it_reads_its_number_once_when_its_part_has_no_numbering(
            self, request):
        number_ = method_mock(
            request, CT_P, 'number', side_effect=NotImplementedError
        )
        paragraph = Document().add_paragraph('x')
        paragraph.number, paragraph.number
        assert number_.call_count == 1

    def it_reads_its_style_again_after_its_style_is_set(self):
        paragraph = Document().add_paragraph()
        assert paragraph.style.name == 'Normal'
        paragraph.style = 'Heading 1'
        assert paragraph.style.name == 'Heading 1'

    def it_reads_its_style_again_after_a_change_in_its_xml(self):
        paragraph = Document().add_paragraph()
        assert paragraph.style.name == 'Normal'
        paragraph._p.style = 'Heading1'
        assert paragraph.style.name == 'Heading 1'

    def it_shares_its_style_with_another_paragraph_of_the_same_xml(self):
        document = Document()
        paragraph = document.add_paragraph()
        other = Paragraph(paragraph._p, paragraph._parent)
        assert other.style.name == 'Normal'
        paragraph.style = 'Heading 1'
        assert other.style.name == 'Heading 1'

    def it_reads_its_style_again_after_its_style_is_deleted(self):
        document = Document()
        paragraph = document.add_paragraph('Title', 'Heading 1')
        assert paragraph.style.name == 'Heading 1'

        document.styles['Heading 1'].delete()

        assert paragraph.style.name == 'Normal'

    def it_reads_its_style_again_after_the_default_style_changes(self):
        document = Document()
        paragraph = document.add_paragraph()
        assert paragraph.style.name == 'Normal'

        document.styles['Normal'].element.default = False
        document.styles['Heading 1'].element.default = True

        assert paragraph.style.name == 'Heading 1'

    @pytest.mark.parametrize('add', [
        lambda document: document.add_paragraph('Title', 'Heading 1'),
        lambda document: document.add_table(1, 1).cell(0, 0).add_paragraph(
            'Title', 'Heading 1'),
    ])
    def it_reads_its_style_in_the_document_it_moves_to(self, add):
        document, other = Document(), Document()
        paragraph = add(document)
        assert paragraph.style.element.getparent() is document.styles.element

        other.element.body.insert(0, document.element.body[0])

        moved = Paragraph(paragraph._p, other._body)
        assert moved.style.element.getparent() is other.styles.element

    def it_reads_its_list_level_again_after_its_style_changes(self):
        paragraph = Document().add_paragraph('Item', 'List Number')
        assert _num_format(paragraph.lvl_from_style_props) == 'decimal'

        paragraph.style = 'List Bullet'

        assert _num_format(paragraph.lvl_from_style_props) == 'bullet'

    def it_reads_its_number_after_it_gets_a_list_style(self):
        paragraph = Document().add_paragraph('Item')
        paragraph.text
        paragraph.style = 'List Number'
        assert paragraph.text == '1.\tItem'

    def it_reads_its_number_after_it_gets_a_list_level(self):
        document = Document()
        previous = document.add_paragraph('First', 'List Number')
        previous.set_li_lvl(document.styles, None, 0)
        paragraph = document.add_paragraph('Second')
        paragraph.text
        paragraph.set_li_lvl(document.styles, previous, 0)
        assert paragraph.text == '2.\tSecond'

    def it_reads_the_text_of_a_clone(self):
        paragraph = Document().add_paragraph('abc')
        clone = paragraph.clone()
        assert clone.text == 'abc'

    def it_shares_its_text_with_another_paragraph_of_the_same_xml(self):
        p = element('w:p/w:r/w:t"ab"')
        paragraph, other = Paragraph(p, None), Paragraph(p, None)
        assert paragraph.text == 'ab'
        other.runs[0].text = 'x'
        assert paragraph.text == 'x'

    def it_leaves_its_fields_in_place_when_there_is_nothing_to_strip(
            self, strip_fixture):
        _, strip = strip_fixture
        paragraph = Paragraph(element(PAGE_FIELD), None)
        strip(paragraph)
        assert paragraph._p.xml == xml(PAGE_FIELD)

    def it_leaves_a_run_with_nothing_to_strip_as_it_is(self, strip_fixture):
        paragraph, strip = strip_fixture
        strip(paragraph)
        assert paragraph._p.xml == xml('w:p/w:r/(w:t"abc",w:drawing)')

    @pytest.mark.parametrize('p_cxml', [
        'w:p/(%s,%s,w:r/w:t"3",%s)' % (
            _FORMATTED_MARK % 'begin', _FORMATTED_MARK % 'separate',
            _FORMATTED_MARK % 'end'),
        'w:p/(w:r/w:drawing,w:r/w:t"abc")',
        'w:p/(w:r/w:t"abc",w:r/w:drawing)',
        'w:p/w:r/w:drawing',
        'w:p/w:r/(w:rPr/w:b,w:pict)',
        'w:p/w:r/w:object',
    ])
    def it_keeps_fields_and_pictures_with_no_text_when_stripped(
            self, p_cxml, strip_fixture):
        _, strip = strip_fixture
        paragraph = Paragraph(element(p_cxml), None)
        strip(paragraph)
        assert paragraph._p.xml == xml(p_cxml)

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_strips_the_text_in_a_field_only_when_it_is_forced(self):
        cxml = 'w:p/(%s,%s,w:r/w:t" 3 ",%s)' % (
            _FORMATTED_MARK % 'begin', _FORMATTED_MARK % 'separate',
            _FORMATTED_MARK % 'end')
        paragraph = Paragraph(element(cxml), None)
        with pytest.raises(ValueError):
            paragraph.strip()
        assert paragraph._p.xml == xml(cxml)
        assert _with_fields(paragraph.strip(force=True)) == '3'

    @pytest.mark.parametrize('kept', [
        'w:drawing', 'w:pict', 'w:object',
        'w:footnoteReference{w:id=2}', 'w:endnoteReference{w:id=2}',
    ])
    @pytest.mark.parametrize('before, edit, after', [
        # (text before, text after) the picture or note in the run
        ((' ab', ''),  lambda p: p.strip(),                ('ab', '')),
        (('', 'ab '),  lambda p: p.strip(),                ('', 'ab')),
        ((' a', 'b '), lambda p: p.strip(),                ('a', 'b')),
        (('a', ' '),   lambda p: p.strip(),                ('a', '')),
        (('a-', 'b-'), lambda p: p.replace_char('-', '+'), ('a+', 'b+')),
        (('a', 'bc'),  lambda p: p.replace_char('b', ''),  ('a', 'c')),
        (('a', 'bc'),  lambda p: p.replace_text('b', 'xy'), ('a', 'xyc')),
        (('ab', 'c'),  lambda p: p.insert_text(1, 'x'),    ('axb', 'c')),
        (('ab', 'c'),  lambda p: p.insert_text(3, 'x'),    ('ab', 'cx')),
        (('aab', 'c'), lambda p: p.remove_text(0, 1),      ('ab', 'c')),
        (('ab', 'cd'), lambda p: p.remove_text(1, 3),      ('a', 'd')),
        (('ab', 'c'),  lambda p: setattr(p.runs[0], 'text', 'abx'),
         ('ab', 'x')),
    ])
    @pytest.mark.fails_for(
        but_not=[
            'before1-<lambda>-after1-w:endnoteReference{w:id=2}',
            'before1-<lambda>-after1-w:footnoteReference{w:id=2}',
        ],
        raises=AssertionError, reason='an edit rebuilds the run from its text')
    def it_keeps_a_picture_or_a_note_in_place_when_edited(
            self, before, edit, after, kept):
        paragraph = Paragraph(element(_run_with(before, kept)), None)
        edit(paragraph)
        assert paragraph._p.xml == xml(_run_with(after, kept))

    @pytest.mark.parametrize('kept', [
        'w:drawing', 'w:footnoteReference{w:id=2}',
    ])
    @pytest.mark.parametrize('before, after', [
        (('ab', ''),  ('xyz', '')),
        (('', 'ab'),  ('', 'xyz')),
        (('ab', 'c'), ('xyz', 'c')),
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='an edit rebuilds the run from its text')
    def it_replaces_the_text_next_to_a_picture_or_a_note(
            self, before, after, kept):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"-",%s)' % _run_with(before, kept)[4:]), None)
        paragraph.replace_text('ab', 'xyz')
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:t"-",%s)' % _run_with(after, kept)[4:])

    @pytest.mark.parametrize('before, old, new, after', [
        ('w:p/w:r/w:t"ab"',      'ab', 'x',   'w:p/w:r/w:t"x"'),
        ('w:p/w:r/w:t"bab"',     'a',  'aaa', 'w:p/w:r/w:t"baaab"'),
        ('w:p/w:r/w:t"abab"',    'ab', 'x',   'w:p/w:r/w:t"xx"'),
        ('w:p/(w:r/w:t"-",w:r/(w:rPr/w:b,w:t"ab"))', 'ab', 'x',
         'w:p/(w:r/w:t"-",w:r/(w:rPr/w:b,w:t"x"))'),
        ('w:p/(w:r/w:t"-a",w:r/w:t"b",w:r/(w:rPr/w:b,w:t"c-"))', 'abc', 'x',
         'w:p/(w:r/w:t"-x",w:r/(w:rPr/w:b,w:t"-"))'),
    ])
    @pytest.mark.fails_for(
        but_not=[
            'w:p/(w:r/w:t"-a",w:r/w:t"b",w:r/(w:rPr/w:b,w:t"c-"))-abc-x-w:p/(w:r/w:t"-'
            'x",w:r/(w:rPr/w:b,w:t"-"))',
        ],
        raises=(AssertionError, pytest.fail.Exception),
        reason='an edit rebuilds the run from its text, and can go on forever',
        run=False)
    def it_replaces_each_occurrence_in_the_run_where_it_starts(
            self, before, old, new, after):
        paragraph = Paragraph(element(before), None)
        paragraph.replace_text(old, new)
        assert paragraph._p.xml == xml(after)

    @pytest.mark.parametrize('kept', [
        # what a run can hold besides text (EG_RunInnerContent)
        'w:annotationRef', 'w:bookmarkStart', 'w:br{w:type=page}',
        'w:commentReference{w:id=2}', 'w:contentPart', 'w:dayShort',
        'w:drawing', 'w:endnoteRef', 'w:endnoteReference{w:id=2}',
        'w:footnoteRef', 'w:footnoteReference{w:id=2}',
        'w:lastRenderedPageBreak', 'w:noBreakHyphen', 'w:object', 'w:pgNum',
        'w:pict', 'w:ptab', 'w:ruby', 'w:separator', 'w:softHyphen',
        'w:sym{w:font=Symbol,w:char=F0B7}',
    ])
    @pytest.mark.parametrize('edit, before, after', [
        (lambda p: p.strip('-'),              'ab',   'c'),
        (lambda p: p.replace_char('b', 'x'),  '-ax',  'c-'),
        (lambda p: p.replace_text('b', 'xy'), '-axy', 'c-'),
        (lambda p: p.insert_text(1, 'x'),     '-xab', 'c-'),
        (lambda p: p.remove_text(0, 2),       'b',    'c-'),
        (lambda p: setattr(p.runs[0], 'text', p.runs[0].text + 'x'),
         '-ab', 'c-x'),
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='an edit rebuilds the run from its text')
    def it_changes_only_text_when_edited(self, edit, before, after, kept):
        paragraph = Paragraph(element(_run_with(('-ab', 'c-'), kept)), None)
        edit(paragraph)
        assert paragraph._p.xml == xml(_run_with((before, after), kept))

    @pytest.mark.parametrize('kept', [
        'w:drawing', 'w:footnoteReference{w:id=2}', 'w:commentReference{w:id=2}',
    ])
    @pytest.mark.fails_for(
        but_not=['w:drawing'], raises=AssertionError,
        reason='an edit rebuilds the run from its text')
    def it_strips_the_text_beyond_a_run_without_text(self, kept):
        paragraph = Paragraph(element(
            'w:p/(w:r/%s,w:r/w:t" a ",w:r/%s,w:r/w:t" ")' % (kept, kept)), None)
        paragraph.strip()
        assert paragraph._p.xml == xml(
            'w:p/(w:r/%s,w:r/w:t"a",w:r/%s)' % (kept, kept))

    @pytest.mark.xfail(
        raises=AssertionError, reason='an edit rebuilds the run from its text')
    def it_keeps_the_picture_of_a_run_whose_text_is_removed(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/(w:t"cd",w:drawing),w:r/w:drawing,'
            'w:r/w:t"ef")'), None)
        paragraph.remove_text(1, 5)
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:t"a",w:r/w:drawing,w:r/w:drawing,w:r/w:t"f")')

    @pytest.mark.parametrize('kept', [
        'w:drawing', 'w:footnoteReference{w:id=2}', 'w:commentReference{w:id=2}',
    ])
    @pytest.mark.parametrize('before, first, second', [
        (('', 'abc'),  ('', 'a'), 'bc'),
        (('a', 'bc'),  ('a', ''), 'bc'),
        (('aab', 'c'), 'a',       ('ab', 'c')),
        (('abc', ''),  'a',       ('bc', '')),
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='an edit rebuilds the run from its text')
    def it_splits_with_a_picture_or_a_note_in_one_part_only(
            self, before, first, second, kept):
        body = element('w:body/%s' % _run_with(before, kept))
        parts = Paragraph(body[0], None).split(1)
        assert [part._p.xml for part in parts] == [
            xml(_run_with(part, kept)) for part in (first, second)
        ]

    def it_still_removes_empty_runs_when_stripped(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:rPr/w:b,w:r/w:t"  ",w:r/w:t"a",w:r/w:t)'), None)
        paragraph.strip()
        assert paragraph._p.xml == xml('w:p/w:r/w:t"a"')

    def it_shows_the_hidden_text_of_a_run_after_its_field_is_removed(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:fldChar{w:fldCharType=begin},w:r/w:t"CODE",'
            'w:r/w:fldChar{w:fldCharType=end})'), None)
        begin, code, end = paragraph._p.r_lst
        assert code.text == ''
        for mark in (begin, end):
            paragraph._p.remove(mark)
        assert code.text == 'CODE'

    def it_reads_a_field_as_its_result(self, field_text_fixture):
        paragraph, expected_text = field_text_fixture
        assert paragraph.text == expected_text

    def it_leaves_its_fields_in_place_when_its_text_is_read(self):
        paragraph = Paragraph(element(PAGE_FIELD), None)
        paragraph.text
        assert paragraph._p.xml == xml(PAGE_FIELD)

    def it_leaves_its_fields_in_place_when_its_runs_are_read(self):
        paragraph = Paragraph(element(PAGE_FIELD), None)
        paragraph.runs
        assert paragraph._p.xml == xml(PAGE_FIELD)

    def it_reads_the_inserted_text_before_a_field(self, field_text_fixture):
        paragraph, expected_text = field_text_fixture
        paragraph.insert_text(0, '>')
        assert paragraph.text == '>' + expected_text

    @pytest.mark.parametrize('edit, expected', [
        (lambda p: p.replace_text('Page', 'Pg'),    'Pg {PAGE|10} of'),
        (lambda p: p.remove_text(0, 5),             '{PAGE|10} of'),
        (lambda p: p.strip('Pageof '),              '{PAGE|10}'),
        # text next to a field goes outside it
        (lambda p: p.insert_text(5, 'x'),           'Page x{PAGE|10} of'),
        (lambda p: p.insert_text(7, 'x'),           'Page {PAGE|10}x of'),
        # a field goes with the last of its result
        (lambda p: p.remove_text(5, 7),             'Page  of'),
        (lambda p: p.remove_text(0, 7),             ' of'),
        (lambda p: p.remove_text(0, 10),            ''),
        (lambda p: p.replace_text('e 10 o', 'x'),   'Pagxf'),
        (lambda p: setattr(_run_of(p, '10'), 'text', ''), 'Page  of'),
        (lambda p: _run_of(p, '10').clear(),        'Page  of'),
    ])
    @pytest.mark.parametrize('field', [
        # each mark in its own run, as Word writes it
        ('w:r/w:t"Page ",w:r/%(begin)s,w:r/w:instrText"PAGE",w:r/%(separate)s,'
         'w:r/w:t"10",w:r/%(end)s,w:r/w:t" of"'),
        # the marks share a run with the code and the result
        ('w:r/w:t"Page ",w:r/(%(begin)s,w:instrText"PAGE",%(separate)s,'
         'w:t"10",%(end)s),w:r/w:t" of"'),
    ])
    @pytest.mark.fails_for(
        but_not=[
            'field0-<lambda>- of', 'field0-<lambda>-Page  of0', 'field0-<lambda>-Pagxf',
            'field0-<lambda>-',
            'w:r/w:t"Page ",w:r/(%(begin)s,w:instrText"PAGE",%(separate)s,w:t"10",%(en'
            'd)s),w:r/w:t" of"-<lambda>- of',
            'w:r/w:t"Page ",w:r/(%(begin)s,w:instrText"PAGE",%(separate)s,w:t"10",%(en'
            'd)s),w:r/w:t" of"-<lambda>-Page  of0',
            'w:r/w:t"Page ",w:r/(%(begin)s,w:instrText"PAGE",%(separate)s,w:t"10",%(en'
            'd)s),w:r/w:t" of"-<lambda>-Page  of1',
            'w:r/w:t"Page ",w:r/(%(begin)s,w:instrText"PAGE",%(separate)s,w:t"10",%(en'
            'd)s),w:r/w:t" of"-<lambda>-Page  of2',
            'w:r/w:t"Page ",w:r/(%(begin)s,w:instrText"PAGE",%(separate)s,w:t"10",%(en'
            'd)s),w:r/w:t" of"-<lambda>-Pagxf',
            'w:r/w:t"Page ",w:r/(%(begin)s,w:instrText"PAGE",%(separate)s,w:t"10",%(en'
            'd)s),w:r/w:t" of"-<lambda>-',
        ],
        raises=AssertionError, reason='an edit turns the fields into plain text')
    def it_keeps_its_fields_when_its_text_is_edited(
            self, field, edit, expected):
        paragraph = Paragraph(element('w:p/(%s)' % field % _FIELD_MARKS), None)
        edit(paragraph)
        assert _with_fields(paragraph) == expected

    @pytest.mark.parametrize('edit, forced', [
        (lambda p, **f: p.replace_char('1', '2', **f),    'Page 20 of'),
        (lambda p, **f: p.replace_text('10', '123', **f), 'Page 123 of'),
        (lambda p, **f: p.replace_text('10', '99', **f),  'Page 99 of'),
        (lambda p, **f: p.replace_chars(('P', 'p'), ('0', '1'), **f),
         'page 11 of'),
        (lambda p, **f: p.remove_text(0, 6, **f),         '0 of'),
        (lambda p, **f: p.strip('Page 1', **f),           '0 of'),
    ])
    @pytest.mark.parametrize('one_run', [False, True])
    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_raises_on_an_edit_of_a_part_of_a_field(self, edit, forced, one_run):
        paragraph = Paragraph(_p_with_fields('Page {PAGE|10} of', one_run), None)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            edit(paragraph)
        assert paragraph._p.xml == before
        edit(paragraph, force=True)
        assert _with_fields(paragraph) == forced

    @pytest.mark.parametrize('edit', [
        lambda r: setattr(r, 'text', '1'),
        lambda r: setattr(r, 'text', '105'),
    ])
    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_raises_on_new_text_of_a_run_in_a_field(self, edit):
        paragraph = Paragraph(_p_with_fields('Page {PAGE|10} of'), None)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            edit(_run_of(paragraph, '10'))
        assert paragraph._p.xml == before

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_raises_on_a_line_break_in_a_field_that_it_would_replace(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:br,w:r/%(begin)s,w:r/%(separate)s,'
            'w:r/(w:t"a",w:br,w:t"b"),w:r/%(end)s)' % _FIELD_MARKS), None)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            paragraph.remove_new_line_breaks
        assert paragraph._p.xml == before

    @pytest.mark.parametrize('field, edit, expected', [
        # a field before all the text, and one after it
        ('{PAGE|10} of', lambda p: p.insert_text(0, 'x'), 'x{PAGE|10} of'),
        ('Page {PAGE|10}', lambda p: p.insert_text(7, 'x'), 'Page {PAGE|10}x'),
        ('{A|1}{B|2}', lambda p: p.insert_text(1, 'x'), '{A|1}x{B|2}'),
        ('{A|1{XE}}{B|2}', lambda p: p.insert_text(1, 'x'),
         '{A|1{XE}}x{B|2}'),
        # a field with no result was not emptied by the edit
        ('a{XE}b', lambda p: p.remove_text(0, 1), '{XE}b'),
        ('a{XE}b', lambda p: p.remove_text(0, 2), '{XE}'),
        # a field in the code or the result of another
        ('{A{B|1}|2}c', lambda p: p.remove_text(0, 1), 'c'),
        ('{A|{B|1}}c', lambda p: p.remove_text(0, 1), 'c'),
        ('{A|{B|1}2}c', lambda p: p.insert_text(0, 'x'), 'x{A|{B|1}2}c'),
        # the field starts in an earlier paragraph
        ('1}a', lambda p: p.remove_text(0, 1), '}a'),
    ])
    @pytest.mark.parametrize('one_run', [False, True])
    @pytest.mark.fails_for(
        but_not=[
            'False-{A{B|1}|2}c-<lambda>-c', 'False-{A|{B|1}}c-<lambda>-c',
            'True-{A{B|1}|2}c-<lambda>-c', 'True-{A|{B|1}}c-<lambda>-c',
        ],
        raises=AssertionError, reason='an edit turns the fields into plain text')
    def it_keeps_each_field_whole_when_its_text_is_edited(
            self, field, edit, expected, one_run):
        paragraph = Paragraph(_p_with_fields(field, one_run), None)
        assert _with_fields(paragraph) == field
        edit(paragraph)
        assert _with_fields(paragraph) == expected

    @pytest.mark.xfail(
        raises=AssertionError, reason='an edit turns the fields into plain text')
    def it_leaves_no_empty_runs_where_a_field_was(self):
        paragraph = Paragraph(_p_with_fields('a{PAGE|10}b'), None)
        paragraph.remove_text(1, 3)
        assert paragraph._p.xml == xml(
            'w:p/(w:r/(w:rPr,w:t"a"),w:r/(w:rPr,w:t"b"))')

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_raises_on_text_beside_a_picture_in_a_field(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/%(begin)s,w:r/w:instrText"REF",w:r/%(separate)s,'
            'w:r/(w:t"a",w:drawing),w:r/%(end)s)' % _FIELD_MARKS), None)
        with pytest.raises(ValueError):
            paragraph.remove_text(0, 1)
        paragraph.remove_text(0, 1, force=True)
        assert len(paragraph._p.xpath('.//w:drawing')) == 1
        assert not paragraph._p.has_fields

    @pytest.mark.parametrize('field, positions, expected', [
        ('Page {PAGE|10} of', (2,),    ['Pa', 'ge {PAGE|10} of']),
        ('Page {PAGE|10} of', (5,),    ['Page ', '{PAGE|10} of']),
        ('Page {PAGE|10} of', (7,),    ['Page {PAGE|10}', ' of']),
        ('Page {PAGE|10} of', (5, 7),  ['Page ', '{PAGE|10}', ' of']),
        ('Page {PAGE|10} of', (7, 5, 7), ['Page ', '{PAGE|10}', ' of']),
        ('{A|1}{B|2}',        (1,),    ['{A|1}', '{B|2}']),
        ('a{XE}b',            (1,),    ['a', '{XE}b']),
        ('{A|{B|1}2}c',       (2,),    ['{A|{B|1}2}', 'c']),
        ('{A|1{XE}}c',        (1,),    ['{A|1{XE}}', 'c']),
    ])
    @pytest.mark.parametrize('one_run', [False, True])
    @pytest.mark.xfail(
        raises=AssertionError, reason='an edit turns the fields into plain text')
    def it_keeps_each_field_whole_when_split(
            self, field, positions, expected, one_run):
        body = element('w:body')
        body.append(_p_with_fields(field, one_run))
        paras = Paragraph(body[0], None).split(*positions)
        assert [_with_fields(para) for para in paras] == expected
        assert [para._p for para in paras] == list(body)

    @pytest.mark.parametrize('edit', [
        lambda p, position: p.split(1, position),
        lambda p, position: p.insert_text(position, 'x'),
    ])
    @pytest.mark.parametrize('field, position', [
        ('abPage {PAGE|10} of', 8), ('ab{A|{B|1}2}c', 3), ('ab{A|1{B|2}}c', 3),
    ])
    @pytest.mark.xfail(
        raises=pytest.fail.Exception, reason='an edit turns the fields into plain text')
    def it_raises_on_a_split_or_an_insert_inside_a_field(
            self, field, position, edit):
        body = element('w:body')
        body.append(_p_with_fields(field))
        expected_xml = body.xml
        with pytest.raises(ValueError):
            edit(Paragraph(body[0], None), position)
        assert body.xml == expected_xml

    @pytest.mark.parametrize('text, start, expected', [
        ('a{TOC|bc', 1, 'a{TOC|'), ('bc}a', 0, '}a'),
    ])
    @pytest.mark.xfail(
        raises=TypeError, reason='an edit turns the fields into plain text')
    def it_keeps_the_marks_of_a_field_that_spans_paragraphs(
            self, text, start, expected):
        paragraph = Paragraph(_p_with_fields(text), None)
        paragraph.remove_text(start, start + 2, force=True)
        assert _with_fields(paragraph) == expected

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_raises_on_an_edit_of_a_field_that_goes_on(self):
        paragraph = Paragraph(_p_with_fields('a{TOC|bc'), None)
        with pytest.raises(ValueError):
            paragraph.remove_text(1, 3)
        assert _with_fields(paragraph) == 'a{TOC|bc'

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_gives_every_run_also_those_with_only_a_part_of_a_field(self):
        paragraph = Paragraph(_p_with_fields('a{X|1}b{TC}'), None)
        assert len(paragraph.runs) == len(paragraph._p.r_lst) == 10
        assert ''.join(run.text for run in paragraph.runs) == 'a1b'

    @pytest.mark.parametrize('one_run', [False, True])
    @pytest.mark.parametrize('field', [
        'a{X| }', 'a {X| } ', ' {X| } a', 'a{X| {Y| }}', ' a{TC} ',
    ])
    def it_strips_a_field_with_a_blank_result(self, field, one_run):
        paragraph = Paragraph(_p_with_fields(field, one_run), None)
        assert paragraph.strip().text == 'a'

    def it_strips_a_field_with_an_empty_text_element(self):
        paragraph = Paragraph(_p_with_fields('a{X| }'), None)
        paragraph._p.r_lst[3].add_t('')
        assert _with_fields(paragraph.strip()) == 'a'

    @pytest.mark.xfail(
        raises=TypeError, reason='an edit turns the fields into plain text')
    def it_can_be_forced_to_split_inside_a_field(self):
        body = element('w:body')
        body.append(_p_with_fields('Page {PAGE|10} of'))
        paras = Paragraph(body[0], None).split(6, force=True)
        assert [_with_fields(para) for para in paras] == ['Page 1', '0 of']

    @pytest.mark.xfail(
        raises=TypeError, reason='an edit turns the fields into plain text')
    def it_can_be_forced_to_insert_inside_a_field(self):
        paragraph = Paragraph(_p_with_fields('Page {PAGE|10} of'), None)
        paragraph.insert_text(6, 'x', force=True)
        assert _with_fields(paragraph) == 'Page 1x0 of'

    @pytest.mark.parametrize('text, position, inserted, parts', [
        # the result of a field that goes on in a later paragraph
        ('a{TOC|bc', 2, 'a{TOC|bxc', ['a{TOC|b', 'c']),
        ('a{TOC|b{X|cd}', 3, 'a{TOC|bcxd', ['a{TOC|bc', 'd']),
        # the end of a field that starts in an earlier one
        ('a{X|bc}d}e', 2, 'abxcd}e', ['ab', 'cd}e']),
    ])
    @pytest.mark.xfail(
        raises=(AssertionError, TypeError),
        reason='an edit turns the fields into plain text, or cuts one')
    def it_keeps_a_field_that_spans_paragraphs_when_it_is_forced(
            self, text, position, inserted, parts):
        paragraph = Paragraph(_p_with_fields(text), None)
        paragraph.insert_text(position, 'x', force=True)
        assert _with_fields(paragraph) == inserted
        body = element('w:body')
        body.append(_p_with_fields(text))
        paras = Paragraph(body[0], None).split(position, force=True)
        assert [_with_fields(para) for para in paras] == parts

    @pytest.mark.parametrize('one_run', [False, True])
    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_makes_plain_text_of_a_field_with_another_in_its_code(
            self, one_run):
        paragraph = Paragraph(
            _p_with_fields('{IF{REF|1}=1|12}', one_run), None)
        with pytest.raises(ValueError):
            paragraph.replace_text('12', '13')
        assert _with_fields(paragraph) == '{IF{REF|1}=1|12}'
        paragraph.replace_text('12', '13', force=True)
        assert _with_fields(paragraph) == '13'

    @pytest.mark.parametrize('edit', [
        lambda p: p.split(5, force=True)[1],
        lambda p: p.insert_text(5, 'x', force=True),
    ])
    @pytest.mark.xfail(
        raises=(AssertionError, TypeError),
        reason='an edit turns the fields into plain text')
    def it_keeps_its_fields_when_force_is_not_needed(self, edit):
        body = element('w:body')
        body.append(_p_with_fields('Page {PAGE|10} of'))
        assert '{PAGE|10}' in _with_fields(edit(Paragraph(body[0], None)))

    def it_keeps_a_note_with_the_text_before_it_when_split(self):
        body = element(
            'w:body/w:p/(w:r/w:t"ab",w:r/w:footnoteReference{w:id=2},'
            'w:r/w:t"cd")')
        paras = Paragraph(body[0], None).split(2)
        assert [para._p.xml for para in paras] == [
            xml('w:p/(w:r/w:t"ab",w:r/w:footnoteReference{w:id=2})'),
            xml('w:p/w:r/w:t"cd"')]

    def it_leaves_its_fields_in_place_after_an_edit_that_changes_nothing(
            self, field_no_change_fixture):
        paragraph, edit = field_no_change_fixture
        edit(paragraph)
        assert paragraph._p.xml == xml(PAGE_FIELD)

    def it_keeps_a_field_that_is_built_with_new_runs(self):
        paragraph = Document().add_paragraph()
        run = paragraph.add_run()
        run.add_fldChar('begin')
        run.add_instrText(' PAGE ')
        run.add_fldChar('separate')
        paragraph.add_run('1').add_fldChar('end')
        assert len(paragraph._p.xpath('.//w:fldChar')) == 3

    def it_knows_its_alignment_value(self, alignment_get_fixture):
        paragraph, expected_value = alignment_get_fixture
        assert paragraph.alignment == expected_value

    def it_can_change_its_alignment_value(self, alignment_set_fixture):
        paragraph, value, expected_xml = alignment_set_fixture
        paragraph.alignment = value
        assert paragraph._p.xml == expected_xml

    def it_provides_access_to_its_paragraph_format(self, parfmt_fixture):
        paragraph, ParagraphFormat_, paragraph_format_ = parfmt_fixture
        paragraph_format = paragraph.paragraph_format
        ParagraphFormat_.assert_called_once_with(paragraph._element)
        assert paragraph_format is paragraph_format_

    def it_provides_access_to_the_runs_it_contains(self, runs_fixture):
        paragraph, expected_rs = runs_fixture
        runs = paragraph.runs
        assert [run._r for run in runs] == expected_rs

    def it_can_add_a_run_to_itself(self, add_run_fixture):
        paragraph, text, style, style_prop_, expected_xml = add_run_fixture
        run = paragraph.add_run(text, style)
        assert paragraph._p.xml == expected_xml
        assert isinstance(run, Run)
        assert run._r is paragraph._p.r_lst[0]
        if style:
            style_prop_.assert_called_once_with(style)

    def it_can_add_a_footnote(self, add_footnote_fixture):
        paragraph, document_, footnote_, num_format = add_footnote_fixture
        footnote = paragraph.add_footnote(num_format=num_format)
        document_._calculate_next_footnote_reference_id.assert_called_once_with(
            paragraph._p
        )
        assert footnote is footnote_

    def it_can_add_a_footnote_with_auto_paragraph(self, add_footnote_auto_para_fixture):
        paragraph, document_, footnote_, p_ = add_footnote_auto_para_fixture
        footnote = paragraph.add_footnote(auto_paragraph=True)
        # Verify that a paragraph was added to the footnote
        footnote_.add_paragraph.assert_called_once_with()
        # Verify that the paragraph style was set
        assert p_.style == 'Footnote Text'

    def it_can_add_an_endnote(self, add_endnote_fixture):
        paragraph, document_, endnote_, section_endnote, num_format = (
            add_endnote_fixture
        )
        endnote = paragraph.add_endnote(
            section_endnote=section_endnote, num_format=num_format
        )
        document_._calculate_next_endnote_reference_id.assert_called_once_with(
            paragraph._p
        )
        assert endnote is endnote_

    def it_can_add_an_endnote_with_auto_paragraph(self, add_endnote_auto_para_fixture):
        paragraph, document_, endnote_, p_ = add_endnote_auto_para_fixture
        endnote = paragraph.add_endnote(auto_paragraph=True)
        # Verify that a paragraph was added to the endnote
        endnote_.add_paragraph.assert_called_once_with()
        # Verify that the paragraph style was set
        assert p_.style == 'Endnote Text'

    def it_can_insert_a_paragraph_before_itself(self, insert_before_fixture):
        text, style, paragraph_, add_run_calls = insert_before_fixture
        paragraph = Paragraph(None, None)

        new_paragraph = paragraph.insert_paragraph_before(text, style)

        paragraph._insert_paragraph_before.assert_called_once_with(paragraph)
        assert new_paragraph.add_run.call_args_list == add_run_calls
        assert new_paragraph.style == style
        assert new_paragraph is paragraph_

    def it_can_remove_its_content_while_preserving_formatting(
            self, clear_fixture):
        paragraph, expected_xml = clear_fixture
        _paragraph = paragraph.clear()
        assert paragraph._p.xml == expected_xml
        assert _paragraph is paragraph

    def it_inserts_a_paragraph_before_to_help(self, _insert_before_fixture):
        paragraph, body, expected_xml = _insert_before_fixture
        new_paragraph = paragraph._insert_paragraph_before()
        assert isinstance(new_paragraph, Paragraph)
        assert body.xml == expected_xml

    # fixtures -------------------------------------------------------

    @pytest.fixture(params=[
        ('w:p', None,     None,     'w:p/w:r'),
        ('w:p', 'foobar', None,     'w:p/w:r/w:t"foobar"'),
        ('w:p', None,     'Strong', 'w:p/w:r'),
        ('w:p', 'foobar', 'Strong', 'w:p/w:r/w:t"foobar"'),
    ])
    def add_run_fixture(self, request, run_style_prop_):
        before_cxml, text, style, after_cxml = request.param
        paragraph = Paragraph(element(before_cxml), None)
        expected_xml = xml(after_cxml)
        return paragraph, text, style, run_style_prop_, expected_xml

    @pytest.fixture(params=[
        ('w:p/w:pPr/w:jc{w:val=center}', WD_ALIGN_PARAGRAPH.CENTER),
        ('w:p', None),
    ])
    def alignment_get_fixture(self, request):
        cxml, expected_alignment_value = request.param
        paragraph = Paragraph(element(cxml), None)
        return paragraph, expected_alignment_value

    @pytest.fixture(params=[
        ('w:p', WD_ALIGN_PARAGRAPH.LEFT,
         'w:p/w:pPr/w:jc{w:val=start}'),
        ('w:p/w:pPr/w:jc{w:val=left}', WD_ALIGN_PARAGRAPH.CENTER,
         'w:p/w:pPr/w:jc{w:val=center}'),
        ('w:p/w:pPr/w:jc{w:val=left}', None,
         'w:p/w:pPr'),
        ('w:p', None, 'w:p/w:pPr'),
    ])
    def alignment_set_fixture(self, request):
        initial_cxml, new_alignment_value, expected_cxml = request.param
        paragraph = Paragraph(element(initial_cxml), None)
        expected_xml = xml(expected_cxml)
        return paragraph, new_alignment_value, expected_xml

    @pytest.fixture(params=[
        ('w:p', 'w:p'),
        ('w:p/w:pPr', 'w:p/w:pPr'),
        ('w:p/w:r/w:t"foobar"', 'w:p'),
        ('w:p/(w:pPr, w:r/w:t"foobar")', 'w:p/w:pPr'),
    ])
    def clear_fixture(self, request):
        initial_cxml, expected_cxml = request.param
        paragraph = Paragraph(element(initial_cxml), None)
        expected_xml = xml(expected_cxml)
        return paragraph, expected_xml

    @pytest.fixture(params=[
        (None,  None),
        ('Foo', None),
        (None,  'Bar'),
        ('Foo', 'Bar'),
    ])
    def insert_before_fixture(self, request, _insert_paragraph_before_, add_run_):
        text, style = request.param
        paragraph_ = _insert_paragraph_before_.return_value
        add_run_calls = [] if text is None else [call(text)]
        paragraph_.style = None
        return text, style, paragraph_, add_run_calls

    @pytest.fixture(params=[
        ('w:body/w:p{id=42}', 'w:body/(w:p,w:p{id=42})')
    ])
    def _insert_before_fixture(self, request):
        body_cxml, expected_cxml = request.param
        body = element(body_cxml)
        paragraph = Paragraph(body[0], None)
        expected_xml = xml(expected_cxml)
        return paragraph, body, expected_xml

    @pytest.fixture
    def parfmt_fixture(self, ParagraphFormat_, paragraph_format_):
        paragraph = Paragraph(element('w:p'), None)
        return paragraph, ParagraphFormat_, paragraph_format_

    @pytest.fixture
    def runs_fixture(self):
        p = element('w:p/(w:r/w:t"a",w:hyperlink/w:r/w:t"b",w:r/w:t"c")')
        paragraph = Paragraph(p, None)
        r, hyperlink, r_2 = p
        return paragraph, [r, hyperlink[0], r_2]

    @pytest.fixture
    def style_get_fixture(self, part_prop_):
        style_id = 'Foobar'
        p_cxml = 'w:p/w:pPr/w:pStyle{w:val=%s}' % style_id
        paragraph = Paragraph(element(p_cxml), None)
        style_ = part_prop_.return_value.get_style.return_value
        return paragraph, style_id, style_

    @pytest.fixture(params=[
        ('w:p',                                 'Heading 1', 'Heading1',
         'w:p/w:pPr/w:pStyle{w:val=Heading1}'),
        ('w:p/w:pPr',                           'Heading 1', 'Heading1',
         'w:p/w:pPr/w:pStyle{w:val=Heading1}'),
        ('w:p/w:pPr/w:pStyle{w:val=Heading1}',  'Heading 2', 'Heading2',
         'w:p/w:pPr/w:pStyle{w:val=Heading2}'),
        ('w:p/w:pPr/w:pStyle{w:val=Heading1}',  'Normal',    None,
         'w:p/w:pPr'),
        ('w:p',                                 None,        None,
         'w:p/w:pPr'),
    ])
    def style_set_fixture(self, request, part_prop_):
        p_cxml, value, style_id, expected_cxml = request.param
        paragraph = Paragraph(element(p_cxml), None)
        part_prop_.return_value.get_style_id.return_value = style_id
        expected_xml = xml(expected_cxml)
        return paragraph, value, expected_xml

    @pytest.fixture(params=[
        ('w:p', ''),
        ('w:p/w:r', ''),
        ('w:p/w:r/w:t', ''),
        ('w:p/w:r/w:t"foo"', 'foo'),
        ('w:p/w:r/(w:t"foo", w:t"bar")', 'foobar'),
        ('w:p/w:r/(w:t"fo ", w:t"bar")', 'fo bar'),
        ('w:p/w:r/(w:t"foo", w:tab, w:t"bar")', 'foo\tbar'),
        ('w:p/w:r/(w:t"foo", w:br,  w:t"bar")', 'foo\nbar'),
        ('w:p/w:r/(w:t"foo", w:cr,  w:t"bar")', 'foo\rbar'),
        ('w:p/(w:ins/w:r/w:t"(f)", w:r/w:t" foo")', '(f) foo'),
        ('w:p/(w:r/w:t"foo", w:moveTo/w:r/w:t" bar")', 'foo bar'),
        ('w:p/(w:r/w:t"foo", w:del/w:r/w:delText" bar")', 'foo'),
        ('w:p/(w:moveFrom/w:r/w:t"bar ", w:r/w:t"foo")', 'foo'),
    ])
    def text_get_fixture(self, request):
        p_cxml, expected_text_value = request.param
        paragraph = Paragraph(element(p_cxml), None)
        return paragraph, expected_text_value

    @pytest.fixture(params=[
        (lambda p: p.add_run('d'),                        '  abc  d'),
        (lambda p: p.clear(),                             ''),
        (lambda p: p.remove_text(0, 2),                   'abc  '),
        (lambda p: p.replace_char('a', 'x'),              '  xbc  '),
        (lambda p: p.replace_chars(('a', 'x'), ('b', 'y')), '  xyc  '),
        (lambda p: p.insert_text(2, 'z'),                 '  zabc  '),
        (lambda p: p.replace_text('abc', 'def'),          '  def  '),
        (lambda p: p.lstrip(),                            'abc  '),
        (lambda p: p.rstrip(),                            '  abc'),
        (lambda p: p.strip(),                             'abc'),
        (lambda p: setattr(p, 'text', 'new'),             'new'),
        (lambda p: setattr(p, 'number', '1.'),            '1.  abc  '),
    ])
    def text_change_fixture(self, request):
        change, expected_text = request.param
        paragraph = Document().add_paragraph('  abc  ')
        return paragraph, change, expected_text

    @pytest.fixture(params=[
        lambda p: p.lstrip(),
        lambda p: p.rstrip(),
        lambda p: p.strip(),
    ])
    def strip_fixture(self, request):
        paragraph = Paragraph(element('w:p/w:r/(w:t"abc",w:drawing)'), None)
        return paragraph, request.param

    @pytest.fixture(params=[
        (lambda p: setattr(_t(p, 0), 'text', 'x'),            'xcd'),
        (lambda p: setattr(_t(p, 0), 'tag', qn('w:tab')),      '\tcd'),
        (lambda p: _r(p, 0).append(_new_t('e')),               'abecd'),
        (lambda p: _r(p, 0).insert(0, _new_t('e')),            'eabcd'),
        (lambda p: _r(p, 0).extend([_new_t('e')]),             'abecd'),
        (lambda p: _r(p, 0).remove(_t(p, 0)),                  'cd'),
        (lambda p: _r(p, 0).clear(),                           'cd'),
        (lambda p: _r(p, 0).__delitem__(0),                    'cd'),
        (lambda p: _r(p, 0).__setitem__(0, _new_t('e')),       'ecd'),
        (lambda p: _r(p, 0).replace(_t(p, 0), _new_t('e')),    'ecd'),
        (lambda p: _t(p, 0).addnext(_new_t('e')),              'abecd'),
        (lambda p: _t(p, 0).addprevious(_new_t('e')),          'eabcd'),
        (lambda p: p.remove(_r(p, 0)),                         'cd'),
        (lambda p: _r(p, 1).append(_t(p, 0)),                  'cdab'),
    ])
    def xml_change_fixture(self, request):
        change, expected_text = request.param
        paragraph = Paragraph(element('w:p/(w:r/w:t"ab",w:r/w:t"cd")'), None)
        return paragraph, change, expected_text

    @pytest.fixture(params=[
        (lambda sym: sym.set(qn('w:char'), '0026'),                  '\xb6'),
        (lambda sym: sym.attrib.__setitem__(qn('w:char'), '0026'),   '\xb6'),
        (lambda sym: sym.attrib.update({qn('w:char'): '0026'}),      '\xb6'),
        (lambda sym: sym.attrib.pop(qn('w:char')) and
            sym.set(qn('w:char'), '0026'),                          '\xb6'),
        (lambda sym: sym.attrib.__delitem__(qn('w:char')) or
            sym.set(qn('w:char'), '0026'),                          '\xb6'),
        (lambda sym: sym.attrib.clear() or
            sym.attrib.update({qn('w:font'): 'WP TypographicSymbols',
                               qn('w:char'): '0026'}),              '\xb6'),
    ])
    def symbol_change_fixture(self, request):
        change, expected_text = request.param
        p = element('w:p/w:r/w:sym{w:char=0024}')
        p.xpath('.//w:sym')[0].set(qn('w:font'), 'WP TypographicSymbols')
        return Paragraph(p, None), change, expected_text

    @pytest.fixture(params=[
        (PAGE_FIELD, 'Page 10'),
        ('w:p/(w:r/w:fldChar{w:fldCharType=begin},w:r/w:t"code",'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"result",'
         'w:r/w:fldChar{w:fldCharType=end})', 'result'),
        ('w:p/(w:r/w:fldChar{w:fldCharType=begin},w:r/w:t"code",'
         'w:r/w:fldChar{w:fldCharType=end},w:r/w:t"after")', 'after'),
        ('w:p/(w:r/(w:t"a",w:fldChar{w:fldCharType=begin},w:t"code",'
         'w:fldChar{w:fldCharType=separate},w:t"b",'
         'w:fldChar{w:fldCharType=end},w:t"c"))', 'abc'),
        ('w:p/(w:r/w:fldChar{w:fldCharType=begin},w:r/w:instrText" REF ",'
         'w:r/w:fldChar{w:fldCharType=begin},w:r/w:instrText" PAGE ",'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"inner",'
         'w:r/w:fldChar{w:fldCharType=end},'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"outer",'
         'w:r/w:fldChar{w:fldCharType=end})', 'outer'),
        # two fields in the code of another field
        ('w:p/(w:r/w:fldChar{w:fldCharType=begin},'
         'w:r/w:fldChar{w:fldCharType=begin},'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"one",'
         'w:r/w:fldChar{w:fldCharType=end},'
         'w:r/w:fldChar{w:fldCharType=begin},'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"two",'
         'w:r/w:fldChar{w:fldCharType=end},'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"outer",'
         'w:r/w:fldChar{w:fldCharType=end})', 'outer'),
        # text after a field with another field in its result
        ('w:p/(w:r/w:fldChar{w:fldCharType=begin},w:r/w:instrText" LINK ",'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"page ",'
         'w:r/w:fldChar{w:fldCharType=begin},w:r/w:instrText" PAGE ",'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"4",'
         'w:r/w:fldChar{w:fldCharType=end},'
         'w:r/w:fldChar{w:fldCharType=end},w:r/w:t" after")',
         'page 4 after'),
        # a field with no result in the result of another field
        ('w:p/(w:r/w:fldChar{w:fldCharType=begin},w:r/w:instrText" LINK ",'
         'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"a",'
         'w:r/w:fldChar{w:fldCharType=begin},w:r/w:instrText" XE ",'
         'w:r/w:fldChar{w:fldCharType=end},w:r/w:t"b",'
         'w:r/w:fldChar{w:fldCharType=end})', 'ab'),
        # the end of a field that starts in an earlier paragraph
        ('w:p/(w:r/w:fldChar{w:fldCharType=end},w:r/w:t"Chapter 1")',
         'Chapter 1'),
    ])
    def field_text_fixture(self, request):
        p_cxml, expected_text = request.param
        return Paragraph(element(p_cxml), None), expected_text

    @pytest.fixture(params=[
        lambda p: p.replace_char('Z', 'Y'),
        lambda p: p.replace_chars(('Z', 'Y'), ('X', 'W')),
        lambda p: p.replace_text('nope', 'x'),
        lambda p: p.insert_text(2, ''),
    ])
    def field_no_change_fixture(self, request):
        return Paragraph(element(PAGE_FIELD), None), request.param

    @pytest.fixture
    def text_set_fixture(self):
        paragraph = Paragraph(element('w:p'), None)
        paragraph.add_run('must not appear in result')
        new_text_value = 'foo\tbar\rbaz\n'
        expected_text_value = 'foo\tbar\rbaz\n'
        return paragraph, new_text_value, expected_text_value

    # fixture components ---------------------------------------------

    @pytest.fixture
    def add_run_(self, request):
        return method_mock(request, Paragraph, 'add_run')

    @pytest.fixture
    def document_part_(self, request):
        return instance_mock(request, DocumentPart)

    @pytest.fixture
    def _insert_paragraph_before_(self, request):
        return method_mock(request, Paragraph, '_insert_paragraph_before')

    @pytest.fixture
    def p_(self, request, r_, r_2_):
        return instance_mock(request, CT_P, r_lst=(r_, r_2_))

    @pytest.fixture
    def ParagraphFormat_(self, request, paragraph_format_):
        return class_mock(
            request, 'docx.text.paragraph.ParagraphFormat',
            return_value=paragraph_format_
        )

    @pytest.fixture
    def paragraph_format_(self, request):
        return instance_mock(request, ParagraphFormat)

    @pytest.fixture
    def part_prop_(self, request, document_part_):
        return property_mock(
            request, Paragraph, 'part', return_value=document_part_
        )

    @pytest.fixture
    def r_(self, request):
        return instance_mock(request, CT_R)

    @pytest.fixture
    def r_2_(self, request):
        return instance_mock(request, CT_R)

    @pytest.fixture
    def run_style_prop_(self, request):
        return property_mock(request, Run, 'style')

    # footnote and endnote fixtures ---------------------------------

    @pytest.fixture
    def document_(self, request):
        from docx.document import Document
        return instance_mock(request, Document)

    @pytest.fixture(params=[None, 'upperRoman'])
    def add_footnote_fixture(self, request, document_, footnote_, p_):
        num_format = request.param
        paragraph = Paragraph(p_, None)
        paragraph._parent = document_
        document_._calculate_next_footnote_reference_id.return_value = 1
        document_._add_footnote.return_value = footnote_
        p_.add_r.return_value = instance_mock(request, CT_R)
        return paragraph, document_, footnote_, num_format

    @pytest.fixture
    def add_footnote_auto_para_fixture(self, request, document_, footnote_, p_):
        from docx.text.paragraph import Paragraph as ParaProxy
        paragraph = Paragraph(p_, None)
        paragraph._parent = document_
        document_._calculate_next_footnote_reference_id.return_value = 1
        document_._add_footnote.return_value = footnote_
        p_.add_r.return_value = instance_mock(request, CT_R)

        # Mock the paragraph added to footnote
        footnote_para_ = instance_mock(request, ParaProxy)
        footnote_para_p_ = instance_mock(request, CT_P)
        footnote_para_r_ = instance_mock(request, CT_R)
        footnote_para_rPr_ = instance_mock(request, CT_RPr)

        footnote_.add_paragraph.return_value = footnote_para_
        object.__setattr__(footnote_para_, '_p', footnote_para_p_)
        footnote_para_p_.add_r.return_value = footnote_para_r_
        footnote_para_r_.get_or_add_rPr.return_value = footnote_para_rPr_

        return paragraph, document_, footnote_, footnote_para_

    @pytest.fixture(params=[
        (False, None),
        (True, 'lowerLetter'),
        (False, 'upperRoman')
    ])
    def add_endnote_fixture(self, request, document_, endnote_, p_, section_):
        section_endnote, num_format = request.param
        paragraph = Paragraph(p_, None)
        paragraph._parent = document_
        document_._calculate_next_endnote_reference_id.return_value = 1
        document_._add_endnote.return_value = endnote_
        document_.sections = [section_]
        p_.add_r.return_value = instance_mock(request, CT_R)
        return paragraph, document_, endnote_, section_endnote, num_format

    @pytest.fixture
    def add_endnote_auto_para_fixture(self, request, document_, endnote_, p_):
        from docx.text.paragraph import Paragraph as ParaProxy
        paragraph = Paragraph(p_, None)
        paragraph._parent = document_
        document_._calculate_next_endnote_reference_id.return_value = 1
        document_._add_endnote.return_value = endnote_
        p_.add_r.return_value = instance_mock(request, CT_R)

        # Mock the paragraph added to endnote
        endnote_para_ = instance_mock(request, ParaProxy)
        endnote_para_p_ = instance_mock(request, CT_P)
        endnote_para_r_ = instance_mock(request, CT_R)
        endnote_para_rPr_ = instance_mock(request, CT_RPr)

        endnote_.add_paragraph.return_value = endnote_para_
        object.__setattr__(endnote_para_, '_p', endnote_para_p_)
        endnote_para_p_.add_r.return_value = endnote_para_r_
        endnote_para_r_.get_or_add_rPr.return_value = endnote_para_rPr_

        return paragraph, document_, endnote_, endnote_para_

    @pytest.fixture
    def footnote_(self, request):
        from docx.footnotes import Footnote
        return instance_mock(request, Footnote)

    @pytest.fixture
    def endnote_(self, request):
        from docx.endnotes import Endnote
        return instance_mock(request, Endnote)

    @pytest.fixture
    def section_(self, request):
        from docx.section import Section
        from docx.oxml.section import CT_SectPr
        sectPr = instance_mock(request, CT_SectPr)
        section = instance_mock(request, Section)
        object.__setattr__(section, '_sectPr', sectPr)
        return section


class DescribeParagraph_norm_left_indent(object):

    def it_knows_where_its_first_line_starts(self, indent_fixture):
        paragraph, expected_inches = indent_fixture
        assert paragraph.norm_left_indent.inches == expected_inches

    def it_keeps_the_indent_in_characters_of_a_style(self, chars_fixture):
        paragraph, expected_inches = chars_fixture
        assert round(paragraph.norm_left_indent.inches, 2) == expected_inches

    # fixtures -------------------------------------------------------

    # Word shows these indents. The default paragraph style has a font of
    # 12 points, so one character is 12 points.
    @pytest.fixture(params=[
        # DCMR 18-2424: the w:ind of the paragraph gives no w:leftChars, so
        # the 10.28 characters of the style stay
        ('A', '<w:ind w:left="718" w:hanging="718" w:hangingChars="299"/>', 1.71),
        # the w:ind of the paragraph gives its own w:leftChars
        ('A', '<w:ind w:left="3187" w:hanging="720" w:leftChars="1028"'
              ' w:hangingChars="300"/>', 1.71),
        # DCMR 11-2103: the font size of the style (10.5) is not the width
        # of a character
        ('C', '<w:ind w:left="800" w:hanging="800" w:hangingChars="400"/>', 0.6),
    ])
    def chars_fixture(self, request):
        from docx import Document
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls

        style_id, pPr_xml, expected_inches = request.param
        document = Document()
        document.styles['Normal'].element.append(parse_xml(
            '<w:rPr %s><w:sz w:val="24"/></w:rPr>' % nsdecls('w')))
        for style_xml in (
            '<w:style %s w:type="paragraph" w:styleId="One"><w:name w:val="One"/>'
            '<w:pPr><w:ind w:left="1978" w:hanging="540" w:leftChars="685"'
            ' w:hangingChars="257"/></w:pPr></w:style>',
            '<w:style %s w:type="paragraph" w:styleId="A"><w:name w:val="A"/>'
            '<w:basedOn w:val="One"/>'
            '<w:pPr><w:ind w:left="2699" w:leftChars="1028"/></w:pPr></w:style>',
            '<w:style %s w:type="paragraph" w:styleId="C"><w:name w:val="C"/>'
            '<w:pPr><w:ind w:left="630" w:hanging="270" w:leftChars="360"'
            ' w:hangingChars="270"/></w:pPr><w:rPr><w:sz w:val="21"/></w:rPr></w:style>',
        ):
            document.styles.element.append(parse_xml(style_xml % nsdecls('w')))
        paragraph = document.add_paragraph('Text.')
        paragraph._p.get_or_add_pPr().append(parse_xml(
            '<w:pStyle %s w:val="%s"/>' % (nsdecls('w'), style_id)))
        for child in parse_xml('<w:pPr %s>%s</w:pPr>' % (nsdecls('w'), pPr_xml)):
            paragraph._p.pPr.append(child)
        return paragraph, expected_inches

    # Aspose and LibreOffice show these indents. Style B has left 0.5,
    # hanging 0.25; style S is based on B and numbers at level 1 (left 1.0,
    # hanging 0.25); style Z is based on B, sets numId 0 and left 0.25;
    # style L numbers with no ilvl, thus at level 0 (left 0.5, hanging 0.25);
    # style T numbers at level 1 of a singleLevel list, which has level 0
    # only (left 1.0, hanging 0.25); style N has no indent and no list.
    @pytest.fixture(params=[
        ('S', '', 0.75),
        # numId 0 sets both indents to 0, over those of the styles
        ('S', '<w:numPr><w:numId w:val="0"/></w:numPr>', 0.0),
        ('B', '<w:numPr><w:numId w:val="0"/></w:numPr>', 0.0),
        ('S', '<w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="2880"/>', 2.0),
        ('S', '<w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:firstLine="360"/>', 0.25),
        ('Z', '', 0.25),
        # Word 16.0.20527 shows the level of the next two cases. The
        # paragraph gives only the numId: the ilvl comes from its style
        ('S', '<w:numPr><w:numId w:val="91"/></w:numPr>', 0.75),
        # the paragraph gives only the ilvl: the numId comes from its style
        ('L', '<w:numPr><w:ilvl w:val="1"/></w:numPr>', 0.75),
        # Word 16.0.20527 shows the indents of the next four cases. An item
        # at a level that a singleLevel list does not have gets the indent
        # of level 0, as it gets its label
        ('N', '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="92"/></w:numPr>', 0.75),
        ('T', '', 0.75),
        ('T', '<w:numPr><w:ilvl w:val="2"/></w:numPr>', 0.75),
        # in a list of a different type, such an item gets no indent of
        # the list
        ('N', '<w:numPr><w:ilvl w:val="2"/><w:numId w:val="91"/></w:numPr>', 0.0),
    ])
    def indent_fixture(self, request):
        from docx import Document
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls

        style_id, pPr_xml, expected_inches = request.param
        document = Document()
        numbering = document.part.numbering_part.element
        add_abstractNum(numbering, parse_xml(
            '<w:abstractNum %s w:abstractNumId="91">'
            '  <w:multiLevelType w:val="multilevel"/>'
            '  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
            '    <w:lvlText w:val="%%1."/>'
            '    <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
            '  <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
            '    <w:lvlText w:val="%%2."/>'
            '    <w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>'
            '</w:abstractNum>' % nsdecls('w')
        ))
        add_abstractNum(numbering, parse_xml(
            '<w:abstractNum %s w:abstractNumId="92">'
            '  <w:multiLevelType w:val="singleLevel"/>'
            '  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
            '    <w:lvlText w:val="(%%1)"/>'
            '    <w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>'
            '</w:abstractNum>' % nsdecls('w')
        ))
        for numId in (91, 92):
            numbering.append(parse_xml(
                '<w:num %s w:numId="%d"><w:abstractNumId w:val="%d"/></w:num>'
                % (nsdecls('w'), numId, numId)
            ))
        for style_xml in (
            '<w:style %s w:type="paragraph" w:styleId="B"><w:name w:val="B"/>'
            '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:style>',
            '<w:style %s w:type="paragraph" w:styleId="S"><w:name w:val="S"/>'
            '<w:basedOn w:val="B"/><w:pPr><w:numPr><w:ilvl w:val="1"/>'
            '<w:numId w:val="91"/></w:numPr></w:pPr></w:style>',
            '<w:style %s w:type="paragraph" w:styleId="Z"><w:name w:val="Z"/>'
            '<w:basedOn w:val="B"/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr>'
            '<w:ind w:left="360"/></w:pPr></w:style>',
            '<w:style %s w:type="paragraph" w:styleId="L"><w:name w:val="L"/>'
            '<w:pPr><w:numPr><w:numId w:val="91"/></w:numPr></w:pPr></w:style>',
            '<w:style %s w:type="paragraph" w:styleId="T"><w:name w:val="T"/>'
            '<w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="92"/></w:numPr>'
            '</w:pPr></w:style>',
            '<w:style %s w:type="paragraph" w:styleId="N"><w:name w:val="N"/>'
            '</w:style>',
        ):
            document.styles.element.append(parse_xml(style_xml % nsdecls('w')))
        paragraph = document.add_paragraph('Text.')
        paragraph._p.get_or_add_pPr().append(parse_xml(
            '<w:pStyle %s w:val="%s"/>' % (nsdecls('w'), style_id)))
        for child in parse_xml('<w:pPr %s>%s</w:pPr>' % (nsdecls('w'), pPr_xml)):
            paragraph._p.pPr.append(child)
        return paragraph, expected_inches


_FIELD_MARKS = {
    type_: 'w:fldChar{w:fldCharType=%s}' % type_
    for type_ in ('begin', 'separate', 'end')
}
_FIELD_SIGNS = {'{': 'begin', '|': 'separate', '}': 'end'}


def _run_of(paragraph, text):
    """Return the run of *paragraph* that shows *text*."""
    return next(run for run in paragraph.runs if text and text in run.text)


def _p_with_fields(text, one_run=False):
    """
    A ``<w:p>`` with a run for each part of *text*, or *one_run* for them all.
    A complex field is written ``{code|result}`` in *text*. Each run has
    formatting, as Word writes it.
    """
    p = element('w:p')
    code = []
    for part in re.findall(r'[{|}]|[^{|}]+', text):
        r = p.r_lst[0] if one_run and p.r_lst else p.add_r()
        r.get_or_add_rPr()
        if part in _FIELD_SIGNS:
            fldChar = r._add_fldChar()
            fldChar.fldCharType = _FIELD_SIGNS[part]
            code = {'{': code + [True], '|': code[:-1] + [False],
                    '}': code[:-1]}[part]
        elif code and code[-1]:
            r._add_instrText().text = part
        else:
            r.add_t(part)
    return p


def _with_fields(paragraph):
    """
    The text of *paragraph* with each complex field as ``{code|result}``.
    """
    signs = {type_: sign for sign, type_ in _FIELD_SIGNS.items()}
    return ''.join(
        signs[e.fldCharType] if e.tag == qn('w:fldChar') else e.text or ''
        for e in paragraph._p.iter(
            qn('w:fldChar'), qn('w:instrText'), qn('w:t')))


def _run_with(texts, kept):
    """
    The cxml of a paragraph with one run: *kept* between two *texts*, or only
    the text when *texts* is a string.
    """
    if not isinstance(texts, tuple):
        return 'w:p/w:r/w:t"%s"' % texts
    before, after = ('w:t"%s"' % text if text else None for text in texts)
    return 'w:p/w:r/(%s)' % ','.join(filter(None, (before, kept, after)))


def _document_with_fields():
    document = Document()
    document.add_paragraph('Item', 'List Number')
    document.element.body.insert(0, element(PAGE_FIELD))
    return document


def _read(paragraph):
    paragraph.text, paragraph.number, paragraph.style
    [run.text for run in paragraph.runs]
    return paragraph


def _num_format(lvl):
    return lvl.find(qn('w:numFmt')).get(qn('w:val'))


def _r(p, idx):
    return p.xpath('./w:r')[idx]


def _t(p, idx):
    return p.xpath('./w:r/w:t')[idx]


def _new_t(text):
    t = OxmlElement('w:t')
    t.text = text
    return t


def _new_r(text):
    r = OxmlElement('w:r')
    r.append(_new_t(text))
    return r
