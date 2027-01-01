# encoding: utf-8

"""Unit test suite for editing the text of a paragraph"""

from __future__ import absolute_import, division, print_function, unicode_literals

from docx import Document
from docx.oxml.ns import nsmap, qn
from docx.oxml.text import paragraph as oxml_paragraph
from docx.text.paragraph import Paragraph
from docx.text.run import Run

import pytest

from ..unitutil.cxml import element, xml


_WITH_HYPERLINK = (
    'w:p/(w:r/w:t"ab",w:hyperlink{r:id=rId1}/w:r/w:t"cd",w:r/w:t"ef")')


class DescribeParagraphEditing(object):
    """
    In the tests, ``*bold*`` is bold text and ``|`` is between two runs.
    """

    @pytest.mark.parametrize('position, expected', [
        (0, 'xab|*cd*|ef'),
        (1, 'axb|*cd*|ef'),
        # text between two runs goes to the first one
        (2, 'abx|*cd*|ef'),
        (3, 'ab|*cxd*|ef'),
        (6, 'ab|*cd*|efx'),
    ])
    def it_inserts_text_with_the_formatting_around_it(self, position, expected):
        paragraph = _paragraph('ab|*cd*|ef')
        assert paragraph.insert_text(position, 'x') is paragraph
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('args, expected', [
        ({'start': 0, 'end': 1}, 'b|*cd*|ef'),
        ({'start': 3, 'end': 4}, 'ab|*c*|ef'),
        ({'start': 1, 'end': 5}, 'a|f'),
        ({'start': 1, 'end': 3}, 'a|*d*|ef'),
        # a run left without text goes
        ({'start': 2, 'end': 4}, 'ab|ef'),
        ({'end': 3},             '*d*|ef'),
        ({'start': 3},           'ab|*c*'),
        ({},                     ''),
    ])
    def it_removes_text_and_keeps_the_formatting_of_the_rest(
            self, args, expected):
        paragraph = _paragraph('ab|*cd*|ef')
        assert paragraph.remove_text(**args) is paragraph
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('old, new, expected', [
        ('b',     'xyz', 'axyz|*caxyz*|axyz'),
        ('c',     'x',   'ab|*xab*|ab'),
        ('ab',    'x',   'x|*cx*|x'),
        # text that spans runs goes to the run where it starts
        ('bc',    'x',   'ax|*ab*|ab'),
        ('bcaba', 'x',   'ax|b'),
        ('z',     'x',   'ab|*cab*|ab'),
    ])
    def it_replaces_each_occurrence_of_a_text(self, old, new, expected):
        paragraph = _paragraph('ab|*cab*|ab')
        assert paragraph.replace_text(old, new) is paragraph
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('strip, chars, expected', [
        ('strip',  None,  'a |* b*'),
        ('lstrip', None,  'a |* b *| \t'),
        ('rstrip', None,  '\t| a |* b*'),
        ('strip',  '\t',  ' a |* b *| '),
        ('lstrip', ' \ta', '*b *| \t'),
        ('rstrip', ' \tb', '\t| a'),
        ('strip',  'x',   '\t| a |* b *| \t'),
        ('strip',  ' \tab', ''),
    ])
    def it_strips_its_text_and_removes_the_runs_left_empty(
            self, strip, chars, expected):
        paragraph = _paragraph('\t| a |* b *| \t')
        assert getattr(paragraph, strip)(chars) is paragraph
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('positions, expected', [
        ((1,),       ['a', 'b|*cd*|ef']),
        ((2,),       ['ab', '*cd*|ef']),
        ((3,),       ['ab|*c*', '*d*|ef']),
        ((1, 3, 5),  ['a', 'b|*c*', '*d*|e', 'f']),
        ((2, 4),     ['ab', '*cd*', 'ef']),
    ])
    def it_splits_into_paragraphs_that_keep_the_formatting(
            self, positions, expected):
        body = element(
            'w:body/(%s,w:p/w:r/w:t"next")' % _cxml(
                'ab|*cd*|ef', 'w:pPr/w:jc{w:val=center}'))
        paragraph = Paragraph(body[0], None)

        paragraphs = paragraph.split(*positions)

        assert paragraphs[0] is paragraph
        assert [_runs(p) for p in paragraphs] == expected
        assert [p._p for p in paragraphs] == list(body)[:-1]
        assert all(len(p._p.xpath('w:pPr/w:jc')) == 1 for p in paragraphs)

    def it_replaces_its_line_breaks_with_spaces(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/(w:t"a",w:br,w:t"b"),w:r/(w:br,w:t"c"))'), None)
        paragraph.remove_new_line_breaks
        # a space at the edge of a w:t needs xml:space (17.3.3.31)
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:t{xml:space=preserve}"a b",'
            'w:r/w:t{xml:space=preserve}" c")')

    @pytest.mark.parametrize('text, expected', [
        ('',                       'EMPTY'),
        (' \t ',                   'EMPTY'),
        (' ab\t',                  'ab'),
        ('abcdefghij klmnopqrs',   'abcdefghij klmnopqrs'),
        ('abcdefghij klmnopqrst',  'abcdefghij klmnopqrs...'),
    ])
    def it_shows_the_start_of_its_text_when_debugging(self, text, expected):
        paragraph = Paragraph(element('w:p'), None)
        run = paragraph.add_run(text)
        assert repr(paragraph) == '<p:"%s">' % expected.replace(
            'EMPTY', 'EMPTY PARAGRAPH')
        assert repr(run) == '<r:"%s">' % expected.replace('EMPTY', 'EMPTY RUN')


class DescribeParagraphEditing_Numbered(object):
    """
    A position in an edit is a position in ``run_text``. It never counts the
    list number, which ``text`` includes.
    """

    @pytest.mark.parametrize('text, old, new, expected', [
        ('shall not exceed', 'not', 'NOT', 'shall NOT exceed'),
        ('abcd',             'ab',  'X',   'Xcd'),
        ('abcd',             'c',   'X',   'abXd'),
        # the number of the paragraph is "1.\t"
        ('ab 1',             '1',   '9',   'ab 9'),
        ('ab',               '1.',  'X',   'ab'),
    ])
    def it_replaces_text_of_a_numbered_paragraph(
            self, text, old, new, expected):
        paragraph = _document_with_list(text).paragraphs[0]
        paragraph.replace_text(old, new)
        assert paragraph.run_text == expected

    @pytest.mark.parametrize('edit, expected', [
        (lambda p: p.insert_text(0, 'x'), 'xabcd'),
        (lambda p: p.insert_text(1, 'x'), 'axbcd'),
        (lambda p: p.insert_text(4, 'x'), 'abcdx'),
        (lambda p: p.remove_text(1, 3),   'ad'),
        (lambda p: p.remove_text(2),      'ab'),
        (lambda p: p.remove_text(),       ''),
    ], ids=['insert at start', 'insert', 'insert at end', 'remove',
            'remove to end', 'remove all'])
    def it_does_not_count_the_number_in_an_edit(self, edit, expected):
        paragraph = _document_with_list('abcd').paragraphs[0]
        edit(paragraph)
        assert paragraph.run_text == expected

    def it_does_not_count_the_number_in_a_split(self):
        paragraphs = _document_with_list('abcd').paragraphs[0].split(1, 3)
        assert [p.run_text for p in paragraphs] == ['a', 'bc', 'd']

    def it_raises_on_a_range_to_remove_that_is_longer_than_the_text(self):
        paragraph = _document_with_list('ab').paragraphs[0]
        with pytest.raises(ValueError):
            paragraph.remove_text(0, 4)

    @pytest.mark.xfail(raises=AssertionError, reason='the reason is not clear')
    @pytest.mark.parametrize('text', ['abc', ''])
    def it_says_that_a_position_does_not_count_the_number(self, text):
        paragraph = _document_with_list(text).paragraphs[0]
        with pytest.raises(ValueError) as error:
            paragraph.remove_text(0, len(paragraph.text))
        assert str(error.value) == (
            'position %d is not in run_text, which has %d characters and does '
            'not have the list number' % (len(text) + 3, len(text)))


class DescribeParagraphEditing_Structure(object):
    """
    What an edit does to the elements around the text.
    """

    @pytest.mark.parametrize('position, new_text, expected_cxml', [
        (1, '\t', 'w:p/w:r/(w:t"a",w:tab,w:t"b")'),
        (1, '\n', 'w:p/w:r/(w:t"a",w:br,w:t"b")'),
        (2, ' ',  'w:p/w:r/w:t{xml:space=preserve}"ab "'),
        (0, ' ',  'w:p/w:r/w:t{xml:space=preserve}" ab"'),
    ])
    def it_writes_whitespace_so_that_word_shows_it(
            self, position, new_text, expected_cxml):
        paragraph = Paragraph(element('w:p/w:r/w:t"ab"'), None)
        paragraph.insert_text(position, new_text)
        assert paragraph._p.xml == xml(expected_cxml)

    def it_keeps_a_space_that_an_edit_leaves_at_the_end(self):
        paragraph = Paragraph(element('w:p/w:r/w:t"a b"'), None)
        paragraph.remove_text(2, 3)
        assert paragraph._p.xml == xml('w:p/w:r/w:t{xml:space=preserve}"a "')

    @pytest.mark.parametrize('edit, expected_text, expected_link', [
        (lambda p: p.replace_text('cd', 'x'), 'abxef',   'x'),
        (lambda p: p.replace_text('bc', 'x'), 'axdef',   'd'),
        (lambda p: p.insert_text(2, 'x'),     'abxcdef', 'cd'),
        (lambda p: p.insert_text(3, 'x'),     'abcxdef', 'cxd'),
        (lambda p: p.remove_text(1, 3),       'adef',    'd'),
        (lambda p: p.replace_char('c', 'x'),  'abxdef',  'xd'),
    ], ids=['replace all', 'replace start', 'insert before', 'insert inside',
            'remove', 'replace_char'])
    def it_edits_the_text_of_a_hyperlink(
            self, edit, expected_text, expected_link):
        paragraph = Paragraph(element(_WITH_HYPERLINK), None)
        edit(paragraph)
        assert paragraph.text == expected_text
        assert [link.text for link in paragraph.hyperlinks] == [expected_link]

    def it_splits_inside_a_hyperlink(self):
        first, second = _split(_WITH_HYPERLINK, 3)
        assert (first.text, second.text) == ('abc', 'def')
        assert [link.text for link in first.hyperlinks] == ['c']
        assert [link.text for link in second.hyperlinks] == ['d']

    def it_splits_at_positions_in_any_order(self):
        paras = _split('w:p/w:r/w:t"abcd"', 3, 1, 3)
        assert [para.text for para in paras] == ['a', 'bc', 'd']

    @pytest.mark.parametrize('position', [-1, 0, 4, 5])
    def it_raises_on_a_split_that_leaves_a_part_empty(self, position):
        body = element('w:body/w:p/w:r/w:t"abcd"')
        with pytest.raises(ValueError):
            Paragraph(body[0], None).split(2, position)
        assert body.xml == xml('w:body/w:p/w:r/w:t"abcd"')

    def it_counts_the_list_items_again_after_a_split(self):
        document = _document_with_list('ab', 'c')
        assert [p.number for p in document.paragraphs] == ['1.\t', '2.\t']
        document.paragraphs[0].split(1)
        # the last one first: reading the new one makes it count again
        assert [p.number for p in reversed(document.paragraphs)] == [
            '3.\t', '2.\t', '1.\t']

    def it_raises_on_an_insert_inside_a_field_that_starts_the_text(self):
        paragraph = Paragraph(element(
            'w:p/w:r/(w:fldChar{w:fldCharType=begin},w:instrText"PAGE",'
            'w:fldChar{w:fldCharType=separate},w:t"10",'
            'w:fldChar{w:fldCharType=end})'), None)
        with pytest.raises(ValueError):
            paragraph.insert_text(1, 'x')

    @pytest.mark.parametrize('start, end', [(1, 1), (2, 1), (0, 3)])
    def it_raises_on_a_range_to_remove_that_is_empty_or_too_long(
            self, start, end):
        paragraph = Paragraph(element('w:p/w:r/w:t"ab"'), None)
        with pytest.raises(ValueError):
            paragraph.remove_text(start, end)
        assert paragraph.text == 'ab'

    @pytest.mark.xfail(raises=AssertionError, reason='the reason is not clear')
    @pytest.mark.parametrize('edit, message', [
        (lambda p: p.remove_text(1, 1), 'the range 1 to 1 is empty'),
        (lambda p: p.remove_text(2, 1), 'the range 2 to 1 is empty'),
        (lambda p: p.remove_text(3), 'the range 3 to 3 is empty'),
        (lambda p: p.remove_text(2, 9), 'position 9 is not in run_text'),
        (lambda p: p.remove_text(-1, 2), 'position -1 is not in run_text'),
        (lambda p: p.insert_text(4, 'x'), 'position 4 is not in run_text'),
        (lambda p: p.split(4), 'position 4 is not in run_text'),
        (lambda p: p.split(0), 'a split at position 0 leaves no text'),
        (lambda p: p.split(1, 3), 'a split at position 3 leaves no text'),
    ])
    def it_says_what_is_wrong_with_a_position(self, edit, message):
        paragraph = Paragraph(element('w:p/w:r/w:t"abc"'), None)
        with pytest.raises(ValueError) as error:
            edit(paragraph)
        assert message in str(error.value)
        assert paragraph.text == 'abc'

    def it_inserts_text_into_an_empty_paragraph(self):
        paragraph = Paragraph(element('w:p'), None)
        paragraph.insert_text(0, 'x')
        assert paragraph.text == 'x'

    def it_provides_access_to_an_empty_run_it_adds(self):
        paragraph = Paragraph(element('w:p'), None)
        run = paragraph.add_run()
        assert [r._r for r in paragraph.runs] == [run._r]

    def it_gives_the_new_paragraph_its_own_number_when_split(self):
        paragraph = _document_with_list('ab').paragraphs[0]
        assert paragraph.number == '1.\t'
        _, second = paragraph.split(1)
        assert second.number == '2.\t'

    def it_keeps_a_section_break_after_all_the_text_when_split(self):
        first, second = _split('w:p/(w:pPr/w:sectPr,w:r/w:t"abcd")', 2)
        assert not first._p.xpath('.//w:sectPr')
        assert len(second._p.xpath('.//w:sectPr')) == 1

    @pytest.mark.parametrize('start, end', [
        ('w:bookmarkStart{w:id=1,w:name=x}', 'w:bookmarkEnd{w:id=1}'),
        # a comment with only one of its range marks is not conformant
        # (17.13.4.5)
        ('w:commentRangeStart{w:id=1}',
         'w:commentRangeEnd{w:id=1},w:r/w:commentReference{w:id=1}'),
    ])
    def it_keeps_each_mark_of_a_range_next_to_its_text_when_split(
            self, start, end):
        cxml = 'w:p/(%s,w:r/w:t"ab",%s,w:r/w:t"cd")' % (start, end)
        assert _split_xml(cxml, 1) == xml(
            'w:body/(w:p/(%s,w:r/w:t"a"),w:p/(w:r/w:t"b",%s,w:r/w:t"cd"))' % (
                start, end))
        assert _split_xml(cxml, 3) == xml(
            'w:body/(w:p/(%s,w:r/w:t"ab",%s,w:r/w:t"c"),w:p/w:r/w:t"d")' % (
                start, end))

    @pytest.mark.parametrize('between, length', [
        ('w:hyperlink{r:id=rId1}/w:r/w:t"xy"',                    2),
        ('w:ins{w:id=1,w:author=A}/w:r/w:t"xy"',                  2),
        ('w:sdt/(w:sdtPr/w:id{w:val=7},w:sdtContent/w:r/w:t"xy")', 2),
        # deleted text is not in the text of the paragraph
        ('w:del{w:id=1,w:author=A}/w:r/w:delText"xy"',            0),
        ('w:moveFrom{w:id=1,w:author=A}/w:r/w:t"xy"',             0),
        ('w:dir{w:val=rtl}/w:r/w:t"xy"',                          2),
        ('w:bdo{w:val=rtl}/w:r/w:t"xy"',                          2),
        ('w:customXml{w:element=x}/w:r/w:t"xy"',                  2),
        # python-docx does not read the text of an equation
        ('m:oMath/m:r/m:t"xy"',                                   0),
        ('w:permStart{w:id=1},w:permEnd{w:id=1}',                 0),
        ('w:proofErr{w:type=spellStart},w:proofErr{w:type=spellEnd}', 0),
    ])
    def it_keeps_an_element_whole_and_in_place_when_split(
            self, between, length):
        cxml = 'w:p/(w:r/w:t"ab",%s,w:r/w:t"cd")' % between
        assert _split_xml(cxml, 1) == xml(
            'w:body/(w:p/w:r/w:t"a",w:p/(w:r/w:t"b",%s,w:r/w:t"cd"))' % between)
        assert _split_xml(cxml, 3 + length) == xml(
            'w:body/(w:p/(w:r/w:t"ab",%s,w:r/w:t"c"),w:p/w:r/w:t"d")' % between)

    @pytest.mark.parametrize('edit', [
        lambda p: p.remove_text(2, 4),
        lambda p: p.replace_chars(('c', ''), ('d', '')),
    ], ids=['remove_text', 'replace_chars'])
    def it_removes_a_hyperlink_with_the_last_of_its_text(self, edit):
        paragraph = Paragraph(element(_WITH_HYPERLINK), None)
        edit(paragraph)
        assert paragraph.text == 'abef'
        assert paragraph.hyperlinks == []

    @pytest.mark.parametrize('edit, expected_cxml', [
        (lambda p: p.strip(),
         'w:p/(w:r/w:t"ab",w:r/(w:rPr/w:b,w:t"c"))'),
        (lambda p: p.replace_text('bc ', 'x'), 'w:p/w:r/w:t"ax"'),
    ], ids=['strip', 'replace_text'])
    @pytest.mark.parametrize('wrapper', [
        'w:hyperlink{w:anchor=x}', 'w:ins{w:id=1,w:author=A}'])
    def it_removes_an_element_left_without_text(
            self, wrapper, edit, expected_cxml):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/(w:rPr/w:b,w:t"c"),%s/w:r/w:t" ")' %
            wrapper), None)
        edit(paragraph)
        assert paragraph._p.xml == xml(expected_cxml)

    def it_removes_a_run_that_a_replaced_character_leaves_empty(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/(w:rPr/w:b,w:t"c"))'), None)
        paragraph.replace_char('c', '')
        assert paragraph._p.xml == xml('w:p/w:r/w:t"ab"')

    def it_keeps_the_empty_runs_outside_the_text_it_removes(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:rPr/w:i,w:r/w:t"abcd",w:r/w:rPr/w:b)'), None)
        paragraph.remove_text(1, 3)
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:rPr/w:i,w:r/w:t"ad",w:r/w:rPr/w:b)')

    @pytest.mark.parametrize('type_', ['page', 'column'])
    def it_keeps_a_page_or_column_break_with_its_line_breaks_removed(
            self, type_):
        cxml = 'w:p/w:r/(w:t"a",w:br{w:type=%s},w:t"b")' % type_
        paragraph = Paragraph(element(cxml), None)
        paragraph.remove_new_line_breaks
        assert paragraph._p.xml == xml(cxml)

    def it_keeps_the_start_of_a_range_with_its_text_when_split(self):
        first, second = _split(
            'w:p/(w:r/w:t"ab",w:bookmarkStart{w:id=1,w:name=x},w:r/w:t"cd",'
            'w:bookmarkEnd{w:id=1})', 2)
        assert first._p.xml == xml('w:p/w:r/w:t"ab"')
        assert second._p.xml == xml(
            'w:p/(w:bookmarkStart{w:id=1,w:name=x},w:r/w:t"cd",'
            'w:bookmarkEnd{w:id=1})')

    def it_splits_inside_nested_elements(self):
        first, second = _split(
            'w:p/(w:pPr/w:jc{w:val=center},w:hyperlink{r:id=rId1}'
            '/w:ins{w:id=1,w:author=A}/w:r/(w:rPr/w:b,w:t"abcd"),'
            'w:r/w:t"ef")', 1)
        assert first._p.xml == xml(
            'w:p/(w:pPr/w:jc{w:val=center},w:hyperlink{r:id=rId1}'
            '/w:ins{w:id=1,w:author=A}/w:r/(w:rPr/w:b,w:t"a"))')
        assert second._p.xml == xml(
            'w:p/(w:pPr/w:jc{w:val=center},w:hyperlink{r:id=rId1}'
            '/w:ins{w:id=1,w:author=A}/w:r/(w:rPr/w:b,w:t"bcd"),w:r/w:t"ef")')

    def it_gives_no_id_to_the_second_part_of_a_split_content_control(self):
        first, second = _split(
            'w:p/w:sdt/(w:sdtPr/(w:tag{w:val=x},w:id{w:val=7}),'
            'w:sdtContent/w:r/w:t"ab")', 1)
        assert first._p.xpath('.//w:sdtPr/w:id/@w:val') == ['7']
        assert second._p.xpath('.//w:sdtPr/w:id') == []
        assert second._p.xpath('.//w:sdtPr/w:tag/@w:val') == ['x']

    def it_gives_no_paragraph_id_to_the_new_paragraph_when_split(self):
        w14 = '{http://schemas.microsoft.com/office/word/2010/wordml}'
        body = element('w:body/w:p{w:rsidR=00A1B2C3}/w:r/w:t"ab"')
        body[0].set(w14 + 'paraId', '1A')
        body[0].set(w14 + 'textId', '2B')
        first, second = Paragraph(body[0], None).split(1)
        assert first._p.get(w14 + 'paraId') == '1A'
        assert [name.split('}')[1] for name in second._p.attrib] == ['rsidR']

    def it_keeps_the_marks_in_a_hyperlink_that_loses_its_text(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:hyperlink{w:anchor=x}/(w:bookmarkStart{w:id=1,'
            'w:name=y},w:r/w:t"cd"),w:bookmarkEnd{w:id=1})'), None)
        paragraph.remove_text(2, 4)
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:t"ab",w:bookmarkStart{w:id=1,w:name=y},'
            'w:bookmarkEnd{w:id=1})')

    def it_keeps_a_hyperlink_that_still_shows_something(self):
        paragraph = Paragraph(element(
            'w:p/w:hyperlink{w:anchor=x}/(w:r/w:t"ab",w:r/w:drawing)'), None)
        paragraph.remove_text(0, 2)
        assert paragraph._p.xml == xml(
            'w:p/w:hyperlink{w:anchor=x}/w:r/w:drawing')

    @pytest.mark.parametrize('br', [
        'w:br', 'w:br{w:type=textWrapping}',
        'w:br{w:type=textWrapping,w:clear=all}',
        # the same as a w:br without attributes (17.3.3.4)
        'w:cr',
    ])
    def it_replaces_a_line_break_with_a_space_that_word_shows(self, br):
        paragraph = Paragraph(element('w:p/w:r/%s' % br), None)
        paragraph.remove_new_line_breaks
        assert paragraph._p.xml == xml('w:p/w:r/w:t{xml:space=preserve}" "')

    def it_leaves_the_hidden_part_of_a_field_out_of_the_text_of_the_runs(
            self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:fldChar{w:fldCharType=begin},w:r,w:r/w:instrText"X",'
            'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"1",'
            'w:r/w:fldChar{w:fldCharType=end})'), None)
        assert [run.text for run in paragraph.runs] == [
            '', '', '', '', '1', '']


class DescribeParagraphEditing_SeveralChanges(object):
    """
    An edit changes only the characters that differ. In the tests, ``*bold*``
    is bold text, ``|`` is between two runs and ``{CODE|result}`` is a field.
    """

    @pytest.mark.parametrize('kept', [
        'w:br{w:type=page}', 'w:br{w:type=column}', 'w:noBreakHyphen',
        'w:sym{w:font=Symbol,w:char=F0B7}', 'w:drawing',
        'w:footnoteReference{w:id=2}', 'w:tab',
    ])
    @pytest.mark.parametrize('edit', [
        lambda p: p.replace_char('a', 'bb'),
        lambda p: p.replace_chars(('a', 'c'), ('c', 'bb')),
        lambda p: p.replace_text('a', 'bb'),
    ], ids=['replace_char', 'replace_chars', 'replace_text'])
    def it_keeps_an_element_between_two_changes(self, edit, kept):
        paragraph = Paragraph(element(
            'w:p/w:r/(w:t"a",%s,w:t"a")' % kept), None)
        edit(paragraph)
        assert paragraph._p.xml == xml('w:p/w:r/(w:t"bb",%s,w:t"bb")' % kept)

    @pytest.mark.parametrize('kept', [
        'w:br{w:type=page}', 'w:noBreakHyphen', 'w:tab',
        'w:sym{w:font=Symbol,w:char=F0B7}',
    ])
    def it_keeps_an_element_whose_characters_are_in_the_new_text_of_a_run(
            self, kept):
        paragraph = Paragraph(element(
            'w:p/w:r/(w:t"a",%s,w:t"a")' % kept), None)
        run = paragraph.runs[0]
        run.text = run.text.replace('a', 'bb')
        assert paragraph._p.xml == xml('w:p/w:r/(w:t"bb",%s,w:t"bb")' % kept)

    @pytest.mark.parametrize('old, new, expected', [
        ('ab',   'AB',   'A|*Bc*|d'),
        ('bc',   'xy',   'a|*xy*|d'),
        ('abcd', 'aXcd', 'a|*Xc*|d'),
        # only what differs is replaced
        ('abc',  'abxc', 'a|*bxc*|d'),
        ('bcd',  'bd',   'a|*b*|d'),
        ('ab',   'ab',   'a|*bc*|d'),
    ])
    def it_keeps_the_formatting_of_the_text_that_stays(
            self, old, new, expected):
        paragraph = _paragraph('a|*bc*|d')
        paragraph.replace_text(old, new)
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('old, new, expected', [
        (' 10',   ' 10',   'Page {PAGE|10} of'),
        (' 1',    '\t1',   'Page\t{PAGE|10} of'),
        ('10 of', '10 in', 'Page {PAGE|10} in'),
        # new text for a part of a field and the text around it replaces it
        (' 10 ',  'abcd',  'Pageabcdof'),
        ('10 ',   'x',     'Page xof'),
    ])
    def it_keeps_a_field_whose_result_stays(self, old, new, expected):
        paragraph = Paragraph(element('w:p/(%s)' % _PAGE), None)
        paragraph.replace_text(old, new)
        assert _with_fields(paragraph) == expected

    def it_replaces_text_in_a_run_beside_a_picture_in_its_own_run(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/w:drawing,w:r/w:t"cd")'), None)
        paragraph.replace_text('bc', 'xy')
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:t"ax",w:r/w:drawing,w:r/w:t"yd")')

    def it_edits_a_long_paragraph_with_a_field_in_one_pass(self):
        paragraph = Paragraph(element(
            'w:p/(%s,%s)' % (_PAGE, ','.join(['w:r/w:t" a "'] * 300))), None)
        reads = []
        iter_runs = oxml_paragraph.iter_runs

        def count(*args):
            reads.append(1)
            return iter_runs(*args)

        with pytest.MonkeyPatch.context() as patch:
            patch.setattr(oxml_paragraph, 'iter_runs', count)
            paragraph.replace_char('a', 'b')
            paragraph.replace_text('b', 'cd')
            paragraph.strip()
        assert 0 < len(reads) < 40


class DescribeParagraphEditing_EdgesOfAChange(object):

    @pytest.mark.parametrize('strip, expected', [
        ('lstrip', 'w:p/(w:r/w:t"a",w:r/w:rPr/w:i,w:r/w:t"b",w:r/w:rPr/w:u)'),
        ('rstrip', 'w:p/(w:r/w:rPr/w:b,w:r/w:t"a",w:r/w:rPr/w:i,w:r/w:t"b")'),
        ('strip',  'w:p/(w:r/w:t"a",w:r/w:rPr/w:i,w:r/w:t"b")'),
    ])
    def it_strips_the_empty_runs_at_its_edges_only(self, strip, expected):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:rPr/w:b,w:r/w:t"a",w:r/w:rPr/w:i,w:r/w:t"b",'
            'w:r/w:rPr/w:u)'), None)
        getattr(paragraph, strip)()
        assert paragraph._p.xml == xml(expected)

    def it_inserts_before_a_field_that_ends_in_a_later_paragraph(self):
        mark = 'w:r/w:fldChar{w:fldCharType=%s}'
        cxml = '%s,w:r/w:instrText"TOC",%s,w:r/w:t"ab"' % (
            mark % 'begin', mark % 'separate')
        paragraph = Paragraph(element('w:p/(%s)' % cxml), None)
        paragraph.insert_text(0, 'x')
        assert paragraph.text == 'xab'
        assert len(paragraph._p.xpath('.//w:fldChar')) == 2

    @pytest.mark.parametrize('edit', [
        lambda p: p.replace_char('a', 'b'), lambda p: p.replace_char('z', 'b'),
        lambda p: p.replace_chars(('a', 'b'), ('b', 'c')),
        lambda p: p.insert_text(0, ''),
    ])
    def it_returns_the_paragraph_that_it_edited(self, edit):
        paragraph = Paragraph(element('w:p/w:r/w:t"ab"'), None)
        assert edit(paragraph) is paragraph

    @pytest.mark.parametrize('between', [
        'w:sdt/(w:sdtPr/w:id{w:val=7},w:sdtEndPr/w:rPr/w:b,'
        'w:sdtContent/w:r/w:t"cd")',
        'w:smartTag{w:element=x}/(w:smartTagPr,w:r/w:t"cd")',
    ])
    def it_keeps_an_element_with_properties_whole_when_split_before_it(
            self, between):
        body = element('w:body/w:p/(w:r/w:t"ab",%s)' % between)
        Paragraph(body[0], None).split(2)
        assert body.xml == xml('w:body/(w:p/w:r/w:t"ab",w:p/%s)' % between)

    @pytest.mark.parametrize('old, new, expected', [
        # new text beside the text that stays has the formatting of that text
        ('c',  'xc', 'ab|*xcd*'),
        ('b',  'bx', 'abx|*cd*'),
        ('cd', 'xcd', 'ab|*xcd*'),
    ])
    def it_adds_text_to_the_text_that_it_replaces(self, old, new, expected):
        paragraph = _paragraph('ab|*cd*')
        paragraph.replace_text(old, new)
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('replace', ['replace_char', 'replace_text'])
    def it_raises_on_an_empty_text_to_replace(self, replace):
        # it is found at every position, without end
        paragraph = Document().add_paragraph('abc')
        with pytest.raises(ValueError):
            getattr(paragraph, replace)('', 'x')
        assert paragraph.run_text == 'abc'

    def it_changes_nothing_when_one_of_the_texts_to_replace_is_empty(self):
        paragraph = Document().add_paragraph('abc')
        with pytest.raises(ValueError):
            paragraph.replace_chars(('a', 'b'), ('', 'x'))
        assert paragraph.run_text == 'abc'

    def it_finds_each_occurrence_after_the_end_of_the_one_before(self):
        paragraph = Document().add_paragraph('aaa')
        assert paragraph.replace_text('aa', 'b').text == 'ba'

    def it_adds_text_on_both_sides_of_one_character_of_a_run(self):
        paragraph = Paragraph(element(
            'w:p/w:r/(w:t"ab",w:br,w:t"c")'), None)
        paragraph.runs[0].text = 'ab\nxcy'
        assert paragraph._p.xml == xml('w:p/w:r/(w:t"ab",w:br,w:t"xcy")')

    def it_removes_an_empty_run_between_the_runs_it_removes(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/w:t"c",w:r/w:rPr/w:b,w:r/w:t"d",w:r/w:t"ef")'
        ), None)
        paragraph.remove_text(2, 4)
        assert paragraph._p.xml == xml('w:p/(w:r/w:t"ab",w:r/w:t"ef")')

    def it_removes_a_run_with_only_a_page_break_of_the_last_layout(self):
        # Word writes w:lastRenderedPageBreak where a page began, and ignores
        # it when it opens the document (17.3.3.13)
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/(w:lastRenderedPageBreak,w:t"cd"))'), None)
        paragraph.remove_text(2)
        assert paragraph._p.xml == xml('w:p/w:r/w:t"ab"')

    def it_finds_a_field_after_the_end_of_one_from_another_paragraph(self):
        cxml = 'w:p/(w:r/w:t"a",w:r/%s,%s)' % (_MARK % 'end', _PAGE)
        paragraph = Paragraph(element(cxml), None)
        with pytest.raises(ValueError):
            paragraph.insert_text(7, 'x')
        assert paragraph._p.xml == xml(cxml)


    @pytest.mark.parametrize('child, text', [
        ('w:br{w:type=page}',             '\n'),
        ('w:br{w:type=column}',           '\n'),
        ('w:noBreakHyphen',               '-'),
        ('w:sym{w:font=Symbol,w:char=F0B0}', '\u00b0'),
    ])
    @pytest.mark.parametrize('before, after', [
        ('x', ''), ('', 'x'), ('', '\tx')])
    def it_keeps_an_element_when_text_is_added_beside_it(
            self, child, text, before, after):
        cxml = 'w:p/w:r/(w:t"a",%s,w:t"c")' % child
        new = before + text + after
        for old, whole in ((text, new), ('a' + text, 'a' + new),
                           (text + 'c', new + 'c')):
            paragraph = Paragraph(element(cxml), None)
            paragraph.replace_text(old, whole)
            assert paragraph.run_text == 'a' + new + 'c'
            r = paragraph._p.r_lst[0]
            assert len(r.xpath(child.split('{')[0])) == 1
            kept = element('w:r/' + child)[0]
            assert dict(r.find(kept.tag).attrib) == dict(kept.attrib)


    @pytest.mark.parametrize('edit', [
        lambda p: p.replace_text('7', '8'),
        lambda p: p.replace_char('B', 'x'),
        lambda p: p.lstrip('\\u'),
        lambda p: p.replace_text('7 i', 'x'),
        lambda p: p.replace_text('a\\u', 'x'),
    ], ids=['text', 'character', 'strip', 'text across its end',
            'text across its start'])
    def it_does_not_edit_a_part_of_an_unknown_symbol(self, edit):
        paragraph = Paragraph(element(_UNKNOWN_SYMBOL), None)
        assert paragraph.run_text == 'a\\uF0B7 item'
        edit(paragraph)
        assert paragraph._p.xml == xml(_UNKNOWN_SYMBOL)

    @pytest.mark.parametrize('edit', [
        lambda p: p.insert_text(3, 'x'), lambda p: p.split(3),
        lambda p: p.remove_text(0, 3), lambda p: p.remove_text(6),
    ], ids=['insert', 'split', 'remove to it', 'remove from it'])
    def it_raises_on_a_position_inside_an_unknown_symbol(self, edit):
        paragraph = Paragraph(element(_UNKNOWN_SYMBOL), None)
        with pytest.raises(ValueError):
            edit(paragraph)
        assert paragraph._p.xml == xml(_UNKNOWN_SYMBOL)

    @pytest.mark.parametrize('edit, expected', [
        (lambda p: p.split(3, force=True), ['a\\u', 'F0B7 item']),
        (lambda p: p.insert_text(3, 'x', force=True), ['a\\uxF0B7 item']),
    ], ids=['split', 'insert'])
    def but_it_edits_inside_an_unknown_symbol_with_force(self, edit, expected):
        body = element('w:body/' + _UNKNOWN_SYMBOL)
        edit(Paragraph(body[0], None))
        assert [Paragraph(p, None).run_text for p in body] == expected

    def it_removes_a_part_of_an_unknown_symbol_with_force(self):
        paragraph = Paragraph(
            element('w:p/w:r/w:sym{w:font=Symbol,w:char=F0B7}'), None)
        with pytest.raises(ValueError):
            paragraph.remove_text(0, 2)
        paragraph.remove_text(0, 2, force=True)
        assert paragraph.run_text == 'F0B7'

    def it_keeps_a_known_symbol_when_it_makes_another_plain_text(self):
        known = 'w:sym{w:font=Symbol,w:char=F0B0}'
        body = element('w:body/w:p/w:r/(%s,w:sym{w:font=Symbol,w:char=F0B7})'
                       % known)
        Paragraph(body[0], None).split(3, force=True)
        assert body.xml == xml(
            'w:body/(w:p/w:r/(%s,w:t"\\u"),w:p/w:r/w:t"F0B7")' % known)

    def it_keeps_the_fields_when_it_makes_a_symbol_plain_text(self):
        body = element('w:body/w:p/(%s,%s' % (_PAGE, _UNKNOWN_SYMBOL[5:]))
        paragraph = Paragraph(body[0], None)
        paragraph.split(paragraph.run_text.index('F0B7'), force=True)
        assert len(body.xpath('.//w:fldChar')) == _PAGE.count('w:fldChar{')

    @pytest.mark.parametrize('edit, expected', [
        (lambda p: p.replace_text('\\uF0B7', '*'), 'a* item'),
        (lambda p: p.remove_text(1, 7), 'a item'),
        (lambda p: p.insert_text(1, 'x'), 'ax\\uF0B7 item'),
        (lambda p: p.insert_text(7, 'x'), 'a\\uF0B7x item'),
    ])
    def but_it_edits_a_whole_symbol_and_the_text_beside_it(
            self, edit, expected):
        paragraph = Paragraph(element(_UNKNOWN_SYMBOL), None)
        edit(paragraph)
        assert paragraph.run_text == expected

    @pytest.mark.parametrize('inside', [(0, 2), (2, 5), (3, 5), (0, 4)])
    @pytest.mark.parametrize('wrapper', [
        'w:hyperlink{w:anchor=x}', 'w:sdt/w:sdtContent'])
    def it_edits_the_text_after_a_field_that_crosses_an_edge(
            self, wrapper, inside):
        start, end = inside
        field = ['w:r/w:fldChar{w:fldCharType=begin}', 'w:r/w:instrText"X"',
                 'w:r/w:fldChar{w:fldCharType=separate}', 'w:r/w:t"cd"',
                 'w:r/w:fldChar{w:fldCharType=end}']
        parts = field[:start] + [
            '%s/(%s)' % (wrapper, ','.join(field[start:end]))] + field[end:]
        cxml = 'w:body/w:p/(w:r/w:t"ab",%s,w:r/w:t"ef")' % ','.join(parts)
        paragraph = Paragraph(element(cxml)[0], None)
        paragraph.replace_text('ef', 'gh')
        paragraph.insert_text(4, 'x')
        assert paragraph.run_text == 'abcdxgh'
        assert len(paragraph._p.xpath('.//w:fldChar')) == 3
        with pytest.raises(ValueError):
            paragraph.insert_text(3, 'x')
        assert [p.run_text for p in paragraph.split(4)] == ['abcd', 'xgh']

    @pytest.mark.parametrize('text, expected', [
        # the field comes before or after the removed text, not in it
        ('b', 'acd'), ('c', 'abd'), ('bc', 'ad')])
    def it_keeps_an_empty_field_at_the_edge_of_removed_text(
            self, text, expected):
        empty = ','.join(
            'w:r/w:fldChar{w:fldCharType=%s}' % type_
            for type_ in ('begin', 'separate', 'end'))
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"a",%s,w:r/w:t"bc",%s,w:r/w:t"d")' % (empty, empty)),
            None)
        paragraph.replace_char(text, '')
        assert paragraph.run_text == expected
        assert len(paragraph._p.xpath('.//w:fldChar')) == 6

    def it_reads_the_end_of_a_field_that_starts_in_an_earlier_paragraph(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"ab",'
            'w:r/w:fldChar{w:fldCharType=end},w:r/w:t"c")'), None)
        assert paragraph.run_text == 'abc'
        paragraph.replace_text('bc', 'x')
        assert paragraph.run_text == 'ax'

    @pytest.mark.parametrize('runs', [
        ['begin separate 12', 'end'], ['begin', 'separate 12', 'end'],
        ['begin separate 12 end'], ['begin separate', '12 end'],
    ])
    def it_inserts_after_a_field_whatever_runs_it_has(self, runs):
        cxml = 'w:p/(%s)' % ','.join(
            'w:r/(%s)' % ','.join(
                'w:t"12"' if part == '12' else _mark_cxml(part)
                for part in run.split()) for run in runs)
        paragraph = Paragraph(element(cxml), None)
        paragraph.insert_text(2, 'Q')
        assert paragraph.run_text == '12Q'
        assert paragraph._p.xpath(
            'count(.//w:t[.="Q"]/preceding::w:fldChar)') == 3

    def it_inserts_after_a_field_that_ends_after_another_in_its_run(self):
        begin, separate, end = map(_mark_cxml, ('begin', 'separate', 'end'))
        paragraph = Paragraph(element(
            'w:p/(w:r/(%s,%s),w:r/w:t"b",w:r/(%s,%s,%s))' % (
                begin, separate, begin, end, end)), None)
        paragraph.insert_text(1, 'Q')
        assert paragraph._p.xpath(
            'count(.//w:t[.="Q"]/preceding::w:fldChar)') == 5

    @pytest.mark.parametrize('kept, text', [
        ('w:sym{w:font=Wingdings,w:char=F0A8}', '\\uF0A8'),
        ('w:br{w:type=page}', '\n'), ('w:noBreakHyphen', '-'),
        ('w:tab{w:x=1}', '\t'),
    ])
    @pytest.mark.parametrize('cxml', [
        'w:p/w:r/(w:t"ab",%s,w:t"cd")', 'w:p/(w:r/w:t"ab",w:r/%s,w:r/w:t"cd")'])
    def it_keeps_an_element_between_two_parts_that_change(
            self, cxml, kept, text):
        paragraph = Paragraph(element(cxml % kept), None)
        paragraph.replace_text('ab%scd' % text, 'xyz%sw' % text)
        assert paragraph._p.xml == xml(
            (cxml % kept).replace('"ab"', '"xyz"').replace('"cd"', '"w"'))

    def it_inserts_before_a_field_whose_first_run_has_only_its_mark(self):
        field = ','.join('w:r/' + part for part in (
            _mark_cxml('begin'), 'w:instrText"X"', _mark_cxml('separate'),
            'w:t"12"', _mark_cxml('end')))
        paragraph = Paragraph(element('w:p/(%s)' % field), None)
        paragraph.insert_text(0, 'Q')
        assert paragraph.run_text == 'Q12'
        assert not paragraph._p.xpath(
            './/w:t[.="Q"]/preceding::w:fldChar')

    def it_inserts_before_an_open_field_at_the_end_of_the_text(self):
        begin, separate = map(_mark_cxml, ('begin', 'separate'))
        open_field = 'w:r/%s,w:r/w:instrText"TOC",w:r/%s' % (begin, separate)
        paragraph = Paragraph(
            element('w:p/(w:r/w:t"ab",%s)' % open_field), None)
        paragraph.insert_text(2, 'Q')
        assert paragraph._p.xml == xml('w:p/(w:r/w:t"abQ",%s)' % open_field)

    @pytest.mark.parametrize('mark, char', [
        ('w:tab', '\t'), ('w:noBreakHyphen', '-'), ('w:br', '\n')])
    @pytest.mark.parametrize('old, new', [('a%s', 'b%sX'), ('a%s', 'a%sX')])
    def it_adds_text_after_an_element_that_ends_each_replaced_text(
            self, mark, char, old, new):
        # each change stays in its own occurrence
        paragraph = Paragraph(element(
            'w:p/w:r/(w:t"a",%s,w:t"a",%s,w:t"c")' % (mark, mark)), None)
        text = paragraph.run_text
        paragraph.replace_text(old % char, new % char)
        assert paragraph.run_text == text.replace(old % char, new % char)

    @pytest.mark.parametrize('after', [
        ','.join('w:r/' + part for part in (
            'w:fldChar{w:fldCharType=begin}', 'w:instrText"X"',
            'w:fldChar{w:fldCharType=separate}', 'w:t"5"',
            'w:fldChar{w:fldCharType=end}')),
        'w:r/w:footnoteReference{w:id=2},w:r/w:t"b"',
        'w:hyperlink{w:anchor=x}/w:r/w:t"b"',
        'w:r/(w:rPr/w:b,w:t"b")',
    ], ids=['field', 'note', 'link', 'bold'])
    def it_adds_no_text_beyond_the_replaced_text(self, after):
        cxml = 'w:p/(w:r/(w:t"a",w:tab%s),%s)'
        paragraph = Paragraph(element(cxml % ('', after)), None)
        paragraph.replace_text('a\t', 'a\tX')
        assert paragraph._p.xml == xml(cxml % (',w:t"X"', after))

    @pytest.mark.parametrize('edit', [
        lambda p: p.replace_text('5, and', '5(a), and'),
        lambda p: setattr(p.runs[0], 'text', '5(a), and'),
    ])
    def it_adds_text_between_a_field_and_text_outside_the_field(self, edit):
        cxml = 'w:p/w:r/(%s,w:instrText"X",%s,w:t"5",%s,w:t"%%s")' % tuple(
            map(_mark_cxml, ('begin', 'separate', 'end')))
        paragraph = Paragraph(element(cxml % ', and'), None)
        edit(paragraph)
        assert paragraph._p.xml == xml(cxml % '(a), and')

    def it_keeps_a_field_between_two_parts_that_change(self):
        cxml = 'w:p/(w:r/w:t"%s",{}w:r/w:t"%s")'.format(''.join(
            'w:r/%s,' % part for part in (
                _mark_cxml('begin'), 'w:instrText"X"', _mark_cxml('separate'),
                'w:t"5"', _mark_cxml('end'))))
        paragraph = Paragraph(element(cxml % ('see', '.')), None)
        paragraph.replace_text('see5.', 'See5,')
        assert paragraph._p.xml == xml(cxml % ('See', ','))
        # an update of the field would bring the 5 back
        paragraph.replace_text('See5,', 'see6.')
        assert paragraph._p.xml == xml('w:p/w:r/w:t"see6."')

    def it_keeps_the_formatting_in_a_field_that_it_makes_plain_text(self):
        runs = 'w:r/w:t"%s",w:r/(w:rPr/w:b,w:t"%s")'
        paragraph = Paragraph(element('w:p/(%s,%s,w:r/%s)' % (
            ','.join('w:r/' + part for part in (
                _mark_cxml('begin'), 'w:instrText"X"',
                _mark_cxml('separate'))),
            runs % ('ab', 'cd'), _mark_cxml('end'))), None)
        paragraph.replace_text('bc', 'xy', force=True)
        assert paragraph._p.xml == xml('w:p/(%s)' % runs % ('ax', 'yd'))

    def it_adds_text_between_two_runs_to_the_first(self):
        cxml = 'w:p/(w:r/w:t"%s",w:r/(w:rPr/w:b,w:t"b"))'
        paragraph = Paragraph(element(cxml % 'a'), None)
        paragraph.replace_text('ab', 'aXb')
        assert paragraph._p.xml == xml(cxml % 'aX')

    def it_keeps_an_empty_run_before_the_removed_text(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"a",w:r/w:rPr/w:b,w:r/w:t"b",w:r/w:t"c")'), None)
        paragraph.remove_text(1, 2)
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:t"a",w:r/w:rPr/w:b,w:r/w:t"c")')

    def it_replaces_one_of_two_unknown_symbols(self):
        symbol = 'w:sym{w:font=Wingdings,w:char=%s}'
        paragraph = Paragraph(element(
            'w:p/w:r/(%s,%s)' % (symbol % 'F0A8', symbol % 'F0B8')), None)
        paragraph.replace_text('\\uF0A8\\uF0B8', '\\uF0B8')
        assert paragraph._p.xml == xml('w:p/w:r/' + symbol % 'F0B8')

    def it_edits_beside_a_field_mark_without_a_type(self):
        paragraph = Paragraph(
            element('w:p/w:r/(w:fldChar,w:t"x")'), None)
        paragraph.insert_text(0, 'y')
        assert paragraph.run_text == 'yx'


class DescribeParagraphEditing_Positions(object):
    """
    Where an insert puts its text, and which positions it accepts.
    """

    @pytest.mark.parametrize('position', [-1, 3, 100])
    def it_raises_on_an_insert_outside_the_text(self, position):
        paragraph = Paragraph(element('w:p/w:r/w:t"ab"'), None)
        with pytest.raises(ValueError):
            paragraph.insert_text(position, 'x')
        assert paragraph.text == 'ab'

    def it_raises_on_an_insert_beyond_the_text_of_a_list_item(self):
        paragraph = _document_with_list('abcd').paragraphs[0]
        with pytest.raises(ValueError):
            paragraph.insert_text(len(paragraph.text), 'x')

    def it_raises_on_a_negative_start_of_a_range_to_remove(self):
        paragraph = Paragraph(element('w:p/w:r/w:t"abcd"'), None)
        with pytest.raises(ValueError):
            paragraph.remove_text(-2)
        assert paragraph.text == 'abcd'

    @pytest.mark.parametrize('before', [
        'w:r/(w:rPr/w:vertAlign{w:val=superscript},w:footnoteRef)',
        'w:r/w:drawing', 'w:r/w:br{w:type=page}', 'w:r/w:rPr/w:b',
    ])
    def it_inserts_at_the_start_of_the_first_run_with_text(self, before):
        # a page break has a character, so the text goes after that
        position = 1 if 'w:br' in before else 0
        paragraph = Paragraph(element(
            'w:p/(%s,w:r/(w:rPr/w:i,w:t"ab"))' % before), None)
        paragraph.insert_text(position, 'x')
        in_break = 'w:p/(w:r/(w:br{w:type=page},w:t"x"),w:r/(w:rPr/w:i,w:t"ab"))'
        assert paragraph._p.xml == xml(
            in_break if position else
            'w:p/(%s,w:r/(w:rPr/w:i,w:t"xab"))' % before)

    def it_raises_on_an_insert_at_the_end_of_an_open_field(self):
        # as in the first paragraph of a table of contents
        cxml = 'w:p/(w:r/w:t"ab",w:r/%s,w:r/w:instrText"TOC",w:r/%s,w:r/w:t"c")' % (
            _MARK % 'begin', _MARK % 'separate')
        paragraph = Paragraph(element(cxml), None)
        with pytest.raises(ValueError):
            paragraph.insert_text(3, 'x')
        assert paragraph._p.xml == xml(cxml)
        paragraph.insert_text(3, 'x', force=True)
        assert _with_fields(paragraph) == 'ab{TOC|cx'


class DescribeParagraphEditing_ControlsThatShowData(object):
    """
    Word shows the data that a content control is linked to, such as the title
    of the document, and not the text in it.
    """

    @pytest.mark.parametrize('edit, expected', [
        (lambda p, **kw: p.replace_text('b', 'x', **kw), 'c ax d'),
        (lambda p, **kw: p.replace_char('b', 'x', **kw), 'c ax d'),
        (lambda p, **kw: p.replace_chars(('c', 'y'), ('b', 'x'), **kw),
         'y ax d'),
        (lambda p, **kw: p.insert_text(3, 'x', **kw), 'c axb d'),
        (lambda p, **kw: p.remove_text(0, 3, **kw), 'b d'),
        (lambda p, **kw: p.lstrip('c a', **kw), 'b d'),
        (lambda p, **kw: p.rstrip(' db', **kw), 'c a'),
        (lambda p, **kw: p.strip('c db', **kw), 'a'),
        (lambda p, **kw: p.split(3, **kw), 'c a'),
        (lambda p, **kw: p.split(1, 3, **kw), 'c'),
    ])
    @pytest.mark.parametrize('namespace', [
        nsmap['w'], 'http://schemas.microsoft.com/office/word/2012/wordml'])
    def it_changes_them_only_with_force(self, namespace, edit, expected):
        body = self._body()
        body.xpath('.//w:dataBinding')[0].tag = '{%s}dataBinding' % namespace
        paragraph = Paragraph(body[0], None)
        before = body.xml
        with pytest.raises(ValueError, match='shows data from elsewhere'):
            edit(paragraph)
        assert body.xml == before
        edit(paragraph, force=True)
        assert paragraph.run_text == expected
        assert not body.xpath('.//*[local-name()="dataBinding"]')

    @pytest.mark.parametrize('edit', [
        lambda run: setattr(run, 'text', 'x'),
        lambda run: setattr(run, 'text', ''),
        lambda run: run.clear(),
        lambda run: run.add_text('x'),
        lambda run: run.add_tab(),
        lambda run: run.add_break(),
        lambda run: run.add_symbol('F0B0', 'Symbol'),
    ])
    def it_does_not_change_a_run_in_them(self, edit):
        body = self._body()
        before = body.xml
        with pytest.raises(ValueError, match='shows data from elsewhere'):
            edit(Paragraph(body[0], None).runs[1])
        assert body.xml == before

    @pytest.mark.parametrize('text', ['', 'ab'])
    def it_accepts_the_same_text_for_a_run_in_them(self, text):
        run = Paragraph(self._body()[0], None).runs[1]
        run._r[0].text = text
        run.text = text
        assert len(run._r.xpath('ancestor::w:sdt//w:dataBinding')) == 1

    def it_unlinks_all_the_controls_around_the_text(self):
        body = element(
            'w:body/w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},w:sdtContent/w:p/'
            'w:sdt/(w:sdtPr/w:dataBinding{w:xpath=y},w:sdtContent/w:r/w:t"ab"'
            '))')
        paragraph = Paragraph(body.xpath('.//w:p')[0], None)
        paragraph.replace_text('b', 'x', force=True)
        assert not body.xpath('.//w:dataBinding')

    @pytest.mark.parametrize('edit', [
        lambda document, cell: setattr(cell, 'text', 'x'),
        lambda document, cell: cell.add_paragraph('x'),
        lambda document, cell: document.sdts['A'].add_paragraph('x'),
        lambda document, cell: cell.paragraphs[0].insert_paragraph_before('x'),
        lambda document, cell: cell.paragraphs[0].add_hyperlink('x', 'a://b'),
        lambda document, cell: cell.paragraphs[0].add_sdt('B', text='x'),
        lambda document, cell: cell.paragraphs[0].remove(),
        lambda document, cell: cell.paragraphs[0].remove_new_line_breaks,
        lambda document, cell: cell.paragraphs[0].split(1),
        lambda document, cell: cell.paragraphs[0].split(2),
        lambda document, cell: cell.paragraphs[0].replace_chars(
            ('q', 'x'), ('b', 'x')),
    ])
    def it_changes_nothing_in_a_table_in_them(self, edit):
        document = Document()
        table = document.add_table(1, 1)
        paragraph = table.cell(0, 0).paragraphs[0]
        paragraph.add_run('a\n')
        paragraph.add_run('bc')
        control = element(
            'w:sdt/(w:sdtPr/(w:tag{w:val=A},w:dataBinding{w:xpath=x}),'
            'w:sdtContent)')
        table._tbl.addprevious(control)
        control[1].append(table._tbl)
        before = document.element.xml
        with pytest.raises(ValueError, match='shows data from elsewhere'):
            edit(document, table.cell(0, 0))
        assert document.element.xml == before
        assert paragraph.add_run().text == ''

    def it_does_not_split_them_between_two_runs(self):
        body = element(
            'w:body/w:p/w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},'
            'w:sdtContent/(w:r/w:t"a",w:r/w:t"b"))')
        with pytest.raises(ValueError):
            Paragraph(body[0], None).split(1)

    def it_does_not_clear_a_control(self):
        document = Document()
        document.element.body.insert(0, element(
            'w:sdt/(w:sdtPr/(w:tag{w:val=A},w:dataBinding{w:xpath=x}),'
            'w:sdtContent/w:p/w:r/w:t"ab")'))
        control = document.sdts['A']
        with pytest.raises(ValueError):
            control.clear_content()
        assert control.text == 'ab'

    @pytest.mark.parametrize('edit', [
        lambda p: p.replace_text('b', 'b'),
        lambda p: p.replace_text('c', 'x'),
        lambda p: p.replace_text('c ab d', 'x ab y'),
        lambda p: p.replace_chars(('c', 'x'), ('d', 'y')),
        lambda p: p.insert_text(1, 'x'),
        lambda p: p.remove_text(0, 2),
        lambda p: p.strip('cd'),
        lambda p: p.split(1, 2, 4),
    ])
    def it_changes_the_text_around_them(self, edit):
        body = self._body()
        edit(Paragraph(body[0], None))
        (control,) = body.xpath('.//w:sdt')
        assert control.xpath('w:sdtPr/w:dataBinding')
        assert ''.join(control.xpath('.//w:t/text()')) == 'ab'

    @pytest.mark.parametrize('edit', [
        lambda p, **kw: p.insert_text(0, 'x', **kw),
        lambda p, **kw: p.split(1, **kw),
        lambda p, force=False: (
            force or p.clear(), p.replace_text('a', 'x', force)),
        lambda p, force=False: (
            force or p.add_run('x'), p.replace_text('a', 'x', force)),
        lambda p, force=False: (
            force or setattr(p, 'text', 'x'),
            p.replace_text('a', 'x', force)),
    ])
    @pytest.mark.parametrize('content', ['', '/w:r/w:t"ab"'])
    def it_does_not_change_a_paragraph_in_them(self, content, edit):
        body = element(
            'w:body/w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},'
            'w:sdtContent/w:p%s)' % content)
        paragraph = Paragraph(body.xpath('.//w:p')[0], None)
        before = body.xml
        with pytest.raises(ValueError):
            edit(paragraph)
        assert body.xml == before
        if content:
            edit(paragraph, force=True)
            assert not body.xpath('.//w:dataBinding')

    @pytest.mark.xfail(
        raises=(ValueError, AssertionError),
        reason='the end of a control counts as inside it')
    @pytest.mark.parametrize('force', [False, True])
    @pytest.mark.parametrize('after, expected', [
        ('', 'c abx'), (',w:r/w:t" d"', 'c abx d'),
        (',w:bookmarkEnd{w:id=1}', 'c abx')],
        ids=['last', 'before text', 'before a mark'])
    def it_inserts_text_after_them(self, after, expected, force):
        body = element(
            'w:body/w:p/(w:r/w:t"c ",w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},'
            'w:sdtContent/(w:r/w:t"a",w:r/(w:rPr/w:b,w:t"b"),w:r))%s)' % after)
        paragraph = Paragraph(body[0], None)
        paragraph.insert_text(4, 'x', force=force)
        assert paragraph.run_text == expected
        (control,) = body.xpath('.//w:sdt')
        assert control.xpath('w:sdtPr/w:dataBinding')
        assert ''.join(control.xpath('.//w:t/text()')) == 'ab'
        # with the formatting of the text before it
        assert control.getnext().xml == element('w:r/(w:rPr/w:b,w:t"x")').xml

    @pytest.mark.xfail(
        raises=ValueError, reason='the end of a control counts as inside it')
    def it_inserts_text_after_nested_ones(self):
        linked = 'w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},w:sdtContent/%s)'
        body = element('w:body/w:p/' + linked % (linked % 'w:r/w:t"ab"'))
        paragraph = Paragraph(body[0], None)
        paragraph.insert_text(2, 'x')
        assert paragraph.run_text == 'abx'
        assert body[0][-1].tag == qn('w:r')

    @pytest.mark.xfail(
        raises=ValueError, reason='the end of a control counts as inside it')
    @pytest.mark.parametrize('in_sdtPr, rPr, expected', [
        ('w:showingPlcHdr,', 'w:rStyle{w:val=PlaceholderText}', 'w:r/w:t"x"'),
        ('', 'w:b,w:rPrChange{w:id=1,w:author=A}/w:rPr',
         'w:r/(w:rPr/w:b,w:t"x")')],
        ids=['placeholder', 'tracked formatting'])
    def it_inserts_text_after_them_with_the_formatting_of_real_text(
            self, in_sdtPr, rPr, expected):
        body = element(
            'w:body/w:p/w:sdt/(w:sdtPr/(%sw:dataBinding{w:xpath=x}),'
            'w:sdtContent/w:r/(w:rPr/(%s),w:t"ab"))' % (in_sdtPr, rPr))
        Paragraph(body[0], None).insert_text(2, 'x')
        assert body[0][-1].xml == element(expected).xml

    @pytest.mark.xfail(raises=ValueError, reason='it is text in the control')
    def it_inserts_text_after_one_with_a_placeholder_in_it(self):
        body = element(
            'w:body/w:p/w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},w:sdtContent/'
            'w:sdt/(w:sdtPr/w:showingPlcHdr,w:sdtContent/'
            'w:r/(w:rPr/w:rStyle{w:val=PlaceholderText},w:t"ab")))')
        Paragraph(body[0], None).insert_text(2, 'x')
        assert body[0][-1].xml == element('w:r/w:t"x"').xml

    @pytest.mark.parametrize('inside, after', [
        ('w:r/%s,w:r/w:instrText"REF y",w:r/%s', 'w:r/w:t"c",w:r/%s'),
        ('w:r/%s,w:r/w:instrText"REF y"', 'w:r/%s,w:r/w:t"c",w:r/%s')],
        ids=['result', 'code'])
    def but_it_does_not_insert_text_in_a_field_that_leaves_one(
            self, inside, after):
        body = element((
            'w:body/w:p/(w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},w:sdtContent/('
            'w:r/w:t"ab",%s)),%s)' % (inside, after)) % tuple(
                map(_mark_cxml, ('begin', 'separate', 'end'))))
        before = body.xml
        with pytest.raises(ValueError, match='shows data from elsewhere'):
            Paragraph(body[0], None).insert_text(2, 'x')
        assert body.xml == before

    def and_it_does_not_insert_text_beside_a_paragraph_in_one(self):
        body = element(
            'w:body/w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},'
            'w:sdtContent/w:p/w:r/w:t"ab")')
        before = body.xml
        with pytest.raises(ValueError, match='shows data from elsewhere'):
            Paragraph(body.xpath('.//w:p')[0], None).insert_text(2, 'x')
        assert body.xml == before

    def but_it_does_not_insert_text_between_two_parts_of_one(self):
        linked = 'w:sdt/(w:sdtPr/w:dataBinding{w:xpath=x},w:sdtContent/%s)'
        body = element('w:body/w:p/' + linked % (
            '(%s,w:r/w:t"c")' % linked % 'w:r/w:t"ab"'))
        before = body.xml
        with pytest.raises(ValueError, match='shows data from elsewhere'):
            Paragraph(body[0], None).insert_text(2, 'x')
        assert body.xml == before

    def it_changes_them_after_the_document_unlinks_its_controls(self):
        document = Document()
        document.element.body.insert(0, self._body()[0])
        header = document.sections[0].header
        header.is_linked_to_previous = False
        header._element.append(self._body()[0])
        document.unlink_controls()
        for paragraph in document.paragraphs[0], header.paragraphs[-1]:
            paragraph.replace_text('b', 'x')
            assert paragraph.run_text == 'c ax d'

    # helpers --------------------------------------------------------

    @staticmethod
    def _body():
        return element(
            'w:body/w:p/(w:r/w:t"c ",w:sdt/('
            'w:sdtPr/w:dataBinding{w:xpath=x},w:sdtContent/w:r/w:t"ab"),'
            'w:r/w:t" d")')


class DescribeParagraphEditing_SplitAtAnEdge(object):

    @pytest.mark.parametrize('starts', [
        'w:bookmarkStart{w:id=1,w:name=x},w:proofErr{w:type=spellStart}',
        'w:commentRangeStart{w:id=1},w:permStart{w:id=2}',
        'w:moveToRangeStart{w:id=1,w:name=x}',
        'w:moveFromRangeStart{w:id=1,w:name=x}',
        'w:commentRangeStart{w:id=1}',
    ])
    def it_keeps_the_starts_of_ranges_with_the_text_after_them(self, starts):
        assert _split_xml(
            'w:p/(w:r/w:t"ab",%s,w:r/w:t"cd")' % starts, 2) == xml(
            'w:body/(w:p/w:r/w:t"ab",w:p/(%s,w:r/w:t"cd"))' % starts)

    @pytest.mark.parametrize('position, expected_cxml', [
        (2, 'w:body/(w:p/w:r/w:t"ab",w:p/(%s,w:r/w:t"ef"))'),
        (4, 'w:body/(w:p/(w:r/w:t"ab",%s),w:p/w:r/w:t"ef")'),
    ])
    @pytest.mark.parametrize('between', [
        'w:hyperlink{r:id=rId1}/w:r/w:t"cd"',
        'w:ins{w:id=1,w:author=A}/w:r/w:t"cd"',
        'w:sdt/(w:sdtPr/w:id{w:val=7},w:sdtContent/w:r/w:t"cd")',
        'w:smartTag{w:element=x}/w:r/w:t"cd"',
    ])
    def it_keeps_an_element_whole_when_split_at_its_edge(
            self, between, position, expected_cxml):
        assert _split_xml(
            'w:p/(w:r/w:t"ab",%s,w:r/w:t"ef")' % between, position) == xml(
            expected_cxml % between)

    @pytest.mark.parametrize('mark', ['w:del', 'w:ins', 'w:moveFrom'])
    def it_leaves_a_tracked_paragraph_mark_with_the_second_part(self, mark):
        mark += '{w:id=1,w:author=A}'
        assert _split_xml(
            'w:p/(w:pPr/(w:jc{w:val=center},w:rPr/(%s,w:b)),w:r/w:t"ab")' % mark,
            1) == xml(
            'w:body/(w:p/(w:pPr/(w:jc{w:val=center},w:rPr/w:b),w:r/w:t"a"),'
            'w:p/(w:pPr/(w:jc{w:val=center},w:rPr/(%s,w:b)),w:r/w:t"b"))' % mark)


class DescribeParagraphEditing_EmptyWrappers(object):

    @pytest.mark.parametrize('wrapper', [
        'w:hyperlink{w:anchor=x}', 'w:ins{w:id=1,w:author=A}',
        'w:moveTo{w:id=1,w:author=A}', 'w:smartTag{w:element=x}',
        'w:dir{w:val=rtl}', 'w:bdo{w:val=rtl}', 'w:customXml{w:element=x}',
        'w:hyperlink{w:anchor=x}/w:ins{w:id=1,w:author=A}',
    ])
    def it_removes_a_wrapper_with_its_last_text(self, wrapper):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",%s/w:r/w:t"cd")' % wrapper), None)
        paragraph.remove_text(2)
        assert paragraph._p.xml == xml('w:p/w:r/w:t"ab"')

    def it_keeps_a_content_control_that_loses_its_text(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:sdt/(w:sdtPr/w:id{w:val=7},'
            'w:sdtContent/w:r/w:t"cd"))'), None)
        paragraph.remove_text(2)
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:t"ab",w:sdt/(w:sdtPr/w:id{w:val=7},w:sdtContent))')


class DescribeParagraphEditing_SeveralTextsInARun(object):

    TWO = 'w:r/(w:t"b",w:tab,w:t"cde")'

    @pytest.mark.parametrize('position, expected', [
        (2, 'w:p/w:r/(w:t"b",w:tab,w:t"xcde")'),
        (3, 'w:p/w:r/(w:t"b",w:tab,w:t"cxde")'),
        (4, 'w:p/w:r/(w:t"b",w:tab,w:t"cdxe")'),
    ])
    def it_inserts_in_a_later_text_of_a_run(self, position, expected):
        paragraph = Paragraph(element('w:p/' + self.TWO), None)
        paragraph.insert_text(position, 'x')
        assert paragraph._p.xml == xml(expected)

    def it_splits_in_a_later_text_of_a_run(self):
        body = element('w:body/w:p/' + self.TWO)
        Paragraph(body[0], None).split(4)
        assert body.xml == xml(
            'w:body/(w:p/w:r/(w:t"b",w:tab,w:t"cd"),w:p/w:r/w:t"e")')

    @pytest.mark.parametrize('texts', ['w:t"a",w:t', 'w:t,w:t"a"', 'w:t,w:t'])
    def it_edits_a_run_with_an_empty_text_element(self, texts):
        paragraph = Paragraph(element('w:p/w:r/(%s)' % texts), None)
        paragraph.insert_text(0, 'x')
        assert paragraph._p.xpath('count(w:r/w:t)') == 1
        assert paragraph.text in ('xa', 'x')

    def it_inserts_in_the_first_empty_run(self):
        paragraph = Paragraph(
            element('w:p/(w:r/w:rPr/w:b,w:r/w:rPr/w:i)'), None)
        paragraph.insert_text(0, 'x')
        assert paragraph._p.xml == xml(
            'w:p/(w:r/(w:rPr/w:b,w:t"x"),w:r/w:rPr/w:i)')

    def it_reads_and_keeps_a_non_breaking_hyphen(self):
        paragraph = Paragraph(
            element('w:p/w:r/(w:t"a",w:noBreakHyphen,w:t"b")'), None)
        assert paragraph.text == 'a-b'
        paragraph.replace_text('b', 'c')
        assert paragraph._p.xml == xml(
            'w:p/w:r/(w:t"a",w:noBreakHyphen,w:t"c")')

    def it_keeps_an_empty_run_after_the_replaced_text(self):
        paragraph = Paragraph(
            element('w:p/(w:r/w:t"abc",w:r/w:rPr/w:i)'), None)
        paragraph.replace_text('bc', 'x')
        assert paragraph._p.xml == xml('w:p/(w:r/w:t"ax",w:r/w:rPr/w:i)')

    def it_keeps_the_end_properties_of_a_content_control_when_split(self):
        control = ('w:p/w:sdt/(w:sdtPr/w:id{w:val=7},w:sdtEndPr/w:rPr/w:b,'
                   'w:sdtContent/w:r/w:t"%s")')
        body = element('w:body/' + control % 'ab')
        Paragraph(body[0], None).split(1)
        assert len(body.xpath('w:p/w:sdt/w:sdtEndPr/w:rPr/w:b')) == 2

    def it_inserts_after_a_field_in_the_run_where_the_field_ends(self):
        mark = 'w:fldChar{w:fldCharType=%s}'
        cxml = ('w:p/(w:r/(%s,w:instrText"X"),w:r/(%s,%s,w:t"%%s"),w:r/w:t"c")'
                % (mark % 'begin', mark % 'separate', mark % 'end'))
        paragraph = Paragraph(element(cxml % 'b'), None)
        paragraph.insert_text(1, 'x')
        assert paragraph._p.xml == xml(cxml % 'bx')

    @pytest.mark.parametrize('edit', [
        lambda p: p.replace_text('a', 'x'), lambda p: p.insert_text(1, 'x'),
        lambda p: setattr(p.runs[0], 'text', 'x'),
    ])
    def it_edits_text_next_to_a_field_mark_without_its_start(self, edit):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"a",w:r/w:fldChar{w:fldCharType=separate})'), None)
        edit(paragraph)
        assert 'x' in paragraph.text

    def it_joins_the_texts_that_become_neighbours(self):
        paragraph = Paragraph(element('w:p/w:r/(w:t"a",w:tab,w:t"b")'), None)
        paragraph.runs[0].text = 'ab'
        assert paragraph._p.xml == xml('w:p/w:r/w:t"ab"')

    def it_keeps_the_elements_of_a_long_text(self):
        # SequenceMatcher leaves out frequent characters from 200 on
        long_ = 'the rain in spain falls mainly on the plain ' * 6
        r = element('w:p/w:r/(w:t"%s",w:noBreakHyphen,w:t"%s")' % (
            long_, long_))
        paragraph = Paragraph(r, None)
        text = paragraph.text
        paragraph.runs[0].text = text + '!'
        assert paragraph.text == text + '!'
        assert len(paragraph._p.xpath('w:r/w:noBreakHyphen')) == 1

    def it_keeps_an_element_when_a_character_before_it_changes(self):
        body = 'abab baab ' * 25
        paragraph = Paragraph(element(
            'w:p/w:r/(w:t"x%s",w:noBreakHyphen,w:t"%s")' % (body, body)), None)
        paragraph.runs[0].text = 'y' + paragraph.text[1:]
        assert len(paragraph._p.xpath('w:r/w:noBreakHyphen')) == 1

    def it_keeps_the_elements_of_a_text_of_200_characters_or_more(self):
        # SequenceMatcher ignores frequent characters from 200 on (autojunk)
        texts = ['Section 12 says that the owner of the land may appeal',
                 'under part 3 of this title and the agency hears it',
                 'within 30 days', 'after the date of the notice',
                 'unless the parties agree to another date in writing']
        cxml = ',w:noBreakHyphen,'.join('w:t"%s"' % text for text in texts)
        paragraph = Paragraph(element('w:p/w:r/(%s)' % cxml), None)
        old = paragraph.text
        assert len(old) >= 200
        paragraph.runs[0].text = old.replace('30', '45').replace('may', 'can')
        assert len(paragraph._p.xpath('w:r/w:noBreakHyphen')) == 4

    @pytest.mark.parametrize('position', range(1, 40))
    def it_keeps_each_symbol_when_text_that_repeats_changes(self, position):
        check_box = 'w:sym{w:font=Wingdings,w:char=F0A8}'
        r = element('w:r/(%s)' % ','.join(
            [check_box, 'w:t" Yes "', check_box, 'w:t" No "'] * 4))
        run = Run(r, None)
        text = run.text
        # text that goes inside a symbol makes that one plain text
        is_inside = text[:position].endswith(tuple(
            '\\uF0A8'[:end] for end in range(1, 6)))
        run.text = text[:position] + 'x' + text[position:]
        assert run.text == text[:position] + 'x' + text[position:]
        assert len(r.xpath('w:sym')) == (7 if is_inside else 8)


class DescribeParagraphEditing_SoftHyphens(object):
    """
    A soft hyphen is not in the text: it is a place where Word can break the
    word around it (17.3.3.29).
    """

    @pytest.mark.parametrize('edit, expected', [
        (lambda p: p.replace_text('abcd', 'NEW'), 'w:t"NEW"'),
        (lambda p: p.remove_text(1, 3), 'w:t"ad"'),
        (lambda p: setattr(p.runs[0], 'text', 'NEW'), 'w:t"NEW"'),
        # text on one side of it stays
        (lambda p: p.remove_text(0, 2), '(w:softHyphen,w:t"cd")'),
        (lambda p: p.remove_text(0, 1), '(w:t"b",w:softHyphen,w:t"cd")'),
        (lambda p: p.replace_char('b', 'x'), '(w:t"ax",w:softHyphen,w:t"cd")'),
        (lambda p: p.replace_text('abcd', 'abcde'),
         '(w:t"ab",w:softHyphen,w:t"cde")'),
    ])
    def it_goes_with_the_text_on_both_sides_of_it(self, edit, expected):
        paragraph = Paragraph(element(
            'w:p/w:r/(w:t"ab",w:softHyphen,w:t"cd")'), None)
        edit(paragraph)
        assert paragraph._p.xml == xml('w:p/w:r/%s' % expected)

    def it_goes_when_it_has_its_own_run(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/w:softHyphen,w:r/w:t"cd")'), None)
        paragraph.remove_text(1, 3)
        assert paragraph._p.xml == xml('w:p/(w:r/w:t"a",w:r/w:t"d")')

    def it_does_not_keep_a_field_that_loses_its_text(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"x",w:r/%s,w:r/%s,w:r/(w:t"a",w:softHyphen),w:r/%s)'
            % tuple(map(_mark_cxml, ('begin', 'separate', 'end')))), None)
        paragraph.remove_text(1, 2)
        assert not paragraph._p.has_fields


class DescribeParagraphEditing_FieldsThatShowNothing(object):
    """A check box of a form is a field without text in its result."""

    @pytest.mark.parametrize('edit, expected', [
        (lambda p: p.strip(), 'Yes No'),
        (lambda p: p.remove_text(0, 2), 'Yes No'),
        (lambda p: p.replace_text('\t\tYes', '\t\tYES!'), '\t\tYES! No'),
        (lambda p: p.replace_text('\t\tYes No', 'x'), 'x'),
        (lambda p: p.replace_text('No', 'Nope'), '\t\tYes Nope'),
        (lambda p: setattr(p.runs[-1], 'text', ''), '\t\tYes'),
        (lambda p: setattr(p.runs[-1], 'text', 'x'), '\t\tYesx'),
    ], ids=['strip', 'remove', 'replace', 'replace all', 'replace beside',
            'empty the run', 'set the run'])
    def it_keeps_them(self, edit, expected):
        begin, separate, end = map(_mark_cxml, ('begin', 'separate', 'end'))
        check_box = 'w:r/%s,w:r/w:instrText"FORMCHECKBOX",w:r/%s' % (
            begin, separate)
        paragraph = Paragraph(element(
            'w:p/(w:r/w:tab,%s,w:r/%s,w:r/w:tab,w:r/w:t"Yes",'
            '%s,w:r/(%s,w:t" No"))' % (check_box, end, check_box, end)), None)
        edit(paragraph)
        assert paragraph.run_text == expected
        assert len(paragraph._p.xpath('.//w:fldChar')) == 6
        assert len(paragraph._p.xpath('.//w:instrText')) == 2


class DescribeParagraphEditing_FieldsThatLoseTheirResult(object):

    @pytest.mark.parametrize('remove', [
        lambda p: p.remove_text(0, 2),
        lambda p: setattr(p.runs[-3], 'text', ''),
        lambda p: p.runs[-3].clear(),
    ])
    def it_removes_the_code_of_a_field_with_fields_at_two_levels_in_it(
            self, remove):
        def field(code, result):
            return ','.join([
                'w:r/' + _mark_cxml('begin'), code,
                'w:r/' + _mark_cxml('separate'), result,
                'w:r/' + _mark_cxml('end')])
        inner = field('w:r/w:instrText"C"', 'w:r/w:t"code 2"')
        middle = field('w:r/w:instrText"B"', 'w:r/w:t"code 1",' + inner)
        paragraph = Paragraph(element('w:p/(%s,w:r/w:t" tail")' % field(
            'w:r/w:instrText"A",' + middle, 'w:r/w:t"12"')), None)
        assert paragraph.run_text == '12 tail'
        remove(paragraph)
        assert paragraph.run_text == ' tail'
        assert not paragraph._p.xpath('.//w:fldChar | .//w:instrText')

    @pytest.mark.parametrize('edit, texts', [
        (lambda p: p.insert_text(3, 'Q', force=True), ['ActQ of 1999']),
        (lambda p: p.split(3, force=True), ['Act', ' of 1999']),
        (lambda p: p.remove_text(0, 3, force=True), [' of 1999']),
    ], ids=['insert', 'split', 'remove'])
    def it_keeps_the_formatting_of_a_run_with_the_mark_of_a_field(
            self, edit, texts):
        body = element(
            'w:body/w:p/(w:r/(%s,w:instrText"X"),'
            'w:r/(w:rPr/w:i,%s,w:t"Act of 1999"),w:r/%s)' % tuple(
                map(_mark_cxml, ('begin', 'separate', 'end'))))
        edit(Paragraph(body[0], None))
        runs = [Run(r, None) for r in body.xpath('.//w:r')]
        assert [(run.text, run.italic) for run in runs if run.text] == [
            (text, True) for text in texts]

    @pytest.mark.parametrize('remove', [
        lambda p: p.remove_text(0, 1),
        lambda p: setattr(p.runs[-3], 'text', ''),
    ])
    def it_removes_a_field_with_another_in_its_instruction(self, remove):
        paragraph = Paragraph(element(
            'w:p/(w:r/%s,w:r/w:instrText"IF",w:r/%s,w:r/w:instrText"PAGE",'
            'w:r/%s,w:r/w:t"1",w:r/%s,w:r/w:instrText"x",w:r/%s,w:r/w:t"a",'
            'w:r/%s,w:r/w:t"b")' % tuple(map(_mark_cxml, (
                'begin', 'begin', 'separate', 'end', 'separate', 'end')))),
            None)
        assert paragraph.runs[-3].text == 'a'
        remove(paragraph)
        assert paragraph.text == 'b'
        assert not paragraph._p.xpath('.//w:fldChar | .//w:instrText')

    def it_raises_on_a_field_in_the_result_of_another_that_would_go(self):
        # an update of the outer field would bring the inner one back
        outer = 'w:p/(w:r/%s,w:r/w:instrText"X",w:r/%s,w:r/w:t"a",%%sw:r/%s)' % (
            tuple(map(_mark_cxml, ('begin', 'separate', 'end'))))
        inner = 'w:r/%s,w:r/w:instrText"Y",w:r/%s,w:r/w:t"b",w:r/%s,' % (
            tuple(map(_mark_cxml, ('begin', 'separate', 'end'))))
        paragraph = Paragraph(element(outer % inner), None)
        with pytest.raises(ValueError):
            paragraph.remove_text(1, 2)
        assert paragraph._p.xml == xml(outer % inner)

    def it_keeps_a_field_in_the_result_of_another_that_loses_its_own_text(
            self):
        # the inner field shows nothing, but the edit did not empty it
        inner = 'w:r/%s,w:r/w:instrText"Y",w:r/%s' % (_mark_cxml('begin'), _mark_cxml('end'))
        paragraph = Paragraph(element(
            'w:p/(w:r/%s,w:r/w:instrText"X",w:r/%s,w:r/w:t"a",%s,w:r/%s)' % (
                _mark_cxml('begin'), _mark_cxml('separate'), inner, _mark_cxml('end'))), None)
        paragraph.runs[3].text = ''
        assert paragraph._p.xpath('.//w:instrText/text()') == ['Y']

    def it_keeps_the_text_before_a_removed_field_in_the_same_run(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/(w:t"b",%s),w:r/w:instrText"X",w:r/(%s,w:t" "),w:r/%s)'
            % tuple(map(_mark_cxml, ('begin', 'separate', 'end')))), None)
        paragraph.rstrip()
        assert paragraph._p.xml == xml('w:p/w:r/w:t"b"')

    @pytest.mark.parametrize('edit', [
        lambda p: p.replace_text('b', 'x'), lambda p: p.remove_text(0, 1),
        lambda p: p.runs[0].clear(),
        lambda p: p.insert_text(1, 'x', force=True),
    ])
    def it_edits_a_paragraph_where_a_field_of_an_earlier_one_ends(self, edit):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/%s,w:r/w:t"c")' % _mark_cxml('end')), None)
        edit(paragraph)
        assert paragraph.text.endswith('c')


class DescribeParagraphEditing_SimpleField(object):
    """
    ``<w:fldSimple>`` is the short form of a complex field (17.16.19).
    """

    _RESULT = 'w:r/(w:rPr/w:b,w:t"xy")'
    _SHORT = 'w:p/(w:r/w:t"ab",w:fldSimple{w:instr=PAGE}/%s,w:r/w:t"cd")'
    _LONG = 'w:p/(w:r/w:t"ab",%s,w:r/w:t"cd")' % ','.join([
        'w:r/(w:rPr/w:b,w:fldChar{w:fldCharType=begin})',
        'w:r/(w:rPr/w:b,w:instrText{xml:space=preserve}"PAGE")',
        'w:r/(w:rPr/w:b,w:fldChar{w:fldCharType=separate})',
        _RESULT,
        'w:r/(w:rPr/w:b,w:fldChar{w:fldCharType=end})'])

    @pytest.mark.parametrize('edit', [
        lambda p: p.insert_text(2, 'z'),
        lambda p: p.insert_text(3, 'z', force=True),
        lambda p: p.insert_text(4, 'z'),
        lambda p: p.remove_text(2, 4),
        lambda p: p.replace_text('bx', 'z', force=True),
        lambda p: p.replace_text('bxy', 'z'),
        lambda p: p.replace_char('y', 'z', force=True),
        lambda p: p.replace_text('xy', 'z', force=True),
        lambda p: p.split(1),
        lambda p: p.split(2),
        lambda p: p.split(3, force=True),
        lambda p: p.split(4),
        lambda p: p.strip('abxy'),
    ])
    def it_is_edited_like_its_long_form(self, edit):
        results = []
        for cxml in (self._SHORT % self._RESULT, self._LONG):
            body = element('w:body')
            body.append(element(cxml))
            edit(Paragraph(body[0], None))
            results.append(body.xml)
        assert results[0] == results[1]

    @pytest.mark.parametrize('edit', [
        lambda p: p.insert_text(3, 'z'), lambda p: p.split(3),
        lambda p: p.replace_char('y', 'z')])
    def it_cannot_be_cut(self, edit):
        paragraph = Paragraph(element(self._SHORT % self._RESULT), None)
        with pytest.raises(ValueError, match='inside a field'):
            edit(paragraph)
        assert paragraph.text == 'abxycd'

    def it_keeps_its_settings(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:fldSimple{w:instr=X,w:fldLock=1,w:dirty=1}/('
            'w:fldData"QQ==",w:r/w:t"x"))'), None)
        paragraph.replace_char('a', 'z')
        begin = paragraph._p.xpath('.//w:fldChar')[0]
        assert begin.xml == element(
            'w:fldChar{w:fldCharType=begin,w:fldLock=1,w:dirty=1}'
            '/w:fldData"QQ=="').xml

    def it_stays_in_a_deleted_part(self):
        cxml = (
            'w:p/(w:r/w:t"%s",w:del{w:id=1,w:author=A}/w:fldSimple{w:instr=X}'
            '/w:r/w:delText"x")')
        paragraph = Paragraph(element(cxml % 'a'), None)
        paragraph.replace_char('a', 'b')
        assert paragraph._p.xml == xml(cxml % 'b')


class DescribeParagraphEditing_TableOfContentsEntry(object):

    CXML = (
        'w:p/w:hyperlink{w:anchor=_Toc1}/(w:r/w:t"%s",w:r/w:tab,w:r/%s,'
        'w:r/w:instrText"PAGEREF _Toc1",w:r/%s,w:r/w:t"78",w:r/%s)')

    def _paragraph(self):
        return Paragraph(element(self._cxml('Title')), None)

    def _cxml(self, title):
        return self.CXML % ((title,) + tuple(
            map(_mark_cxml, ('begin', 'separate', 'end'))))

    def it_edits_the_title_and_keeps_the_field(self):
        paragraph = self._paragraph()
        paragraph.replace_text('Title', 'Name')
        assert paragraph._p.xml == xml(self._cxml('Name'))

    def it_makes_plain_text_of_a_field_in_a_hyperlink(self):
        paragraph = self._paragraph()
        paragraph.insert_text(7, 'x', force=True)
        assert paragraph.text == 'Title\t7x8'
        assert not paragraph._p.xpath('.//w:fldChar | .//w:instrText')
        assert len(paragraph._p.xpath('w:hyperlink')) == 1


_MARK = 'w:fldChar{w:fldCharType=%s}'
_PAGE = ','.join([
    'w:r/w:t"Page"', 'w:r/w:t" "', 'w:r/' + _MARK % 'begin',
    'w:r/w:instrText"PAGE"', 'w:r/' + _MARK % 'separate', 'w:r/w:t"10"',
    'w:r/' + _MARK % 'end', 'w:r/w:t" of"'])


_UNKNOWN_SYMBOL = (
    'w:p/(w:r/w:t"a",w:r/w:sym{w:font=Symbol,w:char=F0B7},w:r/w:t" item")')


def _mark_cxml(type_):
    return _MARK % type_


def _with_fields(paragraph):
    shown = {'begin': '{', 'separate': '|', 'end': '}'}
    tab, mark, code, text = (
        qn(tag) for tag in ('w:tab', 'w:fldChar', 'w:instrText', 'w:t'))
    return ''.join(
        shown[e.fldCharType] if e.tag == mark else
        '\t' if e.tag == tab else e.text or ''
        for e in paragraph._p.iter(tab, mark, code, text))


def _cxml(runs, pPr=None):
    children = [pPr] if pPr else []
    for text in runs.split('|'):
        bold = text.startswith('*')
        children.append('w:r/(%sw:t"%s")' % (
            'w:rPr/w:b,' if bold else '', text.strip('*')))
    return 'w:p/(%s)' % ','.join(children)


def _paragraph(runs):
    paragraph = Paragraph(element('w:p'), None)
    for text in runs.split('|'):
        run = paragraph.add_run(text.strip('*'))
        if text.startswith('*'):
            run.bold = True
    return paragraph


def _runs(paragraph):
    return '|'.join(
        '*%s*' % run.text if run.bold else run.text for run in paragraph.runs)


def _split(cxml, *positions):
    body = element('w:body/%s' % cxml)
    return Paragraph(body[0], None).split(*positions)


def _split_xml(cxml, position):
    body = element('w:body/%s' % cxml)
    Paragraph(body[0], None).split(position)
    return body.xml


def _document_with_list(*texts):
    document = Document()
    for text in texts:
        document.add_paragraph(text, style='List Number')
    return document
