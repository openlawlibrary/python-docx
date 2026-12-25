# encoding: utf-8

"""Unit test suite for editing the text of a paragraph"""

from __future__ import absolute_import, division, print_function, unicode_literals

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

import pytest

from ..unitutil.cxml import element, xml


_WITH_HYPERLINK = (
    'w:p/(w:r/w:t"ab",w:hyperlink{r:id=rId1}/w:r/w:t"cd",w:r/w:t"ef")')


def _fails(reason, raises=AssertionError):
    """Mark a test that describes the correct result of a known bug."""
    return pytest.mark.xfail(strict=True, raises=raises, reason=reason)


def _some_fail(reason, run=True):
    """Mark a test of which some cases, but not all, fail with a known bug."""
    return pytest.mark.xfail(strict=False, run=run, reason=reason)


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
    @_some_fail('an edit rebuilds the run from its text')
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

    @_fails('a split copies what is not a run')
    def it_replaces_its_line_breaks_with_spaces(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/(w:t"a",w:br,w:t"b"),w:r/(w:br,w:t"c"))'), None)
        paragraph.remove_new_line_breaks
        # a space at the edge of a w:t needs xml:space (17.3.3.31)
        space = 'w:t{xml:space=preserve}" "'
        assert paragraph._p.xml == xml(
            'w:p/(w:r/(w:t"a",%s,w:t"b"),w:r/(%s,w:t"c"))' % (space, space))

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
    @_fails('the edit counts the list number')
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

    @_fails('the edit counts the list number', pytest.fail.Exception)
    def it_raises_on_a_range_to_remove_that_is_longer_than_the_text(self):
        paragraph = _document_with_list('ab').paragraphs[0]
        with pytest.raises((AssertionError, ValueError)):
            paragraph.remove_text(0, 4)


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
    @_some_fail('an edit rebuilds the run from its text')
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

    @_fails('an edit turns the fields into plain text')
    def it_splits_at_positions_in_any_order(self):
        paras = _split('w:p/w:r/w:t"abcd"', 3, 1, 3)
        assert [para.text for para in paras] == ['a', 'bc', 'd']

    @pytest.mark.parametrize('position', [-1, 0, 4, 5])
    def it_raises_on_a_split_that_leaves_a_part_empty(self, position):
        body = element('w:body/w:p/w:r/w:t"abcd"')
        with pytest.raises(AssertionError):
            Paragraph(body[0], None).split(2, position)
        assert body.xml == xml('w:body/w:p/w:r/w:t"abcd"')

    def it_counts_the_list_items_again_after_a_split(self):
        document = _document_with_list('ab', 'c')
        assert [p.number for p in document.paragraphs] == ['1.\t', '2.\t']
        document.paragraphs[0].split(1)
        # the last one first: reading the new one makes it count again
        assert [p.number for p in reversed(document.paragraphs)] == [
            '3.\t', '2.\t', '1.\t']

    @_fails('an edit turns the fields into plain text', pytest.fail.Exception)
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
        with pytest.raises(AssertionError):
            paragraph.remove_text(start, end)
        assert paragraph.text == 'ab'

    @_fails('the text is lost when there is no run to put it in')
    def it_inserts_text_into_an_empty_paragraph(self):
        paragraph = Paragraph(element('w:p'), None)
        paragraph.insert_text(0, 'x')
        assert paragraph.text == 'x'

    @_fails('an empty <w:r> without formatting is left out of the runs')
    def it_provides_access_to_an_empty_run_it_adds(self):
        paragraph = Paragraph(element('w:p'), None)
        run = paragraph.add_run()
        assert [r._r for r in paragraph.runs] == [run._r]

    @_fails('the new paragraph has the number that the first one read')
    def it_gives_the_new_paragraph_its_own_number_when_split(self):
        paragraph = _document_with_list('ab').paragraphs[0]
        assert paragraph.number == '1.\t'
        _, second = paragraph.split(1)
        assert second.number == '2.\t'

    @_fails('the section break is copied, which adds a section')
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
    @_fails('a split copies what is not a run')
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
        # python-docx does not read the text of these
        ('w:fldSimple{w:instr=PAGE}/w:r/w:t"xy"',                 0),
        ('m:oMath/m:r/m:t"xy"',                                   0),
        ('w:bdo{w:val=rtl}/w:r/w:t"xy"',                          0),
        ('w:customXml{w:element=x}/w:r/w:t"xy"',                  0),
        ('w:permStart{w:id=1},w:permEnd{w:id=1}',                 0),
        ('w:proofErr{w:type=spellStart},w:proofErr{w:type=spellEnd}', 0),
    ])
    @_fails('a split copies what is not a run')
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
    @_fails('the hyperlink stays without any text')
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
    @_fails('a split copies what is not a run')
    def it_removes_an_element_left_without_text(
            self, wrapper, edit, expected_cxml):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/(w:rPr/w:b,w:t"c"),%s/w:r/w:t" ")' %
            wrapper), None)
        edit(paragraph)
        assert paragraph._p.xml == xml(expected_cxml)

    @_fails('a split copies what is not a run')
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
    @_fails('every <w:br> is replaced')
    def it_keeps_a_page_or_column_break_with_its_line_breaks_removed(
            self, type_):
        cxml = 'w:p/w:r/(w:t"a",w:br{w:type=%s},w:t"b")' % type_
        paragraph = Paragraph(element(cxml), None)
        paragraph.remove_new_line_breaks
        assert paragraph._p.xml == xml(cxml)

    @_fails('a split copies what is not a run')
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

    @_fails('a split copies what is not a run')
    def it_gives_no_id_to_the_second_part_of_a_split_content_control(self):
        first, second = _split(
            'w:p/w:sdt/(w:sdtPr/(w:tag{w:val=x},w:id{w:val=7}),'
            'w:sdtContent/w:r/w:t"ab")', 1)
        assert first._p.xpath('.//w:sdtPr/w:id/@w:val') == ['7']
        assert second._p.xpath('.//w:sdtPr/w:id') == []
        assert second._p.xpath('.//w:sdtPr/w:tag/@w:val') == ['x']

    @_fails('a split copies what is not a run')
    def it_gives_no_paragraph_id_to_the_new_paragraph_when_split(self):
        w14 = '{http://schemas.microsoft.com/office/word/2010/wordml}'
        body = element('w:body/w:p{w:rsidR=00A1B2C3}/w:r/w:t"ab"')
        body[0].set(w14 + 'paraId', '1A')
        body[0].set(w14 + 'textId', '2B')
        first, second = Paragraph(body[0], None).split(1)
        assert first._p.get(w14 + 'paraId') == '1A'
        assert [name.split('}')[1] for name in second._p.attrib] == ['rsidR']

    @_fails('a split copies what is not a run')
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
        pytest.param('w:cr', marks=_fails('it looks for w:br only')),
    ])
    @_fails('a split copies what is not a run')
    def it_replaces_a_line_break_with_a_space_that_word_shows(self, br):
        paragraph = Paragraph(element('w:p/w:r/%s' % br), None)
        paragraph.remove_new_line_breaks
        assert paragraph._p.xml == xml('w:p/w:r/w:t{xml:space=preserve}" "')

    def it_leaves_the_hidden_part_of_a_field_out_of_the_runs(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:fldChar{w:fldCharType=begin},w:r,w:r/w:instrText"X",'
            'w:r/w:fldChar{w:fldCharType=separate},w:r/w:t"1",'
            'w:r/w:fldChar{w:fldCharType=end})'), None)
        assert [run.text for run in paragraph.runs] == ['1']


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
    @_some_fail('an edit writes a new run from its text')
    def it_keeps_an_element_between_two_changes(self, edit, kept):
        paragraph = Paragraph(element(
            'w:p/w:r/(w:t"a",%s,w:t"a")' % kept), None)
        edit(paragraph)
        assert paragraph._p.xml == xml('w:p/w:r/(w:t"bb",%s,w:t"bb")' % kept)

    @pytest.mark.parametrize('kept', [
        'w:br{w:type=page}', 'w:noBreakHyphen', 'w:tab',
        'w:sym{w:font=Symbol,w:char=F0B7}',
    ])
    @_some_fail('an edit writes a new run from its text')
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
    @_some_fail('the text that stays is written again')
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
    @_some_fail('an edit turns the fields into plain text')
    def it_keeps_a_field_whose_result_stays(self, old, new, expected):
        paragraph = Paragraph(element('w:p/(%s)' % _PAGE), None)
        paragraph.replace_text(old, new)
        assert _with_fields(paragraph) == expected

    @_fails('an edit writes a new run from its text')
    def it_replaces_text_in_a_run_beside_a_picture_in_its_own_run(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:t"ab",w:r/w:drawing,w:r/w:t"cd")'), None)
        paragraph.replace_text('bc', 'xy')
        assert paragraph._p.xml == xml(
            'w:p/(w:r/w:t"ax",w:r/w:drawing,w:r/w:t"yd")')

    @_fails('each replacement reads the paragraph again')
    def it_edits_a_long_paragraph_with_a_field_in_one_pass(self):
        paragraph = Paragraph(element(
            'w:p/(%s,%s)' % (_PAGE, ','.join(['w:r/w:t" a "'] * 300))), None)
        reads = []
        read = type(paragraph._p)._iter_r_and_hyperlinks

        def count(self, return_hyperlinks):
            reads.append(1)
            return read(self, return_hyperlinks)

        with pytest.MonkeyPatch.context() as patch:
            patch.setattr(
                type(paragraph._p), '_iter_r_and_hyperlinks', count)
            paragraph.replace_char('a', 'b')
            paragraph.replace_text('b', 'cd')
            paragraph.strip()
        assert len(reads) < 30


class DescribeParagraphEditing_EdgesOfAChange(object):

    @pytest.mark.parametrize('old, new, expected', [
        # new text beside the text that stays has the formatting of that text
        ('c',  'xc', 'ab|*xcd*'),
        ('b',  'bx', 'abx|*cd*'),
        ('cd', 'xcd', 'ab|*xcd*'),
    ])
    @_some_fail('the new text is searched too, without end', run=False)
    def it_adds_text_to_the_text_that_it_replaces(self, old, new, expected):
        paragraph = _paragraph('ab|*cd*')
        paragraph.replace_text(old, new)
        assert _runs(paragraph) == expected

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

    @_fails('an edit turns the fields into plain text', pytest.fail.Exception)
    def it_finds_a_field_after_the_end_of_one_from_another_paragraph(self):
        cxml = 'w:p/(w:r/w:t"a",w:r/%s,%s)' % (_MARK % 'end', _PAGE)
        paragraph = Paragraph(element(cxml), None)
        with pytest.raises(ValueError):
            paragraph.insert_text(7, 'x')
        assert paragraph._p.xml == xml(cxml)


class DescribeParagraphEditing_Positions(object):
    """
    Where an insert puts its text, and which positions it accepts.
    """

    @pytest.mark.parametrize('position', [-1, 3, 100])
    @_fails('the insert is ignored', pytest.fail.Exception)
    def it_raises_on_an_insert_outside_the_text(self, position):
        paragraph = Paragraph(element('w:p/w:r/w:t"ab"'), None)
        with pytest.raises(ValueError):
            paragraph.insert_text(position, 'x')
        assert paragraph.text == 'ab'

    @_fails('the positions count the number of the item', pytest.fail.Exception)
    def it_raises_on_an_insert_beyond_the_text_of_a_list_item(self):
        paragraph = _document_with_list('abcd').paragraphs[0]
        with pytest.raises(ValueError):
            paragraph.insert_text(len(paragraph.text), 'x')

    @_fails('the start is not checked', pytest.fail.Exception)
    def it_raises_on_a_negative_start_of_a_range_to_remove(self):
        paragraph = Paragraph(element('w:p/w:r/w:t"abcd"'), None)
        with pytest.raises(AssertionError):
            paragraph.remove_text(-2)
        assert paragraph.text == 'abcd'

    @pytest.mark.parametrize('before', [
        'w:r/(w:rPr/w:vertAlign{w:val=superscript},w:footnoteRef)',
        'w:r/w:drawing', 'w:r/w:br{w:type=page}', 'w:r/w:rPr/w:b',
    ])
    @_some_fail('the text goes to the first run')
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

    @_fails('an edit turns the fields into plain text', pytest.fail.Exception)
    def it_raises_on_an_insert_at_the_end_of_an_open_field(self):
        # as in the first paragraph of a table of contents
        cxml = 'w:p/(w:r/w:t"ab",w:r/%s,w:r/w:instrText"TOC",w:r/%s,w:r/w:t"c")' % (
            _MARK % 'begin', _MARK % 'separate')
        paragraph = Paragraph(element(cxml), None)
        with pytest.raises(ValueError):
            paragraph.insert_text(3, 'x')
        assert paragraph._p.xml == xml(cxml)
        paragraph.insert_text(3, 'x', force=True)
        assert _with_fields(paragraph) == 'abcx'


class DescribeParagraphEditing_SplitAtAnEdge(object):

    @pytest.mark.parametrize('starts', [
        'w:bookmarkStart{w:id=1,w:name=x},w:proofErr{w:type=spellStart}',
        'w:commentRangeStart{w:id=1},w:permStart{w:id=2}',
        'w:moveToRangeStart{w:id=1,w:name=x}',
        'w:moveFromRangeStart{w:id=1,w:name=x}',
        'w:commentRangeStart{w:id=1}',
    ])
    @_fails('both parts have a copy of all but the runs')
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
    @_fails('both parts have a copy of all but the runs')
    def it_keeps_an_element_whole_when_split_at_its_edge(
            self, between, position, expected_cxml):
        assert _split_xml(
            'w:p/(w:r/w:t"ab",%s,w:r/w:t"ef")' % between, position) == xml(
            expected_cxml % between)

    @pytest.mark.parametrize('mark', ['w:del', 'w:ins', 'w:moveFrom'])
    @_fails('both parts have a copy of the mark')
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
        'w:hyperlink{w:anchor=x}/w:ins{w:id=1,w:author=A}',
    ])
    @_fails('only the run is removed')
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


_MARK = 'w:fldChar{w:fldCharType=%s}'
_PAGE = ','.join([
    'w:r/w:t"Page"', 'w:r/w:t" "', 'w:r/' + _MARK % 'begin',
    'w:r/w:instrText"PAGE"', 'w:r/' + _MARK % 'separate', 'w:r/w:t"10"',
    'w:r/' + _MARK % 'end', 'w:r/w:t" of"'])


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
