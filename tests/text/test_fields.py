# encoding: utf-8

"""
Tests of ``Document.flatten_fields``, which gives each complex field the text
that it shows (17.16.18), and of the edits of a single run in a field.
"""

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.text.paragraph import Paragraph

import pytest


_B, _S, _E = (
    '<w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="%s"/></w:r>' % type_
    for type_ in ('begin', 'separate', 'end'))


def _code(text):
    return '<w:r><w:instrText>%s</w:instrText></w:r>' % text


def _text(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def _add(parent, *contents):
    """Add a paragraph with each of the *contents* before the end of *parent*."""
    paragraphs = [
        parse_xml('<w:p %s>%s</w:p>' % (nsdecls('w'), content))
        for content in contents]
    for p in paragraphs:
        if parent[-1:] and parent[-1].tag == qn('w:sectPr'):
            parent[-1].addprevious(p)
        else:
            parent.append(p)
    return [Paragraph(p, None) for p in paragraphs]


class DescribeDocument_flatten_fields(object):

    def it_keeps_the_text_of_a_field_and_no_run_that_shows_nothing(self):
        document = Document()
        (paragraph,) = _add(
            document.element.body,
            _text('Page ') + _B + _code('PAGE') + _S + _text('10') + _E
            + _text(' of'))
        document.flatten_fields()
        assert [run.text for run in paragraph.runs] == ['Page ', '10', ' of']
        assert not paragraph._p.has_fields

    def it_flattens_a_field_that_goes_on_in_other_paragraphs(self):
        # a table of contents, with a field for the page in each entry
        page = _B + _code('PAGEREF') + _S + _text('%d') + _E
        document = Document()
        paragraphs = _add(
            document.element.body,
            _B + _code('TOC') + _S + _text('One ') + page % 1,
            _text('Two ') + page % 2, _E, _text('after'))
        document.flatten_fields()
        assert [p.text for p in paragraphs] == ['One 1', 'Two 2', '', 'after']
        assert not document.element.xpath('//w:fldChar | //w:instrText')
        assert paragraphs[2].runs == []

    def it_flattens_the_short_form_of_a_field(self):
        document = Document()
        (paragraph,) = _add(
            document.element.body,
            '<w:fldSimple w:instr="PAGE">%s</w:fldSimple>' % _text('3'))
        document.flatten_fields()
        assert paragraph.text == '3'
        assert not document.element.xpath(
            '//w:fldSimple | //w:fldChar | //w:instrText')

    def it_flattens_the_fields_of_a_header(self):
        document = Document()
        header = document.sections[0].header
        _add(header._element, _B + _code('PAGE') + _S + _text('4') + _E)
        document.flatten_fields()
        assert header.paragraphs[-1].text == '4'
        assert not header._element.xpath('.//w:fldChar')

    def it_does_not_take_a_field_in_a_text_box_for_the_one_around_it(self):
        box = (
            '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml">'
            '<v:textbox><w:txbxContent><w:p>%s</w:p></w:txbxContent>'
            '</v:textbox></v:shape></w:pict></w:r>')
        document = Document()
        paragraphs = _add(
            document.element.body,
            _B + _code('TOC') + _S + _text('a')
            + box % (_text('in ') + _B + _code('X') + _S + _text('box') + _E),
            _text('b') + _E)
        document.flatten_fields()
        assert [p.text for p in paragraphs] == ['a', 'b']
        (inner,) = paragraphs[0]._p.xpath('.//w:txbxContent/w:p')
        assert Paragraph(inner, None).text == 'in box'
        assert not document.element.xpath('//w:fldChar')

    @pytest.mark.parametrize('content', [
        _B + _code('X') + _S + _text('a'),  # never ends
        _text('a') + _E,                    # never starts
    ])
    def it_leaves_a_damaged_field_as_it_is(self, content):
        document = Document()
        (paragraph,) = _add(document.element.body, content)
        before = paragraph._p.xml
        document.flatten_fields()
        assert paragraph._p.xml == before
        assert paragraph.text == 'a'

    def it_allows_every_edit_after_it(self):
        document = Document()
        (paragraph,) = _add(
            document.element.body, _B + _code('PAGE') + _S + _text('10') + _E)
        with pytest.raises(ValueError):
            paragraph.replace_char('0', '1')
        document.flatten_fields()
        paragraph.replace_char('0', '1')
        assert paragraph.text == '11'

    def it_keeps_the_text_after_a_field_without_an_end(self):
        document = Document()
        paragraphs = _add(
            document.element.body,
            _text('a') + _B,
            _B + _code('TOC') + _S + _text('One'), _text('Two') + _E,
            _text('b'))
        document.flatten_fields()
        assert [p.run_text for p in paragraphs] == ['a', 'One', 'Two', 'b']
        assert [p._p.has_fields for p in paragraphs] == [
            True, False, False, False]

    def it_removes_a_hidden_part_that_goes_on_in_another_paragraph(self):
        document = Document()
        paragraphs = _add(
            document.element.body, _B + _code('IF '),
            _B + _code('PAGE') + _S + _text('4') + _E + _S + _text('yes') + _E)
        document.flatten_fields()
        assert [p.run_text for p in paragraphs] == ['', 'yes']


def _p(content):
    return Paragraph(
        parse_xml('<w:p %s>%s</w:p>' % (nsdecls('w'), content)), None)


_PICTURE = '<w:r><w:drawing/></w:r>'


def _simple(result):
    return '<w:fldSimple w:instr="PAGE">%s</w:fldSimple>' % result


class DescribeRun_InAField(object):

    @pytest.mark.parametrize('content, index', [
        (_B + _code('PAGE') + _S + _text('10') + _E, 0),
        (_B + _code('PAGE') + _S + _text('10') + _E, 1),
        (_B + _code('PAGE') + _S + _text('10') + _E, 2),
        (_B + _code('PAGE') + _S + _text('1') + _text('0') + _E, 3),
        (_B + _code('PAGE') + _S + _PICTURE + _text('10') + _E, 3),
        (_B + _code('PAGE') + _S + _PICTURE + _text('10') + _E, 4),
        (_B + _code('TOC') + _S + _text('One'), 3),
    ], ids=['begin', 'code', 'separate', 'part', 'picture', 'text', 'no end'])
    def it_cannot_be_cleared_if_a_part_of_the_field_is_left(
            self, content, index):
        paragraph = _p(content)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            paragraph.runs[index].clear()
        assert paragraph._p.xml == before

    @pytest.mark.parametrize('result', [
        _text('10'), _PICTURE, _B + _code('REF x') + _S + _text('10') + _E,
        _text('10').replace('</w:r>', '<w:tab/></w:r>')])
    def it_takes_the_field_with_it_when_all_that_it_shows_is_cleared(
            self, result):
        paragraph = _p(
            _text('a') + _B + _code('PAGE') + _S + result + _E + _text('b'))
        run = next(
            run for run in paragraph.runs[1:]
            if run.text or run._r.find(qn('w:drawing')) is not None)
        run.clear()
        assert paragraph.run_text == 'ab'
        assert not paragraph._p.has_fields

    def it_takes_a_field_with_it_that_ends_in_the_cleared_run(self):
        paragraph = _p(
            _B + _code('PAGE') + _S + '<w:r><w:t>10</w:t>'
            '<w:fldChar w:fldCharType="end"/></w:r>' + _text('b'))
        paragraph.runs[3].clear()
        assert paragraph.run_text == 'b'
        assert not paragraph._p.has_fields

    @pytest.mark.parametrize('edit', [
        lambda run: setattr(run, 'text', '7'), lambda run: run.add_text('7'),
        lambda run: run.add_tab(), lambda run: run.add_break(),
        lambda run: run.add_picture('no file is read')],
        ids=['text', 'add_text', 'add_tab', 'add_break', 'add_picture'])
    @pytest.mark.parametrize('index', [1, 2])
    def it_cannot_get_content_where_an_update_would_remove_it(
            self, index, edit):
        paragraph = _p(_B + _code('PAGE') + _S + _text('10') + _E)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            edit(paragraph.runs[index])
        assert paragraph._p.xml == before

    def it_can_give_a_field_its_first_result(self):
        paragraph = _p(_B + _code('PAGE') + _S + '<w:r/>' + _E)
        paragraph.runs[3].text = '7'
        assert paragraph.run_text == '7'
        assert paragraph._p.has_fields

    def it_cannot_get_text_in_the_code_of_a_field_without_a_result(self):
        paragraph = _p(_B + _code('PAGE') + _S + _E)
        with pytest.raises(ValueError):
            paragraph.runs[1].add_text('7')
        assert paragraph.run_text == ''

    def it_can_give_a_field_its_first_result_after_another_field(self):
        field = _B + _code('PAGE') + _S + '%s' + _E
        paragraph = _p(field % _text('1') + field % '<w:r/>')
        paragraph.runs[8].add_text('7')
        assert paragraph.run_text == '17'

    def it_can_be_cleared_if_it_shows_nothing(self):
        paragraph = _p(_B + _code('PAGE') + _S + _text('') + _text('1') + _E)
        paragraph.runs[3].clear()
        assert paragraph.run_text == '1'
        assert paragraph._p.has_fields

    def it_can_build_a_field(self):
        paragraph = _p(_text('Page '))
        paragraph.add_run().add_fldChar('begin')
        paragraph.add_run().add_instrText('PAGE')
        paragraph.add_run().add_fldChar('separate')
        paragraph.add_run('7')
        paragraph.add_run().add_fldChar('end')
        paragraph.add_run(' of')
        assert paragraph.run_text == 'Page 7 of'
        assert [run.text for run in paragraph.runs] == [
            'Page ', '', '', '', '7', '', ' of']


class DescribeRun_InASimpleField(object):

    @pytest.mark.parametrize('edit', [
        lambda run: setattr(run, 'text', '99'),
        lambda run: setattr(run, 'text', ''), lambda run: run.clear(),
        lambda run: run.add_text('9')],
        ids=['text', 'no text', 'clear', 'add_text'])
    def it_cannot_change_a_part_of_the_field(self, edit):
        paragraph = _p(_text('a') + _simple(_text('1') + _text('0')))
        with pytest.raises(ValueError):
            edit(paragraph.runs[1])
        assert paragraph.run_text == 'a10'

    def it_takes_the_field_with_it_when_it_is_cleared(self):
        paragraph = _p(_text('a') + _simple(_text('10')))
        paragraph.runs[1].clear()
        assert paragraph.run_text == 'a'
        assert not paragraph._p.has_fields
        assert paragraph._p.find(qn('w:fldSimple')) is None


class DescribeSdt_WithAField(object):

    @pytest.mark.parametrize('field', [
        _B + _code('REF x') + _S + _text('10') + _E, _simple(_text('10'))],
        ids=['complex', 'simple'])
    def it_can_be_cleared_with_a_whole_field(self, field):
        paragraph = _p(
            '<w:sdt><w:sdtContent>%s</w:sdtContent></w:sdt>'
            % (_text('See ') + field))
        paragraph.sdts[0].clear_content()
        assert paragraph.run_text == ''
        assert not paragraph._p.has_fields
        assert next(paragraph._p.iter(qn('w:fldSimple')), None) is None

    def it_can_be_cleared_with_a_field_over_its_paragraphs(self):
        document = Document()
        document.element.body.insert(0, parse_xml(
            '<w:sdt %s><w:sdtPr><w:tag w:val="x"/></w:sdtPr><w:sdtContent>'
            '<w:p>%s</w:p><w:p>%s</w:p></w:sdtContent></w:sdt>' % (
                nsdecls('w'), _B + _code('TOC') + _S + _text('One'),
                _text('Two') + _E)))
        control = document.sdts['x']
        control.clear_content()
        assert control.is_empty is True
        assert next(document.element.iter(qn('w:fldChar')), None) is None

    def but_it_cannot_be_cleared_with_a_part_of_a_field(self):
        paragraph = _p(
            _B + _code('REF x') + _S + '<w:sdt><w:sdtContent>%s'
            '</w:sdtContent></w:sdt>' % _text('1') + _text('0') + _E)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            paragraph.sdts[0].clear_content()
        assert paragraph._p.xml == before


class DescribeSdt_WithALinkedControl(object):

    def it_cannot_be_cleared_with_a_linked_control_in_it(self):
        paragraph = _p(
            '<w:sdt><w:sdtContent>%s<w:sdt><w:sdtPr><w:dataBinding/></w:sdtPr>'
            '<w:sdtContent>%s</w:sdtContent></w:sdt></w:sdtContent></w:sdt>'
            % (_text('a'), _text('b')))
        with pytest.raises(ValueError):
            paragraph.sdts[0].clear_content()
        assert paragraph.run_text == 'ab'


class DescribeParagraph_WithAField(object):

    @pytest.mark.parametrize('new_text', [
        'Seite 1 von 9', 'Seite 1.', 'p. 1, step 1'])
    def it_does_not_make_its_result_plain_text_unasked(self, new_text):
        # it is not known which part of the new text is the field
        content = (
            _text('Page ') + _B + _code('PAGE') + _S + _text('1') + _E
            + _text(' of 9'))
        paragraph = _p(content)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            paragraph.replace_text('Page 1 of 9', new_text)
        assert paragraph._p.xml == before
        paragraph.replace_text('Page 1 of 9', new_text, force=True)
        assert paragraph.run_text == new_text
        assert not paragraph._p.has_fields

    def it_can_replace_a_field_with_the_text_around_it(self):
        paragraph = _p(
            _text('See ') + _B + _code('REF x') + _S + _text('10') + _E
            + _text(' and'))
        paragraph.replace_text('See 10', 'Look')
        assert paragraph.run_text == 'Look and'
        assert not paragraph._p.has_fields

    @pytest.mark.parametrize('pairs, expected', [
        ((('x', 'a'), ('a1', 'Q')), None),
        ((('x12', 'a'), ('1', 'Q')), 'a')])
    def it_makes_all_the_replacements_or_none(self, pairs, expected):
        # a pair finds text only in one run, so the field is in one
        paragraph = _p(
            '<w:r><w:t>x</w:t><w:fldChar w:fldCharType="begin"/>'
            '<w:instrText>PAGE</w:instrText>'
            '<w:fldChar w:fldCharType="separate"/><w:t>12</w:t>'
            '<w:fldChar w:fldCharType="end"/></w:r>')
        before = paragraph._p.xml
        if expected is None:
            with pytest.raises(ValueError):
                paragraph.replace_chars(*pairs)
            assert paragraph._p.xml == before
        else:
            paragraph.replace_chars(*pairs)
            assert paragraph.run_text == expected


def _field(code, result, lock='', data=''):
    """A field with *result*, with attributes and children for its begin."""
    begin = (
        '<w:r><w:fldChar w:fldCharType="begin"%s>%s</w:fldChar></w:r>'
        % (lock, data))
    return begin + _code(code) + _S + result + _E


_LOCKED = ' w:fldLock="true"'
_FORM_TEXT = (
    '<w:ffData><w:textInput><w:type w:val="%s"/></w:textInput></w:ffData>')


class DescribeParagraph_WithAFieldThatKeepsItsText(object):
    """
    Word does not replace the text of these fields when it updates fields: a
    locked field (17.16.18), the text that the user typed in a form and the
    text of a link.
    """

    KEPT = [
        pytest.param(('REF x', _LOCKED), id='locked'),
        pytest.param(('REF x', ' w:fldLock="1"'), id='locked by 1'),
        pytest.param(('REF x', ' w:fldLock="on"'), id='locked by on'),
        pytest.param(('FORMTEXT',), id='form'),
        pytest.param(
            ('FORMTEXT', '', '<w:ffData><w:name w:val="calculated"/></w:ffData>'),
            id='name of a form'),
        pytest.param(('FORMTEXT', '', _FORM_TEXT % 'number'), id='form number'),
        pytest.param((' HYPERLINK "https://example.com"',), id='link'),
        pytest.param((' hyperlink \\l "x"',), id='lower case'),
    ]
    UPDATED = [
        pytest.param(('REF x',), id='reference'),
        pytest.param(('REF x', ' w:fldLock="false"'), id='unlocked'),
        pytest.param(('REF HYPERLINK',), id='name of a bookmark'),
        pytest.param(('',), id='no code'),
        pytest.param(
            ('FORMTEXT', '', _FORM_TEXT % 'calculated'), id='calculated'),
        pytest.param(
            ('FORMTEXT', '', _FORM_TEXT % 'currentDate'), id='current date'),
        pytest.param(
            ('FORMTEXT', '', _FORM_TEXT % 'currentTime'), id='current time'),
    ]
    EDITS = [
        pytest.param(lambda p: p.replace_text('c', 'xy'), 'abxyde', id='replace_text'),
        pytest.param(lambda p: p.remove_text(0, 2), 'cde', id='over the start'),
        pytest.param(lambda p: p.replace_char('c', 'x'), 'abxde', id='replace_char'),
        pytest.param(
            lambda p: p.replace_chars(('b', 'x'), ('d', 'y')), 'axcye',
            id='replace_chars'),
        pytest.param(lambda p: p.insert_text(2, 'x'), 'abxcde', id='insert_text'),
        pytest.param(lambda p: p.remove_text(2, 3), 'abde', id='remove_text'),
        pytest.param(
            lambda p: setattr(p.runs[4], 'text', 'x'), 'axe', id='text of a run'),
        pytest.param(
            lambda p: p.runs[4].add_text('x'), 'abcdxe', id='add_text'),
    ]

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    @pytest.mark.parametrize('field', KEPT)
    @pytest.mark.parametrize('edit, expected', EDITS)
    def it_edits_the_text_and_keeps_the_field(self, edit, expected, field):
        paragraph = self._paragraph(field)
        marks = self._marks(paragraph)
        edit(paragraph)
        assert paragraph.run_text == expected
        assert self._marks(paragraph) == marks

    @pytest.mark.parametrize('field', UPDATED)
    @pytest.mark.parametrize('edit, expected', EDITS)
    def but_it_does_not_edit_the_text_of_a_field_that_word_updates(
            self, edit, expected, field):
        paragraph = self._paragraph(field)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            edit(paragraph)
        assert paragraph._p.xml == before

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    def it_edits_the_short_form_of_a_locked_field(self):
        paragraph = _p(_text('a') + _simple(_text('bcd')).replace(
            '<w:fldSimple', '<w:fldSimple' + _LOCKED))
        paragraph.replace_text('c', 'x')
        assert paragraph.run_text == 'abxd'

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    def it_reads_a_code_that_is_in_several_runs(self):
        paragraph = _p(
            _B + _code(' HYPER') + _code('LINK "a"') + _S + _text('bcd') + _E)
        paragraph.replace_text('c', 'x')
        assert paragraph.run_text == 'bxd'

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    def it_edits_a_link_around_a_field_that_word_updates(self):
        paragraph = _p(_field(
            'HYPERLINK \\l "x"',
            _text('Title ') + _field('PAGEREF x', _text('78'))))
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            paragraph.replace_text('7', '9')
        with pytest.raises(ValueError):
            paragraph.insert_text(7, '9')
        assert paragraph._p.xml == before
        paragraph.replace_text('Title', 'Name')
        paragraph.insert_text(5, 'x')
        assert paragraph.run_text == 'Name x78'
        assert len(self._marks(paragraph)) == 8

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    @pytest.mark.parametrize('outer', [('HYPERLINK "a"',), ('REF x', _LOCKED)])
    def it_edits_a_link_inside_another_field_that_keeps_its_text(self, outer):
        inner = _field('HYPERLINK "b"', _text('cd'))
        # a field in the code is no part of the name of the field around it
        code, *lock = outer
        paragraph = _p(_field(code, _text('ab') + inner, *lock).replace(
            _S, _field('REF y', _text('z')) + _S, 1))
        assert paragraph.run_text == 'abcd'
        paragraph.replace_text('c', 'x')
        paragraph.replace_text('a', 'y')
        assert paragraph.run_text == 'ybxd'

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    def it_inserts_text_beside_a_field_in_a_link_into_the_link(self):
        paragraph = _p(_field(
            'HYPERLINK "a"', _field('REF x', _text('b')) + _text('cd')))
        paragraph.insert_text(1, 'x')
        assert paragraph.run_text == 'bxcd'
        paragraph.replace_text('x', 'y')  # it is not in the other field
        assert len(self._marks(paragraph)) == 8

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    def it_stays_in_a_run_that_gets_another_text(self):
        paragraph = _p(
            '<w:r><w:fldChar w:fldCharType="begin"/>'
            '<w:instrText>HYPERLINK "a"</w:instrText>'
            '<w:fldChar w:fldCharType="separate"/><w:t>bcd</w:t>'
            '<w:fldChar w:fldCharType="end"/><w:t>e</w:t></w:r>')
        marks = self._marks(paragraph)
        paragraph.runs[0].text = 'bxde'
        assert paragraph.run_text == 'bxde'
        assert self._marks(paragraph) == marks

    @pytest.mark.parametrize('value', ['yes', ''])
    def it_is_read_with_a_lock_that_is_not_valid(self, value):
        paragraph = self._paragraph(('REF x', ' w:fldLock="%s"' % value))
        assert paragraph.text == 'abcde'

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    def it_edits_a_link_in_a_later_paragraph_of_a_table_of_contents(self):
        # like the plain text there: only the field of the paragraph is known
        first, second = _add(
            Document().element.body,
            _B + _code('TOC') + _S + _field('HYPERLINK "a"', _text('One')),
            _field('HYPERLINK "b"', _text('Two')) + _E)
        with pytest.raises(ValueError, match='inside a field'):
            first.replace_text('n', 'x')
        second.replace_text('w', 'x')
        assert second.run_text == 'Txo'

    def but_it_does_not_edit_a_link_in_a_field_that_word_updates(self):
        paragraph = _p(_field('TOC', _field('HYPERLINK "a"', _text('bcd'))))
        with pytest.raises(ValueError):
            paragraph.replace_text('c', 'x')
        with pytest.raises(ValueError):
            paragraph.insert_text(1, 'x')
        assert paragraph.run_text == 'bcd'

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    def it_can_clear_one_of_its_runs(self):
        paragraph = _p(_field('HYPERLINK "a"', _text('bc') + _text('d')))
        paragraph.runs[3].clear()
        assert paragraph.run_text == 'd'
        assert len(self._marks(paragraph)) == 4

    @pytest.mark.parametrize('index', [1, 2, 3, 5])
    def but_it_cannot_clear_a_mark_or_the_code(self, index):
        paragraph = self._paragraph(('HYPERLINK "a"',))
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            paragraph.runs[index].clear()
        assert paragraph._p.xml == before

    @pytest.mark.parametrize('index', [1, 2])
    def it_gets_no_text_in_its_code(self, index):
        paragraph = self._paragraph(('HYPERLINK "a"',))
        with pytest.raises(ValueError):
            paragraph.runs[index].add_text('x')
        assert paragraph.run_text == 'abcde'

    @pytest.mark.parametrize('field', KEPT)
    @pytest.mark.parametrize('position', [1, 4])
    def it_inserts_text_beside_it_outside_the_field(self, position, field):
        paragraph = self._paragraph(field)
        paragraph.insert_text(position, 'x')
        paragraph.runs[4].clear()
        assert paragraph.run_text == 'axe'

    @pytest.mark.parametrize('field', KEPT)
    def it_goes_with_all_its_text(self, field):
        paragraph = self._paragraph(field)
        paragraph.remove_text(1, 4)
        assert paragraph.run_text == 'ae'
        assert self._marks(paragraph) == []

    @pytest.mark.parametrize('field', KEPT)
    def it_is_not_split(self, field):
        paragraph = self._paragraph(field)
        with pytest.raises(ValueError, match='inside a field'):
            paragraph.split(2)
        assert paragraph.run_text == 'abcde'

    @pytest.mark.parametrize('field', KEPT)
    def it_does_not_get_text_that_is_added_after_it(self, field):
        paragraph = self._paragraph(field)
        paragraph.replace_text('de', 'd, e')
        assert paragraph.run_text == 'abcd, e'
        assert paragraph.runs[4].text == 'bcd'

    @pytest.mark.parametrize('before, text, after, old_text, new_text', [
        ('See the ', 'Act', ' now', 'See the Act', 'See this District'),
        ('Section ', '12(a)', '', 'Section 12(a)', 'Clause 14(a)'),
        ('see ', 'the Act', ' of 1990', 'the Act of 1990', 'the Law from 2001'),
        ('see ', 'the Act', ' of 1990', 'Act of', 'Law')])
    def it_keeps_its_edges(self, before, text, after, old_text, new_text):
        # which part of the new text is for the field is not known
        paragraph = _p(
            _text(before) + _field('HYPERLINK "a"', _text(text)) + _text(after))
        xml = paragraph._p.xml
        with pytest.raises(ValueError, match='inside a field'):
            paragraph.replace_text(old_text, new_text)
        assert paragraph._p.xml == xml
        paragraph.replace_text(old_text, new_text, force=True)
        assert paragraph.run_text == (before + text + after).replace(
            old_text, new_text)

    @pytest.mark.parametrize('new_text', [
        'See One and Two.', 'Two and One', 'One, Two', 'Other', 'OxeTxo'])
    def it_does_not_get_text_for_the_field_next_to_it(self, new_text):
        paragraph = _p(
            _field('HYPERLINK "a"', _text('One'))
            + _field('HYPERLINK "b"', _text('Two')))
        with pytest.raises(ValueError, match='inside a field'):
            paragraph.replace_text('OneTwo', new_text)
        assert len(self._marks(paragraph)) == 8

    def it_keeps_its_edge_if_it_goes_on_in_another_paragraph(self):
        paragraph = _p(
            _text('see ') + _B + _code('HYPERLINK "a"') + _S + _text('Act'))
        with pytest.raises(ValueError, match='inside a field'):
            paragraph.replace_text('see Act', 'read Law')
        assert paragraph.run_text == 'see Act'

    def it_keeps_its_edge_in_a_run_with_a_part_of_its_text(self):
        paragraph = _p(
            '<w:r><w:t>a</w:t><w:fldChar w:fldCharType="begin"/>'
            '<w:instrText>HYPERLINK "a"</w:instrText>'
            '<w:fldChar w:fldCharType="separate"/><w:t>bc</w:t></w:r>'
            + _text('d') + _E)
        with pytest.raises(ValueError, match='inside a field'):
            paragraph.runs[0].text = 'other'
        assert paragraph.run_text == 'abcd'

    def it_gets_text_with_force_around_another_field(self):
        # the outer field goes on in another paragraph, so it stays
        paragraph = _p(_B + _code('REF x') + _S + _field('REF y', _text('a')))
        paragraph.insert_text(1, 'x', force=True)
        assert paragraph.run_text == 'ax'

    @pytest.mark.parametrize('before, text, after, new_text', [
        ('Under Title 5, see the ', 'Act', '', 'Under Act 5, see the Act'),
        ('Act 5 of ', 'Act', ' 1990', 'Law 5 of Act 1991'),
        ('See the ', 'Act', ' now', 'See the Act today')])
    def it_stays_if_its_text_does_not_change(
            self, before, text, after, new_text):
        paragraph = _p(
            _text(before) + _field('HYPERLINK "a"', _text(text)) + _text(after))
        paragraph.replace_text(before + text + after, new_text)
        assert paragraph.run_text == new_text
        assert paragraph.runs[4].text == text

    @pytest.mark.parametrize('field', KEPT)
    def but_it_is_an_error_if_new_text_around_it_has_its_text(self, field):
        # which part of the new text is for the field is not known
        paragraph = self._paragraph(field)
        before = paragraph._p.xml
        with pytest.raises(ValueError, match='inside a field'):
            paragraph.replace_text('abcde', 'x bcd y')
        assert paragraph._p.xml == before
        paragraph.replace_text('abcde', 'x bcd y', force=True)
        assert paragraph.run_text == 'x bcd y'
        assert self._marks(paragraph) == []

    @pytest.mark.xfail(
        raises=pytest.fail.Exception, reason='two fields count as one')
    def but_it_is_an_error_if_two_fields_go_and_new_text_has_their_text(self):
        paragraph = _p(
            _text('x') + _field('HYPERLINK "a"', _text('One'))
            + _field('HYPERLINK "b"', _text('Two')) + _text('y'))
        with pytest.raises(ValueError, match='inside a field'):
            paragraph.replace_text('xOneTwoy', 'One and Two')
        assert len(self._marks(paragraph)) == 8

    @pytest.mark.xfail(raises=ValueError, reason='every field rejects edits')
    def it_can_lose_a_field_in_it_with_all_the_text_of_that(self):
        link = _field(
            'HYPERLINK \\l "x"',
            _text('Title ') + _field('PAGEREF x', _text('78')))
        paragraph = _p(link)
        with pytest.raises(ValueError):
            paragraph.replace_text('Title 78', 'See page 78 there')
        assert len(self._marks(paragraph)) == 8
        paragraph.replace_text('Title 78', 'Name')
        assert paragraph.run_text == 'Name'
        assert len(self._marks(paragraph)) == 4

    def it_gets_no_text_if_there_is_other_text(self):
        paragraph = _p(
            _field('REF x', _text('ab')) + _field('HYPERLINK "a"', _text('cd'))
            + _text('ef'))
        paragraph.replace_text('abcdef', 'xyz')
        assert paragraph.run_text == 'xyz'
        assert self._marks(paragraph) == []

    # helpers --------------------------------------------------------

    @staticmethod
    def _paragraph(field):
        code, *rest = field
        return _p(_text('a') + _field(code, _text('bcd'), *rest) + _text('e'))

    @staticmethod
    def _marks(paragraph):
        return [
            child.get(qn('w:fldCharType')) or child.text
            for child in paragraph._p.iter(qn('w:fldChar'), qn('w:instrText'))]
