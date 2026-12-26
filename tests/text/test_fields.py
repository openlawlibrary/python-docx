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

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_keeps_the_text_of_a_field_and_no_run_that_shows_nothing(self):
        document = Document()
        (paragraph,) = _add(
            document.element.body,
            _text('Page ') + _B + _code('PAGE') + _S + _text('10') + _E
            + _text(' of'))
        document.flatten_fields()
        assert [run.text for run in paragraph.runs] == ['Page ', '10', ' of']
        assert not paragraph._p.has_fields

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='an edit turns the fields into plain text, or cuts one')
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

    @pytest.mark.xfail(
        raises=(AssertionError, AttributeError),
        reason='text inside direction marks, simple fields and custom XML is not read')
    def it_flattens_the_short_form_of_a_field(self):
        document = Document()
        (paragraph,) = _add(
            document.element.body,
            '<w:fldSimple w:instr="PAGE">%s</w:fldSimple>' % _text('3'))
        document.flatten_fields()
        assert paragraph.text == '3'
        assert not document.element.xpath(
            '//w:fldSimple | //w:fldChar | //w:instrText')

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_flattens_the_fields_of_a_header(self):
        document = Document()
        header = document.sections[0].header
        _add(header._element, _B + _code('PAGE') + _S + _text('4') + _E)
        document.flatten_fields()
        assert header.paragraphs[-1].text == '4'
        assert not header._element.xpath('.//w:fldChar')

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='an edit turns the fields into plain text, or cuts one')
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
    @pytest.mark.xfail(
        raises=AttributeError,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_leaves_a_damaged_field_as_it_is(self, content):
        document = Document()
        (paragraph,) = _add(document.element.body, content)
        before = paragraph._p.xml
        document.flatten_fields()
        assert paragraph._p.xml == before
        assert paragraph.text == 'a'

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_allows_every_edit_after_it(self):
        document = Document()
        (paragraph,) = _add(
            document.element.body, _B + _code('PAGE') + _S + _text('10') + _E)
        with pytest.raises(ValueError):
            paragraph.replace_char('0', '1')
        document.flatten_fields()
        paragraph.replace_char('0', '1')
        assert paragraph.text == '11'

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='an edit turns the fields into plain text, or cuts one')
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

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='an edit turns the fields into plain text, or cuts one')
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
    @pytest.mark.xfail(
        raises=(IndexError, pytest.fail.Exception),
        reason='an edit turns the fields into plain text, or cuts one')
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
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='an edit turns the fields into plain text, or cuts one')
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

    @pytest.mark.xfail(
        raises=IndexError,
        reason='an edit turns the fields into plain text, or cuts one')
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
    @pytest.mark.xfail(
        raises=(AttributeError, pytest.fail.Exception),
        reason='an edit turns the fields into plain text, or cuts one')
    def it_cannot_get_content_where_an_update_would_remove_it(
            self, index, edit):
        paragraph = _p(_B + _code('PAGE') + _S + _text('10') + _E)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            edit(paragraph.runs[index])
        assert paragraph._p.xml == before

    @pytest.mark.xfail(
        raises=IndexError,
        reason='an edit turns the fields into plain text, or cuts one')
    def it_can_give_a_field_its_first_result(self):
        paragraph = _p(_B + _code('PAGE') + _S + '<w:r/>' + _E)
        paragraph.runs[3].text = '7'
        assert paragraph.run_text == '7'
        assert paragraph._p.has_fields

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='an edit turns the fields into plain text, or cuts one')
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
    @pytest.mark.xfail(
        raises=IndexError,
        reason='text inside direction marks, simple fields and custom XML is not read')
    def it_cannot_change_a_part_of_the_field(self, edit):
        paragraph = _p(_text('a') + _simple(_text('1') + _text('0')))
        with pytest.raises(ValueError):
            edit(paragraph.runs[1])
        assert paragraph.run_text == 'a10'

    @pytest.mark.xfail(
        raises=IndexError,
        reason='text inside direction marks, simple fields and custom XML is not read')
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
    @pytest.mark.fails_for(
        cases=['simple'], raises=AssertionError,
        reason='text inside direction marks, simple fields and custom XML is not read')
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
        assert control.text == ''
        assert next(document.element.iter(qn('w:fldChar')), None) is None

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
    def but_it_cannot_be_cleared_with_a_part_of_a_field(self):
        paragraph = _p(
            _B + _code('REF x') + _S + '<w:sdt><w:sdtContent>%s'
            '</w:sdtContent></w:sdt>' % _text('1') + _text('0') + _E)
        before = paragraph._p.xml
        with pytest.raises(ValueError):
            paragraph.sdts[0].clear_content()
        assert paragraph._p.xml == before


class DescribeSdt_WithALinkedControl(object):

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit of a control that shows data from elsewhere is lost in Word')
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
    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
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
    @pytest.mark.fails_for(
        cases=['pairs0-None'], raises=pytest.fail.Exception,
        reason='an edit turns the fields into plain text, or cuts one')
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
