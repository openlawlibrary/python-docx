# encoding: utf-8

"""
Test suite for content controls (``<w:sdt>``), from |Document| to |SdtBase|.
"""

from __future__ import absolute_import, print_function, unicode_literals

import pytest

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Twips


class DescribeContentControl(object):

    def it_knows_its_name_and_its_text(self):
        document = Document()
        _add(document, _control('date', _run('May ') + _run('1')))
        (control,) = document.paragraphs[0].sdts
        assert (control.name, control.text) == ('date', 'May 1')
        assert document.paragraphs[0].text == 'May 1'

    @pytest.mark.parametrize('properties, content, expected', [
        ('',                    'x', False),
        ('',                    '',  True),
        ('<w:showingPlcHdr/>',  'x', True),
    ])
    def it_is_empty_if_it_shows_a_placeholder_or_nothing(
            self, properties, content, expected):
        paragraph = _add(
            Document(), _control('a', _run(content), properties))
        assert paragraph.sdts[0].is_empty is expected

    def it_has_the_paragraphs_and_tables_added_to_it(self):
        control = Document().add_sdt('a')
        control.add_paragraph('one')
        control.add_table(rows=2, cols=3, width=Twips(9000))
        control.add_paragraph('two')
        assert [p.text for p in control.paragraphs] == ['one', 'two']
        (table,) = control.tables
        assert (len(table.rows), len(table.columns)) == (2, 3)
        assert [column.width.twips for column in table.columns] == [3000] * 3

    def it_can_have_another_control_in_it(self):
        document = Document()
        document.add_sdt('outer').add_sdt('inner').add_paragraph('x')
        assert list(document.sdts) == ['outer']
        assert list(document.sdts['outer'].sdts) == ['inner']
        assert document.sdts['outer'].text == 'x'

    @pytest.mark.parametrize('text', ['', 'some text'])
    def it_can_remove_its_text(self, text):
        document = Document()
        control = document.add_paragraph().add_sdt('a', text=text)
        assert control.text != ''
        control.clear_content()
        assert (control.text, control.is_empty) == ('', True)
        assert list(document.sdts_all) == ['a']


class DescribeDocument_sdts(object):

    def it_knows_its_own_controls_and_all_controls(self):
        document = Document()
        document.add_sdt('block').add_paragraph('').add_sdt('in block')
        document.add_paragraph('').add_sdt('inline')
        cell = document.add_table(1, 1).cell(0, 0)
        cell.paragraphs[0].add_sdt('in cell')
        document.sections[0].header.paragraphs[0].add_sdt('in header')

        assert list(document.sdts) == ['block']
        assert sorted(document.sdts_all) == [
            'block', 'in block', 'in cell', 'in header', 'inline']
        assert document.sdts_all['inline'].name == 'inline'


class DescribeParagraph_add_sdt(object):

    def it_adds_a_control_with_text(self):
        paragraph = Document().add_paragraph('a ')
        control = paragraph.add_sdt('name', text='b')
        assert (control.name, control.text) == ('name', 'b')
        assert control.properties.active_placeholder is False
        assert paragraph.text == 'a b'

    @pytest.mark.parametrize('placeholder_txt, expected', [
        (None,         'Click or tap here to enter text'),
        ('Click here', 'Click here'),
    ])
    def it_adds_a_placeholder_if_there_is_no_text(
            self, placeholder_txt, expected):
        control = Document().add_paragraph().add_sdt(
            'name', placeholder_txt=placeholder_txt)
        assert control.text == expected
        assert control.properties.active_placeholder is True
        (style,) = control._element.xpath('.//w:sdtContent//w:rStyle')
        assert style.val == 'PlaceholderText'


def _add(document, content):
    """Add a paragraph with the XML *content* to *document*; return it."""
    paragraph = document.add_paragraph()
    xml = '<w:p %s>%s</w:p>' % (nsdecls('w', 'r'), content)
    for child in list(parse_xml(xml)):
        paragraph._p.append(child)
    return paragraph


def _control(tag, content, properties=''):
    return (
        '<w:sdt><w:sdtPr><w:tag w:val="%s"/>%s</w:sdtPr>'
        '<w:sdtContent>%s</w:sdtContent></w:sdt>' % (tag, properties, content))


def _run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text
