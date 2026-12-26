# encoding: utf-8

"""
Test suite for content controls (``<w:sdt>``), from |Document| to |SdtBase|.
"""

from __future__ import absolute_import, print_function, unicode_literals

import pytest

from docx import Document
from docx.enum.section import WD_HEADER_FOOTER
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Twips
from docx.text.paragraph import Paragraph

from .unitutil.cxml import element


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

    def it_can_have_a_paragraph_with_a_style(self):
        control = Document().add_sdt('a')
        control.add_paragraph('x', style='Heading 1')
        assert control.paragraphs[0].style.name == 'Heading 1'

    def it_keeps_the_spaces_around_its_text(self):
        paragraph = _add(Document(), _control('a', _run(' x ')))
        assert paragraph.sdts[0].text == ' x '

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

    def it_can_remove_the_text_of_each_of_its_runs(self):
        paragraph = _add(Document(), _control('a', _run('x') + _run('y')))
        paragraph.sdts[0].clear_content()
        assert paragraph.text == ''

    @pytest.mark.xfail(
        raises=AssertionError, reason=(
            'w:showingPlcHdr stays when the placeholder is removed'))
    def it_is_not_empty_if_text_replaces_its_placeholder(self):
        # with w:showingPlcHdr, the content is not real text (17.5.2.39)
        control = Document().add_sdt('a')
        control.add_paragraph('Click here')
        control._element.sdtPr._add_active_placeholder()
        control.clear_content()
        control.add_paragraph('x')
        assert (control.text, control.is_empty) == ('x', False)

    def it_shows_the_result_of_a_field(self):
        paragraph = _add(Document(), _control(
            'a', _run('Page ')
            + '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            + _run('5') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'))
        assert paragraph.sdts[0].text == paragraph.text == 'Page 5'

    @pytest.mark.parametrize('off', ['0', 'false', 'off'])
    @pytest.mark.xfail(
        raises=AssertionError, reason='only the presence of <w:showingPlcHdr> is read')
    def it_is_not_empty_if_the_placeholder_is_turned_off(self, off):
        paragraph = _add(Document(), _control(
            'a', _run('x'), '<w:showingPlcHdr w:val="%s"/>' % off))
        assert paragraph.sdts[0].is_empty is False

    @pytest.mark.xfail(raises=AttributeError, reason='it needs a <w:sdtPr>')
    def it_can_have_no_properties(self):
        # <w:sdtPr> is optional
        document = Document()
        paragraph = _add(document, (
            '<w:sdt><w:sdtContent>%s</w:sdtContent></w:sdt>' % _run('x')))
        (control,) = paragraph.sdts
        assert (control.name, control.is_empty) == (None, False)
        assert len(document.sdts_all) == 1

    @pytest.mark.xfail(raises=AttributeError, reason='the content is taken as required')
    def it_can_have_no_content(self):
        # <w:sdtContent> is optional
        paragraph = _add(Document(), (
            '<w:sdt><w:sdtPr><w:tag w:val="a"/></w:sdtPr></w:sdt>'))
        (control,) = paragraph.sdts
        assert (control.text, control.is_empty) == ('', True)

    @pytest.mark.xfail(raises=AttributeError, reason='the title is taken as required')
    def it_can_have_no_title(self):
        # <w:alias> is optional
        paragraph = _add(Document(), _control('a', _run('x')))
        assert paragraph.sdts[0].properties._element.alias_val is None

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the text of moved runs is read at their old place, too')
    def it_leaves_out_text_that_was_moved_away(self):
        # a move needs both ranges, with the same name (17.13.5.22)
        paragraph = _add(Document(), _control('a', (
            '<w:moveFromRangeStart w:id="1" w:author="A" '
            'w:date="2026-01-01T00:00:00Z" w:name="move1"/>'
            '<w:moveFrom w:id="2" w:author="A">%s</w:moveFrom>'
            '<w:moveFromRangeEnd w:id="1"/>' % _run('y')
            + _run('x')
            + '<w:moveToRangeStart w:id="3" w:author="A" '
            'w:date="2026-01-01T00:00:00Z" w:name="move1"/>'
            '<w:moveTo w:id="4" w:author="A">%s</w:moveTo>'
            '<w:moveToRangeEnd w:id="3"/>' % _run('y'))))
        assert paragraph.text == 'xy'
        assert paragraph.sdts[0].text == 'xy'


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

    def it_has_the_controls_of_each_kind_of_header_and_footer(self):
        document = Document()
        kinds = [
            'even_page_footer', 'even_page_header', 'first_page_footer',
            'first_page_header', 'footer', 'header']
        for kind in kinds:
            header = getattr(document.sections[0], kind)
            header.paragraphs[0].add_sdt(kind)
        assert sorted(document.sdts_all) == kinds

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='reading the controls adds each kind of header and footer')
    def it_adds_no_header_when_it_reads_its_controls(self):
        document = Document()
        before = document.element.xml
        document.sdts_all
        assert document.element.xml == before

    @pytest.mark.xfail(
        raises=AssertionError, reason='reading the controls of a document changes it')
    def it_knows_the_part_of_a_control_in_a_header(self):
        document = Document()
        header = document.sections[0].header
        header.add_sdt('a')
        assert document.sdts_all['a'].part is header.part

    def it_prefers_a_control_of_the_body_to_one_of_a_header(self):
        document = Document()
        document.sections[0].header.add_sdt('a')
        document.add_sdt('a')
        assert document.sdts_all['a'].part is document.part

    @pytest.mark.parametrize('is_there', [False, True])
    @pytest.mark.xfail(
        raises=(AttributeError, KeyError),
        reason='reading the controls of a document changes it')
    def it_skips_a_footer_that_is_not_one(self, is_there):
        # in a damaged file it can name no part, or another part
        document = Document()
        document.add_sdt('a')
        rId = 'rId99'
        if is_there:
            package = document.part.package
            rId = document.part.relate_to(Part(
                PackURI('/word/webSettings.xml'), 'application/xml', b'<x/>',
                package), 'webSettings')
        document.sections[0]._sectPr.add_footerReference(
            WD_HEADER_FOOTER.PRIMARY, rId)
        assert list(document.sdts_all) == ['a']

    @pytest.mark.parametrize('container', [
        '<w:del w:id="1" w:author="A">%s</w:del>',
        '<w:moveFrom w:id="1" w:author="A">%s</w:moveFrom>',
    ])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='controls that were deleted or moved away are included')
    def it_leaves_out_a_control_that_was_deleted(self, container):
        # as `paragraph.sdts` does
        document = Document()
        _add(document, container % ('<w:smartTag>%s</w:smartTag>' % (
            _control('a', _run('x')))))
        assert list(document.sdts_all) == []

    @pytest.mark.parametrize('place', ['header', 'table cell'])
    @pytest.mark.xfail(
        raises=AttributeError, reason='only a document can find all its controls')
    def it_has_all_the_controls_of_another_container(self, place):
        document = Document()
        container = {
            'header': lambda: document.sections[0].header,
            'table cell': lambda: document.add_table(1, 1).cell(0, 0),
        }[place]()
        container.add_sdt('a').add_sdt('in a')
        assert sorted(container.sdts_all) == ['a', 'in a']

    def it_can_give_a_control_in_a_header_a_title(self):
        control = Document().sections[0].header.add_sdt(
            'name', alias_name='Title')
        assert control.name == 'name'
        assert control.properties._element.alias_val == 'Title'

    @pytest.mark.xfail(
        raises=AssertionError, reason='the element is added at the end of its parent')
    def it_adds_a_control_after_the_text_and_before_the_section_properties(
            self):
        document = Document()
        document.add_paragraph('x')
        document.add_sdt('a').add_paragraph('y')
        assert [child.tag.split('}')[1] for child in document.element.body] == [
            'p', 'sdt', 'sectPr']

    @pytest.mark.parametrize('kwargs, expected', [
        ({}, 0), ({'temporary': 'false'}, 0), ({'temporary': 'true'}, 1),
        ({'temporary': True}, 1), ({'temporary': False}, 0),
    ])
    @pytest.mark.fails_for(
        cases=['kwargs2-1', 'kwargs3-1'], raises=AssertionError,
        reason='the element is added at the end of its parent')
    def it_makes_a_control_that_stays_unless_asked(self, kwargs, expected):
        control = Document().add_paragraph().add_sdt('name', **kwargs)
        assert len(control._element.xpath('w:sdtPr/w:temporary')) == expected

    @pytest.mark.parametrize('place', ['header', 'footnote'])
    @pytest.mark.fails_for(
        cases=['footnote'], raises=AttributeError,
        reason='the element is added at the end of its parent')
    def it_adds_a_control_to_a_header_or_a_note(self, place):
        document = Document()
        parent = {
            'header': lambda: document.sections[0].header,
            'footnote': lambda: document.add_paragraph('x').add_footnote(),
        }[place]()
        parent.add_sdt('a').add_paragraph('x')
        assert list(parent.sdts) == ['a']
        assert parent._element[-1].tag.endswith('}sdt')

    @pytest.mark.xfail(
        raises=AttributeError, reason='the method is there, but its element is not')
    def it_adds_a_control_to_a_table_cell(self):
        cell = Document().add_table(1, 1).cell(0, 0)
        cell.add_sdt('a').add_paragraph('x')
        assert list(cell.sdts) == ['a']


class DescribeParagraph_add_sdt(object):

    @pytest.mark.parametrize('kwargs, count', [
        (dict(text=''), 1), (dict(text='a'), 0)])
    def it_shows_a_bold_placeholder_in_an_empty_control(self, kwargs, count):
        paragraph = Document().add_paragraph()
        paragraph.add_sdt('tag', **kwargs)
        assert len(paragraph._p.xpath(
            'w:sdt[w:sdtPr/w:showingPlcHdr]/w:sdtContent/w:r[w:rPr/w:b]'
        )) == count

    def it_takes_the_tag_for_the_title_of_a_block_control(self):
        document = Document()
        document._body.add_sdt('tag')
        assert document.element.xpath('.//w:sdtPr/w:alias/@w:val') == ['tag']

    def it_adds_a_control_with_text(self):
        paragraph = Document().add_paragraph('a ')
        control = paragraph.add_sdt('name', text='b')
        assert (control.name, control.text) == ('name', 'b')
        assert control.properties.active_placeholder is False
        assert paragraph.text == 'a b'

    @pytest.mark.parametrize('text', [' a ', 'a\tb', 'a\nb'])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='spaces, tabs and line breaks are not written as Word needs')
    def it_writes_the_text_as_a_run_does(self, text):
        # xml:space="preserve", <w:tab/> and <w:br/>, as `add_run()` writes
        document = Document()
        control = document.add_paragraph().add_sdt('name', text=text)
        run = document.add_paragraph().add_run(text)
        (r,) = control._element.sdtContent.r_lst
        assert [child.xml for child in r if child is not r.rPr] == [
            child.xml for child in run._r]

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

    @pytest.mark.parametrize('kwargs, expected', [
        ({},                               []),
        ({'bold': True},                   ['b', 'bCs']),
        ({'italic': True},                 ['i']),
        ({'style': 'Strong'},              ['rStyle']),
        ({'style': 'Strong', 'bold': True, 'italic': True},
         ['rStyle', 'b', 'bCs', 'i']),
    ])
    def it_formats_the_text_and_the_control(self, kwargs, expected):
        # the format of the control is for text that the user adds
        control = Document().add_paragraph().add_sdt(
            'name', text='x', **kwargs)
        for place in ('w:sdtPr', 'w:sdtContent/w:r'):
            (rPr,) = control._element.xpath(place + '/w:rPr')
            assert [c.tag.split('}')[1] for c in rPr] == expected
            assert rPr.xpath('w:rStyle/@w:val') == (
                ['Strong'] if 'style' in kwargs else [])

    @pytest.mark.parametrize('alias_name, expected', [
        ('', 'name'), ('Title', 'Title'),
    ])
    def it_gives_the_control_a_title(self, alias_name, expected):
        control = Document().add_paragraph().add_sdt(
            'name', text='x', alias_name=alias_name)
        assert control.properties._element.alias_val == expected

    @pytest.mark.xfail(raises=AssertionError, reason='w:alias is written after w:tag')
    def it_writes_the_properties_in_the_order_of_the_schema(self):
        control = Document().add_paragraph().add_sdt('name')
        tags = [c.tag.split('}')[1] for c in control.properties._element]
        assert tags == ['rPr', 'alias', 'tag', 'showingPlcHdr']


class DescribeParagraph_sdts(object):

    def it_has_its_own_controls_but_not_those_in_them(self):
        paragraph = _add(Document(), (
            _control('a', _control('in a', _run('x')))
            + _control('b', _run('y'))))
        assert [control.name for control in paragraph.sdts] == ['a', 'b']
        assert paragraph.text == 'xy'

    @pytest.mark.parametrize('container', [
        '<w:hyperlink w:anchor="a">%s</w:hyperlink>',
        '<w:ins w:id="1" w:author="A">%s</w:ins>',
        '<w:smartTag w:element="e">%s</w:smartTag>',
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the paragraph are read')
    def it_has_the_controls_in_other_elements(self, container):
        paragraph = _add(
            Document(), container % _control('a', _run('x')))
        assert paragraph.text == 'x'
        assert [control.name for control in paragraph.sdts] == ['a']

    @pytest.mark.parametrize('container', [
        '<w:del w:id="1" w:author="A">%s</w:del>',
        '<w:moveFrom w:id="1" w:author="A">%s</w:moveFrom>',
        '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml">'
        '<v:textbox><w:txbxContent><w:p>%s</w:p></w:txbxContent></v:textbox>'
        '</v:shape></w:pict></w:r>',
    ])
    def it_leaves_out_the_controls_that_are_not_its_own(self, container):
        paragraph = _add(
            Document(), container % _control('a', _run('x')))
        assert paragraph.sdts == []

    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the paragraph are read')
    def it_finds_a_control_in_two_other_elements(self):
        paragraph = _add(Document(), (
            '<w:hyperlink w:anchor="a"><w:ins w:id="1" w:author="A">%s'
            '</w:ins></w:hyperlink>' % _control('a', _run('x'))
            + _control('b', _run('y'))))
        assert [control.name for control in paragraph.sdts] == ['a', 'b']


class DescribeParagraph_sdts_InATextBox(object):

    @pytest.mark.parametrize('content', [
        'w:sdt/(w:sdtPr/w:tag{w:val=x},w:sdtContent/w:p/w:r/w:t"a")',
        'w:p/w:sdt/(w:sdtPr/w:tag{w:val=x},w:sdtContent/w:r/w:t"a")',
    ], ids=['around a paragraph', 'in a paragraph'])
    def it_does_not_include_a_control_in_a_text_box(self, content):
        paragraph = Paragraph(element(
            'w:p/(w:r/w:pict/w:txbxContent/%s,w:sdt/(w:sdtPr/w:tag{w:val=y},'
            'w:sdtContent/w:r/w:t"b"))' % content), None)
        assert [control.name for control in paragraph.sdts] == ['y']


class DescribeSdt_Incomplete(object):

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='a content control or a link inside another element is not found')
    def it_has_no_tag_without_properties(self):
        sdt = _incomplete('w:sdt/w:sdtContent/w:r/w:t"x"')
        assert (sdt.properties.tag, sdt.name, sdt.text) == (None, None, 'x')
        assert not sdt.properties.active_placeholder


def _incomplete(cxml):
    return Paragraph(element('w:p/' + cxml), None).sdts[0]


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
