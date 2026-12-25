# encoding: utf-8

"""
Test suite for the docx.text.hyperlink module.
"""

from __future__ import absolute_import, print_function, unicode_literals

from io import BytesIO

import pytest

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls


class DescribeHyperlink(object):

    def it_knows_the_url_of_a_hyperlink_in_the_body(self):
        paragraph = Document().add_paragraph('See ')

        hyperlink = paragraph.add_hyperlink('the site', 'https://example.com/body')

        assert hyperlink.link == 'https://example.com/body'

    def it_keeps_the_url_of_a_hyperlink_in_a_footnote_in_the_footnotes_part(self):
        document = Document()
        footnote = document.add_paragraph('See').add_footnote()
        paragraph = footnote.paragraphs[0]

        hyperlink = paragraph.add_hyperlink('the site', 'https://example.com/note')

        rId = hyperlink._h.relationship_id
        assert paragraph.part is not document.part
        assert paragraph.part.rels[rId].target_ref == 'https://example.com/note'
        assert hyperlink.link == 'https://example.com/note'

    def it_knows_the_name_of_the_bookmark_that_it_leads_to(self):
        paragraph = Document().add_paragraph('See ')
        hyperlink = paragraph.add_hyperlink('the rule', 'rule_1')
        assert (hyperlink.text, hyperlink.link) == ('the rule', 'rule_1')
        assert hyperlink._h.xpath('w:r/w:rPr/w:rStyle/@w:val') == ['Hyperlink']
        assert paragraph.text == 'See the rule'

    @pytest.mark.parametrize('content, expected', [
        ('%s%s',                                                    'ab'),
        ('%s<w:ins w:id="1" w:author="A">%s</w:ins>',               'ab'),
        ('%s<w:moveTo w:id="1" w:author="A">%s</w:moveTo>',         'ab'),
        ('%s<w:smartTag w:element="e">%s</w:smartTag>',             'ab'),
        ('%s<w:sdt><w:sdtContent>%s</w:sdtContent></w:sdt>',        'ab'),
        ('%s<w:del w:id="1" w:author="A">%s</w:del>',               'a'),
        ('%s<w:moveFrom w:id="1" w:author="A">%s</w:moveFrom>',     'a'),
    ])
    def it_has_the_text_of_the_runs_that_word_shows(self, content, expected):
        paragraph = _paragraph(
            '<w:hyperlink w:anchor="a">%s</w:hyperlink>'
            % content % (_run('a'), _run('b')))
        assert paragraph.hyperlinks[0].text == expected
        assert paragraph.text == expected

    def it_leaves_out_text_that_was_deleted(self):
        # the text of a deleted run is in <w:delText> (17.3.3.7)
        paragraph = _paragraph(
            '<w:hyperlink w:anchor="a">%s<w:del w:id="1" w:author="A"><w:r>'
            '<w:delText>b</w:delText></w:r></w:del></w:hyperlink>' % _run('a'))
        assert paragraph.hyperlinks[0].text == paragraph.text == 'a'

    @pytest.mark.parametrize('container', [
        '<w:fldSimple w:instr=" PAGE ">%s</w:fldSimple>',
        '<w:dir w:val="ltr">%s</w:dir>',
        '<w:bdo w:val="ltr">%s</w:bdo>',
        '<w:customXml w:element="e">%s</w:customXml>',
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='the runs in this element are left out')
    def it_has_the_text_in_other_elements(self, container):
        paragraph = _paragraph(
            '<w:hyperlink w:anchor="a">%s%s</w:hyperlink>'
            % (_run('a'), container % _run('b')))
        assert paragraph.hyperlinks[0].text == 'ab'

    def it_can_be_added_to_a_header(self):
        paragraph = Document().sections[0].header.paragraphs[0]
        hyperlink = paragraph.add_hyperlink('the site', 'https://example.com/')
        assert hyperlink.link == 'https://example.com/'

    @pytest.mark.xfail(raises=AssertionError, reason='the anchor is left out')
    def it_knows_the_place_in_the_page_that_it_leads_to(self):
        # Word opens the page at the anchor, although the spec says that r:id
        # supersedes w:anchor (17.16.22).
        paragraph = Document().add_paragraph()
        hyperlink = paragraph.add_hyperlink('x', 'https://example.com/a')
        hyperlink._h.anchor = 'part2'
        assert hyperlink.link == 'https://example.com/a#part2'

    @pytest.mark.parametrize('url', [
        'mailto:someone@example.com',
        'ftp://example.com/file',
        'https://example.technology/',
        'https://example.com:8080/a?b=c#d',
        'https://example.com#part',
        'https://someone@example.com/',
        'https://a_b.example.com/',
        'https://example.xn--p1ai/',
        'http://server/a',
        'file:///C:/a.pdf',
        'tel:+15550100',
        '/files/a.pdf',
        'a.pdf#page=2',
        '#part',
    ])
    @pytest.mark.fails_for(
        but_not=['https://example.com:8080/a?b=c#d'], raises=AssertionError,
        reason='it is written as the name of a bookmark')
    def it_can_have_any_url(self, url):
        hyperlink = Document().add_paragraph().add_hyperlink('x', url)
        assert hyperlink._h.anchor is None
        assert hyperlink.link == url

    def it_keeps_the_url_when_the_document_is_saved(self):
        document = Document()
        url = 'mailto:a@example.com?subject=b&cc=c'
        document.add_paragraph().add_hyperlink('x', url)
        stream = BytesIO()
        document.save(stream)
        (hyperlink,) = Document(stream).paragraphs[0].hyperlinks
        assert hyperlink.link == url

    @pytest.mark.parametrize('name', ['rIdentity', 'sec-1.2', '§ 1'])
    @pytest.mark.fails_for(
        cases=['rIdentity'], raises=KeyError,
        reason='a name that starts with "rId" is read as a relationship')
    def it_can_lead_to_a_bookmark_with_any_name(self, name):
        hyperlink = Document().add_paragraph().add_hyperlink('x', name)
        assert hyperlink._h.anchor == hyperlink.link == name
        assert hyperlink._h.relationship_id is None


class DescribeParagraph_hyperlinks(object):

    @pytest.mark.parametrize('container', [
        '<w:del w:id="1" w:author="A"><w:sdt><w:sdtContent>%s</w:sdtContent>'
        '</w:sdt></w:del>',
        '<w:moveFrom w:id="1" w:author="A"><w:sdt><w:sdtContent>%s'
        '</w:sdtContent></w:sdt></w:moveFrom>',
        '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml">'
        '<v:textbox><w:txbxContent><w:p>%s</w:p></w:txbxContent></v:textbox>'
        '</v:shape></w:pict></w:r>',
        # not valid, but read all the same
        '<w:del w:id="1" w:author="A">%s</w:del>',
    ])
    def it_leaves_out_the_hyperlinks_that_are_not_its_own(self, container):
        paragraph = _paragraph(
            container % '<w:hyperlink w:anchor="a">%s</w:hyperlink>'
            % _run('x'))
        assert paragraph.hyperlinks == []

    def it_has_a_hyperlink_whose_text_is_deleted(self):
        # tracking a deletion inside a link leaves the link in place
        paragraph = _paragraph(
            '<w:hyperlink w:anchor="a"><w:del w:id="1" w:author="A"><w:r>'
            '<w:delText>x</w:delText></w:r></w:del></w:hyperlink>')
        assert [(h.link, h.text) for h in paragraph.hyperlinks] == [('a', '')]

    @pytest.mark.parametrize('container', [
        '<w:sdt><w:sdtContent>%s</w:sdtContent></w:sdt>',
        '<w:smartTag w:element="e">%s</w:smartTag>',
        '<w:ins w:id="1" w:author="A"><w:smartTag w:element="e">%s'
        '</w:smartTag></w:ins>',
        # not valid, but read all the same
        '<w:ins w:id="1" w:author="A">%s</w:ins>',
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the paragraph are read')
    def it_has_the_hyperlinks_in_other_elements(self, container):
        paragraph = _paragraph(
            container % '<w:hyperlink w:anchor="a">%s</w:hyperlink>'
            % _run('x'))
        assert paragraph.text == 'x'
        assert [h.link for h in paragraph.hyperlinks] == ['a']
        assert [item.link for item in paragraph.runs_and_hyperlinks] == ['a']


class DescribeParagraph_text(object):

    @pytest.mark.parametrize('container', [
        '<w:fldSimple w:instr=" PAGE ">%s</w:fldSimple>',
        '<w:dir w:val="ltr">%s</w:dir>',
        '<w:bdo w:val="ltr">%s</w:bdo>',
        '<w:customXml w:element="e">%s</w:customXml>',
        '<w:hyperlink w:anchor="a"><w:fldSimple w:instr=" PAGE ">%s'
        '</w:fldSimple></w:hyperlink>',
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='the runs in this element are left out')
    def it_has_the_text_in_other_elements(self, container):
        paragraph = _paragraph(_run('a') + container % _run('b'))
        assert paragraph.text == 'ab'


class DescribeParagraph_add_field(object):

    def it_adds_a_field_that_has_no_result_yet(self):
        paragraph = Document().add_paragraph('Page ')
        paragraph.add_field(' PAGE ')
        assert paragraph._p.xpath('.//w:fldChar/@w:fldCharType') == [
            'begin', 'end']
        (code,) = paragraph._p.xpath(
            'w:r[w:fldChar][1]/following-sibling::w:r[1]/w:instrText')
        assert code.text == ' PAGE '
        assert paragraph.text == 'Page '

    def it_adds_a_field_with_no_code(self):
        paragraph = Document().add_paragraph()
        paragraph.add_field()
        assert paragraph._p.xpath('.//w:fldChar/@w:fldCharType') == [
            'begin', 'end']
        assert paragraph._p.xpath('.//w:instrText') == []


class DescribeRun_clear(object):

    def it_raises_on_a_run_with_a_mark_that_its_field_needs(self):
        paragraph = _paragraph(
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/><w:t>1</w:t></w:r>'
            '<w:r><w:t>2</w:t><w:fldChar w:fldCharType="end"/></w:r>')
        assert paragraph.text == '12'
        before = paragraph._p.xml
        for run in paragraph.runs[0], paragraph.runs[-1]:
            with pytest.raises(ValueError):
                run.clear()
        assert paragraph._p.xml == before

    def it_clears_a_run_with_a_whole_field(self):
        paragraph = _paragraph(
            '<w:r><w:t>a</w:t><w:fldChar w:fldCharType="begin"/>'
            '<w:instrText> PAGE </w:instrText>'
            '<w:fldChar w:fldCharType="separate"/><w:t>1</w:t>'
            '<w:fldChar w:fldCharType="end"/></w:r>')
        paragraph.runs[0].clear()
        assert len(paragraph.runs[0]._r) == 0


class DescribeParagraph_runs_and_hyperlinks(object):

    def it_has_a_hyperlink_in_place_of_its_runs(self):
        paragraph = _paragraph(
            _run('See ') + '<w:hyperlink w:anchor="a">%s%s</w:hyperlink>'
            % (_run('the '), _run('rule')) + _run('.'))
        items = paragraph.runs_and_hyperlinks
        assert [item.text for item in items] == ['See ', 'the rule', '.']
        assert items[1].link == 'a'
        assert [run.text for run in paragraph.runs] == [
            'See ', 'the ', 'rule', '.']


def _paragraph(content):
    """Return a paragraph of a new document with the XML *content*."""
    paragraph = Document().add_paragraph()
    xml = '<w:p %s>%s</w:p>' % (nsdecls('w', 'r'), content)
    for child in list(parse_xml(xml)):
        paragraph._p.append(child)
    return paragraph


def _run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text
