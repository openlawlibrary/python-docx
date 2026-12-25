# encoding: utf-8

"""
Test suite for the docx.text.hyperlink module.
"""

from __future__ import absolute_import, print_function, unicode_literals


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
