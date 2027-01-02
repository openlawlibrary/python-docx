# encoding: utf-8

"""
Test suite for the docx.oxml.parts module.
"""

from __future__ import absolute_import, print_function, unicode_literals

import pytest

from docx.oxml.document import CT_Body

from ...unitutil.cxml import element, xml
from ...unitutil.mock import method_mock


class DescribeCT_Body(object):

    def it_can_clear_all_its_content(self, clear_fixture):
        body, expected_xml = clear_fixture
        body.clear_content()
        assert body.xml == expected_xml

    def it_can_add_a_section_break(self, section_break_fixture):
        body, expected_xml = section_break_fixture
        sectPr = body.add_section_break()
        assert body.xml == expected_xml
        assert sectPr is body.get_or_add_sectPr()

    @pytest.mark.parametrize('before, after', [
        ('w:body', 'w:body/w:p{w:rsidR=1}'),
        ('w:body/w:p', 'w:body/(w:p,w:p{w:rsidR=1})'),
        ('w:body/w:sectPr', 'w:body/(w:p{w:rsidR=1},w:sectPr)'),
        ('w:body/(w:p,w:sectPr)', 'w:body/(w:p,w:p{w:rsidR=1},w:sectPr)'),
        ('w:body/(w:p,w:sectPr,w:bookmarkEnd)',
         'w:body/(w:p,w:p{w:rsidR=1},w:sectPr,w:bookmarkEnd)'),
        # not valid, but some documents have more than one w:sectPr
        ('w:body/(w:p,w:sectPr,w:sectPr)',
         'w:body/(w:p,w:p{w:rsidR=1},w:sectPr,w:sectPr)'),
        ('w:body/(w:sectPr,w:p,w:sectPr)',
         'w:body/(w:sectPr,w:p,w:p{w:rsidR=1},w:sectPr)'),
    ])
    def it_adds_a_paragraph_at_the_end_of_the_content(self, before, after):
        body = element(before)
        body._insert_p(element('w:p{w:rsidR=1}'))
        assert body.xml == xml(after)

    def it_adds_a_paragraph_without_a_search_of_the_content(self, request):
        first_child_found_in_ = method_mock(
            request, CT_Body, 'first_child_found_in')
        element('w:body/(w:p,w:sectPr)').add_p()
        first_child_found_in_.assert_not_called()

    @pytest.mark.xfail(
        raises=AssertionError, reason='a child element is added in the wrong place')
    def it_adds_a_content_control_after_the_other_content(self):
        body = element('w:body/(w:tbl,w:p,w:sectPr)')
        body._add_sdt()
        assert body.xml == xml('w:body/(w:tbl,w:p,w:sdt,w:sectPr)')

    # fixtures -------------------------------------------------------

    @pytest.fixture(params=[
        ('w:body',                 'w:body'),
        ('w:body/w:p',             'w:body'),
        ('w:body/w:tbl',           'w:body'),
        ('w:body/w:sectPr',        'w:body/w:sectPr'),
        ('w:body/(w:p, w:sectPr)', 'w:body/w:sectPr'),
    ])
    def clear_fixture(self, request):
        before_cxml, after_cxml = request.param
        body = element(before_cxml)
        expected_xml = xml(after_cxml)
        return body, expected_xml

    @pytest.fixture
    def section_break_fixture(self):
        body = element('w:body/w:sectPr/w:type{w:val=foobar}')
        expected_xml = xml(
            'w:body/('
            '  w:p/w:pPr/w:sectPr/w:type{w:val=foobar},'
            '  w:sectPr/w:type{w:val=foobar}'
            ')'
        )
        return body, expected_xml
