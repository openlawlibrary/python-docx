# encoding: utf-8

"""
Test suite for the docx.oxml.styles module.
"""

from __future__ import (
    absolute_import, division, print_function, unicode_literals
)

import weakref

import pytest

from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml.styles import CT_Style, CT_Styles

from ..unitutil.cxml import element, xml
from ..unitutil.memory import class_state, no_cycle_collector
from ..unitutil.mock import method_mock


class DescribeCT_Style(object):

    @pytest.mark.parametrize('cxml, expected', [
        ('w:style', None),
        ('w:style/w:pPr/w:numPr/w:ilvl{w:val=1}', None),
        ('w:style/w:pPr/w:numPr/w:numId{w:val=7}', 7),
    ])
    def it_knows_the_numId_of_its_list(self, cxml, expected):
        assert element(cxml).numId == expected

    def it_reads_its_numId_again_after_a_change(self):
        style = element('w:style/w:pPr/w:numPr/w:numId{w:val=7}')
        assert style.numId == 7

        style.pPr.numPr.numId.set(qn('w:val'), '8')
        assert style.numId == 8

        style.remove(style.pPr)
        assert style.numId is None


class DescribeCT_Styles(object):

    def it_can_add_a_style_of_type(self, add_fixture):
        styles, name, style_type, builtin, expected_xml = add_fixture
        style = styles.add_style_of_type(name, style_type, builtin)
        assert styles.xml == expected_xml
        assert style is styles[-1]

    def it_finds_a_style_whose_id_has_both_kinds_of_quote(self):
        styles = element('w:styles/(w:style,w:style)')
        styles[1].set(qn('w:styleId'), 'a"b\'c')
        assert styles.get_by_id('a"b\'c') is styles[1]

    def it_finds_a_style_whose_name_has_both_kinds_of_quote(self):
        styles = element('w:styles/(w:style/w:name,w:style/w:name)')
        styles[1][0].set(qn('w:val'), 'a"b\'c')
        assert styles.get_by_name('a"b\'c') is styles[1]

    def it_is_freed_with_its_caches_once_nothing_holds_it(self):
        styles = _styles_with_caches()
        refs = [weakref.ref(e) for e in styles.iter()]
        with no_cycle_collector():
            del styles
            assert [ref() for ref in refs] == [None] * len(refs)

    def it_keeps_its_caches_out_of_its_class(self):
        before = class_state(CT_Styles, CT_Style)
        _styles_with_caches()
        assert class_state(CT_Styles, CT_Style) == before

    def it_maps_each_styleId_to_the_first_style_that_has_it(self):
        styles = element(
            'w:styles/(w:style{w:type=paragraph,w:styleId=A},'
            'w:style{w:type=character,w:styleId=A})'
        )
        assert styles.styles_by_id()['A'] is styles[0]
        assert styles.get_by_id('A') is styles[0]

    def it_finds_the_first_style_that_has_a_name(self):
        styles = element(
            'w:styles/(w:style,w:style/w:name{w:val=Foo},'
            'w:style/w:name{w:val=Foo})'
        )
        assert styles.get_by_name('Foo') is styles[1]
        assert styles.get_by_name('Bar') is None
        assert styles.get_by_name(None) is None

    def it_finds_a_style_whose_name_has_a_double_quote(self):
        styles = element('w:styles')
        style = styles.add_style_of_type(
            'My "Foo"', WD_STYLE_TYPE.PARAGRAPH, False)
        assert styles.get_by_name('My "Foo"') is style

    def it_finds_a_style_by_name_without_another_search(self, request):
        styles = element(
            'w:styles/(w:style/w:name{w:val=Foo},w:style/w:name{w:val=Bar})'
        )
        styles.get_by_name('Foo')
        xpath_ = method_mock(request, CT_Styles, 'xpath')
        assert styles.get_by_name('Bar') is styles[1]
        xpath_.assert_not_called()

    def it_finds_a_style_by_name_again_after_a_change(
            self, name_change_fixture):
        styles, change, expected_ids = name_change_fixture
        assert _ids_by_name(styles) == ['A', 'B', None]
        change(styles)
        assert _ids_by_name(styles) == expected_ids

    def it_finds_the_last_default_style_of_a_type(self):
        styles = element(
            'w:styles/(w:style{w:type=paragraph,w:default=1,w:styleId=A},'
            'w:style{w:type=paragraph,w:default=1,w:styleId=B},'
            'w:style{w:type=character,w:default=1,w:styleId=C})'
        )
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH).styleId == 'B'

    def it_looks_through_its_styles_once_until_they_change(self, request):
        styles = element(
            'w:styles/w:style{w:type=paragraph,w:default=1,w:styleId=A}'
        )
        iter_styles_ = method_mock(
            request, CT_Styles, '_iter_styles',
            side_effect=lambda self: iter(self.xpath('w:style')),
        )
        styles.default_for(WD_STYLE_TYPE.PARAGRAPH)
        styles.default_for(WD_STYLE_TYPE.CHARACTER)
        looks_before_change = iter_styles_.call_count
        styles[0].set(qn('w:styleId'), 'B')
        styles.default_for(WD_STYLE_TYPE.PARAGRAPH)
        assert (looks_before_change, iter_styles_.call_count) == (1, 2)

    def it_finds_the_default_style_again_after_a_change(
            self, default_change_fixture):
        styles, change, expected_style_id = default_change_fixture
        assert styles.default_for(WD_STYLE_TYPE.PARAGRAPH).styleId == 'A'
        change(styles)
        default = styles.default_for(WD_STYLE_TYPE.PARAGRAPH)
        assert getattr(default, 'styleId', None) == expected_style_id

    # fixtures -------------------------------------------------------

    @pytest.fixture(params=[
        ('w:styles', 'Foo Bar',   WD_STYLE_TYPE.LIST,      False,
         'w:styles/w:style{w:type=numbering,w:customStyle=1,w:styleId=FooBar'
         '}/w:name{w:val=Foo Bar}'),
        ('w:styles', 'heading 1', WD_STYLE_TYPE.PARAGRAPH, True,
         'w:styles/w:style{w:type=paragraph,w:styleId=Heading1}/w:name{w:val'
         '=heading 1}'),
    ])
    def add_fixture(self, request):
        styles_cxml, name, style_type, builtin, expected_cxml = request.param
        styles = element(styles_cxml)
        expected_xml = xml(expected_cxml)
        return styles, name, style_type, builtin, expected_xml

    @pytest.fixture(params=[
        (lambda styles: _style(styles, 'B').set(qn('w:default'), '1'), 'B'),
        (lambda styles: _style(styles, 'A').attrib.pop(qn('w:default')), None),
        (lambda styles: _style(styles, 'A').set(qn('w:type'), 'character'),
         None),
        (lambda styles: _style(styles, 'C').set(qn('w:type'), 'paragraph'),
         'C'),
        (lambda styles: styles.remove(_style(styles, 'A')), None),
        (lambda styles: styles.append(
            element('w:style{w:type=paragraph,w:default=1,w:styleId=D}')),
         'D'),
        (lambda styles: styles.add_style_of_type(
            'D', WD_STYLE_TYPE.PARAGRAPH, False).set(qn('w:default'), '1'),
         'D'),
    ])
    def default_change_fixture(self, request):
        change, expected_style_id = request.param
        styles = element(
            'w:styles/(w:style{w:type=paragraph,w:default=1,w:styleId=A},'
            'w:style{w:type=paragraph,w:styleId=B},'
            'w:style{w:type=character,w:default=1,w:styleId=C})'
        )
        return styles, change, expected_style_id

    @pytest.fixture(params=[
        (lambda styles: setattr(styles[0], 'name_val', 'Baz'),
         [None, 'B', 'A']),
        (lambda styles: styles[0].find(qn('w:name')).set(qn('w:val'), 'Baz'),
         [None, 'B', 'A']),
        (lambda styles: styles[0].remove(styles[0].find(qn('w:name'))),
         [None, 'B', None]),
        (lambda styles: styles.remove(styles[1]), ['A', None, None]),
        (lambda styles: styles.add_style_of_type(
            'Baz', WD_STYLE_TYPE.PARAGRAPH, False), ['A', 'B', 'Baz']),
        (lambda styles: styles.insert(0, element(
            'w:style{w:styleId=C}/w:name{w:val=Foo}')), ['C', 'B', None]),
    ])
    def name_change_fixture(self, request):
        change, expected_ids = request.param
        styles = element(
            'w:styles/(w:style{w:styleId=A}/w:name{w:val=Foo},'
            'w:style{w:styleId=B}/w:name{w:val=Bar})'
        )
        return styles, change, expected_ids


# helpers ------------------------------------------------------------

def _ids_by_name(styles):
    found = [styles.get_by_name(name) for name in ('Foo', 'Bar', 'Baz')]
    return [None if style is None else style.styleId for style in found]


def _style(styles, style_id):
    return styles.xpath('w:style[@w:styleId="%s"]' % style_id)[0]


def _styles_with_caches():
    styles = element(
        'w:styles/(w:style{w:type=paragraph,w:default=1,w:styleId=A},'
        'w:style{w:type=character,w:styleId=B})'
    )
    styles.styles_by_id()
    styles[1].styleId = 'C'
    styles[1].name_val = 'Foo'
    # fill every cache after the last change, which empties them
    styles.styles_by_id()
    styles.get_by_name('Foo')
    styles.default_for(WD_STYLE_TYPE.PARAGRAPH)
    [style.numId for style in styles]
    return styles
