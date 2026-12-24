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
from docx.oxml.styles import CT_Style, CT_Styles

from ..unitutil.cxml import element, xml
from ..unitutil.memory import class_state, no_cycle_collector


class DescribeCT_Styles(object):

    def it_can_add_a_style_of_type(self, add_fixture):
        styles, name, style_type, builtin, expected_xml = add_fixture
        style = styles.add_style_of_type(name, style_type, builtin)
        assert styles.xml == expected_xml
        assert style is styles[-1]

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


# helpers ------------------------------------------------------------

def _styles_with_caches():
    styles = element(
        'w:styles/(w:style{w:type=paragraph,w:default=1,w:styleId=A},'
        'w:style{w:type=character,w:styleId=B})'
    )
    styles.styles_by_id()
    styles[1].styleId = 'C'
    # fill every cache after the last change, which empties them
    styles.styles_by_id()
    styles.default_for(WD_STYLE_TYPE.PARAGRAPH)
    return styles
