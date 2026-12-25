# encoding: utf-8

"""Unit test suite for the docx.settings module"""

from __future__ import absolute_import, division, print_function, unicode_literals

import pytest

from docx.settings import Settings
from docx.shared import Inches

from .unitutil.cxml import element, xml


class DescribeSettings(object):

    def it_knows_when_the_document_has_distinct_odd_and_even_headers(
        self, odd_and_even_get_fixture
    ):
        settings_elm, expected_value = odd_and_even_get_fixture
        settings = Settings(settings_elm)

        odd_and_even_pages_header_footer = settings.odd_and_even_pages_header_footer

        assert odd_and_even_pages_header_footer is expected_value

    def it_can_change_whether_the_document_has_distinct_odd_and_even_headers(
        self, odd_and_even_set_fixture
    ):
        settings_elm, value, expected_xml = odd_and_even_set_fixture
        settings = Settings(settings_elm)

        settings.odd_and_even_pages_header_footer = value

        assert settings_elm.xml == expected_xml

    @pytest.mark.parametrize('name, value', [
        ('footnote_position', 'beneathText'), ('endnote_position', 'sectEnd')])
    def it_can_set_and_remove_the_position_of_the_notes(self, name, value):
        settings = Settings(element('w:settings'))
        setattr(settings, name, value)
        assert getattr(settings, name) == value
        setattr(settings, name, None)
        assert getattr(settings, name) is None

    @pytest.mark.parametrize('kind, value', [
        ('footnote', 'beneathText'), ('endnote', 'sectEnd')])
    def it_puts_the_position_of_the_notes_before_the_separators(
            self, kind, value):
        cxml = 'w:settings/w:%sPr/(%%sw:%s{w:id=0},w:%s{w:id=1})' % (
            kind, kind, kind)
        settings = Settings(element(cxml % ''))
        setattr(settings, '%s_position' % kind, value)
        assert settings.element.xml == xml(cxml % 'w:pos{w:val=%s},' % value)

    @pytest.mark.parametrize('cxml, expected', [
        ('w:settings', 0.5),
        ('w:settings/w:defaultTabStop{w:val=360}', 0.25),
        ('w:settings/w:defaultTabStop{w:val=1in}', 1),
        ('w:settings/w:defaultTabStop{w:val=0}', 0),
    ])
    def it_knows_the_default_tab_stop(self, cxml, expected):
        assert Settings(element(cxml)).default_tab_stop == Inches(expected)

    @pytest.mark.parametrize('cxml, value, expected', [
        ('w:settings/(w:zoom,w:evenAndOddHeaders)', Inches(0.25),
         'w:settings/(w:zoom,w:defaultTabStop{w:val=360},w:evenAndOddHeaders)'),
        ('w:settings/w:defaultTabStop{w:val=720}', Inches(1),
         'w:settings/w:defaultTabStop{w:val=1440}'),
        ('w:settings/w:defaultTabStop{w:val=720}', None, 'w:settings'),
    ])
    def it_can_change_the_default_tab_stop(self, cxml, value, expected):
        settings_elm = element(cxml)
        Settings(settings_elm).default_tab_stop = value
        assert settings_elm.xml == xml(expected)

    @pytest.mark.parametrize('cxml', [
        'w:settings', 'w:settings/w:defaultTabStop{w:val=360}'])
    @pytest.mark.parametrize('value', [Inches(-1), 'wide'])
    def it_changes_nothing_if_the_default_tab_stop_is_invalid(
            self, cxml, value):
        settings_elm = element(cxml)
        with pytest.raises((TypeError, ValueError)):
            Settings(settings_elm).default_tab_stop = value
        assert settings_elm.xml == xml(cxml)

    # fixtures -------------------------------------------------------

    @pytest.fixture(
        params=[
            ("w:settings", False),
            ("w:settings/w:evenAndOddHeaders", True),
            ("w:settings/w:evenAndOddHeaders{w:val=0}", False),
            ("w:settings/w:evenAndOddHeaders{w:val=1}", True),
            ("w:settings/w:evenAndOddHeaders{w:val=true}", True),
        ]
    )
    def odd_and_even_get_fixture(self, request):
        settings_cxml, expected_value = request.param
        settings_elm = element(settings_cxml)
        return settings_elm, expected_value

    @pytest.fixture(
        params=[
            ("w:settings", True, "w:settings/w:evenAndOddHeaders"),
            ("w:settings/w:evenAndOddHeaders", False, "w:settings"),
            (
                "w:settings/w:evenAndOddHeaders{w:val=1}",
                True,
                "w:settings/w:evenAndOddHeaders"
            ),
            ("w:settings/w:evenAndOddHeaders{w:val=off}", False, "w:settings"),
        ]
    )
    def odd_and_even_set_fixture(self, request):
        settings_cxml, value, expected_cxml = request.param
        settings_elm = element(settings_cxml)
        expected_xml = xml(expected_cxml)
        return settings_elm, value, expected_xml
