# encoding: utf-8

"""
Unit test suite for the docx.opc.customprops module
"""

from __future__ import (
    absolute_import, division, print_function, unicode_literals
)

import io

import pytest


from docx import Document
from docx.opc.customprops import CustomProperties
from docx.opc.parts.customprops import ct_parse_xml
from docx.oxml import parse_xml
from lxml import etree


class DescribeCustomProperties(object):

    @pytest.mark.xfail(
        raises=pytest.fail.Exception, reason='the loop does not end', run=False)
    def it_generates_the_names_of_the_properties(self):
        properties = Document().custom_properties
        properties['a'] = 'x'
        properties['b'] = 2
        assert list(properties) == ['a', 'b']
        assert 'a' in properties
        assert 'x' not in properties

    def it_can_read_existing_prop_values(self, prop_get_fixture):
        custom_properties, prop_name, exp_value = prop_get_fixture
        actual_value = custom_properties[prop_name]
        assert actual_value == exp_value

    @pytest.mark.parametrize('name, value, expected_text', [
        ('CustomPropString', 'other', 'other'),
        ('CustomPropBool',   False,   '0'),
        ('CustomPropBool',   True,    '1'),
        ('CustomPropInt',    777,     '777'),
    ])
    def it_can_change_existing_prop_values(
            self, custom_properties_default, name, value, expected_text):
        custom_properties = custom_properties_default
        custom_properties[name] = value
        assert custom_properties[name] == value
        assert custom_properties.lookup(name)[0].text == expected_text
        assert len(custom_properties) == 3

    def it_writes_a_new_true_as_1(self, custom_properties_default):
        custom_properties_default['A'] = True
        assert custom_properties_default['A'] is True
        assert custom_properties_default.lookup('A')[0].text == '1'

    @pytest.mark.parametrize('text, expected', [
        ('1', True),
        ('0', False),
        ('false', False),
        ('true', True),
    ])
    @pytest.mark.fails_for(
        cases=['true-True'], raises=AssertionError, reason='only "1" is read as true')
    def it_reads_each_form_of_a_bool(
            self, custom_properties_default, text, expected):
        # 22.4.2.3: an XML Schema boolean; the example in 15.2.12.2 has "false"
        custom_properties_default.lookup('CustomPropBool')[0].text = text
        assert custom_properties_default['CustomPropBool'] is expected

    @pytest.mark.xfail(raises=AssertionError, reason='it is written as an integer')
    def it_can_have_a_number_with_a_fraction(self, custom_properties_default):
        custom_properties_default['A'] = 2.5
        assert custom_properties_default['A'] == 2.5
        # 22.4.2.24: an 8-byte real number
        assert _type(custom_properties_default, 'A') == 'r8'

    @pytest.mark.xfail(
        raises=AssertionError, reason='it is written as an i4, which has 32 bits')
    def it_writes_a_large_number_in_a_type_that_holds_it(
            self, custom_properties_default):
        custom_properties_default['A'] = 2 ** 40
        assert custom_properties_default['A'] == 2 ** 40
        # Word writes this type
        assert _type(custom_properties_default, 'A') == 'r8'

    @pytest.mark.parametrize('name', [
        'CustomPropInt', 'CustomPropBool',
    ])
    @pytest.mark.xfail(
        raises=(AssertionError, ValueError), reason='the old type is kept')
    def it_can_change_a_property_to_text(
            self, custom_properties_default, name):
        custom_properties_default[name] = 'text'
        assert custom_properties_default[name] == 'text'
        assert _type(custom_properties_default, name) == 'lpwstr'

    def it_gives_each_new_property_the_next_id(
            self, custom_properties_default):
        custom_properties_default['A'] = 'a'
        custom_properties_default['B'] = 'b'
        ids = [prop.get('pid') for prop in custom_properties_default._element]
        assert ids == ['2', '3', '4', '5', '6']

    @pytest.mark.xfail(
        raises=AssertionError, reason='the id is the number of properties plus one')
    def it_gives_a_new_property_an_id_that_is_not_used(
            self, custom_properties_default):
        # 22.3.2.2: the id "uniquely relates" the property
        element = custom_properties_default._element
        element.remove(element[1])  # leaves 2 and 4
        custom_properties_default['A'] = 'a'
        custom_properties_default['B'] = 'b'
        ids = [int(prop.get('pid')) for prop in element]
        assert ids[:2] == [2, 4]
        assert len(set(ids)) == 4 and min(ids) == 2

    @pytest.mark.parametrize('value', [
        object(), 'bad\x0b', float('nan'), float('inf')])
    @pytest.mark.fails_for(
        but_not=['nan'], raises=(AssertionError, OverflowError),
        reason='the property is added before its value is checked')
    def it_adds_no_property_if_the_value_cannot_be_stored(
            self, custom_properties_default, value):
        with pytest.raises((TypeError, ValueError)):
            custom_properties_default['A'] = value
        assert custom_properties_default.lookup('A') is None
        assert len(custom_properties_default) == 3

    @pytest.mark.parametrize('name, value', [
        ('CustomPropString', 5),
        ('CustomPropString', True),
        ('CustomPropBool',   5),
        ('CustomPropInt',    2.5),
        ('CustomPropInt',    True),
    ])
    @pytest.mark.xfail(raises=AssertionError, reason='the old type is kept')
    def it_can_change_the_type_of_a_property(
            self, custom_properties_default, name, value):
        custom_properties_default[name] = value
        actual = custom_properties_default[name]
        assert (type(actual), actual) == (type(value), value)

    @pytest.mark.xfail(
        raises=pytest.fail.Exception, reason='a custom property does not keep its type')
    def it_raises_for_a_number_that_its_type_cannot_hold(
            self, custom_properties_default):
        with pytest.raises(ValueError, match='more digits'):
            custom_properties_default['A'] = 2 ** 60 + 1
        assert 'A' not in custom_properties_default

    @pytest.mark.parametrize('name', [None, 'bad\x0b'])
    @pytest.mark.xfail(
        raises=AssertionError, reason='a custom property does not keep its type')
    def it_adds_no_property_if_its_name_cannot_be_stored(
            self, custom_properties_default, name):
        before = len(custom_properties_default)
        with pytest.raises((TypeError, ValueError)):
            custom_properties_default[name] = 'x'
        assert len(custom_properties_default) == before

    @pytest.mark.parametrize('value, type_', [
        (2 ** 31 - 1, 'i4'), (2 ** 31, 'r8'),
        (-2 ** 31, 'i4'), (-2 ** 31 - 1, 'r8')])
    @pytest.mark.fails_for(
        cases=['-2147483649-r8', '2147483648-r8'], raises=AssertionError,
        reason='a custom property does not keep its type')
    def it_writes_an_i4_up_to_its_limits(
            self, custom_properties_default, value, type_):
        custom_properties_default['A'] = value
        assert custom_properties_default['A'] == value
        assert _type(custom_properties_default, 'A') == type_

    def it_reads_a_number_that_is_not_one_as_text(
            self, custom_properties_default):
        custom_properties_default.lookup('CustomPropInt')[0].text = 'x'
        assert custom_properties_default['CustomPropInt'] == 'x'

    def it_keeps_the_type_of_a_date(self, custom_properties_blank):
        custom_properties_blank._element.append(ct_parse_xml(
            self.customProperties('A', 'filetime', '2024-01-02T00:00:00Z'))[0])
        custom_properties_blank['A'] = '2025-01-02T00:00:00Z'
        assert custom_properties_blank['A'] == '2025-01-02T00:00:00Z'
        assert _type(custom_properties_blank, 'A') == 'filetime'

    @pytest.mark.parametrize('type_, text, expected', [
        ('i4',  '-5',            -5),
        ('i8',  '1099511627776', 2 ** 40),
        ('ui4', '5',             5),
        ('int', '5',             5),
        ('r8',  '2.5',           2.5),
        ('r4',  '2.5',           2.5),
        ('decimal', '2.5',       2.5),
    ])
    @pytest.mark.fails_for(
        but_not=['i4--5--5'], raises=AssertionError,
        reason='a custom property does not keep its type')
    def it_reads_each_type_of_number(
            self, custom_properties_blank, type_, text, expected):
        # 22.4.2: the types whose schema type is a number
        custom_properties_blank._element.append(ct_parse_xml(
            self.customProperties('A', type_, text))[0])
        assert custom_properties_blank['A'] == expected

    def it_can_set_new_prop_values(self, prop_set_fixture):
        custom_properties, prop_name, value, exp_xml = prop_set_fixture
        custom_properties[prop_name] = value
        assert custom_properties._element.xml == exp_xml

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a value that is not in it is looked for without end', run=False)
    def it_knows_whether_it_has_a_property(self, custom_properties_default):
        assert 'CustomPropString' in custom_properties_default
        assert 'Unknown' not in custom_properties_default

    @pytest.mark.parametrize('text', ['5', '1', '01234', '2.5'])
    def it_reads_text_that_looks_like_a_number_as_text(
            self, custom_properties_blank, text):
        custom_properties_blank['A'] = text
        assert custom_properties_blank['A'] == text
        assert _type(custom_properties_blank, 'A') == 'lpwstr'

    def it_keeps_its_values_when_the_document_is_saved(self):
        document = Document()
        document.custom_properties['A'] = True
        document.custom_properties['B'] = 7
        document.custom_properties['C'] = 'text'
        stream = io.BytesIO()
        document.save(stream)
        custom_properties = Document(stream).custom_properties
        assert len(custom_properties) == 3
        assert [custom_properties[name] for name in 'ABC'] == [
            True, 7, 'text']
        assert [_type(custom_properties, name) for name in 'ABC'] == [
            'bool', 'i4', 'lpwstr']

    # fixtures -------------------------------------------------------

    @pytest.fixture(params=[
        ('CustomPropString', 'Test String'),
        ('CustomPropBool',   True),
        ('CustomPropInt',    13),
        ('CustomPropFoo',    None),
    ])
    def prop_get_fixture(self, request, custom_properties_default):
        prop_name, expected_value = request.param
        return custom_properties_default, prop_name, expected_value

    @pytest.fixture(params=[
        ('CustomPropString',  'lpwstr',  'Hi there!',  'Hi there!'),
        ('CustomPropBool',    'bool',    '0',          False),
        ('CustomPropInt',     'i4',      '5',          5),
    ])
    def prop_set_fixture(self, request, custom_properties_blank):
        prop_name, str_type, str_value, value = request.param
        expected_xml = self.customProperties(prop_name, str_type, str_value)
        return custom_properties_blank, prop_name, value, expected_xml

    # fixture components ---------------------------------------------

    def customProperties(self, prop_name, str_type, str_value):
        tmpl = (
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">\n'
            '  <property name="%s" fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2">\n'
            '    <vt:%s>%s</vt:%s>\n'
            '  </property>\n'
            '</Properties>'
        )
        return tmpl %(prop_name, str_type, str_value, str_type)

    @pytest.fixture
    def custom_properties_blank(self):
        element = ct_parse_xml(
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '</Properties>\n'
        )
        return CustomProperties(element)

    @pytest.fixture
    def custom_properties_default(self):
        element = parse_xml(
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            b'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">\n'
            b'  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="CustomPropBool"><vt:bool>1</vt:bool></property>\n'
            b'  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="CustomPropInt"><vt:i4>13</vt:i4></property>\n'
            b'  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="CustomPropString"><vt:lpwstr>Test String</vt:lpwstr></property>\n'
            b'</Properties>\n'
        )
        return CustomProperties(element)


def _type(custom_properties, name):
    """Return the name of the variant type of the property *name*."""
    (value,) = custom_properties.lookup(name)
    return etree.QName(value).localname
