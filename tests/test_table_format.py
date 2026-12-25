# encoding: utf-8

"""
Test suite for the format of a table, its rows and its cells, on real XML.
"""

from __future__ import absolute_import, print_function, unicode_literals

import pytest

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches
from docx.table import Table


class DescribeBorders(object):

    @pytest.fixture(params=['table', 'cell'])
    def bordered(self, request):
        table = Document().add_table(2, 2)
        return table if request.param == 'table' else table.cell(1, 1)

    def it_is_none_on_each_side_if_it_is_not_set(self, bordered):
        assert bordered.borders == ['none', 'none', 'none', 'none']

    def it_can_be_set_to_one_style_for_each_side(self):
        before = '<w:left w:val="single"/>'
        after = (
            '<w:top w:val="single"/><w:left w:val="none"/>'
            '<w:bottom w:val="double"/><w:right w:val="dotted"/>')
        cell_borders = '<w:tcBorders>%s</w:tcBorders><w:vAlign w:val="top"/>'
        table_borders = '<w:tblBorders>%s</w:tblBorders><w:tblLook/>'
        table = _table(
            _row_of_one_cell(cell_borders % before), table_borders % before)
        # top, left, bottom, right
        table.borders = ['single', None, 'double', 'dotted']
        table.cell(0, 0).borders = ['single', None, 'double', 'dotted']
        assert table._tbl.xml == _table(
            _row_of_one_cell(cell_borders % after),
            table_borders % after)._tbl.xml

    @pytest.mark.parametrize('count', [0, 3, 5])
    def it_raises_if_there_are_not_four_sides(self, bordered, count):
        with pytest.raises(ValueError, match='list of 4 elements'):
            bordered.borders = ['single'] * count

    def it_belongs_to_one_cell(self):
        table = Document().add_table(2, 2)
        table.cell(0, 0).borders = ['single'] * 4
        assert table.cell(0, 1).borders == ['none'] * 4
        assert table.borders == ['none'] * 4


class DescribeTable_margins(object):

    def it_is_None_on_each_side_if_it_is_not_set(self):
        assert Document().add_table(2, 2).margins == [None] * 4

    def it_can_be_set_to_one_width_for_each_side(self):
        table = _table(_row('a'), '<w:tblLook/>')
        margins = [Inches(1), Inches(2), Inches(3), 0]
        table.margins = margins
        assert table.margins == margins
        assert table._tbl.xml == _table(_row('a'), (
            '<w:tblCellMar>'
            '<w:top w:w="1440" w:type="dxa"/><w:left w:w="2880" w:type="dxa"/>'
            '<w:bottom w:w="4320" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>'
            '</w:tblCellMar><w:tblLook/>'))._tbl.xml

    @pytest.mark.parametrize('count', [3, 5])
    def it_raises_if_there_are_not_four_sides(self, count):
        with pytest.raises(ValueError, match='list of 4 elements'):
            Document().add_table(2, 2).margins = [Inches(1)] * count


class DescribeTable_width(object):

    def it_is_None_if_it_is_not_set(self):
        assert _table(_row('a')).width is None

    def it_can_be_set(self):
        table = _table(_row('a'))
        table.width = Inches(6)
        assert table.width == Inches(6)
        assert table._tbl.xml == _table(
            _row('a'), '<w:tblW w:w="8640" w:type="dxa"/>')._tbl.xml

    def it_is_removed_by_autofit(self):
        table = Document().add_table(2, 2)
        table.width = Inches(6)
        table.autofit = True
        assert (table.autofit, table.width) == (True, None)


class DescribeCell_width(object):

    def it_can_be_set(self):
        table = _table(_row_of_one_cell('<w:vAlign w:val="top"/>'))
        table.cell(0, 0).width = Inches(2)
        assert table.cell(0, 0).width == Inches(2)
        assert table._tbl.xml == _table(_row_of_one_cell(
            '<w:tcW w:w="2880" w:type="dxa"/><w:vAlign w:val="top"/>'
        ))._tbl.xml


class DescribeRow_repeat_header_row(object):

    def it_can_be_turned_on_for_one_row(self):
        table = Document().add_table(3, 1)
        assert [r.repeat_header_row for r in table.rows] == [False] * 3
        table.rows[0].repeat_header_row = True
        assert [r.repeat_header_row for r in table.rows] == [
            True, False, False]


class DescribeCell_text_direction(object):

    def it_can_be_set(self):
        table = _table(_row_of_one_cell('<w:vAlign w:val="top"/>'))
        cell = table.cell(0, 0)
        assert cell.text_direction is None
        cell.text_direction = 'btLr'
        assert cell.text_direction == 'btLr'
        assert table._tbl.xml == _table(_row_of_one_cell(
            '<w:textDirection w:val="btLr"/><w:vAlign w:val="top"/>'))._tbl.xml

    @pytest.mark.parametrize('properties, expected', [
        ('',                                                   None),
        ('<w:tcPr/>',                                          None),
        ('<w:tcPr><w:textDirection w:val="tbRl"/></w:tcPr>',   'tbRl'),
    ])
    def it_is_read_from_the_cell_properties(self, properties, expected):
        table = _table('<w:tr><w:tc>%s<w:p/></w:tc></w:tr>' % properties)
        assert table.cell(0, 0).text_direction == expected


def _row(*texts, **kwargs):
    """
    Return the XML of a row with a cell for each of *texts*, after the XML
    *properties*.
    """
    return '<w:tr>%s%s</w:tr>' % (
        kwargs.get('properties', ''), ''.join(_cell(t) for t in texts))


def _row_of_one_cell(properties):
    """Return the XML of a row with an empty cell with the XML *properties*."""
    return '<w:tr><w:tc><w:tcPr>%s</w:tcPr><w:p/></w:tc></w:tr>' % properties


def _cell(text):
    return '<w:tc><w:p><w:r><w:t>%s</w:t></w:r></w:p></w:tc>' % text


def _table(content, properties=''):
    """Return a table of two columns with the XML *content* and *properties*."""
    tbl = parse_xml(
        '<w:tbl %s><w:tblPr>%s</w:tblPr><w:tblGrid><w:gridCol/><w:gridCol/>'
        '</w:tblGrid>%s</w:tbl>' % (nsdecls('w'), properties, content))
    return Table(tbl, Document()._body)
