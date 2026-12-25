# encoding: utf-8

"""
Test suite for the format of a table, its rows and its cells, on real XML.
"""

from __future__ import absolute_import, print_function, unicode_literals

import pytest

from docx import Document
from docx.exceptions import InvalidSpanError
from docx.oxml import parse_xml
from docx.oxml.exceptions import InvalidXmlError
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
from docx.table import Table


def _fails(reason, raises=AssertionError):
    """Mark a test that describes the correct result of a known bug."""
    return pytest.mark.xfail(strict=True, raises=raises, reason=reason)


def _some_fail(reason, run=True):
    """Mark a test of which some cases, but not all, fail with a known bug."""
    return pytest.mark.xfail(strict=False, run=run, reason=reason)


class DescribeBorders(object):

    @pytest.fixture(params=['table', 'cell'])
    def bordered(self, request):
        table = Document().add_table(2, 2)
        return table if request.param == 'table' else table.cell(1, 1)

    def it_is_none_on_each_side_if_it_is_not_set(self, bordered):
        assert bordered.borders == ['none', 'none', 'none', 'none']

    def it_is_read_from_each_side(self):
        borders = (
            '<w:top w:val="single"/><w:left w:val="dotted"/>'
            '<w:bottom w:val="nil"/><w:right w:val="double"/>')
        table = _table(
            _row_of_one_cell('<w:tcBorders>%s</w:tcBorders>' % borders),
            '<w:tblBorders>%s</w:tblBorders>' % borders)
        assert table.borders == ['single', 'dotted', 'nil', 'double']
        assert table.cell(0, 0).borders == ['single', 'dotted', 'nil', 'double']

    def it_can_clear_every_side(self):
        borders = ''.join(
            '<w:%s w:val="single"/>' % side
            for side in ('top', 'left', 'bottom', 'right'))
        table = _table(
            _row_of_one_cell('<w:tcBorders>%s</w:tcBorders>' % borders),
            '<w:tblBorders>%s</w:tblBorders>' % borders)
        table.borders = table.cell(0, 0).borders = [None] * 4
        assert table.borders == ['none'] * 4
        assert table.cell(0, 0).borders == ['none'] * 4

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

    def it_raises_if_a_style_is_unknown(self, bordered):
        with pytest.raises(ValueError, match='must be one of'):
            bordered.borders = ['bogus', None, None, None]

    @_fails('only w:left and w:right are read')
    def it_is_read_from_the_start_and_end_sides(self):
        # the schema allows both names; in a left-to-right table start is
        # the left side (17.4.33). Aspose reads both.
        borders = '<w:start w:val="single"/><w:end w:val="double"/>'
        table = _table(
            _row_of_one_cell('<w:tcBorders>%s</w:tcBorders>' % borders),
            '<w:tblBorders>%s</w:tblBorders>' % borders)
        assert table.borders == ['none', 'single', 'none', 'double']
        assert table.cell(0, 0).borders == ['none', 'single', 'none', 'double']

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

    @pytest.mark.parametrize('margins, expected', [
        ('<w:top w:w="1440" w:type="dxa"/><w:left w:w="2880" w:type="dxa"/>'
         '<w:bottom w:w="4320" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>',
         [Inches(1), Inches(2), Inches(3), 0]),
        # a margin in percent is ignored (17.4.34)
        ('<w:left w:w="50" w:type="pct"/>', [None] * 4),
        # without w:type it is in twips (17.4.87); Aspose agrees
        pytest.param(
            '<w:left w:w="1440"/>', [None, Inches(1), None, None],
            marks=_fails('w:type is taken as required', InvalidXmlError)),
        # start is the left side of a left-to-right table (17.4.34)
        pytest.param(
            '<w:start w:w="1440" w:type="dxa"/><w:end w:w="720" w:type="dxa"/>',
            [None, Inches(1), None, Inches(0.5)],
            marks=_fails('only w:left and w:right are read')),
    ], ids=['each side', 'percent', 'no type', 'start and end'])
    def it_is_read_from_the_table_properties(self, margins, expected):
        table = _table(
            _row('a'), '<w:tblCellMar>%s</w:tblCellMar>' % margins)
        assert table.margins == expected

    @pytest.mark.parametrize('count', [3, 5])
    def it_raises_if_there_are_not_four_sides(self, count):
        with pytest.raises(ValueError, match='list of 4 elements'):
            Document().add_table(2, 2).margins = [Inches(1)] * count

    @_fails('a margin that is not set cannot be written', TypeError)
    def it_can_leave_a_side_unset(self):
        table = _table(_row('a'), (
            '<w:tblCellMar><w:left w:w="1440" w:type="dxa"/></w:tblCellMar>'))
        table.margins = [Inches(1), None, None, None]
        assert table.margins == [Inches(1), None, None, None]
        # an empty w:left is a margin of 0 (17.4.87)
        assert table._tbl.xml == _table(_row('a'), (
            '<w:tblCellMar><w:top w:w="1440" w:type="dxa"/></w:tblCellMar>'
        ))._tbl.xml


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

    @_fails('None is written as a value', TypeError)
    def it_can_be_removed(self):
        table = _table(_row('a'), '<w:tblW w:w="1440" w:type="dxa"/>')
        table.width = None
        assert table.width is None
        # a table without a w:tblW has the type auto (17.4.63)
        assert table._tbl.xpath('.//w:tblW[not(@w:type="auto")]') == []


class DescribeCell_width(object):

    def it_can_be_set(self):
        table = _table(_row_of_one_cell('<w:vAlign w:val="top"/>'))
        table.cell(0, 0).width = Inches(2)
        assert table.cell(0, 0).width == Inches(2)
        assert table._tbl.xml == _table(_row_of_one_cell(
            '<w:tcW w:w="2880" w:type="dxa"/><w:vAlign w:val="top"/>'
        ))._tbl.xml

    @_fails('None is written as a value', TypeError)
    def it_can_be_removed(self):
        table = _table(_row_of_one_cell('<w:tcW w:w="1440" w:type="dxa"/>'))
        table.cell(0, 0).width = None
        assert table.cell(0, 0).width is None
        assert table._tbl.xpath('.//w:tcW[not(@w:type="auto")]') == []


class DescribeReading_a_width(object):

    # 17.4.87: without w:type the width is in twips, without w:w it is 0, and
    # w:type is ignored if w:w has another unit. Aspose reads each the same.
    @pytest.mark.parametrize('attributes, expected', [
        ('w:w="1440" w:type="dxa"',  Inches(1)),
        ('w:w="5000" w:type="pct"',  None),
        ('w:w="50%" w:type="pct"',   None),
        ('w:w="0" w:type="auto"',    None),
        # Word shows it as auto, also with a number
        ('w:w="0" w:type="nil"',     None),
        ('w:w="1440" w:type="nil"',  None),
        ('w:type="auto"',            None),
        pytest.param('w:w="1440"', Inches(1), marks=_fails(
            'w:type is taken as required', InvalidXmlError)),
        pytest.param('w:type="dxa"', 0, marks=_fails(
            'w:w is taken as required', InvalidXmlError)),
        pytest.param('w:w="1in" w:type="dxa"', Inches(1), marks=_fails(
            'only a number of twips is read', ValueError)),
        pytest.param('w:w="1in" w:type="pct"', Inches(1), marks=_fails(
            'w:type is used although w:w has a unit')),
        pytest.param('w:w="50%" w:type="dxa"', None, marks=_fails(
            'only a number of twips is read', ValueError)),
    ])
    @pytest.mark.parametrize('of', ['table', 'cell'])
    def it_is_None_or_a_length(self, of, attributes, expected):
        if of == 'table':
            item = _table(_row('a'), '<w:tblW %s/>' % attributes)
        else:
            item = _table(
                _row_of_one_cell('<w:tcW %s/>' % attributes)).cell(0, 0)
        assert item.width == expected


class DescribeTable_autofit(object):
    """
    The effect on the cells; test_table.py checks the table properties.
    """

    @pytest.mark.parametrize('value', [True, False])
    @_fails('a width gets the unit "dxa" and keeps its number', AttributeError)
    def it_can_be_set_if_a_cell_has_no_width(self, value):
        table = _table(_row('a', 'b'))
        table.autofit = value
        assert table.autofit is value
        assert [cell.width for cell in table.rows[0].cells] == [None, None]

    @_fails('a width gets the unit "dxa" and keeps its number')
    def it_is_turned_on_by_any_true_value(self):
        table = _table('')
        table.autofit = 1
        assert table.autofit is True

    @pytest.mark.parametrize('w, type_', [
        ('1440', 'dxa'),
        # 2500 is 50%: the unit is 1/50 of a percent (Part 4, 14.11.10)
        ('2500', 'pct'),
        ('50%', 'pct'),
        ('0', 'auto'),
        ('0', 'nil'),
    ])
    @pytest.mark.parametrize('value', [True, False])
    @_some_fail('the width of each cell is changed too')
    def it_keeps_the_width_of_each_cell(self, value, w, type_):
        # Word does, with "Automatically resize to fit contents"
        table = _table(_row_of_one_cell(
            '<w:tcW w:w="%s" w:type="%s"/>' % (w, type_)))
        table.autofit = value
        assert table.autofit is value
        (tcW,) = table._tbl.xpath('.//w:tcW')
        assert (tcW.get(qn('w:w')), tcW.get(qn('w:type'))) == (w, type_)


class DescribeTable_cells(object):

    @pytest.mark.parametrize('properties, column', [
        ('<w:trPr><w:gridBefore w:val="1"/></w:trPr>',  1),
        ('<w:trPr><w:gridAfter w:val="1"/></w:trPr>',   0),
        ('',                                            0),
    ])
    @_fails('the cells are counted as if each row had all columns')
    def it_finds_a_cell_after_a_row_with_fewer_cells(self, properties, column):
        table = _table(
            _row('a', 'b') + _row('c', properties=properties) + _row('d', 'e'))
        assert table.cell(2, 0).text == 'd'
        assert table.cell(2, 1).text == 'e'
        assert table.cell(1, column).text == 'c'
        assert [c.text for c in table.row_cells(2)] == ['d', 'e']
        assert table.column_cells(1)[-1].text == 'e'

    @pytest.mark.parametrize('side, first', [('gridBefore', 1), ('gridAfter', 0)])
    @_fails('the cells are counted as if each row had all columns')
    def it_tells_a_row_that_starts_later_from_one_that_ends_earlier(
            self, side, first):
        table = _table(_row('a', 'x', 'b') + _row(
            'c', 'd', properties='<w:trPr><w:%s w:val="1"/></w:trPr>' % side)
            + _row('e', 'f', 'g'))
        table._tbl.tblGrid.add_gridCol()
        assert table.cell(1, first).text == 'c'
        assert table.cell(1, first + 1).text == 'd'
        assert table.cell(2, 0).text == 'e'

    @_fails('the cells are counted as if each row had all columns', IndexError)
    def it_finds_a_cell_in_a_last_row_that_starts_later(self):
        table = _table(_row('a', 'b') + _row(
            'c', properties='<w:trPr><w:gridBefore w:val="1"/></w:trPr>'))
        assert table.cell(1, 1).text == 'c'

    @_fails('the cell above is counted back over a row with all columns')
    def it_finds_a_merged_cell_through_a_row_with_fewer_cells(self):
        merged = '<w:tc><w:tcPr><w:vMerge%s/></w:tcPr>%s</w:tc>'
        table = _table(
            '<w:tr>%s%s</w:tr>'
            '<w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>%s</w:tr>'
            '<w:tr>%s%s</w:tr>' % (
                merged % (
                    ' w:val="restart"', '<w:p><w:r><w:t>a</w:t></w:r></w:p>'),
                _cell('b'), merged % ('', '<w:p/>'),
                merged % ('', '<w:p/>'), _cell('c')))
        assert table.cell(2, 0).text == 'a'
        assert table.cell(2, 1).text == 'c'

    @_fails('only direct children of the table are read')
    def it_has_the_rows_in_custom_XML(self):
        table = _table(
            _row('a', 'b') + _custom_xml(_row('c', 'd')) + _row('e', 'f'))
        assert [[c.text for c in r.cells] for r in table.rows] == [
            ['a', 'b'], ['c', 'd'], ['e', 'f']]
        assert table.cell(1, 0).text == 'c'

    @_fails('only direct children of the row are read')
    def it_has_the_cells_in_custom_XML(self):
        table = _table(
            '<w:tr>%s%s</w:tr>' % (_cell('a'), _custom_xml(_cell('b')))
            + _row('c', 'd'))
        assert [c.text for c in table.rows[0].cells] == ['a', 'b']
        assert table.cell(0, 1).text == 'b'

    @_fails('only direct children of the table are read')
    def it_has_the_rows_in_a_content_control(self):
        table = _table(
            _row('a', 'b') + _control(_row('c', 'd')) + _row('e', 'f'))
        assert [[c.text for c in r.cells] for r in table.rows] == [
            ['a', 'b'], ['c', 'd'], ['e', 'f']]
        assert table.cell(1, 0).text == 'c'
        assert [c.text for c in table.column_cells(0)] == ['a', 'c', 'e']

    @_fails('only direct children of the row are read')
    def it_has_the_cells_in_a_content_control(self):
        table = _table(
            '<w:tr>%s%s</w:tr>' % (_cell('a'), _control(_cell('b')))
            + _row('c', 'd'))
        assert [c.text for c in table.rows[0].cells] == ['a', 'b']
        assert table.cell(0, 1).text == 'b'
        assert [c.text for c in table.column_cells(1)] == ['b', 'd']

    @_fails('only direct children of the cell are read')
    def it_has_the_text_of_the_paragraphs_in_a_content_control(self):
        control = _control('<w:p><w:r><w:t>a</w:t></w:r></w:p>')
        table = _table(
            '<w:tr><w:tc>%s<w:p/></w:tc></w:tr>' % control)
        assert table.cell(0, 0).text.strip() == 'a'

    @_fails('only direct children of the cell are read')
    def it_has_the_tables_in_a_content_control(self):
        nested = _table(_row('a', 'b'))._tbl.xml
        table = _table('<w:tr><w:tc>%s<w:p/></w:tc></w:tr>' % _control(nested))
        assert [t.cell(0, 1).text for t in table.cell(0, 0).tables] == ['b']


class DescribeTable_add_column(object):

    @_fails('only direct children of the table are read')
    def it_adds_a_cell_to_a_row_in_a_content_control(self):
        table = _table(_row('a', 'b') + (
            '<w:sdt><w:sdtContent>%s</w:sdtContent></w:sdt>' % _row('c', 'd')))
        table.add_column(Inches(1))
        assert [
            len(tr.xpath('./w:tc')) for tr in table._tbl.xpath('.//w:tr')
        ] == [3, 3]


class DescribeCell_merge(object):

    @pytest.mark.parametrize('content', [
        '<w:hyperlink w:anchor="x"><w:r><w:t>b</w:t></w:r></w:hyperlink>',
        '<w:ins w:id="1" w:author="A"><w:r><w:t>b</w:t></w:r></w:ins>',
        '<w:fldSimple w:instr="PAGE"><w:r><w:t>b</w:t></w:r></w:fldSimple>',
        '<w:sdt><w:sdtContent><w:r><w:t>b</w:t></w:r></w:sdtContent></w:sdt>',
    ])
    @_fails('a paragraph without a w:r of its own is taken as empty')
    def it_keeps_content_that_is_not_directly_in_a_run(self, content):
        table = _table('<w:tr>%s<w:tc><w:p>%s</w:p></w:tc></w:tr>' % (
            _cell('a'), content))
        merged = table.cell(0, 0).merge(table.cell(0, 1))
        assert merged._tc.xpath('.//w:t/text()') == ['a', 'b']

    @_fails('w:gridBefore is not counted', InvalidSpanError)
    def it_merges_with_a_cell_in_a_row_that_starts_later(self):
        table = _table(_row('a', 'b') + _row(
            'c', properties='<w:trPr><w:gridBefore w:val="1"/></w:trPr>'))
        merged = table.rows[0].cells[1].merge(table.rows[1].cells[0])
        assert merged.text == 'b\nc'
        assert [[c.text for c in r.cells] for r in table.rows] == [
            ['a', 'b\nc'], ['']]
        assert table._tbl.xpath('.//w:tc[w:tcPr/w:vMerge]') == [
            table.rows[0].cells[1]._tc, table.rows[1].cells[0]._tc]

    @_fails('each block is taken as a paragraph', AttributeError)
    def it_moves_the_content_control_of_a_cell_with_nothing_else(self):
        control = _control('<w:p><w:r><w:t>b</w:t></w:r></w:p>')
        table = _table(
            '<w:tr>%s<w:tc>%s</w:tc></w:tr>' % (_cell('a'), control))
        merged = table.cell(0, 0).merge(table.cell(0, 1))
        assert merged._tc.xpath('./w:p//w:t/text()') == ['a']
        assert merged._tc.xpath('./w:sdt//w:t/text()') == ['b']


class DescribeReading(object):

    @pytest.mark.parametrize('read', [
        lambda table: table.borders,
        lambda table: table.margins,
        lambda table: table.cell(0, 0).borders,
        lambda table: table.rows[0].repeat_header_row,
    ], ids=['borders', 'margins', 'cell borders', 'header row'])
    @_fails('an empty element is added when the value is read')
    def it_does_not_change_the_table(self, read):
        table = _table(_row('a', 'b'))
        before = table._tbl.xml
        read(table)
        assert table._tbl.xml == before


class DescribeRow_repeat_header_row(object):

    def it_can_be_turned_on_for_one_row(self):
        table = Document().add_table(3, 1)
        assert [r.repeat_header_row for r in table.rows] == [False] * 3
        table.rows[0].repeat_header_row = True
        assert [r.repeat_header_row for r in table.rows] == [
            True, False, False]

    def it_is_added_to_the_row_properties(self):
        properties = '<w:trPr><w:cantSplit/>%s<w:jc w:val="center"/></w:trPr>'
        table = _table(_row('a', properties=properties % ''))
        table.rows[0].repeat_header_row = True
        assert table._tbl.xml == _table(_row(
            'a', properties=properties % '<w:tblHeader/>'))._tbl.xml

    @pytest.mark.parametrize('tblHeader, expected', [
        ('<w:tblHeader/>',              True),
        ('<w:tblHeader w:val="1"/>',    True),
        ('<w:tblHeader w:val="true"/>', True),
        ('<w:tblHeader w:val="on"/>',   True),
        ('<w:tblHeader w:val="0"/>',    False),
        ('<w:tblHeader w:val="false"/>', False),
        ('<w:tblHeader w:val="off"/>',  False),
    ])
    def it_is_read_from_the_row_properties(self, tblHeader, expected):
        table = _table(_row(
            'a', properties='<w:trPr>%s</w:trPr>' % tblHeader))
        assert table.rows[0].repeat_header_row is expected

    @pytest.mark.parametrize('properties', [
        '', '<w:trPr/>', '<w:trPr><w:tblHeader/></w:trPr>'])
    @_fails('the element cannot be removed', AttributeError)
    def it_can_be_turned_off(self, properties):
        (row,) = _table(_row('a', properties=properties)).rows
        row.repeat_header_row = False
        assert row.repeat_header_row is False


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

    def it_raises_if_the_direction_is_unknown(self):
        cell = _table(_row('a')).cell(0, 0)
        with pytest.raises(ValueError, match='must be one of'):
            cell.text_direction = 'bogus'

    @pytest.mark.parametrize('properties', [
        '', '<w:textDirection w:val="btLr"/>'])
    @_fails('None is written as a value', TypeError)
    def it_can_be_removed(self, properties):
        cell = _table(_row_of_one_cell(properties)).cell(0, 0)
        cell.text_direction = None
        assert cell.text_direction is None
        # w:val is required, so an empty element is not enough
        assert cell._tc.xpath('.//w:textDirection') == []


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


def _control(content):
    return (
        '<w:sdt><w:sdtPr><w:alias w:val="Title"/><w:tag w:val="tag"/>'
        '<w:id w:val="1"/></w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt>'
        % content)


def _custom_xml(content):
    return '<w:customXml w:element="e">%s</w:customXml>' % content


def _table(content, properties=''):
    """Return a table of two columns with the XML *content* and *properties*."""
    tbl = parse_xml(
        '<w:tbl %s><w:tblPr>%s</w:tblPr><w:tblGrid><w:gridCol/><w:gridCol/>'
        '</w:tblGrid>%s</w:tbl>' % (nsdecls('w'), properties, content))
    return Table(tbl, Document()._body)
