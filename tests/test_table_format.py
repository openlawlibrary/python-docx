# encoding: utf-8

"""
Test suite for the format of a table, its rows and its cells, on real XML.
"""

from __future__ import absolute_import, print_function, unicode_literals

import pytest

from docx.oxml.exceptions import InvalidXmlError
from docx.oxml.table import CT_Tbl

from docx import Document
from docx.exceptions import InvalidSpanError
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
from docx.table import Table


def _row(*texts, **kwargs):
    """
    Return the XML of a row with a cell for each of *texts*, after the XML
    *properties*.
    """
    return '<w:tr>%s%s</w:tr>' % (
        kwargs.get('properties', ''), ''.join(_cell(t) for t in texts))


def _cell(text, properties=''):
    return (
        '<w:tc><w:tcPr>%s</w:tcPr><w:p><w:r><w:t>%s</w:t></w:r></w:p></w:tc>'
        % (properties, text))


def _control(content):
    return (
        '<w:sdt><w:sdtPr><w:alias w:val="Title"/><w:tag w:val="tag"/>'
        '<w:id w:val="1"/></w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt>'
        % content)


def _custom_xml(content):
    return '<w:customXml w:element="e">%s</w:customXml>' % content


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

    @pytest.mark.xfail(raises=AssertionError, reason='only w:left and w:right are read')
    def it_is_read_from_the_start_and_end_sides(self):
        # the schema allows both names; in a left-to-right table start is
        # the left side (17.4.33). Aspose reads both.
        borders = '<w:start w:val="single"/><w:end w:val="double"/>'
        table = _table(
            _row_of_one_cell('<w:tcBorders>%s</w:tcBorders>' % borders),
            '<w:tblBorders>%s</w:tblBorders>' % borders)
        assert table.borders == ['none', 'single', 'none', 'double']
        assert table.cell(0, 0).borders == ['none', 'single', 'none', 'double']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a cell of an uneven row is found in the wrong column')
    def it_replaces_the_start_and_end_sides(self):
        table = _table(_row('a'), (
            '<w:tblBorders><w:start w:val="single"/><w:end w:val="double"/>'
            '</w:tblBorders><w:tblCellMar><w:start w:w="1" w:type="dxa"/>'
            '<w:end w:w="2" w:type="dxa"/></w:tblCellMar>'))
        table.borders = ['none', 'dotted', 'none', 'dotted']
        table.margins = [0, Inches(1), 0, Inches(1)]
        assert table.borders == ['none', 'dotted', 'none', 'dotted']
        assert table.margins == [0, Inches(1), 0, Inches(1)]
        assert table._tbl.xpath('.//w:start | .//w:end') == []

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
        ('<w:left w:w="1440"/>', [None, Inches(1), None, None]),
        # start is the left side of a left-to-right table (17.4.34)
        ('<w:start w:w="1440" w:type="dxa"/><w:end w:w="720" w:type="dxa"/>',
         [None, Inches(1), None, Inches(0.5)]),
    ], ids=['each side', 'percent', 'no type', 'start and end'])
    @pytest.mark.fails_for(
        cases=['no type', 'start and end'], raises=(AssertionError, InvalidXmlError),
        reason='w:type is taken as required')
    def it_is_read_from_the_table_properties(self, margins, expected):
        table = _table(
            _row('a'), '<w:tblCellMar>%s</w:tblCellMar>' % margins)
        assert table.margins == expected

    @pytest.mark.parametrize('count', [3, 5])
    def it_raises_if_there_are_not_four_sides(self, count):
        with pytest.raises(ValueError, match='list of 4 elements'):
            Document().add_table(2, 2).margins = [Inches(1)] * count

    @pytest.mark.xfail(
        raises=TypeError, reason='a margin that is not set cannot be written')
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

    @pytest.mark.parametrize('value', [True, False])
    @pytest.mark.parametrize('width', [
        '<w:tblW w:w="5040" w:type="dxa"/>',
        '<w:tblW w:w="4000" w:type="pct"/>',
        '',
    ])
    @pytest.mark.xfail(
        raises=AttributeError, reason='a change of autofit changes the cell widths')
    def it_stays_when_autofit_is_changed(self, width, value):
        # Word does, with "Automatically resize to fit contents"
        table = _table(_row('a'), width)
        table.autofit = value
        assert table.autofit is value
        assert table._tbl.xml == _table(
            _row('a'), width + '<w:tblLayout w:type="%s"/>' % (
                'autofit' if value else 'fixed'))._tbl.xml

    @pytest.mark.xfail(raises=TypeError, reason='None is written as a value')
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

    @pytest.mark.xfail(raises=TypeError, reason='None is written as a value')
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
        ('w:w="1440.0" w:type="dxa"', Inches(1)),
        ('w:w="0" w:type="auto"',    None),
        # Word shows it as auto, also with a number
        ('w:w="0" w:type="nil"',     None),
        ('w:w="1440" w:type="nil"',  None),
        ('w:type="auto"',            None),
        ('w:w="1440"', Inches(1)),
        ('w:type="dxa"', 0),
        ('w:w="1in" w:type="dxa"', Inches(1)),
        ('w:w="1in" w:type="pct"', Inches(1)),
        ('w:w="50%" w:type="dxa"', None),
    ])
    @pytest.mark.parametrize('of', ['table', 'cell'])
    @pytest.mark.fails_for(
        cases=[
            'cell-w:type="dxa"-0', 'cell-w:w="1440"-914400',
            'cell-w:w="1440.0" w:type="dxa"-914400',
            'cell-w:w="1in" w:type="dxa"-914400', 'cell-w:w="1in" w:type="pct"-914400',
            'cell-w:w="50%" w:type="dxa"-None', 'table-w:type="dxa"-0',
            'table-w:w="1440"-914400', 'table-w:w="1440.0" w:type="dxa"-914400',
            'table-w:w="1in" w:type="dxa"-914400',
            'table-w:w="1in" w:type="pct"-914400', 'table-w:w="50%" w:type="dxa"-None',
        ],
        raises=(AssertionError, InvalidXmlError, ValueError),
        reason='w:type is taken as required')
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
    @pytest.mark.xfail(
        raises=AttributeError,
        reason='a width gets the unit "dxa" and keeps its number')
    def it_can_be_set_if_a_cell_has_no_width(self, value):
        table = _table(_row('a', 'b'))
        table.autofit = value
        assert table.autofit is value
        assert [cell.width for cell in table.rows[0].cells] == [None, None]

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a width gets the unit "dxa" and keeps its number')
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
    @pytest.mark.fails_for(
        but_not=['False-1440-dxa', 'True-0-auto'], raises=AssertionError,
        reason='the width of each cell is changed too')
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
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the cells are counted as if each row had all columns')
    def it_finds_a_cell_after_a_row_with_fewer_cells(self, properties, column):
        table = _table(
            _row('a', 'b') + _row('c', properties=properties) + _row('d', 'e'))
        assert table.cell(2, 0).text == 'd'
        assert table.cell(2, 1).text == 'e'
        assert table.cell(1, column).text == 'c'
        assert [c.text for c in table.row_cells(2)] == ['d', 'e']
        assert table.column_cells(1)[-1].text == 'e'

    @pytest.mark.parametrize('side, first', [('gridBefore', 1), ('gridAfter', 0)])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the cells are counted as if each row had all columns')
    def it_tells_a_row_that_starts_later_from_one_that_ends_earlier(
            self, side, first):
        table = _table(_row('a', 'x', 'b') + _row(
            'c', 'd', properties='<w:trPr><w:%s w:val="1"/></w:trPr>' % side)
            + _row('e', 'f', 'g'))
        table._tbl.tblGrid.add_gridCol()
        assert table.cell(1, first).text == 'c'
        assert table.cell(1, first + 1).text == 'd'
        assert table.cell(2, 0).text == 'e'

    @pytest.mark.xfail(
        raises=IndexError,
        reason='the cells are counted as if each row had all columns')
    def it_finds_a_cell_in_a_last_row_that_starts_later(self):
        table = _table(_row('a', 'b') + _row(
            'c', properties='<w:trPr><w:gridBefore w:val="1"/></w:trPr>'))
        assert table.cell(1, 1).text == 'c'

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the cell above is counted back over a row with all columns')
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

    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the table are read')
    def it_has_the_rows_in_custom_XML(self):
        table = _table(
            _row('a', 'b') + _custom_xml(_row('c', 'd')) + _row('e', 'f'))
        assert [[c.text for c in r.cells] for r in table.rows] == [
            ['a', 'b'], ['c', 'd'], ['e', 'f']]
        assert table.cell(1, 0).text == 'c'

    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the row are read')
    def it_has_the_cells_in_custom_XML(self):
        table = _table(
            '<w:tr>%s%s</w:tr>' % (_cell('a'), _custom_xml(_cell('b')))
            + _row('c', 'd'))
        assert [c.text for c in table.rows[0].cells] == ['a', 'b']
        assert table.cell(0, 1).text == 'b'

    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the table are read')
    def it_has_the_rows_in_a_content_control(self):
        table = _table(
            _row('a', 'b') + _control(_row('c', 'd')) + _row('e', 'f'))
        assert [[c.text for c in r.cells] for r in table.rows] == [
            ['a', 'b'], ['c', 'd'], ['e', 'f']]
        assert table.cell(1, 0).text == 'c'
        assert [c.text for c in table.column_cells(0)] == ['a', 'c', 'e']

    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the row are read')
    def it_has_the_cells_in_a_content_control(self):
        table = _table(
            '<w:tr>%s%s</w:tr>' % (_cell('a'), _control(_cell('b')))
            + _row('c', 'd'))
        assert [c.text for c in table.rows[0].cells] == ['a', 'b']
        assert table.cell(0, 1).text == 'b'
        assert [c.text for c in table.column_cells(1)] == ['b', 'd']

    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the cell are read')
    def it_has_the_text_of_the_paragraphs_in_a_content_control(self):
        control = _control('<w:p><w:r><w:t>a</w:t></w:r></w:p>')
        table = _table(
            '<w:tr><w:tc>%s<w:p/></w:tc></w:tr>' % control)
        assert table.cell(0, 0).text.strip() == 'a'

    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the cell are read')
    def it_has_the_tables_in_a_content_control(self):
        nested = _table(_row('a', 'b'))._tbl.xml
        table = _table('<w:tr><w:tc>%s<w:p/></w:tc></w:tr>' % _control(nested))
        assert [t.cell(0, 1).text for t in table.cell(0, 0).tables] == ['b']


    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a cell of an uneven row is found in the wrong column')
    def it_raises_where_a_row_has_no_cell(self):
        table = _table(_row('a', 'b') + _row(
            'c', properties='<w:trPr><w:gridBefore w:val="1"/></w:trPr>'))
        with pytest.raises(IndexError, match='row 1 has no cell at column 0'):
            table.cell(1, 0)
        assert [c.text for c in table.column_cells(0)] == ['a']


    @pytest.mark.parametrize('above, column', [
        (_cell('a') + _cell('b'), 0),                       # is not merged
        (_cell('a', '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>'),
         1),                                                # starts before it
        (_cell('a', '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>'),
         0),                                                # is wider
    ])
    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a cell of an uneven row is found in the wrong column')
    def it_raises_for_text_that_a_wrong_vertical_merge_would_hide(
            self, above, column):
        def table(text):
            below = [_cell('c'), _cell('d')]
            below[column] = _cell(text, '<w:vMerge/>')
            return _table('<w:tr>%s</w:tr><w:tr>%s</w:tr>' % (
                above, ''.join(below)))
        with pytest.raises(NotImplementedError, match='continues'):
            table('hidden').cell(0, 0)
        assert table('').cell(1, column).text == 'a'

    @pytest.mark.parametrize('content, is_content', [
        ('<w:t> </w:t>', False), ('<w:br/>', False), ('<w:drawing/>', True),
        ('<w:pict/>', True), ('<w:object/>', True), ('<w:noBreakHyphen/>', True),
        ('<w:sym w:font="Wingdings" w:char="F0FC"/>', True)])
    @pytest.mark.xfail(
        raises=IndexError,
        reason='a cell of an uneven row is found in the wrong column')
    def it_knows_what_would_be_hidden(self, content, is_content):
        table = _table(_row('a') + (
            '<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:rPr/>%s'
            '</w:r></w:p></w:tc></w:tr>' % content))
        if is_content:
            with pytest.raises(NotImplementedError, match='continues'):
                table.cell(0, 0)
        else:
            assert table.cell(1, 0).text == 'a'

    @pytest.mark.xfail(
        raises=IndexError,
        reason='a cell of an uneven row is found in the wrong column')
    def it_reads_a_continued_cell_with_nothing_above_it(self):
        table = _table(_row('a') + '<w:tr>%s%s</w:tr>' % (
            _cell('b'), _cell('c', '<w:vMerge/>')))
        assert table.cell(1, 1).text == 'c'

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a cell of an uneven row is found in the wrong column')
    def it_has_a_place_for_each_column_in_a_short_row(self):
        table = _table(_row('a', 'b') + _row('c'))
        with pytest.raises(IndexError, match='row 1 has no cell at column -1'):
            table.cell(1, -1)


class DescribeTable_add_column(object):

    @pytest.mark.parametrize('row', [_row('c'), _row('c', 'd', 'e')])
    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a cell of an uneven row is found in the wrong column')
    def it_raises_and_changes_nothing_if_a_row_ends_elsewhere(self, row):
        table = _table(_row('a', 'b') + row)
        before = table._tbl.xml
        with pytest.raises(NotImplementedError, match='does not end'):
            table.add_column(Inches(1))
        assert table._tbl.xml == before

    @pytest.mark.xfail(
        raises=AssertionError, reason='only direct children of the table are read')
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
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a paragraph without a w:r of its own is taken as empty')
    def it_keeps_content_that_is_not_directly_in_a_run(self, content):
        table = _table('<w:tr>%s<w:tc><w:p>%s</w:p></w:tc></w:tr>' % (
            _cell('a'), content))
        merged = table.cell(0, 0).merge(table.cell(0, 1))
        assert merged._tc.xpath('.//w:t/text()') == ['a', 'b']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a cell of an uneven row is found in the wrong column')
    def it_keeps_a_paragraph_with_only_a_bookmark(self):
        table = _table('<w:tr>%s<w:tc><w:p><w:bookmarkStart w:id="1" '
                       'w:name="b"/><w:bookmarkEnd w:id="1"/></w:p></w:tc>'
                       '</w:tr>' % _cell('a'))
        merged = table.cell(0, 0).merge(table.cell(0, 1))
        assert len(merged._tc.xpath('.//w:bookmarkStart')) == 1

    @pytest.mark.parametrize('rows, corners', [
        # one cell is in a control or custom XML: the last, the first, both
        ([_cell('a') + _cell('b') + _control(_cell('c'))], ((0, 0), (0, 2))),
        ([_control(_cell('a')) + _cell('b')], ((0, 0), (0, 1))),
        ([_custom_xml(_cell('a')), _custom_xml(_cell('b'))], ((0, 0), (1, 0))),
        ([_control(_cell('a')), _cell('b')], ((0, 0), (1, 0))),
        # one that continues the cell above it
        ([_cell('a') + _cell('b', '<w:vMerge w:val="restart"/>') + _cell('c'),
          _cell('d') + _control(_cell('', '<w:vMerge/>')) + _cell('e')],
         ((0, 0), (1, 2))),
    ])
    @pytest.mark.xfail(
        raises=IndexError,
        reason='a cell of an uneven row is found in the wrong column')
    def it_raises_for_a_cell_in_another_element(self, rows, corners):
        self._assert_no_merge(
            ''.join('<w:tr>%s</w:tr>' % row for row in rows), corners,
            NotImplementedError)

    @pytest.mark.xfail(
        raises=IndexError,
        reason='a cell of an uneven row is found in the wrong column')
    def it_raises_for_a_row_in_a_control(self):
        self._assert_no_merge(
            _row('a') + _control(_row('b')), ((0, 0), (1, 0)),
            NotImplementedError)

    @pytest.mark.parametrize('rows, corners', [
        # a row between ends earlier
        (_row('a', 'b') + _row('c') + _row('d', 'e'), ((0, 1), (2, 1))),
        # it cuts through a cell that spans columns
        (_row('a', 'b', 'c') + '<w:tr>%s%s</w:tr>' % (
            _cell('d'), _cell('e', '<w:gridSpan w:val="2"/>'))
         + _row('f', 'g', 'h'), ((0, 0), (2, 1))),
        # or through one that spans rows
        ('<w:tr>%s%s%s</w:tr><w:tr>%s%s%s</w:tr>' % (
            _cell('a'), _cell('b', '<w:vMerge w:val="restart"/>'), _cell('c'),
            _cell('d'), _cell('', '<w:vMerge/>'), _cell('e')),
         ((0, 0), (0, 2))),
        # or its lower part is in the region
        ('<w:tr>%s%s%s</w:tr><w:tr>%s%s%s</w:tr>' % (
            _cell('a'), _cell('b', '<w:vMerge w:val="restart"/>'), _cell('c'),
            _cell('d'), _cell('', '<w:vMerge/>'), _cell('e')),
         ((1, 0), (1, 2))),
        # a cell that spans columns sticks out of a row between
        (_row('a', 'b', 'c') + '<w:tr>%s%s</w:tr>' % (
            _cell('d', '<w:gridSpan w:val="2"/>'), _cell('e'))
         + _row('f', 'g', 'h'), ((0, 1), (2, 2))),
        # a row between starts later and ends later, so it is as wide
        (_row('a', 'b', 'c') + '<w:tr><w:trPr><w:gridBefore w:val="1"/>'
         '</w:trPr>%s</w:tr>' % _cell('d', '<w:gridSpan w:val="2"/>')
         + _row('e', 'f', 'g'), ((0, 0), (2, 1))),
        # a cell that continues one that is not there
        (_row('a') + '<w:tr>%s%s</w:tr>' % (
            _cell('b'), _cell('c', '<w:vMerge/>')), ((1, 0), (1, 1))),
    ], ids=['short row', 'columns', 'rows', 'rows above',
            'columns before', 'later row',
            'nothing above'])
    @pytest.mark.xfail(
        raises=(AssertionError, ValueError, pytest.fail.Exception),
        reason='a cell of an uneven row is found in the wrong column')
    def it_raises_if_the_region_is_not_whole_cells(self, rows, corners):
        self._assert_no_merge(rows, corners, InvalidSpanError)

    @pytest.mark.parametrize('around', [
        # nothing of these is in the region: a cell in a control beside it, a
        # merged cell beside it, one that continues an unmerged cell below it
        '<w:tr>%s%s%s</w:tr>' % (
            _cell('a'), _cell('b'), _control(_cell('c'))),
        '<w:tr>%s%s%s</w:tr><w:tr>%s%s%s</w:tr>' % (
            _cell('a'), _cell('b'), _cell('c', '<w:vMerge w:val="restart"/>'),
            _cell('d'), _cell('e'), _cell('', '<w:vMerge/>')),
        _row('a', 'b', 'c') + '<w:tr>%s%s%s</w:tr>' % (
            _cell('', '<w:vMerge/>'), _cell('e'), _cell('f')),
    ])
    def it_looks_only_at_the_region(self, around):
        table = _table(around)
        cell = table.cell(0, 0).merge(table.cell(0, 1))
        assert cell.text == 'a\nb'

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a cell of an uneven row is found in the wrong column')
    def it_does_not_hide_the_text_of_a_cell_below(self):
        # the last cell continues one that is not merged, until this merge
        tbl = _table(_row('a') + _row('b') + '<w:tr>%s</w:tr>' % _cell(
            'c', '<w:vMerge/>'))._tbl
        before = tbl.xml
        with pytest.raises(InvalidSpanError):
            tbl.tr_lst[0].tc_lst[0].merge(tbl.tr_lst[1].tc_lst[0])
        assert tbl.xml == before

    def it_merges_merged_cells_above_another_row(self):
        table = _table(_row('a', 'b') + _row('c', 'd') + _row('e', 'f'))
        left = table.cell(0, 0).merge(table.cell(1, 0))
        right = table.cell(0, 1).merge(table.cell(1, 1))
        assert left.merge(right).text == 'a\nc\nb\nd'
        assert table.cell(2, 0).text == 'e'

    @pytest.mark.xfail(
        raises=IndexError,
        reason='a cell of an uneven row is found in the wrong column')
    def it_merges_a_cell_in_a_control_with_itself(self):
        table = _table('<w:tr>%s</w:tr>' % _control(_cell('a')))
        assert table.cell(0, 0).merge(table.cell(0, 0)).text == 'a'

    @pytest.mark.xfail(
        raises=AttributeError,
        reason='a cell of an uneven row is found in the wrong column')
    def it_reads_only_the_rows_of_the_region(self, monkeypatch):
        # to read the whole table for each merge took 10 s for 600 rows
        table = _table(''.join(_row('a', 'b') for _ in range(9)))
        first, last = table.cell(4, 0), table.cell(4, 1)
        monkeypatch.setattr(CT_Tbl, 'grid', property(
            lambda self: pytest.fail('read the whole table')))
        first.merge(last)

    def _assert_no_merge(self, rows, corners, error):
        """The merge raises *error* and changes nothing."""
        table = _table(rows)
        before = table._tbl.xml
        first, last = (
            table.rows[row].cells[col] for row, col in corners)
        with pytest.raises(error):
            first.merge(last)
        assert table._tbl.xml == before

    @pytest.mark.xfail(raises=InvalidSpanError, reason='w:gridBefore is not counted')
    def it_merges_with_a_cell_in_a_row_that_starts_later(self):
        table = _table(_row('a', 'b') + _row(
            'c', properties='<w:trPr><w:gridBefore w:val="1"/></w:trPr>'))
        merged = table.rows[0].cells[1].merge(table.rows[1].cells[0])
        assert merged.text == 'b\nc'
        assert [[c.text for c in r.cells] for r in table.rows] == [
            ['a', 'b\nc'], ['']]
        assert table._tbl.xpath('.//w:tc[w:tcPr/w:vMerge]') == [
            table.rows[0].cells[1]._tc, table.rows[1].cells[0]._tc]

    @pytest.mark.xfail(
        raises=AttributeError, reason='each block is taken as a paragraph')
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
    @pytest.mark.xfail(
        raises=AssertionError, reason=(
            'an empty element is added when the value is read'))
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
    @pytest.mark.xfail(raises=AttributeError, reason='the element cannot be removed')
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
    @pytest.mark.xfail(raises=TypeError, reason='None is written as a value')
    def it_can_be_removed(self, properties):
        cell = _table(_row_of_one_cell(properties)).cell(0, 0)
        cell.text_direction = None
        assert cell.text_direction is None
        # w:val is required, so an empty element is not enough
        assert cell._tc.xpath('.//w:textDirection') == []


def _row_of_one_cell(properties):
    """Return the XML of a row with an empty cell with the XML *properties*."""
    return '<w:tr><w:tc><w:tcPr>%s</w:tcPr><w:p/></w:tc></w:tr>' % properties


def _table(content, properties=''):
    """Return a table of two columns with the XML *content* and *properties*."""
    tbl = parse_xml(
        '<w:tbl %s><w:tblPr>%s</w:tblPr><w:tblGrid><w:gridCol/><w:gridCol/>'
        '</w:tblGrid>%s</w:tbl>' % (nsdecls('w'), properties, content))
    return Table(tbl, Document()._body)
