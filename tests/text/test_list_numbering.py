# encoding: utf-8

"""
Unit test suite for the lists of a document: the labels and indents of their
items, and the methods that add an item. ``tests/oxml/test_numbering.py``
has the tests of how items are counted, and
``DescribeParagraph_norm_left_indent`` in ``tests/text/test_paragraph.py``
has more tests of the indents.

The correct result is what Word shows, also where Word does not follow
ECMA-376. Aspose shows the labels and indents that the tests of known bugs
expect; check them in Word before a fix.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

import pytest

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches

from ..unitutil.numbering import add_abstractNum


# The levels of a list are written as "numFmt text", then more XML if any.
OUTLINE = ['decimal %1.', 'lowerLetter (%2)', 'lowerRoman (%3)']
LEGAL = ['decimal %1.', 'decimal %1.%2.', 'decimal %1.%2.%3.']


class DescribeListLabel(object):

    @pytest.mark.parametrize('levels, items, expected', [
        (LEGAL, [0, 1, 1, 2, 2, 1, 0, 1],
         ['1.', '1.1.', '1.2.', '1.2.1.', '1.2.2.', '1.3.', '2.', '2.1.']),
        # the text of a level can have no number, or no text
        (['decimal WHEREAS,'], [0, 0], ['WHEREAS,', 'WHEREAS,']),
        (['none ', 'lowerLetter (%2)'], [0, 1, 1], ['', '(a)', '(b)']),
        # a level shows in its own format in the text of a level below it
        (['decimalZero 2%1', 'decimal 2%1.%2'], [0, 1], ['201', '201.1']),
        (['upperRoman %1.', 'decimal %1.%2'], [0, 0, 1], ['I.', 'II.', 'II.1']),
    ])
    def it_fills_in_the_numbers_of_the_levels(self, levels, items, expected):
        document = _document_with_list(levels, items)
        assert _labels(document) == [label + '\t' for label in expected]

    @pytest.mark.parametrize('levels, expected', [
        # w:isLgl shows each number as a decimal
        (['upperRoman %1.', 'upperRoman %1.%2 <w:isLgl/>'], '2.1'),
        (['upperRoman %1.', 'decimal %1.%2 <w:isLgl w:val="0"/>'], 'II.1'),
        # but keeps the zero of decimalZero, as in "Section 1.01". Aspose
        # shows this; 17.9.4 has all the numbers in decimal.
        (['upperRoman %1.', 'decimalZero %1.%2 <w:isLgl/>'], '2.01'),
        (['decimalZero %1.', 'decimal %1.%2 <w:isLgl/>'], '02.1'),
    ])
    def it_shows_decimal_numbers_with_legal_numbering(self, levels, expected):
        document = _document_with_list(levels, [0, 0, 1])
        assert _labels(document)[-1] == expected + '\t'

    @pytest.mark.parametrize('suff, expected', [
        ('', '1.\t'),
        ('<w:suff w:val="space"/>', '1. '),
        ('<w:suff w:val="nothing"/>', '1.'),
    ])
    def it_ends_with_the_suffix_of_the_level(self, suff, expected):
        document = _document_with_list(['decimal %1. ' + suff], [0])
        assert _labels(document) == [expected]

    def it_is_only_the_suffix_for_a_level_text_without_a_value(self):
        document = _document_with_list(['decimal %1.'], [0])
        (lvlText,) = _numbering(document).xpath(
            'w:abstractNum[@w:abstractNumId=90]/w:lvl/w:lvlText')
        lvlText.attrib.clear()
        assert _labels(document) == ['\t']

    @pytest.mark.parametrize('starts, items, expected', [
        # a level that has no item shows its start number
        ((3, 2, 1), [1, 2], ['3.2.', '3.2.1.']),
        # the start number is 0 if there is none (17.9.25)
        ((None, 1, 1), [0, 0, 1], ['0.', '1.', '1.1.']),
    ])
    def it_starts_at_the_start_number(self, starts, items, expected):
        document = _document_with_list(LEGAL, items, starts=starts)
        assert _labels(document) == [label + '\t' for label in expected]

    def it_counts_the_items_in_a_table(self):
        document = _document_with_list(['decimal %1.'], [0])
        table = document.add_table(2, 1)
        cells = [cell.paragraphs[0] for cell in table.columns[0].cells]
        for paragraph in cells + [document.add_paragraph()]:
            _set_pPr(paragraph, _numPr(0))
        assert _labels(document) == ['1.\t', '4.\t']
        assert [paragraph.number for paragraph in cells] == ['2.\t', '3.\t']

    def it_starts_two_lists_at_their_own_start_numbers(self):
        # each has a w:startOverride, and only the first is in w:pPr
        document = Document()
        for id_, start in ((90, 4), (91, 5)):
            _add_list(document, ['decimal (%1)'], id_=id_, overrides=(
                '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="%d"/>'
                '</w:lvlOverride>' % start))
        _add_style(document, 'Item', _numPr(None, 91))
        _add_paragraph(document, _pStyle('Item') + _numPr(0, 90))
        _add_paragraph(document, _pStyle('Item'))
        assert _labels(document) == ['(4)\t', '(5)\t']

    # Aspose shows these labels
    @pytest.mark.parametrize('ilvl, start, text, items, expected', [
        # the items count from the w:start of the definition
        (0, 5, '%1)', [0, 0], ['1)', '2)']),
        # or from that of the w:num, if the definition has no such level
        (1, 3, '%1.%2', [0, 1, 1], ['1.', '1.3', '1.4']),
    ])
    def it_uses_the_level_that_its_w_num_has(
            self, ilvl, start, text, items, expected):
        document = _document_with_list(['decimal %1.'], items, overrides=(
            '<w:lvlOverride w:ilvl="{0}"><w:lvl w:ilvl="{0}">'
            '<w:start w:val="{1}"/><w:numFmt w:val="decimal"/>'
            '<w:lvlText w:val="{2}"/></w:lvl></w:lvlOverride>'.format(
                ilvl, start, text)))
        assert _labels(document) == [label + '\t' for label in expected]

    def it_gets_the_list_and_the_level_from_different_styles(self):
        document = _document_with_list(OUTLINE, [])
        _add_style(document, 'Item', _numPr(None))
        _add_style(document, 'SubItem', '<w:numPr><w:ilvl w:val="1"/></w:numPr>',
                   based_on='Item')
        for style_id in ('Item', 'SubItem', 'SubItem'):
            _add_paragraph(document, _pStyle(style_id))
        assert _labels(document) == ['1.\t', '(a)\t', '(b)\t']

    def it_is_None_for_a_paragraph_that_turns_off_the_list_of_its_style(self):
        document = _document_with_list(OUTLINE, [])
        _add_style(document, 'Item', _numPr(0))
        paragraph = _add_paragraph(document, _pStyle('Item') + _numPr(None, 0))
        assert paragraph.number is None
        assert paragraph.lvl_from_style_props is None

    @pytest.mark.parametrize('levels, style_numId, expected', [
        ([], 91, ['(a)\t', '(b)\t']),
        # A definition with a link should have no levels (17.9.21). Levels
        # that it has are used only if the link leads nowhere: there is no
        # such style, or the style leads back to the same list.
        (['decimal %1.'], 91, ['(a)\t', '(b)\t']),
        (['decimal %1.'], None, ['1.\t', '2.\t']),
        (['decimal %1.'], 90, ['1.\t', '2.\t']),
    ])
    def it_follows_a_link_to_a_numbering_style(
            self, levels, style_numId, expected):
        document = Document()
        _add_list(document, levels)
        _add_list(document, ['lowerLetter (%1)'], id_=91)
        (multiLevelType,) = _numbering(document).xpath(
            'w:abstractNum[@w:abstractNumId=90]/w:multiLevelType')
        multiLevelType.addnext(_parse('<w:numStyleLink w:val="Linked"/>')[0])
        if style_numId is not None:
            _add_style(
                document, 'Linked', _numPr(None, style_numId), type_='numbering')
        if style_numId == 91:
            _link_back(document, 'Linked')
        for _ in range(2):
            _add_paragraph(document, _numPr(0))
        assert _labels(document) == expected


class DescribeListItem_methods(object):
    """
    The methods that add an item, change its level or remove it. The numbers
    are read before each change, so that an old count would show.
    """

    @pytest.fixture
    def document(self):
        """A document with the items 1. (a) (i) (ii) (b) 2. in one list."""
        document = Document()
        _add_list(document, OUTLINE)
        _add_style(document, 'Item', _numPr(0))
        paragraph = None
        for ilvl in (0, 1, 2, 2, 1, 0):
            paragraph = document.add_paragraph(
                'x', style='Item', prev_p=paragraph, ilvl=ilvl)
        assert _labels(document) == [
            '1.\t', '(a)\t', '(i)\t', '(ii)\t', '(b)\t', '2.\t']
        return document

    @pytest.mark.parametrize('idx, ilvl, expected', [
        (0, 0, ['1.', '2.', '(a)', '(i)', '(ii)', '(b)', '3.']),
        (3, 2, ['1.', '(a)', '(i)', '(ii)', '(iii)', '(b)', '2.']),
        (4, 1, ['1.', '(a)', '(i)', '(ii)', '(b)', '(c)', '2.']),
    ])
    def it_inserts_an_item_before_another(self, document, idx, ilvl, expected):
        new = document.paragraphs[idx].insert_paragraph_before(
            'new', style='Item', ilvl=ilvl)
        labels = [label + '\t' for label in expected]
        assert new.number == labels[idx]
        assert _labels(document) == labels

    def it_adds_an_item_at_the_level_of_the_one_before(self, document):
        previous = document.paragraphs[4]
        paragraph = document.add_paragraph('x', style='Item')
        _numbering(document).set_li_lvl(
            paragraph._p, document.part.cached_styles, previous._p, None)
        assert (previous.number, paragraph.number) == ('(b)\t', '(a)\t')

    def it_starts_a_new_list_without_an_item_before(self, document):
        document.add_paragraph('x', style='Item', ilvl=0)
        assert _labels(document)[-2:] == ['2.\t', '1.\t']

    def it_moves_an_item_to_another_list(self, document):
        new_list = document.add_paragraph('x', style='Item', ilvl=0)
        moved = document.add_paragraph(
            'x', style='Item', prev_p=document.paragraphs[0], ilvl=0)
        # both continue the count, which the new list restarted
        assert _labels(document)[-2:] == ['1.\t', '2.\t']
        moved.set_li_lvl(document.styles, new_list, 1)
        assert _labels(document)[-2:] == ['1.\t', '(a)\t']

    def it_removes_an_item(self, document):
        document.paragraphs[0].remove()
        document.paragraphs[1].remove()
        # the list restarts at the first item of its first level
        assert _labels(document) == ['(a)\t', '(i)\t', '(b)\t', '1.\t']


class DescribeListIndent(object):
    """Where the first line of a paragraph starts, in inches."""

    @pytest.mark.parametrize('styles, pPr, expected', [
        # the level: left 1.0, hanging 0.25
        (['numPr'], '', 0.75),
        (['numPr', 'none'], '', 0.75),
        # the style's own w:left goes over that of its level, and the
        # hanging indent of the level stays
        (['numPr+left=2880'], '', 1.75),
        (['numPr+left=2880', 'none'], '', 1.75),
        (['left=2880', 'numPr'], '', 0.75),
        # numId 0 turns off the indents of the styles below it
        (['numPr'], 'off', 0.0),
        (['numPr'], 'off+left=1440', 1.0),
        (['left=2880', 'off', 'none'], '', 0.0),
        (['left=2880', 'off+left=360', 'none'], '', 0.25),
        (['left=2880', 'off', 'left=1440'], '', 1.0),
        (['numPr', 'off', 'none'], '', 0.0),
    ])
    def it_gets_the_indents_from_its_level_and_styles(
            self, styles, pPr, expected):
        # each style is based on the one before it
        document = _document_with_list(['decimal %1. ' + _pPr_with(
            '<w:ind w:left="1440" w:hanging="360"/>')], [])
        based_on = None
        for idx, style in enumerate(styles):
            _add_style(document, 'S%d' % idx, _indents(style), based_on)
            based_on = 'S%d' % idx
        paragraph = _add_paragraph(
            document, _pStyle(based_on) + _indents(pPr))
        assert paragraph.norm_left_indent.inches == expected

    @pytest.mark.parametrize('text, left, first_line, stops, expected', [
        # the property rounds the indents to 0.01 inch
        ('x',       0.375, 0,    [],          0.38),
        ('x',       0,     0.375, [],         0.38),
        # there is a default tab stop every 0.5 inch
        ('\tx',     0,     0,    [],          0.5),
        ('\t\tx',   0,     0,    [],          1.0),
        (' \t x',   0,     0,    [],          0.5),
        ('\tx',     0.25,  0,    [],          0.5),
        ('\tx',     0.5,   0,    [],          1.0),
        ('\tx',     -0.25, 0,    [],          0.0),
        ('x\ty',    0,     0,    [],          0.0),
        # the left indent is a stop for a hanging first line (Part 4,
        # 14.8.3.31)
        ('\tx',     0.75,  -0.5, [],          0.75),
        ('\t\tx',   0.75,  -0.5, [],          1.0),
        # the default stops go on after the last tab stop
        ('\tx',     0,     0,    [0.75],      0.75),
        ('\t\tx',   0,     0,    [0.75],      1.0),
        ('\t\tx',   0,     0,    [1.3, 0.75], 1.3),
        ('\t\t\t\tx', 0,   0,    [0.75, 1.3], 2.0),
        ('\tx',     1,     -0.5, [0.75],      0.75),
        # a stop at or before the first line is not used
        ('\tx',     1,     0,    [0.5],       1.5),
        ('\tx',     0.5,   0,    [0.5],       1.0),
    ])
    def it_adds_the_tabs_at_the_start_of_the_text(
            self, text, left, first_line, stops, expected):
        paragraph = Document().add_paragraph(text)
        paragraph.paragraph_format.left_indent = Inches(left)
        paragraph.paragraph_format.first_line_indent = Inches(first_line)
        _add_tab_stops(paragraph, stops)
        assert paragraph.norm_left_indent.inches == expected

    @pytest.mark.parametrize('base, style, own, expected', [
        ([0.75], [], [], 0.75),
        ([], [0.75], [], 0.75),
        ([1.3], [0.75], [0.2], 0.2),
        # "clear" removes a stop of a style
        ([], [0.75], [(0.75, 'clear')], 0.5),
        ([0.333], [(0.333, 'clear')], [], 0.5),
        ([0.2, 0.3], [], [(0.2, 'clear')], 0.3),
    ])
    def it_uses_the_tab_stops_of_its_styles(self, base, style, own, expected):
        document = Document()
        _add_style(document, 'Base')
        _add_style(document, 'Item', based_on='Base')
        paragraph = document.add_paragraph('\tx', style='Item')
        for parent, stops in (
                (document.styles['Base'], base),
                (document.styles['Item'], style), (paragraph, own)):
            _add_tab_stops(parent, stops)
        assert paragraph.norm_left_indent.inches == expected


def _add_list(document, levels, starts=None, overrides='', id_=90):
    """
    Add a list with the numId *id_* to *document*. *levels* are written like
    ``OUTLINE``, and more XML is in the order of the schema; *overrides* is
    the XML of the ``w:lvlOverride`` elements.
    """
    starts = starts or [1] * len(levels)
    lvls = ''
    for ilvl, (level, start) in enumerate(zip(levels, starts)):
        fmt, rest = level.split(' ', 1)
        text, tag, more = rest.partition('<')
        # in a w:lvl, only w:pPr comes after w:lvlText
        more, pPr_tag, pPr = (tag + more).partition('<w:pPr>')
        lvls += (
            '<w:lvl w:ilvl="%d">%s<w:numFmt w:val="%s"/>%s'
            '<w:lvlText w:val="%s"/>%s</w:lvl>' % (
                ilvl, '' if start is None else '<w:start w:val="%d"/>' % start,
                fmt, more, text.strip(), pPr_tag + pPr))
    abstractNum, num = _parse(
        '<w:abstractNum w:abstractNumId="%d">%s</w:abstractNum>'
        '<w:num w:numId="%d"><w:abstractNumId w:val="%d"/>%s</w:num>'
        % (id_, lvls, id_, id_, overrides))
    add_abstractNum(_numbering(document), abstractNum)
    _numbering(document).append(num)


def _add_paragraph(document, pPr):
    paragraph = document.add_paragraph('x')
    _set_pPr(paragraph, pPr)
    return paragraph


def _add_style(document, style_id, pPr='', based_on=None, type_='paragraph'):
    document.styles.element.extend(list(_parse(
        '<w:style w:type="%s" w:styleId="%s"><w:name w:val="%s"/>%s%s</w:style>'
        % (type_, style_id, style_id,
           '<w:basedOn w:val="%s"/>' % based_on if based_on else '',
           _pPr_with(pPr)))))


def _add_tab_stops(parent, stops):
    for stop in stops:
        position, kind = stop if isinstance(stop, tuple) else (stop, 'left')
        tab_stop = parent.paragraph_format.tab_stops.add_tab_stop(
            Inches(position))
        tab_stop._element.set(
            '{%s}val' % tab_stop._element.nsmap['w'], kind)


def _document_with_list(levels, items, **kwargs):
    """A document with one list and an item at each level of *items*."""
    document = Document()
    _add_list(document, levels, **kwargs)
    for ilvl in items:
        _add_paragraph(document, _numPr(ilvl))
    return document


def _indents(spec):
    """The XML for e.g. ``numPr+left=2880``. ``off`` is numId 0."""
    parts = spec.split('+')
    xml = _numPr(0) if 'numPr' in parts else ''
    xml += _numPr(None, 0) if 'off' in parts else ''
    if 'left=' in parts[-1]:
        xml += '<w:ind w:left="%s"/>' % parts[-1].split('=')[1]
    return xml


def _labels(document):
    return [paragraph.number for paragraph in document.paragraphs]


def _link_back(document, style_id, id_=91):
    """Name the numbering style that the list *id_* belongs to."""
    (multiLevelType,) = _numbering(document).xpath(
        'w:abstractNum[@w:abstractNumId=%d]/w:multiLevelType' % id_)
    multiLevelType.addnext(
        _parse('<w:styleLink w:val="%s"/>' % style_id)[0])


def _numbering(document):
    return document.part.numbering_part.element


def _numPr(ilvl, numId=90):
    return '<w:numPr>%s<w:numId w:val="%d"/></w:numPr>' % (
        '' if ilvl is None else '<w:ilvl w:val="%d"/>' % ilvl, numId)


def _parse(xml):
    return parse_xml('<w:body %s>%s</w:body>' % (nsdecls('w'), xml))


def _pPr_with(xml):
    return '<w:pPr>%s</w:pPr>' % xml


def _pStyle(style_id):
    return '<w:pStyle w:val="%s"/>' % style_id


def _set_pPr(paragraph, xml):
    paragraph._p.insert(0, _parse(_pPr_with(xml))[0])
