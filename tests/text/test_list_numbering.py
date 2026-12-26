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

from io import BytesIO

import pytest

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
from docx.text.paragraph import Paragraph

from ..unitutil.numbering import add_abstractNum


# The levels of a list are written as "numFmt text", then more XML if any.
OUTLINE = ['decimal %1.', 'lowerLetter (%2)', 'lowerRoman (%3)']
LEGAL = ['decimal %1.', 'decimal %1.%2.', 'decimal %1.%2.%3.']


class DescribeListLabel(object):

    def it_starts_at_the_start_override_beside_a_level(self):
        document = _document_with_list(['decimal %1.'], [0, 0], overrides=(
            '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/>'
            '<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/>'
            '<w:lvlText w:val="%1)"/></w:lvl></w:lvlOverride>'))
        assert _labels(document) == ['5)\t', '6)\t']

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

    def it_can_leave_out_the_suffix(self):
        document = _document_with_list(['decimal %1.'], [0])
        label = _numbering(document).get_num_for_p(
            document.paragraphs[0]._p, None, append_suffix=False)
        assert label == '1.'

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

    @pytest.mark.xfail(raises=AssertionError, reason='the link back is not checked')
    def it_is_empty_if_the_list_of_a_numbering_style_has_no_link_back(self):
        # Word shows no number without the w:styleLink
        document = Document()
        _add_list(document, [])
        _add_list(document, ['lowerLetter (%1)'], id_=91)
        (multiLevelType,) = _numbering(document).xpath(
            'w:abstractNum[@w:abstractNumId=90]/w:multiLevelType')
        multiLevelType.addnext(_parse('<w:numStyleLink w:val="Linked"/>')[0])
        _add_style(document, 'Linked', _numPr(None, 91), type_='numbering')
        _add_paragraph(document, _numPr(0))
        assert _labels(document) == [None]

    @pytest.mark.parametrize('edit, expected', [
        (lambda table: table.cell(0, 0).merge(table.cell(0, 1)),
         ['1.\t', '2.\t', '3.\t']),
        (lambda table: setattr(table.cell(0, 0), 'text', 'x'),
         [None, '1.\t', '2.\t', '3.\t']),
    ], ids=['merge', 'text'])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a list item that was deleted or moved away is counted')
    def it_counts_again_after_a_change_of_a_cell(self, edit, expected):
        document = _document_with_list(['decimal %1.'], [])
        table = document.add_table(1, 3)
        for cell in table.rows[0].cells:
            _set_pPr(cell.paragraphs[0], _numPr(0))
        _add_paragraph(document, _numPr(0))

        def numbers():
            body = document.element.body
            return [Paragraph(p, document._body).number
                    for p in body.iter(qn('w:p'))]

        assert numbers() == ['1.\t', '2.\t', '3.\t', '4.\t']
        edit(table)
        assert numbers() == expected

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a list item that was deleted or moved away is counted')
    def it_counts_again_after_a_style_changes_its_base(self):
        document = _document_with_list(['decimal %1.'], [])
        _add_style(document, 'Base', _numPr(0))
        _add_style(document, 'Other')
        _add_paragraph(document, _pStyle('Other'))
        _add_paragraph(document, _numPr(0))
        assert _labels(document) == [None, '1.\t']
        styles = {style.style_id: style for style in document.styles}
        styles['Other'].base_style = styles['Base']
        assert _labels(document) == ['1.\t', '2.\t']

    @pytest.mark.parametrize('numFmt', ['lowerLetter', 'upperLetter'])
    @pytest.mark.xfail(raises=AssertionError, reason='the loop does not end', run=False)
    def it_shows_a_number_beyond_the_largest_of_word_in_decimal(self, numFmt):
        # a label of 77 million letters needs too much memory
        document = _document_with_list(
            ['%s %%1.' % numFmt], [0], starts=[2000000000])
        assert _labels(document) == ['2000000000.\t']

    @pytest.mark.xfail(
        raises=AssertionError, reason='an item without a definition has no label')
    def it_is_a_decimal_number_if_the_list_is_not_defined(self):
        # Word shows this, and adds such a list when it saves the document:
        # each level is decimal and 0.5 inch further, and each list counts
        # its own items
        document = _document_with_list(['decimal %1.'], [])
        for ilvl, num_id in ((0, 98), (0, 98), (1, 98), (0, 99)):
            _add_paragraph(document, _numPr(ilvl, num_id))
        assert _labels(document) == ['1.\t', '2.\t', '1.\t', '1.\t']
        assert _indents_of(document) == [0, 0, 0.5, 0]

    def it_counts_an_item_in_a_deleted_table_row(self):
        # Word does: only a deleted paragraph mark takes away the number
        document = _document_with_list(['decimal %1.'], [])
        table = document.add_table(3, 1)
        for row in table.rows:
            _set_pPr(row.cells[0].paragraphs[0], _numPr(0))
        table._tbl.tr_lst[1].insert(0, _parse(
            '<w:trPr><w:del w:id="1" w:author="A"/></w:trPr>')[0])
        assert [row.cells[0].paragraphs[0].number for row in table.rows] == [
            '1.\t', '2.\t', '3.\t']

    @pytest.mark.parametrize('start, expected', [
        (26, 'z'), (27, 'aa'), (28, 'bb'), (52, 'zz'), (53, 'aaa'),
        (79, 'aaaa'),
    ])
    def it_repeats_a_letter_after_z(self, start, expected):
        for numFmt, label in (('lowerLetter', expected),
                              ('upperLetter', expected.upper())):
            document = _document_with_list(
                [numFmt + ' %1'], [0], starts=[start])
            assert _labels(document) == [label + '\t']

    def it_counts_the_items_of_a_text_box_apart(self):
        # Aspose shows these labels
        document = _document_with_list(['decimal %1.'], [0, 0])
        item = '<w:p>%s</w:p>' % _pPr_with(_numPr(0))
        (pict,) = _parse(
            '<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml">'
            '<v:textbox><w:txbxContent>%s</w:txbxContent></v:textbox>'
            '</v:shape></w:pict>' % (item * 2))
        first = document.paragraphs[0]
        first.runs[0]._r.append(pict)
        in_box = [Paragraph(p, first)
                  for p in pict.iter('{%s}p' % pict.nsmap['w'])]
        assert [paragraph.number for paragraph in in_box] == ['1.\t', '2.\t']
        assert _labels(document) == ['1.\t', '2.\t']

    def it_ignores_a_change_of_the_list_that_is_only_tracked(self):
        # w:pPrChange has the properties from before the change
        document = _document_with_list(['decimal %1.'], [0])
        _add_paragraph(
            document, '<w:pPrChange w:id="1" w:author="A">%s</w:pPrChange>'
            % _pPr_with(_numPr(0)))
        assert _labels(document) == ['1.\t', None]

    def it_gives_a_bullet_no_number(self):
        document = _document_with_list(['bullet -', 'decimal %2.'], [0, 1, 0])
        assert _labels(document) == [None, '1.\t', None]

    @pytest.mark.parametrize('mark, change, expected', [
        # the whole item is deleted, or moved away (a real move also has a
        # range and a w:moveTo, 17.13.5.22)
        ('w:del', 'w:del', ['1.\t', None, '2.\t']),
        ('w:moveFrom', 'w:moveFrom', ['1.\t', None, '2.\t']),
        # only its text is deleted: the empty item stays
        (None, 'w:del', ['1.\t', '2.\t', '3.\t']),
        # only its paragraph mark is deleted: Word shows no number, and its
        # text joins the next item
        ('w:del', 'w:ins', ['1.\t', None, '2.\t']),
        # the whole item is new
        ('w:ins', 'w:ins', ['1.\t', '2.\t', '3.\t']),
        # the item is moved to this place
        ('w:moveTo', 'w:moveTo', ['1.\t', '2.\t', '3.\t']),
    ])
    @pytest.mark.fails_for(
        cases=[
            'w:del-w:del-expected0', 'w:del-w:ins-expected3',
            'w:moveFrom-w:moveFrom-expected1',
        ],
        raises=AssertionError, reason='a deleted item counts')
    def it_does_not_count_an_item_that_is_deleted(self, mark, change, expected):
        document = _document_with_list(['decimal %1.'], [0])
        _add_tracked_item(document, 0, mark, change)
        _add_paragraph(document, _numPr(0))
        assert _labels(document) == expected

    @pytest.mark.xfail(raises=AssertionError, reason='a deleted item counts')
    def it_does_not_restart_a_level_at_an_item_that_is_deleted(self):
        document = _document_with_list(OUTLINE, [0, 1])
        _add_tracked_item(document, 0, 'w:del', 'w:del')
        _add_paragraph(document, _numPr(1))
        assert _labels(document) == ['1.\t', '(a)\t', None, '(b)\t']

    def it_stops_at_styles_that_are_based_on_each_other(self):
        document = _document_with_list(['decimal %1.'], [])
        _add_style(document, 'A', based_on='B')
        _add_style(document, 'B', based_on='A')
        paragraph = _add_paragraph(document, _pStyle('A'))
        assert paragraph.number is None
        assert paragraph.norm_left_indent.inches == 0

    # known bugs -----------------------------------------------------

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='only "space" is known; any other value gives no suffix')
    def it_ends_with_a_tab_if_the_level_says_so(self):
        document = _document_with_list(
            ['decimal %1. <w:suff w:val="tab"/>'], [0])
        assert _labels(document) == ['1.\t']

    @pytest.mark.parametrize('start, expected', [(2, '\u2020'), (5, '**')])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_knows_the_chicago_format(self, start, expected):
        document = _document_with_list(['chicago %1'], [0], starts=[start])
        assert _labels(document) == [expected + '\t']

    @pytest.mark.parametrize('numFmt', [
        'ordinal', 'cardinalText', 'ordinalText', 'numberInDash', 'hex'])
    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_raises_for_the_other_number_formats(self, numFmt):
        document = _document_with_list(
            [numFmt + ' %1', 'decimal %2', 'decimal %1.%3'], [0, 1, 2])
        item, below, showing = document.paragraphs
        for paragraph in (item, showing):
            with pytest.raises(NotImplementedError, match=numFmt):
                paragraph.number
        assert below.number == '1\t'

    # Word shows these; ECMA-376 and Aspose show a number for some

    @pytest.mark.xfail(
        raises=AssertionError, reason='it shows the start number of the level below')
    def it_is_None_for_a_level_that_shows_a_level_below_it(self):
        document = _document_with_list(
            ['decimal %1.', 'decimal %1.%2.%3'], [0, 1])
        assert _labels(document) == ['1.\t', None]

    @pytest.mark.parametrize('ilvl', ['', '<w:ilvl w:val="0"/>'])
    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_raises_for_a_style_that_the_list_ties_to_another_level(self, ilvl):
        # Word shows no number for "SubItem"
        document = _document_with_list([
            'decimal %1. <w:pStyle w:val="Item"/>',
            'decimal %1.%2 <w:pStyle w:val="SubItem"/>'], [])
        _add_list(document, ['decimal %1)'], id_=91)
        for style_id in ('Item', 'SubItem'):
            _add_style(document, style_id,
                       '<w:numPr>%s<w:numId w:val="90"/></w:numPr>' % ilvl)
        for pPr in (_pStyle('Item'), _pStyle('SubItem'), _numPr(0, 91),
                    _pStyle('Item')):
            _add_paragraph(document, pPr)
        first, tied, other, after = document.paragraphs
        assert (first.number, other.number) == ('1.\t', '1)\t')
        for paragraph in (tied, after):
            with pytest.raises(NotImplementedError, match='another level'):
                paragraph.number

    def it_uses_the_level_of_a_paragraph_in_a_style_tied_to_another(self):
        document = _document_with_list([
            'decimal %1.', 'decimal %1.%2 <w:pStyle w:val="Item"/>'], [])
        _add_style(document, 'Item', _numPr(1))
        _add_paragraph(document, _pStyle('Item') + _numPr(0))
        assert _labels(document) == ['1.\t']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_is_a_decimal_number_without_a_numbering_part(self):
        document = _document_without_numbering()
        _add_paragraph(document, _numPr(0, 1))
        _add_paragraph(document, _numPr(1, 1))
        stream = BytesIO()
        document.save(stream)
        for doc in (document, Document(stream)):
            assert _labels(doc) == ['1.\t', '1.\t']
            assert _indents_of(doc) == [0, 0.5]
            assert not [part for part in doc.part.package.iter_parts()
                        if 'numbering' in part.partname]

    @pytest.mark.parametrize('has_type', [True, False])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_uses_the_list_of_the_default_style_for_a_missing_style(
            self, has_type):
        document = _document_with_list(['decimal %1.'], [])
        normal = document.styles['Normal'].element
        normal.get_or_add_pPr().append(_parse(_numPr(0))[0])
        if not has_type:
            del normal.attrib[qn('w:type')]
        for pPr in ('', _pStyle('Missing'), ''):
            _add_paragraph(document, pPr)
        assert _labels(document) == ['1.\t', '2.\t', '3.\t']
        assert document.paragraphs[0].style.name == 'Normal'
        assert document.paragraphs[0].norm_left_indent is not None

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_uses_the_list_of_the_default_style_beside_a_style_without_id(self):
        document = _document_with_list(['decimal %1.'], [])
        document.styles['Normal'].element.get_or_add_pPr().append(
            _parse(_numPr(0))[0])
        document.styles.element.append(parse_xml(
            '<w:style %s w:type="paragraph"><w:name w:val="x"/></w:style>'
            % nsdecls('w')))
        _add_paragraph(document, '')
        assert _labels(document) == ['1.\t']

    def it_is_in_no_list_without_a_default_style(self):
        document = _document_with_list(['decimal %1.'], [])
        del document.styles['Normal'].element.attrib[qn('w:default')]
        _add_paragraph(document, '')
        assert _labels(document) == [None]

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_raises_for_a_custom_number_format(self):
        # as Word writes it for "001, 002, ..."
        document = _document_with_list(['decimal %1.'], [0])
        (numFmt,) = _numbering(document).xpath(
            'w:abstractNum[@w:abstractNumId=90]/w:lvl/w:numFmt')
        numFmt.getparent().replace(numFmt, parse_xml(
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/'
            'markup-compatibility/2006" %s><mc:Choice Requires="w14">'
            '<w:numFmt w:val="custom" w:format="001, 002, 003, ..."/>'
            '</mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/>'
            '</mc:Fallback></mc:AlternateContent>' % nsdecls('w')))
        with pytest.raises(NotImplementedError, match='custom'):
            document.paragraphs[0].number

    def it_shows_a_bullet_level_above_in_its_own_format(self):
        document = _document_with_list(
            ['bullet *', 'lowerLetter %1.%2'], [0, 1])
        assert _labels(document) == [None, 'a.a\t']

    @pytest.mark.parametrize('has_pPr', [False, True])
    @pytest.mark.xfail(
        raises=AssertionError, reason='only a style that the paragraph names is read')
    def it_uses_the_list_of_the_default_style(self, has_pPr):
        document = _document_with_list(OUTLINE, [])
        for child in _parse(_numPr(1)):
            document.styles['Normal'].element.get_or_add_pPr().append(child)
        paragraph = document.add_paragraph('x')
        if has_pPr:
            _set_pPr(paragraph, '<w:keepNext/>')
        assert paragraph.number == '(a)\t'

    @pytest.mark.parametrize('place', ['header', 'footnote', 'endnote'])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='only the document part leads to the numbering part')
    def it_numbers_the_items_in_a_header_or_a_note(self, place):
        # they do not continue the count of the body
        document = _document_with_list(['decimal %1.'], [0])
        paragraph = _add_item_in(document, place)
        assert paragraph.number == '1.\t'


class DescribeListLevel(object):
    """
    The level of an item in its list, which is ``w:lvl`` ``w:ilvl``. The
    level says how deep the item is. Its indent does not: here it is 0.75,
    1.75 or 2.75 inches for the levels 0, 1 and 2, until an item changes it.
    """

    LEVELS = [
        '%s <w:pPr><w:ind w:left="%d" w:hanging="360"/></w:pPr>' % level
        for level in zip(OUTLINE, (1440, 2880, 4320))]

    def it_comes_from_the_paragraph(self):
        document = _document_with_list(self.LEVELS, [0, 1, 2, 1])
        assert _labels(document) == ['1.\t', '(a)\t', '(i)\t', '(b)\t']
        assert self._ilvls(document, 'para') == [0, 1, 2, 1]
        assert self._ilvls(document, 'style') == [None] * 4
        assert [paragraph.para_numbering_format.left_indent.inches
                for paragraph in document.paragraphs] == [1, 2, 3, 2]
        assert _indents_of(document) == [0.75, 1.75, 2.75, 1.75]

    def it_comes_from_the_style(self):
        document = self._document_with_styles()
        for style_id in ('L0', 'L1', 'L2', 'L1', 'Based'):
            _add_paragraph(document, _pStyle(style_id))
        assert _labels(document) == [
            '1.\t', '(a)\t', '(i)\t', '(b)\t', '(i)\t']
        assert self._ilvls(document, 'para') == [None] * 5
        assert self._ilvls(document, 'style') == [0, 1, 2, 1, 2]
        assert [paragraph.style_numbering_format.left_indent.inches
                for paragraph in document.paragraphs] == [1, 2, 3, 2, 3]
        assert _indents_of(document) == [0.75, 1.75, 2.75, 1.75, 2.75]

    @pytest.mark.parametrize('numPr, expected', [
        # the level of the paragraph goes over that of the style
        ('<w:numPr><w:ilvl w:val="2"/></w:numPr>', 2),
        ('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="90"/></w:numPr>', 0),
        # the style gives the level that the paragraph does not
        ('<w:numPr><w:numId w:val="90"/></w:numPr>', 1),
    ])
    def it_comes_from_the_paragraph_before_the_style(self, numPr, expected):
        document = self._document_with_styles()
        paragraph = _add_paragraph(document, _pStyle('L1') + numPr)
        assert paragraph.lvl_from_para_props.ilvl == expected
        assert paragraph.lvl_from_style_props.ilvl == 1
        assert paragraph.number == ['1.\t', '(a)\t', '(i)\t'][expected]

    @pytest.mark.parametrize('source', ['para', 'style'])
    @pytest.mark.parametrize('text, own, indent', [
        # the indent of level 0, of level 2, and of a paragraph in no list
        ('x', '<w:ind w:left="1440" w:hanging="360"/>', 0.75),
        ('x', '<w:ind w:left="4320"/>', 2.75),
        ('x', '<w:ind w:left="0" w:firstLine="0"/>', 0.0),
        # the label is before the tabs of the text, so they do not move it
        ('\tx', '', 1.75),
        ('\tx', '<w:tabs><w:tab w:val="left" w:pos="4320"/></w:tabs>', 1.75),
    ])
    def it_does_not_change_with_the_indent_of_the_item(
            self, source, text, own, indent):
        document = self._document_with_styles()
        pPr = _numPr(1) + own if source == 'para' else _pStyle('L1') + own
        paragraph = _add_paragraph(document, pPr)
        paragraph.runs[0].text = text
        assert self._ilvls(document, source) == [1]
        assert paragraph.number == '(a)\t'
        assert paragraph.norm_left_indent.inches == indent

    def it_is_level_0_in_a_list_with_a_single_level(self):
        # Word shows such an item as an item of level 0
        document = _document_with_list(['decimal %1.'], [1])
        (multiLevelType,) = _numbering(document).xpath(
            'w:abstractNum[@w:abstractNumId=90]/w:multiLevelType')
        multiLevelType.set(
            '{%s}val' % multiLevelType.nsmap['w'], 'singleLevel')
        assert self._ilvls(document, 'para') == [0]

    def it_is_None_for_a_level_that_the_list_does_not_have(self):
        document = _document_with_list(['decimal %1.'], [1])
        assert self._ilvls(document, 'para') == [None]
        assert document.paragraphs[0].para_numbering_format is None

    # known bugs -----------------------------------------------------

    @pytest.mark.xfail(
        raises=AttributeError, reason='only a style that the paragraph names is read')
    def it_comes_from_the_default_style(self):
        document = _document_with_list(self.LEVELS, [])
        for child in _parse(_numPr(1)):
            document.styles['Normal'].element.get_or_add_pPr().append(child)
        paragraph = document.add_paragraph('x')
        assert paragraph.lvl_from_style_props.ilvl == 1

    @pytest.mark.parametrize('place', ['header', 'footnote', 'endnote'])
    @pytest.mark.xfail(
        raises=AttributeError,
        reason='only the document part leads to the numbering part')
    def it_is_known_in_a_header_or_a_note(self, place):
        document = _document_with_list(self.LEVELS, [])
        paragraph = _add_item_in(document, place, 1)
        assert paragraph.lvl_from_para_props.ilvl == 1

    # helpers --------------------------------------------------------

    def _document_with_styles(self):
        """A document with a style for each level, and one based on "L2"."""
        document = _document_with_list(self.LEVELS, [])
        for ilvl in range(3):
            _add_style(document, 'L%d' % ilvl, _numPr(ilvl))
        _add_style(document, 'Based', based_on='L2')
        return document

    def _ilvls(self, document, source):
        lvls = [getattr(paragraph, 'lvl_from_%s_props' % source)
                for paragraph in document.paragraphs]
        return [None if lvl is None else lvl.ilvl for lvl in lvls]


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

    def it_starts_a_new_list_at_a_lower_level(self, document):
        document.paragraphs[5].remove()
        assert _labels(document)[-1] == '(b)\t'
        document.add_paragraph('x', style='Item', ilvl=1)
        assert _labels(document)[-2:] == ['(b)\t', '(a)\t']

    def it_counts_again_after_a_change_of_style(self):
        document = _document_with_list(['decimal %1.'], [])
        _add_style(document, 'Item', _numPr(0))
        for _ in range(3):
            document.add_paragraph('x', style='Item')
        assert _labels(document) == ['1.\t', '2.\t', '3.\t']
        document.paragraphs[0].style = 'Normal'
        assert _labels(document) == [None, '1.\t', '2.\t']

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

    def it_uses_the_first_level_if_none_is_given(self, document):
        paragraph = document.paragraphs[4]
        paragraph.set_li_lvl(document.styles, document.paragraphs[0], None)
        # a |Paragraph| keeps the number that it read, so get them again
        assert _labels(document)[-2:] == ['2.\t', '3.\t']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='only a list that the paragraph before names itself is found')
    def it_continues_the_list_that_an_item_has_from_its_style(self):
        document = _document_with_list(['decimal %1.'], [])
        _add_style(document, 'Item', _numPr(0))
        previous = document.add_paragraph('x', style='Item')
        document.add_paragraph('x', style='Item', prev_p=previous, ilvl=0)
        assert _labels(document) == ['1.\t', '2.\t']

    @pytest.mark.xfail(
        raises=AssertionError, reason='the new item gets a list of its own')
    def it_inserts_an_item_in_a_list_that_is_from_a_style(self):
        document = _document_with_list(['decimal %1.'], [])
        _add_style(document, 'Item', _numPr(0))
        for _ in range(3):
            document.add_paragraph('x', style='Item')
        document.paragraphs[1].insert_paragraph_before(
            'new', style='Item', ilvl=0)
        assert _labels(document) == ['1.\t', '2.\t', '3.\t', '4.\t']

    @pytest.mark.parametrize('pPr', [
        '',
        '<w:numPr><w:ilvl w:val="2"/></w:numPr>',
    ])
    @pytest.mark.xfail(
        raises=(AssertionError, AttributeError),
        reason='the style itself has no w:numPr')
    def it_adds_an_item_in_a_style_based_on_that_of_the_list(self, pPr):
        document = _document_with_list(OUTLINE, [])
        _add_style(document, 'Item', _numPr(0))
        _add_style(document, 'SubItem', pPr, based_on='Item')
        paragraph = document.add_paragraph('x', style='SubItem', ilvl=1)
        assert paragraph.number == '(a)\t'
        assert paragraph.lvl_from_para_props.ilvl == 1

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='the new list has only the levels of the definition')
    def it_keeps_the_levels_of_the_w_num_in_a_new_list(self):
        document = _document_with_list(['decimal %1.'], [], overrides=(
            '<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:start w:val="5"/>'
            '<w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1)"/></w:lvl>'
            '</w:lvlOverride>'))
        _add_style(document, 'Item', _numPr(0))
        document.add_paragraph('x', style='Item')
        document.add_paragraph('x', style='Item')
        document.add_paragraph('x', style='Item', ilvl=0)
        assert _labels(document) == ['A)\t', 'B)\t', 'A)\t']

    @pytest.mark.xfail(
        raises=KeyError,
        reason='a list in a header or a note, or without a definition, is not read')
    def it_raises_for_a_new_list_like_one_that_is_not_defined(self):
        document = _document_with_list(['decimal %1.'], [])
        paragraph = _add_paragraph(document, _numPr(0, 98))
        with pytest.raises(NotImplementedError, match='does not define'):
            paragraph.set_li_lvl(document.styles, None, 0)

    @pytest.mark.xfail(raises=AttributeError, reason='it needs a <w:pPr>')
    def it_changes_nothing_for_a_paragraph_without_a_list(self):
        document = Document()
        paragraph = document.add_paragraph('x')
        paragraph.set_li_lvl(document.styles, None, 0)
        assert paragraph.number is None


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

    @pytest.mark.parametrize('text', ['x', '\tx'])
    def it_is_the_place_of_the_label_and_not_of_the_text(self, text):
        # the tab after the label goes to the stop of the level, and the
        # label stays at the indent
        document = _document_with_list(['bullet - ' + _pPr_with(
            '<w:tabs><w:tab w:val="left" w:pos="1080"/></w:tabs>')], [])
        paragraph = _add_paragraph(document, _numPr(0))
        paragraph.add_run(text)
        assert paragraph.norm_left_indent.inches == 0.0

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

    @pytest.mark.parametrize('place', ['header', 'footnote', 'endnote'])
    @pytest.mark.xfail(
        raises=AssertionError,
        reason='only the document part leads to the numbering part')
    def it_gets_the_indents_of_its_level_in_a_header_or_a_note(self, place):
        document = _document_with_list(['decimal %1. ' + _pPr_with(
            '<w:ind w:left="1440" w:hanging="360"/>')], [])
        paragraph = _add_item_in(document, place)
        assert paragraph.norm_left_indent.inches == 0.75

    @pytest.mark.parametrize('level, own', [
        ('<w:ind w:start="1440" w:hanging="360"/>', ''),
        ('<w:ind w:left="720" w:hanging="360"/>', '<w:ind w:start="1440"/>'),
    ])
    @pytest.mark.xfail(raises=AssertionError, reason='only w:left is read')
    def it_reads_a_left_indent_that_is_written_as_start(self, level, own):
        # 17.3.1.12; Aspose shows 0.75 for both
        document = _document_with_list(
            ['decimal %1. ' + _pPr_with(level)], [])
        paragraph = _add_paragraph(document, _numPr(0) + own)
        assert paragraph.norm_left_indent.inches == 0.75

    @pytest.mark.xfail(raises=AssertionError, reason='a bar is used like a tab stop')
    def it_skips_a_bar(self):
        # a bar is a line in the paragraph, not a tab stop (17.18.84)
        paragraph = Document().add_paragraph('\tx')
        _add_tab_stops(paragraph, [(0.75, 'bar')])
        assert paragraph.norm_left_indent.inches == 0.5

    @pytest.mark.parametrize('twips, expected', [(360, 0.25), (1440, 1.0)])
    @pytest.mark.xfail(
        raises=AssertionError, reason='the default tab stops are always 0.5 inch apart')
    def it_uses_the_default_tab_stops_of_the_document(self, twips, expected):
        # 17.15.1.25
        document = Document()
        (stop,) = document.settings.element.xpath('w:defaultTabStop')
        stop.set('{%s}val' % stop.nsmap['w'], str(twips))
        paragraph = document.add_paragraph('\tx')
        assert paragraph.norm_left_indent.inches == expected


def _document_without_numbering():
    document = Document()
    rels = document.part.rels
    for rId in [r for r in rels if rels[r].reltype == RT.NUMBERING]:
        del rels[rId]
    return document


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


def _add_item_in(document, place, ilvl=0):
    """Return a new list item in a header, a footnote or an endnote."""
    if place == 'header':
        paragraph = document.sections[0].header.paragraphs[0]
    else:
        reference = document.add_paragraph('x')
        note = getattr(reference, 'add_' + place)()
        paragraph = note.add_paragraph('x')
    paragraph._p.get_or_add_pPr().append(_parse(_numPr(ilvl))[0])
    return paragraph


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


def _add_tracked_item(document, ilvl, mark, change):
    """
    Add a list item with tracked changes: *mark* is that of its paragraph
    mark, or None, and *change* is that of its text.
    """
    attrs = 'w:id="%d" w:author="A"'
    paragraph = document.add_paragraph()
    _set_pPr(paragraph, _numPr(ilvl) + (
        '<w:rPr><%s %s/></w:rPr>' % (mark, attrs % 1) if mark else ''))
    paragraph._p.append(_parse(
        '<{0} {1}><w:r><{2}>x</{2}></w:r></{0}>'.format(
            change, attrs % 2, 'w:delText' if change == 'w:del' else 'w:t'))[0])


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


def _indents_of(document):
    return [paragraph.norm_left_indent.inches
            for paragraph in document.paragraphs]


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
