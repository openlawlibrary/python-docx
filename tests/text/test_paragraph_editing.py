# encoding: utf-8

"""Unit test suite for editing the text of a paragraph"""

from __future__ import absolute_import, division, print_function, unicode_literals

from docx.text.paragraph import Paragraph

import pytest

from ..unitutil.cxml import element, xml


def _fails(reason, raises=AssertionError):
    """Mark a test that describes the correct result of a known bug."""
    return pytest.mark.xfail(strict=True, raises=raises, reason=reason)


def _some_fail(reason, run=True):
    """Mark a test of which some cases, but not all, fail with a known bug."""
    return pytest.mark.xfail(strict=False, run=run, reason=reason)


class DescribeParagraphEditing(object):
    """
    In the tests, ``*bold*`` is bold text and ``|`` is between two runs.
    """

    @pytest.mark.parametrize('position, expected', [
        (0, 'xab|*cd*|ef'),
        (1, 'axb|*cd*|ef'),
        # text between two runs goes to the first one
        (2, 'abx|*cd*|ef'),
        (3, 'ab|*cxd*|ef'),
        (6, 'ab|*cd*|efx'),
    ])
    def it_inserts_text_with_the_formatting_around_it(self, position, expected):
        paragraph = _paragraph('ab|*cd*|ef')
        assert paragraph.insert_text(position, 'x') is paragraph
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('args, expected', [
        ({'start': 0, 'end': 1}, 'b|*cd*|ef'),
        ({'start': 3, 'end': 4}, 'ab|*c*|ef'),
        ({'start': 1, 'end': 5}, 'a|f'),
        ({'start': 1, 'end': 3}, 'a|*d*|ef'),
        # a run left without text goes
        ({'start': 2, 'end': 4}, 'ab|ef'),
        ({'end': 3},             '*d*|ef'),
        ({'start': 3},           'ab|*c*'),
        ({},                     ''),
    ])
    def it_removes_text_and_keeps_the_formatting_of_the_rest(
            self, args, expected):
        paragraph = _paragraph('ab|*cd*|ef')
        assert paragraph.remove_text(**args) is paragraph
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('old, new, expected', [
        ('b',     'xyz', 'axyz|*caxyz*|axyz'),
        ('c',     'x',   'ab|*xab*|ab'),
        ('ab',    'x',   'x|*cx*|x'),
        # text that spans runs goes to the run where it starts
        ('bc',    'x',   'ax|*ab*|ab'),
        ('bcaba', 'x',   'ax|b'),
        ('z',     'x',   'ab|*cab*|ab'),
    ])
    @_some_fail('an edit rebuilds the run from its text')
    def it_replaces_each_occurrence_of_a_text(self, old, new, expected):
        paragraph = _paragraph('ab|*cab*|ab')
        assert paragraph.replace_text(old, new) is paragraph
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('strip, chars, expected', [
        ('strip',  None,  'a |* b*'),
        ('lstrip', None,  'a |* b *| \t'),
        ('rstrip', None,  '\t| a |* b*'),
        ('strip',  '\t',  ' a |* b *| '),
        ('lstrip', ' \ta', '*b *| \t'),
        ('rstrip', ' \tb', '\t| a'),
        ('strip',  'x',   '\t| a |* b *| \t'),
        ('strip',  ' \tab', ''),
    ])
    def it_strips_its_text_and_removes_the_runs_left_empty(
            self, strip, chars, expected):
        paragraph = _paragraph('\t| a |* b *| \t')
        assert getattr(paragraph, strip)(chars) is paragraph
        assert _runs(paragraph) == expected

    @pytest.mark.parametrize('positions, expected', [
        ((1,),       ['a', 'b|*cd*|ef']),
        ((2,),       ['ab', '*cd*|ef']),
        ((3,),       ['ab|*c*', '*d*|ef']),
        ((1, 3, 5),  ['a', 'b|*c*', '*d*|e', 'f']),
        ((2, 4),     ['ab', '*cd*', 'ef']),
    ])
    def it_splits_into_paragraphs_that_keep_the_formatting(
            self, positions, expected):
        body = element(
            'w:body/(%s,w:p/w:r/w:t"next")' % _cxml(
                'ab|*cd*|ef', 'w:pPr/w:jc{w:val=center}'))
        paragraph = Paragraph(body[0], None)

        paragraphs = paragraph.split(*positions)

        assert paragraphs[0] is paragraph
        assert [_runs(p) for p in paragraphs] == expected
        assert [p._p for p in paragraphs] == list(body)[:-1]
        assert all(len(p._p.xpath('w:pPr/w:jc')) == 1 for p in paragraphs)

    @_fails('a split copies what is not a run')
    def it_replaces_its_line_breaks_with_spaces(self):
        paragraph = Paragraph(element(
            'w:p/(w:r/(w:t"a",w:br,w:t"b"),w:r/(w:br,w:t"c"))'), None)
        paragraph.remove_new_line_breaks
        # a space at the edge of a w:t needs xml:space (17.3.3.31)
        space = 'w:t{xml:space=preserve}" "'
        assert paragraph._p.xml == xml(
            'w:p/(w:r/(w:t"a",%s,w:t"b"),w:r/(%s,w:t"c"))' % (space, space))

    @pytest.mark.parametrize('text, expected', [
        ('',                       'EMPTY'),
        (' \t ',                   'EMPTY'),
        (' ab\t',                  'ab'),
        ('abcdefghij klmnopqrs',   'abcdefghij klmnopqrs'),
        ('abcdefghij klmnopqrst',  'abcdefghij klmnopqrs...'),
    ])
    def it_shows_the_start_of_its_text_when_debugging(self, text, expected):
        paragraph = Paragraph(element('w:p'), None)
        run = paragraph.add_run(text)
        assert repr(paragraph) == '<p:"%s">' % expected.replace(
            'EMPTY', 'EMPTY PARAGRAPH')
        assert repr(run) == '<r:"%s">' % expected.replace('EMPTY', 'EMPTY RUN')


def _cxml(runs, pPr=None):
    children = [pPr] if pPr else []
    for text in runs.split('|'):
        bold = text.startswith('*')
        children.append('w:r/(%sw:t"%s")' % (
            'w:rPr/w:b,' if bold else '', text.strip('*')))
    return 'w:p/(%s)' % ','.join(children)


def _paragraph(runs):
    paragraph = Paragraph(element('w:p'), None)
    for text in runs.split('|'):
        run = paragraph.add_run(text.strip('*'))
        if text.startswith('*'):
            run.bold = True
    return paragraph


def _runs(paragraph):
    return '|'.join(
        '*%s*' % run.text if run.bold else run.text for run in paragraph.runs)
