# encoding: utf-8

"""
Tests that the memory for reading and editing a document grows neither with
repetition nor faster than the document.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

import gc
import os
import subprocess
import sys
import tracemalloc
from io import BytesIO

import pytest

from docx import Document
from docx.shared import Inches


def _document(paragraphs=1, runs=1):
    """
    Each paragraph has *runs* runs with "ab cd", a footnote, and is a list
    item. A table and a content control follow.
    """
    document = Document()
    for _ in range(paragraphs):
        paragraph = document.add_paragraph(style='List Number')
        for i in range(runs):
            paragraph.add_run('ab cd ').bold = bool(i % 2)
        paragraph.add_footnote().add_paragraph('a note')
    document.add_table(2, 2).cell(0, 0).text = 'ab'
    document.add_paragraph().add_sdt('tag', text='ab')
    return document


def _read(document):
    for paragraph in document.paragraphs:
        paragraph.text, paragraph.number, paragraph.norm_left_indent
        [run.text for run in paragraph.runs]
        paragraph.footnotes, paragraph.hyperlinks, paragraph.sdts
    for table in document.tables:
        [cell.text for row in table.rows for cell in row.cells]
    document.footnote_reference_marks, document.sdts


# each pair of edits brings back the text that was there
_EDITS = {
    'replace_text': lambda p: (
        p.replace_text('ab', 'abx'), p.replace_text('abx', 'ab')),
    'replace_char': lambda p: (
        p.replace_char('c', 'q'), p.replace_char('q', 'c')),
    'insert_text': lambda p: (p.insert_text(3, 'xyz'), p.remove_text(3, 6)),
    'run.text': lambda p: (
        setattr(p.runs[0], 'text', 'xab cd '),
        setattr(p.runs[0], 'text', 'ab cd ')),
    'indent': lambda p: (
        setattr(p.paragraph_format, 'left_indent', Inches(1)),
        setattr(p.paragraph_format, 'left_indent', None)),
}


def _held_after(work):
    """The bytes that stay in use after *work*."""
    gc.collect()
    before = tracemalloc.get_traced_memory()[0]
    work()
    gc.collect()
    return tracemalloc.get_traced_memory()[0] - before


def _peak_of(work):
    gc.collect()
    tracemalloc.stop()
    tracemalloc.start()
    before = tracemalloc.get_traced_memory()[0]
    work()
    return tracemalloc.get_traced_memory()[1] - before


@pytest.fixture
def traced():
    tracemalloc.start()
    yield
    tracemalloc.stop()


@pytest.mark.usefixtures('traced')
class DescribeMemory(object):

    @pytest.mark.parametrize('edit', sorted(_EDITS))
    def it_does_not_grow_with_each_edit(self, edit):
        document = _document(paragraphs=3, runs=5)

        def rounds(count):
            for _ in range(count):
                for paragraph in document.paragraphs[:3]:
                    _EDITS[edit](paragraph)
                _read(document)

        rounds(30)
        texts, size = [p.text for p in document.paragraphs], _size(document)
        # about 10 KB come and go in any number of rounds. A leak of one short
        # string with each edit would be 54 KB.
        assert _held_after(lambda: rounds(180)) < 35000
        assert [p.text for p in document.paragraphs] == texts
        assert _size(document) == size

    @pytest.mark.parametrize('edit', sorted(_EDITS))
    def it_needs_no_more_for_an_edit_than_the_length_of_the_paragraph_explains(self, edit):
        def peak(runs):
            paragraph = _document(runs=runs).paragraphs[0]
            paragraph.text
            return _peak_of(lambda: _EDITS[edit](paragraph))

        assert peak(1600) < 5 * peak(400) + 50000

    def it_needs_no_more_for_reading_than_the_length_of_the_document_explains(self):
        def peak(paragraphs):
            document = _document(paragraphs=paragraphs)
            return _peak_of(lambda: _read(document))

        assert peak(160) < 5 * peak(40) + 50000


class DescribeMemoryOfAProcess(object):

    @pytest.mark.skipif(
        not os.path.exists('/proc/self/statm'), reason='needs Linux')
    def it_does_not_grow_with_each_document(self):
        # in its own process, because only its size has the memory of lxml
        grown = subprocess.check_output(
            [sys.executable, '-m', 'tests.test_memory'], cwd=_ROOT)
        # a document that stays alive takes about 1 MB
        assert int(grown) < 4000


_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _size(document):
    return sum(
        len(part.blob) for part in document.part.package.iter_parts())


def _growth_with_each_document():
    """
    The KB that this process grows while 12 documents are opened, read,
    edited and saved, one after the other.
    """
    import resource
    stream = BytesIO()
    _document(paragraphs=200, runs=10).save(stream)

    def use(count):
        for _ in range(count):
            document = Document(BytesIO(stream.getvalue()))
            _read(document)
            for paragraph in document.paragraphs[:10]:
                for edit in _EDITS.values():
                    edit(paragraph)
            document.save(BytesIO())
            del document, paragraph
            gc.collect()
        with open('/proc/self/statm') as statm:
            return int(statm.read().split()[1]) * resource.getpagesize() // 1024

    return -use(4) + use(12)


if __name__ == '__main__':
    print(_growth_with_each_document())
