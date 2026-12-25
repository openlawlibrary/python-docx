# encoding: utf-8

"""Unit test suite for the docx.bookmark module"""

from __future__ import absolute_import, division, print_function, unicode_literals

import pytest

from docx import Document
from docx.bookmark import Bookmarks
from docx.opc.part import Part
from docx.parts.document import DocumentPart
from docx.parts.story import BaseStoryPart
from docx.text.paragraph import Paragraph

from .unitutil.cxml import element, xml
from .unitutil.mock import instance_mock


class DescribeBookmarks(object):

    @pytest.mark.parametrize('cxml, expected', [
        ('w:body', []),
        ('w:body/w:p/(w:bookmarkStart{w:id=1,w:name=A},w:bookmarkEnd{w:id=1})',
         [('A', 1)]),
        # one inside the other
        ('w:body/(w:bookmarkStart{w:id=1,w:name=A},'
         'w:p/(w:bookmarkStart{w:id=2,w:name=B},w:bookmarkEnd{w:id=2}),'
         'w:bookmarkEnd{w:id=1})',
         [('A', 1), ('B', 2)]),
        # no end
        ('w:body/(w:bookmarkStart{w:id=1,w:name=A},'
         'w:bookmarkStart{w:id=2,w:name=B},w:bookmarkEnd{w:id=2})',
         [('B', 2)]),
        # the end is before the start
        ('w:body/(w:bookmarkEnd{w:id=1},w:bookmarkStart{w:id=1,w:name=A})',
         []),
        # two bookmarks with one name
        ('w:body/(w:bookmarkStart{w:id=1,w:name=A},w:bookmarkEnd{w:id=1},'
         'w:bookmarkStart{w:id=2,w:name=A},w:bookmarkEnd{w:id=2})',
         [('A', 1)]),
        # two bookmarks with one name, the first with no end
        ('w:body/(w:bookmarkStart{w:id=1,w:name=A},'
         'w:bookmarkStart{w:id=2,w:name=A},w:bookmarkEnd{w:id=2})',
         [('A', 2)]),
        # two bookmarks with one id
        ('w:body/(w:bookmarkStart{w:id=1,w:name=A},w:bookmarkEnd{w:id=1},'
         'w:bookmarkStart{w:id=1,w:name=B},w:bookmarkEnd{w:id=1})',
         [('A', 1), ('B', 1)]),
    ])
    def it_contains_each_bookmark_that_has_an_end(
            self, request, cxml, expected):
        bookmarks = Bookmarks(_document_part(request, cxml))
        assert [(b.name, b.id) for b in bookmarks] == expected
        assert len(bookmarks) == len(expected)

    def it_matches_a_start_to_the_first_end_after_it(self, request):
        document_part_ = _document_part(
            request,
            'w:body/(w:bookmarkEnd{w:id=1},w:bookmarkStart{w:id=1,w:name=A},'
            'w:bookmarkEnd{w:id=1},w:bookmarkEnd{w:id=1})'
        )
        body = document_part_.element
        bookmark = Bookmarks(document_part_)[0]
        assert bookmark._bookmarkStart is body[1]
        assert bookmark._bookmarkEnd is body[2]

    def it_looks_in_each_story_part(self, request):
        bookmarks = Bookmarks(_document_part(
            request,
            'w:body/(w:bookmarkStart{w:id=1,w:name=A},w:bookmarkEnd{w:id=1})',
            'w:hdr/(w:bookmarkStart{w:id=1,w:name=A},w:bookmarkEnd{w:id=1},'
            'w:bookmarkStart{w:id=2,w:name=B},w:bookmarkEnd{w:id=2})',
        ))
        assert [(b.name, b.id) for b in bookmarks] == [
            ('A', 1), ('A', 1), ('B', 2)
        ]

    def it_skips_a_story_part_that_is_not_XML(self, request):
        document_part_ = _document_part(request, 'w:body')
        document_part_.iter_story_parts.return_value = [
            document_part_, Part(None, None)
        ]
        assert len(Bookmarks(document_part_)) == 0

    @pytest.mark.parametrize('ids, expected', [
        ([], 0), ([0, 1], 2), ([1, 2], 0), ([0, 2], 1), ([0, 0], 1),
    ])
    def it_knows_the_lowest_id_that_is_free(self, request, ids, expected):
        cxml = 'w:body'
        if ids:
            cxml += '/(%s)' % ','.join(
                'w:bookmarkStart{w:id=%d,w:name=A%d}' % (id_, idx)
                for idx, id_ in enumerate(ids)
            )
        assert Bookmarks(_document_part(request, cxml)).next_id == expected


class DescribeBookmarkParent(object):

    def it_can_start_and_end_a_bookmark(self, request):
        document_part_ = _document_part(
            request, 'w:body/(w:bookmarkStart{w:id=0,w:name=A},w:p)')
        body = document_part_.element
        paragraph = Paragraph(body[1], _Parent(document_part_))

        bookmark = paragraph.start_bookmark('B')
        paragraph.end_bookmark(bookmark)

        assert (bookmark.name, bookmark.id) == ('B', 1)
        assert paragraph._p.xml == xml(
            'w:p/(w:bookmarkStart{w:name=B,w:id=1},w:bookmarkEnd{w:id=1})')

    def it_raises_on_a_name_that_is_in_use(self):
        paragraph = Document().add_paragraph()
        paragraph.end_bookmark(paragraph.start_bookmark('A'))
        before = paragraph._p.xml
        with pytest.raises(KeyError):
            paragraph.start_bookmark('A')
        assert paragraph._p.xml == before

    def it_raises_on_the_name_of_a_bookmark_that_has_no_end_yet(self):
        paragraph = Document().add_paragraph()
        paragraph.start_bookmark('A')
        with pytest.raises(KeyError):
            paragraph.start_bookmark('A')

    def it_searches_the_document_once_to_start_a_bookmark(self, request):
        document_part_ = _document_part(request, 'w:body/w:p')
        paragraph = Paragraph(
            document_part_.element[0], _Parent(document_part_))
        paragraph.start_bookmark('A')
        document_part_.iter_story_parts.assert_called_once_with()


# helpers ------------------------------------------------------------

class _Parent(object):
    def __init__(self, part):
        self.part = part


def _document_part(request, *cxmls):
    """A document part with a story part for each of *cxmls*, itself first."""
    document_part_ = instance_mock(request, DocumentPart)
    document_part_.element = element(cxmls[0])
    others = [
        instance_mock(request, BaseStoryPart, element=element(cxml))
        for cxml in cxmls[1:]
    ]
    document_part_.iter_story_parts.return_value = [document_part_] + others
    document_part_.package.main_document_part = document_part_
    return document_part_
