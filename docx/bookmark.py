# encoding: utf-8

"""Objects related to bookmarks."""

from __future__ import absolute_import, division, print_function, unicode_literals

try:
    from collections.abc import Sequence
except ImportError:
    from collections import Sequence

from docx.oxml.ns import qn
from docx.shared import lazyproperty

_BOOKMARK_START = qn('w:bookmarkStart')
_BOOKMARK_END = qn('w:bookmarkEnd')


class BookmarkParent(object):
    """
    The :class:`BookmarkParent` object is used as mixin object for the
    different parts of the document. It contains the methods which can be used
    to start and end a Bookmark.
    """

    def start_bookmark(self, name):
        """Starts bookmark at current element."""
        document_part = self.part.package.main_document_part
        starts = _DocumentBookmarkFinder(document_part).bookmark_starts
        if name in [start.name for start in starts]:
            raise KeyError("Bookmark name already present in document.")

        bookmarkstart = self._element._add_bookmarkStart()
        bookmarkstart.name = name
        bookmarkstart.id = _lowest_free_id(starts)
        return _Bookmark((bookmarkstart, None))

    def end_bookmark(self, bookmark):
        """Closes supplied bookmark at current element."""
        bookmarkend = self._element._add_bookmarkEnd()
        bookmarkend.id = bookmark.id
        bookmark._bookmarkEnd = bookmarkend
        return bookmark


class Bookmarks(Sequence):
    """Sequence of |Bookmark| objects.

    Supports indexed access (including slices), `len()`, and iteration. Iteration will
    perform significantly better than repeated indexed access.
    """

    def __init__(self, document_part):
        self._document_part = document_part

    def __getitem__(self, idx):
        """Supports indexed and sliced access."""
        bookmark_pairs = self._finder.bookmark_pairs
        if isinstance(idx, slice):
            return [_Bookmark(pair) for pair in bookmark_pairs[idx]]
        return _Bookmark(bookmark_pairs[idx])

    def __iter__(self):
        """Supports iteration."""
        return (_Bookmark(pair) for pair in self._finder.bookmark_pairs)

    def __len__(self):
        return len(self._finder.bookmark_pairs)

    @lazyproperty
    def _finder(self):
        """_DocumentBookmarkFinder instance for this document."""
        return _DocumentBookmarkFinder(self._document_part)

    def get(self, name=None):
        """Get bookmark based on its name."""
        for bookmark in self:
            if bookmark.name == name:
                return bookmark
        raise KeyError("Requested bookmark not found.")

    @property
    def next_id(self):
        """Return lowest available id."""
        return _lowest_free_id(self._finder.bookmark_starts)


def _lowest_free_id(bookmarkStarts):
    """The lowest id that none of the *bookmarkStarts* elements has."""
    ids = set(start.id for start in bookmarkStarts)
    return min(set(range(len(ids) + 1)) - ids)


class _Bookmark(object):
    """Proxy for a (w:bookmarkStart, w:bookmarkEnd) element pair."""

    def __init__(self, bookmark_pair):
        self._bookmarkStart, self._bookmarkEnd = bookmark_pair

    @property
    def id(self):
        """Provides access to the bookmark id."""
        return self._bookmarkStart.id

    @property
    def name(self):
        """Provides access to the bookmark name."""
        return self._bookmarkStart.name


class _DocumentBookmarkFinder(object):
    """Provides access to bookmark oxml elements in an overall document."""

    def __init__(self, document_part):
        self._document_part = document_part

    @property
    def bookmark_pairs(self):
        """List of (bookmarkStart, bookmarkEnd) element pairs for document.

        The return value is a list of two-tuples (pairs) each containing
        a start and its matching end element.

        All story parts of the document are searched, including the main
        document story, headers, footers, footnotes, and endnotes. The order
        of part searching is not guaranteed, but bookmarks appear in document
        order within a particular part. Only well-formed bookmarks appear.
        Any open bookmarks (start but no end), reversed bookmarks (end before
        start), or duplicate (name same as prior bookmark) bookmarks are
        ignored.
        """
        return [
            pair
            for story in self._stories
            for pair in _bookmark_pairs(story)
        ]

    @property
    def bookmark_starts(self):
        """List of the `w:bookmarkStart` elements of the document."""
        return [
            start
            for story in self._stories
            for start in story.iter(_BOOKMARK_START)
        ]

    @property
    def _stories(self):
        """The root element of each story part. One that is not XML has none."""
        parts = self._document_part.iter_story_parts()
        elements = [getattr(part, 'element', None) for part in parts]
        return [element for element in elements if element is not None]


def _bookmark_pairs(story):
    """
    Return the (bookmarkStart, bookmarkEnd) pairs in the *story* element, in
    document order. A start goes with the first end after it that has its id.
    A start with no end is left out, and so is one with the name of an
    earlier pair.
    """
    # from last to first, so that `ends` has the next end of each id
    ends, pairs = {}, []
    for element in reversed(list(story.iter(_BOOKMARK_START, _BOOKMARK_END))):
        if element.tag == _BOOKMARK_END:
            ends[element.id] = element
        elif element.id in ends:
            pairs.append((element, ends[element.id]))

    names, unique_pairs = set(), []
    for start, end in reversed(pairs):
        if start.name not in names:
            names.add(start.name)
            unique_pairs.append((start, end))
    return unique_pairs
