# encoding: utf-8

"""
Custom element classes related to text runs (CT_R).
"""

import copy
import re
from difflib import SequenceMatcher
from itertools import accumulate
from os.path import commonprefix

from .. import OxmlElement
from ..ns import qn
from ..simpletypes import ST_BrClear, ST_BrType, ST_FldCharType
from ..xmlchemy import (
    BaseOxmlElement, OptionalAttribute, ZeroOrMore, ZeroOrOne, RequiredAttribute,
    remove_within
)


_P = qn('w:p')
_FLDCHAR = qn('w:fldChar')
_RPR, _SYM, _T = qn('w:rPr'), qn('w:sym'), qn('w:t')
_SOFT_HYPHEN = qn('w:softHyphen')
_CHARACTERS = {
    qn('w:tab'): '\t', qn('w:br'): '\n', qn('w:cr'): '\r',
    qn('w:noBreakHyphen'): '-',
}
_SHOWS_NOTHING = (_RPR, qn('w:lastRenderedPageBreak'))


def changed_characters(contents, ranges):
    """
    Return a dict with the new text for the position of each character that
    changes when each ``(start, end, new_text)`` in *ranges* replaces a part of
    the text of *contents*, which is as ``iter_text`` gives it. Only what
    differs changes, and nothing outside the range. New text of the same length
    replaces the old character by character, and any other goes to the first
    character that changes.
    """
    text = ''.join(child_text for _, child_text in contents)
    marks = {
        child_text for child, child_text in contents
        if child_text and child.tag != _T}
    changes = {}
    for first, last, whole_text in ranges:
        for start, end, new_text in _changed_ranges(
                marks, text[first:last], whole_text, first):
            old = text[start:end]
            before = len(commonprefix([old, new_text]))
            after = len(
                commonprefix([old[before:][::-1], new_text[before:][::-1]]))
            start, end = start + before, end - after
            new_text = new_text[before:len(new_text) - after]
            if start == end and new_text:
                # nothing goes, so the new text joins a character next to it
                position = max(start - 1, first)
                char = changes.get(position, text[position])
                changes[position] = (
                    char + new_text if position < start else new_text + char)
                continue
            if len(new_text) == end - start:
                changes.update(zip(range(start, end), new_text))
            elif start < end:
                changes.update(dict.fromkeys(range(start, end), ''))
                changes[start] = new_text
    return changes


def surrounded_hyphens(contents, ranges, changes):
    """
    Return the soft hyphens in *contents* that go with the text around them:
    one of the *ranges* has the characters on both sides, and both change. A
    soft hyphen is only a place where Word can break the word.
    """
    hyphens = []
    end = 0
    for child, text in contents:
        end += len(text)
        if (
                child.tag == _SOFT_HYPHEN
                and end - 1 in changes and end in changes
                and any(first < end < last for first, last, _ in ranges)):
            hyphens.append(child)
    return hyphens


def _changed_ranges(marks, old, new, offset=0):
    """
    Return ``(start, end, new_text)`` for each part of *old* that is different
    in *new*. The parts are the texts in *marks*, and what is between them, so
    an element that is in both texts stays. The first character of *old* has
    the position *offset*.
    """
    if not marks:
        return [(offset, offset + len(old), new)]
    pattern = re.compile('(%s)' % '|'.join(map(re.escape, marks)))
    # each second part is a mark, and the text between two marks can be empty
    old_parts, new_parts = pattern.split(old), pattern.split(new)
    if old_parts[1::2] == new_parts[1::2]:
        ends = list(accumulate(map(len, old_parts), initial=offset))[1:]
        return [
            (end - len(old_part), end, new_part)
            for end, old_part, new_part in zip(ends, old_parts, new_parts)
            if old_part != new_part]
    old_parts, new_parts = (
        list(filter(None, parts)) for parts in (old_parts, new_parts))
    starts = list(accumulate(map(len, old_parts), initial=offset))
    # SequenceMatcher takes the longest match first, which can be a wrong one
    # when the text repeats, so it gets only what one change leaves open
    before = len(commonprefix([old_parts, new_parts]))
    after = len(commonprefix(
        [old_parts[before:][::-1], new_parts[before:][::-1]]))
    old_parts = old_parts[before:len(old_parts) - after]
    new_parts = new_parts[before:len(new_parts) - after]
    starts = starts[before:]
    matcher = SequenceMatcher(None, old_parts, new_parts, autojunk=False)
    return [
        (starts[start], starts[end], ''.join(new_parts[new_start:new_end]))
        for tag, start, end, new_start, new_end in matcher.get_opcodes()
        if tag != 'equal']


class CT_Br(BaseOxmlElement):
    """
    ``<w:br>`` element, indicating a line, page, or column break in a run.
    """
    type = OptionalAttribute('w:type', ST_BrType)
    clear = OptionalAttribute('w:clear', ST_BrClear)


class CT_Cr(BaseOxmlElement):
    """
    ``<w:cr>`` element, indicating carriage return in a run.
    """
    type = OptionalAttribute('w:type', ST_BrType)
    clear = OptionalAttribute('w:clear', ST_BrClear)


class CT_R(BaseOxmlElement):
    """
    ``<w:r>`` element, containing the properties and text for a run.
    """
    bookmarkStart = ZeroOrMore("w:bookmarkStart", successors=('w:t', 'w:rPr', 'w:br', 'w:cr', 'w:tab', 'w:drawing'))
    rPr = ZeroOrOne('w:rPr')
    t = ZeroOrMore('w:t')
    br = ZeroOrMore('w:br')
    cr = ZeroOrMore('w:cr')
    tab = ZeroOrMore('w:tab')
    drawing = ZeroOrMore('w:drawing')
    footnoteReference = ZeroOrMore('w:footnoteReference')
    footnoteRef = ZeroOrMore('w:footnoteRef')
    endnoteReference = ZeroOrMore('w:endnoteReference')
    endnoteRef = ZeroOrMore('w:endnoteRef')
    bookmarkEnd = ZeroOrMore("w:bookmarkEnd")
    fldChar = ZeroOrMore('w:fldChar')
    instrText = ZeroOrMore('w:instrText')
    sym = ZeroOrMore('w:sym')

    def _insert_rPr(self, rPr):
        self.insert(0, rPr)
        return rPr

    def add_footnoteReference(self, id):
        """
        Return a newly added ``<w:footnoteReference>`` element containing
        the footnote reference id.
        """
        rPr = self._add_rPr()
        rPr.style = 'FootnoteReference'
        new_fr = self._add_footnoteReference()
        new_fr.id = id
        return new_fr

    def add_endnoteReference(self, id):
        """
        Return a newly added ``<w:endnoteReference>`` element containing
        the endnote reference id.
        """
        rPr = self._add_rPr()
        rPr.style = 'EndnoteReference'
        new_er = self._add_endnoteReference()
        new_er.id = id
        return new_er

    def add_footnoteRef(self):
        """
        Return a newly added ``<w:footnoteRef>`` element.
        This element displays the footnote reference mark within the footnote itself.
        """
        return self._add_footnoteRef()

    def add_endnoteRef(self):
        """
        Return a newly added ``<w:endnoteRef>`` element.
        This element displays the endnote reference mark within the endnote itself.
        """
        return self._add_endnoteRef()

    def add_t(self, text):
        """
        Return a newly added ``<w:t>`` element containing *text*.
        """
        t = self._add_t(text=text)
        if len(text.strip()) < len(text):
            t.set(qn('xml:space'), 'preserve')
        return t

    def add_drawing(self, inline_or_anchor):
        """
        Return a newly appended ``CT_Drawing`` (``<w:drawing>``) child
        element having *inline_or_anchor* as its child.
        """
        drawing = self._add_drawing()
        drawing.append(inline_or_anchor)
        return drawing

    def add_symbol(self, char, font):
        """
        Add symbol element to run.
        """
        rS = self._add_sym()
        if char != None:
            rS.char = char
        if font != None:
            rS.font = font

    def clear_content(self):
        """
        Remove all child elements except the ``<w:rPr>`` element if present.
        """
        self._flatten_fields()
        rPr = self.rPr
        remove_within(self, [child for child in self if child is not rPr])

    def _flatten_fields(self):
        """
        Replace the fields of the paragraph with their results if this run
        has a ``<w:fldChar>``, because an edit of it would break its field.
        """
        if self.find(_FLDCHAR) is not None:
            p = next(self.iterancestors(_P), None)
            if p is not None:
                p.flatten_fields()

    @property
    def footnote_reference_ids(self):
        """
        Return all footnote reference ids (``<w:footnoteReference>``).
        """
        for child in self:
            if child.tag == qn('w:footnoteReference'):
                yield child.id

    def increment_containing_footnote_reference_ids(self):
        """
        Increment all footnote reference ids by one if they exist.
        Return all footnote reference ids (``<w:footnoteReference>``), or |None| if not present.
        """
        if self.footnoteReference_lst is not None:
            for i in range(len(self.footnoteReference_lst)):
                self.footnoteReference_lst[i].id += 1
            return self.footnoteReference_lst
        return None

    @property
    def endnote_reference_ids(self):
        """
        Return all endnote reference ids (``<w:endnoteReference>``).
        """
        for child in self:
            if child.tag == qn('w:endnoteReference'):
                yield child.id

    def increment_containing_endnote_reference_ids(self):
        """
        Increment all endnote reference ids by one if they exist.
        Return all endnote reference ids (``<w:endnoteReference>``), or |None| if not present.
        """
        if self.endnoteReference_lst is not None:
            for i in range(len(self.endnoteReference_lst)):
                self.endnoteReference_lst[i].id += 1
            return self.endnoteReference_lst
        return None

    @property
    def style(self):
        """
        String contained in w:val attribute of <w:rStyle> grandchild, or
        |None| if that element is not present.
        """
        rPr = self.rPr
        if rPr is None:
            return None
        return rPr.style

    @style.setter
    def style(self, style):
        """
        Set the character style of this <w:r> element to *style*. If *style*
        is None, remove the style element.
        """
        rPr = self.get_or_add_rPr()
        rPr.style = style

    @property
    def is_empty(self):
        """
        Whether this run shows nothing: it has only its properties, empty
        ``<w:t>`` elements and the page breaks of Word's last layout.
        """
        return all(
            child.tag in _SHOWS_NOTHING or child.tag == _T and not child.text
            for child in self)

    @property
    def text(self):
        """
        A string representing the textual content of this run, with content
        child elements like ``<w:tab/>`` translated to their Python
        equivalent.
        """
        return ''.join(text for _, text in self.iter_text())

    def iter_text(self):
        """
        Yield ``(child, text)`` for each child. The text is empty for a child
        that is not text, such as a picture or a note reference, and for the
        hidden part of a complex field.
        """
        p = self.getparent()
        if p is not None and p.tag != _P:
            p = next(self.iterancestors(_P), None)
        hidden = p.hidden_children_of(self) if p is not None else ()
        for child in self:
            if child in hidden:
                yield child, ''
            elif child.tag == _T:
                yield child, child.text or ''
            elif child.tag == _SYM:
                yield child, child.readSymbol
            else:
                yield child, _CHARACTERS.get(child.tag, '')

    @text.setter
    def text(self, text):
        text = ''.join(text)  # callers may give several strings
        self._flatten_fields()
        contents = list(self.iter_text())
        old = ''.join(old_text for _, old_text in contents)
        if not old:
            self.insert_text(0, text)
            return
        ranges = [(0, len(old), text)]
        changes = changed_characters(contents, ranges)
        remove_within(self, surrounded_hyphens(contents, ranges, changes))
        self.replace_characters(contents, changes)

    def replace_characters(self, contents, changes, offset=0):
        """
        Replace the characters of this run that are in *changes*, which has
        the new text for a position. *contents* is what ``iter_text`` gives,
        and its first character has the position *offset*. An element with no
        changed character stays as it is.
        """
        end = offset
        for child, text in contents:
            start, end = end, end + len(text)
            new_text = ''.join(
                changes.get(start + i, char) for i, char in enumerate(text))
            if new_text == text:
                continue
            if child.tag != _T and text in new_text:
                # the text cannot give back all that a break, a hyphen or a
                # symbol says, so it stays, and the new text goes beside it
                before, after = new_text.split(text, 1)
                self._add_text(child.addprevious, before)
                self._add_text(child.addnext, after)
            else:
                self.replace_child(child, new_text)
        self._join_texts()

    def insert_text(self, position, new_text):
        """
        Insert *new_text* at *position* in the text. It goes after an element
        without text that is there.
        """
        end = 0
        for child, text in list(self.iter_text()):
            start, end = end, end + len(text)
            if text and start == position:
                self._add_text(child.addprevious, new_text)
                break
            if start < position < end:
                offset = position - start
                self.replace_child(
                    child, text[:offset] + new_text + text[offset:])
                break
        else:
            _RunContentAppender.append_to_run_from_text(self, new_text)
        self._join_texts()

    def _add_text(self, add, text):
        """
        Add the elements for *text* where the method *add* of a child puts an
        element.
        """
        if text:
            t = OxmlElement('w:t')
            add(t)
            self.replace_child(t, text)

    def replace_child(self, child, text):
        """
        Replace *child* with the elements for *text*.
        """
        new_r = OxmlElement('w:r')
        _RunContentAppender.append_to_run_from_text(new_r, text)
        for new_child in list(new_r):
            child.addprevious(new_child)
        self.remove(child)

    def _join_texts(self):
        """
        Join each ``<w:t>`` to the one right before it.
        """
        for t in self.findall(_T):
            previous = t.getprevious()
            if previous is not None and previous.tag == _T:
                previous.text = (previous.text or '') + (t.text or '')
                if previous.text.strip() != previous.text:
                    previous.set(qn('xml:space'), 'preserve')
                self.remove(t)

    def split(self, position):
        """
        Move the content after *position* in the text to a new run with the
        same formatting, and return the new run, which is not in the document
        yet.
        """
        new_r = copy.deepcopy(self)
        end = 0
        for (child, text), new_child in zip(list(self.iter_text()), list(new_r)):
            start, end = end, end + len(text)
            if child.tag == _RPR:
                continue
            if end <= position:
                new_r.remove(new_child)
            elif start >= position:
                self.remove(child)
            elif child.tag == _SYM:
                raise ValueError('position %d is inside a symbol' % position)
            else:
                self.replace_child(child, text[:position - start])
                new_r.replace_child(new_child, text[position - start:])
        return new_r

    def remove_br_tag_childrens(self):
        for child in self:
            if child.tag == qn('w:br'):
                child.tag = qn('w:t')
                child.text = " "


class CT_Text(BaseOxmlElement):
    """
    ``<w:t>`` element, containing a sequence of characters within a run.
    """

class CT_FldChar(BaseOxmlElement):
    """
    ``<w:fldChr>`` element, containing properties related to field.
    """
    fldCharType = RequiredAttribute('w:fldCharType', ST_FldCharType)
    fldData = ZeroOrOne('w:fldData')
    ffData = ZeroOrOne('w:ffData')
    numberingChange = ZeroOrOne('w:numberingChange')

class _RunContentAppender(object):
    """
    Service object that knows how to translate a Python string into run
    content elements appended to a specified ``<w:r>`` element. Contiguous
    sequences of regular characters are appended in a single ``<w:t>``
    element. Each tab character ('\\t') causes a ``<w:tab/>`` element to be
    appended, a newline ('\\n') a ``<w:br/>`` element, and a carriage return
    ('\\r') a ``<w:cr/>`` element.
    """
    def __init__(self, r):
        self._r = r
        self._bfr = []

    @classmethod
    def append_to_run_from_text(cls, r, text):
        """
        Create a "one-shot" ``_RunContentAppender`` instance and use it to
        append the run content elements corresponding to *text* to the
        ``<w:r>`` element *r*.
        """
        appender = cls(r)
        appender.add_text(text)

    def add_text(self, text):
        """
        Append the run content elements corresponding to *text* to the
        ``<w:r>`` element of this instance.
        """
        for char in text:
            self.add_char(char)
        self.flush()

    def add_char(self, char):
        """
        Process the next character of input through the translation finite
        state maching (FSM). There are two possible states, buffer pending
        and not pending, but those are hidden behind the ``.flush()`` method
        which must be called at the end of text to ensure any pending
        ``<w:t>`` element is written.
        """
        if char == '\t':
            self.flush()
            self._r.add_tab()
        elif char == '\n':
            self.flush()
            self._r.add_br()
        elif char == '\r':
            self.flush()
            self._r.add_cr()
        else:
            self._bfr.append(char)

    def flush(self):
        text = ''.join(self._bfr)
        if text:
            self._r.add_t(text)
        del self._bfr[:]
