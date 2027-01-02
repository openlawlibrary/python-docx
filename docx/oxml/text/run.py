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
from ..shared import check_not_linked
from ..simpletypes import ST_BrClear, ST_BrType, ST_FldCharType
from ..xmlchemy import (
    BaseOxmlElement, OptionalAttribute, ZeroOrMore, ZeroOrOne, RequiredAttribute,
    remove_within
)


_P = qn('w:p')
_FLDCHAR = qn('w:fldChar')
_FLDCHARTYPE = qn('w:fldCharType')
_FLDSIMPLE = qn('w:fldSimple')
_RPR, _SYM, _T = qn('w:rPr'), qn('w:sym'), qn('w:t')
_SOFT_HYPHEN = qn('w:softHyphen')
_CHARACTERS = {
    qn('w:tab'): '\t', qn('w:br'): '\n', qn('w:cr'): '\r',
    qn('w:noBreakHyphen'): '-',
}
#: The types of a text field of a form whose text Word computes.
_COMPUTED = {'calculated', 'currentDate', 'currentTime'}
_SHOWS_NOTHING = (_RPR, qn('w:lastRenderedPageBreak'))


def shows_nothing(child):
    """
    Whether *child* of a run is its properties, an empty ``<w:t>`` element or
    a page break of Word's last layout.
    """
    return child.tag in _SHOWS_NOTHING or child.tag == _T and not child.text


def shows_content(child):
    """
    Whether *child* of a run shows something that is not a part of the
    structure of a field, nor a soft hyphen, which goes with its text.
    """
    return not shows_nothing(child) and child.tag not in (
        _FLDCHAR, _SOFT_HYPHEN)


def changed_characters(contents, ranges, states):
    """
    Return ``(changes, cuts_field)``. *changes* is a dict with the new text
    for the position of each character that changes when each ``(start, end,
    new_text)`` in *ranges* replaces a part of the text of *contents*, which
    is as ``iter_text`` gives it. Only what differs changes, and nothing
    outside the range. New text of the same length replaces the old character
    by character, and any other goes to the first character that changes, but
    not into a field if other characters that change are outside it, as
    *states* of ``CT_P.field_states`` says. *cuts_field* is true if it is not
    known which part of the new text is for a field: see ``_cuts_field``.
    """
    text = ''.join(child_text for _, child_text in contents)
    places = [
        states[child][1] if states else ()
        for child, child_text in contents for _ in child_text]
    open_fields = states[contents[-1][0]][1] if states and contents else ()
    marks = {
        child_text for child, child_text in contents
        if child_text and child.tag != _T}
    changes = {}
    cuts_field = False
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
                position = _outer_position(
                    [i for i in (start - 1, start) if first <= i < last],
                    places)
                if position is None:
                    position, cuts_field = start, True
                char = changes.get(position, text[position])
                changes[position] = (
                    char + new_text if position < start else new_text + char)
                continue
            by_character = {
                i: char for i, char in zip(range(start, end), new_text)
                if char != text[i]}
            if len(new_text) == end - start and len(
                    {places[i] for i in by_character}) < 2:
                changes.update(by_character)
            elif start < end:
                changes.update(dict.fromkeys(range(start, end), ''))
                position = _outer_position(range(start, end), places)
                if new_text and (position is None or _cuts_field(
                        start, end, new_text, text, places, open_fields)):
                    cuts_field = True
                changes[start if position is None else position] = new_text
    return changes, cuts_field


def _outer_position(positions, places):
    """
    Return the first of *positions* that is only in the fields that all of
    them are in, or None, such as for two fields with no text between them.
    *places* has the fields that each position is in, outermost first.
    """
    common = commonprefix([places[i] for i in positions])
    return next((i for i in positions if places[i] == common), None)


def _cuts_field(start, end, new_text, text, places, open_fields):
    """
    Whether *new_text* for the part of *text* from *start* to *end* replaces an
    edge of a field that has other text too, or has the text of a field that
    goes. One of *open_fields* goes on after *text*.
    """
    common = commonprefix(places[start:end])
    for field in set().union(*places[start:end]).difference(common):
        positions = [i for i, place in enumerate(places) if field in place]
        result = ''.join(text[i] for i in positions).strip()
        if (
                field in open_fields
                or positions[0] < start or positions[-1] >= end
                or result and result in new_text):
            return True
    return False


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
    fldChar = ZeroOrMore('w:fldChar')
    instrText = ZeroOrMore('w:instrText')
    sym = ZeroOrMore('w:sym')

    def _add_bookmarkStart(self):
        # a run cannot contain the marks of a bookmark, so they go around it
        bookmarkStart = OxmlElement('w:bookmarkStart')
        self.addprevious(bookmarkStart)
        return bookmarkStart

    def _add_bookmarkEnd(self):
        bookmarkEnd = OxmlElement('w:bookmarkEnd')
        self.addnext(bookmarkEnd)
        return bookmarkEnd

    def _insert_rPr(self, rPr):
        self.insert(0, rPr)
        return rPr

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
        p = self._paragraph
        if p is not None:
            p.clear_runs([self])
        else:
            remove_within(self, [child for child in self if child.tag != _RPR])

    def check_can_add(self, child=None):
        """
        Raise |ValueError| if Word would undo new content before *child* of
        this run, or at its end.
        """
        check_not_linked(self)
        p = self._paragraph
        if p is not None:
            p.check_can_add(self, child)

    @property
    def _paragraph(self):
        """
        The paragraph of this run, or |None|. If the run is in a
        ``<w:fldSimple>``, that gets the form of a complex field first, so
        that an edit knows only one kind of field.
        """
        p = next(self.iterancestors(_P), None)
        if p is not None and next(self.iterancestors(_FLDSIMPLE, _P)) is not p:
            p.expand_simple_fields()
        return p

    @property
    def footnote_reference_ids(self):
        """
        Return all footnote reference ids (``<w:footnoteReference>``).
        """
        for child in self:
            if child.tag == qn('w:footnoteReference'):
                yield child.id

    @property
    def endnote_reference_ids(self):
        """
        Return all endnote reference ids (``<w:endnoteReference>``).
        """
        for child in self:
            if child.tag == qn('w:endnoteReference'):
                yield child.id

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
        Whether this run shows nothing and holds no part of a field.
        """
        return all(shows_nothing(child) for child in self)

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
        states = self._field_states
        for child in self:
            if states and states[child][0]:
                yield child, ''
            elif child.tag == _T:
                yield child, child.text or ''
            elif child.tag == _SYM:
                yield child, child.readSymbol
            else:
                yield child, _CHARACTERS.get(child.tag, '')

    @property
    def _field_states(self):
        """
        The ``field_states`` of the paragraph, or None for a run that it does
        not read, such as a deleted one.
        """
        p = self.getparent()
        if p is not None and p.tag != _P:
            p = next(self.iterancestors(_P), None)
        states = p.field_states if p is not None else None
        return states if states and self in states else None

    @text.setter
    def text(self, text):
        text = ''.join(text)  # callers may give several strings
        p = self._paragraph
        contents = list(self.iter_text())
        old = ''.join(old_text for _, old_text in contents)
        if text == old:
            return
        if not old:
            self.check_can_add(self._field_at(0))
            self.insert_text(0, text)
            return
        check_not_linked(self)
        changes = (
            p.changes_in_run(self, text)
            if p is not None and p.is_in_field(self)
            else changed_characters(contents, [(0, len(old), text)], None)[0])
        # a run without a mark is inside or outside a field as a whole, so only
        # one that loses all its text can empty a field
        can_empty = p is not None and (
            not text or self.find(_FLDCHAR) is not None)
        shown = p.shown_fields() if can_empty else ()
        remove_within(
            self, surrounded_hyphens(contents, [(0, len(old), text)], changes))
        self.replace_characters(contents, changes)
        if can_empty:
            p.remove_emptied_fields(shown, {self})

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
        without text that is there, but before a field that starts there.
        """
        field = self._field_at(position)
        end = 0
        for child, text in list(self.iter_text()):
            start, end = end, end + len(text)
            if child is field or text and start == position:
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

    def _field_at(self, position):
        """
        Return the ``<w:fldChar>`` that starts a field at *position* in the
        text, or |None|. More than one place can have that position, because
        a mark has no text. The place that counts is the one inside the fewest
        fields, so there is no field if another one ends there after it.
        """
        states = self._field_states
        end = 0
        begin = fewest = None
        for child, text in self.iter_text() if states else ():
            end += len(text)
            if end > position:
                break
            if end < position:
                continue
            is_begin = child.get(_FLDCHARTYPE) == 'begin'
            depth = len(states[child][1]) - is_begin
            if fewest is None or depth < fewest or (
                    is_begin and depth == fewest):
                fewest = depth
                begin = child if is_begin else None
        return begin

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
        yet. A field that starts at *position* goes to the new run.
        """
        new_r = copy.deepcopy(self)
        field = self._field_at(position)
        end = 0
        at_field = False
        for (child, text), new_child in zip(list(self.iter_text()), list(new_r)):
            start, end = end, end + len(text)
            if child.tag == _RPR:
                continue
            at_field = at_field or child is field
            if end <= position and not at_field:
                new_r.remove(new_child)
            elif start >= position:
                self.remove(child)
            elif child.tag == _SYM:
                raise ValueError('position %d is inside a symbol' % position)
            else:
                self.replace_child(child, text[:position - start])
                new_r.replace_child(new_child, text[position - start:])
        return new_r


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

    def keeps_result(self, code):
        """
        Whether Word keeps the text of the result when it updates the field
        that starts here and has the field *code*: a locked field, the text
        of a link, or what the user types in a form.
        """
        if self.get(qn('w:fldLock')) in ('1', 'true', 'on'):
            return True
        name = code.split()[0].upper() if code.strip() else ''
        if name == 'FORMTEXT':
            types = self.xpath('w:ffData/w:textInput/w:type/@w:val')
            return not _COMPUTED.intersection(types)
        return name == 'HYPERLINK'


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
