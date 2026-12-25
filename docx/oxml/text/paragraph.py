# encoding: utf-8

"""
Custom element classes related to paragraphs (CT_P).
"""
from bisect import bisect_left, bisect_right
from copy import deepcopy
from itertools import takewhile

from .run import changed_characters, shows_nothing
from ..ns import qn
from ..shared import (
    DELETED, allow_edit, iter_runs, linked_controls, unlink_controls)
from ..xmlchemy import (
    BaseOxmlElement, OxmlElement, ZeroOrMore, ZeroOrOne, remove_within
)


#: Content in these elements was added or moved here in a tracked change.
_INSERTED = (qn('w:ins'), qn('w:moveTo'))
#: The elements around runs that are of no use without them. A content
#: control is not one of them: it stays as a place to fill in.
_WRAPPERS = _INSERTED + (qn('w:hyperlink'), qn('w:smartTag'))
#: The properties of an element that can hold runs.
_PROPERTIES = tuple(qn(tag) for tag in (
    'w:pPr', 'w:rPr', 'w:sdtPr', 'w:sdtEndPr', 'w:smartTagPr', 'w:customXmlPr'))
#: The elements before a run that start something with it.
_RANGE_STARTS = tuple(qn(tag) for tag in (
    'w:bookmarkStart', 'w:commentRangeStart', 'w:moveToRangeStart',
    'w:moveFromRangeStart', 'w:permStart', 'w:proofErr'))
#: The tracked changes of the mark of a paragraph.
_MARK_CHANGES = DELETED + _INSERTED
#: The ids of a paragraph (w14:paraId and w14:textId).
_W14 = '{http://schemas.microsoft.com/office/word/2010/wordml}'
_RPR = qn('w:rPr')
_R = qn('w:r')
_HYPERLINK = qn('w:hyperlink')
_TXBXCONTENT = qn('w:txbxContent')
_P = qn('w:p')
_SDT = qn('w:sdt')
_SYM = qn('w:sym')
_FLDCHAR = qn('w:fldChar')
_FLDCHARTYPE = qn('w:fldCharType')


class CT_P(BaseOxmlElement):
    """
    ``<w:p>`` element, containing the properties, text for a paragraph and content controls.
    """
    sdt = ZeroOrMore('w:sdt')
    bookmarkStart = ZeroOrMore('w:bookmarkStart')  # custom inserter below
    pPr = ZeroOrOne('w:pPr')  # custom inserter below
    r = ZeroOrMore('w:r')
    bookmarkEnd = ZeroOrMore('w:bookmarkEnd')
    hyperlink = ZeroOrMore('w:hyperlink')

    #: The cached text of the runs, or None (see ``Paragraph.run_text``).
    _run_text = None
    #: The cached place of the runs in the complex fields, or None (see
    #: ``field_states``).
    _field_states = None
    #: The cached paragraph style object and the count of the changes of
    #: its w:styles when it was read, or None (see Paragraph.style).
    _style = None

    def _invalidate_caches(self):
        self._run_text = None
        self._field_states = None
        self._style = None

    @property
    def field_states(self):
        """
        The place of the runs and their children in the complex fields of this
        paragraph: a dict of ``(is_hidden, depth)`` by element. *depth* is the
        number of fields open after the element. The part of a field from
        ``begin`` to ``separate``, or to ``end`` when it has no ``separate``,
        is hidden, but not the properties of its runs, because a run can have
        shown text too. The dict is empty if there are no fields. A field can start
        outside another element, such as a hyperlink, and end in it. The end
        of a field that starts in an earlier paragraph does not count.
        """
        states = self._field_states
        if states is None:
            states = self._field_states = {}
            in_code = []  # of each open field, innermost last
            for r in self.all_runs if self.has_fields else ():
                for child in r:
                    type_ = _mark_type(child)
                    if type_ == 'begin':
                        in_code.append(True)
                    elif type_ == 'separate' and in_code:
                        in_code[-1] = False
                    elif type_ == 'end' and in_code:
                        in_code.pop()
                    states[child] = (
                        child.tag != _RPR and True in in_code, len(in_code))
                states[r] = True in in_code, len(in_code)
        return states

    def _shows(self, r):
        """
        Whether the run *r* has content outside the hidden part of a field.
        The marks and the formatting of a run are not content, but a run
        without content is shown if it has no part of a field.
        """
        states = self.field_states
        if not states:
            return True
        return any(
            child.tag not in (_FLDCHAR, _RPR) and not states[child][0]
            for child in r
        ) or not states[r][0] and r.find(_FLDCHAR) is None

    def _insert_bookmarkStart(self, bookmarkStart):
        # before all the content of the paragraph
        self.insert(0 if self.pPr is None else 1, bookmarkStart)
        return bookmarkStart

    def _insert_pPr(self, pPr):
        self.insert(0, pPr)
        return pPr

    def add_hyperlink(self, text, anchor=None, rId=None):
        """
        Return a new ``<w:hyperlink>`` element inserted at the end of this
        paragraph. It leads to the bookmark with the name *anchor*, or to the
        URL of the relationship *rId*.
        """
        new_h = self._add_hyperlink()
        r = new_h._add_r()
        r.text = text
        r.style = 'Hyperlink'
        new_h.anchor = anchor
        new_h.relationship_id = rId
        return new_h

    def add_p_before(self):
        """
        Return a new ``<w:p>`` element inserted directly prior to this one.
        """
        new_p = OxmlElement('w:p')
        self.addprevious(new_p)
        return new_p

    @property
    def alignment(self):
        """
        The value of the ``<w:jc>`` grandchild element or |None| if not
        present.
        """
        pPr = self.pPr
        if pPr is None:
            return None
        return pPr.jc_val

    @alignment.setter
    def alignment(self, value):
        pPr = self.get_or_add_pPr()
        pPr.jc_val = value

    def clear_content(self):
        """
        Remove all child elements, except the ``<w:pPr>`` element if present.
        """
        for child in self[:]:
            if child.tag == qn('w:pPr'):
                continue
            self.remove(child)

    @property
    def footnote_reference_ids(self):
        """
        The ids of the footnote references of this paragraph.
        """
        return [ref.id for ref in self._iter_shown(qn('w:footnoteReference'))]

    @property
    def endnote_reference_ids(self):
        """
        The ids of the endnote references of this paragraph.
        """
        return [ref.id for ref in self._iter_shown(qn('w:endnoteReference'))]

    @property
    def shown_hyperlinks(self):
        """
        The ``<w:hyperlink>`` elements of this paragraph, also those in
        another element, such as a content control.
        """
        return list(self._iter_shown(_HYPERLINK))

    @property
    def shown_sdts(self):
        """
        The ``<w:sdt>`` elements of this paragraph, also those in another
        element, such as a hyperlink. One in another ``<w:sdt>`` belongs to
        that one, so it is not included.
        """
        return [
            sdt for sdt in self._iter_shown(_SDT)
            if next(sdt.iterancestors(_SDT, _P)) is self]

    def _iter_shown(self, tag):
        """
        Generate the *tag* elements of this paragraph in document order.
        Tracked changes are read as accepted: an element in ``<w:ins>`` or
        ``<w:moveTo>`` is included, one in ``<w:del>`` or ``<w:moveFrom>``
        is not. An element in a text box of this paragraph is not included:
        it belongs to the text box.
        """
        for el in self.iter(tag):
            # a text box can hold a content control that is in no paragraph
            if next(el.iterancestors(_P, _TXBXCONTENT)) is not self:
                continue
            if not any(ancestor.tag in DELETED for ancestor in el.iterancestors()):
                yield el

    @property
    def is_deleted(self):
        """
        Whether a tracked change deletes the mark of this paragraph, or moves
        it away. Any text that is left joins the next paragraph.
        """
        rPr = self.pPr.find(qn('w:rPr')) if self.pPr is not None else None
        return rPr is not None and any(
            rPr.find(tag) is not None for tag in DELETED)

    def lvl_from_para_props(self, numbering_el, styles_cache=None):
        """
        Returns ``<w:lvl>`` numbering level paragraph formatting for the current paragraph using
        numbering linked via the direct paragraph formatting. The numbering needs
        *styles_cache* for a list that links to a numbering style, and for the numId or
        the ilvl that the ``w:numPr`` of the paragraph does not give.
        """
        numbering_el.use_styles(styles_cache)
        return numbering_el.get_lvl_from_props(self)

    def lvl_from_style_props(self, numbering_el, styles_cache):
        """
        Returns ``<w:lvl>`` numbering level paragraph formatting for the current paragraph using
        numbering linked via the paragraph style formatting.
        """
        return numbering_el.get_lvl_from_props(self, styles_cache)

    def number(self, numbering_el, styles_cache):
        """
        Returns numbering part of the paragraph if any, else returns None.
        """
        return numbering_el.get_num_for_p(self, styles_cache)

    def set_sectPr(self, sectPr):
        """
        Unconditionally replace or add *sectPr* as a grandchild in the
        correct sequence.
        """
        pPr = self.get_or_add_pPr()
        pPr._remove_sectPr()
        pPr._insert_sectPr(sectPr)

    def set_li_lvl(self, numbering_el, styles_el, prev_el, ilvl):
        """
        Sets list indentation level for this paragraph.
        """
        numbering_el.set_li_lvl(self, styles_el, prev_el, ilvl)

    @property
    def style(self):
        """
        String contained in w:val attribute of ./w:pPr/w:pStyle grandchild,
        or |None| if not present.
        """
        pPr = self.pPr
        if pPr is None:
            return None
        return pPr.style

    @style.setter
    def style(self, style):
        pPr = self.get_or_add_pPr()
        pPr.style = style

    def iter_r_and_hyperlinks(self, return_hyperlinks=False):
        """
        Override xmlchemy generated list of runs to include runs from
        hyperlinks and content controls.
        If the argument `return_hyperlinks` is `True` then the hyperlinks
        will be yielded as `CT_Hyperlink`.
        Tracked changes are read as accepted: runs inside ``<w:ins>`` and
        ``<w:moveTo>`` are included, runs inside ``<w:del>`` and
        ``<w:moveFrom>`` are not.
        A complex field is read as its result: a run or a hyperlink that shows
        nothing outside the hidden part of a field is not yielded.
        """
        for elem in list(iter_runs(self, return_hyperlinks)):
            if elem.tag == _R:
                is_shown = self._shows(elem)
            else:
                runs = list(iter_runs(elem))
                is_shown = not runs or any(map(self._shows, runs))
            if is_shown:
                yield elem

    @property
    def has_fields(self):
        """
        Whether this paragraph has a mark of a complex field.
        """
        return next(self.iter(_FLDCHAR), None) is not None

    def flatten_fields(self):
        """
        Replace each complex field of this paragraph with its result: remove
        its ``<w:fldChar>`` elements and its hidden part. An edit that can
        part the ``<w:fldChar>`` elements of a field calls this first. A field
        that goes on in another paragraph stays, because its other marks are
        there.
        """
        remove_within(self, [
            part for field in self._whole_fields() for part in field.parts])

    @property
    def all_runs(self):
        """
        The runs of this paragraph, also those with only a part of a field.
        """
        return list(iter_runs(self))

    def replace_ranges(self, ranges, force=False):
        """
        Replace the text of each ``(start, end, new_text)`` in *ranges*, which
        are in order and do not overlap. Every edit that replaces or removes
        text of the paragraph is done here. Only the characters that differ
        change, so the formatting, the pictures and the fields around them
        stay. A run, a wrapper or a field goes with the last of its text. A
        range with only a part of the text of a symbol is left out. Raise
        |ValueError| if the text of a content control that shows data from
        elsewhere changes, or remove that link if *force* is true.
        """
        contents = [(r, list(r.iter_text())) for r in self.all_runs]
        in_symbols = self.positions_in_symbols
        ranges = [
            (start, end, new_text) for start, end, new_text in ranges
            if start not in in_symbols and end not in in_symbols]
        changes = changed_characters(
            [item for _, content in contents for item in content], ranges,
            self.field_states)
        shown = self.shown_fields()
        positions = sorted(changes)
        starts = [start for start, _, _ in ranges]
        changed = []
        touched = []
        end = 0
        for r, content in contents:
            start, end = end, end + sum(len(t) for _, t in content)
            if start == end:
                # a run without text goes with the text around it
                before = bisect_right(starts, start) - 1
                if before >= 0 and (
                        ranges[before][0] < start < ranges[before][1]):
                    touched.append(r)
                continue
            first = bisect_left(positions, start)
            if first < len(positions) and positions[first] < end:
                changed.append((r, content, start))
                touched.append(r)
        for r, _, _ in changed:
            unlink_controls(linked_controls(r), force)
        for r, content, start in changed:
            r.replace_characters(content, changes, start)
        self.remove_emptied_fields(shown, touched)
        for r in touched:
            self.remove_if_empty(r)

    def run_to_insert(self, position):
        """
        Return ``(run, offset, is_in_field)`` for an insert at *position* in
        the text, or |None| if there is no run. Text between two runs goes to the first
        one, but outside a field if one of them is. Text at the start goes to
        the first run with text, after the mark of a note or a picture.
        """
        states = self.field_states
        depth = end = 0
        first = target = None
        for r in self.all_runs:
            start = end
            if start > position:
                break
            is_outside = start == position and not depth
            for child, text in r.iter_text():
                child_start, end = end, end + len(text)
                depth = _depth(states, child)
                is_outside |= (
                    child_start <= position <= end and not depth)
            if position == 0 and end == 0 and r.find(_FLDCHAR) is None:
                first = first or (r, 0, False)
            elif end >= position:
                target = r, position - start, not is_outside
                if end > position or is_outside:
                    break
        return target or first

    @property
    def positions_in_symbols(self):
        """
        The positions inside the text of a symbol, which is ``\\uXXXX`` if
        its character is not known. An edit cannot change a part of it.
        """
        positions = set()
        if next(self.iter(_SYM), None) is None:
            return positions
        end = 0
        for r in self.all_runs:
            for child, text in r.iter_text():
                start, end = end, end + len(text)
                if child.tag == _SYM:
                    positions.update(range(start + 1, end))
        return positions

    def allow_edit_at(self, positions, force):
        """
        Raise |ValueError| if one of the *positions* is inside a symbol whose
        character is not known, or replace those symbols with their text if
        *force* is true.
        """
        inside = sorted(self.positions_in_symbols.intersection(positions))
        allow_edit(
            force, inside, 'the edit is inside a symbol, at %s' % inside,
            self.flatten_symbols)

    def flatten_symbols(self):
        """
        Replace each symbol whose character is not known with its text.
        """
        unknown = [
            (r, child, text) for r in self.all_runs
            for child, text in r.iter_text()
            if child.tag == _SYM and len(text) > 1]
        for r, child, text in unknown:
            r.replace_child(child, text)

    def run_to_split(self, position):
        """
        Return ``(run, offset, is_in_field)`` for a split at *position* in the
        text. Content without text stays with the text before it, and a field
        with its result.
        """
        states = self.field_states
        depth = end = 0
        for r in self.all_runs:
            start = end
            for child, text in r.iter_text():
                end += len(text)
                depth_after = _depth(states, child)
                starts_field = not depth and depth_after
                if end > position or end == position and starts_field:
                    return r, position - start, depth > 0
                depth = depth_after
        raise ValueError('no text after position %d' % position)

    @property
    def has_linked_controls(self):
        """
        True if a content control in or around this paragraph shows data from
        elsewhere.
        """
        return bool(self.xpath(
            '(.//w:sdt | ancestor::w:sdt)'
            '/w:sdtPr/*[local-name()="dataBinding"]'))

    def linked_controls_cut_at(self, position):
        """
        The content controls that show data from elsewhere and that a split at
        *position* in the text would cut.
        """
        r, offset, _ = self.run_to_split(position)
        return [
            sdt for sdt in linked_controls(r)
            if offset or sdt not in self.iterdescendants() or any(
                run.text for run in takewhile(
                    lambda run: run is not r, iter_runs(sdt)))]

    def split_before(self, r):
        """
        Move the run *r* and all the content after it to a new ``<w:p>``
        with the same properties, and return it. It is not in the document
        yet. The content is moved and not copied, so each element stays in
        one of the paragraphs. Only an element with content on both sides is
        in both, such as a hyperlink. A section break moves too, because it
        ends the last paragraph of its section.
        """
        first = r
        while True:
            previous = first.getprevious()
            if previous is not None and previous.tag in _RANGE_STARTS:
                first = previous
            elif ((previous is None or previous.tag in _PROPERTIES)
                    and first.getparent() is not self):
                first = first.getparent()
            else:
                break
        parent = first.getparent()
        moved = [first] + list(first.itersiblings())
        unlink_controls(linked_controls(first), force=True)
        while True:
            second = _second_part_of(parent)
            second.extend(moved)
            if parent is self:
                break
            moved = [second] + list(parent.itersiblings())
            parent = parent.getparent()
        if self.pPr is not None:
            self.pPr._remove_sectPr()
            # a tracked change of the mark is about the mark of the last part
            rPr = self.pPr.find(_RPR)
            for mark in list(rPr) if rPr is not None else ():
                if mark.tag in _MARK_CHANGES:
                    rPr.remove(mark)
        return second

    def remove_if_empty(self, r):
        """
        Remove the run *r* if it shows nothing, with each hyperlink, tracked
        insertion and smart tag that has no other run. The other elements in
        them stay, such as the end of a bookmark.
        """
        if not r.is_empty:
            return
        wrapper = r.getparent()
        wrapper.remove(r)
        while wrapper.tag in _WRAPPERS and next(wrapper.iter(_R), None) is None:
            parent = wrapper.getparent()
            for child in list(wrapper):
                if child.tag not in _PROPERTIES:
                    wrapper.addprevious(child)
            parent.remove(wrapper)
            wrapper = parent

    def shown_fields(self):
        """
        The first mark of each whole field of this paragraph that shows
        something. An edit gets them before it removes text, for
        ``remove_emptied_fields``.
        """
        return {
            field.parts[0] for field in self._whole_fields()
            if not field.is_empty}

    def remove_emptied_fields(self, shown, keep=()):
        """
        Remove each complex field that has its first mark in *shown*, but
        shows nothing any more. Otherwise the text removed from the result
        would come back when the field is updated. A field that never showed
        anything, such as a check box of a form, stays. An empty run in *keep*
        stays too.
        """
        if not shown:
            return
        removed = [
            part for field in self._whole_fields()
            if field.is_empty and field.parts[0] in shown
            for part in field.parts]
        if not removed:
            return
        runs = {part.getparent() for part in removed}.difference(keep)
        remove_within(self, removed)
        remove_within(self, [run for run in runs if run.is_empty])

    def _whole_fields(self):
        """
        Generate a |_Field| for each complex field that starts and ends in
        this paragraph. A field in the hidden part of another is a part of
        that one.
        """
        if not self.has_fields:
            return
        fields = []  # the open fields, innermost last
        states = self.field_states
        for run in self.all_runs:
            for child in run:
                type_ = _mark_type(child)
                is_hidden = states[child][0]
                if type_ == 'begin':
                    fields.append(_Field())
                if fields and (type_ or is_hidden):
                    fields[-1].parts.append(child)
                if type_ == 'separate' and fields:
                    fields[-1].in_code = False
                elif type_ == 'end' and fields:
                    field = fields.pop()
                    if is_hidden:
                        fields[-1].parts.extend(field.parts)
                    else:
                        yield field
                elif not type_ and not is_hidden:
                    for field in fields:
                        field.is_empty &= shows_nothing(child)


def _second_part_of(element):
    """
    Return a new element with the attributes and the properties of *element*,
    without the ids that no two elements can share.
    """
    second = element.makeelement(element.tag, {
        name: value for name, value in element.attrib.items()
        if not name.startswith(_W14)}, element.nsmap)
    for child in element:
        if child.tag in _PROPERTIES:
            second.append(deepcopy(child))
    for id_ in second.findall('%s/%s' % (qn('w:sdtPr'), qn('w:id'))):
        id_.getparent().remove(id_)
    return second


def _mark_type(child):
    """
    Return "begin", "separate" or "end" for such a mark of a complex field.
    """
    return child.get(_FLDCHARTYPE) if child.tag == _FLDCHAR else None


def _depth(states, element):
    """
    Return how many fields are open after *element*, which *states* of
    ``CT_P.field_states`` says.
    """
    return states[element][1] if states else 0


class _Field(object):
    """
    What ``CT_P._whole_fields`` knows of a complex field: its marks and its
    hidden part, and whether it shows nothing.
    """
    def __init__(self):
        self.in_code = True
        self.is_empty = True
        self.parts = []
