# encoding: utf-8

"""
Custom element classes related to paragraphs (CT_P).
"""
from bisect import bisect_left, bisect_right
from copy import deepcopy
from itertools import count, takewhile

from .run import (
    changed_characters, shows_content, shows_nothing, surrounded_hyphens)
from ..ns import qn
from ..shape import picture_properties
from ..shared import (
    DELETED, allow_edit, iter_runs, linked_controls, unlink_controls)
from ..xmlchemy import (
    BaseOxmlElement, OxmlElement, ZeroOrMore, ZeroOrOne, remove_within
)


#: Content in these elements was added or moved here in a tracked change.
_INSERTED = (qn('w:ins'), qn('w:moveTo'))
#: The elements around runs that are of no use without them. A content
#: control is not one of them: it stays as a place to fill in.
_WRAPPERS = _INSERTED + tuple(qn(tag) for tag in (
    'w:hyperlink', 'w:smartTag', 'w:dir', 'w:bdo', 'w:customXml'))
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
#: The elements that a field cannot start or end outside of.
_STORIES = tuple(qn(tag) for tag in (
    'w:txbxContent', 'w:footnote', 'w:endnote'))
_BLIP = qn('a:blip')
_DRAWING = qn('w:drawing')
_PICT = qn('w:pict')
_OBJECT = qn('w:object')
_GRAPHIC_DATA = qn('a:graphicData')
_IMAGEDATA = '{urn:schemas-microsoft-com:vml}imagedata'
#: The fill of a VML shape: a picture if its type is "frame" or "tile".
_FILL = '{urn:schemas-microsoft-com:vml}fill'
_ALTERNATE = (
    '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
    'AlternateContent')
_SDT = qn('w:sdt')
_SYM = qn('w:sym')
_BREAKS = (qn('w:br'), qn('w:cr'))
_FLDCHAR = qn('w:fldChar')
_FLDCHARTYPE = qn('w:fldCharType')
_FLDSIMPLE = qn('w:fldSimple')
_INSTRTEXT = qn('w:instrText')
#: Why an edit of the result of a field is an error.
IN_FIELD = (
    'the edit is inside a field, so Word would undo it or the field would be '
    'cut: use flatten_fields() of the document, or force=True if the method '
    'has it')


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
        paragraph: a dict of ``(is_hidden, fields, is_updated)`` by element.
        *fields* has the numbers of the fields that are open after the element,
        outermost first. *is_updated* says that Word would undo a change of the
        text there, in any of them: see ``CT_FldChar.keeps_result``. The part
        of a field from ``begin`` to ``separate``, or to ``end`` when it has no
        ``separate``, is hidden, but not the properties of its runs, because a
        run can have shown text too. The dict is empty if there are no fields.
        A field can start outside another element, such as a hyperlink, and end
        in it. The end of a field that starts in an earlier paragraph does not
        count.
        """
        states = self._field_states
        if states is None:
            states = self._field_states = {}
            fields = []  # the open fields, innermost last
            numbers = count()
            state = (False, (), False)
            for r in self.all_runs if self.has_fields else ():
                for child in r:
                    type_ = _mark_type(child)
                    if type_ == 'begin':
                        fields.append(_OpenField(child, next(numbers)))
                    elif type_ == 'separate' and fields:
                        fields[-1].start_result()
                    elif type_ == 'end' and fields:
                        fields.pop()
                    elif child.tag == _INSTRTEXT and fields:
                        fields[-1].code += child.text or ''
                    if type_:
                        state = (
                            any(field.in_code for field in fields),
                            tuple(field.number for field in fields),
                            any(field.is_updated for field in fields))
                    states[child] = (
                        (False,) + state[1:] if child.tag == _RPR else state)
                states[r] = state
        return states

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

    def iter_pictures(self):
        """
        Generate ``(embed, link, properties)`` for each picture in the runs of
        this paragraph: the relationship ids of the picture in the document
        and of the file it is linked to, each or |None|, and the object with
        its ``descr``. A picture in a text box belongs to a paragraph there.
        ``<mc:AlternateContent>`` has the same content in different forms:
        the first with a picture counts.

        Raise ``NotImplementedError`` for a chart or a diagram, which is not
        stored as a picture.
        """
        for r in self.iter_r_and_hyperlinks():
            for child in r.iterchildren(
                    _DRAWING, _PICT, _OBJECT, _ALTERNATE):
                if self.field_states and self.field_states[child][0]:
                    continue  # in the hidden part of a field
                forms = child if child.tag == _ALTERNATE else [child]
                for form in forms:
                    pictures = list(self._pictures_in(form))
                    if pictures:
                        yield from pictures
                        break

    def _pictures_in(self, element):
        for el in element.iter(
                _BLIP, _IMAGEDATA, _FILL, _GRAPHIC_DATA):
            if next(el.iterancestors(_P)) is not self:
                continue
            if el.tag == _GRAPHIC_DATA:
                if el.get('uri', '').endswith((
                        '/chart', '/chartex', '/diagram')):
                    raise NotImplementedError(
                        'a chart or a diagram cannot be read as a picture')
            elif el.tag == _BLIP:
                yield el.embed, el.link, picture_properties(el)
            elif el.tag == _IMAGEDATA or el.get('type') in ('frame', 'tile'):
                yield (el.get(qn('r:id')), el.get(qn('r:href')),
                       picture_properties(el))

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
        A run with only a part of a complex field has no text.
        """
        # a list, because the caller can change the paragraph
        return iter(list(iter_runs(self, return_hyperlinks)))

    @property
    def has_fields(self):
        """
        Whether this paragraph has a mark of a complex field.
        """
        return next(self.iter(_FLDCHAR), None) is not None

    @property
    def can_reject(self):
        """
        Whether this paragraph has something in it that can make an edit raise
        for a part of the text only.
        """
        return next(self.iter(_FLDCHAR, _FLDSIMPLE, _SDT), None) is not None

    def expand_simple_fields(self):
        """
        Write each ``<w:fldSimple>`` of this paragraph as a complex field,
        which is the same field in a longer form (17.16.18 and 17.16.19). An
        edit calls this first, so that it knows only one kind of field.
        """
        for field in list(self.iter(_FLDSIMPLE)):
            if any(ancestor.tag in DELETED or ancestor.tag == _TXBXCONTENT
                    for ancestor in takewhile(
                        lambda e: e is not self, field.iterancestors())):
                continue
            result = next(iter_runs(field), None)
            rPr = result.rPr if result is not None else None

            def mark(tag, **attrs):
                r = OxmlElement('w:r')
                if rPr is not None:
                    r.append(deepcopy(rPr))
                r.append(OxmlElement(tag, attrs={
                    qn('w:' + name): value for name, value in attrs.items()}))
                field.addprevious(r)
                return r[-1]

            begin = mark('w:fldChar', fldCharType='begin', **{
                name: field.get(qn('w:' + name))
                for name in ('fldLock', 'dirty')
                if field.get(qn('w:' + name)) is not None})
            instrText = mark('w:instrText')
            instrText.text = field.get(qn('w:instr'))
            instrText.set(qn('xml:space'), 'preserve')
            mark('w:fldChar', fldCharType='separate')
            for child in list(field):
                if child.tag == qn('w:fldData'):
                    begin.append(child)
                else:
                    field.addprevious(child)
            mark('w:fldChar', fldCharType='end')
            field.getparent().remove(field)

    def flatten_fields(self):
        """
        Replace each complex field of this paragraph with its result: remove
        its ``<w:fldChar>`` elements and its hidden part, and the runs that
        have nothing else. A field that goes on in another paragraph stays,
        because its other marks are there: see ``flatten_fields`` of the
        document.
        """
        self.expand_simple_fields()
        self.remove_field_parts([
            part for field in self._whole_fields() for part in field.parts])

    def remove_field_parts(self, parts):
        """
        Remove the *parts* of fields, and the runs that have nothing else.
        """
        runs = dict.fromkeys(part.getparent() for part in parts)
        remove_within(self, parts)
        for r in runs:
            self.remove_if_empty(r)

    @property
    def all_runs(self):
        """
        The runs of this paragraph, also those with only a part of a field.
        """
        return list(iter_runs(self))

    def allow_ranges(self, ranges, force):
        """
        Raise |ValueError| if Word would undo a change that ``replace_ranges``
        makes for *ranges*, or make it possible if *force* is true: the text
        is in a field, or in a content control that shows data from elsewhere.
        Return the *ranges* it replaces, the contents of the runs and the
        characters that change.
        """
        self.expand_simple_fields()
        ranges, contents, changes, cuts_field = self._changes_for(ranges)
        if cuts_field or self.is_field_cut(contents, changes):
            allow_edit(force, True, IN_FIELD, self.flatten_fields)
            ranges, contents, changes, _ = self._changes_for(ranges)
        for r, content, start in _changed_runs(contents, changes):
            unlink_controls(linked_controls(r), force)
        return ranges, contents, changes

    def _changes_for(self, ranges):
        contents = [(r, list(r.iter_text())) for r in self.all_runs]
        in_symbols = self.positions_in_symbols
        ranges = [
            (start, end, new_text) for start, end, new_text in ranges
            if start not in in_symbols and end not in in_symbols]
        changes, cuts_field = changed_characters(
            [item for _, content in contents for item in content], ranges,
            self.field_states)
        return ranges, contents, changes, cuts_field

    def is_field_cut(self, contents, changes):
        """
        Whether *changes* are to a part of the result of a field that Word
        updates, which would undo them. A field that loses all its text
        goes as a whole, so that is no such change, unless it still shows
        something, such as a picture, or goes on in another paragraph.
        """
        states = self.field_states
        if not states:
            return False
        # the positions of the text of each outer one of these fields, and
        # None for what else it shows
        fields = []
        end = 0
        is_updated = False
        for child, text in (item for _, content in contents for item in content):
            start, end = end, end + len(text)
            before, is_updated = is_updated, states[child][2]
            if is_updated and not before:
                fields.append([])
            if is_updated:
                fields[-1].extend(range(start, end))
                if not text and shows_content(child) and not states[child][0]:
                    fields[-1].append(None)
        if is_updated:
            fields[-1].append(None)
        return any(
            any(position in changes for position in field)
            and any(changes.get(position, True) for position in field)
            for field in fields)

    def changes_in_run(self, r, text):
        """
        Return the new text for the position of each character of the run *r*
        that changes when it gets *text*. Raise |ValueError| if that changes a
        part of the result of a field that Word updates, or cuts a field. This
        is for an edit that has no *force*.
        """
        contents = [(run, list(run.iter_text())) for run in self.all_runs]
        start = sum(
            len(run.text) for run in takewhile(
                lambda run: run is not r, self.all_runs))
        changes, cuts_field = changed_characters(
            [item for _, content in contents for item in content],
            [(start, start + len(r.text), text)], self.field_states)
        if cuts_field or self.is_field_cut(contents, changes):
            raise ValueError(IN_FIELD)
        return {
            position - start: new_text
            for position, new_text in changes.items()}

    def check_can_add(self, r, child=None):
        """
        Raise |ValueError| if the run *r* cannot get new content before its
        *child*, or at its end if that is |None|: a field that Word updates
        and that shows something is there. A field that shows nothing can get
        its result, and one without an end can still be in the making.
        """
        if not self.is_in_field(r):
            return
        for field in self._outer_fields():
            if child is None:
                before = r if r in field.runs else None
            else:
                before = dict(zip(field.children[1:], field.children)).get(
                    child)
            if field.is_whole and before is not None:
                is_hidden, _, is_updated = self.field_states[before]
                if is_updated and (
                        field.shown or child is None and is_hidden):
                    raise ValueError(IN_FIELD)

    def clear_runs(self, runs):
        """
        Remove the content of *runs*, but not their formatting. A field goes
        if it loses all that it shows, unless it is inside another field.
        Raise |ValueError| if the runs have another part of a field, other
        than text that Word keeps.
        """
        cleared = {
            child for r in runs for child in r if child.tag != _RPR}
        removed = set(cleared)
        if any(self.is_in_field(r) for r in runs):
            marks = {child for child in cleared if _mark_type(child)}
            for field in self._outer_fields():
                marks.difference_update(field.children)
                lost = [
                    child for child in field.children
                    if child in cleared and not shows_nothing(child)]
                if field.is_whole and cleared.issuperset(
                        field.shown or field.children):
                    removed.update(field.children)
                elif any(_mark_type(child) or self.field_states[child][2]
                        for child in lost):
                    raise ValueError(IN_FIELD)
            if marks:
                raise ValueError(IN_FIELD)
        emptied = {child.getparent() for child in removed}.difference(runs)
        remove_within(self, removed)
        for r in emptied:
            self.remove_if_empty(r)

    def is_in_field(self, r):
        """
        Whether the run *r* has a mark of a field or is in one. A run that is
        not read, such as a deleted one, is not.
        """
        states = self.field_states
        return r in states and (
            bool(states[r][1]) or r.find(_FLDCHAR) is not None)

    def _outer_fields(self):
        """
        Generate an |_OuterField| for each complex field that starts in this
        paragraph and is not in another one.
        """
        states = self.field_states
        field = None
        for r in self.all_runs if states else ():
            for child in r:
                is_hidden, open_fields, _ = states[child]
                if field is None and open_fields:
                    field = _OuterField()
                if field is not None:
                    if child.tag != _RPR:
                        field.children.append(child)
                    if not is_hidden and shows_content(child):
                        field.shown.append(child)
                    if not open_fields:
                        field.is_whole = True
                        yield field
                        field = None
            if field is not None:
                field.runs.add(r)
        if field is not None:
            yield field

    @property
    def line_breaks(self):
        """
        The positions of the line breaks in the text. A page break and a
        column break are not line breaks.
        """
        positions = []
        end = 0
        for r in self.all_runs:
            for child, text in r.iter_text():
                if text and child.tag in _BREAKS and child.type not in (
                        'page', 'column'):
                    positions.append(end)
                end += len(text)
        return positions

    def replace_ranges(self, ranges, force=False):
        """
        Replace the text of each ``(start, end, new_text)`` in *ranges*, which
        are in order and do not overlap. Every edit that replaces or removes
        text of the paragraph is done here. Only the characters that differ
        change, so the formatting, the pictures and the fields around them
        stay. A run, a wrapper or a field goes with the last of its text. A
        range with only a part of the text of a symbol is left out. See
        ``allow_ranges`` for *force*.
        """
        ranges, contents, changes = self.allow_ranges(ranges, force)
        shown = self.shown_fields()
        starts = [start for start, _, _ in ranges]
        changed = list(_changed_runs(contents, changes))
        touched = [r for r, _, _ in changed]
        end = 0
        for r, content in contents:
            start, end = end, end + sum(len(t) for _, t in content)
            if start == end:
                # a run without text goes with the text around it
                before = bisect_right(starts, start) - 1
                if before >= 0 and (
                        ranges[before][0] < start < ranges[before][1]):
                    touched.append(r)
        remove_within(self, surrounded_hyphens(
            [item for _, content in contents for item in content], ranges,
            changes))
        for r, content, start in changed:
            r.replace_characters(content, changes, start)
        self.remove_emptied_fields(shown, touched)
        for r in touched:
            self.remove_if_empty(r)

    def run_to_insert(self, position):
        """
        Return ``(run, offset, is_updated)`` for an insert at *position* in
        the text, or |None| if there is no run. *is_updated* says that Word
        would undo it. Text between two runs goes to the first one, but
        outside a field if one of them is, or else in a field that keeps its
        text. Text at the start goes to the first run with text, after the
        mark of a note or a picture.
        """
        states = self.field_states
        fields = ()
        end = 0
        is_updated = False
        first = target = None
        for r in self.all_runs:
            start = end
            if start > position:
                break
            is_outside = start == position and not fields
            is_kept = start == position and not is_updated
            for child, text in r.iter_text():
                child_start, end = end, end + len(text)
                _, fields, is_updated = states.get(child, (False, (), False))
                if child_start <= position <= end:
                    is_outside |= not fields
                    is_kept |= not is_updated
            if position == 0 and end == 0 and r.find(_FLDCHAR) is None:
                first = first or (r, 0, False)
            elif end >= position:
                if target is None or is_outside or target[2]:
                    target = r, position - start, not is_kept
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

    def add_run_after_controls(self, r, offset):
        """
        If no text follows *offset* of the run *r* in the content controls
        around it that show data from elsewhere, add a run with the same
        formatting after them and return it. Otherwise return |None|, also if
        a field goes on after them.
        """
        controls = linked_controls(r)
        if not controls or controls[-1] not in self.iterdescendants():
            return None
        runs = list(iter_runs(controls[-1]))
        if offset < len(r.text) or any(
                run.text for run in runs[runs.index(r) + 1:]):
            return None
        marks = [child for run in runs for child in run if _mark_type(child)]
        if len(_marks_of_whole_fields(marks)) < len(marks):
            return None
        new_r = OxmlElement('w:r')
        if r.rPr is not None and not any(
                sdt.shows_placeholder for sdt in r.iterancestors(_SDT)):
            new_r.append(deepcopy(r.rPr))
            remove_within(new_r, new_r.rPr.findall(qn('w:rPrChange')))
        controls[-1].addnext(new_r)
        return new_r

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
                        field.is_empty &= not shows_content(child)


def flatten_fields(element):
    """
    Replace each field in *element* with its result, also a field that goes
    on in another paragraph. A field cannot cross the edge of a text box or a
    note, so each has its own fields. A mark without the others of its field
    stays, and does not hide what comes after it.
    """
    if next(element.iter(_FLDCHAR, _FLDSIMPLE), None) is None:
        return
    stories = {}  # (paragraph, child) by the text box or note
    for p in element.iter(_P):
        p.expand_simple_fields()
        stories.setdefault(next(p.iterancestors(_STORIES), element), []).extend(
            (p, child) for r in p.all_runs for child in r
            if child.tag != _RPR)
    parts_of = {}  # the parts to remove, by paragraph
    for content in stories.values():
        whole = _marks_of_whole_fields(child for _, child in content)
        in_code = []  # of each open field, innermost last
        for p, child in content:
            type_ = _mark_type(child) if child in whole else None
            if type_ == 'begin':
                in_code.append(True)
            elif type_ == 'separate':
                in_code[-1] = False
            elif type_ == 'end':
                in_code.pop()
            if type_ or True in in_code:
                parts_of.setdefault(p, []).append(child)
    for p, parts in parts_of.items():
        p.remove_field_parts(parts)


def clear_runs(element):
    """
    Remove the content of all the runs in *element*, but not their formatting.
    Raise |ValueError| if a field is only partly in it.
    """
    p = next(element.iterancestors(_P, _TXBXCONTENT), None)
    if p is not None and p.tag == _P:
        p.expand_simple_fields()
        p.clear_runs(list(iter_runs(element)))
        return
    runs = []
    for p in element.iter(_P):
        p.expand_simple_fields()
        runs.extend(p.all_runs)
    marks = [child for r in runs for child in r if _mark_type(child)]
    if len(_marks_of_whole_fields(marks)) < len(marks):
        raise ValueError(IN_FIELD)
    for r in runs:
        remove_within(r, [child for child in r if child.tag != _RPR])


def _marks_of_whole_fields(children):
    """
    Return those of *children* that are a mark of a field with both its begin
    and its end in them.
    """
    whole = set()
    fields = []  # the marks of the open fields, innermost last
    for child in children:
        type_ = _mark_type(child)
        if type_ == 'begin':
            fields.append([child])
        elif type_ and fields:
            fields[-1].append(child)
            if type_ == 'end':
                whole.update(fields.pop())
    return whole


def _changed_runs(contents, changes):
    """
    Generate ``(run, content, start)`` for each run of *contents* that has a
    character in *changes*. *start* is the position of its first character.
    """
    positions = sorted(changes)
    end = 0
    for r, content in contents:
        start, end = end, end + sum(len(text) for _, text in content)
        first = bisect_left(positions, start)
        if first < len(positions) and positions[first] < end:
            yield r, content, start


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
    return len(states[element][1]) if states else 0


class _OpenField(object):
    """
    What ``CT_P.field_states`` knows of a complex field that has not ended: its
    *begin* mark, its *number* in the paragraph, its *code*, whether that goes
    on, and whether Word would undo a change of the text that comes now.
    """
    def __init__(self, begin, number):
        self.begin = begin
        self.number = number
        self.code = ''
        self.in_code = True
        self.is_updated = True

    def start_result(self):
        self.in_code = False
        self.is_updated = not self.begin.keeps_result(self.code)


class _Field(object):
    """
    What ``CT_P._whole_fields`` knows of a complex field: its marks and its
    hidden part, and whether it shows nothing.
    """
    def __init__(self):
        self.in_code = True
        self.is_empty = True
        self.parts = []


class _OuterField(object):
    """
    What ``CT_P._outer_fields`` knows of a complex field: its *children* of
    runs, those of them that are *shown*, the *runs* with their end in it, and
    whether its end is in the paragraph.
    """
    def __init__(self):
        self.children = []
        self.shown = []
        self.runs = set()
        self.is_whole = False
