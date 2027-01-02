# encoding: utf-8

"""
Custom element classes related to paragraphs (CT_P).
"""
from bisect import bisect_left, bisect_right

from .run import changed_characters, surrounded_hyphens
from ..ns import qn
from ..sdts import CT_SdtBase
from ..xmlchemy import (
    BaseOxmlElement, OxmlElement, ZeroOrMore, ZeroOrOne, remove_within
)


#: Content in these elements is not there when the tracked changes are
#: accepted.
_DELETED = (qn('w:del'), qn('w:moveFrom'))
_INSERTED = (qn('w:ins'), qn('w:moveTo'))
_CONTAINERS = (qn('w:sdt'), qn('w:sdtContent'), qn('w:smartTag'))
_R = qn('w:r')
_HYPERLINK = qn('w:hyperlink')
_SYM = qn('w:sym')
_FLDCHAR = qn('w:fldChar')
_FLDCHARTYPE = qn('w:fldCharType')


class CT_P(BaseOxmlElement):
    """
    ``<w:p>`` element, containing the properties, text for a paragraph and content controls.
    """
    sdt = ZeroOrMore('w:sdt', CT_SdtBase)
    bookmarkStart = ZeroOrMore('w:bookmarkStart', successors=('w:pPr', 'w:r',))
    pPr = ZeroOrOne('w:pPr', successors=('w:bookmarkEnd',))
    r = ZeroOrMore('w:r', successors=('w:bookmarkEnd',))
    bookmarkEnd = ZeroOrMore('w:bookmarkEnd')
    hyperlink = ZeroOrMore('w:hyperlink')

    #: The cached text of the runs, or None (see ``Paragraph.run_text``).
    _run_text = None
    #: The cached hidden children of each run that has some, or None (see
    #: ``iter_r_and_hyperlinks``).
    _hidden_by_run = None
    #: The cached paragraph style object and the count of the changes of
    #: its w:styles when it was read, or None (see Paragraph.style).
    _style = None

    def _invalidate_caches(self):
        self._run_text = None
        self._hidden_by_run = None
        self._style = None

    def hidden_children_of(self, r):
        """
        Return the children of the run *r* of this paragraph that are in the
        hidden part of a complex field.
        """
        hidden_by_run = self._hidden_by_run
        if hidden_by_run is None:
            if not self.has_fields:
                hidden_by_run = self._hidden_by_run = {}
            else:
                for _ in self.iter_r_and_hyperlinks():
                    pass
                hidden_by_run = self._hidden_by_run or {}
        return hidden_by_run.get(r, ())

    def _insert_pPr(self, pPr):
        self.insert(0, pPr)
        return pPr

    def add_hyperlink(self, text, reference):
        """
        Return a new ``<w:hyperlink>`` element inserted at the end of this
        paragraph. The `reference` can be a valid URL or an bookmark name.

        If the `reference` is a URL than a relationship element is created in
        the relationship part of the document, and the id of this relationship
        is stored in `relationship_id` attribute of the ``<w:hyperlink>``.

        If the `reference` is an bookmark name then that value is stored in
        `anchor` attribute of the ``<w:hyperlink>``.
        """
        new_h = self._add_hyperlink()
        r = new_h._add_r()
        r.text = text
        r.style = 'Hyperlink'
        if reference.startswith('rId'):
            # reference is an relationship id of a URL,
            # so it's stored in a `relationship_id`
            new_h.relationship_id = reference
        else:
            new_h.anchor = reference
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
        Return all footnote reference ids (``<w:footnoteReference>``) form the paragraph,
        or |None| if not present.
        """
        return [ref.id for ref in self._iter_shown(qn('w:footnoteReference'))]

    @property
    def endnote_reference_ids(self):
        """
        Return all endnote reference ids (``<w:endnoteReference>``) from the paragraph,
        or |None| if not present.
        """
        return [ref.id for ref in self._iter_shown(qn('w:endnoteReference'))]

    def _iter_shown(self, tag):
        """
        Generate the *tag* elements of this paragraph in document order.
        Tracked changes are read as accepted: an element in ``<w:ins>`` or
        ``<w:moveTo>`` is included, one in ``<w:del>`` or ``<w:moveFrom>``
        is not. An element in a text box of this paragraph is not included:
        it is an element of the paragraph in the text box.
        """
        for el in self.iter(tag):
            if next(el.iterancestors(qn('w:p'))) is not self:
                continue
            if not any(ancestor.tag in _DELETED for ancestor in el.iterancestors()):
                yield el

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
        A complex field is read as its result. Reading changes nothing: the
        paragraph caches the children of each run that are in the hidden part
        of a field, and the text of the run leaves them out. A run with nothing outside a hidden part and its
        ``<w:fldChar>`` elements is not yielded.
        """
        hidden_by_run = {}
        for elem, hidden, visible in self._iter_r_and_hyperlinks(
                return_hyperlinks):
            if hidden is None:
                yield elem
                continue
            if hidden:
                hidden_by_run[elem] = hidden
            if visible:
                yield elem
        if not return_hyperlinks:
            self._hidden_by_run = hidden_by_run

    @property
    def has_fields(self):
        """
        Whether this paragraph has a mark of a complex field.
        """
        return next(self.iter(_FLDCHAR), None) is not None

    def flatten_fields(self):
        """
        Replace each complex field of this paragraph with its result: remove
        its ``<w:fldChar>`` elements and its hidden part. An edit of the text
        calls this first, because it can remove some of the ``<w:fldChar>``
        elements of a field and leave the others.
        """
        if not self.has_fields:
            return
        removed = []
        for r, hidden, _ in self._iter_r_and_hyperlinks(False):
            removed.extend(hidden)
            removed.extend(r.findall(_FLDCHAR))
        remove_within(self, removed)

    def replace_ranges(self, ranges):
        """
        Replace the text of each ``(start, end, new_text)`` in *ranges*, which
        are in order and do not overlap. Every edit that replaces or removes
        text of the paragraph is done here. Only the characters that differ
        change, so the formatting and the pictures around them stay. A run
        goes with the last of its text. A range with only a part of the text
        of a symbol is left out.
        """
        self.flatten_fields()
        contents = [
            (r, list(r.iter_text())) for r in self.iter_r_and_hyperlinks()]
        in_symbols = self.positions_in_symbols
        ranges = [
            (start, end, new_text) for start, end, new_text in ranges
            if start not in in_symbols and end not in in_symbols]
        items = [item for _, content in contents for item in content]
        changes = changed_characters(items, ranges)
        remove_within(self, surrounded_hyphens(items, ranges, changes))
        positions = sorted(changes)
        starts = [start for start, _, _ in ranges]
        end = 0
        for r, content in contents:
            start, end = end, end + sum(len(t) for _, t in content)
            if start == end:
                # a run without text goes with the text around it
                before = bisect_right(starts, start) - 1
                if before >= 0 and (
                        ranges[before][0] < start < ranges[before][1]):
                    self.remove_if_empty(r)
                continue
            first = bisect_left(positions, start)
            if first < len(positions) and positions[first] < end:
                r.replace_characters(content, changes, start)
                self.remove_if_empty(r)

    def remove_if_empty(self, r):
        """
        Remove the run *r* if it shows nothing.
        """
        if r.is_empty:
            r.getparent().remove(r)

    def run_to_insert(self, position):
        """
        Return ``(run, offset)`` for an insert at *position* in the text, or
        |None| if there is no run. Text between two runs goes to the first
        one. Text at the start goes to the first run with text, after the
        mark of a note or a picture.
        """
        end = 0
        first = None
        for r in self.iter_r_and_hyperlinks():
            start, end = end, end + len(r.text)
            first = first or (r, 0)
            if end >= position and (end or position):
                return r, position - start
        return first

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
        for r in self.iter_r_and_hyperlinks():
            for child, text in r.iter_text():
                start, end = end, end + len(text)
                if child.tag == _SYM:
                    positions.update(range(start + 1, end))
        return positions

    def flatten_symbols(self):
        """
        Replace each symbol whose character is not known with its text.
        """
        unknown = [
            (r, child, text) for r in self.iter_r_and_hyperlinks()
            for child, text in r.iter_text()
            if child.tag == _SYM and len(text) > 1]
        for r, child, text in unknown:
            r.replace_child(child, text)

    def _iter_r_and_hyperlinks(self, return_hyperlinks):
        """
        Yield ``(run, hidden, visible)`` for each run: *hidden* lists the
        children of the run in the hidden part of a complex field, and
        *visible* says whether it has a child outside it that is not a
        ``<w:fldChar>``. Yield ``(hyperlink, None, True)`` for a hyperlink
        when *return_hyperlinks* is true.
        """

        def children(elem):
            # A tracked insertion is read as accepted, so its children are
            # children of the element that holds it. A complex field can
            # then start outside the insertion and end in it.
            for child in elem:
                if child.tag in _INSERTED:
                    yield from children(child)
                else:
                    yield child

        def get_el(elem):
            # The part of a field from `begin` to `separate`, or to `end` when
            # it has no `separate`, is hidden. `hidden_fields` says for each
            # open field whether we are in its hidden part, innermost last. It
            # has no item for a field that starts in an earlier paragraph.
            hidden_fields = []
            for child in children(elem):
                tag = child.tag
                if tag == _R:
                    hidden = []
                    visible = False
                    for child_r in child:
                        if child_r.tag == _FLDCHAR:
                            t = child_r.get(_FLDCHARTYPE)
                            if t == 'begin':
                                hidden_fields.append(True)
                            elif hidden_fields and t == 'separate':
                                hidden_fields[-1] = False
                            elif hidden_fields:
                                hidden_fields.pop()
                        elif True in hidden_fields:
                            hidden.append(child_r)
                        else:
                            visible = True
                    yield child, hidden, visible
                elif tag == _HYPERLINK:
                    if return_hyperlinks:
                        yield child, None, True
                    else:
                        yield from get_el(child)
                elif tag in _CONTAINERS:
                    yield from get_el(child)
        yield from get_el(self)
