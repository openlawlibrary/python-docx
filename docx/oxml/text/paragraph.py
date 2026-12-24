# encoding: utf-8

"""
Custom element classes related to paragraphs (CT_P).
"""
from ..ns import qn
from ..sdts import CT_SdtBase
from ..xmlchemy import BaseOxmlElement, OxmlElement, ZeroOrMore, ZeroOrOne


#: Content in these elements is not there when the tracked changes are
#: accepted.
_DELETED = (qn('w:del'), qn('w:moveFrom'))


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

    def _invalidate_caches(self):
        self._run_text = None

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
        """

        def children(elem):
            # A tracked insertion is read as accepted, so its children are
            # children of the element that holds it. A complex field can
            # then start outside the insertion and end in it.
            for child in elem:
                if child.tag in (qn('w:ins'), qn('w:moveTo')):
                    yield from children(child)
                else:
                    yield child

        def get_el(elem):
            # Two flags used to remove hidden parts of complex field characters.
            ignoreRun = 0 # used to count nesting of ``<w:fldChar>``, if it's 0 then the run property is not inside a hidden part of ``<w:fldChar>``
            hasSeparate = False
            for child in children(elem):
                if child.tag == qn('w:r'):
                    # Remove run's elements that are not visible.
                    # Complex field characters have not visible part and they are removed.
                    # The code below removes hidden run elements and the ``<w:fldChar>`` tags as well.
                    for child_r in child:
                        if ignoreRun != 0:
                            child.remove(child_r)
                        if child_r.tag == qn('w:fldChar'):
                            t = child_r.fldCharType
                            if t == 'begin':
                                ignoreRun += 1
                            elif t == 'separate':
                                ignoreRun -= 1
                                # should ignore the next `end`, because text
                                # is shown from `separate` to `end`
                                hasSeparate = True
                                # We know this `fldCharType == 'end'`, so we check
                                # if this `fldChar` has 'separate' in it.
                            elif hasSeparate is False:
                                ignoreRun -= 1
                            else:
                                hasSeparate = False
                    # removes ``<w:fldChar>`` form run because the hidden elements are removed and this tag is obsolete
                    for child_r in child:
                        if child_r.tag == qn('w:fldChar'):
                            child.remove(child_r)
                    # yields runs that have at least one visible element
                    if len(child) > 0:
                        yield child
                elif child.tag == qn('w:hyperlink'):
                    if return_hyperlinks:
                        yield child
                    else:
                        yield from get_el(child)
                elif child.tag in (qn('w:sdt'), qn('w:sdtContent'), qn('w:smartTag'),):
                    yield from get_el(child)
        yield from get_el(self)
