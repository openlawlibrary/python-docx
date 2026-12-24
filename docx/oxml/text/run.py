# encoding: utf-8

"""
Custom element classes related to text runs (CT_R).
"""

from ..ns import qn
from ..simpletypes import ST_BrClear, ST_BrType, ST_FldCharType
from ..xmlchemy import (
    BaseOxmlElement, OptionalAttribute, ZeroOrMore, ZeroOrOne, RequiredAttribute,
    remove_within
)


_P = qn('w:p')
_PICTURES_AND_FIELD_MARKS = (
    qn('w:drawing'), qn('w:pict'), qn('w:object'), qn('w:fldChar')
)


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
        Remove all child elements except the ``<w:rPr>``, ``<w:footnoteReference>``, and ``<w:endnoteReference>`` elements if present.
        """
        if self.find(qn('w:fldChar')) is not None:
            # removing some of the w:fldChar of a field would break it
            p = next(self.iterancestors(qn('w:p')), None)
            if p is not None:
                p.flatten_fields()
        content_child_elms = self[1:] if self.rPr is not None else self[:]
        # We keep ``w:footnoteReference`` and ``w:endnoteReference`` because of the
        # platform `replace_special_chars_preprocessor` preprocessor.
        kept = (qn('w:footnoteReference'), qn('w:endnoteReference'))
        remove_within(self, [
            child for child in content_child_elms if child.tag not in kept
        ])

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
    def has_picture_or_field_mark(self):
        """
        Whether this run has content that ``text`` does not show: a picture,
        an embedded object or a mark of a complex field.
        """
        return next(self.iter(*_PICTURES_AND_FIELD_MARKS), None) is not None

    @property
    def text(self):
        """
        A string representing the textual content of this run, with content
        child elements like ``<w:tab/>`` translated to their Python
        equivalent.
        """
        p = self.getparent()
        if p is not None and p.tag != _P:
            p = next(self.iterancestors(_P), None)
        hidden = p.hidden_children_of(self) if p is not None else ()
        text = ''
        for child in self:
            if hidden and child in hidden:
                continue
            if child.tag == qn('w:t'):
                t_text = child.text
                text += t_text if t_text is not None else ''
            elif child.tag == qn('w:tab'):
                text += '\t'
            elif child.tag == qn('w:br'):
                text += '\n'
            elif child.tag == qn('w:cr'):
                text += '\r'
            elif child.tag == qn('w:noBreakHyphen'):
                text += '-'
            elif child.tag == qn('w:sym'):
                text += child.readSymbol
        return text

    @text.setter
    def text(self, text):
        self.clear_content()
        _RunContentAppender.append_to_run_from_text(self, text)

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
    element. Each tab character ('\t') causes a ``<w:tab/>`` element to be
    appended. Likewise a newline or carriage return character ('\n', '\r')
    causes a ``<w:cr>`` element to be appended.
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
