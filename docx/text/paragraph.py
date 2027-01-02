# encoding: utf-8

"""
Paragraph-related proxy types.
"""

from __future__ import (
    absolute_import, division, print_function, unicode_literals
)

import copy
import math
import os
import pathlib
from itertools import takewhile
from ..enum.style import WD_STYLE_TYPE
from .parfmt import ParagraphFormat
from .run import Run
from .hyperlink import Hyperlink
from ..shared import Parented, Length, find_containing_document, lazyproperty, Inches, Pt
from ..oxml.ns import nsmap, qn
from ..oxml.shared import allow_edit
from ..oxml.text.hyperlink import CT_Hyperlink
from ..oxml.text.paragraph import IN_FIELD
from docx.bookmark import BookmarkParent
from docx.parts.image import ImagePart

from docx.opc.constants import RELATIONSHIP_TYPE as RT

class Paragraph(Parented, BookmarkParent):
    """
    Proxy object wrapping ``<w:p>`` element.
    """

    def __init__(self, p, parent):
        super(Paragraph, self).__init__(parent)
        self._p = self._element = p
        self._number = None
        self._number_read = False

    def add_footnote(self, num_format=None, auto_paragraph=True):
        """
        Append a run that contains a ``<w:footnoteReferenceId>`` element.
        The footnotes are kept in order by `footnote_reference_id`, so
        the appropriate id is calculated based on the current state.

        :param num_format: The numbering format for the footnote. Can be 'decimal',
            'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter', etc.
            If None, uses the default 'decimal' format.
        :param auto_paragraph: If True (default), automatically create an initial
            paragraph in the footnote with the 'FootnoteText' style and insert a
            footnoteRef element in the first run.
        """
        document = find_containing_document(self)
        new_fr_id = document._calculate_next_footnote_reference_id(self._p)
        r = self._p.add_r()
        r.add_footnoteReference(new_fr_id)
        footnote = document._add_footnote(new_fr_id)

        # Add initial paragraph with footnote reference mark if requested
        if auto_paragraph:
            p = footnote.add_paragraph()
            p.style = 'Footnote Text'
            # Add the footnote reference mark in the first run
            r = p._p.add_r()
            rPr = r.get_or_add_rPr()
            rPr.style = 'FootnoteReference'
            r.add_footnoteRef()

        # Configure section footnote properties if requested
        if num_format is not None:
            # Find the section containing this paragraph
            section = self._find_containing_section(document)
            sectPr = section._sectPr

            # Set custom number format if provided
            sectPr.footnote_number_format = num_format

        return footnote

    def add_endnote(self, section_endnote=False, num_format=None, auto_paragraph=True):
        """
        Append a run that contains a ``<w:endnoteReference>`` element.
        The endnotes are kept in order by `endnote_reference_id`, so
        the appropriate id is calculated based on the current state.

        :param section_endnote: If True, configure endnotes to appear at the end of
            the current section ('sectEnd') instead of the end of the document ('docEnd').
        :param num_format: The numbering format for the endnote. Can be 'decimal',
            'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter', etc.
            If None, uses the default 'decimal' format.
        :param auto_paragraph: If True (default), automatically create an initial
            paragraph in the endnote with the 'EndnoteText' style and insert an
            endnoteRef element in the first run.
        """
        document = find_containing_document(self)
        new_er_id = document._calculate_next_endnote_reference_id(self._p)
        r = self._p.add_r()
        r.add_endnoteReference(new_er_id)
        endnote = document._add_endnote(new_er_id)

        # Add initial paragraph with endnote reference mark if requested
        if auto_paragraph:
            p = endnote.add_paragraph()
            p.style = 'Endnote Text'
            # Add the endnote reference mark in the first run
            r = p._p.add_r()
            rPr = r.get_or_add_rPr()
            rPr.style = 'EndnoteReference'
            r.add_endnoteRef()

        # Configure section endnote properties if requested
        if section_endnote or num_format is not None:
            # Find the section containing this paragraph
            section = self._find_containing_section(document)
            sectPr = section._sectPr

            # Set endnote position to end of section if requested
            if section_endnote:
                sectPr.endnote_position = 'sectEnd'
                # Also set document-level default to enable section positioning
                document.settings.endnote_position = 'sectEnd'

            # Set custom number format if provided
            if num_format is not None:
                sectPr.endnote_number_format = num_format

        return endnote

    def add_hyperlink(self, text, reference):
        """
        Append a ``<w:hyperlink>`` element. *reference* is a URL or the name
        of a bookmark. It is a URL if it has one of the characters ``: / \\ ? #``,
        which Word does not allow in the name of a bookmark.
        """
        if any(char in reference for char in ':/\\?#'):
            # Store the URL as a relationship of the part that holds this
            # paragraph, e.g. the footnotes part for a footnote.
            rId = self.part.relate_to(reference, RT.HYPERLINK, True)
            return Hyperlink(self._p.add_hyperlink(text, rId=rId), self)
        return Hyperlink(self._p.add_hyperlink(text, anchor=reference), self)

    def add_run(self, text=None, style=None):
        """
        Append a run to this paragraph containing *text* and having character
        style identified by style ID *style*. *text* can contain tab
        (``\\t``) characters, which are converted to the appropriate XML form
        for a tab. *text* can also include newline (``\\n``) or carriage
        return (``\\r``) characters, each of which is converted to a line
        break.
        """
        r = self._p.add_r()
        run = Run(r, self)
        if text:
            run.text = text
        if style:
            run.style = style
        return run

    def add_field(self, instrText=None):
        """
        Adds new field `w:fldChar` to run. Pass `instrText` to specify
        filed instruction.
        """
        self.add_run().add_fldChar()
        if instrText:
            self.add_run().add_instrText(instrText)
        self.add_run().add_fldChar(fldCharType='end')

    def add_sdt(self, tag_name, text='', alias_name='', temporary='false',
                placeholder_txt=None, style='Normal', bold=False, italic=False):
        """
        Adds new Structured Document Type ``w:sdt`` (Plain Text Content Control) field to the Paragraph element.
        """
        # TODO: Add support for SdtType and locked property
        from docx.sdt import SdtBase

        def apply_run_formatting(rPr, style='Normal', bold=False, italic=False, underline=False):
            if style != 'Normal':
                rStyle = rPr._add_rStyle()
                rStyle.set('{%s}val' % nsmap['w'], style)
            if bold:
                rPr._add_b()
                rPr._add_bCs()
            if italic:
                rPr._add_i()
            # TODO: impl underline

        def set_std_placeholder_text(r, text=None):
            rPr = r._add_rPr()
            rStyle = rPr._add_rStyle()
            rStyle.set('{%s}val' % nsmap['w'], 'PlaceholderText')
            rPr._add_b()
            rPr._add_bCs()
            t = r._add_t()
            placeholder_txt = text or 'Click or tap here to enter text'
            t.text = placeholder_txt
            active_placeholder = sdtPr._add_active_placeholder()
            active_placeholder.set('{%s}val' % nsmap['w'], 'true')

        sdt = self._p._new_sdt()

        sdtPr = sdt._add_sdtPr()
        alias_name = alias_name or tag_name

        # set styling on sdt lvl
        rPr = sdtPr.get_or_add_rPr()
        apply_run_formatting(rPr, style, bold, italic)

        sdtPr.name = tag_name
        sdtPr.alias_val = alias_name
        if temporary in (True, 'true'):
            sdtPr._add_temporary()

        sdtContent = sdt._add_sdtContent()

        r = sdtContent._add_r()
        if not text:
            set_std_placeholder_text(r, placeholder_txt)
        else:
            # set styling on content lvl
            rPr = r.get_or_add_rPr()
            apply_run_formatting(rPr, style, bold, italic)

            t = r._add_t()
            t.text = text

        self._p._insert_sdt(sdt)
        return SdtBase(sdt, self)

    @property
    def alignment(self):
        """
        A member of the :ref:`WdParagraphAlignment` enumeration specifying
        the justification setting for this paragraph. A value of |None|
        indicates the paragraph has no directly-applied alignment value and
        will inherit its alignment value from its style hierarchy. Assigning
        |None| to this property removes any directly-applied alignment value.
        """
        return self._p.alignment

    @alignment.setter
    def alignment(self, value):
        self._p.alignment = value

    def clear(self):
        """
        Return this same paragraph after removing all its content.
        Paragraph-level formatting, such as style, is preserved.
        """
        self._p.clear_content()
        return self

    @property
    def remove_new_line_breaks(self):
        """
        In paragraph text remove "new line" (tag: ``<br>``) and replace it with a space.
        Page and column breaks stay.
        """
        self._p.replace_ranges(
            [(start, start + 1, ' ') for start in self._p.line_breaks])

    @property
    def runs_and_hyperlinks(self):
        """
        Sequence of |Run| and |Hyperlink| instances corresponding to the
        ``<w:r>`` and ``<w:hyperlink>`` elements in this paragraph.
        """
        return [Hyperlink(e, self) if isinstance(e, CT_Hyperlink) else Run(e, self) for e in self._p.iter_r_and_hyperlinks(return_hyperlinks=True)]

    @property
    def footnotes(self):
        """
        Returns a list of |Footnote| instances that refers to the footnotes in this paragraph.
        """
        footnote_list = []
        reference_ids = self._p.footnote_reference_ids
        document = find_containing_document(self)
        if document is None:
            return footnote_list
        footnotes = document.footnotes
        for ref_id in reference_ids:
            footnote_list.append(footnotes[ref_id])
        return footnote_list

    @property
    def endnotes(self):
        """
        Returns a list of |Endnote| instances that refers to the endnotes in this paragraph.
        """
        endnote_list = []
        reference_ids = self._p.endnote_reference_ids
        document = find_containing_document(self)
        if document is None:
            return endnote_list
        endnotes = document.endnotes
        for ref_id in reference_ids:
            endnote_list.append(endnotes[ref_id])
        return endnote_list

    @property
    def hyperlinks(self):
        """
        Sequence of |Hyperlink| instances corresponding to the <w:hyperlink>
        elements in this paragraph.
        """
        return [Hyperlink(h, self) for h in self._p.hyperlink_lst]

    def insert_paragraph_before(self, text=None, style=None, ilvl=None):
        """
        Return a newly created paragraph, inserted directly before this
        paragraph. If *text* is supplied, the new paragraph contains that
        text in a single run. If *style* is provided, that style is assigned
        to the new paragraph.
        """
        paragraph = self._insert_paragraph_before()
        if text:
            paragraph.add_run(text)
        if style is not None:
            paragraph.style = style
        if ilvl is not None:
            paragraph.set_li_lvl(self.part.styles, self, ilvl)
        return paragraph

    def increment_containing_footnote_reference_ids(self):
        for r in self.runs:
            r._r.increment_containing_footnote_reference_ids()

    def increment_containing_endnote_reference_ids(self):
        for r in self.runs:
            r._r.increment_containing_endnote_reference_ids()

    def split(self, *positions, force=False):
        """Splits paragraph at given positions in ``run_text`` keeping formatting.

        This paragraph keeps the content up to the first position. A new
        paragraph with the same properties follows it for each different
        position, and the content after the position moves there. Each
        complex field stays whole in one of the paragraphs. Raises
        |ValueError|, and changes nothing, when a position is inside a field
        or an unknown symbol. With *force*, all the fields or the unknown
        symbols of the paragraph become plain text instead, but a field that
        goes on in another paragraph stays a field, across the new ones too.

        Returns: new splitted paragraphs.

        """
        for position in positions:
            self._check_position(position, 1, len(self.run_text) - 1)
        self._check_can_split_at(positions, force)
        paras = [self]
        # from the last, so that the positions before it stay the same
        for position in sorted(set(positions), reverse=True):
            paras.insert(1, self._split_at(position))
        self._forget_list_items()
        return paras

    @staticmethod
    def _check_position(position, first, last):
        if not first <= position <= last:
            raise ValueError('position %d is not in the range %d to %d' % (
                position, first, last))

    def _check_can_split_at(self, positions, force):
        """
        Raise |ValueError| if one of the *positions* is inside a field or a
        symbol, or turn them into plain text if *force* is true.
        """
        self._p.allow_edit_at(positions, force)
        in_field = [
            position for position in positions
            if self._p.run_to_split(position)[2]]
        allow_edit(
            force, in_field, IN_FIELD, self._p.flatten_fields)

    def _split_at(self, position):
        # only a field that goes on in another paragraph can be there now, and
        # it can cross one more
        r, offset, _ = self._p.run_to_split(position)
        new_r = r.split(offset)
        r.addnext(new_r)
        if r.is_empty:
            r.getparent().remove(r)
        new_p = self._p.split_before(new_r)
        self._p.addnext(new_p)
        return self.__class__(new_p, self._parent)

    def remove(self):
        """Removes this paragraph from its container."""
        self._p.getparent().remove(self._p)
        self._forget_list_items()

    def _forget_list_items(self):
        """
        Tell the numbering that the paragraphs of the document changed. It
        counts the list items of all the paragraphs together and keeps the
        count, so the numbers of the other paragraphs can change too.
        """
        try:
            self.part.numbering_part._element.forget_list_items()
        except (AttributeError, NotImplementedError):
            # a part with no numbering has no count to forget
            pass

    def remove_text(self, start=0, end=-1, force=False):
        """
        Removes part of ``run_text`` retaining runs and styling. The positions
        do not count the list number, which is no part of the runs. Raises
        |ValueError| when there is no such text, or when a position is inside
        a symbol, which becomes plain text with *force*. See ``replace_text``
        for the text of a field.
        """
        length = len(self.run_text)
        end = length if end == -1 else end
        self._check_position(start, 0, length - 1)
        self._check_position(end, start + 1, length)
        self._p.allow_edit_at((start, end), force)
        self._p.replace_ranges([(start, end, '')], force)
        return self

    @property
    def number(self):
        """
        Gets the list item number with trailing space, if paragraph is part of the numbered
        list, otherwise returns None.

        The numbering counts the list items of all the paragraphs one time
        and keeps the count. ``remove``, ``split``, ``insert_paragraph_before``,
        ``set_li_lvl`` and a change of ``style`` tell it to count again. A
        direct change of the XML does not, for example the removal of a table
        with ``getparent().remove()``. After such a change, call
        ``part.numbering_part._element.forget_list_items()``, or this property
        can give the number from before the change. A |Paragraph| object also
        keeps the number that it read: get the paragraphs again to read the
        new numbers.
        """
        if not self._number_read:
            try:
                self._number = self._p.number(self.part.numbering_part._element,
                                              self.part.cached_styles)
            except (AttributeError, NotImplementedError):
                # a part with no numbering, or no part
                self._number = None
            self._number_read = True
        return self._number

    @number.setter
    def number(self, new_number):
        self._number = new_number
        # None means read it again
        self._number_read = new_number is not None

    @property
    def lvl_from_para_props(self):
        """
        Returns ``<w:lvl>`` numbering level paragraph formatting for the current paragraph using
        numbering linked via the direct paragraph formatting.
        """
        try:
            part = self.part
            return self._p.lvl_from_para_props(
                part.numbering_part._element, part.cached_styles)
        except (AttributeError, NotImplementedError):
            return None

    @property
    def lvl_from_style_props(self):
        """
        Returns ``<w:lvl>`` numbering level paragraph formatting for the current paragraph using
        numbering linked via the paragraph style formatting.
        """
        try:
            part = self.part
            return self._p.lvl_from_style_props(
                part.numbering_part._element, part.cached_styles)
        except (AttributeError, NotImplementedError):
            return None

    @property
    def para_numbering_format(self):
        """
        Returns |ParagraphFormat| object based on the formatting for the given
        level of the numbered list from direct formatting. Has a greater priority than style
        numbering format (see ``style_numbering_format``).
        """
        return ParagraphFormat(self.lvl_from_para_props) if self.lvl_from_para_props is not None else None

    @property
    def style_numbering_format(self):
        """
        Returns |ParagraphFormat| object based on the formatting for the given
        level of the numbered list from paragraph styles.
        """
        return ParagraphFormat(self.lvl_from_style_props) if self.lvl_from_style_props is not None else None

    @property
    def paragraph_format(self):
        """
        The |ParagraphFormat| object providing access to the formatting
        properties for this paragraph, such as line spacing and indentation.
        """
        return ParagraphFormat(self._element)

    @property
    def runs(self):
        """
        Sequence of |Run| instances corresponding to the <w:r> elements in
        this paragraph. The text of a run with only a part of a complex
        field, such as its instruction, is empty.
        """
        return [Run(r, self) for r in self._p.iter_r_and_hyperlinks()]

    @property
    def bookmark_starts(self):
        return self._element.bookmarkStart_lst

    @property
    def bookmark_ends(self):
        return self._element.bookmarkEnd_lst

    @property
    def style(self):
        """
        Read/Write. |_ParagraphStyle| object representing the style assigned
        to this paragraph. If no explicit style is assigned to this
        paragraph, its value is the default paragraph style for the document.
        A paragraph style name can be assigned in lieu of a paragraph style
        object. Assigning |None| removes any applied style, making its
        effective value the default paragraph style for the document.

        The ``<w:p>`` element caches it for every |Paragraph| object of the
        element. Any change in the element or in the styles invalidates the
        cache, and so does a move of the element to another document.
        """
        p = self._p
        if p._style is not None:
            style, changes = p._style
            styles = style.element.getparent()
            if (styles is self.part._styles_element and
                    styles.changes == changes):
                return style
        style = self.part.get_style(p.style, WD_STYLE_TYPE.PARAGRAPH)
        if style is not None:
            p._style = (style, style.element.getparent().changes)
        return style

    @style.setter
    def style(self, style_or_name):
        style_id = self.part.get_style_id(
            style_or_name, WD_STYLE_TYPE.PARAGRAPH
        )
        self._p.style = style_id
        self._read_no_number_again()
        self._forget_list_items()

    def _read_no_number_again(self):
        """
        Read the number again if this paragraph had none. A number that was
        read or set stays, as the docstring of ``number`` says.
        """
        if self._number is None:
            self._number_read = False

    def set_li_lvl(self, styles, prev, ilvl):
        """
        Sets list indentation level for this paragraph. If ``prev`` is not specified
        it starts a new list. ``ilvl`` specifies indentation level. Default
        indentation level is 0.
        """
        prev_el = prev._element if prev else None
        _ilvl = 0 if ilvl is None else ilvl
        self._p.set_li_lvl(self.part.numbering_part._element,
                           self.part.cached_styles, prev_el, _ilvl)
        self._read_no_number_again()

    @property
    def run_text(self):
        """
        The text of the runs, without the number. The ``<w:p>`` element
        caches it for every |Paragraph| object of the element, and any change
        in the element invalidates the cache.
        """
        p = self._p
        run_text = p._run_text
        if run_text is None:
            run_text = p._run_text = ''.join(r.text for r in self.runs)
        return run_text

    def set_li_lvl(self, styles, prev, ilvl):
        """
        Sets list indentation level for this paragraph. If ``prev`` is not specified
        it starts a new list. ``ilvl`` specifies indentation level. Default
        indentation level is 0.
        """
        prev_el = prev._element if prev else None
        _ilvl = 0 if ilvl is None else ilvl
        self._p.set_li_lvl(self.part.numbering_part._element,
                           self.part.cached_styles, prev_el, _ilvl)
        self._read_no_number_again()

    @property
    def text(self):
        """
        String formed by concatenating the text of each run in the paragraph.
        Tabs and line breaks in the XML are mapped to ``\\t`` and ``\\n``
        characters respectively.

        Assigning text to this property causes all existing paragraph content
        to be replaced with a single run containing the assigned text.
        A ``\\t`` character in the text is mapped to a ``<w:tab/>`` element
        and each ``\\n`` or ``\\r`` character is mapped to a line break.
        Paragraph-level formatting, such as style, is preserved. All
        run-level formatting, such as bold or italic, is removed.
        """
        para_num = self.number
        return (para_num if para_num is not None else '') + self.run_text

    @text.setter
    def text(self, text):
        self.clear()
        self.add_run(text)

    def replace_char(self, oldch, newch, force=False):
        """
        Replaces all occurences of oldch character with newch. See
        ``replace_text`` for *force*.
        """
        return self.replace_chars((oldch, newch), force=force)

    def replace_chars(self, *replacement_pairs, force=False):
        """
        *replacement_pairs is tuples of (oldch, newch)

        Replaces all occurances of each replacement pair's oldch with the newch.
        See ``replace_text`` for *force*.
        """
        for oldch, _ in replacement_pairs:
            _check_old_text(oldch)
        if len(replacement_pairs) > 1 and not force and self._p.can_reject:
            # an error for a later pair must not leave a part of the changes,
            # and what a later pair finds depends on the ones before
            trial = Paragraph(copy.deepcopy(self._p), self._parent)
            for pair in replacement_pairs:
                trial.replace_chars(pair)
        for oldch, newch in replacement_pairs:
            ranges = self._char_ranges(oldch, newch)
            if ranges:
                self._p.replace_ranges(ranges, force)
        return self

    def _char_ranges(self, oldch, newch):
        """
        Return ``(start, end, newch)`` for each place of *oldch* in a run.
        """
        ranges = []
        start = 0
        if oldch in self.run_text:
            for run in self.runs:
                text = run.text
                ranges.extend(_ranges_of(oldch, newch, text, start))
                start += len(text)
        return ranges

    def insert_text(self, position, new_text, force=False):
        """
        Inserts text at a given position in ``run_text``, which does not have
        the list number. Text next to a complex field goes outside it. Raises |ValueError| when the position is inside a field,
        because the next update of the field would remove the text. With
        *force*, all the fields of the paragraph become plain text instead,
        but the text goes into a field that goes on in another paragraph. The
        same goes for a position inside an unknown symbol.
        """
        if not new_text:
            return self
        self._check_position(position, 0, len(self.run_text))
        self._p.allow_edit_at((position,), force)
        target = self._p.run_to_insert(position)
        allow_edit(
            force, target and target[2], IN_FIELD, self._p.flatten_fields)
        target = self._p.run_to_insert(position)
        r, offset, _ = target or (self.add_run()._r, 0, False)
        r.insert_text(offset, new_text)
        return self

    def replace_text(self, old_text, new_text, force=False):
        """
        Replace all occurences of old_text in ``run_text`` with new_text. Keep
        runs formatting. The list number is not searched.
        old_text can span multiple runs. Only the characters that differ
        change. New text of another length goes to the run where the first of
        them is.

        Raises |ValueError| when a part of the result of a complex field
        changes, such as a cross-reference, because Word would undo it. With
        *force*, all the fields of the paragraph become plain text. A field
        that goes with all its text is no such part.

        For all the edits of a document that will not be saved, call
        ``flatten_fields`` of the document first.
        """
        if not new_text:
            raise ValueError('there is no new text')
        _check_old_text(old_text)
        ranges = _ranges_of(old_text, new_text, self.run_text)
        if ranges:
            self._p.replace_ranges(ranges, force)
        return self

    def lstrip(self, chars=None, force=False):
        """
        Left strip paragraph text. See ``replace_text`` for *force*.
        """
        return self._strip(chars, force, right=False)

    def rstrip(self, chars=None, force=False):
        """
        Right strip paragraph text. See ``replace_text`` for *force*.
        """
        return self._strip(chars, force, left=False)

    def strip(self, chars=None, force=False):
        """
        Strips paragraph text. A field that shows only blanks goes too, such
        as an empty text field of a form. See ``replace_text`` for *force*.
        """
        return self._strip(chars, force)

    def _strip(self, chars, force, left=True, right=True):
        text = self.run_text
        length = len(text)
        start = length - len(text.lstrip(chars)) if left else 0
        end = max(start, len(text.rstrip(chars)) if right else length)
        ranges = [
            (first, last, '') for first, last in ((0, start), (end, length))
            if first < last]
        if ranges:
            self._p.replace_ranges(ranges, force)
        if left:
            self._remove_empty_runs(self.runs)
        if right:
            self._remove_empty_runs(self.runs[::-1])
        return self

    def _remove_empty_runs(self, runs):
        """
        Remove the runs that show nothing before the first one with text.
        """
        for run in list(takewhile(lambda run: not run.text, runs)):
            self._p.remove_if_empty(run._r)

    @property
    def sdts(self):
        """
        Returns list of inline content controls for this paragraph.
        """
        from ..sdt import SdtBase
        return [SdtBase(sdt, self) for sdt in self._element.sdt_lst]

    def _find_containing_section(self, document):
        """
        Find and return the Section object that contains this paragraph.

        In Word's OOXML format, paragraphs belong to the section whose sectPr
        comes after them in document order. The last section's sectPr is stored
        in w:body/w:sectPr, while other sections have sectPr as the last child
        of the paragraph that ends that section.
        """
        # Get all paragraphs in the document
        all_paragraphs = document.paragraphs

        # Find the index of this paragraph
        try:
            para_index = next(i for i, p in enumerate(all_paragraphs) if p._p is self._p)
        except StopIteration:
            # Paragraph not found in document, return last section as fallback
            return document.sections[-1]

        # Iterate through paragraphs starting from this one to find the next section break
        # Each section break is indicated by a sectPr element in the paragraph
        for i in range(para_index, len(all_paragraphs)):
            p_element = all_paragraphs[i]._p
            # Check if this paragraph has a sectPr (marks end of section)
            if p_element.pPr is not None and p_element.pPr.sectPr is not None:
                # This paragraph ends a section, find which section index it is
                # by counting sectPr elements up to this point
                section_index = sum(
                    1 for j in range(i + 1)
                    if all_paragraphs[j]._p.pPr is not None
                    and all_paragraphs[j]._p.pPr.sectPr is not None
                )
                return document.sections[section_index]

        # No section break found after this paragraph, it's in the last section
        return document.sections[-1]

    def _insert_paragraph_before(self):
        """
        Return a newly created paragraph, inserted directly before this
        paragraph.
        """
        p = self._p.add_p_before()
        self._forget_list_items()
        return Paragraph(p, self._parent)

    @property
    def norm_left_indent(self):
        """
        Returns left indentation ``i`` by unifying different approaches for paragraph
        indentation like: tab characters, tab stops ``ts``, and first line indentation ``fli``.
        It takes into account user parameters ``u_*``, and inherited style parameters ``s_*``,
        where ``*`` is param name. Default tab stop ``DEFAULT_TAB_STOP`` has (.5 Inches) val.
        """

        def get_tabstops(para):
            """
            Build tab-stop list from elements found following the style hierarchy.
            `clear` tab-stops lower in the hierarchy remove tab-stops from upper in
            the hierarchy.
            """
            tabstops = []

            def _inner_get_tabstops(obj):
                nonlocal tabstops
                if obj is None:
                    return
                if hasattr(obj, 'base_style'):
                    _inner_get_tabstops(obj.base_style)
                elif hasattr(obj, 'style'):
                    _inner_get_tabstops(obj.style)

                obj = obj.paragraph_format

                tabstops.extend([round(ts.position.inches, 2)
                                for ts in obj.tab_stops])
                clear_t_stops = [round(ts.position.inches, 2)
                                 for ts in obj.tab_stops
                                 if ts._element.attrib['{%s}val' % nsmap['w']] == 'clear']
                tabstops = [ts for ts in tabstops if ts not in clear_t_stops]

            _inner_get_tabstops(para)
            return tabstops

        def apply_formatting(source, first_line_indent=None, left_indent=None):
            if source:
                source_first_line_indent = getattr(source, 'first_line_indent', None)
                if source_first_line_indent is not None:
                    first_line_indent = source_first_line_indent
                source_left_indent = getattr(source, 'left_indent', None)
                if source_left_indent is not None:
                    left_indent = source_left_indent
            return first_line_indent, left_indent

        def apply_numbering(numbering_format, pPr, first_line_indent, left_indent):
            # numId 0 turns the numbering off. Word then sets both indents
            # to 0, as a list level would.
            numPr = pPr.numPr if pPr is not None else None
            if numPr is not None and numPr.numId is not None and numPr.numId.val == 0:
                return Length(0), Length(0)
            return apply_formatting(numbering_format, first_line_indent, left_indent)

        # A paragraph in a part with no numbering (a header, a footnote)
        # gets no list level from its styles.
        try:
            numbering = self.part.numbering_part._element
            styles = self.part.cached_styles
        except (AttributeError, NotImplementedError):
            numbering = styles = None

        def style_indents(style, seen=()):
            """
            The indents that *style* gives. Each style of the chain, from
            the one that is based on no style, applies the indents of its
            list level and then its own indents.
            """
            if style is None or style.style_id in seen:
                return Length(0), Length(0)
            first_line_indent, left_indent = style_indents(
                getattr(style, 'base_style', None), seen + (style.style_id,))
            pPr = style._element.pPr
            if pPr is not None and pPr.numPr is not None:
                lvl = None
                if numbering is not None:
                    lvl = numbering.get_lvl_from_style(style.style_id, styles)
                first_line_indent, left_indent = apply_numbering(
                    ParagraphFormat(lvl) if lvl is not None else None, pPr,
                    first_line_indent, left_indent)
            return apply_formatting(
                getattr(style, 'paragraph_format', None), first_line_indent, left_indent)

        # Apply paragraph styles by priority (from lowest to highest): the
        # styles that the style is based on, then the style. Each applies
        # the formatting of its numbering properties, then its own.
        first_line_indent, left_indent = style_indents(self.style)
        # Next, formatting from numbering properties defined in direct paragraph properties is applied.
        first_line_indent, left_indent = apply_numbering(
            self.para_numbering_format, self._p.pPr, first_line_indent, left_indent)
        # Finally, we apply formatting from direct paragraph formatting.
        first_line_indent, left_indent = apply_formatting(
            self.paragraph_format, first_line_indent, left_indent)
        # Word can keep the indent in characters of a style. The left
        # indent is then that position plus the hanging indent.
        first_line_start = self._first_line_start_from_style_chars()
        if first_line_start is not None:
            hanging = -min(first_line_indent or 0, 0)
            left_indent = Length(first_line_start + hanging)

        # Get explicitly set indentation
        if first_line_indent is not None:
            first_line_indent = round(first_line_indent.inches, 2)
        if left_indent is not None:
            left_indent = round(left_indent.inches, 2)

        # If para is not numbered we shall calculate using tabs and tab stops
        DEFAULT_TAB_STOP = 0.5
        tab_count = 0

        # Calculate the base first line indent and para left indent.
        left_indent = left_indent or 0
        indent = first_line_indent = (first_line_indent or 0) + left_indent

        # Find out the number of tabs at the beginning of the paragraph.
        # Ignore regular spaces.
        tab_count = self.text[:len(self.text) -
                              len(self.text.lstrip())].count('\t')

        if tab_count:

            # Get tab stops but only those to the right of first line indent as the previous
            # don't affect the indentation.
            tab_stops = [ts for ts in get_tabstops(
                self) if ts > first_line_indent]

            # If the first line indent is left of the paragraph indent, first tab will tab to
            # the paragraph indent.
            if first_line_indent < left_indent:
                tab_stops.append(left_indent)

            # Eliminate duplicates and sort.
            tab_stops = list(sorted(set(tab_stops)))

            if len(tab_stops) >= tab_count:
                # We have enough tab stops to cover all tab chars.
                if tab_stops:
                    indent = tab_stops[tab_count - 1]

            else:
                if tab_stops:
                    indent = tab_stops[-1]
                    tab_count -= len(tab_stops)

                # It's easier to calculate in whole tab stop indents instead of inches
                indent *= (1 / DEFAULT_TAB_STOP)

                # Let's round up to the first tab char indent. If already rounded add one.
                tab_count -= 1
                indent = math.ceil(
                    indent) if not indent.is_integer() else indent + 1

                # The remaining tab chars just adds whole indents.
                indent += tab_count

                # Scale back to inches
                indent /= (1 / DEFAULT_TAB_STOP)

        return Inches(indent)

    def _first_line_start_from_style_chars(self):
        """
        Where the first line starts when Word keeps the ``w:leftChars`` of
        a style, as a |Length|. |None| in all other cases.

        Word uses an indent in characters before an indent in twips. When
        the ``w:ind`` of the paragraph gives ``w:left`` and no
        ``w:leftChars``, the ``w:leftChars`` of its style stays, and Word
        does not use the ``w:left`` of the paragraph. The first line then
        starts at that number of characters. One character is as wide as
        the font size of the default paragraph style. A ``w:hanging`` of
        the paragraph moves the other lines, not the first line.

        Word is proven only for a paragraph with no list, so a paragraph
        or a style with ``w:numPr`` gets |None|.
        """
        pPr = self._p.pPr
        ind = pPr.ind if pPr is not None else None
        if ind is None or pPr.numPr is not None:
            return None

        def chars_of(ind):
            for name in ('w:leftChars', 'w:startChars'):
                if ind.get(qn(name)) is not None:
                    return int(ind.get(qn(name)))
            return None

        if chars_of(ind) is not None:
            return None
        if ind.get(qn('w:left')) is None and ind.get(qn('w:start')) is None:
            return None

        chars = None
        style, seen = self.style, set()
        while style is not None and style.style_id not in seen:
            seen.add(style.style_id)
            style_pPr = style._element.pPr
            if style_pPr is not None:
                if style_pPr.numPr is not None:
                    return None
                # the style nearest to the paragraph gives the value
                if chars is None and style_pPr.ind is not None:
                    chars = chars_of(style_pPr.ind)
            style = getattr(style, 'base_style', None)
        if not chars:
            return None
        return Pt(chars / 100 * self._default_font_size)

    @property
    def _default_font_size(self):
        """
        The font size of the default paragraph style, in points. The
        document defaults give it when the style does not. Word uses 10
        when the document gives no size.
        """
        styles = self.style._element.getparent()
        default = styles.default_for(WD_STYLE_TYPE.PARAGRAPH)
        defaults = styles.find('%s/%s/%s' % (
            qn('w:docDefaults'), qn('w:rPrDefault'), qn('w:rPr')))
        for rPr in (default.rPr if default is not None else None, defaults):
            if rPr is not None and rPr.sz_val is not None:
                return rPr.sz_val.pt
        return 10.0

    def __repr__(self):
        text_stripped = self.text.strip()
        text = text_stripped[:20]
        if len(text_stripped) > len(text):
            text += '...'
        if not text:
            text = "EMPTY PARAGRAPH"
        text = '<p:"{}{}">'.format(
            "{} ".format(str(self.num))
            if hasattr(self, 'num') and self.num else '', text)
        return text

    def clone(self):
        """
        Cloning by selective deep copying.
        """
        c = copy.deepcopy(self)
        c._parent = self._parent
        return c

    def __getstate__(self):
        state = dict(self.__dict__)
        state.pop('_parent', None)
        return state

    def __setstate__(self, state):
        self.__dict__ = state

    @lazyproperty
    def image_parts(self):
        """
        Return all image parts related to this paragraph.
        """
        doc = find_containing_document(self)
        drawings = []
        parts = []

        for r in self.runs:
            if r._element.drawing_lst:
                drawings.extend(r._element.drawing_lst)

        blips = [drawing.xpath(".//*[local-name() = 'blip']")[0]
                 for drawing in drawings]

        inlines = []
        for drawing in drawings:
            inlines.extend(drawing.iterchildren())

        for b in blips:
            if b.link:
                rel = doc.part.rels[b.link]
                target_ref = pathlib.Path(rel.target_ref)
                doc_path = pathlib.Path(doc.part.package.path)
                os.chdir(doc_path.parents[0])
                rel_path = ''

                for path_part in reversed(target_ref.parts):
                    rel_path = pathlib.Path(path_part, rel_path)
                    try:
                        with open(rel_path, 'rb') as img:
                            img_type = f'image/{target_ref.suffix.strip(".")}'
                            parts.append(ImagePart(None, img_type, img.read()))
                            break
                    except FileNotFoundError:
                        pass
            elif b.embed:
                parts.append(doc.part.related_parts[b.embed])

        for idx, part in enumerate(parts):
            if hasattr(inlines[idx], 'docPr'):
                part._docPr = inlines[idx].docPr

        return parts


def _check_old_text(old_text):
    if not old_text:
        raise ValueError('there is no text to replace')


def _ranges_of(old, new, text, offset=0):
    """
    Return ``(start, end, new)`` for each place of *old* in *text*, whose first
    character has the position *offset*.
    """
    ranges = []
    start = text.find(old)
    while start >= 0:
        end = start + len(old)
        ranges.append((offset + start, offset + end, new))
        start = text.find(old, end)
    return ranges
