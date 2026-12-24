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
from ..enum.style import WD_STYLE_TYPE
from .parfmt import ParagraphFormat
from .run import Run
from .hyperlink import Hyperlink
from ..shared import Parented, Length, find_containing_document, is_valid_url, lazyproperty, Inches, Pt, cache
from ..oxml.ns import nsmap, qn
from ..oxml.text.hyperlink import CT_Hyperlink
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
        self._cache = {}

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
        Append a ``<w:hyperlink>`` element.
        The passed `reference` can be a valid URL address or
        an bookmark name.
        """
        if is_valid_url(reference):
            # Store the URL as a relationship of the part that holds this
            # paragraph, e.g. the footnotes part for a footnote.
            rId = self.part.relate_to(reference, RT.HYPERLINK, True)
            reference = rId
        return Hyperlink(self._p.add_hyperlink(text, reference), self)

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
        sdtPr.temp_val = temporary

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

        self._p.append(sdt)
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
        """
        for r in self.runs:
            r._r.remove_br_tag_childrens()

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

    def split(self, *positions):
        """Splits paragraph at given positions keeping formatting.

        Original unsplitted runs are retained. Original paragraph is kept but
        the next runs are deleted. New paragraphs are created to follow with
        the rest of the runs. Split is done in-place, i.e. this paragraph will
        be replaced by splitted ones.

        Returns: new splitted paragraphs.

        """
        positions = list(positions)
        for p in positions:
            assert 0 < p < len(self.text)
        self._p.flatten_fields()
        paras = []
        splitpos = positions.pop(0)
        curpos = 0
        runidx = 0
        curpara = self
        self._cache = {}
        prevtextlen = 0
        while runidx < len(curpara.runs):
            run = curpara.runs[runidx]
            endpos = curpos + len(run.text)
            if curpos <= splitpos < endpos:
                run_split_pos = splitpos - curpos
                lrun, _ = run.split(run_split_pos)
                idx_cor = 0 if lrun is None else 1
                next_para = curpara.clone()
                for crunidx, crun in enumerate(curpara.runs):
                    if crunidx >= runidx + idx_cor:
                        crun._r.getparent().remove(crun._r)
                for crunidx, crun in enumerate(next_para.runs):
                    if crunidx < runidx + idx_cor:
                        crun._r.getparent().remove(crun._r)
                curpara._p.addnext(next_para._p)
                paras.append(curpara)
                if not positions:
                    break
                curpos = splitpos
                splitpos = positions.pop(0)
                prevtextlen += len(curpara.text)
                curpara = next_para
                runidx = 0
            else:
                runidx += 1
                curpos = endpos

        paras.append(next_para)
        self._forget_list_items()
        return paras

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

    def remove_text(self, start=0, end=-1):
        """Removes part of text retaining runs and styling."""
        self._p.flatten_fields()

        if end == -1:
            end = len(self.text)
        assert end > start and end <= len(self.text)

        # Check a special case
        # where both start and end fall in a single run.
        runstart = 0
        for run in self.runs:
            runend = runstart + len(run.text)
            if runstart <= start and end <= runend:
                run.text = run.text[:(start-runstart)] \
                    + run.text[(end-runstart):]
                if not run.text:
                    run._r.getparent().remove(run._r)
                return self
            runstart = runend

        # We are removing text spanning multiple runs.
        runstart = 0
        runidx = 0
        while runidx < len(self.runs) and end > start:
            run = self.runs[runidx]
            runend = runstart + len(run.text)
            to_del = None
            if start <= runstart and runend <= end:
                to_del = run
            else:
                if runstart <= start < runend:
                    _, to_del = run.split(start - runstart)
                if runstart < end <= runend:
                    if to_del:
                        run = to_del
                        split_pos = end - start
                        runidx += 1
                    else:
                        split_pos = end - runstart
                    to_del, _ = run.split(split_pos)
                else:
                    runidx += 1
            if to_del:
                runstart = runend - len(to_del.text)
                end -= len(to_del.text)
                to_del._r.getparent().remove(to_del._r)
            else:
                runstart = runend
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
        this paragraph.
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
        self._cache = {}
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

    def replace_char(self, oldch, newch):
        """
        Replaces all occurences of oldch character with newch.
        """
        return self._replace_run_texts(lambda text: text.replace(oldch, newch))

    def replace_chars(self, *replacement_pairs):
        """
        *replacement_pairs is tuples of (oldch, newch)

        Replaces all occurances of each replacement pair's oldch with the newch.
        """
        def replace(text):
            for oldch, newch in replacement_pairs:
                text = text.replace(oldch, newch)
            return text
        return self._replace_run_texts(replace)

    def _replace_run_texts(self, replace):
        """
        Give each run the text that *replace* makes of its text. Only a run
        whose text changes gets new text, and the fields of the paragraph are
        turned into their results only when one does.
        """
        changes = []
        for run in self.runs:
            text = run.text
            new_text = replace(text)
            if new_text != text:
                changes.append((run, new_text))
        if changes:
            self._p.flatten_fields()
            for run, new_text in changes:
                run.text = new_text
        return self

    def insert_text(self, position, new_text):
        """
        Inserts text at a given position.
        """
        if not new_text:
            return self
        self._p.flatten_fields()
        runend = 0
        runstart = 0
        for run in self.runs:
            runstart = runend
            runend += len(run.text)
            if runend >= position:
                run.text = run.text[:(position-runstart)] \
                    + new_text + run.text[(position-runstart):]
                break
        return self

    def replace_text(self, old_text, new_text):
        """
        Replace all occurences of old_text with new_text. Keep runs formatting.
        old_text can span multiple runs.
        new_text is added to the run where old_text starts.
        """
        assert new_text
        assert old_text
        if old_text not in self.text:
            return self
        self._p.flatten_fields()
        startpos = 0
        while startpos < len(self.text):
            try:
                old_start = startpos + self.text[startpos:].index(old_text)
                startpos = old_start + len(old_text)
            except ValueError:
                break

            self.remove_text(start=old_start, end=startpos)\
                .insert_text(old_start, new_text)
        return self

    def lstrip(self, chars=None):
        """
        Left strip paragraph text.
        """
        return self._strip_runs(lambda text: text.lstrip(chars))

    def rstrip(self, chars=None):
        """
        Right strip paragraph text.
        """
        return self._strip_runs(lambda text: text.rstrip(chars), last_first=True)

    def _strip_runs(self, strip, last_first=False):
        """
        Give each run the text that *strip* makes of its text, up to the first
        run with some text left or with a note reference. Remove the runs left
        empty, but not a picture or a field mark, which have no text. The
        fields are turned into their results only when some text changes.
        """
        runs = self.runs
        for run in reversed(runs) if last_first else runs:
            text = run.text
            stripped = strip(text)
            if stripped != text:
                if self._p.has_fields:
                    self._p.flatten_fields()
                    return self._strip_runs(strip, last_first)
                run.text = stripped
            if stripped or run.footnote_reference_ids or run.endnote_reference_ids:
                break
            if not run._r.has_picture_or_field_mark:
                run._r.getparent().remove(run._r)
        return self

    def strip(self, chars=None):
        """
        Strips paragraph text.
        """
        return self.lstrip(chars).rstrip(chars)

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
                if getattr(source, 'first_line_indent', None) is not None:
                    first_line_indent = getattr(source, 'first_line_indent')
                if getattr(source, 'left_indent', None) is not None:
                    left_indent = getattr(source, 'left_indent')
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
        c._cache = {}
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
