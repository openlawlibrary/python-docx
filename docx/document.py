# encoding: utf-8

"""|Document| and closely related objects"""

from __future__ import absolute_import, division, print_function, unicode_literals

from .blkcntnr import BlockItemContainer
from collections import OrderedDict

from docx.bookmark import Bookmarks
from .enum.section import WD_SECTION
from .enum.text import WD_BREAK
from .oxml.notes import note_reference_marks
from .oxml.ns import qn
from .oxml.shared import unlink_controls
from .oxml.text.paragraph import flatten_fields
from .section import Section, Sections
from .shared import ElementProxy, Emu, lazyproperty


class Document(ElementProxy):
    """WordprocessingML (WML) document.

    Not intended to be constructed directly. Use :func:`docx.Document` to open or create
    a document.
    """

    # __slots__ = ('_part', '__body', '_bookmarks')

    def __init__(self, element, part):
        super(Document, self).__init__(element)
        self._part = part
        self.__body = None

    def add_heading(self, text="", level=1):
        """Return a heading paragraph newly added to the end of the document.

        The heading paragraph will contain *text* and have its paragraph style
        determined by *level*. If *level* is 0, the style is set to `Title`. If *level*
        is 1 (or omitted), `Heading 1` is used. Otherwise the style is set to `Heading
        {level}`. Raises |ValueError| if *level* is outside the range 0-9.
        """
        if not 0 <= level <= 9:
            raise ValueError("level must be in range 0-9, got %d" % level)
        style = "Title" if level == 0 else "Heading %d" % level
        return self.add_paragraph(text, style)

    def add_page_break(self):
        """Return newly |Paragraph| object containing only a page break."""
        paragraph = self.add_paragraph()
        paragraph.add_run().add_break(WD_BREAK.PAGE)
        return paragraph

    def add_paragraph(self, text='', style=None, prev_p=None, ilvl=None):
        """
        Return a paragraph newly added to the end of the document, populated
        with *text* and having paragraph style *style*. *text* can contain
        tab (``\\t``) characters, which are converted to the appropriate XML
        form for a tab. *text* can also include newline (``\\n``) or carriage
        return (``\\r``) characters, each of which is converted to a line
        break. If paragraph is part of numbered list then ``prev_p`` (previous para)
        and ``ilvl``(indentation level) should be specified.
        """
        return self._body.add_paragraph(text, style, prev_p, ilvl)

    def add_picture(self, image_path_or_stream, width=None, height=None):
        """
        Return a new picture shape added in its own paragraph at the end of
        the document. The picture contains the image at
        *image_path_or_stream*, scaled based on *width* and *height*. If
        neither width nor height is specified, the picture appears at its
        native size. If only one is specified, it is used to compute
        a scaling factor that is then applied to the unspecified dimension,
        preserving the aspect ratio of the image. The native size of the
        picture is calculated using the dots-per-inch (dpi) value specified
        in the image file, defaulting to 72 dpi if no value is specified, as
        is often the case.
        """
        run = self.add_paragraph().add_run()
        return run.add_picture(image_path_or_stream, width, height)

    def add_section(self, start_type=WD_SECTION.NEW_PAGE):
        """
        Return a |Section| object representing a new section added at the end
        of the document. The optional *start_type* argument must be a member
        of the :ref:`WdSectionStart` enumeration, and defaults to
        ``WD_SECTION.NEW_PAGE`` if not provided.
        """
        new_sectPr = self._element.body.add_section_break()
        new_sectPr.start_type = start_type
        return Section(new_sectPr, self._part)

    def add_table(self, rows, cols, style=None):
        """
        Add a table having row and column counts of *rows* and *cols*
        respectively and table style of *style*. *style* may be a paragraph
        style object or a paragraph style name. If *style* is |None|, the
        table inherits the default table style of the document.
        """
        table = self._body.add_table(rows, cols, self._block_width)
        table.style = style
        return table

    def end_bookmark(self, bookmark):
        """
        The :func:`end_bookmark` method is used to end a bookmark. It takes a
        :any:`Bookmark<docx.text.bookmarks.Bookmark>` as input.
        :param obj bookmark: Bookmark object that needs an end.
        """
        return self._body.end_bookmark(bookmark)

    def start_bookmark(self, name):
        """
        The :func:`start_bookmark` method is used to place the start of  a
        bookmark. It requires a name as input.
        :param str name: Bookmark name
        """
        return self._body.start_bookmark(name=name)

    @lazyproperty
    def bookmarks(self):
        """|Bookmarks| object providing access to |Bookmark| objects.
        A bookmark may exist in the main document story, but also in headers,
        footers, footnotes or endnotes. This collection contains all
        bookmarks defined in any of these parts.
        """
        return Bookmarks(self._part)

    @property
    def core_properties(self):
        """
        A |CoreProperties| object providing read/write access to the core
        properties of this document.
        """
        return self._part.core_properties

    @property
    def footnotes(self):
        """
        A |Footnotes| object providing access to footnote elements in this document.
        """
        return self._part.footnotes

    @property
    def endnotes(self):
        """
        A |Endnotes| object providing access to endnote elements in this document.
        """
        return self._part.endnotes

    @property
    def footnote_reference_marks(self):
        """
        A dict of the mark that Word shows for each footnote reference in the
        body, keyed by footnote id, in the order of the references. The mark
        comes from the note properties of the document and of the section,
        not from the id: a document converted from .doc has footnote ids from
        2, where Word shows 1. A reference in a text box has no mark: Word
        does not show it. It is calculated on each access.
        """
        return note_reference_marks(
            self._element.body, self.settings.element, 'footnote')

    @property
    def endnote_reference_marks(self):
        """
        A dict of the mark that Word shows for each endnote reference in the
        body, keyed by endnote id, in the order of the references (i, ii,
        iii by default). See :attr:`footnote_reference_marks`.
        """
        return note_reference_marks(
            self._element.body, self.settings.element, 'endnote')

    @property
    def custom_properties(self):
        """
        A |CustomProperties| object providing read/write access to the custom
        properties of this document.
        """
        return self._part.custom_properties

    @property
    def extended_properties(self):
        """
        An |ExtendedProperties| object providing read/write access to the
        extended properties of this document.
        """
        return self._part.extended_properties

    @property
    def inline_shapes(self):
        """
        An |InlineShapes| object providing access to the inline shapes in
        this document. An inline shape is a graphical object, such as
        a picture, contained in a run of text and behaving like a character
        glyph, being flowed like other text in a paragraph.
        """
        return self._part.inline_shapes

    @property
    def paragraphs(self):
        """
        A list of |Paragraph| instances corresponding to the paragraphs in
        the document, in document order. Note that paragraphs within revision
        marks such as ``<w:ins>`` or ``<w:del>`` do not appear in this list.
        """
        return self._body.paragraphs

    @property
    def part(self):
        """
        The |DocumentPart| object of this document.
        """
        return self._part

    def save(self, path_or_stream):
        """
        Save this document to *path_or_stream*, which can be either a path to
        a filesystem location (a string) or a file-like object.
        """
        self._part.save(path_or_stream)

    @property
    def sections(self):
        """|Sections| object providing access to each section in this document."""
        return Sections(self._element, self._part)

    @property
    def settings(self):
        """
        A |Settings| object providing access to the document-level settings
        for this document.
        """
        return self._part.settings

    @property
    def styles(self):
        """
        A |Styles| object providing access to the styles in this document.
        """
        return self._part.styles

    def add_sdt(self, tag_name):
        return self._body.add_sdt(tag_name)

    @property
    def sdts(self):
        """
        A list of |SdtBase| children instances in this document.
        """
        return self._body.sdts

    @property
    def sdts_all(self):
        """
        A list of |SdtBase| descendants instances in this document.
        """
        return self._body.sdts_all

    @property
    def tables(self):
        """
        A list of |Table| instances corresponding to the tables in the
        document, in document order. Note that only tables appearing at the
        top level of the document appear in this list; a table nested inside
        a table cell does not appear. A table within revision marks such as
        ``<w:ins>`` or ``<w:del>`` will also not appear in the list.
        """
        return self._body.tables

    def unlink_controls(self):
        """
        Make each content control show the text in it, and not data from
        elsewhere, such as the title of the document. That is what *force* of
        an edit does for one control. Call it before edits of a document that
        will not be saved, or that should not follow the data any more.
        """
        for part in self._part.package.iter_parts():
            element = getattr(part, 'element', None)
            if element is not None:
                unlink_controls(element.iter(qn('w:sdt')), force=True)

    def flatten_fields(self):
        """
        Replace each field with the text it shows, such as a page number or a
        table of contents. Word does not update that text any more. That is
        what *force* of an edit does in one paragraph. Call it before edits of
        a document that will not be saved. A field without an end stays, and
        so do the fields in comments, which this library does not read.
        """
        for part in self._part.package.iter_parts():
            element = getattr(part, 'element', None)
            if element is not None:
                flatten_fields(element)

    @property
    def _block_width(self):
        """
        Return a |Length| object specifying the width of available "writing"
        space between the margins of the last section of this document.
        """
        section = self.sections[-1]
        return Emu(
            section.page_width - section.left_margin - section.right_margin
        )

    @property
    def _body(self):
        """
        The |_Body| instance containing the content for this document.
        """
        if self.__body is None:
            self.__body = _Body(self._element.body, self)
        return self.__body


class _Body(BlockItemContainer):
    """
    Proxy for ``<w:body>`` element in this document, having primarily a
    container role.
    """
    def __init__(self, body_elm, parent):
        super(_Body, self).__init__(body_elm, parent)
        self._body = body_elm

    def clear_content(self):
        """
        Return this |_Body| instance after clearing it of all content.
        Section properties for the main document story, if present, are
        preserved.
        """
        self._body.clear_content()
        return self

    @property
    def sdts_all(self):
        """
        The controls in the headers and footers of the document, then those
        in the body, by name.
        """
        sdts = OrderedDict()
        for section in self._parent.sections:
            for hdr_ftr in (
                    section.header, section.first_page_header,
                    section.even_page_header, section.footer,
                    section.first_page_footer, section.even_page_footer):
                # to read one that is not there would add it
                if hdr_ftr.is_linked_to_previous:
                    continue
                try:
                    part = hdr_ftr.part
                except KeyError:
                    # a damaged file: the part is not there
                    continue
                # or it is another part, such as the web settings
                if hasattr(part, 'element'):
                    sdts.update(hdr_ftr.sdts_all)
        sdts.update(super(_Body, self).sdts_all)
        return sdts
