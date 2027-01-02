"""
|SdtBase| and closely related objects.
"""

from .oxml.shared import check_not_linked
from .oxml.text.paragraph import clear_runs
from .shared import ElementProxy

from enum import Enum, auto
from .blkcntnr import BlockItemContainer

class SdtType(Enum):
    """
    Initial list of available Structure Document Types
    """
    RICH_TEXT = auto(),
    PLAIN_TEXT = auto(),
    DATE = auto(),
    DROP_DOWN = auto(),


class SdtBase(ElementProxy):
    """
    ``CT_SdtBase`` wrapper object, which contains references to
    parent object, content control content |SdtContentBase|
    and properties objects |SdtPr|.
    """
    def __init__(self, element, parent):
        super(SdtBase, self).__init__(element, parent)
        self.__content = None

    @property
    def _content(self):
        if self.__content is None:
            self.__content = _SdtContentBase(
                self._element.get_or_add_sdtContent(), self)
        return self.__content

    def clear_content(self):
        self._content.clear_content()

    @property
    def properties(self):
        return SdtPr(self._element.sdtPr, self)

    @property
    def is_empty(self):
        return self._element.shows_placeholder or not self._content.has_text

    @property
    def name(self):
        return self._element.name

    def add_sdt(self, tag_name):
        return self._content.add_sdt(tag_name)

    @property
    def sdts(self):
        return self._content.sdts

    def add_paragraph(self, text, style=None):
        return self._content.add_paragraph(text, style)

    @property
    def paragraphs(self):
        return self._content.paragraphs

    def add_table(self, rows, cols, width):
        return self._content.add_table(rows, cols, width)

    @property
    def tables(self):
        return self._content.tables

    @property
    def text(self):
        """
        The text of this control, with a line break between paragraphs.
        """
        return self._content.text

class SdtPr(ElementProxy):
    """
    ``CT_SdtPr`` wrapper object which has references to
    parent object |SdtBase|.
    """
    def __init__(self, element, parent):
        super(SdtPr, self).__init__(element, parent)

    @property
    def tag(self):
        return None if self._element is None else self._element.name

    @property
    def active_placeholder(self):
        return self._element is not None and (
            self._element.getparent().shows_placeholder)

class _SdtContentBase(BlockItemContainer):
    """
    ``CT_SdtContentBase`` wrapper object, which contains references
    to all paragraphs within the content control, and text property.
    """
    def __init__(self, element, parent):
        super(_SdtContentBase, self).__init__(element, parent)

    def clear_content(self):
        """
        Removes all content including placeholder text.
        """
        for element in [self._element] + list(self._element.iter_runs()):
            check_not_linked(element)
        clear_runs(self._element)

    @property
    def has_text(self):
        return any(r.text for r in self._element.iter_runs())

    @property
    def text(self):
        return '\n'.join(
            ''.join(r.text for r in runs)
            for runs in self._element.runs_of_lines)
