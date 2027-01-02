"""
Custom element classes that represent content control
elements within the document. Since there are four
types of `sdt` and `sdtContent` elements and types
for each part of the document (block, cell, row and run).
`Base` represents single element and element type covering
all occurrences of `w:sdt` within the document.
"""

from .blkcntnr import CT_BlockContainer
from .xmlchemy import BaseOxmlElement, ZeroOrOne, ZeroOrMore
from .ns import nsmap, qn
from .shared import DELETED

_P = qn('w:p')
_R = qn('w:r')


class CT_SdtBase(BaseOxmlElement):
    """
    ``<w:sdt>`` structured document tag element (content control)
    specifies content control elements on any level of document.
    """
    _tag_seq = ('w:sdtPr', 'w:sdtEndPr', 'w:sdtContent')

    sdtPr = ZeroOrOne('w:sdtPr', successors=_tag_seq[1:])
    sdtEndPr = ZeroOrOne('w:sdtEndPr', successors=_tag_seq[2:])
    sdtContent = ZeroOrOne('w:sdtContent', successors=())

    del _tag_seq

    @property
    def name(self):
        sdtPr = self.sdtPr
        return None if sdtPr is None else sdtPr.name

    @property
    def shows_placeholder(self):
        """True if the content is the placeholder text, not real content."""
        sdtPr = self.sdtPr
        placeholder = None if sdtPr is None else sdtPr.active_placeholder
        return placeholder is not None and placeholder.val

class CT_SdtPr(BaseOxmlElement):
    """
    ``<w:sdtPr>`` represents property element of ``<w:sdt>`` (content control).
    """
    _tag_seq = (
        'w:rPr', 'w:alias', 'w:tag', 'w:id', 'w:lock', 'w:placeholder',
        'w:temporary', 'w:showingPlcHdr', 'w:dataBinding', 'w:label',
        'w:tabIndex', 'w:equation', 'w:comboBox', 'w:date', 'w:docPartObj',
        'w:docPartList', 'w:dropDownList', 'w:picture', 'w:richText', 'w:text',
        'w:citation', 'w:group', 'w:bibliography'
    )
    rPr = ZeroOrOne('w:rPr', successors=_tag_seq[1:])
    alias = ZeroOrOne('w:alias', successors=_tag_seq[2:])
    tag_name = ZeroOrOne('w:tag', successors=_tag_seq[3:])
    lock = ZeroOrOne('w:lock', successors=_tag_seq[5:])
    placeholder = ZeroOrOne('w:placeholder', successors=_tag_seq[6:])
    temporary = ZeroOrOne('w:temporary', successors=_tag_seq[7:])
    active_placeholder = ZeroOrOne('w:showingPlcHdr', successors=_tag_seq[8:])
    del _tag_seq

    @property
    def name(self):
        try:
            return self.tag_name.get('{%s}val' % nsmap['w'])
        except AttributeError:
            return None

    @name.setter
    def name(self, tag_name):
        tag = self._add_tag_name()
        tag.set('{%s}val' % nsmap['w'], tag_name)

    @property
    def alias_val(self):
        """The title of the control, or |None| if it has none."""
        alias = self.alias
        return alias.get('{%s}val' % nsmap['w']) if alias is not None else None

    @alias_val.setter
    def alias_val(self, alias_name):
        alias = self._add_alias()
        alias.set('{%s}val' % nsmap['w'], alias_name)


class CT_SdtContentBase(CT_BlockContainer):
    """
    ``<w:sdtContent>`` represents content within ``<w:sdt>`` (content control).'
    It contains all paragraphs within the content control.
    """
    r = ZeroOrMore('w:r')

    def iter_runs(self):
        """
        Generate the runs, with tracked changes read as accepted.
        """
        return _iter_shown(self, _R)

    @property
    def runs_of_lines(self):
        """
        A list with the runs of each paragraph, also of those in a table or
        in another control. A control in a paragraph has one such list.
        """
        lines = [list(_iter_shown(p, _R)) for p in _iter_shown(self, _P)]
        return lines or [list(self.iter_runs())]


def _iter_shown(element, tag):
    """
    Generate the outermost elements in *element* with the *tag*, without those
    that were deleted or moved away. What is in a run, such as a text box, is
    not text of the control.
    """
    for child in element:
        if child.tag == tag:
            yield child
        elif child.tag != _R and child.tag not in DELETED:
            yield from _iter_shown(child, tag)
