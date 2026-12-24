# encoding: utf-8

"""
Custom element classes that correspond to the document part, e.g.
<w:document>.
"""

from .xmlchemy import BaseOxmlElement, ZeroOrOne, ZeroOrMore
from .ns import qn, nsmap


class CT_Document(BaseOxmlElement):
    """
    ``<w:document>`` element, the root element of a document.xml file.
    """
    body = ZeroOrOne('w:body')

    @property
    def sectPr_lst(self):
        """
        Return a list containing a reference to each ``<w:sectPr>`` element
        in the document, in the order encountered.

        A ``w:sectPr`` that a tracked change keeps in ``w:sectPrChange``
        holds the old properties of its section, so it is left out.
        """
        xpath = './/w:pPr/w:sectPr | ./w:body/w:sectPr'
        return self.xpath(xpath)

    @property
    def last_sectPr(self):
        """
        The `w:sectPr` of the last section. It is the last child of the body,
        except in a document that ends another way, so look there first.
        """
        last = next(self.body.iterchildren(reversed=True), None)
        if last is not None and last.tag == qn('w:sectPr'):
            return last
        return self.sectPr_lst[-1]


class CT_Body(BaseOxmlElement):
    """
    ``<w:body>``, the container element for the main document story in
    ``document.xml``.
    """
    sdt = ZeroOrMore('w:sdt', successors=('w:p',))
    bookmarkStart = ZeroOrMore("w:bookmarkStart", successors=("w:sectPr",))
    bookmarkEnd = ZeroOrMore("w:bookmarkEnd", successors=("w:sectPr",))
    p = ZeroOrMore('w:p', successors=('w:sectPr',))
    tbl = ZeroOrMore('w:tbl', successors=('w:sectPr',))
    sectPr = ZeroOrOne('w:sectPr', successors=())

    def add_section_break(self):
        """Return `w:sectPr` element for new section added at end of document.

        The last `w:sectPr` becomes the second-to-last, with the new `w:sectPr` being an
        exact clone of the previous one, except that all header and footer references
        are removed (and are therefore now "inherited" from the prior section).

        A copy of the previously-last `w:sectPr` will now appear in a new `w:p` at the
        end of the document. The returned `w:sectPr` is the sentinel `w:sectPr` for the
        document (and as implemented, *is* the prior sentinel `w:sectPr` with headers
        and footers removed).
        """
        # ---get the sectPr at file-end, which controls last section (sections[-1])---
        sentinel_sectPr = self.get_or_add_sectPr()
        # ---add exact copy to new `w:p` element; that is now second-to last section---
        self.add_p().set_sectPr(sentinel_sectPr.clone())
        # ---remove any header or footer references from "new" last section---
        for hdrftr_ref in sentinel_sectPr.xpath("w:headerReference|w:footerReference"):
            sentinel_sectPr.remove(hdrftr_ref)
        # ---the sentinel `w:sectPr` now controls the new last section---
        return sentinel_sectPr

    def insert_element_before(self, elm, *tagnames):
        """
        Override of the `BaseOxmlElement` method, which the generated
        `_insert_p()`, `_insert_tbl()` etc. call. Most elements go before the
        `w:sectPr` at the end of the body, so look for it from the end, not
        past all the content.
        """
        sectPr = None
        if tagnames == ('w:sectPr',):
            for child in self.iterchildren(reversed=True):
                if child.tag != qn('w:sectPr'):
                    break
                sectPr = child
        if sectPr is None:
            return super(CT_Body, self).insert_element_before(elm, *tagnames)
        sectPr.addprevious(elm)
        return elm

    def clear_content(self):
        """
        Remove all content child elements from this <w:body> element. Leave
        the <w:sectPr> element if it is present.
        """
        if self.sectPr is not None:
            content_elms = self[:-1]
        else:
            content_elms = self[:]
        for content_elm in content_elms:
            self.remove(content_elm)

