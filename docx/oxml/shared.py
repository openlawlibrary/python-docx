# encoding: utf-8

"""
Objects shared by modules in the docx.oxml subpackage.
"""

from __future__ import absolute_import

from . import OxmlElement
from .ns import qn
from .simpletypes import ST_DecimalNumber, ST_OnOff, ST_String
from .xmlchemy import BaseOxmlElement, OptionalAttribute, RequiredAttribute

#: What is in one of these was deleted or moved away in a tracked change.
DELETED = (qn('w:del'), qn('w:moveFrom'))
#: The elements in a paragraph, besides a hyperlink, whose runs are runs of the
#: paragraph. Tracked changes are read as accepted.
_RUN_CONTAINERS = tuple(qn(tag) for tag in (
    'w:sdt', 'w:sdtContent', 'w:smartTag', 'w:ins', 'w:moveTo'))


def allow_edit(force, obstacles, reason, remove_obstacles):
    """
    Decide about an edit that Word would undo or that would break an element.
    Without *obstacles* there is nothing to do. Otherwise raise |ValueError|
    with the *reason*, or call *remove_obstacles* if *force* is true, which
    makes the edit possible but loses what the obstacles did. Each method that
    takes *force* leaves the decision to this function.
    """
    if not obstacles:
        return
    if not force:
        raise ValueError(reason)
    remove_obstacles()


def iter_runs(element, return_hyperlinks=False):
    """
    Generate the ``<w:r>`` elements of a paragraph or of an element in one,
    in document order. With *return_hyperlinks*, a ``<w:hyperlink>`` comes in
    place of its runs.
    """
    for child in element:
        if child.tag == qn('w:r'):
            yield child
        elif child.tag == qn('w:hyperlink'):
            if return_hyperlinks:
                yield child
            else:
                yield from iter_runs(child)
        elif child.tag in _RUN_CONTAINERS:
            yield from iter_runs(child, return_hyperlinks)


class CT_DecimalNumber(BaseOxmlElement):
    """
    Used for ``<w:numId>``, ``<w:ilvl>``, ``<w:abstractNumId>`` and several
    others, containing a text representation of a decimal number (e.g. 42) in
    its ``val`` attribute.
    """
    val = RequiredAttribute('w:val', ST_DecimalNumber)

    @classmethod
    def new(cls, nsptagname, val):
        """
        Return a new ``CT_DecimalNumber`` element having tagname *nsptagname*
        and ``val`` attribute set to *val*.
        """
        return OxmlElement(nsptagname, attrs={qn('w:val'): str(val)})


class CT_OnOff(BaseOxmlElement):
    """
    Used for ``<w:b>``, ``<w:i>`` elements and others, containing a bool-ish
    string in its ``val`` attribute, xsd:boolean plus 'on' and 'off'.
    """
    val = OptionalAttribute('w:val', ST_OnOff, default=True)


class CT_String(BaseOxmlElement):
    """
    Used for ``<w:pStyle>`` and ``<w:tblStyle>`` elements and others,
    containing a style name in its ``val`` attribute.
    """
    val = RequiredAttribute('w:val', ST_String)

    @classmethod
    def new(cls, nsptagname, val):
        """
        Return a new ``CT_String`` element with tagname *nsptagname* and
        ``val`` attribute set to *val*.
        """
        elm = OxmlElement(nsptagname)
        elm.val = val
        return elm
