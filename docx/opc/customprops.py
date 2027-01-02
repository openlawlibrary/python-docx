# encoding: utf-8

"""
The :mod:`pptx.packaging` module coheres around the concerns of reading and
writing presentations to and from a .pptx file.
"""

from __future__ import (
    absolute_import, division, print_function, unicode_literals
)

import math
import numbers

from lxml import etree

NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

#: What reads each type of a value (22.4.2). The other types are text.
_READERS = dict.fromkeys(
    ('i1', 'i2', 'i4', 'i8', 'int', 'ui1', 'ui2', 'ui4', 'ui8', 'uint'), int)
_READERS.update(dict.fromkeys(('r4', 'r8', 'decimal'), float))
_READERS['bool'] = lambda text: text in ('1', 'true')


def _type_and_text(value):
    """
    Return the type that Word gives *value*, and its text. Raise
    |TypeError| for a value that is not text, a number or a bool.
    """
    if isinstance(value, bool):
        return 'bool', '1' if value else '0'
    if isinstance(value, numbers.Integral):
        # an i4 has 32 bits; Word writes a larger number as r8
        fits = -2 ** 31 <= value < 2 ** 31
        if not fits and float(value) != value:
            raise ValueError('%d has more digits than an r8 can hold' % value)
        return 'i4' if fits else 'r8', str(int(value))
    if isinstance(value, numbers.Real):
        if not math.isfinite(value):
            raise ValueError('%s cannot be stored in a property' % value)
        return 'r8', repr(float(value))
    if value is None or isinstance(value, str):
        return 'lpwstr', value
    raise TypeError(
        'a property is text, a number or a bool, not %s' % type(value))


class CustomProperties(object):
    """
    Corresponds to part named ``/docProps/custom.xml``, containing the custom
    document properties for this document package.
    """
    def __init__(self, element):
        self._element = element

    def __getitem__(self, item):
        prop = self.lookup(item)
        if prop is None:
            return None
        elm = prop[0]
        read = _READERS.get(etree.QName(elm).localname)
        try:
            return read(elm.text) if read is not None else elm.text
        except (TypeError, ValueError):
            return elm.text

    def __setitem__(self, key, value):
        type_, text = _type_and_text(value)
        # this raises for text that XML cannot hold, before anything changes
        elm = self._element.makeelement(
            '{%s}%s' % (NS_VT, type_), nsmap={'vt': NS_VT})
        elm.text = text
        prop = self.lookup(key)
        if prop is None:
            ids = [int(other.get('pid')) for other in self._element]
            prop = self._element.makeelement('property')
            prop.set('name', key)
            prop.set('fmtid', '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}')
            prop.set('pid', str(max(ids + [1]) + 1))
            self._element.append(prop)
        elif (type_ == 'lpwstr'
              and etree.QName(prop[0]).localname not in _READERS):
            # a type that is read as text, such as a date, stays
            prop[0].text = text
            return
        prop[:] = [elm]

    def __iter__(self):
        """
        Generate the names of the properties, as a dict does. Without this,
        Python would call ``__getitem__`` with 0, 1, 2 and so on, for ever.
        """
        return (prop.get('name') for prop in self._element)

    def __len__( self ):
        return len(self._element)

    def lookup(self, item):
        for child in self._element :
            if child.get("name") == item :
                return child
        return None
