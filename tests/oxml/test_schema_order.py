# encoding: utf-8

"""
Checks each child element that a custom element class declares against the
schema in ``ref/xsd/wml.xsd``: a child must be added where the schema allows
it, whichever other children are there. Word can refuse to open a document
with a child in the wrong place.
"""

from __future__ import absolute_import, print_function, unicode_literals

import os
from collections import defaultdict

import pytest
from lxml import etree

from docx import oxml
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap

_XSD_PATH = os.path.join(
    os.path.dirname(__file__), '..', '..', 'ref', 'xsd', 'wml.xsd')
_XS = '{http://www.w3.org/2001/XMLSchema}'
_W = '{%s}' % nsmap['w']


class _Schema(object):
    """The order in which the schema allows the children of each element."""

    def __init__(self, path):
        root = etree.parse(path).getroot()
        self._types = {t.get('name'): t for t in root.iter(_XS + 'complexType')}
        self._groups = {g.get('name'): g for g in root.findall(_XS + 'group')}
        self._types_of = defaultdict(set)
        for element in root.iter(_XS + 'element'):
            if element.get('name') and element.get('type') in self._types:
                self._types_of[element.get('name')].add(element.get('type'))

    def content_models(self, name):
        """
        For each type that the element *name* can have, a dict of the places
        that each of its children can have. Children with the same place can
        be in any order.
        """
        models = []
        for type_name in sorted(self._types_of[name]):
            places = defaultdict(list)
            self._add_places(self._types[type_name], places, [0], False)
            models.append(places)
        return models

    def _add_places(self, node, places, last, in_choice):
        for child in node.iterchildren(tag=etree.Element):
            tag = child.tag.replace(_XS, '')
            if tag in ('element', 'choice') and not in_choice:
                last[0] += 1
            if tag == 'element' and child.get('name'):
                places[child.get('name')].append(last[0])
            elif tag == 'group':
                self._add_places(
                    self._groups[child.get('ref')], places, last, in_choice)
            elif tag == 'choice':
                self._add_places(child, places, last, True)
            elif tag == 'extension':
                if child.get('base') in self._types:
                    self._add_places(
                        self._types[child.get('base')], places, last, in_choice)
                self._add_places(child, places, last, in_choice)
            elif tag in ('sequence', 'complexContent'):
                self._add_places(child, places, last, in_choice)


def _declared_children():
    """
    Yield (tag, child, child tag) for each child that a class can add to the
    ``w:`` element that it is registered for.
    """
    lookup = oxml.element_class_lookup.get_namespace(nsmap['w'])
    for name, cls in sorted(lookup.items()):
        tag = name.decode('utf-8')
        for method in dir(cls):
            child = method.replace('_insert_', '', 1)
            if method.startswith('_insert_') and hasattr(cls, '_new_' + child):
                try:
                    new = getattr(OxmlElement('w:' + tag), '_new_' + child)()
                except AttributeError:  # its test fails for the same reason
                    yield tag, child, child
                else:
                    yield tag, child, new.tag.replace(_W, '')


SCHEMA = _Schema(_XSD_PATH)
CHILDREN = list(_declared_children())


class DescribeSchemaOrder(object):

    def it_finds_the_declared_children(self):
        assert ('p', 'pPr', 'pPr') in CHILDREN
        assert ('tblCellMar', 't', 'top') in CHILDREN
        assert len(CHILDREN) > 100

    @pytest.mark.parametrize(
        'tag, child, child_tag', CHILDREN, ids=lambda value: value)
    @pytest.mark.fails_for(
        cases=[
            'body-sdt-sdt', 'lvl-lvlText-lvlText', 'lvl-numFmt-numFmt', 'lvl-pPr-pPr',
            'lvl-start-start', 'lvl-suff-suff', 'p-bookmarkStart-bookmarkStart',
            'p-sdt-sdt', 'r-bookmarkEnd-bookmarkEnd', 'r-bookmarkStart-bookmarkStart',
            'sdtPr-active_placeholder-showingPlcHdr', 'sdtPr-alias-alias',
            'sdtPr-lock-lock', 'sdtPr-placeholder-placeholder', 'sdtPr-rPr-rPr',
            'sdtPr-tag_name-tag', 'sdtPr-temporary-temporary', 'tblBorders-b-bottom',
            'tblBorders-l-left', 'tblBorders-t-top', 'tblCellMar-b-bottom',
            'tblCellMar-l-left', 'tblCellMar-t-top', 'tc-tbl-tbl', 'tcBorders-b-bottom',
            'tcBorders-l-left', 'tcBorders-t-top',
        ],
        raises=(AssertionError, AttributeError, TypeError),
        reason='a child element is added in the wrong place')
    def it_adds_a_child_where_the_schema_allows_it(self, tag, child, child_tag):
        models = [m for m in SCHEMA.content_models(tag) if child_tag in m]
        assert models, 'the schema does not allow it'
        wrong = [
            {other for other in model if not _is_in_order(
                tag, child, other, model[child_tag], model[other])}
            for model in models]
        # an element with more than one type, such as w:sdt, needs only one
        assert set() in wrong, wrong


def _is_in_order(tag, child, other, places, other_places):
    """
    True if the *child* added to an element that has *other* is before or
    after it as their places in the schema allow.
    """
    parent = OxmlElement('w:' + tag)
    parent.append(OxmlElement('w:' + other))
    new = getattr(parent, '_new_' + child)()
    getattr(parent, '_insert_' + child)(new)
    if parent.index(new) == 0:
        return min(places) <= max(other_places)
    return min(other_places) <= max(places)
