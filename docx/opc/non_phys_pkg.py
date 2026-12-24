# encoding: utf-8

"""
Provides a general interface to a *non-physical* OPC package, such as a zip file.
"""

from __future__ import absolute_import

import base64
from collections import namedtuple

from .packuri import PackURI
from .pkgwriter import _ContentTypesItem


_PartMeta = namedtuple('_PartMeta', ('partname', 'content_type'))


class StrPkgReader(object):
    """
    Implements |PkgReader| interface for an OPC package contained in a string.
    """
    def __init__(self, xml_str):
        super().__init__()
        self._xml_str = xml_str

    def blob_for(self, pack_uri):
        """
        Return contents of "file" corresponding to *pack_uri* in package
        string.
        """
        image_part = '/word/media/image' in pack_uri
        pkg_part_start_tag = '<pkg:part pkg:name="' + pack_uri
        pkg_xml_start_tag = '<pkg:binaryData>' \
                            if image_part else '<pkg:xmlData>'
        pkg_xml_end_tag = '</' + pkg_xml_start_tag[1:]

        pkg_start_pos = self._xml_str.find(pkg_part_start_tag)
        if pkg_start_pos >= 0:
            pkg_xml_start_pos = self._xml_str.find(
                pkg_xml_start_tag[:-1], pkg_start_pos
            )
            if pkg_xml_start_pos >= 0:
                pkg_xml_start_pos += len(pkg_xml_start_tag) - 1
                if self._xml_str[pkg_xml_start_pos] == '>':
                    pkg_xml_start_pos += 1
                else:
                    pkg_xml_start_pos = self._xml_str.find('>', pkg_xml_start_pos) + 1
                pkg_end_pos = self._xml_str.find( pkg_xml_end_tag, pkg_xml_start_pos)
                if pkg_end_pos >= 0:
                    blob = self._xml_str[pkg_xml_start_pos:pkg_end_pos]
                    if image_part:
                        blob = base64.b64decode(blob)
                    return blob
        return None

    def close(self):
        """
        Provides interface consistency with |ZipFileSystem|, but does
        nothing, since a string doesn't need closing.
        """
        pass

    @property
    def content_types_xml(self):
        """
        Return the `[Content_Types].xml` blob from the package, made from
        the name and content type of each ``<pkg:part>``.
        """
        parts = [
            _PartMeta(PackURI(part_name), content_type)
            for part_name, content_type in self._get_pkg_meta()
        ]
        return _ContentTypesItem.from_parts(parts).blob

    def _get_pkg_meta(self):
        pkg_meta = []
        i = 0
        while i >= 0:
            pkg_name, i = self._harvest_substring('pkg:name="', '"', i)
            if i >= 0:
                pkg_content_type, i = self._harvest_substring(
                    'pkg:contentType="', '"', i
                )
                if i >= 0:
                    pkg_meta.append((pkg_name, pkg_content_type))
        return pkg_meta

    def _harvest_substring(self, str_start, str_end, i):
        value = None
        str_start_pos = self._xml_str.find(str_start, i)
        if str_start_pos >= 0:
            str_start_pos += len(str_start)
            str_end_pos = self._xml_str.find(str_end, str_start_pos)
            if str_end_pos >= 0:
                value = self._xml_str[str_start_pos:str_end_pos]
                i = str_end_pos
        else:
            i = -1
        return value, i

    def rels_xml_for(self, source_uri):
        """
        Return rels item XML for source with *source_uri*, or None if the
        item has no rels item.
        """
        rels_xml = self.blob_for(source_uri.rels_uri)

        return rels_xml
