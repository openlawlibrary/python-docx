# encoding: utf-8

"""
Test suite for docx.opc.non_phys_pkg module
"""

from __future__ import absolute_import

from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.non_phys_pkg import StrPkgReader
from docx.opc.pkgreader import _ContentTypeMap


PNG_1X1 = (
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwAD'
    'hgGAWjR9awAAAABJRU5ErkJggg=='
)


class DescribeStrPkgReader(object):

    def it_can_get_the_content_types_xml(self):
        pkg_reader = StrPkgReader(
            '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006'
            '/xmlPackage">'
            '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="%s">'
            '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats'
            '.org/package/2006/relationships"/></pkg:xmlData></pkg:part>'
            '<pkg:part pkg:name="/word/document.xml" pkg:contentType="%s">'
            '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats'
            '.org/wordprocessingml/2006/main"><w:body/></w:document>'
            '</pkg:xmlData></pkg:part>'
            '<pkg:part pkg:name="/word/media/image1.png" pkg:contentType="%s">'
            '<pkg:binaryData>%s</pkg:binaryData></pkg:part>'
            '</pkg:package>' % (CT.OPC_RELATIONSHIPS, CT.WML_DOCUMENT_MAIN, CT.PNG, PNG_1X1)
        )

        ct_map = _ContentTypeMap.from_xml(pkg_reader.content_types_xml)

        assert dict(ct_map._defaults) == {
            'rels': CT.OPC_RELATIONSHIPS, 'xml': CT.XML, 'png': CT.PNG
        }
        assert dict(ct_map._overrides) == {
            '/_rels/.rels': CT.OPC_RELATIONSHIPS,
            '/word/document.xml': CT.WML_DOCUMENT_MAIN,
        }
