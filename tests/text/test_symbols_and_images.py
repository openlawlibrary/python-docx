# encoding: utf-8

"""
Test suite for the symbols and the pictures of a |Paragraph|, on real XML.
"""

from __future__ import absolute_import, print_function, unicode_literals

import base64
import io
import warnings
import zipfile

import pytest
from lxml import etree

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from ..unitutil.file import test_file


class DescribeSymbol(object):

    @pytest.mark.parametrize('font, char, expected', [
        ('WP TypographicSymbols', '0027', '\u00a7'),
        ('WP TypographicSymbols', '0040', '\u201d'),
        ('WP TypographicSymbols', '0041', '\u201c'),
        ('WP TypographicSymbols', '0042', '\u2013'),
        ('WP TypographicSymbols', '0043', '\u2014'),
        ('WP TypographicSymbols', '003D', '\u2019'),
        ('WP TypographicSymbols', '003d', '\u2019'),
        ('WP TypographicSymbols', '0021', '\u00b0'),
        ('WP TypographicSymbols', '0059', '\u2026'),
        ('WP IconicSymbolsA',     'F046', '\u260e'),
        ('WP Phonetic',           'F05F', 'C'),
        ('Symbol',                'F0B0', '\u00b0'),
    ])
    def it_is_read_as_the_character_that_it_shows(self, font, char, expected):
        paragraph = _paragraph(_run('a') + _symbol(font, char) + _run('b'))
        with warnings.catch_warnings():
            warnings.simplefilter('error')
            assert paragraph.text == 'a%sb' % expected

    @pytest.mark.parametrize('font, char', [
        ('WP TypographicSymbols', '0013'),
        ('Some Font',             '0027'),
    ])
    def it_is_read_as_its_code_with_a_warning_if_it_is_not_known(
            self, font, char):
        # Word shows a character: an apostrophe for 0027 in Calibri. A caller
        # can find the code in the text, so it stays until callers can change.
        paragraph = _paragraph(_symbol(font, char))
        with pytest.warns(UserWarning) as warned:
            assert paragraph.text == '\\u' + char
        (warning,) = warned
        assert "Symbol <%s> is not supported in font '%s'" % (
            char, font) in str(warning.message)

    def it_can_be_added_to_a_run(self):
        paragraph = Document().add_paragraph('a')
        paragraph.runs[0].add_symbol('0027', 'WP TypographicSymbols')
        assert paragraph._p.xpath('.//w:sym/@w:char') == ['0027']
        assert paragraph.text == 'a\u00a7'


class DescribeParagraph_image_parts(object):

    def it_has_each_embedded_picture_in_order(self):
        paragraph = Document().add_paragraph('a')
        paragraph.add_run().add_picture(test_file('monty-truth.png'))
        paragraph.add_run('b').add_picture(test_file('python-icon.jpeg'))
        parts = paragraph.image_parts
        assert [part.content_type for part in parts] == [
            'image/png', 'image/jpeg']
        assert parts[0].blob == _blob('monty-truth.png')

    def it_is_empty_if_there_is_no_picture(self):
        assert Document().add_paragraph('a').image_parts == []

    def it_has_the_pictures_of_a_document_in_one_xml_file(self):
        document = Document()
        document.add_paragraph('a').add_run().add_picture(
            test_file('monty-truth.png'))
        paragraph = Document(word_open_xml=_flat_xml(document)).paragraphs[0]
        assert paragraph.text == 'a'
        (part,) = paragraph.image_parts
        assert part.content_type == 'image/png'
        assert part.blob == _blob('monty-truth.png')


def _blob(filename):
    with open(test_file(filename), 'rb') as f:
        return f.read()


def _stream(document):
    stream = io.BytesIO()
    document.save(stream)
    stream.seek(0)
    return stream


def _flat_xml(document):
    """Return *document* as Word saves it in one XML file ("Flat OPC")."""
    parts = []
    with zipfile.ZipFile(_stream(document)) as package:
        types = etree.fromstring(package.read('[Content_Types].xml'))
        type_of = {
            t.get('PartName') or t.get('Extension'): t.get('ContentType')
            for t in types}
        for name in package.namelist():
            if name == '[Content_Types].xml':
                continue
            blob, partname = package.read(name), '/' + name
            if name.endswith(('.xml', '.rels')):
                root = etree.fromstring(blob)
                content = '<pkg:xmlData>%s</pkg:xmlData>' % etree.tostring(
                    root, encoding='unicode')
            else:
                content = '<pkg:binaryData>%s</pkg:binaryData>' % (
                    base64.b64encode(blob).decode('ascii'))
            content_type = type_of.get(partname) or type_of[
                name.rsplit('.', 1)[-1]]
            parts.append('<pkg:part pkg:name="%s" pkg:contentType="%s">%s'
                         '</pkg:part>' % (partname, content_type, content))
    return (
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/'
        'xmlPackage">%s</pkg:package>' % ''.join(parts))


def _paragraph(content):
    """Return a paragraph of a new document with the XML *content*."""
    paragraph = Document().add_paragraph()
    xml = '<w:p %s>%s</w:p>' % (nsdecls('w', 'a', 'wp'), content)
    for child in list(parse_xml(xml)):
        paragraph._p.append(child)
    return paragraph


def _run(text):
    return '<w:r><w:t>%s</w:t></w:r>' % text


def _symbol(font, char):
    return '<w:r><w:sym w:font="%s" w:char="%s"/></w:r>' % (font, char)
