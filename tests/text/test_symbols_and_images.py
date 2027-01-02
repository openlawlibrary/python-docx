# encoding: utf-8

"""
Test suite for the symbols and the pictures of a |Paragraph|, on real XML.
"""

from __future__ import absolute_import, print_function, unicode_literals

import base64
import io
import os
import warnings
import zipfile

import pytest

from docx.text.paragraph import Paragraph
from lxml import etree

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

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

    @pytest.mark.parametrize('font, char, expected', [
        ('WP TypographicSymbols', 'F027', '\u00a7'),
        ('Symbol',                '00B0', '\u00b0'),
    ])
    @pytest.mark.xfail(
        raises=AssertionError, reason='only one of the two forms of a code is known')
    @pytest.mark.filterwarnings('ignore:Symbol')
    def it_can_have_its_code_with_or_without_F000_added(
            self, font, char, expected):
        # 17.3.3.30: a code can be stored directly or with F000 added to it.
        # Word shows the same character for both in Symbol and Wingdings.
        assert _paragraph(_symbol(font, char)).text == expected

    @pytest.mark.parametrize('sym', ['<w:sym/>', '<w:sym w:font="Symbol"/>'])
    @pytest.mark.xfail(
        raises=(AttributeError, TypeError), reason='w:char is taken as required')
    def it_can_have_no_code(self, sym):
        # w:char is optional in CT_Sym
        paragraph = _paragraph(_run('a') + '<w:r>%s</w:r>' % sym)
        assert paragraph.text == 'a'


def _vml_paragraph(xml):
    """Return a paragraph with the VML *xml*, which gets a relationship id."""
    paragraph = Document().add_paragraph()
    rId, _ = paragraph.part.get_or_add_image(test_file('monty-truth.png'))
    paragraph._p.append(parse_xml(
        '<w:r %s xmlns:v="urn:schemas-microsoft-com:vml"><w:pict>%s</w:pict>'
        '</w:r>' % (nsdecls('w', 'r'), xml % rId)))
    return paragraph


DRAWING = (
    '<w:r><w:drawing><wp:inline><wp:extent cx="9" cy="9"/>'
    '<wp:docPr id="9" name="Drawing 9" descr="drawing"/><a:graphic>'
    '<a:graphicData uri="%s"/></a:graphic></wp:inline></w:drawing></w:r>')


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

    @pytest.mark.parametrize('place', ['header', 'footnote'])
    @pytest.mark.xfail(
        raises=AssertionError, reason='the picture is looked up in the document part')
    def it_has_a_picture_in_a_header_or_a_note(self, place):
        document = Document()
        if place == 'header':
            paragraph = document.sections[0].header.paragraphs[0]
        else:
            note = document.add_paragraph('a').add_footnote()
            paragraph = note.add_paragraph('')
        paragraph.add_run().add_picture(test_file('monty-truth.png'))
        # the document part can have another part with the same rId
        assert [part.blob for part in paragraph.image_parts] == [
            _blob('monty-truth.png')]

    def it_knows_the_name_of_each_picture(self):
        paragraph = Document().add_paragraph('a')
        paragraph.add_run().add_picture(test_file('monty-truth.png'))
        (part,) = paragraph.image_parts
        (name,) = paragraph._p.xpath('.//wp:docPr/@name')
        assert part._docPr.name == name

    @pytest.mark.xfail(
        raises=IndexError, reason='each drawing is taken to have a picture')
    def it_skips_a_drawing_without_a_picture(self):
        paragraph = _paragraph(DRAWING % (
            'http://schemas.microsoft.com/office/word/2010/'
            'wordprocessingShape'))
        paragraph.add_run().add_picture(test_file('monty-truth.png'))
        paragraph._p.xpath('.//wp:docPr')[1].set('descr', 'picture')
        (part,) = paragraph.image_parts
        assert part.blob == _blob('monty-truth.png')
        assert part.descr == 'picture'

    @pytest.mark.parametrize('kind', ['chart', 'chartex', 'diagram'])
    @pytest.mark.xfail(
        raises=IndexError, reason='not every picture of a paragraph is found')
    def it_raises_for_a_chart_or_a_diagram(self, kind):
        paragraph = _paragraph(DRAWING % (
            'http://schemas.openxmlformats.org/drawingml/2006/' + kind))
        with pytest.raises(NotImplementedError, match='chart or a diagram'):
            paragraph.image_parts

    @pytest.mark.parametrize('run', [
        '<w:pict>%s</w:pict>',
        '<w:object>%s</w:object>',
        # only the fallback has a picture
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/'
        'markup-compatibility/2006"><mc:Choice Requires="wps"/>'
        '<mc:Fallback><w:pict>%s</w:pict></mc:Fallback>'
        '</mc:AlternateContent>',
    ])
    @pytest.mark.xfail(
        raises=ValueError, reason='not every picture of a paragraph is found')
    def it_has_a_picture_in_the_older_form(self, run):
        paragraph = Document().add_paragraph()
        rId, _ = paragraph.part.get_or_add_image(test_file('monty-truth.png'))
        paragraph._p.append(parse_xml('<w:r %s>%s</w:r>' % (
            nsdecls('w', 'r'), run % (
                '<v:shape xmlns:v="urn:schemas-microsoft-com:vml" alt="old">'
                '<v:imagedata r:id="%s"/></v:shape>' % rId))))
        (part,) = paragraph.image_parts
        assert (part.blob, part.descr) == (_blob('monty-truth.png'), 'old')
        part.descr = 'new'
        assert part.descr == 'new' and 'alt="new"' in paragraph._p.xml

    @pytest.mark.parametrize('own, expected', [('own', 'own'), (None, 'group')])
    @pytest.mark.parametrize(
        'picture', ['imagedata', 'fill type="frame"', 'fill type="tile"'])
    @pytest.mark.xfail(
        raises=ValueError, reason='not every picture of a paragraph is found')
    def it_has_a_picture_of_a_group_in_the_older_form(
            self, picture, own, expected):
        paragraph = _vml_paragraph(
            '<v:group alt="group"><v:shape><v:%s r:id="%%s"/><v:fill/>'
            '<v:fill type="pattern"/>'
            '</v:shape></v:group>' % picture)
        (part,) = paragraph.image_parts
        if own is not None:
            part.descr = own
        assert paragraph.image_parts[0].descr == expected

    @pytest.mark.xfail(
        raises=AssertionError, reason='not every picture of a paragraph is found')
    def it_has_no_description_of_a_group_around_its_text_box(self):
        paragraph = _vml_paragraph(
            '<v:group alt="outer"><v:shape><v:textbox><w:txbxContent><w:p><w:r>'
            '<w:pict><v:shape><v:imagedata r:id="%s"/></v:shape></w:pict>'
            '</w:r></w:p></w:txbxContent></v:textbox></v:shape></v:group>')
        assert paragraph.image_parts == []
        inner = Paragraph(
            paragraph._p.xpath('.//w:txbxContent/w:p')[0], paragraph._parent)
        assert [part.descr for part in inner.image_parts] == [None]

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='not every picture of a paragraph is found')
    def it_raises_for_a_linked_picture_in_the_older_form(self):
        paragraph = _vml_paragraph(
            '<v:shape><v:imagedata r:href="%s"/></v:shape>')
        with pytest.raises(NotImplementedError, match='link'):
            paragraph.image_parts

    @pytest.mark.parametrize('shape, expected', [
        ('<wps:wsp><wps:cNvPr id="2" name="s" descr="own"/>%s</wps:wsp>', 'own'),
        ('<wps:wsp><wps:cNvPr id="2" name="s"/>%s</wps:wsp>', 'group'),
        # a shape without properties, with those of a picture in its text box
        ('<wps:wsp>%s<wps:txbx><pic:cNvPr id="3" name="t" descr="inner"/>'
         '</wps:txbx></wps:wsp>', 'group'),
        # the fill of the group
        ('<wpg:grpSpPr>%s</wpg:grpSpPr>', 'group'),
    ])
    @pytest.mark.fails_for(
        cases=['<wps:wsp><wps:cNvPr id="2" name="s" descr="own"/>%s</wps:wsp>-own'],
        raises=AssertionError, reason='not every picture of a paragraph is found')
    def it_has_a_picture_that_fills_a_shape_of_a_group(self, shape, expected):
        paragraph = _two_pictures('monty-truth.png', 'python-icon.jpeg')
        rId = next(paragraph._p.iter(qn('a:blip'))).embed
        for run in paragraph.runs:
            paragraph._p.remove(run._r)
        paragraph._p.append(parse_xml(
            '<w:r %s><w:drawing><wp:inline><wp:docPr id="1" name="g" '
            'descr="group"/><a:graphic><a:graphicData uri="group"><wpg:wgp '
            'xmlns:wpg="wpg" xmlns:wps="http://schemas.microsoft.com/office/'
            'word/2010/wordprocessingShape">%s</wpg:wgp></a:graphicData>'
            '</a:graphic></wp:inline></w:drawing></w:r>' % (
                nsdecls('w', 'wp', 'a', 'r', 'pic'),
                shape % '<a:blipFill><a:blip r:embed="%s"/></a:blipFill>'
                % rId)))
        (part,) = paragraph.image_parts
        assert part.descr == expected

    def it_leaves_a_picture_in_a_text_box_to_the_paragraph_there(self):
        document = Document()
        paragraph = document.add_paragraph()
        inner = document.add_paragraph()
        inner.add_run().add_picture(test_file('monty-truth.png'))
        run = parse_xml(
            '<w:r %s><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml">'
            '<v:textbox><w:txbxContent/></v:textbox></v:shape></w:pict></w:r>'
            % nsdecls('w'))
        run[0][0][0][0].append(inner._p)
        paragraph._p.append(run)
        assert paragraph.image_parts == []
        assert len(inner.image_parts) == 1

    @pytest.mark.xfail(
        raises=AssertionError, reason='not every picture of a paragraph is found')
    def it_knows_its_description_in_each_paragraph(self):
        document = Document()
        for text in ('one', 'two'):
            paragraph = document.add_paragraph()
            paragraph.add_run().add_picture(test_file('monty-truth.png'))
            paragraph._p.xpath('.//wp:docPr')[0].set('descr', text)
        parts = [p.image_parts[0] for p in document.paragraphs]
        assert [part.descr for part in parts] == ['one', 'two']

    @pytest.mark.parametrize('own, expected', [('own', 'own'), (None, 'group')])
    @pytest.mark.parametrize('count', [1, 2])
    @pytest.mark.fails_for(
        but_not=['1-None-group'], raises=AssertionError,
        reason='not every picture of a paragraph is found')
    def it_has_the_description_of_its_group_without_one_of_its_own(
            self, count, own, expected):
        paragraph = _two_pictures('monty-truth.png', 'python-icon.jpeg')
        first, second = paragraph._p.iter(qn('pic:pic'))
        first.getparent().set('uri', 'group')
        group = parse_xml(
            '<wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/'
            '2010/wordprocessingGroup"/>')
        first.getparent().append(group)
        group.extend([first, second][:count])
        for run in paragraph.runs[1:]:
            paragraph._p.remove(run._r)
        paragraph._p.xpath('.//wp:docPr')[0].set('descr', 'group')
        if own is not None:
            first.nvPicPr.cNvPr.descr = own
        assert paragraph.image_parts[0].descr == expected
        assert len(paragraph.image_parts) == count

    @pytest.mark.xfail(
        raises=pytest.fail.Exception,
        reason='a linked picture is read as if it were in the document')
    def it_does_not_open_the_file_of_a_linked_picture(
            self, tmp_path, monkeypatch):
        paragraph = _linked_picture(tmp_path)
        monkeypatch.chdir(_empty_directory(tmp_path))
        before = os.getcwd()
        with pytest.raises(NotImplementedError, match='linked to a file'):
            paragraph.image_parts
        assert os.getcwd() == before

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='a linked picture is read as if it were in the document')
    def it_has_the_embedded_copy_of_a_linked_picture(self, tmp_path):
        # 20.1.8.13: r:embed is a picture in the file, r:link one outside it
        (tmp_path / 'a.png').write_bytes(b'other')
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run().add_picture(test_file('monty-truth.png'))
        _link(document.part, paragraph, 'a.png', keep_embedded=True)
        path = str(tmp_path / 'a.docx')
        document.save(path)
        parts = Document(path).paragraphs[0].image_parts
        assert [part.blob for part in parts] == [_blob('monty-truth.png')]

    def it_has_a_floating_picture(self):
        paragraph = Document().add_paragraph()
        paragraph.add_run().add_picture(test_file('monty-truth.png'))
        (inline,) = paragraph._p.xpath('.//wp:inline')
        inline.tag = inline.tag.replace('inline', 'anchor')
        (part,) = paragraph.image_parts
        assert part.blob == _blob('monty-truth.png')

    def it_can_change_the_description_of_each_picture(self):
        paragraph = _two_pictures('monty-truth.png', 'python-icon.jpeg')
        first, second = paragraph.image_parts
        assert (first.descr, second.descr) == ('one', 'two')
        second.descr = 'new'
        assert (first.descr, second.descr) == ('one', 'new')
        assert paragraph._p.xpath('.//wp:docPr/@descr') == ['one', 'new']

    @pytest.mark.xfail(
        raises=AssertionError,
        reason='both have the same part, which keeps the last description')
    def it_knows_each_description_of_a_picture_that_is_there_twice(self):
        paragraph = _two_pictures('monty-truth.png', 'monty-truth.png')
        assert [part.descr for part in paragraph.image_parts] == [
            'one', 'two']

    @pytest.mark.xfail(raises=AssertionError, reason='the first result is kept')
    def it_has_a_picture_that_is_added_after_the_first_read(self):
        paragraph = Document().add_paragraph('a')
        assert paragraph.image_parts == []
        paragraph.add_run().add_picture(test_file('monty-truth.png'))
        assert [part.blob for part in paragraph.image_parts] == [
            _blob('monty-truth.png')]

    @pytest.mark.xfail(
        raises=AssertionError, reason='only the first picture of a drawing is read')
    def it_has_each_picture_of_a_group(self):
        paragraph = _two_pictures('monty-truth.png', 'python-icon.jpeg')
        first, second = paragraph._p.iter(qn('pic:pic'))
        first.nvPicPr.cNvPr.descr = 'first'
        second.nvPicPr.cNvPr.descr = 'second'
        data = first.getparent()
        second.getparent().remove(second)
        paragraph._p.remove(paragraph.runs[-1]._r)
        # the element that Word writes for a group
        group = parse_xml(
            '<wpg:wgp xmlns:wpg="%s"><wpg:cNvGrpSpPr/><wpg:grpSpPr/>'
            '</wpg:wgp>' % _GROUP)
        data.set('uri', _GROUP)
        data.append(group)
        group.extend([first, second])
        parts = paragraph.image_parts
        assert [part.blob for part in parts] == [
            _blob('monty-truth.png'), _blob('python-icon.jpeg')]
        assert [part.descr for part in parts] == ['first', 'second']

    @pytest.mark.xfail(
        raises=AssertionError, reason='only a drawing directly in a run is read')
    def it_has_a_picture_in_alternate_content_once(self):
        # Part 3, 9.3: a reader uses either one choice or the fallback
        paragraph = Document().add_paragraph()
        run = paragraph.add_run()
        run.add_picture(test_file('monty-truth.png'))
        (drawing,) = run._r.drawing_lst
        (blip,) = paragraph._p.xpath('.//a:blip')
        content = parse_xml(
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/'
            'markup-compatibility/2006" %s><mc:Choice Requires="wp"/>'
            '<mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:'
            'vml"><v:imagedata r:id="%s"/></v:shape></w:pict></mc:Fallback>'
            '</mc:AlternateContent>' % (
                nsdecls('w', 'r', 'wp'), blip.embed))
        run._r.append(content)
        content[0].append(drawing)
        assert [part.blob for part in paragraph.image_parts] == [
            _blob('monty-truth.png')]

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


def _empty_directory(directory):
    empty = directory / 'empty'
    empty.mkdir()
    return empty


def _linked_picture(directory):
    """
    Return the paragraph of a document in *directory* that has a link to a
    picture in the folder `images` next to the document.
    """
    images = directory / 'images'
    images.mkdir()
    (images / 'a.png').write_bytes(b'picture')
    document = Document()
    paragraph = document.add_paragraph()
    paragraph.add_run().add_picture(test_file('monty-truth.png'))
    _link(document.part, paragraph, 'images/a.png')
    path = str(directory / 'a.docx')
    document.save(path)
    return Document(path).paragraphs[0]


def _link(part, paragraph, target, keep_embedded=False):
    """Link the first picture of *paragraph*, in *part*, to a file."""
    blip = paragraph._p.xpath('.//a:blip')[0]
    if not keep_embedded:
        blip.embed = None
    blip.link = part.relate_to(target, _IMAGE_RELATIONSHIP, True)


def _two_pictures(*filenames):
    """Return a paragraph with two pictures, described as one and two."""
    paragraph = Document().add_paragraph()
    for filename, descr in zip(filenames, ('one', 'two')):
        paragraph.add_run().add_picture(test_file(filename))
        paragraph._p.xpath('.//wp:docPr')[-1].set('descr', descr)
    return paragraph


_GROUP = (
    'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup')


_IMAGE_RELATIONSHIP = (
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
    'image')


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
