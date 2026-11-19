"""Регрессии сверки библиографии и сносок с предоставленным СТО."""
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part

from sto.bibliography import (
    SourceCategory, clean_spaces, detect_category, format_book, format_dissertation,
    format_foreign, format_law, format_patent, format_standard, format_web_resource,
    parse_author, sort_bibliography,
)
from sto.bib_reorder import reorder_bibliography
from sto.classifier import analyze_document_zones
from sto.formatter import process_docx_document
from sto.validator import NormocontrolReport


class BibliographySortRecheckTests(unittest.TestCase):
    def test_chronology_uses_described_translation_not_original_edition(self):
        translation = ('Брёкерс, М. Мы хорошие / М. Брёкерс, П. Шрайер. – Москва : '
                       'РОССПЭН, 2017. – 134 с. – Перевод изд.: Wir sind die guten / '
                       'Mathias Bröckers, Paul Schreyer. Westend, 2014. – Текст : непосредственный.')
        earlier = 'Иванов, И. И. Книга. – Москва : Наука, 2015. – 100 с.'
        self.assertEqual(sort_bibliography([translation, earlier], 'chrono'), [earlier, translation])

    def test_chronological_mode_uses_publication_year_and_keeps_foreign_row_alphabetical(self):
        old = 'Яковлев, Я. Я. Книга. – Москва : Наука, 1990. – 2000 с. – ISBN 978-5-2015-1234-5.'
        new = 'Абрамов, А. А. Статья. – 1995. – № 1998. – С. 2111–2115.'
        foreign_a = format_foreign('Handbook', authors=['Adams, A.'], year='2020')
        foreign_b = format_foreign('Introduction', authors=['Brown, B.'], year='2005')
        self.assertEqual(sort_bibliography([new, foreign_b, old, foreign_a], 'chrono'),
                         [old, new, foreign_a, foreign_b])

    def test_chronological_order_ignores_web_access_date(self):
        old = format_web_resource('Языки', 'https://example.org/1994', '01.01.2026', year='1990')
        new = format_web_resource('Азбука', 'https://example.org/2012', '01.01.2005', year='1995')
        self.assertEqual(sort_bibliography([new, old], 'chrono'), [old, new])

    def test_alphabet_and_chronology_preserve_required_groups(self):
        official = format_law('Об образовании', number='273-ФЗ', year='2025')
        book = format_book('Азбука', year='2020')
        website = format_web_resource('Архивный ресурс', 'https://example.org', '03.11.2026', year='2010')
        foreign = format_foreign('Book', authors=['Smith, J.'], year='2000')
        for mode in ('alpha', 'chrono'):
            with self.subTest(mode=mode):
                self.assertEqual(sort_bibliography([website, book, foreign, official], mode),
                                 [official, book, website, foreign])
        self.assertEqual(sort_bibliography([website, book, official], 'as_is'), [website, book, official])

    def test_site_word_resource_does_not_look_like_page_count(self):
        website = format_web_resource('Архивный ресурс', 'https://example.org', '03.11.2026')
        self.assertEqual(detect_category(website), SourceCategory.WEB)
        book = format_book('Книга', pages='IV, 8', is_electronic=True, url='https://example.org')
        self.assertEqual(detect_category(book), SourceCategory.LITERATURE)

    def test_textbook_mentioning_federal_law_is_literature(self):
        for entry in ('Федеральный закон в судебной практике : учебное пособие. – 2020.',
                      'Иванов. Федеральный закон и право : учебник. – 2020.'):
            with self.subTest(entry=entry):
                self.assertEqual(detect_category(entry), SourceCategory.LITERATURE)

    def test_new_group_order_updates_citations_to_actual_sources(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        body = doc.add_paragraph('См. [1, с. 10; 2] и [3].')
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        book = format_book('Азбука', year='2020')
        official = format_law('Об образовании', number='273-ФЗ', year='2025')
        website = format_web_resource('Архивный ресурс', 'https://example.org', '03.11.2026')
        for number, entry in enumerate((book, website, official), 1):
            doc.add_paragraph(f'{number}. {entry}')
        self.assertTrue(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', NormocontrolReport()))
        self.assertEqual(body.text, 'См. [2, с. 10; 3] и [1].')
        self.assertIn('Об образовании', doc.paragraphs[3].text)
        self.assertIn('Азбука', doc.paragraphs[4].text)
        self.assertIn('Архивный ресурс', doc.paragraphs[5].text)

    def test_all_monograph_formatters_preserve_compound_extent(self):
        formatters = (
            lambda pages: format_book('Книга', pages=pages),
            lambda pages: format_standard('ГОСТ Р 57647–2017', 'Биомаркеры', pages=pages),
            lambda pages: format_law('Название', pages=pages),
            lambda pages: format_dissertation('Название', 'Иванов И. И.', '01.01.01', 'Математика', pages=pages),
            lambda pages: format_patent('2638963', 'Название', pages=pages),
            lambda pages: format_foreign('Book', pages=pages),
        )
        for formatter in formatters:
            for pages in ('IV, 8', '100, [2]', 'VIII, 120, [4]'):
                with self.subTest(formatter=formatter, pages=pages):
                    self.assertIn(pages, formatter(pages))
        self.assertIn('IV, 8 с.', format_standard('ГОСТ 1', 'Название', pages='IV, 8 с.'))
        self.assertNotIn('с. с.', format_book('Книга', pages='8 с.'))

    def test_full_given_name_is_not_split_into_letter_initials(self):
        self.assertEqual(parse_author('Kuznetsov, Dmitriy F.'), {'surname': 'Kuznetsov', 'initials': 'D. F.'})
        self.assertEqual(parse_author('Иванов, Иван Иванович'), {'surname': 'Иванов', 'initials': 'И. И.'})
        self.assertEqual(parse_author('Иванов, И.И.'), {'surname': 'Иванов', 'initials': 'И. И.'})
        self.assertIn('/ D. F. Kuznetsov', format_foreign('Book', authors=['Kuznetsov, Dmitriy F.']))

    def test_semicolon_separator_survives_city_and_responsibility(self):
        self.assertEqual(clean_spaces('Москва ; Тверь'), 'Москва ; Тверь')
        self.assertIn('Москва ; Тверь', format_book('Книга', city='Москва ; Тверь'))
        dissertation = format_dissertation('Название', 'Иванов Иван Иванович', '01.01.01',
                                          'Математика', institution='Университет')
        self.assertIn('Иванов Иван Иванович ; Университет', dissertation)

    def test_footnotes_clear_theme_fonts_and_move_to_page_bottom(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        reference = OxmlElement('w:footnoteReference')
        reference.set(qn('w:id'), '1')
        doc.add_paragraph('Текст').add_run()._r.append(reference)
        for owner in (doc.settings.element, doc.sections[0]._sectPr):
            props = OxmlElement('w:footnotePr')
            position = OxmlElement('w:pos')
            position.set(qn('w:val'), 'beneathText')
            props.append(position)
            owner.append(props)
        part = Part(PackURI('/word/footnotes.xml'),
                    'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
                    f'<w:footnotes {nsdecls("w")}><w:footnote w:id="1"><w:p>'
                    '<w:r><w:footnoteRef/></w:r><w:r><w:rPr><w:rFonts '
                    'w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/>'
                    '</w:rPr><w:t>Source</w:t></w:r></w:p></w:footnote></w:footnotes>'.encode(),
                    doc.part.package)
        doc.part.relate_to(part, RT.FOOTNOTES)
        with tempfile.TemporaryDirectory() as directory:
            source, output = Path(directory) / 'in.docx', Path(directory) / 'out.docx'
            doc.save(source)
            process_docx_document(str(source), str(output), work_type='kr', update_word=False)
            out = Document(output)
        self.assertEqual(out.settings.element.xpath('./w:footnotePr/w:pos/@w:val'), ['pageBottom'])
        self.assertEqual(out.sections[0]._sectPr.xpath('./w:footnotePr/w:pos/@w:val'), ['pageBottom'])
        part = next(rel.target_part for rel in out.part.rels.values() if rel.reltype == RT.FOOTNOTES)
        root = parse_xml(part.blob)
        self.assertEqual([n.text for n in root.iter(qn('w:t'))], ['Source'])
        for fonts in root.iter(qn('w:rFonts')):
            self.assertEqual(fonts.get(qn('w:ascii')), 'Liberation Serif')
            self.assertFalse(any('theme' in name.lower() for name in fonts.attrib))


if __name__ == '__main__':
    unittest.main()
