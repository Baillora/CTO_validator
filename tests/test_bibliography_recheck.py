"""Повторная сверка отсылок и пунктуации с 7.8–7.9 и приложением Т."""
import contextlib
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from lxml.etree import tostring

from sto.bib_reorder import reorder_bibliography
from sto.bibliography import sort_bibliography
from sto.classifier import analyze_document_zones
from sto.validation_helpers import bibliography_issues
from sto.validator import NormocontrolReport, extract_citation_sources, validate_document


class BibliographyRecheckTests(unittest.TestCase):
    def document(self, source_count=31):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        body = doc.add_paragraph('Сведения по источнику [1].')
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        for number in range(1, source_count + 1):
            doc.add_paragraph(f'{number}. Автор {source_count + 1 - number:02d}. Книга. '
                              '– Москва : Издательство, 2020. – 100 с.')
        return doc, body

    def test_long_citation_remaps_every_source_without_losing_membership(self):
        doc, body = self.document()
        original = set(range(1, 31))
        body.text = 'Ряд авторов [' + '; '.join(map(str, sorted(original))) + '] считает…'
        report = NormocontrolReport()
        self.assertTrue(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', report))
        self.assertEqual(extract_citation_sources(body.text), {32 - n for n in original})
        self.assertTrue(doc.paragraphs[3].text.startswith('1. Автор 01.'))

    def test_long_unresolved_citation_prevents_all_reordering(self):
        doc, body = self.document(30)
        body.text = 'Ряд авторов [' + '; '.join(map(str, range(1, 32))) + '] считает…'
        before = doc._element.xml
        report = NormocontrolReport()
        self.assertFalse(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', report))
        self.assertEqual(doc._element.xml, before)
        self.assertTrue(any('[31]' in warning for warning in report.warnings))

    def test_citation_beside_equation_is_updated_and_validated(self):
        doc, body = self.document(2)
        body.clear()
        equation, run, text = OxmlElement('m:oMath'), OxmlElement('m:r'), OxmlElement('m:t')
        text.text = 'x+y'
        run.append(text)
        equation.append(run)
        body._p.append(equation)
        body.add_run(' По источнику [1].')
        equation_before = tostring(equation)
        items = analyze_document_zones(doc)
        self.assertEqual(items[1][2].value, 'FORMULA')
        report = validate_document(doc, items)
        self.assertFalse(any('[1]' in warning and 'без ссылок' in warning for warning in report.warnings))
        self.assertTrue(reorder_bibliography(doc, items, 'alpha', NormocontrolReport()))
        self.assertIn('[2]', body.text)
        self.assertEqual(tostring(body._p.find(equation.tag)), equation_before)

    def test_url_and_inline_code_do_not_become_broken_source_links(self):
        doc, body = self.document(1)
        body.text = 'URL https://example.org/[999] и `array[888]`; по источнику [1].'
        report = validate_document(doc, analyze_document_zones(doc))
        self.assertEqual(extract_citation_sources(body.text), {1})
        self.assertFalse(any('несуществующий источник' in error for error in report.errors))

    def test_title_colon_from_appendix_t_is_not_a_prescribed_separator(self):
        entry = ('Колтухова, И. М. Классика и современная литература: почитаем и подумаем '
                 'вместе : учебно-методическое пособие / И. М. Колтухова. '
                 '– Симферополь : Ариал, 2017. – 151 с. – Текст : непосредственный.')
        self.assertEqual(bibliography_issues(entry), [])

    def test_publication_and_carrier_colons_still_require_spaces(self):
        for entry in ('Петров. Архитектура ЭВМ. М.:Наука, 2020. 200 с.',
                      'Петров. Книга. – Москва : Наука, 2020. – 200 с. – Текст:непосредственный.'):
            with self.subTest(entry=entry):
                self.assertTrue(any('двоеточие' in issue for issue in bibliography_issues(entry)))

    def test_foreign_access_date_is_accepted_in_its_original_language(self):
        entry = ('Smith. Book. – London : Publisher, 2020. – 100 p. '
                 '– URL: https://example.org (accessed: 01.01.2026). – text : electronic.')
        self.assertEqual(bibliography_issues(entry), [])

    def test_explicit_unknown_year_is_not_reported_as_missing(self):
        self.assertEqual(bibliography_issues('Автор. Книга. – Москва : Издательство, б. г. – 100 с.'), [])

    def test_as_is_preserves_order_and_warns_about_misplaced_groups(self):
        doc, body = self.document(2)
        website = ('Архив : сайт. – URL: https://example.org '
                   '(дата обращения: 03.11.2026). – Текст : электронный.')
        doc.paragraphs[3].text = '1. ' + website
        before = [p.text for p in doc.paragraphs]
        report = NormocontrolReport()
        self.assertTrue(reorder_bibliography(doc, analyze_document_zones(doc), 'as_is', report))
        self.assertEqual([p.text for p in doc.paragraphs], before)
        self.assertTrue(any('7.9.3–7.9.4' in warning for warning in report.warnings))

    def test_as_is_with_valid_groups_does_not_warn_about_group_order(self):
        doc, _ = self.document(2)
        report = NormocontrolReport()
        self.assertTrue(reorder_bibliography(doc, analyze_document_zones(doc), 'as_is', report))
        self.assertFalse(any('7.9.3–7.9.4' in warning for warning in report.warnings))

    def test_direct_cli_as_is_preserves_order_and_reports_group_order_once(self):
        import main
        website = ('Архив : сайт. – URL: https://example.org '
                   '(дата обращения: 03.11.2026). – Текст : электронный.')
        book = 'Анализ. – Москва : Издательство, 2020. – 100 с.'
        with tempfile.TemporaryDirectory() as directory:
            source, target = Path(directory) / 'sources.json', Path(directory) / 'sources.txt'
            source.write_text(json.dumps([website, book], ensure_ascii=False), encoding='utf-8')
            output = io.StringIO()
            argv = ['sto', '--bib-input', str(source), '--bib-output', str(target), '--bib-sort', 'as_is']
            with patch.object(sys, 'argv', argv), contextlib.redirect_stdout(output):
                main.main()
            result = target.read_text(encoding='utf-8')
        self.assertLess(result.index('Архив'), result.index('Анализ'))
        self.assertEqual(output.getvalue().count('7.9.3–7.9.4'), 1)

    def test_foreign_title_stays_foreign_with_russian_service_information(self):
        # Приложение Т, «Описание иностранных источников», пример Davletbaeva.
        foreign = ('Davletbaeva, I.M. Chemistry, technology and properties of synthetic rubber: '
                   'tutorial / I.M. Davletbaeva. – Казань : КНИТУ, 2013. – 201 с. '
                   '– Текст электронный // Электронно-библиотечная система «Лань» : [сайт]. '
                   '– URL: https://e.lanbook.com/book/73194 (дата обращения: 27.09.2019). '
                   '– Режим доступа: для авториз. пользователей.')
        russian = 'Яковлев. Методы анализа. – Москва : Издательство, 2020. – 100 с.'
        for mode in ('sto', 'alpha', 'chrono'):
            with self.subTest(mode=mode):
                self.assertEqual(sort_bibliography([foreign, russian], mode), [russian, foreign])
        doc, _ = self.document(2)
        doc.paragraphs[3].text, doc.paragraphs[4].text = '1. ' + foreign, '2. ' + russian
        report = validate_document(doc, analyze_document_zones(doc))
        self.assertTrue(any('русскоязычные источники после иностранных' in warning
                            for warning in report.warnings))
        doc.paragraphs[3].text, doc.paragraphs[4].text = '1. ' + russian, '2. ' + foreign
        report = validate_document(doc, analyze_document_zones(doc))
        self.assertFalse(any('русскоязычные источники после иностранных' in warning
                             for warning in report.warnings))


if __name__ == '__main__':
    unittest.main()
