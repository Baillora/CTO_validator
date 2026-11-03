"""Реквизиты разных носителей и типов записей из приложения Т СТО."""
import unittest

from docx import Document

from sto.bibliography import format_dissertation, format_foreign, format_patent
from sto.bibliography_checks import (check_bibliography_completeness,
                                     description_issues, has_access_date)
from sto.classifier import analyze_document_zones
from sto.validator import NormocontrolReport


class BibliographyCompletenessRecheckTests(unittest.TestCase):
    def dissertation(self, city='Санкт-Петербург'):
        return format_dissertation(
            title='Публичная библиотека в системе непрерывного образования',
            author='Аврамова Елена Викторовна', specialty_code='05.25.03',
            specialty_name='Библиотековедение, библиографоведение и книговедение',
            degree='кандидата педагогических наук', city=city, year='2017',
            pages='361', institution='Санкт-Петербургский государственный институт культуры')

    def test_dissertation_does_not_require_a_publisher(self):
        # Приложение Т, лист 80: «Санкт-Петербург, 2017. – 361 с.».
        self.assertEqual(description_issues(self.dissertation()), [])

    def test_dissertation_still_requires_publication_place(self):
        self.assertIn('не распознан блок места и года издания диссертации',
                      description_issues(self.dissertation(city='')))

    def test_patent_does_not_require_a_publication_place_and_publisher(self):
        # Приложение Т, листы 79–80: даты заявки и публикации, затем 7 с.
        description = format_patent(
            number='2638963', title='Концентрированное полимербитумное вяжущее',
            country='Российская Федерация', mpk='C08L 95/00 (2006.01)',
            appl_number='2017101011', appl_date='12.01.2017',
            publ_date='19.12.2017', authors=['Белкин С. Г.', 'Дьяченко А. У.'], pages='7')
        self.assertEqual(description_issues(description), [])

    def test_cd_rom_extent_does_not_require_page_count_or_access_date(self):
        # Приложение Т, лист 78: локальный ресурс с объёмом «1 CD-ROM».
        description = ('Пашков, С. В. Духовно-нравственное воспитание детей и молодежи '
                       ': монография / С. В. Пашков. – Курск : КГУ, 2017. – 1 CD-ROM. '
                       '– Систем. требования: Intel Pentium. – Текст : электронный.')
        self.assertEqual(description_issues(description), [])

    def test_foreign_formatter_access_date_is_accepted(self):
        description = format_foreign(
            title='Book', authors=['Smith J.'], city='London', publisher='Publisher',
            year='2020', pages='100', url='https://example.org/book',
            access_date='01.01.2026')
        self.assertIn('(accessed: 01.01.2026)', description)
        self.assertEqual(description_issues(description), [])

    def test_access_date_labels_and_literal_url(self):
        for label in ('дата обращения', 'accessed', 'access date', 'date of access'):
            with self.subTest(label=label):
                self.assertTrue(has_access_date(f'URL: https://example.org ({label}: 01.02.2026).'))
        self.assertFalse(has_access_date('URL: https://example.org/accessed:01.02.2026'))

    def test_incomplete_book_article_and_online_resource_still_warn(self):
        self.assertEqual(len(description_issues('Иванов. Книга.')), 3)
        self.assertIn('не найден диапазон страниц статьи',
                      description_issues('Автор. Статья // Журнал. – 2020. – № 1.'))
        self.assertIn('не найдена дата обращения к электронному ресурсу',
                      description_issues('Book. URL: https://example.org.'))

    def test_docx_completeness_accepts_dissertation_and_local_carrier(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('По источникам [1; 2].')
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        doc.add_paragraph('1. ' + self.dissertation())
        doc.add_paragraph('2. Основы системного анализа : учебник. – Санкт-Петербург '
                          ': СПбГУ, 2017. – 1 CD-ROM. – Текст : электронный.')
        report = NormocontrolReport()
        check_bibliography_completeness(doc, analyze_document_zones(doc), report)
        self.assertEqual(report.warnings, [])
        self.assertEqual(report.checks['Библиография: полнота']['status'], 'checked')


if __name__ == '__main__':
    unittest.main()
