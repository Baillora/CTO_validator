"""Повторная сверка структуры, аннотации и содержания с пп. 5–6 СТО."""
import unittest
import tempfile
from io import StringIO
from pathlib import Path
from unittest.mock import Mock, patch

from docx import Document

from sto.annotations import check_annotations, normalize_annotations
from sto.classifier import analyze_document_zones
from sto.formatter import replace_title_page
from sto.validator import NormocontrolReport, validate_document


class StructureRecheckTests(unittest.TestCase):
    def validate(self, doc, work_type=None):
        return validate_document(doc, analyze_document_zones(doc, work_type), work_type)

    def toc_document(self, entries, appendices):
        doc = Document()
        for line in ('СОДЕРЖАНИЕ', 'Введение\t1', '1 Анализ\t2', *entries,
                     'ВВЕДЕНИЕ', 'Текст введения.', '1 АНАЛИЗ', 'Основной текст.'):
            doc.add_paragraph(line)
        for letter, title in appendices:
            doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter}')
            doc.add_paragraph('(обязательное)')
            doc.add_paragraph(title)
            doc.add_paragraph('Текст приложения.')
        return doc

    def toc_warnings(self, doc):
        return [warning for warning in self.validate(doc).warnings
                if 'содержан' in warning or 'оглавлен' in warning]

    def test_present_abbreviation_list_is_not_recommended_again(self):
        for title in ('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ',
                      'ПЕРЕЧЕНЬ УСЛОВНЫХ ОБОЗНАЧЕНИЙ',
                      'ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ'):
            with self.subTest(title=title):
                doc = Document()
                for line in (title, 'АС – автоматизированная система', 'БД – база данных',
                             'ИС – информационная система', 'ПК – персональный компьютер',
                             'ВВЕДЕНИЕ', '1 АНАЛИЗ'):
                    doc.add_paragraph(line)
                report = self.validate(doc, 'kr')
                self.assertFalse(any('рекомендуется' in warning and 'ПЕРЕЧЕНЬ СОКРАЩЕНИЙ' in warning
                                     for warning in report.warnings), report.warnings)

    def test_absent_abbreviation_list_recommendation_is_preserved(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('1 АНАЛИЗ')
        self.assertTrue(any('рекомендуется' in warning and 'ПЕРЕЧЕНЬ СОКРАЩЕНИЙ' in warning
                            for warning in self.validate(doc, 'kr').warnings))

    def test_nkr_does_not_require_annotation(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('1 АНАЛИЗ')
        self.assertFalse(any('АННОТАЦИЯ' in error for error in self.validate(doc, 'nkr').errors))
        self.assertTrue(any('АННОТАЦИЯ' in error for error in self.validate(doc, 'master').errors))

    def test_nkr_report_requires_terms_but_not_dissertation_structure(self):
        doc = Document()
        doc.add_paragraph('НАУЧНЫЙ ДОКЛАД')
        report = self.validate(doc, 'nkr')
        structural = [error for error in report.errors if 'отсутствует обязательный элемент' in error]
        self.assertEqual(len(structural), 1, structural)
        self.assertIn('ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ', structural[0])
        for line in ('ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ', 'АС – автоматизированная система',
                     'БД – база данных', 'ИС – информационная система', 'ПК – персональный компьютер'):
            doc.add_paragraph(line)
        report = self.validate(doc, 'nkr')
        self.assertFalse(any('Структура' in message for message in report.errors + report.warnings),
                         report.errors + report.warnings)

    def test_nkr_dissertation_requires_its_own_structure(self):
        doc = Document()
        report = self.validate(doc, 'nkr_dissertation')
        self.assertEqual(len([error for error in report.errors if 'отсутствует обязательный элемент' in error]), 5)
        for line in ('СОДЕРЖАНИЕ', 'Введение\t1', '1 Анализ\t2', 'Заключение\t3',
                     'Список использованных источников\t4', 'ВВЕДЕНИЕ', 'Актуальность, цель и задачи.',
                     '1 АНАЛИЗ', 'Основной текст.', 'ЗАКЛЮЧЕНИЕ', 'Результаты исследования.',
                     'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ'):
            doc.add_paragraph(line)
        report = self.validate(doc, 'nkr_dissertation')
        self.assertFalse(any('Структура' in error for error in report.errors), report.errors)
        self.assertFalse(any('АННОТАЦИЯ' in error for error in report.errors))

    def test_nkr_dissertation_title_has_separate_appendix_b_template(self):
        for kind, title in (('nkr', 'НАУЧНЫЙ ДОКЛАД'),
                            ('nkr_dissertation', 'НАУЧНО-КВАЛИФИКАЦИОННАЯ РАБОТА АСПИРАНТА')):
            with self.subTest(kind=kind):
                doc = Document()
                for line in ('Старый титул', 'Тема исследования', 'Красноярск 2026', 'ВВЕДЕНИЕ', 'Основной текст.'):
                    doc.add_paragraph(line)
                replace_title_page(doc, kind)
                text = '\n'.join(p.text for p in doc.paragraphs)
                self.assertIn(title, text)
                self.assertIn('Основной текст.', text)
                if kind == 'nkr_dissertation':
                    self.assertNotIn('НАУЧНЫЙ ДОКЛАД', text)
                    self.assertIn('Допускается к защите', text)
                    self.assertIn('названия разделов НКР и ФИО консультантов', text)
                    roles = [cell.text for table in doc.tables for row in table.rows for cell in row.cells]
                    self.assertIn('Руководитель', roles)
                    self.assertIn('Рецензент', roles)

    def test_cli_accepts_both_nkr_types_and_titles(self):
        import main as cli
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / 'source.docx'
            source.touch()
            for kind in ('nkr', 'nkr_dissertation'):
                with self.subTest(kind=kind), patch('sys.stdout', new_callable=StringIO), \
                        patch('sys.argv', ['sto', str(source), '--type', kind, '--replace-title', kind,
                                           '--no-word-update']), \
                        patch.object(cli, 'process_single_file', return_value={
                            'success': True, 'output_path': 'result.docx', 'report_path': 'report.txt',
                            'report_obj': Mock()}) as process:
                    cli.main()
                    self.assertEqual(process.call_args.kwargs['work_type'], kind)
                    self.assertEqual(process.call_args.kwargs['replace_title'], kind)

    def test_interactive_nkr_menu_preserves_old_choices(self):
        import main as cli
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / 'source.docx'
            source.touch()
            for choice, kind in (('14', 'nkr'), ('15', 'dp'), ('16', 'nkr_dissertation')):
                with self.subTest(choice=choice), patch('sys.stdout', new_callable=StringIO) as output, \
                        patch('builtins.input', side_effect=[str(source), choice, 'n', 'n', 'n', '', '']), \
                        patch.object(cli, 'process_single_file', return_value={
                            'success': True, 'output_path': 'result.docx', 'report_path': 'report.txt',
                            'report_obj': Mock()}) as process:
                    cli.interactive_mode()
                    self.assertEqual(process.call_args.kwargs['work_type'], kind)
                    self.assertIn('[14]', output.getvalue())
                    self.assertIn('[15]', output.getvalue())
                    self.assertIn('[16]', output.getvalue())

    def test_dissertation_intro_page_check_is_separate_from_report(self):
        from sto.word_checks import check_layout_records
        records = [dict(text='ВВЕДЕНИЕ', heading=True, page=1, end_page=1, printed_page=1),
                   dict(text='Текст введения.', heading=False, page=1, end_page=1)]
        for kind, expected in (('nkr', False), ('nkr_dissertation', True)):
            report = NormocontrolReport(work_type=kind)
            check_layout_records(records, [], report, work_type=kind)
            self.assertEqual(any('фактический объём' in warning for warning in report.warnings), expected)

    def english_annotation(self, sources):
        doc = Document()
        doc.add_paragraph('ABSTRACT')
        doc.add_paragraph('Key words: sound, signal, data, method, analysis')
        summary = doc.add_paragraph('The work includes: 1 page, 0 tables, 0 figures, 0 appendices. '
                                    f'Sources used – {sources}.')
        doc.add_paragraph('ВВЕДЕНИЕ')
        return doc, summary

    def test_english_sources_used_from_appendix_n_is_checked(self):
        doc, _ = self.english_annotation(0)
        report = NormocontrolReport()
        check_annotations(doc, analyze_document_zones(doc), report, pages=1)
        self.assertEqual(report.warnings, [])

    def test_english_sources_used_is_updated_and_revalidated(self):
        doc, summary = self.english_annotation(86)
        report = NormocontrolReport()
        items = analyze_document_zones(doc)
        check_annotations(doc, items, report, pages=1)
        self.assertTrue(any('источники — указано 86, по документу 0' in warning for warning in report.warnings))
        normalize_annotations(doc, items, report)
        self.assertTrue(summary.text.endswith('Sources used – 0.'))
        after = NormocontrolReport()
        check_annotations(doc, analyze_document_zones(doc), after, pages=1)
        self.assertEqual(after.warnings, [])

    def test_split_appendix_heading_matches_single_toc_entry(self):
        doc = self.toc_document(['Приложение А Данные\t3'], [('А', 'Данные')])
        self.assertEqual(self.toc_warnings(doc), [])

    def test_appendix_title_mismatch_is_still_reported(self):
        doc = self.toc_document(['Приложение А Ошибочное название\t3'], [('А', 'Данные')])
        warnings = self.toc_warnings(doc)
        self.assertTrue(any('Ошибочное название' in warning and 'не найден среди' in warning for warning in warnings))
        self.assertTrue(any('Приложение А Данные' in warning and 'не найден в содержании' in warning for warning in warnings))
        self.assertFalse(any('(обязательное)' in warning for warning in warnings))

    def test_identically_named_appendices_may_be_grouped(self):
        for dash in ('-', '–', '—'):
            with self.subTest(dash=dash):
                doc = self.toc_document([f'Приложения А {dash} Б\t3{dash}4'],
                                        [('А', 'Данные'), ('Б', 'Данные')])
                before = doc._element.xml
                self.assertEqual(self.toc_warnings(doc), [])
                self.assertEqual(doc._element.xml, before)

    def test_group_requires_identical_titles_and_page_interval(self):
        for entries, appendices in (
                (['Приложения А – Б\t3-4'], [('А', 'Данные'), ('Б', 'Другое название')]),
                (['Приложения А – Б\t3'], [('А', 'Данные'), ('Б', 'Данные')]),
                (['Приложения А – В\t3-5'], [('А', 'Данные'), ('В', 'Данные')]),
                (['Приложения А – Б\t4-3'], [('А', 'Данные'), ('Б', 'Данные')])):
            with self.subTest(entries=entries, appendices=appendices):
                self.assertTrue(any('6.4.4' in warning for warning in
                                    self.toc_warnings(self.toc_document(entries, appendices))))


if __name__ == '__main__':
    unittest.main()
