"""Повторная сверка с СТО: подписи титула, шапки таблиц и объём разделов."""
import unittest

from docx import Document
from docx.oxml import OxmlElement

from sto.classifier import analyze_document_zones
from sto.validator import NormocontrolReport, validate_document
from sto.word_checks import check_layout_records


class Recheck160Tests(unittest.TestCase):
    def test_standalone_title_signature_tables_do_not_enter_annotation_counts(self):
        from sto.templates_generator import TITLE_DEFINITIONS, build_title_page_doc
        for kind in ('lab', 'bachelor', 'nir', 'practice'):
            with self.subTest(kind=kind):
                doc = build_title_page_doc(kind, TITLE_DEFINITIONS[kind])
                self.assertTrue(doc.tables)
                report = validate_document(doc, analyze_document_zones(doc, work_type=kind), work_type=kind)
                self.assertEqual(report.stats['tables_count'], 0)
                self.assertIn('0 табл.', report.annotation_summary())

    def test_period_in_each_marked_header_row_is_reported_but_data_period_is_not(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Данные представлены в таблице 1.')
        doc.add_paragraph('Таблица 1 – Данные')
        table = doc.add_table(rows=4, cols=1)
        for index, row in enumerate(table.rows):
            row.cells[0].text = ('Первая.', 'Вторая.', 'Третья.', 'Данные.')[index]
            if index < 3:
                row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        report = validate_document(doc, analyze_document_zones(doc))
        warnings = [message for message in report.warnings if 'стоит точка в конце' in message]
        self.assertEqual(len(warnings), 3)
        self.assertTrue(all(value in ' '.join(warnings) for value in ('Первая.', 'Вторая.', 'Третья.')))
        self.assertNotIn('Данные.', ' '.join(warnings))

    def test_spo_conclusion_limit_applies_to_each_diploma_profile(self):
        records = [dict(text='ЗАКЛЮЧЕНИЕ', heading=True, page=10, end_page=10, printed_page=10),
                   dict(text='Выводы исследования.', page=10, end_page=15)]
        for kind in ('spo', 'spo_work', 'spo_project', 'bachelor'):
            with self.subTest(kind=kind):
                report = NormocontrolReport(work_type=kind)
                check_layout_records(records, [], report, work_type=kind)
                self.assertEqual(any('фактический объём 6 стр.' in msg for msg in report.warnings),
                                 kind.startswith('spo'))

    def test_intro_subheadings_do_not_truncate_its_measured_page_volume(self):
        records = [dict(text='ВВЕДЕНИЕ', heading=True, page=2, end_page=2, printed_page=2),
                   dict(text='Актуальность.', page=2, end_page=2),
                   dict(text='Цель исследования', heading=True, subheading=True,
                        at_top=True, page=3, end_page=3, printed_page=3),
                   dict(text='Обоснование цели.', page=3, end_page=4, first_lines=3, last_lines=3),
                   dict(text='1 ОСНОВНАЯ ЧАСТЬ', heading=True, page=5, end_page=5, printed_page=5)]
        for record in records:
            record.setdefault('first_lines', 3)
            record.setdefault('last_lines', 3)
        report = NormocontrolReport(work_type='bachelor')
        check_layout_records(records, [], report, work_type='bachelor')
        self.assertFalse(any('фактический объём' in msg for msg in report.warnings))


if __name__ == '__main__':
    unittest.main()
