"""Повторная сверка 7.6–7.7: корректные объекты сохраняют свою структуру."""
import base64
from io import BytesIO
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from sto.captions import figure_caption_text
from sto.classifier import analyze_document_zones
from sto.formatter import (ensure_captions_for_tables_and_figures, format_tables,
                           process_docx_document)
from sto.validator import validate_document
from sto.xml_helpers import detect_header_row_count
from sto.word_checks import caption_record_before_table, check_layout_records
from sto.validator import NormocontrolReport

PIXEL = base64.b64decode(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=')


def picture(doc):
    paragraph = doc.add_paragraph()
    paragraph.add_run().add_picture(BytesIO(PIXEL), width=Mm(10))
    return paragraph


def seq(paragraph, value):
    field, run, text = OxmlElement('w:fldSimple'), OxmlElement('w:r'), OxmlElement('w:t')
    field.set(qn('w:instr'), ' SEQ Рисунок ')
    text.text = value
    run.append(text)
    field.append(run)
    paragraph._p.append(field)


class ObjectRecheckTests(unittest.TestCase):
    def format(self, doc):
        with tempfile.TemporaryDirectory() as directory:
            source, target = Path(directory) / 'source.docx', Path(directory) / 'output.docx'
            doc.save(source)
            report = process_docx_document(str(source), str(target), work_type='kr', update_word=False)
            return Document(target), report

    def document(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        return doc

    def test_common_unit_between_table_caption_and_table(self):
        for label in ('В штуках', 'В процентах', 'мм', 'МПа'):
            with self.subTest(label=label):
                doc = self.document()
                doc.add_paragraph('В таблице 1 приведены данные.')
                doc.add_paragraph('Таблица 1 – Годовой выпуск')
                unit = doc.add_paragraph(label)
                unit.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                unit.paragraph_format.first_line_indent = Mm(0)
                table = doc.add_table(rows=2, cols=2)
                for row, values in zip(table.rows, (('Тип', 'Выпуск'), ('Серийный', '10'))):
                    for cell, value in zip(row.cells, values):
                        cell.text = value
                out, report = self.format(doc)
                captions = [p for p, _, kind, _ in analyze_document_zones(out)
                            if kind.value == 'TABLE_CAPTION']
                self.assertEqual(len(captions), 1)
                unit = next(p for p in out.paragraphs if p.text.replace('\xa0', ' ') == label)
                self.assertEqual(unit.alignment, WD_ALIGN_PARAGRAPH.RIGHT)
                self.assertEqual(unit.paragraph_format.first_line_indent, 0)
                self.assertTrue(unit.paragraph_format.keep_with_next)
                self.assertFalse(any('Таблица 2' in warning for warning in report.warnings))

    def test_ordinary_prose_above_table_is_not_a_unit(self):
        doc = self.document()
        doc.add_paragraph('Таблица 1 – Другая таблица')
        doc.add_paragraph('В этой работе сравнивают результаты.')
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Данные'
        tables, _ = ensure_captions_for_tables_and_figures(doc, work_type='kr')
        self.assertEqual(tables, ['2'])

    def test_word_records_recognize_common_unit_as_part_of_table(self):
        records = [dict(text=text, start=start, end=start + 10, page=1, end_page=1,
                        caption=caption, zone='BODY')
                   for text, start, caption in (('В таблице 1 приведены данные.', 0, False),
                                                ('Таблица 1 – Годовой выпуск', 10, True),
                                                ('В штуках', 20, False))]
        self.assertIs(caption_record_before_table(records, 30), records[1])
        self.assertTrue(records[2]['caption'])
        report = NormocontrolReport()
        check_layout_records(records, [dict(kind='tab', number='1', start=30, page=1,
                                           caption_page=1)], report)
        self.assertFalse(report.warnings)

    def test_explanatory_data_below_picture_does_not_create_caption(self):
        doc = self.document()
        doc.add_paragraph('На рисунке 1 приведена схема.')
        picture(doc)
        explanation = doc.add_paragraph('а – вход; б – выход')
        bookmark = OxmlElement('w:bookmarkStart')
        bookmark.set(qn('w:id'), '71')
        bookmark.set(qn('w:name'), 'figure_explanation')
        explanation._p.insert(0, bookmark)
        end = OxmlElement('w:bookmarkEnd')
        end.set(qn('w:id'), '71')
        explanation._p.append(end)
        caption = doc.add_paragraph('Рисунок ')
        seq(caption, '1')
        caption.add_run(' – Схема')
        out, report = self.format(doc)
        captions = [p for p, _, kind, _ in analyze_document_zones(out)
                    if kind.value == 'FIGURE_CAPTION']
        self.assertEqual([figure_caption_text(p) for p in captions], ['Рисунок 1 – Схема'])
        self.assertEqual(len(out.inline_shapes), 1)
        self.assertEqual(len(captions[0]._p.xpath('.//w:fldSimple')), 1)
        explanation = next(p for p in out.paragraphs if 'вход' in p.text)
        self.assertTrue(explanation._p.xpath('./w:bookmarkStart[@w:name="figure_explanation"]'))
        self.assertEqual(explanation.text.replace('\xa0', ' '), 'а – вход; б – выход')
        self.assertTrue(explanation.paragraph_format.keep_with_next)
        image = next(p for p in out.paragraphs if p._p.xpath('.//w:drawing'))
        self.assertTrue(image.paragraph_format.keep_with_next)
        self.assertEqual(report.stats['figures_count'], 1)
        again, _ = self.format(out)
        self.assertEqual(len(again.inline_shapes), 1)
        self.assertEqual(sum('Рисунок' in p.text for p in again.paragraphs), 1)

    def test_numbered_prose_is_not_recovered_as_picture_title(self):
        doc = self.document()
        picture(doc)
        prose = doc.add_paragraph('1. Выполнить обработку результатов.')
        doc.add_paragraph('Рисунок 1 – Другая схема')
        _, figures = ensure_captions_for_tables_and_figures(doc, work_type='kr')
        self.assertEqual(figures, [])
        self.assertTrue(any('далее уже есть' in w for w in doc.part._layout_warnings))
        self.assertEqual(prose.text, '1. Выполнить обработку результатов.')

    def test_three_explicit_header_rows_are_preserved(self):
        doc = self.document()
        table = doc.add_table(rows=5, cols=2)
        for index, row in enumerate(table.rows):
            for cell in row.cells:
                cell.text = 'Заголовок' if index < 3 else 'Данные'
            if index < 3:
                row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        self.assertEqual(detect_header_row_count(table), 3)
        format_tables(doc)
        self.assertEqual([bool(row._tr.xpath('./w:trPr/w:tblHeader')) for row in table.rows],
                         [True, True, True, False, False])
        self.assertEqual(detect_header_row_count(table), 3)

    def test_subheading_case_from_standard_example_is_preserved(self):
        doc = self.document()
        table = doc.add_table(rows=3, cols=4)
        table.cell(0, 0).merge(table.cell(1, 0)).text = 'Тип производства'
        table.cell(0, 1).merge(table.cell(0, 3)).text = 'Годовой объем выпуска деталей'
        subheadings = ('крупных, 50 кг и более', 'средних, 8…50 кг', 'мелких, до 8 кг')
        for index, value in enumerate(subheadings, 1):
            table.cell(1, index).text = value
        for cell, value in zip(table.rows[2].cells, ('Единичное', 'до 5', 'до 10', 'до 100')):
            cell.text = value
        format_tables(doc)
        self.assertEqual(tuple(cell.text for cell in table.rows[1].cells[1:]),
                         tuple(text.replace(' кг', '\u00a0кг') for text in subheadings))

    def test_explicit_introductory_subheadings_start_with_lowercase(self):
        doc = self.document()
        labels = ('В том числе НДС', 'Из них годных', 'По видам', 'На входе',
                  'Количество штук', 'крупных, 50 кг и более', 'Водоизмещение')
        table = doc.add_table(rows=3, cols=len(labels))
        table.rows[1]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        for index, label in enumerate(labels):
            table.cell(0, index).text = 'Показатель'
            table.cell(1, index).text = label
            table.cell(2, index).text = '1'
        format_tables(doc)
        self.assertEqual(tuple(cell.text for cell in table.rows[1].cells),
                         ('в том числе НДС', 'из них годных', 'по видам', 'на входе',
                          'Количество штук', 'крупных, 50\u00a0кг и более', 'Водоизмещение'))

    def test_multisheet_figure_first_sheet_need_not_be_explicit(self):
        doc = self.document()
        doc.add_paragraph('На рисунке 1 приведена схема.')
        picture(doc)
        doc.add_paragraph('Рисунок 1 – Блок-схема процессов при проектировании')
        picture(doc)
        doc.add_paragraph('Рисунок 1, лист 2')
        report = validate_document(doc, analyze_document_zones(doc), work_type='kr')
        self.assertFalse(any('дубликат' in w or 'последовательность листов' in w for w in report.warnings))
        self.assertEqual(report.stats['figures_count'], 1)
        out, report = self.format(doc)
        self.assertEqual(len(out.inline_shapes), 2)
        captions = [figure_caption_text(p).replace('\xa0', ' ') for p, _, kind, _ in analyze_document_zones(out)
                    if kind.value == 'FIGURE_CAPTION']
        self.assertEqual(captions, ['Рисунок 1 – Блок-схема процессов при проектировании', 'Рисунок 1, лист 2'])
        self.assertEqual(report.stats['figures_count'], 1)

    def test_duplicate_numbers_and_skipped_sheets_still_warn(self):
        for labels, issue in ((('Рисунок 1 – Первый', 'Рисунок 1 – Второй'), 'дубликат'),
                              (('Рисунок 1 – Схема', 'Рисунок 1, лист 3'), 'последовательность листов')):
            with self.subTest(labels=labels):
                doc = self.document()
                for label in labels:
                    doc.add_paragraph(label)
                report = validate_document(doc, analyze_document_zones(doc), work_type='kr')
                self.assertTrue(any(issue in w for w in report.warnings))


if __name__ == '__main__':
    unittest.main()
