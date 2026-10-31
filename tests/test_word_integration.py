"""Опциональная проверка на установленном Microsoft Word, не эмуляция COM.

Windows: set STO_WORD_INTEGRATION=1, затем python -m unittest tests.test_word_integration -v
"""
import os
import sys
import tempfile
from pathlib import Path
import unittest
from contextlib import nullcontext

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from sto.formatter import process_docx_document


@unittest.skipUnless(sys.platform == 'win32' and os.environ.get('STO_WORD_INTEGRATION') == '1',
                     'Нужен Microsoft Word на Windows и STO_WORD_INTEGRATION=1')
class WordIntegrationTests(unittest.TestCase):
    def document_folder(self):
        artifacts = os.environ.get('STO_WORD_TEST_ARTIFACTS')
        if not artifacts:
            return tempfile.TemporaryDirectory()
        folder = Path(artifacts)
        folder.mkdir(parents=True, exist_ok=True)
        return nullcontext(tempfile.mkdtemp(prefix=self._testMethodName + '-', dir=folder))

    def test_table_header_and_first_data_row_share_physical_page(self):
        import pythoncom
        import win32com.client
        with self.document_folder() as folder:
            source, output = Path(folder) / 'header.docx', Path(folder) / 'header-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            for index in range(39):
                doc.add_paragraph(f'Строка основного текста {index}.')
            doc.add_paragraph('Данные представлены в таблице 1.')
            doc.add_paragraph('Таблица 1 – Сравнение показателей')
            table = doc.add_table(rows=20, cols=2)
            for index, row in enumerate(table.rows):
                row.cells[0].text = 'Показатель' if index == 0 else f'Данные {index}'
                row.cells[1].text = 'Значение' if index == 0 else str(index)
            doc.save(source)
            process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            pythoncom.CoInitialize()
            word, opened = None, None
            try:
                word = win32com.client.DispatchEx('Word.Application')
                word.Visible = False
                word.DisplayAlerts = False
                opened = word.Documents.Open(str(output), ReadOnly=True)
                opened.ActiveWindow.View.Type = 3  # wdPrintView: реальные физические страницы
                opened.Repaginate()
                for table in opened.Tables:
                    pages = {}
                    for cell in table.Range.Cells:
                        point = cell.Range.Duplicate
                        point.Collapse(1)
                        pages.setdefault(cell.RowIndex, int(point.Information(3)))
                    self.assertIn(2, pages)
                    self.assertEqual(pages[1], pages[2])
            finally:
                if opened is not None:
                    opened.Close(SaveChanges=0)
                if word is not None:
                    word.Quit()
                pythoncom.CoUninitialize()

    def test_uploaded_frame_survives_actual_word_update(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'frame.docx', Path(folder) / 'frame-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            for index in range(80):
                doc.add_paragraph(f'Короткая строка проекта номер {index}.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kp', update_word=True,
                                           project_frame='uploaded', project_info={'designation': 'КП-001 ПЗ'})
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            self.assertGreater(report.stats['pages_count'], 1)
            result = Document(output)
            first = result.sections[0].first_page_header._element
            values = first.xpath('.//w:t/text()')
            self.assertIn('КП-001 ПЗ', ''.join(values))
            totals = [''.join(field.xpath('.//w:t/text()')) for field in first.xpath('.//w:fldSimple')
                      if 'NUMPAGES' in field.get(qn('w:instr'), '')]
            stack = []
            for node in first.iter():
                if node.tag == qn('w:fldChar'):
                    kind = node.get(qn('w:fldCharType'))
                    if kind == 'begin':
                        stack.append(['', '', False])
                    elif kind == 'separate' and stack:
                        stack[-1][2] = True
                    elif kind == 'end' and stack:
                        code, value, _ = stack.pop()
                        if 'NUMPAGES' in code:
                            totals.append(value)
                elif stack and node.tag == qn('w:instrText'):
                    stack[-1][0] += node.text or ''
                elif stack and stack[-1][2] and node.tag == qn('w:t'):
                    stack[-1][1] += node.text or ''
            self.assertIn(str(report.stats['pages_count']), totals)
            self.assertTrue(first.xpath('.//wp:anchor'))

    def test_project_first_page_and_actual_layout_checks(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'project.docx', Path(folder) / 'project-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            for index in range(140):
                doc.add_paragraph(f'Короткая строка проекта номер {index}.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kp', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertGreaterEqual(len(result.sections), 2, report.warnings)
            self.assertAlmostEqual(result.sections[0].bottom_margin.mm, 60, delta=.1)
            self.assertAlmostEqual(result.sections[1].bottom_margin.mm, 35, delta=.1)

    def test_multipage_table_with_merged_two_row_header(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'source.docx', Path(folder) / 'output.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            doc.add_paragraph('Данные представлены в таблице 1.')
            doc.add_paragraph('Таблица 1 – Исходные данные')
            table = doc.add_table(rows=62, cols=3)
            table.cell(0, 0).text = 'Показатель'
            table.cell(0, 0).merge(table.cell(1, 0))
            table.cell(0, 1).text = 'Характеристики'
            table.cell(0, 1).merge(table.cell(0, 2))
            table.cell(1, 1).text = 'Значение'
            table.cell(1, 2).text = 'Единица'
            for row in table.rows[:2]:
                row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
            for index in range(2, 62):
                table.cell(index, 0).text = f'DATA-{index:03}'
                table.cell(index, 1).text = str(index)
                table.cell(index, 2).text = 'м'
                table.rows[index].height = Mm(12)
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertIsNotNone(report.stats['pages_count'], report.warnings)
            self.assertGreater(report.stats['pages_count'], 1)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertGreater(len(result.tables), 1, report.warnings)
            contents = [cell.text for t in result.tables for row in t.rows for cell in row.cells]
            for index in range(2, 62):
                self.assertEqual(contents.count(f'DATA-{index:03}'), 1)
            for t in result.tables:
                self.assertEqual(len(t._tbl.xpath('./w:tr[position() <= 2]/w:trPr/w:tblHeader')), 2)
            labels = [p.text.replace('\u00a0', ' ').strip() for p in result.paragraphs if 'таблицы 1' in p.text]
            self.assertEqual(labels, ['Продолжение таблицы 1'] * (len(result.tables) - 2) + ['Окончание таблицы 1'])
