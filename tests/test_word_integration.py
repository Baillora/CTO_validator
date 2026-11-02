"""Опциональная проверка на установленном Microsoft Word, не эмуляция COM.

Windows: set STO_WORD_INTEGRATION=1, затем python -m unittest tests.test_word_integration -v
"""
import os
import base64
import sys
import tempfile
from pathlib import Path
import unittest
from contextlib import nullcontext

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from sto.formatter import process_docx_document


@unittest.skipUnless(sys.platform == 'win32' and os.environ.get('STO_WORD_INTEGRATION') == '1',
                     'Нужен Microsoft Word на Windows и STO_WORD_INTEGRATION=1')
class WordIntegrationTests(unittest.TestCase):
    def test_annotation_counts_formula_number_and_nested_fonts_in_word(self):
        from tests.test_remaining_compliance import equation
        from sto.annotations import summary_counters
        with self.document_folder() as folder:
            source, output = Path(folder) / 'compliance.docx', Path(folder) / 'compliance-out.docx'
            doc = Document()
            doc.add_paragraph('АННОТАЦИЯ')
            doc.add_paragraph('Ключевые слова: Система; данные; разработка; метод; анализ.')
            doc.add_paragraph('Работа содержит 999 страниц, 999 таблиц, 999 рисунков, 999 приложений, 999 источников.')
            doc.add_paragraph('ВВЕДЕНИЕ')
            doc.add_paragraph('Данные приведены в таблице 1.')
            doc.add_paragraph('Таблица 1 – Параметры')
            table = doc.add_table(rows=2, cols=1)
            table.cell(0, 0).text = 'Показатель'
            nested = table.cell(1, 0).add_table(rows=2, cols=1)
            nested.cell(0, 0).text = 'Свойство'
            p = nested.cell(1, 0).paragraphs[0]
            run = p.add_run('Проверяемое значение')
            run.font.name, run.font.size = 'Arial', Pt(18)
            equation(doc.add_paragraph())
            doc.add_paragraph('где a – первая величина; b – вторая величина.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            self.assertIsNotNone(report.stats['pages_count'], report.warnings)
            result = Document(output)
            summary = next(p.text for p in result.paragraphs if p.text.startswith('Работа содержит'))
            numbers = {key: int(value) for key, value, _, _ in summary_counters(summary)}
            self.assertEqual(numbers['pages_count'], report.stats['pages_count'])
            self.assertEqual(numbers['tables_count'], 1)
            self.assertEqual(numbers['figures_count'], 0)
            self.assertEqual(numbers['sources_count'], 0)
            formula = next(p for p in result.paragraphs if p._p.xpath('.//m:oMath'))
            self.assertTrue(formula.text.rstrip().endswith('(1)'))
            nested = result.tables[0].cell(1, 0).tables[0]
            run = next(r for r in nested.cell(1, 0).paragraphs[0].runs if r.text.strip())
            self.assertEqual(run.font.size.pt, 12)
            self.assertEqual(run.font.name, 'Liberation Serif')

    def test_textbox_caption_and_sequence_field_survive_word(self):
        from tests.test_remaining_compliance import textbox_caption
        with self.document_folder() as folder:
            source, output = Path(folder) / 'textbox.docx', Path(folder) / 'textbox-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            doc.add_paragraph('Схема показана на рисунке 1.')
            textbox_caption(doc, numbered_field=True)
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            texts = result._element.xpath('.//w:txbxContent//w:t/text()')
            self.assertEqual(''.join(texts).replace('\u00a0', ' '), 'Рисунок 1 – Схема')
            instructions = result._element.xpath('.//w:txbxContent//w:fldSimple/@w:instr | .//w:txbxContent//w:instrText/text()')
            self.assertTrue(any('SEQ' in instruction for instruction in instructions))
            self.assertEqual(report.stats['figures_count'], 1)
            self.assertFalse(any(p.text.startswith('Рисунок') for p in result.paragraphs))

    def rich_source(self, folder):
        from docx.enum.section import WD_SECTION_START, WD_ORIENT
        from docx.enum.text import WD_BREAK
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        image = Path(folder) / 'pixel.png'
        image.write_bytes(base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='))
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Данные приведены в таблице 1.')
        section = doc.add_section(WD_SECTION_START.NEW_PAGE)
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = Mm(297), Mm(210)
        doc.add_paragraph('Таблица 1 – Проверка объектов')
        table = doc.add_table(rows=41, cols=2)
        table.cell(0, 0).text, table.cell(0, 1).text = 'Ключ', 'Данные'
        for index in range(1, 41):
            table.cell(index, 0).text = f'DATA-{index:03}'
            table.cell(index, 1).text = str(index)
            table.rows[index].height = Mm(12)
        table.cell(10, 1).paragraphs[0].add_run().add_picture(str(image), width=Mm(8))
        p = table.cell(15, 1).paragraphs[0]
        link, run, text = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        link.set(qn('r:id'), doc.part.relate_to('https://example.org/source', RT.HYPERLINK, is_external=True))
        text.text = 'Источник'
        run.append(text)
        link.append(run)
        p._p.append(link)
        field = OxmlElement('w:fldSimple')
        field.set(qn('w:instr'), ' PAGE ')
        table.cell(20, 1).paragraphs[0]._p.append(field)
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        doc.add_paragraph('Текст после ручного разрыва страницы.')
        source = Path(folder) / 'rich-source.docx'
        doc.save(source)
        return source

    def assert_rich_result(self, path, report):
        self.assertTrue(report.stats['layout_checked'], report.warnings)
        self.assertIsNotNone(report.stats['pages_count'], report.warnings)
        doc = Document(path)
        values = [cell.text for table in doc.tables for row in table.rows for cell in row.cells]
        for index in range(1, 41):
            self.assertEqual(values.count(f'DATA-{index:03}'), 1)
        self.assertEqual(len(doc.inline_shapes), 1)
        self.assertIn('https://example.org/source', [rel.target_ref for rel in doc.part.rels.values() if rel.is_external])
        instructions = doc._element.xpath('.//w:fldSimple/@w:instr | .//w:instrText/text()')
        self.assertTrue(any('PAGE' in text for text in instructions))
        self.assertTrue(any(abs(section.page_width.mm - 297) < 1 for section in doc.sections))
        self.assertIn('Текст после ручного разрыва страницы.', [p.text for p in doc.paragraphs])
        return doc

    def test_table_images_fields_links_landscape_and_manual_break(self):
        with self.document_folder() as folder:
            source, output = self.rich_source(folder), Path(folder) / 'rich-out.docx'
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assert_rich_result(output, report)

    def test_repeated_word_processing_preserves_objects_and_table_parts(self):
        with self.document_folder() as folder:
            source = self.rich_source(folder)
            first, second = Path(folder) / 'first.docx', Path(folder) / 'second.docx'
            report = process_docx_document(str(source), str(first), work_type='kr', update_word=True)
            before = self.assert_rich_result(first, report)
            report = process_docx_document(str(first), str(second), work_type='kr', update_word=True)
            after = self.assert_rich_result(second, report)
            self.assertEqual(len(before.tables), len(after.tables))
            self.assertEqual([p.text for p in before.paragraphs], [p.text for p in after.paragraphs])

    def test_spds_first_and_following_pages(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'spds.docx', Path(folder) / 'spds-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            for index in range(100):
                doc.add_paragraph(f'Строка проекта {index}.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kp', update_word=True,
                                           project_standard='spds', project_info={'designation': 'СПДС-001 ПЗ', 'stage': 'У'})
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertGreaterEqual(len(result.sections), 2)
            self.assertIn('Стадия', ''.join(result.sections[0].first_page_footer._element.xpath('.//w:t/text()')))
            self.assertIn('Кол.уч.', ''.join(result.sections[1].footer._element.xpath('.//w:t/text()')))
            self.assertAlmostEqual(result.sections[1].bottom_margin.mm, 35, delta=.1)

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
