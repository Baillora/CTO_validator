"""Сохранность содержимого, геометрия секций и отсылки после оформления DOCX."""
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from sto import config as cfg
from sto.formatter import process_docx_document
from sto.page_layout import paper_format, section_for_block
from sto.page_numbers import has_page_number
from sto.xml_helpers import get_paragraph_numpr_info, parse_numbering_definitions
from tests.test_object_preservation_regressions import PIXEL


class DocumentFormattingTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.folder = Path(directory.name)
        self.input = self.folder / 'source.docx'
        self.passes = 0

    def format(self, document, **options):
        self.passes += 1
        output = self.folder / f'formatted-{self.passes}.docx'
        document.save(self.input)
        report = process_docx_document(str(self.input), str(output), update_word=False, **options)
        return Document(output), report

    def test_spacing_after_figures_and_tables_before_headings(self):
        for object_type in ('figure', 'table'):
            for level, number in ((2, '1.2'), (3, '1.2.3'), (4, '1.2.3.1')):
                with self.subTest(object_type=object_type, level=level):
                    document = Document()
                    document.add_paragraph('Далее приведены результаты.')
                    if object_type == 'figure':
                        document.add_picture(BytesIO(PIXEL), width=Mm(30))
                        document.add_paragraph('Рисунок 1 – Схема')
                    else:
                        document.add_paragraph('Таблица 1 – Результаты')
                        document.add_table(rows=1, cols=1).cell(0, 0).text = 'Значение'
                        document.add_paragraph()
                        document.add_paragraph()
                    title = f'{number} Анализ результатов'
                    document.add_paragraph(title)
                    document.add_paragraph('Результаты подтверждены повторным измерением.')

                    for _ in range(2):
                        document, _report = self.format(document)
                        heading = next(p for p in document.paragraphs if p.text == title)
                        self.assertEqual(heading.style.name, f'Heading {level}')
                        previous = heading._p.getprevious()
                        if level == 2:
                            self.assertEqual(heading.paragraph_format.space_before.pt, cfg.SPACING_HEADING_2_BEFORE)
                        else:
                            self.assertEqual(heading.paragraph_format.space_before.pt, 0)
                            self.assertEqual(heading.paragraph_format.space_after.pt, 0)
                            self.assertEqual(previous.tag, qn('w:p'))
                            self.assertEqual(previous.text, '')
                            self.assertEqual(previous.xpath('./w:pPr/w:rPr/w:sz/@w:val'), ['28'])
                            previous = previous.getprevious()
                        if object_type == 'figure':
                            self.assertTrue(previous.text.startswith('Рисунок 1'))
                            self.assertTrue(previous.getprevious().xpath('.//w:drawing'))
                        else:
                            self.assertIs(previous, document.tables[0]._tbl)

    def test_table_with_tracked_insertions_survives_repeated_formatting(self):
        document = Document()
        document.add_paragraph('В основной части приведены результаты')
        document.add_paragraph('Таблица 1 – Измерения')
        table = document.add_table(rows=2, cols=1)
        attributes = {'author': 'Автор', 'date': '2026-11-01T10:00:00Z'}
        for index, value in enumerate(('Показатель', '24,5')):
            paragraph = table.cell(index, 0).paragraphs[0]
            revision = OxmlElement('w:ins')
            for name, attr in dict(attributes, id=str(index + 1)).items():
                revision.set(qn('w:' + name), attr)
            revision.append(paragraph.add_run(value)._r)
            paragraph._p.append(revision)
        for _ in range(2):
            document, _report = self.format(document)
            self.assertEqual(len(document.tables), 1)
            for index, value in enumerate(('Показатель', '24,5')):
                revision, = document.tables[0].cell(index, 0)._tc.xpath('.//w:ins')
                self.assertEqual(revision.get(qn('w:id')), str(index + 1))
                self.assertEqual(revision.get(qn('w:author')), attributes['author'])
                self.assertEqual(revision.get(qn('w:date')), attributes['date'])
                self.assertEqual([node.text for node in revision.iter(qn('w:t'))], [value])

    def test_caption_preserves_an_index_math_and_two_independent_fields(self):
        document = Document()
        document.add_paragraph('Результат представлен на рисунке 1.')
        document.add_picture(BytesIO(PIXEL), width=Mm(30))
        caption = document.add_paragraph('рис. ')
        instructions = [' SEQ Рисунок ', r' SEQ Опыт \r 7 ']

        def field(code, value):
            element = OxmlElement('w:fldSimple')
            element.set(qn('w:instr'), code)
            element.append(caption.add_run(value)._r)
            caption._p.append(element)

        field(instructions[0], '1')
        caption.add_run(' - концентрация CO')
        caption.add_run('2').font.subscript = True
        caption.add_run(' при ')
        math, run, text = (OxmlElement(tag) for tag in ('m:oMath', 'm:r', 'm:t'))
        text.text = 'T = 300 K'
        run.append(text)
        math.append(run)
        caption._p.append(math)
        caption.add_run(', опыт ')
        field(instructions[1], '7')
        for _ in range(2):
            document, _report = self.format(document)
            caption = next(p for p in document.paragraphs if 'Концентрация CO' in p.text)
            self.assertTrue(caption.text.startswith('Рисунок '))
            self.assertEqual(caption._p.xpath('.//m:t/text()'), ['T = 300 K'])
            self.assertEqual(caption._p.xpath('.//w:fldSimple/@w:instr'), instructions)
            self.assertEqual(caption._p.xpath('.//w:fldSimple[2]//w:t/text()'), ['7'])
            self.assertEqual(caption._p.xpath('./w:r[w:rPr/w:vertAlign[@w:val="subscript"]]/w:t/text()'), ['2'])
            self.assertEqual(len(document.inline_shapes), 1)

    def test_formula_arguments_survive_numbering_on_two_passes(self):
        document = Document()
        document.add_paragraph('Вычислим арктангенс для аргумента 2.')
        document.add_paragraph('y = arctan (2)')
        document.add_paragraph('Сравним с синусом.')
        document.add_paragraph('z = sin (2)')
        for _ in range(2):
            document, _report = self.format(document)
            formulas = [p.text for p in document.paragraphs if ' = ' in p.text]
            self.assertEqual(formulas, ['y = arctan (2)\t(1)', 'z = sin (2)\t(2)'])

    def test_column_header_preserves_mixed_case_symbol(self):
        document = Document()
        table = document.add_table(rows=2, cols=2)
        for row, values in zip(table.rows, [('pH раствора', 'температура'), ('7', '20')]):
            for cell, value in zip(row.cells, values):
                cell.text = value
        document, _report = self.format(document)
        self.assertEqual([c.text for c in document.tables[0].rows[0].cells], ['pH раствора', 'Температура'])

    def test_inherited_bullets_use_one_marker_and_canonical_indent(self):
        document = Document()
        paragraph = document.add_paragraph('Проверка первого уровня;', style='List Bullet')
        paragraph.paragraph_format.left_indent = Mm(8)
        paragraph.paragraph_format.first_line_indent = Mm(-3)
        paragraph._p.pPr.ind.set(qn('w:startChars'), '80')
        document.add_paragraph('– Второй элемент.', style='List Bullet')
        for _ in range(2):
            document, _report = self.format(document)
            items = document.paragraphs
            self.assertEqual([p.text for p in items], ['Проверка первого уровня;', 'Второй элемент.'])
            numbering = parse_numbering_definitions(document)
            for item in items:
                num_id, level = get_paragraph_numpr_info(item)
                self.assertEqual(numbering[num_id][level]['lvlText'], '–')
                self.assertEqual(item.paragraph_format.left_indent, 0)
                self.assertEqual(item.paragraph_format.first_line_indent.twips, 709)
                self.assertFalse(item._p.xpath('./w:pPr/w:ind/@w:hanging | ./w:pPr/w:ind/@w:startChars'))

    def test_text_and_a3_table_split_on_an_explicit_page_break(self):
        document = Document()
        document.sections[0].page_width, document.sections[0].page_height = Mm(297), Mm(420)
        document.sections[0].footer.paragraphs[0].text = 'Служебная строка'
        document.add_paragraph('ВВЕДЕНИЕ')
        document.add_paragraph('Значения приведены в таблице 1.')
        document.add_page_break()
        document.add_paragraph('Таблица 1 – Результаты')
        table = document.add_table(rows=2, cols=1)
        table.cell(0, 0).text = 'Значение'
        table.cell(1, 0).text = '10'
        for _ in range(2):
            document, report = self.format(document)
            self.assertEqual([paper_format(s) for s in document.sections], ['A4', 'A3'])
            self.assertEqual(paper_format(section_for_block(document, document.tables[0])), 'A3')
            self.assertEqual(document.sections[1].start_type, WD_SECTION_START.NEW_PAGE)
            self.assertFalse(document._element.xpath('.//w:br[@w:type="page"] | .//w:pgNumType[@w:start]'))
            self.assertFalse(has_page_number(document.sections[0].first_page_footer._element))
            for section in document.sections:
                self.assertTrue(has_page_number(section.footer._element))
                self.assertIn('Служебная строка', [p.text for p in section.footer.paragraphs])
                self.assertEqual(section.left_margin.twips, Mm(25).twips)
            self.assertFalse(any('одной секции A3' in issue for issue in report.warnings))

    def test_mixed_a3_without_a_safe_boundary_is_reported(self):
        document = Document()
        document.sections[0].page_width, document.sections[0].page_height = Mm(297), Mm(420)
        document.add_paragraph('Измеренные значения приведены ниже.')
        document.add_table(rows=1, cols=1).cell(0, 0).text = '10'
        document, report = self.format(document)
        self.assertEqual([paper_format(s) for s in document.sections], ['A3'])
        self.assertTrue(any('Секция 1' in issue and '7.1.1' in issue for issue in report.warnings))

    def test_object_links_resolve_ranges_and_ignore_code_and_captions(self):
        document = Document()
        document.add_paragraph('Результаты показаны на рисунках 2.1–2.3 и в таблице 88.')
        document.add_paragraph('Данные на рисунке 2.1 сопоставлены с таблицей 1.')
        document.add_paragraph('Литерал «на рисунке 96».').runs[0].font.name = 'Consolas'
        for number in ('2.1', '2.3'):
            document.add_picture(BytesIO(PIXEL), width=Mm(30))
            document.add_paragraph(f'Рисунок {number} – График по таблице 97')
        document.add_paragraph('Таблица 1 – Измерения')
        document.add_table(rows=1, cols=1).cell(0, 0).text = '10'
        _output, report = self.format(document)
        broken = [error for error in report.errors if 'Ссылка на несуществующ' in error]
        self.assertEqual(len(broken), 2, broken)
        self.assertTrue(any('Абзац 1' in error and 'рисунок 2.2' in error for error in broken))
        self.assertTrue(any('Абзац 1' in error and 'таблицу 88' in error for error in broken))

    def test_appendix_range_skips_excluded_letters_and_preserves_targets(self):
        document = Document()
        document.add_paragraph('Сравнение приведено в приложениях Е–Ж.')
        for letter in 'АБВГДЖЕ':
            document.add_paragraph(f'ПРИЛОЖЕНИЕ {letter} (справочное) – Измерения {letter}')
            document.add_paragraph('Материалы испытания.')
        _output, before = self.format(document)
        self.assertFalse(any('Приложение Ж не найдена ссылка' in issue for issue in before.warnings))
        document, after = self.format(document, renumber_appendices=True)
        self.assertEqual(after.checks['Перенумерация приложений']['status'], 'fixed')
        self.assertIn('приложениях Ж, Е', document.paragraphs[0].text)
        self.assertTrue(any(p.text.startswith('ПРИЛОЖЕНИЕ Е\n') and p.text.endswith('Измерения Ж')
                            for p in document.paragraphs))

    def test_citations_keep_source_groups_and_page_qualifiers(self):
        document = Document()
        document.add_paragraph('См. [1–2] и [1, с. 47; 2].')
        document.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        document.add_paragraph('1. Яковлев. Книга. Москва : Наука, 2015. – 100 с.')
        document.add_paragraph('2. Антонов. Книга. Москва : Наука, 2014. – 120 с.')
        document, _report = self.format(document, bib_reorder='alpha')
        self.assertIn('[2; 1] и [2, с. 47; 1]', document.paragraphs[0].text.replace('\xa0', ' '))
        self.assertTrue(document.paragraphs[2].text.startswith('1. Антонов'))

    def test_detected_work_type_is_used_for_diagnostics(self):
        document = Document()
        document.add_paragraph('Отчёт по лабораторной работе № 11')
        document.add_paragraph('Красноярск 2026')
        document.add_page_break()
        document.add_paragraph('ВВЕДЕНИЕ')
        document.add_paragraph('Я проверил температуру.')
        document.add_paragraph('1 Основная часть')
        document.add_paragraph('Полученные значения сопоставлены.')
        _, detected = self.format(document)
        _, explicit = self.format(document, work_type='lab')
        self.assertEqual(detected.work_type, 'lab')
        self.assertEqual(detected.warnings, explicit.warnings)
        self.assertFalse(any('6.6' in issue or '5.9' in issue for issue in detected.warnings))
        _, coursework = self.format(document, work_type='kr')
        self.assertEqual(coursework.work_type, 'kr')
        self.assertTrue(any('5.9' in issue and '«я»' in issue and 'Курсовая' in issue
                            for issue in coursework.warnings))


if __name__ == '__main__':
    unittest.main()
