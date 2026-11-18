"""Регрессии сохранности ссылок и текста, оформления таблиц, заголовков, рисунков и SDT."""
from io import BytesIO
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.text.paragraph import Paragraph
from lxml.etree import tostring

from sto.config import PRIMARY_FONT
from sto.formatter import process_docx_document
from sto.safe_text import is_inline_code_run
from sto.templates_generator import build_title_page_doc, TITLE_DEFINITIONS
from tests.test_audit_recheck import picture_bytes


def report_document():
    doc = Document()
    doc.add_paragraph('ХОД РАБОТЫ')
    return doc


def add_sources(doc):
    doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
    doc.add_paragraph('1. Яковлев, Я. Я. Эксперимент. Москва : Наука, 2020. 120 с.')
    doc.add_paragraph('2. Абрамов, А. А. Методика. Москва : Наука, 2021. 120 с.')


def add_short_table(doc):
    doc.add_paragraph('Результаты приведены в таблице 1.')
    doc.add_paragraph('Таблица 1 – Результаты измерений')
    table = doc.add_table(rows=2, cols=1)
    table.cell(0, 0).text = 'Значение'
    text = 'Первая серия измерений завершена успешно. ' * 5 + 'КОНЕЦ СЕРИИ.'
    table.cell(1, 0).paragraphs[0].add_run(text).font.size = Pt(6)
    table.rows[1].height = Mm(7)
    table.rows[1].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    return text


def wrap_control(paragraph, name, *, locked=False):
    control, props, tag, content = (OxmlElement('w:' + n) for n in ('sdt', 'sdtPr', 'tag', 'sdtContent'))
    tag.set(qn('w:val'), name)
    props.append(tag)
    if locked:
        lock = OxmlElement('w:lock')
        lock.set(qn('w:val'), 'sdtContentLocked')
        props.append(lock)
    paragraph._p.addprevious(control)
    content.append(paragraph._p)
    control.extend((props, content))
    return control


class ReportFormattingRecheckTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)

    def format(self, doc, **options):
        source, target = self.folder / 'input.docx', self.folder / 'output.docx'
        doc.save(source)
        before = source.read_bytes()
        report = process_docx_document(source, target, work_type='lab', update_word=False, **options)
        self.assertEqual(source.read_bytes(), before)
        return Document(target), report

    def test_sorting_updates_reference_beside_code_and_preserves_index(self):
        doc = report_document()
        paragraph = doc.add_paragraph('Выражение ')
        style = doc.styles.add_style('Imported Inline Console', WD_STYLE_TYPE.CHARACTER)
        style.font.name = 'Consolas'
        code = 'values [1] == limits [42]'
        paragraph.add_run(code).style = style
        paragraph.add_run(' показано в источнике [1], готовность 70%.')
        add_sources(doc)
        for mode, number, author in (('alpha', 2, 'Абрамов'), ('chrono', 1, 'Яковлев')):
            with self.subTest(mode=mode):
                doc, report = self.format(doc, bib_reorder=mode)
                paragraph = doc.paragraphs[1]
                self.assertEqual(''.join(run.text for run in paragraph.runs if is_inline_code_run(run._r)), code)
                self.assertIn(f'источнике [{number}]', paragraph.text)
                self.assertIn('70\u00a0%', paragraph.text)
                self.assertTrue(any(p.text.startswith(f'1. {author}') for p in doc.paragraphs))
                self.assertEqual(report.checks['Перестановка источников']['status'], 'fixed')
                self.assertFalse(report.errors, report.errors)

    def test_partial_code_overlap_leaves_bibliography_unchanged(self):
        doc = report_document()
        p = doc.add_paragraph('Отсылка [')
        p.add_run('1').font.name = 'Consolas'
        p.add_run('] оформлена разными стилями.')
        add_sources(doc)
        result, report = self.format(doc, bib_reorder='alpha')
        self.assertIn('Отсылка [1]', result.paragraphs[1].text)
        self.assertTrue(any(p.text.startswith('1. Яковлев') for p in result.paragraphs))
        self.assertEqual(report.checks['Перестановка источников']['status'], 'not_checked')
        self.assertTrue(any('отсылка пересекает фрагмент кода' in warning for warning in report.warnings))

    def test_literal_in_table_header_and_cells_survives_repeated_formatting(self):
        doc = report_document()
        doc.add_paragraph('В таблице 1 приведены значения.')
        doc.add_paragraph('Таблица 1 – Пример листинга')
        table = doc.add_table(rows=2, cols=1)
        style = doc.styles.add_style('Imported Table Console', WD_STYLE_TYPE.PARAGRAPH)
        style.font.name = 'Consolas'
        literals = ('"70%". ', '"cлово; 20°C"')
        for cell, text in zip(table.column_cells(0), literals):
            p = cell.paragraphs[0]
            p.style = style
            p.add_run(text)
        for _ in range(2):
            doc, report = self.format(doc)
            self.assertEqual(tuple(cell.text for cell in doc.tables[0].column_cells(0)), literals)
            self.assertFalse(report.pending_fixes, report.pending_fixes)

    def test_manual_markers_keep_interword_spaces_and_internal_tabs(self):
        doc = report_document()
        for marker in ('а)', '1)', '–'):
            paragraph = doc.add_paragraph()
            paragraph.add_run(marker + '\tПервый').bold = True
            paragraph.add_run(' элемент\tзначение')
        result, _ = self.format(doc)
        for paragraph, marker in zip(result.paragraphs[1:], ('а)', '1)', '–')):
            self.assertEqual(paragraph.text, marker + '\u00a0Первый элемент\tзначение')
            self.assertTrue(next(run.bold for run in paragraph.runs if 'Первый' in run.text))

    def test_short_table_rows_can_expand_without_modifying_title_form(self):
        doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
        doc.tables[0].rows[0].height = Mm(6)
        doc.tables[0].rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        doc.add_paragraph('ХОД РАБОТЫ')
        text = add_short_table(doc)
        result, _ = self.format(doc)
        self.assertEqual(result.tables[0].rows[0].height_rule, WD_ROW_HEIGHT_RULE.EXACTLY)
        row = result.tables[1].rows[1]
        self.assertEqual(row.height_rule, WD_ROW_HEIGHT_RULE.AT_LEAST)
        self.assertAlmostEqual(row.height.mm, 7, delta=.03)
        self.assertEqual(row.cells[0].text, text)
        self.assertTrue(all(run.font.size.pt == 12 for run in row.cells[0].paragraphs[0].runs))

    def test_numbered_headings_override_direct_spacing_and_font_flags(self):
        doc = report_document()
        for level, number in enumerate(('1', '1.1', '1.1.1', '1.1.1.1'), 1):
            heading = doc.add_paragraph(f'{number} Название', f'Heading {level}')
            heading.paragraph_format.line_spacing = 2
            heading.runs[0].bold = level == 4
            heading.runs[0].italic = False
            heading.runs[0].font.all_caps = False
            doc.add_paragraph('Этот абзац содержит результаты эксперимента.')
        result, _ = self.format(doc)
        headings = [p for p in result.paragraphs if p.text.startswith('1')]
        self.assertEqual(len(headings), 4)
        for level, heading in enumerate(headings, 1):
            self.assertEqual(heading.paragraph_format.line_spacing, 1.0)
            self.assertEqual(heading.runs[0].bold, level != 4)
        self.assertTrue(headings[0].runs[0].font.all_caps)
        self.assertTrue(headings[-1].runs[0].italic)

    def test_picture_and_caption_discard_asymmetric_indents(self):
        for same_paragraph in (False, True):
            with self.subTest(same_paragraph=same_paragraph):
                doc = report_document()
                doc.add_paragraph('На рисунке 1 представлен результат.')
                picture = doc.add_paragraph()
                picture.add_run().add_picture(BytesIO(picture_bytes()), width=Mm(100))
                caption = picture if same_paragraph else doc.add_paragraph()
                if same_paragraph:
                    picture.add_run().add_break()
                caption.add_run('Рисунок 1 – Результат')
                for p in (picture, caption):
                    p.paragraph_format.left_indent = Mm(40)
                    p.paragraph_format.right_indent = Mm(10)
                result, _ = self.format(doc)
                self.assertEqual(len(result.inline_shapes), 1)
                paragraphs = [p for p in result.paragraphs if p._p.xpath('.//w:drawing') or p.text.startswith('Рисунок')]
                self.assertEqual(len(paragraphs), 1 if same_paragraph else 2)
                for p in paragraphs:
                    self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.CENTER)
                    self.assertEqual(p.paragraph_format.left_indent, 0)
                    self.assertEqual(p.paragraph_format.right_indent, 0)

    def test_control_text_is_formatted_and_locked_content_reported(self):
        doc = report_document()
        values = ('Произвольный текст в SDT', 'Заблокированный абзац')
        metadata = []
        for index, text in enumerate(values):
            p = doc.add_paragraph(text)
            p.runs[0].font.name, p.runs[0].font.size = 'Arial', Pt(22)
            p.paragraph_format.line_spacing = 2
            control = wrap_control(p, str(index), locked=index == 1)
            metadata.append(tostring(control.find(qn('w:sdtPr'))))
        result, report = self.format(doc)
        self.assertEqual([tostring(p) for p in result._element.xpath('.//w:sdtPr')], metadata)
        formatted, locked = [Paragraph(p, result._body) for p in result._element.xpath('.//w:sdtContent/w:p')]
        self.assertEqual((formatted.text, locked.text), values)
        self.assertEqual(formatted.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertAlmostEqual(formatted.paragraph_format.first_line_indent.mm, 12.5, delta=.03)
        self.assertEqual(formatted.paragraph_format.line_spacing, 1)
        self.assertTrue(all(r.font.name == PRIMARY_FONT and r.font.size.pt == 14 for r in formatted.runs))
        self.assertEqual(locked.runs[0].font.size.pt, 22)
        self.assertEqual(locked.paragraph_format.line_spacing, 2)
        self.assertEqual(report.checks['Текст в элементах управления Word']['status'], 'needs_review')
        self.assertTrue(any(values[1] in item['message'] for item in report.review_items))
