"""Курсовая с оглавлением SDT, смешанной нумерацией и SQL: обезличенные регрессии."""
import contextlib
import io
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Twips
from lxml.etree import tostring

from sto import config as cfg
from sto.classifier import analyze_document_zones, is_code_block
from sto.formatter import process_docx_document
from sto.validator import NormocontrolReport, validate_document
from sto.validation_helpers import has_structured_toc
from sto.word_checks import check_word_layout
from sto.xml_helpers import get_paragraph_numpr_info

SQL_VIEW = "CREATE VIEW v_items AS\nSELECT\n    i.id,\n    i.name,\n    'русский текст' AS label\nFROM items i;"


def add_numbered_table(doc):
    table = doc.add_table(rows=3, cols=2)
    for row, values in zip(table.rows, (('№', 'Свойство'), ('13', 'Первое значение'), ('20', 'Второе значение'))):
        for cell, value in zip(row.cells, values):
            cell.text = value
    for column, width in zip(table.columns, (471, 9168)):
        column.width = Twips(width)
    for row in table.rows:
        for cell, width in zip(row.cells, (471, 9168)):
            cell.width = Twips(width)
    return table


def add_toc_control(doc):
    control, props, content = OxmlElement('w:sdt'), OxmlElement('w:sdtPr'), OxmlElement('w:sdtContent')
    gallery = OxmlElement('w:docPartObj')
    name = OxmlElement('w:docPartGallery')
    name.set(qn('w:val'), 'Table of Contents')
    gallery.append(name)
    props.append(gallery)
    control.extend((props, content))
    header, run, text = OxmlElement('w:p'), OxmlElement('w:r'), OxmlElement('w:t')
    text.text = 'СОДЕРЖАНИЕ'
    run.append(text)
    header.append(OxmlElement('w:pPr'))
    header.append(run)
    content.append(header)
    p = OxmlElement('w:p')
    p.append(OxmlElement('w:pPr'))
    for tag, value in (('w:fldChar', 'begin'), ('w:instrText', ' TOC \\o "1-3" \\h \\z \\u '),
                       ('w:fldChar', 'separate'), ('w:t', '1 Анализ'), ('w:fldChar', 'end')):
        run, node = OxmlElement('w:r'), OxmlElement(tag)
        if tag == 'w:fldChar':
            node.set(qn('w:fldCharType'), value)
        else:
            node.text = value
        run.append(node)
        p.append(run)
    content.append(p)
    doc._body._element.insert(0, control)
    return control


def coursework_fixture():
    doc = Document()
    add_toc_control(doc)
    doc.add_paragraph('ВВЕДЕНИЕ')
    doc.add_paragraph('Сведения приведены в источнике [1].')
    root = doc.part.numbering_part.element
    for number in (90, 91):
        abstract = OxmlElement('w:abstractNum')
        abstract.set(qn('w:abstractNumId'), str(number))
        for level in range(3):
            node = OxmlElement('w:lvl')
            node.set(qn('w:ilvl'), str(level))
            for tag, val in (('w:start', '1'), ('w:numFmt', 'decimal'),
                             ('w:lvlText', '.'.join('%' + str(i) for i in range(1, level + 2)))):
                child = OxmlElement(tag)
                child.set(qn('w:val'), val)
                node.append(child)
            abstract.append(node)
        root.append(abstract)
        num = root.add_num(number)
        # add_num выбирает свободный id; используем возвращённое значение.
        if number == 90:
            first_id = num.numId
        else:
            second_id = num.numId

    def heading(text, level, number=None):
        p = doc.add_paragraph(text, style='List Paragraph' if number else 'Normal')
        outline = OxmlElement('w:outlineLvl')
        outline.set(qn('w:val'), str(level))
        p._p.get_or_add_pPr().append(outline)
        if number:
            num = p._p.pPr.get_or_add_numPr()
            num.get_or_add_numId().val = number
            num.get_or_add_ilvl().val = level
        p.runs[0].bold = True
        return p

    heading('1 Анализ', 0)
    heading('Логическая структура', 1, first_id)
    heading('Первый тип сущности', 2, second_id)
    heading('Второй тип сущности', 2, second_id)
    heading('Физическая структура', 1, second_id)
    heading('1.2.1 Нормализация', 2)
    heading('Организация данных', 1, second_id)
    doc.add_paragraph(SQL_VIEW)
    doc.add_paragraph('ЗАКЛЮЧЕНИЕ')
    doc.add_paragraph('Получены результаты исследования.')
    doc.add_paragraph('БИБЛИОГРАФИЧЕСКИЙ СПИСОК')
    doc.add_paragraph('1. Документация : сайт. – URL: https://example.org (дата обращения: 03.11.2026). – Текст : электронный.')
    return doc


class CourseworkRegressionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)

    def format(self, doc):
        source, target = self.folder / 'source.docx', self.folder / 'result.docx'
        doc.save(source)
        report = process_docx_document(str(source), str(target), work_type='kr', update_word=False)
        return Document(target), report

    def test_implicit_parent_counter_is_saved_when_nested_list_precedes_parent(self):
        doc = coursework_fixture()
        items = analyze_document_zones(doc)
        texts = [p.text for p, _, _, _ in items]
        for expected in ('1.1 Логическая структура', '1.1.1 Первый тип сущности',
                         '1.1.2 Второй тип сущности', '1.2 Физическая структура', '1.3 Организация данных'):
            self.assertIn(expected, texts)
        self.assertEqual(texts, [p.text for p, _, _, _ in analyze_document_zones(doc)])

    def test_outline_heading_in_list_style_remains_a_heading(self):
        doc = coursework_fixture()
        items = analyze_document_zones(doc)
        p, _, kind, _ = next(item for item in items if item[0].text.endswith('Логическая структура'))
        self.assertEqual(kind.value, 'HEADING_2')
        self.assertIsNone(get_paragraph_numpr_info(p)[0])

    def test_numid_zero_disables_inherited_style_numbering(self):
        doc = Document()
        style = doc.styles['List Paragraph']
        inherited = style.element.get_or_add_pPr().get_or_add_numPr()
        inherited.get_or_add_numId().val = 1
        p = doc.add_paragraph('Обычный текст', style=style)
        self.assertEqual(get_paragraph_numpr_info(p)[0], '1')
        p._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0
        self.assertEqual(get_paragraph_numpr_info(p), (None, None))

    def test_toc_control_and_reference_heading_alias_satisfy_structure(self):
        doc = coursework_fixture()
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertFalse(any('СОДЕРЖАНИЕ' in error or 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ' in error for error in report.errors))

    def test_toc_mention_in_content_control_is_not_a_toc_field(self):
        doc = Document()
        control = add_toc_control(doc)
        instruction = next(control.iter(qn('w:instrText')))
        instruction.text = ' QUOTE "TOC" '
        self.assertFalse(has_structured_toc(doc))

    def test_word_layout_continues_when_range_style_is_none(self):
        rng = SimpleNamespace(Start=10, End=20, Text='Текст\r', Style=None,
                              Information=lambda _: False, InlineShapes=SimpleNamespace(Count=0))
        def span(start, end):
            return SimpleNamespace(Information=lambda _: 1, Text='Текст' if end > start else '',
                                   ComputeStatistics=lambda _: 1)
        word = SimpleNamespace(Repaginate=Mock(), Paragraphs=[SimpleNamespace(Range=rng, OutlineLevel=10)],
                               Shapes=[], Tables=[], Range=Mock(side_effect=span),
                               GoTo=Mock(return_value=SimpleNamespace(Start=0)))
        report = NormocontrolReport()
        with patch('sto.word_checks.check_layout_records') as check:
            check_word_layout(word, report)
        self.assertEqual(len(check.call_args.args[0]), 1)
        self.assertTrue(report.stats['layout_checked'])

    def test_multiline_sql_keeps_columns_quotes_and_code_layout(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        self.assertTrue(is_code_block(doc.add_paragraph(SQL_VIEW)))
        output, _ = self.format(doc)
        p = next(p for p in output.paragraphs if p.text.startswith('CREATE VIEW'))
        self.assertEqual(p.text, SQL_VIEW)
        self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertEqual(p.paragraph_format.first_line_indent, 0)

    def test_sql_triggers_policies_and_backup_commands_are_code(self):
        for text in ('CREATE TRIGGER tr_items\nAFTER UPDATE ON items\nFOR EACH ROW EXECUTE FUNCTION log_item_change();',
                     "ALTER TABLE items ENABLE ROW LEVEL SECURITY;\nCREATE POLICY own_items ON items\nUSING (owner_id = current_setting('app.user_id')::INT);",
                     'pg_dump --username=test --format=c sample > sample.dump',
                     'pg_restore --username=test --dbname=sample -1 sample.dump'):
            with self.subTest(text=text):
                self.assertTrue(is_code_block(Document().add_paragraph(text)))

    def test_sql_explanatory_prose_is_not_a_script(self):
        for text in ('CREATE VIEW — команда создания представления.\nОна используется для ограничения доступа.',
                     'pg_dump используется для резервного копирования.',
                     'SELECT позволяет получить данные.\nРезультаты описаны в следующем разделе.'):
            with self.subTest(text=text):
                self.assertFalse(is_code_block(Document().add_paragraph(text)))

    def test_code_tabs_are_characters_not_tab_stop_settings(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        p = doc.add_paragraph('SELECT\t1;')
        p.paragraph_format.tab_stops.add_tab_stop(Mm(8))
        log = io.StringIO()
        with patch.object(cfg, 'DEBUG_MODE', True), contextlib.redirect_stdout(log):
            output, _ = self.format(doc)
        p = next(p for p in output.paragraphs if p.text.startswith('SELECT'))
        self.assertEqual(p.text, 'SELECT\t1;')
        self.assertTrue(p._p.xpath('./w:pPr/w:tabs/w:tab'))
        self.assertEqual(len(p._p.xpath('./w:r/w:tab')), 1)
        self.assertFalse(p._p.xpath('./w:pPr/w:tabs/w:t'))
        self.assertNotIn('NameError', log.getvalue())

    def test_toc_control_is_preserved_during_normalization(self):
        doc = coursework_fixture()
        control = doc._element.xpath('./w:body/w:sdt')[0]
        before = tostring(control, method='c14n')
        output, _ = self.format(doc)
        self.assertEqual(tostring(output._element.xpath('./w:body/w:sdt')[0], method='c14n'), before)
        self.assertEqual(next(p.style.name for p in output.paragraphs if p.text.endswith('Физическая структура')), 'Heading 2')

    def test_appendix_separator_keeps_geometry_without_word_and_on_second_pass(self):
        doc = coursework_fixture()
        separator = doc.add_paragraph('ПРИЛОЖЕНИЯ')
        landscape = doc.add_section(WD_SECTION_START.NEW_PAGE)
        landscape.orientation = WD_ORIENT.LANDSCAPE
        landscape.page_width, landscape.page_height = Mm(297), Mm(210)
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Данные приложения')
        # Как в курсовой: разделитель уже завершает портретную секцию.
        break_p = separator._p.getnext()
        separator._p.get_or_add_pPr().append(break_p.pPr.sectPr)
        break_p.getparent().remove(break_p)
        output, _ = self.format(doc)
        for _ in range(2):
            self.assertTrue(all(s.page_width is not None and s.page_height is not None for s in output.sections))
            sections = list(output.sections)
            self.assertEqual(len(sections), 3)
            self.assertAlmostEqual(sections[0].page_width.mm, 210, delta=0.1)
            self.assertAlmostEqual(sections[-1].page_width.mm, 297, delta=0.1)
            output, _ = self.format(output)

    def test_legacy_section_without_size_is_repaired_without_word(self):
        doc = coursework_fixture()
        props = doc.sections[0]._sectPr
        props.remove(props.find(qn('w:pgSz')))
        output, report = self.format(doc)
        self.assertAlmostEqual(output.sections[0].page_width.mm, 210, delta=0.1)
        self.assertTrue(any('отсутствовали размеры страницы' in fix for fix in report.auto_fixed))

    def test_narrow_number_column_has_space_for_both_digits_at_twelve_points(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        add_numbered_table(doc)
        output, _ = self.format(doc)
        for row in output.tables[0].rows[1:]:
            cell = row.cells[0]
            margins = cell._tc.tcPr.find(qn('w:tcMar'))
            padding = sum(int(margins.find(qn('w:' + name)).get(qn('w:w'))) for name in ('left', 'right'))
            self.assertGreaterEqual((cell.width.twips - padding) / 20, 13)
            self.assertEqual(cell.paragraphs[0].runs[0].font.size.pt, 12)
            self.assertIn(cell.text, ('13', '20'))


if __name__ == '__main__':
    unittest.main()
