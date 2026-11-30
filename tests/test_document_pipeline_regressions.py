"""Готовый отчёт: наследование шрифтов, поля титула, формулы и остаточные замечания."""
from io import BytesIO
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.text.paragraph import Paragraph
from lxml.etree import tostring

from sto.classifier import analyze_document_zones, classify_paragraph, DocumentZone, is_code_block
from sto.formatter import process_docx_document
from sto.formula_checks import is_inline_math
from sto.templates_generator import build_title_page_doc, TITLE_DEFINITIONS
from sto.title_layout import frontmatter_end_index
from sto.validation_helpers import read_visible_text
from sto.validator import NormocontrolReport
from sto.word_layout import automatic_word_options
from tests.test_document_preservation_regressions import equation, picture_bytes
from tests.test_word_com_regressions import simple_field, complex_field


def content_control(paragraph, text):
    control, props, tag, content, run, value = (OxmlElement(name) for name in
        ('w:sdt', 'w:sdtPr', 'w:tag', 'w:sdtContent', 'w:r', 'w:t'))
    tag.set(qn('w:val'), 'city-year')
    props.append(tag)
    value.text = text
    run.append(value)
    content.append(run)
    control.extend((props, content))
    paragraph._p.append(control)
    return control


class DocumentPipelineTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root, self.sequence = Path(temp.name), 0

    def format(self, doc, **options):
        self.sequence += 1
        source, target = (self.root / f'{self.sequence}-{name}.docx' for name in ('source', 'out'))
        doc.save(source)
        before = source.read_bytes()
        report = process_docx_document(str(source), str(target), work_type='lab',
                                       update_word=options.pop('update_word', False), **options)
        self.assertEqual(source.read_bytes(), before)
        return Document(target), report

    def document(self):
        doc = Document()
        doc.add_paragraph('ХОД РАБОТЫ')
        return doc

    def imported_style(self, doc, character=False):
        kind = WD_STYLE_TYPE.CHARACTER if character else WD_STYLE_TYPE.PARAGRAPH
        base = doc.styles.add_style('Imported Console', kind)
        base.font.name = 'Consolas'
        child = doc.styles.add_style('Imported Text', kind)
        child.base_style = base
        return child

    def bibliography(self, doc):
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        doc.add_paragraph('1. Яковлев, Я. Я. Эксперимент. Москва : Наука, 2020. 120 с.')
        doc.add_paragraph('2. Абрамов, А. А. Методика. Москва : Наука, 2021. 120 с.')

    def test_inherited_paragraph_or_character_font_protects_code_after_two_reorders(self):
        for character in (False, True):
            with self.subTest(character=character):
                doc = self.document()
                doc.add_paragraph('Сведения приведены в источнике [1].')
                style = self.imported_style(doc, character)
                table = doc.add_table(rows=2, cols=1)
                table.cell(0, 0).text = 'Код'
                p = table.cell(1, 0).paragraphs[0]
                run = p.add_run('values [1]')
                if character:
                    run.style = style
                else:
                    p.style = style
                self.assertIsNone(run.font.name)
                self.assertTrue(is_code_block(p))
                self.bibliography(doc)
                for mode, citation in (('alpha', '[2]'), ('chrono', '[1]')):
                    doc, _ = self.format(doc, bib_reorder=mode)
                    self.assertEqual(doc.tables[0].cell(1, 0).text, 'values [1]')
                    self.assertEqual(doc.tables[0].cell(1, 0).paragraphs[0].style.name, 'STO Code')
                    self.assertTrue(any('источнике ' + citation in p.text for p in doc.paragraphs))

    def test_direct_or_character_font_override_prevents_false_code_detection(self):
        for direct in (False, True):
            with self.subTest(direct=direct):
                doc = Document()
                p = doc.add_paragraph('Описание опыта.')
                p.style = self.imported_style(doc)
                if direct:
                    p.runs[0].font.name = 'Liberation Serif'
                else:
                    style = doc.styles.add_style('Imported Prose', WD_STYLE_TYPE.CHARACTER)
                    style.font.name = 'Liberation Serif'
                    p.runs[0].style = style
                self.assertFalse(is_code_block(p))

    def test_theme_overrides_inherited_literal_and_theme_cache_tracks_changes(self):
        doc = Document()
        p = doc.add_paragraph('values [1]')
        p.style = self.imported_style(doc)
        fonts = OxmlElement('w:rFonts')
        fonts.set(qn('w:asciiTheme'), 'minorHAnsi')
        fonts.set(qn('w:hAnsiTheme'), 'minorHAnsi')
        p.runs[0]._r.get_or_add_rPr().append(fonts)
        self.assertFalse(is_code_block(p))
        part = next(rel.target_part for rel in doc.part.rels.values() if rel.reltype.endswith('/theme'))
        theme = parse_xml(part.blob)
        latin = theme.find('.//' + qn('a:minorFont') + '/' + qn('a:latin'))
        latin.set('typeface', 'Consolas')
        part._blob = tostring(theme)
        self.assertTrue(is_code_block(p))

    def test_inherited_font_keeps_appendix_literal_in_nested_cell(self):
        doc = self.document()
        doc.add_paragraph('См. приложение Б.')
        outer = doc.add_table(rows=1, cols=1)
        p = outer.cell(0, 0).add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
        p.text, p.style = '"Б.1"', self.imported_style(doc)
        doc.add_paragraph('ПРИЛОЖЕНИЕ Б – Данные')
        out, _ = self.format(doc, renumber_appendices=True)
        self.assertIn('"Б.1"', [Paragraph(n, out._body).text for n in out._element.iter(qn('w:p'))])
        self.assertIn('См. приложение А.', [p.text for p in out.paragraphs])

    def test_explicit_table_caption_with_inherited_monospace_stays_a_caption(self):
        doc = self.document()
        caption = doc.add_paragraph('Таблица 1 – Данные')
        caption.style = self.imported_style(doc)
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Значение'
        self.assertEqual(classify_paragraph(caption, DocumentZone.BODY)[0].value, 'TABLE_CAPTION')
        out, _ = self.format(doc)
        captions = [(p, kind) for p, _, kind, _ in analyze_document_zones(out, 'lab') if p.text.startswith('Таблица')]
        self.assertEqual(len(captions), 1)
        self.assertEqual(captions[0][1].value, 'TABLE_CAPTION')
        self.assertEqual(captions[0][0].runs[0].font.size.pt, 12)

    def test_mixed_formula_with_multiletter_symbol_is_numbered_and_preserved_twice(self):
        for before, after in (('Re = ', ''), ('Nu = ', ''), ('Pr_кр = ', ''), ('', ' = Re')):
            with self.subTest(before=before, after=after):
                doc = self.document()
                p = doc.add_paragraph(before)
                math = equation(p, 'v·d/ν')
                p.add_run(after)
                expected = tostring(math)
                self.assertFalse(is_inline_math(p))
                for _ in range(2):
                    doc, _ = self.format(doc)
                    formulas = [(p, k) for p, _, k, _ in analyze_document_zones(doc, 'lab') if p._p.xpath('.//m:oMath')]
                    self.assertEqual(len(formulas), 1)
                    self.assertEqual(formulas[0][1].value, 'FORMULA')
                    self.assertIn('(1)', formulas[0][0].text)
                    self.assertEqual(tostring(formulas[0][0]._p.xpath('.//m:oMath')[0]), expected)

    def test_real_prose_with_assignments_remains_inline(self):
        for before, after in (('Let Re = ', ' be 1.'), ('If Re = ', ', consider the result.'),
                              ('При Re = ', ' условие выполнено.'), ('Say ', ' = 1.')):
            with self.subTest(before=before):
                p = Document().add_paragraph(before)
                equation(p)
                p.add_run(after)
                self.assertTrue(is_inline_math(p))
                self.assertEqual(classify_paragraph(p, DocumentZone.BODY)[0].value, 'NORMAL_TEXT')

    def test_city_in_sdt_simple_or_complex_field_ends_title_and_keeps_metadata(self):
        for variant in ('sdt', 'simple', 'complex'):
            with self.subTest(variant=variant):
                doc = Document()
                doc.add_paragraph('МИНИСТЕРСТВО НАУКИ')
                doc.add_paragraph('ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ')
                p = doc.add_paragraph()
                if variant == 'sdt':
                    node = content_control(p, 'Красноярск 2026')
                    metadata = tostring(node.find(qn('w:sdtPr')))
                elif variant == 'simple':
                    simple_field(p._p, ' DOCPROPERTY Comments ', 'Красноярск 2026')
                else:
                    complex_field(p._p, [' DOCPROPERTY Comments '], 'Красноярск 2026')
                doc.core_properties.comments = 'Красноярск 2026'
                body = doc.add_paragraph('Описание проведенного эксперимента.')
                body.runs[0].font.size, body.paragraph_format.line_spacing = Pt(22), 2
                self.assertEqual(frontmatter_end_index(doc), 3)
                for _ in range(2):
                    doc, report = self.format(doc)
                    body = next(p for p in doc.paragraphs if p.text.startswith('Описание проведенного'))
                    self.assertEqual(body.runs[0].font.size.pt, 14)
                    self.assertEqual(body.paragraph_format.line_spacing, 1)
                    self.assertTrue(body.paragraph_format.page_break_before)
                    city = next(p for p in doc.paragraphs if read_visible_text(p).strip() == 'Красноярск 2026')
                    self.assertTrue(city._p.xpath('./w:pPr/w:framePr'))
                    if variant == 'sdt':
                        self.assertEqual(tostring(city._p.xpath('.//w:sdtPr')[0]), metadata)
                    else:
                        instructions = city._p.xpath('.//w:fldSimple/@w:instr | .//w:instrText/text()')
                        self.assertEqual(instructions, [' DOCPROPERTY Comments '])
                    self.assertFalse(any('ОСНОВНАЯ ЧАСТЬ' in error for error in report.errors))

    def test_city_at_end_of_title_table_or_block_control_keeps_body_outside_title(self):
        for container in ('table', 'sdt'):
            with self.subTest(container=container):
                doc = Document()
                if container == 'table':
                    table = doc.add_table(rows=3, cols=1)
                    for cell, text in zip([r.cells[0] for r in table.rows],
                                          ('МИНИСТЕРСТВО', 'Обучающийся: Иванов И.И.', 'Красноярск 2026')):
                        cell.text = text
                else:
                    node, content = OxmlElement('w:sdt'), OxmlElement('w:sdtContent')
                    node.append(content)
                    for text in ('МИНИСТЕРСТВО', 'Красноярск 2026'):
                        content.append(doc.add_paragraph(text)._p)
                    doc._body._element.insert(0, node)
                doc.add_paragraph('Описание эксперимента.').runs[0].font.size = Pt(22)
                self.assertEqual(frontmatter_end_index(doc), 1)
                out, _ = self.format(doc)
                body = next(p for p in out.paragraphs if p.text.startswith('Описание эксперимента'))
                self.assertEqual(body.runs[0].font.size.pt, 14)
                self.assertTrue(body.paragraph_format.page_break_before)

    def test_report_links_remaining_warning_to_saved_caption_and_lists_it_first(self):
        doc = self.document()
        doc.add_paragraph('Данные представлены в таблице 1.')
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Измерение'
        _, report = self.format(doc)
        items = [item for item in report.review_items if item['excerpt'].startswith('Таблица 1')]
        self.assertTrue(items, report.review_items)
        text = report.generate_report_text()
        self.assertLess(text.index('Что проверить в готовом документе'), text.index('Покрытие проверок'))
        self.assertIn('Найти в Word: «Таблица 1', text)
        self.assertFalse(any('Секция 1: исходные поля' in item['message'] for item in report.review_items))

    def test_review_deduplicates_prioritizes_and_keeps_unchecked_status(self):
        report = NormocontrolReport()
        report.add_warning('Замечание о рисунке')
        report.add_warning('Замечание о рисунке')
        report.add_error('Отсутствует обязательный раздел')
        report.add_auto_fixed('Поля оформлены')
        self.assertEqual([item['level'] for item in report.review_items], ['error', 'warning'])
        self.assertNotIn('Поля оформлены', [item['message'] for item in report.review_items])
        empty = NormocontrolReport()
        empty.set_check('Страницы', 'not_checked', 'Word недоступен')
        self.assertIn('частичных или невыполненных проверок: 1', empty.generate_report_text())

    def test_default_word_run_selects_title_fit_or_nested_table_mode(self):
        for title in (False, True):
            for enabled in (False, True):
                with self.subTest(title=title, enabled=enabled):
                    doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab']) if title else self.document()
                    doc.add_paragraph('Описание опыта.')
                    if not title:
                        doc.add_table(rows=1, cols=1).cell(0, 0).add_table(rows=1, cols=1).cell(0, 0).text = 'Значение'
                    with patch('sto.formatter.update_document_via_word_com', return_value=False) as update:
                        self.format(doc, update_word=True, auto_layout=enabled)
                    options = update.call_args.kwargs
                    key = 'fit_title' if title else 'complex_tables'
                    self.assertEqual(bool(options.get(key)), enabled)

    def test_nested_title_tables_do_not_enable_body_table_mode(self):
        doc = Document()
        doc.add_paragraph('МИНИСТЕРСТВО')
        doc.add_table(rows=1, cols=1).cell(0, 0).add_table(rows=1, cols=1)
        doc.add_paragraph('Красноярск 2026')
        doc.add_paragraph('Описание опыта.')
        self.assertNotIn('complex_tables', automatic_word_options(doc, analyze_document_zones(doc, 'lab')))

    def test_without_word_does_not_attempt_automatic_layout(self):
        doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
        doc.add_paragraph('Описание опыта.')
        with patch('sto.formatter.update_document_via_word_com') as update:
            _, report = self.format(doc)
        update.assert_not_called()
        self.assertFalse(report.stats['layout_checked'])

    def test_cli_can_disable_automatic_selection_for_batch(self):
        import main
        with patch.object(sys, 'argv', ['sto', str(self.root), '--batch', '--no-auto-layout']), \
                patch.object(main, 'process_batch', return_value=True) as batch:
            main.main()
        self.assertFalse(batch.call_args.kwargs['auto_layout'])

    def test_messy_lab_preserves_content_and_formats_body_pictures_formula_and_code(self):
        doc = Document()
        doc.add_paragraph('МИНИСТЕРСТВО НАУКИ')
        doc.add_paragraph('ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ')
        city = content_control(doc.add_paragraph(), 'Красноярск 2026')
        metadata = tostring(city.find(qn('w:sdtPr')))
        body = doc.add_paragraph('Описание опыта. Данные представлены в таблице 1 и на рисунке 1 [1].')
        body.runs[0].font.size, body.paragraph_format.line_spacing = Pt(22), 2
        p = doc.add_paragraph('Re = ')
        math = equation(p, 'v·d/ν')
        expected_math = tostring(math)
        doc.add_paragraph().add_run().add_picture(BytesIO(picture_bytes()), width=Mm(190))
        doc.add_paragraph('Рисунок 1 – Эксперимент')
        doc.add_paragraph('Таблица 1 – Листинг')
        table = doc.add_table(rows=2, cols=1)
        table.cell(0, 0).text = 'Код'
        p = table.cell(1, 0).paragraphs[0]
        p.text, p.style = 'values [1]', self.imported_style(doc)
        self.bibliography(doc)
        for mode in ('alpha', 'chrono'):
            doc, report = self.format(doc, bib_reorder=mode)
            body = next(p for p in doc.paragraphs if p.text.startswith('Описание опыта'))
            self.assertEqual(body.runs[0].font.size.pt, 14)
            self.assertEqual(body.paragraph_format.line_spacing, 1)
            self.assertAlmostEqual(body.paragraph_format.first_line_indent.mm, 12.5, places=1)
            self.assertEqual(doc.tables[0].cell(1, 0).text, 'values [1]')
            self.assertEqual(doc.tables[0].cell(1, 0).paragraphs[0].runs[0].font.size.pt, 12)
            self.assertEqual(len(doc.inline_shapes), 1)
            self.assertLessEqual(doc.inline_shapes[0].width.mm, 170)
            self.assertEqual(doc._element.xpath('.//w:sdtContent//w:t/text()'), ['Красноярск 2026'])
            self.assertEqual(tostring(doc._element.xpath('.//w:sdtPr')[0]), metadata)
            formula = next(p for p in doc.paragraphs if p._p.xpath('.//m:oMath'))
            self.assertTrue(formula.text.rstrip().endswith('(1)'))
            self.assertEqual(tostring(formula._p.xpath('.//m:oMath')[0]), expected_math)
            self.assertFalse(any('ОСНОВНАЯ ЧАСТЬ' in error for error in report.errors))
            self.assertIn('Что проверить в готовом документе', report.generate_report_text())


if __name__ == '__main__':
    unittest.main()
