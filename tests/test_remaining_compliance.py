"""Оставшиеся случаи СТО: схемы номеров, вложенные таблицы, аннотация и формулы."""
import base64
from io import BytesIO
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from lxml.etree import tostring

from sto import config as cfg
from sto.captions import figure_caption_text
from sto.classifier import analyze_document_zones, DocumentZone, ParagraphType
from sto.formatter import process_docx_document, ensure_captions_for_tables_and_figures
from sto.validator import validate_document

PIXEL = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=')


def equation(paragraph, value='a+b'):
    math, run, text = OxmlElement('m:oMath'), OxmlElement('m:r'), OxmlElement('m:t')
    text.text = value
    run.append(text)
    math.append(run)
    paragraph._p.append(math)
    return math


def field(paragraph, value, instruction=' REF source '):
    node, run, text = OxmlElement('w:fldSimple'), OxmlElement('w:r'), OxmlElement('w:t')
    node.set(qn('w:instr'), instruction)
    text.text = value
    run.append(text)
    node.append(run)
    paragraph._p.append(node)
    return node


def textbox_caption(doc, numbered_field=False):
    from lxml.etree import Element
    from docx.text.paragraph import Paragraph
    p = doc.add_paragraph()
    p.add_run().add_picture(BytesIO(PIXEL), width=Mm(5))
    pict = OxmlElement('w:pict')
    shape = Element('{urn:schemas-microsoft-com:vml}shape', nsmap={'v': 'urn:schemas-microsoft-com:vml'})
    shape.set('id', 'source-caption')
    shape.set('style', 'position:absolute;width:160pt;height:24pt')
    box, content, inner = Element('{urn:schemas-microsoft-com:vml}textbox'), OxmlElement('w:txbxContent'), OxmlElement('w:p')
    content.append(inner)
    box.append(content)
    shape.append(box)
    pict.append(shape)
    p.add_run()._r.append(pict)
    caption = Paragraph(inner, doc._body)
    if numbered_field:
        caption.add_run('рисунок ')
        field(caption, '1', ' SEQ Figure ')
        caption.add_run(' - схема.')
    else:
        caption.add_run('рисунок 1 - схема.')
    return shape


class RemainingComplianceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def doc(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        return doc

    def format(self, doc, name='out'):
        source, target = self.root / (name + '-source.docx'), self.root / (name + '.docx')
        doc.save(source)
        report = process_docx_document(str(source), str(target), work_type='kr', update_word=False)
        return Document(target), report

    def validate(self, doc):
        return validate_document(doc, analyze_document_zones(doc), 'kr')

    def table(self, doc, title='Показатель'):
        table = doc.add_table(rows=2, cols=1)
        table.cell(0, 0).text = title
        table.cell(1, 0).text = 'Данные'
        return table

    def picture(self, doc):
        paragraph = doc.add_paragraph()
        paragraph.add_run().add_picture(BytesIO(PIXEL), width=Mm(5))
        return paragraph

    def test_table_autocaptions_follow_section_and_restart_in_next_section(self):
        doc = self.doc()
        doc.add_paragraph('1 АНАЛИЗ')
        doc.add_paragraph('Таблица 1.1 – Параметры')
        self.table(doc)
        doc.add_paragraph('Следующие данные приведены отдельно.')
        self.table(doc, 'Сравнение')
        doc.add_paragraph('2 РЕЗУЛЬТАТЫ')
        self.table(doc, 'Результаты')
        tables, _ = ensure_captions_for_tables_and_figures(doc)
        self.assertEqual(tables, ['1.2', '2.1'])

    def test_figure_autocaptions_follow_section(self):
        doc = self.doc()
        doc.add_paragraph('1 АНАЛИЗ')
        self.picture(doc)
        doc.add_paragraph('Рисунок 1.1 – Схема')
        doc.add_paragraph('Вторая схема представлена далее.')
        self.picture(doc)
        _, figures = ensure_captions_for_tables_and_figures(doc)
        self.assertEqual(figures, ['1.2'])

    def test_mixed_caption_scheme_is_not_extended_silently(self):
        doc = self.doc()
        doc.add_paragraph('Таблица 1 – Данные')
        self.table(doc)
        doc.add_paragraph('Таблица 1.1 – Другие данные')
        self.table(doc, 'Сравнение')
        doc.add_paragraph('Дополнительные результаты.')
        self.table(doc, 'Результаты')
        tables, _ = ensure_captions_for_tables_and_figures(doc)
        self.assertEqual(tables, [])
        self.assertTrue(any('смешаны' in warning for warning in doc.part._layout_warnings))

    def test_nested_table_fonts_fields_and_width_are_normalized(self):
        doc = self.doc()
        doc.add_paragraph('Таблица 1 – Параметры')
        outer = self.table(doc)
        inner = outer.cell(1, 0).add_table(rows=2, cols=1)
        inner.cell(0, 0).text = 'показатель'
        p = inner.cell(1, 0).paragraphs[0]
        run = p.add_run('Данные ')
        run.font.name, run.font.size = 'Arial', Pt(18)
        field(p, 'Значение')
        output, _ = self.format(doc)
        inner = output.tables[0].cell(1, 0).tables[0]
        self.assertEqual(inner.cell(0, 0).text, 'Показатель')
        self.assertTrue(all(r.font.name == cfg.PRIMARY_FONT and r.font.size.pt == 12 for r in inner.cell(1, 0).paragraphs[0].runs))
        self.assertEqual(inner._tbl.xpath('.//w:fldSimple/@w:instr'), [' REF source '])
        self.assertLess(sum(c.width.mm for c in inner.rows[0].cells), output.tables[0].cell(1, 0).width.mm)

    def test_greek_table_symbol_is_italic_but_unit_is_upright(self):
        doc = self.doc()
        doc.add_paragraph('Таблица 1 – Параметры')
        table = self.table(doc, 'α, рад')
        table.cell(0, 0).paragraphs[0].runs[0].italic = False
        output, _ = self.format(doc)
        runs = output.tables[0].cell(0, 0).paragraphs[0].runs
        self.assertTrue(next(r.italic for r in runs if 'α' in r.text))
        self.assertFalse(any(r.italic for r in runs if 'рад' in r.text))

    def test_a2_main_body_is_reported_and_normalized_to_a4(self):
        doc = self.doc()
        doc.sections[0].page_width, doc.sections[0].page_height = Mm(420), Mm(594)
        doc.add_paragraph('Текст основной части.')
        before = self.validate(doc)
        self.assertTrue(any(rule == 'page_size' for rule, _, _ in before._proposals))
        output, report = self.format(doc)
        self.assertAlmostEqual(output.sections[0].page_width.mm, 210, delta=.1)
        self.assertTrue(any('A2/A1' in message for message in report.auto_fixed))

    def test_a2_appendix_is_preserved(self):
        doc = self.doc()
        section = doc.add_section(WD_SECTION_START.NEW_PAGE)
        section.page_width, section.page_height = Mm(420), Mm(594)
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Схема большого формата')
        output, _ = self.format(doc)
        self.assertAlmostEqual(output.sections[-1].page_width.mm, 420, delta=.1)

    def test_a2_mixed_section_is_preserved_with_actionable_warning(self):
        doc = self.doc()
        doc.sections[0].page_width, doc.sections[0].page_height = Mm(420), Mm(594)
        doc.add_paragraph('Текст основной части.')
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Схема')
        output, report = self.format(doc)
        self.assertAlmostEqual(output.sections[0].page_width.mm, 420, delta=.1)
        self.assertTrue(any('разделите' in message.lower() or 'отделите' in message.lower() for message in report.warnings))

    def test_keywords_capital_and_semicolons_are_detected_and_fixed(self):
        doc = Document()
        doc.add_paragraph('АННОТАЦИЯ')
        doc.add_paragraph('Ключевые слова: Система; данные; разработка; метод; анализ.')
        doc.add_paragraph('ВВЕДЕНИЕ')
        before = self.validate(doc)
        self.assertTrue(any('прописной' in warning for warning in before.warnings))
        self.assertTrue(any('через запятые' in warning for warning in before.warnings))
        output, report = self.format(doc)
        self.assertIn('Ключевые слова: система, данные, разработка, метод, анализ.', [p.text for p in output.paragraphs])
        self.assertEqual(report.checks['Аннотация: ключевые слова']['status'], 'checked')

    def test_keyword_fields_are_not_rewritten(self):
        doc = Document()
        doc.add_paragraph('АННОТАЦИЯ')
        p = doc.add_paragraph('Ключевые слова: ')
        field(p, 'Система; данные; разработка; метод; анализ.')
        doc.add_paragraph('ВВЕДЕНИЕ')
        output, report = self.format(doc)
        self.assertEqual(output._element.xpath('.//w:fldSimple//w:t/text()'), ['Система; данные; разработка; метод; анализ.'])
        self.assertTrue(any('защищённое' in w for w in report.warnings))

    def test_english_annotation_keywords_are_checked_separately(self):
        doc = Document()
        doc.add_paragraph('АННОТАЦИЯ')
        doc.add_paragraph('Ключевые слова: система, данные, разработка, метод, анализ.')
        doc.add_paragraph('ABSTRACT')
        doc.add_paragraph('The work contains a method.')
        doc.add_paragraph('ВВЕДЕНИЕ')
        report = self.validate(doc)
        self.assertTrue(any('ABSTRACT' in w and 'ключевых слов' in w for w in report.warnings))

    def test_annotation_statistics_are_compared_and_nonpage_counts_corrected(self):
        doc = Document()
        doc.add_paragraph('АННОТАЦИЯ')
        doc.add_paragraph('Ключевые слова: система, данные, разработка, метод, анализ.')
        doc.add_paragraph('Работа содержит 999 страниц, 999 рисунков, 999 таблиц, 999 приложений и 999 источников.')
        doc.add_paragraph('ВВЕДЕНИЕ')
        self.assertTrue(any('по документу 0' in w for w in self.validate(doc).warnings))
        output, report = self.format(doc)
        summary = next(p.text for p in output.paragraphs if p.text.startswith('Работа содержит'))
        self.assertIn('999 страниц', summary)
        self.assertIn('0 рисунков', summary)
        self.assertIn('0 таблиц', summary)
        self.assertIn('0 источников', summary)
        self.assertIn('Microsoft Word', report.checks['Аннотация: статистика']['detail'])

    def test_omml_number_is_added_without_replacing_math_and_is_idempotent(self):
        doc = self.doc()
        p = doc.add_paragraph()
        math = equation(p)
        original = tostring(math, method='c14n')
        doc.add_paragraph('где a – первая величина; b – вторая величина.')
        self.assertTrue(any('без распознанного номера' in w for w in self.validate(doc).warnings))
        output, _ = self.format(doc)
        formula = next(p for p in output.paragraphs if p._p.xpath('.//m:oMath'))
        self.assertEqual(tostring(formula._p.xpath('.//m:oMath')[0], method='c14n'), original)
        self.assertTrue(formula.text.endswith('(1)'))
        again, _ = self.format(output, 'again')
        self.assertEqual(sum(p.text.count('(1)') for p in again.paragraphs), 1)

    def test_formula_number_uses_appendix_letter(self):
        doc = self.doc()
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Расчёт')
        equation(doc.add_paragraph())
        output, _ = self.format(doc)
        formula = next(p for p in output.paragraphs if p._p.xpath('.//m:oMath'))
        self.assertTrue(formula.text.endswith('(А.1)'))

    def test_formula_explaining_figure_is_not_numbered(self):
        doc = self.doc()
        self.picture(doc)
        equation(doc.add_paragraph())
        doc.add_paragraph('Рисунок 1 – Зависимость')
        output, _ = self.format(doc)
        formula = next(p for p in output.paragraphs if p._p.xpath('.//m:oMath'))
        self.assertNotRegex(formula.text, r'\(\d+\)')

    def test_text_formula_break_repeats_operator(self):
        doc = self.doc()
        doc.add_paragraph('a = b +\nc (1)')
        output, _ = self.format(doc)
        formula = next(p for p in output.paragraphs if p.text.startswith('a ='))
        self.assertIn('+\n+ ', formula.text)

    def test_wrong_math_break_is_reported_without_changing_omml(self):
        doc = self.doc()
        p = doc.add_paragraph()
        math = equation(p, 'a=b')
        run, props, brk, text = OxmlElement('m:r'), OxmlElement('m:rPr'), OxmlElement('m:brk'), OxmlElement('m:t')
        props.append(brk)
        text.text = '+c'
        run.extend((props, text))
        math.append(run)
        p.add_run('\t(1)')
        original = tostring(math, method='c14n')
        output, report = self.format(doc)
        self.assertEqual(tostring(output._element.xpath('.//m:oMath')[0], method='c14n'), original)
        self.assertTrue(any('повторением знака' in w for w in report.warnings))

    def test_missing_formula_before_existing_number_is_left_for_reference_review(self):
        doc = self.doc()
        equation(doc.add_paragraph())
        p = doc.add_paragraph()
        equation(p, 'a-b')
        p.add_run('\t(1)')
        output, report = self.format(doc)
        formulas = [p for p in output.paragraphs if p._p.xpath('.//m:oMath')]
        self.assertNotRegex(formulas[0].text, r'\(\d+\)')
        self.assertTrue(formulas[1].text.endswith('(1)'))
        self.assertTrue(any('далее уже есть' in w for w in report.warnings))

    def test_annotation_count_word_forms_are_updated(self):
        from sto.annotations import replace_summary_counts
        stats = {'tables_count': 1, 'figures_count': 2, 'appendices_count': 5, 'sources_count': 21}
        value = 'Работа содержит 999 страниц, 999 таблиц, 999 рисунков, 999 приложений, 999 источников.'
        self.assertEqual(replace_summary_counts(value, stats, 22),
                         'Работа содержит 22 страницы, 1 таблицу, 2 рисунка, 5 приложений, 21 источник.')

    def test_protected_annotation_statistics_keep_field_and_report_mismatch(self):
        doc = Document()
        doc.add_paragraph('АННОТАЦИЯ')
        p = doc.add_paragraph('Работа содержит 10 страниц, ')
        field(p, '999')
        p.add_run(' рисунков, 0 таблиц, 0 приложений, 0 источников.')
        doc.add_paragraph('ВВЕДЕНИЕ')
        output, report = self.format(doc)
        self.assertEqual(output._element.xpath('.//w:fldSimple//w:t/text()'), ['999'])
        self.assertTrue(any('числа в защищённых' in w for w in report.warnings))
        self.assertTrue(any('рисунки — указано 999' in w for w in report.warnings))

    def note_table(self, doc, note_last=True):
        doc.add_paragraph('Таблица 1 – Параметры')
        table = doc.add_table(rows=3, cols=1)
        table.cell(0, 0).text = 'Показатель'
        table.cell(1 if note_last else 2, 0).text = '2*'
        table.cell(2 if note_last else 1, 0).text = '* Пояснение к значению.'
        return table

    def test_table_footnote_signs_are_superscript_and_note_stays_inside(self):
        doc = self.doc()
        self.note_table(doc)
        before = self.validate(doc)
        self.assertTrue(any('надстрочным' in w for w in before.warnings))
        output, report = self.format(doc)
        table = output.tables[0]
        for row in (1, 2):
            p = table.cell(row, 0).paragraphs[0]
            self.assertTrue(next(r.font.superscript for r in p.runs if r.text == '*'))
        self.assertIn('Пояснение', table.cell(2, 0).text)
        self.assertEqual(report.checks['Табличные сноски']['status'], 'checked')
        again, again_report = self.format(output, 'again')
        self.assertEqual([cell.text for row in table.rows for cell in row.cells],
                         [cell.text for row in again.tables[0].rows for cell in row.cells])

    def test_table_footnote_before_data_is_reported_without_reordering_rows(self):
        doc = self.doc()
        self.note_table(doc, note_last=False)
        output, report = self.format(doc)
        self.assertIn('Пояснение', output.tables[0].cell(1, 0).text)
        self.assertEqual(output.tables[0].cell(2, 0).text, '2*')
        self.assertTrue(any('перенесите пояснение в конец' in w for w in report.warnings))

    def test_table_star_without_note_is_reported(self):
        doc = self.doc()
        self.table(doc).cell(1, 0).text = '2*'
        self.assertTrue(any('не найдено пояснение' in w for w in self.validate(doc).warnings))

    def test_table_word_footnote_requires_placement_review(self):
        doc = self.doc()
        p = self.table(doc).cell(1, 0).paragraphs[0]
        ref = OxmlElement('w:footnoteReference')
        ref.set(qn('w:id'), '1')
        p.add_run()._r.append(ref)
        self.assertTrue(any('подстрочная сноска Word' in w and '7.6.12' in w for w in self.validate(doc).warnings))

    def test_incomplete_structured_bibliography_warns_without_inventing_fields(self):
        from sto.bib_input import sources_from_json
        warnings = []
        result = sources_from_json([{'type': 'book', 'title': 'Методы анализа'}], warnings)
        self.assertEqual(len(result), 1)
        self.assertTrue(any('city' in w and 'publisher' in w and 'year' in w for w in warnings))
        self.assertNotIn('Москва', result[0])
        self.assertNotIn('2026', result[0])

    def test_complete_structured_book_has_no_missing_metadata_warning(self):
        from sto.bib_input import sources_from_json
        warnings = []
        sources_from_json([{'type': 'book', 'title': 'Методы анализа', 'city': 'Красноярск',
                            'publisher': 'Издательство', 'year': 2025, 'pages': 120}], warnings)
        self.assertEqual(warnings, [])

    def test_incomplete_bibliography_in_docx_is_reported(self):
        doc = self.doc()
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        doc.add_paragraph('1. Иванов. Методы анализа.')
        report = self.validate(doc)
        self.assertTrue(any('не найден год издания' in w for w in report.warnings))
        self.assertEqual(report.checks['Библиография: полнота']['status'], 'needs_review')

    def test_electronic_source_without_access_date_is_reported(self):
        from sto.bibliography_checks import description_issues
        self.assertIn('не найдена дата обращения к электронному ресурсу', description_issues('Документация. URL: https://example.org.'))

    def test_textbox_caption_is_normalized_without_duplicate_or_geometry_change(self):
        doc = self.doc()
        doc.add_paragraph('Схема приведена на рисунке 1.')
        shape = textbox_caption(doc)
        attrs = dict(shape.attrib)
        output, report = self.format(doc)
        result_shape = output._element.xpath('.//*[local-name()="shape"]')[0]
        self.assertEqual(dict(result_shape.attrib), attrs)
        texts = output._element.xpath('.//w:txbxContent//w:t/text()')
        self.assertEqual(''.join(texts), 'Рисунок 1 – Схема')
        self.assertFalse(any(p.text.startswith('Рисунок') for p in output.paragraphs))
        self.assertEqual(report.stats['figures_count'], 1)

    def test_textbox_sequence_field_remains_live(self):
        doc = self.doc()
        textbox_caption(doc, numbered_field=True)
        output, _ = self.format(doc)
        self.assertEqual(output._element.xpath('.//w:txbxContent//w:fldSimple/@w:instr'), [' SEQ Figure '])
        self.assertEqual(output._element.xpath('.//w:txbxContent//w:fldSimple//w:t/text()'), ['1'])

    def test_raster_picture_text_has_explicit_unchecked_status(self):
        doc = self.doc()
        self.picture(doc)
        doc.add_paragraph('Рисунок 1 – Схема')
        report = self.validate(doc)
        self.assertEqual(report.checks['Надписи внутри изображений']['status'], 'not_checked')

    def test_consecutive_omml_formulas_are_not_treated_as_definitions(self):
        doc = self.doc()
        first = doc.add_paragraph()
        first_math = equation(first, 'a+b')
        first.add_run('\t(1)')
        second = doc.add_paragraph()
        equation(second, 'a-b')
        second.add_run('\t(2)')
        kinds = [kind.value for _, _, kind, _ in analyze_document_zones(doc)]
        self.assertEqual(kinds[-2:], ['FORMULA', 'FORMULA'])
        original = tostring(first_math, method='c14n')
        output, _ = self.format(doc)
        formulas = [p for p in output.paragraphs if p._p.xpath('.//m:oMath')]
        self.assertEqual(tostring(formulas[0]._p.xpath('.//m:oMath')[0], method='c14n'), original)
        self.assertEqual(formulas[0].text, ',\t(1)')
        self.assertFalse(any(p.text.startswith('где') for p in output.paragraphs))

    def test_existing_latin_appendix_caption_is_counted_before_allocating_cyrillic(self):
        doc = self.doc()
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Исходные данные')
        doc.add_paragraph('Таблица A.1 – Параметры')
        self.table(doc)
        doc.add_paragraph('Дополнительные данные.')
        self.table(doc, 'Сравнение')
        numbers, _ = ensure_captions_for_tables_and_figures(doc)
        self.assertEqual(numbers, ['А.2'])

    def test_unmatched_bullet_in_cell_is_not_converted_to_superscript_footnote(self):
        doc = self.doc()
        p = self.table(doc).cell(1, 0).paragraphs[0]
        p.text = '* пункт перечня'
        output, _ = self.format(doc)
        p = output.tables[0].cell(1, 0).paragraphs[0]
        self.assertFalse(any(r.font.superscript for r in p.runs))

    def test_bibliography_cli_prints_missing_metadata_warning_and_still_exports(self):
        import contextlib
        import io
        import json
        import sys
        from unittest.mock import patch
        import main
        source, target = self.root / 'sources.json', self.root / 'sources.txt'
        source.write_text(json.dumps([{'type': 'book', 'title': 'Методы анализа'}], ensure_ascii=False), encoding='utf-8')
        out = io.StringIO()
        with patch.object(sys, 'argv', ['sto', '--bib-input', str(source), '--bib-output', str(target)]), contextlib.redirect_stdout(out):
            main.main()
        self.assertTrue(target.exists())
        self.assertIn('Источник 1: не указаны выходные данные', out.getvalue())
        self.assertIn('publisher', out.getvalue())

    def test_indexed_greek_symbol_and_micro_unit_keep_their_case(self):
        doc = self.doc()
        doc.add_paragraph('Таблица 1 – Параметры')
        table = doc.add_table(rows=2, cols=4)
        for cell, value in zip(table.rows[0].cells, ('α², рад', 'мкФ', 'μF', 'd10')):
            cell.text = value
            cell.paragraphs[0].runs[0].italic = False
        for cell in table.rows[1].cells:
            cell.text = '1'
        output, _ = self.format(doc)
        cells = output.tables[0].rows[0].cells
        self.assertEqual([cell.text for cell in cells], ['α², рад', 'мкФ', 'μF', 'd10'])
        self.assertTrue(next(r.italic for r in cells[0].paragraphs[0].runs if 'α' in r.text))
        self.assertFalse(any(r.italic for r in cells[2].paragraphs[0].runs))
        self.assertTrue(next(r.italic for r in cells[3].paragraphs[0].runs if 'd' in r.text))

    def test_formula_in_current_section_is_numbered_before_fixed_number_in_next_section(self):
        doc = self.doc()
        doc.add_paragraph('1 АНАЛИЗ')
        equation(doc.add_paragraph())
        doc.add_paragraph('2 РЕЗУЛЬТАТЫ')
        p = doc.add_paragraph()
        equation(p, 'a-b')
        p.add_run('\t(2.1)')
        output, _ = self.format(doc)
        self.assertEqual([p.text for p in output.paragraphs if p._p.xpath('.//m:oMath')], ['\t(1.1)', '\t(2.1)'])

    def test_table_font_check_handles_document_without_default_character_style(self):
        doc = self.doc()
        doc.styles['Default Paragraph Font'].delete()
        table = self.table(doc)
        run = table.cell(1, 0).paragraphs[0].runs[0]
        run.font.name, run.font.size = 'Arial', Pt(18)
        self.assertTrue(any('18 пт' in w for w in self.validate(doc).warnings))
        output, report = self.format(doc)
        self.assertEqual(output.tables[0].cell(1, 0).paragraphs[0].runs[0].font.size.pt, 12)
        self.assertEqual(report.checks['Шрифт таблиц']['status'], 'checked')

    def test_annotation_prose_with_numbers_is_not_rewritten_as_statistics(self):
        doc = Document()
        doc.add_paragraph('АННОТАЦИЯ')
        text = 'Работа содержит 5 источников ошибок программного обеспечения.'
        doc.add_paragraph(text)
        doc.add_paragraph('ВВЕДЕНИЕ')
        output, report = self.format(doc)
        self.assertIn(text.replace(' ', ''), [p.text.replace(' ', '').replace('\u00a0', '') for p in output.paragraphs])
        self.assertTrue(any('итоговая строка' in w for w in report.warnings))

    def test_summary_recognition_accepts_work_names_but_not_topic_sentences(self):
        from sto.annotations import is_summary
        for prefix in ('Работа содержит', 'Выпускная квалификационная работа включает',
                       'Магистерская диссертация содержит', 'Пояснительная записка состоит из'):
            self.assertTrue(is_summary(prefix + ' 20 страниц, 2 таблицы.'))
        self.assertFalse(is_summary('Работа содержит обзор 20 страниц документации.'))
        self.assertFalse(is_summary('К работе «Работа содержит 20 страниц»'))

    def test_english_annotation_page_limit_is_checked_from_word_records(self):
        from sto.word_checks import check_layout_records
        from sto.validator import NormocontrolReport
        def record(text, page, end_page, heading, start):
            return dict(text=text, page=page, end_page=end_page, printed_page=page,
                        heading=heading, start=start, end=start + 10, first_lines=1, last_lines=1)
        records = [record('ABSTRACT', 1, 1, True, 0), record('Summary.', 1, 2, False, 10),
                   record('ВВЕДЕНИЕ', 3, 3, True, 20)]
        report = NormocontrolReport()
        check_layout_records(records, [], report, 'master')
        self.assertTrue(any('ABSTRACT' in w and '6.3.6' in w for w in report.warnings))

    def test_textbox_caption_drops_heading_outline_and_list_without_changing_shape(self):
        from docx.text.paragraph import Paragraph
        doc = self.doc()
        shape = textbox_caption(doc)
        owner = Paragraph(next(shape.iter(qn('w:p'))), doc._body)
        owner.style = doc.styles['Heading 1']
        props = owner._p.get_or_add_pPr()
        outline = OxmlElement('w:outlineLvl')
        outline.set(qn('w:val'), '0')
        props.append(outline)
        output, _ = self.format(doc)
        node = output._element.xpath('.//w:txbxContent/w:p')[0]
        self.assertEqual(Paragraph(node, output._body).style.name, 'Normal')
        self.assertFalse(node.xpath('./w:pPr/w:outlineLvl | ./w:pPr/w:numPr'))

    def test_autocaption_counts_existing_textbox_caption_inside_table(self):
        doc = self.doc()
        table = self.table(doc)
        textbox_caption(doc)
        table.cell(1, 0)._tc.append(doc.paragraphs[-1]._p)
        doc.add_paragraph('Другая схема приведена далее.')
        self.picture(doc)
        _, numbers = ensure_captions_for_tables_and_figures(doc)
        self.assertEqual(numbers, ['2'])

    def test_empty_generic_document_blocks_do_not_crash_section_scan(self):
        from sto.page_layout import section_zones
        for name in ('sdt', 'customXml', 'bookmarkStart', 'bookmarkEnd', 'proofErr'):
            with self.subTest(block=name):
                doc = self.doc()
                block = OxmlElement('w:' + name)
                doc._body._element.insert(1, block)
                contexts = section_zones(doc, analyze_document_zones(doc))
                self.assertEqual(contexts[doc.sections[0]._sectPr], {'BODY'})

    def test_generic_content_control_objects_are_significant_without_text(self):
        from sto.page_layout import section_zones
        for name in ('w:drawing', 'w:pict', 'm:oMath', 'm:oMathPara'):
            with self.subTest(object=name):
                doc = Document()
                p = doc.add_paragraph()
                control, content = OxmlElement('w:sdt'), OxmlElement('w:sdtContent')
                content.append(OxmlElement(name))
                control.append(content)
                p._p.addnext(control)
                contexts = section_zones(doc, [(p, DocumentZone.BODY, ParagraphType.EMPTY, {})])
                self.assertEqual(contexts[doc.sections[0]._sectPr], {'BODY'})

    def test_docx_roundtrip_keeps_empty_content_control_and_body_bookmarks(self):
        doc = self.doc()
        control, content, props = OxmlElement('w:sdt'), OxmlElement('w:sdtContent'), OxmlElement('w:sdtPr')
        tag = OxmlElement('w:tag')
        tag.set(qn('w:val'), 'preserved-control')
        props.append(tag)
        protected_p = OxmlElement('w:p')
        protected_p.append(OxmlElement('w:pPr'))
        content.append(protected_p)
        control.extend((props, content))
        doc._body._element.insert(1, control)
        start, end = OxmlElement('w:bookmarkStart'), OxmlElement('w:bookmarkEnd')
        start.set(qn('w:id'), '42')
        start.set(qn('w:name'), 'preserved-anchor')
        end.set(qn('w:id'), '42')
        doc._body._element.insert(2, start)
        p = doc.add_paragraph('Основной текст работы.')
        p.add_run(' Проверяемый фрагмент.').font.size = Pt(18)
        p._p.addnext(end)
        before = tostring(control, method='c14n')
        output, _ = self.format(doc, 'generic-controls')
        after = output._element.xpath('./w:body/w:sdt')[0]
        self.assertEqual(tostring(after, method='c14n'), before)
        self.assertEqual(output._element.xpath('./w:body/w:bookmarkStart/@w:name'), ['preserved-anchor'])
        self.assertEqual(output._element.xpath('./w:body/w:bookmarkEnd/@w:id'), ['42'])
        p = next(p for p in output.paragraphs if 'Проверяемый фрагмент' in p.text)
        self.assertTrue(all(r.font.size.pt == 14 for r in p.runs if r.text.strip()))

    def test_project_with_generic_frontmatter_control_keeps_content_and_creates_frame(self):
        doc = Document()
        control, content = OxmlElement('w:sdt'), OxmlElement('w:sdtContent')
        p, run, text = OxmlElement('w:p'), OxmlElement('w:r'), OxmlElement('w:t')
        text.text = 'Сведения титульного листа'
        run.append(text)
        p.append(run)
        content.append(p)
        control.append(content)
        doc._body._element.insert(0, control)
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Основной текст проекта.')
        source, target = self.root / 'project-control.docx', self.root / 'project-control-out.docx'
        doc.save(source)
        process_docx_document(str(source), str(target), work_type='kp', update_word=False,
                              project_info={'designation': 'ТЕСТ-001 ПЗ'})
        output = Document(target)
        self.assertEqual(output._element.xpath('./w:body/w:sdt//w:t/text()'), ['Сведения титульного листа'])
        self.assertGreaterEqual(len(output.sections), 2)
        self.assertTrue(any('ТЕСТ-001 ПЗ' in ''.join(s.footer._element.itertext()) for s in output.sections))

    def test_formula_separator_keeps_trailing_generic_content_control(self):
        from sto.formula_layout import normalize_math_separators
        from sto.validator import NormocontrolReport
        doc = self.doc()
        p = doc.add_paragraph()
        math = equation(p)
        p.add_run('\t(1)')
        control = OxmlElement('w:sdt')
        control.append(OxmlElement('w:sdtContent'))
        p._p.append(control)
        following = doc.add_paragraph()
        equation(following, 'c+d')
        following.add_run('\t(2)')
        before_math, before_control = tostring(math, method='c14n'), tostring(control, method='c14n')
        normalize_math_separators(analyze_document_zones(doc), NormocontrolReport())
        self.assertEqual(tostring(math, method='c14n'), before_math)
        self.assertEqual(tostring(control, method='c14n'), before_control)
        self.assertEqual(math.getnext().find(qn('w:t')).text, ',')


if __name__ == '__main__':
    unittest.main()
