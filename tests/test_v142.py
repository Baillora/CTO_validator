"""Регрессии 1.4.2: подтверждённый отчёт и ссылки в реальных XML-контейнерах."""
import tempfile
from pathlib import Path
import unittest
from types import SimpleNamespace

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from sto.captions import figure_caption_text
from sto.classifier import analyze_document_zones
from sto.formatter import process_docx_document
from sto.typography import apply_latin_italics, normalize_unit_spacing
from sto.validation_helpers import read_visible_text, bibliography_issues
from sto.validator import validate_document, NormocontrolReport
from sto.word_checks import check_layout_records, compact_project_first_section
from tests.test_figure_captions import seq


def cached(paragraph, text, instruction=' REF target '):
    field, run, node = OxmlElement('w:fldSimple'), OxmlElement('w:r'), OxmlElement('w:t')
    field.set(qn('w:instr'), instruction)
    node.text = text
    run.append(node)
    field.append(run)
    paragraph._p.append(field)
    return field


class V142Tests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def doc(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        return doc

    def validate(self, doc):
        return validate_document(doc, analyze_document_zones(doc), work_type='kr')

    def format(self, doc, name='out'):
        source, target = self.root / (name + '-in.docx'), self.root / (name + '.docx')
        doc.save(source)
        report = process_docx_document(str(source), str(target), work_type='kr', update_word=False)
        return Document(target), report

    def sources(self, doc, *entries):
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        for entry in entries:
            doc.add_paragraph(entry)

    def test_multisheet_figure_keeps_sequence_field_and_counts_once(self):
        doc = self.doc()
        doc.add_paragraph('Результат приведён на рисунке 1.')
        doc.add_paragraph('Рисунок 1 – схема, лист 1')
        p = doc.add_paragraph('рисунок ')
        seq(p, '1')
        p.add_run(', лист 2')
        doc.add_paragraph('Рисунок 1, лист 3')
        out, report = self.format(doc)
        labels = [figure_caption_text(p, False) for p in out.paragraphs if figure_caption_text(p).startswith('Рисунок')]
        self.assertEqual(labels, ['Рисунок 1 – Схема, лист 1', 'Рисунок 1, лист 2', 'Рисунок 1, лист 3'])
        self.assertEqual(report.stats['figures_count'], 1)
        self.assertFalse(any('дубликат' in msg for msg in report.warnings))
        self.assertEqual(len(out._element.xpath('.//w:fldSimple')), 1)
        again, again_report = self.format(out, 'again')
        self.assertEqual([p.text for p in out.paragraphs], [p.text for p in again.paragraphs])
        self.assertEqual(again_report.stats['figures_count'], 1)

    def test_multisheet_missing_and_duplicate_sheets_are_reported(self):
        for sheets in ((1, 3), (2, 3), (1, 2, 2)):
            with self.subTest(sheets=sheets):
                doc = self.doc()
                for sheet in sheets:
                    doc.add_paragraph(f'Рисунок 1{(" – Схема" if sheet == 1 else "")}, лист {sheet}')
                report = self.validate(doc)
                self.assertTrue(any('последовательность листов' in msg for msg in report.warnings))
                self.assertEqual(report.stats['figures_count'], 1)

    def test_sheet_word_inside_title_is_not_a_continuation(self):
        doc = self.doc()
        doc.add_paragraph('Рисунок 1 – Расчётный лист 2')
        out, report = self.format(doc)
        label = next(figure_caption_text(p) for p in out.paragraphs if p.text.startswith('Рисунок'))
        self.assertEqual(label, 'Рисунок 1 – Расчётный лист 2')
        self.assertFalse(any('последовательность листов' in msg for msg in report.warnings))

    def test_analysis_does_not_claim_to_have_changed_source(self):
        doc = self.doc()
        doc.add_paragraph('Рисунок 1 – схема.')
        report = self.validate(doc)
        self.assertFalse(report.auto_fixed)
        self.assertTrue(report.pending_fixes)
        self.assertNotIn('Автоматически исправлено скриптом', report.generate_report_text())
        self.assertFalse(any('Исправлено скриптом' in msg for msg in report.pending_fixes))

    def test_blocked_cached_text_is_not_reported_as_fixed(self):
        doc = self.doc()
        p = doc.add_paragraph('Доля составляет ')
        field = cached(p, '70%')
        doc.add_paragraph('Другая доля составляет 80%.')
        out, report = self.format(doc)
        self.assertEqual(out._element.xpath('.//w:fldSimple//w:t/text()'), ['70%'])
        unit_fixes = [msg for msg in report.auto_fixed if 'процента/единицы температуры' in msg]
        self.assertEqual(len(unit_fixes), 1)
        self.assertTrue(any('пробелы при обозначениях единиц' in msg for msg in report.pending_fixes))
        self.assertTrue(any('поле' in msg for msg in report.warnings))
        self.assertEqual(field.get(qn('w:instr')), ' REF target ')

    def test_missing_caption_warning_survives_postvalidation(self):
        doc = self.doc()
        doc.add_table(rows=2, cols=2).cell(0, 0).text = 'Показатель'
        _, report = self.format(doc)
        self.assertTrue(any('наименование таблицы' in msg for msg in report.warnings))

    def test_reference_inside_nested_table_is_counted(self):
        doc = self.doc()
        cell = doc.add_table(rows=1, cols=1).cell(0, 0)
        p = cell.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
        cached(p, '[5]')
        self.sources(doc, '5. Автор. Книга. 2020.')
        report = self.validate(doc)
        self.assertFalse(any('без ссылок' in msg for msg in report.warnings))
        self.assertFalse(any('несуществующий источник' in msg for msg in report.errors))

    def test_deleted_and_field_instruction_text_are_not_citations(self):
        doc = self.doc()
        p = doc.add_paragraph('Текст ')
        cached(p, '[1]', ' REF [2] ')
        deletion, run, node = OxmlElement('w:del'), OxmlElement('w:r'), OxmlElement('w:delText')
        node.text = '[2]'
        run.append(node)
        deletion.append(run)
        p._p.append(deletion)
        self.sources(doc, '1. Первый источник. 2020.', '2. Второй источник. 2021.')
        report = self.validate(doc)
        self.assertTrue(any('[2]' in msg and 'без ссылок' in msg for msg in report.warnings))
        self.assertEqual(read_visible_text(p), 'Текст [1]')

    def test_citation_with_no_reference_list_is_an_error(self):
        doc = self.doc()
        doc.add_paragraph('Данные взяты из источника [12].')
        self.assertTrue(any('[12]' in msg and 'несуществующий источник' in msg for msg in self.validate(doc).errors))

    def test_url_encoding_does_not_create_a_unit_spacing_warning(self):
        doc = self.doc()
        doc.add_paragraph('Адрес: https://example.org/query?value=70%20C')
        self.assertFalse(any('процентах' in msg for msg in self.validate(doc).pending_fixes))

    def test_appendix_word_without_designation_is_not_a_reference(self):
        doc = self.doc()
        doc.add_paragraph('В приложении к работе приводятся материалы.')
        self.assertFalse(any('несуществующее приложение' in msg for msg in self.validate(doc).errors))

    def test_cli_counts_unresolved_fixes_as_warnings(self):
        from main import process_single_file
        doc = self.doc()
        cached(doc.add_paragraph('Доля '), '70%')
        source, target, report_path = (self.root / name for name in ('cli-in.docx', 'cli-out.docx', 'cli-report.txt'))
        doc.save(source)
        result = process_single_file(str(source), str(target), str(report_path), work_type='kr', update_word=False)
        self.assertTrue(result['success'], result.get('exception'))
        self.assertTrue(any('требуется исправить' in msg for msg in result['warnings']))
        self.assertEqual(result['warnings_count'], len(result['warnings']))

    def test_toc_alone_does_not_confirm_a_reference(self):
        doc = Document()
        doc.add_paragraph('СОДЕРЖАНИЕ')
        doc.add_paragraph('Источник [5]\t3')
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Основной текст [1].')
        self.sources(doc, '1. Первый источник. 2020.', '5. Второй источник. 2021.')
        self.assertTrue(any('[5]' in msg and 'без ссылок' in msg for msg in self.validate(doc).warnings))

    def test_url_and_nonbreaking_bibliography_spaces_are_valid(self):
        for space in (' ', '\u00a0', '\u202f'):
            entry = f'1. Автор. Статья{space}//{space}Журнал. 2020. URL: https://example.org/a:b (дата обращения: 29.10.2026).'
            self.assertFalse(bibliography_issues(entry), bibliography_issues(entry))

    def test_bad_separator_is_found_next_to_a_correct_separator_and_url(self):
        issues = bibliography_issues('Автор // Журнал. Другой//Сборник. 2020. https://example.org (дата обращения: 29.10.2026).')
        self.assertTrue(any('разделитель' in msg for msg in issues))

    def test_access_mode_does_not_replace_access_date(self):
        self.assertTrue(any('дату обращения' in msg for msg in bibliography_issues('Сайт. URL: https://example.org Режим доступа: свободный.')))

    def test_toc_does_not_accept_a_substring_even_for_one_entry(self):
        doc = Document()
        doc.add_paragraph('СОДЕРЖАНИЕ')
        doc.add_paragraph('1 Разработка системы\t3')
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('1 Разработка системы управления')
        report = self.validate(doc)
        self.assertTrue(any('Пункт оглавления' in msg and 'не найден' in msg for msg in report.warnings))

    def test_toc_accepts_case_and_spaces_but_checks_order_and_numbers(self):
        doc = Document()
        doc.add_paragraph('СОДЕРЖАНИЕ')
        doc.add_paragraph('2\u00a0Результаты\t5')
        doc.add_paragraph('1 Введение в тему\t3')
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('1 ВВЕДЕНИЕ В ТЕМУ')
        doc.add_paragraph('2 РЕЗУЛЬТАТЫ')
        report = self.validate(doc)
        self.assertFalse(any('Пункт оглавления' in msg for msg in report.warnings))
        self.assertTrue(any('Порядок пунктов содержания' in msg for msg in report.warnings))

    def test_appendix_enumeration_and_reference_in_table(self):
        doc = self.doc()
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Материалы в приложениях А, Б и В.'
        for letter in 'АБВ':
            doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter}')
            doc.add_paragraph('Материалы')
        report = self.validate(doc)
        self.assertFalse(any('не найдена ссылка' in msg and 'Приложение' in msg for msg in report.warnings))
        self.assertFalse(any('приложение И' in msg for msg in report.errors))

    def test_missing_and_out_of_order_appendices_are_reported(self):
        doc = self.doc()
        doc.add_paragraph('Данные в приложениях Б, А и Г.')
        for letter in 'АБ':
            doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter}')
            doc.add_paragraph('Материалы')
        report = self.validate(doc)
        self.assertTrue(any('несуществующее приложение Г' in msg for msg in report.errors))
        self.assertTrue(any('Порядок приложений' in msg for msg in report.warnings))

    def test_formula_reference_is_checked_without_treating_year_as_reference(self):
        doc = self.doc()
        doc.add_paragraph('Расчёт по формулам (1), (2) и (8). Измерения (2020).')
        doc.add_paragraph('x = 1 (1)')
        doc.add_paragraph('y = 2 (2)')
        report = self.validate(doc)
        errors = [msg for msg in report.errors if 'несуществующую формулу' in msg]
        self.assertEqual(len(errors), 1, errors)
        self.assertIn('(8)', errors[0])

    def test_compound_units_prefixes_and_powers_stay_upright(self):
        text = normalize_unit_spacing('5kg/m³; 2 μm; 3 mol; 4 m²; 1e3 Pa; DNS')
        self.assertIn('5\u00a0kg/m³', text)
        p = self.doc().add_paragraph(text)
        p.runs[0].bold = True
        apply_latin_italics(p)
        for run in p.runs:
            if any(c.isascii() and c.isalpha() for c in run.text):
                self.assertEqual(bool(run.italic), 'DNS' in run.text, run.text)
            self.assertTrue(run.bold)
        before = p._p.xml
        apply_latin_italics(p)
        self.assertEqual(p._p.xml, before)

    def test_paragraph_counts_are_not_used_as_page_counts(self):
        doc = self.doc()
        doc.add_paragraph('Цель и задачи, актуальность работы.')
        doc.add_paragraph('ЗАКЛЮЧЕНИЕ')
        for _ in range(30):
            doc.add_paragraph('Короткий вывод.')
        report = self.validate(doc)
        self.assertFalse(any('абз.' in msg or 'превышает 5 страниц' in msg for msg in report.warnings))

    def test_without_word_layout_is_explicitly_unchecked(self):
        _, report = self.format(self.doc())
        self.assertFalse(report.stats['layout_checked'])
        self.assertIn('Фактическая вёрстка: не проверена', report.generate_report_text())


class LayoutRecordTests(unittest.TestCase):
    def record(self, text, start, page=1, lines=3, **kwargs):
        return dict(text=text, start=start, end=start + 10, page=page, end_page=page,
                    printed_page=page, first_lines=lines, last_lines=lines, **kwargs)

    def test_heading_on_page_top_needs_only_following_three_lines(self):
        report = NormocontrolReport()
        records = [self.record('1.1 Заголовок', 0, heading=True, subheading=True, at_top=True),
                   self.record('Основной текст', 10)]
        check_layout_records(records, [], report)
        self.assertFalse(report.warnings)
        records[1]['first_lines'] = 2
        check_layout_records(records, [], report)
        self.assertTrue(any('трёх строк' in msg for msg in report.warnings))

    def test_reference_after_object_and_detached_caption_are_reported(self):
        report = NormocontrolReport()
        records = [self.record('Текст на рисунке 1.', 30, page=3)]
        objects = [dict(kind='fig', number='1', start=10, page=1, caption_page=2)]
        check_layout_records(records, objects, report)
        self.assertEqual(len(report.warnings), 2)

    def test_next_page_with_no_intervening_text_is_accepted(self):
        report = NormocontrolReport()
        records = [self.record('Данные в таблице 1.', 0)]
        objects = [dict(kind='tab', number='1', start=10, page=2, caption_page=2)]
        check_layout_records(records, objects, report)
        self.assertFalse(report.warnings)

    def test_wrong_toc_page_is_reported(self):
        report = NormocontrolReport()
        records = [self.record('1 Раздел\t5', 0, toc=True),
                   self.record('1 РАЗДЕЛ', 10, page=3, heading=True)]
        check_layout_records(records, [], report)
        self.assertTrue(any('фактическая — 3' in msg for msg in report.warnings))

    def test_annotation_volume_uses_real_pages(self):
        report = NormocontrolReport()
        records = [self.record('АННОТАЦИЯ', 0, heading=True), self.record('Текст', 10, page=2),
                   self.record('СОДЕРЖАНИЕ', 20, page=3, heading=True)]
        check_layout_records(records, [], report)
        self.assertTrue(any('фактический объём 2 стр.' in msg for msg in report.warnings))


class ProjectWordBoundaryTests(unittest.TestCase):
    def document(self, inside_paragraph=False, wrong_page=False):
        doc = SimpleNamespace(inserted=False, Repaginate=lambda: None)
        class Range:
            def __init__(self, start, end):
                self.Start, self.End, self.Text = start, end, ''
            def Information(self, kind):
                return False if kind == 12 else self.Start // 100 + 1
            def Paragraphs(self, index):
                return SimpleNamespace(Range=SimpleNamespace(Start=self.Start - int(inside_paragraph)))
            def InsertBreak(self, kind):
                self.assert_kind = kind
                doc.inserted = True
        first = SimpleNamespace(Range=Range(0, 300), PageSetup=SimpleNamespace(BottomMargin=60 * 72 / 25.4,
                                LeftMargin=25 * 72 / 25.4, RightMargin=10 * 72 / 25.4, TopMargin=20 * 72 / 25.4),
                                Headers=lambda i: SimpleNamespace(Range=SimpleNamespace(WordOpenXML='sto-project-frame')))
        second = SimpleNamespace(Range=Range(201 if wrong_page else 101, 301),
                                 PageSetup=SimpleNamespace(DifferentFirstPageHeaderFooter=True, BottomMargin=60 * 72 / 25.4))
        class Sections:
            Count = 1
            def __call__(self, index):
                return first if index == 1 else second
        doc.Sections, doc.Range = Sections(), Range
        doc.GoTo = lambda **kw: SimpleNamespace(Start=(kw['Count'] - 1) * 100)
        return doc, second

    def test_safe_paragraph_boundary_only_changes_following_section(self):
        doc, second = self.document()
        report = NormocontrolReport('kp')
        compact_project_first_section(doc, report)
        self.assertTrue(doc.inserted)
        self.assertAlmostEqual(second.PageSetup.BottomMargin * 25.4 / 72, 35)
        self.assertFalse(second.PageSetup.DifferentFirstPageHeaderFooter)
        self.assertEqual(len(report.auto_fixed), 1)

    def test_word_renaming_vml_frame_does_not_disable_compaction(self):
        doc, _ = self.document()
        doc.Sections(1).Headers = lambda _: SimpleNamespace(Range=SimpleNamespace(WordOpenXML='Rectangle 1'))
        compact_project_first_section(doc, NormocontrolReport('kp'))
        self.assertTrue(doc.inserted)

    def test_boundary_inside_paragraph_keeps_original_geometry(self):
        doc, second = self.document(inside_paragraph=True)
        report = NormocontrolReport('dp')
        compact_project_first_section(doc, report)
        self.assertFalse(doc.inserted)
        self.assertTrue(report.warnings)
        self.assertFalse(report.auto_fixed)

    def test_unexpected_repagination_aborts_com_transaction(self):
        doc, second = self.document(wrong_page=True)
        with self.assertRaises(RuntimeError):
            compact_project_first_section(doc, NormocontrolReport('kp'))


if __name__ == '__main__':
    unittest.main()
