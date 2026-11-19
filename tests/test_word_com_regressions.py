"""Регрессии из логов реального Word: страницы, объединённые ячейки и NUMPAGES."""
from pathlib import Path
from contextlib import redirect_stdout
from io import StringIO
import sys
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import MagicMock, Mock, patch
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

from sto.field_cache import sync_total_page_caches, update_total_page_caches
from sto.formatter import update_document_via_word_com
from sto.validator import NormocontrolReport
from sto.word_checks import check_word_layout
from sto.word_layout import TableSplitSkipped, paginate_tables, update_page_statistics
from tests.word_test_helpers import find_word_paragraph, word_paragraph_text_range


def simple_field(parent, code, value):
    field, run, text = OxmlElement('w:fldSimple'), OxmlElement('w:r'), OxmlElement('w:t')
    field.set(qn('w:instr'), code)
    text.text = value
    run.append(text)
    field.append(run)
    parent.append(field)
    return field


def complex_field(parent, codes, value):
    nodes = [('fldChar', 'begin')]
    nodes += [('instrText', code) for code in codes]
    nodes += [('fldChar', 'separate'), ('t', value), ('fldChar', 'end')]
    for tag, value in nodes:
        run, node = OxmlElement('w:r'), OxmlElement('w:' + tag)
        if tag == 'fldChar':
            node.set(qn('w:fldCharType'), value)
        else:
            node.text = value
        run.append(node)
        parent.append(run)


class TotalPageCacheTests(unittest.TestCase):
    def test_both_alternate_representations_update_without_losing_field_codes(self):
        doc = Document()
        alternate = parse_xml('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
                              'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
                              '<mc:Choice Requires="wps"/><mc:Fallback/></mc:AlternateContent>')
        doc.sections[0].header._element.append(alternate)
        fields = [simple_field(branch, ' NUMPAGES \\* ARABIC \\* MERGEFORMAT ', '1')
                  for branch in alternate]
        page = simple_field(doc.sections[0].header._element, ' PAGE ', '2')
        self.assertEqual(update_total_page_caches(doc.sections[0].header._element, 3), 2)
        for field in fields:
            self.assertEqual([node.text for node in field.iter(qn('w:t'))], ['3'])
            self.assertIn('NUMPAGES', field.get(qn('w:instr')))
        self.assertEqual([node.text for node in page.iter(qn('w:t'))], ['2'])
        self.assertEqual(update_total_page_caches(doc.sections[0].header._element, 3), 0)

    def test_split_instruction_and_result_runs_preserve_format_and_bookmark(self):
        p = Document().add_paragraph()
        complex_field(p._p, [' NUM', 'PAGES \\* MERGEFORMAT '], '1')
        first = p._p.xpath('.//w:t')[0]
        first.getparent().insert(0, OxmlElement('w:rPr'))
        second = OxmlElement('w:t')
        second.text = '0'
        first.addnext(second)
        bookmark = OxmlElement('w:bookmarkStart')
        bookmark.set(qn('w:id'), '31')
        p._p.append(bookmark)
        self.assertEqual(update_total_page_caches(p._p, 12), 1)
        self.assertEqual(''.join(p._p.xpath('.//w:t/text()')), '12')
        self.assertEqual(p._p.xpath('.//w:instrText/text()'), [' NUM', 'PAGES \\* MERGEFORMAT '])
        self.assertIsNotNone(first.getparent().find(qn('w:rPr')))
        self.assertEqual(p._p.xpath('.//w:bookmarkStart/@w:id'), ['31'])

    def test_other_fields_roman_totals_and_nested_if_result_are_untouched(self):
        p = Document().add_paragraph()
        for code in ('PAGE', 'SECTIONPAGES', 'NUMPAGES \\* ROMAN', 'SEQ NUMPAGES'):
            simple_field(p._p, code, 'I')
        complex_field(p._p, [' IF 1 = 1 "yes" "no" '], 'yes')
        # Вложенное поле во внешнем IF обновляется, результат самого IF сохраняется.
        separator = p._p.xpath('.//w:fldChar[@w:fldCharType="separate"]')[0]
        outer_result = separator.getparent().getnext()
        container = OxmlElement('w:p')
        complex_field(container, [' NUMPAGES '], '1')
        for run in list(container):
            outer_result.addprevious(run)
        self.assertEqual(update_total_page_caches(p._p, 3), 1)
        self.assertEqual(p._p.xpath('.//w:fldSimple//w:t/text()'), ['I'] * 4)
        self.assertEqual(p._p.xpath('./w:r/w:t/text()'), ['3', 'yes'])

    def test_zip_patch_keeps_unrelated_bytes_and_reopens_as_docx(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'frame.docx'
            doc = Document()
            doc.add_paragraph('Текст документа')
            simple_field(doc.sections[0].header._element, ' NUMPAGES ', '1')
            doc.save(path)
            with ZipFile(path, 'a', compression=ZIP_DEFLATED) as archive:
                archive.comment = b'preserved'
                archive.writestr('word/media/probe.bin', b'\x00\xffsample')
            with ZipFile(path) as archive:
                before = {name: archive.read(name) for name in archive.namelist()}
            self.assertEqual(sync_total_page_caches(path, 3), 1)
            with ZipFile(path) as archive:
                self.assertEqual(archive.comment, b'preserved')
                self.assertEqual(archive.namelist(), list(before))
                for name, data in before.items():
                    if name != 'word/header1.xml':
                        self.assertEqual(archive.read(name), data, name)
            output = Document(path)
            self.assertEqual(output.sections[0].header._element.xpath('.//w:t/text()'), ['3'])
            self.assertEqual(output.paragraphs[0].text, 'Текст документа')
            once = path.read_bytes()
            self.assertEqual(sync_total_page_caches(path, 3), 0)
            self.assertEqual(path.read_bytes(), once)

    def test_invalid_count_cannot_replace_source_archive(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'source.docx'
            Document().save(path)
            original = path.read_bytes()
            with self.assertRaises(ValueError):
                sync_total_page_caches(path, 0)
            self.assertEqual(path.read_bytes(), original)
            self.assertEqual(list(Path(folder).iterdir()), [path])


class WordTestAssertionRegressionTests(unittest.TestCase):
    def test_lookup_handles_nonbreaking_spaces_created_by_formatter(self):
        from sto.typography import clean_run_text
        value = clean_run_text('Текст до авторского разрыва.')
        self.assertIn('\u00a0', value)
        for text in (value, value.replace('\u00a0', '\u202f'), value.replace(' ', '\t')):
            with self.subTest(text=text):
                paragraph = SimpleNamespace(Range=SimpleNamespace(Text=text + '\r'))
                document = SimpleNamespace(Paragraphs=[paragraph])
                self.assertIs(find_word_paragraph(document, 'Текст до авторского'), paragraph)

    def test_lookup_reports_missing_or_ambiguous_paragraphs(self):
        paragraph = SimpleNamespace(Range=SimpleNamespace(Text='Текст до\u00a0авторского разрыва.\r'))
        for paragraphs, count in (([], 0), ([paragraph, paragraph], 2)):
            with self.subTest(count=count):
                with self.assertRaisesRegex(AssertionError, f'найдено {count}'):
                    find_word_paragraph(SimpleNamespace(Paragraphs=paragraphs), 'Текст до авторского')

    def test_font_measurement_excludes_markers_and_keeps_inherited_or_wrong_size(self):
        import copy
        from docx.shared import Pt

        class WordRange:
            Start = 20

            def __init__(self, text, font_size):
                self.size = font_size
                self.characters = list(text[:-2]) + ['\r\x07'] if text.endswith('\r\x07') else list(text)
                self.End = self.Start + len(self.characters)

            @property
            def Text(self):
                return ''.join(self.characters[:self.End - self.Start])

            @property
            def Duplicate(self):
                return copy.copy(self)

            @property
            def Font(self):
                # Другой кегль маркера даёт смешанный размер полного Range.
                size = 9999999 if self.Text.endswith(('\r', '\x07')) else self.size
                return SimpleNamespace(Size=size)

        doc = Document()
        p = doc.add_paragraph('Текст с кеглем из стиля.')
        doc.styles['Normal'].font.size = Pt(14)
        self.assertIsNone(p.runs[0].font.size)
        for suffix in ('\r', '\r\x07'):
            for size in (14, 22):
                with self.subTest(suffix=suffix, size=size):
                    original = WordRange(p.text + suffix, size)
                    paragraph = SimpleNamespace(Range=original)
                    measured = word_paragraph_text_range(paragraph)
                    self.assertEqual(measured.Text, p.text)
                    self.assertEqual(float(measured.Font.Size), size)
                    self.assertEqual(original.Text, p.text + suffix)


class AnnotationRangeRegressionTests(unittest.TestCase):
    def document(self, page_counts):
        from tests.word_annotation_fixture import FakeAnnotationDocument
        return FakeAnnotationDocument([
            'АННОТАЦИЯ\r',
            'Ключевые слова: система, данные, метод, анализ, проверка.\r',
            'Работа содержит 999 страниц, 0 таблиц, 0 рисунков, 0 приложений, 0 источников.\r',
            'ВВЕДЕНИЕ\r',
            'Данные приведены в таблице 1.\r',
            'Следующий абзац остаётся на месте.\r',
        ], page_counts)

    def test_three_pagination_passes_keep_one_summary_and_neighboring_text(self):
        word = self.document([2, 3, 2, 2])
        before = list(word.texts)
        report = NormocontrolReport()
        update_page_statistics(word, report)
        self.assertEqual(word.texts[:2] + word.texts[3:], before[:2] + before[3:])
        self.assertTrue(word.texts[2].startswith('Работа содержит 2 страницы,'))
        self.assertEqual(sum(text.startswith('Работа содержит') for text in word.texts), 1)
        self.assertEqual(word.replaced_paragraph_marks, 0)
        self.assertEqual(report.stats['pages_count'], 2)

    def test_unstable_pagination_restores_exact_text_without_moving_to_introduction(self):
        word = self.document([1, 2, 3, 4])
        before = list(word.texts)
        report = NormocontrolReport()
        update_page_statistics(word, report)
        self.assertEqual(word.texts, before)
        self.assertEqual(word.replaced_paragraph_marks, 0)
        self.assertIsNone(report.stats['pages_count'])

    def test_both_language_blocks_keep_their_neighbors_during_repagination(self):
        from tests.word_annotation_fixture import FakeAnnotationDocument
        word = FakeAnnotationDocument([
            'АННОТАЦИЯ\r', 'Работа содержит 99 страниц, 0 таблиц.\r',
            'Обычный текст русской аннотации.\r', 'ABSTRACT\r',
            'The work contains 99 pages, 0 tables.\r', 'Ordinary abstract text.\r',
            'ВВЕДЕНИЕ\r', 'Основной текст.\r',
        ], [9, 10, 10])
        before = list(word.texts)
        report = NormocontrolReport()
        update_page_statistics(word, report)
        self.assertEqual(word.texts[1], 'Работа содержит 10 страниц, 0 таблиц.\r')
        self.assertEqual(word.texts[4], 'The work contains 10 pages, 0 tables.\r')
        for index in (0, 2, 3, 5, 6, 7):
            self.assertEqual(word.texts[index], before[index])
        self.assertEqual(word.replaced_paragraph_marks, 0)

    def test_summary_inside_cell_keeps_paragraph_and_cell_end_markers(self):
        word = self.document([2, 3, 3])
        word.texts[2] = word.texts[2].rstrip('\r') + '\r\x07'
        update_page_statistics(word, NormocontrolReport())
        self.assertTrue(word.texts[2].startswith('Работа содержит 3 страницы,'))
        self.assertTrue(word.texts[2].endswith('\r\x07'))
        self.assertEqual(word.replaced_paragraph_marks, 0)

    def test_already_correct_summary_is_not_rewritten(self):
        word = self.document([2, 2])
        word.texts[2] = word.texts[2].replace('999 страниц', '2 страницы')
        update_page_statistics(word, NormocontrolReport())
        self.assertEqual(word.writes, [])

    def test_changed_range_aborts_before_overwriting_unexpected_text(self):
        word = self.document([2, 3])
        def move_range():
            word.texts[2] = 'Неожиданно изменившийся текст.\r'
        word.Fields.Update.side_effect = move_range
        with self.assertRaisesRegex(RuntimeError, 'Диапазон статистики аннотации изменился'):
            update_page_statistics(word, NormocontrolReport())
        self.assertEqual(word.texts[2], 'Неожиданно изменившийся текст.\r')
        self.assertEqual(len(word.writes), 1)


class WordAdapterRegressionTests(unittest.TestCase):
    def test_hidden_word_uses_print_layout_before_fields_and_saves_then_closes(self):
        document = MagicMock()
        document.Tables.Count = document.Sections.Count = document.Paragraphs.Count = 0
        application = SimpleNamespace(Documents=SimpleNamespace(Open=Mock(return_value=document)),
                                      AutomationSecurity=1, Version='16.0', Quit=Mock())
        client = SimpleNamespace(DispatchEx=Mock(return_value=application))
        pythoncom = SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock())
        modules = {'win32com': SimpleNamespace(client=client), 'win32com.client': client,
                   'pythoncom': pythoncom}
        def open_without_macros(*args, **kwargs):
            self.assertEqual(application.AutomationSecurity, 3)
            self.assertFalse(application.Visible)
            self.assertFalse(application.DisplayAlerts)
            return document
        application.Documents.Open.side_effect = open_without_macros
        def check_view():
            self.assertEqual(document.ActiveWindow.View.Type, 3)
        document.Repaginate.side_effect = check_view
        with patch('platform.system', return_value='Windows'), patch.dict(sys.modules, modules):
            self.assertTrue(update_document_via_word_com('test.docx'))
        methods = [call[0] for call in document.mock_calls]
        self.assertLess(methods.index('Repaginate'), methods.index('Fields.Update'))
        self.assertLess(methods.index('Save'), methods.index('Close'))
        document.Close.assert_called_once_with(SaveChanges=0)
        application.Quit.assert_called_once()
        pythoncom.CoUninitialize.assert_called_once()

    def test_macro_security_failure_aborts_before_opening_document(self):
        class Application:
            Version = '16.0'
            Documents = SimpleNamespace(Open=Mock())
            Quit = Mock()

            @property
            def AutomationSecurity(self):
                return 1

            @AutomationSecurity.setter
            def AutomationSecurity(self, value):
                raise RuntimeError('Macro security unavailable')

        application = Application()
        client = SimpleNamespace(DispatchEx=Mock(return_value=application))
        pythoncom = SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock())
        modules = {'win32com': SimpleNamespace(client=client), 'win32com.client': client,
                   'pythoncom': pythoncom}
        report = NormocontrolReport()
        with patch('platform.system', return_value='Windows'), patch.dict(sys.modules, modules):
            self.assertFalse(update_document_via_word_com('test.docx', report))
        application.Documents.Open.assert_not_called()
        application.Quit.assert_called_once()
        pythoncom.CoUninitialize.assert_called_once()
        self.assertFalse(report.stats['layout_checked'])

    def table_document(self, pages=None, **kwargs):
        from tests.word_layout_fixture import FakeTableDocument
        doc = Document()
        table = doc.add_table(rows=6, cols=2)
        for i, row in enumerate(table.rows):
            row.cells[0].text = f'row-{i}'
        for row in table.rows[:2]:
            row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        table.cell(0, 0).merge(table.cell(1, 0))
        pages = pages or {i: 1 if i <= 4 else 2 for i in range(1, 7)}
        return FakeTableDocument(doc._element.xml, pages, **kwargs)

    def test_pagination_refreshes_stale_page_numbers_before_deciding_split(self):
        word = self.table_document(stale=True)
        self.assertEqual(paginate_tables(word), [])
        word.target.InsertXML.assert_called_once()
        result = parse_xml(word.target.InsertXML.call_args.args[0].encode())
        self.assertEqual(len(result.xpath('./w:body/w:tbl')), 2)
        self.assertEqual(result.xpath('./w:body/w:p//w:t/text()'), ['Окончание таблицы 1'])

    def test_nested_table_skip_keeps_warning_and_structure_without_debug_traceback(self):
        word = self.table_document()
        nested = Document()
        nested.add_table(rows=1, cols=1).cell(0, 0).add_table(rows=1, cols=1).cell(0, 0).text = 'Данные'
        package = nested._element.xml
        table = word.Tables(1)
        table.Range = SimpleNamespace(WordOpenXML=package)
        output = StringIO()
        with patch('sto.config.DEBUG_MODE', True), redirect_stdout(output):
            warnings = paginate_tables(word)
        self.assertEqual(len(warnings), 1)
        self.assertIn('Вложенная/неоднозначная', warnings[0])
        self.assertIn('исходная структура сохранена', warnings[0])
        self.assertIn('разрезание пропущено', output.getvalue())
        self.assertNotIn('Traceback', output.getvalue())
        self.assertEqual(table.Range.WordOpenXML, package)
        table.Delete.assert_not_called()
        word.target.InsertXML.assert_not_called()

    def test_unexpected_pagination_error_still_has_debug_traceback(self):
        word = self.table_document()
        output = StringIO()
        with patch('sto.config.DEBUG_MODE', True), redirect_stdout(output), \
                patch('sto.word_layout._table_row_pages', side_effect=ValueError('Неожиданный сбой измерений')):
            warnings = paginate_tables(word)
        self.assertIn('Traceback', output.getvalue())
        self.assertIn('Неожиданный сбой измерений', warnings[0])
        word.Tables(1).Delete.assert_not_called()
        word.target.InsertXML.assert_not_called()

    def test_expected_skip_after_mutation_aborts_instead_of_continuing(self):
        word = self.table_document()
        word.insert_error = TableSplitSkipped('Ошибка после начала вставки')
        output = StringIO()
        with patch('sto.config.DEBUG_MODE', True), redirect_stdout(output):
            with self.assertRaisesRegex(RuntimeError, 'обновление не сохранено') as error:
                paginate_tables(word)
        self.assertIsInstance(error.exception.__cause__, TableSplitSkipped)
        self.assertIn('Traceback', output.getvalue())

    def test_table_is_removed_before_inserting_two_body_tables(self):
        word = self.table_document()
        self.assertEqual(paginate_tables(word), [])
        self.assertEqual(word.events, ['anchor', 'delete', 'insert'])
        self.assertEqual(word.Tables.Count, 2)
        values = [text for table in word.Tables
                  for text in parse_xml(table.Range.WordOpenXML.encode()).xpath('.//w:t/text()')]
        for index in range(2, 6):
            self.assertEqual(values.count(f'row-{index}'), 1)

    def test_multiple_splits_keep_data_and_change_previous_ending_to_continuation(self):
        word = self.table_document({1: 1, 2: 1, 3: 1, 4: 1, 5: 2, 6: 3})
        self.assertEqual(paginate_tables(word), [])
        self.assertEqual(word.Tables.Count, 3)
        self.assertEqual([t.caption.Text.strip() for t in word.Tables],
                         ['Таблица 1 – Данные', 'Продолжение таблицы 1', 'Окончание таблицы 1'])
        values = [text for table in word.Tables
                  for text in parse_xml(table.Range.WordOpenXML.encode()).xpath('.//w:t/text()')]
        for index in range(2, 6):
            self.assertEqual(values.count(f'row-{index}'), 1)

    def test_second_split_tracks_boundary_moved_by_deleting_the_trailing_table(self):
        for pages in ({1: 1, 2: 1, 3: 1, 4: 1, 5: 2, 6: 3},
                      {1: 1, 2: 1, 3: 1, 4: 2, 5: 3, 6: 4}):
            with self.subTest(pages=pages):
                word = self.table_document(pages, shift_trailing_boundary=True)
                count = max(pages.values())
                self.assertEqual(paginate_tables(word), [])
                self.assertEqual(word.Tables.Count, count)
                self.assertEqual(word.moved_positions, [(i * 1000, i * 1000 - 1) for i in range(2, count)])
                self.assertEqual(word.target.InsertXML.call_count, count - 1)
                values = [text for table in word.Tables
                          for text in parse_xml(table.Range.WordOpenXML.encode()).xpath('.//w:t/text()')]
                for index in range(2, 6):
                    self.assertEqual(values.count(f'row-{index}'), 1)

    def test_renaming_ending_preserves_the_paragraph_separating_tables(self):
        word = self.table_document({1: 1, 2: 1, 3: 1, 4: 2, 5: 3, 6: 4}, merge_on_caption_mark=True)
        self.assertEqual(paginate_tables(word), [])
        self.assertEqual(word.caption_mark_deletions, 0)
        self.assertEqual(word.Tables.Count, 4)
        self.assertEqual([t.caption.Text for t in word.Tables],
                         ['Таблица 1 – Данные\r', 'Продолжение таблицы 1\r',
                          'Продолжение таблицы 1\r', 'Окончание таблицы 1\r'])
        values = [text for table in word.Tables
                  for text in parse_xml(table.Range.WordOpenXML.encode()).xpath('.//w:t/text()')]
        for index in range(2, 6):
            self.assertEqual(values.count(f'row-{index}'), 1)

    def test_silent_failed_import_aborts_the_com_update(self):
        word = self.table_document()
        word.ignore_import = True
        with self.assertRaises(RuntimeError) as error:
            paginate_tables(word)
        self.assertIn('не создал две отдельные таблицы', str(error.exception.__cause__))

    def test_import_losing_a_row_aborts_the_com_update(self):
        word = self.table_document()
        word.corrupt_import = True
        with self.assertRaises(RuntimeError) as error:
            paginate_tables(word)
        self.assertIn('число строк', str(error.exception.__cause__))

    def test_insertion_point_inside_another_table_aborts_before_import(self):
        word = self.table_document()
        word.target.Information = lambda _: True
        with self.assertRaises(RuntimeError) as error:
            paginate_tables(word)
        self.assertIn('внутри таблицы', str(error.exception.__cause__))
        word.target.InsertXML.assert_not_called()

    def test_failed_table_replacement_closes_word_without_saving(self):
        document = MagicMock()
        document.Paragraphs.Count = 0
        application = SimpleNamespace(Documents=SimpleNamespace(Open=Mock(return_value=document)),
                                      Version='16.0', Quit=Mock())
        client = SimpleNamespace(DispatchEx=Mock(return_value=application))
        modules = {'win32com': SimpleNamespace(client=client), 'win32com.client': client,
                   'pythoncom': SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock())}
        with patch('platform.system', return_value='Windows'), patch.dict(sys.modules, modules), \
                patch('sto.word_layout.paginate_tables', side_effect=RuntimeError('Не удалось вставить части таблицы')):
            self.assertFalse(update_document_via_word_com('test.docx'))
        document.Save.assert_not_called()
        document.Close.assert_called_once_with(SaveChanges=0)
        application.Quit.assert_called_once()

    def test_changed_annotation_range_closes_word_without_saving(self):
        document = MagicMock()
        document.Paragraphs.Count = document.Sections.Count = 0
        application = SimpleNamespace(Documents=SimpleNamespace(Open=Mock(return_value=document)),
                                      Version='16.0', Quit=Mock())
        client = SimpleNamespace(DispatchEx=Mock(return_value=application))
        pythoncom = SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock())
        modules = {'win32com': SimpleNamespace(client=client), 'win32com.client': client,
                   'pythoncom': pythoncom}
        with patch('platform.system', return_value='Windows'), patch.dict(sys.modules, modules), \
                patch('sto.word_layout.paginate_tables', return_value=[]), \
                patch('sto.word_layout.update_page_statistics', side_effect=RuntimeError('Диапазон статистики аннотации изменился')):
            self.assertFalse(update_document_via_word_com('test.docx', NormocontrolReport()))
        document.Save.assert_not_called()
        document.Close.assert_called_once_with(SaveChanges=0)
        application.Quit.assert_called_once()
        pythoncom.CoUninitialize.assert_called_once()

    def test_merged_cell_layout_avoids_unsupported_range_properties(self):
        class CellRange:
            Start, End, Text = 10, 20, 'Характеристики\r\x07'
            InlineShapes = SimpleNamespace(Count=0)
            def Information(self, kind):
                return kind == 12
            @property
            def Style(self):
                raise AssertionError('Style не определён для объединённых ячеек')
            @property
            def WordOpenXML(self):
                raise AssertionError('Не нужно экспортировать XML каждой ячейки')
        class CellParagraph:
            Range = CellRange()
            @property
            def OutlineLevel(self):
                raise AssertionError('OutlineLevel не определён для объединённых ячеек')
        word = SimpleNamespace(Repaginate=Mock(), Paragraphs=[CellParagraph()], Shapes=[], Tables=[],
                               Range=Mock(return_value=SimpleNamespace(Information=lambda _: 1)))
        report = NormocontrolReport()
        with patch('sto.word_checks.check_layout_records') as check:
            check_word_layout(word, report)
        word.Range.assert_any_call(10, 10)
        self.assertTrue(all(call.args[0] == call.args[1] for call in word.Range.call_args_list))
        self.assertTrue(check.call_args.args[0][0]['table'])
        self.assertTrue(report.stats['layout_checked'])

    def test_body_with_undefined_style_and_floating_anchor_is_readable(self):
        rng = SimpleNamespace(Start=10, End=20, Text='Текст\r', Style=9999999,
                              Information=lambda _: False, InlineShapes=SimpleNamespace(Count=0))
        def span(start, end):
            return SimpleNamespace(Information=lambda _: 1, Text='Текст' if end > start else '',
                                   ComputeStatistics=lambda _: 1)
        word = SimpleNamespace(Repaginate=Mock(), Paragraphs=[SimpleNamespace(Range=rng, OutlineLevel=10)],
                               Shapes=[SimpleNamespace(Anchor=SimpleNamespace(Start=12))], Tables=[],
                               Range=span, GoTo=lambda **_: SimpleNamespace(Start=0))
        report = NormocontrolReport()
        with patch('sto.word_checks.check_layout_records') as check:
            check_word_layout(word, report)
        self.assertTrue(check.call_args.args[0][0]['drawing'])
        self.assertTrue(report.stats['layout_checked'])


if __name__ == '__main__':
    unittest.main()
