"""Запуск оболочки и обработка настоящих файлов из Qt без дисплея."""
from contextlib import redirect_stderr
from importlib.util import find_spec
from io import StringIO
import json
import os
from pathlib import Path
import runpy
import subprocess
import sys
from tempfile import TemporaryDirectory
import time
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from docx import Document
from docx.oxml.ns import qn

import main
from sto import launch


class LaunchTests(unittest.TestCase):
    def test_console_entry_without_arguments_uses_console_even_from_explorer(self):
        with patch.object(sys, 'argv', ['sto-cli.exe']), patch.object(main, 'run_cli') as cli, (
                patch.object(launch, 'has_private_console', return_value=True)) as detect:
            runpy.run_module('main_cli', run_name='__main__')
        cli.assert_called_once_with([], console_only=True)
        detect.assert_not_called()

    def test_console_edition_guides_gui_flag_to_full_edition(self):
        output = StringIO()
        with redirect_stderr(output), self.assertRaises(SystemExit) as status:
            main.run_cli(['--gui'], console_only=True)
        self.assertEqual(status.exception.code, 2)
        self.assertIn('запустите sto.exe --gui', output.getvalue())
        self.assertNotIn('--gui', main.create_parser(console_only=True).format_help())

    def test_no_arguments_in_existing_console_and_any_cli_flags(self):
        with patch.object(main, 'run_cli') as cli, patch.object(launch, 'start_desktop_gui') as detached:
            for arguments, private_console in (([], False), (['--version'], True),
                                                (['Работа.docx'], True), (['--interactive'], True)):
                with self.subTest(arguments=arguments), patch.object(launch, 'has_private_console', return_value=private_console):
                    main.main(arguments)
                    cli.assert_called_with(arguments)
            detached.assert_not_called()

    def test_explorer_launch_and_explicit_gui(self):
        gui = SimpleNamespace(run_gui=Mock(return_value=0))
        with patch.dict(sys.modules, {'sto.gui': gui}), patch.object(main, 'run_cli') as cli, (
                patch.object(launch, 'start_desktop_gui')) as detached:
            with patch.object(launch, 'has_private_console', return_value=True):
                main.main([])
                detached.assert_called_once()
                gui.run_gui.assert_not_called()
            # Дочерний загрузчик onefile тоже может получить собственную консоль.
            for private_console in (True, False):
                with self.subTest(private_console=private_console), patch.object(
                        launch, 'has_private_console', return_value=private_console) as detect:
                    with self.assertRaises(SystemExit) as exit_status:
                        main.main(['--gui'])
                    self.assertEqual(exit_status.exception.code, 0)
                    detect.assert_not_called()
            self.assertEqual(gui.run_gui.call_count, 2)
            detached.assert_called_once()
            cli.assert_not_called()

    def test_desktop_relaunch_uses_independent_onefile_process_without_console(self):
        no_window = 0x08000000
        with patch.object(sys, 'frozen', True, create=True), patch.object(
                subprocess, 'CREATE_NO_WINDOW', no_window, create=True), patch.object(subprocess, 'Popen') as popen:
            launch.start_desktop_gui()
        self.assertEqual(popen.call_args.args[0], [sys.executable, '--gui'])
        self.assertEqual(popen.call_args.kwargs['creationflags'], no_window)
        self.assertEqual(popen.call_args.kwargs['env']['PYINSTALLER_RESET_ENVIRONMENT'], '1')

    def test_windows_process_list_distinguishes_shell_and_onefile_bootloader(self):
        # Список клиентов содержит сам процесс, загрузчик onefile и, в терминале, оболочку.
        from ctypes import wintypes  # noqa: F401

        attached = [100, 101]

        def console_processes(buffer, length):
            for index, pid in enumerate(attached[:length]):
                buffer[index] = pid
            return len(attached)

        console = SimpleNamespace(kernel32=SimpleNamespace(GetConsoleProcessList=console_processes))
        stream = SimpleNamespace(isatty=lambda: True)
        with patch('ctypes.windll', console, create=True), patch.object(sys, 'platform', 'win32'), (
                patch.object(sys, 'frozen', True, create=True)), patch.object(os, 'getpid', return_value=100), (
                patch.object(sys, 'stdin', stream)), patch.object(sys, 'stdout', stream), patch.object(sys, 'stderr', stream):
            with patch.object(launch, '_process_image', return_value=sys.executable):
                self.assertTrue(launch.has_private_console())
                attached.append(102)
                self.assertFalse(launch.has_private_console())
                attached[:] = [100]
                self.assertTrue(launch.has_private_console())
                with patch.object(sys, 'stdout', StringIO()):
                    self.assertFalse(launch.has_private_console())
            attached[:] = [100, 101]
            with patch.object(launch, '_process_image', return_value='cmd.exe'):
                self.assertFalse(launch.has_private_console())

    @unittest.skipUnless(sys.platform == 'win32', 'Проверка нативной консоли Windows')
    def test_real_windows_console_and_attached_subprocess(self):
        probe = (
            'from pathlib import Path\n'
            'import sys\n'
            'from sto.launch import has_private_console\n'
            'Path(sys.argv[1]).write_text(str(has_private_console()), encoding="utf-8")\n'
        )
        parent = (
            'import subprocess\n'
            + probe
            + 'subprocess.run([sys.executable, "-c", sys.argv[3], sys.argv[2]], check=True, timeout=15)\n'
        )
        startup = subprocess.STARTUPINFO()
        startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        startup.wShowWindow = subprocess.SW_HIDE
        with TemporaryDirectory() as directory:
            own, shared = (Path(directory) / name for name in ('own.txt', 'shared.txt'))
            subprocess.run(
                [sys.executable, '-c', parent, str(own), str(shared), probe],
                creationflags=subprocess.CREATE_NEW_CONSOLE, startupinfo=startup,
                cwd=Path(__file__).resolve().parents[1], check=True, timeout=30,
            )
            self.assertEqual(own.read_text(encoding='utf-8'), 'True')
            self.assertEqual(shared.read_text(encoding='utf-8'), 'False')

    def test_worker_records_fallback_paths_and_keeps_cli_exit_status(self):
        with TemporaryDirectory() as directory:
            result = Path(directory) / 'outputs.json'

            def fail_partial(_args, *, outputs):
                outputs['report'] = 'batch_summary.txt'
                raise SystemExit(1)

            with patch.object(main, 'run_cli', side_effect=fail_partial), self.assertRaises(SystemExit) as exit_status:
                main.main(['--_gui-job', str(result), '--batch', directory])
            self.assertEqual(exit_status.exception.code, 1)
            self.assertEqual(json.loads(result.read_text(encoding='utf-8')), {'report': 'batch_summary.txt'})


@unittest.skipUnless(find_spec('PySide6'), 'PySide6 Essentials требуется для тестирования окна')
class GuiTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from PySide6.QtCore import QSettings
        from PySide6.QtWidgets import QApplication

        cls.settings_dir = TemporaryDirectory()
        cls.addClassCleanup(cls.settings_dir.cleanup)
        with patch.dict(os.environ, {'QT_QPA_PLATFORM': 'offscreen'}):
            cls.app = QApplication.instance() or QApplication([])
        QSettings.setDefaultFormat(QSettings.Format.IniFormat)
        QSettings.setPath(QSettings.Format.IniFormat, QSettings.Scope.UserScope, cls.settings_dir.name)
        cls.app.setStyle('Fusion')

    def setUp(self):
        from sto.gui.window import MainWindow

        self.temp = TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)
        self.window = MainWindow(self.app)
        self.addCleanup(self.close_window)
        self.window.show()
        self.app.processEvents()

    def close_window(self):
        if self.window.task is not None:
            self.window.task.wait(30000)
            self.app.processEvents()
        with patch.object(self.window.bibliography, 'has_unsaved_entries', return_value=False):
            self.window.close()
        self.window.deleteLater()
        self.app.processEvents()

    def run_to_completion(self):
        from PySide6.QtTest import QTest

        self.assertIsNotNone(self.window.task, 'Операция не запущена')
        end = time.monotonic() + 35
        while self.window.task is not None and time.monotonic() < end:
            self.app.processEvents()
            QTest.qWait(20)
        self.assertIsNone(self.window.task, 'Фоновая операция не завершилась')

    def source(self, path):
        doc = Document()
        doc.add_paragraph('ХОД РАБОТЫ')
        doc.add_paragraph('Текст лабораторного отчёта с формулой.')
        doc.save(path)
        return path

    def test_document_form_forwards_advanced_cli_options(self):
        page = self.window.documents
        page.source.editor.setText(str(self.source(self.folder / 'Работа с пробелом.docx')))
        page.output.editor.setText(str(self.folder / 'Результат.docx'))
        page.report.editor.setText(str(self.folder / 'Отчёт.txt'))
        for control, value in (
            (page.work_type, 'kp'), (page.title_template, 'kp'), (page.project_frame, 'uploaded'),
            (page.bib_reorder, 'chrono'),
        ):
            control.setCurrentIndex(control.findData(value))
        for field in (page.title_info, page.project_info, page.figure_layout):
            field.editor.setText(str(self.folder / 'Данные.json'))
        page.update_word.setChecked(True)
        page.auto_layout.setChecked(False)
        for checkbox in page.flags.values():
            checkbox.setChecked(True)
        args = main.create_parser().parse_args(page.arguments())
        self.assertEqual((args.type, args.replace_title, args.project_frame, args.bib_reorder),
                         ('kp', 'kp', 'uploaded', 'chrono'))
        self.assertTrue(args.title_info and args.project_info and args.figure_layout and args.report_file)
        self.assertTrue(args.shrink_tables and args.keep_table_header_bold and args.complex_tables and
                        args.fit_title and args.renumber_appendices and args.inline_figures)
        self.assertFalse(args.auto_layout or args.no_word_update)

    def test_format_from_window_displays_saved_report_and_exports_figure_plan(self):
        page = self.window.documents
        source = self.source(self.folder / 'Лабораторная работа.docx')
        report = self.folder / 'Проверка.txt'
        page.source.editor.setText(str(source))
        page.report.editor.setText(str(report))
        page.update_word.setChecked(False)
        page.run_button.click()
        self.run_to_completion()
        outputs = self.window.results.outputs
        self.assertEqual(Path(outputs['report']), report)
        self.assertTrue(Path(outputs['output']).is_file())
        self.assertTrue(self.window.results.tabs.isTabEnabled(1))
        self.assertIn('ОТЧЕТ', self.window.results.report.toPlainText())
        plan = self.folder / 'Список рисунков.json'
        with patch('PySide6.QtWidgets.QFileDialog.getSaveFileName', return_value=(str(plan), '')):
            page.export_plan.click()
        self.run_to_completion()
        self.assertEqual(self.window.results.outputs['output'], str(plan))
        self.assertIn('groups', json.loads(plan.read_text(encoding='utf-8')))

    def test_batch_shows_summary_even_if_one_document_fails(self):
        page = self.window.documents
        incoming = self.folder / 'Исходники'
        incoming.mkdir()
        self.source(incoming / 'Исправная.docx')
        (incoming / 'Повреждённая.docx').write_bytes(b'not a DOCX')
        output = self.folder / 'Готовые'
        page.folder_mode.click()
        page.source.editor.setText(str(incoming))
        page.output.editor.setText(str(output))
        page.update_word.setChecked(False)
        page.run_button.click()
        self.run_to_completion()
        self.assertTrue((output / 'Исправная_СТО.docx').is_file())
        self.assertEqual(Path(self.window.results.outputs['report']).parent, output)
        self.assertIn('Успешно обработано: 1 из 2', self.window.results.report.toPlainText())
        self.assertEqual(self.window.results.status.objectName(), 'error')

    def test_bibliography_forms_import_and_export_both_formats(self):
        from sto.bib_input import FORMATTERS
        from sto.gui.bibliography import SourceDialog

        bibliography = self.window.bibliography
        dialog = SourceDialog(bibliography)
        for kind in FORMATTERS:
            dialog.kind.setCurrentIndex(dialog.kind.findData(kind))
            self.assertTrue(dialog.fields)
        dialog.kind.setCurrentIndex(dialog.kind.findData('book'))
        dialog.fields['title'].setText('Теория алгоритмов')
        dialog.fields['authors'].setPlainText('Иванов И. И.')
        dialog.fields['year'].setText('2026')
        dialog.accept()
        self.assertIn('Теория алгоритмов', dialog.entry)

        sources = self.folder / 'Источники.json'
        sources.write_text(json.dumps([dialog.source], ensure_ascii=False), encoding='utf-8')
        with patch('PySide6.QtWidgets.QFileDialog.getOpenFileName', return_value=(str(sources), '')):
            bibliography.import_file()
        self.assertEqual(bibliography.sources.count(), 1)
        self.assertTrue(bibliography.has_unsaved_entries())
        for suffix, button in (('.docx', bibliography.docx_button), ('.txt', bibliography.txt_button)):
            output = self.folder / ('Библиография' + suffix)
            with patch('PySide6.QtWidgets.QFileDialog.getSaveFileName', return_value=(str(output), '')):
                button.click()
            self.run_to_completion()
            self.assertTrue(output.is_file())
            self.assertEqual(self.window.results.outputs['output'], str(output))
            self.assertFalse(bibliography.has_unsaved_entries())

    def test_bibliography_json_round_trip_preserves_author_names_and_field_types(self):
        from sto.bib_input import load_sources
        from sto.gui.bibliography import SourceDialog

        bibliography = self.window.bibliography
        book = {
            'type': 'book', 'title': 'Информационные системы', 'year': 2025, 'pages': 240,
            'authors': ['Иванов, И. И.', 'Петров, П. П.'],
        }
        raw = 'Готовая библиографическая запись.'
        source = self.folder / 'Источники.json'
        source.write_text(json.dumps([book, raw], ensure_ascii=False), encoding='utf-8-sig')
        with patch('PySide6.QtWidgets.QFileDialog.getOpenFileName', return_value=(str(source), '')):
            bibliography.import_file()

        def edit(dialog):
            self.assertEqual(dialog.fields['authors'].toPlainText(), '\n'.join(book['authors']))
            dialog.fields['city'].setText('Красноярск')
            dialog.accept()
            return dialog.result()

        with patch.object(SourceDialog, 'exec', edit):
            bibliography.edit()
        bibliography.move(1)
        bibliography.order.setCurrentIndex(bibliography.order.findData('chrono'))
        output = self.folder / 'Список.json'
        with patch('PySide6.QtWidgets.QFileDialog.getSaveFileName', return_value=(str(output), '')):
            bibliography.json_button.click()
        self.run_to_completion()
        self.assertEqual(json.loads(output.read_text(encoding='utf-8')), [raw, dict(book, city='Красноярск')])
        self.assertEqual(load_sources(output), bibliography.entries())
        self.assertFalse(bibliography.has_unsaved_entries())

    def test_project_editor_saves_existing_and_new_details_and_applies_to_docx(self):
        from sto.gui.json_editor import RecordEditor
        from sto.project_layout import INFO_FIELDS, load_project_info

        page = self.window.documents
        page.work_type.setCurrentIndex(page.work_type.findData('kp'))
        page.project_standard.setCurrentIndex(page.project_standard.findData('spds'))
        page.update_word.setChecked(False)
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Основная часть проекта.')
        source = self.folder / 'Проект.docx'
        doc.save(source)
        page.source.editor.setText(str(source))

        original = self.folder / 'Образец.json.example'
        original.write_text('{"author": "Иванов И. И."}', encoding='utf-8-sig')
        page.project_info.editor.setText(str(original))
        target = self.folder / 'Реквизиты.json'

        def fill(dialog):
            self.assertEqual(set(dialog.fields), set(INFO_FIELDS))
            self.assertEqual(dialog.fields['author'].text(), 'Иванов И. И.')
            dialog.fields['designation'].setText('КП-005 ПЗ')
            dialog.fields['stage'].setText('У')
            dialog.save()
            return dialog.result()

        with patch.object(RecordEditor, 'exec', fill), patch(
                'PySide6.QtWidgets.QFileDialog.getSaveFileName', return_value=(str(target), '')):
            page.project_info.layout().itemAt(2).widget().click()
        self.assertEqual(Path(page.project_info.path()), target)
        self.assertEqual(load_project_info(target), {'author': 'Иванов И. И.', 'designation': 'КП-005 ПЗ', 'stage': 'У'})
        self.assertEqual(load_project_info(original), {'author': 'Иванов И. И.'})
        page.run_button.click()
        self.run_to_completion()
        output = Document(self.window.results.outputs['output'])
        footer = output.sections[0].first_page_footer._element
        self.assertIn('КП-005 ПЗ', [node.text for node in footer.iter(qn('w:t'))])

    def test_figure_plan_editor_reorders_images_and_applies_captions(self):
        from sto.figure_layout import load_figure_layout
        from sto.gui.figure_editor import FigureLayoutEditor
        from tests.test_figure_layout import document, picture

        page = self.window.documents
        doc, _ = document(floating=True)
        picture(doc.add_paragraph('Дополнительный снимок.'))
        source = self.folder / 'Рисунки.docx'
        doc.save(source)
        original = source.read_bytes()
        page.source.editor.setText(str(source))
        page.update_word.setChecked(False)
        target = self.folder / 'Рисунки.json'

        def edit(dialog):
            dialog.mode.setCurrentIndex(dialog.mode.findData('separate'))
            dialog.placement.setCurrentIndex(dialog.placement.findData('before_text'))
            dialog.custom_captions.setChecked(True)
            dialog.images.item(0, 1).setText('Первый снимок')
            dialog.images.item(1, 1).setText('Второй снимок')
            dialog.move_image(1)
            dialog.group_list.setCurrentRow(1)
            dialog.custom_captions.setChecked(True)
            dialog.shared_caption.setText('Третий снимок')
            dialog.group_list.setCurrentRow(0)
            dialog.save()
            return dialog.result()

        with patch.object(FigureLayoutEditor, 'exec', edit), patch(
                'PySide6.QtWidgets.QFileDialog.getSaveFileName', return_value=(str(target), '')):
            page.figure_action.click()
        self.assertEqual(Path(page.figure_layout.path()), target)
        self.assertEqual(source.read_bytes(), original)
        groups = load_figure_layout(target)['groups']
        self.assertEqual(groups[0], dict(images=['2', '1'], mode='separate', placement='before_text',
                                        captions=['Второй снимок', 'Первый снимок']))
        self.assertEqual(groups[1]['captions'], ['Третий снимок'])
        with_plan = FigureLayoutEditor(page, source)
        with_plan.load_file(str(target))
        self.assertEqual(with_plan.collect()['groups'], groups)
        wrong = self.folder / 'Чужой план.json'
        wrong.write_text('{"groups": [{"images": ["999"]}]}', encoding='utf-8')
        with_plan.load_file(str(wrong))
        self.assertIn('не совпадают', with_plan.message.text())
        self.assertEqual(with_plan.collect()['groups'], groups)

        page.run_button.click()
        self.run_to_completion()
        output = Document(self.window.results.outputs['output'])
        self.assertEqual(output._element.xpath('.//wp:inline/wp:docPr/@id'), ['2', '1', '3'])
        self.assertTrue(any('Второй снимок' in p.text for p in output.paragraphs))
        self.assertTrue(any('Третий снимок' in p.text for p in output.paragraphs))
        self.assertEqual(source.read_bytes(), original)

    def test_title_json_and_theme_persistence(self):
        from PySide6.QtGui import QPalette
        from sto.gui.json_editor import RecordEditor
        from sto.gui.window import MainWindow
        from sto.title_info import COMMON_FIELDS, ROLE_FIELDS, load_title_info

        self.window.theme.setCurrentIndex(self.window.theme.findData('light'))
        light = self.app.palette().color(QPalette.ColorRole.Window).name()
        self.window.theme.setCurrentIndex(self.window.theme.findData('dark'))
        self.assertNotEqual(light, self.app.palette().color(QPalette.ColorRole.Window).name())
        second = MainWindow(self.app)
        self.assertEqual(second.theme.currentData(), 'dark')
        second.close()
        second.deleteLater()

        titles = self.window.titles
        titles.template.setCurrentIndex(titles.template.findData('lab'))
        info = self.folder / 'Титул.json'

        def fill(dialog):
            expected = COMMON_FIELDS | {f'{group}.{key}' for group, values in ROLE_FIELDS.items() for key in values}
            self.assertEqual(set(dialog.fields), expected)
            dialog.fields['topic'].setText('Тестовая тема')
            dialog.fields['student.name'].setText('Иванов И. И.')
            dialog.fields['student.record_book'].setText('000042')
            dialog.fields['year'].setText('26')
            dialog.save()
            self.assertIn('четырёхзначный', dialog.message.text())
            self.assertFalse(info.exists())
            dialog.fields['year'].setText('2026')
            dialog.save()
            return dialog.result()

        with patch.object(RecordEditor, 'exec', fill), patch(
                'PySide6.QtWidgets.QFileDialog.getSaveFileName', return_value=(str(info), '')):
            titles.info.layout().itemAt(2).widget().click()
        self.assertEqual(Path(titles.info.path()), info)
        self.assertEqual(load_title_info(info)['student'], {'name': 'Иванов И. И.', 'record_book': '000042'})
        output = self.folder / 'Титульный лист.docx'
        with patch('PySide6.QtWidgets.QFileDialog.getSaveFileName', return_value=(str(output), '')):
            titles.export()
        self.run_to_completion()
        self.assertEqual(self.window.results.outputs['output'], str(output))
        self.assertIn('Тестовая тема', [p.text for p in Document(output).paragraphs])
