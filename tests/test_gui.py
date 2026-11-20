"""Запуск оболочки и обработка настоящих файлов из Qt без дисплея."""
from importlib.util import find_spec
from io import StringIO
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import time
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from docx import Document

import main
from sto import launch


class LaunchTests(unittest.TestCase):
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
            with patch.object(launch, 'has_private_console', return_value=False):
                with self.assertRaises(SystemExit) as exit_status:
                    main.main(['--gui'])
                self.assertEqual(exit_status.exception.code, 0)
                gui.run_gui.assert_called_once()
            cli.assert_not_called()

    def test_desktop_relaunch_uses_independent_onefile_process_without_console(self):
        with patch.object(sys, 'frozen', True, create=True), (
                patch.object(subprocess, 'DETACHED_PROCESS', 8, create=True)), patch.object(subprocess, 'Popen') as popen:
            launch.start_desktop_gui()
        self.assertEqual(popen.call_args.args[0], [sys.executable, '--gui'])
        self.assertEqual(popen.call_args.kwargs['creationflags'], 8)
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
        dialog.fields['authors'].setText('Иванов И. И.')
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

    def test_title_json_and_theme_persistence(self):
        from PySide6.QtGui import QPalette
        from sto.gui.window import MainWindow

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
        info.write_text('{"topic":"Тестовая тема","student":{"name":"Иванов И. И."}}', encoding='utf-8')
        titles.info.editor.setText(str(info))
        output = self.folder / 'Титульный лист.docx'
        with patch('PySide6.QtWidgets.QFileDialog.getSaveFileName', return_value=(str(output), '')):
            titles.export()
        self.run_to_completion()
        self.assertEqual(self.window.results.outputs['output'], str(output))
        self.assertIn('Тестовая тема', [p.text for p in Document(output).paragraphs])
