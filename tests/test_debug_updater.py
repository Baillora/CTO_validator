"""Отладка и обновления: сеть имитируется, таймаут/маршруты проверяются явно."""
import contextlib
import io
import json
from pathlib import Path
from types import SimpleNamespace
import sys
import tempfile
import threading
import unittest
from unittest.mock import Mock, patch
from urllib.error import HTTPError, URLError

from docx import Document

import main
from sto import config as cfg
from sto.colors import debug, debug_exception, strip_ansi
from sto.formatter import update_document_via_word_com
from sto.formatter import merge_split_tables, ensure_captions_for_tables_and_figures
from sto.classifier import analyze_document_zones
from sto.xml_helpers import expand_word_auto_numbered_headings
from sto import updater


class DebugUpdaterTests(unittest.TestCase):
    def setUp(self):
        self.old_debug = cfg.DEBUG_MODE
        self.addCleanup(setattr, cfg, 'DEBUG_MODE', self.old_debug)
        cfg.DEBUG_MODE = False

    def response(self, payload):
        response = Mock(status=200)
        response.read.return_value = json.dumps(payload).encode('utf-8')
        response.__enter__ = Mock(return_value=response)
        response.__exit__ = Mock(return_value=False)
        return response

    def run_main(self, *args):
        output = io.StringIO()
        with patch.object(sys, 'argv', ['sto'] + list(args)), contextlib.redirect_stdout(output):
            main.main()
        return strip_ansi(output.getvalue())

    def test_version_comparison(self):
        self.assertEqual(updater.parse_version_tuple('v1.3.3.2'), (1, 3, 3, 2))
        self.assertEqual(updater.parse_version_tuple('1.3.3'), (1, 3, 3))
        for latest, current, expected in (
            ('1.3.3.1', '1.3.3', True), ('1.3.3', '1.3.3.0', False),
            ('1.3.3.0', '1.3.3', False), ('1.10.0', '1.9.9.9', True),
            ('1.3.3', '1.3.3.2', False), ('v2.0.0', '1.99.99.99', True)
        ):
            with self.subTest(latest=latest, current=current):
                self.assertEqual(updater.is_newer_version(latest, current), expected)
        for value in ('', 'v', '1.2.x', '1.2.3-rc1', None):
            with self.subTest(value=value), self.assertRaises(ValueError):
                updater.parse_version_tuple(value)

    def test_request_headers_timeout_and_release_url(self):
        url = 'https://github.com/Baillora/CTO_validator/releases/tag/v2.0.0'
        with patch.object(updater, 'urlopen', return_value=self.response({'tag_name': 'v2.0.0', 'html_url': url})) as request:
            result = updater.check_for_updates('1.3.3.2')
        self.assertTrue(result.newer)
        self.assertEqual(result.html_url, url)
        req = request.call_args.args[0]
        self.assertEqual(req.full_url, updater.API_URL)
        self.assertEqual(req.get_header('User-agent'), 'CTO-Validator-CLI')
        self.assertEqual(request.call_args.kwargs, {'timeout': updater.TIMEOUT})

    def test_api_failure_falls_back_to_public_release_redirect(self):
        response = self.response({})
        response.geturl.return_value = updater.TAG_URL + 'v2.0.0'
        limited = HTTPError(updater.API_URL, 403, 'Forbidden', {}, None)
        with patch.object(updater, 'urlopen', side_effect=[limited, response]) as request:
            result = updater.check_for_updates('1.8.2')
        self.assertEqual(result, updater.UpdateInfo('v2.0.0', response.geturl.return_value, True))
        self.assertEqual([call.args[0].full_url for call in request.call_args_list],
                         [updater.API_URL, updater.RELEASE_URL])
        response.read.assert_not_called()

    def test_fallback_does_not_use_redirect_outside_the_project(self):
        response = self.response({})
        response.geturl.return_value = 'https://github.com/other/project/releases/tag/v2.0.0'
        with patch.object(updater, 'urlopen', side_effect=[TimeoutError(), response]):
            self.assertIsNone(updater.check_for_updates())

    def test_offline_timeout_http_and_invalid_json_are_not_current_version(self):
        for error in (URLError('offline'), TimeoutError('timeout'),
                      HTTPError(updater.API_URL, 404, 'Not found', {}, None)):
            with self.subTest(error=error), patch.object(updater, 'urlopen', side_effect=error):
                self.assertIsNone(updater.check_for_updates())
        for payload in ({}, [], {'tag_name': 'garbage'}, {'tag_name': None}):
            with self.subTest(payload=payload), patch.object(updater, 'urlopen', return_value=self.response(payload)):
                self.assertIsNone(updater.check_for_updates())
        response = self.response({})
        response.read.return_value = b'not json'
        with patch.object(updater, 'urlopen', return_value=response):
            self.assertIsNone(updater.check_for_updates())

    def test_update_debug_contains_status_versions_time_and_traceback(self):
        cfg.DEBUG_MODE = True
        output = io.StringIO()
        with contextlib.redirect_stdout(output), patch.object(updater, 'urlopen', return_value=self.response({'tag_name': 'v2.0.0'})):
            updater.check_for_updates()
        text = output.getvalue()
        for expected in (updater.API_URL, 'HTTP 200', '(2, 0, 0)', str(updater.parse_version_tuple(cfg.VERSION)), 'время отклика'):
            self.assertIn(expected, text)
        with contextlib.redirect_stdout(output), patch.object(updater, 'urlopen', side_effect=HTTPError(updater.API_URL, 403, 'Forbidden', {}, None)):
            updater.check_for_updates()
        self.assertIn('HTTP 403', output.getvalue())
        self.assertIn('Traceback (most recent call last)', output.getvalue())

    def test_logger_is_silent_by_default_and_prints_full_trace_when_enabled(self):
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            debug('hidden')
            try:
                raise ValueError('test error')
            except ValueError:
                debug_exception()
        self.assertEqual(output.getvalue(), '')
        cfg.DEBUG_MODE = True
        with contextlib.redirect_stdout(output):
            debug('visible')
            try:
                raise ValueError('test error')
            except ValueError:
                debug_exception()
        self.assertIn('\033[2m[DEBUG] visible', output.getvalue())
        self.assertIn('Traceback (most recent call last)', output.getvalue())
        self.assertIn('ValueError: test error', output.getvalue())

    def test_debug_without_input_enters_menu_and_preserves_flag(self):
        for args in ([], ['-d'], ['--debug']):
            with self.subTest(args=args), patch.object(main, 'interactive_main_menu') as menu, patch.object(main, 'print_debug_startup') as startup:
                self.run_main(*args)
                menu.assert_called_once_with()
                self.assertEqual(cfg.DEBUG_MODE, bool(args))
                self.assertEqual(startup.call_count, bool(args))

    def test_debug_single_and_batch_do_not_enter_menu(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / 'input.docx'
            source.touch()
            with patch.object(main, 'interactive_main_menu') as menu, patch.object(main, 'process_single_file', return_value={'success': False, 'exception': 'test'}) as single:
                with self.assertRaises(SystemExit):
                    self.run_main(str(source), '-d')
                self.assertTrue(cfg.DEBUG_MODE)
                single.assert_called_once()
                menu.assert_not_called()
            with patch.object(main, 'interactive_main_menu') as menu, patch.object(main, 'process_batch') as batch:
                self.run_main(folder, '--debug', '--batch')
                self.assertTrue(cfg.DEBUG_MODE)
                batch.assert_called_once()
                menu.assert_not_called()

    def test_bibliography_debug_does_not_enter_main_menu(self):
        with patch.object(main, 'interactive_bibliography_cli') as bibliography, patch.object(main, 'interactive_main_menu') as menu:
            self.run_main('--bib', '-d')
            bibliography.assert_called_once()
            menu.assert_not_called()
            self.assertTrue(cfg.DEBUG_MODE)

    def test_manual_check_reports_failure_current_and_new_without_menu(self):
        cases = ((None, 'Не удалось проверить'),
                 (updater.UpdateInfo('v1.3.3.2', updater.RELEASE_URL, False), 'актуальная версия'),
                 (updater.UpdateInfo('v2.0.0', updater.RELEASE_URL, True), 'Доступна новая версия'))
        for info, expected in cases:
            with self.subTest(info=info), patch.object(main, 'check_for_updates', return_value=info) as check, patch.object(main, 'interactive_main_menu') as menu:
                self.assertIn(expected, self.run_main('--check-update'))
                check.assert_called_once_with()
                menu.assert_not_called()

    def test_background_check_returns_without_waiting_and_notifies_only_new_version(self):
        entered, release = threading.Event(), threading.Event()
        def blocked():
            entered.set()
            release.wait(2)
            return updater.UpdateInfo('v2.0.0', updater.RELEASE_URL, True)
        callback = Mock()
        with patch.object(updater, 'check_for_updates', side_effect=blocked):
            thread = updater.start_update_check(callback)
            try:
                self.assertTrue(thread.daemon)
                self.assertTrue(entered.wait(1))
                self.assertTrue(thread.is_alive())
                callback.assert_not_called()
            finally:
                release.set()
                thread.join(2)
            self.assertFalse(thread.is_alive())
            callback.assert_called_once()
        for result in (None, updater.UpdateInfo(cfg.VERSION, updater.RELEASE_URL, False)):
            callback.reset_mock()
            with patch.object(updater, 'check_for_updates', return_value=result):
                updater.start_update_check(callback).join(2)
            callback.assert_not_called()

    def test_menu_starts_background_check(self):
        with patch.object(main, 'start_update_check') as start, patch('builtins.input', return_value='0'), contextlib.redirect_stdout(io.StringIO()):
            main.interactive_main_menu()
        start.assert_called_once_with(main.print_update_notice)

    def test_word_com_failure_has_traceback(self):
        cfg.DEBUG_MODE = True
        output = io.StringIO()
        # Не запускаем установленный Word: воспроизводим недоступный pywin32.
        with patch('platform.system', return_value='Windows'), patch.dict(sys.modules, {'win32com.client': None}), contextlib.redirect_stdout(output):
            self.assertFalse(update_document_via_word_com('missing.docx'))
        self.assertIn('Traceback (most recent call last)', output.getvalue())

    def test_debug_startup_resolves_word_progid_without_launching_word(self):
        cfg.DEBUG_MODE = True
        pythoncom = SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock())
        pywintypes = SimpleNamespace(IID=Mock(return_value='registered-clsid'))
        output = io.StringIO()
        with patch.object(sys, 'platform', 'win32'), \
                patch.dict(sys.modules, {'pythoncom': pythoncom, 'pywintypes': pywintypes}), \
                contextlib.redirect_stdout(output):
            main.print_debug_startup()
        pywintypes.IID.assert_called_once_with('Word.Application')
        pythoncom.CoInitialize.assert_called_once_with()
        pythoncom.CoUninitialize.assert_called_once_with()
        self.assertIn('COM-сервер зарегистрирован', output.getvalue())
        self.assertNotIn('Traceback', output.getvalue())

    def test_debug_startup_closes_com_and_reports_failed_registration_lookup(self):
        cfg.DEBUG_MODE = True
        pythoncom = SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock())
        pywintypes = SimpleNamespace(IID=Mock(side_effect=RuntimeError('not registered')))
        output = io.StringIO()
        with patch.object(sys, 'platform', 'win32'), \
                patch.dict(sys.modules, {'pythoncom': pythoncom, 'pywintypes': pywintypes}), \
                contextlib.redirect_stdout(output):
            main.print_debug_startup()
        pythoncom.CoUninitialize.assert_called_once_with()
        self.assertIn('не удалось подтвердить регистрацию', output.getvalue())
        self.assertIn('Traceback', output.getvalue())

    def test_document_transformations_emit_diagnostic_events(self):
        cfg.DEBUG_MODE = True
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        heading = doc.add_paragraph('Разработка системы', style='Heading 1')
        num = heading._p.get_or_add_pPr().get_or_add_numPr()
        num.get_or_add_numId().val = 7
        num.get_or_add_ilvl().val = 0
        for value in ('Первое', 'Второе'):
            if value == 'Второе':
                doc.add_paragraph('Продолжение таблицы 1')
            table = doc.add_table(rows=2, cols=1)
            table.cell(0, 0).text = 'Параметр'
            table.cell(1, 0).text = value
            doc.add_paragraph('')
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            expand_word_auto_numbered_headings(doc)
            merge_split_tables(doc)
            ensure_captions_for_tables_and_figures(doc)
            analyze_document_zones(doc)
        text = strip_ansi(output.getvalue())
        for expected in ('Автонумерация заголовка', 'Сшиты таблицы', 'Автоподписи N+1',
                         'Абзац 1: зона=BODY', 'type=STRUCTURAL_HEADING', 'ВВЕДЕНИЕ'):
            self.assertIn(expected, text)
        self.assertEqual(len(doc.tables), 1)



if __name__ == '__main__':
    unittest.main()
