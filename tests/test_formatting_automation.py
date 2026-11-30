"""Оформление через CLI: приложения, явный порядок рисунков и параметры Word."""
from contextlib import redirect_stdout
from io import BytesIO, StringIO
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import MagicMock, Mock, patch
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from sto.formatter import process_docx_document, update_document_via_word_com
from sto.validator import NormocontrolReport
from tests.test_object_preservation_regressions import PIXEL


ROOT = Path(__file__).resolve().parents[1]


class FormattingAutomationTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)

    def cli(self, *arguments):
        environment = dict(os.environ, PYTHONUTF8='1', PYTHONIOENCODING='utf-8')
        return subprocess.run([sys.executable, str(ROOT / 'main.py'), *map(str, arguments)],
                              cwd=self.folder, env=environment, capture_output=True,
                              text=True, encoding='utf-8', timeout=60)

    def source(self, name='source.docx'):
        path = self.folder / name
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Основной текст документа.')
        doc.save(path)
        return path

    def test_permission_retry_forwards_all_requested_formatting(self):
        import main as cli

        report = NormocontrolReport(work_type='lab')
        plan = {'groups': []}
        with patch.object(cli, 'process_docx_document', side_effect=[PermissionError(), report]) as process:
            result = cli.process_single_file('source.docx', str(self.folder / 'out.docx'),
                                             str(self.folder / 'report.txt'), complex_tables=True,
                                             fit_title=True, renumber_appendices=True, figure_layout=plan,
                                             auto_layout=False)
        self.assertTrue(result['success'], result)
        self.assertTrue(result['output_path'].endswith('_new.docx'))
        self.assertEqual(len(process.call_args_list), 2)
        for call in process.call_args_list:
            self.assertTrue(call.kwargs['complex_tables'])
            self.assertTrue(call.kwargs['fit_title'])
            self.assertTrue(call.kwargs['renumber_appendices'])
            self.assertIs(call.kwargs['figure_layout'], plan)
            self.assertFalse(call.kwargs['auto_layout'])

    def test_batch_forwards_requested_word_and_appendix_formatting_to_every_document(self):
        import main as cli

        incoming = self.folder / 'incoming'
        incoming.mkdir()
        sources = [self.source('incoming/' + name) for name in ('one.docx', 'two.docx')]

        def complete(input_path, *args, **kwargs):
            return dict(input_path=input_path, success=True, errors_count=0, warnings_count=0)

        with patch.object(cli, 'process_single_file', side_effect=complete) as process, redirect_stdout(StringIO()):
            cli.process_batch(str(incoming), complex_tables=True, fit_title=True,
                              renumber_appendices=True, auto_layout=False)
        self.assertEqual({Path(call.args[0]) for call in process.call_args_list}, set(sources))
        for call in process.call_args_list:
            self.assertTrue(call.kwargs['complex_tables'])
            self.assertTrue(call.kwargs['fit_title'])
            self.assertTrue(call.kwargs['renumber_appendices'])
            self.assertFalse(call.kwargs['auto_layout'])
        self.assertIn('Успешно обработано: 2 из 2',
                      (incoming / 'batch_summary_СТО_report.txt').read_text(encoding='utf-8'))

    def test_word_flags_are_passed_to_the_actual_word_adapter_only_when_requested(self):
        for enabled in (False, True):
            with self.subTest(enabled=enabled):
                doc = MagicMock()
                doc.Tables.Count = doc.Sections.Count = doc.Paragraphs.Count = 0
                application = SimpleNamespace(Documents=SimpleNamespace(Open=Mock(return_value=doc)),
                                              Version='16.0', Quit=Mock())
                client = SimpleNamespace(DispatchEx=Mock(return_value=application))
                fit = Mock()
                modules = {'win32com': SimpleNamespace(client=client), 'win32com.client': client,
                           'pythoncom': SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock()),
                           'sto.title_fit': SimpleNamespace(fit_title_via_word=fit)}
                with patch('platform.system', return_value='Windows'), patch.dict(sys.modules, modules), \
                        patch('sto.word_layout.paginate_tables', return_value=[]) as paginate:
                    self.assertTrue(update_document_via_word_com('file.docx', complex_tables=enabled,
                                                                 fit_title=enabled))
                if enabled:
                    fit.assert_called_once_with(doc, None)
                    paginate.assert_called_once_with(doc, complex_tables=True)
                else:
                    fit.assert_not_called()
                    paginate.assert_called_once_with(doc)
                doc.Save.assert_called_once()
                doc.Close.assert_called_once_with(SaveChanges=0)

    def test_unavailable_word_does_not_claim_title_fit_or_complex_pagination(self):
        source, output = self.source(), self.folder / 'output.docx'
        with patch('sto.formatter.update_document_via_word_com', return_value=False):
            report = process_docx_document(str(source), str(output), fit_title=True,
                                           complex_tables=True, update_word=True)
        self.assertTrue(output.exists())
        self.assertFalse(report.stats['layout_checked'])
        diagnostics = [(key, check) for key, check in report.checks.items()
                       if 'Подгонка титула' in key or 'Сложные таблицы' in key]
        self.assertTrue(diagnostics, report.checks)
        self.assertTrue(all(check['status'] == 'not_checked' for _, check in diagnostics))
        self.assertIn('оформление через Word не выполнено', ' '.join(report.warnings))

    def test_word_only_flags_reject_no_word_cli_before_writing(self):
        source = self.source()
        original = source.read_bytes()
        for flag in ('--fit-title', '--complex-tables'):
            with self.subTest(flag=flag):
                output = self.folder / (flag[2:] + '.docx')
                result = self.cli(source, output, flag, '--no-word-update')
                self.assertEqual(result.returncode, 2, result.stdout + result.stderr)
                self.assertFalse(output.exists())
        self.assertEqual(source.read_bytes(), original)

    def test_cli_appendix_renumber_updates_split_run_and_hyperlink_references(self):
        source, output = self.folder / 'appendices.docx', self.folder / 'result.docx'
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        split = doc.add_paragraph('Сведения приведены в приложении ')
        split.add_run('Б')
        split.add_run(' и на рисунке Б.1.')
        link = doc.add_paragraph('Подробности — ')
        hyperlink, run, value = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        hyperlink.set(qn('w:anchor'), 'appendix_detail')
        value.text = 'в приложении Г'
        run.append(value)
        hyperlink.append(run)
        link._p.append(hyperlink)
        doc.add_paragraph('ПРИЛОЖЕНИЕ Б')
        doc.add_paragraph('Исходные данные')
        doc.add_paragraph('Б.1 Структура данных')
        doc.add_paragraph('Рисунок Б.1 – Структура')
        doc.add_paragraph('ПРИЛОЖЕНИЕ Г')
        doc.add_paragraph('Результаты проверки')
        body = doc.add_paragraph('Данные результатов сохраняются.')
        start, end = OxmlElement('w:bookmarkStart'), OxmlElement('w:bookmarkEnd')
        start.set(qn('w:id'), '71')
        start.set(qn('w:name'), 'appendix_detail')
        end.set(qn('w:id'), '71')
        body._p.insert(0, start)
        body._p.append(end)
        doc.save(source)
        original = source.read_bytes()
        result = self.cli(source, output, '--renumber-appendices', '--no-word-update')
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        actual = Document(output)
        content = ' '.join(' '.join(actual._element.xpath('.//w:body//w:t/text()')).split())
        self.assertIn('ПРИЛОЖЕНИЕ А', content)
        self.assertIn('ПРИЛОЖЕНИЕ Б', content)
        self.assertNotIn('ПРИЛОЖЕНИЕ Г', content)
        self.assertIn('на рисунке А.1', content)
        self.assertIn('Рисунок А.1', content)
        self.assertIn('Данные результатов сохраняются.', content)
        references = actual._element.xpath('.//w:hyperlink[@w:anchor="appendix_detail"]//w:t/text()')
        self.assertEqual(''.join(references).replace('\xa0', ' '), 'в приложении Б')
        self.assertEqual(actual._element.xpath('.//w:bookmarkStart[@w:name="appendix_detail"]/@w:id'), ['71'])
        self.assertEqual(source.read_bytes(), original)

    def pictures(self):
        source = self.folder / 'pictures.docx'
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        paragraph = doc.add_paragraph('Поясняющий текст остаётся на месте.')
        for title in ('Первый исходный рисунок', 'Второй исходный рисунок'):
            inline = paragraph.add_run().add_picture(BytesIO(PIXEL), width=Mm(20))._inline
            inline.docPr.set('descr', title)
        doc.save(source)
        return source

    def media(self, path):
        with ZipFile(path) as archive:
            return {name: archive.read(name) for name in archive.namelist() if name.startswith('word/media/')}

    def test_cli_exports_then_applies_explicit_picture_order_and_user_titles(self):
        source = self.pictures()
        plan_path, output = self.folder / 'layout.json', self.folder / 'pictures-result.docx'
        original = source.read_bytes()
        result = self.cli(source, '--export-figure-layout', plan_path)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        plan = json.loads(plan_path.read_text(encoding='utf-8'))
        group = next(group for group in plan['groups'] if len(group['images']) == 2)
        order = list(reversed(group['images']))
        group.update(images=order, mode='separate', captions=['Просмотр записей', 'Добавление записи'])
        plan_path.write_text(json.dumps(plan, ensure_ascii=False), encoding='utf-8-sig')
        result = self.cli(source, output, '--figure-layout', plan_path, '--no-word-update')
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        actual = Document(output)
        self.assertEqual(actual._element.xpath('.//w:body//wp:docPr/@id'), order)
        content = ' '.join(' '.join(actual._element.xpath('.//w:body//w:t/text()')).split())
        for value in ('Просмотр записей', 'Добавление записи', 'Поясняющий текст остаётся на месте.'):
            self.assertIn(value, content)
        self.assertEqual(self.media(source), self.media(output))
        self.assertEqual(source.read_bytes(), original)

    def test_unknown_picture_id_cannot_overwrite_an_existing_result(self):
        source = self.pictures()
        original = source.read_bytes()
        plan = self.folder / 'unknown.json'
        plan.write_text(json.dumps({'version': 1, 'groups': [{'images': ['999999'], 'mode': 'separate',
                                               'captions': ['Заданное пользователем название']}]}), encoding='utf-8')
        output = self.folder / 'untouched.docx'
        output.write_bytes(b'KEEP EXISTING RESULT')
        result = self.cli(source, output, '--figure-layout', plan, '--no-word-update')
        self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn('999999', result.stdout + result.stderr)
        self.assertEqual(output.read_bytes(), b'KEEP EXISTING RESULT')
        self.assertEqual(source.read_bytes(), original)

    def test_export_plan_refuses_conflicting_mutations_and_source_destination(self):
        source = self.pictures()
        original = source.read_bytes()
        unrelated = self.source('unrelated.docx')
        unrelated_bytes = unrelated.read_bytes()
        for arguments in (('--export-figure-layout', source),
                          ('--export-figure-layout', unrelated),
                          ('--export-figure-layout', self.folder / 'conflict.json', '--renumber-appendices')):
            with self.subTest(arguments=arguments):
                result = self.cli(source, *arguments)
                self.assertEqual(result.returncode, 2, result.stdout + result.stderr)
                self.assertEqual(source.read_bytes(), original)
                self.assertEqual(unrelated.read_bytes(), unrelated_bytes)
        self.assertFalse((self.folder / 'conflict.json').exists())
        broken = self.folder / 'broken.docx'
        broken.write_bytes(b'not a DOCX archive')
        plan = self.folder / 'broken-plan.json'
        result = self.cli(broken, '--export-figure-layout', plan)
        self.assertEqual(result.returncode, 2)
        self.assertNotIn('Traceback', result.stderr)
        self.assertFalse(plan.exists())
        self.assertEqual(broken.read_bytes(), b'not a DOCX archive')


if __name__ == '__main__':
    unittest.main()
