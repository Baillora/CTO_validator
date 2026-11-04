"""Реквизиты JSON через CLI, пакетный режим и полный проход оформления."""
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from sto.formatter import process_docx_document
from sto.templates_generator import TITLE_DEFINITIONS, build_title_page_doc
from sto.validator import NormocontrolReport


ROOT = Path(__file__).resolve().parents[1]


class TitleInfoIntegrationTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        self.info = dict(unit='Институт прикладных исследований', department='Кафедра систем',
                         topic='Анализ учебной системы', work_number=7, year=2027,
                         student=dict(name='Павлова А.А.', group='ТЕСТ-01', record_book='000123'),
                         teacher=dict(name='Орлов Б.Б.'))
        self.json_file = self.folder / 'title.json'
        self.json_file.write_text(json.dumps(self.info, ensure_ascii=False), encoding='utf-8-sig')

    def source(self, filename='source.docx', bookmark=False):
        doc = Document()
        for text in ('МИНИСТЕРСТВО', 'УНИВЕРСИТЕТ', 'Работу выполнил: Соколов В.В.',
                     'Работу проверил: Громов Г.Г.', 'Красноярск 2019', 'ВВЕДЕНИЕ',
                     'Основной текст работы сохраняется.'):
            paragraph = doc.add_paragraph(text)
        if bookmark:
            start, end = OxmlElement('w:bookmarkStart'), OxmlElement('w:bookmarkEnd')
            start.set(qn('w:id'), '1')
            start.set(qn('w:name'), 'body_reference')
            end.set(qn('w:id'), '1')
            paragraph._p.insert(0, start)
            paragraph._p.append(end)
        result = self.folder / filename
        doc.save(result)
        return result

    def run_cli(self, *args):
        environment = dict(os.environ, PYTHONUTF8='1', PYTHONIOENCODING='utf-8')
        return subprocess.run([sys.executable, str(ROOT / 'main.py'), *map(str, args)],
                              cwd=self.folder, env=environment, capture_output=True,
                              text=True, encoding='utf-8', timeout=60)

    def text(self, path):
        return ' '.join(Document(path)._element.xpath('.//w:body//w:t/text()'))

    def test_cli_single_file_fills_json_and_preserves_original(self):
        source = self.source()
        original = source.read_bytes()
        result = self.run_cli(source, '--type', 'lab', '--replace-title', 'lab',
                              '--title-info', self.json_file, '--no-word-update')
        self.assertEqual(result.returncode, 0, result.stderr + result.stdout)
        output = source.with_name('source_СТО.docx')
        text = self.text(output)
        for value in ('Павлова А.А.', 'ТЕСТ-01', '000123', 'Институт прикладных исследований',
                      'Кафедра систем', 'Орлов Б.Б.', 'Красноярск 2027',
                      'Основной текст работы сохраняется.'):
            self.assertIn(value, text)
        self.assertNotIn('Соколов В.В.', text)
        self.assertNotIn('Красноярск 2019', text)
        self.assertEqual(source.read_bytes(), original)

    def test_cli_folder_applies_one_json_to_each_document(self):
        incoming = self.folder / 'incoming'
        incoming.mkdir()
        output = self.folder / 'results'
        self.source('incoming/one.docx')
        self.source('incoming/two.docx')
        result = self.run_cli(incoming, output, '--batch', '--type', 'lab',
                              '--replace-title', 'lab', '--title-info', self.json_file,
                              '--no-word-update')
        self.assertEqual(result.returncode, 0, result.stderr + result.stdout)
        for name in ('one_СТО.docx', 'two_СТО.docx'):
            self.assertIn('Павлова А.А.', self.text(output / name))
        summary = output / 'batch_summary_СТО_report.txt'
        self.assertIn('Успешно обработано: 2 из 2', summary.read_text(encoding='utf-8'))

    def test_invalid_json_and_missing_replace_title_fail_before_writing(self):
        source = self.source()
        original = source.read_bytes()
        for content, flags in (('{broken', ['--replace-title', 'lab']),
                               ('{"student":{"nmae":"Опечатка"}}', ['--replace-title', 'lab']),
                               ('{}', [])):
            with self.subTest(content=content, flags=flags):
                self.json_file.write_text(content, encoding='utf-8')
                result = self.run_cli(source, '--type', 'lab', '--title-info', self.json_file,
                                      '--no-word-update', *flags)
                self.assertEqual(result.returncode, 2, result.stderr + result.stdout)
                self.assertFalse(source.with_name('source_СТО.docx').exists())
                self.assertEqual(source.read_bytes(), original)

    def test_permission_retry_keeps_title_values(self):
        import main as cli
        report = NormocontrolReport(work_type='lab')
        with patch.object(cli, 'process_docx_document', side_effect=[PermissionError(), report]) as process:
            result = cli.process_single_file('source.docx', str(self.folder / 'out.docx'),
                                             str(self.folder / 'report.txt'), work_type='lab',
                                             replace_title='lab', title_info=self.info,
                                             update_word=False)
        self.assertTrue(result['success'], result)
        self.assertEqual(len(process.call_args_list), 2)
        self.assertTrue(result['output_path'].endswith('_new.docx'))
        for call in process.call_args_list:
            self.assertEqual(call.kwargs['title_info'], self.info)
            self.assertEqual(call.kwargs['replace_title'], 'lab')

    def test_standalone_generated_title_is_filled_without_creating_a_body(self):
        for kind, definition in TITLE_DEFINITIONS.items():
            with self.subTest(work_type=kind):
                source, output = self.folder / 'blank.docx', self.folder / 'filled.docx'
                build_title_page_doc(kind, definition).save(source)
                report = process_docx_document(str(source), str(output), work_type=kind,
                                               replace_title=kind, title_info=self.info, update_word=False)
                doc = Document(output)
                self.assertIn('Павлова', self.text(output))
                self.assertIn('А.А.', self.text(output))
                self.assertFalse(any(p.text == 'ВВЕДЕНИЕ' for p in doc.paragraphs))
                self.assertFalse(any(p.paragraph_format.page_break_before for p in doc.paragraphs))
                self.assertEqual(sum(p.text.startswith('МИНИСТЕРСТВО') for p in doc.paragraphs), 1)
                self.assertEqual(report.stats['tables_count'], 0)

    def test_repeated_replacement_preserves_body_bookmark_and_one_consultant_note(self):
        source = self.source(bookmark=True)
        for name in ('first.docx', 'second.docx'):
            target = self.folder / name
            process_docx_document(str(source), str(target), work_type='bachelor',
                                  replace_title='bachelor', title_info=dict(
                                      topic=self.info['topic'], student=self.info['student'], year=2027),
                                  update_word=False)
            doc = Document(target)
            starts = doc._element.xpath('.//w:body//w:bookmarkStart')
            ids = [node.get(qn('w:id')) for node in starts]
            self.assertEqual(len(ids), len(set(ids)))
            body = [node for node in starts if node.get(qn('w:name')) == 'body_reference']
            self.assertEqual(len(body), 1)
            self.assertEqual(body[0].get(qn('w:id')), '1')
            self.assertIn('Основной текст работы сохраняется.',
                          ''.join(body[0].getparent().xpath('.//w:t/text()')))
            self.assertEqual(sum('Указываются названия разделов' in p.text for p in doc.paragraphs), 1)
            self.assertEqual(sum(p.text == 'Красноярск 2027' for p in doc.paragraphs), 1)
            self.assertTrue(next(p for p in doc.paragraphs if p.text == 'ВВЕДЕНИЕ').paragraph_format.page_break_before)
            source = target

    def test_unknown_title_boundary_with_json_raises_without_overwriting_target(self):
        source, target = self.folder / 'unknown.docx', self.folder / 'untouched.docx'
        doc = Document()
        doc.add_paragraph('Обычный текст без границы титульного листа.')
        doc.save(source)
        target.write_bytes(b'KEEP')
        with self.assertRaisesRegex(ValueError, 'границу титула'):
            process_docx_document(str(source), str(target), work_type='lab',
                                  replace_title='lab', title_info=self.info, update_word=False)
        self.assertEqual(target.read_bytes(), b'KEEP')


if __name__ == '__main__':
    unittest.main()
