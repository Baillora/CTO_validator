"""Образец рамки: перенос полей и реквизитов без исходных персональных данных."""
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile
import unittest
from types import SimpleNamespace
from unittest.mock import Mock

from docx import Document
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.oxml.ns import qn
from docx.shared import Mm

from sto.formatter import process_docx_document
from sto.project_frame import TEMPLATE_PATH
from sto.word_layout import update_word_fields


class ProjectFrameTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.info = dict(designation='КП-001 ПЗ', title='Разработка системы', author='Иванов И.И.',
                         supervisor='Петров П.П.', norm_control='Сидоров С.С.', group='ИВТ-01')

    def doc(self):
        doc = Document()
        doc.add_paragraph('Титульный лист')
        doc.add_paragraph('Красноярск 2026')
        doc.add_page_break()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Основной текст проекта.')
        return doc

    def format(self, doc, name='out', **kwargs):
        source, output = self.root / (name + '-in.docx'), self.root / (name + '.docx')
        doc.save(source)
        report = process_docx_document(str(source), str(output), work_type='kp', update_word=False,
                                       project_frame='uploaded', project_info=self.info, **kwargs)
        return Document(output), report

    def test_asset_contains_only_neutral_values_and_known_fields(self):
        doc = Document(TEMPLATE_PATH)
        allowed = {'Изм', '.', 'Лист', '№', 'докум', 'Подпись', 'Дата', '1', 'Студент',
                   'Руководит', 'Н. контр.', 'Лит', 'Листов'}
        allowed.update('{{' + key + '}}' for key in self.info)
        for header in (doc.sections[0].header, doc.sections[0].first_page_header):
            values = {node.text.strip() for node in header._element.iter(qn('w:t')) if node.text and node.text.strip()}
            self.assertFalse(values - allowed, values - allowed)
            self.assertTrue(all(node.get(qn('w:instr')) in ('PAGE', 'NUMPAGES') for node in header._element.iter(qn('w:fldSimple'))))
            self.assertFalse(any(key.endswith('}gfxdata') for node in header._element.iter() for key in node.attrib))
        with ZipFile(TEMPLATE_PATH) as archive:
            self.assertFalse(any(name.startswith('customXml/') for name in archive.namelist()))
            self.assertFalse(any(name.endswith('vbaProject.bin') for name in archive.namelist()))

    def test_values_are_substituted_in_choice_and_fallback(self):
        out, report = self.format(self.doc())
        first = out.sections[-1].first_page_header._element
        regular = out.sections[-1].header._element
        first_text = ''.join(first.xpath('.//w:t/text()'))
        for value in self.info.values():
            self.assertIn(value, first_text)
        self.assertNotIn('{{', first_text)
        self.assertIn(self.info['designation'], ''.join(regular.xpath('.//w:t/text()')))
        self.assertFalse(out.sections[0]._sectPr.xpath('./w:headerReference'))
        self.assertTrue(any('пользовательский образец' in msg for msg in report.warnings))

    def test_live_page_fields_exist_on_first_regular_and_even_pages(self):
        doc = self.doc()
        doc.settings.odd_and_even_pages_header_footer = True
        out, _ = self.format(doc)
        section = out.sections[-1]
        for header in (section.header, section.even_page_header):
            self.assertEqual(header._element.xpath('.//w:fldSimple/@w:instr'), ['PAGE', 'PAGE'])
        fields = section.first_page_header._element.xpath('.//w:fldSimple/@w:instr')
        self.assertEqual(fields.count('PAGE'), 2)
        self.assertEqual(fields.count('NUMPAGES'), 2)
        for footer in (section.footer, section.first_page_footer, section.even_page_footer):
            self.assertFalse(footer._element.xpath('.//w:fldSimple | .//w:instrText | .//w:tbl'))

    def test_frame_position_and_extents_are_normalized(self):
        out, _ = self.format(self.doc())
        section = out.sections[-1]
        for header in (section.header, section.first_page_header):
            anchor = header._element.xpath('.//wp:anchor')[0]
            self.assertEqual(anchor.xpath('./wp:positionH/wp:posOffset/text()'), [str(int(Mm(20)))])
            self.assertEqual(anchor.xpath('./wp:positionV/wp:posOffset/text()'), [str(int(Mm(5)))])
            self.assertEqual(anchor.xpath('./wp:extent/@cx'), [str(int(Mm(185)))])
            self.assertEqual(anchor.xpath('./wp:extent/@cy'), [str(int(Mm(287)))])
            self.assertIn('sto-project-frame', header._element.xml)

    def test_repeated_processing_keeps_body_fields_and_frame_count(self):
        out, _ = self.format(self.doc())
        again, _ = self.format(out, 'again')
        self.assertEqual([p.text for p in out.paragraphs], [p.text for p in again.paragraphs])
        self.assertEqual(len(out.sections), len(again.sections))
        for header in ('header', 'first_page_header'):
            old, new = getattr(out.sections[-1], header)._element, getattr(again.sections[-1], header)._element
            self.assertEqual(old.xpath('.//w:fldSimple/@w:instr'), new.xpath('.//w:fldSimple/@w:instr'))
            self.assertEqual(len(old.xpath('.//wp:anchor')), len(new.xpath('.//wp:anchor')))
        ids = []
        for part in again.part.package.parts:
            element = getattr(part, '_element', None)
            if element is not None:
                ids.extend(node.get('id') for node in element.iter(qn('wp:docPr')))
        self.assertEqual(len(ids), len(set(ids)))

    def test_landscape_uses_existing_generated_frame_with_warning(self):
        doc = self.doc()
        section = doc.add_section(WD_SECTION_START.NEW_PAGE)
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = Mm(297), Mm(210)
        doc.add_paragraph('1 Дополнительный раздел')
        out, report = self.format(doc)
        self.assertTrue(out.sections[-1].footer.tables)
        self.assertFalse(out.sections[-1].header._element.xpath('.//wp:anchor'))
        self.assertTrue(any('портретный A4' in msg for msg in report.warnings))

    def test_default_frame_is_unchanged(self):
        doc = self.doc()
        source, output = self.root / 'default-in.docx', self.root / 'default-out.docx'
        doc.save(source)
        process_docx_document(str(source), str(output), work_type='kp', update_word=False)
        result = Document(output)
        self.assertTrue(result.sections[-1].footer.tables)
        self.assertFalse(result.sections[-1].header._element.xpath('.//wp:anchor'))

    def test_api_rejects_uploaded_frame_for_nonproject(self):
        with self.assertRaisesRegex(ValueError, 'только к КП/ДП'):
            process_docx_document('unused.docx', 'unused-out.docx', work_type='kr', project_frame='uploaded')

    def test_cli_accepts_uploaded_only_for_projects(self):
        root = Path(__file__).resolve().parents[1]
        result = subprocess.run([sys.executable, 'main.py', '--type', 'kr', '--project-frame', 'uploaded'], cwd=root,
                                capture_output=True, text=True, encoding='utf-8')
        self.assertEqual(result.returncode, 2)
        self.assertIn('только с --type kp или dp', result.stderr)
        source, output = self.root / 'cli-in.docx', self.root / 'cli-out.docx'
        self.doc().save(source)
        result = subprocess.run([sys.executable, 'main.py', str(source), str(output), '--type', 'kp',
                                 '--project-frame', 'uploaded', '--no-word-update'], cwd=root,
                                capture_output=True, text=True, encoding='utf-8')
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertTrue(Document(output).sections[-1].header._element.xpath('.//wp:anchor'))

    def test_word_updates_header_story_and_grouped_textbox_fields(self):
        main_fields, header_fields, text_fields = Mock(), Mock(), Mock()
        first_story, next_story = Mock(), Mock()
        second = SimpleNamespace(Fields=next_story, NextStoryRange=None)
        first = SimpleNamespace(Fields=first_story, NextStoryRange=second)
        textbox = SimpleNamespace(Type=17, TextFrame=SimpleNamespace(HasText=True,
                                  TextRange=SimpleNamespace(Fields=text_fields)))
        group = SimpleNamespace(Type=6, GroupItems=[SimpleNamespace(Type=9), textbox])
        header = SimpleNamespace(Exists=True, Range=SimpleNamespace(Fields=header_fields), Shapes=[group])
        document = SimpleNamespace(Fields=main_fields, StoryRanges=[first],
                                   Sections=[SimpleNamespace(Headers=[header], Footers=[])])
        update_word_fields(document)
        for fields in (main_fields, header_fields, text_fields, first_story, next_story):
            fields.Update.assert_called_once_with()


if __name__ == '__main__':
    unittest.main()
