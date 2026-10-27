"""Регрессии аудита СТО: проверяем сохраненный DOCX, а не только настройки."""
import json
import base64
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from sto.formatter import process_docx_document


def equation(paragraph):
    math = OxmlElement('m:oMath')
    run = OxmlElement('m:r')
    text = OxmlElement('m:t')
    text.text = 'x+y'
    run.append(text)
    math.append(run)
    paragraph._p.append(math)


class AuditRegressionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def document(self):
        doc = Document()
        doc.add_paragraph('Титульный лист')
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Обычный текст введения.')
        return doc

    def format(self, doc, work_type='kr', name='result', **kwargs):
        source, target = self.root / (name + '-in.docx'), self.root / (name + '.docx')
        doc.save(source)
        report = process_docx_document(str(source), str(target), work_type=work_type,
                                       update_word=False, **kwargs)
        return Document(target), report

    def test_math_only_table_survives(self):
        doc = self.document()
        equation(doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0])
        out, _ = self.format(doc)
        self.assertEqual(len(out.tables), 1)
        self.assertEqual(out._element.xpath('.//m:t/text()'), ['x+y'])

    def test_image_only_table_survives(self):
        doc = self.document()
        image = self.root / 'pixel.png'
        image.write_bytes(base64.b64decode(
            'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='))
        cell = doc.add_table(rows=1, cols=1).cell(0, 0)
        cell.paragraphs[0].add_run().add_picture(str(image), width=Mm(10))
        out, _ = self.format(doc)
        self.assertEqual(len(out.tables), 1)
        self.assertEqual(len(out.tables[0]._tbl.xpath('.//w:drawing')), 1)

    def test_large_appendix_page_size_survives(self):
        doc = self.document()
        sec = doc.add_section(WD_SECTION_START.NEW_PAGE)
        sec.page_width, sec.page_height = Mm(594), Mm(841)
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Чертеж большого формата')
        out, _ = self.format(doc)
        self.assertAlmostEqual(out.sections[-1].page_width.mm, 594, delta=.1)
        self.assertAlmostEqual(out.sections[-1].page_height.mm, 841, delta=.1)

    def test_header_keeps_math_hyperlink_and_bookmark(self):
        doc = self.document()
        table = doc.add_table(rows=2, cols=1)
        p = table.cell(0, 0).paragraphs[0]
        p.add_run('параметр ')
        equation(p)
        bookmark = OxmlElement('w:bookmarkStart')
        bookmark.set(qn('w:id'), '9')
        bookmark.set(qn('w:name'), 'parameter')
        p._p.append(bookmark)
        link = OxmlElement('w:hyperlink')
        link.set(qn('w:anchor'), 'parameter')
        r, t = OxmlElement('w:r'), OxmlElement('w:t')
        t.text = 'Ссылка.'
        r.append(t)
        link.append(r)
        p._p.append(link)
        table.cell(1, 0).text = 'Значение'
        out, _ = self.format(doc)
        header = out.tables[0].cell(0, 0)._tc
        self.assertEqual(header.xpath('.//m:t/text()'), ['x+y'])
        self.assertEqual(len(header.xpath('.//w:hyperlink')), 1)
        self.assertEqual(len(header.xpath('.//w:bookmarkStart')), 1)
        self.assertEqual(header.xpath('.//w:t/text()'), ['Параметр ', 'Ссылка'])

    def test_heading_three_uses_body_spacing(self):
        doc = self.document()
        doc.add_paragraph('1 Основной раздел')
        doc.add_paragraph('1.1 Подраздел')
        doc.add_paragraph('1.1.1 Проверяемый пункт')
        doc.add_paragraph('Текст пункта.')
        out, _ = self.format(doc)
        p = next(p for p in out.paragraphs if p.text.startswith('1.1.1'))
        self.assertEqual((p.paragraph_format.space_before.pt, p.paragraph_format.space_after.pt), (0, 0))

    def test_section_numbering_and_original_geometry_are_reported(self):
        doc = self.document()
        doc.sections[0].left_margin = Mm(40)
        sec = doc.add_section(WD_SECTION_START.NEW_PAGE)
        sec.right_margin = Mm(30)
        numbering = OxmlElement('w:pgNumType')
        numbering.set(qn('w:start'), '1')
        numbering.set(qn('w:fmt'), 'lowerRoman')
        sec._sectPr.append(numbering)
        doc.add_paragraph('1 Основной раздел')
        out, report = self.format(doc)
        for sec in out.sections:
            self.assertFalse(sec._sectPr.xpath('./w:pgNumType/@w:start'))
            self.assertLess(abs(sec.left_margin.mm - 25), .1)
        self.assertEqual(out.sections[1]._sectPr.xpath('./w:pgNumType/@w:fmt'), ['decimal'])
        fixes = '\n'.join(report.auto_fixed)
        self.assertIn('Секция 1: исходные поля', fixes)
        self.assertIn('Секция 2: исходные поля', fixes)
        self.assertIn('перезапуск', fixes)

    def test_project_forms_do_not_modify_title_footer(self):
        for work_type in ('kp', 'dp'):
            with self.subTest(work_type=work_type):
                out, report = self.format(self.document(), work_type=work_type, name=work_type,
                                           project_info={'designation': 'КП-001 ПЗ', 'title': 'Разработка системы'})
                self.assertEqual(len(out.sections), 2)
                title, body = out.sections
                self.assertFalse(title.first_page_footer._element.xpath('.//w:fldSimple'))
                self.assertFalse(title.footer.tables)
                self.assertTrue(body.different_first_page_header_footer)
                first = body.first_page_footer.tables[0]
                following = body.footer.tables[0]
                self.assertEqual(len(first.rows), 8)
                self.assertEqual(len(following.rows), 3)
                self.assertAlmostEqual(sum(col.width.mm for col in first.columns), 185, delta=.1)
                self.assertIn('КП-001 ПЗ', first._tbl.xml)
                self.assertIn('Разработка системы', first._tbl.xml)
                self.assertEqual(len(first._tbl.xpath('.//w:fldSimple[@w:instr="PAGE"]')), 1)
                self.assertEqual(len(following._tbl.xpath('.//w:fldSimple[@w:instr="PAGE"]')), 1)
                for header in (body.header, body.first_page_header):
                    rect = next(header._element.iter('{urn:schemas-microsoft-com:vml}rect'))
                    css = dict(item.split(':', 1) for item in rect.get('style').split(';'))
                    self.assertAlmostEqual(float(css['width'][:-2]), 185, delta=.1)
                    self.assertAlmostEqual(float(css['height'][:-2]), 287, delta=.1)
                self.assertTrue(any('реквизиты' in w for w in report.warnings))
                again, _ = self.format(out, work_type=work_type, name=work_type + '-again')
                self.assertEqual(len(again.sections), 2)
                self.assertEqual(len(again.sections[1].footer.tables), 1)
                self.assertEqual(again.sections[1].header._element.xml.count('id="sto-project-frame"'), 1)

    def test_cli_project_info(self):
        source, output = self.root / 'in.docx', self.root / 'out.docx'
        self.document().save(source)
        info = self.root / 'info.json'
        info.write_text(json.dumps({'designation': 'ДП-42 ПЗ'}), encoding='utf-8')
        cli = Path(__file__).resolve().parents[1] / 'main.py'
        result = subprocess.run([sys.executable, str(cli), str(source), str(output), '--type', 'dp',
                                 '--project-info', str(info), '--no-word-update'],
                                capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn('ДП-42 ПЗ', Document(output).sections[-1].first_page_footer._element.xml)

    def test_title_in_table_and_manual_page_break(self):
        doc = Document()
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Титульный лист'
        doc.add_page_break()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Текст введения.')
        out, _ = self.format(doc, work_type='kp')
        self.assertEqual(len(out.sections), 2)
        self.assertFalse(out.sections[0].footer.tables)
        self.assertTrue(out.sections[1].first_page_footer.tables)
        self.assertFalse(out._element.xpath('.//w:br[@w:type="page"]'))


if __name__ == '__main__':
    unittest.main()
