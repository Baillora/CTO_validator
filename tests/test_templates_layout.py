"""Геометрия всех генерируемых титулов без зависимости от установленного Word."""
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Mm

from sto import config as cfg
from sto.templates_generator import TITLE_DEFINITIONS, build_title_page_doc, generate_all_title_templates
from sto.title_data import RE_CITY_YEAR
from sto.title_layout import is_title_anchor
from sto.formatter import process_docx_document


class TemplateLayoutTests(unittest.TestCase):
    def test_simple_report_spacing_survives_a_full_formatting_pass(self):
        for kind in ('lab', 'prac', 'control'):
            with self.subTest(kind=kind), tempfile.TemporaryDirectory() as folder:
                source, target = Path(folder) / 'source.docx', Path(folder) / 'result.docx'
                build_title_page_doc(kind, TITLE_DEFINITIONS[kind]).save(source)
                process_docx_document(str(source), str(target), work_type=kind, update_word=False)
                doc = Document(target)
                title = next(p for p in doc.paragraphs if p.text == TITLE_DEFINITIONS[kind]['title'])
                self.assertGreaterEqual(title.paragraph_format.space_before.pt, 36)
                self.assertGreaterEqual(title.paragraph_format.space_after.pt, 28)
                teacher = next(row.cells[0].paragraphs[0] for table in doc.tables for row in table.rows
                               if row.cells[0].text in ('Преподаватель', 'Руководитель'))
                self.assertGreaterEqual(teacher.paragraph_format.space_before.pt, 18)
                self.assertEqual(sum(RE_CITY_YEAR.fullmatch(p.text) is not None for p in doc.paragraphs), 1)
                self.assertFalse(any(p.text.startswith('Таблица ') for p in doc.paragraphs))
                self.assertFalse(doc.tables[0]._tbl.xpath('./w:tblPr/w:tblBorders/w:top[@w:val="single"]'))
                self.assertTrue(all(run.font.size.pt == 14 for run in teacher.runs))

    def test_all_templates_have_explicit_single_spacing_and_three_header_blocks(self):
        for kind, definition in TITLE_DEFINITIONS.items():
            with self.subTest(kind=kind):
                doc = build_title_page_doc(kind, definition)
                self.assertEqual(len(doc.sections), 1)
                self.assertAlmostEqual(doc.sections[0].page_width.mm, 210, delta=0.1)
                self.assertAlmostEqual(doc.sections[0].page_height.mm, 297, delta=0.1)
                headers = doc.paragraphs[:3]
                for p, size, lines, bold in zip(headers, (11, 12, 14), (1, 2, 2), (True, False, True)):
                    self.assertEqual(len(p.text.splitlines()), lines)
                    self.assertTrue(all(run.font.name == cfg.PRIMARY_FONT for run in p.runs))
                    self.assertTrue(all(run.font.size.pt == size for run in p.runs))
                    self.assertTrue(all(bool(run.bold) is bold for run in p.runs))
                for p in doc._element.xpath('./w:body//w:p'):
                    if is_title_anchor(p):
                        continue
                    spacing = p.find('./' + qn('w:pPr') + '/' + qn('w:spacing'))
                    self.assertIsNotNone(spacing)
                    self.assertEqual(spacing.get(qn('w:line')), '240')
                    self.assertEqual(spacing.get(qn('w:lineRule')), 'auto')
                    self.assertIsNotNone(spacing.get(qn('w:before')))
                    self.assertIsNotNone(spacing.get(qn('w:after')))

    def test_signature_grid_and_cells_agree_and_fill_lines_fit_the_available_width(self):
        for kind, definition in TITLE_DEFINITIONS.items():
            with self.subTest(kind=kind):
                doc = build_title_page_doc(kind, definition)
                for table in doc.tables:
                    self.assertFalse(table.autofit)
                    self.assertEqual(len(table.columns), 3)
                    widths = [column.width.twips for column in table.columns]
                    self.assertLessEqual(abs(sum(widths) - Mm(170).twips), 2)
                    declared = table._tbl.tblPr.find(qn('w:tblW'))
                    self.assertEqual(int(declared.get(qn('w:w'))), Mm(170).twips)
                    for row in table.rows:
                        for cell, width in zip(row.cells, widths):
                            self.assertEqual(cell.width.twips, width)
                            for p in cell.paragraphs:
                                for stop in p.paragraph_format.tab_stops:
                                    self.assertLess(stop.position.twips, width)
                # Поля формы заполняются табулятором с линией, а не длинной
                # строкой символов, способной уйти за правую границу.
                self.assertTrue(doc._element.xpath('.//w:tabs/w:tab[@w:leader="underscore"]'))
                self.assertFalse(any('________________________________________' in text
                                     for text in doc._element.xpath('.//w:t/text()')))
                for table in doc.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                if p.text.strip() and set(p.text.strip()) == {'_'}:
                                    self.assertLess(len(p.text.strip()) * 7, cell.width.pt)

    def test_city_is_unique_in_body_and_pinned_above_bottom_margin(self):
        for kind, definition in TITLE_DEFINITIONS.items():
            with self.subTest(kind=kind):
                doc = build_title_page_doc(kind, definition)
                cities = [p for p in doc.paragraphs if RE_CITY_YEAR.fullmatch(p.text)]
                self.assertEqual(len(cities), 1)
                city = cities[0]
                frame = city._p.find('./' + qn('w:pPr') + '/' + qn('w:framePr'))
                self.assertIsNotNone(frame)
                self.assertEqual(frame.get(qn('w:vAnchor')), 'page')
                self.assertEqual(frame.get(qn('w:xAlign')), 'center')
                bottom = doc.sections[0].page_height.twips - doc.sections[0].bottom_margin.twips
                self.assertGreater(int(frame.get(qn('w:y'))), bottom - 1000)
                self.assertLess(int(frame.get(qn('w:y'))) + int(frame.get(qn('w:h'))), bottom + 2)
                self.assertFalse(city.paragraph_format.keep_with_next)
                self.assertTrue(all(r.font.size.pt == 14 and not r.bold for r in city.runs))
                for footer in (doc.sections[0].footer, doc.sections[0].first_page_footer):
                    self.assertFalse(any(RE_CITY_YEAR.fullmatch(p.text) for p in footer.paragraphs))

    def test_college_and_diploma_work_project_forms_have_their_own_roles(self):
        for kind in ('spo', 'spo_work', 'spo_project'):
            doc = build_title_page_doc(kind, TITLE_DEFINITIONS[kind])
            text = '\n'.join(doc._element.xpath('.//w:t/text()'))
            self.assertIn('АЭРОКОСМИЧЕСКИЙ КОЛЛЕДЖ', text)
            self.assertIn('Консультант по экономической части', text)
            self.assertIn('Председатель цикловой комиссии', text)
            self.assertNotIn('Заведующий кафедрой', text)
            self.assertNotIn('Консультанты*', text)
        for kind, label in (('specialist', 'дипломная работа'), ('dp', 'дипломный проект')):
            doc = build_title_page_doc(kind, TITLE_DEFINITIONS[kind])
            self.assertIn('Вид ВКР: ' + label, [p.text for p in doc.paragraphs])

    def test_generator_writes_each_current_definition_as_a_readable_docx(self):
        with tempfile.TemporaryDirectory() as folder, patch('sto.templates_generator.TEMPLATES_DIR', folder):
            files = generate_all_title_templates()
            self.assertEqual({Path(file).stem for file in files},
                             {kind + '_title' for kind in TITLE_DEFINITIONS})
            for filename in files:
                self.assertEqual(len(Document(filename).sections), 1)


if __name__ == '__main__':
    unittest.main()
