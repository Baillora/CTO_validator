"""Регрессии 1.4.1: единицы, латиница, чётные страницы и смешанные секции."""
import base64
import tempfile
from pathlib import Path
import unittest

from docx import Document
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Mm

from sto import config as cfg
from sto.formatter import process_docx_document
from sto.typography import clean_run_text, apply_latin_italics
from sto.page_layout import content_width_mm
from sto.captions import figure_caption_text


class V141Tests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def format(self, doc, name='result', **kwargs):
        source, output = self.root / (name + '-in.docx'), self.root / (name + '.docx')
        doc.save(source)
        report = process_docx_document(str(source), str(output), update_word=False, **kwargs)
        return Document(output), report

    def doc(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        return doc

    def test_percent_temperature_and_angle_have_different_spacing_rules(self):
        for source, expected in (
            ('70%', '70\u00a0%'), ('70 %', '70\u00a0%'), ('2‰', '2\u00a0‰'),
            ('20°C', '20\u00a0°C'), ('20 ° C', '20\u00a0°C'),
            ('−1,5 °C', '−1,5\u00a0°C'), ('32 °F', '32\u00a0°F'),
            ('20 °', '20°'), ('15 ′', '15′'), ('10 ″', '10″'),
        ):
            with self.subTest(source=source):
                self.assertEqual(clean_run_text(source), expected)
                self.assertEqual(clean_run_text(expected), expected)

    def test_urls_and_code_are_not_changed_by_unit_spacing(self):
        url = 'https://example.org/query?value=70%20C'
        self.assertEqual(clean_run_text(url), url)
        self.assertEqual(clean_run_text('print("70% 20°C")', is_code=True), 'print("70% 20°C")')

    def test_split_url_is_not_changed_by_run_level_unit_cleanup(self):
        doc = self.doc()
        p = doc.add_paragraph('https://example.org/')
        p.add_run('70%20C')
        out, _ = self.format(doc)
        self.assertTrue(any(p.text == 'https://example.org/70%20C' for p in out.paragraphs))

    def test_url_and_other_text_survive_second_typography_pass(self):
        doc = self.doc()
        doc.add_paragraph('Данные DNS см. на сайте https://e.lanbook.com/book/103-355 и при КПД 70%.')
        first, _ = self.format(doc)
        second, _ = self.format(first, 'again')
        self.assertEqual([p.text for p in first.paragraphs], [p.text for p in second.paragraphs])
        self.assertTrue(any('https://e.lanbook.com/book/103-355' in p.text for p in second.paragraphs))

    def test_measurements_in_table_cells_are_normalized(self):
        doc = self.doc()
        doc.add_paragraph('Таблица 1 – Измерения')
        table = doc.add_table(rows=2, cols=1)
        table.cell(0, 0).text = 'Параметры'
        table.cell(1, 0).text = '70% при 20°C'
        out, _ = self.format(doc)
        self.assertEqual(out.tables[0].cell(1, 0).text, '70\u00a0% при 20\u00a0°C')

    def test_spacing_across_runs_and_cached_fields(self):
        doc = self.doc()
        p = doc.add_paragraph('КПД ')
        field = OxmlElement('w:fldSimple')
        field.set(qn('w:instr'), 'MERGEFIELD efficiency')
        run, text = OxmlElement('w:r'), OxmlElement('w:t')
        text.text = '70'
        run.append(text)
        field.append(run)
        p._p.append(field)
        p.add_run('% и температура ')
        p.add_run('20')
        p.add_run(' °')
        p.add_run(' C.')
        out, _ = self.format(doc)
        p = next(p for p in out.paragraphs if p.text.startswith('КПД'))
        self.assertEqual(figure_caption_text(p), 'КПД 70\u00a0% и\u00a0температура 20\u00a0°C.')
        self.assertEqual(p._p.xpath('.//w:fldSimple/@w:instr'), ['MERGEFIELD efficiency'])

    def test_valid_percent_spacing_is_not_reported_as_an_error(self):
        doc = self.doc()
        doc.add_paragraph('КПД составляет 70 %, температура составляет 20 °C.')
        _, report = self.format(doc)
        self.assertFalse(any('лишний пробел' in msg for msg in report.warnings))
        self.assertFalse(any('процента/единицы температуры' in msg for msg in report.auto_fixed))
        doc = self.doc()
        doc.add_paragraph('КПД составляет 70%, температура составляет 20°C.')
        out, report = self.format(doc)
        self.assertTrue(any('процента/единицы температуры' in msg for msg in report.auto_fixed))
        self.assertTrue(any('70\u00a0%' in p.text and '20\u00a0°C' in p.text for p in out.paragraphs))

    def test_acronyms_are_italic_but_measurement_symbols_are_upright(self):
        p = self.doc().add_paragraph('DNS IP WEB-сервер HTTP, 20 °C, 10 kg, русский текст')
        p.runs[0].bold = True
        apply_latin_italics(p)
        for word in ('DNS', 'IP', 'WEB', 'HTTP'):
            self.assertTrue(any(r.text == word and r.italic is True and r.bold for r in p.runs))
        self.assertTrue(any(r.text == '°C' and r.italic is False for r in p.runs))
        self.assertTrue(any(r.text == 'kg' and r.italic is False for r in p.runs))
        once = p._p.xml
        apply_latin_italics(p)
        self.assertEqual(p._p.xml, once)

    def test_latin_formatting_keeps_hyperlinks_fields_notes_and_bookmarks(self):
        doc = self.doc()
        p = doc.add_paragraph('IP')
        ref = OxmlElement('w:footnoteReference')
        ref.set(qn('w:id'), '1')
        p.runs[0]._r.append(ref)
        link, run, text = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        relation = doc.part.relate_to('https://example.org', RT.HYPERLINK, is_external=True)
        link.set(qn('r:id'), relation)
        text.text = 'DNS'
        run.append(text)
        link.append(run)
        p._p.append(link)
        field, run, text = OxmlElement('w:fldSimple'), OxmlElement('w:r'), OxmlElement('w:t')
        field.set(qn('w:instr'), 'REF _Target')
        text.text = 'HTTP'
        run.append(text)
        field.append(run)
        p._p.append(field)
        bookmark = OxmlElement('w:bookmarkStart')
        bookmark.set(qn('w:id'), '42')
        p._p.append(bookmark)
        apply_latin_italics(p)
        self.assertEqual(p._p.xpath('.//w:footnoteReference/@w:id'), ['1'])
        self.assertEqual(p._p.xpath('.//w:bookmarkStart/@w:id'), ['42'])
        self.assertEqual(p._p.xpath('.//w:hyperlink/@r:id'), [relation])
        self.assertEqual(p._p.xpath('.//w:fldSimple/@w:instr'), ['REF _Target'])
        self.assertEqual(len(p._p.xpath('.//w:r[w:t="DNS"]/w:rPr/w:i[@w:val="1"]')), 1)
        self.assertEqual(len(p._p.xpath('.//w:r[w:t="HTTP"]/w:rPr/w:i[@w:val="1"]')), 1)

    def test_latin_in_figure_and_table_captions_is_italic(self):
        doc = self.doc()
        doc.add_paragraph('Рисунок 1 – DNS и IP')
        doc.add_paragraph('Таблица 1 – HTTP')
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'DNS'
        out, _ = self.format(doc)
        for word in ('DNS', 'IP', 'HTTP'):
            self.assertTrue(out._element.xpath(f'.//w:r[w:t="{word}"]/w:rPr/w:i[@w:val="1"]'))

    def test_even_and_odd_footers_keep_text_and_receive_page_numbers(self):
        doc = self.doc()
        doc.settings.odd_and_even_pages_header_footer = True
        doc.sections[0].even_page_footer.paragraphs[0].text = 'Старый чётный колонтитул'
        doc.add_section(WD_SECTION_START.NEW_PAGE)
        doc.sections[-1].even_page_footer.is_linked_to_previous = False
        doc.sections[-1].even_page_footer.paragraphs[0].text = 'Другой старый колонтитул'
        doc.add_paragraph('1 Основная часть')
        out, _ = self.format(doc)
        self.assertTrue(out.settings.odd_and_even_pages_header_footer)
        for section in out.sections:
            for footer in (section.footer, section.even_page_footer):
                self.assertEqual(len(footer._element.xpath('.//w:fldSimple[@w:instr="PAGE"]')), 1)
        self.assertEqual(out.sections[0].even_page_footer.paragraphs[0].text, 'Старый чётный колонтитул')
        self.assertEqual(out.sections[1].even_page_footer.paragraphs[0].text, 'Другой старый колонтитул')
        self.assertFalse(out.sections[0].first_page_footer._element.xpath('.//w:fldSimple'))

    def test_project_even_footer_gets_eskd_stamp(self):
        doc = Document()
        doc.settings.odd_and_even_pages_header_footer = True
        doc.add_paragraph('Титульный лист')
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Основной текст')
        out, _ = self.format(doc, work_type='kp')
        section = out.sections[-1]
        self.assertEqual(len(section.even_page_footer.tables), 1)
        self.assertEqual(len(section.even_page_footer.tables[0].rows), 3)
        self.assertEqual(len(section.first_page_footer.tables[0].rows), 8)
        self.assertIn('sto-project-frame', section.even_page_header._element.xml)

    def mixed_doc(self):
        doc = Document()
        doc.add_paragraph('Титульный лист')
        image = self.root / 'pixel.png'
        image.write_bytes(base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='))
        for index, dims in enumerate(((210, 297), (297, 210), (420, 297))):
            if index:
                doc.add_section(WD_SECTION_START.NEW_PAGE)
            section = doc.sections[-1]
            section.page_width, section.page_height = Mm(dims[0]), Mm(dims[1])
            section.orientation = WD_ORIENT.LANDSCAPE if index else WD_ORIENT.PORTRAIT
            doc.add_paragraph('ВВЕДЕНИЕ' if not index else f'{index} Раздел работы')
            doc.add_paragraph(f'x = k + N ({index + 1})')
            doc.add_paragraph(f'Таблица {index + 1} – Данные')
            table = doc.add_table(rows=2, cols=2)
            for r in table.rows:
                for cell in r.cells:
                    cell.text = 'Данные'
            grid = table._tbl.find(qn('w:tblGrid'))
            grid[0].set(qn('w:w'), '2000')
            grid[1].set(qn('w:w'), '6000')
            table.cell(0, 0).merge(table.cell(0, 1))
            doc.add_paragraph().add_run().add_picture(str(image), width=Mm(300))
            doc.add_paragraph(f'Рисунок {index + 1} – Схема')
        return doc

    def assert_widths(self, doc, expected):
        self.assertEqual(len(doc.tables), len(expected))
        for table, width in zip(doc.tables, expected):
            self.assertAlmostEqual(content_width_mm(doc, table), width, delta=.1)
            twips = int(table._tbl.tblPr.find(qn('w:tblW')).get(qn('w:w')))
            self.assertAlmostEqual(twips * 25.4 / 1440, width, delta=.1)
            grid = [int(node.get(qn('w:w'))) for node in table._tbl.find(qn('w:tblGrid'))]
            self.assertEqual(sum(grid), twips)
            self.assertAlmostEqual(grid[0] / sum(grid), .25, delta=.001)
            self.assertEqual(int(table.cell(0, 0)._tc.tcPr.find(qn('w:tcW')).get(qn('w:w'))), twips)
        formulas = [p for p in doc.paragraphs if p.text.startswith('x =')]
        self.assertEqual(len(formulas), len(expected))
        for p, width in zip(formulas, expected):
            positions = p._p.xpath('./w:pPr/w:tabs/w:tab[@w:val="right"]/@w:pos')
            self.assertEqual(len(positions), 1)
            self.assertAlmostEqual(int(positions[0]) * 25.4 / 1440, width, delta=.1)

    def test_mixed_sections_have_consistent_table_formula_and_picture_widths(self):
        out, _ = self.format(self.mixed_doc())
        self.assert_widths(out, (170, 257, 380))
        self.assertEqual(len(out.inline_shapes), 3)
        for shape, width in zip(out.inline_shapes, (170, 257, 300)):
            self.assertLessEqual(shape.width.mm, width + .1)
            self.assertAlmostEqual(shape.width / shape.height, 1, places=5)
        dimensions = [(s.width, s.height) for s in out.inline_shapes]
        again, _ = self.format(out, 'again')
        self.assert_widths(again, (170, 257, 380))
        self.assertEqual([(s.width, s.height) for s in again.inline_shapes], dimensions)

    def test_project_widths_use_final_margins_before_formatting(self):
        out, _ = self.format(self.mixed_doc(), work_type='kp')
        self.assert_widths(out, (175, 262, 385))

    def test_section_properties_on_caption_belong_to_preceding_section(self):
        doc = self.mixed_doc()
        ending = next(p for p in doc.paragraphs if p._p.find('./' + qn('w:pPr') + '/' + qn('w:sectPr')) is not None)
        props = ending._p.find('./' + qn('w:pPr') + '/' + qn('w:sectPr'))
        previous = ending._p.getprevious()
        previous.get_or_add_pPr().append(props)
        ending._p.getparent().remove(ending._p)
        out, _ = self.format(doc)
        self.assert_widths(out, (170, 257, 380))

    def test_toc_tabs_use_local_section_width_and_keep_dot_leaders(self):
        doc = self.doc()
        doc.styles.add_style('TOC 1', WD_STYLE_TYPE.PARAGRAPH)
        doc.add_paragraph('СОДЕРЖАНИЕ')
        doc.add_paragraph('Раздел один\t2', style='TOC 1')
        doc.add_section(WD_SECTION_START.NEW_PAGE)
        doc.sections[-1].page_width, doc.sections[-1].page_height = Mm(297), Mm(210)
        doc.add_paragraph('Раздел два\t3', style='TOC 1')
        out, _ = self.format(doc)
        entries = [p for p in out.paragraphs if p.text.startswith('Раздел ')]
        self.assertEqual(len(entries), 2)
        for p, width in zip(entries, (170, 257)):
            tab = p._p.xpath('./w:pPr/w:tabs/w:tab[@w:val="right"]')[0]
            self.assertEqual(tab.get(qn('w:leader')), 'dot')
            self.assertAlmostEqual(int(tab.get(qn('w:pos'))) * 25.4 / 1440, width, delta=.1)

    def test_release_version(self):
        self.assertEqual(cfg.VERSION, (Path(__file__).resolve().parents[1] / '.version').read_text().strip())


if __name__ == '__main__':
    unittest.main()
