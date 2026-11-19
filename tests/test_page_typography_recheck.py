"""Поля, номера страниц и сохранность названий при повторной сверке СТО."""
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from sto.classifier import analyze_document_zones
from sto.formatter import process_docx_document, setup_page_geometry_and_footers
from sto.page_layout import content_width_mm
from sto.typography import clean_run_text, process_paragraph_typography
from sto.validator import validate_document


class PageTypographyRecheckTests(unittest.TestCase):
    def test_binding_and_mirrored_margins_do_not_override_standard_page_fields(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        section = doc.sections[0]
        section.page_width, section.page_height = Mm(210), Mm(297)
        section.left_margin, section.right_margin = Mm(25), Mm(15)
        section.top_margin = section.bottom_margin = Mm(20)
        section.gutter = Mm(10)
        doc.settings.element.append(OxmlElement('w:mirrorMargins'))
        report = validate_document(doc, analyze_document_zones(doc))
        self.assertTrue(any(rule == 'margins' for rule, _, _ in report._proposals))
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder) / 'source.docx', Path(folder) / 'target.docx'
            doc.save(source)
            report = process_docx_document(str(source), str(target), update_word=False)
            result = Document(target)
        self.assertEqual(result.sections[0].gutter, 0)
        self.assertFalse(result.settings.element.xpath('./w:mirrorMargins'))
        self.assertAlmostEqual(content_width_mm(result), 170, delta=0.1)
        self.assertTrue(any('поля' in fix for fix in report.auto_fixed))

    def test_page_number_is_centered_without_old_offsets_or_text_frame(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.styles['Footer'].paragraph_format.left_indent = Mm(20)
        doc.styles['Footer'].element.get_or_add_pPr().append(OxmlElement('w:framePr'))
        doc.styles['Normal'].element.get_or_add_pPr().append(OxmlElement('w:framePr'))
        p = doc.sections[0].footer.paragraphs[0]
        field = OxmlElement('w:fldSimple')
        field.set(qn('w:instr'), 'PAGE')
        field.append(p.add_run('1')._r)
        p._p.append(field)
        p.paragraph_format.left_indent, p.paragraph_format.right_indent = Mm(50), Mm(12)
        p.paragraph_format.first_line_indent = Mm(8)
        ind = p._p.get_or_add_pPr().find(qn('w:ind'))
        ind.set(qn('w:leftChars'), '500')
        ind.set(qn('w:start'), '1000')
        p._p.pPr.append(OxmlElement('w:framePr'))
        setup_page_geometry_and_footers(doc)
        p = doc.sections[0].footer.paragraphs[0]
        self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(p.paragraph_format.left_indent, 0)
        self.assertEqual(p.paragraph_format.right_indent, 0)
        self.assertEqual(p.paragraph_format.first_line_indent, 0)
        self.assertFalse(p._p.xpath('./w:pPr/w:framePr'))
        style = p.style
        while style is not None:
            self.assertFalse(style.element.xpath('./w:pPr/w:framePr'))
            style = style.base_style
        ind = p._p.pPr.find(qn('w:ind'))
        for name in ('leftChars', 'rightChars', 'firstLineChars', 'hangingChars', 'start', 'end', 'startChars', 'endChars'):
            self.assertIn(ind.get(qn('w:' + name)), (None, '0'))
        self.assertEqual(p._p.xpath('./w:fldSimple/@w:instr'), ['PAGE'])

    def test_page_number_complex_script_size_has_a_valid_value(self):
        doc = Document()
        setup_page_geometry_and_footers(doc)
        footer = doc.sections[0].footer._element
        self.assertEqual(footer.xpath('./w:p/w:pPr/w:rPr/w:szCs/@w:val'), ['24'])
        self.assertEqual(footer.xpath('.//w:fldSimple/w:r/w:rPr/w:szCs/@w:val'), ['24'])

    def test_number_at_end_of_quoted_title_is_not_an_inch_sign(self):
        for text, expected in (
            ('Отчёт "Версия 2".', 'Отчёт «Версия 2».'),
            ('"Модель 24"', '«Модель 24»'),
            ('Монитор 24" и экран 3.5".', 'Монитор 24" и\u00a0экран 3.5".'),
            ('Монитор «Диагональ 24"»', 'Монитор «Диагональ 24"»'),
            ('«Монитор 24" и экран 27"»', '«Монитор 24" и\u00a0экран 27"»'),
        ):
            with self.subTest(text=text):
                self.assertEqual(clean_run_text(text, in_quotes_state=[False]), expected)
                self.assertEqual(clean_run_text(text), expected)
        doc = Document()
        p = doc.add_paragraph('Отчёт "Версия ')
        p.add_run('2".').bold = True
        process_paragraph_typography(p)
        self.assertEqual(p.text, 'Отчёт «Версия 2».')
        process_paragraph_typography(p)
        self.assertEqual(p.text, 'Отчёт «Версия 2».')
        self.assertEqual(clean_run_text('print("Версия 2")', is_code=True), 'print("Версия 2")')
        p = doc.add_paragraph('«Экран 24')
        p.add_run('"»')
        process_paragraph_typography(p)
        self.assertEqual(p.text, '«Экран 24"»')


if __name__ == '__main__':
    unittest.main()
