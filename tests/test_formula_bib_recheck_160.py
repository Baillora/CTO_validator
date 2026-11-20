"""Регрессии повторной сверки: формулы 7.5.8 и формат списка 7.1.1."""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import tempfile
import unittest

from docx import Document
from lxml.etree import tostring

from sto.bibliography import create_bibliography_docx
from sto.formula_checks import symbol_text
from sto.formatter import process_docx_document
from sto.typography import clean_run_text
from sto.validation_helpers import bibliography_issues
from tests.test_formulas_appendix_recheck import equation


class FormulaBibliographyRecheck160Tests(unittest.TestCase):
    def format_formula(self, prefix='', suffix=''):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        paragraph = doc.add_paragraph(prefix)
        math = equation(paragraph, 'x²')
        original = tostring(math, method='c14n')
        paragraph.add_run(suffix + '\t(1)')
        equation(doc.add_paragraph(), 'y=z')
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder) / 'source.docx', Path(folder) / 'target.docx'
            doc.save(source)
            with redirect_stdout(StringIO()):
                process_docx_document(str(source), str(target), work_type='kr', update_word=False)
            output = Document(target)
        paragraph = next(p for p in output.paragraphs if p._p.xpath('.//m:oMath'))
        self.assertEqual(tostring(paragraph._p.xpath('.//m:oMath')[0], method='c14n'), original)
        return symbol_text(paragraph)

    def test_mixed_math_expression_is_separated_after_its_text_tail(self):
        self.assertEqual(self.format_formula(suffix=' + y = z'), 'x² + y = z,\t(1)')

    def test_plain_prefix_stays_before_math_and_comma_stays_after_math(self):
        self.assertEqual(self.format_formula(prefix='a = '), 'a = x²,\t(1)')

    def test_external_period_is_replaced_with_comma_between_equations(self):
        self.assertEqual(self.format_formula(suffix='.'), 'x²,\t(1)')

    def test_text_formula_period_does_not_leave_two_punctuation_marks(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('a = b. (1)')
        doc.add_paragraph('c = d (2)')
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder) / 'source.docx', Path(folder) / 'target.docx'
            doc.save(source)
            with redirect_stdout(StringIO()):
                process_docx_document(str(source), str(target), work_type='kr', update_word=False)
            output = Document(target)
        self.assertEqual(next(p.text for p in output.paragraphs if p.text.startswith('a =')), 'a = b,\t(1)')

    def test_generated_bibliography_uses_a4_not_default_letter(self):
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / 'bibliography.docx'
            create_bibliography_docx(['Иванов. Книга. – Москва : Наука, 2020. – 100 с.'], str(target))
            doc = Document(target)
        section = doc.sections[0]
        for actual, expected in ((section.page_width.mm, 210), (section.page_height.mm, 297),
                                 (section.left_margin.mm, 25), (section.right_margin.mm, 15),
                                 (section.top_margin.mm, 20), (section.bottom_margin.mm, 20)):
            self.assertAlmostEqual(actual, expected, delta=0.05)

    def test_colon_spacing_changes_publication_data_and_preserves_title_and_url(self):
        source = ('Книга: как работать. – Красноярск:Мир, 2020. – Текст: электронный. – '
                  'URL: https://example.org/a:b (дата обращения: 16.11.2026).')
        formatted = clean_run_text(source, is_references=True)
        for part in ('Книга: как работать', 'Красноярск\xa0: Мир, 2020', 'Текст\xa0: электронный',
                     'URL: https://example.org/a:b', 'дата обращения: 16.11.2026'):
            self.assertIn(part, formatted)
        self.assertFalse(bibliography_issues(formatted))


if __name__ == '__main__':
    unittest.main()
