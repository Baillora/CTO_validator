"""Повторная сверка формул и приложений с пп. 7.5 и 7.10 СТО."""
import base64
from contextlib import redirect_stdout
from io import BytesIO, StringIO
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION_START
from docx.oxml import OxmlElement
from docx.shared import Mm
from lxml.etree import tostring

from sto.classifier import analyze_document_zones
from sto.formula_checks import formula_number
from sto.formatter import process_docx_document
from sto.page_layout import section_for_block
from sto.validator import validate_document


def equation(paragraph, value='a=b'):
    math, run, text = OxmlElement('m:oMath'), OxmlElement('m:r'), OxmlElement('m:t')
    text.text = value
    run.append(text)
    math.append(run)
    paragraph._p.append(math)
    return math


class FormulasAppendixRecheckTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def doc(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        return doc

    def validate(self, doc):
        return validate_document(doc, analyze_document_zones(doc), work_type='kr')

    def format(self, doc, name='out'):
        source, target = self.root / (name + '-source.docx'), self.root / (name + '.docx')
        doc.save(source)
        with redirect_stdout(StringIO()):
            report = process_docx_document(str(source), str(target), work_type='kr', update_word=False)
        return Document(target), report

    def test_numbers_padded_inside_and_outside_omml_keep_the_calculation(self):
        doc = self.doc()
        paragraph = doc.add_paragraph('a = ')
        equation(paragraph, '4')
        for text in ('\t   ', '       ', '(', '1', ')'):
            paragraph.add_run(text)
        doc.add_paragraph('Вычислим значение:')
        for expression in ('4b=8', '2b=4', 'b=2'):
            paragraph = doc.add_paragraph()
            math = equation(paragraph, expression)
            block = OxmlElement('m:oMathPara')
            block.append(math)
            paragraph._p.append(block)
        label_run, text = OxmlElement('m:r'), OxmlElement('m:t')
        text.text = '        (2)'
        label_run.append(text)
        math.append(label_run)

        for index in range(2):
            doc, report = self.format(doc, f'math-{index}')
            paragraphs = [p for p in doc.paragraphs if p._p.xpath('.//m:oMath')]
            self.assertEqual([formula_number(p) for p in paragraphs], ['1', None, None, '2'])
            self.assertEqual([p.text for p in paragraphs], ['a = \t(1)', '', '', '\t(2)'])
            self.assertEqual([''.join(p._p.xpath('.//m:t/text()')) for p in paragraphs],
                             ['4', '4b=8', '2b=4', 'b=2'])
            self.assertIs(paragraphs[1]._p.getnext(), paragraphs[2]._p)
            self.assertIs(paragraphs[2]._p.getnext(), paragraphs[3]._p)
            self.assertEqual(paragraphs[1]._p.xpath('./m:oMathPara/m:oMathParaPr/m:jc/@m:val'), ['left'])
            self.assertEqual(report.checks['Формулы: нумерация']['status'], 'checked')

    def test_text_formulas_require_comma_instead_of_semicolon(self):
        doc = self.doc()
        doc.add_paragraph('a = b; (1)')
        doc.add_paragraph('c = d (2)')
        output, _ = self.format(doc)
        formula = next(p for p in output.paragraphs if p.text.startswith('a ='))
        self.assertEqual(formula.text, 'a = b,\t(1)')
        self.assertEqual(formula.paragraph_format.space_before.pt, 0)
        self.assertEqual(formula.paragraph_format.space_after.pt, 0)
        self.assertFalse(formula._p.getprevious().xpath('.//w:t | .//m:oMath'))
        self.assertFalse(formula._p.getnext().xpath('.//w:t | .//m:oMath'))

    def test_external_math_semicolon_is_changed_without_touching_omml(self):
        doc = self.doc()
        paragraph = doc.add_paragraph()
        math = equation(paragraph)
        original = tostring(math, method='c14n')
        paragraph.add_run(';\t(1)')
        equation(doc.add_paragraph(), 'c=d')
        output, _ = self.format(doc)
        paragraph = next(p for p in output.paragraphs if p._p.xpath('.//m:oMath'))
        self.assertEqual(paragraph.text, ',\t(1)')
        self.assertEqual(tostring(paragraph._p.xpath('.//m:oMath')[0], method='c14n'), original)

    def test_internal_math_semicolon_requires_review_and_preserves_omml(self):
        doc = self.doc()
        paragraph = doc.add_paragraph()
        math = equation(paragraph, 'a=b;')
        original = tostring(math, method='c14n')
        paragraph.add_run('\t(1)')
        equation(doc.add_paragraph(), 'c=d')
        self.assertTrue(any('7.5.8' in message and 'внутри OMML' in message for message in self.validate(doc).warnings))
        output, report = self.format(doc)
        self.assertEqual(tostring(output._element.xpath('.//m:oMath')[0], method='c14n'), original)
        self.assertTrue(any('7.5.8' in message and 'внутри OMML' in message for message in report.warnings))

    def test_existing_number_in_figure_explanation_requires_review(self):
        doc = self.doc()
        pixel = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=')
        doc.add_paragraph().add_run().add_picture(BytesIO(pixel), width=Mm(5))
        paragraph = doc.add_paragraph()
        equation(paragraph)
        paragraph.add_run('\t(1)')
        doc.add_paragraph('Рисунок 1 – Схема')
        output, report = self.format(doc)
        self.assertTrue(any('7.5.3' in message and 'поясняющих данных' in message for message in report.warnings))
        self.assertEqual(report.checks['Формулы: нумерация']['status'], 'needs_review')
        self.assertEqual(next(p.text for p in output.paragraphs if p._p.xpath('.//m:oMath')), '\t(1)')

    def test_bare_formula_reference_requires_parentheses(self):
        doc = self.doc()
        doc.add_paragraph('Результат вычисляют по формуле 1.')
        doc.add_paragraph('a = b (1)')
        self.assertTrue(any('7.5.6' in message and 'круглых скобках' in message for message in self.validate(doc).warnings))

    def test_inline_math_in_prose_requires_review_of_formula_boundaries(self):
        doc = self.doc()
        paragraph = doc.add_paragraph('При значении ')
        math = equation(paragraph)
        paragraph.add_run(' следует принять другой результат.')
        original = tostring(math, method='c14n')
        report = self.validate(doc)
        self.assertTrue(any('7.5.1' in message and 'отдельную строку' in message for message in report.warnings))
        self.assertEqual(report.checks['Формулы: отдельные строки']['status'], 'needs_review')
        self.assertEqual(tostring(math, method='c14n'), original)

    def test_appendix_letters_start_at_a_and_follow_allowed_alphabet(self):
        for letters in ('Б', 'АВ', 'БА'):
            with self.subTest(letters=letters):
                doc = self.doc()
                for letter in letters:
                    doc.add_paragraph(f'Материалы в приложении {letter}.')
                for letter in letters:
                    doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter}')
                    doc.add_paragraph('Материалы')
                self.assertTrue(any('последовательность обозначений' in message for message in self.validate(doc).warnings))
        doc = self.doc()
        for letter in 'АБВГДЕЖИ':
            doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter}')
            doc.add_paragraph('Материалы')
        self.assertFalse(any('последовательность обозначений' in message for message in self.validate(doc).warnings))

    def test_appendix_point_has_fourth_level_and_keeps_author_number(self):
        doc = self.doc()
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Материалы')
        doc.add_paragraph('А.1 Раздел')
        doc.add_paragraph('А.1.1 Подраздел')
        doc.add_paragraph('А.1.1.1 Пункт')
        self.assertEqual(analyze_document_zones(doc)[-1][2].value, 'HEADING_4')
        output, _ = self.format(doc)
        point = next(p for p in output.paragraphs if p.text.startswith('А.1.1.1'))
        self.assertEqual(point.style.name, 'Heading 4')
        self.assertTrue(all(run.italic for run in point.runs if run.text))
        self.assertFalse(any(run.bold for run in point.runs if run.text))
        self.assertAlmostEqual(point.paragraph_format.first_line_indent.mm, 12.5, delta=.1)

    def test_appendix_reference_recommendations_do_not_invent_sto_requirements(self):
        doc = self.doc()
        for letter in 'АБ':
            doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter}')
            doc.add_paragraph('Материалы')
        report = self.validate(doc)
        missing = [message for message in report.warnings if 'не найдена ссылка' in message]
        self.assertEqual(len(missing), 2)
        self.assertTrue(all('рекомендуется' in message and '7.10.2' not in message and 'должна' not in message
                            for message in missing))

        doc = self.doc()
        doc.add_paragraph('Данные в приложениях Б, А и Г.')
        for letter in 'АБ':
            doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter}')
            doc.add_paragraph('Материалы')
        report = self.validate(doc)
        self.assertTrue(any('несуществующее приложение Г' in message for message in report.errors))
        self.assertFalse(any('несуществующее приложение Г' in message for message in report.warnings))
        recommendations = [message for message in report.warnings + report.errors
                           if 'несуществующее приложение' in message or 'Порядок приложений' in message]
        self.assertEqual(len(recommendations), 2)
        self.assertTrue(all('7.10.2' not in message for message in recommendations))

    def test_appendix_heading_prefix_matches_current_appendix(self):
        doc = self.doc()
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Материалы')
        doc.add_paragraph('Б.1 Раздел')
        self.assertTrue(any('7.10.5' in message and 'Б.1' in message for message in self.validate(doc).warnings))
        output, _ = self.format(doc)
        self.assertTrue(any(p.text.startswith('Б.1') for p in output.paragraphs))

    def test_appendix_title_capitalization_and_centering_ignore_old_indents(self):
        doc = self.doc()
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        paragraph = doc.add_paragraph('расчет')
        paragraph.paragraph_format.left_indent = Mm(40)
        paragraph.paragraph_format.right_indent = Mm(5)
        doc.add_paragraph('Содержимое приложения.')
        output, _ = self.format(doc)
        title = next(p for p in output.paragraphs if p.text == 'Расчет')
        self.assertEqual(title.paragraph_format.left_indent.mm, 0)
        self.assertEqual(title.paragraph_format.right_indent.mm, 0)

    def test_combined_appendix_heading_is_recognized_after_reformatting(self):
        doc = self.doc()
        doc.add_paragraph('ПРИЛОЖЕНИЕ А (обязательное) – расчет')
        doc.add_paragraph('Содержимое приложения.')
        output, _ = self.format(doc)
        again, report = self.format(output, 'again')
        self.assertEqual([p.text for p in output.paragraphs], [p.text for p in again.paragraphs])
        self.assertEqual(report.stats['appendices_count'], 1)
        heading = next((p, metadata) for p, _, kind, metadata in analyze_document_zones(again)
                       if kind.value == 'APPENDIX_HEADING' and metadata.get('letter'))
        self.assertEqual(heading[1]['title'], 'Расчет')

    def test_separator_is_a4_and_neighboring_large_landscape_pages_stay_large(self):
        doc = self.doc()
        section = doc.sections[0]
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = Mm(420), Mm(297)
        doc.add_paragraph('ПРИЛОЖЕНИЯ')
        section = doc.add_section(WD_SECTION_START.NEW_PAGE)
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = Mm(594), Mm(420)
        doc.add_paragraph('ПРИЛОЖЕНИЕ А')
        doc.add_paragraph('Материалы')
        doc.add_paragraph('Содержимое приложения.')
        output, _ = self.format(doc)
        for value, expected in [('ВВЕДЕНИЕ', (420, 297)), ('ПРИЛОЖЕНИЯ', (210, 297)), ('ПРИЛОЖЕНИЕ А', (594, 420))]:
            paragraph = next(p for p in output.paragraphs if p.text == value)
            section = section_for_block(output, paragraph)
            self.assertAlmostEqual(section.page_width.mm, expected[0], delta=.1)
            self.assertAlmostEqual(section.page_height.mm, expected[1], delta=.1)


if __name__ == '__main__':
    unittest.main()
