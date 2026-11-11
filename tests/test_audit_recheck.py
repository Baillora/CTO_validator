"""Регрессии повторного аудита: содержимое DOCX и требования СТО 6–7."""
from io import BytesIO
from pathlib import Path
import struct
import tempfile
import unittest
import zlib

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from lxml.etree import tostring

from sto.classifier import analyze_document_zones
from sto.formatter import merge_split_tables, process_docx_document
from sto.templates_generator import TITLE_DEFINITIONS, build_title_page_doc
from sto.validator import validate_document


def picture_bytes():
    def chunk(kind, value):
        return struct.pack('>I', len(value)) + kind + value + struct.pack('>I', zlib.crc32(kind + value) & 0xffffffff)
    pixels = b''.join(b'\0' + bytes((30 + row, 80, 130)) * 20 for row in range(120))
    return (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 20, 120, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress(pixels)) + chunk(b'IEND', b''))


def equation(paragraph, value='x'):
    math, run, text = OxmlElement('m:oMath'), OxmlElement('m:r'), OxmlElement('m:t')
    text.text = value
    run.append(text)
    math.append(run)
    paragraph._p.append(math)
    return math


def heading_numbering(doc, starts=(1, 1), override=None):
    abstract = OxmlElement('w:abstractNum')
    abstract.set(qn('w:abstractNumId'), '42')
    for level, first in enumerate(starts):
        node = OxmlElement('w:lvl')
        node.set(qn('w:ilvl'), str(level))
        for name, value in (('start', str(first)), ('numFmt', 'decimal'),
                            ('lvlText', '.'.join('%' + str(i + 1) for i in range(level + 1)))):
            child = OxmlElement('w:' + name)
            child.set(qn('w:val'), value)
            node.append(child)
        abstract.append(node)
    numbering = doc.part.numbering_part.element
    numbering.insert(0, abstract)
    num, ref = OxmlElement('w:num'), OxmlElement('w:abstractNumId')
    num.set(qn('w:numId'), '42')
    ref.set(qn('w:val'), '42')
    num.append(ref)
    if override is not None:
        level, start = OxmlElement('w:lvlOverride'), OxmlElement('w:startOverride')
        level.set(qn('w:ilvl'), '0')
        start.set(qn('w:val'), str(override))
        level.append(start)
        num.append(level)
    numbering.append(num)


def auto_heading(doc, text, level=0):
    p = doc.add_paragraph(text, style='Heading ' + str(level + 1))
    num = p._p.get_or_add_pPr().get_or_add_numPr()
    num.get_or_add_numId().val, num.get_or_add_ilvl().val = 42, level
    return p


class AuditRecheckTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root, self.sequence = Path(temp.name), 0

    def doc(self):
        doc = Document()
        doc.add_paragraph('ХОД РАБОТЫ')
        return doc

    def format(self, doc, **kwargs):
        self.sequence += 1
        source, target = (self.root / f'{self.sequence}-{name}.docx' for name in ('source', 'out'))
        doc.save(source)
        original = source.read_bytes()
        report = process_docx_document(str(source), str(target), work_type=kwargs.pop('work_type', 'lab'),
                                       update_word=False, **kwargs)
        self.assertEqual(source.read_bytes(), original)
        return Document(target), report

    def table(self, doc, value='Значение'):
        table = doc.add_table(rows=2, cols=1)
        table.cell(0, 0).text, table.cell(1, 0).text = 'Показатель', value
        return table

    def picture(self, paragraph):
        return paragraph.add_run().add_picture(BytesIO(picture_bytes()), width=Mm(20))

    def test_picture_between_similar_tables_is_preserved(self):
        doc = self.doc()
        self.table(doc, 'Первый набор')
        self.picture(doc.add_paragraph())
        self.table(doc, 'Второй набор')
        out, _ = self.format(doc)
        self.assertEqual(len(out.tables), 2)
        self.assertEqual(len(out.inline_shapes), 1)
        self.assertEqual(doc._element.xpath('.//a:blip/@r:embed'), out._element.xpath('.//a:blip/@r:embed'))
        again, _ = self.format(out)
        self.assertEqual(len(again.tables), 2)
        self.assertEqual(len(again.inline_shapes), 1)

    def test_matching_headers_without_continuation_do_not_merge_tables(self):
        doc = self.doc()
        self.table(doc, 'Первый')
        doc.add_paragraph('')
        self.table(doc, 'Второй')
        merge_split_tables(doc)
        self.assertEqual(len(doc.tables), 2)

    def test_continuation_merges_plain_headers_and_preserves_data_picture(self):
        doc = self.doc()
        self.table(doc, 'Первый')
        doc.add_paragraph('Продолжение таблицы 1')
        second = self.table(doc, 'Второй')
        self.picture(second.cell(1, 0).paragraphs[0])
        merge_split_tables(doc)
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual([r.cells[0].text for r in doc.tables[0].rows], ['Показатель', 'Первый', 'Второй'])
        self.assertEqual(len(doc._element.xpath('.//w:drawing')), 1)

    def test_section_and_bookmark_between_parts_survive(self):
        for kind in ('section', 'bookmark', 'field'):
            with self.subTest(kind=kind):
                doc = self.doc()
                self.table(doc)
                if kind == 'section':
                    doc.add_section(WD_SECTION_START.NEW_PAGE)
                else:
                    paragraph = doc.add_paragraph()
                    node = OxmlElement('w:bookmarkStart' if kind == 'bookmark' else 'w:fldSimple')
                    if kind == 'bookmark':
                        node.set(qn('w:id'), '42')
                        node.set(qn('w:name'), 'part_boundary')
                    else:
                        node.set(qn('w:instr'), ' PAGE ')
                    paragraph._p.append(node)
                doc.add_paragraph('Продолжение таблицы 1')
                self.table(doc)
                before = doc._element.xml
                merge_split_tables(doc)
                self.assertEqual(doc._element.xml, before)

    def test_protected_repeated_header_is_not_discarded(self):
        doc = self.doc()
        self.table(doc)
        doc.add_paragraph('Продолжение таблицы 1')
        second = self.table(doc)
        self.picture(second.cell(0, 0).paragraphs[0])
        merge_split_tables(doc)
        self.assertEqual(len(doc.tables), 2)
        self.assertEqual(len(doc._element.xpath('.//w:drawing')), 1)

    def test_mismatched_continuation_number_does_not_merge_tables(self):
        doc = self.doc()
        doc.add_paragraph('Таблица 1 - Первый набор')
        self.table(doc)
        doc.add_paragraph('Продолжение таблицы 2')
        self.table(doc)
        merge_split_tables(doc)
        self.assertEqual(len(doc.tables), 2)

    def test_explicit_and_automatic_heading_in_one_sequence_continue(self):
        doc = self.doc()
        heading_numbering(doc)
        auto_heading(doc, '1 Теория')
        auto_heading(doc, 'Практика')
        out, _ = self.format(doc)
        self.assertIn('2 Практика', [p.text for p in out.paragraphs])

    def test_bibliography_reorder_preserves_code_in_nested_table(self):
        doc = self.doc()
        doc.add_paragraph('Сведения приведены в источнике [1].')
        outer = self.table(doc)
        inner = outer.cell(1, 0).add_table(rows=1, cols=1)
        p = inner.cell(0, 0).paragraphs[0]
        code = 'result = values [1];'
        p.add_run(code).font.name = 'Consolas'
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        doc.add_paragraph('1. Яковлев, Я. Я. Эксперимент. Москва : Наука, 2020. 120 с.')
        doc.add_paragraph('2. Абрамов, А. А. Методика. Москва : Наука, 2021. 120 с.')
        out, report = self.format(doc, bib_reorder='alpha')
        self.assertIn(code, [''.join(p.xpath('.//w:t/text()')) for p in out._element.xpath('.//w:p')])
        self.assertTrue(any('источнике [2]' in p.text for p in out.paragraphs))
        self.assertTrue(any('перестроен' in f for f in report.auto_fixed))
        again, _ = self.format(out, bib_reorder='alpha')
        self.assertIn(code, [''.join(p.xpath('.//w:t/text()')) for p in again._element.xpath('.//w:p')])

    def test_heading_start_override_and_reference_survive(self):
        doc = self.doc()
        doc.add_paragraph('См. раздел 2.')
        doc.add_paragraph('1 Теория', style='Heading 1')
        heading_numbering(doc, override=2)
        auto_heading(doc, 'Практика')
        out, report = self.format(doc)
        self.assertIn('2 Практика', [p.text for p in out.paragraphs])
        self.assertIn('См. раздел 2.', [p.text for p in out.paragraphs])
        self.assertFalse(any('дубликат' in w for w in report.warnings))
        again, _ = self.format(out)
        self.assertIn('2 Практика', [p.text for p in again.paragraphs])

    def test_heading_level_starts_are_retained(self):
        doc = self.doc()
        heading_numbering(doc, starts=(2, 3))
        auto_heading(doc, 'Теория')
        auto_heading(doc, 'Методика', level=1)
        auto_heading(doc, 'Проверка', level=1)
        auto_heading(doc, 'Практика')
        auto_heading(doc, 'Результат', level=1)
        out, _ = self.format(doc)
        headings = [p.text for p in out.paragraphs if p.style.name.startswith('Heading')]
        self.assertEqual(headings[1:], ['2 Теория', '2.3 Методика', '2.4 Проверка', '3 Практика', '3.3 Результат'])

    def test_body_after_finished_title_is_formatted_without_known_heading(self):
        doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
        body_text = 'Описание проведенного эксперимента'
        p = doc.add_paragraph(body_text)
        p.paragraph_format.page_break_before = True
        p.paragraph_format.line_spacing, p.paragraph_format.space_after = 2, Pt(18)
        p.add_run(' с результатами.').font.size = Pt(22)
        out, report = self.format(doc)
        p, zone, _, _ = next(item for item in analyze_document_zones(out, 'lab') if item[0].text.startswith(body_text))
        self.assertEqual(zone.value, 'BODY')
        self.assertEqual(p.paragraph_format.line_spacing, 1)
        self.assertAlmostEqual(p.paragraph_format.first_line_indent.mm, 12.5, delta=.1)
        self.assertTrue(all(r.font.size.pt == 14 for r in p.runs if r.text))
        self.assertFalse(any('ОСНОВНАЯ ЧАСТЬ' in e for e in report.errors))

    def test_assignment_after_city_stays_protected(self):
        doc = build_title_page_doc('bachelor', TITLE_DEFINITIONS['bachelor'])
        doc.add_paragraph('ЗАДАНИЕ НА ВЫПУСКНУЮ КВАЛИФИКАЦИОННУЮ РАБОТУ')
        p = doc.add_paragraph('Состав задания и подписи')
        p.runs[0].font.size = Pt(12)
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Основной текст работы.')
        out, _ = self.format(doc, work_type='bachelor')
        p = next(p for p in out.paragraphs if p.text == 'Состав задания и подписи')
        self.assertEqual(p.runs[0].font.size.pt, 12)

    def test_body_table_immediately_after_title_is_formatted_and_counted(self):
        doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
        table = self.table(doc)
        table.cell(0, 0).paragraphs[0].runs[0].font.size = Pt(22)
        doc.add_paragraph('Описание данных без служебного заголовка.')
        out, report = self.format(doc)
        self.assertEqual(report.stats['tables_count'], 1)
        self.assertEqual(out.tables[-1].cell(0, 0).paragraphs[0].runs[0].font.size.pt, 12)
        self.assertTrue(any(p.text.startswith('Таблица 1') for p in out.paragraphs))

    def test_assignment_in_table_after_city_keeps_original_font(self):
        doc = build_title_page_doc('bachelor', TITLE_DEFINITIONS['bachelor'])
        table = doc.add_table(rows=1, cols=1)
        table.cell(0, 0).text = 'ЗАДАНИЕ НА ВЫПУСКНУЮ РАБОТУ'
        table.cell(0, 0).paragraphs[0].runs[0].font.size = Pt(11)
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Текст работы.')
        out, _ = self.format(doc, work_type='bachelor')
        paragraph = next(p for t in out.tables for r in t.rows for c in r.cells for p in c.paragraphs
                         if p.text.startswith('ЗАДАНИЕ НА'))
        self.assertEqual(paragraph.runs[0].font.size.pt, 11)

    def test_plain_document_without_title_is_formatted(self):
        doc = Document()
        p = doc.add_paragraph('Описание проведенного эксперимента.')
        p.runs[0].font.size, p.paragraph_format.line_spacing = Pt(22), 2
        out, _ = self.format(doc)
        self.assertEqual(out.paragraphs[0].runs[0].font.size.pt, 14)
        self.assertEqual(out.paragraphs[0].paragraph_format.line_spacing, 1)

    def test_unstructured_body_starts_new_page_after_finished_title(self):
        doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
        doc.add_paragraph('Описание эксперимента без ручного разрыва.')
        out, _ = self.format(doc)
        body = next(p for p in out.paragraphs if p.text.startswith('Описание эксперимента'))
        self.assertTrue(body.paragraph_format.page_break_before)

    def test_lab_body_does_not_require_numbered_chapters(self):
        doc = self.doc()
        doc.add_paragraph('Эксперимент выполнен, получены результаты.')
        doc.add_paragraph('ВЫВОДЫ')
        doc.add_paragraph('Цель достигнута.')
        _, report = self.format(doc)
        self.assertFalse(any('ОСНОВНАЯ ЧАСТЬ' in e for e in report.errors))

    def test_reference_heading_aliases_open_reference_zone(self):
        for heading in ('СПИСОК ИСТОЧНИКОВ', 'СПИСОК ЛИТЕРАТУРЫ', 'БИБЛИОГРАФИЧЕСКИЙ СПИСОК'):
            with self.subTest(heading=heading):
                doc = self.doc()
                doc.add_paragraph('Сведения из источника [1].')
                doc.add_paragraph(heading)
                doc.add_paragraph('1. Иванов, И. И. Книга. Москва : Наука, 2020. 100 с.')
                out, report = self.format(doc)
                self.assertEqual(report.stats['sources_count'], 1)
                self.assertTrue(any(p.text == 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ' for p in out.paragraphs))

    def test_where_question_stays_ordinary_prose(self):
        doc = self.doc()
        question = 'Где хранится результат вычисления?'
        doc.add_paragraph(question)
        out, _ = self.format(doc)
        p = next(p for p in out.paragraphs if p.text.startswith('Где'))
        self.assertEqual(p.text, question)
        self.assertAlmostEqual(p.paragraph_format.first_line_indent.mm, 12.5, delta=.1)

    def test_inline_math_variable_is_not_numbered(self):
        doc = self.doc()
        p = doc.add_paragraph('Изменение переменной ')
        math = equation(p)
        before = tostring(math, method='c14n')
        p.add_run(' приводит к увеличению результата.')
        out, report = self.format(doc)
        p = next(p for p in out.paragraphs if p._p.xpath('.//m:oMath'))
        self.assertNotIn('(1)', p.text)
        self.assertEqual(tostring(p._p.xpath('.//m:oMath')[0], method='c14n'), before)
        self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertFalse(any('Формуле добавлен номер' in f for f in report.auto_fixed))
        again, _ = self.format(out)
        self.assertNotIn('(1)', ''.join(p.text for p in again.paragraphs))

    def test_inline_expression_requires_review_without_rewriting_prose(self):
        doc = self.doc()
        p = doc.add_paragraph('При значении ')
        equation(p, 'a+b')
        p.add_run(' следует принять другой результат.')
        out, report = self.format(doc)
        self.assertEqual(report.checks['Формулы: отдельные строки']['status'], 'needs_review')
        self.assertFalse(any('(1)' in p.text for p in out.paragraphs))

    def test_explicit_false_hidden_is_visible_and_inherited_true_is_reported(self):
        doc = self.doc()
        style = doc.styles.add_style('Hidden style', WD_STYLE_TYPE.CHARACTER)
        style.font.hidden = True
        run = doc.add_paragraph().add_run('Обычный видимый текст.')
        run.style, run.font.hidden = style, False
        out, report = self.format(doc)
        self.assertFalse(any('скрытый/невидимый' in e for e in report.errors))
        next(p for p in out.paragraphs if p.text == run.text).runs[0].font.hidden = None
        checked = validate_document(out, analyze_document_zones(out, 'lab'), 'lab')
        self.assertTrue(any('скрытый/невидимый' in e for e in checked.errors))
        self.assertFalse(any('накрутки' in e for e in checked.errors))

    def test_style_hidden_toggles_can_cancel_each_other(self):
        doc = self.doc()
        parent = doc.styles.add_style('Hidden base', WD_STYLE_TYPE.PARAGRAPH)
        parent.font.hidden = True
        child = doc.styles.add_style('Visible child', WD_STYLE_TYPE.PARAGRAPH)
        child.base_style = parent
        child.font.hidden = True
        doc.add_paragraph('Видимый текст после двух переключений.', style=child)
        checked = validate_document(doc, analyze_document_zones(doc, 'lab'), 'lab')
        self.assertFalse(any('скрытый/невидимый' in e for e in checked.errors))

    def test_manual_contents_gets_sentence_case_and_hanging_indents(self):
        doc = Document()
        doc.add_paragraph('СОДЕРЖАНИЕ')
        for text in ('1 ЭКСПЕРИМЕНТ\t2', '1.1 АРХИТЕКТУРА SQL И СУБД\t3'):
            p = doc.add_paragraph(text)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.left_indent, p.paragraph_format.first_line_indent = Mm(30), Mm(12.5)
        doc.add_paragraph('1 Эксперимент', style='Heading 1')
        doc.add_paragraph('1.1 Архитектура SQL и СУБД', style='Heading 2')
        out, _ = self.format(doc)
        entries = [p for p in out.paragraphs if '\t' in p.text]
        self.assertEqual([p.text for p in entries], ['1 Эксперимент\t2', '1.1 Архитектура SQL и СУБД\t3'])
        for level, p in enumerate(entries):
            self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.LEFT)
            pf = p.paragraph_format
            self.assertLess(pf.first_line_indent, 0)
            self.assertAlmostEqual((pf.left_indent + pf.first_line_indent) / 36000, level * 5, delta=.1)
        again, _ = self.format(out)
        self.assertEqual([p.text for p in again.paragraphs if '\t' in p.text], [p.text for p in entries])

    def test_tall_picture_fits_height_with_caption_and_keeps_aspect(self):
        doc = self.doc()
        doc.add_paragraph('См. рисунок 1.')
        picture = self.picture(doc.add_paragraph())
        picture.width, picture.height = Mm(40), Mm(300)
        doc.add_paragraph('Рисунок 1 – Длинный снимок экрана')
        out, _ = self.format(doc)
        result = out.inline_shapes[0]
        self.assertLess(result.height.mm, 240)
        self.assertAlmostEqual(result.width / result.height, 40 / 300, places=5)
        again, _ = self.format(out)
        self.assertEqual((again.inline_shapes[0].width, again.inline_shapes[0].height), (result.width, result.height))

    def test_autocaption_does_not_precede_existing_smaller_number(self):
        doc = self.doc()
        self.table(doc, 'Первый набор')
        doc.add_paragraph('Таблица 1 – Второй набор')
        self.table(doc, 'Второй набор')
        out, report = self.format(doc)
        captions = [p.text for p in out.paragraphs if p.text.startswith('Таблица')]
        self.assertEqual(len(captions), 1)
        self.assertTrue(captions[0].startswith('Таблица 1'))
        self.assertTrue(any('далее уже есть' in w for w in report.warnings))
        self.assertEqual(len(out.tables), 2)

    def test_figure_autocaption_before_existing_number_requires_review(self):
        doc = self.doc()
        self.picture(doc.add_paragraph())
        doc.add_paragraph('Следующий результат относится к отдельному опыту.')
        self.picture(doc.add_paragraph())
        doc.add_paragraph('Рисунок 1 – Второй результат')
        out, report = self.format(doc)
        captions = [p.text for p in out.paragraphs if p.text.startswith('Рисунок')]
        self.assertEqual(len(captions), 1)
        self.assertTrue(captions[0].startswith('Рисунок 1'))
        self.assertTrue(any('далее уже есть' in w for w in report.warnings))
        self.assertEqual(len(out.inline_shapes), 2)

    def test_future_textbox_caption_is_not_preceded_by_larger_number(self):
        from tests.test_remaining_compliance import textbox_caption
        doc = self.doc()
        self.picture(doc.add_paragraph())
        doc.add_paragraph('Далее показан отдельный результат.')
        textbox_caption(doc)
        out, report = self.format(doc)
        self.assertFalse(any(p.text.startswith('Рисунок 2') for p in out.paragraphs))
        self.assertTrue(any('далее уже есть' in w for w in report.warnings))


if __name__ == '__main__':
    unittest.main()
