"""Интеграция закреплённых строк титула с заменой и повторной обработкой."""
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.text.paragraph import Paragraph

from sto.classifier import analyze_document_zones
from sto.formatter import format_paragraphs, process_docx_document, replace_title_page
from sto.title_data import RE_CITY_YEAR
from sto.title_layout import pin_title_city_year, pin_title_line, ensure_title_anchor, is_title_anchor, normalize_title_city_via_word
from sto.xml_helpers import PPR_ELEMENT_ORDER


def title_template(kind='lab', reserve_pt=0):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin, section.right_margin = Mm(25), Mm(15)
    section.top_margin = section.bottom_margin = Mm(20)
    for value in (
        'МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ',
        'Федеральное государственное бюджетное образовательное учреждение\nвысшего образования',
        '«Сибирский государственный университет науки и технологий\nимени академика М.Ф. Решетнева»',
        'ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ' if kind == 'lab' else 'ОТЧЕТ О ПРАКТИЧЕСКОЙ РАБОТЕ',
    ):
        doc.add_paragraph(value)
    table = doc.add_table(rows=2, cols=3)
    table.cell(0, 0).text, table.cell(1, 0).text = 'Обучающийся', 'Преподаватель'
    city = doc.add_paragraph('Красноярск 2026')
    pin_title_city_year(city, section, reserve_pt=reserve_pt)
    return doc


class TitleLayoutTests(unittest.TestCase):
    def test_title_replacement_keeps_body_table_before_first_body_paragraph(self):
        for padding in (0, 40):
            with self.subTest(padding=padding):
                doc = Document()
                for text in ('МИНИСТЕРСТВО', 'УНИВЕРСИТЕТ'):
                    doc.add_paragraph(text)
                for _ in range(padding):
                    doc.add_paragraph()
                doc.add_paragraph('Красноярск 2024')
                doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Уникальные данные основной части'
                doc.add_paragraph('ВВЕДЕНИЕ')
                doc.add_paragraph('Основной текст после таблицы.')
                replace_title_page(doc, 'lab')
                body_table = next(table for table in doc.tables
                                  if table.cell(0, 0).text == 'Уникальные данные основной части')
                body = doc._body._element
                city = next(p for p in doc.paragraphs if p.text == 'Красноярск 2024')
                intro = next(p for p in doc.paragraphs if p.text == 'ВВЕДЕНИЕ')
                self.assertLess(body.index(city._p), body.index(body_table._tbl))
                self.assertLess(body.index(body_table._tbl), body.index(intro._p))
                before_table = body_table._tbl.getprevious()
                self.assertEqual(before_table.tag, qn('w:p'))
                self.assertTrue(Paragraph(before_table, doc._body).paragraph_format.page_break_before)
                self.assertIn('Основной текст после таблицы.', [p.text for p in doc.paragraphs])

    def test_standalone_title_replacement_uses_requested_form(self):
        doc = title_template()
        replace_title_page(doc, 'control')
        self.assertIn('КОНТРОЛЬНАЯ РАБОТА', [p.text for p in doc.paragraphs])
        self.assertNotIn('ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ', [p.text for p in doc.paragraphs])
        self.assertEqual(sum(RE_CITY_YEAR.fullmatch(p.text) is not None for p in doc.paragraphs), 1)
        self.assertFalse(any(p.paragraph_format.page_break_before for p in doc.paragraphs))

    def test_unrecognized_title_boundary_preserves_all_body_content(self):
        doc = Document()
        for text in ('Обычный текст без обозначенного титула.', 'Продолжение текста.'):
            doc.add_paragraph(text)
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Данные автора'
        before = doc._body._element.xml
        replace_title_page(doc, 'lab')
        self.assertEqual(doc._body._element.xml, before)

    def test_framed_consultant_note_after_city_is_replaced_with_title(self):
        from sto.templates_generator import TITLE_DEFINITIONS, build_title_page_doc
        doc = build_title_page_doc('bachelor', TITLE_DEFINITIONS['bachelor'])
        city = next(p for p in doc.paragraphs if RE_CITY_YEAR.fullmatch(p.text))
        note = next(p for p in doc.paragraphs if p.text.startswith('* Указываются'))
        city._p.addnext(note._p)
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Сохранить основную часть.')
        replace_title_page(doc, 'bachelor')
        self.assertEqual(sum(p.text.startswith('* Указываются') for p in doc.paragraphs), 1)
        intro = next(p for p in doc.paragraphs if p.text == 'ВВЕДЕНИЕ')
        self.assertTrue(intro.paragraph_format.page_break_before)
        self.assertIn('Сохранить основную часть.', [p.text for p in doc.paragraphs])

    def test_multiword_and_long_city_names_remain_bottom_lines(self):
        for city in ('Нижний Новгород', 'Петропавловск-Камчатский', 'Санкт-Петербург', 'Ростов-на-Дону'):
            with self.subTest(city=city):
                doc = title_template()
                paragraph = doc.paragraphs[-1]
                paragraph.text = f'г. {city}, 2026 г.'
                for frame in paragraph._p.xpath('./w:pPr/w:framePr'):
                    frame.getparent().remove(frame)
                self.assertIsNotNone(RE_CITY_YEAR.fullmatch(paragraph.text))
                format_paragraphs(doc, analyze_document_zones(doc), work_type='lab')
                self.assertEqual(paragraph.text, f'г. {city}, 2026 г.')
                self.assertTrue(paragraph._p.xpath('./w:pPr/w:framePr'))
                self.assertEqual(paragraph.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        for text in ('Автор: Нижний Новгород 2026', 'Нижний Новгород', 'Сведения в 2026 году'):
            self.assertIsNone(RE_CITY_YEAR.fullmatch(text))

    def test_city_is_plain_text_with_page_frame_and_ordered_properties(self):
        doc = title_template(reserve_pt=22)
        city, section = doc.paragraphs[-1], doc.sections[0]
        bookmark = OxmlElement('w:bookmarkStart')
        bookmark.set(qn('w:id'), '42')
        city._p.append(bookmark)
        frame = city._p.find('./' + qn('w:pPr') + '/' + qn('w:framePr'))
        self.assertEqual(city.text, 'Красноярск 2026')
        self.assertEqual(frame.get(qn('w:y')), str(round((section.page_height - section.bottom_margin - Pt(40)) / 635)))
        self.assertEqual(frame.get(qn('w:w')), str(round((section.page_width - section.left_margin - section.right_margin) / 635)))
        self.assertEqual(frame.get(qn('w:hAnchor')), 'page')
        self.assertEqual(frame.get(qn('w:vAnchor')), 'page')
        self.assertEqual(frame.get(qn('w:wrap')), 'none')
        before = dict(frame.attrib)
        pin_title_city_year(city, section)
        self.assertEqual(dict(city._p.xpath('./w:pPr/w:framePr')[0].attrib), before)
        self.assertEqual(city._p.xpath('./w:bookmarkStart/@w:id'), ['42'])
        self.assertFalse(city.paragraph_format.keep_with_next)
        self.assertFalse(city.paragraph_format.keep_together)
        self.assertFalse(city._p.xpath('./w:pPr/w:pageBreakBefore'))
        self.assertEqual(city.runs[0].font.size, Pt(14))
        positions = [PPR_ELEMENT_ORDER.index(child.tag) for child in city._p.pPr]
        self.assertEqual(positions, sorted(positions))
        self.assertFalse(doc._element.xpath('.//w:txbxContent | .//w:drawing'))

    def test_anchor_stays_before_body_break_and_is_not_duplicated(self):
        doc = title_template()
        city = doc.paragraphs[-1]
        body = doc.add_paragraph('ЦЕЛЬ РАБОТЫ')
        body.paragraph_format.page_break_before = True
        first = ensure_title_anchor(city)
        second = ensure_title_anchor(city)
        self.assertIs(first._p, second._p)
        self.assertIs(city._p.getnext(), first._p)
        self.assertIs(first._p.getnext(), body._p)
        self.assertEqual(first.text, '')
        self.assertEqual(first.paragraph_format.line_spacing, Pt(1))
        self.assertTrue(is_title_anchor(first))
        self.assertFalse(is_title_anchor(body))
        self.assertTrue(body.paragraph_format.page_break_before)

    def test_section_break_moves_from_city_to_anchor_and_remains_single(self):
        doc = title_template()
        city = doc.paragraphs[-1]
        university = doc.paragraphs[2]
        university.text = '«Сибирский государственный университет науки и технологий'
        name = doc.add_paragraph('имени академика М.Ф. Решетнева»')
        university._p.addnext(name._p)
        doc.add_section()
        original_break = doc.paragraphs[-1]._p
        city._p.get_or_add_pPr().append(original_break.pPr.sectPr)
        original_break.getparent().remove(original_break)
        body = doc.add_paragraph('Тема: проверка размещения титульного листа.')
        body.paragraph_format.page_break_before = True

        with TemporaryDirectory() as directory:
            source = Path(directory) / 'source.docx'
            doc.save(source)
            for index in range(2):
                target = Path(directory) / f'pass-{index}.docx'
                process_docx_document(str(source), str(target), work_type='lab', update_word=False)
                source = target
                output = Document(target)
                city = next(p for p in output.paragraphs if p.text == 'Красноярск 2026')
                anchor = city._p.getnext()
                self.assertFalse(city._p.xpath('./w:pPr/w:sectPr'))
                self.assertTrue(city._p.xpath('./w:pPr/w:framePr'))
                self.assertTrue(is_title_anchor(anchor))
                self.assertTrue(anchor.xpath('./w:pPr/w:sectPr'))
                self.assertEqual(len(output.sections), 2)
                self.assertEqual(sum(is_title_anchor(p) for p in output.paragraphs), 1)
                self.assertFalse(output.paragraphs[-1].paragraph_format.page_break_before)
                lines = output.paragraphs[2:4]
                self.assertEqual([p.text for p in lines], [
                    '«Сибирский государственный университет науки и технологий', 'имени академика М.Ф. Решетнева»'])
                self.assertTrue(all(r.bold and r.font.size == Pt(14) for p in lines for r in p.runs if r.text))

    def test_note_frame_keeps_its_small_font(self):
        doc = title_template()
        note = doc.add_paragraph('* Консультанты по разделам работы')
        note.runs[0].font.size = Pt(9)
        section = doc.sections[0]
        pin_title_line(note, section, section.page_height - section.bottom_margin - Pt(10),
                       alignment=WD_ALIGN_PARAGRAPH.LEFT, height_pt=10)
        frame = note._p.xpath('./w:pPr/w:framePr')[0]
        self.assertEqual(note.runs[0].font.size, Pt(9))
        self.assertEqual(note.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertEqual(frame.get(qn('w:h')), '200')

    def test_full_pass_keeps_standalone_header_breaks_city_frame_and_metadata(self):
        with TemporaryDirectory() as folder:
            source, output = Path(folder) / 'source.docx', Path(folder) / 'output.docx'
            doc = title_template(reserve_pt=22)
            doc.core_properties.title = 'Исходные метаданные'
            doc.sections[0].header.paragraphs[0].text = 'Пользовательский верхний колонтитул'
            header_texts = [p.text for p in doc.paragraphs[:3]]
            frame_y = doc.paragraphs[-1]._p.xpath('./w:pPr/w:framePr/@w:y')
            doc.save(source)
            process_docx_document(str(source), str(output), work_type='lab', update_word=False)
            result = Document(output)
            self.assertEqual([p.text for p in result.paragraphs[:3]], header_texts)
            city = next(p for p in result.paragraphs if p.text == 'Красноярск 2026')
            self.assertEqual(city._p.xpath('./w:pPr/w:framePr/@w:y'), frame_y)
            self.assertEqual(result.core_properties.title, 'Исходные метаданные')
            self.assertEqual(result.sections[0].header.paragraphs[0].text, 'Пользовательский верхний колонтитул')
            self.assertFalse(any(p.paragraph_format.page_break_before for p in result.paragraphs))

    def test_mixed_author_paragraph_is_not_turned_into_city_frame(self):
        doc = Document()
        paragraph = doc.add_paragraph('Студент: Иванов И.И.\nКрасноярск 2026')
        format_paragraphs(doc, analyze_document_zones(doc), work_type='lab')
        self.assertEqual(paragraph.text, 'Студент: Иванов И.И.\nКрасноярск 2026')
        self.assertFalse(paragraph._p.xpath('./w:pPr/w:framePr'))

    def test_dp_replacement_uses_the_dedicated_diploma_project_form(self):
        doc = Document()
        for text in ('МИНИСТЕРСТВО', 'УНИВЕРСИТЕТ', 'Красноярск 2024', 'ВВЕДЕНИЕ', 'Текст введения.'):
            doc.add_paragraph(text)
        replace_title_page(doc, 'dp')
        self.assertIn('Вид ВКР: дипломный проект', [p.text for p in doc.paragraphs])
        self.assertNotIn('Вид ВКР: дипломная работа', [p.text for p in doc.paragraphs])
        self.assertTrue(next(p for p in doc.paragraphs if p.text == 'ВВЕДЕНИЕ').paragraph_format.page_break_before)

    def test_replaced_lab_boundary_survives_processing_and_reload(self):
        for kind in ('lab', 'prac'):
            for heading in ('ЦЕЛЬ РАБОТЫ', '1 ОСНОВНАЯ ЧАСТЬ'):
                with self.subTest(kind=kind, heading=heading), TemporaryDirectory() as folder:
                    doc = Document()
                    for text in ('МИНИСТЕРСТВО', 'УНИВЕРСИТЕТ', 'Работу выполнил: Иванов И.И.',
                                 'Работу проверил: Петров П.П.', 'Красноярск 2019', heading,
                                 'Текст основной части.', 'ХОД РАБОТЫ', 'Продолжение работы.'):
                        doc.add_paragraph(text)
                    with patch('sto.formatter.Document', return_value=title_template(kind)):
                        replace_title_page(doc, kind)
                    source, output, again = (Path(folder) / name for name in ('source.docx', 'output.docx', 'again.docx'))
                    doc.save(source)
                    for incoming, outgoing in ((source, output), (output, again)):
                        process_docx_document(str(incoming), str(outgoing), work_type=kind, update_word=False)
                        result = Document(outgoing)
                        first = next(p for p in result.paragraphs if p.text.upper() == heading)
                        later = next(p for p in result.paragraphs if p.text == 'ХОД РАБОТЫ')
                        city = next(p for p in result.paragraphs if p.text == 'Красноярск 2019')
                        self.assertTrue(first.paragraph_format.page_break_before)
                        self.assertFalse(later.paragraph_format.page_break_before)
                        self.assertTrue(city._p.xpath('./w:pPr/w:framePr'))
                        names = [cell.text for table in result.tables for row in table.rows for cell in row.cells]
                        self.assertIn('Иванов И.И.', names)
                        self.assertIn('Петров П.П.', names)


class WordTitleCityTests(unittest.TestCase):
    def test_word_finds_old_or_placeholder_year_after_many_table_paragraphs_without_squeezing(self):
        for value in ('Красноярск 2019', 'г. Красноярск, 20__ г.'):
            with self.subTest(value=value):
                paragraphs = [SimpleNamespace(Range=SimpleNamespace(Text='\r', Delete=Mock())) for _ in range(50)]
                paragraph = SimpleNamespace(Range=SimpleNamespace(
                    Text=value + '\r', Frames=SimpleNamespace(Count=1),
                    ParagraphFormat=SimpleNamespace(SpaceBefore=17, SpaceAfter=19), Delete=Mock()))
                paragraphs.append(paragraph)
                collection = Mock(side_effect=lambda i: paragraphs[i - 1])
                collection.Count = len(paragraphs)
                normalize_title_city_via_word(SimpleNamespace(Paragraphs=collection))
                self.assertEqual(collection.call_args.args, (51,))
                self.assertEqual(paragraph.Range.ParagraphFormat.SpaceBefore, 17)
                self.assertEqual(paragraph.Range.ParagraphFormat.SpaceAfter, 19)
                for item in paragraphs:
                    item.Range.Delete.assert_not_called()

    def test_word_does_not_match_date_in_author_line_or_search_past_body_heading(self):
        paragraphs = [SimpleNamespace(Range=SimpleNamespace(Text=value)) for value in (
            'Автор: Красноярск 2026\r', 'ВВЕДЕНИЕ\r', 'Красноярск 2026\r')]
        collection = Mock(side_effect=lambda i: paragraphs[i - 1])
        collection.Count = len(paragraphs)
        normalize_title_city_via_word(SimpleNamespace(Paragraphs=collection))
        self.assertEqual(collection.call_count, 2)


if __name__ == '__main__':
    unittest.main()
