"""Опциональная проверка на установленном Microsoft Word, не эмуляция COM.

Windows: set STO_WORD_INTEGRATION=1, затем python -m unittest tests.test_word_integration -v
"""
import os
import base64
import sys
import tempfile
from pathlib import Path
import unittest
from contextlib import contextmanager, nullcontext
from types import SimpleNamespace

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from sto.formatter import process_docx_document
from sto.word_layout import configure_word_automation
from tests.word_test_helpers import find_word_paragraph, word_paragraph_text_range


@unittest.skipUnless(sys.platform == 'win32' and os.environ.get('STO_WORD_INTEGRATION') == '1',
                     'Нужен Microsoft Word на Windows и STO_WORD_INTEGRATION=1')
class WordIntegrationTests(unittest.TestCase):
    def test_a4_bullets_and_a3_table_on_following_page(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'mixed-pages.docx', Path(folder) / 'mixed-pages-out.docx'
            doc = Document()
            doc.sections[0].page_width, doc.sections[0].page_height = Mm(297), Mm(420)
            doc.add_paragraph('Измерения приведены в таблице 1.')
            item = doc.add_paragraph('Снятие показаний', style='List Bullet')
            item.paragraph_format.left_indent = Mm(8)
            item.paragraph_format.first_line_indent = Mm(-3)
            doc.add_paragraph('– Запись результата', style='List Bullet')
            doc.add_page_break()
            doc.add_paragraph('Таблица 1 – Результаты')
            table = doc.add_table(rows=2, cols=1)
            table.cell(0, 0).text = 'Показатель'
            table.cell(1, 0).text = '24,5'
            doc.save(source)
            process_docx_document(str(source), str(output), update_word=False)
            with self.open_in_word(output) as opened:
                opened.Repaginate()
                self.assertEqual(int(opened.Sections.Count), 2)
                for index, (width, height) in enumerate(((210, 297), (297, 420)), 1):
                    page = opened.Sections(index).PageSetup
                    self.assertAlmostEqual(float(page.PageWidth) * 25.4 / 72, width, delta=1)
                    self.assertAlmostEqual(float(page.PageHeight) * 25.4 / 72, height, delta=1)
                for text in ('Снятие показаний', 'Запись результата'):
                    paragraph = find_word_paragraph(opened, text)
                    self.assertEqual(paragraph.Range.ListFormat.ListString.strip(), '–')
                    self.assertAlmostEqual(float(paragraph.Format.LeftIndent), 0, delta=.25)
                    self.assertAlmostEqual(float(paragraph.Format.FirstLineIndent), Mm(12.5).pt, delta=.25)
                caption = find_word_paragraph(opened, 'Таблица 1')
                self.assertEqual(int(caption.Range.Information(3)), 2)
                self.assertEqual(int(opened.Tables(1).Range.Information(3)), 2)

    def test_field_title_inherited_code_and_mixed_formula_in_word(self):
        from docx.enum.style import WD_STYLE_TYPE
        from tests.test_document_preservation_regressions import equation
        from tests.test_document_pipeline_regressions import content_control
        with self.document_folder() as folder:
            source, output = Path(folder) / 'fields-source.docx', Path(folder) / 'fields-output.docx'
            doc = Document()
            doc.add_paragraph('МИНИСТЕРСТВО НАУКИ')
            doc.add_paragraph('ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ')
            content_control(doc.add_paragraph(), 'Красноярск 2026')
            body = doc.add_paragraph('Описание проведенного опыта. См. источник [1].')
            body.runs[0].font.size, body.paragraph_format.line_spacing = Pt(22), 2
            equation(doc.add_paragraph('Re = '), 'v·d/ν')
            doc.add_paragraph('Таблица 1 – Листинг')
            table = doc.add_table(rows=2, cols=1)
            table.cell(0, 0).text = 'Код'
            style = doc.styles.add_style('Imported Console', WD_STYLE_TYPE.PARAGRAPH)
            style.font.name = 'Consolas'
            code = table.cell(1, 0).paragraphs[0]
            code.text, code.style = 'values [1]', style
            doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
            doc.add_paragraph('1. Яковлев, Я. Я. Эксперимент. Москва : Наука, 2020. 120 с.')
            doc.add_paragraph('2. Абрамов, А. А. Методика. Москва : Наука, 2021. 120 с.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='lab',
                                           update_word=True, bib_reorder='alpha')
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertEqual(result.tables[0].cell(1, 0).text, 'values [1]')
            formula = next(p for p in result.paragraphs if p._p.xpath('.//m:oMath'))
            self.assertTrue(formula.text.rstrip().endswith('(1)'))
            self.assertTrue(result._element.xpath('.//w:sdtPr/w:tag[@w:val="city-year"]'))
            with self.open_in_word(output) as opened:
                body = find_word_paragraph(opened, 'Описание проведенного опыта')
                self.assertEqual(float(word_paragraph_text_range(body).Font.Size), 14)
                self.assertEqual(int(body.Range.Information(3)), 2)
                city = find_word_paragraph(opened, 'Красноярск')
                self.assertEqual(int(city.Range.Information(3)), 1)
                self.assertEqual(int(city.Alignment), 1)

    def test_authored_page_break_and_code_roles_survive_word_and_repeated_formatting(self):
        with self.document_folder() as folder:
            source, first, second = (Path(folder) / (name + '.docx') for name in ('source', 'alpha', 'chrono'))
            doc = Document()
            doc.add_paragraph('ХОД РАБОТЫ')
            doc.add_paragraph('Текст до авторского разрыва.')
            doc.add_page_break()
            doc.add_paragraph('Текст после авторского разрыва. См. источник [1].')
            doc.add_paragraph().add_run('body_values [1]').font.name = 'Consolas'
            table = doc.add_table(rows=2, cols=1)
            table.cell(0, 0).text = 'Код'
            table.cell(1, 0).paragraphs[0].add_run('cell_values [1]').font.name = 'Consolas'
            doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
            doc.add_paragraph('1. Яковлев, Я. Я. Эксперимент. Москва : Наука, 2020. 120 с.')
            doc.add_paragraph('2. Абрамов, А. А. Методика. Москва : Наука, 2021. 120 с.')
            doc.save(source)
            for incoming, outgoing, mode in ((source, first, 'alpha'), (first, second, 'chrono')):
                report = process_docx_document(str(incoming), str(outgoing), work_type='lab',
                                               update_word=True, bib_reorder=mode)
                self.assertTrue(report.stats['layout_checked'], report.warnings)
                result = Document(outgoing)
                self.assertEqual(result.tables[0].cell(1, 0).text, 'cell_values [1]')
                self.assertEqual(result.tables[0].cell(1, 0).paragraphs[0].style.name, 'STO Code')
                self.assertTrue(any(p.text == 'body_values [1]' and p.style.name == 'STO Code' for p in result.paragraphs))
                self.assertEqual(len(result._element.xpath('.//w:br[@w:type="page"]')), 1)
                with self.open_in_word(outgoing) as opened:
                    before = find_word_paragraph(opened, 'Текст до авторского')
                    after = find_word_paragraph(opened, 'Текст после авторского')
                    self.assertEqual(int(after.Range.Information(3)), int(before.Range.Information(3)) + 1)

    def test_tall_picture_and_caption_fit_same_physical_page(self):
        from io import BytesIO
        from tests.test_document_preservation_regressions import picture_bytes
        with self.document_folder() as folder:
            source, output = Path(folder) / 'tall-source.docx', Path(folder) / 'tall-fitted.docx'
            doc = Document()
            doc.add_paragraph('ХОД РАБОТЫ')
            doc.add_paragraph('Результат представлен на рисунке 1.')
            picture = doc.add_paragraph().add_run().add_picture(BytesIO(picture_bytes()), width=Mm(40))
            picture.height = Mm(300)
            doc.add_paragraph('Рисунок 1 – Длинный снимок экрана')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='lab', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            with self.open_in_word(output) as opened:
                image = opened.InlineShapes(1)
                caption = next(p for p in opened.Paragraphs if p.Range.Text.strip().startswith('Рисунок 1'))
                self.assertEqual(int(image.Range.Information(3)), int(caption.Range.Information(3)))
                self.assertLess(float(image.Height), 240 * 72 / 25.4)
                self.assertAlmostEqual(float(image.Width) / float(image.Height), 40 / 300, places=4)
                self.assertLessEqual(int(opened.ComputeStatistics(2)), 2)

    def test_body_symbols_pictures_and_heading_numbers_survive_word(self):
        from io import BytesIO
        from tests.test_document_preservation_regressions import picture_bytes, equation, heading_numbering, auto_heading
        from sto.templates_generator import build_title_page_doc, TITLE_DEFINITIONS
        with self.document_folder() as folder:
            source, output = Path(folder) / 'body-structure.docx', Path(folder) / 'body-structure-out.docx'
            doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
            body = doc.add_paragraph('Описание проведенного эксперимента.')
            body.runs[0].font.size = Pt(22)
            doc.add_paragraph('1 Теория', style='Heading 1')
            heading_numbering(doc, override=2)
            auto_heading(doc, 'Практика')
            prose = doc.add_paragraph('Изменение переменной ')
            equation(prose)
            prose.add_run(' приводит к увеличению результата.')
            for index in range(2):
                if index:
                    doc.add_paragraph().add_run().add_picture(BytesIO(picture_bytes()), width=Mm(20))
                table = doc.add_table(rows=2, cols=1)
                table.cell(0, 0).text = 'Показатель'
                table.cell(1, 0).text = 'Измерение ' + str(index + 1)
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='lab', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertEqual(len(result.tables), len(doc.tables))
            self.assertEqual(len(result.inline_shapes), 1)
            self.assertIn('2 Практика', [p.text for p in result.paragraphs])
            prose = next(p for p in result.paragraphs if p._p.xpath('.//m:oMath'))
            self.assertNotIn('(1)', prose.text)
            self.assertEqual(prose._p.xpath('.//m:t/text()'), ['x'])
            with self.open_in_word(output) as opened:
                body = find_word_paragraph(opened, 'Описание проведенного')
                # После сохранения Word прямой r.font.size может быть None:
                # COM возвращает фактический кегль с учётом наследования стиля.
                content = word_paragraph_text_range(body)
                self.assertEqual(float(content.Font.Size), 14)
                self.assertEqual(int(body.Range.Information(3)), 2)

    def test_complex_tables_keep_nested_rows_and_repeat_headers_in_word(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'nested-source.docx', Path(folder) / 'nested-paginated.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            doc.add_paragraph('Данные приведены в таблице 1.')
            doc.add_paragraph('Таблица 1 – Вложенные данные')
            table = doc.add_table(rows=15, cols=2)
            table.cell(0, 0).text = 'Запись'
            table.cell(0, 1).text = 'Показатели'
            table.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
            expected = []
            for index, row in enumerate(table.rows[1:], 1):
                token = f'OUTER{index:02d}'
                row.cells[0].text = token
                expected.append(token)
                nested = row.cells[1].add_table(rows=5, cols=1)
                for subindex, cell in enumerate(nested.rows, 1):
                    token = f'INNER{index:02d}X{subindex}'
                    cell.cells[0].text = token
                    expected.append(token)
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertGreater(len(result.tables), 1, report.warnings)
            self.assertTrue(any(p.text.startswith(('Продолжение таблицы 1', 'Окончание таблицы 1'))
                                for p in result.paragraphs))
            text = ''.join(result._element.xpath('.//w:t/text()'))
            for token in expected:
                self.assertEqual(text.count(token), 1, token)
            for table in result.tables:
                self.assertTrue(table.rows[0]._tr.xpath('./w:trPr/w:tblHeader'))
            with self.open_in_word(output) as opened:
                opened.Repaginate()
                self.assertGreater(int(opened.ComputeStatistics(2)), 1)
                self.assertFalse(any('Вложенная/неоднозначная' in warning for warning in report.warnings))

    def test_fit_title_reduces_spacing_without_changing_fonts_or_body(self):
        from sto.templates_generator import TITLE_DEFINITIONS, build_title_page_doc
        from sto.title_info import fill_title_info

        values = dict(unit='Институт информационных технологий', department='Кафедра систем',
                      topic='Исследование системы обработки записей',
                      student={'name': 'Миронов М.М.', 'group': 'ИС-01', 'record_book': '00123'},
                      teacher={'name': 'Орлов О.О.'})
        with self.document_folder() as folder:
            source, output = Path(folder) / 'title-overflow.docx', Path(folder) / 'title-fitted.docx'
            doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
            fill_title_info(doc, values, 'lab')
            title = next(p for p in doc.paragraphs if p._p.xpath(
                './w:bookmarkStart[@w:name="sto_title_work_title"]'))
            title.paragraph_format.space_before = Pt(400)
            title.paragraph_format.space_after = Pt(200)
            intro = doc.add_paragraph('ВВЕДЕНИЕ')
            intro.paragraph_format.page_break_before = True
            body_text = 'Исходный текст основной части сохраняется полностью.'
            doc.add_paragraph(body_text)
            doc.save(source)
            with self.open_in_word(source) as opened:
                opened.Repaginate()
                self.assertGreater(int(opened.ComputeStatistics(2)), 2)

            # Без --replace-title: искусственно большие интервалы должны
            # сохраниться до настоящей подгонки, а не исчезнуть с заменой бланка.
            report = process_docx_document(str(source), str(output), work_type='lab', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            with self.open_in_word(output) as opened:
                opened.Repaginate()
                self.assertEqual(int(opened.ComputeStatistics(2)), 2)
                title = opened.Bookmarks('sto_title_work_title').Range.Paragraphs(1)
                self.assertLess(float(title.Range.ParagraphFormat.SpaceBefore), 400)
                city = opened.Bookmarks('sto_title_city_year').Range
                self.assertEqual(int(city.Information(3)), 1)
                for paragraph in opened.Paragraphs:
                    if int(paragraph.Range.Start) >= int(city.End):
                        break
                    content = paragraph.Range.Duplicate
                    value = content.Text
                    content.End -= len(value) - len(value.rstrip('\r\x07'))
                    content.Collapse(0)
                    self.assertEqual(int(content.Information(3)), 1)
                intro = next(p for p in opened.Paragraphs if p.Range.Text.strip() == 'ВВЕДЕНИЕ')
                self.assertEqual(int(intro.Range.Information(3)), 2)
                self.assertIn(body_text, opened.Content.Text)
                for expected in (values['unit'], values['department'], values['topic'],
                                 values['student']['name'], values['teacher']['name']):
                    self.assertIn(expected, opened.Content.Text)
                for index, size in enumerate((11, 12, 14), 1):
                    content = opened.Paragraphs(index).Range.Duplicate
                    value = content.Text
                    content.End -= len(value) - len(value.rstrip('\r\x07'))
                    self.assertEqual(float(content.Font.Size), size)

    def test_json_title_values_fit_before_body_and_survive_word_update(self):
        from sto.title_info import load_title_info
        from sto.title_data import RE_CITY_YEAR

        sample = load_title_info(Path(__file__).resolve().parents[1] / 'title_info.json.example')
        with self.document_folder() as folder:
            for kind in ('lab', 'control', 'bachelor', 'practice', 'nir'):
                with self.subTest(work_type=kind):
                    source = Path(folder) / f'{kind}-json-source.docx'
                    output = Path(folder) / f'{kind}-json-result.docx'
                    doc = Document()
                    for text in ('МИНИСТЕРСТВО', 'УНИВЕРСИТЕТ', 'Красноярск 2020',
                                 'ВВЕДЕНИЕ', 'Основная часть работы.'):
                        doc.add_paragraph(text)
                    doc.save(source)
                    report = process_docx_document(str(source), str(output), work_type=kind,
                                                   replace_title=kind, title_info=sample, update_word=True)
                    self.assertTrue(report.stats['layout_checked'], report.warnings)
                    with self.open_in_word(output) as opened:
                        opened.Repaginate()
                        self.assertEqual(int(opened.ComputeStatistics(2)), 2)
                        full_text = opened.Content.Text
                        self.assertIn(sample['unit'], full_text)
                        self.assertIn(sample['department'], full_text)
                        self.assertIn('Иванов', full_text)
                        cities = [p.Range for p in opened.Paragraphs
                                  if RE_CITY_YEAR.fullmatch(p.Range.Text.strip())]
                        self.assertEqual(len(cities), 1)
                        self.assertEqual(int(cities[0].Information(3)), 1)
                        intro = next(p for p in opened.Paragraphs if p.Range.Text.strip() == 'ВВЕДЕНИЕ')
                        self.assertEqual(int(intro.Range.Information(3)), 2)

    def test_generated_title_templates_fit_one_page_and_keep_bottom_city(self):
        from sto.templates_generator import TITLE_DEFINITIONS, build_title_page_doc
        from sto.title_data import RE_CITY_YEAR

        def text_range(value):
            content = value.Duplicate
            original = content.Text
            # Маркеры конца абзаца/ячейки не участвуют в измерении строк Word.
            content.End -= len(original) - len(original.rstrip('\r\x07'))
            return content

        headers = (
            ('МИНИСТЕРСТВО НАУКИ', 11, True, 1),
            ('Федеральное государственное', 12, False, 2),
            ('«Сибирский государственный', 14, True, 2),
        )
        with self.document_folder() as folder:
            for work_type, definition in TITLE_DEFINITIONS.items():
                with self.subTest(work_type=work_type):
                    output = Path(folder) / f'{work_type}-title.docx'
                    build_title_page_doc(work_type, definition).save(output)
                    with self.open_in_word(output) as opened:
                        opened.Repaginate()
                        self.assertEqual(int(opened.ComputeStatistics(2)), 1)
                        for index, (prefix, size, bold, lines) in enumerate(headers, 1):
                            content = text_range(opened.Paragraphs(index).Range)
                            self.assertTrue(content.Text.startswith(prefix), repr(content.Text))
                            self.assertEqual(float(content.Font.Size), size, prefix)
                            self.assertEqual(int(content.Font.Bold), -1 if bold else 0, prefix)
                            self.assertEqual(int(content.ComputeStatistics(1)), lines, prefix)

                        if definition.get('layout') in ('standard', 'discipline'):
                            expected_title = ' '.join(definition['title'].split())
                            title = next(p for p in opened.Paragraphs
                                         if ' '.join(text_range(p.Range).Text.split()) == expected_title)
                            self.assertGreaterEqual(float(title.Range.ParagraphFormat.SpaceBefore), 36)
                            self.assertGreaterEqual(float(title.Range.ParagraphFormat.SpaceAfter), 28)

                        cities = []
                        for paragraph in opened.Paragraphs:
                            content = text_range(paragraph.Range)
                            text = content.Text.strip()
                            if RE_CITY_YEAR.fullmatch(text):
                                cities.append(content)
                            if '_' in text:
                                # Явные переводы разрешены; дополнительный перенос
                                # длинной строки заполнения должен быть замечен.
                                self.assertEqual(int(content.ComputeStatistics(1)),
                                                 len(text.splitlines()), repr(text))
                        self.assertEqual(len(cities), 1)
                        city = cities[0]
                        self.assertEqual(int(city.Information(3)), 1)
                        self.assertEqual(float(city.Font.Size), 14)
                        self.assertEqual(int(city.Font.Bold), 0)
                        self.assertEqual(int(city.Font.Color), 0)
                        self.assertEqual(int(city.ComputeStatistics(1)), 1)
                        city_frames = [frame for frame in opened.Frames
                                       if text_range(frame.Range).Text == city.Text]
                        self.assertEqual(len(city_frames), 1)
                        frame = city_frames[0]
                        self.assertEqual(int(frame.RelativeVerticalPosition), 1)  # page
                        setup = opened.Sections(1).PageSetup
                        page_bottom = float(setup.PageHeight) - float(setup.BottomMargin)
                        text_bottom = float(frame.VerticalPosition) + float(city.Font.Size)
                        self.assertGreaterEqual(text_bottom, page_bottom - 45)
                        self.assertLessEqual(text_bottom, page_bottom + 2)

                        for section in opened.Sections:
                            for footer in section.Footers:
                                if footer.Exists:
                                    self.assertFalse(any(RE_CITY_YEAR.fullmatch(
                                        p.Range.Text.strip()) for p in footer.Range.Paragraphs))
                        content_width = (float(setup.PageWidth) - float(setup.LeftMargin)
                                         - float(setup.RightMargin))
                        for table in opened.Tables:
                            self.assertEqual(int(table.Columns.Count), 3)
                            self.assertLessEqual(sum(float(column.Width) for column in table.Columns),
                                                 content_width + 1)
                            for cell in table.Range.Cells:
                                content = text_range(cell.Range)
                                if content.Text.strip() in ('Преподаватель',
                                                           'Ответственный за нормоконтроль'):
                                    self.assertEqual(int(content.ComputeStatistics(1)), 1,
                                                     repr(content.Text))

    def test_standard_examples_keep_units_explanations_headers_and_page_geometry(self):
        from tests.test_object_preservation_regressions import picture
        from sto.classifier import analyze_document_zones
        with self.document_folder() as folder:
            source, output = Path(folder) / 'standard.docx', Path(folder) / 'standard-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            doc.add_paragraph('В таблице 1 приведены данные, на рисунке 1 показана схема.')
            doc.add_paragraph('Таблица 1 – Выпуск деталей')
            unit = doc.add_paragraph('В штуках')
            unit.alignment = 2
            table = doc.add_table(rows=4, cols=2)
            for index, row in enumerate(table.rows):
                for column, cell in enumerate(row.cells):
                    cell.text = ('Показатель' if column == 0 else 'Значение') if index < 3 else str(column + 1)
                if index < 3:
                    row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
            picture(doc)
            doc.add_paragraph('а – вход; б – выход')
            doc.add_paragraph('Рисунок 1 – Схема')
            doc.sections[0].gutter = Mm(10)
            doc.settings.element.append(OxmlElement('w:mirrorMargins'))
            doc.styles['Footer'].paragraph_format.left_indent = Mm(20)
            doc.styles['Footer'].element.get_or_add_pPr().append(OxmlElement('w:framePr'))
            doc.sections[0].footer.paragraphs[0].paragraph_format.left_indent = Mm(50)
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            self.assertEqual(report.stats['tables_count'], 1)
            self.assertEqual(report.stats['figures_count'], 1)
            result = Document(output)
            items = analyze_document_zones(result, 'kr')
            self.assertEqual(sum(kind.value == 'TABLE_CAPTION' for _, _, kind, _ in items), 1)
            self.assertEqual(sum(kind.value == 'FIGURE_CAPTION' for _, _, kind, _ in items), 1)
            unit = next(p for p in result.paragraphs if p.text.replace('\xa0', ' ') == 'В штуках')
            self.assertEqual(unit.alignment, 2)
            self.assertTrue(all(row._tr.xpath('./w:trPr/w:tblHeader') for row in result.tables[0].rows[:3]))
            with self.open_in_word(output) as opened:
                self.assertEqual(float(opened.Sections(1).PageSetup.Gutter), 0)
                self.assertFalse(opened.Sections(1).PageSetup.MirrorMargins)
                footer = opened.Sections(1).Footers(1).Range.Paragraphs(1).Range
                self.assertEqual(float(footer.ParagraphFormat.LeftIndent), 0)
                self.assertEqual(float(footer.ParagraphFormat.RightIndent), 0)
                self.assertEqual(float(footer.Fields(1).Result.Font.Size), 12)

    def test_coursework_toc_mixed_heading_lists_and_sql_in_word(self):
        from tests.test_coursework_regressions import coursework_fixture, SQL_VIEW, add_numbered_table
        from sto.validation_helpers import has_structured_toc, read_visible_text
        with self.document_folder() as folder:
            source, output = Path(folder) / 'coursework.docx', Path(folder) / 'coursework-out.docx'
            doc = coursework_fixture()
            table = add_numbered_table(doc)
            next(p for p in doc.paragraphs if p.text == SQL_VIEW)._p.addnext(table._tbl)
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            headings = [p for p in result.paragraphs if p.style.name == 'Heading 2']
            self.assertEqual([p.text for p in headings], ['1.1 Логическая структура',
                             '1.2 Физическая структура', '1.3 Организация данных'])
            sql = next(p for p in result.paragraphs if p.text.startswith('CREATE VIEW'))
            self.assertEqual(sql.text, SQL_VIEW)
            self.assertTrue(has_structured_toc(result))
            toc = result._element.xpath('./w:body/w:sdt')[0]
            visible = read_visible_text(SimpleNamespace(_element=toc))
            self.assertIn('1.2 Физическая структура', ' '.join(visible.split()))
            self.assertFalse(any('отсутствует обязательный элемент' in error for error in report.errors), report.errors)
            with self.open_in_word(output, read_only=False) as opened:
                opened.Repaginate()

                def cell_lines(row):
                    value = opened.Tables(1).Cell(row, 1).Range.Duplicate
                    # ComputeStatistics по полной ячейке может вернуть 0:
                    # маркер конца ячейки должен быть исключён из диапазона.
                    self.assertTrue(value.Text.endswith('\x07'), repr(value.Text))
                    value.End -= 1
                    return value.ComputeStatistics(1)

                for row, expected in ((2, '13'), (3, '20')):
                    text = opened.Tables(1).Cell(row, 1).Range.Text
                    self.assertEqual(text.rstrip('\r\x07'), expected)
                    self.assertEqual(cell_lines(row), 1, f'Строка таблицы {row}: {text!r}')

                # Контроль самого измерения: явный перенос должен дать две строки.
                # Изменяем только открытый тестовый экземпляр; Close(SaveChanges=0)
                # сохраняет исходный DOCX результата для проверки пользователем.
                value = opened.Tables(1).Cell(2, 1).Range.Duplicate
                value.End -= 2  # оставляем завершающие абзац и ячейку
                value.Text = '1\v3'
                opened.Repaginate()
                self.assertEqual(cell_lines(2), 2)

    @contextmanager
    def open_in_word(self, path, read_only=True):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        word, opened = None, None
        try:
            word = win32com.client.DispatchEx('Word.Application')
            configure_word_automation(word)
            self.assertEqual(int(word.AutomationSecurity), 3)
            opened = word.Documents.Open(str(path), ReadOnly=read_only)
            opened.ActiveWindow.View.Type = 3
            yield opened
        finally:
            try:
                if opened is not None:
                    opened.Close(SaveChanges=0)
            finally:
                try:
                    if word is not None:
                        word.Quit()
                finally:
                    pythoncom.CoUninitialize()

    def test_annotation_counts_formula_number_and_nested_fonts_in_word(self):
        from tests.test_remaining_compliance import equation
        from sto.annotations import summary_counters
        with self.document_folder() as folder:
            source, output = Path(folder) / 'compliance.docx', Path(folder) / 'compliance-out.docx'
            doc = Document()
            doc.add_paragraph('АННОТАЦИЯ')
            doc.add_paragraph('Ключевые слова: Система; данные; разработка; метод; анализ.')
            doc.add_paragraph('Работа содержит 999 страниц, 999 таблиц, 999 рисунков, 999 приложений, 999 источников.')
            doc.add_paragraph('ВВЕДЕНИЕ')
            doc.add_paragraph('Данные приведены в таблице 1.')
            doc.add_paragraph('Таблица 1 – Параметры')
            table = doc.add_table(rows=2, cols=1)
            table.cell(0, 0).text = 'Показатель'
            nested = table.cell(1, 0).add_table(rows=2, cols=1)
            nested.cell(0, 0).text = 'Свойство'
            p = nested.cell(1, 0).paragraphs[0]
            run = p.add_run('Проверяемое значение')
            run.font.name, run.font.size = 'Arial', Pt(18)
            equation(doc.add_paragraph())
            doc.add_paragraph('где a – первая величина; b – вторая величина.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            self.assertIsNotNone(report.stats['pages_count'], report.warnings)
            result = Document(output)
            summaries = [p.text for p in result.paragraphs if p.text.startswith('Работа содержит')]
            self.assertEqual(len(summaries), 1, [p.text for p in result.paragraphs])
            self.assertEqual(sum(p.text == 'ВВЕДЕНИЕ' for p in result.paragraphs), 1)
            self.assertIn('Данные приведены в таблице 1.', [' '.join(p.text.split()) for p in result.paragraphs])
            summary = summaries[0]
            numbers = {key: int(value) for key, value, _, _ in summary_counters(summary)}
            self.assertEqual(numbers['pages_count'], report.stats['pages_count'])
            self.assertEqual(numbers['tables_count'], 1)
            self.assertEqual(numbers['figures_count'], 0)
            self.assertEqual(numbers['sources_count'], 0)
            formula = next(p for p in result.paragraphs if p._p.xpath('.//m:oMath'))
            self.assertTrue(formula.text.rstrip().endswith('(1)'))
            nested = result.tables[0].cell(1, 0).tables[0]
            self.assertIn('Проверяемое значение', nested.cell(1, 0).text)
            # Word может убрать избыточный rFonts, оставив наследование из стиля.
            # COM возвращает действующий шрифт и кегль выбранного текста.
            with self.open_in_word(output) as opened:
                value = opened.Content.Duplicate
                value.Find.ClearFormatting()
                self.assertTrue(value.Find.Execute(FindText='Проверяемое значение', Forward=True,
                                                   Wrap=0, Format=False, MatchWildcards=False))
                self.assertTrue(value.Information(12))  # wdWithInTable
                self.assertEqual(value.Font.Name, 'Liberation Serif')
                self.assertEqual(value.Font.NameOther, 'Liberation Serif')
                self.assertEqual(float(value.Font.Size), 12)

    def test_annotation_range_survives_three_pagination_passes_in_word(self):
        from sto.validator import NormocontrolReport
        from sto.word_layout import update_page_statistics
        with self.document_folder() as folder:
            source, output = Path(folder) / 'annotation-source.docx', Path(folder) / 'annotation-out.docx'
            doc = Document()
            for text in ('АННОТАЦИЯ', 'Работа содержит 999 страниц, 0 таблиц.',
                         'Обычный текст аннотации сохраняется.', 'ABSTRACT',
                         'The work contains 999 pages, 0 tables.', 'Ordinary abstract text stays here.',
                         'ВВЕДЕНИЕ', 'Первый абзац основного текста.', 'Последний абзац со знаком 😀.'):
                doc.add_paragraph(text)
            doc.save(source)
            doc.save(output)
            with self.open_in_word(output, read_only=False) as opened:
                before = [p.Range.Text for p in opened.Paragraphs]
                opened.Repaginate()
                pages = int(opened.ComputeStatistics(2))
                counts = iter([pages, pages + 1, pages, pages])
                observed = []

                class ChangingPageCounts:
                    """Реальные диапазоны Word; три прохода вызываются управляемым числом страниц."""
                    def __getattr__(self, name):
                        return getattr(opened, name)
                    def ComputeStatistics(self, kind):
                        if kind != 2:
                            return opened.ComputeStatistics(kind)
                        value = next(counts)
                        observed.append(value)
                        return value

                report = NormocontrolReport()
                update_page_statistics(ChangingPageCounts(), report)
                after = [p.Range.Text for p in opened.Paragraphs]
                self.assertEqual(len(after), len(before))
                for index, original in enumerate(before):
                    if index not in (1, 4):
                        self.assertEqual(after[index], original)
                self.assertEqual(observed, [pages, pages + 1, pages, pages])
                self.assertEqual(report.stats['pages_count'], pages)
                self.assertTrue(after[1].startswith(f'Работа содержит {pages} '))
                self.assertEqual(after[4], f'The work contains {pages} {"page" if pages == 1 else "pages"}, 0 tables.\r')
                self.assertNotIn('999', ''.join(after))
                opened.Save()

    def test_lab_floating_screenshots_stay_with_captions_and_keep_numbered_text(self):
        from tests.test_layout_fixes import lab_screenshot_report
        from tests.test_remaining_compliance import PIXEL
        from sto.xml_helpers import get_paragraph_numpr_info
        with self.document_folder() as folder:
            source, output = Path(folder) / 'lab-source.docx', Path(folder) / 'lab-out.docx'
            image = Path(folder) / 'pixel.png'
            image.write_bytes(PIXEL)
            lab_screenshot_report(image).save(source)
            report = process_docx_document(str(source), str(output), work_type='lab',
                                           replace_title='lab', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            self.assertEqual(report.stats['figures_count'], 5)
            result = Document(output)
            self.assertEqual(len(result.inline_shapes), 5)
            self.assertFalse(result._element.xpath('.//wp:anchor'))
            p = next(p for p in result.paragraphs if p.text.replace('\u00a0', ' ') == 'Сортировка записей')
            self.assertIsNotNone(get_paragraph_numpr_info(p)[0])
            self.assertFalse(p._p.xpath('.//w:drawing'))
            self.assert_lab_caption_pages(output, 5)

    def assert_lab_caption_pages(self, path, count):
        with self.open_in_word(path) as opened:
            image_page, captions = None, 0
            for paragraph in opened.Paragraphs:
                rng = paragraph.Range
                if int(rng.InlineShapes.Count):
                    point = opened.Range(int(rng.End) - 1, int(rng.End) - 1)
                    image_page = int(point.Information(3))
                if rng.Text.strip().startswith('Рисунок'):
                    self.assertIsNotNone(image_page)
                    point = opened.Range(int(rng.Start), int(rng.Start))
                    self.assertEqual(int(point.Information(3)), image_page)
                    image_page = None
                    captions += 1
            self.assertEqual(captions, count)

    def test_stacked_lab_screenshots_keep_visual_order_and_caption_pages(self):
        from tests.test_layout_fixes import lab_screenshot_report
        from tests.test_remaining_compliance import PIXEL
        from sto.xml_helpers import get_paragraph_numpr_info
        with self.document_folder() as folder:
            source, output = Path(folder) / 'stacked-lab.docx', Path(folder) / 'stacked-lab-out.docx'
            image = Path(folder) / 'pixel.png'
            image.write_bytes(PIXEL)
            doc = lab_screenshot_report(image, stacked=True)
            expected = []
            for p in doc.paragraphs:
                anchors = p._p.xpath('.//wp:anchor')
                expected.extend(a.find(qn('wp:docPr')).get('descr') for a in sorted(
                    anchors, key=lambda a: int(a.find('./' + qn('wp:positionV') + '/' + qn('wp:posOffset')).text)))
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='lab',
                                           replace_title='lab', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            self.assertEqual(report.stats['figures_count'], 11)
            result = Document(output)
            self.assertEqual(len(result.inline_shapes), 11)
            self.assertFalse(result._element.xpath('.//wp:anchor'))
            self.assertEqual(result._element.xpath('.//wp:docPr/@descr'), expected)
            p = next(p for p in result.paragraphs if p.text == 'Сортировка записей')
            self.assertIsNotNone(get_paragraph_numpr_info(p)[0])
            self.assert_lab_caption_pages(output, 11)

    def test_textbox_caption_and_sequence_field_survive_word(self):
        from tests.test_remaining_compliance import textbox_caption
        with self.document_folder() as folder:
            source, output = Path(folder) / 'textbox.docx', Path(folder) / 'textbox-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            doc.add_paragraph('Схема показана на рисунке 1.')
            textbox_caption(doc, numbered_field=True)
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            texts = result._element.xpath('.//w:txbxContent//w:t/text()')
            self.assertEqual(''.join(texts).replace('\u00a0', ' '), 'Рисунок 1 – Схема')
            instructions = result._element.xpath('.//w:txbxContent//w:fldSimple/@w:instr | .//w:txbxContent//w:instrText/text()')
            self.assertTrue(any('SEQ' in instruction for instruction in instructions))
            self.assertEqual(report.stats['figures_count'], 1)
            self.assertFalse(any(p.text.startswith('Рисунок') for p in result.paragraphs))

    def rich_source(self, folder):
        from docx.enum.section import WD_SECTION_START, WD_ORIENT
        from docx.enum.text import WD_BREAK
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        image = Path(folder) / 'pixel.png'
        image.write_bytes(base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='))
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Данные приведены в таблице 1.')
        section = doc.add_section(WD_SECTION_START.NEW_PAGE)
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = Mm(297), Mm(210)
        doc.add_paragraph('Таблица 1 – Проверка объектов')
        table = doc.add_table(rows=41, cols=2)
        table.cell(0, 0).text, table.cell(0, 1).text = 'Ключ', 'Данные'
        for index in range(1, 41):
            table.cell(index, 0).text = f'DATA-{index:03}'
            table.cell(index, 1).text = str(index)
            table.rows[index].height = Mm(12)
        table.cell(10, 1).paragraphs[0].add_run().add_picture(str(image), width=Mm(8))
        p = table.cell(15, 1).paragraphs[0]
        link, run, text = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        link.set(qn('r:id'), doc.part.relate_to('https://example.org/source', RT.HYPERLINK, is_external=True))
        text.text = 'Источник'
        run.append(text)
        link.append(run)
        p._p.append(link)
        field = OxmlElement('w:fldSimple')
        field.set(qn('w:instr'), ' PAGE ')
        table.cell(20, 1).paragraphs[0]._p.append(field)
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        doc.add_paragraph('Текст после ручного разрыва страницы.')
        source = Path(folder) / 'rich-source.docx'
        doc.save(source)
        return source

    def assert_rich_result(self, path, report):
        self.assertTrue(report.stats['layout_checked'], report.warnings)
        self.assertIsNotNone(report.stats['pages_count'], report.warnings)
        doc = Document(path)
        values = [cell.text for table in doc.tables for row in table.rows for cell in row.cells]
        for index in range(1, 41):
            self.assertEqual(values.count(f'DATA-{index:03}'), 1)
        self.assertEqual(len(doc.inline_shapes), 1)
        self.assertIn('https://example.org/source', [rel.target_ref for rel in doc.part.rels.values() if rel.is_external])
        instructions = doc._element.xpath('.//w:fldSimple/@w:instr | .//w:instrText/text()')
        self.assertTrue(any('PAGE' in text for text in instructions))
        self.assertTrue(any(abs(section.page_width.mm - 297) < 1 for section in doc.sections))
        self.assertIn('Текст после ручного разрыва страницы.', [p.text for p in doc.paragraphs])
        return doc

    def test_table_images_fields_links_landscape_and_manual_break(self):
        with self.document_folder() as folder:
            source, output = self.rich_source(folder), Path(folder) / 'rich-out.docx'
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assert_rich_result(output, report)

    def test_repeated_word_processing_preserves_objects_and_table_parts(self):
        with self.document_folder() as folder:
            source = self.rich_source(folder)
            first, second = Path(folder) / 'first.docx', Path(folder) / 'second.docx'
            report = process_docx_document(str(source), str(first), work_type='kr', update_word=True)
            before = self.assert_rich_result(first, report)
            report = process_docx_document(str(first), str(second), work_type='kr', update_word=True)
            after = self.assert_rich_result(second, report)
            self.assertEqual(len(before.tables), len(after.tables))
            self.assertEqual([p.text for p in before.paragraphs], [p.text for p in after.paragraphs])

    def test_spds_first_and_following_pages(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'spds.docx', Path(folder) / 'spds-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            for index in range(100):
                doc.add_paragraph(f'Строка проекта {index}.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kp', update_word=True,
                                           project_standard='spds', project_info={'designation': 'СПДС-001 ПЗ', 'stage': 'У'})
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertGreaterEqual(len(result.sections), 2)
            self.assertIn('Стадия', ''.join(result.sections[0].first_page_footer._element.xpath('.//w:t/text()')))
            self.assertIn('Кол.уч.', ''.join(result.sections[1].footer._element.xpath('.//w:t/text()')))
            self.assertAlmostEqual(result.sections[1].bottom_margin.mm, 35, delta=.1)

    def document_folder(self):
        artifacts = os.environ.get('STO_WORD_TEST_ARTIFACTS')
        if not artifacts:
            return tempfile.TemporaryDirectory()
        folder = Path(artifacts)
        folder.mkdir(parents=True, exist_ok=True)
        return nullcontext(tempfile.mkdtemp(prefix=self._testMethodName + '-', dir=folder))

    def test_short_table_row_expands_after_font_change_in_word(self):
        from tests.test_report_formatting_regressions import report_document, add_short_table

        with self.document_folder() as folder:
            source, output = Path(folder) / 'table-source.docx', Path(folder) / 'table-out.docx'
            doc = report_document()
            text = add_short_table(doc)
            doc.save(source)
            report = process_docx_document(source, output, work_type='lab', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            self.assertEqual(Document(output).tables[0].cell(1, 0).text, text)
            with self.open_in_word(output) as opened:
                opened.Repaginate()
                row = opened.Tables(1).Rows(2)
                self.assertIn(int(row.HeightRule), (0, 1))  # wdRowHeightAuto / wdRowHeightAtLeast
                cell = row.Cells(1)
                self.assertEqual(cell.Range.Text.rstrip('\r\x07'), text)
                paragraph = cell.Range.Paragraphs(1)
                content = word_paragraph_text_range(paragraph)
                self.assertEqual(content.Text, text)
                self.assertEqual(float(content.Font.Size), 12)
                self.assertGreater(int(content.ComputeStatistics(1)), 1)  # wdStatisticLines

    def test_table_header_and_first_data_row_share_physical_page(self):
        import pythoncom
        import win32com.client
        with self.document_folder() as folder:
            source, output = Path(folder) / 'header.docx', Path(folder) / 'header-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            for index in range(39):
                doc.add_paragraph(f'Строка основного текста {index}.')
            doc.add_paragraph('Данные представлены в таблице 1.')
            doc.add_paragraph('Таблица 1 – Сравнение показателей')
            table = doc.add_table(rows=20, cols=2)
            for index, row in enumerate(table.rows):
                row.cells[0].text = 'Показатель' if index == 0 else f'Данные {index}'
                row.cells[1].text = 'Значение' if index == 0 else str(index)
            doc.save(source)
            process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            pythoncom.CoInitialize()
            word, opened = None, None
            try:
                word = win32com.client.DispatchEx('Word.Application')
                configure_word_automation(word)
                self.assertEqual(int(word.AutomationSecurity), 3)
                opened = word.Documents.Open(str(output), ReadOnly=True)
                opened.ActiveWindow.View.Type = 3  # wdPrintView: реальные физические страницы
                opened.Repaginate()
                for table in opened.Tables:
                    pages = {}
                    for cell in table.Range.Cells:
                        point = cell.Range.Duplicate
                        point.Collapse(1)
                        pages.setdefault(cell.RowIndex, int(point.Information(3)))
                    self.assertIn(2, pages)
                    self.assertEqual(pages[1], pages[2])
            finally:
                if opened is not None:
                    opened.Close(SaveChanges=0)
                if word is not None:
                    word.Quit()
                pythoncom.CoUninitialize()

    def test_uploaded_frame_survives_actual_word_update(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'frame.docx', Path(folder) / 'frame-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            for index in range(80):
                doc.add_paragraph(f'Короткая строка проекта номер {index}.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kp', update_word=True,
                                           project_frame='uploaded', project_info={'designation': 'КП-001 ПЗ'})
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            self.assertGreater(report.stats['pages_count'], 1)
            result = Document(output)
            first = result.sections[0].first_page_header._element
            values = first.xpath('.//w:t/text()')
            self.assertIn('КП-001 ПЗ', ''.join(values))
            totals = [''.join(field.xpath('.//w:t/text()')) for field in first.xpath('.//w:fldSimple')
                      if 'NUMPAGES' in field.get(qn('w:instr'), '')]
            stack = []
            for node in first.iter():
                if node.tag == qn('w:fldChar'):
                    kind = node.get(qn('w:fldCharType'))
                    if kind == 'begin':
                        stack.append(['', '', False])
                    elif kind == 'separate' and stack:
                        stack[-1][2] = True
                    elif kind == 'end' and stack:
                        code, value, _ = stack.pop()
                        if 'NUMPAGES' in code:
                            totals.append(value)
                elif stack and node.tag == qn('w:instrText'):
                    stack[-1][0] += node.text or ''
                elif stack and stack[-1][2] and node.tag == qn('w:t'):
                    stack[-1][1] += node.text or ''
            self.assertIn(str(report.stats['pages_count']), totals)
            self.assertTrue(first.xpath('.//wp:anchor'))

    def test_project_first_page_and_actual_layout_checks(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'project.docx', Path(folder) / 'project-out.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            for index in range(140):
                doc.add_paragraph(f'Короткая строка проекта номер {index}.')
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kp', update_word=True)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertGreaterEqual(len(result.sections), 2, report.warnings)
            self.assertAlmostEqual(result.sections[0].bottom_margin.mm, 60, delta=.1)
            self.assertAlmostEqual(result.sections[1].bottom_margin.mm, 35, delta=.1)

    def test_multipage_table_with_merged_two_row_header(self):
        with self.document_folder() as folder:
            source, output = Path(folder) / 'source.docx', Path(folder) / 'output.docx'
            doc = Document()
            doc.add_paragraph('ВВЕДЕНИЕ')
            doc.add_paragraph('Данные представлены в таблице 1.')
            doc.add_paragraph('Таблица 1 – Исходные данные')
            table = doc.add_table(rows=62, cols=3)
            table.cell(0, 0).text = 'Показатель'
            table.cell(0, 0).merge(table.cell(1, 0))
            table.cell(0, 1).text = 'Характеристики'
            table.cell(0, 1).merge(table.cell(0, 2))
            table.cell(1, 1).text = 'Значение'
            table.cell(1, 2).text = 'Единица'
            for row in table.rows[:2]:
                row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
            for index in range(2, 62):
                table.cell(index, 0).text = f'DATA-{index:03}'
                table.cell(index, 1).text = str(index)
                table.cell(index, 2).text = 'м'
                table.rows[index].height = Mm(12)
            doc.save(source)
            report = process_docx_document(str(source), str(output), work_type='kr', update_word=True)
            self.assertIsNotNone(report.stats['pages_count'], report.warnings)
            self.assertGreater(report.stats['pages_count'], 1)
            self.assertTrue(report.stats['layout_checked'], report.warnings)
            result = Document(output)
            self.assertGreater(len(result.tables), 1, report.warnings)
            contents = [cell.text for t in result.tables for row in t.rows for cell in row.cells]
            for index in range(2, 62):
                self.assertEqual(contents.count(f'DATA-{index:03}'), 1)
            for t in result.tables:
                self.assertEqual(len(t._tbl.xpath('./w:tr[position() <= 2]/w:trPr/w:tblHeader')), 2)
            labels = [p.text.replace('\u00a0', ' ').strip() for p in result.paragraphs if 'таблицы 1' in p.text]
            self.assertEqual(labels, ['Продолжение таблицы 1'] * (len(result.tables) - 2) + ['Окончание таблицы 1'])
