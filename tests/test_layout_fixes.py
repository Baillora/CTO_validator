"""Регрессии по пользовательским примерам: таблица, подмены, формулы, рисунки."""
import base64
import tempfile
from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import Mock

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from sto.classifier import analyze_document_zones
from sto.captions import figure_caption_text
from sto.formatter import process_docx_document
from sto.typography import correct_homoglyphs
from sto.word_layout import paginate_tables
from sto.safe_text import visible_text


def lab_screenshot_report(image, stacked=False):
    """Отчёт из пользовательского лога с полноценными якорями Word."""
    def picture(paragraph, floating=False, wrap='wp:wrapTopAndBottom'):
        shape = paragraph.add_run().add_picture(str(image), width=Mm(30))
        if not floating:
            return
        inline, anchor = shape._inline, OxmlElement('wp:anchor')
        for name, value in dict(distT='0', distB='0', distL='0', distR='0', simplePos='0',
                                relativeHeight='1', behindDoc='0', locked='0',
                                layoutInCell='1', allowOverlap='1').items():
            anchor.set(name, value)
        simple = OxmlElement('wp:simplePos')
        simple.set('x', '0')
        simple.set('y', '0')
        anchor.append(simple)
        for name, relative in (('wp:positionH', 'column'), ('wp:positionV', 'paragraph')):
            position, offset = OxmlElement(name), OxmlElement('wp:posOffset')
            position.set('relativeFrom', relative)
            offset.text = '0'
            position.append(offset)
            anchor.append(position)
        for child in list(inline):
            if child.tag == qn('wp:docPr'):
                anchor.append(OxmlElement(wrap))
            anchor.append(child)
        inline.getparent().replace(inline, anchor)
        if stacked:
            props = anchor.find(qn('wp:docPr'))
            props.set('descr', 'Screenshot ' + props.get('id'))
        return anchor

    def stack(paragraph, offsets, relative='line'):
        for offset in offsets:
            anchor = picture(paragraph, floating=True)
            position = anchor.find(qn('wp:positionV'))
            position.set('relativeFrom', relative)
            position.find(qn('wp:posOffset')).text = str(offset)

    doc = Document()
    doc.add_paragraph('МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ')
    doc.add_paragraph('Лабораторная работа № 1\nПо дисциплине «Программирование»')
    picture(doc.add_paragraph())  # Логотип титула не является рисунком работы.
    doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Подпись преподавателя'
    doc.add_paragraph('Работу выполнил: Иванов И.И.')
    doc.add_paragraph('Красноярск 2019')
    doc.add_paragraph('Вариант 15')
    doc.add_paragraph('Задача:')
    doc.add_paragraph('Описать класс «Записная книжка».')
    doc.add_paragraph('Программа:')
    doc.add_paragraph('#include <iostream>')
    doc.add_paragraph('Тестирование:')
    for title in ('Добавление и вывод записей', 'Удаление записей', 'Сортировка записей', 'Поиск по записям'):
        p = doc.add_paragraph()
        props = OxmlElement('w:numPr')
        for tag, value in (('w:ilvl', '0'), ('w:numId', '5')):
            node = OxmlElement(tag)
            node.set(qn('w:val'), value)
            props.append(node)
        p._p.get_or_add_pPr().append(props)
        if stacked and title == 'Сортировка записей':
            stack(p, [0, 2400000, 3600000, 1200000])
        elif not stacked or title != 'Поиск по записям':
            picture(p, floating=True, wrap='wp:wrapTopAndBottom')
        title_run = p.add_run(title)
        title_run.bold = True
        if stacked:
            p._p.insert(1, title_run._r)  # Как в исходнике: текст перед якорями рисунков.
        p = doc.add_paragraph('Как видно из скриншота, программа работает корректно.')
        if title == 'Сортировка записей':
            if stacked:
                stack(p, [0, 1200000], relative='page')
            else:
                picture(p, floating=True, wrap='wp:wrapTopAndBottom')
        elif stacked and title == 'Поиск по записям':
            stack(p, [0, 1200000, 2400000], relative='page')
    return doc


class LayoutFixTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.image = self.root / 'pixel.png'
        self.image.write_bytes(base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='))

    def doc(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        return doc

    def format(self, doc, name='out', work_type='kr', **kwargs):
        source, output = self.root / (name + '-in.docx'), self.root / (name + '.docx')
        doc.save(source)
        report = process_docx_document(str(source), str(output), work_type=work_type, update_word=False, **kwargs)
        return Document(output), report

    def picture(self, paragraph, floating=False, wrap='wp:wrapNone'):
        shape = paragraph.add_run().add_picture(str(self.image), width=Mm(30))
        if floating:
            inline = shape._inline
            anchor = OxmlElement('wp:anchor')
            anchor.set('behindDoc', '0')
            for child in list(inline):
                anchor.append(child)
            anchor.append(OxmlElement(wrap))
            inline.getparent().replace(inline, anchor)

    def omath(self, paragraph, value):
        math, run, text = OxmlElement('m:oMath'), OxmlElement('m:r'), OxmlElement('m:t')
        text.text = value
        run.append(text)
        math.append(run)
        paragraph._p.append(math)
        return math

    def test_table_header_is_kept_with_first_data_row_only(self):
        doc = self.doc()
        doc.add_paragraph('Таблица 1 – Показатели')
        table = doc.add_table(rows=4, cols=2)
        for i, row in enumerate(table.rows):
            for j, cell in enumerate(row.cells):
                cell.text = f'Показатель {i} {j}'
                cell.paragraphs[0].paragraph_format.keep_with_next = True
        out, _ = self.format(doc)
        rows = out.tables[0].rows
        self.assertTrue(all(p.paragraph_format.keep_with_next for c in rows[0].cells for p in c.paragraphs))
        self.assertTrue(all(p.paragraph_format.keep_with_next is False for row in rows[1:] for c in row.cells for p in c.paragraphs))
        self.assertTrue(all(row._tr.xpath('./w:trPr/w:cantSplit') for row in rows))

    def test_two_row_header_with_vertical_merge_remains_chained(self):
        doc = self.doc()
        table = doc.add_table(rows=4, cols=2)
        table.cell(0, 0).merge(table.cell(1, 0)).text = 'Показатель'
        table.cell(0, 1).text = 'Характеристика'
        table.cell(1, 1).text = 'Значение'
        table.cell(2, 0).text = 'Данные'
        table.cell(3, 0).text = 'Ещё данные'
        for row in table.rows[:2]:
            row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        out, _ = self.format(doc)
        for row in out.tables[0].rows[:2]:
            self.assertTrue(all(p.paragraph_format.keep_with_next for c in row.cells for p in c.paragraphs))

    def test_empty_merge_does_not_make_data_a_repeating_header(self):
        doc = self.doc()
        table = doc.add_table(rows=5, cols=4)
        table.cell(0, 0).merge(table.cell(3, 0))
        table.cell(4, 0).text = 'Сумма:'
        for col, width in zip(table.columns, (20, 12, 12, 126)):
            col.width = Mm(width)
        symbol = table.cell(0, 1).paragraphs[0]
        symbol.add_run('t')
        symbol.add_run('i').font.subscript = True
        table.cell(0, 2).text = 'lnX'
        table.cell(0, 3).text = 'Xрасч'
        table.cell(1, 2).text = '−1,386'
        table.cell(3, 1).text = '3'
        out, _ = self.format(doc)
        table = out.tables[0]
        self.assertEqual([cell.text for cell in table.rows[0].cells], ['', 'ti', 'lnX', 'Xрасч'])
        self.assertEqual(table.cell(1, 2).text, '−1,386')
        self.assertEqual(table.cell(3, 1).text, '3')
        self.assertEqual(table.cell(4, 0).text, 'Сумма:')
        self.assertFalse(table._tbl.xpath('.//w:vMerge'))
        self.assertEqual([i for i, r in enumerate(table.rows) if r._tr.xpath('./w:trPr/w:tblHeader')], [0])
        self.assertLess(int(table.cell(1, 2)._tc.xpath('./w:tcPr/w:tcMar/w:left/@w:w')[0]), 120)

    def test_cyrillic_substitution_is_fixed_across_runs_without_stray_italic(self):
        doc = self.doc()
        p = doc.add_paragraph('В ходе оптимизации выполнен п')
        p.add_run('p').italic = True
        p.add_run('оцесс распределения потоков.')
        out, report = self.format(doc)
        p = next(p for p in out.paragraphs if 'распределения' in p.text)
        self.assertIn('процесс', p.text)
        self.assertFalse(any(r.italic and 'р' in r.text for r in p.runs))
        self.assertTrue(any('латинская подмена' in msg for msg in report.auto_fixed))
        again, second = self.format(out, 'again')
        self.assertEqual([p.text for p in out.paragraphs], [p.text for p in again.paragraphs])
        self.assertFalse(any('латинская подмена' in msg for msg in second.auto_fixed))

    def test_code_urls_and_variable_names_are_preserved(self):
        for value in ('Uвх', 'Rнагр', 'k1вх', 'https://пример.рф/пpоцесс', 'HTTPS://example.org/пpоцесс', 'HTML-сервер'):
            with self.subTest(value=value):
                p = self.doc().add_paragraph(value)
                self.assertFalse(correct_homoglyphs(p))
                self.assertEqual(p.text, value)
        doc = self.doc()
        p = doc.add_paragraph('print("пpоцесс")')
        p.runs[0].font.name = 'Consolas'
        out, _ = self.format(doc)
        self.assertTrue(any('пpоцесс' in p.text for p in out.paragraphs))

    def test_homoglyph_in_protected_field_stays_unresolved(self):
        doc = self.doc()
        p = doc.add_paragraph('Расчётный ')
        field, run, text = OxmlElement('w:fldSimple'), OxmlElement('w:r'), OxmlElement('w:t')
        field.set(qn('w:instr'), 'MERGEFIELD term')
        text.text = 'пpоцесс'
        run.append(text)
        field.append(run)
        p._p.append(field)
        out, report = self.format(doc)
        self.assertEqual(''.join(out._element.xpath('.//w:fldSimple//w:t/text()')), 'пpоцесс')
        self.assertTrue(any('подмены' in msg for msg in report.pending_fixes))
        self.assertFalse(any('латинская подмена' in msg for msg in report.auto_fixed))

    def test_author_italic_word_stays_italic_when_spelling_is_fixed(self):
        p = self.doc().add_paragraph()
        p.add_run('пpоцесс').italic = True
        correct_homoglyphs(p)
        self.assertEqual(p.text, 'процесс')
        self.assertTrue(all(r.italic for r in p.runs if r.text))

    def test_formula_uses_zero_spacing_and_real_empty_paragraphs(self):
        doc = self.doc()
        p = doc.add_paragraph('E = m * c^2 (1)')
        p.runs[0].font.name = 'Consolas'
        p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(16)
        spacing = p._p.get_or_add_pPr().find(qn('w:spacing'))
        spacing.set(qn('w:beforeAutospacing'), '1')
        spacing.set(qn('w:afterLines'), '100')
        doc.add_paragraph('где: E – энергия покоя; m – масса частицы; c – скорость света.')
        out, _ = self.format(doc)
        formula = next(p for p in out.paragraphs if 'c^2' in p.text)
        self.assertEqual((formula.paragraph_format.space_before.pt, formula.paragraph_format.space_after.pt), (0, 0))
        self.assertAlmostEqual(formula.paragraph_format.first_line_indent.mm, 12.5, delta=.1)
        for node in (formula._p.getprevious(), formula._p.getnext()):
            self.assertEqual(node.tag, qn('w:p'))
            self.assertFalse(node.xpath('.//w:t[text()] | .//m:oMath'))
        overrides = formula._p.xpath('./w:pPr/w:spacing/@w:beforeAutospacing | ./w:pPr/w:spacing/@w:afterLines')
        self.assertTrue(all(value == '0' for value in overrides))
        definitions = [p for p in out.paragraphs if re_definition(p.text)]
        self.assertEqual([p.text for p in definitions], ['где\tE – энергия покоя;', '\tm – масса частицы;', '\tc – скорость света.'])
        self.assertTrue(all(p.paragraph_format.first_line_indent.mm == 0 for p in definitions))
        again, _ = self.format(out, 'again')
        self.assertEqual([p.text for p in out.paragraphs], [p.text for p in again.paragraphs])

    def test_word_formula_and_subscript_explanations_keep_math_xml(self):
        doc = self.doc()
        formula = doc.add_paragraph()
        self.omath(formula, 'σ=en(up+un)')
        formula.add_run('\t(1)')
        p = doc.add_paragraph('где: ')
        self.omath(p, 'e')
        p.add_run(' – заряд электрона;')
        p = doc.add_paragraph()
        math = OxmlElement('m:oMath')
        subscript = OxmlElement('m:sSub')
        for tag, value in (('m:e', 'u'), ('m:sub', 'p')):
            parent, run, text = OxmlElement(tag), OxmlElement('m:r'), OxmlElement('m:t')
            text.text = value
            run.append(text)
            parent.append(run)
            subscript.append(parent)
        math.append(subscript)
        p._p.append(math)
        p.add_run(' – подвижность электронов.')
        out, _ = self.format(doc)
        self.assertEqual(out._element.xpath('.//m:t/text()'), ['σ=en(up+un)', 'e', 'u', 'p'])
        self.assertEqual(len(out._element.xpath('.//m:sSub')), 1)
        items = analyze_document_zones(out)
        self.assertEqual(sum(kind.value == 'FORMULA' for _, _, kind, _ in items), 1)
        self.assertEqual(sum(kind.value == 'FORMULA_EXPLANATION' for _, _, kind, _ in items), 2)
        for p, _, kind, _ in items:
            if kind.value == 'FORMULA_EXPLANATION':
                math = p._p.find(qn('m:oMath'))
                preceding = list(p._p)[:list(p._p).index(math)]
                self.assertTrue(any(node.xpath('.//w:tab') for node in preceding))
                following = list(p._p)[list(p._p).index(math) + 1:]
                self.assertTrue(''.join(n.text or '' for node in following for n in node.iter(qn('w:t'))).startswith(' –'))

    def test_where_on_separate_line_is_combined_with_first_definition(self):
        doc = self.doc()
        doc.add_paragraph('x = k + N (1)')
        doc.add_paragraph('где:')
        doc.add_paragraph('k – коэффициент;')
        doc.add_paragraph('N – число элементов;')
        out, _ = self.format(doc)
        self.assertTrue(any(p.text == 'где\tk – коэффициент;' for p in out.paragraphs))
        self.assertFalse(any(p.text.strip() in ('где', 'где:') for p in out.paragraphs))
        self.assertTrue(any(p.text == '\tN – число элементов.' for p in out.paragraphs))

    def test_code_assignment_with_parentheses_is_not_a_formula(self):
        for value in ('value = function(1)', 'value = function (1)'):
            doc = self.doc()
            p = doc.add_paragraph(value)
            p.runs[0].font.name = 'Consolas'
            self.assertEqual(analyze_document_zones(doc)[-1][2].value, 'CODE_BLOCK')

    def test_separate_where_is_inserted_before_word_math_symbol(self):
        doc = self.doc()
        doc.add_paragraph('x = k + 1 (1)')
        doc.add_paragraph('где:')
        p = doc.add_paragraph()
        self.omath(p, 'k')
        p.add_run(' – коэффициент.')
        out, _ = self.format(doc)
        explanation = next(p for p in out.paragraphs if 'коэффициент' in p.text)
        math = explanation._p.find(qn('m:oMath'))
        before = list(explanation._p)[:list(explanation._p).index(math)]
        self.assertEqual(''.join(n.text or '' for node in before for n in node.iter(qn('w:t'))), 'где')
        self.assertTrue(any(node.xpath('.//w:tab') for node in before))

    def test_multiple_formula_blocks_merge_each_standalone_where(self):
        doc = self.doc()
        for number in (1, 2):
            doc.add_paragraph(f'x = k + {number} ({number})')
            doc.add_paragraph('где:')
            doc.add_paragraph('k – коэффициент.')
        out, _ = self.format(doc)
        self.assertEqual(sum(p.text.startswith('где\t') for p in out.paragraphs), 2)
        self.assertFalse(any(p.text.strip() == 'где:' for p in out.paragraphs))

    def test_floating_picture_does_not_consume_numbered_body_text(self):
        doc = self.doc()
        p = doc.add_paragraph()
        self.picture(p, floating=True)
        p.add_run('1. Добавление и вывод записей').bold = True
        doc.add_paragraph('Как видно по скриншоту, программа работает корректно.')
        original_rel = doc._element.xpath('.//a:blip/@r:embed')
        out, report = self.format(doc)
        self.assertFalse(out._element.xpath('.//wp:anchor'))
        self.assertEqual(len(out.inline_shapes), 1)
        self.assertEqual(out._element.xpath('.//a:blip/@r:embed'), original_rel)
        p = next(p for p in out.paragraphs if 'Добавление' in p.text)
        self.assertEqual(p.text.replace('\u00a0', ' '), '1. Добавление и вывод записей')
        self.assertTrue(any(r.bold for r in p.runs if r.text))
        self.assertFalse(any('Добавление' in figure_caption_text(p) for p in out.paragraphs if p.text.startswith('Рисунок')))
        again, _ = self.format(out, 'again')
        self.assertEqual([p.text for p in out.paragraphs], [p.text for p in again.paragraphs])

    def test_existing_caption_with_heading_style_stays_below_image(self):
        doc = self.doc()
        self.picture(doc.add_paragraph())
        doc.add_paragraph('')
        doc.add_paragraph('Рисунок 1 – Схема', style='Heading 1')
        doc.add_paragraph('Следующий текст.')
        out, _ = self.format(doc)
        picture = next(p for p in out.paragraphs if p._p.xpath('.//w:drawing'))
        caption = next(p for p in out.paragraphs if p.text.startswith('Рисунок'))
        self.assertEqual(caption.style.name, 'Normal')
        self.assertFalse(caption.paragraph_format.page_break_before)
        self.assertFalse(caption.paragraph_format.keep_with_next)
        self.assertTrue(picture.paragraph_format.keep_with_next)
        node = picture._p.getnext()
        while node is not caption._p:
            self.assertTrue(node.xpath('./w:pPr/w:keepNext'))
            node = node.getnext()

    def test_top_bottom_floating_picture_is_inline_without_renaming_body(self):
        doc = self.doc()
        p = doc.add_paragraph()
        self.picture(p, floating=True, wrap='wp:wrapTopAndBottom')
        p.add_run('1. Добавление и вывод записей').bold = True
        out, _ = self.format(doc)
        self.assertEqual(len(out.inline_shapes), 1)
        self.assertFalse(out._element.xpath('.//wp:anchor'))
        self.assertTrue(any(p.text.replace('\u00a0', ' ') == '1. Добавление и вывод записей' for p in out.paragraphs))

    def test_explicit_caption_style_reuses_name_without_empty_duplicate(self):
        doc = self.doc()
        self.picture(doc.add_paragraph(), floating=True)
        doc.add_paragraph('1. Архитектурная схема', style='Caption')
        out, _ = self.format(doc)
        labels = [figure_caption_text(p) for p in out.paragraphs if p.text.startswith('Рисунок')]
        self.assertEqual(labels, ['Рисунок 1 – Архитектурная схема'])

    def lab_with_floating_screenshots(self):
        return lab_screenshot_report(self.image)

    def test_lab_alternative_headings_start_body_and_bold_list_stays_numbered(self):
        from sto.classifier import analyze_document_zones, detect_work_type_from_title
        doc = self.lab_with_floating_screenshots()
        self.assertEqual(detect_work_type_from_title(doc), 'lab')
        items = analyze_document_zones(doc, work_type='lab')
        body = [(p, kind) for p, zone, kind, _ in items if zone.value == 'BODY']
        self.assertTrue(any(p.text == 'Задача:' for p, _ in body))
        title = next(p for p, _ in body if 'Сортировка' in p.text)
        self.assertEqual(title.text, 'Сортировка записей')
        self.assertTrue(title._p.xpath('./w:pPr/w:numPr/w:numId[@w:val="5"]'))
        self.assertEqual(next(kind.value for p, kind in body if p is title), 'NORMAL_TEXT')

    def test_lab_screenshots_are_separated_from_list_and_counted_after_title_replacement(self):
        doc = self.lab_with_floating_screenshots()
        original_images = list(doc._element.xpath('.//a:blip/@r:embed'))
        output, report = self.format(doc, work_type='lab', replace_title='lab')
        self.assertFalse(output._element.xpath('.//wp:anchor'))
        self.assertEqual(report.stats['figures_count'], 5)
        self.assertEqual(report.stats['tables_count'], 0)
        self.assertEqual(len(output.inline_shapes), 5)  # Исходный титул заменён вместе с логотипом.
        self.assertEqual(output._element.xpath('.//a:blip/@r:embed'), original_images[1:])
        labels = [p for p in output.paragraphs if p.text.startswith('Рисунок')]
        self.assertEqual([p.text.replace('\u00a0', ' ').strip() for p in labels], [f'Рисунок {i} –' for i in range(1, 6)])
        for caption in labels:
            before = caption._p.getprevious()
            while before is not None and not before.xpath('.//w:drawing'):
                self.assertFalse(''.join(before.xpath('.//w:t/text()')).strip())
                before = before.getprevious()
            self.assertIsNotNone(before)
        for title in ('Добавление и вывод записей', 'Удаление записей', 'Сортировка записей', 'Поиск по записям'):
            p = next(p for p in output.paragraphs if p.text.replace('\u00a0', ' ') == title)
            self.assertTrue(p._p.xpath('./w:pPr/w:numPr/w:numId[not(@w:val="0")]'))
            self.assertTrue(any(r.bold for r in p.runs if r.text))
            self.assertFalse(p._p.xpath('.//w:drawing'))
        self.assertEqual(sum('без наименования' in w for w in report.warnings), 5)
        again, again_report = self.format(output, name='lab-again', work_type='lab')
        self.assertEqual([p.text for p in output.paragraphs], [p.text for p in again.paragraphs])
        self.assertEqual(again_report.stats['figures_count'], 5)

    def test_lab_cover_objects_stay_outside_body_and_statistics_without_replacement(self):
        output, report = self.format(self.lab_with_floating_screenshots(), work_type='lab')
        self.assertEqual(report.stats['figures_count'], 5)
        self.assertEqual(report.stats['tables_count'], 0)
        self.assertEqual(len(output.inline_shapes), 6)
        self.assertFalse(any(p.text.startswith('Таблица') for p in output.paragraphs))

    def test_lab_alternative_headings_are_not_structural_in_diploma(self):
        from sto.classifier import analyze_document_zones
        doc = self.doc()
        for text in ('Задача:', 'Программа:', 'Тестирование:'):
            doc.add_paragraph(text)
        self.assertTrue(all(kind.value != 'STRUCTURAL_HEADING'
                            for p, _, kind, _ in analyze_document_zones(doc, work_type='bachelor')
                            if p.text in ('Задача:', 'Программа:', 'Тестирование:')))

    def test_stacked_screenshots_split_in_visual_order_without_losing_numbered_text(self):
        doc = lab_screenshot_report(self.image, stacked=True)
        expected = []
        for p in doc.paragraphs:
            anchors = p._p.xpath('.//wp:anchor')
            expected.extend(a.find(qn('wp:docPr')).get('id') for a in sorted(
                anchors, key=lambda a: int(a.find('./' + qn('wp:positionV') + '/' + qn('wp:posOffset')).text)))
        output, report = self.format(doc, work_type='lab', replace_title='lab')
        self.assertEqual(report.stats['figures_count'], 11)
        self.assertEqual(len(output.inline_shapes), 11)
        self.assertFalse(output._element.xpath('.//wp:anchor'))
        self.assertEqual(output._element.xpath('.//wp:docPr/@id'), expected)
        self.assertEqual(len(set(expected)), 11)
        title = next(p for p in output.paragraphs if 'Сортировка записей' == p.text)
        self.assertTrue(title._p.xpath('./w:pPr/w:numPr'))
        self.assertTrue(title.paragraph_format.keep_with_next)
        after_title = title._p.getnext()
        while after_title is not None and not after_title.xpath('.//wp:inline'):
            self.assertFalse(''.join(after_title.xpath('.//w:t/text()')).strip())
            after_title = after_title.getnext()
        self.assertIsNotNone(after_title)
        for p in output.paragraphs:
            self.assertLessEqual(len(p._p.xpath('.//wp:inline')), 1)
        again, again_report = self.format(output, name='stacked-again', work_type='lab')
        self.assertEqual([p.text for p in again.paragraphs], [p.text for p in output.paragraphs])
        self.assertEqual(again_report.stats['figures_count'], 11)
        self.assertEqual(again._element.xpath('.//wp:docPr/@id'), expected)

    def test_overlapping_stacked_images_are_preserved_for_manual_review(self):
        from sto.figures import separate_picture_from_text
        from sto.validator import NormocontrolReport
        doc = lab_screenshot_report(self.image, stacked=True)
        p = next(p for p in doc.paragraphs if 'Сортировка записей' == p.text)
        anchors = p._p.xpath('.//wp:anchor')
        anchors[1].find('./' + qn('wp:positionV') + '/' + qn('wp:posOffset')).text = '0'
        before = p._p.xml
        report = NormocontrolReport()
        separate_picture_from_text(doc, analyze_document_zones(doc, work_type='lab'), False, report)
        self.assertEqual(p._p.xml, before)
        self.assertTrue(any('порядок' in warning for warning in report.warnings))

    def test_subpoint_rounding_overlap_does_not_hide_separate_screenshots(self):
        from sto.figures import _vertical_picture_order
        doc = lab_screenshot_report(self.image, stacked=True)
        p = next(p for p in doc.paragraphs if 'Сортировка записей' == p.text)
        anchors = p._p.xpath('.//wp:anchor')
        # В исходном отчёте границы соседних скриншотов отличаются на 6570 EMU.
        first_height = int(anchors[0].find(qn('wp:extent')).get('cy'))
        anchors[3].find('./' + qn('wp:positionV') + '/' + qn('wp:posOffset')).text = str(first_height - 6570)
        self.assertEqual(_vertical_picture_order(anchors, p), [0, 3, 1, 2])

    def test_shared_caption_does_not_split_an_author_composition(self):
        from sto.figures import separate_picture_from_text
        from sto.validator import NormocontrolReport
        doc = lab_screenshot_report(self.image, stacked=True)
        p = next(p for p in doc.paragraphs if 'Сортировка записей' == p.text)
        following = p._p.getnext()
        from docx.text.paragraph import Paragraph
        Paragraph(following, doc._body).text = 'Рисунок 1 – Общая схема'
        before = p._p.xml
        separate_picture_from_text(doc, analyze_document_zones(doc, work_type='lab'), False, NormocontrolReport())
        self.assertEqual(p._p.xml, before)

    def test_replaced_lab_title_keeps_explicit_multiline_names_discipline_and_year(self):
        doc = lab_screenshot_report(self.image)
        author = next(p for p in doc.paragraphs if p.text.startswith('Работу выполнил:'))
        author.text = 'Работу выполнил:\nИванов Иван Иванович.\nРаботу проверил:\nДоцент Петров П.П.'
        output, report = self.format(doc, work_type='lab', replace_title='lab')
        text = '\n'.join(p.text for p in output.paragraphs)
        table_text = '\n'.join(c.text for t in output.tables for row in t.rows for c in row.cells)
        self.assertIn('Иванов Иван Иванович.', table_text)
        self.assertIn('Доцент Петров П.П.', table_text)
        self.assertIn('Красноярск 2019', text)
        self.assertIn('По дисциплине «Программирование»', text)
        self.assertIn('ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ № 1', text)
        self.assertTrue(any('исходные реквизиты' in fix for fix in report.auto_fixed))

    def test_missing_author_does_not_take_discipline_from_following_line(self):
        doc = lab_screenshot_report(self.image)
        author = next(p for p in doc.paragraphs if p.text.startswith('Работу выполнил:'))
        author.text = 'Работу выполнил:\nПо дисциплине «Программирование»'
        output, _ = self.format(doc, work_type='lab', replace_title='lab')
        student = next(row for table in output.tables for row in table.rows
                       if row.cells[0].text.startswith('Обучающийся'))
        self.assertNotIn('дисциплине', student.cells[-1].text)

    def test_tab_stop_setting_is_not_a_character_in_paragraph_text(self):
        paragraph = self.doc().add_paragraph('Обычный текст')
        paragraph.paragraph_format.tab_stops.add_tab_stop(Mm(8))
        self.assertEqual(visible_text(paragraph), 'Обычный текст')


def re_definition(text):
    return text.startswith(('где', '\tm ', '\tc '))


class HeaderPaginationTests(unittest.TestCase):
    def fixture(self, caption=True):
        doc = Document()
        table = doc.add_table(rows=3, cols=1)
        table.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        pages = {1: 1, 2: 2, 3: 2}
        class Collection(list):
            @property
            def Count(self): return len(self)
            def __call__(self, index): return self[index - 1]
        class CellRange:
            def __init__(self, row): self.row = row
            @property
            def Duplicate(self): return self
            def Collapse(self, direction): pass
            def Information(self, kind): return pages[self.row]
        class TableRange:
            WordOpenXML = doc._element.xml
            Start = 2000
            Cells = [SimpleNamespace(RowIndex=i, Range=CellRange(i)) for i in range(1, 4)]
            InsertXML = Mock()
            @property
            def Duplicate(self): return CellRange(3)
        prior = SimpleNamespace(Text='Таблица 1 – Данные\r' if caption else 'Обычный текст\r',
                                ParagraphFormat=SimpleNamespace(PageBreakBefore=False, KeepWithNext=False))
        before = SimpleNamespace(Paragraphs=Collection([SimpleNamespace(Range=prior)]))
        word = SimpleNamespace(Tables=Collection([SimpleNamespace(Range=TableRange())]), Range=Mock(return_value=before),
                               Repaginate=Mock(side_effect=lambda: pages.update({1: 2}) if prior.ParagraphFormat.PageBreakBefore else None))
        return word, prior

    def test_header_only_page_moves_caption_and_table_instead_of_splitting(self):
        word, prior = self.fixture()
        self.assertEqual(paginate_tables(word), [])
        self.assertTrue(prior.ParagraphFormat.PageBreakBefore)
        word.Tables(1).Range.InsertXML.assert_not_called()

    def test_missing_caption_does_not_split_off_a_header_only_table(self):
        word, prior = self.fixture(caption=False)
        warnings = paginate_tables(word)
        self.assertTrue(any('шапка' in value for value in warnings))
        word.Tables(1).Range.InsertXML.assert_not_called()
        self.assertFalse(prior.ParagraphFormat.PageBreakBefore)


if __name__ == '__main__':
    unittest.main()
