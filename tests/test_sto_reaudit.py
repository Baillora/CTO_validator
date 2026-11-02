"""Проверки по повторной сверке с СТО: пункты 6.3.6, 7.1–7.4, 7.6, 7.9."""
import base64
from io import BytesIO
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from sto import config as cfg
from sto.bibliography import sort_bibliography
from sto.captions import figure_caption_text
from sto.classifier import analyze_document_zones
from sto.formatter import process_docx_document
from sto.validator import NormocontrolReport, check_numbering_continuity, validate_document

PIXEL = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=')


def simple_field(paragraph, code, cached):
    field, run, text = OxmlElement('w:fldSimple'), OxmlElement('w:r'), OxmlElement('w:t')
    field.set(qn('w:instr'), code)
    text.text = cached
    run.append(text)
    field.append(run)
    paragraph._p.append(field)
    return run


class StandardReauditTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)

    def doc(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        return doc

    def format(self, doc, suffix='out'):
        source, target = self.folder / (suffix + '-source.docx'), self.folder / (suffix + '.docx')
        doc.save(source)
        report = process_docx_document(str(source), str(target), work_type='kr', update_word=False)
        return Document(target), report

    def test_heading_numbers_are_not_limited_to_15_or_two_digits(self):
        doc = self.doc()
        for text, kind in [('16 АНАЛИЗ РЕЗУЛЬТАТОВ', 'HEADING_1'), ('16.100 Настройка системы', 'HEADING_2'),
                           ('16.100.123 Проверка системы', 'HEADING_3')]:
            p = doc.add_paragraph(text)
            items = analyze_document_zones(doc)
            actual = next(pt.value for para, _, pt, _ in items if para._p is p._p)
            self.assertEqual(actual, kind)

    def test_long_multiline_word_heading_is_formatted_as_heading(self):
        doc = self.doc()
        p = doc.add_paragraph('1.1 ' + 'Сравнение характеристик информационных систем ' * 4, style='Heading 2')
        p.add_run('\nпри разных условиях эксплуатации')
        output, _ = self.format(doc)
        heading = next(para for para in output.paragraphs if para.text.startswith('1.1'))
        self.assertTrue(heading.runs[0].bold)
        self.assertAlmostEqual(heading.paragraph_format.space_before.pt, cfg.SPACING_HEADING_2_BEFORE)

    def test_hierarchical_numbering_gaps_and_duplicates_are_checked(self):
        report = NormocontrolReport()
        check_numbering_continuity(['1.1.1', '1.1.3', '1.1.3'], 'Пункт', '7.4.11', report)
        self.assertTrue(any('1.1.2' in message for message in report.warnings))
        self.assertTrue(any('дубликат' in message for message in report.warnings))

    def test_hierarchy_accepts_valid_parent_child_sequence_and_warns_about_missing_parent(self):
        report = NormocontrolReport()
        check_numbering_continuity(['1', '1.1', '1.1.1', '1.2', '2', 'А.1'], 'Заголовок', '7.4.11', report, hierarchical=True)
        self.assertEqual(report.warnings, [])
        check_numbering_continuity(['1', '1.2.1'], 'Заголовок', '7.4.11', report, hierarchical=True)
        self.assertTrue(any('родительский заголовок 1.2' in w for w in report.warnings))

    def test_large_number_gap_produces_bounded_report_and_finds_nonadjacent_duplicate(self):
        report = NormocontrolReport()
        check_numbering_continuity(['1', '100000000', '1'], 'Таблица', '7.6.5', report)
        self.assertTrue(any('ещё' in w for w in report.warnings))
        self.assertTrue(any('дубликат' in w for w in report.warnings))
        self.assertLess(sum(map(len, report.warnings)), 1500)

    def test_large_word_list_item_does_not_become_heading(self):
        doc = self.doc()
        p = doc.add_paragraph('16. ' + 'Проверка параметров ' * 9, style='List Number')
        p.runs[0].bold = True
        items = analyze_document_zones(doc)
        self.assertEqual(next(kind.value for para, _, kind, _ in items if para._p is p._p), 'NORMAL_TEXT')

    def test_validator_checks_subsection_and_point_numbers(self):
        doc = self.doc()
        for text in ('1 АНАЛИЗ', '1.1 Система', '1.1.1 Условия', '1.1.3 Результаты'):
            doc.add_paragraph(text)
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertTrue(any('1.1.2' in message for message in report.warnings))

    def test_table_symbols_keep_case_and_soft_line_breaks(self):
        doc = self.doc()
        doc.add_paragraph('Таблица 1 – Параметры')
        table = doc.add_table(rows=2, cols=3)
        for cell, text in zip(table.rows[0].cells, ('d10,\nмм', 'm, кг', 'наименование')):
            cell.text = text
        for cell in table.rows[1].cells:
            cell.text = 'Данные'
        output, _ = self.format(doc)
        self.assertEqual([cell.text for cell in output.tables[0].rows[0].cells], ['d10,\nмм', 'm, кг', 'Наименование'])

    def test_header_diagonal_borders_are_disabled(self):
        from docx.enum.style import WD_STYLE_TYPE
        import copy
        doc = self.doc()
        doc.add_paragraph('Таблица 1 – Параметры')
        table = doc.add_table(rows=2, cols=1)
        table.cell(0, 0).text, table.cell(1, 0).text = 'Показатель', 'Значение'
        borders = OxmlElement('w:tcBorders')
        for name in ('tl2br', 'tr2bl'):
            node = OxmlElement('w:' + name)
            node.set(qn('w:val'), 'single')
            borders.append(node)
        table.cell(0, 0)._tc.get_or_add_tcPr().append(borders)
        style = doc.styles.add_style('Diagonal table header', WD_STYLE_TYPE.TABLE)
        conditional = OxmlElement('w:tblStylePr')
        conditional.set(qn('w:type'), 'firstRow')
        props = OxmlElement('w:tcPr')
        props.append(copy.deepcopy(borders))
        conditional.append(props)
        style.element.append(conditional)
        table.style = style
        output, _ = self.format(doc)
        values = output.tables[0].cell(0, 0)._tc.xpath('./w:tcPr/w:tcBorders/w:tl2br/@w:val | ./w:tcPr/w:tcBorders/w:tr2bl/@w:val')
        effective = values or output.tables[0].style.element.xpath('.//w:tl2br/@w:val | .//w:tr2bl/@w:val')
        self.assertEqual(effective, ['nil', 'nil'])

    def test_seq_table_caption_is_not_duplicated_and_keeps_live_field(self):
        doc = self.doc()
        p = doc.add_paragraph('Таблица ')
        simple_field(p, ' SEQ Table \\* ARABIC ', '1')
        p.add_run(' – Исходные данные')
        doc.add_table(rows=2, cols=1).cell(0, 0).text = 'Показатель'
        output, report = self.format(doc)
        captions = [p for p in output.paragraphs if figure_caption_text(p).startswith('Таблица')]
        self.assertEqual(len(captions), 1)
        self.assertEqual(len(output._element.xpath('.//w:fldSimple')), 1)
        self.assertEqual(report.stats['tables_count'], 1)

    def test_multiline_table_caption_uses_full_text_width(self):
        doc = self.doc()
        p = doc.add_paragraph('Таблица 1 – ' + 'Сравнение параметров ' * 8, style='Heading 1')
        p.paragraph_format.right_indent = Mm(24)
        doc.add_table(rows=2, cols=1).cell(0, 0).text = 'Показатель'
        output, _ = self.format(doc)
        p = next(p for p in output.paragraphs if p.text.startswith('Таблица'))
        self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertEqual(p.paragraph_format.right_indent.mm, 0)
        self.assertEqual(p.style.name, 'Normal')

    def test_body_indents_and_word_automatic_spacing_are_reset(self):
        doc = self.doc()
        p = doc.add_paragraph('Обычный абзац основного текста.')
        p.paragraph_format.left_indent, p.paragraph_format.right_indent = Mm(20), Mm(14)
        p.paragraph_format.space_before = Pt(12)
        spacing = p._p.pPr.find(qn('w:spacing'))
        for name, value in (('beforeLines', '100'), ('afterLines', '100'), ('beforeAutospacing', '1'), ('afterAutospacing', '1')):
            spacing.set(qn('w:' + name), value)
        output, _ = self.format(doc)
        p = next(p for p in output.paragraphs if 'Обычный' in p.text)
        self.assertEqual(p.paragraph_format.left_indent.mm, 0)
        self.assertEqual(p.paragraph_format.right_indent.mm, 0)
        self.assertAlmostEqual(p.paragraph_format.first_line_indent.mm, 12.5, delta=0.02)
        spacing = p._p.pPr.find(qn('w:spacing'))
        self.assertTrue(all(spacing.get(qn('w:' + name)) in (None, '0') for name in ('beforeLines', 'afterLines', 'beforeAutospacing', 'afterAutospacing')))

    def test_nested_hyperlink_and_field_fonts_have_correct_family_size_and_no_theme_override(self):
        from docx.text.run import Run
        doc = self.doc()
        p = doc.add_paragraph('Сведения: ')
        ident = doc.part.relate_to('https://example.org', RT.HYPERLINK, is_external=True)
        link, node, text = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        link.set(qn('r:id'), ident)
        text.text = 'Документация'
        node.append(text)
        link.append(node)
        p._p.append(link)
        field_run = simple_field(p, ' REF target \\h ', 'Раздел')
        for node in (node, field_run):
            run = Run(node, p)
            run.font.name, run.font.size = 'Arial', Pt(8)
            run._r.rPr.rFonts.set(qn('w:asciiTheme'), 'minorHAnsi')
        output, _ = self.format(doc)
        p = next(p for p in output.paragraphs if p.text.startswith('Сведения'))
        for node in p._p.xpath('.//w:hyperlink//w:r | .//w:fldSimple//w:r'):
            run = Run(node, p)
            self.assertEqual(run.font.name, cfg.PRIMARY_FONT)
            self.assertEqual(run.font.size.pt, 14)
            self.assertIsNone(node.rPr.rFonts.get(qn('w:asciiTheme')))
        self.assertEqual(output.part.rels[ident].target_ref, 'https://example.org')
        self.assertEqual(p._p.xpath('.//w:fldSimple/@w:instr'), [' REF target \\h '])

    def test_nested_table_field_is_12pt_and_caption_field_is_12pt(self):
        from docx.text.run import Run
        doc = self.doc()
        caption = doc.add_paragraph('Таблица ')
        simple_field(caption, ' SEQ Table ', '1')
        caption.add_run(' – Параметры')
        table = doc.add_table(rows=2, cols=1)
        table.cell(0, 0).text = 'Показатель'
        simple_field(table.cell(1, 0).paragraphs[0], ' REF data ', 'Данные')
        output, _ = self.format(doc)
        runs = output._element.xpath('.//w:fldSimple//w:r')
        self.assertEqual(len(runs), 2)
        self.assertTrue(all(Run(node, output.paragraphs[0]).font.size.pt == 12 for node in runs))

    def test_style_spacing_preserves_title_but_not_body_and_heading_overrides(self):
        from docx.enum.style import WD_STYLE_TYPE
        doc = Document()
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:beforeLines'), '250')
        spacing.set(qn('w:afterAutospacing'), '1')
        doc.styles['Normal'].element.get_or_add_pPr().append(spacing)
        doc.add_paragraph('Лист задания')
        doc.add_paragraph('ВВЕДЕНИЕ')
        style = doc.styles.add_style('Body with relative spacing', WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = doc.styles['Normal']
        own_spacing = OxmlElement('w:spacing')
        own_spacing.set(qn('w:afterLines'), '300')
        style.element.get_or_add_pPr().append(own_spacing)
        doc.add_paragraph('Основной текст.', style=style)
        doc.add_paragraph('1.1 Проверка параметров', style='Heading 2')
        output, _ = self.format(doc)
        title = next(p for p in output.paragraphs if p.text == 'Лист задания')
        self.assertEqual(title._p.xpath('./w:pPr/w:spacing/@w:beforeLines'), ['250'])
        body = next(p for p in output.paragraphs if p.text == 'Основной текст.')
        self.assertEqual(body._p.xpath('./w:pPr/w:spacing/@w:afterLines'), ['0'])
        heading = next(p for p in output.paragraphs if p.text.startswith('1.1'))
        self.assertAlmostEqual(heading.paragraph_format.space_before.pt, cfg.SPACING_HEADING_2_BEFORE)
        self.assertFalse(output.styles['Normal'].element.xpath('./w:pPr/w:spacing/@w:beforeLines'))

    def test_document_default_spacing_does_not_override_headings_and_is_preserved_on_title(self):
        doc = Document()
        defaults = doc.styles.element.find(qn('w:docDefaults'))
        props = defaults.find(qn('w:pPrDefault')).find(qn('w:pPr'))
        spacing = props.find(qn('w:spacing'))
        spacing.set(qn('w:beforeLines'), '300')
        doc.add_paragraph('Лист задания')
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('1.1 Проверка интервалов', style='Heading 2')
        output, _ = self.format(doc)
        title = next(p for p in output.paragraphs if p.text == 'Лист задания')
        self.assertEqual(title._p.xpath('./w:pPr/w:spacing/@w:beforeLines'), ['300'])
        self.assertFalse(output.styles.element.xpath('./w:docDefaults/w:pPrDefault/w:pPr/w:spacing/@w:beforeLines'))
        heading = next(p for p in output.paragraphs if p.text.startswith('1.1'))
        self.assertAlmostEqual(heading.paragraph_format.space_before.pt, cfg.SPACING_HEADING_2_BEFORE)

    def test_abbreviation_list_is_alphabetical_and_has_no_extra_indents(self):
        doc = Document()
        doc.add_paragraph('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ')
        for text in ('СУБД — система управления базами данных.', 'API: программный интерфейс;', 'АСУ – автоматизированная система управления.'):
            p = doc.add_paragraph(text)
            p.paragraph_format.left_indent = Mm(20)
            p.paragraph_format.right_indent = Mm(10)
        doc.add_paragraph('ВВЕДЕНИЕ')
        output, report = self.format(doc)
        entries = [p for p in output.paragraphs if any(p.text.startswith(key) for key in ('API', 'АСУ', 'СУБД'))]
        self.assertEqual([p.text.split()[0] for p in entries], ['API', 'АСУ', 'СУБД'])
        for p in entries:
            self.assertIn(' – ', p.text.replace('\u00a0', ' '))
            self.assertEqual(p.paragraph_format.left_indent.mm, 0)
            self.assertEqual(p.paragraph_format.right_indent.mm, 0)
            self.assertFalse(p.text.endswith(('.', ';', ',')))

    def test_ambiguous_abbreviation_block_is_not_partially_rewritten(self):
        from sto.abbreviations import normalize_abbreviations
        doc = Document()
        doc.add_paragraph('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ')
        doc.add_paragraph('СУБД: система управления базами данных;')
        p = doc.add_paragraph('API: ')
        simple_field(p, ' REF description ', 'Программный интерфейс.')
        doc.add_paragraph('ВВЕДЕНИЕ')
        before = doc._element.xml
        report = NormocontrolReport()
        normalize_abbreviations(doc, analyze_document_zones(doc), report)
        self.assertEqual(doc._element.xml, before)
        self.assertTrue(any('перестановка пропущена' in w for w in report.warnings))

    def test_abbreviation_reorder_preserves_hyperlink_relationship_and_is_repeatable(self):
        doc = Document()
        doc.add_paragraph('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ')
        doc.add_paragraph('СУБД – система управления базами данных')
        p = doc.add_paragraph('API – ')
        ident = doc.part.relate_to('https://example.org/api', RT.HYPERLINK, is_external=True)
        link, run, text = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        link.set(qn('r:id'), ident)
        text.text = 'программный интерфейс'
        run.append(text)
        link.append(run)
        p._p.append(link)
        doc.add_paragraph('ВВЕДЕНИЕ')
        output, _ = self.format(doc)
        again, _ = self.format(output, 'again')
        self.assertEqual([p.text for p in output.paragraphs], [p.text for p in again.paragraphs])
        self.assertEqual(again.part.rels[ident].target_ref, 'https://example.org/api')
        self.assertEqual(again._element.xpath('.//w:hyperlink/w:r/w:t/text()'), ['программный интерфейс'])

    def test_abbreviation_reorder_does_not_cross_tables_or_manual_page_breaks(self):
        from docx.enum.text import WD_BREAK
        from sto.abbreviations import normalize_abbreviations
        for content in ('table', 'page_break'):
            with self.subTest(content=content):
                doc = Document()
                doc.add_paragraph('ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ')
                first = doc.add_paragraph('СУБД – система управления базами данных')
                if content == 'table':
                    doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Дополнительные сведения'
                else:
                    first.add_run().add_break(WD_BREAK.PAGE)
                doc.add_paragraph('API – программный интерфейс')
                doc.add_paragraph('ВВЕДЕНИЕ')
                before = doc._element.xml
                report = NormocontrolReport()
                normalize_abbreviations(doc, analyze_document_zones(doc), report)
                self.assertEqual(doc._element.xml, before)
                self.assertTrue(any('перестановка пропущена' in w for w in report.warnings))

    def test_annotation_image_only_and_source_with_pages_are_reported_under_correct_clause(self):
        doc = Document()
        doc.add_paragraph('АННОТАЦИЯ')
        doc.add_paragraph('Результаты основаны на исследовании [1, с. 47].')
        doc.add_paragraph().add_run().add_picture(BytesIO(PIXEL), width=Mm(5))
        doc.add_paragraph('ВВЕДЕНИЕ')
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertTrue(any('рисунок' in w.lower() and '6.3.6' in w for w in report.warnings))
        self.assertTrue(any('ссылк' in w.lower() and '6.3.6' in w for w in report.warnings))

    def test_annotation_does_not_claim_sto_bans_formulas(self):
        doc = Document()
        doc.add_paragraph('АННОТАЦИЯ')
        doc.add_paragraph('E = m * c^2 (1)')
        doc.add_paragraph('ВВЕДЕНИЕ')
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertFalse(any('не допускается' in w and 'формул' in w for w in report.warnings))

    def test_russian_bibliography_uses_e_yo_zh_order(self):
        entries = ['Жуков. Книга. 2021.', 'Ёлкин. Книга. 2022.', 'Егоров. Книга. 2020.']
        self.assertEqual(sort_bibliography(entries, 'alpha'), [entries[2], entries[1], entries[0]])


if __name__ == '__main__':
    unittest.main()
