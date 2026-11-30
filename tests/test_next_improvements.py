"""Источники JSON, согласованная нумерация, очистка оформления, формулы и СПДС."""
import json
from pathlib import Path
import tempfile
import unittest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from sto.bib_input import load_sources, sources_from_json
from sto.bib_reorder import remap_citations, reorder_bibliography
from sto.bibliography import sort_bibliography
from sto.classifier import analyze_document_zones
from sto.decorations import clear_decorations, decoration_nodes
from sto.formatter import process_docx_document
from sto.project_layout import apply_project_layout
from sto.validator import NormocontrolReport, validate_document

ROOT = Path(__file__).resolve().parents[1]


class ImprovementsTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)

    def format(self, doc, **kwargs):
        source, output = self.folder / 'input.docx', self.folder / 'output.docx'
        doc.save(source)
        report = process_docx_document(str(source), str(output), update_word=False, **kwargs)
        return Document(output), report

    def test_examples_are_valid_and_structured_input_builds_descriptions(self):
        sources = load_sources(ROOT / 'bib_input.json.example')
        self.assertEqual(len(sources), 4)
        self.assertIn('Иванов', sources[0])
        self.assertIn('2025', sources[0])
        self.assertIn('240 с.', sources[0])
        self.assertIn('https://docs.python.org/3/', sources[-1])
        info = json.loads((ROOT / 'project_info.json.example').read_text())
        self.assertTrue(all(isinstance(value, str) and value for value in info.values()))

    def test_plain_json_stays_supported_and_bom_is_accepted(self):
        path = self.folder / 'sources.JSON'
        path.write_text(json.dumps(['Один источник.', {'type': 'web', 'title': 'Сайт',
                        'url': 'https://example.org', 'access_date': '02.11.2026'}]), encoding='utf-8-sig')
        self.assertEqual(len(load_sources(path)), 2)

    def test_bad_structured_values_are_reported_with_record_number(self):
        bad = [{}, {'type': 'book', 'title': 123}, {'type': 'book', 'title': 'Книга', 'authors': 'Иванов'},
               {'type': 'web', 'title': 'Сайт', 'url': 'https://example.org', 'access_date': '31.02.2026'},
               {'type': 'book', 'title': 'Книга', 'unexpected': 'x'}, 123]
        for entry in bad:
            with self.subTest(entry=entry), self.assertRaisesRegex(ValueError, 'Источник 2:'):
                sources_from_json(['Готовая запись.', entry])

    def test_missing_publisher_and_city_are_not_invented(self):
        entry = sources_from_json([{'type': 'standard', 'title': 'Название', 'code': 'ГОСТ 9.001–73'}])[0]
        self.assertNotIn('Москва', entry)
        self.assertNotIn('Стандартинформ', entry)

    def test_standards_use_numeric_registration_order(self):
        entries = ['ГОСТ 12.0.001–82. Название.', 'ГОСТ 9.001–73. Название.', 'ГОСТ 2.105–2019. Название.']
        self.assertEqual(sort_bibliography(entries), [entries[2], entries[1], entries[0]])
        self.assertEqual(sort_bibliography(['Андреев. Книга. 2020.', entries[0]], 'alpha')[0], 'Андреев. Книга. 2020.')

    def test_chronology_ignores_url_and_access_date_and_puts_foreign_last(self):
        entries = ['Петров. Книга. – 2025.', 'Иванов. Статья. – 2020. – URL: https://example.org/2099 (дата обращения: 02.11.2026).',
                   'Smith. Book. – 2010.']
        self.assertEqual(sort_bibliography(entries, 'chrono'), [entries[1], entries[0], entries[2]])

    def bibliography_doc(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Сведения приведены в источниках [1–2, с. 47] и [2].')
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        doc.add_paragraph('1. Яковлев. Книга. 2020.')
        doc.add_paragraph('2. Андреев. Книга. 2021.')
        return doc

    def test_reordering_updates_citations_and_preserves_page_numbers(self):
        doc = self.bibliography_doc()
        report = NormocontrolReport()
        self.assertTrue(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', report))
        self.assertIn('[2; 1, с. 47] и [1]', doc.paragraphs[1].text)
        self.assertTrue(doc.paragraphs[-2].text.startswith('1. Андреев'))
        self.assertTrue(doc.paragraphs[-1].text.startswith('2. Яковлев'))

    def test_url_brackets_and_inline_code_are_not_renumbered(self):
        text = 'URL https://example.org/[1] и `arr[1]`, источник [1].'
        self.assertEqual(remap_citations(text, {1: 2}), 'URL https://example.org/[1] и `arr[1]`, источник [2].')

    def test_uncertain_citation_prevents_all_changes(self):
        for citation in ('[99]', '[2–1]', '[1, неизвестное]', 'arr[1]'):
            with self.subTest(citation=citation):
                doc = self.bibliography_doc()
                doc.paragraphs[1].text = citation
                before = doc._element.xml
                report = NormocontrolReport()
                self.assertFalse(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', report))
                self.assertEqual(doc._element.xml, before)
                self.assertTrue(report.warnings)

    def test_protected_field_prevents_reordering_without_deleting_field(self):
        doc = self.bibliography_doc()
        p = doc.paragraphs[1]
        p.clear()
        field, run, text = OxmlElement('w:fldSimple'), OxmlElement('w:r'), OxmlElement('w:t')
        field.set(qn('w:instr'), ' REF source ')
        text.text = '[1]'
        run.append(text)
        field.append(run)
        p._p.append(field)
        before = doc._element.xml
        self.assertFalse(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', NormocontrolReport()))
        self.assertEqual(doc._element.xml, before)

    def test_full_pipeline_accepts_reorder_option(self):
        output, report = self.format(self.bibliography_doc(), work_type='kr', bib_reorder='alpha')
        self.assertTrue(any(p.text.startswith('1. Андреев') for p in output.paragraphs))
        self.assertEqual(report.checks['Перестановка источников']['status'], 'fixed')

    def test_caption_citations_are_renumbered_without_counting_caption_as_figure_reference(self):
        doc = self.bibliography_doc()
        p = doc.add_paragraph('Рисунок 1 – Схема по источнику [1]')
        doc._body._element.insert(2, p._p)
        self.assertTrue(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', NormocontrolReport()))
        self.assertIn('[2]', p.text)

    def test_header_citation_prevents_reordering_instead_of_leaving_a_stale_number(self):
        doc = self.bibliography_doc()
        doc.sections[0].header.paragraphs[0].text = 'По источнику [1]'
        before = doc._element.xml
        self.assertFalse(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', NormocontrolReport()))
        self.assertEqual(doc._element.xml, before)
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, 'По источнику [1]')

    def notes(self, doc, text, shaded=False):
        from docx.opc.part import Part
        from docx.opc.packuri import PackURI
        from docx.oxml import parse_xml
        from lxml.etree import tostring
        root = parse_xml('<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                         '<w:footnote w:id="1"><w:p><w:r><w:t/></w:r></w:p></w:footnote></w:footnotes>')
        next(root.iter(qn('w:t'))).text = text
        if shaded:
            props = OxmlElement('w:rPr')
            self.add_decoration(props)
            next(root.iter(qn('w:r'))).insert(0, props)
        part = Part(PackURI('/word/footnotes.xml'),
                    'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
                    tostring(root), doc.part.package)
        doc.part.relate_to(part, RT.FOOTNOTES)
        return part

    def test_citations_in_generic_footnote_parts_are_updated_transactionally(self):
        from docx.oxml import parse_xml
        doc = self.bibliography_doc()
        note = self.notes(doc, 'См. [1, с. 47].')
        self.assertTrue(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', NormocontrolReport()))
        self.assertEqual([node.text for node in parse_xml(note.blob).iter(qn('w:t'))], ['См. [2, с. 47].'])
        doc = self.bibliography_doc()
        note = self.notes(doc, 'См. [99].')
        before, notes_before = doc._element.xml, note.blob
        self.assertFalse(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', NormocontrolReport()))
        self.assertEqual(doc._element.xml, before)
        self.assertEqual(note.blob, notes_before)

    def test_bibliography_hyperlinks_survive_reordering(self):
        doc = self.bibliography_doc()
        p = doc.paragraphs[-1]
        link, run, text = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        ident = doc.part.relate_to('https://example.org/source', RT.HYPERLINK, is_external=True)
        link.set(qn('r:id'), ident)
        text.text = ' https://example.org/source'
        run.append(text)
        link.append(run)
        p._p.append(link)
        self.assertTrue(reorder_bibliography(doc, analyze_document_zones(doc), 'alpha', NormocontrolReport()))
        self.assertEqual(doc.part.rels[ident].target_ref, 'https://example.org/source')
        self.assertEqual(doc._element.xpath('.//w:hyperlink/@r:id'), [ident])

    def test_cleanup_saves_shading_changes_in_generic_footnotes(self):
        from docx.oxml import parse_xml
        doc = Document()
        note = self.notes(doc, 'Содержимое сноски.', shaded=True)
        self.assertEqual(clear_decorations(doc), 1)
        self.assertFalse(list(parse_xml(note.blob).iter(qn('w:shd'))))
        self.assertEqual([node.text for node in parse_xml(note.blob).iter(qn('w:t'))], ['Содержимое сноски.'])

    def test_unused_builtin_or_custom_styles_are_not_treated_as_document_highlighting(self):
        from docx.enum.style import WD_STYLE_TYPE
        doc = Document()
        doc.add_paragraph('Текст без фона')
        style = doc.styles.add_style('Unused painted style', WD_STYLE_TYPE.PARAGRAPH)
        self.add_decoration(style.element.get_or_add_rPr())
        self.assertIsNone(next(decoration_nodes(doc), None))
        self.assertEqual(clear_decorations(doc), 0)

    def test_inherited_shading_and_hyperlink_color_are_cleaned_without_losing_links(self):
        from docx.enum.style import WD_STYLE_TYPE
        doc = Document()
        style = doc.styles.add_style('Painted base', WD_STYLE_TYPE.PARAGRAPH)
        self.add_decoration(style.element.get_or_add_rPr())
        derived = doc.styles.add_style('Painted child', WD_STYLE_TYPE.PARAGRAPH)
        derived.base_style = style
        p = doc.add_paragraph('Выделение', style=derived)
        color = OxmlElement('w:color')
        color.set(qn('w:val'), '0000FF')
        color.set(qn('w:themeColor'), 'hyperlink')
        p.runs[0]._r.get_or_add_rPr().append(color)
        self.assertEqual(clear_decorations(doc), 2)
        self.assertEqual(color.get(qn('w:val')), '000000')
        self.assertNotIn(qn('w:themeColor'), color.attrib)

    def test_formula_omml_subscript_matches_explanation(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        p = doc.add_paragraph()
        math, sub = OxmlElement('m:oMath'), OxmlElement('m:sSub')
        for tag, value in (('e', 'u'), ('sub', 'p')):
            container, run, text = OxmlElement('m:' + tag), OxmlElement('m:r'), OxmlElement('m:t')
            text.text = value
            run.append(text)
            container.append(run)
            sub.append(container)
        math.append(sub)
        p._p.append(math)
        p.add_run(' = 2 (1)')
        doc.add_paragraph('где u_p – подвижность.')
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertFalse(any('не найдены пояснения' in warning for warning in report.warnings), report.warnings)
        sub.tag = qn('m:sSubSup')
        sup, run, text = OxmlElement('m:sup'), OxmlElement('m:r'), OxmlElement('m:t')
        text.text = 'k'
        run.append(text)
        sup.append(run)
        sub.append(sup)
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertTrue(any('не найдены пояснения символов k' in warning for warning in report.warnings), report.warnings)

    def test_group_with_one_picture_and_text_is_not_converted_to_inline(self):
        from sto.figures import normalize_floating_figures, separate_picture_from_text
        from sto.classifier import DocumentZone, ParagraphType
        doc = Document()
        p = doc.add_paragraph('Текст возле группы')
        drawing, anchor, graphic, data = (OxmlElement(name) for name in ('w:drawing', 'wp:anchor', 'a:graphic', 'a:graphicData'))
        data.set('uri', 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup')
        data.append(OxmlElement('pic:pic'))
        graphic.append(data)
        anchor.append(OxmlElement('wp:wrapNone'))
        anchor.append(OxmlElement('wp:extent'))
        anchor.find(qn('wp:extent')).set('cx', '7200000')
        anchor.find(qn('wp:extent')).set('cy', '3600000')
        anchor.append(OxmlElement('wp:docPr'))
        anchor.append(graphic)
        drawing.append(anchor)
        p.add_run()._r.append(drawing)
        caption = doc.add_paragraph('Рисунок 1 – Схема')
        items = [(p, DocumentZone.BODY, ParagraphType.NORMAL_TEXT, {}),
                 (caption, DocumentZone.BODY, ParagraphType.FIGURE_CAPTION, {})]
        before = p._p.xml
        report = NormocontrolReport()
        separate_picture_from_text(doc, items, True, report)
        normalize_floating_figures(items, True, report)
        from sto.xml_helpers import clamp_drawing_width
        clamp_drawing_width(p, 170)
        self.assertEqual(p._p.xml, before)
        self.assertEqual(len(doc.paragraphs), 2)
        self.assertTrue(report.warnings)
        self.assertTrue(doc.part._layout_warnings)

    def test_style_lookup_does_not_report_expected_missing_aliases_as_tracebacks(self):
        import contextlib
        import io
        from sto import config
        from sto.formatter import get_or_create_style
        from unittest.mock import patch
        output = io.StringIO()
        with patch.object(config, 'DEBUG_MODE', True), contextlib.redirect_stdout(output):
            style = get_or_create_style(Document(), 'TOC 1')
        self.assertEqual(style.name, 'TOC 1')
        self.assertNotIn('Traceback', output.getvalue())

    def add_decoration(self, owner, name='shd'):
        node = OxmlElement('w:' + name)
        node.set(qn('w:fill' if name == 'shd' else 'w:val'), 'FFFF00' if name == 'shd' else 'yellow')
        owner.append(node)

    def test_background_and_marker_are_removed_from_text_paragraph_cell_and_styles(self):
        doc = Document()
        p = doc.add_paragraph('Текст')
        run = p.runs[0]
        run.bold, run.italic = True, True
        self.add_decoration(run._r.get_or_add_rPr(), 'highlight')
        self.add_decoration(p._p.get_or_add_pPr())
        cell = doc.add_table(rows=1, cols=1).cell(0, 0)
        self.add_decoration(cell._tc.get_or_add_tcPr())
        self.add_decoration(doc.styles['Normal'].element.get_or_add_rPr())
        self.assertEqual(clear_decorations(doc), 4)
        self.assertIsNone(next(decoration_nodes(doc), None))
        self.assertEqual(p.text, 'Текст')
        self.assertTrue(run.bold)
        self.assertTrue(run.italic)

    def test_drawing_fill_fields_and_recorded_revisions_are_preserved(self):
        doc = Document()
        p = doc.add_paragraph('Текст')
        ins = OxmlElement('w:ins')
        run = OxmlElement('w:r')
        props = OxmlElement('w:rPr')
        self.add_decoration(props)
        run.append(props)
        ins.append(run)
        p._p.append(ins)
        drawing = OxmlElement('w:drawing')
        fill = OxmlElement('a:solidFill')
        drawing.append(fill)
        p.add_run()._r.append(drawing)
        before = p._p.xml
        self.assertEqual(clear_decorations(doc), 0)
        self.assertEqual(p._p.xml, before)

    def test_cleanup_is_saved_and_idempotent_in_full_formatter(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        p = doc.add_paragraph('print("пример")')
        self.add_decoration(p.runs[0]._r.get_or_add_rPr())
        output, report = self.format(doc, work_type='kr')
        self.assertIsNone(next(decoration_nodes(output), None))
        self.assertEqual(report.checks['Оформление выделений']['status'], 'fixed')
        self.assertEqual(clear_decorations(output), 0)
        self.assertIn('print("пример")', [p.text for p in output.paragraphs])

    def test_copied_code_with_russian_literals_keeps_quotes(self):
        from sto.classifier import looks_like_code_line
        for line in ('print("Длинная русскоязычная строка вывода")', 'print(1)',
                     'Console.WriteLine("Длинная русскоязычная строка");', 'std::cout << "Пример";'):
            with self.subTest(line=line):
                self.assertTrue(looks_like_code_line(line))
                doc = Document()
                doc.add_paragraph('ВВЕДЕНИЕ')
                p = doc.add_paragraph(line)
                self.add_decoration(p.runs[0]._r.get_or_add_rPr())
                output, _ = self.format(doc, work_type='kr')
                self.assertIn(line, [p.text for p in output.paragraphs])

    def test_missing_formula_explanations_are_reported(self):
        doc = Document()
        for text in ('ВВЕДЕНИЕ', 'E = m * c^2 (1)', 'где m – масса.'):
            doc.add_paragraph(text)
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertTrue(any('не найдены пояснения' in w and 'E' in w and 'c' in w for w in report.warnings))

    def test_prior_symbol_definitions_are_reused(self):
        doc = Document()
        for text in ('ВВЕДЕНИЕ', 'E = m * c^2 (1)', 'где E – энергия;', 'm – масса;', 'c – скорость.',
                     'Далее используется выражение.', 'P = E / t (2)', 'где P – мощность;', 't – время.'):
            doc.add_paragraph(text)
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertFalse(any('не найдены пояснения' in w for w in report.warnings), report.warnings)

    def test_ambiguous_formula_gets_partial_status(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('x = en + 2 (1)')
        report = validate_document(doc, analyze_document_zones(doc), 'kr')
        self.assertEqual(report.checks['7.5.5–7.5.7']['status'], 'needs_review')

    def test_spds_has_185mm_grid_40mm_stamp_stage_and_live_fields(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        info = {'designation': 'СПДС-001 ПЗ', 'title': 'Учебный проект', 'stage': 'У', 'organization': 'Учебная организация'}
        apply_project_layout(doc, analyze_document_zones(doc, 'kp'), info, standard='spds')
        first = doc.sections[0].first_page_footer.tables[0]
        self.assertEqual(len(first.rows), 8)
        self.assertAlmostEqual(sum(col.width.mm for col in first.columns), 185, delta=.2)
        self.assertTrue(all(abs(row.height.mm - 5) < .1 for row in first.rows))
        text = ''.join(first._tbl.xpath('.//w:t/text()'))
        self.assertIn('Стадия', text)
        self.assertIn('Кол.уч.', text)
        self.assertIn('Учебная организация', text)
        self.assertIn('NUMPAGES', ' '.join(first._tbl.xpath('.//w:fldSimple/@w:instr')))
        later = doc.sections[0].footer.tables[0]
        self.assertEqual(len(later.rows), 3)
        self.assertAlmostEqual(sum(col.width.mm for col in later.columns), 185, delta=.2)

    def test_spds_cannot_use_eskd_uploaded_frame(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        with self.assertRaises(ValueError):
            self.format(doc, work_type='kp', project_standard='spds', project_frame='uploaded')

    def test_report_distinguishes_word_not_checked_from_xml_checks(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        _, report = self.format(doc, work_type='kr')
        text = report.generate_report_text()
        self.assertIn('[НЕ ПРОВЕРЕНО] Фактическая вёрстка Word', text)
        self.assertIn('[ПРОВЕРЕНО]', text)


if __name__ == '__main__':
    unittest.main()
