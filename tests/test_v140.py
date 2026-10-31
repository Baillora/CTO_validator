"""Регрессии 1.4.0; реальная пагинация Word проверяется отдельно на Windows."""
import base64
import copy
import tempfile
from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.shared import Mm
from lxml.etree import tostring

from sto import config as cfg
from sto.classifier import analyze_document_zones, ParagraphType
from sto.formatter import process_docx_document
from sto.formatter import merge_split_tables
from sto.safe_text import replace_text
from sto.validator import NormocontrolReport, check_numbering_continuity
from sto.word_layout import split_package, table_xml, header_count, update_page_statistics, paginate_tables
from sto.xml_helpers import get_paragraph_numpr_info


class V140Tests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def doc(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('Текст работы со ссылкой [5].')
        return doc

    def format(self, doc, name='out', **kwargs):
        source, output = self.root / (name + '-in.docx'), self.root / (name + '.docx')
        doc.save(source)
        report = process_docx_document(str(source), str(output), work_type='kr', update_word=False, **kwargs)
        return Document(output), report

    def test_text_replacement_preserves_hyperlinks_bookmarks_and_footnotes(self):
        doc = self.doc()
        p = doc.add_paragraph('старый ')
        ref = OxmlElement('w:footnoteReference')
        ref.set(qn('w:id'), '1')
        p.runs[0]._r.append(ref)
        link = OxmlElement('w:hyperlink')
        link.set(qn('r:id'), 'rIdTarget')
        run, text = OxmlElement('w:r'), OxmlElement('w:t')
        text.text = 'заголовок'
        run.append(text)
        link.append(run)
        p._p.append(link)
        for name in ('bookmarkStart', 'bookmarkEnd'):
            node = OxmlElement('w:' + name)
            node.set(qn('w:id'), '42')
            p._p.append(node)
        self.assertTrue(replace_text(p, 'Новый заголовок\nс продолжением'))
        self.assertEqual(p.text, 'Новый заголовок\nс продолжением')
        self.assertEqual(p._p.xpath('.//w:footnoteReference/@w:id'), ['1'])
        self.assertEqual(p._p.xpath('.//w:hyperlink/@r:id'), ['rIdTarget'])
        self.assertEqual(len(p._p.xpath('.//w:bookmarkStart | .//w:bookmarkEnd')), 2)

    def test_revisions_and_fields_are_not_destroyed_by_replacement(self):
        for container_name in ('ins', 'del', 'fldSimple'):
            with self.subTest(container=container_name):
                p = self.doc().add_paragraph()
                container = OxmlElement('w:' + container_name)
                run, text = OxmlElement('w:r'), OxmlElement('w:delText' if container_name == 'del' else 'w:t')
                text.text = 'Сохранить'
                run.append(text)
                container.append(run)
                p._p.append(container)
                before = p._p.xml
                self.assertFalse(replace_text(p, 'Изменить'))
                self.assertEqual(p._p.xml, before)
                self.assertTrue(p.part._text_change_warnings)

    def test_caption_keeps_live_hyperlink_after_save(self):
        doc = self.doc()
        p = doc.add_paragraph('Рисунок 1 – ')
        relation = doc.part.relate_to('https://example.org/schema', RT.HYPERLINK, is_external=True)
        link, run, text = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        link.set(qn('r:id'), relation)
        text.text = 'схема.'
        run.append(text)
        link.append(run)
        p._p.append(link)
        out, _ = self.format(doc)
        self.assertEqual(out.part.rels[relation].target_ref, 'https://example.org/schema')
        caption = next(p for p in out.paragraphs if p.text.startswith('Рисунок'))
        self.assertEqual(caption._p.xpath('.//w:hyperlink//w:t/text()'), ['Схема'])

    def test_complex_field_can_keep_cache_while_surrounding_text_changes(self):
        p = self.doc().add_paragraph('Страница ')
        for name, value in (('fldChar', 'begin'), ('instrText', 'PAGE'), ('fldChar', 'separate'), ('t', '5'), ('fldChar', 'end')):
            node = OxmlElement('w:' + name)
            if name == 'fldChar':
                node.set(qn('w:fldCharType'), value)
            else:
                node.text = value
            p.add_run()._r.append(node)
        self.assertTrue(replace_text(p, 'Страница: 5'))
        self.assertEqual(p.text, 'Страница: 5')
        self.assertEqual(p._p.xpath('.//w:instrText/text()'), ['PAGE'])
        self.assertFalse(replace_text(p, 'Страница: 6'))

    def test_mixed_numbering_is_reported_per_object_type_excluding_appendices(self):
        report = NormocontrolReport()
        check_numbering_continuity(['1', '1.1', 'А.1'], 'Рисунок', '7.7.2', report)
        self.assertTrue(any('смешаны' in w for w in report.warnings))
        report = NormocontrolReport()
        check_numbering_continuity(['1', '2', 'А.1'], 'Таблица', '7.6.5', report)
        self.assertFalse(any('смешаны' in w for w in report.warnings))

    def test_formula_explanation_without_where_uses_context(self):
        doc = self.doc()
        doc.add_paragraph('k – элемент обычного перечня;')
        doc.add_paragraph('x = k + N (1)')
        doc.add_paragraph('')
        doc.add_paragraph('k – коэффициент;')
        doc.add_paragraph('N – число элементов.')
        out, report = self.format(doc)
        paragraphs = {p.text.replace('\u00a0', ' ').replace('\t', ' ').strip(): p for p in out.paragraphs}
        self.assertIn('где k – коэффициент;', paragraphs)
        self.assertEqual(paragraphs['где k – коэффициент;'].paragraph_format.first_line_indent.mm, 0)
        self.assertEqual(paragraphs['N – число элементов.'].alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertAlmostEqual(paragraphs['k – элемент обычного перечня;'].paragraph_format.first_line_indent.mm, 12.5, delta=.1)
        self.assertTrue(any('добавлено «где»' in fix for fix in report.auto_fixed))

    def test_reference_labels_keep_values_and_citations(self):
        doc = self.doc()
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        doc.add_paragraph('[5] Иванов. Книга. 2020.')
        doc.add_paragraph('7) Петров. Статья. 2021.')
        out, report = self.format(doc)
        texts = [p.text.replace('\u00a0', ' ') for p in out.paragraphs]
        self.assertIn('Текст работы со ссылкой [5].', texts)
        self.assertIn('5. Иванов. Книга. 2020.', texts)
        self.assertIn('7. Петров. Статья. 2021.', texts)
        self.assertTrue(any('Источник' in w and 'пропущен' in w for w in report.warnings))
        self.assertEqual(report.stats['sources_count'], 2)
        self.assertFalse(any('несуществующий источник [5]' in e for e in report.errors))
        again, _ = self.format(out, 'again')
        self.assertEqual([p.text for p in again.paragraphs if p.text.startswith(('5.', '7.'))],
                         [p.text for p in out.paragraphs if p.text.startswith(('5.', '7.'))])

    def test_automatic_reference_list_respects_start_override(self):
        doc = self.doc()
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        num = OxmlElement('w:num')
        num.set(qn('w:numId'), '77')
        abstract = OxmlElement('w:abstractNumId')
        abstract.set(qn('w:val'), '7')  # decimal %1. в стандартном шаблоне docx
        num.append(abstract)
        override, start = OxmlElement('w:lvlOverride'), OxmlElement('w:startOverride')
        override.set(qn('w:ilvl'), '0')
        start.set(qn('w:val'), '5')
        override.append(start)
        num.append(override)
        doc.part.numbering_part.element.append(num)
        for title in ('Иванов. Книга. 2020.', 'Петров. Статья. 2021.'):
            p = doc.add_paragraph(title)
            props = p._p.get_or_add_pPr().get_or_add_numPr()
            props.get_or_add_numId().val = 77
            props.get_or_add_ilvl().val = 0
        out, _ = self.format(doc)
        entries = [p for p in out.paragraphs if p.text.startswith(('5.', '6.'))]
        self.assertEqual(len(entries), 2)
        for p in entries:
            self.assertIsNone(get_paragraph_numpr_info(p)[0])
            self.assertEqual(p.style.name, 'Normal')
            self.assertAlmostEqual(p.paragraph_format.first_line_indent.mm, 12.5, delta=.1)

    def test_generic_footnote_part_markers_and_separator_survive_save(self):
        doc = self.doc()
        p = doc.add_paragraph('текст - пример ')
        ref = OxmlElement('w:footnoteReference')
        ref.set(qn('w:id'), '1')
        p.runs[0]._r.append(ref)
        link = OxmlElement('w:hyperlink')
        relation = doc.part.relate_to('https://example.org/source', RT.HYPERLINK, is_external=True)
        link.set(qn('r:id'), relation)
        r, text = OxmlElement('w:r'), OxmlElement('w:t')
        text.text = 'Ссылка'
        r.append(text)
        link.append(r)
        p._p.append(link)
        part = Part(PackURI('/word/footnotes.xml'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
                    f'<w:footnotes {nsdecls("w")}><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Текст сноски</w:t></w:r></w:p></w:footnote></w:footnotes>'.encode(), doc.part.package)
        doc.part.relate_to(part, RT.FOOTNOTES)
        out, _ = self.format(doc)
        reference = out._element.xpath('.//w:footnoteReference')[0]
        self.assertEqual(out.part.rels[relation].target_ref, 'https://example.org/source')
        self.assertEqual(out._element.xpath('.//w:hyperlink/@r:id'), [relation])
        self.assertEqual(reference.getparent().xpath('./w:rPr/w:vertAlign/@w:val'), ['superscript'])
        self.assertFalse(out._element.xpath('.//w:r[w:t[contains(.,"пример")]]/w:rPr/w:vertAlign'))
        rel = next(r for r in out.part.rels.values() if r.reltype == RT.FOOTNOTES)
        root = parse_xml(rel.target_part.blob)
        separator = next(n for n in root if n.get(qn('w:type')) == 'separator')
        self.assertEqual(len(list(separator.iter(qn('w:separator')))), 1)
        self.assertEqual(list(root.iter(qn('w:t')))[0].text, 'Текст сноски')
        self.assertEqual([node.get(qn('w:val')) for node in root.iter(qn('w:sz'))], ['20', '20'])

    def anchored_doc(self, two=False):
        doc = self.doc()
        image = self.root / 'pixel.png'
        image.write_bytes(base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='))
        p = doc.add_paragraph()
        for _ in range(2 if two else 1):
            shape = p.add_run().add_picture(str(image), width=Mm(10))
            inline = shape._inline
            anchor = OxmlElement('wp:anchor')
            for child in list(inline):
                anchor.append(child)
            inline.getparent().replace(inline, anchor)
        doc.add_paragraph('Рисунок 1 – Схема')
        return doc

    def test_floating_figure_conversion_is_opt_in_and_keeps_image_relationship(self):
        doc = self.anchored_doc()
        original = doc._element.xpath('.//a:blip/@r:embed')
        default, report = self.format(doc)
        self.assertEqual(len(default._element.xpath('.//wp:anchor')), 1)
        self.assertTrue(any('--inline-figures' in w for w in report.warnings))
        converted, _ = self.format(doc, 'inline', inline_figures=True)
        self.assertFalse(converted._element.xpath('.//wp:anchor'))
        self.assertEqual(len(converted.inline_shapes), 1)
        self.assertEqual(converted._element.xpath('.//a:blip/@r:embed'), original)

    def test_composite_figure_is_not_flattened(self):
        out, report = self.format(self.anchored_doc(two=True), inline_figures=True)
        self.assertEqual(len(out._element.xpath('.//wp:anchor')), 2)
        self.assertTrue(any('композиция' in w for w in report.warnings))

    def package(self):
        doc = Document()
        table = doc.add_table(rows=6, cols=2)
        for i, row in enumerate(table.rows):
            row.cells[0].text = f'row-{i}'
            row.cells[1].text = f'value-{i}'
            if i < 2:
                row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        table.cell(0, 0).merge(table.cell(1, 0))
        return doc._element.xml

    def test_xml_table_split_keeps_both_header_rows_and_all_data(self):
        result = parse_xml(split_package(self.package(), 4, 'Окончание таблицы 1').encode())
        tables = result.xpath('./w:body/w:tbl')
        self.assertEqual(len(tables), 2)
        self.assertEqual([header_count(t) for t in tables], [2, 2])
        self.assertEqual([len(t.findall(qn('w:tr'))) for t in tables], [4, 4])
        texts = result.xpath('.//w:t/text()')
        for i in range(2, 6):
            self.assertEqual(texts.count(f'row-{i}'), 1)
        self.assertIn('Окончание таблицы 1', texts)

    def test_table_join_does_not_mistake_repeated_data_for_second_header(self):
        doc = self.doc()
        for index in range(2):
            if index:
                doc.add_paragraph('Продолжение таблицы 1')
            t = doc.add_table(rows=2, cols=1)
            t.cell(0, 0).text = 'Показатель'
            t.cell(1, 0).text = 'Повторяющееся значение'
        merge_split_tables(doc)
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual([row.cells[0].text for row in doc.tables[0].rows].count('Повторяющееся значение'), 2)

    def test_split_through_vertical_merge_is_rejected_without_mutating_package(self):
        root, table = table_xml(self.package())
        props = table.findall(qn('w:tr'))[4].find(qn('w:tc')).get_or_add_tcPr()
        props.append(OxmlElement('w:vMerge'))
        package = tostring(root, encoding='unicode')
        with self.assertRaises(ValueError):
            split_package(package, 4, 'Окончание таблицы 1')
        self.assertEqual(tostring(root, encoding='unicode'), package)

    def test_word_adapter_uses_cells_and_inserts_both_header_rows(self):
        class Collection:
            def __init__(self, items):
                self.items = items
                self.Count = len(items)
            def __call__(self, index):
                return self.items[index - 1]
        cells = [SimpleNamespace(RowIndex=i + 1, Range=SimpleNamespace(
            Duplicate=SimpleNamespace(Collapse=Mock(), Information=Mock(return_value=1 if i < 4 else 2)))) for i in range(6)]
        range_ = SimpleNamespace(WordOpenXML=self.package(), Cells=cells, Start=2000, InsertXML=Mock())
        table = SimpleNamespace(Range=range_)  # Rows и Columns намеренно отсутствуют.
        prior = SimpleNamespace(Text='Таблица 1 – Данные\r')
        before = SimpleNamespace(Text=prior.Text, Paragraphs=Collection([SimpleNamespace(Range=prior)]))
        word = SimpleNamespace(Tables=Collection([table]), Range=Mock(return_value=before), Repaginate=Mock())
        self.assertEqual(paginate_tables(word), [])
        replacement = range_.InsertXML.call_args.args[0]
        root = parse_xml(replacement.encode())
        self.assertEqual([header_count(t) for t in root.xpath('./w:body/w:tbl')], [2, 2])
        self.assertEqual(word.Repaginate.call_count, 2)
        range_.InsertXML.side_effect = RuntimeError('insert failed')
        with self.assertRaises(RuntimeError):
            paginate_tables(word)

    def test_cloned_header_does_not_duplicate_bookmark_or_drawing_ids(self):
        root, table = table_xml(self.package())
        p = table.find('.//' + qn('w:p'))
        for name in ('bookmarkStart', 'bookmarkEnd'):
            bookmark = OxmlElement('w:' + name)
            bookmark.set(qn('w:id'), '42')
            p.append(bookmark)
        run, drawing, docpr = OxmlElement('w:r'), OxmlElement('w:drawing'), OxmlElement('wp:docPr')
        docpr.set('id', '99')
        drawing.append(docpr)
        run.append(drawing)
        p.append(run)
        result = parse_xml(split_package(tostring(root, encoding='unicode'), 4, 'Окончание таблицы 1').encode())
        self.assertEqual(len(list(result.iter(qn('w:bookmarkStart')))), 1)
        ids = [n.get('id') for n in result.iter(qn('wp:docPr'))]
        self.assertEqual(len(ids), len(set(ids)))

    def fake_word(self, page_counts, completed=False):
        class Range:
            def __init__(self, text):
                self.Text = text
            @property
            def WordOpenXML(self):
                doc = Document()
                doc.add_paragraph(self.Text)
                return doc._element.xml
        template = SimpleNamespace(Range=Range('Работа включает: 10 с.\r' if completed else 'Работа включает: __ с.\r'))
        word = SimpleNamespace(Paragraphs=[SimpleNamespace(Range=Range('АННОТАЦИЯ\r')), template,
                                          SimpleNamespace(Range=Range('ВВЕДЕНИЕ\r'))],
                               Repaginate=Mock(), Fields=SimpleNamespace(Update=Mock()), TablesOfContents=[],
                               ComputeStatistics=Mock(side_effect=page_counts))
        return word, template

    def test_page_statistics_are_recomputed_after_template_changes(self):
        word, template = self.fake_word([9, 10, 10])
        report = NormocontrolReport()
        update_page_statistics(word, report)
        self.assertEqual(report.stats['pages_count'], 10)
        self.assertIn('10 с.', template.Range.Text)
        self.assertNotIn('__', report.annotation_summary())

    def test_completed_annotation_is_not_overwritten(self):
        word, template = self.fake_word([12, 12], completed=True)
        report = NormocontrolReport()
        original = template.Range.Text
        update_page_statistics(word, report)
        self.assertEqual(template.Range.Text, original)
        self.assertEqual(report.stats['pages_count'], 12)

    def test_unstable_pagination_restores_template_and_keeps_unknown_count(self):
        word, template = self.fake_word([1, 2, 3, 4])
        report = NormocontrolReport()
        original = template.Range.Text
        update_page_statistics(word, report)
        self.assertEqual(template.Range.Text, original)
        self.assertIsNone(report.stats['pages_count'])
        self.assertTrue(any('не стабилизировалось' in w for w in report.warnings))

    def test_cli_inline_flag_reaches_batch_processing(self):
        import main
        import sys
        with patch.object(sys, 'argv', ['sto', str(self.root), '--batch', '--inline-figures']), patch.object(main, 'process_batch') as batch:
            main.main()
        self.assertTrue(batch.call_args.kwargs['inline_figures'])

    def test_release_version(self):
        self.assertEqual(cfg.VERSION, (Path(__file__).resolve().parents[1] / '.version').read_text().strip())


if __name__ == '__main__':
    unittest.main()
