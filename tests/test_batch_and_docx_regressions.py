"""Сохранность объектов, авторских разрывов, кода и результатов пакетной обработки."""
from contextlib import redirect_stdout
from io import BytesIO, StringIO
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_BREAK
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from lxml.etree import Element, tostring

import main as cli
from sto.appendix_reorder import renumber_appendices
from sto.classifier import analyze_document_zones, classify_paragraph, DocumentZone, is_code_block
from sto.formatter import process_docx_document
from sto.formula_checks import is_inline_math
from sto.safe_text import replace_text
from sto.title_layout import frontmatter_end_index
from sto.validator import NormocontrolReport
from sto.xml_helpers import remove_paragraph
from tests.test_document_preservation_regressions import equation, picture_bytes


def add_note(doc, name, text):
    root = OxmlElement('w:' + name)
    note = OxmlElement('w:' + name[:-1])
    note.set(qn('w:id'), '1')
    node = OxmlElement('w:p')
    paragraph = Paragraph(node, doc._body)
    paragraph.add_run(text).font.name = 'Consolas'
    note.append(node)
    root.append(note)
    part = Part(PackURI(f'/word/{name}.xml'),
                f'application/vnd.openxmlformats-officedocument.wordprocessingml.{name}+xml',
                tostring(root), doc.part.package)
    doc.part.relate_to(part, f'http://schemas.openxmlformats.org/officeDocument/2006/relationships/{name}')
    reference = OxmlElement('w:' + name[:-1] + 'Reference')
    reference.set(qn('w:id'), '1')
    doc.add_paragraph('Сноска').add_run()._r.append(reference)
    return part


def add_workbook(doc):
    """Настоящий XLSX и VML-превью в w:object без оболочки w:pict."""
    content = BytesIO()
    with ZipFile(content, 'w') as archive:
        archive.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        archive.writestr('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        archive.writestr('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
        archive.writestr('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        archive.writestr('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>PRESERVED_WORKBOOK</t></is></c></row></sheetData></worksheet>')
    part = Part(PackURI('/word/embeddings/workbook.xlsx'),
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', content.getvalue(), doc.part.package)
    relationship = doc.part.relate_to(part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package')
    preview, _ = doc.part.get_or_add_image(BytesIO(picture_bytes()))
    obj = OxmlElement('w:object')
    shape = Element('{urn:schemas-microsoft-com:vml}shape', nsmap={'v': 'urn:schemas-microsoft-com:vml'})
    shape.set('id', 'workbook-shape')
    shape.set('style', 'width:100pt;height:40pt')
    image = Element('{urn:schemas-microsoft-com:vml}imagedata')
    image.set(qn('r:id'), preview)
    shape.append(image)
    obj.append(shape)
    ole = Element('{urn:schemas-microsoft-com:office:office}OLEObject', nsmap={'o': 'urn:schemas-microsoft-com:office:office'})
    for name, value in dict(Type='Embed', ProgID='Excel.Sheet.12', ShapeID='workbook-shape', DrawAspect='Content', ObjectID='_123456').items():
        ole.set(name, value)
    ole.set(qn('r:id'), relationship)
    obj.append(ole)
    doc.add_paragraph().add_run()._r.append(obj)
    return obj, part, relationship, preview


class PreservationTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root, self.sequence = Path(temp.name), 0

    def document(self):
        doc = Document()
        doc.add_paragraph('ХОД РАБОТЫ')
        return doc

    def format(self, doc, **options):
        self.sequence += 1
        source, target = (self.root / f'{self.sequence}-{name}.docx' for name in ('source', 'out'))
        doc.save(source)
        before = source.read_bytes()
        report = process_docx_document(str(source), str(target), work_type='lab', update_word=False, **options)
        self.assertEqual(source.read_bytes(), before)
        return Document(target), report

    def test_cli_rejects_report_paths_shared_with_docx(self):
        source, result = self.root / 'source.docx', self.root / 'out.docx'
        self.document().save(source)
        original = source.read_bytes()
        cli_path = Path(cli.__file__).resolve()
        for report in (source, result):
            with self.subTest(report=report.name):
                completed = subprocess.run([sys.executable, str(cli_path), str(source), str(result),
                                            '--type', 'lab', '--no-word-update', '--report', str(report)],
                                           capture_output=True, encoding='utf-8', env={**os.environ, 'PYTHONUTF8': '1'})
                self.assertEqual(completed.returncode, 1, completed.stdout + completed.stderr)
                self.assertIn('Совпадают пути', completed.stdout)
                self.assertEqual(source.read_bytes(), original)
                self.assertFalse(result.exists())

    def test_report_cannot_overwrite_input_through_hard_link_or_fallback(self):
        source, output = self.root / 'source.docx', self.root / 'result.docx'
        self.document().save(source)
        data = source.read_bytes()
        alias = self.root / 'result_new_report.txt'
        try:
            os.link(source, alias)
        except OSError as exc:
            self.skipTest(f'Жёсткие ссылки недоступны в каталоге теста: {exc}')
        with patch.object(cli, 'process_docx_document', side_effect=PermissionError) as process:
            result = cli.process_single_file(source, output, alias)
            self.assertFalse(result['success'])
            self.assertIn('Совпадают пути', result['exception'])
            process.assert_not_called()
            result = cli.process_single_file(source, output, self.root / 'report.txt')
            self.assertFalse(result['success'])
            self.assertIn('Совпадают пути', result['exception'])
            process.assert_called_once()
        self.assertEqual(source.read_bytes(), data)
        self.assertEqual(alias.read_bytes(), data)

    def test_embedded_workbook_object_preview_and_relationships_survive_twice(self):
        doc = self.document()
        obj, part, relationship, preview = add_workbook(doc)
        expected = tostring(obj)
        for _ in range(2):
            doc, _ = self.format(doc)
            objects = doc._element.xpath('.//w:object')
            self.assertEqual(len(objects), 1)
            self.assertEqual(tostring(objects[0]), expected)
            self.assertEqual(doc.part.rels[relationship].target_part.blob, part.blob)
            self.assertEqual(doc.part.rels[preview].target_part.blob, picture_bytes())
            self.assertFalse(any(p.text.startswith('Рисунок') for p in doc.paragraphs))

    def test_empty_inline_content_control_survives_twice(self):
        doc = self.document()
        control, props, ident, content = (OxmlElement(name) for name in ('w:sdt', 'w:sdtPr', 'w:id', 'w:sdtContent'))
        ident.set(qn('w:val'), '42')
        props.append(ident)
        control.extend((props, content))
        doc.add_paragraph()._p.append(control)
        expected = tostring(control)
        for _ in range(2):
            doc, _ = self.format(doc)
            self.assertEqual([tostring(n) for n in doc._element.xpath('.//w:sdt')], [expected])

    def test_empty_significant_paragraphs_are_protected_at_both_entry_points(self):
        for tag in ('object', 'sdt', 'sym', 'commentRangeStart', 'commentRangeEnd',
                    'bookmarkStart', 'footnoteReference', 'moveFrom', 'moveTo'):
            with self.subTest(tag=tag):
                doc = self.document()
                p = doc.add_paragraph()
                p.add_run()._r.append(OxmlElement('w:' + tag))
                self.assertNotEqual(classify_paragraph(p, DocumentZone.BODY)[0].value, 'EMPTY')
                remove_paragraph(p)
                self.assertIsNotNone(p._p.getparent())
        p = doc.add_paragraph()
        remove_paragraph(p)
        self.assertIsNone(p._p)

    def test_hard_page_and_column_breaks_survive_standalone_and_inside_prose(self):
        for break_type, kind in ((WD_BREAK.PAGE, 'page'), (WD_BREAK.COLUMN, 'column')):
            for standalone in (False, True):
                with self.subTest(kind=kind, standalone=standalone):
                    doc = self.document()
                    p = doc.add_paragraph('' if standalone else 'По ')
                    p.add_run().add_break(break_type)
                    (doc.add_paragraph() if standalone else p).add_run('результатам исследования сделан вывод.')
                    for _ in range(2):
                        doc, _ = self.format(doc)
                        self.assertEqual(len(doc._element.xpath(f'.//w:br[@w:type="{kind}"]')), 1)

    def test_empty_paragraph_with_page_break_before_is_preserved(self):
        doc = self.document()
        p = doc.add_paragraph()
        p.paragraph_format.page_break_before = True
        doc.add_paragraph('Текст после разрыва.')
        out, _ = self.format(doc)
        self.assertTrue(out._element.xpath('.//w:p[not(.//w:t)]/w:pPr/w:pageBreakBefore[not(@w:val="0")]'))

    def test_safe_text_refuses_to_replace_hard_break_but_allows_soft_break(self):
        for break_type, protected in ((WD_BREAK.PAGE, True), (WD_BREAK.COLUMN, True), (WD_BREAK.LINE, False)):
            with self.subTest(break_type=break_type):
                p = Document().add_paragraph('Первая')
                p.add_run().add_break(break_type)
                p.add_run('вторая')
                before = p._p.xml
                self.assertEqual(replace_text(p, 'Первая вторая'), not protected)
                if protected:
                    self.assertEqual(p._p.xml, before)
                else:
                    self.assertEqual(p.text, 'Первая вторая')

    def test_code_role_survives_bibliography_reordering_in_body_nested_cells_and_notes(self):
        doc = self.document()
        doc.add_paragraph('Сведения приведены в источнике [1].')
        doc.add_paragraph().add_run('body_values [1]').font.name = 'Consolas'
        table = doc.add_table(rows=2, cols=1)
        table.cell(0, 0).text = 'Код'
        table.cell(1, 0).paragraphs[0].add_run('cell_values [1]').font.name = 'Consolas'
        nested = table.cell(1, 0).add_table(rows=1, cols=1)
        nested.cell(0, 0).paragraphs[0].add_run('nested_values [1]').font.name = 'Consolas'
        for name in ('footnotes', 'endnotes'):
            add_note(doc, name, name + '_values [1]')
        doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
        doc.add_paragraph('1. Яковлев, Я. Я. Эксперимент. Москва : Наука, 2020. 120 с.')
        doc.add_paragraph('2. Абрамов, А. А. Методика. Москва : Наука, 2021. 120 с.')
        for mode, citation in (('alpha', '[2]'), ('chrono', '[1]')):
            doc, report = self.format(doc, bib_reorder=mode)
            self.assertTrue(any('источнике ' + citation in p.text for p in doc.paragraphs))
            self.assertTrue(any('перестроен' in message for message in report.auto_fixed))
            nodes = list(doc._element.iter(qn('w:p')))
            for part in doc.part.package.parts:
                if str(part.partname) in ('/word/footnotes.xml', '/word/endnotes.xml'):
                    nodes.extend(parse_xml(part.blob).iter(qn('w:p')))
            code = [Paragraph(node, doc._body) for node in nodes if '_values' in ''.join(node.itertext())]
            self.assertEqual(len(code), 5)
            self.assertTrue(all(p.text.endswith('[1]') and is_code_block(p) for p in code))
            self.assertTrue(all(p.style.name == 'STO Code' for p in code))

    def test_existing_character_style_with_code_name_does_not_block_persistent_role(self):
        doc = self.document()
        doc.styles.add_style('STO Code', WD_STYLE_TYPE.CHARACTER)
        doc.add_paragraph().add_run('values [1]').font.name = 'Consolas'
        for _ in range(2):
            doc, _ = self.format(doc)
            p = next(p for p in doc.paragraphs if p.text == 'values [1]')
            self.assertEqual(p.style.name, 'STO Code 2')
            self.assertTrue(is_code_block(p))

    def test_code_role_scan_uses_part_type_instead_of_header_filename_prefix(self):
        doc = self.document()
        part = Part(PackURI('/word/header-preview.bin'), 'application/octet-stream',
                    b'BINARY_HEADER_PREVIEW', doc.part.package)
        rel = doc.part.relate_to(part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customData')
        out, _ = self.format(doc)
        self.assertEqual(out.part.rels[rel].target_part.blob, part.blob)

    def test_appendix_renumber_skips_code_in_nested_cells_header_and_notes(self):
        doc = self.document()
        doc.add_paragraph('См. приложение Б и таблицу Б.1.')
        outer = doc.add_table(rows=1, cols=1)
        p = outer.cell(0, 0).add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
        p.add_run('version = "Б.1";').font.name = 'Consolas'
        doc.sections[0].header.paragraphs[0].add_run('version = "Б.1";').font.name = 'Consolas'
        part = add_note(doc, 'footnotes', 'version = "Б.1";')
        doc.add_paragraph('ПРИЛОЖЕНИЕ Б – Исходные данные')
        report = NormocontrolReport()
        self.assertTrue(renumber_appendices(doc, report), report.warnings)
        self.assertEqual(p.text, 'version = "Б.1";')
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, p.text)
        self.assertIn('Б.1', part.blob.decode('utf-8'))
        self.assertIn('См. приложение А и таблицу А.1.', [p.text for p in doc.paragraphs])

    def test_appendix_pipeline_preserves_cell_literal_after_second_pass(self):
        doc = self.document()
        doc.add_paragraph('См. приложение Б.')
        p = doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
        p.add_run('version = "Б.1";').font.name = 'Consolas'
        doc.add_paragraph('ПРИЛОЖЕНИЕ Б – Исходные данные')
        for _ in range(2):
            doc, _ = self.format(doc, renumber_appendices=True)
            self.assertEqual(doc.tables[0].cell(0, 0).text, 'version = "Б.1";')
        self.assertTrue(any(p.text.startswith('ПРИЛОЖЕНИЕ А') for p in doc.paragraphs))

    def test_short_english_prose_around_math_is_not_numbered(self):
        for before, after in (('Let ', ' be 1.'), ('For ', '.'), ('If ', '.'), ('', ' be 1.')):
            with self.subTest(before=before, after=after):
                doc = self.document()
                p = doc.add_paragraph(before)
                math = equation(p)
                p.add_run(after)
                expected = tostring(math)
                self.assertTrue(is_inline_math(p))
                out, _ = self.format(doc)
                self.assertEqual([tostring(n) for n in out._element.xpath('.//m:oMath')], [expected])
                self.assertFalse(any('(1)' in p.text for p in out.paragraphs))
                self.assertEqual(len(out.paragraphs), 2)

    def test_unit_or_math_function_outside_equation_remains_display_formula(self):
        for value in (' kg', ' кПа', ' sin', ' ln', ' По источнику [1].'):
            with self.subTest(value=value):
                p = Document().add_paragraph()
                equation(p)
                p.add_run(value)
                self.assertFalse(is_inline_math(p))
                self.assertEqual(classify_paragraph(p, DocumentZone.BODY)[0].value, 'FORMULA')

    def test_frontmatter_keywords_in_prose_do_not_block_body_formatting(self):
        for text in ('Эксперимент проведен в университете, результаты приведены далее.',
                     'Для отчета выбран титульный лист из шаблона.',
                     'ВКР содержит результаты эксперимента.',
                     'В лабораторной работе представлены измерения.'):
            with self.subTest(text=text):
                doc = Document()
                p = doc.add_paragraph(text)
                p.runs[0].font.size, p.paragraph_format.line_spacing = Pt(22), 2
                doc.add_paragraph('Измерение выполнено успешно.')
                self.assertEqual(frontmatter_end_index(doc), 0)
                out, _ = self.format(doc)
                self.assertTrue(all(zone.value == 'BODY' for _, zone, _, _ in analyze_document_zones(out, 'lab')))
                self.assertEqual(out.paragraphs[0].runs[0].font.size.pt, 14)
                self.assertEqual(out.paragraphs[0].paragraph_format.line_spacing, 1)

    def test_explicit_title_lines_still_start_protected_frontmatter(self):
        for value in ('МИНИСТЕРСТВО', 'Министерство науки и высшего образования Российской Федерации',
                      'УНИВЕРСИТЕТ', '«Сибирский государственный университет науки и технологий',
                      'Титульный лист', 'Исходный титул', 'Лист задания',
                      'ОТЧЕТ ПО ЛАБОРАТОРНОЙ РАБОТЕ №1', 'ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА'):
            with self.subTest(value=value):
                doc = Document()
                doc.add_paragraph(value)
                self.assertIsNone(frontmatter_end_index(doc))

    def test_title_indicator_keeps_paragraph_boundaries_inside_table_and_sdt(self):
        for container in ('table', 'sdt'):
            with self.subTest(container=container):
                doc = Document()
                values = ('МИНИСТЕРСТВО', 'Обучающийся: Иванов И.И.')
                if container == 'table':
                    table = doc.add_table(rows=1, cols=2)
                    for cell, value in zip(table.rows[0].cells, values):
                        cell.text = value
                        cell.paragraphs[0].runs[0].font.size = Pt(11)
                else:
                    control, content = OxmlElement('w:sdt'), OxmlElement('w:sdtContent')
                    control.append(content)
                    for value in values:
                        p = doc.add_paragraph(value)
                        p.runs[0].font.size = Pt(11)
                        content.append(p._p)
                    doc._body._element.insert(0, control)
                doc.add_paragraph('Красноярск 2026')
                body = doc.add_paragraph('Описание эксперимента без служебного заголовка.')
                body.runs[0].font.size = Pt(22)
                self.assertEqual(frontmatter_end_index(doc), 2)
                out, _ = self.format(doc)
                p = next(Paragraph(node, out._body) for node in out._element.iter(qn('w:p'))
                         if Paragraph(node, out._body).text == 'МИНИСТЕРСТВО')
                self.assertEqual(p.runs[0].font.size.pt, 11)
                body = next(p for p in out.paragraphs if p.text.startswith('Описание эксперимента'))
                self.assertEqual(body.runs[0].font.size.pt, 14)

    def test_university_prose_in_a_table_does_not_start_frontmatter(self):
        doc = Document()
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Эксперимент проведен в университете, измерения завершены.'
        self.assertEqual(frontmatter_end_index(doc), 0)
        out, _ = self.format(doc)
        self.assertEqual(out.tables[0].cell(0, 0).paragraphs[0].runs[0].font.size.pt, 12)


class BatchPreservationTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.incoming, self.output = self.root / 'incoming', self.root / 'output'
        self.incoming.mkdir()

    def source(self, relative, text='Основной текст.'):
        path = self.incoming / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        doc = Document()
        doc.add_paragraph('ХОД РАБОТЫ')
        doc.add_paragraph(text)
        doc.save(path)
        return path

    def batch(self):
        with redirect_stdout(StringIO()):
            return cli.process_batch(str(self.incoming), str(self.output), work_type='lab', update_word=False)

    def test_same_names_in_different_subfolders_keep_both_documents_and_reports(self):
        originals = {}
        for directory, marker in (('one', 'FIRST_DOCUMENT'), ('two', 'SECOND_DOCUMENT')):
            path = self.source(directory + '/Report.docx', marker)
            originals[path] = path.read_bytes()
        self.assertTrue(self.batch())
        self.assertEqual(len(list(self.output.rglob('*.docx'))), 2)
        for directory, marker in (('one', 'FIRST_DOCUMENT'), ('two', 'SECOND_DOCUMENT')):
            target = self.output / directory / 'Report_СТО.docx'
            self.assertIn(marker, [p.text for p in Document(target).paragraphs])
            self.assertTrue(target.with_name('Report_СТО_report.txt').exists())
        summary = (self.output / 'batch_summary_СТО_report.txt').read_text(encoding='utf-8')
        for path, original in originals.items():
            self.assertEqual(path.read_bytes(), original)
            self.assertIn(str(path.relative_to(self.incoming)), summary)
        self.assertIn('Успешно обработано: 2 из 2', summary)

    def test_existing_nested_output_folder_is_excluded_from_inputs(self):
        self.source('Report.docx')
        self.source('results/old-input.docx')
        self.output = self.incoming / 'results'
        self.assertTrue(self.batch())
        summary = (self.output / 'batch_summary_СТО_report.txt').read_text(encoding='utf-8')
        self.assertIn('Всего документов: 1', summary)
        self.assertFalse((self.output / 'results').exists())

    def test_same_input_and_output_folder_processes_only_sources_on_second_run(self):
        self.source('Report.docx')
        self.output = self.incoming
        self.assertTrue(self.batch())
        self.assertTrue(self.batch())
        self.assertEqual(len(list(self.output.glob('*.docx'))), 2)

    def test_result_suffixes_are_ignored_case_insensitively(self):
        for name in ('Report_сто.DOCX', 'Report_NEW.docx', '~$Report.docx', 'input.docx'):
            (self.incoming / name).touch()
        self.assertEqual([Path(path).name for path in cli.discover_docx_files(str(self.incoming))], ['input.docx'])

    @unittest.skipIf(os.name == 'nt', 'На Windows регистр имён обычно не различается')
    def test_case_collisions_are_rejected_before_any_file_is_processed(self):
        self.source('Report.docx')
        self.source('REPORT.docx')
        with patch.object(cli, 'process_single_file') as process:
            self.assertFalse(self.batch())
            process.assert_not_called()
        self.assertFalse(self.output.exists())

    def test_symlink_output_alias_of_source_is_rejected_before_writing(self):
        path = self.source('Report.docx')
        self.output.mkdir()
        before = path.read_bytes()
        for name in ('Report_СТО.docx', 'Report_СТО_report.txt', 'batch_summary_СТО_report.txt'):
            with self.subTest(name=name):
                link = self.output / name
                try:
                    link.symlink_to(path)
                except (OSError, NotImplementedError):
                    self.skipTest('Создание симлинков недоступно')
                with patch.object(cli, 'process_single_file') as process:
                    self.assertFalse(self.batch())
                    process.assert_not_called()
                self.assertEqual(path.read_bytes(), before)
                link.unlink()

    def test_failed_summary_write_returns_failure(self):
        self.source('Report.docx')
        result = dict(input_path=str(self.incoming / 'Report.docx'), success=True, errors_count=0, warnings_count=0)
        with patch.object(cli, 'process_single_file', return_value=result), patch('builtins.open', side_effect=PermissionError('locked')):
            self.assertFalse(self.batch())

    def test_cli_exit_status_reflects_batch_io_failures(self):
        for scenario in ('broken', 'mixed', 'empty', 'valid'):
            with self.subTest(scenario=scenario):
                folder = self.incoming / scenario
                folder.mkdir()
                if scenario in ('broken', 'mixed'):
                    (folder / 'broken.docx').write_text('Not a DOCX ZIP', encoding='utf-8')
                if scenario in ('mixed', 'valid'):
                    self.source(scenario + '/valid.docx')
                result = subprocess.run(
                    [sys.executable, str(Path(cli.__file__)), str(folder), str(self.output / scenario),
                     '--batch', '--no-word-update', '--type', 'lab'],
                    capture_output=True, text=True, encoding='utf-8', timeout=60,
                    env=dict(os.environ, PYTHONUTF8='1', PYTHONIOENCODING='utf-8'))
                self.assertEqual(result.returncode, 0 if scenario == 'valid' else 1, result.stdout + result.stderr)
                if scenario in ('mixed', 'valid'):
                    self.assertTrue((self.output / scenario / 'valid_СТО.docx').exists())


if __name__ == '__main__':
    unittest.main()
