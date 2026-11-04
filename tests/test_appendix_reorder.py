"""Перенумерация приложений: связанные отсылки, сохранность и атомарность."""
import unittest

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from lxml.etree import tostring

from sto.appendix_reorder import renumber_appendices, remap_appendix_text
from sto.validator import NormocontrolReport


def field(paragraph, code, value):
    node = OxmlElement('w:fldSimple')
    node.set(qn('w:instr'), code)
    run, text = OxmlElement('w:r'), OxmlElement('w:t')
    text.text = value
    run.append(text)
    node.append(run)
    paragraph._p.append(node)
    return node


class AppendixReorderTests(unittest.TestCase):
    def document(self, letters=('Б', 'Г'), text='См. приложения Б, Г и формулу (Г.1).'):
        doc = Document()
        doc.styles.add_style('TOC 1', 1)
        doc.add_paragraph('СОДЕРЖАНИЕ')
        doc.add_paragraph('Приложение Б – Исходные данные\t9', style='TOC 1')
        doc.add_paragraph('Приложение Г – Результаты\t10', style='TOC 1')
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph(text)
        for letter in letters:
            doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter} – Данные')
            doc.add_paragraph(f'{letter}.1 Первый раздел')
            doc.add_paragraph(f'Таблица {letter}.1 – Данные')
            table = doc.add_table(rows=1, cols=1)
            table.cell(0, 0).text = f'См. приложение {letter} и рисунок {letter}.1.'
            doc.add_paragraph(f'Рисунок {letter}.1 – Схема')
            doc.add_paragraph(f'x = y\t({letter}.1)')
        return doc

    def body(self, doc):
        return '\n'.join(node.text or '' for node in doc._element.iter(qn('w:t')))

    def test_all_labels_numbers_contents_tables_and_split_run_references_change_together(self):
        doc = self.document()
        reference = doc.paragraphs[4]
        reference.clear()
        reference.add_run('В приложе').bold = True
        reference.add_run('нии Б и формуле (Г.1).').italic = True
        report = NormocontrolReport()
        self.assertTrue(renumber_appendices(doc, report), report.warnings)
        text = self.body(doc)
        for value in ('ПРИЛОЖЕНИЕ А', 'ПРИЛОЖЕНИЕ Б', 'А.1 Первый', 'Б.1 Первый',
                      'Таблица А.1', 'Таблица Б.1', 'Рисунок А.1', 'Рисунок Б.1',
                      '(А.1)', '(Б.1)', 'Приложение А – Исходные', 'Приложение Б – Результаты'):
            self.assertIn(value, text)
        self.assertEqual(reference.text, 'В приложении А и формуле (Б.1).')
        self.assertTrue(reference.runs[0].bold)
        self.assertTrue(reference.runs[1].italic)
        self.assertNotIn('Г.1', text)
        before = doc._element.xml
        repeated = NormocontrolReport()
        self.assertFalse(renumber_appendices(doc, repeated))
        self.assertIn('ПРОВЕРЕНО', repeated.generate_report_text())
        self.assertEqual(doc._element.xml, before)

    def test_non_cascading_cycles_and_range_membership_are_preserved(self):
        doc = self.document(('Б', 'А'), 'См. приложения А, Б.')
        # Удаляем неподходящие тестовые записи содержания: они не должны
        # создавать отсылку к отсутствующему Г.
        doc.paragraphs[2]._p.getparent().remove(doc.paragraphs[2]._p)
        self.assertTrue(renumber_appendices(doc, NormocontrolReport()))
        self.assertIn('См. приложения Б, А.', self.body(doc))
        mapping = {'Б': 'В', 'В': 'Б', 'Г': 'А'}
        self.assertEqual(remap_appendix_text('См. приложения Б–Г.', mapping),
                         'См. приложения В, Б, А.')

    def test_invalid_letters_and_latin_lookalikes_become_valid_russian_designations(self):
        doc = self.document(('Ё', 'C'), 'См. приложения Ё, C.')
        for paragraph in list(doc.paragraphs)[1:3]:
            paragraph._p.getparent().remove(paragraph._p)
        report = NormocontrolReport()
        self.assertTrue(renumber_appendices(doc, report), report.warnings)
        self.assertIn('ПРИЛОЖЕНИЕ А', self.body(doc))
        self.assertIn('ПРИЛОЖЕНИЕ Б', self.body(doc))
        self.assertIn('См. приложения А, Б.', self.body(doc))

    def test_duplicates_missing_references_and_undefined_range_members_refuse_atomically(self):
        for letters, text in ((('Б', 'Б'), 'См. приложение Б.'),
                              (('Б', 'Г'), 'См. приложение Д.'),
                              (('Б', 'Г'), 'См. приложения Б–Г.')):
            with self.subTest(letters=letters, text=text):
                doc = self.document(letters, text)
                before = doc._element.xml
                report = NormocontrolReport()
                self.assertFalse(renumber_appendices(doc, report))
                self.assertEqual(doc._element.xml, before)
                self.assertTrue(report.warnings)

    def test_urls_inline_code_and_code_blocks_keep_their_original_text(self):
        doc = self.document(text='См. приложение Б; https://example.org/Г.1 и `Г.1` не меняются.')
        code = doc.add_paragraph('SELECT Б.1 FROM values;')
        if 'Source Code' not in doc.styles:
            doc.styles.add_style('Source Code', 1)
        code.style = doc.styles['Source Code']
        self.assertTrue(renumber_appendices(doc, NormocontrolReport()))
        self.assertIn('https://example.org/Г.1', self.body(doc))
        self.assertIn('`Г.1`', self.body(doc))
        self.assertEqual(code.text, 'SELECT Б.1 FROM values;')

    def test_hyperlinks_ref_fields_and_bookmarks_keep_targets_and_live_field_codes(self):
        doc = self.document()
        appendix = next(p for p in doc.paragraphs if p.text.startswith('ПРИЛОЖЕНИЕ Б'))
        start, end = OxmlElement('w:bookmarkStart'), OxmlElement('w:bookmarkEnd')
        start.set(qn('w:id'), '19')
        start.set(qn('w:name'), 'app_b')
        end.set(qn('w:id'), '19')
        appendix._p.insert(0, start)
        appendix._p.append(end)
        reference = doc.paragraphs[4]
        field(reference, ' REF app_b \\h ', 'Б')
        link, run, text = OxmlElement('w:hyperlink'), OxmlElement('w:r'), OxmlElement('w:t')
        link.set(qn('w:anchor'), 'app_b')
        text.text = 'Приложение Б'
        run.append(text)
        link.append(run)
        reference._p.append(link)
        self.assertTrue(renumber_appendices(doc, NormocontrolReport()))
        self.assertEqual(reference._p.xpath('./w:fldSimple/@w:instr'), [' REF app_b \\h '])
        self.assertEqual(reference._p.xpath('./w:fldSimple//w:t/text()'), ['А'])
        self.assertEqual(reference._p.xpath('./w:hyperlink/@w:anchor'), ['app_b'])
        self.assertEqual(reference._p.xpath('./w:hyperlink//w:t/text()'), ['Приложение А'])
        self.assertEqual(appendix._p.xpath('./w:bookmarkStart/@w:id'), ['19'])
        self.assertEqual(appendix._p.xpath('./w:bookmarkEnd/@w:id'), ['19'])

    def test_footnotes_and_header_references_are_updated_without_changing_relationships(self):
        doc = self.document()
        doc.sections[0].header.paragraphs[0].text = 'См. приложение Г.'
        part = Part(PackURI('/word/footnotes.xml'),
                    'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
                    f'<w:footnotes {nsdecls("w")}><w:footnote w:id="1"><w:p>'
                    '<w:r><w:t>По приложению Б.</w:t></w:r></w:p></w:footnote></w:footnotes>'.encode(),
                    doc.part.package)
        relationship = doc.part.relate_to(part, RT.FOOTNOTES)
        self.assertTrue(renumber_appendices(doc, NormocontrolReport()))
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, 'См. приложение Б.')
        root = parse_xml(part.blob)
        self.assertEqual(list(root.iter(qn('w:t')))[0].text, 'По приложению А.')
        self.assertIs(doc.part.rels[relationship].target_part, part)

    def test_equation_xml_is_untouched_but_external_number_changes(self):
        doc = self.document()
        paragraph = doc.paragraphs[4]
        math, run, value = OxmlElement('m:oMath'), OxmlElement('m:r'), OxmlElement('m:t')
        value.text = 'a+b=c'
        run.append(value)
        math.append(run)
        paragraph._p.insert(0, math)
        before = tostring(math, method='c14n')
        self.assertTrue(renumber_appendices(doc, NormocontrolReport()))
        self.assertEqual(tostring(paragraph._p.find(qn('m:oMath')), method='c14n'), before)
        self.assertIn('(Б.1)', paragraph.text)

    def test_tracked_or_locked_reference_and_number_inside_math_prevent_partial_edits(self):
        for protected in ('tracked', 'locked', 'math', 'unknown_field'):
            with self.subTest(protected=protected):
                doc = self.document()
                paragraph = doc.paragraphs[4]
                if protected == 'tracked':
                    container = OxmlElement('w:ins')
                    run = OxmlElement('w:r')
                    value = OxmlElement('w:t')
                    value.text = 'Приложение Б'
                    run.append(value)
                    container.append(run)
                    paragraph._p.append(container)
                elif protected == 'locked':
                    container, properties, lock = OxmlElement('w:sdt'), OxmlElement('w:sdtPr'), OxmlElement('w:lock')
                    lock.set(qn('w:val'), 'sdtContentLocked')
                    properties.append(lock)
                    container.append(properties)
                    content, run, value = OxmlElement('w:sdtContent'), OxmlElement('w:r'), OxmlElement('w:t')
                    value.text = 'Приложение Б'
                    run.append(value)
                    content.append(run)
                    container.append(content)
                    paragraph._p.append(container)
                elif protected == 'unknown_field':
                    field(paragraph, ' DOCVARIABLE custom ', 'Приложение Б')
                else:
                    math, run, value = OxmlElement('m:oMath'), OxmlElement('m:r'), OxmlElement('m:t')
                    value.text = '(Б.1)'
                    run.append(value)
                    math.append(run)
                    paragraph._p.append(math)
                before = doc._element.xml
                report = NormocontrolReport()
                self.assertFalse(renumber_appendices(doc, report))
                self.assertEqual(doc._element.xml, before)
                self.assertTrue(report.warnings)


if __name__ == '__main__':
    unittest.main()
