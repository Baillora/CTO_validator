"""Регрессии отступов стандартных списков Word по п. 7.4.12 СТО."""
from copy import deepcopy
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from sto.formatter import process_docx_document
from sto.xml_helpers import get_paragraph_numpr_info, normalize_numbering_bullet_markers, parse_numbering_definitions


def bullet_level(doc):
    """Уровень нумерации, используемый встроенным стилем List Bullet."""
    num_id = doc.styles['List Bullet'].element.pPr.numPr.numId.val
    root = doc.part.numbering_part.element
    num = next(node for node in root.findall(qn('w:num'))
               if node.get(qn('w:numId')) == str(num_id))
    abstract_id = num.find(qn('w:abstractNumId')).get(qn('w:val'))
    abstract = next(node for node in root.findall(qn('w:abstractNum'))
                    if node.get(qn('w:abstractNumId')) == abstract_id)
    return abstract.find(qn('w:lvl'))


class WordListIndentTests(unittest.TestCase):
    def assert_bullet_indent(self, doc):
        level = bullet_level(doc)
        indent = level.find(qn('w:pPr')).find(qn('w:ind'))
        self.assertEqual(indent.get(qn('w:left')), '0')
        self.assertEqual(indent.get(qn('w:firstLine')), '709')
        for attr in ('hanging', 'hangingChars', 'firstLineChars', 'leftChars', 'start', 'startChars'):
            self.assertNotIn(qn('w:' + attr), indent.attrib)
        self.assertEqual(level.find(qn('w:lvlText')).get(qn('w:val')), '–')
        return dict(indent.attrib)

    def test_standard_word_bullet_drops_hanging_indent(self):
        doc = Document()
        doc.add_paragraph('Элемент перечня;', style='List Bullet')
        indent = bullet_level(doc).find(qn('w:pPr')).find(qn('w:ind'))
        self.assertIn(qn('w:hanging'), indent.attrib)
        normalize_numbering_bullet_markers(doc)
        expected = self.assert_bullet_indent(doc)
        normalize_numbering_bullet_markers(doc)
        self.assertEqual(self.assert_bullet_indent(doc), expected)

    def test_character_and_logical_indents_cannot_override_canonical_indent(self):
        doc = Document()
        indent = bullet_level(doc).find(qn('w:pPr')).find(qn('w:ind'))
        for attr in ('hangingChars', 'firstLineChars', 'leftChars', 'start', 'startChars'):
            indent.set(qn('w:' + attr), '100')
        normalize_numbering_bullet_markers(doc)
        self.assert_bullet_indent(doc)

    def test_numbering_style_selects_nested_level(self):
        doc = Document()
        style = doc.styles.add_style('Вложенный пункт', WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = doc.styles['List Bullet']
        root_level = bullet_level(doc)
        nested = deepcopy(root_level)
        nested.set(qn('w:ilvl'), '1')
        style_link = nested.find(qn('w:pStyle'))
        if style_link is None:
            style_link = OxmlElement('w:pStyle')
            nested.insert(2, style_link)
        style_link.set(qn('w:val'), style.style_id)
        root_level.getparent().append(nested)
        paragraph = doc.add_paragraph('Вложенный элемент.', style=style)
        paragraph.paragraph_format.left_indent = Mm(8)
        paragraph.paragraph_format.first_line_indent = Mm(-3)
        with tempfile.TemporaryDirectory() as folder:
            source, output = Path(folder) / 'source.docx', Path(folder) / 'out.docx'
            doc.save(source)
            process_docx_document(str(source), str(output), update_word=False)
            saved = Document(output)
            item = saved.paragraphs[0]
            self.assertEqual(get_paragraph_numpr_info(item, parse_numbering_definitions(saved))[1], 1)
            self.assertEqual(item.paragraph_format.left_indent.twips, Mm(8).twips)
            self.assertEqual(item.paragraph_format.first_line_indent.twips, Mm(-3).twips)

    def test_full_formatting_preserves_bullets_and_indent_on_second_pass(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        texts = ['Первый пункт;', 'Второй пункт.']
        for text in texts:
            doc.add_paragraph(text, style='List Bullet')
        with tempfile.TemporaryDirectory() as folder:
            source, first, second = (Path(folder) / name for name in ('source.docx', 'first.docx', 'second.docx'))
            doc.save(source)
            process_docx_document(str(source), str(first), update_word=False)
            output = Document(first)
            expected = self.assert_bullet_indent(output)
            process_docx_document(str(first), str(second), update_word=False)
            again = Document(second)
            self.assertEqual(self.assert_bullet_indent(again), expected)
            for document in (output, again):
                self.assertEqual([p.text for p in document.paragraphs if p.style.name == 'List Bullet'], texts)

    def test_only_numeric_items_under_lettered_item_get_extra_indent(self):
        doc = Document()
        doc.add_paragraph('ВВЕДЕНИЕ')
        doc.add_paragraph('2) Проверили захват сетевого трафика.').paragraph_format.left_indent = Mm(8)
        doc.add_paragraph('а) Для проверки соединения выполнили:')
        doc.add_paragraph()
        doc.add_paragraph('1) Подготовку параметров;')
        doc.add_paragraph('2) Проверку результата.')
        doc.add_paragraph('Между этапами сохранили журнал.')
        doc.add_paragraph('3) Проанализировали результат.')
        doc.add_paragraph('б) Параметры описаны в таблице.')
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Значение'
        doc.add_paragraph('4) Сопоставили полученные данные.')

        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / 'source.docx'
            doc.save(source)
            for name in ('first.docx', 'second.docx'):
                output = Path(folder) / name
                process_docx_document(str(source), str(output), update_word=False)
                items = [p for p in Document(output).paragraphs if p.text.startswith(('1)', '2)', '3)', '4)'))]
                self.assertEqual([p.text[:3] for p in items], ['2)\xa0', '1)\xa0', '2)\xa0', '3)\xa0', '4)\xa0'])
                self.assertEqual([p.paragraph_format.left_indent.twips for p in items],
                                 [0, Mm(8).twips, Mm(8).twips, 0, 0])
                self.assertTrue(all(p.paragraph_format.first_line_indent.twips == Mm(12.5).twips for p in items))
                source = output


if __name__ == '__main__':
    unittest.main()
