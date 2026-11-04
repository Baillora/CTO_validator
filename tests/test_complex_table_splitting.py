"""Сложные таблицы: перенос внешних строк, полей и исправлений без потерь."""
from types import SimpleNamespace
import unittest

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from lxml.etree import tostring

from sto.word_layout import (TableSplitSkipped, _table_row_pages, earlier_safe_boundary,
                             paginate_tables, safe_boundary, split_package, table_xml)
from tests.word_layout_fixture import FakeTableDocument, row_key


def package(nested=False):
    doc = Document()
    table = doc.add_table(rows=6, cols=2)
    for index, row in enumerate(table.rows):
        row.cells[0].text = f'row-{index}'
        row.cells[1].text = f'value-{index}'
        if index < 2:
            row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    if nested:
        inner = table.cell(4, 1).add_table(rows=2, cols=1)
        inner.cell(0, 0).text = 'Вложенные данные'
        inner.cell(1, 0).text = 'Продолжение вложенных данных'
    return doc._element.xml


def parts(xml):
    return parse_xml(xml.encode()).xpath('./w:body/w:tbl')


class ComplexTableSplittingTests(unittest.TestCase):
    def test_nested_table_moves_intact_with_its_outer_row(self):
        original = package(nested=True)
        with self.assertRaises(TableSplitSkipped):
            table_xml(original)
        _, table = table_xml(original, allow_nested=True)
        nested = table.xpath('.//w:tc/w:tbl')[0]
        original_nested = tostring(nested, method='c14n')
        output = split_package(original, 4, 'Окончание таблицы 1', complex_tables=True)
        tables = parts(output)
        self.assertEqual([len(t.findall(qn('w:tr'))) for t in tables], [4, 4])
        self.assertFalse(tables[0].xpath('.//w:tc/w:tbl'))
        self.assertEqual(tostring(tables[1].xpath('.//w:tc/w:tbl')[0], method='c14n'), original_nested)
        self.assertTrue(parse_xml(output.encode()).xpath('./w:body/w:p/w:pPr/w:pageBreakBefore'))
        for index in range(2, 6):
            self.assertEqual(output.count(f'>row-{index}<'), 1)

    def test_flat_opc_relationship_and_binary_parts_survive_nested_split(self):
        pkg_ns = 'http://schemas.microsoft.com/office/2006/xmlPackage'
        root = parse_xml(f'<pkg:package xmlns:pkg="{pkg_ns}"><pkg:part pkg:name="/word/document.xml">'
                         '<pkg:xmlData/></pkg:part><pkg:part pkg:name="/word/media/image1.png">'
                         '<pkg:binaryData>AQIDBA==</pkg:binaryData></pkg:part>'
                         '<pkg:part pkg:name="/word/_rels/document.xml.rels"><pkg:xmlData>'
                         '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         '<Relationship Id="rId77" Type="image" Target="media/image1.png"/>'
                         '</Relationships></pkg:xmlData></pkg:part></pkg:package>')
        root[0][0].append(parse_xml(package(True).encode()))
        before = [tostring(part, method='c14n') for part in root[1:]]
        result = parse_xml(split_package(tostring(root, encoding='unicode'), 4,
                                         'Окончание таблицы 1', complex_tables=True).encode())
        self.assertEqual([tostring(part, method='c14n') for part in result[1:]], before)
        self.assertEqual(len(list(result.iter(qn('w:tbl')))), 3)

    def test_vertical_group_is_moved_at_earlier_legal_outer_boundary(self):
        root, table = table_xml(package())
        rows = table.findall(qn('w:tr'))
        start, continuation = OxmlElement('w:vMerge'), OxmlElement('w:vMerge')
        start.set(qn('w:val'), 'restart')
        rows[3].find(qn('w:tc')).get_or_add_tcPr().append(start)
        rows[4].find(qn('w:tc')).get_or_add_tcPr().append(continuation)
        self.assertFalse(safe_boundary(table, 4))
        self.assertEqual(earlier_safe_boundary(table, 4), 3)
        output = parts(split_package(tostring(root, encoding='unicode'), 3,
                                     'Окончание таблицы 1', complex_tables=True))
        self.assertEqual([len(t.findall(qn('w:tr'))) for t in output], [3, 5])
        self.assertEqual(len(output[1].xpath('./w:tr/w:tc/w:tcPr/w:vMerge')), 2)

    def test_group_extending_from_header_has_no_fabricated_cut(self):
        _, table = table_xml(package())
        for row in table.findall(qn('w:tr'))[2:5]:
            row.find(qn('w:tc')).get_or_add_tcPr().append(OxmlElement('w:vMerge'))
        self.assertIsNone(earlier_safe_boundary(table, 4))

    def test_nested_vertical_merges_do_not_block_outer_boundary(self):
        root, table = table_xml(package(True), allow_nested=True)
        inner = table.xpath('.//w:tc/w:tbl')[0]
        inner.findall(qn('w:tr'))[1].find(qn('w:tc')).get_or_add_tcPr().append(OxmlElement('w:vMerge'))
        self.assertTrue(safe_boundary(table, 4))
        split_package(tostring(root, encoding='unicode'), 4, 'Окончание таблицы 1', complex_tables=True)

    def test_seq_header_preserves_original_fields_and_freezes_only_repeat(self):
        root, table = table_xml(package())
        paragraph = table.xpath('./w:tr[1]/w:tc[2]/w:p')[0]
        simple = OxmlElement('w:fldSimple')
        simple.set(qn('w:instr'), ' SEQ sample ')
        run, text = OxmlElement('w:r'), OxmlElement('w:t')
        text.text = '7'
        run.append(text)
        simple.append(run)
        paragraph.append(simple)
        for tag, value in (('fldChar', 'begin'), ('instrText', ' S'), ('instrText', 'EQ other '),
                           ('fldChar', 'separate'), ('t', '9'), ('fldChar', 'end')):
            run, node = OxmlElement('w:r'), OxmlElement('w:' + tag)
            if tag == 'fldChar':
                node.set(qn('w:fldCharType'), value)
            else:
                node.text = value
            run.append(node)
            paragraph.append(run)
        original_header = tostring(table.findall(qn('w:tr'))[0], method='c14n')
        output = parts(split_package(tostring(root, encoding='unicode'), 4,
                                     'Окончание таблицы 1', complex_tables=True))
        self.assertEqual(tostring(output[0].findall(qn('w:tr'))[0], method='c14n'), original_header)
        self.assertFalse(output[1].xpath('./w:tr[1]//w:fldSimple | ./w:tr[1]//w:fldChar | ./w:tr[1]//w:instrText'))
        self.assertTrue(all(value in output[1].xpath('./w:tr[1]//w:t/text()') for value in ('7', '9')))

    def test_seq_without_cached_result_is_not_invented(self):
        root, table = table_xml(package())
        field = OxmlElement('w:fldSimple')
        field.set(qn('w:instr'), 'SEQ sample')
        table.xpath('./w:tr[1]/w:tc[1]/w:p')[0].append(field)
        original = tostring(root, encoding='unicode')
        with self.assertRaisesRegex(TableSplitSkipped, 'сохранённого результата'):
            split_package(original, 4, 'Окончание таблицы 1', complex_tables=True)
        self.assertEqual(tostring(root, encoding='unicode'), original)

    def test_revisions_remain_revisions_with_distinct_ids_in_repeated_header(self):
        root, table = table_xml(package())
        paragraph = table.xpath('./w:tr[1]/w:tc[1]/w:p')[0]
        for name, ident, text_tag, value in (('ins', '10', 't', 'Вставлено'), ('del', '11', 'delText', 'Удалено')):
            revision, run, text = OxmlElement('w:' + name), OxmlElement('w:r'), OxmlElement('w:' + text_tag)
            revision.set(qn('w:id'), ident)
            revision.set(qn('w:author'), 'Автор')
            text.text = value
            run.append(text)
            revision.append(run)
            paragraph.append(revision)
        original = tostring(table.findall(qn('w:tr'))[0], method='c14n')
        output = parts(split_package(tostring(root, encoding='unicode'), 4,
                                     'Окончание таблицы 1', complex_tables=True))
        self.assertEqual(tostring(output[0].findall(qn('w:tr'))[0], method='c14n'), original)
        revisions = [n for t in output for n in t.xpath('./w:tr[1]//w:ins | ./w:tr[1]//w:del')]
        self.assertEqual(len(revisions), 4)
        self.assertEqual(len({node.get(qn('w:id')) for node in revisions}), 4)
        self.assertTrue(all(node.get(qn('w:author')) == 'Автор' for node in revisions))
        self.assertEqual(output[1].xpath('./w:tr[1]//w:delText/text()'), ['Удалено'])

    def test_header_format_revisions_are_also_rebased_without_accepting_them(self):
        root, table = table_xml(package())
        props = table.xpath('./w:tr[1]/w:tc[1]/w:p')[0].get_or_add_pPr()
        change = OxmlElement('w:pPrChange')
        change.set(qn('w:id'), '52')
        change.set(qn('w:author'), 'Редактор')
        change.append(OxmlElement('w:pPr'))
        props.append(change)
        output = parts(split_package(tostring(root, encoding='unicode'), 4,
                                     'Окончание таблицы 1', complex_tables=True))
        changes = [n for t in output for n in t.xpath('.//w:pPrChange')]
        self.assertEqual(len(changes), 2)
        self.assertNotEqual(changes[0].get(qn('w:id')), changes[1].get(qn('w:id')))
        self.assertEqual([n.get(qn('w:author')) for n in changes], ['Редактор', 'Редактор'])

    def test_page_mapping_ignores_nested_cells_with_their_own_row_numbers(self):
        def cell(level, row, page):
            return SimpleNamespace(NestingLevel=level, RowIndex=row,
                                   Range=SimpleNamespace(Duplicate=SimpleNamespace(
                                       Collapse=lambda _: None, Information=lambda _: page)))
        table = SimpleNamespace(NestingLevel=1, Range=SimpleNamespace(Cells=[
            cell(1, 1, 1), cell(2, 1, 99), cell(1, 2, 2)]))
        self.assertEqual(_table_row_pages(table, outer_only=True), {1: 1, 2: 2})

    def test_opt_in_pagination_imports_nested_content_as_two_outer_tables(self):
        pages = {i: 1 if i <= 4 else 2 for i in range(1, 7)}
        word = FakeTableDocument(package(), pages)
        _, table = table_xml(package(True), allow_nested=True)
        word.Tables[0] = word.make_table(table, pages, 'Таблица 1 – Данные\r')
        word.data_pages = {row_key(row): pages[i + 1] for i, row in enumerate(table.findall(qn('w:tr')))}
        self.assertEqual(paginate_tables(word, complex_tables=True), [])
        self.assertEqual(word.events, ['anchor', 'delete', 'insert'])
        self.assertEqual(word.Tables.Count, 2)
        imported = word.target.InsertXML.call_args.args[0]
        self.assertEqual(imported.count('Вложенные данные'), 1)
        self.assertEqual(len(parts(imported)), 2)


if __name__ == '__main__':
    unittest.main()
