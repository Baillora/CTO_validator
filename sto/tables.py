"""Обход таблиц и ширина вложенной таблицы в пределах родительской ячейки."""
import copy
import re

from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Twips
from docx.table import _Cell
from lxml.etree import tostring
from .page_layout import content_width_mm

PROTECTED = {qn('w:' + name) for name in ('ins', 'del', 'moveFrom', 'moveTo', 'sdt')}


def table_has_content(table):
    from .xml_helpers import has_significant_content

    root = table._tbl
    return (any((node.text or '').strip() for node in root.iter(qn('w:t')))
            or has_significant_content(root)
            or bool(root.xpath('.//w:tbl | .//w:cellIns | .//w:cellDel | .//w:cellMerge | '
                               './/w:trPrChange | .//w:tcPrChange | .//w:tblPrChange')))


def nested_header_tables(row):
    """Содержимое вложенных таблиц по физическим ячейкам, без меток пересохранения Word."""
    result = []
    for cell in row._tr.findall(qn('w:tc')):
        tables = []
        for table in cell.findall(qn('w:tbl')):
            clone = copy.deepcopy(table)
            for node in clone.iter():
                for attr in list(node.attrib):
                    if attr.startswith(qn('w:rsid')) or attr in (qn('w14:paraId'), qn('w14:textId')):
                        node.attrib.pop(attr)
            for mark in list(clone.iter(qn('w:lastRenderedPageBreak'))):
                mark.getparent().remove(mark)
            tables.append(tostring(clone, method='c14n', exclusive=True))
        result.append(tables)
    return result


def fit_cell_padding(cell, font_size):
    """Уменьшает поля узкой ячейки с числом или коротким текстом на одной строке."""
    text = cell.text.strip()
    if cell.width is None:
        return
    if re.fullmatch(r'[+−-]?[0-9]+(?:[.,][0-9]+)?', text):
        width = sum(0.5 if char.isdigit() else 0.25 if char in '.,' else 0.6 for char in text)
    elif re.fullmatch(r'[А-Яа-яЁёA-Za-z]{2,8}:', text):
        width = 0.65 * (len(text) - 1) + 0.3
    else:
        return
    # Табличные цифры Liberation/Astra Serif занимают половину кегля.
    # Оставляем ещё 1 пт запаса под границы и разницу в метриках шрифта.
    padding = max(0, int((cell.width.twips - width * font_size * 20 - 20) // 2))
    if padding >= 120:
        return
    props = cell._tc.get_or_add_tcPr()
    margins = props.find(qn('w:tcMar'))
    if margins is None:
        margins = OxmlElement('w:tcMar')
        props.insert_element_before(margins, 'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark',
                                    'w:headers', 'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange')
    for name in ('left', 'right', 'start', 'end'):
        node = margins.find(qn('w:' + name))
        if node is None:
            if name in ('start', 'end'):
                continue
            node = OxmlElement('w:' + name)
            margins.append(node)
        node.set(qn('w:w'), str(padding))
        node.set(qn('w:type'), 'dxa')


def unmerge_empty_header_columns(table):
    """Разделяет пустые ячейки, объединённые из шапки в строки данных."""
    def grid_cells(row):
        start = row._tr.grid_before
        for cell in row._tr.tc_lst:
            span = cell.grid_span
            yield (start, span), cell
            start += span

    def is_empty(cell):
        return (not any((node.text or '').strip() for node in cell.iter(qn('w:t')))
                and all(child.tag in (qn('w:tcPr'), qn('w:p')) for child in cell)
                and not cell.xpath('./w:tcPr/w:cellMerge | ./w:tcPr/w:tcPrChange')
                and all(not has_significant_content(p) for p in cell.findall(qn('w:p'))))

    from .xml_helpers import has_significant_content
    if len(table.rows) < 3:
        return
    active = {key: [cell] for key, cell in grid_cells(table.rows[0])
              if cell.vMerge == 'restart' and is_empty(cell)}
    groups = list(active.values())
    for row in table.rows[1:]:
        if not active:
            break
        cells = dict(grid_cells(row))
        for key, group in list(active.items()):
            cell = cells.get(key)
            if cell is None or cell.vMerge != 'continue':
                del active[key]
            else:
                group.append(cell)
    for group in groups:
        if len(group) >= 3 and all(is_empty(cell) for cell in group):
            for cell in group:
                cell.tcPr.remove(cell.tcPr.find(qn('w:vMerge')))


def document_tables(doc):
    def visit(table):
        yield table
        seen = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                for nested in cell.tables:
                    if not any(a.tag in PROTECTED for a in nested._tbl.iterancestors()):
                        yield from visit(nested)
    for table in doc.tables:
        yield from visit(table)


def body_block(element):
    while element.getparent() is not None and element.getparent().tag != qn('w:body'):
        element = element.getparent()
    return element


def available_table_width(doc, table):
    if not isinstance(table._parent, _Cell):
        return content_width_mm(doc, table)
    cell = table._parent
    width = cell.width.mm if cell.width is not None else content_width_mm(doc, table)
    parent = next((a for a in cell._tc.iterancestors() if a.tag == qn('w:tbl')), None)
    margins = 0
    for name in ('left', 'right'):
        own = cell._tc.find('./' + qn('w:tcPr') + '/' + qn('w:tcMar') + '/' + qn('w:' + name))
        inherited = parent.find('./' + qn('w:tblPr') + '/' + qn('w:tblCellMar') + '/' + qn('w:' + name)) if parent is not None else None
        node = own if own is not None else inherited
        value = int(node.get(qn('w:w'), '0')) if node is not None and node.get(qn('w:type'), 'dxa') == 'dxa' else 0
        margins += Twips(max(value, 0)).mm
    return max(1, min(content_width_mm(doc, table), width - margins))
