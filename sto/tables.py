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


def fit_numeric_cell_padding(cell, font_size):
    """Поля узкой графы не должны разбивать целое число на отдельные цифры."""
    text = cell.text.strip()
    if cell.width is None or not re.fullmatch(r'[0-9]+', text):
        return
    # Табличные цифры Liberation/Astra Serif занимают половину кегля.
    # Оставляем ещё 1 пт запаса; ширина графы и размер шрифта сохраняются.
    padding = max(0, int((cell.width.twips - len(text) * font_size * 10 - 20) // 2))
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
