"""Обход таблиц и ширина вложенной таблицы в пределах родительской ячейки."""
from docx.oxml.ns import qn
from docx.shared import Twips
from docx.table import _Cell
from .page_layout import content_width_mm

PROTECTED = {qn('w:' + name) for name in ('ins', 'del', 'moveFrom', 'moveTo', 'sdt')}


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
