"""Статистика результата: продолжения строк литературы не считаются источниками."""
import re

from .classifier import analyze_document_zones
from docx.oxml.ns import qn


def collect_output_stats(doc, work_type=None):
    items = analyze_document_zones(doc, work_type=work_type)
    body = doc._body._element
    from .title_layout import framed_title_end_index
    first = framed_title_end_index(doc)
    if first is None:
        first = next((body.index(p._p) for p, z, _, _ in items if z.value != 'TITLE_ASSIGNMENT'), 0)
    from .title_layout import frontmatter_end_index
    boundary = frontmatter_end_index(doc)
    if boundary is not None:
        first = min(first, boundary)
    tables_count = 0
    figures_count, sheet_numbers = 0, set()
    from .embedded_captions import figure_records
    for number, sheet in figure_records(doc, items):
        if sheet in (None, 1) or number not in sheet_numbers:
            figures_count += 1
        sheet_numbers.add(number)
    for table in doc.tables:
        if body.index(table._tbl) < first:
            continue
        previous = table._tbl.getprevious()
        while previous is not None and previous.tag == qn('w:p') and not ''.join(previous.itertext()).strip():
            previous = previous.getprevious()
        label = ''.join(previous.xpath('.//w:t/text()')) if previous is not None and previous.tag == qn('w:p') else ''
        if not re.match(r'^(?:Продолжение|Окончание)\s+таблицы\s+', label, re.IGNORECASE):
            tables_count += 1
    return {
        'paragraphs_count': sum(bool(p.text.strip()) for p, _, _, _ in items),
        'tables_count': tables_count,
        'figures_count': figures_count,
        'appendices_count': sum(kind.value == 'APPENDIX_HEADING' and bool(meta.get('letter')) for _, _, kind, meta in items),
        'sources_count': sum(z.value == 'REFERENCES' and bool(re.match(r'^\s*\d+[.)]\s+', p.text))
                             for p, z, kind, _ in items if kind.value != 'STRUCTURAL_HEADING'),
    }
