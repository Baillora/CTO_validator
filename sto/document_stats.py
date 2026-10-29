"""Статистика результата: продолжения строк литературы не считаются источниками."""
import re

from .classifier import analyze_document_zones
from docx.oxml.ns import qn


def collect_output_stats(doc):
    items = analyze_document_zones(doc)
    body = doc._body._element
    first = next((body.index(p._p) for p, z, _, _ in items if z.value != 'TITLE_ASSIGNMENT'), 0)
    tables_count = 0
    figures_count, sheet_numbers = 0, set()
    for _, zone, kind, meta in items:
        if kind.value not in ('FIGURE_CAPTION', 'DRAWING_WITH_CAPTION') or zone.value == 'TITLE_ASSIGNMENT':
            continue
        if meta.get('sheet') is None or meta.get('number') not in sheet_numbers:
            figures_count += 1
        if meta.get('sheet') is not None:
            sheet_numbers.add(meta.get('number'))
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
