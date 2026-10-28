"""Статистика результата: продолжения строк литературы не считаются источниками."""
import re

from .classifier import analyze_document_zones


def collect_output_stats(doc):
    items = analyze_document_zones(doc)
    body = doc._body._element
    first = next((body.index(p._p) for p, z, _, _ in items if z.value != 'TITLE_ASSIGNMENT'), 0)
    return {
        'paragraphs_count': sum(bool(p.text.strip()) for p, _, _, _ in items),
        'tables_count': sum(body.index(t._tbl) >= first for t in doc.tables),
        'figures_count': sum(kind.value in ('FIGURE_CAPTION', 'DRAWING_WITH_CAPTION')
                             and z.value != 'TITLE_ASSIGNMENT' for _, z, kind, _ in items),
        'appendices_count': sum(kind.value == 'APPENDIX_HEADING' and bool(meta.get('letter')) for _, _, kind, meta in items),
        'sources_count': sum(z.value == 'REFERENCES' and bool(re.match(r'^\s*\d+[.)]\s+', p.text))
                             for p, z, kind, _ in items if kind.value != 'STRUCTURAL_HEADING'),
    }
