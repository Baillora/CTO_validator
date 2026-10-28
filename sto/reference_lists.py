"""Единое оформление номеров источников без изменения их значения и отсылок."""
import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .safe_text import replace_text
from .xml_helpers import get_paragraph_numpr_info, parse_numbering_definitions


def resolve_reference_labels(doc, items):
    definitions = parse_numbering_definitions(doc)
    counters = {}
    for index, (p, zone, kind, meta) in enumerate(items):
        num_id, level = get_paragraph_numpr_info(p)
        definition = definitions.get(num_id, {}).get(level, {})
        auto = None
        if num_id is not None and definition.get('fmt') == 'decimal':
            key = (num_id, level)
            counters[key] = counters.get(key, definition.get('start', 1) - 1) + 1
            if level == 0 and definition.get('lvlText') in ('%1', '%1.', '%1)', '[%1]'):
                auto = counters[key]
        if zone.value != 'REFERENCES' or kind.value in ('STRUCTURAL_HEADING', 'EMPTY', 'APPENDIX_SEPARATOR'):
            continue
        text = p.text.strip()
        match = re.match(r'^(?:\[(\d+)\]|(\d+)[.)]|(\d+)\s)\s*(.*)$', text)
        if auto is not None:
            number, body = auto, text
        elif match:
            number = int(next(value for value in match.groups()[:3] if value is not None))
            body = match.group(4)
        else:
            number, body = None, text
        yield index, p, number, body, num_id is None or auto is not None


def normalize_reference_lists(doc, items, report):
    from .classifier import ParagraphType
    numbers = []
    for index, p, number, body, supported in list(resolve_reference_labels(doc, items)):
        _, zone, _, meta = items[index]
        if number is None or not supported:
            report.add_warning(f'Источник/продолжение «{p.text[:45]}»: номер не определен однозначно; автоматическая перенумерация не выполнялась')
            report._unresolved_reference_numbers = True
            continue
        if not replace_text(p, f'{number}. {body}'):
            continue
        # numId=0 отключает также нумерацию, унаследованную из стиля.
        p.style = doc.styles['Normal']
        pr = p._p.get_or_add_pPr()
        for old in list(pr.findall(qn('w:numPr'))):
            pr.remove(old)
        num = OxmlElement('w:numPr')
        value = OxmlElement('w:numId')
        value.set(qn('w:val'), '0')
        num.append(value)
        pr.append(num)
        items[index] = (p, zone, ParagraphType.NORMAL_TEXT, meta)
        numbers.append(str(number))
    from .validator import check_numbering_continuity
    check_numbering_continuity(numbers, 'Источник', '7.9.2', report)
