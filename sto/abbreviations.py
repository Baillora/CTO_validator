"""Перечень сокращений: столбец, тире, отсутствие конечной пунктуации и алфавит."""
import copy
import re
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.text.paragraph import Paragraph
from .safe_text import replace_text, visible_text
from .validation_helpers import alphabetical_key


def normalize_abbreviations(doc, items, report):
    blocks, current = [], None
    for p, zone, kind, meta in items:
        if kind.value == 'STRUCTURAL_HEADING':
            current = [] if any(word in meta.get('title', '').upper() for word in ('СОКРАЩЕНИЙ', 'ОБОЗНАЧЕНИЙ', 'УСЛОВНЫХ')) else None
            if current is not None:
                blocks.append(current)
        elif current is not None:
            if zone.value != 'TOC_ABBR' or kind.value.startswith('HEADING_'):
                current = None
            elif kind.value != 'EMPTY':
                current.append(p)
    completed = partial = 0
    for block in blocks:
        if not block:
            partial += 1
            report.add_warning('Перечень сокращений: записи не распознаны; проверьте перечень вручную (СТО п. 7.3.3)')
            continue
        prepared = []
        for p in block:
            value = visible_text(p).strip().rstrip(' .;,')
            match = re.fullmatch(r'(.+?)(?:[ \u00a0]+[–—-][ \u00a0]+|[ \t]*:[ \t]*|\t+)(\S.*)', value, re.S)
            unsafe = p._p.xpath('.//w:sectPr | .//w:br[@w:type="page"] | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:sdt | .//m:oMath | .//w:drawing | .//w:pict | .//w:object')
            if match is None or unsafe:
                break
            key, description = match.group(1).strip(), match.group(2).strip()
            if not key or len(key) > 60:
                break
            text = key + ' – ' + description
            clone = copy.deepcopy(p._p)
            if not replace_text(Paragraph(clone, p._parent), text):
                break
            prepared.append((p, key, text))
        else:
            parent = block[0]._p.getparent()
            positions = []
            if parent is not None and all(p._p.getparent() is parent for p in block):
                positions = sorted(parent.index(p._p) for p in block)
            simple_range = bool(positions) and all(node.tag == qn('w:p') for node in list(parent)[positions[0]:positions[-1] + 1])
            if simple_range:
                ordered = sorted(prepared, key=lambda item: alphabetical_key(item[1]))
                changed = [p._p for p, _, _ in prepared] != [p._p for p, _, _ in ordered]
                for p, _, text in prepared:
                    changed |= visible_text(p) != text or p.style.name != 'Normal'
                    changed |= any(value is not None and value != 0 for value in
                                   (p.paragraph_format.left_indent, p.paragraph_format.right_indent, p.paragraph_format.first_line_indent))
                    replace_text(p, text)
                    p.style = doc.styles['Normal']
                    pf = p.paragraph_format
                    pf.left_indent = pf.right_indent = pf.first_line_indent = Mm(0)
                    pf.space_before = pf.space_after = Pt(0)
                    pf.line_spacing = 1.0
                    props = p._p.get_or_add_pPr()
                    for node in list(props.findall(qn('w:numPr'))):
                        props.remove(node)
                    num, ident = OxmlElement('w:numPr'), OxmlElement('w:numId')
                    ident.set(qn('w:val'), '0')
                    num.append(ident)
                    props.append(num)
                    parent.remove(p._p)
                for position, (p, _, _) in zip(positions, ordered):
                    parent.insert(position, p._p)
                completed += 1
                if changed:
                    report.add_auto_fixed('Перечень сокращений: восстановлены алфавитный порядок, тире, нулевые отступы и отсутствие конечных знаков (СТО п. 7.3.3)')
                continue
        partial += 1
        report.add_warning('Перечень сокращений: неоднозначные строки/поля или разрывы; автоматическая перестановка пропущена (СТО п. 7.3.3)')
    if blocks:
        report.set_check('Перечень сокращений (7.3.3)', 'needs_review' if partial else 'checked',
                         f'Нормализовано перечней: {completed}; требуют ручной проверки: {partial}.')
