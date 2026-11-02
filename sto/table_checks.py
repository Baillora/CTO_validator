"""Табличные сноски внутри таблицы (СТО 7.6.12)."""
import copy
import re
from collections import Counter
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.run import Run
from .tables import document_tables, body_block
from .validation_helpers import read_visible_text

NOTE = re.compile(r'^\s*(\*{1,3}|\d+\))\s+\S')
STAR = re.compile(r'(?<=[\w)])(\*{1,3})(?=[\s,.;)]|$)')


def tables_in_content(doc, items):
    metadata = {p._p: zone.value for p, zone, _, _ in items}
    zones, zone = {}, 'TITLE_ASSIGNMENT'
    for block in doc._body._element:
        zone = metadata.get(block, zone)
        zones[block] = zone
    for table in document_tables(doc):
        if zones.get(body_block(table._tbl)) in ('BODY', 'APPENDIX', 'TOC_ABBR'):
            yield table


def table_notes(table):
    paragraphs, seen = [], set()
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            if cell._tc in seen:
                continue
            seen.add(cell._tc)
            paragraphs.extend((row_index, p) for p in cell.paragraphs)
    numeric = set()
    for _, paragraph in paragraphs:
        for run in paragraph.runs:
            if run.font.superscript and re.fullmatch(r'\d+\)', run.text.strip()):
                numeric.add(run.text.strip())
    notes, references = [], []
    for row, paragraph in paragraphs:
        text = read_visible_text(paragraph)
        match = NOTE.match(text)
        if match and (match[1].startswith('*') or match[1] in numeric):
            notes.append((row, paragraph, match[1], match.start(1), match.end(1)))
            continue
        references.extend((paragraph, match[1], match.start(1), match.end(1)) for match in STAR.finditer(text))
        offset = 0
        for run in paragraph.runs:
            if run.font.superscript and run.text.strip() in numeric:
                first = offset + len(run.text) - len(run.text.lstrip())
                references.append((paragraph, run.text.strip(), first, first + len(run.text.strip())))
            offset += len(run.text)
    return paragraphs, notes, references


def superscript_span(paragraph, start, end):
    text = read_visible_text(paragraph)
    if ''.join(run.text for run in paragraph.runs) != text:
        return False
    position, changes = 0, []
    for run in paragraph.runs:
        value = run.text
        left, right = max(0, start - position), min(len(value), end - position)
        position += len(value)
        if left >= right:
            continue
        if any(node.tag not in (qn('w:rPr'), qn('w:t')) for node in run._r) or run._r.xpath('./w:rPr/w:rPrChange'):
            return False
        if not run.font.superscript:
            changes.append((run, value, left, right))
    for run, value, left, right in changes:
        for part, super_script in ((value[:left], False), (value[left:right], True), (value[right:], False)):
            if not part:
                continue
            clone = copy.deepcopy(run._r)
            replacement = Run(clone, paragraph)
            replacement.text = part
            if super_script:
                replacement.font.superscript = True
            run._r.addprevious(clone)
        run._r.getparent().remove(run._r)
    return True


def normalize_table_footnotes(doc, items, report):
    changed = False
    for table in tables_in_content(doc, items):
        _, notes, references = table_notes(table)
        if not notes:
            continue
        marks = {mark for _, _, mark, _, _ in notes}
        cited = {mark for _, mark, _, _ in references}
        for paragraph, mark, start, end in references:
            if mark in marks:
                before = paragraph._p.xml
                superscript_span(paragraph, start, end)
                changed |= before != paragraph._p.xml
        for _, paragraph, mark, start, end in notes:
            if mark not in cited:
                continue  # Строка с «*» может быть обычным списком внутри ячейки.
            before = paragraph._p.xml
            if superscript_span(paragraph, start, end):
                pf = paragraph.paragraph_format
                pf.first_line_indent = pf.left_indent = pf.right_indent = Mm(0)
                pf.space_before = pf.space_after = Pt(0)
                pf.line_spacing = 1.0
                paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            changed |= before != paragraph._p.xml
    if changed:
        report.add_auto_fixed('Табличные сноски: распознанные знаки сделаны надстрочными, пояснения оформлены без отступа (СТО п. 7.6.12)')


def is_superscript(paragraph, start, end):
    if ''.join(run.text for run in paragraph.runs) != read_visible_text(paragraph):
        return False
    offset = 0
    for run in paragraph.runs:
        if offset < end and offset + len(run.text) > start and not run.font.superscript:
            return False
        offset += len(run.text)
    return offset >= end


def check_table_footnotes(doc, items, report):
    count = issues = 0
    for index, table in enumerate(tables_in_content(doc, items), 1):
        paragraphs, notes, references = table_notes(table)
        count += len(notes)
        labels = Counter(mark for _, _, mark, _, _ in notes)
        cited = {mark for _, mark, _, _ in references}
        note_cells = {next(a for a in p._p.iterancestors() if a.tag == qn('w:tc')) for _, p, _, _, _ in notes}
        data_rows = [row for row, p in paragraphs if read_visible_text(p).strip()
                     and next(a for a in p._p.iterancestors() if a.tag == qn('w:tc')) not in note_cells]
        for row, paragraph, mark, _, _ in notes:
            if data_rows and row < max(data_rows):
                issues += 1
                report.add_warning(f'Таблица {index}: сноска {mark} находится до последних строк данных; перенесите пояснение в конец таблицы над нижней линией (СТО п. 7.6.12)')
            if mark not in cited or labels[mark] > 1:
                issues += 1
                report.add_warning(f'Таблица {index}: сноска {mark} не имеет однозначного знака в данных или повторяется (СТО п. 7.6.12)')
        signs = [(p, mark, start, end) for _, p, mark, start, end in notes]
        for paragraph, mark, start, end in signs + references:
            if not is_superscript(paragraph, start, end):
                issues += 1
                report.add_warning(f'Таблица {index}: знак сноски {mark} должен быть надстрочным; защищённый знак исправьте вручную (СТО п. 7.6.12)')
        for mark in cited - set(labels):
            issues += 1
            report.add_warning(f'Таблица {index}: для возможного знака сноски {mark} не найдено пояснение в конце таблицы (СТО п. 7.6.12)')
        if any(p._p.xpath('.//w:footnoteReference') for _, p in paragraphs):
            issues += 1
            report.add_warning(f'Таблица {index}: обнаружена подстрочная сноска Word; табличное пояснение должно находиться внутри таблицы над нижней линией (СТО п. 7.6.12)')
    report.set_check('Табличные сноски', 'needs_review' if issues else 'checked',
                     f'Распознано пояснений: {count}; замечаний: {issues}. Числовые знаки распознаются по надстрочному начертанию.')


def check_table_fonts(doc, items, report):
    from . import config as cfg
    checked = unknown = issues = 0
    for table in tables_in_content(doc, items):
        seen = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                for paragraph in cell.paragraphs:
                    for node in paragraph._p.iter(qn('w:r')):
                        if node.find(qn('w:t')) is None:
                            continue
                        if any(a.tag in {qn('w:drawing'), qn('w:pict'), qn('w:ins'), qn('w:del'), qn('w:sdt')} for a in node.iterancestors()):
                            unknown += 1
                            continue
                        run = Run(node, paragraph)
                        character_style = run.style
                        name = run.font.name or (character_style.font.name if character_style is not None else None)
                        size = run.font.size or (character_style.font.size if character_style is not None else None)
                        style, visited = paragraph.style, set()
                        while style is not None and style.style_id not in visited:
                            visited.add(style.style_id)
                            name, size = name or style.font.name, size or style.font.size
                            style = style.base_style
                        if name is None or size is None:
                            unknown += 1
                            continue
                        checked += 1
                        if name not in (cfg.PRIMARY_FONT, cfg.FALLBACK_FONT, 'PT Astra Serif') or not 10 <= size.pt <= 12:
                            issues += 1
                            report.add_warning(f'Текст таблицы «{run.text[:40]}»: {name}, {size.pt:g} пт; требуется гарнитура СТО и кегль 10–12 пт (СТО п. 7.6.4)')
    report.set_check('Шрифт таблиц', 'needs_review' if issues or unknown else 'checked',
                     f'Проверено текстовых фрагментов: {checked}; замечаний: {issues}; не определено/защищено: {unknown}. Включая вложенные таблицы.')
