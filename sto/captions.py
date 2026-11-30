"""Подписи рисунков: видимый текст и поля SEQ хранятся в одном порядке.

Paragraph.text не включает результат fldSimple. Перезапись только обычных runs
оставляет старое поле в конце подписи, где Word снова показывает его номер.
"""
import copy
from itertools import accumulate
import re
from typing import NamedTuple

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.run import Run

from . import config as cfg
from .safe_text import replace_text
from .xml_helpers import set_run_fonts


SEQ = re.compile(r'^\s*SEQ\s+(?:"([^"]+)"|([^\s\\]+))', re.I)
FIGURE_SEQUENCES = {'рисунок', 'рис', 'figure'}


class SequenceField(NamedTuple):
    start: int
    end: int
    name: str
    value: str


def _visible(element):
    if element.tag in {qn('w:pPr'), qn('w:rPr'), qn('w:drawing'), qn('w:pict'), qn('w:object'),
                       qn('w:instrText'), qn('w:del'), qn('w:moveFrom'), qn('m:oMath'), qn('m:oMathPara')}:
        return ''
    if element.tag == qn('w:t'):
        return element.text or ''
    if element.tag in {qn('w:br'), qn('w:cr'), qn('w:tab')}:
        return ' '
    return ''.join(_visible(child) for child in element)


def _parts(paragraph):
    """Разбиваем runs на XML-части, не теряя изображения и свойства текста."""
    parts = []
    for child in paragraph._p:
        if child.tag == qn('w:pPr'):
            continue
        if child.tag != qn('w:r'):
            parts.append(copy.deepcopy(child))
            continue
        for item in child:
            if item.tag == qn('w:rPr'):
                continue
            run = OxmlElement('w:r')
            run.attrib.update(child.attrib)
            if child.rPr is not None:
                run.append(copy.deepcopy(child.rPr))
            run.append(copy.deepcopy(item))
            parts.append(run)
    return parts


def _sequence_fields(parts):
    fields, stack = [], []
    for index, part in enumerate(parts):
        if part.tag == qn('w:fldSimple'):
            if not stack and (match := SEQ.match(part.get(qn('w:instr'), ''))):
                name = (match[1] or match[2]).casefold()
                fields.append(SequenceField(index, index, name, _visible(part).strip()))
            continue
        node = part.find(qn('w:fldChar'))
        if node is not None:
            kind = node.get(qn('w:fldCharType'))
            if kind == 'begin':
                stack.append((index, []))
            elif kind == 'end' and stack:
                start, code = stack.pop()
                if not stack and (match := SEQ.match(''.join(code))):
                    name = (match[1] or match[2]).casefold()
                    value = ''.join(_visible(p) for p in parts[start:index + 1]).strip()
                    fields.append(SequenceField(start, index, name, value))
        elif stack:
            code = part.find(qn('w:instrText'))
            if code is not None:
                stack[-1][1].append(code.text or '')
    return fields


def _trailing_duplicate(paragraph, source):
    """SEQ с тем же номером, приклеенный к концу уже пронумерованной подписи."""
    match = cfg.RE_FIGURE_CAPTION.match(source.strip())
    if not match or not paragraph._p.xpath('./w:fldSimple | ./w:r/w:fldChar'):
        return None
    parts = _parts(paragraph)
    offsets = list(accumulate((len(_visible(part)) for part in parts), initial=0))
    fields = _sequence_fields(parts)
    number_end = len(source) - len(source.lstrip()) + match.end(2)
    value = match[2].rsplit('.', 1)[-1]
    number_start = number_end - len(value)
    primary = next((field for field in fields if field.value == value
                    and offsets[field.start] == number_start and offsets[field.end + 1] == number_end), None)
    for field in fields:
        start = offsets[field.start]
        if (start > number_end and field.value == value
                and (field.name in FIGURE_SEQUENCES or (primary and field.name == primary.name))
                and not source[start - 1].isspace() and not source[offsets[field.end + 1]:].strip(' .')):
            return parts, offsets, field, primary, number_start, number_end
    return None


def _recover_caption_sequence(paragraph, duplicate):
    parts, offsets, field, primary, number_start, number_end = duplicate
    first, last = field.start, field.end
    # Переносим вместе с полем диапазон перекрёстной ссылки на его номер.
    marker_pairs = {(qn('w:bookmarkStart'), qn('w:bookmarkEnd')),
                    (qn('w:commentRangeStart'), qn('w:commentRangeEnd'))}
    while first > 0 and last + 1 < len(parts):
        opening, closing = parts[first - 1], parts[last + 1]
        if ((opening.tag, closing.tag) not in marker_pairs
                or opening.get(qn('w:id')) != closing.get(qn('w:id'))):
            break
        first -= 1
        last += 1
    if primary:
        prefix, suffix = parts[first:field.start], parts[field.end + 1:last + 1]
        replacement = (parts[:primary.start] + prefix + parts[primary.start:primary.end + 1]
                       + suffix + parts[primary.end + 1:first] + parts[last + 1:])
    else:
        index = next((i for i in range(first) if offsets[i] <= number_start < number_end <= offsets[i + 1]), None)
        text = parts[index].find(qn('w:t')) if index is not None and parts[index].tag == qn('w:r') else None
        if text is None:
            return False
        value = text.text or ''
        head = value[:number_start - offsets[index]]
        tail = value[number_end - offsets[index]:]
        tail_run = copy.deepcopy(parts[index])
        for node, content in ((text, head), (tail_run.find(qn('w:t')), tail)):
            node.text = content
            node.set(qn('xml:space'), 'preserve')
        replacement = (parts[:index] + ([parts[index]] if head else []) + parts[first:last + 1]
                       + ([tail_run] if tail else []) + parts[index + 1:first] + parts[last + 1:])
    for child in list(paragraph._p):
        if child.tag != qn('w:pPr'):
            paragraph._p.remove(child)
    paragraph._p.extend(replacement)
    return True


def figure_caption_text(paragraph, drop_extra_sequences=True):
    """Считывает cached-номер SEQ, убирая только поля, дублирующие его в названии."""
    raw = _visible(paragraph._p)
    duplicate = _trailing_duplicate(paragraph, raw) if drop_extra_sequences else None
    if duplicate:
        _, offsets, field, _, _, _ = duplicate
        raw = raw[:offsets[field.start]] + raw[offsets[field.end + 1]:]
    return raw.strip()


def normalize_figure_title(title):
    from .typography import clean_run_text
    title = re.sub(r'^(?:(?:Рисунок|Рис\.)\s*(?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\s*[-—–\.:]?\s*)+',
                   '', title.strip(), flags=re.IGNORECASE).strip()
    title = title.rstrip('.').strip()
    title = re.sub(r'^[«"“„](.*)[»"”]$', r'\1', title).strip().rstrip('.')
    title = clean_run_text(' '.join(title.split())).rstrip('.')
    first_letter = re.search(r'[A-Za-zА-Яа-яЁё]', title)
    if first_letter:
        i = first_letter.start()
        title = title[:i] + title[i].upper() + title[i + 1:]
    return title


def split_figure_sheet(title):
    match = re.fullmatch(r'(.*?)\s*,\s*лист\s+(\d+)\s*\.?', title.strip(), re.IGNORECASE)
    return (match.group(1).rstrip(',').strip(), int(match.group(2))) if match else (title, None)


def figure_caption_label(number, title, sheet=None):
    title, parsed_sheet = split_figure_sheet(title)
    sheet = parsed_sheet if sheet is None else sheet
    label = f'Рисунок {number}'
    if title or sheet is None:
        label += ' – ' + normalize_figure_title(title)
    if sheet is not None:
        label += f', лист {sheet}'
    return label


def write_figure_caption(paragraph, number, title, sheet=None):
    """Исправляет подпись с сохранением полей, формул и свойств фрагментов текста."""
    label = figure_caption_label(number, title, sheet)
    duplicate = _trailing_duplicate(paragraph, _visible(paragraph._p))
    if duplicate and not _recover_caption_sequence(paragraph, duplicate):
        return False
    if paragraph._p.xpath('./w:r/w:drawing | ./w:r/w:pict | ./w:r/w:object'):
        label = '\n' + label
    if not replace_text(paragraph, label):
        return False
    for node in paragraph._p.xpath('.//w:r[not(ancestor::w:drawing or ancestor::w:pict or ancestor::m:oMath)]'):
        set_run_fonts(Run(node, paragraph), font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_FIGURE_TITLE, bold=False)
    return True
