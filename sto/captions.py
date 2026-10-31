"""Подписи рисунков: видимый текст и поля SEQ хранятся в одном порядке.

Paragraph.text не включает результат fldSimple. Перезапись только обычных runs
оставляет старое поле в конце подписи, где Word снова показывает его номер.
"""
import copy
import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.run import Run

from . import config as cfg
from .xml_helpers import set_run_fonts


def _visible(element):
    if element.tag in {qn('w:pPr'), qn('w:rPr'), qn('w:drawing'), qn('w:pict'), qn('w:object'), qn('w:instrText'), qn('w:del')}:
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
            if child.rPr is not None:
                run.append(copy.deepcopy(child.rPr))
            run.append(copy.deepcopy(item))
            parts.append(run)
    return parts


def _sequence_fields(parts):
    fields, stack = [], []
    for index, part in enumerate(parts):
        if part.tag == qn('w:fldSimple'):
            if re.match(r'^\s*SEQ\s+', part.get(qn('w:instr'), ''), re.IGNORECASE):
                fields.append((index, index, _visible(part)))
            continue
        for node in part.iter():
            if node.tag == qn('w:fldChar'):
                kind = node.get(qn('w:fldCharType'))
                if kind == 'begin':
                    stack.append([index, []])
                elif kind == 'end' and stack:
                    start, code = stack.pop()
                    if re.match(r'^\s*SEQ\s+', ''.join(code), re.IGNORECASE):
                        fields.append((start, index, ''.join(_visible(p) for p in parts[start:index + 1])))
            elif node.tag == qn('w:instrText') and stack:
                stack[-1][1].append(node.text or '')
    return sorted(fields)


def figure_caption_text(paragraph, drop_extra_sequences=True):
    """Считывает cached-номер SEQ, убирая только поля, дублирующие его в названии."""
    raw = _visible(paragraph._p)
    if not drop_extra_sequences:
        return raw.strip()
    match = cfg.RE_FIGURE_CAPTION.match(raw.strip())
    if match is None:
        return raw.strip()
    parts = _parts(paragraph)
    number_end = len(raw) - len(raw.lstrip()) + match.end(2)
    offsets, offset = [], 0
    for part in parts:
        offsets.append(offset)
        offset += len(_visible(part))
    drop = set()
    for start, end, _ in _sequence_fields(parts):
        if offsets[start] >= number_end:
            drop.update(range(start, end + 1))
    return ''.join(_visible(part) for i, part in enumerate(parts) if i not in drop).strip()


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
    """Сохраняет номер SEQ перед названием, рисунки и закладки перекрестных ссылок.

    Повторный запуск не размножает поля. Поле с отсутствующим/несовпадающим
    cached-значением заменяется явным распознанным номером.
    """
    title, parsed_sheet = split_figure_sheet(title)
    sheet = parsed_sheet if sheet is None else sheet
    label = figure_caption_label(number, title, sheet)
    structured = paragraph._p.xpath('.//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:sdt | .//w:hyperlink | .//w:customXml | .//w:smartTag')
    other_fields = any(not re.match(r'\s*SEQ\b', n.text or '', re.IGNORECASE)
                       for n in paragraph._p.xpath('.//w:instrText')) or any(
                           not re.match(r'\s*SEQ\b', n.get(qn('w:instr'), ''), re.IGNORECASE)
                           for n in paragraph._p.xpath('.//w:fldSimple'))
    if structured or other_fields:
        from .safe_text import replace_text
        return replace_text(paragraph, label)
    parts = _parts(paragraph)
    source = ''.join(_visible(part) for part in parts)
    raw_match = cfg.RE_FIGURE_CAPTION.match(source.strip())
    number_start = (len(source) - len(source.lstrip()) + raw_match.start(2)) if raw_match else 0
    number_end = number_start + len(number)
    primary = next(((start, end, value.strip()) for start, end, value in _sequence_fields(parts)
                    if value.strip() and (value.strip() == number or number.endswith('.' + value.strip()))), None)
    sequence_indices = set(range(primary[0], primary[1] + 1)) if primary else set()
    field_end = sum(len(_visible(p)) for p in parts[:primary[1] + 1]) if primary else None
    markers = {'before_label': [], 'before_number': [], 'after_number': [], 'after_title': []}
    graphics, notes, offset = [], [], 0
    for index, part in enumerate(parts):
        if any(node.tag in {qn('w:drawing'), qn('w:pict'), qn('w:object')} for node in part.iter()):
            graphics.append(part)
        if any(node.tag in {qn('w:footnoteReference'), qn('w:endnoteReference'), qn('w:commentReference')} for node in part.iter()):
            notes.append(part)
        if index not in sequence_indices and part.tag in {
            qn('w:bookmarkStart'), qn('w:bookmarkEnd'), qn('w:commentRangeStart'), qn('w:commentRangeEnd')
        }:
            is_start = part.tag in (qn('w:bookmarkStart'), qn('w:commentRangeStart'))
            region = ('before_label' if offset == 0 else 'before_number') if is_start else (
                'after_number' if offset <= number_end or offset == field_end else 'after_title')
            markers[region].append(part)
        offset += len(_visible(part))

    for child in list(paragraph._p):
        if child.tag != qn('w:pPr'):
            paragraph._p.remove(child)
    for graphic in graphics:
        paragraph._p.append(graphic)
    if graphics:
        paragraph.add_run().add_break()
    for marker in markers['before_label']:
        paragraph._p.append(marker)
    paragraph.add_run('Рисунок ')
    for marker in markers['before_number']:
        paragraph._p.append(marker)
    if primary:
        start, end, cached = primary
        prefix = number[:-len(cached)]
        if prefix:
            paragraph.add_run(prefix)
        for part in parts[start:end + 1]:
            paragraph._p.append(part)
    else:
        paragraph.add_run(number)
    for marker in markers['after_number']:
        paragraph._p.append(marker)
    paragraph.add_run(label[len(f'Рисунок {number}'):])
    for marker in markers['after_title']:
        paragraph._p.append(marker)
    for note in notes:
        paragraph._p.append(note)
    for node in paragraph._p.xpath('.//w:r[not(ancestor::w:drawing) and not(ancestor::w:pict)]'):
        set_run_fonts(Run(node, paragraph), font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_FIGURE_TITLE, bold=False)
