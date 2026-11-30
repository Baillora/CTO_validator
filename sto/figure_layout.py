"""Явный порядок отдельных изображений без распознавания их содержимого."""
import copy
import json
import re

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

from . import config as cfg
from .captions import figure_caption_text, write_figure_caption
from .figures import figure_caption_chain, unlabelled_figure_caption
from .object_numbering import caption_numberings


def _pairs(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f'Повторяющийся ключ плана рисунков: {key}')
        result[key] = value
    return result


def validate_figure_layout(value):
    if not isinstance(value, dict) or set(value) - {'version', 'groups', 'inventory'}:
        raise ValueError('План рисунков: нужен объект с полем groups')
    if type(value.get('version', 1)) is not int or value.get('version', 1) != 1:
        raise ValueError('План рисунков: поддерживается version: 1')
    if not isinstance(value.get('groups'), list):
        raise ValueError('План рисунков: groups должен быть массивом')
    if 'inventory' in value and not isinstance(value['inventory'], list):
        raise ValueError('План рисунков: inventory должен быть массивом')
    groups, seen = [], set()
    for index, raw in enumerate(value['groups'], 1):
        if not isinstance(raw, dict) or set(raw) - {'images', 'mode', 'placement', 'captions'}:
            raise ValueError(f'Группа {index}: неизвестные поля')
        images = raw.get('images')
        if not isinstance(images, list) or not images:
            raise ValueError(f'Группа {index}: укажите непустой массив images с ID изображений')
        ids = []
        for identifier in images:
            if isinstance(identifier, bool) or not isinstance(identifier, (str, int)) or not re.fullmatch(r'\d+', str(identifier)):
                raise ValueError(f'Группа {index}: ID изображения должен быть целым числом или строкой цифр')
            identifier = str(identifier)
            if identifier in seen:
                raise ValueError(f'ID изображения {identifier} указан повторно')
            ids.append(identifier)
            seen.add(identifier)
        mode, placement = raw.get('mode', 'group'), raw.get('placement', 'after_text')
        if mode not in ('group', 'separate') or placement not in ('after_text', 'before_text'):
            raise ValueError(f'Группа {index}: неверные mode или placement')
        captions = raw.get('captions', [])
        if (not isinstance(captions, list)
                or len(captions) not in (0, 1 if mode == 'group' else len(ids))
                or any(not isinstance(text, str) or len(text) > 2000
                       or any(ord(char) < 32 or 127 <= ord(char) < 160 for char in text)
                       for text in captions)):
            raise ValueError(f'Группа {index}: captions должен содержать названия без переводов строк '
                             'для каждой отдельной картинки либо одно название группы')
        groups.append(dict(images=ids, mode=mode, placement=placement,
                           captions=[text.strip() for text in captions]))
    return {'version': 1, 'groups': groups}


def load_figure_layout(path):
    with open(path, encoding='utf-8-sig') as stream:
        return validate_figure_layout(json.load(stream, object_pairs_hook=_pairs))


def _metadata(doc):
    """Классификация копии не разворачивает исходную нумерацию Word при экспорте."""
    from .classifier import analyze_document_zones
    duplicate = copy.deepcopy(doc)
    items = analyze_document_zones(duplicate)
    section = appendix = None
    data, mapped = {}, []
    original = doc.paragraphs
    positions = {p._p: i for i, p in enumerate(duplicate.paragraphs)}
    for paragraph, zone, kind, meta in items:
        if kind.value == 'HEADING_1':
            section = meta.get('number')
        if kind.value == 'APPENDIX_HEADING':
            appendix = meta.get('letter')
        index = positions.get(paragraph._p)
        if index is not None and index < len(original):
            data[original[index]._p] = (zone.value, section, appendix)
            mapped.append((original[index], zone, kind, meta))
    return mapped, data


def _inventory(doc, metadata):
    records, ids = [], {}
    for index, paragraph in enumerate(doc.paragraphs, 1):
        if metadata.get(paragraph._p, ('',))[0] not in ('BODY', 'APPENDIX'):
            continue
        for drawing in paragraph._p.xpath('.//w:drawing'):
            props = drawing.xpath('./wp:anchor/wp:docPr | ./wp:inline/wp:docPr')
            if len(props) != 1:
                continue
            identifier = props[0].get('id', '')
            record = dict(id=identifier, paragraph=index, name=props[0].get('name', ''),
                          description=props[0].get('descr', ''),
                          position='floating' if drawing.xpath('./wp:anchor') else 'inline')
            records.append(record)
            ids.setdefault(identifier, []).append((paragraph, drawing))
    return records, ids


def export_figure_layout(doc):
    """Возвращает JSON-совместимый каталог и план с сохранённой группировкой."""
    _, metadata = _metadata(doc)
    inventory, _ = _inventory(doc, metadata)
    groups = []
    for index, paragraph in enumerate(doc.paragraphs, 1):
        records = [record for record in inventory if record['paragraph'] == index]
        if not records:
            continue
        text_before = False
        for node in paragraph._p.iter():
            if node.tag == qn('w:drawing'):
                break
            if node.tag == qn('w:t') and (node.text or '').strip():
                text_before = True
        groups.append(dict(images=[record['id'] for record in records], mode='group',
                           placement='after_text' if text_before else 'before_text', captions=[]))
    return {'version': 1, 'groups': groups, 'inventory': inventory}


def _image_paragraph(drawings):
    node = OxmlElement('w:p')
    for index, drawing in enumerate(drawings):
        run = OxmlElement('w:r')
        if drawing.getparent().rPr is not None:
            run.append(copy.deepcopy(drawing.getparent().rPr))
        if index:
            run.append(OxmlElement('w:br'))
        clone = copy.deepcopy(drawing)
        anchor = clone.find(qn('wp:anchor'))
        if anchor is not None:
            inline = OxmlElement('wp:inline')
            for name in ('distT', 'distB', 'distL', 'distR'):
                inline.set(name, anchor.get(name, '0'))
            for name in ('wp:extent', 'wp:effectExtent', 'wp:docPr', 'wp:cNvGraphicFramePr', 'a:graphic'):
                child = anchor.find(qn(name))
                if child is not None:
                    inline.append(copy.deepcopy(child))
            clone.replace(anchor, inline)
        run.append(clone)
        node.append(run)
    return node


def _format_paragraph(node, doc, *, keep_next=False):
    paragraph = Paragraph(node, doc._body)
    paragraph.style = doc.styles['Normal']
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = paragraph.paragraph_format
    pf.left_indent = pf.right_indent = pf.first_line_indent = Pt(0)
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.keep_together = True
    pf.keep_with_next = keep_next
    return paragraph


def apply_figure_layout(doc, plan, report=None):
    """Применяет все группы атомарно; пиксели, обрезка и отношения не меняются.

    IDs — wp:docPr/@id. Выбранная группа должна включать все картинки одного
    абзаца основной части. Перестановка — явное решение автора, не вывод OCR.
    """
    from .figures import _single_picture
    normalized = validate_figure_layout(plan)
    items, metadata = _metadata(doc)
    _, available = _inventory(doc, metadata)
    _, numbering = caption_numberings(doc, items)
    body = doc._body._element
    requests, selected_paragraphs = [], set()
    for group in normalized['groups']:
        selected = []
        for identifier in group['images']:
            found = available.get(identifier, [])
            if len(found) != 1:
                raise ValueError(f'Изображение ID {identifier}: не найдено или ID неоднозначен; заново экспортируйте план')
            selected.append(found[0])
        paragraph = selected[0][0]
        if any(p._p is not paragraph._p for p, _ in selected):
            raise ValueError('Одна группа должна содержать картинки одного абзаца')
        if paragraph._p in selected_paragraphs:
            raise ValueError('Абзац рисунков указан в нескольких группах')
        selected_paragraphs.add(paragraph._p)
        drawings = [drawing for _, drawing in selected]
        if len(drawings) != len(paragraph._p.xpath('.//w:drawing')):
            raise ValueError('В images нужно перечислить все картинки выбранного абзаца')
        if paragraph._p.xpath('.//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:sdt | '
                              './/w:pict | .//m:oMath | ./w:pPr/w:sectPr'):
            raise ValueError('Абзац рисунков содержит защищённые элементы, формулы или разрыв секции')
        if cfg.RE_FIGURE_CAPTION.match(figure_caption_text(paragraph)):
            raise ValueError('Сначала отделите подпись от абзаца с рисунками')
        for drawing in drawings:
            containers = drawing.xpath('./wp:anchor | ./wp:inline')
            if (len(containers) != 1 or not _single_picture(containers[0])
                    or any(containers[0].find(qn(name)) is None for name in ('wp:extent', 'wp:docPr', 'a:graphic'))
                    or drawing.getparent().tag != qn('w:r') or drawing.getparent().getparent() is not paragraph._p):
                raise ValueError('План поддерживает отдельные картинки в обычных абзацах, без сгруппированных фигур')
        chain = figure_caption_chain(paragraph, doc)
        old_caption = chain[-1] if chain else None
        if chain and any(node._p.xpath('.//w:drawing') for node in chain[:-1]):
            raise ValueError('Общая подпись нескольких абзацев: объедините план в один абзац или оформите подписи вручную')
        if group['mode'] == 'separate' and any(p.text.strip() for p in chain[:-1]):
            raise ValueError('Пояснения общей иллюстрации требуют mode: group или отдельных авторских пояснений')
        if old_caption is None:
            following = paragraph._p.getnext()
            while following is not None and following.tag == qn('w:p'):
                candidate = Paragraph(following, doc._body)
                if candidate.text.strip():
                    if unlabelled_figure_caption(candidate):
                        old_caption = candidate
                    break
                if following.xpath('.//w:drawing'):
                    break
                following = following.getnext()
        requests.append((body.index(paragraph._p), paragraph, drawings, group, old_caption))

    changes, messages = {}, []
    for _, paragraph, drawings, group, old_caption in sorted(requests, key=lambda row: row[0]):
        count = len(drawings) if group['mode'] == 'separate' else 1
        match = cfg.RE_FIGURE_CAPTION.match(figure_caption_text(old_caption)) if old_caption is not None else None
        number = match.group(2) if match else None
        zone, section, appendix = metadata[paragraph._p]
        context = appendix if zone == 'APPENDIX' else section if numbering.sections else None
        needs_new = count > (1 if number else 0)
        if needs_new:
            for later in doc.paragraphs:
                if body.index(later._p) <= body.index(paragraph._p) or (old_caption is not None and later._p is old_caption._p):
                    continue
                later_meta = metadata.get(later._p, ('', None, None))
                later_context = later_meta[2] if later_meta[0] == 'APPENDIX' else later_meta[1] if numbering.sections else None
                if later_context == context and cfg.RE_FIGURE_CAPTION.match(figure_caption_text(later)):
                    raise ValueError('Новые подписи изменят порядок существующих номеров и отсылок. '
                                     'Сохраните mode: group для общей подписи или сначала согласуйте нумерацию вручную')
        if old_caption is not None and (group['mode'] == 'separate' or group['captions']):
            if old_caption._p.xpath('.//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:sdt'):
                raise ValueError('Подпись содержит защищённые исправления и не может быть заменена планом')

        source = copy.deepcopy(paragraph._p)
        for drawing in source.xpath('.//w:drawing'):
            drawing.getparent().remove(drawing)
        blocks = []
        grouped = [[drawing] for drawing in drawings] if group['mode'] == 'separate' else [drawings]
        for index, members in enumerate(grouped):
            image = _image_paragraph(members)
            _format_paragraph(image, doc, keep_next=True)
            blocks.append(image)
            # Одна существующая общая подпись остаётся на своём месте в group.
            if group['mode'] == 'group' and old_caption is not None:
                if group['captions']:
                    caption = copy.deepcopy(old_caption._p)
                    owner = Paragraph(caption, doc._body)
                    if number is None:
                        number = numbering.next(section, appendix if zone == 'APPENDIX' else None)
                    if not write_figure_caption(owner, number, group['captions'][0]):
                        raise ValueError('Наименование по плану затрагивает защищённое содержимое подписи')
                    changes[old_caption._p] = [caption]
                continue
            caption = copy.deepcopy(old_caption._p) if index == 0 and old_caption is not None else OxmlElement('w:p')
            caption_number = number if index == 0 and number else numbering.next(section, appendix if zone == 'APPENDIX' else None)
            title = group['captions'][index] if group['captions'] else (match.group(3) or '') if index == 0 and match else ''
            owner = _format_paragraph(caption, doc)
            if not write_figure_caption(owner, caption_number, title):
                raise ValueError('Наименование по плану затрагивает защищённое содержимое подписи')
            blocks.append(caption)
            if not title:
                messages.append(f'Рисунок {caption_number}: заполните наименование, распознавание содержимого не выполняется')
        if group['mode'] == 'separate' and old_caption is not None:
            if old_caption._p in changes:
                raise ValueError('Одна существующая подпись относится к нескольким группам плана')
            changes[old_caption._p] = []
        if group['placement'] == 'before_text':
            if paragraph.paragraph_format.page_break_before:
                Paragraph(blocks[0], doc._body).paragraph_format.page_break_before = True
                Paragraph(source, doc._body).paragraph_format.page_break_before = False
            changes[paragraph._p] = blocks + [source]
        else:
            changes[paragraph._p] = [source] + blocks

    # Все проверки и подготовка выполняются до первого изменения исходного XML.
    for original in list(body):
        if original not in changes:
            continue
        for replacement in changes[original]:
            original.addprevious(replacement)
        body.remove(original)
    if report is not None and requests:
        report.add_auto_fixed(f'Применён явный план рисунков: групп {len(requests)}; '
                              'порядок, группировка и названия заданы пользователем, изображения сохранены')
        for message in messages:
            report.add_warning(message)
    return len(requests)
