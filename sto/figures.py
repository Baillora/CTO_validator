"""Управляемое преобразование отдельных иллюстраций с подписями в inline."""
import copy
import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


def figure_height_limit(doc, paragraph):
    """Высота отдельного рисунка с резервом для подписи и свободных строк."""
    import math
    from . import config as cfg
    from .page_layout import section_for_block, content_width_mm
    from .captions import figure_caption_text
    section = section_for_block(doc, paragraph)
    height = (section.page_height - section.top_margin - section.bottom_margin) / 36000
    width_pt = content_width_mm(doc, paragraph) * 72 / 25.4
    chain = figure_caption_chain(paragraph, doc)
    if figure_caption_text(paragraph).strip():
        chain = [paragraph] + chain
    reserve = 2 * cfg.LINE_SPACING_PT + 8
    for item in chain:
        text = figure_caption_text(item)
        lines = sum(max(1, math.ceil(len(line) * cfg.FONT_SIZE_FIGURE_TITLE * .55 / width_pt))
                    for line in text.splitlines()) or 1
        reserve += lines * cfg.FONT_SIZE_FIGURE_TITLE * 1.25
    available = height - reserve * 25.4 / 72
    if available <= 0:
        doc.part._layout_warnings = getattr(doc.part, '_layout_warnings', []) + [
            'Подпись и пояснения рисунка занимают всю доступную высоту страницы; проверьте размещение вручную']
        return None
    return available


def figure_caption_chain(paragraph, doc=None):
    """Ищет подпись через пустые строки и явную экспликацию рисунка.

    Обычный текст и пункты вида «1. Текст» заканчивают поиск. Название
    существующей подписи не извлекается из произвольного соседнего текста.
    """
    from .captions import figure_caption_text
    from .config import RE_FIGURE_CAPTION
    from .xml_helpers import has_drawing
    chain = []
    node = paragraph._p.getnext()
    while node is not None and node.tag == qn('w:p'):
        following = Paragraph(node, doc._body if doc is not None else paragraph._parent)
        if node.xpath('./w:pPr/w:sectPr'):
            break
        value = figure_caption_text(following).strip()
        if RE_FIGURE_CAPTION.match(value):
            return chain + [following]
        if has_drawing(following):
            if value:
                break
            chain.append(following)
            node = node.getnext()
            continue
        style = (getattr(following.style, 'name', '') or '').lower()
        if (any(word in style for word in ('heading', 'заголовок'))
                or node.xpath('./w:pPr/w:outlineLvl[not(@w:val="9")] | ./w:pPr/w:numPr')):
            break
        explanation = bool(re.match(r'^(?:[а-яёa-zα-ω]|\d+)\s*[–—−-]\s*\S', value, re.I))
        math = bool(node.xpath('.//m:oMath | .//m:oMathPara'))
        where = bool(chain and re.match(r'^где\b', value, re.I))
        if value and not (explanation or math or where):
            break
        chain.append(following)
        node = node.getnext()
    return []


def _automatic_inline_picture(anchor):
    return anchor.get('behindDoc', '0') == '0' and (
        anchor.find(qn('wp:wrapTopAndBottom')) is not None or anchor.find(qn('wp:wrapNone')) is not None)


def _single_picture(container):
    if sum(1 for _ in container.iter(qn('pic:pic'))) != 1:
        return False
    graphic = container.find(qn('a:graphic'))
    data = graphic.find(qn('a:graphicData')) if graphic is not None else None
    return data is not None and data.get('uri') == 'http://schemas.openxmlformats.org/drawingml/2006/picture'


def is_single_inline_picture(paragraph):
    drawings = paragraph._p.xpath('.//w:drawing | .//w:pict | .//w:object')
    if len(drawings) != 1:
        return False
    inline = drawings[0].find(qn('wp:inline'))
    return inline is not None and _single_picture(inline)


def _vertical_picture_order(anchors, paragraph):
    """Порядок только для неперекрывающихся изображений с общим началом отсчёта."""
    positions, origins = [], set()
    try:
        for index, anchor in enumerate(anchors):
            position, extent = anchor.find(qn('wp:positionV')), anchor.find(qn('wp:extent'))
            offset = position.find(qn('wp:posOffset')) if position is not None else None
            if offset is None or extent is None:
                return None
            origins.add(position.get('relativeFrom'))
            start, height = int(offset.text), int(extent.get('cy', '0'))
            if height <= 0:
                return None
            positions.append((start, start + height, index))
    except (TypeError, ValueError):
        from .colors import debug_exception
        debug_exception()
        return None
    if len(origins) != 1 or not origins <= {'line', 'paragraph', 'page', 'margin'}:
        return None
    if paragraph._p.xpath('.//w:br | .//w:cr'):
        return None  # При нескольких строках якоря могут иметь разные начала отсчёта.
    positions.sort()
    if any(right[0] < left[1] - 12700 for left, right in zip(positions, positions[1:])):
        return None  # Допускаем лишь погрешность округления до одного пункта.
    return [index for _, _, index in positions]


def _shared_figure_caption(paragraph, doc):
    from .captions import figure_caption_text
    from .config import RE_FIGURE_CAPTION
    from .embedded_captions import embedded_captions
    from .xml_helpers import has_drawing
    if any(embedded_captions(paragraph)) or unlabelled_figure_caption(paragraph):
        return True
    if figure_caption_chain(paragraph, doc):
        return True
    node = paragraph._p.getnext()
    while node is not None and node.tag == qn('w:p'):
        following = Paragraph(node, doc._body)
        text = figure_caption_text(following).strip()
        if text:
            return bool(RE_FIGURE_CAPTION.match(text) or unlabelled_figure_caption(following))
        if has_drawing(following) or node.xpath('./w:pPr/w:sectPr'):
            break
        node = node.getnext()
    return False


def separate_picture_from_text(doc, items, enabled, report):
    """Отделяет одиночные картинки и однозначные вертикальные наборы от текста."""
    from .captions import figure_caption_text
    recovered_groups = recovered_images = 0
    for index, (paragraph, zone, kind, _) in enumerate(items, 1):
        if zone.value not in ('BODY', 'APPENDIX') or kind.value == 'DRAWING_WITH_CAPTION':
            continue
        drawings = paragraph._p.xpath('.//w:drawing')
        anchors = paragraph._p.xpath('.//wp:anchor')
        if not drawings or len(drawings) != len(anchors):
            continue
        if len(drawings) == 1 and not figure_caption_text(paragraph).strip():
            continue
        if not all(_single_picture(anchor) and (enabled or _automatic_inline_picture(anchor)) for anchor in anchors):
            continue
        if paragraph._p.xpath('.//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:sdt | .//w:pict | .//m:oMath | .//w:sectPr | .//w:br[@w:type="page"]'):
            continue
        if not all(len(drawing.xpath('./wp:anchor')) == 1 and drawing.getparent().tag == qn('w:r')
                   and drawing.getparent().getparent() is paragraph._p for drawing in drawings):
            continue
        order = list(range(len(drawings)))
        if len(drawings) > 1:
            if _shared_figure_caption(paragraph, doc):
                continue  # Общая подпись может относиться к авторской составной иллюстрации.
            order = _vertical_picture_order(anchors, paragraph)
            if order is None:
                report.add_warning(f'Абзац {index}: порядок нескольких рисунков неоднозначен; проверьте композицию и подписи в Word')
                continue
        first_image = None
        text_before_picture = False
        for node in paragraph._p.iter():
            if node.tag == qn('w:drawing'):
                break
            if node.tag == qn('w:t') and (node.text or '').strip():
                text_before_picture = True
        insertion = paragraph._p
        for picture_index in order:
            drawing = drawings[picture_index]
            run = drawing.getparent()
            image_p = OxmlElement('w:p')
            image_run = OxmlElement('w:r')
            if run.rPr is not None:
                image_run.append(copy.deepcopy(run.rPr))
            image_run.append(copy.deepcopy(drawing))
            image_p.append(image_run)
            if text_before_picture:
                insertion.addnext(image_p)
                insertion = image_p
            else:
                paragraph._p.addprevious(image_p)
            run.remove(drawing)
            if first_image is None:
                first_image = Paragraph(image_p, doc._body)
        if not text_before_picture and paragraph.paragraph_format.page_break_before:
            first_image.paragraph_format.page_break_before = True
            paragraph.paragraph_format.page_break_before = False
        style = (getattr(paragraph.style, 'name', '') or '').lower()
        if not any(name in style for name in ('heading', 'заголовок')) and re.match(r'^\s*\d+[.)]\s+', paragraph.text):
            paragraph.style = doc.styles['List Paragraph']
        if text_before_picture and paragraph._p.xpath('./w:pPr/w:numPr/w:numId[not(@w:val="0")]'):
            paragraph.paragraph_format.keep_with_next = True
        if len(drawings) > 1:
            recovered_groups += 1
            recovered_images += len(drawings)
            report.add_auto_fixed(f'Абзац {index}: отдельные рисунки ({len(drawings)}) вынесены из текста и расположены по вертикальным координатам; исходный текст и нумерация сохранены')
            report.add_warning(f'Абзац {index}: после разделения нескольких рисунков проверьте соответствие поясняющему тексту и названия подписей')
        else:
            report.add_auto_fixed('Плавающее изображение вынесено в отдельный абзац; исходный нумерованный текст сохранён')
    if recovered_groups:
        report.set_check('Порядок восстановленных рисунков', 'needs_review',
                         f'Разделено абзацев: {recovered_groups}; рисунков: {recovered_images}. Порядок восстановлен по положению, соответствие пояснениям проверяет автор.')


def unlabelled_figure_caption(paragraph):
    """Название только из явно заданного стиля подписи.

    Заголовок раздела и обычный текст в соседнем абзаце не переименовываются.
    """
    from .captions import figure_caption_text
    from .xml_helpers import has_omath
    from .config import RE_FIGURE_CAPTION, RE_TABLE_CAPTION
    style = (getattr(paragraph.style, 'name', '') or '').lower()
    if any(name in style for name in ('heading', 'заголовок', 'code', 'listing', 'source')):
        return None
    if paragraph._p.xpath('./w:pPr/w:outlineLvl[not(@w:val="9")]') or has_omath(paragraph):
        return None
    value = figure_caption_text(paragraph).strip()
    if not value or len(value) > 180 or RE_FIGURE_CAPTION.match(value) or RE_TABLE_CAPTION.match(value):
        return None
    caption_style = any(name in style for name in ('caption', 'подпись', 'название объекта'))
    if not caption_style:
        return None
    numbered = re.fullmatch(r'(\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)[.)]?\s+(.{2,})', value)
    if numbered:
        return numbered.group(1), numbered.group(2)
    if caption_style:
        return None, value
    return None


def keep_figure_captions_together(doc, paragraphs=None):
    """Связывает изображение, разделители внутри блока и подпись после форматирования."""
    from .captions import figure_caption_text
    from .config import RE_FIGURE_CAPTION
    from .xml_helpers import has_drawing
    for paragraph in doc.paragraphs if paragraphs is None else paragraphs:
        if not has_drawing(paragraph):
            continue
        if RE_FIGURE_CAPTION.match(figure_caption_text(paragraph)):
            paragraph.paragraph_format.keep_together = True
            continue
        chain = figure_caption_chain(paragraph, doc)
        if chain:
            for member in [paragraph] + chain[:-1]:
                member.paragraph_format.keep_with_next = True
                member.paragraph_format.keep_together = True
            caption = chain[-1]
            caption.paragraph_format.keep_together = True
            caption.paragraph_format.keep_with_next = False
            caption.paragraph_format.page_break_before = False


def normalize_floating_figures(items, enabled, report):
    for index, (p, zone, kind, _) in enumerate(items):
        anchors = p._p.xpath('.//wp:anchor')
        if not anchors or zone.value not in ('BODY', 'APPENDIX'):
            continue
        following = next((pt.value for _, _, pt, _ in items[index + 1:] if pt.value != 'EMPTY'), None)
        recognized = kind.value == 'DRAWING_WITH_CAPTION' or (not p.text.strip() and (
            following == 'FIGURE_CAPTION' or bool(figure_caption_chain(p))))
        if not enabled and not (len(anchors) == 1 and _automatic_inline_picture(anchors[0])):
            report.add_warning(f'Абзац {index + 1}: плавающий рисунок; проверьте положение или используйте --inline-figures')
            continue
        if not recognized or len(anchors) != 1 or len(p._p.xpath('.//w:drawing')) != 1:
            report.add_warning(f'Абзац {index + 1}: составная композиция/рисунок без отдельной подписи сохранены без преобразования')
            continue
        anchor = anchors[0]
        if not _single_picture(anchor) or any(anchor.find(qn(name)) is None for name in ('wp:extent', 'wp:docPr', 'a:graphic')):
            report.add_warning(f'Абзац {index + 1}: схема или неподдерживаемая разметка anchor сохранена')
            continue
        inline = OxmlElement('wp:inline')
        for name in ('distT', 'distB', 'distL', 'distR'):
            inline.set(name, anchor.get(name, '0'))
        for name in ('wp:extent', 'wp:effectExtent', 'wp:docPr', 'wp:cNvGraphicFramePr', 'a:graphic'):
            node = anchor.find(qn(name))
            if node is not None:
                inline.append(copy.deepcopy(node))
        anchor.getparent().replace(anchor, inline)
        report.add_auto_fixed(f'Абзац {index + 1}: отдельный рисунок с подписью преобразован из anchor в inline')
