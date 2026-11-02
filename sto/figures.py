"""Управляемое преобразование отдельных иллюстраций с подписями в inline."""
import copy
import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


def _automatic_inline_picture(anchor):
    return anchor.find(qn('wp:wrapTopAndBottom')) is not None or (
        anchor.find(qn('wp:wrapNone')) is not None and anchor.get('behindDoc', '0') == '0')


def _single_picture(anchor):
    if sum(1 for _ in anchor.iter(qn('pic:pic'))) != 1:
        return False
    graphic = anchor.find(qn('a:graphic'))
    data = graphic.find(qn('a:graphicData')) if graphic is not None else None
    return data is not None and data.get('uri') == 'http://schemas.openxmlformats.org/drawingml/2006/picture'


def separate_picture_from_text(doc, items, enabled, report):
    """Выносит простое изображение из абзаца текста, сохраняя текст и нумерацию."""
    from .captions import figure_caption_text
    for paragraph, zone, kind, _ in items:
        if zone.value not in ('BODY', 'APPENDIX') or kind.value == 'DRAWING_WITH_CAPTION':
            continue
        if not figure_caption_text(paragraph).strip():
            continue
        drawings = paragraph._p.xpath('.//w:drawing')
        anchors = paragraph._p.xpath('.//wp:anchor')
        if len(drawings) != 1 or len(anchors) != 1 or not _single_picture(anchors[0]):
            continue
        if not enabled and not _automatic_inline_picture(anchors[0]):
            continue
        drawing = drawings[0]
        run = drawing.getparent()
        if run.tag != qn('w:r') or run.getparent() is not paragraph._p:
            continue
        image_p = OxmlElement('w:p')
        image_run = OxmlElement('w:r')
        if run.rPr is not None:
            image_run.append(copy.deepcopy(run.rPr))
        image_run.append(copy.deepcopy(drawing))
        image_p.append(image_run)
        paragraph._p.addprevious(image_p)
        run.remove(drawing)
        style = (getattr(paragraph.style, 'name', '') or '').lower()
        if not any(name in style for name in ('heading', 'заголовок')) and re.match(r'^\s*\d+[.)]\s+', paragraph.text):
            paragraph.style = doc.styles['List Paragraph']
        report.add_auto_fixed('Плавающее изображение вынесено в отдельный абзац; исходный нумерованный текст сохранён')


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
        chain = [paragraph]
        node = paragraph._p.getnext()
        while node is not None and node.tag == qn('w:p'):
            next_p = Paragraph(node, doc._body)
            if next_p._p.xpath('.//w:sectPr'):
                break
            value = figure_caption_text(next_p).strip()
            if RE_FIGURE_CAPTION.match(value):
                for member in chain:
                    member.paragraph_format.keep_with_next = True
                    member.paragraph_format.keep_together = True
                next_p.paragraph_format.keep_together = True
                next_p.paragraph_format.keep_with_next = False
                next_p.paragraph_format.page_break_before = False
                break
            if value and not has_drawing(next_p):
                break
            chain.append(next_p)
            node = node.getnext()


def normalize_floating_figures(items, enabled, report):
    for index, (p, zone, kind, _) in enumerate(items):
        anchors = p._p.xpath('.//wp:anchor')
        if not anchors or zone.value not in ('BODY', 'APPENDIX'):
            continue
        following = next((pt.value for _, _, pt, _ in items[index + 1:] if pt.value != 'EMPTY'), None)
        recognized = kind.value == 'DRAWING_WITH_CAPTION' or (not p.text.strip() and following == 'FIGURE_CAPTION')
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
