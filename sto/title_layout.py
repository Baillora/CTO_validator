"""Положение нижних строк титула без пустых абзацев и колонтитулов."""
import re

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Twips
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from . import config as cfg
from .title_data import RE_CITY_YEAR
from .xml_helpers import has_significant_content, set_run_fonts, sort_ppr_elements
from .validation_helpers import read_visible_text

UNIVERSITY_NAME = re.compile(r'сибирский\s+государственный\s+университет', re.I)
UNIVERSITY_NAME_END = re.compile(r'^[«"“„]?имени\s+академика\b', re.I)


def university_name_continuation(paragraph):
    node = paragraph._p.getnext()
    if node is not None and node.tag == qn('w:p'):
        following = Paragraph(node, paragraph._parent)
        if UNIVERSITY_NAME_END.match(read_visible_text(following).strip()):
            return following
    return None


def _title_indicator(text):
    """Строка реквизита титула, а не упоминание в произвольном предложении."""
    patterns = (
        r'министерство(?:\s+(?:науки|образования|просвещения|российской)\b[^.!?]*)?',
        r'[«"]?(?:(?:сибирский|государственный|федеральный|национальный|'
        r'исследовательский|технологический|технический)\s+)*университет\b[^.!?]*',
        r'(?:исходный\s+)?титул(?:ьный\s+лист)?',
        r'(?:лист|бланк)\s+задания',
        r'(?:ВКР|ВУЗ)',
        r'(?:(?:индивидуальное|техническое)\s+)?задание(?:\s+на\s+[^.!?]+)?',
        r'(?:отч[её]т\s+(?:по|о)\s+)?(?:лабораторн|практическ|курсов|дипломн|'
        r'контрольн|(?:выпускн\w*\s+)?квалификационн|бакалаврск)\w*\s+'
        r'(?:работ\w*|проект)(?:\s*№\s*[\w.\-]+)?',
        r'магистерская\s+диссертация',
    )
    return any(re.fullmatch(pattern, line.strip(), re.I)
               for line in text.splitlines() for pattern in patterns)


def frontmatter_end_index(doc):
    """Граница законченного титула по блокам, включая таблицы основной части.

    None означает, что титул/задание ещё не завершены однозначно. Документ
    без признаков титула начинается с основной части (индекс 0).
    """
    from .classifier import structural_title
    blocks = list(doc._body._element)
    has_title = False
    city_index = None
    for index, node in enumerate(blocks):
        if node.tag == qn('w:sectPr'):
            continue
        paragraph = Paragraph(node, doc._body) if node.tag == qn('w:p') else None
        # В таблице/SDT реквизиты остаются отдельными строками: объединение
        # всей шапки с ФИО в одну строку мешает строгой проверке её границ.
        text = read_visible_text(paragraph).strip() if paragraph is not None else '\n'.join(
            read_visible_text(Paragraph(part, doc._body)) for part in node.iter(qn('w:p'))).strip()
        if paragraph is not None and structural_title(paragraph) is not None:
            break
        has_title |= _title_indicator(text)
        has_title |= any((part.get(qn('w:name')) or '').startswith('sto_title_')
                         for part in node.iter(qn('w:bookmarkStart')))
        has_title |= bool(re.match(r'^(?:Студент|Обучающийся|Автор|Выполнил)\s*:', text, re.I)
                          and any(RE_CITY_YEAR.fullmatch(line.strip()) for line in text.splitlines()))
        lines = [line.strip() for line in text.splitlines() if line.strip()]
        if lines and RE_CITY_YEAR.fullmatch(lines[-1]) and (has_title or index >= 2):
            city_index = index
            break
    if city_index is None:
        return None if has_title else 0
    for index in range(city_index + 1, len(blocks)):
        node = blocks[index]
        if node.tag == qn('w:sectPr'):
            continue
        text = ' '.join(part.text or '' for part in node.iter(qn('w:t'))).strip()
        if re.match(r'^(?:(?:ИНДИВИДУАЛЬНОЕ|ТЕХНИЧЕСКОЕ)\s+)?ЗАДАНИЕ(?:\s|$)|^(?:УТВЕРЖДАЮ|СОГЛАСОВАНО)\b', text, re.I):
            return None
        if node.tag == qn('w:p'):
            paragraph = Paragraph(node, doc._body)
            text = read_visible_text(paragraph).strip()
            if text.startswith('* Указываются') and node.xpath('./w:pPr/w:framePr'):
                continue
            if not text and not node.xpath('.//w:drawing | .//w:pict | .//w:object | .//m:oMath | .//w:sdt'):
                continue
        return index
    return len(blocks)  # Самостоятельный титульный бланк.


def iter_zoned_blocks(doc, items):
    """Зоны блоков, включая таблицу до первого абзаца основной части."""
    metadata = {p._p: (zone.value, kind.value) for p, zone, kind, _ in items}
    boundary = frontmatter_end_index(doc)
    zone = 'BODY' if boundary == 0 else 'TITLE_ASSIGNMENT'
    for index, block in enumerate(doc._body._element):
        if zone == 'TITLE_ASSIGNMENT' and boundary is not None and index >= boundary:
            zone = 'BODY'
        zone, kind = metadata.get(block, (zone, 'NORMAL_TEXT'))
        yield block, zone, kind


def framed_title_end_index(doc):
    """Находит конец отдельного бланка по закреплённой строке города и года."""
    for paragraph in doc.paragraphs:
        if (RE_CITY_YEAR.fullmatch(read_visible_text(paragraph).strip())
                and paragraph._p.xpath('./w:pPr/w:framePr')):
            return doc._body._element.index(paragraph._p) + 1
    return None


def pin_title_line(paragraph, section, y, alignment=WD_ALIGN_PARAGRAPH.CENTER, height_pt=18):
    """Закрепляет обычный абзац относительно страницы; y задаётся как docx Length."""
    if paragraph._p.getparent().tag != qn('w:body'):
        raise ValueError('Нижняя строка титула должна быть абзацем основного документа')
    props = paragraph._p.get_or_add_pPr()
    for frame in list(props.findall(qn('w:framePr'))):
        props.remove(frame)
    frame = OxmlElement('w:framePr')
    width = section.page_width - section.left_margin - section.right_margin
    for name, value in {
        'w': round(width / 635), 'h': Pt(height_pt).twips, 'hRule': 'atLeast',
        'hAnchor': 'page', 'vAnchor': 'page', 'xAlign': 'center',
        'y': round(y / 635), 'wrap': 'none', 'hSpace': '0', 'vSpace': '0',
        'anchorLock': '1',
    }.items():
        frame.set(qn('w:' + name), str(value))
    props.append(frame)
    paragraph.alignment = alignment
    pf = paragraph.paragraph_format
    pf.first_line_indent = pf.left_indent = pf.right_indent = Pt(0)
    indent = props.find(qn('w:ind'))
    for name in ('leftChars', 'rightChars', 'firstLineChars', 'hangingChars', 'start', 'end', 'startChars', 'endChars'):
        indent.attrib.pop(qn('w:' + name), None)
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.keep_with_next = pf.keep_together = False
    # Writer воспринимает explicit false внутри frame как разрыв страницы.
    # Удаление свойства одновременно очищает старый прямой разрыв.
    pf.page_break_before = None
    sort_ppr_elements(props)


def pin_title_city_year(paragraph, section, reserve_pt=None):
    """Закрепляет город и год; повторный проход сохраняет зарезервированное место."""
    frame = paragraph._p.find('./' + qn('w:pPr') + '/' + qn('w:framePr'))
    y = section.page_height - section.bottom_margin - Pt(18 + (reserve_pt or 0))
    height = None
    if reserve_pt is None and frame is not None and frame.get(qn('w:vAnchor')) == 'page':
        try:
            previous_y = Twips(int(frame.get(qn('w:y'))))
            if 0 <= previous_y <= section.page_height - Pt(18):
                y = previous_y
                previous_height = int(frame.get(qn('w:h'), '360'))
                if previous_height > 0:
                    height = (str(previous_height), frame.get(qn('w:hRule'), 'atLeast'))
        except (TypeError, ValueError):
            pass
    pin_title_line(paragraph, section, y)
    if height is not None:
        frame = paragraph._p.find('./' + qn('w:pPr') + '/' + qn('w:framePr'))
        frame.set(qn('w:h'), height[0])
        frame.set(qn('w:hRule'), height[1])
    for node in paragraph._p.iter(qn('w:r')):
        if not any(a.tag in {qn('w:ins'), qn('w:del'), qn('w:moveFrom'), qn('w:moveTo')}
                   for a in node.iterancestors()):
            set_run_fonts(Run(node, paragraph), cfg.PRIMARY_FONT, 14, bold=False, italic=False)


def ensure_title_anchor(paragraph):
    """Даёт рамке собственный 1 пт anchor перед разрывом основной части."""
    section = paragraph._p.find('./' + qn('w:pPr') + '/' + qn('w:sectPr'))
    following = paragraph._p.getnext()
    if section is None and following is not None and following.tag == qn('w:p') and (
            is_title_anchor(following) or (not has_significant_content(following)
            and not following.xpath('.//w:t | .//w:br | ./w:pPr/w:framePr'))):
        anchor = Paragraph(following, paragraph._parent)
    else:
        node = OxmlElement('w:p')
        paragraph._p.addnext(node)
        anchor = Paragraph(node, paragraph._parent)
    anchor.style = 'Normal'
    pf = anchor.paragraph_format
    pf.first_line_indent = pf.left_indent = pf.right_indent = Pt(0)
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing = Pt(1)
    pf.keep_with_next = pf.keep_together = False
    pf.page_break_before = None
    props = anchor._p.get_or_add_pPr()
    if section is not None:
        # Рамка и граница секции должны находиться в разных абзацах.
        props.append(section)
    spacing = props.find(qn('w:spacing'))
    for name in ('beforeLines', 'afterLines', 'beforeAutospacing', 'afterAutospacing'):
        spacing.set(qn('w:' + name), '0')
    rpr = props.find(qn('w:rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        props.append(rpr)
    for name in ('sz', 'szCs'):
        size = rpr.find(qn('w:' + name))
        if size is None:
            size = OxmlElement('w:' + name)
            rpr.append(size)
        size.set(qn('w:val'), '2')
    sort_ppr_elements(props)
    return anchor


def is_title_anchor(paragraph):
    """Распознаёт пустой 1 пт anchor по его прямым свойствам без новых стилей."""
    node = getattr(paragraph, '_p', paragraph)
    return not ''.join(node.xpath('.//w:t/text()')).strip() and not has_significant_content(
        node, include_breaks=False) and not node.xpath('.//w:br | ./w:pPr/w:framePr | ./w:pPr/w:pageBreakBefore') and bool(
        node.xpath('./w:pPr[w:spacing[@w:line="20" and @w:lineRule="exact"] and w:rPr/w:sz[@w:val="2"] and w:rPr/w:szCs[@w:val="2"]]'))


def normalize_title_city_via_word(document, report=None):
    """Проверяет титульную строку Word, сохраняя абзацы и геометрию рамки."""
    for index in range(1, document.Paragraphs.Count + 1):
        paragraph = document.Paragraphs(index)
        text = paragraph.Range.Text.rstrip('\r\x07').strip()
        if cfg.RE_STANDARD_STRUCTURAL_HEADINGS.fullmatch(text) or text.upper() in cfg.LAB_HEADINGS_NAMES:
            break
        if not RE_CITY_YEAR.fullmatch(text):
            continue
        # Положение framePr уже задано до открытия Word. Пересчёт полей не
        # должен удалять пустые абзацы или поджимать авторские таблицы титула.
        if not paragraph.Range.Frames.Count:
            paragraph.Alignment = 1  # wdAlignParagraphCenter
            pf = paragraph.Range.ParagraphFormat
            pf.FirstLineIndent = pf.LeftIndent = pf.RightIndent = 0
            pf.SpaceAfter = 0
        if report is not None:
            page = int(paragraph.Range.Information(3))  # wdActiveEndPageNumber
            if page != 1:
                report.add_warning(f'Титульный лист: строка «{text}» находится на странице {page}; проверьте объём заполненных реквизитов')
        return
