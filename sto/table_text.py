"""Пункт 7.6.8: регистр заголовка не меняет регистр обозначений величин."""
import re
from .safe_text import visible_text

_SYMBOL_START = re.compile(r'^[A-Za-zА-Яа-яЁёΑ-Ωα-ω](?:\d+|_[\w]+|[₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹]+)?(?=\s*(?:[,/=(+*^−–-]|\n|$))')
_MIXED_CASE_SYMBOL = re.compile(r'^[a-z][A-Za-z]*[A-Z][A-Za-z0-9_]*\b')
_UNIT_ONLY = re.compile(r'^(?:мм|см|дм|км|м|мг|кг|г|мкс|мс|с|мин|ч|кПа|МПа|Па|кГц|МГц|Гц|кВт|Вт|кН|Н|кДж|Дж|К|°[CС]|%|‰)(?:[²³])?$')
_CYR_ATOM = r'(?:мк|[кМГТмдснп])?(?:моль|кат|рад|Гц|Па|Дж|Кл|Ом|См|Вб|Тл|Гн|Бк|Гр|Зв|Вт|[мгсАКНВФ])(?:\^?\d+|[²³])?'


def unit_heading(value):
    from .typography import _LATIN_UNIT
    return bool(_UNIT_ONLY.fullmatch(value) or re.fullmatch(_LATIN_UNIT, value)
                or re.fullmatch(_CYR_ATOM + r'(?:\s*[/·⋅*]\s*' + _CYR_ATOM + r')*', value))


def column_heading_text(paragraph, row_index):
    from .classifier import is_code_block
    value = visible_text(paragraph).strip().rstrip('.')
    if (not value or _SYMBOL_START.match(value) or _MIXED_CASE_SYMBOL.match(value)
            or unit_heading(value) or is_code_block(paragraph)):
        return value
    runs = [run for run in paragraph.runs if run.text.strip()]
    if len(runs) > 1 and re.fullmatch(r'[A-Za-zА-Яа-яЁёΑ-Ωα-ω]', runs[0].text.strip()) and (
            runs[1].font.subscript or runs[1].font.superscript):
        return value
    if re.match(r'^(?:sin|cos|tg|ctg|ln|log)(?:\s*\(|\s*[A-ZΑ-Ω](?:\b|[_₀-₉]))', value):
        return value
    if row_index > 0:
        continuation = re.match(
            r'^(?:в\s+том\s+числе|в\s+т\.?\s*ч\.?|из\s+них|включая|из\s+которых|в\s+процентах|по|на|до|после|при|от|к|для|с|со|без|под|над|через|за)\b',
            value, re.I)
        if continuation:
            return value[0].lower() + value[1:]
        # В остальных подзаголовках сохраняем авторский регистр: «крупных»
        # в образце СТО продолжает «Годовой объем выпуска деталей».
        return value
    return value[0].upper() + value[1:]


def is_table_unit_label(value):
    value = re.sub(r'^в\s+', '', value.strip(), flags=re.I)
    return unit_heading(value) or bool(re.fullmatch(
        r'(?:штуках|процентах|единицах|рублях|(?:тыс\.?|млн\.?)\s+(?:шт\.?|руб\.?))', value, re.I))


def table_caption_context(table_node, parent):
    """Подпись и отдельная строка общей единицы над таблицей (п. 7.6.9)."""
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from . import config as cfg

    def preceding(node):
        node = node.getprevious()
        while node is not None and node.tag == qn('w:p'):
            paragraph = Paragraph(node, parent)
            if visible_text(paragraph).strip():
                return paragraph
            if node.xpath('.//w:drawing | .//w:pict | .//w:sectPr'):
                break
            node = node.getprevious()
        return None

    def caption(paragraph):
        value = visible_text(paragraph).strip() if paragraph is not None else ''
        return bool(cfg.RE_TABLE_CAPTION.match(value) or re.match(
            r'^(?:Продолжение|Окончание)\s+таблицы\s+', value, re.I))

    nearest = preceding(table_node)
    if caption(nearest):
        return nearest, None
    if nearest is None:
        return None, None
    is_unit = is_table_unit_label(visible_text(nearest))
    previous = preceding(nearest._p) if is_unit else None
    return (previous, nearest) if caption(previous) else (None, None)


def italicize_parameter_symbol(paragraph):
    from .typography import _apply_character_italics
    value = visible_text(paragraph)
    match = _SYMBOL_START.match(value)
    modes = {}
    if unit_heading(value.strip()):
        if len(value.strip()) > 1 and not re.fullmatch(r'[A-Za-zА-Яа-яЁё]\d+', value.strip()):
            modes.update({i: False for i in range(len(value))})
        elif match and len(value.strip()) > 1:
            modes.update({i: True for i in range(match.end()) if value[i].isalpha()})
    elif match:
        modes.update({i: True for i in range(match.end()) if value[i].isalpha()})
        comma = value.find(',')
        if comma >= 0 and unit_heading(value[comma + 1:].strip()):
            modes.update({i: False for i in range(comma + 1, len(value))})
    _apply_character_italics(paragraph, modes)
