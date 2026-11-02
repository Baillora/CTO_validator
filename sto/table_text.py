"""Пункт 7.6.8: регистр заголовка не меняет регистр обозначений величин."""
import re
from .safe_text import visible_text

_SYMBOL_START = re.compile(r'^[A-Za-zА-Яа-яЁёΑ-Ωα-ω](?:\d+|_[\w]+|[₀-₉]+)?(?=\s*(?:[,/=(+*−–-]|\n|$))')
_UNIT_ONLY = re.compile(r'^(?:мм|см|дм|км|м|мг|кг|г|мкс|мс|с|мин|ч|кПа|МПа|Па|кГц|МГц|Гц|кВт|Вт|кН|Н|кДж|Дж|К|°[CС]|%|‰)(?:[²³])?$')


def column_heading_text(paragraph, row_index):
    from .classifier import is_code_block
    value = visible_text(paragraph).strip().rstrip('.')
    if not value or _SYMBOL_START.match(value) or _UNIT_ONLY.fullmatch(value) or is_code_block(paragraph):
        return value
    if re.match(r'^(?:sin|cos|tg|ctg|ln|log)\s*\(', value):
        return value
    continuation = row_index > 0 and re.match(
        r'^(?:в\s+том\s+числе|в\s+т\.?\s*ч\.?|из\s+них|включая|из\s+которых|в\s+процентах|по|на|до|после|при|от|к|для|с|со|без|под|над|через|за)\b', value, re.I)
    return (value[0].lower() if continuation else value[0].upper()) + value[1:]
