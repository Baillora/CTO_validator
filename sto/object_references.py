"""Номера и диапазоны в отсылках к рисункам и таблицам."""
from functools import lru_cache
import re
from typing import NamedTuple

from .object_numbering import normalize_number


NUMBER = r'(?:[А-ЯЁA-Z]\.\d+|\d+(?:\.\d+)?)'
ORDINAL = rf'{NUMBER}(?:-[а-яё]{{1,2}}\b)?'
RANGE = re.compile(rf'(?P<first>{NUMBER})(?:-[а-яё]{{1,2}})?'
                   rf'(?:\s*[-–—]\s*(?P<last>{NUMBER})(?:-[а-яё]{{1,2}})?)?', re.I)
ITEM_SEPARATOR = re.compile(r'[,;]|\bи\b', re.I)
LITERAL = re.compile(r'(?:https?://|www\.)\S+|\x60[^\x60\n]+\x60', re.I)


class NumberRange(NamedTuple):
    prefix: str
    start: int
    end: int

    def label(self, number):
        return f'{self.prefix}.{number}' if self.prefix else str(number)


def number_key(number):
    prefix, _, value = normalize_number(number).rpartition('.')
    try:
        return prefix, int(value)
    except ValueError:
        return None


def _numbers(text):
    for token in ITEM_SEPARATOR.split(text):
        match = RANGE.fullmatch(token.strip())
        if not match:
            continue
        start = number_key(match['first'])
        if start is None:
            continue
        prefix, first = start
        end = number_key(match['last']) if match['last'] else None
        if end:
            end_prefix, last = end
            if prefix == end_prefix and first <= last:
                yield NumberRange(prefix, first, last)
                continue
            yield NumberRange(end_prefix, last, last)
        yield NumberRange(prefix, first, first)


@lru_cache(maxsize=2)
def _patterns(item_type):
    if item_type == 'fig':
        plural, word, inverse, abbr = r'рисунк(?:ах|ами|ам|ов|и)', r'(?:рисунок|рисунк[а-яё]*)', r'рисунк(?:е|ах|ами|ам)', 'рис'
    else:
        plural, word, inverse, abbr = r'таблиц(?:ах|ами|ам)?', r'таблиц[а-яё]*', r'таблиц(?:е|ах|ами|ам)', 'табл'
    common_separator = r'(?:\s+и\s+|\s*[-–—]\s*)'
    plural_separator = r'(?:\s*[,;]\s*|\s+и\s+|\s*[-–—]\s*)'
    common = rf'(?P<numbers>{ORDINAL}(?:{common_separator}{ORDINAL})*)'
    multiple = rf'(?P<numbers>{ORDINAL}(?:{plural_separator}{ORDINAL})*)'
    return (
        ('VALID', re.compile(rf'\b{plural}\s+{multiple}\b', re.I)),
        ('VALID', re.compile(rf'\b(?!{plural}\s){word}\s+{common}\b', re.I)),
        ('ABBREVIATION', re.compile(rf'\(?\b{abbr}(?:\.\s*|\s+){multiple}\)?', re.I)),
        ('INVERTED', re.compile(rf'\b{multiple}\s+{inverse}\b', re.I)),
    )


def object_references(item_type, text):
    text = LITERAL.sub('\x00', text)
    for status, pattern in _patterns(item_type):
        for match in pattern.finditer(text):
            yield status, match[0], _numbers(match['numbers'])


def check_number_in_tokens(num, text_seg):
    key = number_key(num)
    if key is None:
        return False
    prefix, number = key
    return any(span.prefix == prefix and span.start <= number <= span.end for span in _numbers(text_seg))


def check_reference_in_text(item_type, num, text):
    """Возвращает статус лучшей отсылки к указанному номеру."""
    key = number_key(num)
    if key is None:
        return 'NOT_FOUND', None
    prefix, number = key
    for status, fragment, numbers in object_references(item_type, text):
        if any(span.prefix == prefix and span.start <= number <= span.end for span in numbers):
            return status, None if status == 'VALID' else fragment
    return 'NOT_FOUND', None
