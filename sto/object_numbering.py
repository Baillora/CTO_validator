"""Добавление номеров без смешивания сквозной и пораздельной схем."""
import re
from collections import defaultdict


def normalize_number(number):
    from .classifier import LATIN_TO_CYRILLIC_LOOKALIKES
    prefix, separator, tail = number.partition('.')
    if separator and not prefix.isdigit():
        prefix = LATIN_TO_CYRILLIC_LOOKALIKES.get(prefix.upper(), prefix.upper())
    return prefix + separator + tail


class ObjectNumbering:
    def __init__(self, numbers):
        self.global_max = 0
        self.sections = defaultdict(int)
        self.appendices = defaultdict(int)
        self.global_seen = False
        for number in numbers:
            number = normalize_number(number)
            match = re.fullmatch(r'([А-ЯЁA-Z]|\d+)\.(\d+)', number)
            if match:
                prefix, tail = match.groups()
                counters = self.sections if prefix.isdigit() else self.appendices
                counters[prefix] = max(counters[prefix], int(tail))
            elif number.isdigit():
                self.global_seen = True
                self.global_max = max(self.global_max, int(number))

    def next(self, section=None, appendix=None, *, following=()):
        if not appendix and self.sections and self.global_seen:
            raise ValueError('уже смешаны сквозная и пораздельная схемы нумерации')
        prefix = appendix or (section or (next(iter(self.sections)) if len(self.sections) == 1 else None)
                             if self.sections else '')
        if prefix is None:
            raise ValueError('не удалось определить раздел для пораздельной нумерации')
        if any(normalize_number(number).rpartition('.')[0] == prefix for number in following):
            raise ValueError('далее уже есть пронумерованные объекты; согласуйте номера и отсылки, чтобы сохранить порядок')
        if appendix:
            self.appendices[appendix] += 1
            return f'{appendix}.{self.appendices[appendix]}'
        if self.sections:
            self.sections[prefix] += 1
            return f'{prefix}.{self.sections[prefix]}'
        self.global_max += 1
        return str(self.global_max)


def caption_numberings(doc, items):
    from .captions import figure_caption_text
    from . import config as cfg
    tables = []
    for paragraph in doc.paragraphs:
        value = figure_caption_text(paragraph)
        match = cfg.RE_TABLE_CAPTION.match(value)
        if match:
            tables.append(match.group(2))
    from .embedded_captions import figure_records
    figures = [number for number, _ in figure_records(doc, items)]
    return ObjectNumbering(tables), ObjectNumbering(figures)
