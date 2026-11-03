"""Сверка ручного содержания с логическими заголовками, включая приложения."""
import re

from .config import VALID_APPENDIX_LETTERS
from .validation_helpers import normalize_title, read_visible_text


def title_key(text):
    value = normalize_title(text)
    return re.sub(r'^(приложение\s+[а-яёa-z])\s*[–—-]\s*', r'\1 ', value)


def logical_headings(items):
    headings, current_appendix = [], None
    for paragraph, zone, kind, meta in items:
        if kind.value == 'APPENDIX_HEADING':
            if meta.get('letter'):
                current_appendix = {'letter': meta['letter'], 'title': meta.get('title', ''),
                                    'kind': kind.value}
                headings.append(current_appendix)
            elif meta.get('is_appendix_title') and current_appendix is not None:
                current_appendix['title'] = meta.get('title', read_visible_text(paragraph))
            # Статус приложения не является отдельным пунктом содержания.
            continue
        if zone.value not in ('TITLE_ASSIGNMENT', 'TOC_ABBR') and (
                kind.value.startswith('HEADING_') or kind.value == 'STRUCTURAL_HEADING'):
            headings.append({'text': read_visible_text(paragraph), 'kind': kind.value})
    for heading in headings:
        if 'letter' in heading:
            heading['text'] = f"Приложение {heading['letter']} {heading['title']}".strip()
    return headings


def check_manual_toc(items, entries, report):
    headings = logical_headings(items)
    doc_keys = [title_key(heading['text']) for heading in headings]
    toc_keys = [title_key(title) for title, _ in entries]
    covered, matched_order = set(), []
    for (title, pages), key in zip(entries, toc_keys):
        group = re.fullmatch(r'Приложения\s+([А-ЯЁ])\s*[-–—]\s*([А-ЯЁ])\.?', title.strip(), re.I)
        indices = []
        if group:
            first, last = (letter.upper() for letter in group.groups())
            letters = ''
            if first in VALID_APPENDIX_LETTERS and last in VALID_APPENDIX_LETTERS:
                letters = VALID_APPENDIX_LETTERS[VALID_APPENDIX_LETTERS.index(first):
                                                VALID_APPENDIX_LETTERS.index(last) + 1]
            indices = [index for index, heading in enumerate(headings)
                       if heading.get('letter') and heading['letter'] in letters]
            names = {normalize_title(headings[index]['title']) for index in indices}
            page_range = re.fullmatch(r'(\d+)\s*[-–—]\s*(\d+)', pages)
            valid = (letters and [headings[index]['letter'] for index in indices] == list(letters)
                     and len(names) == 1 and '' not in names and page_range is not None
                     and int(page_range[1]) <= int(page_range[2]))
            if not valid:
                report.add_warning(f'Пункт оглавления «{title[:60]}»: объединение приложений допускается '
                                   'при одинаковых названиях, с указанием обозначений и интервала страниц '
                                   '(СТО п. 6.4.4)')
                indices = []
        elif key in doc_keys:
            indices = [doc_keys.index(key)]
        elif key:
            report.add_warning(
                f'Пункт оглавления «{title[:60]}» не найден среди заголовков в тексте документа '
                '(СТО п. 6.4.1: наименования в содержании должны точно соответствовать заголовкам в тексте)')
        covered.update(indices)
        matched_order.extend(indices)

    for index, heading in enumerate(headings):
        text = heading['text']
        if index not in covered and doc_keys[index] and not any(
                word in text.upper() for word in ('АННОТАЦИЯ', 'ABSTRACT', 'СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ')):
            report.add_warning(
                f'Раздел «{text[:60]}» присутствует в тексте документа, но не найден в содержании '
                '(СТО п. 6.4.1: содержание должно включать все разделы работы)')
    if matched_order != sorted(matched_order):
        report.add_warning('Порядок пунктов содержания не соответствует порядку заголовков в тексте (СТО п. 6.4.1)')
    if len(toc_keys) != len(set(toc_keys)):
        report.add_warning('В содержании обнаружены повторяющиеся пункты; проверьте номера и заголовки (СТО п. 6.4.1)')
