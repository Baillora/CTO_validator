"""Сверка ручного содержания с логическими заголовками, включая приложения."""
import re

from .config import VALID_APPENDIX_LETTERS
from .validation_helpers import normalize_title, read_visible_text


def manual_toc_entry(paragraph):
    return re.match(r'^(.*?)(?:\t|\.{2,}|…|\.\s\.\s\.)\s*(\d+(?:\s*[-–—]\s*\d+)?)\s*$',
                    read_visible_text(paragraph).strip())


def manual_toc_layout(title):
    """Отступ уровня и выступ номера для продолжений многострочной записи."""
    numbered = re.match(r'^(\d+(?:\.\d+){0,2})\.?\s+', title)
    level = numbered.group(1).count('.') + 1 if numbered else 1
    prefix = numbered.group() if numbered else ''
    if not numbered:
        appendix = re.match(r'^Приложени[ея]\s+', title, re.I)
        prefix = appendix.group() if appendix else ''
    width_pt = sum(3.5 if ch in '. \t' else 7 for ch in prefix)
    return level, (level - 1) * 5.0, width_pt * 25.4 / 72


def normalize_manual_toc_entry(paragraph, doc, width_mm):
    from docx.shared import Mm, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
    from .safe_text import replace_text
    from .typography import sentence_case_title
    from .xml_helpers import set_run_fonts
    entry = manual_toc_entry(paragraph)
    if entry is None or paragraph._p.xpath('.//w:fldChar | .//w:fldSimple | .//w:ins | .//w:del | .//w:sdt'):
        return False
    title, pages = entry.groups()
    level, base, hanging = manual_toc_layout(title)
    if not replace_text(paragraph, sentence_case_title(title.strip()) + '\t' + pages):
        return False
    paragraph.style = doc.styles['TOC ' + str(level)]
    paragraph._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.left_indent, pf.first_line_indent = Mm(base + hanging), Mm(-hanging)
    pf.right_indent = Mm(0)
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.page_break_before = pf.keep_with_next = False
    pf.tab_stops.clear_all()
    pf.tab_stops.add_tab_stop(Mm(width_mm), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    for run in paragraph.runs:
        set_run_fonts(run, size_pt=14, bold=False, all_caps=False)
    return True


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
