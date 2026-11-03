"""Аннотация: отдельные языковые блоки, ключевые слова и проверяемые числа."""
import re
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from .safe_text import replace_text
from .validation_helpers import read_visible_text

KEYWORDS = re.compile(r'^\s*(ключевые\s+слова|key\s*words)\s*[:—–-]?\s*(.*)$', re.I | re.S)
COUNTER = re.compile(r'(?<![\w])(?P<number>\d+|_{2,})\s*(?P<unit>страниц[а-яё]*|лист[а-яё]*|с\.|стр\.|таблиц[а-яё]*|табл\.|рисун[а-яё]*|иллюстраци[а-яё]*|рис\.|приложени[а-яё]*|прил\.|источник[а-яё]*|pages?|tables?|figures?|append(?:ix|ices|ixes)|sources?)(?!\w)', re.I)
REVERSE_SOURCE = re.compile(r'(?:использованных\s+источников|источников|sources?(?:\s+used)?)\s*[-–—:=]?\s*(\d+|_{2,})(?!\d)', re.I)
LABELS = {'pages_count': 'объём в страницах', 'tables_count': 'таблицы', 'figures_count': 'рисунки',
          'appendices_count': 'приложения', 'sources_count': 'источники'}
WORK_LABEL = r'(?:(?:(?:данная|курсовая|дипломная|бакалаврская|выпускная(?:\s+квалификационная)?)\s+)?работа|(?:магистерская\s+)?диссертация|пояснительная\s+записка)'
SUMMARY_PREFIX = re.compile(
    r'^\s*(?:' + WORK_LABEL + r'\s+(?:включает|содержит|состоит\s+из)\s*:?[\s–—-]*(?=\d|_{2,})|'
    r'(?:общий\s+)?об[ъь][её]м\s+(?:работы|диссертации|записки)\b|'
    r'(?:(?:the|this)\s+)?(?:work|thesis)\s+(?:contains|includes|consists\s+of)\s*:?[\s–—-]*(?=\d|_{2,}))', re.I)


def annotation_blocks(doc, items):
    metadata = {p._p: (zone.value, kind.value, meta) for p, zone, kind, meta in items}
    blocks, current = [], None
    for block in doc._body._element:
        zone, kind, meta = metadata.get(block, ('TOC_ABBR', '', {}))
        if kind == 'STRUCTURAL_HEADING':
            title = meta.get('title', '').upper()
            current = [] if title in ('АННОТАЦИЯ', 'ABSTRACT') else None
            if current is not None:
                blocks.append((title, current))
        elif kind.startswith('HEADING_') or zone in ('BODY', 'REFERENCES', 'APPENDIX'):
            current = None
        elif current is not None:
            for node in block.iter(qn('w:p')):
                if not any(a.tag in {qn('w:del'), qn('w:moveFrom'), qn('w:drawing'), qn('w:pict')} for a in node.iterancestors()):
                    current.append(Paragraph(node, doc._body))
    return blocks


def counter_key(unit):
    value = unit.lower()
    if value.startswith(('табл', 'table')):
        return 'tables_count'
    if value.startswith(('рис', 'иллюстр', 'figure')):
        return 'figures_count'
    if value.startswith(('прил', 'append')):
        return 'appendices_count'
    if value.startswith(('источник', 'source')):
        return 'sources_count'
    return 'pages_count'


def summary_counters(text):
    matches = [(counter_key(m['unit']), m['number'], m.start('number'), m.end('number')) for m in COUNTER.finditer(text)]
    for match in REVERSE_SOURCE.finditer(text):
        if not any(start <= match.start(1) < end for _, _, start, end in matches):
            matches.append(('sources_count', match.group(1), match.start(1), match.end(1)))
    return matches


def is_summary(text):
    prefix = SUMMARY_PREFIX.match(text)
    keys = {key for key, _, _, _ in summary_counters(text)}
    # Содержательная фраза про источники ошибок не является статистикой.
    return bool(prefix) and ('pages_count' in keys or len(keys) >= 2)


def replace_summary_counts(text, stats, pages=None):
    values = dict(stats, pages_count=pages)
    result = text
    for key, _, start, end in sorted(summary_counters(text), key=lambda item: item[2], reverse=True):
        value = values.get(key)
        if value is not None:
            result = result[:start] + str(value) + result[end:]
    def inflect(match):
        if not match['number'].isdigit() or '.' in match['unit']:
            return match.group()
        unit = match['unit'].lower()
        if unit[:1].isascii():
            singular = {'pages_count': 'page', 'tables_count': 'table', 'figures_count': 'figure',
                        'appendices_count': 'appendix', 'sources_count': 'source'}[counter_key(unit)]
            word = singular if int(match['number']) == 1 else 'appendices' if singular == 'appendix' else singular + 's'
            return match['number'] + ' ' + word
        forms = next((forms for prefix, forms in (
            ('страниц', ('страница', 'страницы', 'страниц')), ('лист', ('лист', 'листа', 'листов')),
            ('таблиц', ('таблица', 'таблицы', 'таблиц')), ('рисун', ('рисунок', 'рисунка', 'рисунков')),
            ('иллюстраци', ('иллюстрация', 'иллюстрации', 'иллюстраций')),
            ('приложени', ('приложение', 'приложения', 'приложений')), ('источник', ('источник', 'источника', 'источников')))
            if unit.startswith(prefix)), None)
        if forms is None:
            return match.group()
        number = int(match['number'])
        word = forms[2] if 11 <= number % 100 <= 14 else forms[0] if number % 10 == 1 else forms[1] if 2 <= number % 10 <= 4 else forms[2]
        if word in ('страница', 'таблица', 'иллюстрация') and re.search(r'\b(?:содержит|включает)\b', result, re.I):
            word = {'страница': 'страницу', 'таблица': 'таблицу', 'иллюстрация': 'иллюстрацию'}[word]
        return match['number'] + ' ' + word
    return COUNTER.sub(inflect, result)


def normalize_annotations(doc, items, report):
    from .document_stats import collect_output_stats
    counts = collect_output_stats(doc, work_type=report.work_type)
    if getattr(report, '_unresolved_reference_numbers', False):
        counts['sources_count'] = None
    for _, paragraphs in annotation_blocks(doc, items):
        for paragraph in paragraphs:
            text = read_visible_text(paragraph)
            keyword = KEYWORDS.match(text)
            if keyword:
                tail = keyword.group(2).strip()
                period = '.' if tail.endswith('.') else ''
                words = [' '.join(value.split()).lower() for value in re.split(r'[,;]', tail.rstrip('.')) if value.strip()]
                updated = keyword.group(1) + ': ' + ', '.join(words) + period
                if updated != text:
                    if replace_text(paragraph, updated):
                        report.add_auto_fixed('Аннотация: ключевые слова приведены к строчным буквам и разделены запятыми (СТО п. 6.3.3)')
                    else:
                        report.add_warning('Аннотация: ключевые слова содержат защищённое поле/правку; исправьте регистр и разделители вручную (СТО п. 6.3.3)')
            elif is_summary(text):
                updated = replace_summary_counts(text, counts)
                if updated != text:
                    if replace_text(paragraph, updated):
                        report.add_auto_fixed('Аннотация: число таблиц, рисунков, приложений и источников сверено с документом (СТО п. 6.3.5)')
                    else:
                        report.add_warning('Аннотация: числа в защищённых полях сохранены; сверьте статистику вручную (СТО п. 6.3.5)')


def check_annotations(doc, items, report, pages=None):
    from .document_stats import collect_output_stats
    from .validator import extract_citation_sources
    blocks = annotation_blocks(doc, items)
    counts = collect_output_stats(doc, work_type=report.work_type)
    counts['pages_count'] = pages
    if getattr(report, '_unresolved_reference_numbers', False):
        counts['sources_count'] = None
    keyword_issues = summary_issues = 0
    for title, paragraphs in blocks:
        keyword_found = False
        summary_found = False
        for paragraph in paragraphs:
            text = read_visible_text(paragraph).strip()
            if paragraph._p.xpath('.//w:drawing | .//w:pict') or re.match(r'^Рисунок\s+\d', text, re.I):
                report.add_warning(f'В Аннотации ({title}) обнаружен рисунок (СТО п. 6.3.6: рисунки в аннотации не допускаются)')
            if extract_citation_sources(text):
                report.add_warning(f'В Аннотации ({title}) обнаружена ссылка на первоисточник «{text[:60]}» (СТО п. 6.3.6)')
            keyword = KEYWORDS.match(text)
            if keyword:
                keyword_found = True
                tail = keyword.group(2).strip().rstrip('.')
                words = [value.strip() for value in re.split(r'[,;]', tail) if value.strip()]
                if not 5 <= len(words) <= 10:
                    keyword_issues += 1
                    report.add_warning(f'В Аннотации ({title}) приведено {len(words)} ключевых слов (СТО п. 6.3.3: от 5 до 10)')
                if any(c.isupper() for c in tail):
                    keyword_issues += 1
                    report.add_warning(f'Ключевые слова в Аннотации ({title}) написаны с прописной буквы (СТО п. 6.3.3: строчные буквы)')
                if ';' in tail or '\n' in tail:
                    keyword_issues += 1
                    report.add_warning(f'Аннотация ({title}): ключевые слова приводят в одну строку через запятые (СТО п. 6.3.3)')
            if is_summary(text):
                summary_found = True
                found = set()
                for key, value, _, _ in summary_counters(text):
                    found.add(key)
                    expected = counts.get(key)
                    if expected is not None and (not value.isdigit() or int(value) != expected):
                        summary_issues += 1
                        report.add_warning(f'Аннотация ({title}): {LABELS[key]} — указано {value}, по документу {expected} (СТО п. 6.3.5)')
                missing = set(counts) & {'pages_count', 'tables_count', 'figures_count', 'appendices_count', 'sources_count'} - found
                if missing:
                    summary_issues += 1
                    report.add_warning(f'Аннотация ({title}): в итоговой строке не распознаны сведения: {", ".join(LABELS[key] for key in sorted(missing))} (СТО п. 6.3.5)')
        if not keyword_found:
            keyword_issues += 1
            report.add_warning(f'В Аннотации ({title}) не распознан перечень ключевых слов; проверьте 5–10 слов в строку через запятые (СТО п. 6.3.3)')
        if not summary_found:
            summary_issues += 1
            report.add_warning(f'В аннотации ({title}) не найдена итоговая строка об объёме и количестве объектов (СТО п. 6.3.5)')
    if blocks:
        report.set_check('Аннотация: ключевые слова', 'needs_review' if keyword_issues else 'checked', f'Проверено языковых блоков: {len(blocks)}; замечаний: {keyword_issues}. Именительный падеж проверяет автор.')
        report.set_check('Аннотация: статистика', 'needs_review' if summary_issues or pages is None else 'checked',
                         f'Замечаний: {summary_issues}. ' + ('Число страниц требует Microsoft Word.' if pages is None else f'Фактическое число страниц: {pages}.'))
