"""Формальная полнота библиографии без поиска и выдумывания выходных данных."""
import re


def colon_separators(text):
    """Позиции разделителей выходных данных и обозначения вида текста."""
    patterns = (
        r'(?:\.[ \t\u00a0\u202f]+(?:[–—-][ \t\u00a0\u202f]*)?)[А-ЯЁA-Z][\w.\-]*(?:[ \t\u00a0\u202f]+[\w.\-]+){0,3}'
        r'(?P<separator>[ \t\u00a0\u202f]*:[ \t\u00a0\u202f]*)[^:;/–—\n]+,[ \t\u00a0\u202f]*(?:1[5-9]\d{2}|20\d{2}|21\d{2})\b',
        r'\b(?:Текст|text)(?P<separator>[ \t\u00a0\u202f]*:[ \t\u00a0\u202f]*)(?:электронный|непосредственный|electronic|direct)\b',
    )
    return sorted({match.span('separator') for pattern in patterns for match in re.finditer(pattern, text, re.I)})


def has_access_date(text):
    """Дата обращения в русскоязычном либо иностранном описании ресурса."""
    plain = re.sub(r'(?:https?://|www\.)\S+', '', text, flags=re.I)
    return bool(re.search(
        r'\b(?:дата\s+обращения|accessed|access\s+date|date\s+of\s+access)'
        r'\s*:?\s*\d{1,2}\.\d{1,2}\.\d{4}\b', plain, re.I))


def structured_issues(source):
    kind = source.get('type')
    required = {
        'book': ('city', 'publisher', 'year', 'pages'),
        'standard': ('city', 'publisher', 'year'),
        'journal_article': ('journal', 'year', 'number', 'pages'),
        'collection_article': ('collection', 'city', 'publisher', 'year', 'pages'),
        'dissertation': ('city', 'year', 'pages', 'institution'),
        'patent': ('publ_date',),
        'web': ('url', 'access_date'),
    }.get(kind, ())
    if kind == 'foreign':
        required = ('journal', 'year', 'pages') if source.get('source_type') == 'article' else ('city', 'publisher', 'year', 'pages')
    if source.get('is_electronic') or source.get('url'):
        required = tuple(dict.fromkeys((*required, 'url', 'access_date')))
    missing = [name for name in required if not str(source.get(name, '')).strip()]
    return ['не указаны выходные данные ' + ', '.join(missing) + '; заполните известные сведения и сверьте описание с приложением Т СТО'] if missing else []


def description_issues(text):
    plain = re.sub(r'(?:https?://|www\.)\S+', '', text)
    issues = []
    if re.search(r'https?://|www\.', text, re.I):
        if not has_access_date(text):
            issues.append('не найдена дата обращения к электронному ресурсу')
        return issues
    if not re.search(r'\b(?:1[5-9]\d{2}|20\d{2}|21\d{2})\b|б\.\s*г\.|без\s+года', plain, re.I):
        issues.append('не найден год издания')
    if '//' in plain:
        if not re.search(r'\b[СсCcPp]\.\s*\d', plain):
            issues.append('не найден диапазон страниц статьи')
    else:
        standard = bool(re.search(r'\b(?:ГОСТ|СТО|СНиП|СанПиН|ISO|IEC|СП)\b', plain, re.I))
        legal = bool(re.search(r'\b(?:закон|указ|постановление|кодекс|приказ)\b', plain, re.I))
        patent = bool(re.match(r'^\s*(?:\d+[.)]\s*)?Патент\s*(?:№|\d)', plain, re.I))
        dissertation = bool(re.search(r'\b(?:автореферат\s+)?диссертаци[яи]\s+на\s+соискание\b', plain, re.I))
        publication = re.search(r'(?:[–—]\s*|\.\s+)[А-ЯЁA-Za-z][\w.\-]*(?:\s+[\w.\-]+){0,3}\s*:\s*[^–—\n]+,\s*(?:1[5-9]\d{2}|20\d{2}|21\d{2})', plain)
        # Для диссертаций приложение Т приводит город и год без издательства;
        # патент описывается номером, датами заявки и публикации, а не издателем.
        if dissertation:
            if not re.search(r'(?:[–—]\s*|\.\s+)[А-ЯЁA-Za-z][\w.\-]*(?:\s+[\w.\-]+){0,3},\s*(?:1[5-9]\d{2}|20\d{2}|21\d{2})', plain):
                issues.append('не распознан блок места и года издания диссертации')
        elif not legal and not patent and not publication:
            issues.append('не распознан блок места издания и издательства')
        carrier = re.search(r'\b[1-9]\d*\s+(?:[CС]D-ROM|DVD(?:-ROM)?)\b', plain, re.I)
        if not standard and not legal and not carrier and not re.search(r'\b\d+\s*(?:с\.|p\.|pages?)', plain, re.I):
            issues.append('не найден объём издания')
    return issues


def check_bibliography_completeness(doc, items, report):
    from .reference_lists import resolve_reference_labels
    references = list(resolve_reference_labels(doc, items))
    issues = 0
    for index, (_, _, number, text, _) in enumerate(references, 1):
        for issue in description_issues(text):
            issues += 1
            report.add_warning(f'Источник {number or index}: {issue} (СТО п. 7.9.2); сверьте сведения с оригиналом')
    report.set_check('Библиография: полнота', 'needs_review' if issues else 'checked' if references else 'not_checked',
                     f'Проверено записей: {len(references)}; замечаний: {issues}. Проверяется формальное наличие реквизитов, достоверность сверяет автор.')
