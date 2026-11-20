"""Готовые записи и структурированные данные для генератора библиографии."""
import inspect
import json
import re
from datetime import datetime
from pathlib import Path
from . import bibliography as bib
from .colors import debug_exception

FORMATTERS = {
    'book': bib.format_book, 'journal_article': bib.format_journal_article,
    'collection_article': bib.format_collection_article, 'law': bib.format_law,
    'standard': bib.format_standard, 'web': bib.format_web_resource,
    'dissertation': bib.format_dissertation, 'patent': bib.format_patent,
    'foreign': bib.format_foreign,
}


def source_order_warning(entries, sort_mode):
    if sort_mode == 'as_is':
        groups = [bib.bibliography_group_key(entry) for entry in entries]
        if groups != sorted(groups):
            return ('Сохранён исходный порядок источников; он нарушает '
                    'последовательность групп по СТО п. 7.9.3–7.9.4.')
    return None


def format_source(source, warnings=None):
    if isinstance(source, str):
        if not source.strip():
            raise ValueError('пустое описание источника')
        if warnings is not None:
            from .bibliography_checks import description_issues
            warnings.extend(description_issues(source))
        return bib.clean_spaces(source)
    if not isinstance(source, dict):
        raise ValueError('источник должен быть строкой или объектом с полем type')
    kind = source.get('type')
    if not isinstance(kind, str) or kind not in FORMATTERS:
        raise ValueError('type: ожидается ' + ', '.join(FORMATTERS))
    formatter = FORMATTERS[kind]
    params = inspect.signature(formatter).parameters
    unknown = set(source) - set(params) - {'type'}
    if unknown:
        raise ValueError('неизвестные поля: ' + ', '.join(sorted(unknown)))
    values = {}
    for key, value in source.items():
        if key == 'type':
            continue
        if key == 'authors':
            if not isinstance(value, list) or any(not isinstance(v, str) or not v.strip() for v in value):
                raise ValueError('authors: нужен массив непустых строк')
        elif key in ('is_electronic', 'is_abstract'):
            if not isinstance(value, bool):
                raise ValueError(key + ': ожидается true или false')
        elif not isinstance(value, (str, int)) or isinstance(value, bool):
            raise ValueError(key + ': ожидается строка или целое число')
        else:
            if isinstance(value, int) and key not in ('year', 'pages', 'number', 'volume', 'appl_number'):
                raise ValueError(key + ': ожидается строка')
            value = str(value).strip()
        if key == 'access_date' and value:
            try:
                if not re.fullmatch(r'\d{2}\.\d{2}\.\d{4}', value):
                    raise ValueError('Неверный формат даты')
                datetime.strptime(value, '%d.%m.%Y')
            except ValueError as error:
                debug_exception()
                raise ValueError('access_date: нужна существующая дата ДД.ММ.ГГГГ') from error
        values[key] = value
    for key, parameter in params.items():
        if parameter.default is inspect.Parameter.empty and not values.get(key):
            raise ValueError('не заполнено обязательное поле ' + key)
    explicit = {'dissertation': 'degree', 'law': 'doc_type', 'foreign': 'source_type'}.get(kind)
    if explicit and not values.get(explicit):
        raise ValueError('укажите ' + explicit + ' явно: это сведение не определяется автоматически')
    if kind == 'foreign' and values['source_type'] not in ('book', 'article'):
        raise ValueError('source_type: ожидается book или article')
    for key in ('city', 'publisher', 'country'):
        if key in params:
            values.setdefault(key, '')  # Не подставляем издательство и город из значений мастера.
    if warnings is not None:
        from .bibliography_checks import structured_issues
        warnings.extend(structured_issues(source))
    return formatter(**values)


def sources_from_json(data, warnings=None):
    if not isinstance(data, list) or not data:
        raise ValueError('нужен непустой массив источников [...]')
    result = []
    for index, source in enumerate(data, 1):
        try:
            source_warnings = []
            result.append(format_source(source, source_warnings))
            if warnings is not None:
                warnings.extend(f'Источник {index}: {message} (СТО п. 7.9.2)' for message in source_warnings)
        except ValueError as error:
            debug_exception()
            raise ValueError(f'Источник {index}: {error}') from error
    return result


def load_source_entries(path, warnings=None):
    """Возвращает пары исходных данных и готовых описаний для редактора."""
    path = Path(path)
    text = path.read_text(encoding='utf-8-sig')
    if path.suffix.lower() == '.json' or path.name.lower().endswith('.json.example'):
        data = json.loads(text)
        descriptions = sources_from_json(data, warnings)
        return list(zip(data, descriptions))
    result = []
    for line in text.splitlines():
        line = re.sub(r'^\s*\d+[.)\s]+', '', line).strip()
        if line and not line.startswith('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ'):
            result.append(bib.clean_spaces(line if line.endswith('.') else line + '.'))
    if not result:
        raise ValueError('файл не содержит источников')
    if warnings is not None:
        from .bibliography_checks import description_issues
        for index, source in enumerate(result, 1):
            warnings.extend(f'Источник {index}: {message} (СТО п. 7.9.2)' for message in description_issues(source))
    return [(entry, entry) for entry in result]


def load_sources(path, warnings=None):
    return [description for _, description in load_source_entries(path, warnings)]
