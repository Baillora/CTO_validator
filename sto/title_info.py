"""Явные реквизиты титульного листа из JSON и устойчивые поля стандартных бланков."""
import json
import re
from datetime import date

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .safe_text import replace_text

PREFIX = 'sto_title_'
COMMON_FIELDS = frozenset(('unit', 'department', 'direction', 'profile', 'specialty',
                           'specialization', 'program', 'topic', 'discipline',
                           'work_number', 'city', 'year'))
ROLE_FIELDS = {
    'student': frozenset(('name', 'group', 'record_book')),
    **{role: frozenset(('name',)) for role in (
        'teacher', 'supervisor', 'reviewer', 'reviewer2', 'norm_controller',
        'department_head', 'program_head', 'economic_consultant')},
    'consultant1': frozenset(('name', 'section')),
    'consultant2': frozenset(('name', 'section')),
    'practice': frozenset(('kind', 'type', 'start', 'end', 'grade')),
}


def _string(value, key):
    if key in ('year', 'work_number') and type(value) is int:
        value = str(value)
    if not isinstance(value, str):
        raise ValueError(f'{key}: ожидается строка')
    if any(ord(char) < 32 or 127 <= ord(char) < 160 for char in value):
        raise ValueError(f'{key}: переводы строк, табуляция и управляющие символы недопустимы')
    if len(value) > 2000:
        raise ValueError(f'{key}: значение длиннее 2000 символов')
    return value.strip()


def validate_title_info(value):
    """Проверяет схему; пустые строки не стирают исходные реквизиты бланка."""
    if not isinstance(value, dict):
        raise ValueError('Реквизиты титула должны быть объектом JSON')
    result = {}
    for key, item in value.items():
        if key in COMMON_FIELDS:
            text = _string(item, key)
            if key == 'year' and text and not re.fullmatch(r'(?:19|20)\d{2}', text):
                raise ValueError('year: ожидается четырёхзначный год 1900–2099')
            if key == 'work_number' and text and not re.fullmatch(r'\d+[А-ЯЁA-Za-zа-яё]?(?:[.\-/]\d+)*', text):
                raise ValueError('work_number: ожидается номер работы, например 6 или 2.1')
            if text:
                result[key] = text
        elif key in ROLE_FIELDS:
            if not isinstance(item, dict):
                raise ValueError(f'{key}: ожидается объект JSON')
            nested = {}
            for name, raw in item.items():
                if name not in ROLE_FIELDS[key]:
                    raise ValueError(f'Неизвестное поле: {key}.{name}')
                text = _string(raw, f'{key}.{name}')
                if key == 'practice' and name in ('start', 'end') and text:
                    try:
                        if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', text):
                            raise ValueError('Нужен формат ГГГГ-ММ-ДД')
                        date.fromisoformat(text)
                    except ValueError as error:
                        raise ValueError(f'{key}.{name}: ожидается дата ГГГГ-ММ-ДД') from error
                if text:
                    nested[name] = text
            if nested:
                result[key] = nested
        else:
            raise ValueError(f'Неизвестное поле титула: {key}')
    practice = result.get('practice', {})
    if practice.get('start') and practice.get('end') and practice['start'] > practice['end']:
        raise ValueError('practice.end: дата окончания раньше даты начала')
    return result


def _unique_pairs(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f'Повторяющийся ключ JSON: {key}')
        result[key] = value
    return result


def load_title_info(path):
    """Читает UTF-8 JSON, включая файлы Windows с BOM; опечатки не игнорируются."""
    with open(path, encoding='utf-8-sig') as stream:
        return validate_title_info(json.load(stream, object_pairs_hook=_unique_pairs))


def mark_title_field(paragraph, key):
    """Невидимая закладка связывает поле с JSON без поиска по тексту заполнителя."""
    ids = paragraph.part.element.xpath('.//w:bookmarkStart/@w:id')
    ident = str(max((int(value) for value in ids if value.isdigit()), default=0) + 1)
    start, end = OxmlElement('w:bookmarkStart'), OxmlElement('w:bookmarkEnd')
    start.set(qn('w:id'), ident)
    start.set(qn('w:name'), PREFIX + key)
    end.set(qn('w:id'), ident)
    paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, start)
    paragraph._p.append(end)
    return paragraph


def _fields(doc):
    result = {}
    for marker in doc._element.xpath('.//w:body//w:p/w:bookmarkStart'):
        name = marker.get(qn('w:name'), '')
        if name.startswith(PREFIX):
            result[name[len(PREFIX):]] = Paragraph(marker.getparent(), doc._body)
    return result


def _write(paragraph, value, *, center=False, bold=False):
    if not replace_text(paragraph, value):
        raise ValueError('Не удалось заполнить защищённое поле титульного листа')
    paragraph.paragraph_format.tab_stops.clear_all()
    if center:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if bold:
        for run in paragraph.runs:
            run.bold = True


def fill_title_info(doc, values, work_type):
    """Заполняет только помеченные поля; возвращает использованные ключи JSON.

    Вызывать после переноса исходных реквизитов и до копирования бланка в работу.
    Пустые/отсутствующие значения оставляют бланк и перенесённые данные нетронутыми.
    """
    from .templates_generator import TITLE_DEFINITIONS

    values = validate_title_info(values)
    if work_type not in TITLE_DEFINITIONS:
        raise ValueError(f'Неизвестный тип титула: {work_type}')
    fields, used = _fields(doc), []
    layout = TITLE_DEFINITIONS[work_type]['layout']

    if values.get('discipline') and work_type in ('lab', 'prac') and 'discipline' not in fields:
        from .templates_generator import _paragraph
        title = fields.get('work_title')
        if title is not None:
            following = title._p.getnext()
            if (following is not None and following.tag == qn('w:p')
                    and re.match(r'^по\s+дисциплине\b', Paragraph(following, doc._body).text, re.I)):
                discipline = Paragraph(following, doc._body)
            else:
                discipline = _paragraph(doc, alignment=WD_ALIGN_PARAGRAPH.CENTER)
                title._p.addnext(discipline._p)
            fields['discipline'] = mark_title_field(discipline, 'discipline')

    def put(key, text, source, **options):
        if key not in fields or not text:
            return
        _write(fields[key], text, **options)
        used.extend(source if isinstance(source, list) else [source])

    labels = {}
    if layout == 'vkr':
        for line in TITLE_DEFINITIONS[work_type].get('org_lines', []):
            label = line.split('_', 1)[0].strip()
            key = ('unit' if label.startswith('Институт') else 'direction' if label.startswith('Направление')
                   else 'profile' if label.startswith('Направленность') else 'program' if label.startswith('Магистерская')
                   else 'specialty' if label.startswith('Специальность') else 'specialization' if label.startswith('Специализация')
                   else 'department')
            labels[key] = label
    for key in ('unit', 'department', 'direction', 'profile', 'specialty', 'specialization', 'program', 'discipline'):
        if key in values:
            label = labels.get(key, 'по дисциплине' if key == 'discipline' else '')
            put(key, (label + ' ' if label else '') + values[key], key, center=not bool(label))

    if values.get('topic') and 'topic' in fields:
        topic = values['topic'].upper() if layout == 'vkr' else values['topic']
        put('topic', topic, 'topic', center=True, bold=layout == 'vkr')
        for key, paragraph in fields.items():
            if key.startswith('topic_extra_'):
                # Сохраняем расстояние после блока, удаляя незаполненные линии темы.
                previous = paragraph._p.getprevious()
                if previous is not None and previous.tag == qn('w:p'):
                    before = Paragraph(previous, doc._body)
                    after = paragraph.paragraph_format.space_after
                    if after is not None:
                        before.paragraph_format.space_after = after
                paragraph._p.getparent().remove(paragraph._p)

    for role in ROLE_FIELDS:
        if role in ('student', 'practice'):
            continue
        person = values.get(role, {})
        put(role + '_name', person.get('name'), role + '.name')
        if role in ('consultant1', 'consultant2') and person.get('section'):
            label = 'Консультанты*: а)' if role == 'consultant1' else 'б)'
            put(role + '_section', label + ' ' + person['section'], role + '.section')
    student = values.get('student', {})
    put('student_name', student.get('name'), 'student.name')
    details = [student[key] for key in ('group', 'record_book') if key in student]
    if details:
        put('student_details', 'Обучающийся ' + ', '.join(details),
            ['student.' + key for key in ('group', 'record_book') if key in student])
    if layout == 'practice':
        if student.get('name'):
            surname, _, rest = student['name'].partition(' ')
            put('student_surname', surname, 'student.name', center=True)
            put('student_given_names', rest, 'student.name', center=True)
        if student.get('group'):
            put('student_group', 'Группа ' + student['group'], 'student.group')
        direction = values.get('direction') or values.get('specialty')
        if direction:
            put('practice_direction', 'Направление / специальность ' + direction,
                'direction' if values.get('direction') else 'specialty')
        practice = values.get('practice', {})
        for key, label in (('kind', 'Вид практики'), ('type', 'Тип практики'),
                           ('grade', 'Оценка кафедры по результатам прохождения практики')):
            if practice.get(key):
                put('practice_' + key, label + ' ' + practice[key], 'practice.' + key)
        if any(practice.get(key) for key in ('start', 'end')):
            def term(key):
                return date.fromisoformat(practice[key]).strftime('%d.%m.%Y') if practice.get(key) else '«___» __________ ' + values.get('year', '2026') + ' г.'
            put('practice_dates', 'с ' + term('start') + ' по ' + term('end'),
                ['practice.' + key for key in ('start', 'end') if practice.get(key)])

    if values.get('work_number') and work_type in ('lab', 'prac'):
        title = fields.get('work_title')
        if title is not None:
            put('work_title', re.sub(r'\s*№\s*\S+\s*$', '', title.text) + ' № ' + values['work_number'], 'work_number')
    if values.get('city') or values.get('year'):
        city = fields.get('city_year')
        if city is not None:
            match = re.match(r'^(.*?)[,\s]+((?:19|20)\d{2}|20_+)\s*(?:г\.?)?$', city.text.strip())
            old_city, old_year = match.groups() if match else ('Красноярск', '2026')
            put('city_year', values.get('city', old_city) + ' ' + values.get('year', old_year),
                [key for key in ('city', 'year') if key in values])
    if values.get('year'):
        for key in ('admission_date', 'approval_date', 'practice_dates'):
            if key in fields:
                text = re.sub(r'\b(?:19|20)\d{2}\b', values['year'], fields[key].text)
                # Реальные даты практики не меняются при отдельном указании года титула.
                if key != 'practice_dates' or not any(values.get('practice', {}).get(k) for k in ('start', 'end')):
                    _write(fields[key], text)
    return sorted(set(used))
