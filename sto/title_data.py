"""Перенос явно подписанных реквизитов лабораторного титула в новый бланк."""
import re
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from . import config as cfg
from .safe_text import replace_text

RE_CITY_YEAR = re.compile(
    r'^\s*(?:г\.\s*)?(?:Красноярск|Железногорск|Лесосибирск|[А-ЯЁ][а-яё\-]{2,15})\s*[,–\-]?\s*'
    r'(?:19\d\d|20\d\d|20_{1,4})\s*(?:г\.?)?\s*$', re.IGNORECASE)
ROLE = re.compile(r'^(?:работу\s+)?(выполнил[аи]?|проверил[аи]?|студент(?:ка)?|обучающийся|преподаватель)\s*:\s*(.*)$', re.I)


def transfer_lab_title_details(source, template, cutoff):
    from .xml_helpers import set_run_fonts
    lines = []
    for block in source._body._element:
        if block is cutoff:
            break
        for node in block.iter(qn('w:p')):
            lines.extend(line.strip() for line in Paragraph(node, source._body).text.splitlines() if line.strip())
    values = {}
    for index, line in enumerate(lines):
        role = ROLE.match(line)
        if role:
            value = role[2] or (lines[index + 1] if index + 1 < len(lines) else '')
            other_field = re.match(r'^(?:по\s+дисциплине|(?:лабораторная|практическая)\s+работа|вариант)\b', value, re.I)
            if value and not ROLE.match(value) and not RE_CITY_YEAR.fullmatch(value) and not other_field and not re.search(r'[_<>:]', value):
                key = 'teacher' if role[1].lower().startswith(('провер', 'преподав')) else 'student'
                values[key] = value
        if RE_CITY_YEAR.fullmatch(line):
            values['city_year'] = line
        if re.match(r'^по\s+дисциплине\b', line, re.I):
            values['discipline'] = line
        number = re.match(r'^(?:лабораторная|практическая)\s+работа\s*№\s*(\d+)', line, re.I)
        if number:
            values['number'] = number[1]
    filled = []
    for p in template.paragraphs:
        following = p._p.getnext()
        if re.fullmatch(r'_{69,}', p.text) and following is not None and following.tag == qn('w:p'):
            if Paragraph(following, template._body).text.strip().casefold() == 'тема':
                replace_text(p, '_' * 68)  # Поле темы 14 пт должно помещаться в рабочую ширину A4.
        if RE_CITY_YEAR.fullmatch(p.text.strip()) and values.get('city_year'):
            replace_text(p, values['city_year'])
            filled.append('город и год')
        if p.text.startswith(('ОТЧЕТ ПО ЛАБОРАТОРНОЙ', 'ОТЧЕТ О ПРАКТИЧЕСКОЙ')):
            if values.get('number'):
                replace_text(p, p.text + ' № ' + values['number'])
                filled.append('номер работы')
            if values.get('discipline'):
                node = OxmlElement('w:p')
                p._p.addnext(node)
                discipline = Paragraph(node, template._body)
                discipline.alignment = WD_ALIGN_PARAGRAPH.CENTER
                discipline.paragraph_format.space_before = discipline.paragraph_format.space_after = Pt(0)
                set_run_fonts(discipline.add_run(values['discipline']), cfg.PRIMARY_FONT, 14)
                filled.append('дисциплина')
    for table in template.tables:
        for row in table.rows:
            if len(row.cells) != 3:
                continue
            label = row.cells[0].text.strip()
            key = 'teacher' if label.startswith(('Преподаватель', 'Руководитель')) else 'student' if label.startswith('Обучающийся') else None
            if key and values.get(key):
                replace_text(row.cells[-1].paragraphs[0], values[key])
                filled.append('преподаватель' if key == 'teacher' else 'обучающийся')
    return filled
