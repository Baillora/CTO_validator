"""Номера формул и явные переносы без пересоздания OMML."""
import re
from types import SimpleNamespace
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from .object_numbering import ObjectNumbering, normalize_number
from .safe_text import replace_text
from .validation_helpers import read_visible_text
from .formula_checks import symbol_text
from .xml_helpers import has_drawing

NUMBER = re.compile(r'\(\s*(\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\s*\)\s*$')
OPERATORS = '+−-=≈≠≤≥×·⋅*/→↔'
PROTECTED = './/w:fldSimple | .//w:fldChar | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:sdt'


def formula_number(paragraph):
    match = NUMBER.search(read_visible_text(paragraph))
    return match.group(1) if match else None


def figure_explanation(items, index):
    before = next((p for p, _, kind, _ in reversed(items[:index]) if kind.value not in ('EMPTY', 'FORMULA', 'FORMULA_EXPLANATION')), None)
    after = next((kind.value for _, _, kind, _ in items[index + 1:] if kind.value not in ('EMPTY', 'FORMULA', 'FORMULA_EXPLANATION')), None)
    return before is not None and has_drawing(before) and after in ('FIGURE_CAPTION', 'DRAWING_WITH_CAPTION')


def ensure_formula_numbers(doc, items, report):
    numbering = ObjectNumbering([number for p, zone, kind, _ in items
                                if kind.value == 'FORMULA' and zone.value in ('BODY', 'APPENDIX')
                                for number in [formula_number(p)] if number])
    section = None
    changed = False
    for index, (paragraph, zone, kind, meta) in enumerate(items):
        if kind.value == 'HEADING_1':
            section = meta.get('number')
        if kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX') or formula_number(paragraph) or figure_explanation(items, index):
            continue
        if paragraph._p.xpath(PROTECTED) or NUMBER.search(symbol_text(paragraph)):
            report.add_warning('Номер формулы не добавлен: защищённое поле/правка или номер внутри математического объекта требует проверки (СТО п. 7.5.2)')
            continue
        if zone.value == 'APPENDIX':
            prefix = meta.get('appendix_letter')
        elif numbering.sections:
            prefix = section or (next(iter(numbering.sections)) if len(numbering.sections) == 1 else None)
        else:
            prefix = ''
        future = [normalize_number(formula_number(other)).rpartition('.')[0]
                  for other, other_zone, other_kind, _ in items[index + 1:]
                  if other_kind.value == 'FORMULA' and other_zone.value == zone.value and formula_number(other)]
        # Не создаём порядок 1, 3, 2 и не перенумеровываем существующие отсылки.
        if prefix in future:
            report.add_warning('Номер формулы не добавлен: далее уже есть нумерованные формулы; согласуйте номер и отсылки, чтобы сохранить порядок (СТО п. 7.5.2)')
            continue
        try:
            number = numbering.next(section, meta.get('appendix_letter') if zone.value == 'APPENDIX' else None)
        except ValueError as error:
            from .colors import debug_exception
            debug_exception()
            report.add_warning(f'Номер формулы не добавлен: {error} (СТО п. 7.5.2)')
            continue
        run, tab, text = OxmlElement('w:r'), OxmlElement('w:tab'), OxmlElement('w:t')
        text.text = f'({number})'
        run.extend((tab, text))
        paragraph._p.append(run)
        report.add_auto_fixed(f'Формуле добавлен номер ({number}) без замены математического объекта (СТО п. 7.5.2)')
        changed = True
    return changed


def formula_lines(paragraph):
    def read(node):
        if node.tag in {qn('w:del'), qn('w:moveFrom'), qn('w:instrText'), qn('w:drawing'), qn('w:pict')}:
            return ''
        if node.tag in (qn('w:t'), qn('m:t')):
            return node.text or ''
        if node.tag in (qn('w:br'), qn('w:cr')):
            return '\n'
        prefix = '\n' if node.tag == qn('m:r') and node.find('./' + qn('m:rPr') + '/' + qn('m:brk')) is not None else ''
        return prefix + ''.join(read(child) for child in node)
    value = read(paragraph._p)
    # В OMML встречаются структурные скобки номера; обычный внешний номер исключаем.
    value = NUMBER.sub('', value)
    return [line.strip() for line in value.replace('\v', '\n').splitlines() if line.strip()]


def break_issues(lines):
    return [(left, right) for left, right in zip(lines, lines[1:])
            if left[-1:] not in OPERATORS or right[:1] != left[-1:]]


def normalize_formula_breaks(items, report):
    for paragraph, zone, kind, _ in items:
        if kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX'):
            continue
        if paragraph._p.xpath('.//m:oMath | ' + PROTECTED):
            continue
        value = read_visible_text(paragraph)
        # Только явные переносы. Точки разрыва и операнды остаются на месте.
        lines = value.split('\n')
        for index in range(len(lines) - 1):
            left, right = lines[index].rstrip(), lines[index + 1].lstrip()
            if not left or not right:
                continue
            if left[-1] in OPERATORS and right[0] not in OPERATORS:
                lines[index + 1] = left[-1] + ' ' + right
            elif right[0] in OPERATORS and left[-1] not in OPERATORS:
                lines[index] = left + ' ' + right[0]
        updated = '\n'.join(lines)
        if updated != value and replace_text(paragraph, updated):
            report.add_auto_fixed('На явном переносе текстовой формулы повторён знак операции (СТО п. 7.5.1)')


def check_formula_layout(items, report):
    explicit = uncertain = total = missing = numbered_explanations = inline_text = 0
    for index, (paragraph, zone, kind, _) in enumerate(items):
        if zone.value in ('BODY', 'APPENDIX') and kind.value == 'NORMAL_TEXT':
            from .formula_checks import is_inline_math
            if is_inline_math(paragraph):
                math_text = ''.join(paragraph._p.xpath('.//m:t/text()'))
                complex_math = paragraph._p.xpath('.//m:f | .//m:rad | .//m:eqArr | .//m:nary')
                if complex_math or re.search(r'[=+−*/≈≠≤≥×]', math_text):
                    inline_text += 1
                    report.add_warning('Математический объект находится в абзаце с обычным текстом: выделите формулу в отдельную строку (СТО п. 7.5.1); границы переноса текста требуют проверки автора')
        if kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX'):
            continue
        total += 1
        number = formula_number(paragraph)
        external = NUMBER.sub('', read_visible_text(paragraph))
        if paragraph._p.xpath('.//m:oMath') and len(re.findall(r'[А-Яа-яЁё]{3,}|[A-Za-z]{3,}', external)) > 2:
            inline_text += 1
            report.add_warning('Математический объект находится в абзаце с обычным текстом: выделите формулу в отдельную строку (СТО п. 7.5.1); границы переноса текста требуют проверки автора')
        if number is not None and figure_explanation(items, index):
            numbered_explanations += 1
            report.add_warning(f'Формула ({number}) в поясняющих данных рисунка не должна иметь номера (СТО п. 7.5.3); согласуйте удаление номера с текстовыми отсылками')
        if number is None and not figure_explanation(items, index):
            missing += 1
            report.add_warning('Формула без распознанного номера: добавьте номер в круглых скобках справа (СТО п. 7.5.2); номер внутри OMML/поля требует ручной проверки')
        lines = formula_lines(paragraph)
        if len(lines) > 1:
            explicit += 1
            if break_issues(lines):
                uncertain += 1
                report.add_warning(f'Формула {"(" + number + ")" if number else "без номера"}: перенос должен проходить на знаке операции с повторением знака на следующей строке (СТО п. 7.5.1)')
    report.set_check('Формулы: нумерация', 'needs_review' if missing or numbered_explanations else 'checked',
                     f'Формул: {total}; без распознанного номера вне пояснений рисунков: {missing}; с номером в поясняющих данных рисунка: {numbered_explanations}.')
    report.set_check('Формулы: переносы', 'needs_review' if uncertain else 'not_checked' if total else 'checked',
                     f'Явных многострочных формул: {explicit}; нарушений: {uncertain}. Автоматические переносы по ширине проверяются в Word.')
    report.set_check('Формулы: отдельные строки', 'needs_review' if inline_text else 'checked',
                     f'Абзацев с математическим объектом и окружающим обычным текстом: {inline_text}; границы формул в сложных композициях проверяет автор.')


def normalize_math_separators(items, report):
    for index, (paragraph, zone, kind, _) in enumerate(items):
        if kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX') or not paragraph._p.xpath('.//m:oMath'):
            continue
        following = next((other.value for _, _, other, _ in items[index + 1:] if other.value != 'EMPTY'), None)
        value = NUMBER.sub('', symbol_text(paragraph)).rstrip()
        if following != 'FORMULA' or value.endswith(','):
            continue
        children = list(paragraph._p)
        child = next((node for node in reversed(children)
                      if node.tag in (qn('m:oMath'), qn('m:oMathPara'))
                      or next(node.iter(qn('m:oMath')), None) is not None), None)
        if child is None:
            continue
        suffix = ''.join(read_visible_text(SimpleNamespace(_element=node))
                         for node in children[children.index(child) + 1:])
        if value.endswith((';', '.')):
            # Внешняя пунктуация исправляется отдельно; содержимое OMML,
            # включая разделители матриц и условий, остаётся неизменным.
            visible = read_visible_text(paragraph)
            external_body = NUMBER.sub('', visible).rstrip()
            if NUMBER.sub('', suffix).rstrip().endswith((';', '.')):
                offset = len(external_body) - 1
                if replace_text(paragraph, visible[:offset] + ',' + visible[offset + 1:]):
                    report.add_auto_fixed('Внешний знак пунктуации между формулами Word заменён запятой (СТО п. 7.5.8)')
            continue
        if formula_number(paragraph) is None and NUMBER.search(symbol_text(paragraph)):
            continue
        # После OMML формула может продолжаться обычным текстом.
        # Запятая относится ко всему выражению, а не к последнему объекту.
        if NUMBER.sub('', suffix).strip():
            visible = read_visible_text(paragraph)
            offset = len(NUMBER.sub('', visible).rstrip())
            if replace_text(paragraph, visible[:offset] + ',' + visible[offset:]):
                report.add_auto_fixed('Последовательные формулы Word разделены запятой после всего выражения (СТО п. 7.5.8)')
            continue
        run, text = OxmlElement('w:r'), OxmlElement('w:t')
        text.text = ','
        run.append(text)
        child.addnext(run)
        report.add_auto_fixed('Последовательные формулы Word разделены запятой без замены OMML (СТО п. 7.5.8)')
