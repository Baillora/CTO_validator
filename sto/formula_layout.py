"""Номера формул и явные переносы без пересоздания OMML."""
from copy import deepcopy
import re
from types import SimpleNamespace
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from .object_numbering import ObjectNumbering, normalize_number
from .safe_text import replace_text
from .validation_helpers import read_visible_text
from .formula_checks import (MATH_FUNCTION_END, calculation_step_nodes, formula_expression, formula_label,
                             formula_number, formula_number_match, last_math_child, symbol_text)
from .xml_helpers import has_drawing, has_omath

OPERATORS = '+−-=≈≠≤≥×·⋅*/→↔'
PROTECTED = './/w:fldSimple | .//w:fldChar | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:sdt'
PADDING = ' \t\u00a0\u202f'


def _inline_math_object(node):
    """Одиночная формула, которую можно поставить в общую строку с номером."""
    if node.tag == qn('m:oMath'):
        return node
    if node.tag == qn('m:oMathPara'):
        expressions = node.findall(qn('m:oMath'))
        props = node.find(qn('m:oMathParaPr'))
        if len(expressions) == 1 and (props is None or all(n.tag == qn('m:jc') for n in props)):
            return expressions[0]
    return None


def _append_formula_number(paragraph, label):
    child = last_math_child(paragraph)
    math = _inline_math_object(child) if child is not None else None
    if math is not None and math is not child:
        paragraph._p.replace(child, math)
    paragraph.add_run('\t' + label)


def _trim_math_padding(math, *, from_end):
    edits, spaces = [], 0
    runs = reversed(math) if from_end else iter(math)
    for run in runs:
        if run.tag != qn('m:r') or run.find('./' + qn('m:rPr') + '/' + qn('m:brk')) is not None:
            break
        text = run.find(qn('m:t'))
        if text is None:
            break
        value = text.text or ''
        trimmed = value.rstrip(PADDING) if from_end else value.lstrip(PADDING)
        spaces += len(value) - len(trimmed)
        if value != trimmed:
            edits.append((text, trimmed))
        if trimmed:
            break
    if spaces >= 4:
        for text, value in edits:
            text.text = value
        return True
    return False


def normalize_omml_layout(items, report):
    """Сохраняет выражение Word и заменяет ручное выравнивание номера табуляцией."""
    changed = 0
    for paragraph, zone, kind, _ in items:
        if kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX') or paragraph._p.xpath(PROTECTED):
            continue
        child = last_math_child(paragraph)
        if child is None:
            continue
        number = formula_label(paragraph)
        math_nodes = paragraph._p.xpath('./m:oMath | ./m:oMathPara/m:oMath')
        math = _inline_math_object(child) if len(math_nodes) == 1 else None
        if number is None and math is not None and math is not child and not read_visible_text(paragraph).strip():
            last_text = math[-1].find(qn('m:t')) if len(math) and math[-1].tag == qn('m:r') else None
            local = formula_number_match(last_text.text or '') if last_text is not None else None
            expression = symbol_text(paragraph)
            match = formula_number_match(expression)
            if (local is not None and local.start() == 0 and len(local['space']) >= 4
                    and match is not None and expression[:match.start()].strip()
                    and not MATH_FUNCTION_END.search(expression[:match.start()].rstrip())):
                last_text.text = ''
                _append_formula_number(paragraph, local['label'])
                child = math
                number = formula_label(paragraph)
                changed += 1
        if math is not None and number is not None:
            trimmed_start = _trim_math_padding(math, from_end=False)
            trimmed_end = _trim_math_padding(math, from_end=True)
            changed += trimmed_start or trimmed_end
            if math is not child:
                paragraph._p.replace(child, math)
                child = math
                changed += 1
        if number is None:
            continue
        suffix = list(child.itersiblings())
        tail = ''.join(read_visible_text(SimpleNamespace(_element=node)) for node in suffix)
        aligned = tail[:number.start()].rstrip(PADDING) + '\t' + number['label']
        if tail == aligned:
            continue
        # Правка только после OMML. Например, «a = » перед объектом должно
        # остаться на месте, даже когда его пробелы совпадают с пробелами номера.
        clone = OxmlElement('w:p')
        clone.extend(deepcopy(node) for node in suffix)
        if replace_text(SimpleNamespace(_element=clone, part=paragraph.part), aligned):
            for node in suffix:
                paragraph._p.remove(node)
            paragraph._p.extend(list(clone))
            changed += 1
    if changed:
        report.add_auto_fixed('Пробельное выравнивание номеров формул Word заменено правой табуляцией (СТО п. 7.5.2)')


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
    steps = calculation_step_nodes(items)
    for index, (paragraph, zone, kind, meta) in enumerate(items):
        if kind.value == 'HEADING_1':
            section = meta.get('number')
        if (kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX') or paragraph._p in steps
                or formula_number(paragraph) or figure_explanation(items, index)):
            continue
        if paragraph._p.xpath(PROTECTED) or (has_omath(paragraph) and formula_number_match(symbol_text(paragraph))):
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
        _append_formula_number(paragraph, f'({number})')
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
    value = formula_expression(paragraph, value)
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
    steps = calculation_step_nodes(items)
    for index, (paragraph, zone, kind, _) in enumerate(items):
        if zone.value in ('BODY', 'APPENDIX') and kind.value == 'NORMAL_TEXT':
            from .formula_checks import is_inline_math
            if is_inline_math(paragraph):
                math_text = ''.join(paragraph._p.xpath('.//m:t/text()'))
                complex_math = paragraph._p.xpath('.//m:f | .//m:rad | .//m:eqArr | .//m:nary')
                if complex_math or re.search(r'[=+−*/≈≠≤≥×]', math_text):
                    inline_text += 1
                    report.add_warning('Математический объект находится в абзаце с обычным текстом: выделите формулу в отдельную строку (СТО п. 7.5.1); границы переноса текста требуют проверки автора')
        if kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX') or paragraph._p in steps:
            continue
        total += 1
        number = formula_number(paragraph)
        external = formula_expression(paragraph, read_visible_text(paragraph))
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
    steps = calculation_step_nodes(items)
    for index, (paragraph, zone, kind, _) in enumerate(items):
        if (kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX') or paragraph._p in steps
                or not paragraph._p.xpath('.//m:oMath')):
            continue
        following = next((other.value for _, _, other, _ in items[index + 1:] if other.value != 'EMPTY'), None)
        value = formula_expression(paragraph, symbol_text(paragraph)).rstrip()
        if following != 'FORMULA' or value.endswith(','):
            continue
        child = last_math_child(paragraph)
        if child is None:
            continue
        suffix = ''.join(read_visible_text(SimpleNamespace(_element=node))
                         for node in child.itersiblings())
        if value.endswith((';', '.')):
            # Внешняя пунктуация исправляется отдельно; содержимое OMML,
            # включая разделители матриц и условий, остаётся неизменным.
            visible = read_visible_text(paragraph)
            external_body = formula_expression(paragraph, visible).rstrip()
            if formula_expression(paragraph, suffix).rstrip().endswith((';', '.')):
                offset = len(external_body) - 1
                if replace_text(paragraph, visible[:offset] + ',' + visible[offset + 1:]):
                    report.add_auto_fixed('Внешний знак пунктуации между формулами Word заменён запятой (СТО п. 7.5.8)')
            continue
        if formula_number(paragraph) is None and formula_number_match(symbol_text(paragraph)):
            continue
        # После OMML формула может продолжаться обычным текстом.
        # Запятая относится ко всему выражению, а не к последнему объекту.
        if formula_expression(paragraph, suffix).strip():
            visible = read_visible_text(paragraph)
            offset = len(formula_expression(paragraph, visible).rstrip())
            if replace_text(paragraph, visible[:offset] + ',' + visible[offset:]):
                report.add_auto_fixed('Последовательные формулы Word разделены запятой после всего выражения (СТО п. 7.5.8)')
            continue
        run, text = OxmlElement('w:r'), OxmlElement('w:t')
        text.text = ','
        run.append(text)
        child.addnext(run)
        report.add_auto_fixed('Последовательные формулы Word разделены запятой без замены OMML (СТО п. 7.5.8)')
