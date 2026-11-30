"""Проверка символов и пояснений (СТО 7.5.5–7.5.7)."""
import re
from types import SimpleNamespace
from docx.oxml.ns import qn
from .validation_helpers import read_visible_text

SYMBOL = r'[A-Za-zΑ-Ωα-ω](?:_[A-Za-z0-9]+|[₀-₉]+)?'
KNOWN = {'sin', 'cos', 'tan', 'tg', 'cot', 'ctg', 'sec', 'csc',
         'arcsin', 'arccos', 'arctan', 'arctg', 'arccot', 'arcctg', 'asin', 'acos', 'atan', 'atan2',
         'sinh', 'cosh', 'tanh', 'ln', 'log', 'exp', 'lim', 'max', 'min', 'sqrt', 'pi'}
TRAILING_LABEL = re.compile(r'(?P<space>[ \t\u00a0\u202f]*)(?P<label>\(\s*(?P<number>\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\s*\))\s*$')
MATH_FUNCTION_END = re.compile(r'\b(?:' + '|'.join(sorted(KNOWN)) + r')$', re.I)
PROSE_WORDS = {'let', 'if', 'for', 'be', 'is', 'are', 'was', 'the', 'and', 'or', 'not',
               'in', 'on', 'at', 'by', 'to', 'of', 'as', 'we', 'an', 'it', 'so', 'say'}
SUB = str.maketrans('₀₁₂₃₄₅₆₇₈₉', '0123456789')


def formula_number_match(text):
    """Отделяет номер после выражения или самостоятельный номер рядом с OMML."""
    match = TRAILING_LABEL.search(text)
    if match is None:
        return None
    expression = text[:match.start()].rstrip()
    if expression:
        space = match['space']
        if not space or expression[-1] in '=+−-±*/^×·⋅(<≤≥>≈≠':
            return None
        if len(space) == 1 and space != '\t' and MATH_FUNCTION_END.search(expression):
            return None
    return match


def last_math_child(paragraph):
    """Последний верхнеуровневый элемент с математическим объектом."""
    return next((node for node in reversed(paragraph._p)
                 if node.tag == qn('m:oMathPara') or next(node.iter(qn('m:oMath')), None) is not None), None)


def formula_label(paragraph):
    math = last_math_child(paragraph)
    text = (read_visible_text(paragraph) if math is None else
            ''.join(read_visible_text(SimpleNamespace(_element=node)) for node in math.itersiblings()))
    return formula_number_match(text)


def formula_number(paragraph):
    number = formula_label(paragraph)
    return number['number'] if number else None


def calculation_intro(node):
    from .xml_helpers import has_significant_content

    previous = node.getprevious()
    while previous is not None and previous.tag == qn('w:p') and not has_significant_content(previous):
        value = read_visible_text(SimpleNamespace(_element=previous)).strip()
        if value:
            return previous if value.endswith(':') else None
        previous = previous.getprevious()
    return None


def calculation_step_nodes(items):
    """Распознаёт строки одного расчёта, у которого пронумерован только результат."""
    steps, pending, previous_numbers = set(), [], {}
    for paragraph, zone, kind, _ in items:
        node = paragraph._p
        if (kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX') or node.getparent() is None
                or node.xpath('./w:pPr/w:sectPr | ./w:pPr/w:pageBreakBefore | .//w:br[@w:type="page" or @w:type="column"]')):
            pending.clear()
            continue
        if pending and pending[-1].getnext() is not node:
            pending.clear()
        number = formula_number(paragraph)
        if number:
            prefix, _, ordinal = number.rpartition('.')
            key = (zone.value, prefix)
            current_number = int(ordinal)
            if len(pending) >= 2 and last_math_child(paragraph) is not None and (
                    current_number == previous_numbers.get(key, 0) + 1):
                steps.update(pending)
            previous_numbers[key] = current_number
            pending.clear()
        elif (node.xpath('./m:oMathPara[count(m:oMath)=1]')
              and read_visible_text(paragraph).strip() in ('', ',')
              and '=' in symbol_text(paragraph) and (pending or calculation_intro(node) is not None)):
            pending.append(node)
        else:
            pending.clear()
    return steps


def formula_expression(paragraph, text):
    """Убирает только номер, распознанный во внешнем тексте абзаца."""
    number = formula_label(paragraph)
    if number is not None and text.rstrip().endswith(number['label']):
        return text.rstrip()[:-len(number['label'])].rstrip()
    return text


def normalize_symbol(value):
    value = value.replace(' ', '').strip()
    if any(c in '₀₁₂₃₄₅₆₇₈₉' for c in value):
        value = re.sub(r'([₀-₉]+)', lambda m: '_' + m.group().translate(SUB), value)
    return value


def symbol_text(paragraph):
    def read(node):
        if node is None:
            return ''
        if node.tag in (qn('w:pPr'), qn('w:rPr')):
            return ''
        if node.tag in (qn('m:sSub'), qn('m:sSubSup')):
            base, sub = node.find(qn('m:e')), node.find(qn('m:sub'))
            result = read(base) + '_' + read(sub)
            if node.tag == qn('m:sSubSup'):
                result += '^(' + read(node.find(qn('m:sup'))) + ')'
            return result
        if node.tag == qn('m:sSup'):
            return read(node.find(qn('m:e'))) + '^(' + read(node.find(qn('m:sup'))) + ')'
        if node.tag in (qn('w:t'), qn('m:t')):
            return node.text or ''
        if node.tag in (qn('w:br'), qn('w:cr')):
            return '\n'
        if node.tag == qn('w:tab'):
            return '\t'
        return ''.join(read(child) for child in node)
    return read(paragraph._p)


def is_inline_math(paragraph):
    """Математический объект среди слов предложения, а не отдельная формула."""
    if not paragraph._p.xpath('.//m:oMath'):
        return False
    external = formula_expression(paragraph, read_visible_text(paragraph))
    # Краткая библиографическая отсылка возле отдельного выражения не
    # превращает его в предложение с математической вставкой.
    external = re.sub(r'(?:\bпо\s+(?:источнику|данным)\s*)?\[[^\[\]]+\][.;]?\s*$', '', external, flags=re.I)
    # В пояснении текст после тире относится к математическому символу.
    if re.match(r'^\s*[-–—]', external):
        return False
    from .table_text import unit_heading
    # Индексы — часть обозначения, а не самостоятельные слова предложения.
    symbolic = re.sub(r'(?<=[A-Za-zΑ-Ωα-ω])(?:_[\w]+|[₀-₉]+)', '', external)
    for match in re.finditer(r'[А-Яа-яЁё]{2,}|[A-Za-z]{2,}', symbolic):
        word = match.group()
        if word.casefold() in KNOWN or unit_heading(word):
            continue
        if word.casefold() not in PROSE_WORDS and re.fullmatch(r'[A-Za-z]{2,3}', word):
            before, after = symbolic[:match.start()].rstrip(), symbolic[match.end():].lstrip()
            if (before and before[-1] in '=≈≠≤≥<>+−*/×') or (after and after[0] in '=≈≠≤≥<>+−*/×'):
                continue
        return True
    return False


def check_formula_definitions(items, report):
    defined, reviewed, skipped = set(), 0, 0
    items = list(items)
    steps = calculation_step_nodes(items)
    for index, (paragraph, zone, kind, meta) in enumerate(items):
        if kind.value != 'FORMULA' or zone.value not in ('BODY', 'APPENDIX') or paragraph._p in steps:
            continue
        number = formula_number(paragraph)
        label = f'Формула ({number})' if number else 'Формула без номера'
        text = formula_expression(paragraph, symbol_text(paragraph))
        # Многобуквенные идентификаторы неоднозначны: en может быть e*n или именем.
        words = re.findall(r'[A-Za-zΑ-Ωα-ω]{2,}', re.sub(r'_[A-Za-z0-9]+', '', text))
        ambiguous = any(word.casefold() not in KNOWN for word in words) or bool(re.search(r'[А-Яа-яЁё]', text))
        simple = re.sub(r'\b(?:' + '|'.join(KNOWN) + r')\b', '', text, flags=re.I)
        symbols = {normalize_symbol(s) for s in re.findall(SYMBOL, simple)}
        current = set()
        for next_p, next_zone, next_kind, _ in items[index + 1:]:
            if next_kind.value == 'EMPTY':
                continue
            if next_kind.value != 'FORMULA_EXPLANATION':
                break
            for line in re.split(r'[;\n\r]', symbol_text(next_p)):
                match = re.match(r'^\s*(?:где\s*:?[ \t]*)?(' + SYMBOL + r')\s*[-–—]', line, re.I)
                if match:
                    symbol = normalize_symbol(match.group(1))
                    if symbol in current:
                        report.add_warning(f'{label}: повторное пояснение символа {symbol} (СТО п. 7.5.5)')
                    current.add(symbol)
                    if symbol in defined and not re.search(r'то же|формул[а-я]*\s*\(', line, re.I):
                        report.add_warning(f'{label}: символ {symbol} уже пояснялся; проверьте повторное определение (СТО п. 7.5.7)')
        if ambiguous or not symbols:
            skipped += 1
            report.add_warning(f'{label}: состав символов неоднозначен; полнота пояснений требует ручной проверки (СТО п. 7.5.5)')
        else:
            reviewed += 1
            missing = symbols - defined - current
            if missing:
                report.add_warning(f'{label}: не найдены пояснения символов {", ".join(sorted(missing))} (СТО п. 7.5.5); проверьте также определения в предшествующем тексте')
        defined.update(current)
    report.set_check('7.5.5–7.5.7', 'needs_review' if skipped else 'checked',
                     f'Сверены пояснения {reviewed} формул; неоднозначных формул: {skipped}. Определения в произвольном тексте требуют проверки автора.')
