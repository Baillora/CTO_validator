"""
Модуль типографики для безопасной нормализации текста по СТО 7.5.04–2019.
1. Защищает URL-адреса и email через плейсхолдеры, не отменяя типографику вокруг них
2. Защищает дюймы (24", 3.5") от превращения в кавычки «
3. Преобразует парные кавычки "..." в «...»
4. Привязывает висячие предлоги и союзы к словам неразрывным пробелом (п. 7.4.5)
5. Приводит маркеры перечислений к короткому тире '–' (п. 7.4.12)
6. Выделяет латиницу курсивом (п. 7.1.5), сохраняя прямыми обозначения единиц при числах
7. Защищает гиперссылки, сноски, поля Word и подстрочные/надстрочные индексы (x_1, m^2)
"""
from sto.colors import debug_exception
from .safe_text import replace_text, text_with_code_ranges, visible_text
import re
import copy
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Латинские обозначения СИ и распространённых внесистемных единиц.
_PREFIX = r'(?:da|[YZEPTGMkhdcmunpfazyμµ])?'
_BASE = r'(?:mol|kat|rad|sr|Hz|Pa|Wb|Bq|Gy|Sv|Ohm|Ω|cd|[mgsAKNJVWCFSTHL])'
_POWER = r'(?:\^?[+−-]?\d+|[⁰¹²³⁴⁵⁶⁷⁸⁹⁻]+)?'
_UNIT_ATOM = rf'(?:°[CFС]|min|[hld]|{_PREFIX}{_BASE}){_POWER}'
_LATIN_UNIT = rf'{_UNIT_ATOM}(?:[ \t]*[/·⋅*][ \t]*{_UNIT_ATOM})*'
_CYRILLIC_ATOM = (
    r'(?:см|мм|км|м|мин|мс|мкс|с|ч|сут|кг|мг|г|т|мл|л|'
    r'В|А|кВт|МВт|Вт|кДж|Дж|кПа|МПа|Па|кГц|МГц|ГГц|Гц|'
    r'кОм|МОм|Ом|мкФ|пФ|Ф|Н|К|КБ|МБ|ГБ|ТБ|Б|кбит|Мбит|Гбит|бит|байт|об)'
    r'(?:\^[+−-]?\d+|[⁰¹²³⁴⁵⁶⁷⁸⁹⁻]+)?'
)
_CYRILLIC_UNIT = rf'{_CYRILLIC_ATOM}(?:[ \t]*[/·⋅*][ \t]*{_CYRILLIC_ATOM})*'
_NUMBER_UNIT = re.compile(
    rf'(?<!\w)(?P<value>[+−-]?\d+(?:[.,]\d+)?(?:[eE][+−-]?\d+)?)[ \t\u00a0\u202f]*'
    rf'(?P<unit>{_LATIN_UNIT}|{_CYRILLIC_UNIT})(?!\w)'
)

try:
    from .xml_helpers import set_run_fonts, has_drawing, has_omath, safe_xpath, sort_rpr_elements
    from . import config as cfg
except ImportError:
    debug_exception()
    from sto.xml_helpers import set_run_fonts, has_drawing, has_omath, safe_xpath, sort_rpr_elements
    from sto import config as cfg

def sentence_case_title(text):
    """Регистр названия без потери авторского смешанного регистра и аббревиатур."""
    if text.isupper():
        abbreviations = {'ВКР', 'НИР', 'НКР', 'КП', 'КР', 'ДП', 'ДР', 'БР', 'МД',
                         'СТО', 'ГОСТ', 'РФ', 'СИ', 'ЭВМ', 'СУБД', 'ООП', 'СПО',
                         'ЕСКД', 'СПДС', 'НИИ', 'США', 'СССР'}
        text = re.sub(r'[A-Za-zА-ЯЁ]+', lambda m: m.group() if (
            m.group() in abbreviations or re.fullmatch(r'[A-Z]{2,}', m.group())) else m.group().lower(), text)
    return re.sub(r'[A-Za-zА-Яа-яЁё]', lambda m: m.group().upper(), text, count=1)


def clean_run_text(text: str, is_code: bool = False, in_quotes_state: list = None, is_references: bool = False) -> str:
    """
    Нормализует текст одного run'а:
    - Защищает URL-адреса, email, ISBN и номера ГОСТ через временные плейсхолдеры
    - Нормализует тире и диапазоны страниц по ГОСТ Р 7.0.5–2008 / СТО (Приложение Т)
    - Привязывает висячие предлоги неразрывным пробелом (п. 7.4.5)
    - Для обычного текста: кавычки «», тире, неразрывные пробелы
    """
    if not text or is_code:
        return text

    # Временно защищаем URL, email, ISBN, даты, коды ТУ и ГОСТ плейсхолдерами, чтобы не ломать дефисы внутри них
    saved_tokens = []
    def _save_token(m):
        saved_tokens.append(m.group(0))
        return f"__TOKEN_PLACEHOLDER_{len(saved_tokens)-1}__"

    # Ссылки URL и адреса электронной почты
    text = re.sub(r'(?:https?://|www\.)\S+|\S+@\S+', _save_token, text)
    # Даты вида 2026-10-18 (ISO) и 18.10.2026, чтобы не превращать дефис в тире (2026–10-18)
    text = re.sub(r'\b\d{4}-\d{2}-\d{2}\b', _save_token, text)
    text = re.sub(r'\b\d{2}\.\d{2}\.\d{4}\b', _save_token, text)
    # Коды ТУ, ГОСТ, СТО, ОСТ, СНиП (например: ТУ 3-1234, ГОСТ 2.105-95, СТО 7.5.04-2019)
    text = re.sub(r'\b(?:ТУ|ГОСТ|СТО|ОСТ|СНиП|СП)\s+[\d\.\-]+(?:[–\-]\d+)?\b', _save_token, text, flags=re.IGNORECASE)
    # Обозначения ISBN и ISSN (например, ISBN 978-5-86438-123-4 или ISBN: 978-5-...)
    text = re.sub(r'\b(?:ISBN|ISSN)(?:-1[03])?:?\s*[\d\-X]{10,25}\b', _save_token, text, flags=re.IGNORECASE)

    NBSP = '\u00A0'

    # 1. Библиографические диапазоны страниц и разделители (ГОСТ / СТО Приложение Т)
    # С. 15-20, С. 15 - 20, pp. 15-20 -> С. 15–20
    text = re.sub(r'\b([СсCc]\.|[Pp]\.|[Pp][Pp]\.)\s*(\d{1,5})\s*[-—–]\s*(\d{1,5})\b', rf'\1{NBSP}\2–\3', text)
    # 150-160 с. -> 150–160 с.
    text = re.sub(r'\b(\d{1,5})\s*[-—–]\s*(\d{1,5})\s*([сс]\.)\b', rf'\1–\2{NBSP}\3', text)
    # Одиночные страницы: С. 15, 150 с.
    text = re.sub(r'\b([СсCc]\.|[Pp]\.|[Pp][Pp]\.)\s*(\d{1,5})\b', rf'\1{NBSP}\2', text)
    text = re.sub(r'\b(\d{1,5})\s+([сс]\.)\b', rf'\1{NBSP}\2', text)
    # Тома, выпуски, части, номера
    text = re.sub(r'\b(Т\.|Вып\.|Ч\.|№)\s*(\d+)', rf'\1{NBSP}\2', text)

    # Разделитель зон описания в библиографии (". – ")
    text = re.sub(r'\.\s*[-—]\s*', rf'.{NBSP}– ', text)
    # Двойной слэш "// "
    text = re.sub(r'//\s*', rf'//{NBSP}', text)

    # 2. Тире между словами (en-dash с неразрывным пробелом перед ним)
    # Превращаем любые тире и дефисы с пробелами ' - ', ' — ', ' – ' в '\u00A0– '
    # Дефисы внутри слов (по-настоящему, интернет-магазин) не затрагиваются
    text = re.sub(r'(\S)\s+[-—–]\s+', rf'\1{NBSP}– ', text)
    # Одиночное длинное тире без пробелов перед словом (например, после запятой)
    text = re.sub(r'—', '–', text)
    # Замена маркеров жирных точек '•' на короткое тире
    text = text.replace('•', '–')
    # Диапазоны чисел (1990–2000, 10–15, 1-10) -> короткое тире без пробелов
    text = re.sub(r'\b(\d{1,5})\s*[-—–]\s*(\d{1,5})\b', r'\1–\2', text)

    # 3. Неразрывные пробелы для инициалов и сокращений
    text = re.sub(r'([А-ЯЁ]\.)\s+([А-ЯЁ]\.)\s+([А-ЯЁ][а-яё]+)', rf'\1{NBSP}\2{NBSP}\3', text)
    text = re.sub(r'([А-ЯЁ]\.)\s+([А-ЯЁ][а-яё]+)', rf'\1{NBSP}\2', text)
    text = re.sub(r'\b(т\.)\s+(д\.|п\.)', rf'\1{NBSP}\2', text)
    text = re.sub(r'\b(рис\.|табл\.|г\.|гг\.|п\.|пп\.)\s+(\d+)', rf'\1{NBSP}\2', text)

    # Привязка висячих одно- и двухбуквенных предлогов и союзов (п. 7.4.5 СТО)
    # Раздельная обработка начала строки и внутри текста с фиксированным lookbehind шириной 1 символ
    prep_words = r'([вксуоиаб]|не|ни|но|на|по|из|за|от|до|во|ко|со|об|при|для|под|над|без)'
    text = re.sub(rf'^{prep_words}\s+', rf'\1{NBSP}', text, flags=re.IGNORECASE)
    for _ in range(2):
        text = re.sub(rf'(?<=[\s\u00A0«"\(\[\{{]){prep_words}\s+', rf'\1{NBSP}', text, flags=re.IGNORECASE)

    # 4. Нормализация кавычек: Word часто ставит парные "умные" кавычки “...” и „...“,
    # приводим их к базовым кавычкам, затем конвертируем в канонические «...» с защитой дюймов (24", 3.5")
    text = text.replace('“', '"').replace('”', '"').replace('„', '"')

    quote_state = in_quotes_state if in_quotes_state is not None else [False]
    chars = list(text)
    for i, ch in enumerate(chars):
        if ch == '"':
            # Цифра перед знаком дюйма не означает закрывающую кавычку.
            # Но уже открытое название «Модель 24» должно закрываться.
            if i > 0 and chars[i - 1].isdigit() and not quote_state[0]:
                continue
            chars[i] = '»' if quote_state[0] else '«'
            quote_state[0] = not quote_state[0]
    text = ''.join(chars)

    # Восстановление пропущенного пробела после расширений и имен файлов (postgresql.confвключается -> postgresql.conf включается)
    text = re.sub(r'([a-zA-Z0-9]\.[a-zA-Z]{2,5})([а-яёА-ЯЁ]{3,})', r'\1 \2', text)

    # 5. Единицы физических величин по ГОСТ 8.417 и п. 7.3.5 СТО:
    # Автозамена устаревших обозначений: сек -> с, кв. м -> м², куб. м -> м³
    text = re.sub(r'(\d+)\s*(?:кв\.?\s*м\.?|кв\.м)\b', rf'\1{NBSP}м²', text, flags=re.IGNORECASE)
    text = re.sub(r'(\d+)\s*(?:куб\.?\s*м\.?|куб\.м)\b', rf'\1{NBSP}м³', text, flags=re.IGNORECASE)
    text = re.sub(r'(\d+)\s*(?:кв\.?\s*см\.?|кв\.см)\b', rf'\1{NBSP}см²', text, flags=re.IGNORECASE)
    text = re.sub(r'(\d+)\s*(?:куб\.?\s*см\.?|куб\.см)\b', rf'\1{NBSP}см³', text, flags=re.IGNORECASE)
    text = re.sub(r'(\d+)\s*(?:кв\.?\s*мм\.?|кв\.мм)\b', rf'\1{NBSP}мм²', text, flags=re.IGNORECASE)
    text = re.sub(r'(\d+)\s*(?:куб\.?\s*мм\.?|куб\.мм)\b', rf'\1{NBSP}мм³', text, flags=re.IGNORECASE)
    text = re.sub(r'(\d+)\s*сек\.?\b', rf'\1{NBSP}с', text, flags=re.IGNORECASE)

    # Знаки процентов и единицы температуры отделяются от числа пробелом;
    # угловые градусы/минуты/секунды пишутся без пробела (ГОСТ 8.417).
    text = normalize_unit_spacing(text)

    if is_references:
        from .bibliography_checks import colon_separators
        for start, end in reversed(colon_separators(text)):
            text = text[:start] + NBSP + ': ' + text[end:]

    # Возвращаем защищенные токены обратно
    for idx, tok in enumerate(saved_tokens):
        text = text.replace(f"__TOKEN_PLACEHOLDER_{idx}__", tok)

    return text


def normalize_unit_spacing(text):
    """Нормализует пробелы при единицах, сохраняя URL/email и переносы строк."""
    horizontal = r'[ \t\u00a0\u202f]*'
    def normalize(fragment):
        fragment = re.sub(rf'(?<=\d){horizontal}([%‰])', '\u00a0' + r'\1', fragment)
        fragment = re.sub(rf'(?<=\d){horizontal}°{horizontal}([CFС])\b', '\u00a0°' + r'\1', fragment)
        fragment = re.sub(rf'(?<=\d)[ \t\u00a0\u202f]+([°′″])(?!{horizontal}[CFС]\b)', r'\1', fragment)
        return _NUMBER_UNIT.sub(lambda m: m['value'] + '\u00a0' + m['unit'], fragment)
    protected = r'(?:https?://|www\.)\S+|\S+@\S+'
    result, start = [], 0
    for match in re.finditer(protected, text):
        result.extend((normalize(text[start:match.start()]), match.group()))
        start = match.end()
    result.append(normalize(text[start:]))
    return ''.join(result)


def normalize_paragraph_units(paragraph):
    value, code_ranges = text_with_code_ranges(paragraph)
    fragments, position = [], 0
    for start, end in code_ranges:
        fragments.extend((normalize_unit_spacing(value[position:start]), value[start:end]))
        position = end
    fragments.append(normalize_unit_spacing(value[position:]))
    replace_text(paragraph, ''.join(fragments))


def process_paragraph_typography(p, is_code: bool = False, is_references: bool = False):
    """
    Применяет типографику к полному тексту абзаца, сохраняя защищенные узлы.
    Автоматически нормализует маркеры списков к короткому тире (п. 7.4.12 СТО).
    """
    from itertools import groupby
    from .safe_text import _tokens
    tokens = _tokens(p._p)
    original = ''.join(value for _, value, _ in tokens)
    marker = '\ue000'
    while marker in original:
        marker += '\ue000'
    saved, fragments = {}, []
    for protected, group in groupby(tokens, key=lambda item: item[2]):
        text = ''.join(value for _, value, _ in group)
        if protected:
            key = marker + str(len(saved)) + '\ue001'
            saved[key] = text
            fragments.append(key)
        else:
            fragments.append(text)
    text = ''.join(fragments)
    if not is_code:
        text = re.sub(r'^\s*[-–—•*][\t\s\u00a0]+', '–\u00a0', text)
    text = clean_run_text(text, is_code=is_code, in_quotes_state=[False], is_references=is_references)
    for key, value in saved.items():
        text = text.replace(key, value)
    replace_text(p, text)
    if not is_code:
        # Число может находиться в защищенном cached-результате поля.
        normalize_paragraph_units(p)


_CYRILLIC_LOOKALIKES = str.maketrans({
    'A': 'А', 'a': 'а', 'B': 'В', 'C': 'С', 'c': 'с', 'E': 'Е', 'e': 'е',
    'H': 'Н', 'K': 'К', 'k': 'к', 'M': 'М', 'O': 'О', 'o': 'о', 'P': 'Р',
    'p': 'р', 'T': 'Т', 'X': 'Х', 'x': 'х', 'Y': 'У', 'y': 'у',
})


def homoglyph_replacements(text):
    """Только преимущественно русские слова из однозначных похожих букв."""
    protected = [m.span() for m in re.finditer(r'(?:https?://|www\.)\S+|\S+@\S+', text, re.IGNORECASE)]
    replacements = []
    for match in re.finditer(r'\b[А-Яа-яЁёA-Za-z0-9_]+\b', text):
        word = match.group()
        if any(a <= match.start() < b for a, b in protected) or word.lower() in cfg.LEGITIMATE_MIXED_TOKENS:
            continue
        cyrillic = len(re.findall(r'[А-Яа-яЁё]', word))
        latin = re.findall(r'[A-Za-z]', word)
        if cyrillic < 2 or not latin or len(latin) >= cyrillic or re.search(r'[\d_]', word):
            continue
        if not all(ord(ch) in _CYRILLIC_LOOKALIKES for ch in latin):
            continue
        replacements.append((match.start(), word, word.translate(_CYRILLIC_LOOKALIKES)))
    return replacements


def correct_homoglyphs(paragraph):
    from itertools import groupby
    from .safe_text import _tokens
    from docx.text.run import Run
    tokens = _tokens(paragraph._p)
    # Поля, записанные исправления и контролы Word остаются без перезаписи.
    pieces, replacements, position = [], [], 0
    for protected, group in groupby(tokens, key=lambda item: item[2]):
        value = ''.join(text for _, text, _ in group)
        changes = [] if protected else homoglyph_replacements(value)
        result = value
        for start, before, after in changes:
            result = result[:start] + after + result[start + len(before):]
            replacements.append((position + start, before, after))
        pieces.append(result)
        position += len(value)
    if not replacements:
        return False
    original = ''.join(value for _, value, _ in tokens)
    italic_by_position = []
    for node, value, _ in tokens:
        run = node.getparent()
        italic = Run(run, paragraph).italic if run.tag == qn('w:r') else None
        if italic is None:
            italic = paragraph.style.font.italic
        italic_by_position.extend([bool(italic)] * len(value))
    modes = {}
    for start, before, after in replacements:
        neighbors = [italic_by_position[start + i] for i, ch in enumerate(before) if re.match(r'[А-Яа-яЁё]', ch)]
        italic = sum(neighbors) > len(neighbors) / 2
        modes.update({start + i: italic for i, (a, b) in enumerate(zip(before, after)) if a != b})
    if not replace_text(paragraph, ''.join(pieces)):
        return False
    _apply_character_italics(paragraph, modes)
    return original != visible_text(paragraph)


def apply_latin_italics(paragraph, units_upright=True, *, inside_control=False):
    """Курсив для латиницы, включая аббревиатуры, без потери структуры XML.

    Ссылки и cached-текст полей сохраняются. Прямое начертание обозначений
    единиц при числах следует ГОСТ 8.417; записанные исправления не изменяем.
    """
    text = visible_text(paragraph)
    modes = {i: True for i, ch in enumerate(text) if re.match(r'[A-Za-z]', ch)}
    if units_upright:
        for match in _NUMBER_UNIT.finditer(text):
            modes.update({i: False for i in range(match.start('unit'), match.end('unit'))})
            modes.update({i: False for i in range(match.start(), match.start('unit')) if text[i] in 'eE'})
    _apply_character_italics(paragraph, modes, inside_control=inside_control)


def _apply_character_italics(paragraph, modes, *, inside_control=False):
    from .safe_text import _tokens
    from docx.text.run import Run
    tokens = _tokens(paragraph._p)
    offsets, position = {}, 0
    for node, value, _ in tokens:
        offsets[node] = position
        position += len(value)
    protected = {qn('w:ins'), qn('w:del'), qn('w:moveFrom'), qn('w:moveTo'), qn('w:sdt')}
    if inside_control:
        protected.remove(qn('w:sdt'))
    for run in list(paragraph._p.iter(qn('w:r'))):
        nodes = [node for node in run if node.tag == qn('w:t') and node in offsets]
        if not any(i in modes for node in nodes for i in range(offsets[node], offsets[node] + len(node.text or ''))):
            continue
        if any(parent.tag in protected for parent in run.iterancestors()) or run.find('./' + qn('w:rPr') + '/' + qn('w:rPrChange')) is not None:
            paragraph.part._text_change_warnings = getattr(paragraph.part, '_text_change_warnings', []) + [
                'Курсив латиницы внутри записанных исправлений/элемента управления сохранен; проверьте вручную']
            continue
        original = Run(run, paragraph).italic
        pieces, changed = [], False
        for child in run:
            if child.tag == qn('w:rPr'):
                continue
            if child not in offsets or child.tag != qn('w:t'):
                pieces.append((copy.deepcopy(child), None))
                continue
            groups = []
            for index, character in enumerate(child.text or ''):
                mode = modes.get(offsets[child] + index)
                if groups and groups[-1][1] == mode:
                    groups[-1] = (groups[-1][0] + character, mode)
                else:
                    groups.append((character, mode))
                changed = changed or (mode is not None and mode != original)
            for value, mode in groups:
                node = OxmlElement('w:t')
                node.text = value
                node.set(qn('xml:space'), 'preserve')
                pieces.append((node, mode))
        if not changed:
            continue
        for node, mode in pieces:
            replacement = OxmlElement('w:r')
            replacement.attrib.update(run.attrib)
            if run.rPr is not None:
                replacement.append(copy.deepcopy(run.rPr))
            replacement.append(node)
            if mode is not None:
                font = Run(replacement, paragraph).font
                font.italic = mode
                properties = replacement.get_or_add_rPr()
                for name in ('w:i', 'w:iCs'):
                    flag = properties.find(qn(name))
                    if flag is None:
                        flag = OxmlElement(name)
                        properties.append(flag)
                    flag.set(qn('w:val'), '1' if mode else '0')
                sort_rpr_elements(properties)
            run.addprevious(replacement)
        run.getparent().remove(run)
