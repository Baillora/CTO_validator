"""
Модуль типографики для безопасной нормализации текста по СТО 7.5.04–2019.
1. Защищает URL-адреса и email через плейсхолдеры, не отменяя типографику вокруг них
2. Защищает дюймы (24", 3.5") от превращения в кавычки «
3. Преобразует парные кавычки "..." в «...»
4. Привязывает висячие предлоги и союзы к словам неразрывным пробелом (п. 7.4.5)
5. Приводит маркеры перечислений к короткому тире '–' (п. 7.4.12)
6. Выделяет одиночные латинские переменные курсивом (п. 7.1.5) с авто-детекцией аббревиатур
7. Защищает гиперссылки, сноски, поля Word и подстрочные/надстрочные индексы (x_1, m^2)
"""
import re

try:
    from .xml_helpers import set_run_fonts, has_drawing, has_omath, safe_xpath
    from . import config as cfg
except ImportError:
    from sto.xml_helpers import set_run_fonts, has_drawing, has_omath, safe_xpath
    from sto import config as cfg

# Общепринятые технические термины и аббревиатуры
COMMON_TECH_TERMS = {
    'TCP', 'UDP', 'IP', 'HTTP', 'HTTPS', 'FTP', 'SSH', 'SSL', 'TLS',
    'SQL', 'NOSQL', 'REST', 'API', 'JSON', 'XML', 'HTML', 'CSS',
    'CPU', 'GPU', 'RAM', 'ROM', 'SSD', 'HDD', 'USB', 'LAN', 'WAN', 'VLAN',
    'OS', 'DOS', 'LINUX', 'WINDOWS', 'UNIX', 'MACOS', 'ANDROID', 'IOS',
    'C', 'CPP', 'PYTHON', 'JAVA', 'KOTLIN', 'PHP', 'RUST', 'GOLANG',
    'URL', 'URI', 'DOI', 'ISBN', 'ISSN', 'IEEE', 'ISO', 'GOST', 'W3C',
    'POSTGRESQL', 'MYSQL', 'CLICKHOUSE', 'NEO4J', 'ORACLE', 'REDIS', 'KAFKA',
    'ID', 'AI', 'ML', 'DL', 'IT', 'UI', 'UX', 'GIT', 'DOCKER', 'K8S',
    'WEB', 'DNS', 'DHCP', 'NAT', 'ARP', 'ICMP', 'VPN', 'AES', 'RSA', 'SHA'
}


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

    # URL and email
    text = re.sub(r'(?:https?://|www\.)\S+|\S+@\S+', _save_token, text)
    # Даты вида 2026-10-18 (ISO) и 18.10.2026, чтобы не превращать дефис в тире (2026–10-18)
    text = re.sub(r'\b\d{4}-\d{2}-\d{2}\b', _save_token, text)
    text = re.sub(r'\b\d{2}\.\d{2}\.\d{4}\b', _save_token, text)
    # Коды ТУ, ГОСТ, СТО, ОСТ, СНиП (например: ТУ 3-1234, ГОСТ 2.105-95, СТО 7.5.04-2019)
    text = re.sub(r'\b(?:ТУ|ГОСТ|СТО|ОСТ|СНиП|СП)\s+[\d\.\-]+(?:[–\-]\d+)?\b', _save_token, text, flags=re.IGNORECASE)
    # ISBN and ISSN (e.g. ISBN 978-5-86438-123-4 or ISBN: 978-5-...)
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
    text = re.sub(rf'(?<=[\s\u00A0«"\(\[\{{]){prep_words}\s+', rf'\1{NBSP}', text, flags=re.IGNORECASE)

    # 4. Нормализация кавычек: Word часто ставит парные "умные" кавычки “...” и „...“,
    # приводим их к базовым кавычкам, затем конвертируем в канонические «...» с защитой дюймов (24", 3.5")
    text = text.replace('“', '"').replace('”', '"').replace('„', '"')

    if in_quotes_state is not None:
        chars = list(text)
        for i, ch in enumerate(chars):
            if ch == '"':
                # Если перед кавычкой стоит цифра - это дюйм, не трогаем
                if i > 0 and chars[i - 1].isdigit():
                    continue

                if not in_quotes_state[0]:
                    chars[i] = '«'
                    in_quotes_state[0] = True
                else:
                    chars[i] = '»'
                    in_quotes_state[0] = False
        text = "".join(chars)
    else:
        text = re.sub(r'(^|[\s\(\[\{])"([^\s"])', r'\1«\2', text)
        text = re.sub(r'([^\s"\d])"([\s\)\],;:\.\?!]|$)', r'\1»\2', text)

    # Возвращаем защищенные токены обратно
    for idx, tok in enumerate(saved_tokens):
        text = text.replace(f"__TOKEN_PLACEHOLDER_{idx}__", tok)

    return text


def process_paragraph_typography(p, is_code: bool = False, is_references: bool = False):
    """
    Применяет очистку типографики ко всем run внутри параграфа.
    Автоматически нормализует маркеры списков к короткому тире (п. 7.4.12 СТО).
    """
    quote_state = [False]

    # Нормализация маркеров перечислений в начале абзаца (п. 7.4.12 СТО)
    if not is_code and p.runs:
        first_run = p.runs[0]
        if first_run.text:
            first_run.text = re.sub(r'^[-—•*]\s+', '–\u00A0', first_run.text)

    for run in p.runs:
        if run.text:
            new_text = clean_run_text(run.text, is_code=is_code, in_quotes_state=quote_state, is_references=is_references)
            if new_text != run.text:
                run.text = new_text


def apply_latin_italics(paragraph):
    """
    Выделяет буквы английского алфавита курсивом по п. 7.1.5 СТО.
    1. Токенизирует без зависимости от границы \b, поддерживая Uвх, k_п.
    2. Автоматически распознает аббревиатуры (DNS, IP, MAC, WEB) и не курсивит их.
    3. Не курсивит латинские слова перед дефисом с кириллицей (WEB-сервер, IP-адрес).
    4. Защищает гиперссылки, сноски, поля Word и сохраняет sub/superscript.
    """
    if has_drawing(paragraph) or has_omath(paragraph):
        return

    # Не пересобираем runs, если в абзаце есть гиперссылки, поля, сноски, закладки или комментарии
    if safe_xpath(paragraph, './/w:hyperlink | .//w:fldSimple | .//w:fldChar | .//w:footnoteReference | .//w:bookmarkStart | .//w:bookmarkEnd | .//w:commentRangeStart'):
        return

    text = paragraph.text
    if not text or not re.search(r'[a-zA-Z]', text):
        return

    # Если в параграфе есть URL, пропускаем разбиение
    if 'http://' in text or 'https://' in text or 'www.' in text:
        return

    new_runs_data = []
    has_changes = False

    for run in paragraph.runs:
        r_text = run.text
        sub = run.font.subscript
        sup = run.font.superscript

        if not r_text or not re.search(r'[a-zA-Z]', r_text):
            new_runs_data.append((r_text, run.bold, run.italic, sub, sup))
            continue

        # Разбиваем строго по цепочкам латиницы (даже если рядом кириллица, например Uвх, k_п)
        parts = re.split(r'([a-zA-Z][a-zA-Z0-9_]*)', r_text)
        if len(parts) == 1:
            new_runs_data.append((r_text, run.bold, run.italic, sub, sup))
            continue

        has_changes = True
        for i, part in enumerate(parts):
            if not part:
                continue

            if re.match(r'^[a-zA-Z][a-zA-Z0-9_]*$', part):
                # Проверяем, не идет ли дальше дефис с кириллицей (WEB-сервер, IP-адрес)
                is_hyphen_cyrillic = False
                if i + 1 < len(parts) and re.match(r'^-[а-яёА-ЯЁ]', parts[i + 1]):
                    is_hyphen_cyrillic = True

                # АББРЕВИАТУРЫ (КАПС от 2 букв) и термины не курсивятся
                is_acronym = (part.isupper() and len(part) >= 2) or (part.upper() in COMMON_TECH_TERMS) or is_hyphen_cyrillic
                is_italic = False if is_acronym else True

                new_runs_data.append((part, run.bold, is_italic, sub, sup))
            else:
                new_runs_data.append((part, run.bold, run.italic, sub, sup))

    if has_changes:
        p_elm = getattr(paragraph, '_p', getattr(paragraph, '_element', None))
        if p_elm is not None:
            for r_elm in list(safe_xpath(p_elm, './w:r')):
                p_elm.remove(r_elm)

            for t_val, b_val, i_val, sub_val, sup_val in new_runs_data:
                r = paragraph.add_run(t_val)
                r.font.subscript = sub_val
                r.font.superscript = sup_val
                set_run_fonts(r, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=b_val, italic=i_val)
