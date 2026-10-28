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
from sto.colors import debug_exception
from .safe_text import replace_text
import re
import copy
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

try:
    from .xml_helpers import set_run_fonts, has_drawing, has_omath, safe_xpath, sort_rpr_elements
    from . import config as cfg
except ImportError:
    debug_exception()
    from sto.xml_helpers import set_run_fonts, has_drawing, has_omath, safe_xpath, sort_rpr_elements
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

    # Без пробела перед знаками процентов, промилле и угловых градусов
    text = re.sub(r'(\d+)\s+([%‰°])', r'\1\2', text)

    # Неразрывный пробел между числом и обозначением единицы измерения
    SI_UNITS = (
        r'м|см|мм|км|м²|м³|см²|см³|мм²|мм³|с|мин|ч|сут|кг|г|мг|т|л|мл|'
        r'В|А|Вт|кВт|МВт|Дж|кДж|Па|кПа|МПа|Гц|кГц|МГц|ГГц|'
        r'Ом|кОм|МОм|Ф|мкФ|пФ|Н|К|Б|КБ|МБ|ГБ|ТБ|бит|байт|кбит|Мбит|Гбит|'
        r'об/мин|км/ч|м/с'
    )
    text = re.sub(rf'(\d+)\s+({SI_UNITS})\b', rf'\1{NBSP}\2', text)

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
            replace_text(first_run, re.sub(r'^\s*[-–—•*][\t\s\u00A0]+', '–\u00A0', first_run.text))

    for run in p.runs:
        if run.text:
            new_text = clean_run_text(run.text, is_code=is_code, in_quotes_state=quote_state, is_references=is_references)
            if new_text != run.text:
                replace_text(run, new_text)


def apply_latin_italics(paragraph):
    """
    Выделяет буквы английского алфавита курсивом по п. 7.1.5 СТО.
    1. Токенизирует без зависимости от границы \\b, поддерживая Uвх, k_п.
    2. Автоматически распознает аббревиатуры (DNS, IP, MAC, WEB) и не курсивит их.
    3. Не курсивит латинские слова перед дефисом с кириллицей (WEB-сервер, IP-адрес).
    4. Защищает гиперссылки, сноски, поля Word, сохраняет sub/superscript и ПОДЧЕРКИВАНИЕ (w:u).
    5. Заменяет runs in-place, благодаря чему закладки (<w:bookmarkStart>, <w:bookmarkEnd>) не повреждаются!
    """
    if has_drawing(paragraph) or has_omath(paragraph):
        return

    # Защищаем абзацы с гиперссылками или полями (но НЕ пропускаем закладки!)
    if safe_xpath(paragraph, './/w:hyperlink | .//w:fldSimple | .//w:fldChar | .//w:footnoteReference | .//w:commentRangeStart'):
        return

    text = paragraph.text
    if not text or not re.search(r'[a-zA-Z]', text):
        return

    # Если в параграфе есть URL, пропускаем разбиение
    if 'http://' in text or 'https://' in text or 'www.' in text:
        return

    p_elm = getattr(paragraph, '_p', getattr(paragraph, '_element', None))
    if p_elm is None:
        return

    for run in list(paragraph.runs):
        r_elm = getattr(run, '_r', None)
        if r_elm is None or r_elm.getparent() is None:
            continue

        # Пропускаем run, если он содержит поля, формулы, рисунки, сноски
        if safe_xpath(r_elm, './/w:drawing | .//w:pict | .//w:fldChar | .//w:instrText | .//w:footnoteReference'):
            continue

        r_text = run.text
        if not r_text or not re.search(r'[a-zA-Z]', r_text):
            continue

        # Разбиваем строго по цепочкам латиницы (даже если рядом кириллица, например Uвх, k_п)
        parts = re.split(r'([a-zA-Z][a-zA-Z0-9_]*)', r_text)
        orig_rPr = r_elm.find(qn('w:rPr'))

        part_items = []
        for i, part in enumerate(parts):
            if not part:
                continue

            if re.match(r'^[a-zA-Z][a-zA-Z0-9_]*$', part):
                # Проверяем, не идет ли дальше дефис с кириллицей (WEB-сервер, IP-адрес)
                is_hyphen_cyrillic = False
                if i + 1 < len(parts) and re.match(r'^-[а-яёА-ЯЁ]', parts[i + 1]):
                    is_hyphen_cyrillic = True

                # АББРЕВИАТУРЫ (КАПС от 2 букв) и термины не курсивятся принудительно,
                # но сохраняют авторский курсив (п. 7.1.2, 7.1.5 СТО)
                is_acronym = (part.isupper() and len(part) >= 2) or (part.upper() in COMMON_TECH_TERMS) or is_hyphen_cyrillic
                is_italic = bool(run.italic) if is_acronym else True
                part_items.append((part, is_italic))
            else:
                part_items.append((part, run.italic))

        # Если разбиение не привело к изменению начертания (одна часть и начертание совпадает)
        if len(part_items) == 1 and part_items[0][1] == run.italic:
            continue

        # Создаем новые элементы w:r и вставляем их перед r_elm, сохраняя исходный rPr (включая подчеркивание w:u)
        for part, is_it in part_items:
            new_r = OxmlElement('w:r')
            if orig_rPr is not None:
                new_rPr = copy.deepcopy(orig_rPr)
            else:
                new_rPr = OxmlElement('w:rPr')

            if is_it:
                i_elm = new_rPr.find(qn('w:i'))
                if i_elm is None:
                    i_elm = OxmlElement('w:i')
                    new_rPr.append(i_elm)
                i_elm.attrib.pop(qn('w:val'), None)
                iCs_elm = new_rPr.find(qn('w:iCs'))
                if iCs_elm is None:
                    iCs_elm = OxmlElement('w:iCs')
                    new_rPr.append(iCs_elm)
                iCs_elm.attrib.pop(qn('w:val'), None)
            else:
                i_elm = new_rPr.find(qn('w:i'))
                if i_elm is not None:
                    new_rPr.remove(i_elm)
                iCs_elm = new_rPr.find(qn('w:iCs'))
                if iCs_elm is not None:
                    new_rPr.remove(iCs_elm)

            sort_rpr_elements(new_rPr)
            new_r.append(new_rPr)

            from docx.text.run import Run
            run_obj = Run(new_r, paragraph)
            run_obj.text = part
            if part.startswith(' ') or part.endswith(' ') or '  ' in part:
                for t_elm in new_r.findall(qn('w:t')):
                    t_elm.set(qn('xml:space'), 'preserve')

            r_elm.addprevious(new_r)

        parent = r_elm.getparent()
        if parent is not None:
            parent.remove(r_elm)
