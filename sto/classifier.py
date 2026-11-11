"""
Модуль классификации зон документа и типов абзацев по СТО 7.5.04–2019.
Реализует разделение на 5 зон с защитой от ложных срабатываний:
- ZONE_TITLE: титульный лист и задание (защита от порчи, даты не ломают зону)
- ZONE_TOC_ABBR: содержание и перечень сокращений (исключены ложные заголовки)
- ZONE_BODY: основной текст, формулы, листинги, таблицы, рисунки
- ZONE_REFERENCES: список литературы (защита ссылок и ISBN)
- ZONE_APPENDIX: приложения (поддержка подразделов А.1, Б.1.1 по п. 7.10.5)
"""
from sto.colors import debug, debug_exception
from sto.captions import figure_caption_text, split_figure_sheet
import re
from enum import Enum
from typing import List, Tuple

try:
    from .config import (
        RE_STANDARD_STRUCTURAL_HEADINGS,
        RE_LAB_HEADINGS,
        RE_STRUCTURAL_HEADINGS,
        RE_HEADING_1,
        RE_HEADING_2,
        RE_HEADING_3,
        RE_HEADING_4,
        RE_APPENDIX_HEADING_2,
        RE_APPENDIX_HEADING_3,
        RE_APPENDIX_HEADING_4,
        RE_TABLE_CAPTION,
        RE_FIGURE_CAPTION,
        RE_APPENDIX,
        RE_APPENDIX_STATUS,
        VALID_APPENDIX_LETTERS,
        CODE_FONTS,
        LAB_HEADINGS_NAMES
    )
    from .xml_helpers import has_drawing, has_omath, safe_xpath, get_heading_outline_level
except ImportError:
    debug_exception()
    from sto.config import (
        RE_STANDARD_STRUCTURAL_HEADINGS,
        RE_LAB_HEADINGS,
        RE_STRUCTURAL_HEADINGS,
        RE_HEADING_1,
        RE_HEADING_2,
        RE_HEADING_3,
        RE_HEADING_4,
        RE_APPENDIX_HEADING_2,
        RE_APPENDIX_HEADING_3,
        RE_APPENDIX_HEADING_4,
        RE_TABLE_CAPTION,
        RE_FIGURE_CAPTION,
        RE_APPENDIX,
        RE_APPENDIX_STATUS,
        VALID_APPENDIX_LETTERS,
        CODE_FONTS,
        LAB_HEADINGS_NAMES
    )
    from sto.xml_helpers import has_drawing, has_omath, safe_xpath, get_heading_outline_level

LATIN_TO_CYRILLIC_LOOKALIKES = {
    'A': 'А', 'B': 'В', 'C': 'С', 'E': 'Е', 'H': 'Н', 'K': 'К',
    'M': 'М', 'O': 'О', 'P': 'Р', 'T': 'Т', 'X': 'Х', 'Y': 'У'
}


class DocumentZone(Enum):
    TITLE_ASSIGNMENT = "TITLE_ASSIGNMENT"
    TOC_ABBR = "TOC_ABBR"
    BODY = "BODY"
    REFERENCES = "REFERENCES"
    APPENDIX = "APPENDIX"


class ParagraphType(Enum):
    EMPTY = "EMPTY"
    CODE_BLOCK = "CODE_BLOCK"
    FORMULA = "FORMULA"
    FORMULA_EXPLANATION = "FORMULA_EXPLANATION"
    TABLE_CAPTION = "TABLE_CAPTION"
    FIGURE_CAPTION = "FIGURE_CAPTION"
    DRAWING_WITH_CAPTION = "DRAWING_WITH_CAPTION"
    STRUCTURAL_HEADING = "STRUCTURAL_HEADING"
    HEADING_1 = "HEADING_1"
    HEADING_2 = "HEADING_2"
    HEADING_3 = "HEADING_3"
    HEADING_4 = "HEADING_4"
    APPENDIX_HEADING = "APPENDIX_HEADING"
    APPENDIX_SEPARATOR = "APPENDIX_SEPARATOR"
    NORMAL_TEXT = "NORMAL_TEXT"


# Лист-разделитель перед приложениями (п. 7.10.8 СТО)
RE_APPENDIX_SEPARATOR = re.compile(r'^\s*П\s*Р\s*И\s*Л\s*О\s*Ж\s*Е\s*Н\s*И\s*Я\s*$', re.IGNORECASE)

# Синтаксические маркеры языков программирования, SQL и конфигурационных файлов
RE_CODE_KEYWORDS = re.compile(
    r"""(
        ^\s*(?:SELECT|FROM|WHERE|(?:INNER\s+|LEFT\s+|RIGHT\s+)?JOIN|ORDER\s+BY|GROUP\s+BY|HAVING|LIMIT|INSERT\s+INTO|CREATE\s+TABLE|UPDATE|DELETE\s+FROM|GRANT|REVOKE|ALTER|DROP|BEGIN|END|DECLARE|RETURN|LANGUAGE|EXCEPTION|TRIGGER)\b
      | \bSELECT\s+.+\bFROM\b
      | \bAS\s+["«']
      | ^\s*[a-zA-Z_][a-zA-Z0-9_.]*\s*=\s*\S+
      | ^\s*(?:def\s+\w+|class\s+\w+|import\s+\w+|from\s+[\w.]+\s+import|\#include\s*[<"]|\#define\b|return\b)
      | (?:==|!=|->|::)
      | ^\s*[{}\[\]()]+\s*;?\s*$
    )""",
    re.IGNORECASE | re.VERBOSE
)


def sql_syntax_text(text: str) -> str:
    """SQL без строк, quoted identifiers и комментариев для отличения от прозы."""
    return re.sub(r"'(?:''|\\.|[^'\\])*'|\"(?:\"\"|[^\"])*\"|/\*.*?\*/|--[^\n]*",
                  ' ', text, flags=re.DOTALL)


def is_sql_script(text: str) -> bool:
    """Цельный SQL-листинг, включая колонки SELECT и команды PostgreSQL."""
    # Двойной дефис здесь обозначает параметр CLI, а не комментарий SQL.
    if re.match(r'^\s*(?:pg_dump|pg_restore)\s+(?:--[a-z]|-[a-zA-Z])', text):
        return True
    syntax = sql_syntax_text(text).strip()
    if re.search(r'[А-Яа-яЁё]', syntax):
        return False
    if re.match(r'^CREATE\s+(?:OR\s+REPLACE\s+)?(?:TEMP(?:ORARY)?\s+|UNIQUE\s+)?'
                r'(?:TABLE|VIEW|MATERIALIZED\s+VIEW|TRIGGER|FUNCTION|PROCEDURE|POLICY|INDEX|ROLE|USER|SCHEMA)\s+\S+',
                syntax, re.IGNORECASE):
        return True
    return bool(re.match(r'^(?:SELECT|INSERT\s+INTO|UPDATE|DELETE\s+FROM|ALTER\s+TABLE|'
                         r'GRANT|REVOKE|DROP\s+(?:TABLE|VIEW|POLICY|TRIGGER))\b', syntax, re.IGNORECASE)
                and ';' in syntax)


def looks_like_code_line(line: str) -> bool:
    """
    Проверяет, похожа ли отдельная строка на строку программного кода (SQL, Python, C/C++) или конфига.
    Учитывает ключевые слова, операторы ==, !=, ->, ::, строки с {} и ;, а также комментарии и key = value.
    Исключает русскоязычные пункты списков с точкой с запятой и терминами в скобках.
    """
    s = line.strip()
    if not s:
        return False
    if is_sql_script(s):
        return True
    if (re.match(r'^(?:SELECT|FROM|WHERE|JOIN|CREATE|ALTER|DROP|GRANT|REVOKE|UPDATE|DELETE|INSERT)\b', s, re.I)
            and re.search(r'[А-Яа-яЁё]', sql_syntax_text(s))):
        return False
    # Кириллица внутри строкового литерала не превращает вызов вывода в прозу.
    # В том числе print(1): завершающее (1) здесь не номер математической формулы.
    if re.match(r'^(?:print|input|Console\.(?:Write|WriteLine)|System\.out\.(?:print|println)|console\.(?:log|error|warn))\s*\(', s):
        return True
    if re.match(r'^(?:std::)?(?:cout|cerr)\s*<<', s):
        return True
    # Формулы с номером на конце (например, F = m * a (1)) не являются строками кода
    if re.search(r'\(\s*(?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\s*\)$', s):
        return False
    # Строка комментария кода
    if re.match(r'^\s*(?://|/\*|--|\#\s*\w+)', s):
        return True
    # Строка параметров конфигурационных файлов (ssl = on, log_connections = on)
    if re.match(r'^\s*[a-zA-Z_][a-zA-Z0-9_.]*\s*=\s*\S+', s):
        return True

    cyr_letters = len(re.findall(r"[а-яёА-ЯЁ]", s))
    lat_letters = len(re.findall(r"[a-zA-Z]", s))

    if cyr_letters > 0 and lat_letters == 0:
        return False

    # Если кириллицы больше латиницы, строка считается кодом ТОЛЬКО при явных конструкциях SQL/ЯП/комментариях
    if cyr_letters > lat_letters:
        is_strong_code = bool(
            re.match(r'^\s*(?:SELECT|FROM|WHERE|(?:INNER\s+|LEFT\s+|RIGHT\s+)?JOIN|ORDER\s+BY|GROUP\s+BY|HAVING|LIMIT|INSERT|CREATE|UPDATE|DELETE|GRANT|REVOKE|ALTER|DROP|BEGIN|END|DECLARE|RETURN|LANGUAGE|EXCEPTION|TRIGGER|def|class|import|from|\#include|\#define)\b', s, re.IGNORECASE) or
            re.search(r'\bAS\s+["«\']', s, re.IGNORECASE) or
            re.match(r'^\s*(?://|/\*|--|\#)', s)
        )
        if not is_strong_code:
            return False

    if RE_CODE_KEYWORDS.search(s):
        return True

    if re.search(r"[{}]", s) or re.search(r";\s*$", s):
        if lat_letters >= 2 and lat_letters >= cyr_letters:
            return True
        if lat_letters > 0 and any(sym in s for sym in ["=", "->", "::", "{", "}"]):
            return True

    return False


def is_code_block(paragraph) -> bool:
    """
    Определяет, является ли абзац частью листинга кода / консольного вывода.
    Поддерживает:
    - проверку стиля абзаца (code, listing, source, программ...)
    - моноширинные шрифты из CODE_FONTS (Consolas, Courier New...)
    - проверку синтаксических маркеров кода (SQL, Python, C/C++).
    """
    if paragraph is None:
        return False
    style = getattr(paragraph, 'style', None)
    style_name = (getattr(style, 'name', '') or "").lower()
    if any(k in style_name for k in ['code', 'listing', 'source', 'программ']):
        return True

    for run in getattr(paragraph, 'runs', []):
        if run is None:
            continue
        font = getattr(run, 'font', None)
        font_name = (getattr(font, 'name', '') or "").lower()
        if font_name in CODE_FONTS:
            return True
        rFonts = safe_xpath(run, './/w:rFonts')
        for rf in rFonts:
            for attr in ['ascii', 'hAnsi', 'cs']:
                val = (rf.get(f'{{http://schemas.openxmlformats.org/wordprocessingml/2006/main}}{attr}') or "").lower()
                if val in CODE_FONTS:
                    return True

    text = getattr(paragraph, 'text', '') or ''
    text_clean = text.strip()
    if not text_clean:
        return False
    if is_sql_script(text_clean):
        return True

    lines = [ln.strip() for ln in text_clean.split('\n') if ln.strip()]
    if lines:
        if all(looks_like_code_line(ln) for ln in lines):
            return True
        if len(lines) == 1 and looks_like_code_line(lines[0]):
            return True
        code_count = sum(1 for ln in lines if looks_like_code_line(ln))
        if len(lines) >= 2 and code_count >= max(1, len(lines) * 0.5):
            return True

    return False



def structural_title(p, work_type: str = None, in_title_assignment: bool = False) -> str:
    """
    Проверяет, является ли абзац строгим структурным заголовком по стандарту СТО 7.5.04–2019.
    Исключает строки оглавления, предложения, начинающиеся со служебных слов,
    и строки стилей TOC. Заголовки лабораторных работ распознаются строго для work_type in ('lab', 'prac')
    и вне титульного листа / бланка задания.
    """
    if p is None:
        return None
    text = p.text.strip()
    if not text:
        return None
    style = (getattr(p.style, 'name', '') or '').lower()
    if any(k in style for k in ['toc', 'оглавление', 'содержание']):
        return None
    # Исключаем строки оглавления с отточием, табуляцией или номером страницы в конце
    if re.search(r'(\t|\.{3,}|…|\.\s\.\s\.)\s*\d+\s*$', text):
        return None
    # Очищаем возможные концевые слеши, двоеточия, точки и точку с запятой в заголовке
    # (например: "ХОД РАБОТЫ\" или "ХОД РАБОТЫ:")
    clean_text = re.sub(r'[\s\\/.:;]+$', '', text)
    if not clean_text:
        return None

    # 1. Стандартные структурные элементы (общие для всех типов работ)
    m_std = RE_STANDARD_STRUCTURAL_HEADINGS.match(clean_text)
    if m_std:
        title = m_std.group(1).upper()
        if 'СПИСОК' in title and any(word in title for word in ('ИСТОЧНИК', 'ЛИТЕРАТУР', 'БИБЛИОГРАФИЧЕСК')):
            return 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ'
        return title

    # 2. Заголовки разделов лабораторных и практических работ (Приложение Л)
    # Разрешены ТОЛЬКО для типов 'lab' и 'prac'
    if work_type in ('lab', 'prac'):
        if in_title_assignment and clean_text.upper() in ('ЗАДАНИЕ', 'ЗАДАНИЯ'):
            return None
        m_lab = RE_LAB_HEADINGS.match(clean_text)
        if m_lab:
            return m_lab.group(1).upper()

    return None


def classify_paragraph(p, current_zone: DocumentZone, prev_type: ParagraphType = None,
                       expect_appendix_status: bool = False, expect_appendix_title: bool = False,
                       work_type: str = None) -> Tuple[ParagraphType, dict]:
    """
    Классифицирует абзац и собирает метаданные с надежной фильтрацией пунктов списков
    и поддержкой многострочных пояснений к формулам (п. 7.5.5).
    """
    text = figure_caption_text(p)
    meta = {}
    from .typography import sentence_case_title

    if not text and not has_drawing(p) and not has_omath(p):
        # Защита: абзацы, содержащие разрывы секций (w:sectPr) или поля Word (w:fldSimple, w:fldChar, w:instrText),
        # НЕ должны классифицироваться как EMPTY, чтобы не быть удаленными из документа!
        if safe_xpath(p, './/w:sectPr | .//w:fldSimple | .//w:fldChar | .//w:instrText | .//w:footnoteReference | .//w:endnoteReference | .//w:bookmarkStart | .//w:bookmarkEnd | .//w:commentReference | .//w:ins | .//w:del'):
            return ParagraphType.NORMAL_TEXT, meta
        return ParagraphType.EMPTY, meta

    # Подпись с командами/моноширинным шрифтом все равно остается подписью.
    m_fig = RE_FIGURE_CAPTION.match(text)
    if m_fig:
        raw_num = m_fig.group(2)
        for lat, cyr in LATIN_TO_CYRILLIC_LOOKALIKES.items():
            if raw_num.upper().startswith(f'{lat}.'):
                raw_num = f'{cyr}.{raw_num[2:]}'
        meta['number'] = raw_num
        meta['title'], meta['sheet'] = split_figure_sheet(m_fig.group(3) or '')
        return (ParagraphType.DRAWING_WITH_CAPTION if has_drawing(p) else ParagraphType.FIGURE_CAPTION), meta

    from .formulas import formula_text, DEFINITION
    where_body = re.sub(r'^где\s*:?\s*', '', formula_text(p), flags=re.IGNORECASE)
    if (re.match(r'^где\b', text, re.IGNORECASE)
            and (DEFINITION.match(where_body) or (not where_body and prev_type in (
                ParagraphType.FORMULA, ParagraphType.FORMULA_EXPLANATION)))):
        return ParagraphType.FORMULA_EXPLANATION, meta
    from .formula_checks import is_inline_math
    if is_inline_math(p):
        return ParagraphType.NORMAL_TEXT, meta
    # «a-b» внутри OMML — выражение, а не строка «a — описание».
    # В математическом пояснении знак тире и расшифровка находятся снаружи OMML.
    if has_omath(p) and not re.match(r'^\s*[-–—]\s*\S', text):
        return ParagraphType.FORMULA, meta
    if prev_type in (ParagraphType.FORMULA, ParagraphType.FORMULA_EXPLANATION) and DEFINITION.match(formula_text(p)):
        if prev_type == ParagraphType.FORMULA:
            meta['missing_where'] = True
        return ParagraphType.FORMULA_EXPLANATION, meta

    # Математический объект не является кодом даже с моноширинным шрифтом.
    if has_omath(p):
        return ParagraphType.FORMULA, meta
    style_name = (getattr(p.style, 'name', '') or '').lower()
    explicit_code_style = any(name in style_name for name in ('code', 'listing', 'source', 'программ'))
    numbered = re.search(r'\s+\(\s*(?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\s*\)\s*$', text)
    if numbered and not explicit_code_style and len(text) < 120:
        expression = text[:numbered.start()]
        if len(re.findall(r'[А-Яа-яЁё]{3,}', expression)) <= 2 and re.search(r'[=≈≠≤≥±+−*×/^∑∫√].*[\w)]', expression):
            function_call = bool(re.search(r'\b[A-Za-z_][A-Za-z0-9_]+\s*$', expression)) and is_code_block(p)
            if not function_call and not re.search(r'\b(?:print|return|SELECT|INSERT|UPDATE|DELETE|def|class)\b|;', expression, re.IGNORECASE):
                return ParagraphType.FORMULA, meta

    # 1. Листинги кода
    if is_code_block(p):
        return ParagraphType.CODE_BLOCK, meta

    # Продолжение листинга кода
    if prev_type == ParagraphType.CODE_BLOCK and text:
        cyr_letters = len(re.findall(r"[а-яёА-ЯЁ]", text))
        lat_letters = len(re.findall(r"[a-zA-Z0-9_\-+=<>/*;:(){}\[\]]", text))
        starts_with_indent = p.text.startswith((' ', '\t'))
        if looks_like_code_line(text) or (starts_with_indent and lat_letters >= 2 and cyr_letters < lat_letters):
            return ParagraphType.CODE_BLOCK, meta


    # 3. Формулы
    if has_omath(p):
        return ParagraphType.FORMULA, meta

    # Текстовая формула: должна оканчиваться номером в скобках, содержать математические символы
    # и не более 2 кириллических слов (исключает ложные срабатывания на фразах "...по формуле (1)")
    m_f_num = re.search(r'\(\s*(?:\d+(?:\.\d+)?|[А-Я]\.\d+)\s*\)$', text)
    if m_f_num and len(text) < 120:
        cyr_words = re.findall(r'[а-яёА-ЯЁ]{3,}', text)
        has_math_op = any(op in text for op in ['=', '≈', '≠', '≤', '≥', '±', '+', '−', '*', '×', '/', '^', '∑', '∫', '√'])
        if len(cyr_words) <= 2 and has_math_op:
            return ParagraphType.FORMULA, meta

    # 4. Пояснение к формуле (СТО п. 7.5.5: со слова 'где', а также последующие строки вида "n – плотность;")
    if prev_type in (ParagraphType.FORMULA, ParagraphType.FORMULA_EXPLANATION):
        # Если предыдущий абзац был пояснением к формуле, и текущая строка имеет вид "символ – описание;"
        if re.match(r'^[a-zA-Zа-яёА-ЯЁ0-9_]{1,10}\s*[-—–]\s*.+', text):
            if prev_type == ParagraphType.FORMULA:
                meta['missing_where'] = True
            return ParagraphType.FORMULA_EXPLANATION, meta

    # 5. Подпись таблицы ("Таблица 1 – ...")
    m_tab = RE_TABLE_CAPTION.match(text)
    if m_tab:
        raw_prefix = m_tab.group(1)
        for lat, cyr in LATIN_TO_CYRILLIC_LOOKALIKES.items():
            raw_prefix = re.sub(rf'\bТаблица\s+{lat}\.', f'Таблица {cyr}.', raw_prefix, flags=re.IGNORECASE)
        meta['prefix'] = raw_prefix
        meta['title'] = m_tab.group(3) or ""
        return ParagraphType.TABLE_CAPTION, meta

    # 6b. Лист-разделитель «ПРИЛОЖЕНИЯ» (п. 7.10.8 СТО)
    if current_zone in (DocumentZone.BODY, DocumentZone.REFERENCES, DocumentZone.APPENDIX):
        if RE_APPENDIX_SEPARATOR.match(text):
            meta['is_appendix_separator'] = True
            return ParagraphType.APPENDIX_SEPARATOR, meta

    # 7. Приложения ("ПРИЛОЖЕНИЕ А")
    from .validation_helpers import read_visible_text
    m_app = RE_APPENDIX.match(read_visible_text(p).strip())
    if m_app:
        raw_letter = m_app.group(2).upper()
        letter = LATIN_TO_CYRILLIC_LOOKALIKES.get(raw_letter, raw_letter)
        meta['letter'] = letter
        meta['is_valid_letter'] = letter in VALID_APPENDIX_LETTERS
        meta['status'] = (m_app.group(3) or "").strip()
        meta['title'] = (m_app.group(4) or "").strip()
        return ParagraphType.APPENDIX_HEADING, meta

    # Статус приложения на отдельной строке: "(обязательное)", "(рекомендуемое)"
    if current_zone == DocumentZone.APPENDIX and expect_appendix_status and RE_APPENDIX_STATUS.match(text):
        meta['status'] = text.strip()
        return ParagraphType.APPENDIX_HEADING, meta

    # Заголовок приложения на отдельной строке строго после "ПРИЛОЖЕНИЕ Х" / статуса
    if current_zone == DocumentZone.APPENDIX and expect_appendix_title:
        # Если это строка без номеров подраздела и не таблица/рисунок/код
        if len(text) < 150 and not re.match(r'^[А-ЯA-Z]\.\d+', text) and not RE_TABLE_CAPTION.match(text) and not RE_FIGURE_CAPTION.match(text):
            meta['is_appendix_title'] = True
            meta['title'] = text
            return ParagraphType.APPENDIX_HEADING, meta

    # Подразделы внутри приложений (п. 7.10.5: А.1, Б.1.1)
    if current_zone == DocumentZone.APPENDIX:
        m_app_h2 = RE_APPENDIX_HEADING_2.match(text)
        if m_app_h2:
            raw_title = m_app_h2.group(3).strip().rstrip('.')
            if raw_title.isupper():
                raw_title = sentence_case_title(raw_title)
            app_let = LATIN_TO_CYRILLIC_LOOKALIKES.get(m_app_h2.group(1).upper(), m_app_h2.group(1).upper())
            meta['number'] = f"{app_let}.{m_app_h2.group(2)}"
            meta['clean_title'] = f"{meta['number']} {raw_title}"
            return ParagraphType.HEADING_2, meta

        m_app_h3 = RE_APPENDIX_HEADING_3.match(text)
        if m_app_h3:
            raw_title = m_app_h3.group(4).strip().rstrip('.')
            if raw_title.isupper():
                raw_title = sentence_case_title(raw_title)
            app_let = LATIN_TO_CYRILLIC_LOOKALIKES.get(m_app_h3.group(1).upper(), m_app_h3.group(1).upper())
            meta['number'] = f"{app_let}.{m_app_h3.group(2)}.{m_app_h3.group(3)}"
            meta['clean_title'] = f"{meta['number']} {raw_title}"
            return ParagraphType.HEADING_3, meta

        m_app_h4 = RE_APPENDIX_HEADING_4.match(text)
        if m_app_h4:
            raw_title = m_app_h4.group(5).strip().rstrip('.')
            if raw_title.isupper():
                raw_title = sentence_case_title(raw_title)
            app_let = LATIN_TO_CYRILLIC_LOOKALIKES.get(m_app_h4.group(1).upper(), m_app_h4.group(1).upper())
            meta['number'] = '.'.join((app_let, *m_app_h4.groups()[1:4]))
            meta['clean_title'] = f"{meta['number']} {raw_title}"
            return ParagraphType.HEADING_4, meta

    # 8. Структурные заголовки (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, СПИСОК...)
    st_title = structural_title(p, work_type=work_type, in_title_assignment=(current_zone == DocumentZone.TITLE_ASSIGNMENT))
    if st_title:
        meta['title'] = st_title
        return ParagraphType.STRUCTURAL_HEADING, meta

    # 9. Заголовки разделов / глав (СТРОГО ТОЛЬКО В ZONE_BODY)
    # Зона TOC_ABBR исключена, чтобы строки оглавления не превращались в главы!
    if current_zone == DocumentZone.BODY:
        is_word_list = bool(safe_xpath(p, './/w:numPr')) or 'list' in (p.style.name or '').lower() or 'список' in (p.style.name or '').lower()
        outline = get_heading_outline_level(p)
        is_heading_style = ('heading' in (p.style.name or '').lower() or 'заголовок' in (p.style.name or '').lower()
                            or (outline is not None and 0 <= outline <= 3))
        is_all_bold_or_caps = text.isupper() or (p.runs and all(r.bold for r in p.runs if r.text.strip()))

        if is_heading_style:
            text = ' '.join(text.split())  # ручные переносы не меняют уровень заголовка
        # Исключаем строки списков, заканчивающиеся на ';' или ':'
        if not text.endswith((';', ':')):
            m_h1 = RE_HEADING_1.match(text)
            if m_h1:
                num = m_h1.group(1)
                title_body = m_h1.group(2).strip()
                has_explicit_prefix = bool(re.match(r'^(?:Глава|Раздел)\b', text, re.IGNORECASE))

                # ЗАЩИТА ОТ ЛОЖНЫХ СПИСКОВ:
                # Если нет слова "Глава/Раздел" и стиль абзаца не Heading:
                # если это нумерованный список Word или строка заканчивается точкой (и не набрана жирным/капсом)
                # это пункт списка (например: "1. Установка пакетов."), а НЕ Глава!
                if not has_explicit_prefix and not is_heading_style:
                    if is_word_list or (text.endswith('.') and not is_all_bold_or_caps):
                        return ParagraphType.NORMAL_TEXT, meta

                has_multiple_sentences = len(re.findall(r'[.!?]\s+[А-ЯЁA-Z]', title_body)) > 0
                if has_explicit_prefix or is_heading_style or not has_multiple_sentences:
                    raw_title = title_body.rstrip('.')
                    meta['number'] = str(num)
                    meta['clean_title'] = f"{num} {raw_title}"
                    return ParagraphType.HEADING_1, meta

            m_h2 = RE_HEADING_2.match(text)
            if m_h2:
                if not is_heading_style and is_word_list:
                    return ParagraphType.NORMAL_TEXT, meta
                raw_title = m_h2.group(3).strip().rstrip('.')
                # СТО п. 6.1: для подразделов - строчные, начиная с прописной
                if raw_title.isupper():
                    raw_title = sentence_case_title(raw_title)
                meta['number'] = f"{m_h2.group(1)}.{m_h2.group(2)}"
                meta['clean_title'] = f"{meta['number']} {raw_title}"
                return ParagraphType.HEADING_2, meta

            m_h3 = RE_HEADING_3.match(text)
            if m_h3:
                if not is_heading_style and is_word_list:
                    return ParagraphType.NORMAL_TEXT, meta
                raw_title = m_h3.group(4).strip().rstrip('.')
                if raw_title.isupper():
                    raw_title = sentence_case_title(raw_title)
                meta['number'] = f"{m_h3.group(1)}.{m_h3.group(2)}.{m_h3.group(3)}"
                meta['clean_title'] = f"{meta['number']} {raw_title}"
                return ParagraphType.HEADING_3, meta

            m_h4 = RE_HEADING_4.match(text)
            if m_h4:
                if not is_heading_style and is_word_list:
                    return ParagraphType.NORMAL_TEXT, meta
                raw_title = m_h4.group(5).strip().rstrip('.')
                if raw_title.isupper():
                    raw_title = sentence_case_title(raw_title)
                meta['number'] = f"{m_h4.group(1)}.{m_h4.group(2)}.{m_h4.group(3)}.{m_h4.group(4)}"
                meta['clean_title'] = f"{meta['number']} {raw_title}"
                return ParagraphType.HEADING_4, meta

    return ParagraphType.NORMAL_TEXT, meta


def detect_work_type_from_title(doc):
    """
    Тип лабораторной/практической работы определяется по строке названия документа на титуле,
    включая «Лабораторная работа № 1» перед мягким переносом. Слова «практической части» в бланке задания
    курсовой работы тип не меняют.
    """
    for p in doc.paragraphs[:20]:
        t = p.text.strip().splitlines()[0] if p.text.strip() else ''
        title_case = bool(re.match(r'^(?:ЛАБОРАТОРНАЯ|ПРАКТИЧЕСКАЯ)\s+РАБОТА\b', t, re.I))
        if t and (t.isupper() or t.startswith('ОТЧЕТ') or t.startswith('Отчет') or title_case) and len(t) < 90:
            t_upper = t.upper()
            if 'ЛАБОРАТОРН' in t_upper:
                return 'lab'
            if 'ПРАКТИЧЕСК' in t_upper and 'РАБОТ' in t_upper:
                return 'prac'
    return None


def analyze_document_zones(doc, work_type: str = None) -> List[Tuple[object, DocumentZone, ParagraphType, dict]]:
    """
    Разделяет весь документ на зоны и классифицирует каждый абзац с учетом контекста предыдущего.
    """
    if work_type is None:
        work_type = detect_work_type_from_title(doc)
    try:
        from .xml_helpers import expand_word_auto_numbered_headings
    except ImportError:
        debug_exception()
        from sto.xml_helpers import expand_word_auto_numbered_headings
    expand_word_auto_numbered_headings(doc)
    classified_paragraphs = []
    from .title_layout import frontmatter_end_index
    body_start = frontmatter_end_index(doc)
    block_indices = {node: index for index, node in enumerate(doc._body._element)}
    current_zone = DocumentZone.BODY if body_start == 0 else DocumentZone.TITLE_ASSIGNMENT
    current_appendix_letter = None
    prev_type = None
    expect_appendix_status = False
    expect_appendix_title = False

    for p in doc.paragraphs:
        text = p.text.strip()
        if (current_zone == DocumentZone.TITLE_ASSIGNMENT and body_start is not None
                and block_indices[p._p] >= body_start):
            current_zone = DocumentZone.BODY

        # Логика перехода между зонами
        in_title_assignment = (current_zone == DocumentZone.TITLE_ASSIGNMENT)
        st = structural_title(p, work_type=work_type, in_title_assignment=in_title_assignment)
        if st:
            if any(k in st for k in ['АННОТАЦИЯ', 'ABSTRACT', 'СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ', 'ПЕРЕЧЕНЬ СОКРАЩЕНИЙ', 'ПЕРЕЧЕНЬ УСЛОВНЫХ', 'НОРМАТИВНЫЕ ССЫЛКИ', 'ОПРЕДЕЛЕНИЯ']):
                current_zone = DocumentZone.TOC_ABBR
            elif any(k in st for k in ['СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ', 'СПИСОК ЛИТЕРАТУРЫ', 'БИБЛИОГРАФИЧЕСКИЙ СПИСОК']):
                current_zone = DocumentZone.REFERENCES
            elif any(k in st for k in ['ВВЕДЕНИЕ', 'ЗАКЛЮЧЕНИЕ', 'ВЫВОДЫ', 'ВЫВОД']) or (work_type in ('lab', 'prac') and st in LAB_HEADINGS_NAMES):
                current_zone = DocumentZone.BODY
        else:
            # Переход в зону APPENDIX разрешен из BODY, REFERENCES и APPENDIX (для перехода к Б, В, Г...)!
            # На титульном листе и в оглавлении надписи вроде "Приложение Л" - это отметки формы бланка по СТО, а не приложения работы!
            if current_zone in (DocumentZone.BODY, DocumentZone.REFERENCES, DocumentZone.APPENDIX):
                if RE_APPENDIX_SEPARATOR.match(text):
                    current_zone = DocumentZone.APPENDIX
                else:
                    m_app_check = RE_APPENDIX.match(text)
                    if m_app_check:
                        current_zone = DocumentZone.APPENDIX
                        raw_l = m_app_check.group(2).upper()
                        current_appendix_letter = LATIN_TO_CYRILLIC_LOOKALIKES.get(raw_l, raw_l)
                        has_status = bool(m_app_check.group(3))
                        has_title = bool(m_app_check.group(4))
                        expect_appendix_status = not has_status
                        expect_appendix_title = not has_title
            elif current_zone in (DocumentZone.TITLE_ASSIGNMENT, DocumentZone.TOC_ABBR):
                # Переход из TITLE_ASSIGNMENT или TOC_ABBR в BODY при обнаружении заголовка 1-го уровня
                # Исключаем строки оглавления с многоточием и номерами страниц
                is_toc_line = (
                    bool(re.search(r'[\.·•…]{3,}\s*\d+\s*$', text)) or
                    bool(re.search(r'\t\d+\s*$', text)) or
                    'toc' in (p.style.name or '').lower() or
                    'оглавлен' in (p.style.name or '').lower() or
                    bool(safe_xpath(p, './/w:instrText[contains(., "TOC")]'))
                )
                if not is_toc_line and RE_HEADING_1.match(text) and not re.search(r'\b20\d{2}\b', text):
                    is_h_style = 'heading' in (p.style.name or '').lower() or 'заголовок' in (p.style.name or '').lower()
                    has_prefix = bool(re.match(r'^(?:Глава|Раздел)\b', text, re.IGNORECASE))
                    if is_h_style or has_prefix or text.isupper():
                        current_zone = DocumentZone.BODY

        p_type, meta = classify_paragraph(
            p, current_zone, prev_type=prev_type,
            expect_appendix_status=expect_appendix_status,
            expect_appendix_title=expect_appendix_title,
            work_type=work_type
        )
        if current_zone == DocumentZone.APPENDIX:
            meta['in_appendix'] = True
            if current_appendix_letter:
                meta['appendix_letter'] = current_appendix_letter

            if p_type == ParagraphType.APPENDIX_HEADING:
                if meta.get('status'):
                    expect_appendix_status = False
                if meta.get('title') or meta.get('is_appendix_title'):
                    expect_appendix_status = False
                    expect_appendix_title = False
            elif p_type not in (ParagraphType.EMPTY, ParagraphType.APPENDIX_SEPARATOR):
                # Встретили обычный текст / формулу / таблицу в приложении - сбрасываем ожидание заголовков
                expect_appendix_status = False
                expect_appendix_title = False

        if p_type != ParagraphType.EMPTY:
            prev_type = p_type

        debug(f'Абзац {len(classified_paragraphs) + 1}: зона={current_zone.value}, '
              f'type={p_type.value}, текст={text[:50]!r}')
        classified_paragraphs.append((p, current_zone, p_type, meta))

    return classified_paragraphs

classify_document = analyze_document_zones
