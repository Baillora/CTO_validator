"""
Модуль классификации зон документа и типов абзацев по СТО 7.5.04–2019.
Реализует разделение на 5 зон с защитой от ложных срабатываний:
- ZONE_TITLE: титульный лист и задание (защита от порчи, даты не ломают зону)
- ZONE_TOC_ABBR: содержание и перечень сокращений (исключены ложные заголовки)
- ZONE_BODY: основной текст, формулы, листинги, таблицы, рисунки
- ZONE_REFERENCES: список литературы (защита ссылок и ISBN)
- ZONE_APPENDIX: приложения (поддержка подразделов А.1, Б.1.1 по п. 7.10.5)
"""
import re
from enum import Enum
from typing import List, Tuple

try:
    from .config import (
        RE_STRUCTURAL_HEADINGS,
        RE_HEADING_1,
        RE_HEADING_2,
        RE_HEADING_3,
        RE_APPENDIX_HEADING_2,
        RE_APPENDIX_HEADING_3,
        RE_TABLE_CAPTION,
        RE_FIGURE_CAPTION,
        RE_APPENDIX,
        VALID_APPENDIX_LETTERS,
        CODE_FONTS
    )
    from .xml_helpers import has_drawing, has_omath, safe_xpath
except ImportError:
    from sto.config import (
        RE_STRUCTURAL_HEADINGS,
        RE_HEADING_1,
        RE_HEADING_2,
        RE_HEADING_3,
        RE_APPENDIX_HEADING_2,
        RE_APPENDIX_HEADING_3,
        RE_TABLE_CAPTION,
        RE_FIGURE_CAPTION,
        RE_APPENDIX,
        VALID_APPENDIX_LETTERS,
        CODE_FONTS
    )
    from sto.xml_helpers import has_drawing, has_omath, safe_xpath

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
    APPENDIX_HEADING = "APPENDIX_HEADING"
    NORMAL_TEXT = "NORMAL_TEXT"


def is_code_block(paragraph) -> bool:
    """
    Определяет, является ли абзац частью листинга кода / консольного вывода.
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
    return False


def classify_paragraph(p, current_zone: DocumentZone, prev_type: ParagraphType = None) -> Tuple[ParagraphType, dict]:
    """
    Классифицирует абзац и собирает метаданные с надежной фильтрацией пунктов списков
    и поддержкой многострочных пояснений к формулам (п. 7.5.5).
    """
    text = p.text.strip()
    meta = {}

    if not text and not has_drawing(p) and not has_omath(p):
        return ParagraphType.EMPTY, meta

    # 1. Листинги кода защищаются первыми
    if is_code_block(p):
        return ParagraphType.CODE_BLOCK, meta

    # 2. Если в одном абзаце есть и рисунок, и подпись к нему (Shift+Enter)
    if has_drawing(p) and text:
        m_fig = RE_FIGURE_CAPTION.search(text)
        if m_fig:
            meta['number'] = m_fig.group(2)
            meta['title'] = m_fig.group(3)
            return ParagraphType.DRAWING_WITH_CAPTION, meta

    # 3. Формулы
    if has_omath(p):
        return ParagraphType.FORMULA, meta

    if re.search(r'\(\s*(?:\d+(?:\.\d+)?|[А-Я]\.\d+)\s*\)$', text) and len(text) < 100:
        return ParagraphType.FORMULA, meta

    # 4. Пояснение к формуле (СТО п. 7.5.5: со слова 'где', а также последующие строки вида "n – плотность;")
    if re.match(r'^где\b', text, re.IGNORECASE):
        return ParagraphType.FORMULA_EXPLANATION, meta

    if prev_type == ParagraphType.FORMULA_EXPLANATION:
        # Если предыдущий абзац был пояснением к формуле, и текущая строка имеет вид "символ – описание;"
        if re.match(r'^[a-zA-Zа-яёА-ЯЁ0-9_]{1,10}\s*[-—–]\s*.+', text):
            return ParagraphType.FORMULA_EXPLANATION, meta

    # 5. Подпись таблицы ("Таблица 1 – ...")
    m_tab = RE_TABLE_CAPTION.match(text)
    if m_tab:
        raw_prefix = m_tab.group(1)
        for lat, cyr in LATIN_TO_CYRILLIC_LOOKALIKES.items():
            raw_prefix = re.sub(rf'\bТаблица\s+{lat}\.', f'Таблица {cyr}.', raw_prefix, flags=re.IGNORECASE)
        meta['prefix'] = raw_prefix
        meta['title'] = m_tab.group(3)
        return ParagraphType.TABLE_CAPTION, meta

    # 6. Подпись рисунка ("Рисунок 1 – ...")
    m_fig = RE_FIGURE_CAPTION.match(text)
    if m_fig:
        raw_num = m_fig.group(2)
        for lat, cyr in LATIN_TO_CYRILLIC_LOOKALIKES.items():
            if raw_num.upper().startswith(f"{lat}."):
                raw_num = f"{cyr}.{raw_num[2:]}"
        meta['number'] = raw_num
        meta['title'] = m_fig.group(3)
        return ParagraphType.FIGURE_CAPTION, meta

    # 7. Приложения ("ПРИЛОЖЕНИЕ А")
    m_app = RE_APPENDIX.match(text)
    if m_app:
        raw_letter = m_app.group(2).upper()
        letter = LATIN_TO_CYRILLIC_LOOKALIKES.get(raw_letter, raw_letter)
        meta['letter'] = letter
        meta['is_valid_letter'] = letter in VALID_APPENDIX_LETTERS
        meta['title'] = m_app.group(3) or m_app.group(4) or m_app.group(5) or ""
        return ParagraphType.APPENDIX_HEADING, meta

    # Подразделы внутри приложений (п. 7.10.5: А.1, Б.1.1)
    if current_zone == DocumentZone.APPENDIX:
        m_app_h2 = RE_APPENDIX_HEADING_2.match(text)
        if m_app_h2:
            raw_title = m_app_h2.group(3).strip().rstrip('.')
            if raw_title.isupper():
                raw_title = raw_title.capitalize()
            app_let = LATIN_TO_CYRILLIC_LOOKALIKES.get(m_app_h2.group(1).upper(), m_app_h2.group(1).upper())
            meta['number'] = f"{app_let}.{m_app_h2.group(2)}"
            meta['clean_title'] = f"{meta['number']} {raw_title}"
            return ParagraphType.HEADING_2, meta

        m_app_h3 = RE_APPENDIX_HEADING_3.match(text)
        if m_app_h3:
            raw_title = m_app_h3.group(4).strip().rstrip('.')
            if raw_title.isupper():
                raw_title = raw_title.capitalize()
            app_let = LATIN_TO_CYRILLIC_LOOKALIKES.get(m_app_h3.group(1).upper(), m_app_h3.group(1).upper())
            meta['number'] = f"{app_let}.{m_app_h3.group(2)}.{m_app_h3.group(3)}"
            meta['clean_title'] = f"{meta['number']} {raw_title}"
            return ParagraphType.HEADING_3, meta

    # 8. Структурные заголовки (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, СПИСОК...)
    m_struct = RE_STRUCTURAL_HEADINGS.match(text)
    if m_struct and len(text.splitlines()[0]) < 80:
        meta['title'] = m_struct.group(1).upper()
        return ParagraphType.STRUCTURAL_HEADING, meta

    # 9. Заголовки разделов / глав (СТРОГО ТОЛЬКО В ZONE_BODY)
    # Зона TOC_ABBR исключена, чтобы строки оглавления не превращались в главы!
    if current_zone == DocumentZone.BODY:
        is_word_list = bool(safe_xpath(p, './/w:numPr'))
        is_heading_style = 'heading' in (p.style.name or '').lower() or 'заголовок' in (p.style.name or '').lower()
        is_all_bold_or_caps = text.isupper() or (p.runs and all(r.bold for r in p.runs if r.text.strip()))

        # Исключаем строки списков, заканчивающиеся на ';' или ':'
        if not text.endswith((';', ':')):
            m_h1 = RE_HEADING_1.match(text)
            if m_h1:
                num = int(m_h1.group(1))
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
                if num <= 15 and len(text) < 120 and (has_explicit_prefix or not has_multiple_sentences):
                    raw_title = title_body.rstrip('.')
                    meta['number'] = str(num)
                    meta['clean_title'] = f"{num} {raw_title}".upper()
                    return ParagraphType.HEADING_1, meta

            m_h2 = RE_HEADING_2.match(text)
            if m_h2 and len(text) < 120:
                if not is_heading_style and is_word_list:
                    return ParagraphType.NORMAL_TEXT, meta
                raw_title = m_h2.group(3).strip().rstrip('.')
                # СТО п. 6.1: для подразделов - строчные, начиная с прописной
                if raw_title.isupper():
                    raw_title = raw_title.capitalize()
                meta['number'] = f"{m_h2.group(1)}.{m_h2.group(2)}"
                meta['clean_title'] = f"{meta['number']} {raw_title}"
                return ParagraphType.HEADING_2, meta

            m_h3 = RE_HEADING_3.match(text)
            if m_h3 and len(text) < 120:
                if not is_heading_style and is_word_list:
                    return ParagraphType.NORMAL_TEXT, meta
                raw_title = m_h3.group(4).strip().rstrip('.')
                if raw_title.isupper():
                    raw_title = raw_title.capitalize()
                meta['number'] = f"{m_h3.group(1)}.{m_h3.group(2)}.{m_h3.group(3)}"
                meta['clean_title'] = f"{meta['number']} {raw_title}"
                return ParagraphType.HEADING_3, meta

    return ParagraphType.NORMAL_TEXT, meta


def analyze_document_zones(doc) -> List[Tuple[object, DocumentZone, ParagraphType, dict]]:
    """
    Разделяет весь документ на зоны и классифицирует каждый абзац с учетом контекста предыдущего.
    """
    classified_paragraphs = []
    current_zone = DocumentZone.TITLE_ASSIGNMENT
    current_appendix_letter = None
    prev_type = None

    for p in doc.paragraphs:
        text = p.text.strip()

        # Логика перехода между зонами
        if RE_STRUCTURAL_HEADINGS.match(text):
            heading_upper = text.upper()
            if any(k in heading_upper for k in ['АННОТАЦИЯ', 'ABSTRACT', 'СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ', 'ПЕРЕЧЕНЬ СОКРАЩЕНИЙ']):
                current_zone = DocumentZone.TOC_ABBR
            elif any(k in heading_upper for k in ['ВВЕДЕНИЕ']):
                current_zone = DocumentZone.BODY
            elif any(k in heading_upper for k in ['СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ', 'СПИСОК ЛИТЕРАТУРЫ']):
                current_zone = DocumentZone.REFERENCES
            elif any(k in heading_upper for k in ['ЗАКЛЮЧЕНИЕ']):
                current_zone = DocumentZone.BODY
        else:
            m_app_check = RE_APPENDIX.match(text)
            if m_app_check:
                current_zone = DocumentZone.APPENDIX
                raw_l = m_app_check.group(2).upper()
                current_appendix_letter = LATIN_TO_CYRILLIC_LOOKALIKES.get(raw_l, raw_l)
            elif current_zone == DocumentZone.TITLE_ASSIGNMENT:
                # Переключаемся в BODY по заголовку 1 только если есть слово "Глава/Раздел",
                # либо стиль Heading, и это НЕ дата вида "15 мая 2026 г." или "15 октября 2026 г."
                if RE_HEADING_1.match(text) and not re.search(r'\b20\d{2}\b', text):
                    is_h_style = 'heading' in (p.style.name or '').lower() or 'заголовок' in (p.style.name or '').lower()
                    has_prefix = bool(re.match(r'^(?:Глава|Раздел)\b', text, re.IGNORECASE))
                    if is_h_style or has_prefix or text.isupper():
                        current_zone = DocumentZone.BODY

        p_type, meta = classify_paragraph(p, current_zone, prev_type=prev_type)
        if current_zone == DocumentZone.APPENDIX:
            meta['in_appendix'] = True
            if current_appendix_letter:
                meta['appendix_letter'] = current_appendix_letter

        if p_type != ParagraphType.EMPTY:
            prev_type = p_type

        classified_paragraphs.append((p, current_zone, p_type, meta))

    return classified_paragraphs

classify_document = analyze_document_zones
