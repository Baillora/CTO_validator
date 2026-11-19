"""
Генератор библиографических записей и списков литературы по стандарту СТО 7.5.04–2019
(СибГУ им. М.Ф. Решетнева, раздел 7.9, Приложение Т, ГОСТ Р 7.0.100–2018 / ГОСТ Р 7.0.5–2008).
"""

from sto.colors import debug_exception
from .validation_helpers import alphabetical_key
import os
import re
import json
from enum import Enum
from typing import List, Dict, Any, Optional, Tuple
from docx import Document
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

from sto.config import (
    PRIMARY_FONT,
    FALLBACK_FONT,
    FONT_SIZE_MAIN,
    LINE_SPACING,
    FIRST_LINE_INDENT_MM,
    MARGIN_LEFT_MM,
    MARGIN_RIGHT_MM,
    MARGIN_TOP_MM,
    MARGIN_BOTTOM_MM,
    SPACING_HEADING_1_BEFORE,
    SPACING_HEADING_1_AFTER,
)

try:
    from .colors import enable_ansi_support, red, green, yellow, cyan, bold
except ImportError:
    debug_exception()
    from sto.colors import enable_ansi_support, red, green, yellow, cyan, bold



class SourceCategory(str, Enum):
    """Категории источников по СТО 7.5.04–2019 (п. 7.9.3, 7.9.4)."""
    OFFICIAL = "official"          # Законы, указы, постановления
    STANDARDS = "standards"        # ГОСТы, СТО, нормативно-техническая документация
    LITERATURE = "literature"      # Книги, монографии, статьи на русском языке
    WEB = "web"                    # Электронные ресурсы и веб-сайты
    FOREIGN = "foreign"            # Иностранные источники на латинице


def clean_spaces(text: str) -> str:
    """Очищает строку от дублирующихся пробелов и нормализует пробелы у знаков препинания."""
    if not text:
        return ""
    text = re.sub(r'\s+', ' ', str(text).strip())
    # Двоеточие и точка с запятой могут быть предписанными разделителями
    # библиографических областей; их авторские пробелы сохраняем.
    text = re.sub(r'\s+([,.?!])', r'\1', text)
    return text.strip()


def join_bib_parts(parts: List[str]) -> str:
    """
    Объединяет области библиографического описания разделителем '. – ' по СТО 7.5.04–2019.
    Гарантирует отсутствие дублирующихся точек ('..') перед знаком тире.
    """
    cleaned_parts = []
    for p in parts:
        s = clean_spaces(p)
        if not s:
            continue
        if not s.endswith('.'):
            s += "."
        cleaned_parts.append(s)
    return " – ".join(cleaned_parts)


def _extent(pages, unit="с."):
    """Сохраняет составную пагинацию, включая римские и ненумерованные страницы."""
    value = clean_spaces(pages)
    if not value:
        return ""
    if re.search(r'\b(?:с|c|p|pp)\.', value, re.I):
        return value
    return f"{value.rstrip('.')} {unit}"


def parse_author(author_raw: str) -> Dict[str, str]:
    """
    Разбирает строку автора на фамилию и инициалы.
    Примеры:
      'Кузьменкова Ю. Б.' -> {'surname': 'Кузьменкова', 'initials': 'Ю. Б.'}
      'Иванов, И. И.'     -> {'surname': 'Иванов', 'initials': 'И. И.'}
      'И. И. Иванов'      -> {'surname': 'Иванов', 'initials': 'И. И.'}
      'Smith J.'          -> {'surname': 'Smith', 'initials': 'J.'}
    """
    raw = clean_spaces(author_raw)
    if not raw:
        return {'surname': '', 'initials': ''}

    # Формат 'Фамилия, И. О.'
    if ',' in raw:
        parts = [p.strip() for p in raw.split(',', 1)]
        surname = parts[0]
        initials_raw = parts[1]
        names = re.findall(r'[A-Za-zА-Яа-яЁё]+', initials_raw)
        formatted_inits = ' '.join(f"{name[0]}." for name in names)
        return {'surname': surname, 'initials': formatted_inits}

    words = raw.split()
    if len(words) == 1:
        return {'surname': words[0], 'initials': ''}

    # Проверяем, идут ли инициалы в начале: 'И. О. Иванов'
    first_match = re.match(r'^([A-Za-zА-Яа-яЁё]\.?)\s*([A-Za-zА-Яа-яЁё]\.?)?\s+(.+)$', raw)
    if first_match:
        inits_parts = [first_match.group(1)]
        if first_match.group(2):
            inits_parts.append(first_match.group(2))
        surname = first_match.group(3).strip()
        formatted_inits = ' '.join(f"{ch.rstrip('.')}." for ch in inits_parts if ch.strip('.'))
        return {'surname': surname, 'initials': formatted_inits}

    # По умолчанию: 'Иванов И. О.' или 'Иванов Иван Иванович'
    surname = words[0]
    rest = words[1:]
    inits = []
    for w in rest:
        w_clean = w.rstrip('.')
        if len(w_clean) == 1:
            inits.append(f"{w_clean}.")
        elif len(w_clean) > 1 and w.endswith('.'):
            # Случай слитно написанных инициалов 'И.И.'
            sub = re.findall(r'[A-Za-zА-Яа-яЁё]', w)
            for ch in sub:
                inits.append(f"{ch}.")
        else:
            inits.append(f"{w_clean[0].upper()}.")

    formatted_inits = ' '.join(inits[:2])
    return {'surname': surname, 'initials': formatted_inits}


def format_authors_block(authors: List[str]) -> Tuple[str, str]:
    """
    Формирует заголовок автора и блок сведений об ответственности по СТО (Листы 89–90).
    Правила:
      - 1 автор: Заголовок 'Фамилия, И. О.', за косой чертой '/ И. О. Фамилия'
      - 2 автора: Заголовок 'Фамилия1, И. О.', за косой чертой '/ И. О. Фамилия1, И. О. Фамилия2'
      - 3 автора: Заголовок 'Фамилия1, И. О.', за косой чертой '/ И. О. Фамилия1, И. О. Фамилия2, И. О. Фамилия3'
      - 4 автора: Без заголовка (под заглавием), за косой чертой все 4 автора '/ И. О. Фамилия1, И. О. Фамилия2, И. О. Фамилия3, И. О. Фамилия4'
      - 5 и более: Без заголовка, за косой чертой первые три и '[и др.]'
    Возвращает: (author_heading, responsibility_block)
    """
    if not authors:
        return "", ""

    parsed = [parse_author(a) for a in authors if clean_spaces(a)]
    if not parsed:
        return "", ""

    n = len(parsed)

    def resp_name(p):
        return f"{p['initials']} {p['surname']}".strip() if p['initials'] else p['surname']

    def head_name(p):
        return f"{p['surname']}, {p['initials']}".strip(' ,') if p['initials'] else p['surname']

    if n == 1:
        heading = head_name(parsed[0])
        resp = f"/ {resp_name(parsed[0])}"
        return heading, resp

    if n in (2, 3):
        heading = head_name(parsed[0])
        names = ", ".join(resp_name(p) for p in parsed)
        resp = f"/ {names}"
        return heading, resp

    if n == 4:
        # Под заглавием, все 4 автора за косой чертой
        names = ", ".join(resp_name(p) for p in parsed)
        return "", f"/ {names}"

    # 5 и более авторов: первые три и [и др.]
    first_three = ", ".join(resp_name(p) for p in parsed[:3])
    return "", f"/ {first_three} [и др.]"


def normalize_city(city: str) -> str:
    """Нормализует общепринятые наименования городов по СТО."""
    c = clean_spaces(city)
    if not c:
        return ""
    c_lower = c.lower().rstrip('.')
    if c_lower in ('м', 'москва'):
        return "Москва"
    if c_lower in ('спб', 'санкт-петербург', 'с.-петербург', 'питер'):
        return "Санкт-Петербург"
    if c_lower in ('нск', 'новосибирск'):
        return "Новосибирск"
    if c_lower in ('крск', 'красноярск'):
        return "Красноярск"
    return c


def _publication_block(city, publisher, year):
    result = normalize_city(city)
    if publisher:
        result = (result + ' : ' if result else '') + clean_spaces(publisher)
    if year:
        result = (result + ', ' if result else '') + clean_spaces(year)
    return result


# ==============================================================================
# ФУНКЦИИ ФОРМАТИРОВАНИЯ ОТДЕЛЬНЫХ ТИПОВ ИСТОЧНИКОВ ПО ПРИЛОЖЕНИЮ Т СТО
# ==============================================================================

def format_book(
    title: str,
    authors: Optional[List[str]] = None,
    subtitle: str = "",
    edition: str = "",
    city: str = "Москва",
    publisher: str = "",
    year: str = "",
    pages: str = "",
    is_electronic: bool = False,
    ebs_name: str = "",
    url: str = "",
    access_date: str = "",
) -> str:
    """
    Форматирует библиографическую запись книги/монографии/пособия (Листы 76, 89–90).
    Пример:
      Кузьменкова, Ю. Б. Английский язык для технических направлений (a1) : учебное пособие
      для вузов / Ю. Б. Кузьменкова. – Москва : Юрайт, 2019. – 207 с. – Текст : электронный
      // ЭБС Юрайт : [сайт]. – URL: https://... (дата обращения: 26.09.2019).
    """
    heading, resp = format_authors_block(authors or [])
    title_clean = clean_spaces(title)

    parts = []
    if heading:
        first_part = f"{heading} {title_clean}"
    else:
        first_part = title_clean

    if subtitle:
        first_part += f" : {clean_spaces(subtitle)}"

    if resp:
        first_part += f" {resp}"

    parts.append(first_part.rstrip('.'))

    if edition:
        parts.append(clean_spaces(edition).rstrip('.'))

    # Выходные данные
    pub_block = _publication_block(city, publisher, year)
    parts.append(pub_block)

    # Количество страниц
    if pages:
        parts.append(_extent(pages))

    # Сведения о носителе
    if is_electronic:
        ebs_part = "Текст : электронный"
        if ebs_name:
            ebs_part += f" // {clean_spaces(ebs_name)} : [сайт]"
        parts.append(ebs_part)
        if url:
            url_part = f"URL: {clean_spaces(url)}"
            if access_date:
                url_part += f" (дата обращения: {clean_spaces(access_date)})"
            parts.append(url_part)
    else:
        parts.append("Текст : непосредственный")

    return join_bib_parts(parts)


def format_journal_article(
    title: str,
    journal: str,
    year: str,
    number: str,
    pages: str,
    authors: Optional[List[str]] = None,
    volume: str = "",
    is_electronic: bool = False,
    url: str = "",
    access_date: str = "",
    doi: str = "",
) -> str:
    """
    Форматирует библиографическую запись статьи из журнала (Лист 87 СТО).
    Пример:
      Влияние психологических свойств личности на графическое воспроизведение зрительной информации /
      С. К. Быструшкин, О. Я. Созонова, Н. Г. Петрова [и др.]. – Текст : непосредственный //
      Сибирский педагогический журнал. – 2017. – № 4. – С. 136–144.
    """
    heading, resp = format_authors_block(authors or [])
    title_clean = clean_spaces(title)

    first_part = f"{heading} {title_clean}".strip() if heading else title_clean
    if resp:
        first_part += f" {resp}"

    carrier = "Текст : электронный" if is_electronic else "Текст : непосредственный"

    out = f"{first_part.rstrip('.')}."
    if doi:
        out += f" – DOI {clean_spaces(doi)}."
    out += f" – {carrier} // {clean_spaces(journal)}."
    if year:
        out += f" – {clean_spaces(year)}."
    if volume:
        out += f" – Т. {clean_spaces(volume)}."
    if number:
        num_clean = clean_spaces(number).lstrip('№').strip()
        out += f" – № {num_clean}."
    if pages:
        p_clean = clean_spaces(pages).replace('-', '–')
        if not p_clean.startswith('С.'):
            p_clean = f"С. {p_clean}"
        out += f" – {p_clean}."

    if is_electronic and url:
        url_part = f" – URL: {clean_spaces(url)}"
        if access_date:
            url_part += f" (дата обращения: {clean_spaces(access_date)})"
        out += url_part + "."

    if not out.endswith('.'):
        out += "."
    return out


def format_collection_article(
    title: str,
    collection: str,
    year: str,
    pages: str,
    authors: Optional[List[str]] = None,
    city: str = "Москва",
    publisher: str = "",
    conf_subtitle: str = "",
    is_electronic: bool = False,
    url: str = "",
    access_date: str = "",
) -> str:
    """
    Форматирует статью/доклад из сборника трудов или материалов конференции (Лист 86 СТО).
    Пример:
      Калинина, Г. П. Развитие научно-методической работы в Книжной палате / Г. П. Калинина,
      В. П. Смирнова. – Текст : непосредственный // Российская книжная палата: славное прошлое
      и надежное будущее : материалы конференции. – Москва : РКП, 2017. – С. 61–78.
    """
    heading, resp = format_authors_block(authors or [])
    title_clean = clean_spaces(title)

    first_part = f"{heading} {title_clean}".strip() if heading else title_clean
    if resp:
        first_part += f" {resp}"

    carrier = "Текст : электронный" if is_electronic else "Текст : непосредственный"
    col_block = clean_spaces(collection)
    if conf_subtitle:
        col_block += f" : {clean_spaces(conf_subtitle)}"

    pub_block = _publication_block(city, publisher, year)

    out = f"{first_part.rstrip('.')}."
    out += f" – {carrier} // {col_block}."
    if pub_block:
        out += f" – {pub_block}."

    if pages:
        p_clean = clean_spaces(pages).replace('-', '–')
        if not p_clean.startswith('С.'):
            p_clean = f"С. {p_clean}"
        out += f" – {p_clean}."

    if is_electronic and url:
        url_part = f" – URL: {clean_spaces(url)}"
        if access_date:
            url_part += f" (дата обращения: {clean_spaces(access_date)})"
        out += url_part + "."

    if not out.endswith('.'):
        out += "."
    return out


def format_law(
    title: str,
    doc_type: str = "Федеральный закон",
    number: str = "",
    approval_date: str = "",
    city: str = "Москва",
    publisher: str = "",
    year: str = "",
    pages: str = "",
    is_electronic: bool = False,
    url: str = "",
    access_date: str = "",
) -> str:
    """
    Форматирует законодательный акт по СТО (Лист 78).
    Пример:
      Российская Федерация. Законы. Об общих принципах организации местного самоуправления
      в Российской Федерации : Федеральный закон № 131-ФЗ : [принят Государственной думой
      16 сентября 2003 года : одобрен Советом Федерации 24 сентября 2003 года]. – Москва :
      Проспект, 2017. – 158 с. – Текст : непосредственный.
    """
    parts = []
    header = "Российская Федерация. Законы."
    main_desc = clean_spaces(title)
    if doc_type:
        main_desc += f" : {clean_spaces(doc_type)}"
    if number:
        num_clean = clean_spaces(number)
        if not num_clean.startswith('№'):
            num_clean = f"№ {num_clean}"
        main_desc += f" {num_clean}"
    if approval_date:
        main_desc += f" : [{clean_spaces(approval_date)}]"

    parts.append(f"{header} {main_desc}")

    if not is_electronic:
        pub_block = _publication_block(city, publisher, year)
        parts.append(pub_block)
        if pages:
            parts.append(_extent(pages))
        parts.append("Текст : непосредственный")
    else:
        parts.append("Текст : электронный")
        if url:
            url_part = f"URL: {clean_spaces(url)}"
            if access_date:
                url_part += f" (дата обращения: {clean_spaces(access_date)})"
            parts.append(url_part)

    return join_bib_parts(parts)


def format_standard(
    code: str,
    title: str,
    city: str = "Москва",
    publisher: str = "Стандартинформ",
    year: str = "",
    pages: str = "",
    is_electronic: bool = False,
    url: str = "",
    access_date: str = "",
) -> str:
    """
    Форматирует стандарт ГОСТ / СТО / ОСТ (Лист 79 СТО).
    Пример:
      ГОСТ Р 57647–2017. Лекарственные средства для медицинского применения. Фармакогеномика.
      Биомаркеры : национальный стандарт Российской Федерации : издание официальное. –
      Москва : Стандартинформ, 2017. – 8 с. – Текст : непосредственный.
    """
    code_clean = clean_spaces(code).replace('-', '–')
    title_clean = clean_spaces(title)

    parts = [f"{code_clean}. {title_clean}"]

    if not is_electronic:
        pub_block = _publication_block(city, publisher, year)
        parts.append(pub_block)
        if pages:
            parts.append(_extent(pages))
        parts.append("Текст : непосредственный")
    else:
        parts.append("Текст : электронный")
        if url:
            url_part = f"URL: {clean_spaces(url)}"
            if access_date:
                url_part += f" (дата обращения: {clean_spaces(access_date)})"
            parts.append(url_part)

    return join_bib_parts(parts)


def format_web_resource(
    title: str,
    url: str,
    access_date: str,
    site_name: str = "",
    author: str = "",
    city: str = "",
    year: str = "",
) -> str:
    """
    Форматирует сайт в сети Интернет или страницу на сайте (Лист 85, 87 СТО).
    Примеры:
      Правительство Российской Федерации : официальный сайт. – Москва. – URL: http://government.ru (дата обращения: 19.02.2018). – Текст : электронный.
      Грязев, А. Пустое занятие / А. Грязев. – Текст : электронный // Газета.ru : сайт. – 2018. – URL: https://... (дата обращения: 09.02.2018).
    """
    title_clean = clean_spaces(title)
    url_clean = clean_spaces(url)
    date_clean = clean_spaces(access_date)

    if author:
        # Статья/публикация на сайте конкретного автора
        heading, resp = format_authors_block([author])
        first_part = f"{heading} {title_clean}".strip() if heading else title_clean
        if resp:
            first_part += f" {resp}"
        site_block = clean_spaces(site_name) or "сайт"
        if not site_block.endswith("сайт"):
            site_block += " : сайт"

        out = f"{first_part.rstrip('.')}. – Текст : электронный // {site_block}."
        if year:
            out += f" – {clean_spaces(year)}."
        out += f" – URL: {url_clean}"
        if date_clean:
            out += f" (дата обращения: {date_clean})"
        out += "."
        return out

    # Официальный сайт или страница без конкретного персонального автора
    parts = []
    main_part = title_clean
    if site_name and site_name not in main_part:
        main_part += f" : {clean_spaces(site_name)}"
    elif not any(term in main_part.lower() for term in ('сайт', 'портал', 'ресурс', 'библиотека')):
        main_part += " : официальный сайт"

    parts.append(main_part)

    if city:
        parts.append(normalize_city(city))
    if year:
        parts.append(clean_spaces(year))

    url_part = f"URL: {url_clean}"
    if date_clean:
        url_part += f" (дата обращения: {date_clean})"
    parts.append(url_part)
    parts.append("Текст : электронный")

    return join_bib_parts(parts)


def format_dissertation(
    title: str,
    author: str,
    specialty_code: str,
    specialty_name: str,
    degree: str = "кандидата технических наук",
    city: str = "Красноярск",
    year: str = "",
    pages: str = "",
    institution: str = "",
    is_abstract: bool = False,
) -> str:
    """
    Форматирует диссертацию или автореферат диссертации (Лист 80 СТО).
    Пример:
      Аврамова, Е. В. Публичная библиотека в системе непрерывного библиотечно-информационного
      образования : специальность 05.25.03 «Библиотековедение, библиографоведение и книговедение» :
      диссертация на соискание ученой степени кандидата педагогических наук / Аврамова Елена
      Викторовна ; СПбГИК. – Санкт-Петербург, 2017. – 361 с. – Текст : непосредственный.
    """
    author_dict = parse_author(author)
    heading = f"{author_dict['surname']}, {author_dict['initials']}".strip(' ,')
    title_clean = clean_spaces(title)
    doc_kind = "автореферат диссертации на соискание ученой степени" if is_abstract else "диссертация на соискание ученой степени"

    spec_part = f"специальность {clean_spaces(specialty_code)} «{clean_spaces(specialty_name)}»"
    desc = f"{heading} {title_clean} : {spec_part} : {doc_kind} {clean_spaces(degree)}"

    full_author = author.strip()
    if institution:
        desc += f" / {full_author} ; {clean_spaces(institution)}"
    else:
        desc += f" / {full_author}"

    parts = [desc]
    city_year = _publication_block(city, '', year)
    parts.append(city_year)

    if pages:
        parts.append(_extent(pages))

    parts.append("Текст : непосредственный")
    return join_bib_parts(parts)


def format_patent(
    number: str,
    title: str,
    mpk: str = "",
    country: str = "Российская Федерация",
    appl_number: str = "",
    appl_date: str = "",
    publ_date: str = "",
    authors: Optional[List[str]] = None,
    pages: str = "",
) -> str:
    """
    Форматирует патентный документ (Лист 79–80 СТО).
    Пример:
      Патент № 2638963 Российская Федерация, МПК C08L 95/00 (2006.01). Концентрированное
      полимербитумное вяжущее для «сухого» ввода и способ его получения : № 2017101011 :
      заявл. 12.01.2017 : опубл. 19.12.2017 / Белкин С. Г., Дьяченко А. У. – 7 с. : ил. –
      Текст : непосредственный.
    """
    num_clean = clean_spaces(number).lstrip('№').strip()
    head = f"Патент № {num_clean} {clean_spaces(country)}"
    if mpk:
        head += f", МПК {clean_spaces(mpk)}"
    head += f". {clean_spaces(title)}"

    sub_parts = []
    if appl_number:
        sub_parts.append(f"№ {clean_spaces(appl_number).lstrip('№').strip()}")
    if appl_date:
        sub_parts.append(f"заявл. {clean_spaces(appl_date)}")
    if publ_date:
        sub_parts.append(f"опубл. {clean_spaces(publ_date)}")

    if sub_parts:
        head += " : " + " : ".join(sub_parts)

    if authors:
        authors_str = ", ".join(
            f"{parse_author(a)['surname']} {parse_author(a)['initials']}".strip()
            for a in authors
        )
        head += f" / {authors_str}"

    parts = [head]
    if pages:
        parts.append(_extent(pages))
    parts.append("Текст : непосредственный")

    return join_bib_parts(parts)


def format_foreign(
    title: str,
    authors: Optional[List[str]] = None,
    city: str = "",
    publisher: str = "",
    year: str = "",
    pages: str = "",
    source_type: str = "book",
    journal: str = "",
    volume: str = "",
    number: str = "",
    url: str = "",
    access_date: str = "",
) -> str:
    """
    Форматирует иностранный источник на латинице (Лист 91 СТО).
    Пример:
      Kuznetsov, Dmitriy F. Multiple Ito and Stratonovich Stochastic Integrals: Approximations,
      Properties, Formulas / D. F. Kuznetsov. – Saint-Petersburg : Polytechnical University
      Publishing House, 2013. – 380 p. – direct text.
    """
    heading, resp = format_authors_block(authors or [])
    title_clean = clean_spaces(title)
    first_part = f"{heading} {title_clean}".strip() if heading else title_clean
    if resp:
        first_part += f" {resp}"

    parts = [first_part.rstrip('.')]

    if source_type == "article" and journal:
        art_desc = f"// {clean_spaces(journal)}"
        if year:
            art_desc += f". – {clean_spaces(year)}"
        if volume:
            art_desc += f". – Vol. {clean_spaces(volume)}"
        if number:
            art_desc += f", no. {clean_spaces(number)}"
        if pages:
            p_clean = clean_spaces(pages).replace('-', '–')
            art_desc += f". – P. {p_clean}"
        parts.append(art_desc)
    else:
        pub_block = _publication_block(city, publisher, year)
        if pub_block:
            parts.append(pub_block)
        if pages:
            parts.append(_extent(pages, "p."))

    if url:
        url_part = f"URL: {clean_spaces(url)}"
        if access_date:
            url_part += f" (accessed: {clean_spaces(access_date)})"
        parts.append(url_part)
        parts.append("text : electronic")
    else:
        parts.append("direct text")

    return join_bib_parts(parts)


# ==============================================================================
# ОПРЕДЕЛЕНИЕ КАТЕГОРИИ И СОРТИРОВКА ПО СТО 7.5.04–2019
# ==============================================================================

def detect_category(entry: str) -> SourceCategory:
    """
    Автоматически определяет категорию библиографической записи по тексту.
    """
    text = entry.strip()

    # Язык автора/заглавия не определяется русским названием ЭБС,
    # местом издания или примечанием о доступе в конце описания.
    language_area = re.split(r'\s+/\s+|\.\s*[–—-]\s+', text, maxsplit=1)[0]
    words = re.findall(r'[A-Za-zА-Яа-яЁё]+', language_area)
    if words and re.match(r'^[A-Za-z]', words[0]):
        # Проверяем, преобладают ли латинские буквы
        latin_count = len(re.findall(r'[A-Za-z]', language_area))
        cyr_count = len(re.findall(r'[А-Яа-яЁё]', language_area))
        if latin_count > cyr_count:
            return SourceCategory.FOREIGN

    # 2. Официальные документы и законы
    educational = re.search(r':\s*(?:учебник|учебн\w*\s+пособие|монография|комментарий)\b', text, re.I)
    official_heading = re.match(r'^(?:Российская Федерация\.\s*Законы\b|Конституция Российской Федерации\b|(?:[А-ЯЁа-яё-]+\s+){0,3}кодекс Российской Федерации\b)', text, re.I)
    official_record = re.search(r'(?:^|:\s*)(?:Федеральный\s+(?:конституционный\s+)?закон|Закон\b[^:;.]*|Указ\b[^:;.]*|Постановление\b[^:;.]*)(?:\s+от\s+\d|\s+№\s*\d)', text, re.I)
    if not educational and (official_heading or official_record):
        return SourceCategory.OFFICIAL

    # 3. Стандарты
    if re.search(r'^(?:ГОСТ|СТО|ОСТ|СанПиН|СНиП|ТУ|РД|СП\s+\d)', text, re.I):
        return SourceCategory.STANDARDS

    # 4. Веб-сайты (без бумажного аналога)
    if re.search(r'Текст\s*:\s*электронный', text, re.I) and ('//' in text or 'URL:' in text) and not re.search(r'\b(?:Журнал|Вестник|Сборник)\b|\b[СсCc]\.\s*\d|\d+\s*[сc]\.', text, re.I):
        return SourceCategory.WEB

    # 5. Литературные источники по умолчанию
    return SourceCategory.LITERATURE


def bibliography_group_key(entry):
    """Обязательные группы 7.9.3 и отдельный иностранный ряд 7.9.4."""
    category = detect_category(entry)
    return (category == SourceCategory.FOREIGN,
            {SourceCategory.OFFICIAL: 0, SourceCategory.WEB: 2}.get(category, 1))


def _publication_year(entry):
    text = re.split(r'\b(?:Перевод\s+изд\.|Пер\.\s+изд\.)', entry, maxsplit=1, flags=re.I)[0]
    text = re.sub(
        r'\([^)]*(?:дата\s+обращения|accessed|access\s+date|date\s+of\s+access)[^)]*\)'
        r'|(?:https?://|www\.)\S+|\b(?:ISBN(?:-1[03])?|ISSN)\s*:?\s*[\dX]+(?:[-– \t]+[\dX]+)*'
        r'|\bDOI\s*:?\s*\S+', ' ', text, flags=re.I)
    # Номера выпусков, томов и страниц могут совпадать по форме с годом.
    text = re.sub(r'(?:\b(?:с|стр|p|pp|т|вып|vol|no|ч)\.|№)\s*\d+(?:\s*[-–—]\s*\d+)?',
                  ' ', text, flags=re.I)
    text = re.sub(r'\b\d+(?=\s+(?:[сcлp]|стр|pp)\.(?!\w))', ' ', text, flags=re.I)
    year = r'(?:1[5-9]\d{2}|2[01]\d{2})'
    publication_years = re.findall(rf'(?:,|\.\s*[-–—])\s*\[?({year})\]?(?=\s*(?:[.,;]|$))', text)
    years = publication_years or re.findall(rf'\b{year}\b', text)
    return int(years[-1]) if years else 9999


def sort_bibliography(entries: List[str], sort_mode: str = "sto") -> List[str]:
    """
    Сортирует список библиографических записей по требованиям СТО 7.5.04–2019 (п. 7.9.3, 7.9.4):
      - 'sto': по категориям СТО (Официальные -> Стандарты -> Литература -> Электронные -> Иностранные),
               внутри каждой группы - по алфавиту.
      - 'alpha': алфавитный порядок внутри обязательных групп СТО.
      - 'as_is': сохранять порядок добавления/упоминания (п. 7.9.3).
      - 'chrono': по году издания внутри русскоязычных групп. Иностранный ряд — по алфавиту.
    """
    clean_entries = [clean_spaces(e) for e in entries if clean_spaces(e)]

    if sort_mode not in ('sto', 'alpha', 'as_is', 'chrono'):
        raise ValueError('Неизвестный порядок источников: ' + str(sort_mode))
    if sort_mode == "as_is":
        return clean_entries

    def get_sort_key(item: str):
        # Убираем кавычки и знаки в начале для правильной сортировки
        stripped = re.sub(r'^[\s"«»„“\']+', '', item)
        code = re.match(r'(?:ГОСТ(?:\s+Р)?(?:\s+ИСО)?|СТО|ОСТ|СанПиН|СНиП|ТУ|РД|СП|ISO|IEC)\s*(\d+(?:[.\-/]\d+)*)', stripped, re.I)
        if code:
            family = stripped[:code.start(1)].strip().casefold()
            return (alphabetical_key(family), tuple(map(int, re.findall(r'\d+', code.group(1)))), alphabetical_key(stripped))
        return (alphabetical_key(stripped), (), alphabetical_key(stripped))

    if sort_mode == 'chrono':
        def chronological_key(item):
            group = bibliography_group_key(item)
            return group, (0 if group[0] else _publication_year(item)), get_sort_key(item)
        return sorted(clean_entries, key=chronological_key)

    if sort_mode == "alpha":
        return sorted(clean_entries, key=lambda item: (bibliography_group_key(item), get_sort_key(item)))

    # Режим 'sto' (по академическим группам СТО 7.5.04–2019 п. 7.9.3, 7.9.4)
    groups: Dict[SourceCategory, List[str]] = {
        SourceCategory.OFFICIAL: [],
        SourceCategory.STANDARDS: [],
        SourceCategory.LITERATURE: [],
        SourceCategory.WEB: [],
        SourceCategory.FOREIGN: [],
    }

    for e in clean_entries:
        cat = detect_category(e)
        groups[cat].append(e)

    # Внутри групп сортируем по алфавиту
    result = []
    order = [
        SourceCategory.OFFICIAL,
        SourceCategory.STANDARDS,
        SourceCategory.LITERATURE,
        SourceCategory.WEB,
        SourceCategory.FOREIGN,
    ]
    for cat in order:
        result.extend(sorted(groups[cat], key=get_sort_key))

    return result


# ==============================================================================
# ЭКСПОРТ В DOCX И TXT ПО СТО 7.5.04–2019
# ==============================================================================

def create_bibliography_docx(
    entries: List[str],
    output_path: str,
    sort_mode: str = "sto"
) -> str:
    """
    Создает эталонный документ DOCX со списком использованных источников
    в строгом соответствии с требованиями СТО 7.5.04–2019 (раздел 7.9, п. 7.1.2, 7.1.4):
      - Поля: левое 25 мм, правое 15 мм, верхнее 20 мм, нижнее 20 мм;
      - Заголовок: 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ' (14 pt, жирный, 24/12 pt интервалы);
      - Текст записей: Liberation Serif / Astra Serif / Times New Roman, 14 pt, одинарный интервал,
        абзацный отступ 1.25 см (12.5 мм), выравнивание по ширине, интервалы 0/0 pt;
      - Сквозная арабская нумерация с точкой ('1. ', '2. ').
    """
    sorted_entries = sort_bibliography(entries, sort_mode=sort_mode)

    doc = Document()

    # Геометрия по п. 7.1.4 СТО
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = Mm(MARGIN_LEFT_MM)
    section.right_margin = Mm(MARGIN_RIGHT_MM)
    section.top_margin = Mm(MARGIN_TOP_MM)
    section.bottom_margin = Mm(MARGIN_BOTTOM_MM)

    # Заголовок 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ' по СТО 6.4.1 / 7.4.4
    heading_p = doc.add_paragraph()
    heading_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    heading_p.paragraph_format.first_line_indent = Mm(FIRST_LINE_INDENT_MM)
    heading_p.paragraph_format.space_before = Pt(SPACING_HEADING_1_BEFORE)
    heading_p.paragraph_format.space_after = Pt(SPACING_HEADING_1_AFTER)
    heading_p.paragraph_format.line_spacing = LINE_SPACING

    run_h = heading_p.add_run("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    run_h.font.name = PRIMARY_FONT
    run_h.font.size = Pt(FONT_SIZE_MAIN)
    run_h.font.bold = True
    run_h.font.color.rgb = RGBColor(0, 0, 0)

    # Пункты списка
    for i, entry in enumerate(sorted_entries, start=1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Mm(FIRST_LINE_INDENT_MM)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = LINE_SPACING

        run = p.add_run(f"{i} {entry}")
        run.font.name = PRIMARY_FONT
        run.font.size = Pt(FONT_SIZE_MAIN)
        run.font.bold = False
        run.font.color.rgb = RGBColor(0, 0, 0)

    out_abs = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(out_abs) if os.path.dirname(out_abs) else ".", exist_ok=True)
    doc.save(out_abs)
    return out_abs


def export_bibliography_txt(
    entries: List[str],
    output_path: str,
    sort_mode: str = "sto"
) -> str:
    """
    Экспортирует список источников в текстовый файл с нумерацией по СТО.
    """
    sorted_entries = sort_bibliography(entries, sort_mode=sort_mode)
    lines = ["СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"]
    for i, entry in enumerate(sorted_entries, start=1):
        lines.append(f"{i} {entry}")

    out_abs = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(out_abs) if os.path.dirname(out_abs) else ".", exist_ok=True)
    with open(out_abs, 'w', encoding='utf-8') as f:
        f.write("\n".join(lines) + "\n")
    return out_abs


# ==============================================================================
# ИНТЕРАКТИВНЫЙ МАСТЕР СОСТАВЛЕНИЯ СПИСКА ЛИТЕРАТУРЫ
# ==============================================================================

def interactive_bibliography_cli():
    """
    Консольный пошаговый мастер добавления и формирования списка литературы по СТО 7.5.04–2019.
    """
    enable_ansi_support()
    print("\n" + "=" * 75)
    print(cyan(bold("   ГЕНЕРАТОР СПИСКА ЛИТЕРАТУРЫ ПО СТО 7.5.04–2019 (ГОСТ Р 7.0.100–2018)")))
    print(cyan("   СибГУ им. М.Ф. Решетнева"))
    print("=" * 75)

    sources: List[str] = []

    def print_menu():
        print(f"\n{bold('--- Меню генератора литературы ---')}")
        print(f"  {cyan(bold('[1]'))} Добавить книгу / монографию / учебное пособие")
        print(f"  {cyan(bold('[2]'))} Добавить статью из журнала или газеты")
        print(f"  {cyan(bold('[3]'))} Добавить статью / тезисы из сборника трудов или конференции")
        print(f"  {cyan(bold('[4]'))} Добавить нормативный правовой акт (закон, указ, кодекс)")
        print(f"  {cyan(bold('[5]'))} Добавить стандарт (ГОСТ, СТО, регламент)")
        print(f"  {cyan(bold('[6]'))} Добавить электронный ресурс сети Интернет (веб-сайт)")
        print(f"  {cyan(bold('[7]'))} Добавить диссертацию или автореферат")
        print(f"  {cyan(bold('[8]'))} Добавить патентный документ")
        print(f"  {cyan(bold('[9]'))} Добавить иностранный источник (на латинице)")
        print(f"  {cyan(bold('[10]'))} Вставить готовую библиографическую строку")
        print(f"  {cyan(bold('[11]'))} Загрузить список из файла (.json или .txt)")
        print(f"  {cyan(bold('[12]'))} Просмотреть текущий список источников (всего: %d)" % len(sources))
        print(f"  {cyan(bold('[13]'))} Удалить источник из списка")
        print(f"  {cyan(bold('[14]'))} Экспортировать готовый список (DOCX и TXT)")
        print(f"  {cyan(bold('[0]'))} Завершить работу и вернуться в главное меню")

    while True:
        print_menu()
        try:
            choice = input("\nВаш выбор: ").strip()
        except (KeyboardInterrupt, EOFError):
            debug_exception()
            print("\nВыход из генератора литературы.")
            break

        if choice == '0' or choice.lower() in ('q', 'exit', 'quit', 'выход'):
            if sources:
                try:
                    save_q = input("\nВ списке есть добавленные источники (%d). Сохранить в DOCX перед выходом? [Y/n]: " % len(sources)).strip().lower()
                    if save_q not in ('n', 'no', 'нет', 'н'):
                        out_file = input("Имя файла для сохранения [по умолчанию 'список_литературы.docx']: ").strip() or "список_литературы.docx"
                        saved = create_bibliography_docx(sources, out_file)
                        print(f"✓ Список литературы сохранен в: {saved}")
                except (KeyboardInterrupt, EOFError):
                    debug_exception()
                    pass
            break

        elif choice == '1':
            print("\n--- Добавление книги / учебного пособия ---")
            title = input("Название книги: ").strip()
            if not title:
                print("Название не может быть пустым.")
                continue
            authors_str = input("Авторы через запятую (например 'Иванов И.И., Петров П.П.') [Enter если нет]: ").strip()
            authors = [a.strip() for a in authors_str.split(',') if a.strip()] if authors_str else []
            subtitle = input("Сведения к заглавию (например 'учебное пособие для вузов') [Enter если нет]: ").strip()
            edition = input("Сведения об издании (например '2-е изд., испр. и доп.') [Enter если нет]: ").strip()
            city = input("Город издания [по умолчанию Москва]: ").strip() or "Москва"
            publisher = input("Издательство [Enter если нет]: ").strip()
            year = input("Год издания: ").strip()
            pages = input("Количество страниц (например 250): ").strip()
            is_el = input("Электронное издание / ЭБС? [y/N]: ").strip().lower() in ('y', 'yes', 'да', 'д')
            ebs = input("Название ЭБС/сайта (например 'ЭБС Юрайт') [Enter если нет]: ").strip() if is_el else ""
            url = input("URL-ссылка: ").strip() if is_el else ""
            acc_date = input("Дата обращения (например 26.09.2023): ").strip() if is_el else ""

            entry = format_book(
                title=title,
                authors=authors,
                subtitle=subtitle,
                edition=edition,
                city=city,
                publisher=publisher,
                year=year,
                pages=pages,
                is_electronic=is_el,
                ebs_name=ebs,
                url=url,
                access_date=acc_date
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '2':
            print("\n--- Добавление статьи из журнала или газеты ---")
            title = input("Название статьи: ").strip()
            if not title:
                print("Название не может быть пустым.")
                continue
            journal = input("Название журнала/газеты: ").strip()
            year = input("Год издания: ").strip()
            number = input("Номер/выпуск (например 4): ").strip()
            pages = input("Страницы (например 136–144): ").strip()
            authors_str = input("Авторы через запятую [Enter если нет]: ").strip()
            authors = [a.strip() for a in authors_str.split(',') if a.strip()] if authors_str else []
            volume = input("Том журнала (например 27) [Enter если нет]: ").strip()
            is_el = input("Электронный журнал? [y/N]: ").strip().lower() in ('y', 'yes', 'да', 'д')
            url = input("URL статьи: ").strip() if is_el else ""
            acc_date = input("Дата обращения: ").strip() if is_el else ""
            doi = input("DOI [Enter если нет]: ").strip()

            entry = format_journal_article(
                title=title,
                journal=journal,
                year=year,
                number=number,
                pages=pages,
                authors=authors,
                volume=volume,
                is_electronic=is_el,
                url=url,
                access_date=acc_date,
                doi=doi
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '3':
            print("\n--- Добавление статьи из сборника или конференции ---")
            title = input("Название доклада/статьи: ").strip()
            if not title:
                print("Название не может быть пустым.")
                continue
            collection = input("Название сборника / конференции: ").strip()
            year = input("Год издания: ").strip()
            pages = input("Страницы статьи (например 61–78): ").strip()
            authors_str = input("Авторы через запятую [Enter если нет]: ").strip()
            authors = [a.strip() for a in authors_str.split(',') if a.strip()] if authors_str else []
            city = input("Город издания [Москва]: ").strip() or "Москва"
            publisher = input("Издательство [Enter если нет]: ").strip()
            conf_sub = input("Сведения к заглавию (например 'материалы науч.-практ. конф.') [Enter если нет]: ").strip()

            entry = format_collection_article(
                title=title,
                collection=collection,
                year=year,
                pages=pages,
                authors=authors,
                city=city,
                publisher=publisher,
                conf_subtitle=conf_sub
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '4':
            print("\n--- Добавление нормативного правового акта (закона) ---")
            title = input("Наименование закона/указа: ").strip()
            if not title:
                print("Наименование не может быть пустым.")
                continue
            doc_type = input("Вид акта [по умолчанию 'Федеральный закон']: ").strip() or "Федеральный закон"
            number = input("Номер закона (например '№ 149-ФЗ'): ").strip()
            appr = input("Сведения о принятии (например 'принят Гос. Думой 8 июля 2006 г.') [Enter если нет]: ").strip()
            city = input("Город издания [Москва]: ").strip() or "Москва"
            pub = input("Издательство [Проспект]: ").strip() or "Проспект"
            year = input("Год: ").strip()
            pages = input("Кол-во страниц [Enter если нет]: ").strip()

            entry = format_law(
                title=title,
                doc_type=doc_type,
                number=number,
                approval_date=appr,
                city=city,
                publisher=pub,
                year=year,
                pages=pages
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '5':
            print("\n--- Добавление стандарта (ГОСТ, СТО) ---")
            code = input("Обозначение стандарта (например 'ГОСТ Р 7.0.100–2018'): ").strip()
            if not code:
                print("Обозначение не может быть пустым.")
                continue
            title = input("Наименование стандарта: ").strip()
            city = input("Город издания [Москва]: ").strip() or "Москва"
            pub = input("Издательство [Стандартинформ]: ").strip() or "Стандартинформ"
            year = input("Год издания: ").strip()
            pages = input("Количество страниц: ").strip()

            entry = format_standard(
                code=code,
                title=title,
                city=city,
                publisher=pub,
                year=year,
                pages=pages
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '6':
            print("\n--- Добавление электронного ресурса (веб-сайта) ---")
            title = input("Название сайта или публикации: ").strip()
            if not title:
                print("Название не может быть пустым.")
                continue
            url = input("URL-ссылка: ").strip()
            date_acc = input("Дата обращения (например 15.02.2023): ").strip()
            site_name = input("Название портала/сайта (например 'Газета.ru') [Enter если нет]: ").strip()
            author = input("Автор публикации [Enter если нет]: ").strip()
            year = input("Год публикации [Enter если нет]: ").strip()

            entry = format_web_resource(
                title=title,
                url=url,
                access_date=date_acc,
                site_name=site_name,
                author=author,
                year=year
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '7':
            print("\n--- Добавление диссертации или автореферата ---")
            title = input("Тема диссертации: ").strip()
            author = input("ФИО автора: ").strip()
            spec_code = input("Шифр специальности (например 05.13.01): ").strip()
            spec_name = input("Наименование специальности: ").strip()
            degree = input("Ученая степень [канд. техн. наук]: ").strip() or "канд. техн. наук"
            city = input("Город [Красноярск]: ").strip() or "Красноярск"
            inst = input("Организация/вуз: ").strip()
            year = input("Год: ").strip()
            pages = input("Количество страниц: ").strip()
            is_ab = input("Это автореферат диссертации? [y/N]: ").strip().lower() in ('y', 'yes', 'да', 'д')

            entry = format_dissertation(
                title=title,
                author=author,
                specialty_code=spec_code,
                specialty_name=spec_name,
                degree=degree,
                city=city,
                year=year,
                pages=pages,
                institution=inst,
                is_abstract=is_ab
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '8':
            print("\n--- Добавление патентного документа ---")
            number = input("Номер патента: ").strip()
            title = input("Название изобретения: ").strip()
            mpk = input("Индекс МПК (например B02C 19/16) [Enter если нет]: ").strip()
            appl_num = input("Номер заявки: ").strip()
            appl_date = input("Дата подачи заявки: ").strip()
            publ_date = input("Дата публикации: ").strip()
            auth_str = input("Авторы патента через запятую: ").strip()
            authors = [a.strip() for a in auth_str.split(',') if a.strip()] if auth_str else []
            pages = input("Количество страниц: ").strip()

            entry = format_patent(
                number=number,
                title=title,
                mpk=mpk,
                appl_number=appl_num,
                appl_date=appl_date,
                publ_date=publ_date,
                authors=authors,
                pages=pages
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '9':
            print("\n--- Добавление иностранного источника ---")
            title = input("Title (название): ").strip()
            auth_str = input("Authors (авторы, например 'Smith J., Brown A.'): ").strip()
            authors = [a.strip() for a in auth_str.split(',') if a.strip()] if auth_str else []
            kind = input("Тип [1 - книга, 2 - статья]: ").strip()
            city = input("City (город): ").strip() if kind == '1' else ""
            pub = input("Publisher (издательство): ").strip() if kind == '1' else ""
            journal = input("Journal (название журнала): ").strip() if kind == '2' else ""
            year = input("Year (год): ").strip()
            pages = input("Pages (страницы): ").strip()
            url = input("URL [Enter если нет]: ").strip()
            acc_date = input("Access date (дата обращения) [Enter если нет]: ").strip() if url else ""

            entry = format_foreign(
                title=title,
                authors=authors,
                city=city,
                publisher=pub,
                year=year,
                pages=pages,
                source_type="article" if kind == '2' else "book",
                journal=journal,
                url=url,
                access_date=acc_date
            )
            sources.append(entry)
            print("\n[+] Добавлен источник:")
            print(f"    {entry}")

        elif choice == '10':
            print("\n--- Вставка готовой библиографической строки ---")
            raw_line = input("Вставьте библиографическое описание: ").strip()
            if raw_line:
                # Очищаем от начального номера если скопировали с цифрой '1. ...'
                cleaned = re.sub(r'^\d+[\.\)\s]+', '', raw_line).strip()
                if not cleaned.endswith('.'):
                    cleaned += "."
                sources.append(cleaned)
                print("[+] Источник успешно добавлен в список.")

        elif choice == '11':
            print("\n--- Загрузка списка из файла ---")
            f_path = input("Введите путь к файлу (.json или .txt): ").strip().strip('"').strip("'")
            if not os.path.exists(f_path):
                print(f"[!] Файл '{f_path}' не найден.")
                continue

            try:
                from .bib_input import load_sources
                loaded = load_sources(f_path)
                sources.extend(loaded)
                print(f"[+] Успешно загружено источников: {len(loaded)}")
            except Exception as e:
                debug_exception()
                print(f"[!] Ошибка чтения файла: {e}")

        elif choice == '12':
            print("\n" + "=" * 75)
            print(f"ТЕКУЩИЙ СПИСОК ИСТОЧНИКОВ (всего: {len(sources)})")
            print("=" * 75)
            if not sources:
                print("  (список пуст)")
            else:
                for i, s in enumerate(sources, start=1):
                    print(f"  [{i}] {s}")

        elif choice == '13':
            if not sources:
                print("\nСписок пуст, нечего удалять.")
                continue
            idx_str = input(f"\nВведите номер источника для удаления [1-{len(sources)}]: ").strip()
            try:
                idx = int(idx_str)
                if 1 <= idx <= len(sources):
                    removed = sources.pop(idx - 1)
                    print(f"{green('[✓]')} Источник #{idx} удален:\n    {removed}")
                else:
                    print(f"{red('[!]')} Номер вне диапазона.")
            except ValueError:
                debug_exception()
                print(f"{red('[!]')} Некорректный ввод номера.")

        elif choice == '14':
            if not sources:
                print(f"\n{red('[!]')} Список пуст. Добавьте источники перед экспортом.")
                continue
            from .bibliography_checks import description_issues
            for index, source in enumerate(sources, 1):
                for issue in description_issues(source):
                    print(yellow(f'[!] Источник {index}: {issue}; сверьте описание с приложением Т СТО'))

            print("\nВыберите способ сортировки:")
            print(f"  {cyan(bold('[1]'))} По академическим группам СТО (Законы -> Стандарты -> Литература -> Сайты -> Иностранные) [СТО 7.5.04–2019]")
            print(f"  {cyan(bold('[2]'))} Алфавитный порядок внутри групп СТО")
            print(f"  {cyan(bold('[3]'))} В порядке добавления / упоминания в тексте")
            print(f"  {cyan(bold('[4]'))} По году издания внутри групп СТО")
            s_choice = input("Ваш выбор [1, 2, 3, 4, по умолчанию 1]: ").strip()
            sort_map = {'1': 'sto', '2': 'alpha', '3': 'as_is', '4': 'chrono', '': 'sto'}
            mode = sort_map.get(s_choice, 'sto')
            if mode == 'as_is':
                groups = [bibliography_group_key(source) for source in sources]
                if groups != sorted(groups):
                    print(yellow('[!] Сохранён порядок добавления; он нарушает последовательность групп источников по СТО п. 7.9.3–7.9.4.'))

            out_docx = input("Путь к файлу DOCX [по умолчанию 'список_литературы.docx']: ").strip().strip('"').strip("'") or "список_литературы.docx"
            saved_docx = create_bibliography_docx(sources, out_docx, sort_mode=mode)
            print(f"{green('✓')} Эталонный DOCX по СТО 7.5.04–2019 создан: {saved_docx}")

            out_txt = os.path.splitext(saved_docx)[0] + ".txt"
            saved_txt = export_bibliography_txt(sources, out_txt, sort_mode=mode)
            print(f"{green('✓')} Текстовая версия сохранена в: {saved_txt}")

            print("\nПример оформления первых записей:")
            sorted_preview = sort_bibliography(sources, sort_mode=mode)
            for i, p in enumerate(sorted_preview[:3], start=1):
                print(f"  {i} {p}")
            if len(sorted_preview) > 3:
                print(f"  ... и еще {len(sorted_preview) - 3} источников.")
