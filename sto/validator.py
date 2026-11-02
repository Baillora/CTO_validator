"""
Модуль валидации и нормоконтроля по СТО 7.5.04–2019.
Проверяет исходное состояние документа ДО мутации:
1. Запрещенные личные местоимения (п. 5.9)
2. Запрещенные сокращения в заголовках, подписях таблиц и рисунков (п. 7.3.3)
3. Наличие обязательных ссылок на таблицы и рисунки в тексте (п. 7.6.7, 7.7.7)
4. Точки в конце заголовков (п. 7.4.4, 7.4.9)
5. Недопустимые буквы в обозначении приложений (п. 7.10.2)
6. Соответствие структуры работы Таблице 5.1 СТО по типам работ (ВКР, КП, КР, реферат, эссе)
7. Антиплагиат: поиск гомоглифов (смешанных русско-латинских слов), скрытого и белого текста
8. Сбор статистики для аннотации (п. 6.3.5)
9. Экспорт отчета нормоконтроля в отдельный текстовый файл
"""
from sto.colors import debug_exception
from sto.captions import figure_caption_text, figure_caption_label
from .validation_helpers import (read_visible_text, reference_paragraphs, normalize_title,
                                 extract_appendix_references, extract_formula_references,
                                 bibliography_issues, has_unit_spacing_issue)
import os
import re
from typing import List, Dict, Any, Optional, Tuple
from docx.oxml.ns import qn

try:
    from . import config as cfg
    from .config import (
        VERSION,
        BANNED_PRONOUNS_PATTERN,
        FORBIDDEN_TITLE_ABBREVIATIONS,
        VALID_APPENDIX_LETTERS,
        REQUIRED_STRUCTURE_BY_WORK_TYPE,
        LEGITIMATE_MIXED_TOKENS,
        RE_TABLE_CAPTION,
        RE_FIGURE_CAPTION,
        RE_APPENDIX
    )
    from .xml_helpers import safe_xpath, has_omath, has_drawing
except ImportError:
    debug_exception()
    from sto import config as cfg
    from sto.config import (
        VERSION,
        BANNED_PRONOUNS_PATTERN,
        FORBIDDEN_TITLE_ABBREVIATIONS,
        VALID_APPENDIX_LETTERS,
        REQUIRED_STRUCTURE_BY_WORK_TYPE,
        LEGITIMATE_MIXED_TOKENS,
        RE_TABLE_CAPTION,
        RE_FIGURE_CAPTION,
        RE_APPENDIX
    )
    from sto.xml_helpers import safe_xpath, has_omath, has_drawing


class NormocontrolReport:
    def __init__(self, work_type: Optional[str] = None):
        self.work_type = work_type
        self.auto_fixed: List[str] = []
        self.warnings: List[str] = []
        self.errors: List[str] = []
        self._proposals = []
        self._scope = None
        self.checks = {}
        self.stats: Dict[str, Any] = {
            'paragraphs_count': 0,
            'tables_count': 0,
            'figures_count': 0,
            'appendices_count': 0,
            'sources_count': 0,
            'pages_count': None,
            'layout_checked': False,
        }

    def add_auto_fixed(self, msg: str):
        self.auto_fixed.append(msg)

    def propose_fix(self, rule, msg):
        self._proposals.append((rule, self._scope, msg))

    @property
    def pending_fixes(self):
        labels = {
            'margins': 'поля страницы', 'page_size': 'формат страницы',
            'title_footer': 'скрытие номера титульной страницы', 'page_numbers': 'нумерация страниц',
            'where': 'слово «где» перед пояснением формулы', 'units': 'пробелы при процентах и температуре',
            'table_period': 'точка в конце подписи таблицы', 'figure_period': 'точка в конце подписи рисунка',
            'heading_period': 'точка в конце заголовка', 'formula_comma': 'запятая между формулами',
            'figure_caption': 'формат подписи рисунка',
            'homoglyph': 'латинские подмены в русском слове',
        }
        result = []
        for rule, _, msg in self._proposals:
            location = re.match(r'^(?:Секция \d+|Абзац \d+|Строка \d+|Ячейка таблицы)', msg)
            result.append(f'{location.group() if location else "Документ"}: требуется исправить — {labels.get(rule, rule)}')
        return result

    def reconcile_fixes(self, after, scope_map=None, conservative=False):
        """Подтверждает только проверки, исчезнувшие из сохранённого результата."""
        scope_map = scope_map or {}
        unresolved = {(rule, scope) for rule, scope, _ in after._proposals}
        unresolved_rules = {rule for rule, _, _ in after._proposals}
        for rule, scope, msg in self._proposals:
            removed = scope is not None and scope not in scope_map and scope.getparent() is None
            remains = rule in unresolved_rules if conservative or removed else (rule, scope_map.get(scope, scope)) in unresolved
            if not remains:
                self.add_auto_fixed(msg)
        self._proposals = after._proposals

    def add_warning(self, msg: str):
        self.warnings.append(msg)

    def set_check(self, rule, status, detail):
        self.checks[rule] = {'status': status, 'detail': detail}

    def add_error(self, msg: str):
        self.errors.append(msg)

    def generate_report_text(self) -> str:
        lines = []
        lines.append("=" * 70)
        lines.append(f"ОТЧЕТ ПО НОРМОКОНТРОЛЮ (СТО 7.5.04–2019 / СибГУ, v{cfg.VERSION})")
        lines.append("=" * 70)
        if self.work_type and self.work_type in REQUIRED_STRUCTURE_BY_WORK_TYPE:
            w_name = REQUIRED_STRUCTURE_BY_WORK_TYPE[self.work_type]['name']
            lines.append(f"Тип работы: {w_name} (--type {self.work_type})")
        lines.append("Статистика документа:")
        lines.append(f"  * Абзацев обработано: {self.stats['paragraphs_count']}")
        lines.append(f"  * Таблиц в документе: {self.stats['tables_count']}")
        lines.append(f"  * Рисунков в документе: {self.stats['figures_count']}")
        lines.append(f"  * Приложений: {self.stats['appendices_count']}")
        lines.append(f"  * Источников в списке литературы: {self.stats['sources_count']}")
        lines.append(f"  * Страниц: {self.stats['pages_count'] if self.stats['pages_count'] is not None else 'не определено (нужен Word)'}")
        lines.append('  * Фактическая вёрстка: ' + ('проверена через Microsoft Word' if self.stats.get('layout_checked') else 'не проверена'))
        lines.append("-" * 70)

        if self.checks:
            names = {'checked': 'ПРОВЕРЕНО', 'fixed': 'ИСПРАВЛЕНО',
                     'needs_review': 'ЧАСТИЧНО', 'not_checked': 'НЕ ПРОВЕРЕНО'}
            lines.append('Покрытие проверок:')
            for rule, check in self.checks.items():
                lines.append(f'  [{names[check["status"]]}] {rule}: {check["detail"]}')

        if self.pending_fixes:
            lines.append(f"Остались исправления, не подтверждённые в результате ({len(self.pending_fixes)}):")
            lines.extend(f"  [*] {msg}" for msg in self.pending_fixes)
        if not self.errors and not self.warnings and not self.auto_fixed and not self.pending_fixes:
            lines.append("[OK] Замечаний нормоконтроля не обнаружено. По реализованным проверкам замечаний нет. Это не подтверждает полное соответствие СТО; проверьте итоговую верстку вручную.")
        elif not self.errors and not self.warnings and not self.pending_fixes:
            lines.append("[OK] По реализованным проверкам ручных замечаний нет. Требуется проверка итоговой верстки.")
            if self.auto_fixed:
                lines.append(f"\nАвтоматически исправлено скриптом ({len(self.auto_fixed)}):")
                for fix in self.auto_fixed:
                    lines.append(f"  [✓] {fix}")
        else:
            if self.errors:
                lines.append(f"Критические несоответствия стандарту ({len(self.errors)}):")
                for err in self.errors:
                    lines.append(f"  [!] {err}")
            if self.warnings:
                lines.append(f"\nТребует ручной доработки автором ({len(self.warnings)}):")
                for w in self.warnings:
                    lines.append(f"  [*] {w}")
            if self.auto_fixed:
                lines.append(f"\nАвтоматически исправлено скриптом ({len(self.auto_fixed)}):")
                for fix in self.auto_fixed:
                    lines.append(f"  [✓] {fix}")

        # СТО п. 6.3.1: Аннотация составляется только к ВКР и курсовым работам/проектам
        if not self.work_type or self.work_type in ('bachelor', 'master', 'specialist', 'kp', 'kr'):
            lines.append("-" * 70)
            lines.append("Готовая строка для раздела АННОТАЦИЯ (СТО п. 6.3.5, Приложение Н):")
            lines.append(f'  «{self.annotation_summary()}»')
        lines.append("=" * 70)
        return "\n".join(lines)

    def annotation_summary(self, pages=None):
        count = self.stats['pages_count'] if pages is None else pages
        return (f"Работа включает: {count if count is not None else '__'} с., "
                f"{self.stats['tables_count']} табл., {self.stats['figures_count']} рис., "
                f"{self.stats['appendices_count']} прил. Использованных источников – "
                f"{self.stats['sources_count'] if not getattr(self, '_unresolved_reference_numbers', False) else '__'}.")

    def print_summary(self):
        try:
            from .colors import colorize_report_text, enable_ansi_support
            enable_ansi_support()
            print("\n" + colorize_report_text(self.generate_report_text()) + "\n")
        except Exception:
            debug_exception()
            try:
                from sto.colors import colorize_report_text, enable_ansi_support
                enable_ansi_support()
                print("\n" + colorize_report_text(self.generate_report_text()) + "\n")
            except Exception:
                debug_exception()
                print("\n" + self.generate_report_text() + "\n")

    def save_to_file(self, filepath: str):
        out_dir = os.path.dirname(os.path.abspath(filepath))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        with open(filepath, 'w', encoding='utf-8') as f:
            f.write(self.generate_report_text() + "\n")


def check_number_in_tokens(num: str, text_seg: str) -> bool:
    """Проверяет, входит ли номер (например '3' или 'А.1') в перечисление/диапазон."""
    # Разбиваем по запятым, точке с запятой и союзу 'и'
    parts = [p.strip() for p in re.split(r'[,;]|\bи\b', text_seg, flags=re.IGNORECASE)]
    for part in parts:
        if not part:
            continue
        # Проверяем диапазон N–M или N-M
        m_rng = re.match(r'^(\d+)\s*[-–—]\s*(\d+)$', part)
        if m_rng:
            try:
                s, e = int(m_rng.group(1)), int(m_rng.group(2))
                if num.isdigit() and s <= int(num) <= e:
                    return True
            except ValueError:
                debug_exception()
                pass
        # Одиночный токен
        tok = part.split()[0].rstrip('.,;()[]') if part.split() else ''
        tok_num = re.sub(r'-[а-яА-Я]+$', '', tok)
        clean_part = re.sub(r'-[а-яА-Я]+$', '', part.rstrip('.,;()[]'))
        if tok == num or tok_num == num or clean_part == num:
            return True
    return False


def check_reference_in_text(item_type: str, num: str, text: str) -> Tuple[str, Optional[str]]:
    """
    Проверяет наличие ссылки на рисунок/таблицу в тексте по п. 7.6.7, 7.7.7 СТО.
    Возвращает (статус, найденный_фрагмент):
    - ('VALID', None): ссылка оформлена по стандарту (в т.ч. в перечислениях или диапазонах с союзом 'и')
    - ('ABBREVIATION', match): найдено сокращение 'рис. N' или 'табл. N' (включая перечисления)
    - ('INVERTED', match): найдена инверсия 'N рисунке' или 'N таблице' (включая перечисления)
    - ('NOT_FOUND', None): ссылка не найдена вообще
    """
    num_pat = r'(?:\d+(?:\.\d+)?(?:-[а-яА-Я]{1,2})?|[А-ЯA-Z]\.\d+)'
    sep_all = r'(?:\s*[,;]\s*|\s+и\s+|\s*[-–—]\s*)'
    sep_singular = r'(?:\s+и\s+|\s*[-–—]\s*)'

    if item_type == 'fig':
        plural_word = r'рисунк(?:ах|ами|ам|ов|и)'
        any_word = r'(?:рисунок|рисунк[а-я]*)'
        abbr = 'рис'
    else:
        plural_word = r'таблиц(?:ах|ами|ам)?'
        any_word = r'таблиц[а-я]*'
        abbr = 'табл'

    # 1. Множественное число слова (рисунках, таблицах...): разрешены запятые, союз 'и', тире
    pat_plural = rf'\b{plural_word}\s+({num_pat}(?:{sep_all}{num_pat})*)\b'
    for m in re.finditer(pat_plural, text, re.I):
        if check_number_in_tokens(num, m.group(1)):
            return 'VALID', None

    # 2. Единственное число слова (рисунке, таблице...):
    # разрешен одиночный номер, союз 'и' (на рисунке 2 и 3) или диапазон (на рисунке 2-4),
    # но НЕ запятая (на рисунке 2,3 строка -> относится только к 2)!
    pat_singular = rf'\b{any_word}\s+({num_pat}(?:{sep_singular}{num_pat})*)\b'
    for m in re.finditer(pat_singular, text, re.I):
        if check_number_in_tokens(num, m.group(1)):
            return 'VALID', None

    # 3. Сокращения (включая перечисления через запятую, 'и', тире): (рис. 2, 3), (табл. 1 и 2)
    abbr_pat = rf'\(?\b{abbr}(?:\.\s*|\s+)({num_pat}(?:{sep_all}{num_pat})*)\)?'
    for m in re.finditer(abbr_pat, text, re.I):
        if check_number_in_tokens(num, m.group(1)):
            return 'ABBREVIATION', m.group(0)

    # 4. Инверсия (номер перед словом): '4 рисунке', '2 и 3 рисунках', 'во 2 таблице'
    inv_pat = rf'\b({num_pat}(?:{sep_all}{num_pat})*\s+{any_word})\b'
    for m in re.finditer(inv_pat, text, re.I):
        num_part = re.sub(rf'\s+{any_word}$', '', m.group(1), flags=re.I).strip()
        if check_number_in_tokens(num, num_part):
            return 'INVERTED', m.group(1)

    return 'NOT_FOUND', None


def extract_citation_sources(text: str) -> set:
    """
    Извлекает номера цитируемых источников из квадратных скобок в тексте (СТО п. 7.8.2).
    Корректно обрабатывает:
    - Простые ссылки: [1], [1, 2], [1-3], [1–3]
    - Ссылки через точку с запятой: [1; 2; 3], [1-3; 7]
    - Ссылки со страницами: [1, с. 47], [1, с. 47–50], [2; 3, с. 40-46]
    - Ссылки с томами и выпусками: [1, Т. 2, с. 15]
    """
    sources = set()
    for m in re.finditer(r'\[([^\[\]\n]{1,100})\]', text):
        inside = m.group(1).strip()
        # Ссылка на литературу должна начинаться с номера источника
        if not re.match(r'^\d', inside):
            continue
        # Разделяем части по точке с запятой
        chunks = re.split(r';', inside)
        for chunk in chunks:
            chunk = chunk.strip()
            if not chunk:
                continue
            # Удаляем уточнения страниц/томов (например: ", с. 47", ", с. 40-46", ", Т. 2", ", p. 12")
            cleaned = re.sub(
                r',?\s*\b(?:[СсCc]\.|[Сс]тр\.|[Pp]\.|[Pp][Pp]\.|[Тт]\.|[Вв]ып\.|[Чч]\.)\s*[\d\s–—-]+',
                '',
                chunk
            ).strip()
            # Теперь разбираем номера источников и диапазоны через запятую
            for part in re.split(r'[,]', cleaned):
                part = part.strip()
                if not part:
                    continue
                m_rng = re.match(r'^(\d+)\s*[-–—]\s*(\d+)$', part)
                if m_rng:
                    try:
                        s, e = int(m_rng.group(1)), int(m_rng.group(2))
                        if 1 <= s <= e and e - s <= 200:
                            sources.update(range(s, e + 1))
                    except ValueError:
                        debug_exception()
                        pass
                else:
                    m_single = re.match(r'^(\d+)$', part)
                    if m_single:
                        try:
                            val = int(m_single.group(1))
                            if val >= 1:
                                sources.add(val)
                        except ValueError:
                            debug_exception()
                            pass
    return sources


def check_numbering_continuity(items: list, item_name: str, sto_clause: str, report: NormocontrolReport):
    """
    Проверяет непрерывность и отсутствие дубликатов в нумерации элементов
    (разделов, таблиц, рисунков, формул) по стандарту СТО 7.5.04–2019.
    Поддерживает как сквозную (1, 2, 3), так и составную/приложенческую (1.1, 1.2, А.1) нумерацию.
    """
    if not items:
        return

    groups: Dict[str, List[Tuple[int, str]]] = {}
    for num_str in items:
        if not num_str:
            continue
        num_clean = str(num_str).strip()
        m_hier = re.match(r'^([А-ЯЁA-Z]|\d+)\.(\d+)$', num_clean)
        if m_hier:
            pfx, idx = m_hier.group(1), int(m_hier.group(2))
        else:
            m_int = re.match(r'^(\d+)$', num_clean)
            if m_int:
                pfx, idx = "", int(m_int.group(1))
            else:
                continue

        if pfx not in groups:
            groups[pfx] = []
        groups[pfx].append((idx, num_clean))

    if '' in groups and any(prefix.isdigit() for prefix in groups):
        report.add_warning(f'{item_name}: смешаны сквозная и пораздельная схемы нумерации '
                           f'в основном тексте (СТО п. {sto_clause}); выберите одну схему')

    for pfx, seq in groups.items():
        if not seq:
            continue
        first_idx, first_str = seq[0]
        if first_idx != 1:
            if pfx:
                report.add_warning(
                    f"Нумерация {item_name} (префикс «{pfx}») начинается с {first_str} вместо 1 (СТО п. {sto_clause})"
                )
            else:
                report.add_warning(
                    f"Нумерация {item_name} начинается с {first_str} вместо 1 (СТО п. {sto_clause})"
                )

        for i in range(1, len(seq)):
            prev_idx, prev_str = seq[i - 1]
            curr_idx, curr_str = seq[i]
            if curr_idx == prev_idx:
                report.add_warning(
                    f"{item_name} {curr_str}: обнаружен дубликат номера (СТО п. {sto_clause})"
                )
            elif curr_idx > prev_idx + 1:
                missing = [f"{pfx}.{m}" if pfx else str(m) for m in range(prev_idx + 1, curr_idx)]
                report.add_warning(
                    f"{item_name} {curr_str}: нарушена непрерывность нумерации, пропущен(ы) номер(а) {', '.join(missing)} (СТО п. {sto_clause})"
                )
            elif curr_idx < prev_idx:
                report.add_warning(
                    f"{item_name} {curr_str}: нарушен порядок нумерации, следует после {prev_str} (СТО п. {sto_clause})"
                )


def validate_document(doc, classified_items: list, work_type: Optional[str] = None) -> NormocontrolReport:
    """
    Выполняет комплексную проверку исходного состояния документа:
    - п. 7.1.1, 7.1.4 (геометрия листа A4 и поля 25/15/20/20 мм)
    - п. 7.2.2 (скрытие колонтитула на титульном листе)
    - Приложения Б–М (лишние пустые строки на титульном листе)
    - п. 5.9 (личные местоимения)
    - п. 7.3.3 (запрещенные сокращения в заголовках)
    - п. 7.4.4 (точки в заголовках)
    - п. 7.6.5, 7.7.6 (нумерация таблиц и рисунков в Приложениях с буквой: Рисунок А.1)
    - п. 7.10.2 (буквы приложений)
    - п. 7.6.7, 7.7.7 (ссылки на таблицы и рисунки в тексте)
    - Таблица 5.1 (структурные элементы по типу работы)
    - Антиплагиат (гомоглифы, скрытый текст, белые шрифты, сканы страниц)
    """
    report = NormocontrolReport(work_type=work_type)
    from .reference_lists import resolve_reference_labels
    source_labels = {id(p._p): number for _, p, number, _, _ in resolve_reference_labels(doc, classified_items)}
    source_numbers = {n for n in source_labels.values() if n is not None}


    # Проверяем все секции, включая исходные перезапуски нумерации.
    for i, sec in enumerate(doc.sections):
        report._scope = sec._sectPr
        margins = [sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin]
        expected_margins = (25, 15, 20, 20)
        if work_type in ('kp', 'dp') and sec.right_margin is not None and abs(sec.right_margin.mm - 10) < 1:
            bottom = 60 if sec.bottom_margin is not None and abs(sec.bottom_margin.mm - 60) < 1 else 35
            expected_margins = (25, 10, 20, bottom)
        if any(value is None or abs(value.mm - expected) > 1.0
               for value, expected in zip(margins, expected_margins)):
            report.propose_fix('margins',
                f"Секция {i + 1}: исходные поля документа не соответствовали СТО п. 7.1.4 "
                "(25 / 15 / 20 / 20 мм). Исправлено скриптом")
        # СТО допускает А3, альбомную ориентацию и большие форматы приложений.
        dims = sorted([sec.page_width.mm, sec.page_height.mm])
        if not any(all(abs(v - e) < 2 for v, e in zip(dims, size))
                   for size in ((210, 297), (297, 420), (420, 594), (594, 841))):
            report.propose_fix('page_size',
                f"Секция {i + 1}: исходный формат страницы {dims[0]:.1f} x {dims[1]:.1f} мм "
                "нормализован по СТО п. 7.1.1")
        if i == 0 and not sec.different_first_page_header_footer:
            report.propose_fix('title_footer',
                "На титульном листе не было настроено скрытие номера страницы "
                "(СТО п. 7.2.2). Исправлено скриптом")
        for num in sec._sectPr.findall(qn('w:pgNumType')):
            if num.get(qn('w:start')) is not None or num.get(qn('w:fmt'), 'decimal') != 'decimal':
                report.propose_fix('page_numbers',
                    f"Секция {i + 1}: устранен перезапуск/неарабский формат нумерации страниц "
                    "для сквозной арабской нумерации (СТО п. 7.2.1)")

    table_numbers = []
    figure_numbers = []
    figure_sheets = {}
    formula_numbers = []
    section_numbers = []
    appendix_letters = []
    full_text_corpus = []
    cited_sources = set()
    saw_foreign_source = False
    foreign_order_warned = False
    title_consecutive_empty = 0
    max_title_consecutive_empty = 0
    manual_toc_entries = []
    actual_headings = []
    current_structural_name = ""

    for idx, (p, zone, p_type, meta) in enumerate(classified_items, start=1):
        report._scope = p._p
        text = read_visible_text(p).strip()

        if meta.get('missing_where'):
            report.propose_fix('where', f'Абзац {idx}: перед первым пояснением символа формулы добавлено «где» (СТО п. 7.5.5)')

        # Контроль пустых строк на титульном листе и проверка шапки (п. 7.1.2 СТО)
        if zone.value == "TITLE_ASSIGNMENT":
            if not text:
                title_consecutive_empty += 1
                if title_consecutive_empty > max_title_consecutive_empty:
                    max_title_consecutive_empty = title_consecutive_empty
            else:
                title_consecutive_empty = 0
                # Проверка шапки титульного листа пользователя по СТО п. 7.1.2:
                # 1) Министерство: 11 пт, полужирный, ПРОПИСНЫМИ БУКВАМИ
                if re.search(r'министерство', text, re.IGNORECASE):
                    if not text.isupper():
                        report.add_warning(
                            f"В шапке титульного листа («{text}»): наименование министерства должно быть напечатано "
                            f"прописными буквами (СТО п. 7.1.2)"
                        )
                    for r in p.runs:
                        sz = safe_xpath(r, './/w:sz')
                        if sz and any(int(s.get(qn('w:val'), 28)) != 22 for s in sz):  # 11 пт = 22 полупункта
                            report.add_warning(
                                f"В шапке титульного листа («{text}»): кегль наименования министерства должен быть 11 пт (СТО п. 7.1.2)"
                            )
                            break
                        b_elm = safe_xpath(r, './/w:b')
                        if not b_elm and r.bold is False:
                            report.add_warning(
                                f"В шапке титульного листа («{text}»): наименование министерства должно быть полужирным (СТО п. 7.1.2)"
                            )
                            break

                # 2) Организационно-правовая форма: 12 пт, обычный (не полужирный)
                elif re.search(r'образовательное\s+учреждение', text, re.IGNORECASE):
                    for r in p.runs:
                        sz = safe_xpath(r, './/w:sz')
                        if sz and any(int(s.get(qn('w:val'), 28)) != 24 for s in sz):  # 12 пт = 24 полупункта
                            report.add_warning(
                                f"В шапке титульного листа («{text}»): кегль организационной формы должен быть 12 пт (СТО п. 7.1.2)"
                            )
                            break
                        if r.bold is True or safe_xpath(r, './/w:b'):
                            report.add_warning(
                                f"В шапке титульного листа («{text}»): организационная форма должна быть набрана обычным шрифтом (не полужирным) (СТО п. 7.1.2)"
                            )
                            break

                # 3) Университет: 14 пт, полужирный, в кавычках «...»
                elif re.search(r'сибирский\s+государственный\s+университет', text, re.IGNORECASE):
                    if not (text.startswith(('«', '"', '“', '„')) and text.endswith(('»', '"', '”', '“'))):
                        report.add_warning(
                            f"В шапке титульного листа («{text}»): наименование университета должно быть заключено в кавычки (СТО п. 7.1.2)"
                        )
                    for r in p.runs:
                        sz = safe_xpath(r, './/w:sz')
                        if sz and any(int(s.get(qn('w:val'), 28)) != 28 for s in sz):  # 14 пт = 28 полупунктов
                            report.add_warning(
                                f"В шапке титульного листа («{text}»): кегль наименования университета должен быть 14 пт (СТО п. 7.1.2)"
                            )
                            break
                        if r.bold is False or (not r.bold and not safe_xpath(r, './/w:b')):
                            report.add_warning(
                                f"В шапке титульного листа («{text}»): наименование университета должно быть полужирным (СТО п. 7.1.2)"
                            )
                            break

        # Проверка на скрытый/невидимый текст в runs (попытки обхода антиплагиата)
        for r in p.runs:
            is_hidden = bool(safe_xpath(r, './/w:vanish'))
            is_white = False
            colors = safe_xpath(r, './/w:color')
            for c in colors:
                c_val = (c.get(qn('w:val')) or '').lower()
                if c_val in ('ffffff', 'white'):
                    is_white = True
            sizes = safe_xpath(r, './/w:sz')
            is_microscopic = any(int(s.get(qn('w:val'), 24)) <= 4 for s in sizes)

            if (is_hidden or is_white or is_microscopic) and r.text and r.text.strip():
                report.add_error(
                    f"Абзац {idx}: обнаружен скрытый/невидимый текст «{r.text.strip()[:30]}» "
                    f"(признак недобросовестной накрутки оригинальности / объема)"
                )

        if not text:
            continue

        report.stats['paragraphs_count'] += 1
        full_text_corpus.append(text)

        # 1. Проверка местоимений (СТО п. 5.9: исключать 'я', 'мой' и т.д.)
        if zone.value == "BODY":
            found_pronouns = BANNED_PRONOUNS_PATTERN.findall(text)
            if found_pronouns:
                unique_pr = set(pr.lower() for pr in found_pronouns)
                if work_type in ('esse', 'referat'):
                    # Для эссе и рефератов допускается личная позиция автора
                    report.add_warning(
                        f"Абзац {idx}: обнаружены местоимения {unique_pr} "
                        f"(допустимо в жанре «{REQUIRED_STRUCTURE_BY_WORK_TYPE.get(work_type, {}).get('name', work_type)}» "
                        f"для выражения авторской позиции, но в академических разделах рекомендуется страдательный залог)"
                    )
                else:
                    report.add_warning(
                        f"Абзац {idx}: обнаружены личные местоимения {unique_pr} "
                        f"(СТО п. 5.9 запрещает «я», «мой», требуется страдательный залог: «было установлено», «предложен подход»)"
                    )

            # Проверка гомоглифов (смешивание кириллицы и латиницы внутри одного слова)
            from .typography import homoglyph_replacements
            fixable = {before: after for _, before, after in homoglyph_replacements(text)} if p_type.value not in ('CODE_BLOCK', 'FORMULA') else {}
            words = re.findall(r'\b[а-яёА-ЯЁa-zA-Z0-9_]+\b', text)
            for word in words:
                if re.search(r'[а-яёА-ЯЁ]', word) and re.search(r'[a-zA-Z]', word):
                    if word in fixable:
                        report.propose_fix('homoglyph', f'Абзац {idx}: латинская подмена (гомоглиф) «{word}» заменена на «{fixable[word]}»')
                        continue
                    w_lower = word.lower()
                    if w_lower in LEGITIMATE_MIXED_TOKENS:
                        continue
                    # Допустимые физические/технические величины с индексами (Uвх, Rнагр, Cвых, k1вх)
                    if re.match(r'^[a-zA-Z]{1,2}\d*[а-яё]{1,4}$', word) or re.match(r'^[а-яё]{1,4}\d*[a-zA-Z]{1,2}$', word):
                        continue
                    report.add_warning(
                        f"Абзац {idx}: обнаружен подозрительный смешанный токен «{word}» "
                        "(смешение кириллицы и латиницы; проверьте написание)"
                    )

            # Сбор ссылок на источники в квадратных скобках вида [1], [1, 2], [1-3], [1, с. 47], [2; 3, с. 40-46] (СТО п. 7.8.2)
            cited_sources.update(extract_citation_sources(text))

        # Проверка единиц физических величин по ГОСТ 8.417 и п. 7.3.5 СТО
        if p_type.value not in ("CODE_BLOCK", "FORMULA") and zone.value in ("BODY", "APPENDIX"):
            m_sec = re.search(r'\b(\d+)\s*сек\.?\b', text, re.IGNORECASE)
            if m_sec and 'секунд' not in text.lower():
                report.add_warning(
                    f"Абзац {idx}: обнаружено устаревшее обозначение единицы времени «{m_sec.group(0)}» "
                    f"(п. 7.3.5 СТО, ГОСТ 8.417: следует использовать «с»)"
                )
            m_sq = re.search(r'\b(\d+)\s*(?:кв\.?\s*м\.?|куб\.?\s*м\.?|кв\.м|куб\.м)\b', text, re.IGNORECASE)
            if m_sq:
                report.add_warning(
                    f"Абзац {idx}: обнаружено устаревшее обозначение единицы площади/объема «{m_sq.group(0)}» "
                    f"(п. 7.3.5 СТО, ГОСТ 8.417: следует использовать «м²» / «м³»)"
                )
            if has_unit_spacing_issue(text):
                report.propose_fix('units',
                    f"Абзац {idx}: исправлено отделение числа от знака процента/единицы температуры "
                    "(СТО п. 7.3.5, ГОСТ 8.417: «70 %», «20 °C»; угловые градусы пишутся без пробела)"
                )

        # Сбор пунктов ручного оглавления в зоне TOC_ABBR и заголовков документа (СТО п. 6.4.1)
        if p_type.value == "STRUCTURAL_HEADING":
            current_structural_name = meta.get('title', text).upper()

        if zone.value == "TOC_ABBR" and any(k in current_structural_name for k in ['СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ']):
            m_toc = re.match(r'^(.*?)(?:\t|\.{2,}|…|\.\s\.\s\.)\s*(\d+)\s*$', text)
            if m_toc:
                t_title = m_toc.group(1).strip()
                if t_title and not any(k in t_title.upper() for k in ['СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ']):
                    manual_toc_entries.append((t_title, m_toc.group(2)))

        if p_type.value in ("HEADING_1", "HEADING_2", "HEADING_3", "HEADING_4", "STRUCTURAL_HEADING", "APPENDIX_HEADING"):
            if zone.value not in ("TITLE_ASSIGNMENT", "TOC_ABBR"):
                actual_headings.append((text, p_type.value))

        # 2. Проверка заголовков и подписей на запрещенные сокращения и точки в конце
        if p_type.value in ("HEADING_1", "HEADING_2", "HEADING_3", "HEADING_4", "TABLE_CAPTION", "FIGURE_CAPTION", "DRAWING_WITH_CAPTION"):
            if p_type.value == "HEADING_1" and zone.value == "BODY":
                m_h1 = re.match(r'^(?:Глава|Раздел)?\s*(\d+)', text, re.IGNORECASE)
                if m_h1:
                    section_numbers.append(m_h1.group(1))

            for abbr_pattern in FORBIDDEN_TITLE_ABBREVIATIONS:
                if re.search(abbr_pattern, text, re.IGNORECASE):
                    report.add_error(
                        f"Строка {idx} ('{text[:50]}...'): запрещенное сокращение в заголовке/подписи (СТО п. 7.3.3 запрещает сокращения в заголовках)"
                    )

            # Проверка точки в конце заголовка и подписей (п. 7.4.4, 7.4.9, 7.6.3, 7.7.3)
            if text.endswith('.'):
                if p_type.value == "TABLE_CAPTION":
                    report.propose_fix('table_period',
                        f"Строка {idx} ('{text[:50]}...'): точка в конце подписи таблицы (СТО п. 7.6.3: в конце названия таблицы точка не ставится) — автоматически удалена"
                    )
                elif p_type.value in ("FIGURE_CAPTION", "DRAWING_WITH_CAPTION"):
                    report.propose_fix('figure_period',
                        f"Строка {idx} ('{text[:50]}...'): точка в конце подписи рисунка (СТО п. 7.7.3: в конце подрисуночной подписи точка не ставится) — автоматически удалена"
                    )
                else:
                    report.propose_fix('heading_period',
                        f"Строка {idx} ('{text[:50]}...'): точка в конце заголовка (СТО п. 7.4.4, 7.4.9: заголовки без точки в конце) — автоматически удалена"
                    )

        # Проверка формул, идущих подряд без текста (СТО п. 7.5.8), и нумерации в Приложениях (СТО п. 7.5.4)
        if p_type.value == "FORMULA":
            m_fnum = re.search(r'\(([^)]+)\)\s*$', text)
            if m_fnum:
                f_num = m_fnum.group(1).strip()
                formula_numbers.append(f_num)
                if zone.value == "APPENDIX" or meta.get('in_appendix'):
                    app_let = meta.get('appendix_letter')
                    if app_let and not f_num.startswith(f"{app_let}."):
                        report.add_warning(
                            f"Строка {idx}: Формула ({f_num}) находится в Приложении {app_let}, "
                            f"но не содержит обозначения приложения (СТО п. 7.5.4 требует нумерацию вида «({app_let}.1)»)"
                        )

            next_p_type = None
            for next_i in range(idx, len(classified_items)):
                cand_p, cand_z, cand_pt, cand_m = classified_items[next_i]
                if cand_pt.value != "EMPTY" and cand_p.text.strip():
                    next_p_type = cand_pt.value
                    break
            if next_p_type == "FORMULA":
                f_expr = re.sub(r'\s*\((?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\)\s*$', '', text).strip()
                if not f_expr.endswith((',', ';')):
                    report.propose_fix('formula_comma',
                        f"Строка {idx}: формулы, следующие одна за другой и не разделенные текстом, разделены запятой (СТО п. 7.5.8)"
                    )

        # 3. Регистрация номеров таблиц и рисунков + проверка нумерации в Приложениях (п. 7.6.5, 7.7.6 СТО)
        if p_type.value == "TABLE_CAPTION":
            report.stats['tables_count'] += 1
            if not meta.get('title', '').strip():
                report.add_warning(f'Строка {idx}: необходимо добавить наименование таблицы {meta.get("prefix", "")} (СТО п. 7.6.3)')
            if 'prefix' in meta:
                t_num_match = re.search(r'(\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)', meta['prefix'])
                if t_num_match:
                    num_val = t_num_match.group(1)
                    table_numbers.append(num_val)
                    if zone.value == "APPENDIX" or meta.get('in_appendix'):
                        app_let = meta.get('appendix_letter')
                        if not re.match(r'^[А-ЯA-Z]\.\d+', num_val):
                            report.add_warning(
                                f"Строка {idx}: Таблица {num_val} находится в Приложении {app_let or ''}, "
                                f"но не содержит обозначения приложения! По п. 7.6.5 СТО таблицы каждого приложения "
                                f"нумеруются с добавлением буквы приложения (например: Таблица {app_let or 'А'}.1)"
                            )
                        elif app_let and num_val[0].upper() != app_let.upper():
                            report.add_warning(
                                f"Строка {idx}: Таблица {num_val} находится в Приложении {app_let}, "
                                f"но обозначена буквой «{num_val[0]}». Буква таблицы должна совпадать с буквой приложения (п. 7.6.5 СТО)"
                            )

        elif p_type.value in ("FIGURE_CAPTION", "DRAWING_WITH_CAPTION"):
            title = meta.get('title') or ''
            sheet = meta.get('sheet')
            expected = figure_caption_label(meta.get('number', '1'), title, sheet)
            if not title.strip() and sheet in (None, 1):
                report.add_warning(f'Строка {idx}: у рисунка отсутствует обязательное наименование (СТО п. 7.7.3)')
            elif figure_caption_text(p, drop_extra_sequences=False) != expected:
                report.propose_fix('figure_caption',
                    f'Строка {idx}: подпись рисунка приведена к формату «{expected}» '
                    '(СТО п. 7.7.3: «Рисунок N – Название», с заглавной буквы, без точки в конце)')
            if sheet is None or meta.get('number') not in figure_sheets:
                report.stats['figures_count'] += 1
            if 'number' in meta:
                num_val = meta['number']
                if sheet is None or num_val not in figure_sheets:
                    figure_numbers.append(num_val)
                if sheet is not None:
                    previous_sheet = figure_sheets.get(num_val, 0)
                    if sheet != previous_sheet + 1:
                        report.add_warning(f'Рисунок {num_val}: нарушена последовательность листов — после {previous_sheet} указан лист {sheet} (СТО п. 7.7.4)')
                    if sheet > 1 and title.strip():
                        report.add_warning(f'Рисунок {num_val}, лист {sheet}: на продолжении указывают номер рисунка и листа без повторения наименования (СТО п. 7.7.4)')
                    figure_sheets[num_val] = sheet
                if zone.value == "APPENDIX" or meta.get('in_appendix'):
                    app_let = meta.get('appendix_letter')
                    if not re.match(r'^[А-ЯA-Z]\.\d+', num_val):
                        report.add_warning(
                            f"Строка {idx}: Рисунок {num_val} находится в Приложении {app_let or ''}, "
                            f"но не содержит обозначения приложения! По п. 7.7.6 СТО рисунки каждого приложения "
                            f"нумеруются с добавлением буквы приложения (например: Рисунок {app_let or 'А'}.1)"
                        )
                    elif app_let and num_val[0].upper() != app_let.upper():
                        report.add_warning(
                            f"Строка {idx}: Рисунок {num_val} находится в Приложении {app_let}, "
                            f"но обозначен буквой «{num_val[0]}». Буква рисунка должна совпадать с буквой приложения (п. 7.7.6 СТО)"
                        )

        elif p_type.value == "APPENDIX_HEADING":
            letter = meta.get('letter', '')
            if letter:
                report.stats['appendices_count'] += 1
                appendix_letters.append(letter)
                if letter not in VALID_APPENDIX_LETTERS:
                    report.add_error(
                        f"Приложение '{letter}': недопустимая буква! СТО п. 7.10.2 исключает буквы Ё, З, Й, О, Ч, Ъ, Ы, Ь"
                    )

        # Подсчет и проверка источников в списке литературы (п. 7.8, 7.9, Приложение Т)
        if zone.value == "REFERENCES" and p_type.value not in ("STRUCTURAL_HEADING", "APPENDIX_SEPARATOR"):
            # Лист-разделитель ПРИЛОЖЕНИЯ не является источником (п. 7.10.8 СТО)
            if re.match(r'^\s*П\s*Р\s*И\s*Л\s*О\s*Ж\s*Е\s*Н\s*И\s*Я\s*$', text, re.IGNORECASE):
                continue

            report.stats['sources_count'] += 1

            # Проверка нумерации записи (п. 7.9.2 СТО: записи нумеруются арабскими цифрами)
            if source_labels.get(id(p._p)) is None and not re.match(r'^\s*(?:\[\d+\]|\d+[\.\)]\s+|\d+\s+)', text):
                report.add_warning(
                    f"Запись в списке источников («{text[:50]}...») не пронумерована (п. 7.9.2 СТО: записи нумеруются арабскими цифрами)"
                )

            for issue in bibliography_issues(text):
                report.add_warning(f'Источник в списке литературы («{text[:50]}...»): {issue}')

            # Проверка порядка иностранных источников (СТО п. 7.9.4: сначала на русском, затем на иностранных языках)
            clean_entry = re.sub(r'^\s*(?:\d+[\.\)]|\(?\d+\)|[-•*])\s*', '', text).strip()
            cyr_count = len(re.findall(r'[а-яёА-ЯЁ]', clean_entry))
            lat_count = len(re.findall(r'[a-zA-Z]', clean_entry))
            if lat_count > 5 and cyr_count == 0:
                saw_foreign_source = True
            elif saw_foreign_source and cyr_count > 5 and cyr_count > lat_count:
                if not foreign_order_warned:
                    report.add_warning(
                        "В Списке использованных источников обнаружены русскоязычные источники после иностранных "
                        "(СТО п. 7.9.4: иностранные источники должны располагаться в конце списка, после русскоязычных)"
                    )
                    foreign_order_warned = True

    # Проверка титульного листа на избыточные пустые строки
    if max_title_consecutive_empty >= 3:
        report.add_warning(
            f"На титульном листе обнаружено {max_title_consecutive_empty} пустых строк подряд. "
            "По СТО (Приложения Б–М) рекомендуется использовать абзацные интервалы (space_before / space_after) "
            "вместо множественных пустых строк (Enter)"
        )

    # Учет таблиц из объектной модели (исключая таблицы титульного листа и бланка задания)
    first_body_idx = None
    body_elm = getattr(doc, '_body', None)
    if body_elm is not None:
        body_oxml = body_elm._element
        for p_item, z_item, _, _ in classified_items:
            if z_item.value in ("TOC_ABBR", "BODY", "REFERENCES", "APPENDIX"):
                if p_item._p in body_oxml:
                    first_body_idx = body_oxml.index(p_item._p)
                    break

        body_tables_count = 0
        seen_cells = set()
        for table in doc.tables:
            if first_body_idx is not None and table._element in body_oxml:
                if body_oxml.index(table._element) < first_body_idx:
                    continue
            body_tables_count += 1
            # Проверка шапки и нумерованных формул внутри таблиц
            for r_idx, row in enumerate(table.rows):
                for cell in row.cells:
                    if cell._tc in seen_cells:
                        continue
                    seen_cells.add(cell._tc)
                    for p_cell in cell.paragraphs:
                        report._scope = p_cell._p
                        c_txt = read_visible_text(p_cell).strip()
                        if not c_txt:
                            continue
                        if has_unit_spacing_issue(c_txt):
                            report.propose_fix('units', 'Ячейка таблицы: исправлено отделение числа от знака процента/единицы температуры (ГОСТ 8.417)')
                        # СТО п. 7.6.8: в конце заголовков и подзаголовков таблиц точки не ставят
                        if r_idx == 0 and c_txt.endswith('.') and not re.search(r'\b(?:т\.д|т\.п|руб|г|с)\.$', c_txt):
                            report.add_warning(
                                f"В заголовке/подзаголовке графы таблицы («{c_txt}») стоит точка в конце "
                                f"(СТО п. 7.6.8: в конце заголовков и подзаголовков таблиц точки не ставят)"
                            )
                        # СТО п. 7.5.3: формулы внутри таблиц не нумеруются
                        m_f = re.search(r'\((?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)\)\s*$', c_txt)
                        if m_f and (has_omath(p_cell) or re.search(r'[=+\-*/<>^~]', c_txt)):
                            report.add_warning(
                                f"В ячейке таблицы обнаружена нумерованная формула «{c_txt}» "
                                f"(СТО п. 7.5.3: формулы внутри таблиц не нумеруются)"
                            )

        if body_tables_count > report.stats['tables_count']:
            report.stats['tables_count'] = body_tables_count
    elif len(doc.tables) > report.stats['tables_count']:
        report.stats['tables_count'] = len(doc.tables)

    # 4. Проверка обязательных ссылок в тексте (п. 7.6.7, 7.7.7)
    # Исключаем сами подписи таблиц/рисунков и титульный лист, чтобы исключить самосрабатывание
    text_corpus_for_refs = [read_visible_text(p) for p in reference_paragraphs(doc, classified_items)]
    ref_search_text = " ".join(text_corpus_for_refs)
    from .validation_helpers import citation_paragraphs
    cited_sources = set().union(*(extract_citation_sources(read_visible_text(p)) for p in citation_paragraphs(doc, classified_items)))

    for t_num in table_numbers:
        status, match_text = check_reference_in_text('tab', t_num, ref_search_text)
        if status == 'VALID':
            pass
        elif status == 'ABBREVIATION':
            report.add_warning(
                f"Найдена неформатная ссылка «{match_text}» на Таблицу {t_num} — "
                f"по п. 7.6.7 СТО следует писать полностью: «в соответствии с таблицей {t_num}» "
                f"или «в таблице {t_num}» без сокращения «табл.»"
            )
        elif status == 'INVERTED':
            report.add_warning(
                f"Найдена инвертированная ссылка «{match_text}» на Таблицу {t_num} — "
                f"по п. 7.6.7 СТО слово должно предшествовать номеру (например: «в таблице {t_num}»)"
            )
        else:
            report.add_warning(
                f"На Таблицу {t_num} не найдена ссылка в тексте документа (СТО п. 7.6.7 требует: «...представлены в таблице {t_num}»)"
            )

    for f_num in figure_numbers:
        status, match_text = check_reference_in_text('fig', f_num, ref_search_text)
        if status == 'VALID':
            pass
        elif status == 'ABBREVIATION':
            report.add_warning(
                f"Найдена неформатная ссылка «{match_text}» на Рисунок {f_num} — "
                f"по п. 7.7.7 СТО следует писать полностью: «в соответствии с рисунком {f_num}» "
                f"или «на рисунке {f_num}» без сокращения «рис.»"
            )
        elif status == 'INVERTED':
            report.add_warning(
                f"Найдена инвертированная ссылка «{match_text}» на Рисунок {f_num} — "
                f"по п. 7.7.7 СТО слово должно предшествовать номеру (например: «на рисунке {f_num}»)"
            )
        else:
            report.add_warning(
                f"На Рисунок {f_num} не найдена ссылка в тексте документа (СТО п. 7.7.7 требует: «...в соответствии с рисунком {f_num}»)"
            )

    # Проверка непрерывности и отсутствия дубликатов в нумерации (п. 7.4.11, 7.5.2, 7.6.5, 7.7.2 СТО)
    check_numbering_continuity(section_numbers, "Раздел", "7.4.11", report)
    check_numbering_continuity(table_numbers, "Таблица", "7.6.5", report)
    check_numbering_continuity(figure_numbers, "Рисунок", "7.7.2", report)
    check_numbering_continuity(formula_numbers, "Формула", "7.5.2", report)

    # Предупреждения об автоматически обнаруженных и подписанных таблицах и рисунках (п. 7.6.3, 7.7.3 СТО)
    for t_num in getattr(doc, '_uncaptioned_tables', []):
        report.add_warning(
            f"Обнаружена неподписанная таблица: автоматически присвоен номер \"Таблица {t_num}\" — "
            "необходимо добавить наименование таблицы (СТО п. 7.6.3)"
        )
        report.add_auto_fixed(f"Автоматически вставлена подпись \"Таблица {t_num}\" для неподписанной таблицы")

    for f_num in getattr(doc, '_uncaptioned_figures', []):
        report.add_warning(
            f"Обнаружен неподписанный рисунок: автоматически присвоен номер \"Рисунок {f_num}\" — "
            f"необходимо добавить наименование для Рисунка {f_num} (СТО п. 7.7.3)"
        )
        report.add_auto_fixed(f"Автоматически вставлена подпись \"Рисунок {f_num}\" для неподписанного рисунка")


    # Проверка ссылок на библиографические источники (п. 7.8.2, 7.8.4 СТО)
    if report.stats['sources_count'] > 0 or cited_sources:
        bad_refs = [n for n in cited_sources if n not in source_numbers] if all(n is not None for n in source_labels.values()) else []
        if bad_refs:
            report.add_error(
                f"В тексте документа обнаружена ссылка на несуществующий источник [{', '.join(str(n) for n in sorted(bad_refs))}], "
                f"но в Списке использованных источников всего {report.stats['sources_count']} наим. (битая ссылка)"
            )
        elif not cited_sources and report.stats['paragraphs_count'] > 10:
            report.add_warning(
                "В тексте документа не обнаружено ссылок на источники в квадратных скобках вида [N] "
                "(СТО п. 7.8.2: ссылки на использованные источники в тексте обязательны)"
            )

        # СТО п. 6.9.1, 7.8.4: в список включают только те источники, на которые есть ссылки в тексте
        if cited_sources:
            unused = source_numbers - cited_sources
            if unused:
                unused_sorted = sorted(unused)
                if len(unused_sorted) <= 5:
                    unused_str = ", ".join(f"[{u}]" for u in unused_sorted)
                else:
                    unused_str = f"[{unused_sorted[0]}], [{unused_sorted[1]}], ... (всего {len(unused_sorted)} наим.)"
                report.add_warning(
                    f"В Списке использованных источников есть источники без ссылок в тексте документа: {unused_str} "
                    f"(СТО п. 6.9.1, 7.8.4: все включенные в список источники должны иметь ссылки в тексте)"
                )

    # Проверка ссылок на приложения в тексте (СТО п. 7.10.2)
    body_paragraphs_text = [read_visible_text(p) for p in reference_paragraphs(doc, classified_items, include_appendix=False)]
    body_text_for_apps = " ".join(body_paragraphs_text)
    app_refs = extract_appendix_references(body_text_for_apps)
    for app_let in sorted(set(app_refs) - set(appendix_letters)):
        report.add_error(f'Ссылка на несуществующее приложение {app_let} (СТО п. 7.10.2)')
    if len(appendix_letters) != len(set(appendix_letters)):
        report.add_error('Обнаружены повторяющиеся обозначения приложений (СТО п. 7.10.2)')
    first_mentions = list(dict.fromkeys(letter for letter in app_refs if letter in appendix_letters))
    if first_mentions != [letter for letter in appendix_letters if letter in first_mentions]:
        report.add_warning('Порядок приложений не соответствует порядку первого упоминания в тексте (СТО п. 7.10.2)')
    for app_let in sorted(set(appendix_letters)):
        if not app_let or app_let not in VALID_APPENDIX_LETTERS:
            continue
        if app_let not in app_refs:
            report.add_warning(
                f"На Приложение {app_let} не найдена ссылка в основном тексте документа "
                f"(СТО п. 7.10.2: на каждое приложение в тексте должна быть ссылка вида «...приведено в приложении {app_let}»)"
            )

    for number in sorted(set(extract_formula_references(ref_search_text)) - set(formula_numbers)):
        report.add_error(f'Ссылка на несуществующую формулу ({number}) (СТО п. 7.5.6)')

    # Подсчет объема и содержательных элементов Введения (СТО п. 6.6)
    if not work_type or work_type in ('bachelor', 'master', 'specialist', 'kp', 'kr', 'nkr'):
        intro_paragraphs = []
        in_intro = False
        for p_item, z_item, pt_item, m_item in classified_items:
            if pt_item.value == "STRUCTURAL_HEADING" and 'ВВЕДЕНИЕ' in m_item.get('title', '').upper():
                in_intro = True
                continue
            if in_intro:
                if pt_item.value in ("STRUCTURAL_HEADING", "HEADING_1") or z_item.value in ("REFERENCES", "APPENDIX"):
                    in_intro = False
                elif pt_item.value != "EMPTY" and p_item.text.strip():
                    intro_paragraphs.append(p_item.text.strip())

        if intro_paragraphs:
            intro_text_all = " ".join(intro_paragraphs).lower()
            if 'актуальн' not in intro_text_all:
                report.add_warning("В разделе «ВВЕДЕНИЕ» не обнаружено обоснование актуальности темы (СТО п. 6.6)")
            if 'цель' not in intro_text_all or 'задач' not in intro_text_all:
                report.add_warning("В разделе «ВВЕДЕНИЕ» не обнаружены формулировки цели и задач работы (СТО п. 6.6)")
            if work_type in ('bachelor', 'master', 'specialist', 'nkr'):
                if 'объект' not in intro_text_all or 'предмет' not in intro_text_all:
                    report.add_warning("В разделе «ВВЕДЕНИЕ» выпускной квалификационной работы не указаны объект и предмет исследования (СТО п. 6.6)")

    # Проверка объема раздела «ЗАКЛЮЧЕНИЕ» (СТО п. 6.8)
    if work_type == 'spo':
        concl_paragraphs_count = 0
        in_concl = False
        for p_item, z_item, pt_item, m_item in classified_items:
            if pt_item.value == "STRUCTURAL_HEADING" and any(k in m_item.get('title', '').upper() for k in ['ЗАКЛЮЧЕНИЕ', 'ВЫВОДЫ', 'ВЫВОД']):
                in_concl = True
                continue
            if in_concl:
                if pt_item.value in ("STRUCTURAL_HEADING", "HEADING_1") or z_item.value in ("REFERENCES", "APPENDIX"):
                    in_concl = False
                elif pt_item.value != "EMPTY" and p_item.text.strip():
                    concl_paragraphs_count += 1

    # Проверка структуры Аннотации (СТО п. 6.3.3–6.3.6)
    annot_items = []
    in_annot = False
    for p_item, z_item, pt_item, m_item in classified_items:
        if pt_item.value == "STRUCTURAL_HEADING":
            t_upper = m_item.get('title', '').upper()
            if 'АННОТАЦИЯ' in t_upper or 'ABSTRACT' in t_upper:
                in_annot = True
                continue
            elif in_annot:
                break
        elif in_annot:
            if z_item.value in ("BODY", "REFERENCES", "APPENDIX"):
                break
            annot_items.append((p_item, pt_item))

    if annot_items:
        if not any(re.search(r'(?:работа|диссертация|записка)\s+(?:включает|содержит)|об[ъь]ем.*работ',
                             p.text, re.IGNORECASE) for p, _ in annot_items):
            report.add_warning('В аннотации не найдена итоговая строка об объеме работы, рисунках, таблицах, приложениях и источниках (СТО п. 6.3.5)')
        kw_found = False
        for p_item, pt_item in annot_items:
            t = p_item.text.strip()
            if not t:
                continue

            # Запрет рисунков, таблиц, формул в аннотации (СТО п. 6.3.4)
            if pt_item.value in ("FIGURE_CAPTION", "TABLE_CAPTION", "FORMULA", "DRAWING_WITH_CAPTION") or \
               has_drawing(p_item) or has_omath(p_item):
                report.add_warning("В Аннотации обнаружены рисунки, таблицы или формулы (СТО п. 6.3.4: в тексте аннотации не допускается приводить рисунки, таблицы, формулы)")

            # Запрет ссылок на литературу вида [N] (СТО п. 6.3.4)
            if re.search(r'\[\d+(?:[,\s–-]+\d+)*\]', t):
                report.add_warning(
                    f"В Аннотации обнаружена ссылка на литературу «{t[:40]}...» "
                    "(СТО п. 6.3.4: в тексте аннотации не допускаются ссылки на использованные источники)"
                )

            # Проверка ключевых слов (СТО п. 6.3.5)
            m_kw = re.search(r'ключевые\s+слова\s*[:—–-]?\s*(.*)', t, re.IGNORECASE)
            if m_kw:
                kw_found = True
                kw_str = m_kw.group(1).strip().rstrip('.')
                if kw_str:
                    keywords = [w.strip() for w in re.split(r'[,;]', kw_str) if w.strip()]
                    if len(keywords) < 5 or len(keywords) > 10:
                        report.add_warning(
                            f"В Аннотации приведено {len(keywords)} ключевых слов "
                            f"(СТО п. 6.3.5: приводят от 5 до 10 ключевых слов через запятую)"
                        )
                    cap_words = [w for w in keywords if w and w[0].isupper() and not w.isupper() and len(w) > 2]
                    if len(cap_words) >= 3:
                        report.add_warning(
                            f"Ключевые слова в Аннотации ({', '.join(cap_words[:3])}...) написаны с прописной буквы "
                            "(СТО п. 6.3.5: ключевые слова приводят строчными буквами)"
                        )

        if not kw_found and any(p.text.strip() for p, _ in annot_items):
            report.add_warning("В Аннотации не найдена обязательная строка «Ключевые слова: ...» (СТО п. 6.3.5)")

    # Проверка Перечня сокращений (СТО п. 6.5.1, 6.5.4, 7.3.3)
    abbr_items = []
    in_abbr = False
    for p_item, z_item, pt_item, m_item in classified_items:
        if pt_item.value == "STRUCTURAL_HEADING":
            t_upper = m_item.get('title', '').upper()
            if any(k in t_upper for k in ['СОКРАЩЕНИЙ', 'ОБОЗНАЧЕНИЙ', 'УСЛОВНЫХ']):
                in_abbr = True
                continue
            elif in_abbr:
                break
        elif in_abbr:
            if z_item.value in ("BODY", "REFERENCES", "APPENDIX"):
                break
            abbr_items.append(p_item)

    if abbr_items:
        abbr_lines = [p.text.strip() for p in abbr_items if p.text.strip()]
        if 0 < len(abbr_lines) < 3:
            report.add_warning(
                f"В Перечне сокращений всего {len(abbr_lines)} элемента(ов) "
                f"(СТО п. 6.5.3: перечень составляют при наличии не менее 3 сокращений/обозначений)"
            )

        abbr_keys = []
        for line in abbr_lines:
            if line.endswith(('.', ';', ',')):
                report.add_warning(
                    f"Строка перечня сокращений «{line[:40]}...» заканчивается знаком препинания "
                    "(СТО п. 7.3.3: строки перечня располагаются без знаков препинания в конце)"
                )
            parts = re.split(r'[-—–\t:]', line, maxsplit=1)
            if parts and parts[0].strip():
                abbr_keys.append(parts[0].strip())

        def russian_sort_key(s):
            return s.upper().replace('Ё', 'Е\u0301')

        for i in range(1, len(abbr_keys)):
            prev_k = abbr_keys[i - 1]
            curr_k = abbr_keys[i]
            if russian_sort_key(curr_k) < russian_sort_key(prev_k):
                report.add_warning(
                    f"Нарушен алфавитный порядок в Перечне сокращений: «{curr_k}» следует после «{prev_k}» (СТО п. 6.5.4)"
                )
                break

        abbr_start_idx = None
        intro_start_idx = None
        for c_i, (_, _, pt_item, m_item) in enumerate(classified_items):
            if pt_item.value == "STRUCTURAL_HEADING":
                t_upper = m_item.get('title', '').upper()
                if any(k in t_upper for k in ['СОКРАЩЕНИЙ', 'ОБОЗНАЧЕНИЙ', 'УСЛОВНЫХ']):
                    if abbr_start_idx is None:
                        abbr_start_idx = c_i
                elif 'ВВЕДЕНИЕ' in t_upper:
                    if intro_start_idx is None:
                        intro_start_idx = c_i
        if abbr_start_idx is not None and intro_start_idx is not None and abbr_start_idx > intro_start_idx:
            report.add_warning("Перечень сокращений расположен после Введения (СТО п. 6.5.1: перечень сокращений размещают перед введением)")

    # 5. Проверка структуры работы по Таблице 5.1 СТО
    if work_type and work_type in REQUIRED_STRUCTURE_BY_WORK_TYPE:
        w_info = REQUIRED_STRUCTURE_BY_WORK_TYPE[work_type]
        req_list = w_info.get('required', [])
        rec_list = w_info.get('recommended', [])

        found_elements = set()
        for _, z, p_t, m in classified_items:
            if p_t.value == "STRUCTURAL_HEADING":
                t = m.get('title', '').upper()
                if 'ВВЕДЕНИЕ' in t:
                    found_elements.add('ВВЕДЕНИЕ')
                if 'ЗАКЛЮЧЕНИЕ' in t or 'ВЫВОД' in t or 'ВЫВОДЫ' in t:
                    found_elements.add('ЗАКЛЮЧЕНИЕ')
                if 'АННОТАЦИЯ' in t or 'ABSTRACT' in t:
                    found_elements.add('АННОТАЦИЯ')
                if 'СОДЕРЖАНИЕ' in t or 'ОГЛАВЛЕНИЕ' in t:
                    found_elements.add('СОДЕРЖАНИЕ')
                if 'СПИСОК' in t and ('ИСТОЧНИК' in t or 'ЛИТЕРАТУР' in t):
                    found_elements.add('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
            elif p_t.value in ("HEADING_1", "HEADING_2", "HEADING_3", "HEADING_4") and z.value == "BODY":
                found_elements.add('ОСНОВНАЯ ЧАСТЬ')
            elif p_t.value == "APPENDIX_HEADING" or z.value == "APPENDIX":
                found_elements.add('ПРИЛОЖЕНИЯ')

        for req in req_list:
            if req not in found_elements:
                report.add_error(
                    f"Структура «{w_info['name']}» (СТО Таблица 5.1): отсутствует обязательный элемент «{req}»!"
                )
        for rec in rec_list:
            if rec not in found_elements:
                report.add_warning(
                    f"Структура «{w_info['name']}» (СТО Таблица 5.1): рекомендуется включить структурный элемент «{rec}»"
                )

    # 6. Проверка на возможное сканирование страниц вместо текста
    total_words = sum(len(t.split()) for t in full_text_corpus)
    drawings_count = len(safe_xpath(getattr(doc, '_element', None), './/w:drawing | .//w:pict'))
    if total_words < 100 and drawings_count >= 3:
        report.add_warning(
            f"В документе крайне мало печатного текста ({total_words} слов), но обнаружено {drawings_count} графических элементов. "
            "Внимание: если страницы вставлены как изображения (сканы), документ не пройдет нормоконтроль!"
        )

    # 8. Проверка соответствия ручного оглавления реальным заголовкам (СТО п. 6.4.1)
    if manual_toc_entries:
        def norm_title(s: str) -> str:
            return normalize_title(s)

        toc_norms = [norm_title(t[0]) for t in manual_toc_entries]

        # Проверяем основные заголовки текста (главы 1 уровня, введение, заключение, список источников)
        for h_text, h_type in actual_headings:
            h_norm = norm_title(h_text)
            if not h_norm:
                continue
            if h_type in ("HEADING_1", "HEADING_2", "HEADING_3", "HEADING_4", "STRUCTURAL_HEADING", "APPENDIX_HEADING"):
                if any(k in h_text.upper() for k in ['АННОТАЦИЯ', 'ABSTRACT', 'СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ']):
                    continue
                matched = h_norm in toc_norms
                if not matched:
                    report.add_warning(
                        f"Раздел «{h_text[:60]}» присутствует в тексте документа, но не найден в содержании "
                        f"(СТО п. 6.4.1: содержание должно включать все разделы работы)"
                    )

        # Проверяем пункты оглавления, чтобы не было несуществующих разделов
        doc_norms = [norm_title(h[0]) for h in actual_headings]
        for t_title, _ in manual_toc_entries:
            t_norm = norm_title(t_title)
            if not t_norm:
                continue
            matched = t_norm in doc_norms
            if not matched:
                report.add_warning(
                    f"Пункт оглавления «{t_title[:60]}» не найден среди заголовков в тексте документа "
                    f"(СТО п. 6.4.1: наименования в содержании должны точно соответствовать заголовкам в тексте)"
                )

        matched_order = [doc_norms.index(title) for title in toc_norms if title in doc_norms]
        if matched_order != sorted(matched_order):
            report.add_warning('Порядок пунктов содержания не соответствует порядку заголовков в тексте (СТО п. 6.4.1)')
        if len(toc_norms) != len(set(toc_norms)):
            report.add_warning('В содержании обнаружены повторяющиеся пункты; проверьте номера и заголовки (СТО п. 6.4.1)')

    from .formula_checks import check_formula_definitions
    check_formula_definitions(classified_items, report)
    from .figure_checks import check_figure_blocks
    check_figure_blocks(classified_items, report)
    from .decorations import decoration_nodes
    has_decorations = next(decoration_nodes(doc), None) is not None
    report.set_check('Оформление выделений', 'needs_review' if has_decorations else 'checked',
                     'Проверены фон, маркер и посторонние эффекты текста; полужирный и курсив допускаются п. 7.1.2.')
    if has_decorations:
        report.add_warning('В документе есть фоновая заливка, цветной маркер или посторонние эффекты оформления')
    report.set_check('Фактическая вёрстка Word', 'not_checked', 'Нужно открыть результат через установленный Microsoft Word.')
    return report
