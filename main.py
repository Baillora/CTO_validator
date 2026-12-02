"""
CLI-интерфейс для автоматического оформления документов по стандарту СТО 7.5.04–2019
(СибГУ им. М.Ф. Решетнева)
Поддерживает как одиночную обработку файлов, так и пакетную обработку всей папки (--batch).
"""
import sys
import argparse
import os
import glob
import re
import json
from itertools import combinations
from typing import List, Dict, Any, Optional

# Русификация сообщений и заголовков argparse
_ARGPARSE_RU = {
    'usage: ': 'Использование: ',
    'positional arguments': 'Позиционные аргументы',
    'options': 'Опции',
    'optional arguments': 'Опции',
    'show this help message and exit': 'Показать эту справку и выйти',
    "show program's version number and exit": 'Показать версию программы и выйти',
    'the following arguments are required: %s': 'Обязательные аргументы: %s',
    'unrecognized arguments: %s': 'Нераспознанные аргументы: %s',
    'invalid choice: %(value)r (choose from %(choices)s)': 'Недопустимый выбор: %(value)r (выберите из %(choices)s)',
    'expected one argument': 'Ожидается один аргумент',
    'expected at least one argument': 'Ожидается как минимум один аргумент',
    'expected at most one argument': 'Ожидается не более одного аргумента',
    '%(prog)s: error: %(message)s\n': '%(prog)s: ошибка: %(message)s\n',
    '%(prog)s: warning: %(message)s\n': '%(prog)s: предупреждение: %(message)s\n',
    'argument %(argument_name)s: %(message)s': 'Параметр %(argument_name)s: %(message)s',
    'one of the arguments %s is required': 'Обязателен один из аргументов: %s',
    'not allowed with argument %s': 'не разрешено с аргументом %s',
}
_orig_argparse_gettext = getattr(argparse, '_', lambda s: s)
argparse._ = lambda s: _ARGPARSE_RU.get(s, _orig_argparse_gettext(s))

# Гарантируем корректный импорт пакета sto при запуске из любого каталога
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from sto import __version__
from sto import config as cfg
from sto.updater import check_for_updates, start_update_check
from sto.formatter import process_docx_document
from sto.colors import (
    enable_ansi_support,
    colorize_report_text,
    red,
    green,
    yellow,
    cyan,
    bold,
    debug,
    debug_exception,
)
from sto.bibliography import (
    interactive_bibliography_cli,
    create_bibliography_docx,
    export_bibliography_txt,
    sort_bibliography,
    clean_spaces,
)

_ANSI_AVAILABLE = enable_ansi_support()


def print_debug_startup():
    debug(f'СТО {__version__}; Python {sys.version}')
    debug(f'Рабочий каталог: {os.getcwd()}')
    debug(f'_MEIPASS: {getattr(sys, "_MEIPASS", "не используется")}')
    debug(f'ANSI инициализирован: {_ANSI_AVAILABLE}')
    if sys.platform != 'win32':
        debug('Word.Application: COM недоступен на этой платформе')
        return
    try:
        import pythoncom
        import pywintypes
        pythoncom.CoInitialize()
        try:
            pywintypes.IID('Word.Application')
            debug('Word.Application: COM-сервер зарегистрирован; запуск Word не проверялся')
        finally:
            pythoncom.CoUninitialize()
    except Exception:
        debug('Word.Application: не удалось подтвердить регистрацию COM-сервера')
        debug_exception()


def print_update_notice(info):
    print(yellow(f'\n[!] Доступна новая версия программы: {info.latest_version} (текущая: v{__version__})'))
    print(green(f'    Скачать обновление: {info.html_url}'))



def _path_key(path):
    """Сравнение назначений с учётом симлинков и регистра файлов на Windows."""
    return os.path.realpath(os.path.abspath(path)).casefold()


def _check_document_paths(input_path, output_path, report_path):
    """Проверяет совпадения назначений до записи, включая жёсткие ссылки."""
    paths = (input_path, output_path, report_path)
    resolved = {path: os.path.normcase(os.path.realpath(path)) for path in paths}
    for first, second in combinations(paths, 2):
        same = resolved[first] == resolved[second]
        if not same:
            try:
                same = os.path.samefile(first, second)
            except FileNotFoundError:
                pass
        if same:
            raise ValueError(f'Совпадают пути исходного DOCX, результата или отчёта («{first}» и «{second}»)')


def discover_docx_files(dir_path: str, excluded_dirs=None) -> List[str]:
    """
    Находит все .docx файлы в директории, исключая временные файлы Word (~$)
    и ранее обработанные файлы (_СТО.docx, _new.docx).
    """
    found = []
    excluded = {_path_key(path) for path in (excluded_dirs or [])}
    for root, dirs, files in os.walk(dir_path):
        if _path_key(root) in excluded:
            dirs[:] = []
            continue
        dirs[:] = sorted(name for name in dirs if _path_key(os.path.join(root, name)) not in excluded)
        for f in sorted(files):
            if f.lower().endswith('.docx') and not f.startswith('~$'):
                # Пропускаем уже готовые файлы результатов
                if f.casefold().endswith(('_сто.docx', '_new.docx')):
                    continue
                found.append(os.path.join(root, f))
    return found


def process_single_file(
    input_path: str,
    output_path: str,
    report_path: str,
    work_type: str = None,
    update_word: bool = True,
    shrink_tables: bool = False,
    keep_table_header_bold: bool = False,
    replace_title: str = None,
    project_info: dict = None,
    inline_figures: bool = False,
    project_frame: str = 'standard',
    project_standard: str = 'eskd',
    bib_reorder: str = None,
    title_info: dict = None,
    complex_tables: bool = False,
    fit_title: bool = False,
    renumber_appendices: bool = False,
    figure_layout: dict = None,
    auto_layout: bool = True
) -> Dict[str, Any]:
    """
    Обрабатывает один документ DOCX с перехватом PermissionError и экспортом отчета.
    """
    result = {
        'input_path': input_path,
        'output_path': output_path,
        'report_path': report_path,
        'success': False,
        'errors_count': 0,
        'warnings_count': 0,
        'errors': [],
        'warnings': [],
        'exception': None
    }

    try:
        _check_document_paths(input_path, output_path, report_path)
        report = process_docx_document(
            input_path,
            output_path,
            work_type=work_type,
            update_word=update_word,
            shrink_tables=shrink_tables,
            keep_table_header_bold=keep_table_header_bold,
            replace_title=replace_title,
            project_info=project_info,
            inline_figures=inline_figures,
            project_frame=project_frame,
            project_standard=project_standard,
            bib_reorder=bib_reorder,
            title_info=title_info,
            complex_tables=complex_tables,
            fit_title=fit_title,
            renumber_appendices=renumber_appendices,
            figure_layout=figure_layout,
            auto_layout=auto_layout
        )
        report.save_to_file(report_path)
        result['success'] = True
        result['errors_count'] = len(report.errors)
        result['warnings_count'] = len(report.warnings) + len(report.pending_fixes)
        result['errors'] = report.errors
        result['warnings'] = report.warnings + report.pending_fixes
        result['report_obj'] = report

    except PermissionError:
        # Если файл открыт в MS Word
        debug_exception()
        base, ext = os.path.splitext(output_path)
        alt_output = f"{base}_new{ext}"
        alt_report = f"{base}_new_report.txt"
        try:
            _check_document_paths(input_path, alt_output, alt_report)
            report = process_docx_document(
                input_path,
                alt_output,
                work_type=work_type,
                update_word=update_word,
                shrink_tables=shrink_tables,
                keep_table_header_bold=keep_table_header_bold,
                replace_title=replace_title,
                project_info=project_info,
                inline_figures=inline_figures,
                project_frame=project_frame,
                project_standard=project_standard,
                bib_reorder=bib_reorder,
                title_info=title_info,
                complex_tables=complex_tables,
                fit_title=fit_title,
                renumber_appendices=renumber_appendices,
                figure_layout=figure_layout,
                auto_layout=auto_layout
            )
            report.save_to_file(alt_report)
            result['output_path'] = alt_output
            result['report_path'] = alt_report
            result['success'] = True
            result['errors_count'] = len(report.errors)
            result['warnings_count'] = len(report.warnings) + len(report.pending_fixes)
            result['errors'] = report.errors
            result['warnings'] = report.warnings + report.pending_fixes
            result['report_obj'] = report
        except Exception as e2:
            debug_exception()
            result['exception'] = f"Файл заблокирован в MS Word: {e2}"
    except Exception as e:
        debug_exception()
        result['exception'] = str(e)

    return result


def process_batch(
    folder_path: str,
    output_dir: str = None,
    work_type: str = None,
    update_word: bool = True,
    shrink_tables: bool = False,
    keep_table_header_bold: bool = False,
    replace_title: str = None,
    project_info: dict = None,
    inline_figures: bool = False,
    project_frame: str = 'standard',
    project_standard: str = 'eskd',
    bib_reorder: str = None,
    title_info: dict = None,
    complex_tables: bool = False,
    fit_title: bool = False,
    renumber_appendices: bool = False,
    figure_layout: dict = None,
    auto_layout: bool = True,
    *,
    outputs=None
) -> bool:
    """
    Выполняет пакетную обработку всех документов DOCX в указанной папке
    и формирует сводный отчет (batch_summary_СТО_report.txt).
    Возвращает False при сбое чтения/записи хотя бы одного файла; замечания
    нормоконтроля в успешно созданном документе не считаются сбоем обработки.
    """
    if not os.path.isdir(folder_path):
        print(f"\n[!] Каталог '{folder_path}' не найден или не является папкой.")
        return False
    excluded = [output_dir] if output_dir and _path_key(output_dir) != _path_key(folder_path) else []
    docx_files = discover_docx_files(folder_path, excluded_dirs=excluded)
    if not docx_files:
        print(f"\n[!] В папке '{folder_path}' не найдено файлов .docx для обработки.")
        return False

    # Проверяем назначения до первой записи; одноимённые документы сохраняем
    # в тех же относительных подпапках внутри выходного каталога.
    summary_path = os.path.join(output_dir if output_dir else folder_path, 'batch_summary_СТО_report.txt')
    jobs, destinations = [], {_path_key(summary_path)}
    inputs = {_path_key(path) for path in docx_files}
    if destinations & inputs:
        print('\n[!] Путь сводного отчета совпадает с исходным файлом. Обработка отменена.')
        return False
    for file_path in docx_files:
        relative = os.path.relpath(file_path, folder_path)
        base, ext = os.path.splitext(os.path.join(output_dir, relative) if output_dir else file_path)
        out_file, rep_file = f'{base}_СТО{ext}', f'{base}_СТО_report.txt'
        keys = {_path_key(out_file), _path_key(rep_file)}
        if len(keys) != 2 or keys & (destinations | inputs):
            print(f"\n[!] Совпадают пути исходных файлов или результатов: {relative}. Обработка отменена.")
            return False
        destinations.update(keys)
        jobs.append((file_path, relative, out_file, rep_file))

    print(f"\n[>] СТО 7.5.04–2019 Нормоконтроль и оформление v{__version__} (СибГУ)")
    print(f"[>] Запуск пакетной обработки DOCX")
    print(f"[>] Каталог: {folder_path}")
    print(f"[>] Найдено документов: {len(docx_files)}")
    if work_type:
        print(f"[>] Валидация структуры по Таблице 5.1: {work_type}")
    if replace_title:
        print(f"[>] Замена титульных листов на шаблон: {replace_title}")
    print("-" * 75)

    batch_results = []

    for i, (file_path, rel_name, out_file, rep_file) in enumerate(jobs, start=1):
        print(f"[{i}/{len(docx_files)}] Обработка: {rel_name} ...", end=" ", flush=True)

        res = process_single_file(
            file_path,
            out_file,
            rep_file,
            work_type=work_type,
            update_word=update_word,
            shrink_tables=shrink_tables,
            keep_table_header_bold=keep_table_header_bold,
            replace_title=replace_title,
            project_info=project_info,
            inline_figures=inline_figures,
            project_frame=project_frame,
            project_standard=project_standard,
            bib_reorder=bib_reorder,
            title_info=title_info,
            complex_tables=complex_tables,
            fit_title=fit_title,
            renumber_appendices=renumber_appendices,
            figure_layout=figure_layout,
            auto_layout=auto_layout
        )
        batch_results.append(res)

        if res['success']:
            if res['errors_count'] > 0:
                print(f"{red('[!]')} Ошибок: {res['errors_count']}, Предупр.: {res['warnings_count']}")
            else:
                print(f"{green('[OK]')} Предупр.: {res['warnings_count']}")
        else:
            print(f"{red('[ОШИБКА]')} {res['exception']}")

    # Формирование сводного отчета
    lines = []
    lines.append("=" * 75)
    lines.append("СВОДНЫЙ ОТЧЕТ ПАКЕТНОЙ ОБРАБОТКИ ДОКУМЕНТОВ (СТО 7.5.04–2019 / СибГУ)")
    lines.append("=" * 75)
    lines.append(f"Каталог: {folder_path}")
    lines.append(f"Всего документов: {len(docx_files)}")
    success_count = sum(1 for r in batch_results if r['success'])
    clean_count = sum(1 for r in batch_results if r['success'] and r['errors_count'] == 0 and r['warnings_count'] == 0)
    lines.append(f"Успешно обработано: {success_count} из {len(docx_files)}")
    lines.append(f"Идеально оформленных работ: {clean_count}")
    lines.append("-" * 75)
    lines.append(f"{'№':<3} | {'Имя файла':<35} | {'Ошибок':<7} | {'Предупр.':<8} | {'Статус'}")
    lines.append("-" * 75)

    for i, r in enumerate(batch_results, start=1):
        f_name = os.path.relpath(r['input_path'], folder_path)
        if r['success']:
            if r['errors_count'] > 0:
                status = "Критические несоответствия"
            elif r['warnings_count'] > 0:
                status = "Есть рекомендации"
            else:
                status = "Идеально (OK)"
        else:
            status = f"Сбой: {r['exception'][:20]}"

        lines.append(f"{i:<3} | {f_name:<35} | {r['errors_count']:<7} | {r['warnings_count']:<8} | {status}")

    lines.append("=" * 75)
    lines.append("Подробные индивидуальные отчеты по каждому документу сохранены рядом с файлами _СТО.docx.")
    lines.append("=" * 75)

    summary_text = "\n".join(lines)
    try:
        os.makedirs(os.path.dirname(os.path.abspath(summary_path)), exist_ok=True)
        with open(summary_path, 'w', encoding='utf-8') as f:
            f.write(summary_text + "\n")
    except OSError as exc:
        debug_exception()
        print(f"\n[!] Не удалось сохранить сводный пакетный отчет: {exc}")
        return False

    print("\n" + colorize_report_text(summary_text))
    print(f"\n{green('✓')} Сводный пакетный отчет сохранен в: {summary_path}\n")
    if outputs is not None:
        outputs['report'] = os.path.abspath(summary_path)
    return success_count == len(docx_files)


def interactive_main_menu():
    """
    Главное интерактивное меню при запуске программы без аргументов.
    Позволяет выбрать режим работы:
      1) Валидатор и автоформатирование документов DOCX
      2) Генератор списка литературы по СТО (ГОСТ Р 7.0.100–2018)
      0) Выход
    """
    if hasattr(sys.stdout, 'reconfigure'):
        try:
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            debug_exception()
            pass

    update_started = False
    while True:
        print("=" * 75)
        print(cyan(bold("   СТО 7.5.04–2019: АВТОМАТИЗАЦИЯ И НОРМОКОНТРОЛЬ ДОКУМЕНТОВ")))
        print(cyan(f"   Версия: {__version__} | СибГУ им. М.Ф. Решетнева"))
        print("=" * 75)
        if not update_started:
            start_update_check(print_update_notice)
            update_started = True
        print("\nВыберите режим работы:")
        print(f"  {cyan(bold('[1]'))} Валидатор и автоформатирование документов DOCX")
        print(f"  {cyan(bold('[2]'))} Генератор списка литературы по СТО (ГОСТ Р 7.0.100–2018)")
        print(f"  {cyan(bold('[0]'))} Выход")

        try:
            choice = input("\nВаш выбор [1, 2, 0, по умолчанию 1]: ").strip()
        except (KeyboardInterrupt, EOFError):
            debug_exception()
            print("\nВыход из программы.")
            return

        if choice in ('2', 'bib', 'b', 'литература', 'лит'):
            interactive_bibliography_cli()
            break
        elif choice in ('0', 'q', 'exit', 'quit', 'выход'):
            print("\nВыход из программы.")
            return
        else:
            interactive_mode()
            break


def interactive_mode():
    """
    Интерактивный пошаговый мастер (запускается при старте без аргументов или двойном клике).
    """
    if hasattr(sys.stdout, 'reconfigure'):
        try:
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            debug_exception()
            pass

    print("=" * 75)
    print(cyan(bold("   СТО 7.5.04–2019: АВТОМАТИЧЕСКИЙ НОРМОКОНТРОЛЬ И ОФОРМЛЕНИЕ DOCX")))
    print(cyan(f"   Версия: {__version__} | СибГУ им. М.Ф. Решетнева"))
    print("=" * 75)
    print(f"\n{bold('[ИНТЕРАКТИВНЫЙ РЕЖИМ]')}")
    print("Подсказка: вы можете просто перетащить файл или папку мышью в это окно.\n")

    while True:
        try:
            raw_input = input("1. Введите путь к .docx файлу или папке (или 'q' для выхода): ").strip()
        except (KeyboardInterrupt, EOFError):
            debug_exception()
            print("\nВыход.")
            return

        cleaned = raw_input.strip('"').strip("'")
        if not cleaned:
            print(f"   {red('[!]')} Путь не может быть пустым. Попробуйте еще раз.\n")
            continue
        if cleaned.lower() in ('q', 'quit', 'exit', 'выход'):
            return

        target_input = os.path.abspath(cleaned)
        if not os.path.exists(target_input):
            print(f"   {red('[!]')} Путь '{target_input}' не найден. Проверьте правильность.\n")
            continue
        break

    is_dir = os.path.isdir(target_input)

    # 2. Меню типа работы
    print("\n2. Выберите тип работы для проверки структуры по Таблице 5.1 СТО:")
    print(f"   {cyan(bold('[1]'))} ВКР бакалавра (bachelor)")
    print(f"   {cyan(bold('[2]'))} Магистерская диссертация (master)")
    print(f"   {cyan(bold('[3]'))} Дипломная работа / специалитет (specialist)")
    print(f"   {cyan(bold('[4]'))} Курсовой проект (kp)")
    print(f"   {cyan(bold('[5]'))} Курсовая работа (kr)")
    print(f"   {cyan(bold('[6]'))} Дневник-отчет практики (report / practice)")
    print(f"   {cyan(bold('[7]'))} Отчет о НИР (nir)")
    print(f"   {cyan(bold('[8]'))} Реферат (referat)")
    print(f"   {cyan(bold('[9]'))} Контрольная работа (control)")
    print(f"   {cyan(bold('[10]'))} Расчетно-графическая работа / РГР (rgr)")
    print(f"   {cyan(bold('[11]'))} Эссе (esse)")
    print(f"   {cyan(bold('[12]'))} Лабораторная / практическая работа (lab)")
    print(f"   {cyan(bold('[13]'))} ВКР СПО (дипломный проект / работа) (spo)")
    print(f"   {cyan(bold('[14]'))} Научный доклад об основных результатах НКР (nkr)")
    print(f"   {cyan(bold('[15]'))} Дипломный проект с рамками ЕСКД (dp)")
    print(f"   {cyan(bold('[16]'))} НКР (диссертация) (nkr_dissertation)")
    print(f"   {cyan(bold('[0]'))} Без валидации структуры по типам / общее оформление")

    type_mapping = {
        '1': 'bachelor',
        '2': 'master',
        '3': 'specialist',
        '15': 'dp',
        '4': 'kp',
        '5': 'kr',
        '6': 'practice',
        '7': 'nir',
        '8': 'referat',
        '9': 'control',
        '10': 'rgr',
        '11': 'esse',
        '12': 'lab',
        '13': 'spo',
        '14': 'nkr',
        '16': 'nkr_dissertation',
        '0': None,
        '': None
    }

    try:
        t_choice = input("   Ваш выбор [0-16, по умолчанию 0]: ").strip()
    except (KeyboardInterrupt, EOFError):
        debug_exception()
        return
    work_type = type_mapping.get(t_choice, None)

    # 3. Замена титульного листа
    replace_title = None
    if work_type:
        try:
            rt_choice = input(f"\n3. Заменить титульный лист на эталонный по СТО ({work_type})? [y/N]: ").strip().lower()
            if rt_choice in ('y', 'yes', 'да', 'д'):
                replace_title = work_type
        except (KeyboardInterrupt, EOFError):
            debug_exception()
            return

    title_info = None
    if replace_title:
        from sto.title_info import load_title_info
        while True:
            try:
                info_path = input("   JSON с реквизитами титула [Enter — без файла]: ").strip().strip('"').strip("'")
                if info_path:
                    title_info = load_title_info(info_path)
                break
            except (OSError, ValueError) as error:
                print(f"[!] Не удалось прочитать реквизиты: {error}")
            except (KeyboardInterrupt, EOFError):
                return

    # 4. Сжатие таблиц до 10 пт
    shrink_tables = False
    try:
        st_choice = input("\n4. Сжимать шрифт широких таблиц до 10 пт? [y/N]: ").strip().lower()
        shrink_tables = st_choice in ('y', 'yes', 'да', 'д')
    except (KeyboardInterrupt, EOFError):
        debug_exception()
        return

    # 5. Обновление полей через Word
    try:
        up_choice = input("\n5. Обновить поля и оглавление через MS Word в фоне? [Y/n, по умолчанию Y]: ").strip().lower()
    except (KeyboardInterrupt, EOFError):
        debug_exception()
        return
    update_word = up_choice not in ('n', 'no', 'нет', 'н', 'false')

    # 6. Выходной путь
    output_path = None
    if not is_dir:
        base, ext = os.path.splitext(target_input)
        default_out = f"{base}_СТО{ext}"
        try:
            custom_out = input(f"\n6. Путь для сохранения результата [Enter для '{os.path.basename(default_out)}']: ").strip().strip('"').strip("'")
        except (KeyboardInterrupt, EOFError):
            debug_exception()
            return
        output_path = os.path.abspath(custom_out) if custom_out else default_out
    else:
        try:
            custom_out = input(f"\n6. Папка для сохранения результатов [Enter для сохранения рядом с исходными]: ").strip().strip('"').strip("'")
        except (KeyboardInterrupt, EOFError):
            debug_exception()
            return
        output_path = os.path.abspath(custom_out) if custom_out else None

    print("\n" + "=" * 75)
    print("Запуск обработки...")
    print("=" * 75)

    try:
        if is_dir:
            process_batch(
                target_input,
                output_dir=output_path,
                work_type=work_type,
                update_word=update_word,
                shrink_tables=shrink_tables,
                replace_title=replace_title,
                title_info=title_info
            )
        else:
            base, ext = os.path.splitext(output_path)
            rep_path = f"{base}_report.txt"
            res = process_single_file(
                target_input,
                output_path,
                rep_path,
                work_type=work_type,
                update_word=update_word,
                shrink_tables=shrink_tables,
                replace_title=replace_title,
                title_info=title_info
            )
            if res['success']:
                print(f"{green('✓')} Документ успешно оформлен: {res['output_path']}")
                print(f"{green('✓')} Отчет нормоконтроля сохранен в: {res['report_path']}")
                res['report_obj'].print_summary()
            else:
                print(f"\n{red('[!] Ошибка при обработке:')} {res['exception']}")
    except Exception as e:
        debug_exception()
        print(f"\n{red('[!] Произошла ошибка:')} {e}")
        import traceback
        traceback.print_exc()

    print("\n" + "=" * 75)
    try:
        input("Обработка завершена. Нажмите Enter для выхода...")
    except Exception:
        debug_exception()
        pass


def create_parser(*, console_only=False):
    parser = argparse.ArgumentParser(
        prog="sto-cli" if console_only else "sto",
        description=f"Автоматическое форматирование DOCX документов по стандарту СТО 7.5.04–2019 v{__version__} (СибГУ им. М.Ф. Решетнева)",
        add_help=False
    )
    parser.add_argument(
        "-h", "--help",
        action="help",
        help="Показать эту справку и выйти"
    )
    parser.add_argument(
        "--version", "-v",
        action="version",
        version=f"{parser.prog} {__version__} (СТО 7.5.04–2019 СибГУ)",
        help="Показать версию программы и выйти"
    )
    parser.add_argument('--gui', action='store_true',
                        help=argparse.SUPPRESS if console_only else 'Открыть графическое окно')
    parser.add_argument('--interactive', action='store_true',
                        help='Открыть консольное меню при запуске без исходного файла')
    parser.add_argument("input_path", nargs="?", default=None, help="Путь к исходному DOCX файлу или папке для пакетной обработки")
    parser.add_argument("output_path", nargs="?", default=None, help="Путь для сохранения результата (или выходная папка при пакетном режиме)")
    parser.add_argument(
        "--type", "-t",
        choices=cfg.WORK_TYPE_CODES,
        default=None,
        help="Тип студенческой работы по Таблице 5.1 СТО"
    )
    parser.add_argument(
        "--replace-title",
        choices=cfg.WORK_TYPE_CODES,
        default=None,
        help="Заменить титульный лист на эталонный шаблон по СТО (Приложения Б–М)"
    )
    parser.add_argument(
        "--shrink-tables",
        action="store_true",
        help="Сжать кегль шрифта таблиц до 10 пт (п. 7.6.2 СТО)"
    )
    parser.add_argument(
        "--keep-table-header-bold",
        action="store_true",
        help="Сохранить полужирный шрифт шапки таблицы (по умолчанию обычный по СТО)"
    )
    parser.add_argument(
        "--batch", "-b",
        action="store_true",
        help="Принудительно включить пакетную обработку всех файлов .docx в папке"
    )
    parser.add_argument(
        "--no-word-update",
        action="store_true",
        help="Отключить автоматическое фоновое обновление полей/TOC через MS Word COM"
    )
    parser.add_argument('--no-auto-layout', dest='auto_layout', action='store_false',
                        help='Отключить автоматический выбор подгонки титула и переноса вложенных таблиц')
    parser.add_argument(
        "--report", "-r",
        dest="report_file",
        default=None,
        help="Путь для экспорта отчета нормоконтроля (по умолчанию: [имя_выходного_файла]_report.txt)"
    )
    parser.add_argument(
        "--bib", "-B",
        action="store_true",
        help="Запустить генератор списка литературы по стандарту СТО 7.5.04–2019"
    )
    parser.add_argument(
        "--bib-input",
        default=None,
        help="Путь к файлу со списком источников (.json или .txt) для пакетной генерации"
    )
    parser.add_argument(
        "--bib-output",
        default="список_литературы.docx",
        help="Путь для сохранения списка литературы (.docx или .txt, по умолчанию: список_литературы.docx)"
    )
    parser.add_argument(
        "--bib-sort",
        choices=["sto", "alpha", "as_is", "chrono"],
        default="sto",
        help="Порядок литературы: sto (по группам), alpha (алфавитный), chrono (по годам), as_is (исходный)"
    )

    parser.add_argument('--project-info', metavar='JSON',
                        help='Реквизиты основной надписи для --type kp/dp: путь к JSON')
    parser.add_argument('--title-info', metavar='JSON',
                        help='Реквизиты титульного листа из JSON; применяется с --replace-title')
    parser.add_argument('--complex-tables', action='store_true',
                        help='Переносить сложные таблицы по внешним строкам через Word')
    parser.add_argument('--fit-title', action='store_true',
                        help='Уместить стандартный титул на одной странице через Word, сохраняя текст и кегль')
    parser.add_argument('--renumber-appendices', action='store_true',
                        help='Исправить обозначения приложений и согласованно обновить отсылки')
    parser.add_argument('--figure-layout', metavar='JSON',
                        help='Порядок и подписи существующих изображений из JSON')
    parser.add_argument('--export-figure-layout', metavar='JSON',
                        help='Сохранить список изображений и заготовку плана размещения без изменения DOCX')
    parser.add_argument('--project-standard', choices=['eskd', 'spds'], default='eskd',
                        help='Основная надпись КП/ДП: eskd (формы 1/3) или spds (формы 2/4)')
    parser.add_argument('--bib-reorder', choices=['sto', 'alpha', 'chrono', 'as_is'],
                        help='Перестроить список источников внутри DOCX и согласованно обновить отсылки [N]')
    parser.add_argument('--project-frame', choices=['standard', 'uploaded'], default='standard',
                        help='Рамка КП/ДП: standard или обезличенный пользовательский образец uploaded (A4)')
    parser.add_argument('-d', '--debug', action='store_true', help='Подробная диагностика и стектрейсы')
    parser.add_argument('--inline-figures', action='store_true', help='Преобразовать отдельные плавающие рисунки с подписями во встроенные')
    parser.add_argument('--check-update', action='store_true', help='Проверить новую версию на GitHub')
    return parser


def run_cli(argv, *, outputs=None, console_only=False):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            try:
                stream.reconfigure(encoding='utf-8', errors='replace',
                                   line_buffering=outputs is not None or getattr(stream, 'line_buffering', False))
            except (AttributeError, OSError, ValueError):
                debug_exception()
    parser = create_parser(console_only=console_only)
    args = parser.parse_args(argv)
    if args.gui:
        if console_only:
            parser.error('Для графического окна запустите sto.exe --gui')
        parser.error('--gui запускается отдельно, без аргументов обработки')
    cfg.DEBUG_MODE = args.debug
    if cfg.DEBUG_MODE:
        print_debug_startup()
    if args.check_update:
        info = check_for_updates()
        if info is None:
            print(yellow('Не удалось проверить обновления. Откройте страницу релизов в браузере '
                         'или повторите проверку с -d для диагностики.'))
        elif info.newer:
            print_update_notice(info)
        else:
            print(green(f'Установлена актуальная версия: v{__version__} (последний релиз: {info.latest_version}).'))
        if args.input_path is None and not (args.bib or args.bib_input):
            return
    if args.bib_reorder and args.input_path is None:
        parser.error('--bib-reorder требует путь к DOCX или папке с --batch')
    if any((args.complex_tables, args.fit_title, args.renumber_appendices, args.figure_layout,
            args.export_figure_layout)) and (not args.input_path or args.bib or args.bib_input):
        parser.error('Параметры оформления требуют путь к DOCX или папке')
    if args.no_word_update and (args.complex_tables or args.fit_title):
        parser.error('--complex-tables и --fit-title требуют Word; уберите --no-word-update')
    if args.export_figure_layout:
        if any((args.figure_layout, args.renumber_appendices, args.replace_title, args.title_info,
                args.fit_title, args.complex_tables, args.bib_reorder, args.output_path,
                args.inline_figures, args.project_info, args.report_file)):
            parser.error('--export-figure-layout только сохраняет план; параметры изменения документа применяйте отдельной командой')
        if args.batch or not os.path.isfile(args.input_path):
            parser.error('--export-figure-layout применяется к одному DOCX')
        if not args.export_figure_layout.lower().endswith(('.json', '.json.example')):
            parser.error('--export-figure-layout: укажите выходной файл .json')
        if os.path.abspath(args.export_figure_layout) == os.path.abspath(args.input_path):
            parser.error('План размещения должен сохраняться отдельно от исходного DOCX')
        try:
            from docx import Document
            from sto.figure_layout import export_figure_layout
            plan = export_figure_layout(Document(args.input_path))
            with open(args.export_figure_layout, 'w', encoding='utf-8') as stream:
                json.dump(plan, stream, ensure_ascii=False, indent=2)
                stream.write('\n')
        except Exception as error:
            debug_exception()
            parser.error(f'Не удалось экспортировать план рисунков: {error}')
        print(f'План рисунков сохранён: {args.export_figure_layout}')
        if outputs is not None:
            outputs['output'] = os.path.abspath(args.export_figure_layout)
        return
    figure_layout = None
    if args.figure_layout:
        if args.batch or os.path.isdir(args.input_path):
            parser.error('--figure-layout применяется к одному DOCX: ID рисунков относятся к этому файлу')
        try:
            from sto.figure_layout import load_figure_layout
            figure_layout = load_figure_layout(args.figure_layout)
        except (OSError, ValueError) as error:
            parser.error(f'Не удалось прочитать --figure-layout: {error}')
    title_info = None
    if args.title_info:
        if not args.replace_title or not args.input_path or args.bib or args.bib_input:
            parser.error('--title-info требует путь к DOCX или папке и --replace-title')
        try:
            from sto.title_info import load_title_info
            title_info = load_title_info(args.title_info)
        except (OSError, ValueError) as error:
            parser.error(f'Не удалось прочитать --title-info: {error}')
    project_info = None
    if args.project_standard == 'spds' and (args.type not in ('kp', 'dp') or args.project_frame != 'standard'):
        parser.error('--project-standard spds требует --type kp/dp и --project-frame standard')
    if args.project_frame != 'standard' and args.type not in ('kp', 'dp'):
        parser.error('--project-frame uploaded применяется только с --type kp или dp')
    if args.project_info:
        if args.type not in ('kp', 'dp'):
            parser.error('--project-info применяется только с --type kp или dp')
        try:
            from sto.project_layout import load_project_info
            project_info = load_project_info(args.project_info)
        except (OSError, ValueError) as error:
            debug_exception()
            parser.error(f'Не удалось прочитать --project-info: {error}')

    # Запуск генератора списка литературы через флаги
    if args.bib or args.bib_input:
        if args.bib_input:
            target_file = os.path.abspath(args.bib_input)
            if not os.path.exists(target_file):
                print(f"Ошибка: Файл с источниками '{target_file}' не найден.")
                sys.exit(1)
            raw_sources = []
            try:
                from sto.bib_input import load_sources, source_order_warning
                source_warnings = []
                raw_sources = load_sources(target_file, warnings=source_warnings)
                order_warning = source_order_warning(raw_sources, args.bib_sort)
                if order_warning:
                    source_warnings.append(order_warning)
                for warning in source_warnings:
                    print(yellow('[!] ' + warning))
            except Exception as e_read:
                debug_exception()
                print(f"Ошибка чтения файла источников: {e_read}")
                sys.exit(1)

            out_file = args.bib_output
            if out_file.lower().endswith('.txt'):
                saved = export_bibliography_txt(raw_sources, out_file, sort_mode=args.bib_sort)
            else:
                saved = create_bibliography_docx(raw_sources, out_file, sort_mode=args.bib_sort)
            print(f"✓ Список литературы успешно сформирован ({len(raw_sources)} источников): {saved}")
            return
        else:
            interactive_bibliography_cli()
            return

    if not args.input_path:
        interactive_main_menu()
        return

    target_input = os.path.abspath(args.input_path)
    if not os.path.exists(target_input):
        print(f"Ошибка: Путь '{target_input}' не найден.")
        sys.exit(1)

    if hasattr(sys.stdout, 'reconfigure'):
        try:
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            debug_exception()
            pass

    update_word = not args.no_word_update

    # Режим пакетной обработки директории
    if os.path.isdir(target_input) or args.batch:
        success = process_batch(
            target_input,
            output_dir=args.output_path,
            work_type=args.type,
            update_word=update_word,
            shrink_tables=args.shrink_tables,
            keep_table_header_bold=args.keep_table_header_bold,
            replace_title=args.replace_title,
            project_info=project_info,
            inline_figures=args.inline_figures,
            project_frame=args.project_frame,
            project_standard=args.project_standard,
            bib_reorder=args.bib_reorder,
            title_info=title_info,
            complex_tables=args.complex_tables,
            fit_title=args.fit_title,
            renumber_appendices=args.renumber_appendices,
            figure_layout=figure_layout,
            auto_layout=args.auto_layout,
            outputs=outputs,
        )
        if not success:
            sys.exit(1)
        return

    # Режим одиночного файла
    base, ext = os.path.splitext(target_input)
    output_path = os.path.abspath(args.output_path) if args.output_path else f"{base}_СТО{ext}"
    report_path = args.report_file or f"{os.path.splitext(output_path)[0]}_report.txt"

    print(f"\n[>] СТО 7.5.04–2019 Нормоконтроль и оформление v{__version__} (СибГУ)")
    print(f"[>] Обработка документа: {target_input}")
    print(f"[>] Стандарт оформления: СТО 7.5.04–2019 (СибГУ)")
    if args.type:
        print(f"[>] Валидация структуры по Таблице 5.1: {args.type}")
    if args.replace_title:
        print(f"[>] Замена титульного листа на шаблон: {args.replace_title}")

    res = process_single_file(
        target_input,
        output_path,
        report_path,
        work_type=args.type,
        update_word=update_word,
        shrink_tables=args.shrink_tables,
        keep_table_header_bold=args.keep_table_header_bold,
        replace_title=args.replace_title,
        project_info=project_info,
        inline_figures=args.inline_figures,
        project_frame=args.project_frame,
        project_standard=args.project_standard,
        bib_reorder=args.bib_reorder,
        title_info=title_info,
        complex_tables=args.complex_tables,
        fit_title=args.fit_title,
        renumber_appendices=args.renumber_appendices,
        figure_layout=figure_layout,
        auto_layout=args.auto_layout
    )

    if res['success']:
        print(f"{green('✓')} Документ успешно оформлен и сохранен в: {res['output_path']}")
        print(f"{green('✓')} Отчет нормоконтроля сохранен в файл: {res['report_path']}")
        res['report_obj'].print_summary()
        if outputs is not None:
            outputs.update(output=os.path.abspath(res['output_path']), report=os.path.abspath(res['report_path']))
    else:
        print(f"\n{red('[!] Произошла ошибка при обработке:')} {res['exception']}")
        sys.exit(1)


def _gui_error(message):
    if sys.platform == 'win32':
        from ctypes import windll
        windll.user32.MessageBoxW(None, message, 'СТО-валидатор', 0x10)
    else:
        print(message, file=sys.stderr)
    sys.exit(1)


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if len(argv) > 2 and argv[0] == '--_gui-job':
        outputs = {}
        try:
            run_cli(argv[2:], outputs=outputs)
        finally:
            with open(argv[1], 'x', encoding='utf-8') as result:
                json.dump(outputs, result, ensure_ascii=False)
        return

    from sto.launch import has_private_console, start_desktop_gui
    # --gui также получает дочерний EXE. Повторная проверка его консоли
    # могла запустить бесконечную цепочку загрузчиков onefile.
    if not argv and has_private_console():
        try:
            start_desktop_gui()
        except OSError as error:
            _gui_error(f'Не удалось запустить окно: {error}')
        return
    if argv == ['--gui']:
        try:
            from sto.gui import run_gui
            status = run_gui()
        except ImportError as error:
            _gui_error(f'Установите зависимости GUI: python -m pip install ".[gui]"\n{error}')
        except Exception as error:
            _gui_error(f'Ошибка графической оболочки: {error}')
        sys.exit(status)
    run_cli(argv)


if __name__ == "__main__":
    main()

