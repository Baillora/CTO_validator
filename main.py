"""
CLI-интерфейс для автоматического оформления документов по стандарту СТО 7.5.04–2019
(СибГУ им. М.Ф. Решетнева)
Поддерживает как одиночную обработку файлов, так и пакетную обработку всей папки (--batch).
"""
import sys
import argparse
import os
import glob
from typing import List, Dict, Any
from formatter import process_docx_document


def discover_docx_files(dir_path: str) -> List[str]:
    """
    Находит все .docx файлы в директории, исключая временные файлы Word (~$)
    и ранее обработанные файлы (_СТО.docx, _new.docx).
    """
    found = []
    for root, _, files in os.walk(dir_path):
        for f in sorted(files):
            if f.lower().endswith('.docx') and not f.startswith('~$'):
                # Пропускаем уже готовые файлы результатов
                if f.endswith('_СТО.docx') or f.endswith('_new.docx'):
                    continue
                found.append(os.path.join(root, f))
    return found


def process_single_file(
    input_path: str,
    output_path: str,
    report_path: str,
    work_type: str = None,
    update_word: bool = True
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
        report = process_docx_document(
            input_path,
            output_path,
            work_type=work_type,
            update_word=update_word
        )
        report.save_to_file(report_path)
        result['success'] = True
        result['errors_count'] = len(report.errors)
        result['warnings_count'] = len(report.warnings)
        result['errors'] = report.errors
        result['warnings'] = report.warnings
        result['report_obj'] = report

    except PermissionError:
        # Если файл открыт в MS Word
        base, ext = os.path.splitext(output_path)
        alt_output = f"{base}_new{ext}"
        alt_report = f"{base}_new_report.txt"
        try:
            report = process_docx_document(
                input_path,
                alt_output,
                work_type=work_type,
                update_word=update_word
            )
            report.save_to_file(alt_report)
            result['output_path'] = alt_output
            result['report_path'] = alt_report
            result['success'] = True
            result['errors_count'] = len(report.errors)
            result['warnings_count'] = len(report.warnings)
            result['errors'] = report.errors
            result['warnings'] = report.warnings
            result['report_obj'] = report
        except Exception as e2:
            result['exception'] = f"Файл заблокирован в MS Word: {e2}"
    except Exception as e:
        result['exception'] = str(e)

    return result


def process_batch(
    folder_path: str,
    output_dir: str = None,
    work_type: str = None,
    update_word: bool = True
):
    """
    Выполняет пакетную обработку всех документов DOCX в указанной папке
    и формирует сводный отчет (batch_summary_СТО_report.txt).
    """
    docx_files = discover_docx_files(folder_path)
    if not docx_files:
        print(f"\n[!] В папке '{folder_path}' не найдено файлов .docx для обработки.")
        return

    print(f"\n[>] Запуск пакетной обработки (СТО 7.5.04–2019)")
    print(f"[>] Каталог: {folder_path}")
    print(f"[>] Найдено документов: {len(docx_files)}")
    if work_type:
        print(f"[>] Валидация структуры по Таблице 5.1: {work_type}")
    print("-" * 75)

    batch_results = []

    for i, file_path in enumerate(docx_files, start=1):
        rel_name = os.path.basename(file_path)
        print(f"[{i}/{len(docx_files)}] Обработка: {rel_name} ...", end=" ", flush=True)

        if output_dir:
            os.makedirs(output_dir, exist_ok=True)
            base_name = os.path.splitext(rel_name)[0]
            out_file = os.path.join(output_dir, f"{base_name}_СТО.docx")
            rep_file = os.path.join(output_dir, f"{base_name}_СТО_report.txt")
        else:
            base, ext = os.path.splitext(file_path)
            out_file = f"{base}_СТО{ext}"
            rep_file = f"{base}_СТО_report.txt"

        res = process_single_file(
            file_path,
            out_file,
            rep_file,
            work_type=work_type,
            update_word=update_word
        )
        batch_results.append(res)

        if res['success']:
            if res['errors_count'] > 0:
                print(f"[!] Ошибок: {res['errors_count']}, Предупр.: {res['warnings_count']}")
            else:
                print(f"[OK] Предупр.: {res['warnings_count']}")
        else:
            print(f"[ОШИБКА] {res['exception']}")

    # Формирование сводного отчета
    summary_path = os.path.join(
        output_dir if output_dir else folder_path,
        "batch_summary_СТО_report.txt"
    )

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
        f_name = os.path.basename(r['input_path'])
        if len(f_name) > 35:
            f_name = f_name[:32] + "..."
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
    with open(summary_path, 'w', encoding='utf-8') as f:
        f.write(summary_text + "\n")

    print("\n" + summary_text)
    print(f"\n✓ Сводный пакетный отчет сохранен в: {summary_path}\n")


def main():
    parser = argparse.ArgumentParser(
        description="Автоматическое форматирование DOCX документов по стандарту СТО 7.5.04–2019 (СибГУ им. М.Ф. Решетнева)"
    )
    parser.add_argument("input_path", help="Путь к исходному DOCX файлу или папке для пакетной обработки")
    parser.add_argument("output_path", nargs="?", default=None, help="Путь для сохранения результата (или выходная папка при пакетном режиме)")
    parser.add_argument(
        "--type", "-t",
        choices=['bachelor', 'master', 'kp', 'kr', 'report', 'referat', 'esse'],
        default=None,
        help="Тип студенческой работы по Таблице 5.1 СТО (bachelor, master, kp, kr, report, referat, esse)"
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
    parser.add_argument(
        "--report", "-r",
        dest="report_file",
        default=None,
        help="Путь для экспорта отчета нормоконтроля (по умолчанию: [имя_выходного_файла]_report.txt)"
    )

    args = parser.parse_args()

    target_input = os.path.abspath(args.input_path)
    if not os.path.exists(target_input):
        print(f"Ошибка: Путь '{target_input}' не найден.")
        sys.exit(1)

    if hasattr(sys.stdout, 'reconfigure'):
        try:
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass

    update_word = not args.no_word_update

    # Режим пакетной обработки директории
    if os.path.isdir(target_input) or args.batch:
        process_batch(
            target_input,
            output_dir=args.output_path,
            work_type=args.type,
            update_word=update_word
        )
        return

    # Режим одиночного файла
    base, ext = os.path.splitext(target_input)
    output_path = os.path.abspath(args.output_path) if args.output_path else f"{base}_СТО{ext}"
    report_path = args.report_file or f"{os.path.splitext(output_path)[0]}_report.txt"

    print(f"\n[>] Обработка документа: {target_input}")
    print(f"[>] Стандарт оформления: СТО 7.5.04–2019 (СибГУ)")
    if args.type:
        print(f"[>] Валидация структуры по Таблице 5.1: {args.type}")

    res = process_single_file(
        target_input,
        output_path,
        report_path,
        work_type=args.type,
        update_word=update_word
    )

    if res['success']:
        print(f"✓ Документ успешно оформлен и сохранен в: {res['output_path']}")
        print(f"✓ Отчет нормоконтроля сохранен в файл: {res['report_path']}")
        res['report_obj'].print_summary()
    else:
        print(f"\n❌ Произошла ошибка при обработке: {res['exception']}")
        sys.exit(1)


if __name__ == "__main__":
    main()
