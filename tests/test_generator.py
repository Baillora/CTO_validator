"""
Генератор синтетического 'грязного' документа для всестороннего тестирования СТО
"""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls


def create_dirty_document(path="test_unformatted.docx"):
    doc = Document()
    # Задаем нестандартные поля для проверки валидатором (левое 30 мм, верхнее 15 мм)
    doc.sections[0].left_margin = Mm(30.0)
    doc.sections[0].top_margin = Mm(15.0)

    # 1. Титульный лист (зона TITLE) с датой и пунктом задания
    p_min = doc.add_paragraph("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ")
    p_min.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_uni = doc.add_paragraph("Сибирский государственный университет науки и технологий")
    p_uni.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("КУРСОВАЯ РАБОТА\nпо дисциплине Информационные технологии\n\nТема: Разработка алгоритмов анализа данных\n\n")

    # Исходные данные и дата на титульнике (НЕ должны переключать зону в BODY!)
    doc.add_paragraph("1. Исходные данные к выполнению проекта:")
    doc.add_paragraph("Дата утверждения темы: 15 мая 2026 г.")
    p_stud = doc.add_paragraph("Студент: Иванов И. И.\nПреподаватель: Петров П. П.\nКрасноярск 2026")
    p_stud.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_page_break()

    # 2. Зона TOC/ABBR
    doc.add_paragraph("ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ")
    doc.add_paragraph("СУБД – система управления базами данных")
    doc.add_paragraph("ЭВМ – электронно-вычислительная машина")
    doc.add_paragraph("API – Application Programming Interface")

    doc.add_page_break()

    # 3. Аннотация и Введение
    doc.add_paragraph("АННОТАЦИЯ")
    doc.add_paragraph("В данной работе рассматриваются вопросы построения распределенных систем...")
    doc.add_paragraph("Введение")
    doc.add_paragraph(
        "В данной курсовой работе я исследовал современные методы параллельной обработки данных. "
        "Мой научный интерес заключался в повышении производительности алгоритмов."
    )

    # 4. Глава 1 (написано обычным регистром, со словом Глава и точкой на конце)
    doc.add_paragraph("Глава 1. Теоретические основы распределенных систем.")

    # Подраздел 1.1 КАПСОМ (должен стать: 1.1 Теоретические основы распределенных вычислений)
    doc.add_paragraph("1.1 ТЕОРЕТИЧЕСКИЕ ОСНОВЫ РАСПРЕДЕЛЕННЫХ ВЫЧИСЛЕНИЙ.")
    doc.add_paragraph("1.1.1 Детальный анализ алгоритмов.")

    # Параграф с индексами (subscript и superscript) и смешанной латиницей/аббревиатурами
    p_sub = doc.add_paragraph("Введем обозначения: ")
    r_x = p_sub.add_run("x")
    r_sub = p_sub.add_run("1")
    r_sub.font.subscript = True
    p_sub.add_run(" – начальная координата, а ")
    r_m = p_sub.add_run("m")
    r_sup = p_sub.add_run("2")
    r_sup.font.superscript = True
    p_sub.add_run(" – площадь проекции частицы. Сигнал Uвх передается через WEB-сервер и DNS-запрос.")

    # Абзац с гомоглифом для проверки антиплагиата
    p_plag = doc.add_paragraph("В ходе оптимизации был выполнен расчетный ")
    # В слове 'пpоцесс' буква 'p' - латинская!
    p_plag.add_run("пpоцесс")
    p_plag.add_run(" распределения потоков.")

    # Скрытый текст для проверки антиплагиата
    p_hidden = doc.add_paragraph("Обычный текст абзаца с незаметным фрагментом.")
    r_hid = p_hidden.add_run(" секретный_текст_обхода ")
    r_hid._r.get_or_add_rPr().append(parse_xml(f'<w:vanish {nsdecls("w")}/>'))

    doc.add_paragraph(
        "Современные системы хранения данных, такие как \"PostgreSQL\" и \"ClickHouse\", "
        "обеспечивают высокую скорость выборки на мониторах с диагональю 24\" и 27\". "
        "Как указал А. С. Пушкин в 1830 г., необходима точность формулировок. "
        "Основные параметры представлены в таблице 1. "
        "Архитектура показана на рисунке 1. Данные передаются по протоколу TCP/IP через HTTP API. "
        "В уравнении переменная x обозначает массу, а y обозначает импульс частицы. "
        "Дополнительную информацию можно найти на сайте https://e.lanbook.com/book/103-355 для ознакомления."
    )

    # Перечисления с разными маркерами (должны стать тире по п. 7.4.12)
    doc.add_paragraph("- первый этап тестирования")
    doc.add_paragraph("• второй этап тестирования")
    doc.add_paragraph("* третий этап тестирования")

    # Однострочные элементы нумерованного списка с пустой строкой между ними
    doc.add_paragraph("1. Установка операционной системы и пакетов.")
    doc.add_paragraph("")  # Пустая строка между пунктами списка!
    doc.add_paragraph("2. Настройка сетевых интерфейсов и маршрутизации.")
    doc.add_paragraph("3. Проверка доступности узлов с помощью утилиты ping.")

    # 5. Листинг кода (шрифт Consolas)
    p_code1 = doc.add_paragraph("def calculate_hash(data: str) -> str:")
    p_code1.runs[0].font.name = "Consolas"
    p_code2 = doc.add_paragraph('    salt = "secret_key_123"')
    p_code2.runs[0].font.name = "Consolas"
    p_code3 = doc.add_paragraph('    return hashlib.sha256(f"{data}_{salt}".encode()).hexdigest()')
    p_code3.runs[0].font.name = "Consolas"

    # 6. Подпись таблицы с ЗАДВОЕННЫМ префиксом: "Таблица 1 - Таблица 1. Сравнительный анализ..."
    doc.add_paragraph("Таблица 1 - Таблица 1. Сравнительный анализ характеристик реляционных и графовых баз данных для высоконагруженных веб-сервисов.")
    table = doc.add_table(rows=3, cols=3)
    data = [
        ["критерий сравнения.", "база PostgreSQL.", "база Neo4j."],
        ["Тип модели", "Реляционная", "Графовая"],
        ["Сложность связей", "O(N)", "O(1)"]
    ]
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.text = data[r_idx][c_idx]

    # 7. Подпись рисунка с ЗАДВОЕННЫМ префиксом: "Рисунок 1 - Рисунок 1 - Архитектурная схема..."
    doc.add_paragraph("Рисунок 1 - Рисунок 1 - Архитектурная схема программного комплекса.")

    # 8. Формулы подряд (СТО п. 7.5.8) и МНОГОСТРОЧНАЯ экспликация с 'где:'
    doc.add_paragraph("F = m * a                                   (1)")
    doc.add_paragraph("E = m * c^2                                 (2)")
    doc.add_paragraph("где: E – энергия покоя;")
    doc.add_paragraph("m – масса частицы;")
    doc.add_paragraph("c – скорость света в вакууме.")

    # 9. Список литературы по ГОСТ Р 7.0.5–2008 с диапазонами страниц и ISBN
    doc.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    doc.add_paragraph("1. Иванов, И. И. Распределенные базы данных : учебное пособие / И. И. Иванов. - Москва : Юрайт, 2020. - 250 с. - ISBN 978-5-9775-4062-9.")
    doc.add_paragraph("2. Петров, П. П. Архитектура микросервисов // Вестник СибГАУ. - 2019. - Т. 20, № 1. - С. 15-20. - ISBN 978-5-86438-123-4.")
    doc.add_paragraph("3. ЭБС Лань : сайт. - URL: https://e.lanbook.com/book/103-355 (дата обращения: 10.02.2026).")

    # 10. Приложения с подразделом А.1 и недопустимой буквой Ё
    doc.add_paragraph("ПРИЛОЖЕНИЕ А")
    doc.add_paragraph("А.1 Описание алгоритма авторизации.")
    doc.add_paragraph("Алгоритм выполняет проверку прав доступа.")
    doc.add_paragraph("Рисунок А.1 – Схема интерфейса администратора.")
    doc.add_paragraph("Рисунок 2 – Архитектура без буквы в приложении.")

    doc.add_paragraph("ПРИЛОЖЕНИЕ Ё")
    doc.add_paragraph("Дополнительные схемы")

    doc.save(path)
    print(f"Тестовый 'грязный' документ сохранен в: {path}")


if __name__ == "__main__":
    create_dirty_document()
