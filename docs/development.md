# Разработка, тестирование и сборка

[Документация](README.md) · [Главная страница](../README.md)

- [Окружение](#окружение)
- [Тесты без Word](#тесты-без-word)
- [Тесты Microsoft Word](#тесты-microsoft-word)
- [Сборка EXE](#сборка-exe)
- [Структура проекта](#структура-проекта)

## Окружение

Подготовьте Python 3.12 и виртуальное окружение по [инструкции установки](installation.md#запуск-из-исходников).
Все команды ниже выполняются из корня репозитория с активированным окружением.
Перед проверкой титульных листов сгенерируйте шаблоны:

```console
python -m sto.templates_generator
```

## Тесты без Word

Основной набор регрессий запускается одной командой:

```console
python -m unittest tests.test_coursework_regressions tests.test_remaining_compliance tests.test_sto_reaudit tests.test_next_improvements tests.test_word_com_regressions tests.test_layout_fixes tests.test_project_frame tests.test_v142 tests.test_v141 tests.test_v140 tests.test_word_integration tests.test_debug_updater tests.test_sto_audit tests.test_figure_captions -v
python -m unittest discover -s tests -p "test_*recheck.py" -v
python -m unittest tests.test_templates_layout tests.test_title_layout tests.test_title_info tests.test_title_info_integration tests.test_sto_recheck_160 tests.test_formula_bib_recheck_160 -v
python -m unittest tests.test_complex_table_splitting tests.test_title_fit tests.test_appendix_reorder tests.test_figure_layout tests.test_formatting_automation -v
```

Без включённого режима интеграции реальные проверки Word пропускаются.
Остальные тесты проверяют XML и алгоритмы: сохранность полей, ссылок, объектов,
нумерацию, интервалы, рамки, библиографию, CLI и повторную обработку.
`test_preservation_recheck` отдельно проверяет вложенный XLSX с VML-превью,
пустые контролы Word, разрывы страниц/колонок, короткий код после двух сортировок
библиографии, одноимённые документы в подпапках и коды завершения пакетного CLI.
Он входит в поиск `test_*recheck.py` выше и в оба workflow CI/релиза.
Отдельные регрессии проверяют пустые элементы управления содержимым, служебные
метки и закладки на уровне документа, распознавание объектов без текста,
подготовку проектной рамки и формулы рядом с такими XML-элементами.
Набор `test_coursework_regressions` воспроизводит курсовую с оглавлением SDT,
несколькими списками заголовков, SQL-листингами и табуляцией, а также пустым
стилем диапазона COM. Личные документы для этих тестов не нужны.
Проверяются также размеры секций листа «ПРИЛОЖЕНИЯ» без Word и повторная
обработка результата с альбомным приложением.
Для узкой графы «№» проверяется доступная ширина под двузначное число;
интеграционный сценарий курсовой проверяет число строк ячейки через Word.
Перед `Range.ComputeStatistics` из копии диапазона исключается маркер конца
ячейки: полный диапазон может возвращать нулевую или неверную статистику.
Это поведение описано в [документации Microsoft](https://learn.microsoft.com/en-us/office/vba/api/word.range.computestatistics#remarks).
Контрольный перенос внутри числа должен давать две строки; это изменение
открытого тестового документа не сохраняется в результирующий DOCX.
Наборы `test_*recheck.py` проверяют повторную сверку с СТО: разные профили НКР,
групповые приложения в содержании, многострочные шапки, общую единицу над
таблицей, пояснения рисунка, формулы, библиографию, сноски и скрытые настройки
полей и номера страницы. Основания перечислены в [материалах повторной сверки](sto_recheck_1_5_6.md).
`test_templates_layout` проверяет геометрию всех титульных бланков и полей,
`test_title_layout` — сохранность шапки, исходного года и границы основной части
после вставки титула и повторной обработки.
Наборы `test_title_info` и `test_title_info_integration` проверяют JSON,
подстановку реквизитов, одиночный и пакетный CLI. Дополнительные исправления
сверки 1.6.0 проверяют `test_sto_recheck_160` и `test_formula_bib_recheck_160`.
`test_audit_recheck` проверяет 28 сценариев сохранности данных, начальных
номеров Word, границ титула, встроенных математических символов, ручного
содержания и размеров рисунков. Изменения описаны в [сверке 1.6.1](sto_recheck_1_6_1.md).

Дополнительные проверки CI используют функции и сценарии, которые нужно
запускать отдельно, а не только через поиск `unittest`:

```console
python -m tests.test_generator
python -m tests.verify_result
python -m tests.test_v1332
python -m tests.test_v1331
python -m tests.test_compliance
python -m tests.test_plan_fixes
python -m tests.test_new_features
```

`test_generator` создаёт `test_unformatted.docx` в текущей папке.
Точный набор обязательных проверок указан в [ci.yml](../.github/workflows/ci.yml).
В Linux/macOS доступны проверки, не требующие установленного Word.

Для сохранения лога в CMD или PowerShell добавьте `> tests-unit.log 2>&1`
к нужной команде. Для одного набора:

```console
python -m unittest tests.test_sto_reaudit -v > tests-unit.log 2>&1
```

## Тесты Microsoft Word

Нужны Windows, установленный настольный Microsoft Word и зависимости из
`requirements.txt`, включая `pywin32`. Тесты создают собственные документы:
путь к PDF СТО или личной работе передавать не нужно.

```console
python scripts\run_word_tests.py
```

Скрипт включает отладку и интеграционный режим, сохраняет исходные и обработанные
DOCX по подпапкам, а также лог `word-test-results\tests-word-debug.log`.
Проверяются реальная пагинация, многостраничные таблицы с объединённой шапкой,
рамки ЕСКД/СПДС, поля, рисунки, ссылки, альбомные секции и повторная обработка.
Отдельные сценарии проверяют статистику аннотации, номера формул, шрифт вложенной
таблицы, подпись в текстовом поле и сохранность её поля `SEQ` после обработки Word.
При нескольких пересчётах статистики дополнительно проверяются сохранность
введения, соседних абзацев и отсутствие дублирующихся итоговых строк.
Действующие шрифт и кегль вложенной таблицы проверяются через COM: после
сохранения Word прямое свойство `run.font.name` в DOCX может быть пустым,
если шрифт наследуется из стиля. Само по себе `None` не доказывает ошибку шрифта.
Дополнительный сценарий воспроизводит лабораторный отчёт без «ВВЕДЕНИЯ»:
замену титула, пять плавающих скриншотов, четыре жирных пункта списка Word
и отсутствие ошибочного включения титульных объектов в статистику. В Word
проверяется также совпадение физических страниц каждого рисунка и его подписи.
Отдельный сценарий проверяет 11 скриншотов, закреплённых в пяти абзацах:
вертикальный порядок, сохранность нумерованного текста, число изображений
и соседство каждой подписи с изображением в Word. Для этого случая:

```console
python scripts\run_word_tests.py --test test_stacked_lab_screenshots_keep_visual_order_and_caption_pages
```

Отдельный сценарий:

```console
python scripts\run_word_tests.py --test test_coursework_toc_mixed_heading_lists_and_sql_in_word
python scripts\run_word_tests.py --test test_multipage_table_with_merged_two_row_header
```

Параметр `--test` можно повторять для нескольких методов.

Авторский разрыв страницы и сохранение роли кода после Word и двух сортировок
библиографии:

```console
python scripts\run_word_tests.py --test test_authored_page_break_and_code_roles_survive_word_and_repeated_formatting
```

Для новых примеров СТО (единица над таблицей, пояснения рисунка,
трёхстрочная шапка и действующие поля страницы):

```console
python scripts\run_word_tests.py --test test_standard_examples_keep_units_explanations_headers_and_page_geometry
```

Отдельная проверка всех титулов в Word создаёт бланки из актуального генератора
и проверяет одну страницу, шапку, строки заполнителей и нижнее положение города:

```console
python scripts\run_word_tests.py --test test_generated_title_templates_fit_one_page_and_keep_bottom_city
```

Другая папка результатов:

```console
python scripts\run_word_tests.py --output "C:\Работы\Проверки Word"
```

При ошибке сохраните лог и оба DOCX из соответствующей подпапки, затем откройте
результат в Word и проверьте страницы, таблицы и рамки.
Пропуск теста не считается подтверждением его прохождения;
проверки XML не заменяют проверку отображения в установленном Word.

## Сборка EXE

На Windows из подготовленного окружения выполните:

```console
build_exe.bat
```

Корневой файл вызывает `scripts\build_exe.bat`: генерирует шаблоны и собирает
`dist\sto.exe` через PyInstaller. Скрипт также пытается скопировать бинарник
в пользовательскую папку глобальных команд.

Автоматическая сборка описана в [release.yml](../.github/workflows/release.yml).
Она выполняет проверки, собирает EXE с шаблонами и встроенными ресурсами,
проверяет версию и обработку тестового документа, формирует портативный ZIP.
В архив входят документация из `docs` и заполненные примеры JSON для
библиографии, реквизитов проекта, титульного листа и плана рисунков.

Версия хранится в `.version`; её используют CLI, метаданные пакета и сборка.
При push в `main` с изменением `.version`, push тега `v*` или ручном запуске
workflow выполняется проверка необходимости публикации релиза.
Описание релиза размещается в GitHub Releases; README содержит краткое описание
продукта и ссылки на документацию.

## Структура проекта

Подробная карта модулей, Python API, порядок обработки и правила изменения
OpenXML приведены в [документации пакета `sto`](../sto/README.md).

```text
CTO_validator/
├── .github/workflows/       # CI, сборка и публикация
├── docs/                    # Руководства пользователя и разработчика
├── sto/                     # Правила СТО, анализ и оформление DOCX
│   ├── config.py            # Геометрия, шрифты, типы работ, версия
│   ├── classifier.py        # Зоны документа и типы абзацев
│   ├── formatter.py         # Конвейер обработки, Word COM
│   ├── validator.py         # Проверки и отчёт нормоконтроля
│   ├── typography.py        # Пробелы, кавычки, курсив, подмены букв
│   ├── text_layout.py       # Шрифты полей и ссылок, интервалы Word
│   ├── bibliography.py      # Шаблоны описаний и экспорт списка
│   ├── bib_input.py          # Загрузка JSON/TXT источников
│   ├── bib_reorder.py        # Согласование списка и числовых отсылок
│   ├── project_layout.py    # Основные надписи ЕСКД/СПДС
│   ├── project_frame.py     # Пользовательский образец рамки
│   ├── formulas.py          # Формулы и пояснения
│   ├── figures.py           # Рисунки и их расположение
│   ├── captions.py          # Подписи и поля нумерации
│   ├── word_checks.py       # Проверки фактической вёрстки
│   ├── xml_helpers.py       # Операции с OpenXML
│   └── assets/              # Встроенные ресурсы DOCX
├── templates/               # Титульные листы
├── samples/                 # Примеры документов
├── tests/                   # Модульные и интеграционные проверки
├── scripts/                 # Сборка, установка команд, запуск Word-тестов
├── bib_input.json.example   # Заполненный пример списка источников
├── project_info.json.example # Заполненный пример реквизитов
├── title_info.json.example   # Заполненный пример титульного листа
├── figure_layout.json.example # Пример порядка и подписей изображений
├── main.py                  # CLI и интерактивное меню
├── requirements.txt         # Зависимости для работы и сборки
├── pyproject.toml           # Метаданные и зависимости Python-пакета
├── setup.py                 # Установка пакета
├── .version                 # Текущая версия
└── README.md                # Краткое описание и быстрый запуск
```

Для начала работы с кодом смотрите `process_docx_document` в
[formatter.py](../sto/formatter.py), для требований и проверок —
[config.py](../sto/config.py), [validator.py](../sto/validator.py) и
[материалы сверки СТО](sto_reaudit.md).
