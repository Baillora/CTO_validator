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
python -m unittest tests.test_remaining_compliance tests.test_sto_reaudit tests.test_next_improvements tests.test_word_com_regressions tests.test_layout_fixes tests.test_project_frame tests.test_v142 tests.test_v141 tests.test_v140 tests.test_word_integration tests.test_debug_updater tests.test_sto_audit tests.test_figure_captions -v
```

Без включённого режима интеграции реальные проверки Word пропускаются.
Остальные тесты проверяют XML и алгоритмы: сохранность полей, ссылок, объектов,
нумерацию, интервалы, рамки, библиографию, CLI и повторную обработку.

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

Отдельный сценарий:

```console
python scripts\run_word_tests.py --test test_multipage_table_with_merged_two_row_header
```

Параметр `--test` можно повторять для нескольких методов. Другая папка результатов:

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
В архив входят документация из `docs` и оба заполненных примера JSON.

Версия хранится в `.version`; её используют CLI, метаданные пакета и сборка.
При push в `main` с изменением `.version`, push тега `v*` или ручном запуске
workflow выполняется проверка необходимости публикации релиза.
Описание релиза размещается в GitHub Releases; README содержит краткое описание
продукта и ссылки на документацию.

## Структура проекта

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
