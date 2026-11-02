# Структурированные источники JSON

Файл — непустой массив готовых строк и/или объектов. Заполненный пример:
[bib_input.json.example](../bib_input.json.example). Сведения о книгах и статьях
в примере условные. Замените их данными своих источников.

```console
sto.exe --bib-input sources.json --bib-output sources.docx --bib-sort sto
```

`type` выбирает шаблон. Названия полей чувствительны к регистру. Неизвестные
поля и неверные типы значений вызывают ошибку с номером источника.
Сведения из интернета не подгружаются; отсутствующие город и издательство
не заменяются значениями по умолчанию интерактивного мастера.

| `type` | Обязательные поля | Дополнительные поля |
| --- | --- | --- |
| `book` | `title` | `authors`, `subtitle`, `edition`, `city`, `publisher`, `year`, `pages`, `is_electronic`, `ebs_name`, `url`, `access_date` |
| `journal_article` | `title`, `journal`, `year`, `number`, `pages` | `authors`, `volume`, `is_electronic`, `url`, `access_date`, `doi` |
| `collection_article` | `title`, `collection`, `year`, `pages` | `authors`, `city`, `publisher`, `conf_subtitle`, `is_electronic`, `url`, `access_date` |
| `law` | `title`, `doc_type` | `number`, `approval_date`, `city`, `publisher`, `year`, `pages`, `is_electronic`, `url`, `access_date` |
| `standard` | `code`, `title` | `city`, `publisher`, `year`, `pages`, `is_electronic`, `url`, `access_date` |
| `web` | `title`, `url`, `access_date` | `site_name`, `author`, `city`, `year` |
| `dissertation` | `title`, `author`, `specialty_code`, `specialty_name`, `degree` | `city`, `year`, `pages`, `institution`, `is_abstract` |
| `patent` | `number`, `title` | `mpk`, `country`, `appl_number`, `appl_date`, `publ_date`, `authors`, `pages` |
| `foreign` | `title`, `source_type` | `authors`, `city`, `publisher`, `year`, `pages`, `journal`, `volume`, `number`, `url`, `access_date` |

Обязательные поля позволяют выбрать и построить шаблон; это не полный перечень
сведений для законченного описания по ГОСТ. Заполните все известные выходные
данные: для печатной книги — место, издательство, год, объём; для стандарта —
обозначение и сведения об издании. Сверьте готовую запись с приложением Т СТО.

- `authors`: массив строк, например `["Иванов, И. И.", "Петров, П. П."]`.
  Поле `author` в типах `web` и `dissertation` — одна строка.
- `year`, `pages`, `number`, `volume`, `appl_number`: строка или целое число. Диапазон страниц статьи
  передаётся строкой: `"15–22"`.
- `is_electronic`, `is_abstract`: JSON-значение `true` или `false`, без кавычек.
- `access_date`: существующая дата `ДД.ММ.ГГГГ`, например `02.11.2026`.
- `source_type` для `foreign`: `book` или `article`.
- Текстовые кавычки внутри строк экранируются как `\"`. Комментарии и завершающие
  запятые не допускаются. Кодировка — UTF-8; BOM принимается.

Для `dissertation` обязательна степень `degree`, для российского акта `law` —
вид документа `doc_type`, для `foreign` — вид записи `source_type` (`book`/`article`). Тип источника и степень
не определяются автоматически.

Порядки сортировки: `sto`, `alpha`, `chrono`, `as_is`. В `sto` стандарты внутри
своей группы располагаются по регистрационным номерам. `chrono` использует год
издания из описания, исключая URL и дату обращения. Если год из неструктурированной
строки определить невозможно, запись ставится в конце своего языкового ряда.

Этот режим создаёт отдельный список. Для изменения списка и отсылок внутри
готовой работы применяется `--bib-reorder` вместе с входным DOCX; при
неоднозначных номерах или защищённых полях вся перестановка пропускается.
