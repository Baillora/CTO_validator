"""Проверки фактической вёрстки после переразбивки Microsoft Word.

Проверки только читают Range: неоднозначные объекты не перемещаются.
"""
import re

from . import config as cfg
from .captions import split_figure_sheet
from .validation_helpers import normalize_title
from .validator import check_reference_in_text
from .colors import debug


def compact_project_first_section(document, report):
    """Отделяет первый лист по измеренной Word границе целого абзаца.

    При переносе внутри абзаца/таблицы сохраняет резерв; сомнительная правка
    не должна разбивать авторский текст. Исключение после InsertBreak приводит
    к закрытию COM-документа без сохранения вызывающей стороной.
    """
    if report.work_type not in ('kp', 'dp'):
        return
    document.Repaginate()
    for index in range(1, document.Sections.Count + 1):
        section = document.Sections(index)
        if abs(float(section.PageSetup.BottomMargin) * 25.4 / 72 - 60) > .5:
            continue
        # Word преобразует VML и может переименовать id рамки при открытии.
        # Резерв формы 1 распознаём по установленной нами геометрии секции.
        margins = [(section.PageSetup.LeftMargin, 25), (section.PageSetup.RightMargin, 10),
                   (section.PageSetup.TopMargin, 20)]
        if any(abs(float(value) * 25.4 / 72 - mm) > .5 for value, mm in margins):
            continue
        start, end = int(section.Range.Start), int(section.Range.End)
        first_page = int(document.Range(start, start).Information(3))
        last_page = int(document.Range(max(start, end - 2), max(start, end - 2)).Information(3))
        debug(f'Word: первая секция проекта {index}, страницы {first_page}–{last_page}, резерв 60 мм')
        if last_page <= first_page:
            return
        boundary = int(document.GoTo(What=1, Which=1, Count=first_page + 1).Start)
        cursor = document.Range(boundary, boundary)
        paragraph_start = int(cursor.Paragraphs(1).Range.Start)
        manual_break = '\f' in document.Range(max(start, boundary - 2), boundary).Text
        if paragraph_start != boundary or bool(cursor.Information(12)) or manual_break:
            report.add_warning('КП/ДП: граница первого листа проходит внутри абзаца/таблицы или рядом с ручным разрывом; резерв 60 мм сохранён, уменьшите поле последующих листов вручную')
            return
        cursor.InsertBreak(2)  # wdSectionBreakNextPage
        following = document.Sections(index + 1)
        following.PageSetup.DifferentFirstPageHeaderFooter = False
        following.PageSetup.BottomMargin = 35 * 72 / 25.4
        document.Repaginate()
        new_start = int(following.Range.Start)
        if int(document.Range(new_start, new_start).Information(3)) != first_page + 1:
            raise RuntimeError('Разрыв первого листа КП/ДП изменил пагинацию; COM-изменения не сохранены')
        form = 4 if getattr(report, 'project_standard', 'eskd') == 'spds' else 3
        report.add_auto_fixed(f'КП/ДП: резерв 60 мм оставлен на первом листе текста, последующая секция получает 35 мм и форму {form}')
        return


def check_layout_records(records, objects, report, work_type=None):
    """Снимки физических страниц отделены от COM для проверки алгоритма."""
    body = [r for r in records if not r.get('toc')]
    for index, record in enumerate(body):
        if record.get('subheading') and not record.get('table'):
            page = record['page']
            before = after = 0
            for previous in reversed(body[:index]):
                if previous['end_page'] != page or any(previous.get(key) for key in ('heading', 'table', 'drawing', 'caption')):
                    break
                before += previous['last_lines'] if previous['text'] else 0
            for following in body[index + 1:]:
                if following['page'] != record['end_page'] or any(following.get(key) for key in ('heading', 'table', 'drawing', 'caption')):
                    break
                after += following['first_lines'] if following['text'] else 0
            at_top = record.get('at_top', False)
            if (not at_top and before < 3) or after < 3:
                report.add_warning(f'Страница {page}: около заголовка «{record["text"][:70]}» меньше трёх строк текста (СТО п. 7.4.10)')

    prose = [r for r in body if r['text'] and not r.get('heading')
             and not r.get('caption') and not r.get('drawing') and not r.get('table') and r.get('zone', 'BODY') in ('BODY', 'APPENDIX')]
    for obj in objects:
        reference = next((r for r in prose if check_reference_in_text(obj['kind'], obj['number'], r['text'])[0] == 'VALID'), None)
        if reference is not None:
            wrong_page = obj['page'] not in (reference['end_page'], reference['end_page'] + 1)
            intervening = any(reference['end'] <= r['start'] < obj['start'] for r in prose)
            if obj['start'] < reference['start'] or wrong_page or intervening:
                name = 'Таблица' if obj['kind'] == 'tab' else 'Рисунок'
                report.add_warning(f'{name} {obj["number"]}: объект расположен не непосредственно после первой ссылки или не на следующей странице (СТО п. {"7.6.2" if obj["kind"] == "tab" else "7.7.1"})')
        if obj.get('caption_page') is not None and obj['caption_page'] != obj.get('caption_object_page', obj['page']):
            report.add_warning(f'Объект {obj["number"]}: подпись отделена от объекта страницей')

    actual = {}
    for record in body:
        if record.get('heading') and not record.get('table'):
            actual.setdefault(normalize_title(record['text']), record['printed_page'])
    for record in records:
        if not record.get('toc'):
            continue
        match = re.match(r'^(.*?)(?:\t|\.{2,}|…)\s*(\d+)\s*$', record['text'])
        if match and normalize_title(match.group(1)) in actual:
            expected = actual[normalize_title(match.group(1))]
            if int(match.group(2)) != expected:
                report.add_warning(f'Содержание: «{match.group(1)}» указывает страницу {match.group(2)}, фактическая — {expected} (СТО п. 6.4.1)')

    for title, max_pages, min_pages in (('АННОТАЦИЯ', 1, 0), ('ABSTRACT', 1, 0), ('ВВЕДЕНИЕ', 4, 2), ('ЗАКЛЮЧЕНИЕ', 5 if work_type in ('spo', 'spo_work', 'spo_project') else None, 0)):
        start = next((i for i, r in enumerate(body) if r['text'].upper() == title), None)
        if start is None or max_pages is None:
            continue
        end = next((i for i in range(start + 1, len(body))
                    if body[i].get('heading') and not body[i].get('subheading')), len(body))
        content = [r for r in body[start:end] if r['text']]
        pages = content[-1]['end_page'] - content[0]['page'] + 1
        if pages > max_pages or (min_pages and pages < min_pages and work_type in (None, 'bachelor', 'master', 'specialist', 'kp', 'dp', 'kr', 'nkr_dissertation')):
            report.add_warning(f'Раздел «{title}»: фактический объём {pages} стр.; проверьте {"рекомендуемый " if title == "ВВЕДЕНИЕ" else ""}объём по СТО п. {"6.3.6" if title in ("АННОТАЦИЯ", "ABSTRACT") else "6.6" if title == "ВВЕДЕНИЕ" else "6.8"}')


def caption_record_before_table(records, start):
    """Общая единица над таблицей принадлежит таблице, а не основному тексту."""
    from .table_text import is_table_unit_label
    preceding = [r for r in records if r['end'] <= start and r['text']]
    if not preceding:
        return None
    nearest = preceding[-1]
    if cfg.RE_TABLE_CAPTION.match(nearest['text']):
        return nearest
    if is_table_unit_label(nearest['text']) and len(preceding) > 1:
        caption = preceding[-2]
        if cfg.RE_TABLE_CAPTION.match(caption['text']):
            nearest['caption'] = True
            return caption
    return None


def check_word_layout(document, report, work_type=None):
    document.Repaginate()
    page_starts = {}
    def page_start(page):
        if page not in page_starts:
            page_starts[page] = document.GoTo(What=1, Which=1, Count=page).Start
        return page_starts[page]
    def point(position):
        return document.Range(position, position)
    def lines(start, end):
        if end <= start:
            return 0
        rng = document.Range(start, end)
        return int(rng.ComputeStatistics(1)) if rng.Text.strip() else 0

    records, objects = [], []
    floating_positions = [int(shape.Anchor.Start) for shape in getattr(document, 'Shapes', ())]
    in_toc = False
    zone = 'TITLE_ASSIGNMENT'
    multiline_formulas = 0
    for paragraph in document.Paragraphs:
        rng = paragraph.Range
        text = rng.Text.strip('\r\x07\n\f ').strip()
        start, end = int(rng.Start), max(int(rng.Start), int(rng.End) - 1)
        page = int(point(start).Information(3))
        end_page = int(point(end).Information(3))
        in_table = bool(rng.Information(12))
        heading_level = int(paragraph.OutlineLevel) if not in_table else 10
        structural = bool(cfg.RE_STANDARD_STRUCTURAL_HEADINGS.fullmatch(text))
        if work_type in ('lab', 'prac'):
            structural |= bool(cfg.RE_LAB_HEADINGS.fullmatch(re.sub(r'[\s\\/.:;]+$', '', text)))
        heading = not in_table and (structural or heading_level in (1, 2, 3, 4) or bool(re.match(r'^\d+(?:\.\d+){0,3}\s+[А-ЯЁA-Z]', text)))
        if text.upper() in ('СОДЕРЖАНИЕ', 'ОГЛАВЛЕНИЕ'):
            in_toc = True
        elif heading and not re.search(r'(?:\t|\.{2,}|…)\s*\d+$', text):
            in_toc = False
        style_ref = rng.Style if not in_table else ''
        style = str(style_ref if isinstance(style_ref, (str, int, float)) else getattr(style_ref, 'NameLocal', '')).casefold()
        toc = in_toc or bool(re.match(r'^(?:toc|оглавление)\s*\d', style))
        upper = text.upper()
        if upper in ('АННОТАЦИЯ', 'ABSTRACT'):
            zone = 'ANNOTATION'
        elif upper in ('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ', 'СПИСОК ЛИТЕРАТУРЫ', 'БИБЛИОГРАФИЧЕСКИЙ СПИСОК'):
            zone = 'REFERENCES'
        elif cfg.RE_APPENDIX.match(text):
            zone = 'APPENDIX'
        elif heading and not toc:
            zone = 'BODY'
        tab = cfg.RE_TABLE_CAPTION.match(text)
        fig = cfg.RE_FIGURE_CAPTION.match(text)
        continuation = bool(re.match(r'^(Продолжение|Окончание)\s+(таблицы|приложения)\b', text, re.I))
        drawing = bool(rng.InlineShapes.Count) or any(start <= offset < int(rng.End) for offset in floating_positions)
        record = dict(text=text, zone=zone, start=start, end=int(rng.End), page=page, end_page=end_page,
                      printed_page=int(point(start).Information(1)), table=in_table,
                      heading=heading and not toc, toc=toc, caption=bool(tab or fig or continuation), drawing=drawing,
                      subheading=not toc and (heading_level in (2, 3, 4) or bool(re.match(r'^\d+(?:\.\d+){1,3}\s+', text))))
        if in_table:
            record['first_lines'], record['last_lines'], record['at_top'] = 0, 0, False
        else:
            first_end = min(end, page_start(page + 1)) if end_page > page else end
            last_start = max(start, page_start(end_page))
            record['first_lines'], record['last_lines'] = lines(start, first_end), lines(last_start, end)
            record['at_top'] = not document.Range(page_start(page), start).Text.strip()
        records.append(record)
        equation = bool(getattr(getattr(rng, 'OMaths', None), 'Count', 0))
        if not in_table and zone in ('BODY', 'APPENDIX') and equation:
            line_count = int(rng.ComputeStatistics(1))
            if line_count > 1:
                multiline_formulas += 1
                report.add_warning(f'Страница {page}: формула занимает {line_count} строк; проверьте разрыв на знаке операции и повтор знака (СТО п. 7.5.1)')
        if fig and not toc:
            _, sheet = split_figure_sheet(fig.group(3) or '')
            if sheet in (None, 1):
                image = record if drawing else None
                if image is None:
                    for candidate in reversed(records[:-1]):
                        if candidate['drawing']:
                            image = candidate
                            break
                        if candidate.get('heading') or candidate.get('table') or candidate.get('caption'):
                            break
                if image and image['drawing']:
                    objects.append(dict(kind='fig', number=fig.group(2), start=image['start'], page=image['page'],
                                        caption_page=page, caption_object_page=image['end_page']))
    for table in document.Tables:
        start = int(table.Range.Start)
        prior = caption_record_before_table(records, start)
        match = cfg.RE_TABLE_CAPTION.match(prior['text']) if prior else None
        if match:
            objects.append(dict(kind='tab', number=match.group(2), start=start,
                                page=int(point(start).Information(3)), caption_page=prior['end_page']))
    check_layout_records(records, objects, report, work_type)
    report.set_check('Формулы: фактические переносы Word', 'needs_review' if multiline_formulas else 'checked',
                     f'Многострочных математических объектов: {multiline_formulas}; точки автоматического переноса проверяет автор.')
    report.stats['layout_checked'] = True
    report.set_check('Фактическая вёрстка Word', 'checked',
                     'Проверены страницы объектов, отрыв подписей, строки около заголовков и содержание. Сложные композиции проверяются отдельно.')
