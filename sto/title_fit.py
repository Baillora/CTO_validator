"""Укладка размеченного титула по фактической вёрстке Word без изменения текста."""
import math


RULE = 'Вместимость титульного листа'
FACTORS = (0.85, 0.7, 0.55, 0.4, 0.25, 0.1, 0.0)
BOOKMARK_CITY = 'sto_title_city_year'
BOOKMARK_TITLE = 'sto_title_work_title'


def spacing_candidates(values):
    """Плавно уменьшает интервалы, не увеличивая их и не уходя ниже нуля.

    Каждая попытка рассчитывается от исходных значений, а не от предыдущей
    попытки: кегль, высота строки и отступы страницы не меняются.
    """
    original = tuple((float(before), float(after)) for before, after in values)
    if any(not math.isfinite(value) or value < 0 or value > 10000
           for pair in original for value in pair):
        raise ValueError('Интервалы титула должны быть определёнными неотрицательными значениями')
    previous = original
    for factor in FACTORS:
        candidate = tuple(tuple(min(value, round(value * factor, 1)) for value in pair)
                          for pair in original)
        if candidate != previous:
            yield candidate
            previous = candidate


def _paragraph_range(paragraph):
    value = paragraph.Range.Duplicate
    text = value.Text
    # Конец полного Paragraph.Range может попадать уже на следующую страницу.
    # Маркеры абзаца и ячейки исключаются только из копии диапазона.
    value.End -= len(text) - len(text.rstrip('\r\x07'))
    return value


def _marker_range(document, name):
    bookmarks = document.Bookmarks
    if not bookmarks.Exists(name):
        return None
    return bookmarks(name).Range


def _title_scope(document):
    city = _marker_range(document, BOOKMARK_CITY)
    title = _marker_range(document, BOOKMARK_TITLE)
    if city is None or title is None or int(title.Start) >= int(city.Start):
        return None
    paragraphs = [paragraph for paragraph in document.Paragraphs
                  if int(paragraph.Range.Start) < int(city.End)]
    if not paragraphs:
        return None
    city_paragraph = city.Paragraphs(1)
    if not city_paragraph.Range.Frames.Count:
        return None
    frame = city_paragraph.Range.Frames(1)
    # Для произвольно поставленного автором frame его координата может быть
    # относительной к тексту. Стандартные бланки закреплены относительно листа.
    if int(frame.RelativeVerticalPosition) != 1:
        return None
    return paragraphs, float(frame.VerticalPosition)


def _fits(paragraphs, city_top):
    geometry_known = True
    for paragraph in paragraphs:
        content = _paragraph_range(paragraph)
        point = content.Duplicate
        point.Collapse(0)  # wdCollapseEnd
        if int(point.Information(3)) != 1:  # wdActiveEndPageNumber
            return False, True
        if paragraph.Range.Frames.Count:
            continue
        # В закреплённой строке города используется wrap=none: Word может
        # оставить переполнившийся основной блок на первой странице поверх неё.
        # Проверяем поэтому и нижнюю координату обычных/табличных абзацев.
        position = float(point.Information(6))  # wdVerticalPositionRelativeToPage
        if not math.isfinite(position) or position < 0:
            geometry_known = False
            continue
        size = float(content.Font.Size)
        if not math.isfinite(size) or size <= 0 or size > 1000:
            # У смешанного диапазона Word возвращает wdUndefined.
            # Размер берём по последнему текстовому символу, не меняя диапазон.
            last = content.Duplicate
            if int(last.End) > int(last.Start):
                last.Start = int(last.End) - 1
            size = float(last.Font.Size)
        if not math.isfinite(size) or size <= 0 or size > 1000:
            geometry_known = False
            continue
        if position + size > city_top - 6:
            return False, True
    return True, geometry_known


def _check(report, status, detail):
    if report is not None:
        report.set_check(RULE, status, detail)


def fit_title_via_word(document, report=None):
    """Уменьшает только интервалы размеченного стандартного титула, если нужно.

    Возвращает True, если все его абзацы и ячейки помещаются на странице 1
    перед закреплённой строкой города. True без изменений также допустим.
    Отсутствие разметки не даёт права изменять произвольную первую страницу.
    Если одних интервалов недостаточно, восстанавливает исходное оформление.
    Ошибки COM не скрываются: вызывающая сторона должна закрыть Word без Save.
    """
    scope = _title_scope(document)
    if scope is None:
        detail = ('Не найден размеченный стандартный титул с закреплённым городом; '
                  'для автоподгонки примените --replace-title')
        _check(report, 'not_checked', detail)
        if report is not None:
            report.add_warning('Титульный лист: ' + detail)
        return False
    paragraphs, city_top = scope
    document.Repaginate()
    fits, geometry_known = _fits(paragraphs, city_top)
    if fits:
        detail = 'Титул занимает страницу 1; текст и размеры шрифтов сохранены'
        if not geometry_known:
            detail += '; координаты отдельных абзацев недоступны, проверьте отсутствие наложения на город'
        _check(report, 'checked' if geometry_known else 'needs_review', detail)
        return True

    adjustable, original = [], []
    for paragraph in paragraphs:
        if paragraph.Range.Frames.Count:
            continue
        props = paragraph.Range.ParagraphFormat
        if getattr(props, 'SpaceBeforeAuto', False) or getattr(props, 'SpaceAfterAuto', False):
            continue  # Не меняем авторский автоматический режим интервалов.
        pair = float(props.SpaceBefore), float(props.SpaceAfter)
        if any(not math.isfinite(value) or not 0 <= value <= 10000 for value in pair):
            continue
        if pair == (0, 0):
            continue
        adjustable.append(props)
        original.append(pair)

    def apply(values):
        for props, (before, after) in zip(adjustable, values):
            props.SpaceBefore, props.SpaceAfter = before, after

    try:
        for candidate in spacing_candidates(original):
            apply(candidate)
            document.Repaginate()
            fits, geometry_known = _fits(paragraphs, city_top)
            if fits:
                detail = ('Титул уложен на страницу 1 уменьшением интервалов; '
                          'текст, шрифты, подписи и положение города сохранены')
                if not geometry_known:
                    detail += '; отдельные координаты недоступны, проверьте нижнюю строку'
                _check(report, 'fixed' if geometry_known else 'needs_review', detail)
                if report is not None:
                    report.add_auto_fixed(detail)
                return True
    except Exception:
        # При ошибке после изменения интервалов не оставляем случайную
        # промежуточную попытку. Неудача восстановления прерывает COM-проход.
        apply(original)
        document.Repaginate()
        raise

    apply(original)
    document.Repaginate()
    detail = ('Одних интервалов недостаточно для одной страницы: проверьте длину '
              'реквизитов или компоновку; исходные интервалы, текст и размеры шрифтов сохранены')
    _check(report, 'needs_review', detail)
    if report is not None:
        report.add_warning('Титульный лист: ' + detail)
    return False
