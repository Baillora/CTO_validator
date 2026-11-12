"""Перенос таблиц через Word Range/Cells без обращения к Rows/Columns.

Пакет WordOpenXML сохраняет отношения изображений и полей. Разрез через
продолжающееся вертикальное объединение запрещен, неподдерживаемое сохраняется.
"""
import copy
import re

from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from lxml.etree import tostring

from .colors import debug, debug_exception
from . import config as cfg


def configure_word_automation(application):
    """Настраивает отдельный Word до открытия документов и импорта XML.

    DisplayAlerts не управляет предупреждениями безопасности. Режим
    msoAutomationSecurityForceDisable (3) запрещает VBA для документов,
    открываемых автоматизацией; он действует до закрытия этого экземпляра Word.
    """
    application.AutomationSecurity = 3
    application.Visible = False
    application.DisplayAlerts = False


class TableSplitSkipped(ValueError):
    """Штатный отказ от небезопасного разрезания без изменения таблицы."""


def automatic_word_options(doc, items):
    """Выбирает поддерживаемые режимы по явной структуре документа."""
    from .title_layout import iter_zoned_blocks
    names = {node.get(qn('w:name')) for node in doc._element.iter(qn('w:bookmarkStart'))}
    options = {}
    if {'sto_title_city_year', 'sto_title_work_title'} <= names:
        options['fit_title'] = True
    protected = {qn('w:drawing'), qn('w:pict'), qn('w:object')}
    for block, zone, _ in iter_zoned_blocks(doc, items):
        if zone not in ('BODY', 'APPENDIX'):
            continue
        for table in block.iter(qn('w:tbl')):
            ancestors = list(table.iterancestors())
            if not any(node.tag in protected for node in ancestors) and any(
                    node.tag == qn('w:tbl') for node in ancestors):
                options['complex_tables'] = True
                return options
    return options


def table_xml(package, allow_nested=False):
    root = parse_xml(package.encode('utf-8') if isinstance(package, str) else package)
    body = next(root.iter(qn('w:body')), None)
    if body is None:
        raise ValueError('WordOpenXML не содержит body')
    tables = [node for node in body if node.tag == qn('w:tbl')]
    if len(tables) != 1 or (not allow_nested and next(tables[0].iterdescendants(qn('w:tbl')), None) is not None):
        raise TableSplitSkipped('Вложенная/неоднозначная таблица сохранена без разрезания')
    return root, tables[0]


def header_count(table):
    count = 0
    for row in table.findall(qn('w:tr')):
        pr = row.find(qn('w:trPr'))
        flag = pr.find(qn('w:tblHeader')) if pr is not None else None
        if flag is None or flag.get(qn('w:val')) in ('0', 'false', 'off'):
            break
        count += 1
    return max(count, 1)


def safe_boundary(table, cut):
    rows = table.findall(qn('w:tr'))
    if not header_count(table) < cut < len(rows):
        return False
    return not any(node.get(qn('w:val'), 'continue') != 'restart'
                   for node in rows[cut].xpath('./w:tc/w:tcPr/w:vMerge'))


def earlier_safe_boundary(table, cut):
    """Переносит объединённую группу целиком, не копируя её данные."""
    return next((candidate for candidate in range(cut, header_count(table), -1)
                 if safe_boundary(table, candidate)), None)


def _freeze_header_sequences(row):
    """Повторяет cached-результат SEQ, не создавая новый счётчик во второй шапке."""
    for field in list(row.iter(qn('w:fldSimple'))):
        if re.match(r'\s*SEQ\b', field.get(qn('w:instr'), ''), re.I):
            if not ''.join(field.itertext()).strip() or not any((n.text or '').strip() for n in field.iter(qn('w:t'))):
                raise TableSplitSkipped('В поле SEQ шапки нет сохранённого результата; обновите поля Word')
            parent, index = field.getparent(), field.getparent().index(field)
            for child in list(field):
                parent.insert(index, child)
                index += 1
            parent.remove(field)
    stack, sequences = [], []
    for node in list(row.iter()):
        if node.tag == qn('w:fldChar'):
            kind = node.get(qn('w:fldCharType'))
            if kind == 'begin':
                stack.append(dict(code=[], controls=[node], text=[], result=False))
            elif kind == 'separate' and stack:
                stack[-1]['controls'].append(node)
                stack[-1]['result'] = True
            elif kind == 'end' and stack:
                current = stack.pop()
                current['controls'].append(node)
                if re.match(r'\s*SEQ\b', ''.join(n.text or '' for n in current['code']), re.I):
                    sequences.append(current)
        elif node.tag == qn('w:instrText') and stack and not stack[-1]['result']:
            stack[-1]['code'].append(node)
        elif node.tag == qn('w:t'):
            for current in stack:
                if current['result']:
                    current['text'].append(node.text or '')
    if stack:
        raise TableSplitSkipped('Незавершённое поле в повторяемой шапке')
    for current in sequences:
        if not ''.join(current['text']).strip():
            raise TableSplitSkipped('В поле SEQ шапки нет сохранённого результата; обновите поля Word')
        for node in current['controls'] + current['code']:
            if node.getparent() is not None:
                node.getparent().remove(node)


REVISION_TAGS = {qn('w:' + name) for name in (
    'ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveFromRangeEnd',
    'moveToRangeStart', 'moveToRangeEnd', 'cellIns', 'cellDel', 'cellMerge',
    'pPrChange', 'rPrChange', 'trPrChange', 'tcPrChange', 'tblPrChange',
    'tblGridChange', 'sectPrChange', 'customXmlInsRangeStart', 'customXmlInsRangeEnd',
    'customXmlDelRangeStart', 'customXmlDelRangeEnd',
    'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd',
    'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd')}


def split_package(package, cut, label, complex_tables=False):
    root, table = table_xml(package, allow_nested=complex_tables)
    if not safe_boundary(table, cut):
        raise TableSplitSkipped('Разрез через шапку/вертикальное объединение запрещен')
    rows = table.findall(qn('w:tr'))
    for row in rows[:header_count(table)] if not complex_tables else ():
        if any(node.tag in {qn('w:ins'), qn('w:del'), qn('w:moveFrom'), qn('w:moveTo')}
               or node.tag == qn('w:instrText') and re.match(r'\s*SEQ\b', node.text or '', re.IGNORECASE)
               or node.tag == qn('w:fldSimple') and re.match(r'\s*SEQ\b', node.get(qn('w:instr'), ''), re.IGNORECASE)
               for node in row.iter()):
            raise TableSplitSkipped('Шапка с исправлениями/полями SEQ требует ручной проверки перед разрезанием')
    second = copy.deepcopy(table)
    for row in list(second.findall(qn('w:tr'))):
        second.remove(row)
    next_drawing_id = max([int(n.get('id', '0')) for n in root.iter(qn('wp:docPr'))] + [0]) + 1
    next_revision_id = max([int(n.get(qn('w:id'))) for n in root.iter()
                            if n.tag in REVISION_TAGS and (n.get(qn('w:id')) or '').isdigit()] + [0]) + 1
    revision_ids = {}
    for index, row in enumerate(rows[:header_count(table)] + rows[cut:]):
        clone = copy.deepcopy(row)
        if index < header_count(table):
            if complex_tables:
                _freeze_header_sequences(clone)
            # Закладки исходной шапки остаются в первой части. Повторять их
            # идентификаторы в том же документе нельзя.
            for node in list(clone.iter()):
                if node.tag in {qn('w:bookmarkStart'), qn('w:bookmarkEnd'), qn('w:commentRangeStart'),
                                qn('w:commentRangeEnd'), qn('w:commentReference')}:
                    node.getparent().remove(node)
                elif node.tag == qn('wp:docPr'):
                    node.set('id', str(next_drawing_id))
                    next_drawing_id += 1
                elif complex_tables and node.tag in REVISION_TAGS:
                    old_id = node.get(qn('w:id'))
                    if old_id is not None:
                        if old_id not in revision_ids:
                            revision_ids[old_id] = str(next_revision_id)
                            next_revision_id += 1
                        node.set(qn('w:id'), revision_ids[old_id])
        second.append(clone)
    for row in rows[cut:]:
        table.remove(row)
    paragraph = OxmlElement('w:p')
    props = OxmlElement('w:pPr')
    paragraph.append(props)
    for name, attrs in (('keepNext', {}), ('spacing', {'before': '0', 'after': '0'}),
                        ('ind', {'left': '0', 'firstLine': '0'}), ('jc', {'val': 'right'})):
        node = OxmlElement('w:' + name)
        for key, value in attrs.items():
            node.set(qn('w:' + key), value)
        props.append(node)
    if complex_tables:
        props.insert(1, OxmlElement('w:pageBreakBefore'))
    run = OxmlElement('w:r')
    rpr = OxmlElement('w:rPr')
    fonts = OxmlElement('w:rFonts')
    for name in ('ascii', 'hAnsi', 'cs'):
        fonts.set(qn('w:' + name), 'Liberation Serif')
    rpr.append(fonts)
    size = OxmlElement('w:sz')
    size.set(qn('w:val'), '24')
    rpr.append(size)
    run.append(rpr)
    text = OxmlElement('w:t')
    text.text = label
    run.append(text)
    paragraph.append(run)
    table.addnext(second)
    table.addnext(paragraph)
    return tostring(root, encoding='unicode')


def _table_row_pages(table, outer_only=False):
    pages = {}
    level = int(getattr(table, 'NestingLevel', 1))
    for cell in table.Range.Cells:
        if outer_only and int(getattr(cell, 'NestingLevel', level)) != level:
            continue
        start = cell.Range.Duplicate
        start.Collapse(1)
        page = start.Information(3)
        row = cell.RowIndex
        pages[row] = min(pages.get(row, page), page)
    return pages


def _move_orphan_header(document, table, xml, row_pages, complex_tables=False):
    count = header_count(xml)
    first_data = row_pages.get(count + 1)
    if first_data is None or not any(page < first_data for row, page in row_pages.items() if row <= count):
        return row_pages, None
    before = document.Range(max(0, table.Range.Start - 800), table.Range.Start)
    caption = None
    for index in range(before.Paragraphs.Count, 0, -1):
        candidate = before.Paragraphs(index).Range
        value = candidate.Text.strip()
        if not value:
            continue
        if re.match(r'^(?:Таблица\s+|(?:Продолжение|Окончание)\s+(?:таблицы|приложения)\s+)', value, re.IGNORECASE):
            caption = candidate
        break
    if caption is None:
        return row_pages, 'шапка осталась без строки данных; не найдена безопасная подпись для переноса'
    caption.ParagraphFormat.KeepWithNext = True
    caption.ParagraphFormat.PageBreakBefore = True
    document.Repaginate()
    updated = _table_row_pages(table, outer_only=complex_tables) if complex_tables else _table_row_pages(table)
    first_data = updated.get(count + 1)
    if first_data is None or any(page < first_data for row, page in updated.items() if row <= count):
        return updated, 'шапка и первая строка данных не помещаются вместе; проверьте высоту строк'
    return updated, None


def _outer_tables(document):
    return [table for table in document.Tables if int(getattr(table, 'NestingLevel', 1)) == 1]


def _replace_table_block(document, table, index, package, row_counts, complex_tables=False):
    """Вставляет части на уровне body, проверяя результат импорта Word.

    Начало Table.Range находится в первой ячейке. InsertXML непосредственно
    в этот Range может импортировать части внутрь исходной таблицы. Создаём
    отдельную точку вставки до удаления: Word сдвинет её вместе с границей
    документа, если Delete удалит также граничный абзац хвостовой таблицы.
    После удаления вставляем части в этот отслеживаемый Range.
    Ошибка после Delete отменяет COM-обновление целиком у вызывающей стороны.
    """
    start, old_count = int(table.Range.Start), int(document.Tables.Count)
    if complex_tables:
        outer = _outer_tables(document)
        old_count = len(outer)
        outer_index = sum(int(candidate.Range.Start) < start for candidate in outer)
    target = document.Range(start, start)
    table.Delete()
    target.Collapse(1)  # wdCollapseStart: диапазон уже учитывает результат Delete
    debug(f'Word: таблица {index}, точка вставки после удаления: {start} → {int(target.Start)}')
    if target.Information(12):  # wdWithInTable
        raise RuntimeError('Точка вставки продолжения осталась внутри таблицы')
    target.InsertXML(package)
    document.Repaginate()
    new_count = len(_outer_tables(document)) if complex_tables else int(document.Tables.Count)
    debug(f'Word: вставка частей таблицы {index}, таблиц до/после: {old_count}/{new_count}')
    if new_count != old_count + 1:
        raise RuntimeError(f'Word не создал две отдельные таблицы: до {old_count}, после {new_count}')
    for offset, expected in enumerate(row_counts):
        imported_table = _outer_tables(document)[outer_index + offset] if complex_tables else document.Tables(index + offset)
        _, imported = table_xml(imported_table.Range.WordOpenXML, allow_nested=complex_tables)
        actual = len(imported.findall(qn('w:tr')))
        if actual != expected:
            raise RuntimeError(f'Word изменил число строк части таблицы {index + offset}: {actual} вместо {expected}')


def paginate_tables(document, complex_tables=False):
    # Fields.Update и открытие документа не гарантируют готовность номеров страниц.
    document.Repaginate()
    warnings, index, operations = [], 1, 0
    while index <= document.Tables.Count:
        if operations >= 100:
            warnings.append('Достигнут предел разрезания таблиц; проверьте оставшиеся продолжения вручную')
            break
        table = document.Tables(index)
        if complex_tables and int(getattr(table, 'NestingLevel', 1)) != 1:
            index += 1
            continue
        mutating = False
        try:
            package = table.Range.WordOpenXML
            _, xml = table_xml(package, allow_nested=complex_tables)
            row_pages = _table_row_pages(table, outer_only=True) if complex_tables else _table_row_pages(table)
            debug(f'Word: таблица {index}, строки/страницы {row_pages}')
            if not row_pages:
                raise TableSplitSkipped('Не удалось определить страницы строк')
            if complex_tables:
                row_pages, orphan_warning = _move_orphan_header(document, table, xml, row_pages, complex_tables=True)
            else:
                row_pages, orphan_warning = _move_orphan_header(document, table, xml, row_pages)
            if orphan_warning:
                warnings.append(f'Таблица {index}: {orphan_warning}; разрезание не выполнено')
                index += 1
                continue
            first_page = min(row_pages.values())
            candidate = next((row - 1 for row in sorted(row_pages)
                              if row > header_count(xml) + 1 and row_pages[row] > first_page), None)
            debug(f'Word: таблица {index}, строк шапки {header_count(xml)}, разрез после строки {candidate}')
            if candidate is None:
                # Одна ячейка может сама занимать несколько страниц.
                end = table.Range.Duplicate
                end.Collapse(0)
                if end.Information(3) > first_page:
                    warnings.append(f'Таблица {index}: строка/шапка пересекает страницы; продолжение требует ручной проверки')
                index += 1
                continue
            if not safe_boundary(xml, candidate):
                adjusted = earlier_safe_boundary(xml, candidate) if complex_tables else None
                if adjusted is None:
                    raise TableSplitSkipped('Перенос пересекает вертикально объединенную ячейку; объединённая группа не имеет безопасной границы')
                debug(f'Word: таблица {index}, объединённая группа целиком переносится после строки {adjusted}')
                candidate = adjusted
            before = document.Range(max(0, table.Range.Start - 800), table.Range.Start)
            matches = list(re.finditer(r'(?:Таблица|(?:Продолжение|Окончание)\s+таблицы)\s+(\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)', before.Text, re.IGNORECASE))
            if matches:
                suffix = 'таблицы ' + matches[-1].group(1)
            else:
                apps = re.findall(r'(?:ПРИЛОЖЕНИЕ|(?:Продолжение|Окончание)\s+приложения)\s+([А-ЯA-Z])', before.Text, re.IGNORECASE)
                if not apps:
                    raise TableSplitSkipped('Не найдена подпись таблицы или приложения')
                suffix = 'приложения ' + apps[-1].upper()
            # Если последняя часть снова разрезается, она становится продолжением.
            previous = before.Paragraphs(before.Paragraphs.Count).Range
            replacement = split_package(package, candidate, 'Окончание ' + suffix, complex_tables=complex_tables)
            mutating = True
            ending = re.match(r'^[^\S\r\n]*(Окончание)(?=\s)', previous.Text, re.IGNORECASE)
            if ending:
                tables_before_rename = int(document.Tables.Count)
                # Полный Paragraph.Range включает \r. Его замена склеивает
                # соседние таблицы, даже при добавлении нового \r в Text.
                # Меняем только слово: номер, поля и разделитель остаются живыми.
                prefix = previous.Duplicate
                prefix.SetRange(Start=int(previous.Start) + ending.start(1),
                                End=int(previous.Start) + ending.end(1))
                prefix.Text = 'Продолжение'
                if int(document.Tables.Count) != tables_before_rename:
                    raise RuntimeError('Word склеил части таблицы при изменении подписи; обновление не сохранено')
                debug(f'Word: подпись таблицы {index} изменена на «Продолжение» с сохранением знака абзаца')
            row_count = len(xml.findall(qn('w:tr')))
            if complex_tables:
                _replace_table_block(document, table, index, replacement,
                                     (candidate, header_count(xml) + row_count - candidate), complex_tables=True)
            else:
                _replace_table_block(document, table, index, replacement,
                                     (candidate, header_count(xml) + row_count - candidate))
            mutating = False
            operations += 1
        except Exception as error:
            if mutating or not isinstance(error, TableSplitSkipped):
                debug_exception()
            else:
                debug(f'Word: таблица {index}, автоматическое разрезание пропущено: {error}')
            if mutating:
                # COM не обещает атомарности InsertXML. Прерываем обновление:
                # вызывающая сторона закрывает Word без Save, оставляя DOCX до COM.
                raise RuntimeError('Word не завершил вставку продолжения таблицы; обновление не сохранено') from error
            warnings.append(f'Таблица {index}: автоматическое продолжение не выполнено ({error}); исходная структура сохранена, проверьте в Word')
        index += 1
    return warnings


def update_word_fields(document):
    """Обновляет также колонтитулы и поля внутри сгруппированных текстовых рамок."""
    document.Fields.Update()
    for story in getattr(document, 'StoryRanges', ()):
        current = story
        for _ in range(100):
            if current is None:
                break
            current.Fields.Update()
            current = current.NextStoryRange
        else:
            raise RuntimeError('Превышен предел обхода связанных областей Word')

    def update_shape(shape, depth=0):
        if depth > 20:
            raise ValueError('Слишком глубокая группа фигур в колонтитуле')
        kind = int(shape.Type)
        if kind == 6:  # msoGroup
            for child in shape.GroupItems:
                update_shape(child, depth + 1)
        elif kind in (1, 17) and shape.TextFrame.HasText:  # msoAutoShape, msoTextBox
            shape.TextFrame.TextRange.Fields.Update()
    for section in getattr(document, 'Sections', ()):
        for collection in (section.Headers, section.Footers):
            for header in collection:
                if header.Exists:
                    header.Range.Fields.Update()
                    for shape in header.Shapes:
                        update_shape(shape)
    for shape in getattr(document, 'Shapes', ()):
        update_shape(shape)


def update_page_statistics(document, report):
    from .annotations import is_summary, replace_summary_counts
    document.Repaginate()
    pages = int(document.ComputeStatistics(2))
    if getattr(report, '_unresolved_reference_numbers', False):
        report.add_warning('Статистика аннотации не заполнена: часть номеров источников не определена однозначно')
        report.stats['pages_count'] = pages
        return
    candidates, in_annotation = [], False
    for paragraph in document.Paragraphs:
        text = paragraph.Range.Text.strip()
        if text.upper() in ('АННОТАЦИЯ', 'ABSTRACT'):
            in_annotation = True
            continue
        if in_annotation and (cfg.RE_STANDARD_STRUCTURAL_HEADINGS.match(text)
                              or re.match(r'^\d+\s+[А-ЯA-Z]', text)):
            in_annotation = False
        template = bool(re.match(r'^Работа (?:включает|содержит)\b', text, re.IGNORECASE) and re.search(r'_{2,}', text))
        if in_annotation and (template or is_summary(text)):
            xml = parse_xml(paragraph.Range.WordOpenXML.encode('utf-8'))
            body = next(xml.iter(qn('w:body')), xml)
            if any(n.tag in {qn('w:' + name) for name in ('fldSimple', 'fldChar', 'ins', 'del', 'bookmarkStart',
                                                          'footnoteReference', 'endnoteReference', 'hyperlink', 'sdt')} for n in body.iter()):
                if replace_summary_counts(text, report.stats, pages) != text or template:
                    report.add_warning('Статистика аннотации содержит поля/правки/сноски и сохранена без замены')
            else:
                # Удаление знака абзаца делает сохранённый Paragraph COM
                # ненадёжным: следующая запись может затронуть соседний абзац.
                # Храним отдельный живой Range, исключая также конец ячейки.
                content = paragraph.Range.Duplicate
                original = content.Text
                content.End -= len(original) - len(original.rstrip('\r\x07'))
                candidates.append(dict(content=content, original=content.Text,
                                       template=template, expected=content.Text))

    def replace_candidate(candidate, value):
        content = candidate['content']
        if content.Text != candidate['expected']:
            raise RuntimeError('Диапазон статистики аннотации изменился; обновление Word не сохранено')
        if value != candidate['expected']:
            content.Text = value
            if content.Text != value:
                raise RuntimeError('Word не сохранил диапазон статистики аннотации; обновление не сохранено')
            candidate['expected'] = value

    for attempt in range(3):
        debug(f'Аннотация: проход {attempt + 1}, страниц {pages}, строк статистики {len(candidates)}')
        for candidate in candidates:
            updated = (report.annotation_summary(pages) if candidate['template'] else
                       replace_summary_counts(candidate['original'], report.stats, pages))
            replace_candidate(candidate, updated)
        update_word_fields(document)
        for toc in document.TablesOfContents:
            toc.Update()
        document.Repaginate()
        current = int(document.ComputeStatistics(2))
        if current == pages:
            report.stats['pages_count'] = current
            return
        pages = current
    for candidate in candidates:
        replace_candidate(candidate, candidate['original'])
    report.stats['pages_count'] = None
    report.add_warning('Число страниц после обновления полей не стабилизировалось; исходная строка статистики восстановлена')
