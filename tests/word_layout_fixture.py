"""Минимальная модель изменения COM-коллекции Tables; не эмулятор вёрстки Word."""
import copy
from types import SimpleNamespace
from unittest.mock import Mock

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

from sto.word_layout import header_count, table_xml


def row_key(row):
    return tuple(node.text or '' for node in row.iter(qn('w:t')))


class Collection(list):
    @property
    def Count(self):
        return len(self)

    def __call__(self, index):
        return self[index - 1]


class CaptionRange:
    """Диапазон подписи, включая значимый знак абзаца между таблицами."""
    def __init__(self, text, document, source=None):
        self._source = source if source is not None else self
        self._document, self._text = document, text
        self.Start, self.End = 0, len(text)

    @property
    def Duplicate(self):
        result = CaptionRange(self._source._text, self._document, self._source)
        result.Start, result.End = self.Start, self.End
        return result

    def SetRange(self, Start, End):
        self.Start, self.End = Start, End

    @property
    def Text(self):
        return self._source._text[self.Start:self.End]

    @Text.setter
    def Text(self, value):
        source, document = self._source, self._document
        selected = self.Text
        source._text = source._text[:self.Start] + value + source._text[self.End:]
        source.End = len(source._text)
        self.End = self.Start + len(value)
        if '\r' in selected and document.merge_on_caption_mark and document.Tables.Count > 1:
            # Word склеивает соседние таблицы при удалении разделяющего знака
            # абзаца, даже если новое значение Text также заканчивается \r.
            document.caption_mark_deletions += 1
            document.Tables.pop(0)


class FakeTableDocument:
    def __init__(self, package, pages, stale=False, shift_trailing_boundary=False, merge_on_caption_mark=False):
        _, table = table_xml(package)
        self.ready = not stale
        self.events = []
        self.pending = None
        self.document_end = 10000
        self.shift_trailing_boundary = shift_trailing_boundary
        self.merge_on_caption_mark = merge_on_caption_mark
        self.caption_mark_deletions = 0
        self.moved_positions = []
        self.ignore_import = self.corrupt_import = False
        self.insert_error = None
        self.data_pages = {row_key(row): pages[i + 1]
                           for i, row in enumerate(table.findall(qn('w:tr')))}
        self.Tables = Collection([self.make_table(table, pages, 'Таблица 1 – Данные\r')])
        self.Repaginate = Mock(side_effect=self.repaginate)
        self.target = SimpleNamespace(Start=0, End=0, Collapse=Mock(),
                                      Information=lambda _: False, InsertXML=Mock(side_effect=self.insert))

    def repaginate(self):
        self.ready = True

    def make_table(self, xml, pages, caption):
        document = self
        class Point:
            def __init__(self, row):
                self.row = row
                self.Duplicate = self
            def Collapse(self, direction):
                pass
            def Information(self, kind):
                return False if kind == 12 else pages[self.row] if document.ready else 1
        class TableRange:
            @property
            def Start(self):
                return (document.Tables.index(table) + 1) * 1000
            @property
            def WordOpenXML(self):
                root = Document()._element
                root.body.insert(0, copy.deepcopy(xml))
                return root.xml
            @property
            def Cells(self):
                return [SimpleNamespace(RowIndex=i, Range=Point(i)) for i in pages]
            @property
            def Duplicate(self):
                return Point(max(pages))
            def InsertXML(self, package):
                raise AssertionError('Вставка не должна выполняться внутри исходной таблицы')
        def delete():
            document.events.append('delete')
            index = document.Tables.index(table)
            # После первого импорта удаление хвостовой таблицы может убрать
            # граничный абзац. Старое целое Start становится недействительным,
            # а уже созданные диапазоны Word перемещает вместе с текстом.
            if document.shift_trailing_boundary and document.target.InsertXML.call_count and index == document.Tables.Count - 1:
                document.document_end = table.Range.Start - 1
                if document.target.Start > document.document_end:
                    document.moved_positions.append((document.target.Start, document.document_end))
                    document.target.Start = document.target.End = document.document_end
            document.pending = index
            document.pending_caption = table.caption.Text
            document.Tables.pop(index)
        table = SimpleNamespace(Range=TableRange(), Delete=Mock(side_effect=delete),
                                caption=CaptionRange(caption, self))
        return table

    def Range(self, start, end):
        if start == end:
            if start > self.document_end:
                raise ValueError('Значение лежит вне допустимого диапазона')
            self.events.append('anchor')
            self.target.Start, self.target.End = start, end
            return self.target
        table = next(t for t in self.Tables if t.Range.Start == end)
        return SimpleNamespace(Text=table.caption.Text,
                               Paragraphs=Collection([SimpleNamespace(Range=table.caption)]))

    def insert(self, package):
        self.events.append('insert')
        if self.pending is None:
            raise AssertionError('Нельзя вставлять XML до удаления исходной таблицы')
        if self.insert_error:
            raise self.insert_error
        if self.ignore_import:
            return
        body = next(parse_xml(package.encode()).iter(qn('w:body')))
        imported = body.findall(qn('w:tbl'))
        label = ''.join(node.text or '' for node in body.find(qn('w:p')).iter(qn('w:t')))
        if self.corrupt_import:
            imported[0].remove(imported[0].findall(qn('w:tr'))[-1])
        parts = []
        for index, xml in enumerate(imported):
            rows = xml.findall(qn('w:tr'))
            headers = header_count(xml)
            first_page = self.data_pages[row_key(rows[headers])]
            pages = {i + 1: first_page if i < headers else self.data_pages[row_key(row)]
                     for i, row in enumerate(rows)}
            caption = self.pending_caption if index == 0 else label + '\r'
            parts.append(self.make_table(xml, pages, caption))
        self.Tables[self.pending:self.pending] = parts
        self.pending = None
        self.document_end = 10000
