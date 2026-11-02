"""Модель диапазонов аннотации: замена знака абзаца сдвигает Paragraph COM."""
from types import SimpleNamespace
from unittest.mock import Mock

from docx import Document


class AnnotationRange:
    def __init__(self, document, index, owner=None):
        self.document, self.index, self.owner = document, index, owner
        self.Start, self.End = 0, len(document.texts[index])

    @property
    def Duplicate(self):
        result = AnnotationRange(self.document, self.index)
        result.Start, result.End = self.Start, self.End
        return result

    @property
    def Text(self):
        return self.document.texts[self.index][self.Start:self.End]

    @Text.setter
    def Text(self, value):
        selected = self.Text
        original = self.document.texts[self.index]
        self.document.texts[self.index] = original[:self.Start] + value + original[self.End:]
        self.End = self.Start + len(value)
        self.document.writes.append((self.index, selected, value))
        if '\r' in selected or '\x07' in selected:
            self.document.replaced_paragraph_marks += 1
            if self.owner is not None:
                # Старый Paragraph после удаления его знака может указывать
                # на следующий абзац. Отдельный Range текста не удаляет знак.
                self.owner.index = min(self.index + 1, len(self.document.texts) - 1)

    @property
    def WordOpenXML(self):
        doc = Document()
        doc.add_paragraph(self.Text.rstrip('\r\x07'))
        return doc._element.xml


class AnnotationParagraph:
    def __init__(self, document, index):
        self.document, self.index = document, index

    @property
    def Range(self):
        return AnnotationRange(self.document, self.index, owner=self)


class FakeAnnotationDocument:
    def __init__(self, texts, page_counts):
        self.texts = list(texts)
        self.Paragraphs = [AnnotationParagraph(self, i) for i in range(len(texts))]
        self.Repaginate = Mock()
        self.ComputeStatistics = Mock(side_effect=page_counts)
        self.Fields = SimpleNamespace(Update=Mock())
        self.TablesOfContents = []
        self.writes = []
        self.replaced_paragraph_marks = 0
