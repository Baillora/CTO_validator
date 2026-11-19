"""Чтение текста и действующего оформления Word для интеграционных проверок."""


def find_word_paragraph(document, prefix):
    """Ищет единственный абзац, учитывая типографские и обычные пробелы."""
    def normalized(value):
        return ' '.join(value.rstrip('\r\x07').split())

    expected = normalized(prefix)
    matches = [p for p in document.Paragraphs if normalized(p.Range.Text).startswith(expected)]
    if len(matches) != 1:
        raise AssertionError(f'Ожидался один абзац с началом {prefix!r}; найдено {len(matches)}')
    return matches[0]


def word_paragraph_text_range(paragraph):
    """Отдельный COM Range видимого текста, без конечных маркеров абзаца/ячейки."""
    content = paragraph.Range.Duplicate
    # Конец ячейки отображается в Text как '\r\x07', но занимает одну позицию End.
    if content.Text.endswith(('\r', '\x07')):
        content.End -= 1
    return content
