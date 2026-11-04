"""Фактическая обратная связь Word при подгонке титула без изменения содержания."""
from types import SimpleNamespace
import unittest

from sto.title_fit import BOOKMARK_CITY, BOOKMARK_TITLE, RULE, fit_title_via_word, spacing_candidates
from sto.validator import NormocontrolReport


class Collection(list):
    @property
    def Count(self):
        return len(self)

    def __call__(self, index):
        return self[index - 1]


class Range:
    def __init__(self, paragraph, start=None, end=None):
        self.paragraph = paragraph
        self.Start = paragraph.start if start is None else start
        self.End = paragraph.start + len(paragraph.text) if end is None else end

    @property
    def Duplicate(self):
        return Range(self.paragraph, self.Start, self.End)

    @property
    def Text(self):
        return self.paragraph.text

    @property
    def Font(self):
        return self.paragraph.font

    @property
    def Frames(self):
        return self.paragraph.frames

    @property
    def ParagraphFormat(self):
        return self.paragraph.props

    @property
    def Paragraphs(self):
        return Collection([self.paragraph])

    def Collapse(self, direction):
        if direction == 0:
            self.Start = self.End
        else:
            self.End = self.Start

    def Information(self, key):
        paragraph = self.paragraph
        document = paragraph.document
        if paragraph.body:
            return 2 if key == 3 else 70
        if paragraph.frames:
            return paragraph.frame_page if key == 3 else paragraph.frames[0].VerticalPosition
        # Последний абзац таблицы может оказаться на другой странице,
        # хотя закреплённая строка города по-прежнему находится на первой.
        bottom = document.flow_bottom
        return (1 if bottom <= 800 else 2) if key == 3 else bottom - paragraph.font.Size


class Paragraph:
    def __init__(self, document, start, text, before=0, after=0, size=14, frame=None, body=False):
        self.document, self.start, self.text, self.body = document, start, text, body
        self.props = SimpleNamespace(SpaceBefore=before, SpaceAfter=after,
                                     SpaceBeforeAuto=False, SpaceAfterAuto=False,
                                     FirstLineIndent=0, LineSpacingRule=0,
                                     PageBreakBefore=body)
        self.font = SimpleNamespace(Name='Liberation Serif', Size=size, Bold=False)
        self.frames = Collection([frame] if frame is not None else [])
        self.frame_page = 1

    @property
    def Range(self):
        return Range(self)


class Bookmarks:
    def __init__(self, values):
        self.values = values

    def Exists(self, key):
        return key in self.values

    def __call__(self, key):
        return SimpleNamespace(Range=self.values[key].Range)


class Document:
    def __init__(self, base_height=620):
        self.base_height = base_height
        self.repaginations = 0
        self.fail_once_at = None
        self.unknown_geometry = False
        frame = SimpleNamespace(VerticalPosition=760, RelativeVerticalPosition=1)
        self.Paragraphs = Collection([
            Paragraph(self, 0, 'МИНИСТЕРСТВО\r', after=2, size=11),
            Paragraph(self, 100, 'Федеральное учреждение\r', after=2, size=12),
            Paragraph(self, 200, '«Университет»\r', after=10),
            Paragraph(self, 300, 'ОТЧЕТ\r', before=60, after=48),
            Paragraph(self, 400, 'Тема работы\r', before=14, after=36),
            Paragraph(self, 500, 'Преподаватель\r\x07', before=24, after=12),
            Paragraph(self, 600, 'Иванов И.И.\r\x07', after=2),
            Paragraph(self, 700, 'Красноярск 2026\r', frame=frame),
            Paragraph(self, 800, 'ВВЕДЕНИЕ\r', before=32, after=16, body=True),
            Paragraph(self, 900, 'Исходный текст основной части.\r', after=16, body=True),
        ])
        self.Bookmarks = Bookmarks({BOOKMARK_CITY: self.Paragraphs[7],
                                    BOOKMARK_TITLE: self.Paragraphs[3]})

    @property
    def flow_bottom(self):
        return self.base_height + sum(p.props.SpaceBefore + p.props.SpaceAfter
                                      for p in self.Paragraphs if not p.body and not p.frames)

    def Repaginate(self):
        self.repaginations += 1
        if self.repaginations == self.fail_once_at:
            raise RuntimeError('Сбой переразбивки Word')


def snapshot(document):
    return [(p.text, p.font.__dict__.copy(), p.props.__dict__.copy(),
             [frame.__dict__.copy() for frame in p.frames]) for p in document.Paragraphs]


class TitleFitTests(unittest.TestCase):
    def test_existing_one_page_title_is_not_changed(self):
        document = Document(base_height=500)
        before = snapshot(document)
        report = NormocontrolReport()
        self.assertTrue(fit_title_via_word(document, report))
        self.assertEqual(snapshot(document), before)
        self.assertEqual(document.repaginations, 1)
        self.assertEqual(report.checks[RULE]['status'], 'checked')

    def test_overflowing_signature_table_fits_using_intervals_not_fonts_or_text(self):
        document = Document()
        before = snapshot(document)
        report = NormocontrolReport()
        self.assertGreater(document.flow_bottom, 800)
        self.assertTrue(fit_title_via_word(document, report))
        self.assertLessEqual(document.flow_bottom, 754)
        after = snapshot(document)
        self.assertEqual([p[:2] for p in after], [p[:2] for p in before])
        self.assertEqual(after[7:], before[7:])  # Город, его frame и основная часть.
        self.assertLess(after[3][2]['SpaceBefore'], before[3][2]['SpaceBefore'])
        self.assertGreaterEqual(after[3][2]['SpaceBefore'], 0)
        self.assertEqual(report.checks[RULE]['status'], 'fixed')

    def test_overlap_with_city_is_fixed_even_when_word_reports_one_page(self):
        document = Document(base_height=570)
        self.assertLess(document.flow_bottom, 800)
        self.assertGreater(document.flow_bottom, 754)
        self.assertTrue(fit_title_via_word(document))
        self.assertLessEqual(document.flow_bottom, 754)

    def test_content_too_large_restores_all_original_intervals(self):
        document = Document(base_height=900)
        before = snapshot(document)
        report = NormocontrolReport()
        self.assertFalse(fit_title_via_word(document, report))
        self.assertEqual(snapshot(document), before)
        self.assertEqual(report.checks[RULE]['status'], 'needs_review')
        self.assertTrue(any('Одних интервалов недостаточно' in message for message in report.warnings))

    def test_unrecognized_first_page_is_not_touched(self):
        document = Document()
        document.Bookmarks.values.clear()
        before = snapshot(document)
        report = NormocontrolReport()
        self.assertFalse(fit_title_via_word(document, report))
        self.assertEqual(snapshot(document), before)
        self.assertEqual(document.repaginations, 0)
        self.assertEqual(report.checks[RULE]['status'], 'not_checked')

    def test_com_error_after_spacing_change_restores_before_propagating(self):
        document = Document()
        before = snapshot(document)
        document.fail_once_at = 2
        with self.assertRaisesRegex(RuntimeError, 'Сбой переразбивки'):
            fit_title_via_word(document)
        self.assertEqual(snapshot(document), before)

    def test_page_frame_position_is_required_for_safe_scope(self):
        document = Document()
        document.Paragraphs[7].frames[0].RelativeVerticalPosition = 0
        before = snapshot(document)
        self.assertFalse(fit_title_via_word(document))
        self.assertEqual(snapshot(document), before)

    def test_spacing_schedule_keeps_every_interval_nonnegative_and_monotone(self):
        original = ((60, 48), (0, 0), (0.1, 2))
        attempts = list(spacing_candidates(original))
        self.assertEqual(attempts[-1], ((0, 0), (0, 0), (0, 0)))
        for before, after in zip([original] + attempts, attempts):
            self.assertTrue(all(0 <= b <= a for pair_a, pair_b in zip(before, after)
                                for a, b in zip(pair_a, pair_b)))


if __name__ == '__main__':
    unittest.main()
