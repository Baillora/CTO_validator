"""Подписи 1.3.3.3: проверяем XML, включая невидимые для Paragraph.text поля."""
import base64
import tempfile
from pathlib import Path
import unittest

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from sto import config as cfg
from sto.captions import figure_caption_text
from sto.classifier import analyze_document_zones, ParagraphType
from sto.formatter import process_docx_document


def seq(paragraph, number, simple=True):
    if simple:
        field = OxmlElement('w:fldSimple')
        field.set(qn('w:instr'), ' SEQ Рисунок \\* ARABIC ')
        run, text = OxmlElement('w:r'), OxmlElement('w:t')
        text.text = number
        run.append(text)
        field.append(run)
        paragraph._p.append(field)
        return
    for kind, value in (('fldChar', 'begin'), ('instrText', ' SEQ Рисунок \\* ARABIC '),
                        ('fldChar', 'separate'), ('t', number), ('fldChar', 'end')):
        element = OxmlElement('w:' + kind)
        if kind == 'fldChar':
            element.set(qn('w:fldCharType'), value)
        else:
            element.text = value
        paragraph.add_run()._r.append(element)


def bookmark(paragraph, start=True):
    element = OxmlElement('w:bookmarkStart' if start else 'w:bookmarkEnd')
    element.set(qn('w:id'), '42')
    if start:
        element.set(qn('w:name'), '_RefFigure')
    paragraph._p.append(element)


class FigureCaptionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.doc = Document()
        self.doc.add_paragraph('ВВЕДЕНИЕ')
        self.doc.add_paragraph('На рисунке 7 показан результат.')

    def format(self, doc=None, name='formatted'):
        source, target = self.root / (name + '-in.docx'), self.root / (name + '.docx')
        (doc or self.doc).save(source)
        report = process_docx_document(str(source), str(target), work_type='kr', update_word=False)
        return Document(target), report

    def captions(self, doc):
        return [p for p, _, kind, _ in analyze_document_zones(doc)
                if kind in (ParagraphType.FIGURE_CAPTION, ParagraphType.DRAWING_WITH_CAPTION)]

    def image(self, paragraph):
        path = self.root / 'pixel.png'
        path.write_bytes(base64.b64decode(
            'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='))
        paragraph.add_run().add_picture(str(path), width=Mm(10))

    def test_static_caption_has_exact_case_dash_and_no_final_period(self):
        for raw, expected in (
            ('рисунок 7 - show ip protocols.', 'Рисунок 7 – Show ip protocols'),
            ('Рис. 8: ping...', 'Рисунок 8 – Ping'),
            ('РИСУНОК 1 — «схема DNS».', 'Рисунок 1 – Схема DNS'),
            ('Рисунок А.1 – топология IPv6.', 'Рисунок А.1 – Топология IPv6'),
            ('Рисунок 7 – Windows 7.', 'Рисунок 7 – Windows 7'),
            ('Рисунок 8 – ping8', 'Рисунок 8 – Ping8'),
            ('Рисунок 7 – рисунок города.', 'Рисунок 7 – Рисунок города'),
        ):
            with self.subTest(raw=raw):
                doc = Document()
                doc.add_paragraph('ВВЕДЕНИЕ')
                doc.add_paragraph(raw)
                out, _ = self.format(doc)
                self.assertEqual(figure_caption_text(self.captions(out)[0], False), expected)

    def test_trailing_word_sequence_is_moved_before_title_not_appended(self):
        p = self.doc.add_paragraph('Рисунок 7 – show ip protocols')
        bookmark(p)
        seq(p, '7')
        bookmark(p, False)
        out, report = self.format()
        caption = self.captions(out)[0]
        self.assertEqual(''.join(caption._p.xpath('.//w:t/text()')), 'Рисунок 7 – Show ip protocols')
        self.assertEqual(len(caption._p.xpath('.//w:fldSimple')), 1)
        # Обновляем cached-значение как при пересчете Word: номер остается в префиксе.
        caption._p.xpath('.//w:fldSimple//w:t')[0].text = '8'
        self.assertEqual(figure_caption_text(caption, False), 'Рисунок 8 – Show ip protocols')
        children = list(caption._p)
        start = next(i for i, el in enumerate(children) if el.tag == qn('w:bookmarkStart'))
        end = next(i for i, el in enumerate(children) if el.tag == qn('w:bookmarkEnd'))
        self.assertEqual(''.join(node.text or '' for el in children[start:end] for node in el.iter(qn('w:t'))), '8')
        self.assertTrue(any('формату' in fix for fix in report.auto_fixed))

    def test_complex_sequence_and_split_runs_do_not_duplicate_number(self):
        for trailing in (False, True):
            with self.subTest(trailing=trailing):
                doc = Document()
                doc.add_paragraph('ВВЕДЕНИЕ')
                p = doc.add_paragraph('Рисунок ' + ('8 – ping' if trailing else ''))
                seq(p, '8', simple=False)
                if not trailing:
                    p.add_run(' - ')
                    p.add_run('pi')
                    p.add_run('ng.')
                out, _ = self.format(doc)
                caption = self.captions(out)[0]
                self.assertEqual(figure_caption_text(caption, False), 'Рисунок 8 – Ping')
                self.assertEqual(len(caption._p.xpath('.//w:fldChar[@w:fldCharType="begin"]')), 1)
                again, _ = self.format(out, 'again')
                self.assertEqual(figure_caption_text(self.captions(again)[0], False), 'Рисунок 8 – Ping')

    def test_simple_sequence_after_image_is_not_treated_as_missing_caption(self):
        self.image(self.doc.add_paragraph())
        p = self.doc.add_paragraph('Рисунок ')
        seq(p, '7')
        p.add_run(' – show ip protocols.')
        out, _ = self.format()
        self.assertEqual(len(self.captions(out)), 1)
        self.assertEqual(figure_caption_text(self.captions(out)[0], False), 'Рисунок 7 – Show ip protocols')
        self.assertEqual(len(out.inline_shapes), 1)

    def test_combined_picture_and_caption_is_normalized_across_runs(self):
        p = self.doc.add_paragraph()
        self.image(p)
        p.add_run().add_break()
        p.add_run('рис. ')
        seq(p, '8')
        p.add_run(' - pi')
        p.add_run('ng.')
        out, _ = self.format()
        self.assertEqual(len(out.inline_shapes), 1)
        self.assertEqual(len(self.captions(out)), 1)
        caption = self.captions(out)[0]
        self.assertEqual(figure_caption_text(caption, False), 'Рисунок 8 – Ping')
        again, _ = self.format(out, 'again')
        self.assertEqual(len(again.inline_shapes), 1)
        self.assertEqual(len(self.captions(again)), 1)

    def test_bookmark_enclosing_label_and_number_keeps_its_text(self):
        p = self.doc.add_paragraph()
        bookmark(p)
        p.add_run('Рисунок ')
        seq(p, '7')
        bookmark(p, False)
        p.add_run(' – название.')
        out, _ = self.format()
        p = self.captions(out)[0]
        children = list(p._p)
        start = next(i for i, el in enumerate(children) if el.tag == qn('w:bookmarkStart'))
        end = next(i for i, el in enumerate(children) if el.tag == qn('w:bookmarkEnd'))
        self.assertEqual(''.join(node.text or '' for el in children[start:end] for node in el.iter(qn('w:t'))), 'Рисунок 7')

    def test_empty_title_is_reported(self):
        self.doc.add_paragraph('Рисунок 7 – ')
        _, report = self.format()
        self.assertTrue(any('отсутствует обязательное наименование' in warning for warning in report.warnings))

    def test_monospace_caption_is_not_a_code_block(self):
        p = self.doc.add_paragraph('Рисунок 7 – show ip protocols.')
        p.runs[0].font.name = 'Courier New'
        out, _ = self.format()
        self.assertEqual(figure_caption_text(self.captions(out)[0], False), 'Рисунок 7 – Show ip protocols')

    def test_release_version(self):
        self.assertEqual(cfg.VERSION, (Path(__file__).resolve().parents[1] / '.version').read_text().strip())


if __name__ == '__main__':
    unittest.main()
