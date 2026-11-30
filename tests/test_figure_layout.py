"""Явное оформление рисунков: порядок автора, сохранность текста и изображений."""
import copy
import json
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm
from lxml.etree import tostring

from sto.captions import figure_caption_text
from sto.figure_layout import (apply_figure_layout, export_figure_layout,
                               load_figure_layout, validate_figure_layout)
from sto.formatter import ensure_captions_for_tables_and_figures
from sto.validator import NormocontrolReport
from tests.test_object_preservation_regressions import PIXEL, seq


def picture(paragraph, floating=False):
    shape = paragraph.add_run().add_picture(BytesIO(PIXEL), width=Mm(20))
    inline = shape._inline
    # Обрезка и поворот относятся к самому изображению и должны сохраниться.
    rect = OxmlElement('a:srcRect')
    rect.set('l', '1250')
    inline.xpath('.//pic:blipFill')[0].append(rect)
    inline.xpath('.//a:xfrm')[0].set('rot', '60000')
    if floating:
        anchor = OxmlElement('wp:anchor')
        anchor.set('behindDoc', '0')
        for direction in ('wp:positionH', 'wp:positionV'):
            position = OxmlElement(direction)
            position.set('relativeFrom', 'paragraph')
            offset = OxmlElement('wp:posOffset')
            offset.text = '0'  # Картинки намеренно перекрываются.
            position.append(offset)
            anchor.append(position)
        for node in list(inline):
            anchor.append(node)
        anchor.append(OxmlElement('wp:wrapNone'))
        inline.getparent().replace(inline, anchor)


def document(floating=False, caption=None):
    doc = Document()
    doc.add_paragraph('ВВЕДЕНИЕ')
    paragraph = doc.add_paragraph('3. Выполнить действие', style='List Paragraph')
    run = paragraph.runs[0]
    run.bold = True
    props = OxmlElement('w:numPr')
    for tag, value in (('w:ilvl', '0'), ('w:numId', '5')):
        node = OxmlElement(tag)
        node.set(qn('w:val'), value)
        props.append(node)
    paragraph._p.get_or_add_pPr().append(props)
    picture(paragraph, floating)
    picture(paragraph, floating)
    if caption:
        doc.add_paragraph(caption)
    return doc, paragraph


class FigureLayoutTests(unittest.TestCase):
    def test_export_is_read_only_and_describes_body_ids_with_preserved_grouping(self):
        doc, paragraph = document(floating=True)
        original = doc._element.xml
        plan = export_figure_layout(doc)
        self.assertEqual(doc._element.xml, original)
        self.assertEqual(plan['groups'], [dict(images=['1', '2'], mode='group',
                                               placement='after_text', captions=[])])
        self.assertEqual([item['paragraph'] for item in plan['inventory']], [2, 2])
        self.assertEqual([item['position'] for item in plan['inventory']], ['floating'] * 2)
        self.assertEqual(paragraph.text, '3. Выполнить действие')

    def test_explicit_order_separates_overlapping_images_without_losing_text_or_pixels(self):
        doc, source = document(floating=True)
        report = NormocontrolReport()
        ids = source._p.xpath('.//wp:docPr/@id')
        graphics = {item.get('id'): copy.deepcopy(item.getparent().find(qn('a:graphic')))
                    for item in source._p.xpath('.//wp:docPr')}
        blobs = {key: part.blob for key, part in doc.part.related_parts.items()
                 if '/image' in str(part.content_type)}
        num = source._p.xpath('./w:pPr/w:numPr')[0].xml
        plan = {'groups': [dict(images=list(reversed(ids)), mode='separate',
                                captions=['Второй снимок', 'Первый снимок'])]}
        self.assertEqual(apply_figure_layout(doc, plan, report), 1)
        self.assertEqual(doc._element.xpath('.//wp:inline/wp:docPr/@id'), list(reversed(ids)))
        self.assertFalse(doc._element.xpath('.//wp:anchor'))
        text = next(p for p in doc.paragraphs if p.text == '3. Выполнить действие')
        self.assertTrue(text.runs[0].bold)
        self.assertEqual(text._p.xpath('./w:pPr/w:numPr')[0].xml, num)
        for props in doc._element.xpath('.//wp:inline/wp:docPr'):
            self.assertEqual(tostring(props.getparent().find(qn('a:graphic')), method='c14n', exclusive=True),
                             tostring(graphics[props.get('id')], method='c14n', exclusive=True))
        self.assertEqual({key: part.blob for key, part in doc.part.related_parts.items()
                          if '/image' in str(part.content_type)}, blobs)
        self.assertEqual([figure_caption_text(p) for p in doc.paragraphs if p.text.startswith('Рисунок')],
                         ['Рисунок 1 – Второй снимок', 'Рисунок 2 – Первый снимок'])
        self.assertEqual(ensure_captions_for_tables_and_figures(doc, work_type='kr'), ([], []))

    def test_group_mode_keeps_single_caption_number_bookmark_and_seq(self):
        doc, _ = document()
        caption = doc.add_paragraph('Рисунок ')
        seq(caption, '1')
        caption.add_run(' – Общая схема')
        mark, end = OxmlElement('w:bookmarkStart'), OxmlElement('w:bookmarkEnd')
        mark.set(qn('w:id'), '71')
        mark.set(qn('w:name'), 'figure_reference')
        end.set(qn('w:id'), '71')
        caption._p.insert(1, mark)
        caption._p.append(end)
        plan = export_figure_layout(doc)
        plan['groups'][0]['captions'] = ['Составная схема']
        apply_figure_layout(doc, plan)
        images = [p for p in doc.paragraphs if p._p.xpath('.//w:drawing')]
        self.assertEqual(len(images), 1)
        self.assertEqual(len(images[0]._p.xpath('.//w:drawing')), 2)
        self.assertEqual(figure_caption_text(next(p for p in doc.paragraphs if p._p.xpath('.//w:fldSimple'))),
                         'Рисунок 1 – Составная схема')
        self.assertEqual(doc._element.xpath('.//w:bookmarkStart/@w:name'), ['figure_reference'])
        self.assertEqual(doc._element.xpath('.//w:fldSimple/@w:instr'), [' SEQ Рисунок '])
        self.assertEqual(ensure_captions_for_tables_and_figures(doc, work_type='kr'), ([], []))

    def test_last_captioned_group_can_split_reusing_first_number_and_reference_anchor(self):
        doc, _ = document(caption='Рисунок 1 – Общая схема')
        caption = doc.paragraphs[-1]
        marker = OxmlElement('w:bookmarkStart')
        marker.set(qn('w:id'), '11')
        marker.set(qn('w:name'), 'old_group')
        caption._p.insert(1, marker)
        plan = export_figure_layout(doc)
        plan['groups'][0].update(mode='separate', captions=['Первая', 'Вторая'])
        apply_figure_layout(doc, plan)
        captions = [p for p in doc.paragraphs if p.text.startswith('Рисунок')]
        self.assertEqual([figure_caption_text(p) for p in captions], ['Рисунок 1 – Первая', 'Рисунок 2 – Вторая'])
        self.assertEqual(captions[0]._p.xpath('./w:bookmarkStart/@w:name'), ['old_group'])
        self.assertEqual(doc._element.xpath('.//w:bookmarkStart/@w:name'), ['old_group'])

    def test_adding_numbers_before_existing_later_caption_refuses_without_any_changes(self):
        doc, _ = document(caption='Рисунок 1 – Общая схема')
        picture(doc.add_paragraph())
        doc.add_paragraph('Рисунок 2 – Следующая схема')
        before = doc._element.xml
        plan = export_figure_layout(doc)
        plan['groups'] = [dict(images=['1', '2'], mode='separate', captions=['Первая', 'Вторая'])]
        with self.assertRaisesRegex(ValueError, 'порядок существующих номеров'):
            apply_figure_layout(doc, plan)
        self.assertEqual(doc._element.xml, before)

    def test_invalid_second_group_or_unknown_duplicate_ids_never_partially_apply_first(self):
        doc, _ = document()
        before = doc._element.xml
        for groups in ([dict(images=['1', '2']), dict(images=['999'])],
                       [dict(images=['1', '2']), dict(images=['2'])],
                       [dict(images=['1'])]):
            with self.subTest(groups=groups), self.assertRaises(ValueError):
                apply_figure_layout(doc, {'groups': groups})
            self.assertEqual(doc._element.xml, before)

    def test_protected_paragraph_is_not_rewritten(self):
        doc, paragraph = document()
        paragraph._p.append(OxmlElement('w:sdt'))
        before = doc._element.xml
        with self.assertRaisesRegex(ValueError, 'защищённые'):
            apply_figure_layout(doc, {'groups': [dict(images=['1', '2'])]})
        self.assertEqual(doc._element.xml, before)

    def test_bom_json_and_validation_reject_typos_duplicates_and_caption_line_breaks(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'layout.json'
            path.write_text(json.dumps({'groups': [dict(images=[1, 2], mode='separate',
                                                       captions=['Первый', 'Второй'])]}), encoding='utf-8-sig')
            self.assertEqual(load_figure_layout(path)['groups'][0]['images'], ['1', '2'])
            for raw in ('{"groups":[],"groups":[]}', '{"gropus":[]}',
                        '{"groups":[{"images":[1],"captions":["a\\nb"]}]}'):
                path.write_text(raw, encoding='utf-8')
                with self.subTest(raw=raw), self.assertRaises(ValueError):
                    load_figure_layout(path)
        with self.assertRaises(ValueError):
            validate_figure_layout({'groups': [dict(images=[True])]})


if __name__ == '__main__':
    unittest.main()
