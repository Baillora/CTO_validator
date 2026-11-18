"""Оформление обычного текста внутри блочных элементов управления Word."""
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from . import config as cfg
from .classifier import DocumentZone, ParagraphType, classify_paragraph, paragraph_text_runs
from .text_layout import _style_chain, normalize_paragraph_overrides
from .title_layout import iter_zoned_blocks
from .typography import apply_latin_italics
from .validation_helpers import is_toc_control, read_visible_text
from .xml_helpers import (clear_paragraph_borders, effective_run_fonts, get_heading_outline_level,
                          has_significant_content, is_list_paragraph, set_run_fonts)


def _control_kind(control):
    if is_toc_control(control):
        return 'toc'
    props = control.find(qn('w:sdtPr'))
    if props is not None:
        for node in props:
            name = node.tag.rsplit('}', 1)[-1]
            if name == 'lock' and node.get(qn('w:val')) == 'unlocked':
                continue
            if name not in ('alias', 'tag', 'id', 'rPr', 'text', 'richText', 'placeholder', 'appearance', 'color'):
                return 'special'
    return 'text'


def _paragraphs(doc, items, work_type):
    in_body = {qn('w:' + name) for name in ('sdt', 'sdtContent', 'body', 'document')}
    excluded = {qn('w:' + name) for name in ('del', 'moveFrom', 'drawing', 'pict', 'object')}
    control_kinds = {}
    for block, zone, _ in iter_zoned_blocks(doc, items):
        if zone not in ('BODY', 'APPENDIX') or next(block.iter(qn('w:sdt')), None) is None:
            continue
        for node in block.iter(qn('w:p')):
            parents = list(node.iterancestors())
            controls = [parent for parent in parents if parent.tag == qn('w:sdt')]
            if not controls or any(parent.tag in excluded for parent in parents):
                continue
            for control in controls:
                if control not in control_kinds:
                    control_kinds[control] = _control_kind(control)
            if any(control_kinds[control] == 'toc' for control in controls):
                continue
            paragraph = Paragraph(node, doc._body)
            if not read_visible_text(paragraph).strip() and not has_significant_content(paragraph):
                continue
            reason = None
            if any(control_kinds[control] == 'special' for control in controls):
                reason = 'защищённый элемент, связанное значение или специальное поле'
            elif (any(parent.tag not in in_body for parent in parents)
                  or is_list_paragraph(paragraph) or get_heading_outline_level(paragraph) in range(9)
                  or classify_paragraph(paragraph, DocumentZone(zone), work_type=work_type)[0] != ParagraphType.NORMAL_TEXT
                  or node.xpath('.//w:sdt | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | '
                                './/w:fldSimple | .//w:fldChar | .//w:drawing | .//w:pict | .//w:object | '
                                './/w:pPrChange | .//w:rPrChange | .//w:sectPr | .//m:oMath')):
                reason = 'вложенная структура, список, поле, объект или исправление'
            yield paragraph, reason


def format_control_text(doc, items, work_type):
    for paragraph, reason in _paragraphs(doc, items, work_type):
        if reason:
            continue
        clear_paragraph_borders(paragraph)
        pf = paragraph.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.left_indent = pf.right_indent = Mm(0)
        pf.first_line_indent = Mm(cfg.FIRST_LINE_INDENT_MM)
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing = cfg.LINE_SPACING
        normalize_paragraph_overrides(paragraph._p)
        for node in paragraph._p.iter(qn('w:r')):
            set_run_fonts(Run(node, paragraph), cfg.PRIMARY_FONT, cfg.FONT_SIZE_MAIN)
        apply_latin_italics(paragraph, inside_control=True)


def _layout_matches(paragraph):
    formats = [paragraph.paragraph_format] + [style.paragraph_format for style in _style_chain(paragraph.style)]
    for name, expected in (('alignment', WD_ALIGN_PARAGRAPH.JUSTIFY), ('line_spacing', cfg.LINE_SPACING),
                           ('first_line_indent', Mm(cfg.FIRST_LINE_INDENT_MM)), ('left_indent', 0),
                           ('right_indent', 0), ('space_before', 0), ('space_after', 0)):
        value = next((value for pg in formats if (value := getattr(pg, name)) is not None), 0)
        if value != expected and (name != 'first_line_indent' or abs(value - expected) > Mm(.03)):
            return False
    for run in paragraph_text_runs(paragraph):
        if effective_run_fonts(run).get('hAnsi') != cfg.PRIMARY_FONT:
            return False
        size = run.font.size or next((style.font.size for style in
                                    [*_style_chain(run.style), *_style_chain(paragraph.style)]
                                    if style.font.size is not None), None)
        if size != Pt(cfg.FONT_SIZE_MAIN):
            return False
    return True


def check_control_text(doc, items, report):
    checked = pending = 0
    for paragraph, reason in _paragraphs(doc, items, report.work_type):
        if reason is None and _layout_matches(paragraph):
            checked += 1
            continue
        pending += 1
        excerpt = ' '.join(read_visible_text(paragraph).split())[:100]
        label = f' «{excerpt}»' if excerpt else ''
        reason = reason or 'не совпадают шрифт, кегль, интервалы или отступы основного текста'
        report.add_warning(f'Элемент управления Word{label} требует проверки оформления ({reason}, СТО п. 7.1.2)')
    if checked or pending:
        report.set_check('Текст в элементах управления Word', 'needs_review' if pending else 'checked',
                         f'Проверено абзацев: {checked}. Требуют просмотра: {pending}.')
