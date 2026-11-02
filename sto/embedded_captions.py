"""Подписи в текстовых полях: редактируем текст, сохраняя геометрию фигур."""
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt
from . import config as cfg
from .captions import figure_caption_text, write_figure_caption, split_figure_sheet

PROTECTED = {qn('w:' + name) for name in ('ins', 'del', 'moveFrom', 'moveTo', 'sdt')}


def content_paragraphs(doc, items):
    metadata = {p._p: (zone.value, kind.value) for p, zone, kind, _ in items}
    zone = 'TITLE_ASSIGNMENT'
    for block in doc._body._element:
        zone, kind = metadata.get(block, (zone, 'NORMAL_TEXT'))
        if zone not in ('BODY', 'APPENDIX'):
            continue
        for node in block.iter(qn('w:p')):
            if any(a.tag in {qn('w:drawing'), qn('w:pict'), qn('w:del'), qn('w:moveFrom')} for a in node.iterancestors()):
                continue
            yield Paragraph(node, doc._body), zone, metadata.get(node, (zone, kind))[1]


def embedded_captions(paragraph, all_alternatives=False):
    for box in paragraph._p.iter(qn('w:txbxContent')):
        if not all_alternatives:
            fallback = next((a for a in box.iterancestors() if a.tag.rsplit('}', 1)[-1] == 'Fallback'), None)
            if fallback is not None:
                choice = next((child for child in fallback.getparent() if child.tag.rsplit('}', 1)[-1] == 'Choice'), None)
                if choice is not None and any(choice.iter(qn('w:txbxContent'))):
                    continue
        for node in box.findall(qn('w:p')):
            owner = Paragraph(node, paragraph._parent)
            match = cfg.RE_FIGURE_CAPTION.match(figure_caption_text(owner))
            if match:
                yield owner, match


def figure_records(doc, items):
    from .object_numbering import normalize_number
    for paragraph, _, _ in content_paragraphs(doc, items):
        match = cfg.RE_FIGURE_CAPTION.match(figure_caption_text(paragraph))
        if match:
            yield normalize_number(match.group(2)), split_figure_sheet(match.group(3) or '')[1]
        for _, match in embedded_captions(paragraph):
            yield normalize_number(match.group(2)), split_figure_sheet(match.group(3) or '')[1]


def normalize_embedded_captions(doc, items, report):
    from .xml_helpers import set_run_fonts
    for paragraph, _, _ in content_paragraphs(doc, items):
        for owner, match in embedded_captions(paragraph, all_alternatives=True):
            if any(a.tag in PROTECTED for a in owner._p.iterancestors()) or owner._p.xpath('.//w:ins | .//w:del | .//w:sdt'):
                report.add_warning('Подпись в текстовом поле содержит защищённые правки/контролы и требует ручной проверки (СТО п. 7.7.3)')
                continue
            title, sheet = split_figure_sheet(match.group(3) or '')
            before = figure_caption_text(owner)
            write_figure_caption(owner, match.group(2), title, sheet)
            owner.style = doc.styles['Normal']
            for tag in ('w:numPr', 'w:outlineLvl'):
                node = owner._p.get_or_add_pPr().find(qn(tag))
                if node is not None:
                    node.getparent().remove(node)
            owner.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf = owner.paragraph_format
            pf.left_indent = pf.right_indent = pf.first_line_indent = Mm(0)
            pf.space_before = pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            pf.keep_together = True
            pf.page_break_before = False
            for node in owner._p.iter(qn('w:r')):
                from docx.text.run import Run
                protected = False
                for ancestor in node.iterancestors():
                    if ancestor is owner._p:
                        break
                    if ancestor.tag in PROTECTED | {qn('w:drawing'), qn('w:pict')}:
                        protected = True
                if protected:
                    continue
                if node.find(qn('w:t')) is not None:
                    set_run_fonts(Run(node, owner), cfg.PRIMARY_FONT, cfg.FONT_SIZE_FIGURE_TITLE, bold=False)
            if not title and sheet in (None, 1):
                report.add_warning(f'Рисунок {match.group(2)}: в текстовом поле отсутствует наименование (СТО п. 7.7.3)')
            if figure_caption_text(owner) != before:
                report.add_auto_fixed('Подпись рисунка в текстовом поле приведена к образцу без изменения положения и размеров фигуры (СТО п. 7.7.3)')
