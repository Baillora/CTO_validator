"""Свободные строки вокруг формул и построчная экспликация по п. 7.5 СТО."""
import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.shared import Mm, Pt

from .safe_text import replace_text, visible_text

SYMBOL = r'[A-Za-zА-Яа-яЁёΑ-Ωα-ω][A-Za-zА-Яа-яЁёΑ-Ωα-ω0-9_₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹]*'
DEFINITION = re.compile(rf'^\s*{SYMBOL}\s*[-–—]\s*\S')


def formula_text(paragraph):
    return ''.join(node.text or '' for node in paragraph._p.xpath('.//w:t | .//m:t'))


def _blank(node):
    return node is not None and node.tag == qn('w:p') and not ''.join(node.xpath('.//w:t/text()')).strip() and not node.xpath(
        './/w:sectPr | .//w:drawing | .//w:pict | .//m:oMath | .//w:fldChar | .//w:fldSimple | .//w:bookmarkStart | .//w:sdt')


def finalize_formula_blocks(doc, items):
    from .formatter import create_empty_spacer
    from .formula_checks import calculation_intro, calculation_step_nodes
    from .typography import apply_latin_italics, _apply_character_italics, correct_homoglyphs
    from .xml_helpers import split_paragraph_by_soft_breaks, set_run_fonts
    from . import config as cfg
    formulas = [p for p, z, kind, _ in items if kind.value == 'FORMULA' and z.value in ('BODY', 'APPENDIX')
                and p._p is not None and p._p.getparent() is not None]
    definitions = [p for p, z, kind, _ in items if kind.value == 'FORMULA_EXPLANATION' and z.value in ('BODY', 'APPENDIX')
                   and p._p is not None and p._p.getparent() is not None]
    # Составные пояснения разделяются по Enter; содержимое математических узлов сохраняется.
    expanded = []
    for paragraph in definitions:
        protected = paragraph._p.xpath('.//w:fldChar | .//w:fldSimple | .//w:sdt | .//w:ins | .//w:del | .//w:sectPr')
        value = visible_text(paragraph)
        if not protected:
            updated = re.sub(rf';[ \t]+(?={SYMBOL}\s*[-–—]\s*)', ';\n', value)
            replace_text(paragraph, updated)
            node = paragraph._p
            parts = split_paragraph_by_soft_breaks(node)
            if len(parts) > 1:
                parent, index = node.getparent(), node.getparent().index(node)
                # Первый абзац сохраняет свою идентичность для проверки исправлений.
                for child in list(node):
                    if child.tag != qn('w:pPr'):
                        node.remove(child)
                for offset, part in enumerate(parts):
                    if offset == 0:
                        for child in list(part):
                            if child.tag != qn('w:pPr'):
                                node.append(child)
                        expanded.append(paragraph)
                    else:
                        parent.insert(index + offset, part)
                        expanded.append(Paragraph(part, doc._body))
                continue
        expanded.append(paragraph)
    definitions = expanded
    for paragraph in list(definitions):
        i = definitions.index(paragraph)
        value = visible_text(paragraph).strip()
        if re.fullmatch(r'где\s*:?', value, re.IGNORECASE) and i + 1 < len(definitions):
            following = definitions[i + 1]
            if paragraph._p.getnext() is following._p and DEFINITION.match(formula_text(following)) and not paragraph._p.xpath(
                    './/w:bookmarkStart | .//w:fldChar | .//w:fldSimple | .//w:footnoteReference | .//w:sdt | .//m:oMath'):
                if following._p.xpath('.//m:oMath'):
                    run, text = OxmlElement('w:r'), OxmlElement('w:t')
                    text.text = 'где '
                    text.set(qn('xml:space'), 'preserve')
                    run.append(text)
                    following._p.insert(1 if following._p.pPr is not None else 0, run)
                    merged = True
                else:
                    merged = replace_text(following, 'где ' + visible_text(following).lstrip())
                if merged:
                    paragraph._p.getparent().remove(paragraph._p)
                    definitions.remove(paragraph)

    definition_nodes = {p._p for p in definitions}
    for paragraph in definitions:
        raw = visible_text(paragraph)
        has_math = bool(paragraph._p.xpath('.//m:oMath'))
        if re.match(r'^где\b', raw, re.IGNORECASE):
            value = re.sub(r'^где\s*:?\s*', 'где\t', raw.rstrip(), flags=re.IGNORECASE)
            if has_math:
                value = re.sub(r'^(где\t)(?=[-–—])', r'\1 ', value)
        elif has_math:
            # Табуляция должна стоять перед OMML, а не в текстовом run после него.
            if not raw.startswith('\t'):
                run, tab = OxmlElement('w:r'), OxmlElement('w:tab')
                run.append(tab)
                paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, run)
            value = re.sub(r'^(\t)\s*[-–—]\s*', r'\1 – ', visible_text(paragraph).rstrip())
        else:
            value = '\t' + raw.strip()
        following = paragraph._p.getnext()
        is_last = following not in definition_nodes
        if value.rstrip().endswith(';') and is_last:
            value = value.rstrip()[:-1] + '.'
        elif value and not value.rstrip().endswith((';', '.')):
            value = value.rstrip() + ('.' if is_last else ';')
        elif not is_last and value.rstrip().endswith('.'):
            value = value.rstrip()[:-1] + ';'
        replace_text(paragraph, value)
        paragraph.style = doc.styles['Normal']
        pf = paragraph.paragraph_format
        pf.left_indent = pf.right_indent = pf.first_line_indent = Mm(0)
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing = 1.0
        pf.keep_together = True
        pf.tab_stops.clear_all()
        pf.tab_stops.add_tab_stop(Mm(8))
        for run in paragraph.runs:
            set_run_fonts(run, font_name=cfg.PRIMARY_FONT, size_pt=cfg.FONT_SIZE_MAIN, bold=False, italic=False)
        correct_homoglyphs(paragraph)
        apply_latin_italics(paragraph)
        plain = visible_text(paragraph)
        symbol = re.match(rf'^(?:где)?\s*({SYMBOL})\s*[-–—]', plain)
        if symbol:
            _apply_character_italics(paragraph, {i: True for i in range(symbol.start(1), symbol.end(1))})

    steps = calculation_step_nodes(items)
    for paragraph in formulas:
        pf = paragraph.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        pf.keep_together = True
        before = paragraph._p.getprevious()
        if before not in steps:
            blank = Paragraph(before, doc._body) if _blank(before) else create_empty_spacer(paragraph, 'before', doc)
            blank.paragraph_format.keep_with_next = True
        if paragraph._p in steps:
            if before not in steps:
                intro = calculation_intro(paragraph._p)
                if intro is not None:
                    Paragraph(intro, doc._body).paragraph_format.keep_with_next = True
            math = paragraph._p.find(qn('m:oMathPara'))
            props = math.find(qn('m:oMathParaPr'))
            if props is None:
                props = OxmlElement('m:oMathParaPr')
                math.insert(0, props)
            alignment = props.find(qn('m:jc'))
            if alignment is None:
                alignment = OxmlElement('m:jc')
                props.insert(0, alignment)
            alignment.set(qn('m:val'), 'left')
            pf.keep_with_next = True
            continue
        after = paragraph._p.getnext()
        if not _blank(after):
            blank = create_empty_spacer(paragraph, 'after', doc)
        else:
            blank = Paragraph(after, doc._body)
        next_node = blank._p.getnext()
        is_definition = next_node in definition_nodes
        pf.keep_with_next = is_definition
        blank.paragraph_format.keep_with_next = is_definition
