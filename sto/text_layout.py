"""Явные параметры текста: без скрытых интервалов Word и старого шрифта полей."""
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from lxml.etree import tostring
from . import config as cfg

SPACING_OVERRIDES = ('beforeLines', 'afterLines', 'beforeAutospacing', 'afterAutospacing')
THEME_FONTS = ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme')
PROTECTED = {qn('w:' + name) for name in ('ins', 'del', 'moveFrom', 'moveTo', 'sdt', 'drawing', 'pict', 'object')}
PROTECTED |= {qn('m:oMath'), qn('m:oMathPara')}


def _style_chain(style):
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style
        style = style.base_style


def preserve_code_roles(doc, items):
    """Запоминает роль кода до смены шрифтов, включая ячейки и сноски.

    Стиль хранится в DOCX и защищает индексы и строковые литералы при следующем
    запуске. Сам кегль и гарнитуру по-прежнему назначает оформление СТО.
    """
    from .classifier import classify_paragraph, DocumentZone, ParagraphType, is_code_run, paragraph_text_runs
    from .safe_text import INLINE_CODE_STYLE, is_inline_code_run
    from .title_layout import iter_zoned_blocks
    code_style = None
    inline_styles = {}

    def mark_inline(paragraph):
        runs = list(paragraph_text_runs(paragraph))
        if len(runs) < 2:
            return False
        code_runs = [run for run in runs if is_code_run(run)]
        if not code_runs or len(code_runs) == len(runs):
            return False
        changed = False
        for run in code_runs:
            if is_inline_code_run(run._r) or run._r.xpath('./w:rPr/w:rPrChange'):
                continue
            original = run.style
            key = original.style_id
            if key not in inline_styles:
                name, index = INLINE_CODE_STYLE, 1
                style_ids = {style.style_id for style in doc.styles}
                while name in doc.styles or name.replace(' ', '') in style_ids:
                    index += 1
                    name = f'{INLINE_CODE_STYLE} {index}'
                style = doc.styles.add_style(name, WD_STYLE_TYPE.CHARACTER)
                style.base_style = original
                inline_styles[key] = style
            run.style = inline_styles[key]
            changed = True
        return changed

    def mark(node, kind=None):
        nonlocal code_style
        if any(a.tag in PROTECTED for a in node.iterancestors()):
            return False
        paragraph = Paragraph(node, doc._body)
        if kind is None:
            kind = classify_paragraph(paragraph, DocumentZone.BODY)[0].value
        if kind == ParagraphType.NORMAL_TEXT.value:
            return mark_inline(paragraph)
        if kind != ParagraphType.CODE_BLOCK.value:
            return False
        if any(name in paragraph.style.name.casefold() for name in ('code', 'listing', 'source', 'программ')):
            return False
        if code_style is None:
            name, index = 'STO Code', 1
            while name in doc.styles and doc.styles[name].type != WD_STYLE_TYPE.PARAGRAPH:
                index += 1
                name = f'STO Code {index}'
            if name in doc.styles:
                code_style = doc.styles[name]
            else:
                code_style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
                code_style.base_style = doc.styles['Normal']
        paragraph.style = code_style
        return True

    for block, zone, kind in iter_zoned_blocks(doc, items):
        if zone not in ('BODY', 'APPENDIX'):
            continue
        for node in block.iter(qn('w:p')):
            mark(node, kind if node is block else None)
    for part in doc.part.package.parts:
        if part.content_type not in (CT.WML_FOOTNOTES, CT.WML_ENDNOTES, CT.WML_HEADER, CT.WML_FOOTER):
            continue
        root = getattr(part, 'element', None)
        if root is None:
            root = getattr(part, '_element', None)
        generic = root is None
        if generic:
            root = parse_xml(part.blob)
        changed = False
        for node in root.iter(qn('w:p')):
            changed |= mark(node)
        if generic and changed:
            part._blob = tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def preserve_frontmatter_spacing(doc, items):
    """Материализует относительные интервалы защищённых блоков до изменения стилей."""
    from .title_layout import iter_zoned_blocks
    for block, zone, _ in iter_zoned_blocks(doc, items):
        for node in block.iter(qn('w:p')):
            if zone != 'TITLE_ASSIGNMENT' and not any(a.tag in PROTECTED for a in node.iterancestors()):
                continue
            paragraph = Paragraph(node, doc._body)
            props = node.get_or_add_pPr()
            spacing = props.find(qn('w:spacing'))
            sources = [style.element.find('./' + qn('w:pPr') + '/' + qn('w:spacing'))
                       for style in _style_chain(paragraph.style)]
            sources += doc.styles.element.xpath('./w:docDefaults/w:pPrDefault/w:pPr/w:spacing')
            for inherited in sources:
                if inherited is None:
                    continue
                for name in SPACING_OVERRIDES:
                    value = inherited.get(qn('w:' + name))
                    if value is not None:
                        if spacing is None:
                            spacing = OxmlElement('w:spacing')
                            props.append(spacing)
                        if spacing.get(qn('w:' + name)) is None:
                            spacing.set(qn('w:' + name), value)


def normalize_configured_styles(doc):
    names = ('Normal', 'Heading 1', 'Heading 2', 'Heading 3', 'Heading 4',
             'Footer', 'Header', 'TOC 1', 'TOC 2', 'TOC 3', 'Footnote Text')
    seen = set()
    for name in names:
        if name not in doc.styles:
            continue
        for style in _style_chain(doc.styles[name]):
            if style.style_id in seen:
                continue
            seen.add(style.style_id)
            spacing = style.element.find('./' + qn('w:pPr') + '/' + qn('w:spacing'))
            if spacing is not None:
                for attr in SPACING_OVERRIDES:
                    spacing.attrib.pop(qn('w:' + attr), None)
        fonts = doc.styles[name].element.find('./' + qn('w:rPr') + '/' + qn('w:rFonts'))
        if fonts is not None:
            for attr in THEME_FONTS:
                fonts.attrib.pop(qn('w:' + attr), None)
    for spacing in doc.styles.element.xpath('./w:docDefaults/w:pPrDefault/w:pPr/w:spacing'):
        for attr in SPACING_OVERRIDES:
            spacing.attrib.pop(qn('w:' + attr), None)


def normalize_paragraph_overrides(node):
    from .xml_helpers import sort_ppr_elements
    props = node.get_or_add_pPr()
    spacing = props.find(qn('w:spacing'))
    if spacing is not None:
        for name in SPACING_OVERRIDES:
            spacing.attrib.pop(qn('w:' + name), None)
        # Явные нули отменяют относительные интервалы, унаследованные от стиля.
        for side in ('before', 'after'):
            if spacing.get(qn('w:' + side)) == '0':
                spacing.set(qn('w:' + side + 'Lines'), '0')
            spacing.set(qn('w:' + side + 'Autospacing'), '0')
    contextual = props.find(qn('w:contextualSpacing'))
    if contextual is None:
        contextual = OxmlElement('w:contextualSpacing')
        props.append(contextual)
    contextual.set(qn('w:val'), '0')
    ind = props.find(qn('w:ind'))
    if ind is not None and not node.xpath('./w:pPr/w:numPr[not(w:numId/@w:val="0")]'):
        for attr in ('leftChars', 'rightChars', 'firstLineChars', 'hangingChars', 'start', 'end', 'startChars', 'endChars'):
            ind.attrib.pop(qn('w:' + attr), None)
    sort_ppr_elements(props)


def normalize_text_overrides(doc, items, shrink_tables=False, keep_table_header_bold=False):
    from .xml_helpers import set_run_fonts, detect_header_row_count
    header_cells = set()
    from .tables import document_tables
    for table in document_tables(doc):
        for row in table.rows[:detect_header_row_count(table)]:
            header_cells.update(cell._tc for cell in row.cells)
    from .title_layout import iter_zoned_blocks
    for block, zone, kind in iter_zoned_blocks(doc, items):
        if zone == 'TITLE_ASSIGNMENT':
            continue
        table = block.tag == qn('w:tbl')
        for node in block.iter(qn('w:p')):
            if any(a.tag in PROTECTED for a in node.iterancestors()):
                continue
            paragraph = Paragraph(node, doc._body)
            normalize_paragraph_overrides(node)
            size = (cfg.FONT_SIZE_TABLE_MIN if shrink_tables else cfg.FONT_SIZE_TABLE_CONTENT) if table else (
                cfg.FONT_SIZE_TABLE_TITLE if kind == 'TABLE_CAPTION' else
                cfg.FONT_SIZE_FIGURE_TITLE if kind in ('FIGURE_CAPTION', 'DRAWING_WITH_CAPTION') else cfg.FONT_SIZE_MAIN)
            bold = None
            if table:
                cell = next((a for a in node.iterancestors() if a.tag == qn('w:tc')), None)
                bold = bool(keep_table_header_bold and cell in header_cells)
            elif kind in ('TABLE_CAPTION', 'FIGURE_CAPTION', 'DRAWING_WITH_CAPTION'):
                bold = False
            elif kind in ('HEADING_1', 'HEADING_2', 'HEADING_3', 'STRUCTURAL_HEADING'):
                bold = True
            for run_node in node.iter(qn('w:r')):
                if run_node.getparent() is node:
                    continue  # Обычные runs уже обработаны по роли абзаца.
                if any(a.tag in PROTECTED for a in run_node.iterancestors()):
                    continue
                if run_node.find(qn('w:t')) is None and run_node.find(qn('w:instrText')) is None:
                    continue
                if run_node.find('./' + qn('w:rPr') + '/' + qn('w:rPrChange')) is not None:
                    continue
                set_run_fonts(Run(run_node, paragraph), cfg.PRIMARY_FONT, size, bold=bold)
