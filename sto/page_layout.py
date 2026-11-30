"""Рабочая ширина по свойствам именно той секции, которой принадлежит блок."""
from copy import deepcopy

from docx.enum.section import WD_SECTION_START
from docx.section import Section
from docx.oxml.ns import qn


_MATERIAL_TAGS = {qn(name) for name in ('w:drawing', 'w:pict', 'w:object', 'w:tbl')}
_CONTENT_TAGS = _MATERIAL_TAGS | {qn('m:oMath'), qn('m:oMathPara')}


def section_for_block(doc, block=None):
    if block is None:
        return doc.sections[0]
    element = getattr(block, '_element', block)
    body = doc._body._element
    while element.getparent() is not None and element.getparent() is not body:
        element = element.getparent()
    if element.getparent() is not body:
        raise ValueError('Блок не принадлежит основному тексту документа')
    # sectPr в завершающем абзаце описывает предшествующую секцию,
    # включая сам этот абзац. Последняя секция хранит sectPr прямо в body.
    props = element.find('./' + qn('w:pPr') + '/' + qn('w:sectPr'))
    if props is None:
        props = next((n for sibling in element.itersiblings()
                      for n in ([sibling] if sibling.tag == qn('w:sectPr') else
                                sibling.findall('./' + qn('w:pPr') + '/' + qn('w:sectPr')))), None)
    if props is None:
        raise ValueError('Не найдены свойства секции для блока')
    return Section(props, doc.part)


def content_width_mm(doc, block=None):
    section = section_for_block(doc, block)
    gutter = section.gutter.mm if section.gutter is not None else 0
    width = section.page_width.mm - section.left_margin.mm - section.right_margin.mm - gutter
    if width <= 0:
        raise ValueError('Поля секции не оставляют места для текста')
    return width


def section_contents(doc, items):
    """Блоки каждой секции в порядке документа."""
    from .title_layout import iter_zoned_blocks

    sections = {section._sectPr: [] for section in doc.sections}
    current = None
    for block, zone, role in reversed(list(iter_zoned_blocks(doc, items))):
        if block.tag == qn('w:sectPr'):
            current = block
            continue
        own = block.find('./' + qn('w:pPr') + '/' + qn('w:sectPr'))
        if own is not None:
            current = own
        if current in sections:
            sections[current].append((block, zone, role))
    for blocks in sections.values():
        blocks.reverse()
    return sections


def _significant(block):
    return bool(''.join(block.itertext()).strip()) or any(node.tag in _CONTENT_TAGS for node in block.iter())


def section_zones(doc, items):
    """Зоны значимого содержимого секции."""
    return {section: _block_zones(blocks) for section, blocks in section_contents(doc, items).items()}


def _block_zones(blocks):
    return {zone for block, zone, _ in blocks if _significant(block)}


def paper_format(section):
    if section.page_width is None or section.page_height is None:
        return None
    short, long = sorted((section.page_width.mm, section.page_height.mm))
    for name, width, height in (('A4', 210, 297), ('A3', 297, 420), ('A2', 420, 594), ('A1', 594, 841)):
        if abs(short - width) < 2 and abs(long - height) < 2:
            return name
    return 'custom'


def _a3_roles(doc, blocks):
    from .table_text import table_caption_context

    table_labels = set()
    for block, _, _ in blocks:
        if block.tag == qn('w:tbl'):
            table_labels.update(p._p for p in table_caption_context(block, doc._body) if p is not None)
    roles = set()
    for block, zone, role in blocks:
        if not _significant(block):
            continue
        if zone == 'APPENDIX' or (zone == 'BODY' and (role == 'CODE_BLOCK' or any(
                node.tag in _MATERIAL_TAGS for node in block.iter()))):
            roles.add('material')
        elif block not in table_labels and role not in ('FIGURE_CAPTION', 'TABLE_CAPTION'):
            roles.add('text')
    return roles


def a3_status(doc, blocks):
    roles = _a3_roles(doc, blocks)
    if roles == {'material', 'text'}:
        return 'mixed'
    return 'material' if 'material' in roles else 'text'


def _standalone_page_break(block):
    if (block.tag != qn('w:p') or block.xpath(
            './w:pPr/w:sectPr | ./w:pPr/w:pageBreakBefore | ./w:pPr/w:pPrChange | ./w:pPr/w:numPr')):
        return None
    breaks = block.xpath('./w:r/w:br[@w:type="page"]')
    if len(breaks) != 1:
        return None
    allowed = {qn('w:' + tag) for tag in ('p', 'pPr', 'r', 'rPr', 'lastRenderedPageBreak')}
    if all(node is breaks[0] or node.tag in allowed or node.getparent().tag in (qn('w:pPr'), qn('w:rPr'))
           for node in block.iter()):
        return breaks[0]
    return None


def split_mixed_a3_sections(doc, contents):
    """Меняет тип листа на существующем отдельном разрыве страницы."""
    count = 0
    for props, blocks in contents.items():
        section = Section(props, doc.part)
        if paper_format(section) != 'A3':
            continue
        columns = props.find(qn('w:cols'))
        if columns is not None and columns.get(qn('w:num'), '1') != '1':
            continue
        boundaries = [(index, br) for index, (node, _, _) in enumerate(blocks)
                      if (br := _standalone_page_break(node)) is not None]
        if not boundaries:
            continue
        indices = [-1] + [index for index, _ in boundaries] + [len(blocks)]
        roles = [_a3_roles(doc, blocks[start + 1:end]) for start, end in zip(indices, indices[1:])]
        if any(len(role) != 1 for role in roles):
            continue
        for index, (_, br) in enumerate(boundaries):
            if roles[index] == roles[index + 1]:
                continue
            run = br.getparent()
            paragraph = run.getparent()
            paragraph.get_or_add_pPr().append(deepcopy(props))
            run.remove(br)
            section.start_type = WD_SECTION_START.NEW_PAGE
            section.different_first_page_header_footer = False
            count += 1
    return count


def large_page_status(section, blocks):
    if paper_format(section) not in ('A2', 'A1'):
        return 'ordinary'
    zones = _block_zones(blocks)
    if zones == {'APPENDIX'}:
        return 'appendix'
    return 'mixed' if 'APPENDIX' in zones else 'body'
