"""Рабочая ширина по свойствам именно той секции, которой принадлежит блок."""
from docx.section import Section
from docx.oxml.ns import qn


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
