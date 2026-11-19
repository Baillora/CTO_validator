"""Поле PAGE в колонтитулах с сохранением остального содержимого."""
import copy
import re

from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT


PAGE_CODE = re.compile(r'^\s*PAGE(?:\s|\\|$)', re.I)
CONTAINERS = {qn('w:' + name) for name in
              ('hyperlink', 'sdt', 'sdtContent', 'customXml', 'smartTag', 'ins', 'moveTo', 'dir', 'bdo')}


def _inline_elements(node):
    for child in node:
        if child.tag == qn('w:fldSimple'):
            yield child
        elif child.tag == qn('w:r'):
            yield from (item for item in child if item.tag != qn('w:rPr'))
        elif child.tag in CONTAINERS:
            yield from _inline_elements(child)


def _page_fields(paragraph):
    stack = []
    for node in _inline_elements(paragraph):
        for field in stack:
            field['nodes'].append(node)
        if node.tag == qn('w:fldSimple') and not stack and PAGE_CODE.match(node.get(qn('w:instr'), '')):
            yield [node]
        elif node.tag == qn('w:fldChar'):
            kind = node.get(qn('w:fldCharType'))
            if kind == 'begin':
                stack.append({'nodes': [node], 'code': [], 'result': False})
            elif kind == 'separate' and stack:
                stack[-1]['result'] = True
            elif kind == 'end' and stack:
                field = stack.pop()
                if not stack and PAGE_CODE.match(''.join(field['code'])):
                    yield field['nodes']
        elif stack and node.tag == qn('w:instrText') and not stack[-1]['result']:
            stack[-1]['code'].append(node.text or '')


def has_page_number(root):
    return any(next(_page_fields(p), None) is not None for p in root.iter(qn('w:p')))


def remove_page_numbers(root):
    from .xml_helpers import has_significant_content

    for paragraph in list(root.iter(qn('w:p'))):
        fields = list(_page_fields(paragraph))
        for field in fields:
            for node in field:
                parent = node.getparent()
                parent.remove(node)
                if parent.tag == qn('w:r') and all(child.tag == qn('w:rPr') for child in parent):
                    parent.getparent().remove(parent)
        if (fields and paragraph.getparent() is root and len(root) > 1
                and not has_significant_content(paragraph) and not ''.join(paragraph.itertext()).strip()):
            root.remove(paragraph)


def normalize_page_numbers(doc):
    from .xml_helpers import add_page_number_to_footer

    for rel in doc.part.rels.values():
        if rel.reltype == RT.HEADER:
            remove_page_numbers(rel.target_part.element)
    sections = list(doc.sections)
    sections[0].different_first_page_header_footer = True
    title_footer = sections[0].first_page_footer.part
    remove_page_numbers(title_footer.element)
    numbered = set()
    for index, section in enumerate(sections):
        footers = [section.footer]
        if doc.settings.odd_and_even_pages_header_footer:
            footers.append(section.even_page_footer)
        if index and section.different_first_page_header_footer:
            footers.append(section.first_page_footer)
        for footer in footers:
            part = footer.part
            if part is title_footer:
                # Первый лист всего документа и первый лист следующей секции
                # могут наследовать один колонтитул, но номер нужен только второму.
                part, rel_id = doc.part.add_footer_part()
                ref = section._sectPr.get_footerReference(footer._hdrftr_index)
                if ref is None:
                    section._sectPr.add_footerReference(footer._hdrftr_index, rel_id)
                else:
                    ref.rId = rel_id
                part.element.remove(part.element[0])
                part.element.attrib.update(title_footer.element.attrib)
                part.element.extend(copy.deepcopy(child) for child in title_footer.element)
                for rel in title_footer.rels.values():
                    target = rel.target_ref if rel.is_external else rel.target_part
                    part.rels.add_relationship(rel.reltype, target, rel.rId, rel.is_external)
            if part not in numbered:
                add_page_number_to_footer(footer)
                numbered.add(part)
