"""Обезличивание предоставленной рамки: python scripts/prepare_project_frame.py SOURCE OUTPUT.

Исходный DOCX не копируется в репозиторий. Переносятся только самодостаточные
колонтитулы; персональные значения заменяются слотами, счётчики — полями Word.
"""
import copy
import re
import sys
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm
from docx.opc.constants import RELATIONSHIP_TYPE as RT

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from sto.project_frame import _normalize_geometry
from sto.xml_helpers import set_table_width
from docx.table import Table


def text(element):
    return ''.join(n.text or '' for n in element.iter(qn('w:t')))


def replace_paragraph(paragraph, value=None, field=None):
    props = paragraph.find(qn('w:pPr'))
    run = next(paragraph.iter(qn('w:r')), None)
    formatting = copy.deepcopy(run.find(qn('w:rPr'))) if run is not None and run.find(qn('w:rPr')) is not None else None
    for child in list(paragraph):
        if child is not props:
            paragraph.remove(child)
    run = OxmlElement('w:r')
    if formatting is not None:
        run.append(formatting)
    node = OxmlElement('w:t')
    node.text = value if field is None else '1'
    run.append(node)
    if field:
        container = OxmlElement('w:fldSimple')
        container.set(qn('w:instr'), field)
        container.set(qn('w:dirty'), 'true')
        container.append(run)
        paragraph.append(container)
    else:
        paragraph.append(run)


def sanitize_header(root, first):
    for node in root.iter():
        for attr in list(node.attrib):
            if attr.endswith('}gfxdata'):
                del node.attrib[attr]
    # Каждый Choice/Fallback получает одинаковые значения и поля.
    for parent in root.iter():
        if parent.tag not in {qn('w:txbxContent'), qn('w:tc')}:
            continue
        paragraphs = parent.findall(qn('w:p'))
        previous = ''
        for paragraph in paragraphs:
            value = text(paragraph).strip()
            if re.search(r'\bПЗ\s*$', value):
                replace_paragraph(paragraph, '{{designation}}')
            elif previous == 'Лист' and value.isdigit():
                replace_paragraph(paragraph, field='PAGE')
            previous = value
    # В первом листе каждый реквизит расположен в отдельном текстовом поле.
    if first:
        for branch in root.iter():
            if branch.tag not in {'{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice',
                                  '{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback'}:
                continue
            boxes = list(branch.iter(qn('w:txbxContent')))
            previous = ''
            empty_boxes = []
            for box in boxes:
                value = text(box).strip()
                paragraph = box.find(qn('w:p'))
                if paragraph is None:
                    continue
                if previous == 'Лист' and value.isdigit():
                    replace_paragraph(paragraph, field='PAGE')
                elif previous == 'Листов' and value.isdigit():
                    replace_paragraph(paragraph, field='NUMPAGES')
                elif previous == 'Студент':
                    replace_paragraph(paragraph, '{{author}}')
                elif previous.startswith('Руководит'):
                    replace_paragraph(paragraph, '{{supervisor}}')
                elif len(value) > 80:
                    replace_paragraph(paragraph, '{{title}}')
                elif 'СибГУ' in value:
                    replace_paragraph(paragraph, '{{group}}')
                elif not value:
                    empty_boxes.append(paragraph)
                previous = value
            if len(empty_boxes) >= 2:
                replace_paragraph(empty_boxes[-2], 'Н. контр.')
                replace_paragraph(empty_boxes[-1], '{{norm_control}}')
    for paragraph in list(root.iter(qn('w:p'))):
        instructions = [node.text or '' for node in paragraph.iter(qn('w:instrText'))]
        if instructions and text(paragraph).strip().isdigit() and all(re.match(r'^\s*PAGE\b', value) for value in instructions):
            replace_paragraph(paragraph, field='PAGE')
    # Убираем зависимости от пользовательских стилей и нестандартных гарнитур.
    for node in list(root.iter()):
        if node.tag in {qn('w:pStyle'), qn('w:rStyle'), qn('w:tblStyle')}:
            node.getparent().remove(node)
        if node.tag == qn('w:r'):
            props = node.find(qn('w:rPr'))
            if props is None:
                props = OxmlElement('w:rPr')
                node.insert(0, props)
            fonts = props.find(qn('w:rFonts'))
            if fonts is None:
                fonts = OxmlElement('w:rFonts')
                props.insert(0, fonts)
            fonts.attrib.clear()
            for name in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
                fonts.set(qn('w:' + name), 'Liberation Serif')
    for fonts in root.iter(qn('w:rFonts')):
        fonts.attrib.clear()
        for name in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
            fonts.set(qn('w:' + name), 'Liberation Serif')
    return root


def build(source, output):
    source = Path(source)
    with ZipFile(source) as archive:
        first = sanitize_header(parse_xml(archive.read('word/header1.xml')), True)
        regular = sanitize_header(parse_xml(archive.read('word/header2.xml')), False)
    for root in (first, regular):
        _normalize_geometry(root)
        if any(attr in node.attrib for node in root.iter() for attr in (qn('r:id'), qn('r:embed'), qn('r:link'))):
            raise ValueError('Колонтитул содержит внешние зависимости; требуется отдельный перенос relationships')
        for node in root.iter(qn('w:t')):
            value = node.text or ''
            if any(s in value for s in ('АКДП-', 'защите информации', 'торговых автоматов')):
                raise ValueError('Не все реквизиты исходника заменены')
    doc = Document()
    for rid, relation in list(doc.part.rels.items()):
        if relation.reltype == RT.CUSTOM_XML:
            doc.part.drop_rel(rid)
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin, section.right_margin = Mm(25), Mm(10)
    section.top_margin, section.bottom_margin = Mm(20), Mm(60)
    section.different_first_page_header_footer = True
    for target, root in ((section.first_page_header, first), (section.header, regular)):
        for child in list(target._element):
            target._element.remove(child)
        for child in root:
            target._element.append(copy.deepcopy(child))
        for table in target._element.iter(qn('w:tbl')):
            set_table_width(Table(table, target), 185)
    doc.add_paragraph('Первый лист пояснительной записки')
    doc.add_page_break()
    doc.add_paragraph('Последующий лист пояснительной записки')
    doc.core_properties.author = 'Baillora'
    doc.core_properties.last_modified_by = 'Baillora'
    doc.core_properties.title = 'Обезличенный образец рамки проекта'
    doc.core_properties.subject = 'Шаблон на основе предоставленного пользователем DOCX'
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)


if __name__ == '__main__':
    if len(sys.argv) != 3:
        raise SystemExit('Использование: prepare_project_frame.py SOURCE.docx OUTPUT.docx')
    build(sys.argv[1], sys.argv[2])
