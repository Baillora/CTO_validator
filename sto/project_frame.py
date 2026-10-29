"""Необязательный образец рамки из пользовательского DOCX, без его реквизитов."""
import copy
import re
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm
from docx.table import Table

from .xml_helpers import set_table_width

TEMPLATE_PATH = Path(__file__).parent / 'assets' / 'project_frame.docx'
VML = 'urn:schemas-microsoft-com:vml'


def _normalize_geometry(root):
    """Внешняя рамка A4: 20/5 мм, ширина 185 и высота 287 мм."""
    width, height = int(Mm(185)), int(Mm(287))
    for anchor in root.iter(qn('wp:anchor')):
        for direction, offset in (('H', 20), ('V', 5)):
            position = anchor.find(qn('wp:position' + direction))
            if position is None:
                raise ValueError('Образец рамки не содержит абсолютного положения')
            position.set('relativeFrom', 'page')
            for child in list(position):
                position.remove(child)
            value = OxmlElement('wp:posOffset')
            value.text = str(int(Mm(offset)))
            position.append(value)
        anchor.find(qn('wp:extent')).set('cx', str(width))
        anchor.find(qn('wp:extent')).set('cy', str(height))
        # Меняем размер группы, сохраняя её внутреннюю систему координат.
        graphic = anchor.find(qn('a:graphic'))
        for node in graphic.iter():
            if node.tag.endswith('}grpSpPr'):
                extent = node.find('./' + qn('a:xfrm') + '/' + qn('a:ext'))
                if extent is not None:
                    extent.set('cx', str(width))
                    extent.set('cy', str(height))
                break
    for group in root.iter('{' + VML + '}group'):
        style = group.get('style', '')
        if 'margin-left:' not in style:
            continue
        for key, value in (('margin-left', Mm(20).pt), ('margin-top', Mm(5).pt),
                           ('width', Mm(185).pt), ('height', Mm(287).pt)):
            style = re.sub(r'(?<![\w-])' + key + r':[^;]+', f'{key}:{value:g}pt', style)
        group.set('style', style)
    outer = next(root.iter('{' + VML + '}rect'), None)
    if outer is not None:
        outer.set('id', 'sto-project-frame')


def apply_reference_header(header, first, info):
    """Слоты заменяются только внутри проверенного встроенного ресурса."""
    template = Document(str(TEMPLATE_PATH))
    source = template.sections[0].first_page_header if first else template.sections[0].header
    root = copy.deepcopy(source._element)
    for node in root.iter(qn('w:t')):
        if node.text:
            node.text = re.sub(r'\{\{(\w+)\}\}', lambda m: info.get(m.group(1), ''), node.text)
    _normalize_geometry(root)
    # docPr.id должен оставаться уникальным и при нескольких секциях.
    ids = []
    for part in header.part.package.parts:
        element = getattr(part, '_element', None)
        if element is not None:
            ids.extend(int(node.get('id', '0')) for node in element.iter(qn('wp:docPr')))
    next_id = max(ids, default=0) + 1
    for node in root.iter(qn('wp:docPr')):
        node.set('id', str(next_id))
        node.set('name', 'sto-project-frame')
        next_id += 1
    for node in list(header._element):
        header._element.remove(node)
    for node in root:
        header._element.append(node)
    for table in header._element.iter(qn('w:tbl')):
        set_table_width(Table(table, header), 185)
