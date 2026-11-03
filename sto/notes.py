"""Подстрочные сноски: маркеры, разделитель и стандартный OPC Part без element."""
import copy

from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt
from lxml.etree import tostring

from . import config as cfg


def _child(parent, name, **attrs):
    node = parent.find(qn('w:' + name))
    if node is None:
        node = OxmlElement('w:' + name)
        parent.append(node)
    for key, value in attrs.items():
        node.set(qn('w:' + key), value)
    return node


def _font(props):
    fonts = _child(props, 'rFonts', ascii=cfg.PRIMARY_FONT, hAnsi=cfg.PRIMARY_FONT,
                   cs=cfg.PRIMARY_FONT, eastAsia=cfg.PRIMARY_FONT)
    for name in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme'):
        fonts.attrib.pop(qn('w:' + name), None)


def _footnote_properties(props):
    position = _child(props, 'pos', val='pageBottom')
    number_format = _child(props, 'numFmt', val='decimal')
    # Порядок CT_FtnProps: pos, numFmt, numStart, numRestart.
    props.remove(position)
    props.insert(0, position)
    props.remove(number_format)
    props.insert(1, number_format)


def _marker(reference, style_id):
    original = reference.getparent()
    if original.tag != qn('w:r'):
        return
    # Сноска может находиться в одном run с обычным текстом. Надстрочным
    # делаем только отдельный маркер, сохраняя стиль окружающего текста.
    if len([n for n in original if n.tag != qn('w:rPr')]) > 1:
        run = OxmlElement('w:r')
        props = original.find(qn('w:rPr'))
        if props is not None:
            run.append(copy.deepcopy(props))
        after = OxmlElement('w:r')
        if props is not None:
            after.append(copy.deepcopy(props))
        siblings = list(original)
        for node in siblings[siblings.index(reference) + 1:]:
            after.append(node)
        run.append(reference)
        original.addnext(after)
        original.addnext(run)
    else:
        run = original
    props = run.find(qn('w:rPr'))
    if props is None:
        props = OxmlElement('w:rPr')
        run.insert(0, props)
    _child(props, 'rStyle', val=style_id)
    _child(props, 'vertAlign', val='superscript')
    _child(props, 'sz', val='20')
    _child(props, 'szCs', val='20')
    _font(props)
    from .xml_helpers import sort_rpr_elements
    sort_rpr_elements(props)


def format_notes(doc):
    warnings = []
    style = next((s for s in doc.styles if s.style_id == 'FootnoteReference' or s.name == 'Footnote Reference'), None)
    if style is None:
        style = doc.styles.add_style('Footnote Reference', WD_STYLE_TYPE.CHARACTER)
    style.font.name, style.font.size, style.font.superscript = cfg.PRIMARY_FONT, Pt(10), True
    _font(style.element.get_or_add_rPr())
    for reference in list(doc._element.xpath('.//w:footnoteReference')):
        _marker(reference, style.style_id)
        if reference.get(qn('w:customMarkFollows')) in ('1', 'true', 'on'):
            warnings.append('Сохранен авторский знак сноски; СТО п. 7.8.3 предусматривает арабскую надстрочную цифру')
    settings = doc.settings.element
    _footnote_properties(_child(settings, 'footnotePr'))
    for section in doc.sections:
        pr = section._sectPr.find(qn('w:footnotePr'))
        if pr is not None:
            _footnote_properties(pr)
    for rel in doc.part.rels.values():
        if not str(rel.reltype).endswith('/footnotes'):
            continue
        part = rel.target_part
        root = getattr(part, 'element', None)
        generic = root is None
        if generic:
            root = parse_xml(part.blob)
        separator = next((n for n in root if n.get(qn('w:type')) == 'separator'), None)
        if separator is None:
            separator = OxmlElement('w:footnote')
            separator.set(qn('w:id'), '-1')
            separator.set(qn('w:type'), 'separator')
            root.insert(0, separator)
        if not separator.findall(qn('w:p')):
            separator.append(OxmlElement('w:p'))
        first = separator.find(qn('w:p'))
        props = first.find(qn('w:pPr'))
        if props is None:
            props = OxmlElement('w:pPr')
            first.insert(0, props)
        _child(props, 'jc', val='left')
        _child(props, 'ind', left='0', right='0', firstLine='0')
        # Это служебная линия, а не текст сноски: заменяем ручные подчеркивания
        # стандартным коротким разделителем Word.
        for child in list(first):
            if child is not props:
                first.remove(child)
        run = OxmlElement('w:r')
        run.append(OxmlElement('w:separator'))
        first.append(run)
        from .xml_helpers import sort_ppr_elements, sort_rpr_elements
        sort_ppr_elements(props)
        for note in root.findall(qn('w:footnote')):
            if note.get(qn('w:type')) in ('separator', 'continuationSeparator'):
                continue
            for p in note.findall(qn('w:p')):
                props = p.find(qn('w:pPr'))
                if props is None:
                    props = OxmlElement('w:pPr')
                    p.insert(0, props)
                _child(props, 'spacing', before='0', after='0', line='240', lineRule='auto')
                sort_ppr_elements(props)
                for run in p.iter(qn('w:r')):
                    props = run.find(qn('w:rPr'))
                    if props is None:
                        props = OxmlElement('w:rPr')
                        run.insert(0, props)
                    _font(props)
                    _child(props, 'sz', val='20')
                    _child(props, 'szCs', val='20')
                    sort_rpr_elements(props)
                for reference in list(p.iter(qn('w:footnoteRef'))):
                    _marker(reference, style.style_id)
        if generic:
            part._blob = tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
    return list(dict.fromkeys(warnings))
