"""Удаление постороннего оформления без изменения текста, полей и рисунков."""
from docx.oxml.ns import qn
from docx.oxml import parse_xml
from lxml.etree import tostring

REMOVE = {qn('w:' + name) for name in (
    'shd', 'highlight', 'u', 'strike', 'dstrike', 'shadow', 'outline', 'emboss', 'imprint', 'effect')}
PROPERTIES = {qn('w:' + name) for name in ('rPr', 'pPr', 'tcPr', 'tblPr', 'tblPrEx')}
REVISIONS = {qn('w:' + name) for name in ('ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange', 'tblPrChange', 'tcPrChange')}


def document_roots(doc):
    roots = []
    for part in doc.part.package.parts:
        root = getattr(part, 'element', None)
        if root is None:
            root = getattr(part, '_element', None)
        if root is None and str(part.partname) in ('/word/footnotes.xml', '/word/endnotes.xml'):
            roots.append((parse_xml(part.blob), part))
        elif root is not None and (part.partname == '/word/document.xml' or
                                 str(part.partname).startswith(('/word/header', '/word/footer'))):
            roots.append((root, None))
    # Наличие цветного встроенного стиля в каталоге Word не означает его
    # применение. Очищаем используемые стили и цепочки их наследования.
    styles = {style.get(qn('w:styleId')): style for style in doc.styles.element.findall(qn('w:style'))}
    used = {key for key, style in styles.items() if style.get(qn('w:default')) == '1'}
    for root, _ in roots:
        for node in root.iter():
            if node.tag in {qn('w:pStyle'), qn('w:rStyle'), qn('w:tblStyle')}:
                if not any(ancestor.tag in (qn('w:drawing'), qn('w:pict')) for ancestor in node.iterancestors()):
                    used.add(node.get(qn('w:val')))
    pending, seen = list(used), set()
    while pending:
        key = pending.pop()
        if key in seen or key not in styles:
            continue
        seen.add(key)
        style = styles[key]
        for name in ('basedOn', 'link'):
            link = style.find(qn('w:' + name))
            if link is not None:
                pending.append(link.get(qn('w:val')))
        yield style, None
    defaults = doc.styles.element.find(qn('w:docDefaults'))
    if defaults is not None:
        yield defaults, None
    yield from roots


def decoration_nodes(doc):
    for root, _ in document_roots(doc):
        yield from _nodes(root)


def _nodes(root):
    for node in root.iter():
        parent = node.getparent()
        if node.tag == qn('w:background') and parent is not None and parent.tag == qn('w:document'):
            yield node
            continue
        if parent is None or parent.tag not in PROPERTIES:
            continue
        if any(ancestor.tag in REVISIONS or ancestor.tag in (qn('w:drawing'), qn('w:pict')) for ancestor in node.iterancestors()):
            continue
        colored = node.tag == qn('w:color') and (node.get(qn('w:val'), 'auto') not in ('000000', 'auto') or
                                               any('theme' in attr for attr in node.attrib))
        if node.tag in REMOVE or colored:
            yield node


def clear_decorations(doc):
    count = 0
    for root, part in document_roots(doc):
        changed = False
        for node in list(_nodes(root)):
            if node.tag == qn('w:color'):
                node.attrib.clear()
                node.set(qn('w:val'), '000000')
            else:
                node.getparent().remove(node)
            count += 1
            changed = True
        if changed and part is not None:
            part._blob = tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
    return count
