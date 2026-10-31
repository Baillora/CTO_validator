"""Синхронизация cached-результата NUMPAGES с числом страниц, измеренным Word.

Код поля остаётся живым. Обрабатываются обе ветви DrawingML/VML: Word иногда
обновляет видимый объект, оставляя резервное представление со старым результатом.
"""
import os
import re
import tempfile
from pathlib import Path
from zipfile import ZipFile

from docx.oxml import parse_xml
from docx.oxml.ns import qn
from lxml.etree import tostring


def _is_numeric_total(code):
    return bool(re.fullmatch(r'\s*NUMPAGES(?:\s+\\\*\s+(?:ARABIC|MERGEFORMAT|CHARFORMAT))*\s*', code, re.IGNORECASE))


def update_total_page_caches(root, pages):
    if not isinstance(pages, int) or isinstance(pages, bool) or pages < 1:
        raise ValueError('Число страниц должно быть положительным целым числом, полученным из Word')
    count = 0
    def update(nodes):
        nonlocal count
        if not nodes:
            return
        if ''.join(node.text or '' for node in nodes) != str(pages):
            nodes[0].text = str(pages)
            for node in nodes[1:]:
                node.text = ''
            count += 1
    for field in root.iter(qn('w:fldSimple')):
        if _is_numeric_total(field.get(qn('w:instr'), '')):
            update(list(field.iter(qn('w:t'))))
    stack = []
    for node in root.iter():
        if node.tag == qn('w:fldChar'):
            kind = node.get(qn('w:fldCharType'))
            if kind == 'begin':
                stack.append({'code': [], 'nodes': [], 'result': False})
            elif kind == 'separate' and stack:
                stack[-1]['result'] = True
            elif kind == 'end' and stack:
                field = stack.pop()
                if _is_numeric_total(''.join(field['code'])):
                    update(field['nodes'])
        elif stack and node.tag == qn('w:instrText'):
            stack[-1]['code'].append(node.text or '')
        elif stack and stack[-1]['result'] and node.tag == qn('w:t'):
            stack[-1]['nodes'].append(node)
    return count


def sync_total_page_caches(path, pages):
    """Точечно заменяет только XML частей Word; остальные ZIP-части сохраняет."""
    path = Path(path)
    descriptor, temporary = tempfile.mkstemp(prefix='sto-field-cache-', suffix='.docx', dir=path.parent)
    os.close(descriptor)
    count = 0
    try:
        with ZipFile(path) as source, ZipFile(temporary, 'w') as target:
            target.comment = source.comment
            for info in source.infolist():
                data = source.read(info.filename)
                if info.filename.startswith('word/') and info.filename.endswith('.xml'):
                    root = parse_xml(data)
                    changed = update_total_page_caches(root, pages)
                    if changed:
                        data = tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
                        count += changed
                target.writestr(info, data)
        if count:
            os.replace(temporary, path)
        return count
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
