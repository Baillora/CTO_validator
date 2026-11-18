"""Согласованная перенумерация приложений и отсылок без частичных изменений."""
import copy
import re
from difflib import SequenceMatcher

from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml.etree import tostring

from .classifier import (analyze_document_zones, classify_paragraph, DocumentZone,
                         ParagraphType, LATIN_TO_CYRILLIC_LOOKALIKES)
from .config import VALID_APPENDIX_LETTERS
from .safe_text import is_inline_code_run


LETTER = r'[А-ЯЁA-Z]'
ITEM = rf'{LETTER}(?:\s*[-–—]\s*{LETTER})?'
REFERENCES = re.compile(
    rf'(?i:\bприложени(?:е|я|ю|и|ем|ям|ях|ями)|(?<!\w)прил\.)\s+'
    rf'(?P<labels>{ITEM}(?:\s*(?:,|;|\bи\b)\s*{ITEM})*)(?!\w)')
NUMBER = re.compile(rf'(?<![\w.])(?P<letter>{LETTER})(?=\.\d+(?:\.\d+)*(?!\w))')
LITERALS = re.compile(r'(?:https?://|www\.)\S+|`[^`\n]+`')
CYRILLIC = 'АБВГДЕЁЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯ'
RULE = 'Перенумерация приложений'
PART_NAMES = re.compile(r'^/word/(?:document|header\d+|footer\d+|footnotes|endnotes)\.xml$')
FIELD = re.compile(r'^\s*(REF|PAGEREF|TOC|SEQ|STYLEREF)\b', re.I)
REF_TARGET = re.compile(r'^\s*(?:REF|PAGEREF)\s+(?:"([^"]+)"|(\S+))', re.I)


def _letter(value):
    value = value.upper()
    return LATIN_TO_CYRILLIC_LOOKALIKES.get(value, value)


def _mapped(value, mapping):
    key = _letter(value)
    if key not in mapping:
        raise ValueError(f'не определено приложение {value}')
    return mapping[key]


def _range(first, last, mapping):
    alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ' if first.isascii() and last.isascii() else CYRILLIC
    first, last = first.upper(), last.upper()
    if first not in alphabet or last not in alphabet or alphabet.index(last) < alphabet.index(first):
        raise ValueError(f'неоднозначный диапазон приложений {first}–{last}')
    values = [_mapped(value, mapping) for value in alphabet[alphabet.index(first):alphabet.index(last) + 1]]
    positions = [VALID_APPENDIX_LETTERS.index(value) for value in values]
    if positions == list(range(positions[0], positions[0] + len(positions))):
        return values[0], values[-1], None
    return values[0], values[-1], ', '.join(values)


def remap_appendix_text(text, mapping):
    """Меняет явные отсылки и буквенные номера; URL и inline-код сохраняет."""
    literals = [match.span() for match in LITERALS.finditer(text)]
    changes = []
    for match in REFERENCES.finditer(text):
        if any(start <= match.start() < end for start, end in literals):
            continue
        labels = match.group('labels')
        offset = match.start('labels')
        for token in re.finditer(ITEM, labels):
            letters = list(re.finditer(LETTER, token.group()))
            if len(letters) == 1:
                changes.append((offset + token.start(), offset + token.end(), _mapped(token.group(), mapping)))
            else:
                first, last, expanded = _range(letters[0].group(), letters[-1].group(), mapping)
                if expanded is not None:
                    value = expanded
                else:
                    value = first + token.group()[letters[0].end():letters[-1].start()] + last
                changes.append((offset + token.start(), offset + token.end(), value))
    for match in NUMBER.finditer(text):
        if any(start <= match.start() < end for start, end in literals):
            continue
        changes.append((match.start('letter'), match.end('letter'), _mapped(match.group('letter'), mapping)))
    # Замены выполняются по исходным смещениям, поэтому циклы Б→А, А→Б не каскадируют.
    for start, end, value in sorted(set(changes), reverse=True):
        text = text[:start] + value + text[end:]
    return text


def _field_metadata(root, bookmarks):
    """Состояние complex-полей сохраняется и между абзацами оглавления."""
    result, fields = {}, []
    skipped = {qn('w:del'), qn('w:moveFrom')}
    tracked = {qn('w:ins'), qn('w:moveTo')}
    for node in root.iter():
        if any(parent.tag in skipped for parent in node.iterancestors()):
            continue
        if node.tag == qn('w:fldChar'):
            kind = node.get(qn('w:fldCharType'))
            if kind == 'begin':
                fields.append({'code': '', 'result': False, 'key': node})
            elif kind == 'separate' and fields:
                fields[-1]['result'] = True
            elif kind == 'end' and fields:
                fields.pop()
        elif node.tag == qn('w:instrText') and fields:
            fields[-1]['code'] += node.text or ''
        elif node.tag in (qn('w:t'), qn('w:tab'), qn('w:br'), qn('w:cr')):
            reason, target, scope = None, None, None
            parents = list(node.iterancestors())
            if any(parent.tag in tracked for parent in parents):
                reason = 'отсылка находится в исправлении Word'
            if node.getparent().tag == qn('w:r') and is_inline_code_run(node.getparent()):
                reason = 'отсылка пересекает фрагмент кода'
            if any(parent.tag == qn('w:sdt') and any(
                    lock.get(qn('w:val')) != 'unlocked'
                    for lock in parent.findall('./' + qn('w:sdtPr') + '/' + qn('w:lock')))
                   for parent in parents):
                reason = 'отсылка находится в заблокированном элементе управления'
            field = next((parent for parent in parents if parent.tag == qn('w:fldSimple')), None)
            code = field.get(qn('w:instr'), '') if field is not None else fields[-1]['code'] if fields else None
            if code is not None:
                if (fields and not all(item['result'] for item in fields)) or not FIELD.match(code):
                    reason = 'изменяемая отсылка зависит от неподдерживаемого поля Word'
                match = REF_TARGET.match(code)
                if match:
                    target = bookmarks.get(match.group(1) or match.group(2))
                    scope = field if field is not None else fields[-1]['key']
            link = next((parent for parent in parents if parent.tag == qn('w:hyperlink')), None)
            if link is not None and link.get(qn('w:anchor')) in bookmarks:
                target, scope = bookmarks[link.get(qn('w:anchor'))], link
            result[node] = (reason, target, scope)
    return result


def _tokens(paragraph, metadata):
    result = []
    ignored = {qn(name) for name in ('w:pPr', 'w:rPr', 'w:drawing', 'w:pict', 'w:object',
                                     'm:oMath', 'm:oMathPara', 'w:del', 'w:moveFrom')}
    def visit(node):
        if node.tag in ignored:
            return
        if node.tag == qn('w:t'):
            result.append((node, node.text or '', *metadata.get(node, (None, None, None))))
        elif node.tag in (qn('w:tab'), qn('w:br'), qn('w:cr')):
            result.append((node, '\t' if node.tag == qn('w:tab') else '\n', *metadata.get(node, (None, None, None))))
        else:
            for child in node:
                visit(child)
    visit(paragraph)
    return result


def _stage(paragraph, tokens, value):
    original = ''.join(token[1] for token in tokens)
    slots = [index for index, token in enumerate(tokens) for _ in token[1]]
    values = [''] * len(tokens)
    for kind, start, end, out_start, out_end in SequenceMatcher(a=original, b=value, autojunk=False).get_opcodes():
        if kind != 'equal' and any(tokens[slots[index]][2] for index in range(start, end)):
            raise ValueError(next(tokens[slots[index]][2] for index in range(start, end) if tokens[slots[index]][2]))
        if kind == 'equal':
            for index in range(start, end):
                values[slots[index]] += original[index]
        elif start < end:
            inserted = value[out_start:out_end]
            for index in range(start, end):
                if inserted:
                    values[slots[index]] += inserted[0]
                    inserted = inserted[1:]
            if inserted:
                values[slots[end - 1]] += inserted
        elif out_start < out_end:
            candidates = ([slots[start]] if start < len(slots) else []) + ([slots[start - 1]] if start else [])
            target = next((index for index in candidates if not tokens[index][2] and tokens[index][0].tag == qn('w:t')), None)
            if target is None:
                raise ValueError('не найдена безопасная позиция для отсылки')
            values[target] += value[out_start:out_end]
    clone = copy.deepcopy(paragraph)
    nodes = dict(zip(paragraph.iter(), clone.iter()))
    for token, replacement in zip(tokens, values):
        node, old = token[:2]
        if node.tag != qn('w:t') and replacement != old:
            raise ValueError('перенумерация затрагивает разрыв строки или табуляцию')
        if node.tag == qn('w:t') and replacement != old:
            nodes[node].text = replacement
            nodes[node].set(qn('xml:space'), 'preserve')
    return clone


def renumber_appendices(doc, report):
    """Присваивает обозначения по порядку и меняет отсылки атомарно.

    При повторяющихся исходных обозначениях, неразрешимой отсылке или правке
    защищённого содержимого не изменяется ни один абзац. Возвращает True при
    фактическом изменении; основания отказа доступны в отчёте.
    """
    try:
        probe = copy.deepcopy(doc)
        items = analyze_document_zones(probe)
        original_paragraphs, probe_paragraphs = doc.paragraphs, probe.paragraphs
        indices = {p._p: index for index, p in enumerate(probe_paragraphs)}
        headings = [(indices[p._p], meta['letter']) for p, zone, kind, meta in items
                    if zone.value == 'APPENDIX' and kind.value == 'APPENDIX_HEADING' and meta.get('letter')]
        if not headings:
            report.set_check(RULE, 'not_checked', 'Приложения не найдены')
            return False
        letters = [letter for _, letter in headings]
        if len(letters) != len(set(letters)):
            raise ValueError('повторяются исходные обозначения приложений; глобальные отсылки неоднозначны')
        if len(letters) > len(VALID_APPENDIX_LETTERS):
            raise ValueError('число приложений превышает доступные обозначения СТО')
        mapping = dict(zip(letters, VALID_APPENDIX_LETTERS))
        blocked = {original_paragraphs[indices[p._p]]._p for p, _, kind, _ in items
                   if kind.value == 'CODE_BLOCK'}
        bookmarks, current = {}, None
        heading_map = dict(headings)
        for index, paragraph in enumerate(original_paragraphs):
            current = heading_map.get(index, current)
            if current:
                for marker in paragraph._p.iter(qn('w:bookmarkStart')):
                    bookmarks[marker.get(qn('w:name'))] = current
        changes, parsed_parts = [], []
        roots = []
        for part in doc.part.package.parts:
            if not PART_NAMES.match(str(part.partname)):
                continue
            root = getattr(part, 'element', None)
            if root is None:
                root = getattr(part, '_element', None)
            if root is None:
                root = parse_xml(part.blob)
                parsed_parts.append((part, root))
            roots.append(root)
        for root in roots:
            metadata = _field_metadata(root, bookmarks)
            for paragraph in root.iter(qn('w:p')):
                if (paragraph in blocked or classify_paragraph(
                        Paragraph(paragraph, doc._body), DocumentZone.BODY)[0] == ParagraphType.CODE_BLOCK):
                    continue
                # Номера внутри OMML неотличимы от математических обозначений:
                # не оставляем связанные отсылки с частично изменённым номером.
                for math in paragraph.iter(qn('m:t')):
                    raw = math.text or ''
                    if remap_appendix_text(raw, mapping) != raw:
                        raise ValueError('изменяемое обозначение находится внутри OMML; вынесите номер формулы из выражения')
                tokens = _tokens(paragraph, metadata)
                text = ''.join(token[1] for token in tokens)
                updated = remap_appendix_text(text, mapping)
                # REF на закладку приложения может выводить только одну букву.
                scopes = {}
                offset = 0
                for _, value, _, target, scope in tokens:
                    if target and scope is not None:
                        scopes.setdefault(scope, []).append((offset, value, target))
                    offset += len(value)
                bare = []
                for values in scopes.values():
                    content = ''.join(value for _, value, _ in values)
                    match = re.fullmatch(r'\s*(' + LETTER + r')\s*', content)
                    if match and _letter(match.group(1)) == values[0][2]:
                        position = values[0][0] + match.start(1)
                        bare.append((position, _mapped(match.group(1), mapping)))
                # В большинстве отсылок длина не меняется; смещения bare-полей
                # переносим отдельным проходом исходного текста до общих замен.
                if bare:
                    for position, value in sorted(bare, reverse=True):
                        text = text[:position] + value + text[position + 1:]
                    # Не пропускаем вновь присвоенные bare-буквы через mapping.
                    # Общие замены вне этих отдельных scopes независимы от них.
                    if updated == ''.join(token[1] for token in tokens):
                        updated = text
                    else:
                        # Общие отсылки до поля могли развернуть диапазон.
                        # Рассчитываем общие изменения с временными маркерами.
                        masked = ''.join(token[1] for token in tokens)
                        for position, _ in sorted(bare, reverse=True):
                            masked = masked[:position] + '\ue000' + masked[position + 1:]
                        updated = remap_appendix_text(masked, mapping)
                        for _, value in sorted(bare):
                            updated = updated.replace('\ue000', value, 1)
                if updated != ''.join(token[1] for token in tokens):
                    changes.append((paragraph, _stage(paragraph, tokens, updated)))
        if not changes:
            report.set_check(RULE, 'checked', 'Обозначения приложений и отсылки уже согласованы')
            return False
    except ValueError as error:
        report.add_warning(f'Приложения и отсылки не перенумерованы: {error}')
        report.set_check(RULE, 'not_checked', str(error))
        return False
    for original, clone in changes:
        for node in list(original):
            original.remove(node)
        for node in list(clone):
            original.append(node)
    for part, root in parsed_parts:
        part._blob = tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
    report.add_auto_fixed('Приложения перенумерованы по СТО п. 7.10.2; '
                          'обозначения и отсылки согласованы: ' + ', '.join(f'{old} → {new}' for old, new in mapping.items()))
    report.set_check(RULE, 'fixed', 'Обновлены заголовки, буквенные номера, содержание и текстовые отсылки, включая сноски')
    return True
