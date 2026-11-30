"""Согласованная перестановка источников и текстовых отсылок, с предварительной проверкой."""
import copy
import re
from collections import defaultdict, deque
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml.etree import tostring
from .bibliography import bibliography_group_key, clean_spaces, sort_bibliography
from .reference_lists import resolve_reference_labels
from .safe_text import replace_text, text_with_code_ranges
from .validation_helpers import reference_paragraphs
from .colors import debug_exception


def remap_citations(text, mapping, *, code_ranges=()):
    literal_ranges = [match.span() for match in re.finditer(r'(?:https?://|www\.)\S+|`[^`\n]+`', text)]
    def replace(match):
        if any(start <= match.start() < end for start, end in literal_ranges):
            return match.group()
        if any(start <= match.start() and match.end() <= end for start, end in code_ranges):
            return match.group()
        inside = match.group(1)
        if not re.match(r'^\s*\d', inside):
            return match.group()
        chunks = []
        for chunk in inside.split(';'):
            parts = re.split(r'(,?\s*(?:с\.|стр\.|p\.|pp\.|т\.|вып\.|ч\.)\s*\d.*)', chunk, maxsplit=1, flags=re.I)
            numbers, tail = parts[0].strip(), ''.join(parts[1:])
            if not re.fullmatch(r'\d+(?:\s*[-–—]\s*\d+)?(?:\s*,\s*\d+(?:\s*[-–—]\s*\d+)?)*', numbers):
                raise ValueError('неоднозначная отсылка ' + match.group())
            result = []
            for token in numbers.split(','):
                endpoints = re.split(r'[-–—]', token)
                first, last = int(endpoints[0]), int(endpoints[-1])
                if last < first or last - first > 200:
                    raise ValueError('неподдерживаемый диапазон ' + match.group())
                for number in range(first, last + 1):
                    if number not in mapping:
                        raise ValueError(f'не определён источник [{number}]')
                    result.append(str(mapping[number]))
            # Уточнение относится к непосредственно предшествующему номеру.
            if tail:
                result[-1] += ', ' + tail.lstrip(' ,\t\u00a0\u202f')
            chunks.extend(result)
        updated = '[' + '; '.join(chunks) + ']'
        if updated != match.group() and any(start < match.end() and match.start() < end for start, end in code_ranges):
            raise ValueError('отсылка пересекает фрагмент кода: ' + match.group())
        if updated != match.group() and match.start() and re.match(r'\w', text[match.start() - 1]):
            raise ValueError('числовой индекс или отсылка без разделяющего пробела: ' + match.group())
        return updated
    return re.sub(r'\[([^\[\]\n]+)\]', replace, text)


def reorder_bibliography(doc, items, mode, report):
    try:
        references = list(resolve_reference_labels(doc, items))
        if not references:
            raise ValueError('не найден список источников')
        numbers = [number for _, _, number, _, _ in references]
        if any(number is None or not supported for _, _, number, _, supported in references) or len(set(numbers)) != len(numbers):
            raise ValueError('номера источников неоднозначны или повторяются')
        parent = references[0][1]._p.getparent()
        if any(p._p.getparent() is not parent for _, p, _, _, _ in references):
            raise ValueError('список находится в нескольких контейнерах')
        by_text = defaultdict(deque)
        for reference in references:
            by_text[clean_spaces(reference[3])].append(reference)
        ordered = [by_text[text].popleft() for text in sort_bibliography(
                   [body for _, _, _, body, _ in references], mode)]
        mapping = {old: new for new, (_, _, old, _, _) in enumerate(ordered, 1)}
        changes, notes = [], []
        def stage(paragraph, value, source=False):
            protected = {qn('w:sdt'), qn('w:ins'), qn('w:moveTo')}
            if any(parent.tag in protected for parent in paragraph._p.iterancestors()):
                raise ValueError('изменяемая отсылка находится внутри элемента управления или исправления Word')
            clone = copy.deepcopy(paragraph._p)
            trial = Paragraph(clone, paragraph._parent)
            if not replace_text(trial, value):
                raise ValueError('отсылка или источник содержит защищённое поле/исправление Word')
            if source:
                trial.style = doc.styles['Normal']
                props = clone.get_or_add_pPr()
                for old in list(props.findall(qn('w:numPr'))):
                    props.remove(old)
                num, ident = OxmlElement('w:numPr'), OxmlElement('w:numId')
                ident.set(qn('w:val'), '0')
                num.append(ident)
                props.append(num)
            changes.append((paragraph._p, clone))
        for box in doc._element.iter(qn('w:txbxContent')):
            text = ''.join(node.text or '' for node in box.iter(qn('w:t')))
            if remap_citations(text, mapping) != text:
                raise ValueError('изменяемая отсылка находится в текстовом поле')
        for paragraph in reference_paragraphs(doc, items, include_captions=True, include_formulas=True):
            text, code_ranges = text_with_code_ranges(paragraph)
            updated = remap_citations(text, mapping, code_ranges=code_ranges)
            if updated != text:
                stage(paragraph, updated)
        for part in doc.part.package.parts:
            if str(part.partname).startswith(('/word/header', '/word/footer')):
                root = getattr(part, 'element', None)
                if root is None:
                    root = getattr(part, '_element', None)
                if root is not None:
                    for node in root.iter(qn('w:p')):
                        text, code_ranges = text_with_code_ranges(Paragraph(node, doc._body))
                        if remap_citations(text, mapping, code_ranges=code_ranges) != text:
                            raise ValueError('изменяемая отсылка находится в колонтитуле')
            if str(part.partname) not in ('/word/footnotes.xml', '/word/endnotes.xml'):
                continue
            root = getattr(part, 'element', None)
            if root is None:
                root = getattr(part, '_element', None)
            if root is None:
                root = parse_xml(part.blob)
            for node in root.iter(qn('w:p')):
                paragraph = Paragraph(node, doc._body)
                from .classifier import is_code_block
                if is_code_block(paragraph):
                    continue
                text, code_ranges = text_with_code_ranges(paragraph)
                updated = remap_citations(text, mapping, code_ranges=code_ranges)
                if updated != text:
                    stage(paragraph, updated)
            notes.append((part, root))
        for new, (_, paragraph, _, body, _) in enumerate(ordered, 1):
            stage(paragraph, f'{new}. {body}', True)
    except ValueError as error:
        debug_exception()
        report.add_warning(f'Список источников и отсылки не перестроены: {error}')
        report.set_check('Перестановка источников', 'not_checked', str(error))
        return False
    # До этой точки исходные абзацы и порядок списка не изменялись.
    for original, clone in changes:
        for child in list(original):
            original.remove(child)
        for child in list(clone):
            original.append(child)
    positions = sorted(parent.index(p._p) for _, p, _, _, _ in references)
    for _, p, _, _, _ in references:
        parent.remove(p._p)
    for position, (_, paragraph, _, _, _) in zip(positions, ordered):
        parent.insert(position, paragraph._p)
    for part, root in notes:
        part._blob = tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
    report.add_auto_fixed(f'Список источников перестроен ({mode}); отсылки согласованы с новой нумерацией: {mapping}')
    if mode == 'as_is':
        groups = [bibliography_group_key(body) for _, _, _, body, _ in ordered]
        if groups != sorted(groups):
            report.add_warning('Сохранён исходный порядок источников; он нарушает последовательность '
                               'групп по СТО п. 7.9.3–7.9.4. Выберите перестановку внутри групп СТО '
                               'или согласуйте порядок списка.')
    report.set_check('Перестановка источников', 'fixed', 'Проверены номера и обновлены текстовые отсылки, включая сноски.')
    return True
