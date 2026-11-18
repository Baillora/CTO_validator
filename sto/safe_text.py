"""Изменение текста без пересоздания runs, ссылок, сносок и диапазонов Word."""
from difflib import SequenceMatcher
import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

INLINE_CODE_STYLE = 'STO Inline Code'
_INLINE_CODE_ID = re.compile(r'STOInlineCode\d*')


def is_inline_code_run(node):
    """Роль фрагмента кода сохраняется в документе после смены шрифта."""
    style = node.find('./' + qn('w:rPr') + '/' + qn('w:rStyle'))
    return style is not None and bool(_INLINE_CODE_ID.fullmatch(style.get(qn('w:val'), '')))


def _tokens(root):
    result, fields = [], []
    protected_tags = {qn('w:fldSimple'), qn('w:ins'), qn('w:del'),
                      qn('w:moveFrom'), qn('w:moveTo'), qn('w:sdt')}
    def visit(node, protected=False):
        if node.tag in {qn('w:pPr'), qn('w:rPr'), qn('w:drawing'), qn('w:pict'), qn('w:object'), qn('m:oMath'), qn('m:oMathPara')}:
            return
        if node.tag == qn('w:fldChar'):
            kind = node.get(qn('w:fldCharType'))
            if kind == 'begin':
                fields.append(True)
            elif kind == 'end' and fields:
                fields.pop()
            return
        protected = protected or node.tag in protected_tags
        protected = protected or (node.tag == qn('w:br') and node.get(qn('w:type')) in ('page', 'column'))
        protected = protected or (node.tag == qn('w:r') and is_inline_code_run(node))
        value = (node.text or '') if node.tag in {qn('w:t'), qn('w:delText')} else (
            '\t' if node.tag == qn('w:tab') else '\n' if node.tag in {qn('w:br'), qn('w:cr')} else None)
        if value is not None:
            result.append((node, value, protected or bool(fields)))
            return
        for child in node:
            visit(child, protected)
    visit(root)
    return result


def replace_text(owner, new_text):
    """Возвращает False, если затронуты защищённые текстовые фрагменты.

    Равные участки остаются в исходных контейнерах; изменение разносится по
    существующим текстовым узлам. Метаданные и нетекстовые элементы не удаляются.
    """
    root = owner._element
    tokens = _tokens(root)
    old = ''.join(value for _, value, _ in tokens)
    if old == new_text:
        return True
    slots = [index for index, (_, value, _) in enumerate(tokens) for _ in value]
    values = [''] * len(tokens)
    changes = SequenceMatcher(a=old, b=new_text, autojunk=False).get_opcodes()
    for kind, a, b, c, d in changes:
        if kind != 'equal' and any(tokens[slots[i]][2] for i in range(a, b)):
            warnings = getattr(owner.part, '_text_change_warnings', [])
            warnings.append('Текст сохранен без изменения: код, поле, исправление, разрыв страницы/колонки или элемент управления Word; проверьте оформление вручную')
            owner.part._text_change_warnings = warnings
            return False
    if not tokens:
        # Вставка не удаляет ни сноску в пустом run, ни закладку.
        if root.tag == qn('w:p'):
            run = OxmlElement('w:r')
            root.append(run)
        else:
            run = root
        text = OxmlElement('w:t')
        text.text = new_text
        text.set(qn('xml:space'), 'preserve')
        run.append(text)
        return True
    for kind, a, b, c, d in changes:
        if kind == 'equal':
            for i in range(a, b):
                values[slots[i]] += old[i]
        elif a < b:
            inserted = new_text[c:d]
            for i in range(a, b):
                if inserted:
                    values[slots[i]] += inserted[0]
                    inserted = inserted[1:]
            if inserted:
                values[slots[b - 1]] += inserted
        elif c < d:
            candidates = ([slots[a]] if a < len(slots) else []) + ([slots[a - 1]] if a else [])
            index = next((i for i in candidates if not tokens[i][2]), None)
            if index is None:
                owner.part._text_change_warnings = getattr(owner.part, '_text_change_warnings', []) + [
                    'Вставка рядом с полем Word пропущена; проверьте оформление вручную']
                return False
            values[index] += new_text[c:d]
    for link in root.iter(qn('w:hyperlink')):
        indices = [i for i, (node, _, _) in enumerate(tokens) if link in node.iterancestors()]
        if any(tokens[i][1] for i in indices) and not any(values[i] for i in indices):
            owner.part._text_change_warnings = getattr(owner.part, '_text_change_warnings', []) + [
                'Перезапись могла удалить текст гиперссылки и пропущена; проверьте абзац вручную']
            return False
    for (node, original, _), value in zip(tokens, values):
        if original == value:
            continue
        for item in re.split(r'([\t\n])', value):
            if not item:
                continue
            element = OxmlElement('w:tab' if item == '\t' else 'w:br' if item == '\n' else 'w:t')
            if item not in ('\t', '\n'):
                element.text = item
                element.set(qn('xml:space'), 'preserve')
            node.addprevious(element)
        node.getparent().remove(node)
    return True


def visible_text(owner):
    """Текст, включая cached-результаты полей, без кода полей и изображений."""
    return ''.join(value for _, value, _ in _tokens(owner._element))


def text_with_code_ranges(owner):
    """Возвращает видимый текст и смещения сохранённых фрагментов кода."""
    parts, ranges, offset = [], [], 0
    for node, value, protected in _tokens(owner._element):
        parts.append(value)
        end = offset + len(value)
        if value and protected and is_inline_code_run(node.getparent()):
            if ranges and ranges[-1][1] == offset:
                ranges[-1] = (ranges[-1][0], end)
            else:
                ranges.append((offset, end))
        offset = end
    return ''.join(parts), ranges
