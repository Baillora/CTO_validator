"""Чтение видимого содержимого для проверок без изменения документа."""
import re

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

_CYRILLIC_ALPHABET = 'АБВГДЕЁЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯ'
_ALPHABET = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ' + _CYRILLIC_ALPHABET
_ALPHABET_RANK = {char: index for index, char in enumerate(_ALPHABET)}


def alphabetical_key(value):
    """Детерминированный алфавитный ключ с Ё между Е и Ж, независимо от ОС."""
    return tuple(_ALPHABET_RANK.get(char, len(_ALPHABET) + ord(char)) for char in value.upper())


def read_visible_text(owner, *, omit_inline_code=False):
    from .safe_text import is_inline_code_run
    fields = []
    def visit(node):
        if node.tag in {qn(name) for name in ('w:pPr', 'w:rPr', 'w:del', 'w:moveFrom', 'w:instrText',
                       'w:drawing', 'w:pict', 'w:object', 'm:oMath', 'm:oMathPara')}:
            return ''
        if omit_inline_code and node.tag == qn('w:r') and is_inline_code_run(node):
            return ' '
        if node.tag == qn('w:fldChar'):
            kind = node.get(qn('w:fldCharType'))
            if kind == 'begin':
                fields.append(False)
            elif kind == 'separate' and fields:
                fields[-1] = True
            elif kind == 'end' and fields:
                fields.pop()
            return ''
        if node.tag == qn('w:t'):
            return (node.text or '') if all(fields) else ''
        if node.tag in {qn('w:tab'), qn('w:br'), qn('w:cr')}:
            return ('\t' if node.tag == qn('w:tab') else '\n') if all(fields) else ''
        return ''.join(visit(child) for child in node)
    return visit(owner._element)


def has_structured_toc(doc):
    """Оглавление в SDT не входит в doc.paragraphs; читаем поле без мутации."""
    return any(is_toc_control(control) for control in doc._body._element.iter(qn('w:sdt')))


def is_toc_control(control):
    deleted = {qn('w:del'), qn('w:moveFrom')}
    if any(a.tag in deleted for a in control.iterancestors()):
        return False
    content = control.find(qn('w:sdtContent'))
    if content is None:
        return False
    instructions = ''.join(node.text or '' for node in content.iter(qn('w:instrText'))
                           if not any(a.tag in deleted for a in node.iterancestors()))
    simple = [node.get(qn('w:instr'), '') for node in content.iter(qn('w:fldSimple'))]
    return any(re.match(r'^\s*TOC(?:\s|$)', value, re.I) for value in [instructions] + simple)


def reference_paragraphs(doc, items, include_appendix=True, include_captions=False, include_formulas=False):
    """Основной текст и ячейки, включая вложенные таблицы, но не оглавление."""
    metadata = {p._p: (zone.value, kind.value) for p, zone, kind, _ in items}
    allowed = {'BODY', 'APPENDIX'} if include_appendix else {'BODY'}
    excluded = {'TABLE_CAPTION', 'FIGURE_CAPTION', 'DRAWING_WITH_CAPTION',
                'FORMULA', 'CODE_BLOCK', 'APPENDIX_HEADING', 'STRUCTURAL_HEADING'}
    if include_captions:
        excluded -= {'TABLE_CAPTION', 'FIGURE_CAPTION', 'DRAWING_WITH_CAPTION'}
    if include_formulas:
        excluded.discard('FORMULA')
    from .title_layout import iter_zoned_blocks
    for block, zone, kind in iter_zoned_blocks(doc, items):
        if block in metadata:
            if zone in allowed and kind not in excluded:
                yield Paragraph(block, doc._body)
        elif zone in allowed:
            for node in block.iter(qn('w:p')):
                if any(a.tag in {qn('w:del'), qn('w:moveFrom')} for a in node.iterancestors()):
                    continue
                paragraph = Paragraph(node, doc._body)
                from .classifier import is_code_block
                if not is_code_block(paragraph):
                    yield paragraph


def citation_paragraphs(doc, items):
    """Источники могут цитироваться в подписях и сносках; это не ссылки на сам рисунок."""
    from docx.oxml import parse_xml
    yield from reference_paragraphs(doc, items, include_captions=True, include_formulas=True)
    for part in doc.part.package.parts:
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
            if not is_code_block(paragraph):
                yield paragraph


def effective_run_flag(run, name):
    """Toggle-флаг run с учётом прямого оформления и наследования стилей."""
    def value(props):
        node = props.find(qn('w:' + name)) if props is not None else None
        if node is not None:
            return node.get(qn('w:val'), '1').lower() not in ('0', 'false', 'off')
        return None
    explicit = value(run._r.rPr)
    if explicit is not None:
        return explicit
    defaults = run.part.document.styles.element.find('./' + qn('w:docDefaults') + '/' + qn('w:rPrDefault') + '/' + qn('w:rPr'))
    result = bool(value(defaults))
    for style in (run._parent.style, run.style):
        seen = set()
        chain = []
        while style is not None and style.style_id not in seen:
            seen.add(style.style_id)
            chain.append(style)
            style = style.base_style
        for style in reversed(chain):
            if value(style.element.find(qn('w:rPr'))):
                result = not result
    return result


def normalize_title(text):
    text = re.sub(r'\s+', ' ', text.replace('\u00a0', ' ').replace('\u202f', ' ')).strip().casefold()
    return re.sub(r'^(\d+(?:\.\d+)*)\.(?=\s)', r'\1', text)


def has_unit_spacing_issue(text):
    from .typography import normalize_unit_spacing

    equivalent_spaces = str.maketrans({'\u00a0': ' ', '\u202f': ' '})
    return text.translate(equivalent_spaces) != normalize_unit_spacing(text).translate(equivalent_spaces)


APPENDIX_LETTER = r'[А-ЯЁA-Z]'
_APPENDIX_LETTER_TOKEN = APPENDIX_LETTER + r'(?!\w)'
_APPENDIX_ITEM = re.compile(rf'(?P<first>{_APPENDIX_LETTER_TOKEN})(?:\s*[-–—]\s*(?P<last>{_APPENDIX_LETTER_TOKEN}))?')
_APPENDIX_TOKEN = rf'{_APPENDIX_LETTER_TOKEN}(?:\s*[-–—]\s*{_APPENDIX_LETTER_TOKEN})?'
_APPENDIX_REFERENCES = re.compile(
    rf'(?i:\bприложени(?:е|я|ю|и|й|ем|ям|ях|ями)|(?<!\w)прил\.)\s+'
    rf'(?P<labels>{_APPENDIX_TOKEN}(?:\s*(?:,|;|(?i:\bи\b))\s*{_APPENDIX_TOKEN})*)')


def appendix_reference_items(text):
    for match in _APPENDIX_REFERENCES.finditer(text):
        yield from _APPENDIX_ITEM.finditer(text, match.start('labels'), match.end('labels'))


def normalize_appendix_letter(letter):
    from .classifier import LATIN_TO_CYRILLIC_LOOKALIKES
    letter = letter.upper()
    return LATIN_TO_CYRILLIC_LOOKALIKES.get(letter, letter)


def appendix_range_letters(first, last, existing=()):
    from .config import VALID_APPENDIX_LETTERS

    if first.isascii() and last.isascii():
        alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    else:
        first, last = normalize_appendix_letter(first), normalize_appendix_letter(last)
        # Пропускаем исключённые СТО буквы. Если такая буква явно есть в
        # старом документе, учитываем её для сохранения состава отсылки.
        allowed = set(VALID_APPENDIX_LETTERS) | set(existing) | {first, last}
        alphabet = ''.join(letter for letter in _CYRILLIC_ALPHABET if letter in allowed)
    if first not in alphabet or last not in alphabet or alphabet.index(last) < alphabet.index(first):
        raise ValueError(f'неоднозначный диапазон приложений {first}–{last}')
    return [normalize_appendix_letter(letter) for letter in alphabet[alphabet.index(first):alphabet.index(last) + 1]]


def extract_appendix_references(text, existing=()):
    references = []
    for item in appendix_reference_items(text):
        letters = [normalize_appendix_letter(item['first'])]
        if item['last']:
            try:
                letters = appendix_range_letters(item['first'], item['last'], existing)
            except ValueError:
                letters.append(normalize_appendix_letter(item['last']))
        references.extend(letters)
    return references


def extract_formula_references(text):
    number = r'(?:\d+(?:\.\d+)?|[А-ЯA-Z]\.\d+)'
    pattern = rf'\bформул[а-яё]*\s*(\({number}\)(?:\s*(?:,|\bи\b)\s*\({number}\))*)'
    return [number for m in re.finditer(pattern, text, re.IGNORECASE)
            for number in re.findall(r'\(([^)]+)\)', m.group(1))]


def bibliography_issues(text):
    """Пунктуация вне URL; реквизиты различаются для электронного ресурса."""
    from .bibliography_checks import colon_separators, has_access_date
    plain = re.sub(r'(?:https?://|www\.)\S+', '', text)
    plain = plain.replace('\u00a0', ' ').replace('\u202f', ' ')
    issues = []
    if re.search(r'(?<!\s)//|//(?!\s)', plain):
        issues.append('разделитель «//» должен отделяться пробелами с обеих сторон « // » (СТО Приложение Т)')
    if any(plain[start:end] != ' : ' for start, end in colon_separators(plain)):
        issues.append('двоеточие в библиографическом описании должно отделяться пробелами « : » (СТО Приложение Т)')
    electronic = bool(re.search(r'https?://|www\.|режим доступа|\bURL\b', text, re.IGNORECASE))
    if electronic and not has_access_date(text):
        issues.append('для электронного ресурса рекомендуется указать дату обращения в формате ДД.ММ.ГГГГ (СТО Приложение Т)')
    if not electronic and not re.search(r'\b(?:1[5-9]\d{2}|20\d{2}|21\d{2})\b|б\.\s*г\.|без\s+года', text, re.I):
        issues.append('не указан год издания; проверьте библиографическое описание (СТО п. 7.9)')
    return issues
