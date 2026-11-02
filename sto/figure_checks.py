"""Диагностика составных иллюстраций без разрушения групп и текстовых полей."""
import re
from docx.oxml.ns import qn


def check_figure_blocks(items, report, doc=None):
    complex_count = 0
    picture_count = 0
    if doc is not None:
        from .embedded_captions import content_paragraphs
        entries = list(content_paragraphs(doc, items))
    else:
        entries = [(p, zone.value, kind.value) for p, zone, kind, _ in items]
    for index, (paragraph, zone, kind) in enumerate(entries, 1):
        if zone not in ('BODY', 'APPENDIX'):
            continue
        root = paragraph._p
        picture_count += sum(1 for _ in root.iter(qn('pic:pic')))
        reasons = []
        if sum(1 for _ in root.iter(qn('pic:pic'))) > 1:
            reasons.append('несколько изображений в одном абзаце')
        if next(root.iter(qn('w:pict')), None) is not None:
            reasons.append('объект VML')
        if any(node.tag.rsplit('}', 1)[-1] in ('wgp', 'grpSp') for node in root.iter() if isinstance(node.tag, str)):
            reasons.append('сгруппированные объекты')
        for box in root.iter(qn('w:txbxContent')):
            text = ''.join(node.text or '' for node in box.iter(qn('w:t')))
            if re.search(r'Рисунок\s+\d', text, re.I):
                reasons.append('подпись в текстовом поле')
        for anchor in root.iter(qn('wp:anchor')):
            if any(anchor.find(qn('wp:' + name)) is not None for name in ('wrapSquare', 'wrapTight', 'wrapThrough')):
                reasons.append('сложное обтекание')
        if reasons:
            complex_count += 1
            report.add_warning(f'Абзац {index}: сложный блок рисунка ({", ".join(dict.fromkeys(reasons))}); проверьте положение изображения, поясняющих данных и подписи в Word (СТО п. 7.7)')
    report.set_check('Составные иллюстрации', 'needs_review' if complex_count else 'checked',
                     f'Найдено сложных блоков: {complex_count}. Группы и текстовые поля сохраняются; текст внутри растровых изображений не анализируется.')
    report.set_check('Надписи внутри изображений', 'not_checked' if picture_count else 'checked',
                     f'Изображений: {picture_count}. Текст внутри картинки и соответствие чертежей ЕСКД/СПДС проверяются по оригиналу; OCR и перерисовка не выполняются.')
