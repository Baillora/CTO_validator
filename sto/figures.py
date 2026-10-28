"""Управляемое преобразование отдельных иллюстраций с подписями в inline."""
import copy

from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def normalize_floating_figures(items, enabled, report):
    for index, (p, zone, kind, _) in enumerate(items):
        anchors = p._p.xpath('.//wp:anchor')
        if not anchors or zone.value not in ('BODY', 'APPENDIX'):
            continue
        following = next((pt.value for _, _, pt, _ in items[index + 1:] if pt.value != 'EMPTY'), None)
        recognized = kind.value == 'DRAWING_WITH_CAPTION' or (not p.text.strip() and following == 'FIGURE_CAPTION')
        if not enabled:
            report.add_warning(f'Абзац {index + 1}: плавающий рисунок; проверьте положение или используйте --inline-figures')
            continue
        if not recognized or len(anchors) != 1 or len(p._p.xpath('.//w:drawing')) != 1:
            report.add_warning(f'Абзац {index + 1}: составная композиция/рисунок без отдельной подписи сохранены без преобразования')
            continue
        anchor = anchors[0]
        if not anchor.xpath('.//pic:pic') or any(anchor.find(qn(name)) is None for name in ('wp:extent', 'wp:docPr', 'a:graphic')):
            report.add_warning(f'Абзац {index + 1}: схема или неподдерживаемая разметка anchor сохранена')
            continue
        inline = OxmlElement('wp:inline')
        for name in ('distT', 'distB', 'distL', 'distR'):
            inline.set(name, anchor.get(name, '0'))
        for name in ('wp:extent', 'wp:effectExtent', 'wp:docPr', 'wp:cNvGraphicFramePr', 'a:graphic'):
            node = anchor.find(qn(name))
            if node is not None:
                inline.append(copy.deepcopy(node))
        anchor.getparent().replace(anchor, inline)
        report.add_auto_fixed(f'Абзац {index + 1}: отдельный рисунок с подписью преобразован из anchor в inline')
