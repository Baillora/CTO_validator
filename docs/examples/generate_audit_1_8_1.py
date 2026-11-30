"""Создаёт синтетические DOCX из отчёта о сверке СТО-валидатора 1.8.1."""
import argparse
from base64 import b64decode
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm


PICTURE = b64decode(
    'iVBORw0KGgoAAAANSUhEUgAAABgAAAAMCAIAAAD3UuoiAAAAF0lEQVR4nGPQ9W6iCmIYNWjUoFGD8CEA82wZUEmarHgAAAAASUVORK5CYII='
)


def body():
    doc = Document()
    doc.add_paragraph('ВВЕДЕНИЕ')
    return doc


def sequence(paragraph, instruction, cached):
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), f' {instruction} ')
    run = paragraph.add_run(cached)
    field.append(run._r)
    paragraph._p.append(field)


def examples():
    doc = body()
    doc.add_paragraph('Данные приведены в таблице 1.')
    doc.add_paragraph('Таблица 1 – Результаты измерений')
    table = doc.add_table(rows=2, cols=1)
    for index, value in enumerate(('Результат измерения', '24,5')):
        paragraph = table.cell(index, 0).paragraphs[0]
        revision = OxmlElement('w:ins')
        revision.set(qn('w:id'), str(index + 1))
        revision.set(qn('w:author'), 'Автор')
        revision.set(qn('w:date'), '2026-11-01T10:00:00Z')
        revision.append(paragraph.add_run(value)._r)
        paragraph._p.append(revision)
    yield '01-table-revisions', doc

    doc = body()
    doc.add_paragraph('Результаты приведены на рисунке 1.')
    doc.add_picture(BytesIO(PICTURE), width=Mm(30))
    caption = doc.add_paragraph('Рисунок ')
    sequence(caption, 'SEQ Рисунок', '1')
    caption.add_run(' – Концентрация CO')
    caption.add_run('2').font.subscript = True
    caption.add_run(' при ')
    equation, run, text = (OxmlElement(tag) for tag in ('m:oMath', 'm:r', 'm:t'))
    text.text = 'T = 300 K'
    run.append(text)
    equation.append(run)
    caption._p.append(equation)
    caption.add_run(', опыт ')
    sequence(caption, r'SEQ Опыт \r 7', '7')
    yield '02-caption', doc

    doc = body()
    doc.add_paragraph('Вычислим значение арктангенса для аргумента 2.')
    doc.add_paragraph('y = arctan (2)')
    doc.add_paragraph('Проверим синус.')
    doc.add_paragraph('z = sin (2)')
    yield '03-formula', doc

    doc = body()
    doc.add_paragraph('Таблица 1 – Показатели')
    table = doc.add_table(rows=2, cols=2)
    for row, values in zip(table.rows, [('pH раствора', 'температура'), ('7', '20')]):
        for cell, value in zip(row.cells, values):
            cell.text = value
    yield '04-table-symbol', doc

    doc = body()
    paragraph = doc.add_paragraph('Проверка первого уровня;', style='List Bullet')
    paragraph.paragraph_format.left_indent = Mm(8)
    paragraph.paragraph_format.first_line_indent = Mm(-3)
    doc.add_paragraph('– Второй элемент.', style='List Bullet')
    yield '05-word-list', doc

    doc = body()
    doc.add_paragraph('Группа приводит значения по результатам измерений.')
    doc.add_page_break()
    doc.add_paragraph('Таблица 1 – Измерения')
    table = doc.add_table(rows=2, cols=1)
    table.cell(0, 0).text = 'Температура'
    table.cell(1, 0).text = '20'
    doc.sections[0].page_width = Mm(297)
    doc.sections[0].page_height = Mm(420)
    yield '06-page-a3', doc

    doc = body()
    doc.add_paragraph('График представлен на рисунке 1. Сравнение показано на рисунке 99 и в таблице 88.')
    doc.add_paragraph('Данные приведены в таблице 1.')
    doc.add_picture(BytesIO(PICTURE), width=Mm(30))
    doc.add_paragraph('Рисунок 1 – График')
    doc.add_paragraph('Таблица 1 – Значения')
    table = doc.add_table(rows=2, cols=1)
    table.cell(0, 0).text = 'Значение'
    table.cell(1, 0).text = '10'
    yield '07-cross-references', doc

    doc = body()
    doc.add_paragraph('Сравнение приведено в приложениях Е–Ж.')
    for letter in 'АБВГДЖЕ':
        doc.add_paragraph(f'ПРИЛОЖЕНИЕ {letter} (справочное) – Измерения')
        doc.add_paragraph('Материалы испытания.')
    yield '08-appendix-range', doc

    doc = body()
    doc.add_paragraph('По данным авторов [1–2] коэффициенты различаются.')
    doc.add_paragraph('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
    doc.add_paragraph('1. Яковлев, А. А. Введение в физику. – Москва : Наука, 2015. – 100 с.')
    doc.add_paragraph('2. Антонов, Б. Б. Анализ данных. – Москва : Наука, 2014. – 120 с.')
    yield '09-citations', doc

    doc = Document()
    doc.add_paragraph('Лабораторная работа № 11')
    doc.add_paragraph('Красноярск 2026')
    doc.add_page_break()
    doc.add_paragraph('ВВЕДЕНИЕ')
    doc.add_paragraph('Цель работы — сравнить результаты измерений.')
    doc.add_paragraph('1 Основная часть')
    doc.add_paragraph('Результаты измерений совпали.')
    yield '10-lab-profile', doc

    doc = body()
    doc.add_paragraph('Я проверил температуру образца и записал результат.')
    yield '11-pronoun', doc


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path, help='Папка для входных DOCX')
    folder = parser.parse_args().folder
    folder.mkdir(parents=True, exist_ok=True)
    documents = {folder / (name + '.docx'): doc for name, doc in examples()}
    for path in documents:
        if path.exists():
            parser.error(f'Файл уже существует: {path}')
    for path, doc in documents.items():
        with path.open('xb') as stream:
            doc.save(stream)
