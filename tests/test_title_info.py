"""Заполнение титульных бланков из JSON без потери оформления и реквизитов."""
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from sto.templates_generator import TITLE_DEFINITIONS, build_title_page_doc
from sto.title_data import transfer_lab_title_details
from sto.title_info import PREFIX, fill_title_info, load_title_info, validate_title_info


def field(doc, key):
    node = next(node for node in doc._element.xpath('.//w:p')
                if node.xpath('./w:bookmarkStart[@w:name="' + PREFIX + key + '"]'))
    from docx.text.paragraph import Paragraph
    return Paragraph(node, doc._body)


def text(doc):
    return '\n'.join(doc._element.xpath('.//w:t/text()'))


class TitleInfoTests(unittest.TestCase):
    def test_json_bom_leading_zero_identifiers_and_validation(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'title.json'
            path.write_text(json.dumps({'year': 2027, 'work_number': 6,
                                        'student': {'name': ' Иванов И.И. ', 'record_book': '00123'}}),
                            encoding='utf-8-sig')
            self.assertEqual(load_title_info(path), {'year': '2027', 'work_number': '6',
                             'student': {'name': 'Иванов И.И.', 'record_book': '00123'}})
            for raw in ('{"student":{"name":"A","name":"B"}}', '{', '[]',
                        '{"departmentt":"Кафедра"}', '{"student":{"record_book":123}}'):
                with self.subTest(raw=raw):
                    path.write_text(raw, encoding='utf-8')
                    with self.assertRaises(ValueError):
                        load_title_info(path)

    def test_invalid_values_are_rejected_before_filling(self):
        for data in ({'year': True}, {'year': 42}, {'student': 'Иванов'},
                     {'teacher': {'name': ['Иванов']}}, {'topic': 'a\nb'},
                     {'topic': 'a\tb'}, {'student': {'group': 1}},
                     {'practice': {'start': '2026-02-30'}},
                     {'practice': {'start': '20260101'}},
                     {'practice': {'start': '2026-09-10', 'end': '2026-08-10'}},
                     {'work_number': '6\nВВЕДЕНИЕ'}):
            with self.subTest(data=data), self.assertRaises(ValueError):
                validate_title_info(data)

    def test_all_families_fill_by_semantic_fields_and_keep_header_city_frame(self):
        values = {'unit': 'Институт информатики', 'department': 'Кафедра ИТ',
                  'topic': 'Разработка системы', 'city': 'Нижний Новгород', 'year': 2027,
                  'student': {'name': 'Иванов И.И.'}, 'supervisor': {'name': 'Петров П.П.'},
                  'teacher': {'name': 'Сидоров С.С.'}}
        for kind, definition in TITLE_DEFINITIONS.items():
            with self.subTest(kind=kind), TemporaryDirectory() as folder:
                doc = build_title_page_doc(kind, definition)
                headers = [p._p.xml for p in doc.paragraphs[:3]]
                city_frame = dict(field(doc, 'city_year')._p.xpath('./w:pPr/w:framePr')[0].attrib)
                used = fill_title_info(doc, values, kind)
                self.assertIn('student.name', used)
                self.assertIn('department', used)
                self.assertIn('Иванов', text(doc))
                self.assertIn('Кафедра ИТ', text(doc))
                self.assertEqual(field(doc, 'city_year').text, 'Нижний Новгород 2027')
                self.assertEqual(field(doc, 'city_year')._p.xpath('./w:pPr/w:framePr')[0].attrib, city_frame)
                self.assertEqual([p._p.xml for p in doc.paragraphs[:3]], headers)
                ids = doc._element.xpath('.//w:bookmarkStart/@w:id')
                names = doc._element.xpath('.//w:bookmarkStart/@w:name')
                self.assertEqual(len(ids), len(set(ids)))
                self.assertEqual(len(names), len(set(names)))
                self.assertTrue(all(len(name) <= 40 for name in names))
                path = Path(folder) / 'filled.docx'
                doc.save(path)
                loaded = Document(path)
                self.assertEqual(field(loaded, 'city_year').text, 'Нижний Новгород 2027')
                if definition['layout'] != 'practice':
                    self.assertEqual(field(loaded, 'topic').text, 'РАЗРАБОТКА СИСТЕМЫ' if definition['layout'] == 'vkr' else values['topic'])

    def test_lab_values_override_transferred_names_without_duplicate_discipline_or_number(self):
        original = Document()
        for line in ('Работу выполнил: Старый И.И.', 'Работу проверил: Старый П.П.',
                     'Лабораторная работа № 2', 'по дисциплине Старая', 'Красноярск 2024'):
            original.add_paragraph(line)
        template = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
        transfer_lab_title_details(original, template, None)
        title_spacing = field(template, 'work_title').paragraph_format.space_before
        values = {'student': {'name': 'Новый И.И.', 'group': 'КБ24-01', 'record_book': '00123'},
                  'teacher': {'name': 'Новый П.П.'}, 'work_number': 6,
                  'discipline': 'Информатика', 'topic': '<Разработка> & тест'}
        for _ in range(2):
            used = fill_title_info(template, values, 'lab')
            content = text(template)
            self.assertIn('student.record_book', used)
            self.assertEqual(content.count('по дисциплине Информатика'), 1)
            self.assertEqual(content.count('№ 6'), 1)
            self.assertNotIn('Старый', content)
            self.assertNotIn('Старая', content)
            self.assertIn('Обучающийся КБ24-01, 00123', content)
            self.assertIn('<Разработка> & тест', content)
            self.assertFalse(template._element.xpath('.//w:bookmarkStart[starts-with(@w:name,"sto_title_topic_extra_")]'))
            self.assertEqual(field(template, 'work_title').paragraph_format.space_before, title_spacing)
            self.assertEqual(field(template, 'student_name').runs[0].font.size.pt, 14)
            self.assertEqual(field(template, 'city_year').text, 'Красноярск 2024')

    def test_missing_or_empty_values_preserve_other_people_signature_lines_and_hints(self):
        doc = build_title_page_doc('bachelor', TITLE_DEFINITIONS['bachelor'])
        name = field(doc, 'reviewer_name')._p.xml
        signature = doc.tables[0].rows[0].cells[1]._tc.xml
        fill_title_info(doc, {'student': {'name': 'Иванов И.И.'}, 'reviewer': {'name': ''},
                              'unit': ' ', 'topic': ''}, 'bachelor')
        self.assertEqual(field(doc, 'reviewer_name')._p.xml, name)
        self.assertEqual(doc.tables[0].rows[0].cells[1]._tc.xml, signature)
        self.assertIn('инициалы и фамилия', text(doc))
        self.assertEqual(field(doc, 'unit').text, 'Институт (факультет) \t')
        self.assertEqual(field(doc, 'topic').text, '\t')

    def test_vkr_topic_is_uppercase_bold_and_each_role_fills_its_own_row(self):
        doc = build_title_page_doc('bachelor', TITLE_DEFINITIONS['bachelor'])
        values = {'topic': 'Исследование системы', 'supervisor': {'name': 'Руков Р.Р.'},
                  'reviewer': {'name': 'Реценз Р.Р.'}, 'norm_controller': {'name': 'Норм Н.Н.'},
                  'department_head': {'name': 'Завед З.З.'},
                  'consultant1': {'name': 'Первый П.П.', 'section': 'Безопасность'},
                  'consultant2': {'name': 'Второй В.В.', 'section': 'Экономика'}}
        fill_title_info(doc, values, 'bachelor')
        self.assertEqual(field(doc, 'topic').text, 'ИССЛЕДОВАНИЕ СИСТЕМЫ')
        self.assertTrue(all(run.bold for run in field(doc, 'topic').runs))
        self.assertEqual(field(doc, 'topic').alignment, WD_ALIGN_PARAGRAPH.CENTER)
        for role, person in values.items():
            if isinstance(person, dict):
                self.assertEqual(field(doc, role + '_name').text, person['name'])
        self.assertEqual(field(doc, 'consultant1_section').text, 'Консультанты*: а) Безопасность')

    def test_practice_contains_department_and_fills_identity_and_actual_dates(self):
        for kind in ('practice', 'report'):
            with self.subTest(kind=kind):
                doc = build_title_page_doc(kind, TITLE_DEFINITIONS[kind])
                used = fill_title_info(doc, {'department': 'Кафедра ИТ',
                    'student': {'name': 'Иванов Иван Иванович', 'group': 'КБ24-01'},
                    'specialty': 'Информационная безопасность', 'year': 2027,
                    'practice': {'kind': 'Учебная', 'type': 'Ознакомительная',
                                 'start': '2026-09-01', 'end': '2026-10-01', 'grade': 'Отлично'}}, kind)
                self.assertIn('department', used)
                self.assertEqual(field(doc, 'student_surname').text, 'Иванов')
                self.assertEqual(field(doc, 'student_given_names').text, 'Иван Иванович')
                self.assertEqual(field(doc, 'practice_dates').text, 'с 01.09.2026 по 01.10.2026')
                self.assertIn('кафедра/ цикловая комиссия', text(doc))
                self.assertEqual(field(doc, 'city_year').text, 'Красноярск 2027')

    def test_program_head_and_economic_consultant_are_distinct_from_supervisor(self):
        for kind, role in (('nir', 'program_head'), ('spo_work', 'economic_consultant')):
            with self.subTest(kind=kind):
                doc = build_title_page_doc(kind, TITLE_DEFINITIONS[kind])
                fill_title_info(doc, {role: {'name': 'Особый О.О.'}, 'supervisor': {'name': 'Руков Р.Р.'}}, kind)
                self.assertEqual(field(doc, role + '_name').text, 'Особый О.О.')
                self.assertEqual(field(doc, 'supervisor_name').text, 'Руков Р.Р.')

    def test_adding_discipline_after_topic_does_not_reuse_removed_bookmark_ids(self):
        doc = build_title_page_doc('lab', TITLE_DEFINITIONS['lab'])
        fill_title_info(doc, {'topic': 'Тема'}, 'lab')
        fill_title_info(doc, {'discipline': 'Информатика'}, 'lab')
        ids = doc._element.xpath('.//w:bookmarkStart/@w:id')
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(sorted(ids), sorted(doc._element.xpath('.//w:bookmarkEnd/@w:id')))


if __name__ == '__main__':
    unittest.main()
