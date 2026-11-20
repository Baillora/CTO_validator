"""Сохранение JSON и формы реквизитов для двух типов бланков."""
import json
from pathlib import Path

from PySide6.QtCore import QDir, QIODevice, QSaveFile, Qt
from PySide6.QtWidgets import (
    QDialog, QFileDialog, QFormLayout, QHBoxLayout, QLineEdit, QPushButton,
    QScrollArea, QTabWidget, QVBoxLayout, QWidget,
)

from ..project_layout import load_project_info, validate_project_info
from ..title_info import load_title_info, validate_title_info
from .widgets import JSON_FILTER, JSON_OUTPUT_FILTER, hint, save_as

TITLE_FIELDS = (
    ('Работа и обучение', (
        ('topic', 'Тема работы'), ('discipline', 'Дисциплина'), ('work_number', 'Номер работы'),
        ('unit', 'Институт / факультет / подразделение'), ('department', 'Кафедра / цикловая комиссия'),
        ('direction', 'Направление подготовки'), ('profile', 'Профиль'),
        ('specialty', 'Специальность'), ('specialization', 'Специализация'), ('program', 'Программа'),
        ('city', 'Город'), ('year', 'Год'),
    )),
    ('Участники', (
        ('student.name', 'ФИО обучающегося'), ('student.group', 'Номер группы'),
        ('student.record_book', 'Номер зачётной книжки'), ('teacher.name', 'Преподаватель'),
        ('supervisor.name', 'Руководитель'), ('reviewer.name', 'Рецензент'),
        ('reviewer2.name', 'Второй рецензент'), ('norm_controller.name', 'Нормоконтролёр'),
        ('department_head.name', 'Заведующий кафедрой / председатель комиссии'),
        ('program_head.name', 'Руководитель программы'),
        ('economic_consultant.name', 'Консультант по экономической части'),
        ('consultant1.name', 'Первый консультант'), ('consultant1.section', 'Раздел первого консультанта'),
        ('consultant2.name', 'Второй консультант'), ('consultant2.section', 'Раздел второго консультанта'),
    )),
    ('Практика', (
        ('practice.kind', 'Вид практики'), ('practice.type', 'Тип практики'),
        ('practice.start', 'Начало практики'), ('practice.end', 'Окончание практики'),
        ('practice.grade', 'Оценка'),
    )),
)
PROJECT_FIELDS = (
    ('Обозначение и подписи', (
        ('designation', 'Обозначение документа'), ('title', 'Наименование проекта'),
        ('author', 'Автор'), ('supervisor', 'Руководитель'), ('norm_control', 'Нормоконтролёр'),
        ('group', 'Группа'),
    )),
    ('Реквизиты СПДС', (
        ('stage', 'Стадия проекта'), ('organization', 'Организация'),
    )),
)


def write_json(path, value):
    """Записывает UTF-8 и заменяет файл после завершения записи."""
    payload = (json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False) + '\n').encode('utf-8')
    file = QSaveFile(str(path))
    if not file.open(QIODevice.OpenModeFlag.WriteOnly):
        raise OSError(file.errorString())
    if file.write(payload) != len(payload):
        file.cancelWriting()
        raise OSError(file.errorString())
    if not file.commit():
        raise OSError(file.errorString())


class JsonDialog(QDialog):
    def __init__(self, parent, title, suggested):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(680, 610)
        self.suggested = suggested
        self.loaded_path = ''
        self.saved_path = ''
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 18)
        layout.setSpacing(12)
        self.content = QVBoxLayout()
        layout.addLayout(self.content, 1)
        self.message = hint('')
        self.message.setTextFormat(Qt.TextFormat.PlainText)
        self.message.hide()
        layout.addWidget(self.message)

        actions = QHBoxLayout()
        load = QPushButton('Открыть JSON…')
        load.clicked.connect(self.pick_file)
        actions.addWidget(load)
        actions.addStretch()
        save = QPushButton('Сохранить и выбрать…')
        save.setObjectName('primary')
        save.clicked.connect(self.save)
        actions.addWidget(save)
        cancel = QPushButton('Отмена')
        cancel.clicked.connect(self.reject)
        actions.addWidget(cancel)
        layout.addLayout(actions)

    def show_message(self, message):
        self.message.setText(message)
        self.message.setVisible(bool(message))

    def pick_file(self):
        path, _ = QFileDialog.getOpenFileName(self, 'Открыть JSON', self.loaded_path or self.suggested, JSON_FILTER)
        if path:
            self.load_file(path)

    def load_file(self, path):
        if not path:
            return
        try:
            self.populate(self.read_data(path))
        except (OSError, ValueError) as error:
            self.show_message(f'Не удалось загрузить «{Path(path).name}». {error}')
        else:
            self.loaded_path = path
            self.show_message(f'Открыт файл «{Path(path).name}»')

    def save(self):
        try:
            data = self.collect()
        except ValueError as error:
            self.show_message(str(error))
            return
        target = self.loaded_path or self.suggested
        if target.lower().endswith('.json.example'):
            target = target[:-len('.example')]
        path = save_as(self, 'Сохранить JSON', target, JSON_OUTPUT_FILTER, '.json')
        if not path:
            return
        try:
            write_json(path, data)
        except (OSError, ValueError) as error:
            self.show_message(f'Не удалось сохранить «{path}». {error}')
            return
        self.saved_path = path
        self.accept()


class RecordEditor(JsonDialog):
    def __init__(self, parent, title, suggested, field_groups, read_data, validate, note=''):
        super().__init__(parent, title, suggested)
        self.read_data = read_data
        self.validate = validate
        if note:
            self.content.addWidget(hint(note))
        tabs = QTabWidget()
        self.fields = {}
        for group, fields in field_groups:
            container = QWidget()
            form = QFormLayout(container)
            form.setContentsMargins(14, 14, 14, 14)
            form.setVerticalSpacing(8)
            form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
            form.setRowWrapPolicy(QFormLayout.RowWrapPolicy.WrapLongRows)
            for key, label in fields:
                editor = QLineEdit()
                editor.setAccessibleName(label)
                if key in ('practice.start', 'practice.end'):
                    editor.setPlaceholderText('ГГГГ-ММ-ДД')
                elif key == 'year':
                    editor.setPlaceholderText('ГГГГ')
                form.addRow(label, editor)
                self.fields[key] = editor
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setWidget(container)
            tabs.addTab(scroll, group)
        self.content.addWidget(tabs, 1)

    def populate(self, data):
        for key, editor in self.fields.items():
            group, _, name = key.partition('.')
            value = data.get(group, {}).get(name, '') if name else data.get(group, '')
            editor.setText(value)

    def collect(self):
        values = {}
        for key, editor in self.fields.items():
            value = editor.text()
            if not value.strip():
                continue
            group, _, name = key.partition('.')
            if name:
                values.setdefault(group, {})[name] = value
            else:
                values[group] = value
        return self.validate(values)


def edit_json_field(field, editor):
    editor.load_file(field.path())
    if editor.exec():
        field.editor.setText(QDir.toNativeSeparators(editor.saved_path))


def edit_title_info(field):
    edit_json_field(field, RecordEditor(
        field, 'Реквизиты титула', 'title_info.json', TITLE_FIELDS, load_title_info, validate_title_info,
        'Заполните реквизиты, предусмотренные выбранным бланком.',
    ))


def edit_project_info(field):
    edit_json_field(field, RecordEditor(
        field, 'Реквизиты основной надписи', 'project_info.json', PROJECT_FIELDS,
        load_project_info, validate_project_info,
    ))
