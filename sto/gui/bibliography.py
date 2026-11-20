"""Редактор списка литературы на основе общих форматов источников."""
from inspect import Parameter, signature
import json
import re

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QHBoxLayout,
    QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPlainTextEdit,
    QPushButton, QScrollArea, QVBoxLayout, QWidget,
)

from ..bib_input import FORMATTERS, format_source, load_source_entries, source_order_warning
from ..bibliography import create_bibliography_docx, export_bibliography_txt, sort_bibliography
from .json_editor import write_json
from .widgets import (
    DOCX_FILTER, JSON_OUTPUT_FILTER, SORT_ORDERS, TEXT_FILTER, choices, heading, hint, save_as,
)

SOURCE_TYPES = (
    ('Готовое описание', 'text'), ('Книга или учебное пособие', 'book'),
    ('Статья из журнала или газеты', 'journal_article'),
    ('Статья из сборника или конференции', 'collection_article'),
    ('Нормативный правовой акт', 'law'), ('Стандарт или регламент', 'standard'),
    ('Электронный ресурс', 'web'), ('Диссертация или автореферат', 'dissertation'),
    ('Патент', 'patent'), ('Иностранный источник', 'foreign'),
)
FIELD_NAMES = {
    'title': 'Название', 'authors': 'Авторы', 'author': 'Автор', 'subtitle': 'Сведения к заглавию',
    'edition': 'Издание', 'city': 'Город', 'publisher': 'Издательство', 'year': 'Год издания',
    'pages': 'Страницы или объём', 'is_electronic': 'Электронное издание', 'ebs_name': 'Название ЭБС',
    'url': 'URL', 'access_date': 'Дата обращения', 'journal': 'Название журнала', 'number': 'Номер',
    'volume': 'Том', 'doi': 'DOI', 'collection': 'Название сборника', 'conf_subtitle': 'Сведения о конференции',
    'doc_type': 'Вид акта', 'approval_date': 'Дата утверждения', 'code': 'Обозначение стандарта',
    'site_name': 'Название сайта', 'specialty_code': 'Код специальности', 'specialty_name': 'Специальность',
    'degree': 'Учёная степень', 'institution': 'Организация', 'is_abstract': 'Автореферат',
    'mpk': 'Индекс МПК', 'country': 'Страна', 'appl_number': 'Номер заявки',
    'appl_date': 'Дата подачи', 'publ_date': 'Дата публикации', 'source_type': 'Вид источника',
}
REQUIRED_BY_TYPE = {'law': 'doc_type', 'dissertation': 'degree', 'foreign': 'source_type'}


def save_source_item(item, source, description):
    item.setText(description)
    item.setData(Qt.ItemDataRole.UserRole, json.dumps(source, ensure_ascii=False))


def source_from_item(item):
    encoded = item.data(Qt.ItemDataRole.UserRole)
    return json.loads(encoded) if encoded is not None else item.text()


class SourceDialog(QDialog):
    def __init__(self, parent, source=None):
        super().__init__(parent)
        self.setWindowTitle('Источник')
        self.resize(610, 540)
        self.source = source
        self.entry = ''
        self.warnings = []
        self.kind = choices(SOURCE_TYPES)
        self.kind.setAccessibleName('Тип источника')
        if isinstance(source, dict):
            self.kind.setCurrentIndex(self.kind.findData(source['type']))
        elif source is None:
            self.kind.setCurrentIndex(self.kind.findData('book'))
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText('Сохранить' if source is not None else 'Добавить')
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText('Отмена')
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 18)
        layout.addWidget(self.kind)
        layout.addWidget(self.scroll, 1)
        layout.addWidget(buttons)
        self.kind.currentIndexChanged.connect(self.rebuild)
        self.rebuild()

    def rebuild(self):
        kind = self.kind.currentData()
        container = QWidget()
        fields = QFormLayout(container)
        fields.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        fields.setLabelAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        fields.setVerticalSpacing(9)
        self.fields = {}
        if kind == 'text':
            self.text = QPlainTextEdit(self.source if isinstance(self.source, str) else '')
            self.text.setPlaceholderText('Введите готовое библиографическое описание')
            self.text.setAccessibleName('Библиографическое описание')
            fields.addRow(self.text)
        else:
            source = self.source if isinstance(self.source, dict) and self.source['type'] == kind else {}
            for name, parameter in signature(FORMATTERS[kind]).parameters.items():
                label = FIELD_NAMES[name]
                required = parameter.default is Parameter.empty or name == REQUIRED_BY_TYPE.get(kind)
                value = source.get(name, '')
                if name == 'source_type':
                    field = choices([('Книга', 'book'), ('Статья', 'article')])
                    field.setCurrentIndex(1 if value == 'article' else 0)
                elif parameter.annotation is bool:
                    field = QCheckBox()
                    field.setChecked(bool(value))
                elif name == 'authors':
                    field = QPlainTextEdit('\n'.join(value))
                    field.setFixedHeight(74)
                    field.setPlaceholderText('Каждый автор с новой строки')
                else:
                    field = QLineEdit(str(value))
                    if name in ('access_date', 'appl_date', 'publ_date', 'approval_date'):
                        field.setPlaceholderText('ДД.ММ.ГГГГ')
                field.setAccessibleName(label)
                fields.addRow(label + (' *' if required else ''), field)
                self.fields[name] = field
        self.scroll.setWidget(container)

    def accept(self):
        kind = self.kind.currentData()
        if kind == 'text':
            source = self.text.toPlainText()
            if source != self.source:
                source = re.sub(r'^\d+[.)]\s*', '', source.strip())
                if source and not source.endswith('.'):
                    source += '.'
        else:
            previous = self.source if isinstance(self.source, dict) and self.source['type'] == kind else {}
            source = {'type': kind}
            for name, field in self.fields.items():
                if isinstance(field, QCheckBox):
                    if field.isChecked() or name in previous:
                        source[name] = field.isChecked()
                elif name == 'source_type':
                    source[name] = field.currentData()
                elif name == 'authors':
                    text = field.toPlainText()
                    if name in previous and text == '\n'.join(previous[name]):
                        source[name] = previous[name]
                    elif text.strip():
                        source[name] = [line.strip() for line in text.splitlines() if line.strip()]
                elif name in previous and field.text() == str(previous[name]):
                    source[name] = previous[name]
                elif field.text().strip():
                    source[name] = field.text().strip()
        warnings = []
        try:
            self.entry = format_source(source, warnings)
        except ValueError as error:
            QMessageBox.warning(self, 'Проверьте описание', str(error))
            return
        self.warnings = warnings
        self.source = source
        super().accept()


class BibliographyPage(QWidget):
    def __init__(self, start_task):
        super().__init__()
        self.start_task = start_task
        self.saved_sources = []
        self.saved_order = SORT_ORDERS[0][1]
        page = QVBoxLayout(self)
        page.setContentsMargins(0, 0, 0, 0)
        page.setSpacing(12)
        page.addWidget(heading('Библиография'))
        import_row = QHBoxLayout()
        for title, action in (('Добавить источник…', self.add), ('Импорт JSON / TXT…', self.import_file)):
            button = QPushButton(title)
            button.clicked.connect(action)
            import_row.addWidget(button)
        import_row.addStretch()
        page.addLayout(import_row)

        self.sources = QListWidget()
        self.sources.setWordWrap(True)
        self.sources.setAccessibleName('Список источников')
        self.sources.setMinimumHeight(160)
        self.sources.itemDoubleClicked.connect(self.edit)
        page.addWidget(self.sources, 1)
        self.empty = hint('Добавьте источник вручную или загрузите список из файла.')
        page.addWidget(self.empty)
        self.messages = hint('')
        self.messages.hide()
        page.addWidget(self.messages)

        edit_row = QHBoxLayout()
        self.edit_button = QPushButton('Изменить…')
        self.remove_button = QPushButton('Удалить')
        self.up_button = QPushButton('Выше')
        self.down_button = QPushButton('Ниже')
        for button, action in (
            (self.edit_button, self.edit), (self.remove_button, self.remove),
            (self.up_button, lambda: self.move(-1)), (self.down_button, lambda: self.move(1)),
        ):
            edit_row.addWidget(button)
            button.clicked.connect(action)
        edit_row.addStretch()
        page.addLayout(edit_row)

        sorting = QFormLayout()
        self.order = choices(SORT_ORDERS)
        self.order.setAccessibleName('Порядок экспорта')
        self.preview_button = QPushButton('Предпросмотр…')
        self.preview_button.clicked.connect(self.preview)
        sort_controls = QHBoxLayout()
        sort_controls.addWidget(self.order, 1)
        sort_controls.addWidget(self.preview_button)
        sorting.addRow('Порядок DOCX / TXT', sort_controls)
        page.addLayout(sorting)
        outputs = QHBoxLayout()
        self.docx_button = QPushButton('Сохранить DOCX…')
        self.docx_button.setObjectName('primary')
        self.txt_button = QPushButton('Сохранить TXT…')
        self.json_button = QPushButton('Сохранить JSON…')
        self.json_button.setToolTip('Сохранить исходные поля и текущий порядок списка')
        self.docx_button.clicked.connect(lambda: self.export('.docx'))
        self.txt_button.clicked.connect(lambda: self.export('.txt'))
        self.json_button.clicked.connect(lambda: self.export('.json'))
        for button in (self.docx_button, self.txt_button, self.json_button):
            outputs.addWidget(button)
        outputs.addStretch()
        page.addLayout(outputs)
        self.sources.currentRowChanged.connect(self.sync)
        self.sync()

    def sync(self):
        count, row = self.sources.count(), self.sources.currentRow()
        self.empty.setVisible(count == 0)
        self.edit_button.setEnabled(row >= 0)
        self.remove_button.setEnabled(row >= 0)
        self.up_button.setEnabled(row > 0)
        self.down_button.setEnabled(0 <= row < count - 1)
        for button in (self.docx_button, self.txt_button, self.json_button, self.preview_button):
            button.setEnabled(count > 0)

    def show_warnings(self, warnings):
        self.messages.setVisible(bool(warnings))
        if warnings:
            self.messages.setText('\n'.join(warnings[:3]) + (f'\nЕщё замечаний: {len(warnings) - 3}' if len(warnings) > 3 else ''))
            self.messages.setToolTip('\n'.join(warnings))

    def add(self):
        dialog = SourceDialog(self)
        if dialog.exec():
            item = QListWidgetItem()
            save_source_item(item, dialog.source, dialog.entry)
            self.sources.addItem(item)
            self.sources.setCurrentItem(item)
            self.show_warnings(dialog.warnings)

    def edit(self):
        item = self.sources.currentItem()
        if item is None:
            return
        dialog = SourceDialog(self, source_from_item(item))
        if dialog.exec():
            save_source_item(item, dialog.source, dialog.entry)
            self.show_warnings(dialog.warnings)

    def import_file(self):
        path, _ = QFileDialog.getOpenFileName(self, 'Загрузить список источников', '',
                                              'Источники (*.json *.json.example *.txt)')
        if not path:
            return
        warnings = []
        try:
            entries = load_source_entries(path, warnings)
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, 'Импорт библиографии', str(error))
            return
        index = self.sources.count()
        for source, description in entries:
            item = QListWidgetItem()
            save_source_item(item, source, description)
            self.sources.addItem(item)
        self.sources.setCurrentRow(index)
        self.show_warnings(warnings)

    def remove(self):
        row = self.sources.currentRow()
        if row >= 0:
            self.sources.takeItem(row)
            self.show_warnings([])
            self.sync()

    def move(self, offset):
        row = self.sources.currentRow()
        if row >= 0 and 0 <= row + offset < self.sources.count():
            item = self.sources.takeItem(row)
            self.sources.insertItem(row + offset, item)
            self.sources.setCurrentItem(item)

    def entries(self):
        return [self.sources.item(index).text() for index in range(self.sources.count())]

    def source_values(self):
        return [source_from_item(self.sources.item(index)) for index in range(self.sources.count())]

    def has_unsaved_entries(self):
        return self.sources.count() > 0 and (
            self.source_values() != self.saved_sources or self.order.currentData() != self.saved_order)

    def preview(self):
        entries = sort_bibliography(self.entries(), self.order.currentData())
        dialog = QDialog(self)
        dialog.setWindowTitle('Предпросмотр списка литературы')
        dialog.resize(680, 480)
        view = QPlainTextEdit('\n\n'.join(f'{index} {text}' for index, text in enumerate(entries, 1)))
        view.setReadOnly(True)
        layout = QVBoxLayout(dialog)
        layout.addWidget(view)
        dialog.exec()

    def export(self, suffix, after_save=None):
        formats = {
            '.json': (JSON_OUTPUT_FILTER, 'bib_input.json'), '.docx': (DOCX_FILTER, 'список_литературы.docx'),
            '.txt': (TEXT_FILTER, 'список_литературы.txt'),
        }
        file_filter, suggested = formats[suffix]
        path = save_as(self, 'Сохранить список литературы', suggested, file_filter, suffix)
        if not path:
            return
        order, entries = self.order.currentData(), self.entries()
        sources = self.source_values()

        def create(log):
            if suffix == '.json':
                write_json(path, sources)
                output = path
            else:
                warning = source_order_warning(entries, order)
                if warning:
                    log(warning)
                writer = create_bibliography_docx if suffix == '.docx' else export_bibliography_txt
                output = writer(entries, path, sort_mode=order)
            log(f'Сохранено источников: {len(entries)}')
            log(f'Файл: {output}')
            return {'output': output}

        def saved():
            self.saved_sources = sources
            self.saved_order = order
            if after_save is not None:
                after_save()

        self.start_task('Экспорт библиографии', create, on_success=saved)
