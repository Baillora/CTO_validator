"""Формы форматирования и создания отдельных титульных листов."""
import sys
from pathlib import Path

from PySide6.QtWidgets import (
    QButtonGroup, QCheckBox, QFormLayout, QFrame, QHBoxLayout, QMessageBox,
    QPushButton, QTabWidget, QVBoxLayout, QWidget,
)

from ..config import WORK_TYPE_CODES, WORK_TYPES
from ..templates_generator import TITLE_DEFINITIONS, build_title_page_doc
from ..title_info import fill_title_info, load_title_info
from .figure_editor import FigureLayoutEditor
from .json_editor import edit_json_field, edit_project_info, edit_title_info
from .widgets import (
    DOCX_FILTER, JSON_FILTER, JSON_OUTPUT_FILTER, SORT_ORDERS, TEXT_FILTER,
    PathField, choices, heading, hint, save_as,
)

SHORT_NAMES = {
    'master': 'Магистерская диссертация', 'specialist': 'ВКР специалитета',
    'spo': 'ВКР СПО', 'spo_project': 'Дипломный проект СПО', 'spo_work': 'Дипломная работа СПО',
    'nkr': 'Научный доклад аспиранта', 'practice': 'Дневник практики', 'report': 'Отчёт о практике',
    'lab': 'Лабораторная работа', 'prac': 'Практическая работа',
}


def work_choices(codes):
    return [(f'{SHORT_NAMES.get(code) or WORK_TYPES[code]["name"]} ({code})', code) for code in codes]


def form():
    layout = QFormLayout()
    layout.setVerticalSpacing(11)
    layout.setHorizontalSpacing(12)
    layout.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
    return layout


class DocumentPage(QWidget):
    def __init__(self, dispatch):
        super().__init__()
        self.dispatch = dispatch
        self.setAcceptDrops(True)
        page = QVBoxLayout(self)
        page.setContentsMargins(0, 0, 0, 0)
        page.setSpacing(14)
        page.addWidget(heading('Оформление DOCX'))

        card = QFrame()
        card.setObjectName('surface')
        fields = QVBoxLayout(card)
        fields.setContentsMargins(17, 16, 17, 17)
        fields.setSpacing(14)
        modes = QHBoxLayout()
        group = QButtonGroup(self)
        self.file_mode = QPushButton('Один документ')
        self.folder_mode = QPushButton('Папка')
        for button in (self.file_mode, self.folder_mode):
            button.setObjectName('mode')
            button.setCheckable(True)
            group.addButton(button)
            modes.addWidget(button)
        modes.addStretch()
        self.file_mode.setChecked(True)
        self.folder_mode.toggled.connect(self.sync)
        fields.addLayout(modes)

        self.source = PathField('Исходный DOCX', 'Выберите или перетащите DOCX')
        self.output = PathField('Готовый документ', 'Рядом с исходником', mode='save')
        self.report = PathField('Отчёт нормоконтроля', 'Рядом с готовым документом',
                                mode='save', file_filter=TEXT_FILTER, suffix='.txt')
        self.work_type = choices([('Общее оформление', '')] + work_choices(WORK_TYPE_CODES))
        self.common = form()
        self.common.addRow('Исходник', self.source)
        self.common.addRow('Результат', self.output)
        self.common.addRow('Отчёт', self.report)
        self.common.addRow('Тип работы', self.work_type)
        fields.addLayout(self.common)
        page.addWidget(card)

        row = QHBoxLayout()
        self.run_button = QPushButton('Оформить документ')
        self.run_button.setObjectName('primary')
        self.run_button.clicked.connect(self.run)
        row.addWidget(self.run_button)
        row.addStretch()
        page.addLayout(row)

        options = QTabWidget()
        self.title_template = choices([('Сохранить исходный титул', '')] + work_choices(WORK_TYPE_CODES))
        self.title_info = PathField('Реквизиты титула', 'Выберите JSON', file_filter=JSON_FILTER)
        self.title_info.add_action('Заполнить…', lambda: edit_title_info(self.title_info))
        self.project_info = PathField('Реквизиты основной надписи', 'Выберите JSON', file_filter=JSON_FILTER)
        self.project_info.add_action('Заполнить…', lambda: edit_project_info(self.project_info))
        self.project_standard = choices([('ЕСКД', 'eskd'), ('СПДС', 'spds')])
        self.project_frame = choices([('Стандартная', 'standard'), ('Из образца', 'uploaded')])
        title = QWidget()
        title_layout = form()
        title.setLayout(title_layout)
        title_layout.setContentsMargins(14, 15, 14, 15)
        title_layout.addRow('Шаблон титула', self.title_template)
        title_layout.addRow('Реквизиты титула', self.title_info)
        title_layout.addRow('Стандарт КП / ДП', self.project_standard)
        title_layout.addRow('Рамка КП / ДП', self.project_frame)
        title_layout.addRow('Основная надпись', self.project_info)
        options.addTab(title, 'Титул и проект')

        layout_options = QWidget()
        layout = QVBoxLayout(layout_options)
        layout.setContentsMargins(14, 13, 14, 13)
        self.update_word = QCheckBox('Word: обновить поля и проверить вёрстку')
        self.update_word.setChecked(sys.platform == 'win32')
        self.update_word.setEnabled(sys.platform == 'win32')
        if not self.update_word.isEnabled():
            self.update_word.setToolTip('Доступно на Windows с настольным Microsoft Word')
        self.auto_layout = QCheckBox('Автоподгонка титула и сложных таблиц')
        self.auto_layout.setToolTip('Автоматически подгонять титул и переносить вложенные таблицы через Word')
        self.auto_layout.setChecked(True)
        self.flags = {
            '--fit-title': QCheckBox('Подогнать титульный лист под одну страницу'),
            '--complex-tables': QCheckBox('Разбивать сложные таблицы через Word'),
            '--shrink-tables': QCheckBox('Уменьшить шрифт таблиц до 10 пт'),
            '--keep-table-header-bold': QCheckBox('Сохранить полужирную шапку таблиц'),
            '--renumber-appendices': QCheckBox('Перенумеровать приложения и отсылки'),
        }
        for checkbox in (self.update_word, self.auto_layout, *self.flags.values()):
            layout.addWidget(checkbox)
        layout.addStretch()
        options.addTab(layout_options, 'Вёрстка')

        references = QWidget()
        reference_layout = form()
        references.setLayout(reference_layout)
        reference_layout.setContentsMargins(14, 15, 14, 15)
        self.bib_reorder = choices([('Сохранить список источников', '')] + list(SORT_ORDERS))
        self.figure_layout = PathField('План рисунков', 'Выберите JSON для одного DOCX', file_filter=JSON_FILTER)
        self.figure_action = self.figure_layout.add_action('Редактор…', self.edit_figures)
        inline_figures = QCheckBox('Преобразовать рисунки с подписями во встроенные')
        self.flags['--inline-figures'] = inline_figures
        self.export_plan = QPushButton('Экспортировать план рисунков…')
        self.export_plan.clicked.connect(self.export_figures)
        reference_layout.addRow('Источники и отсылки', self.bib_reorder)
        reference_layout.addRow('План рисунков', self.figure_layout)
        reference_layout.addRow(inline_figures)
        reference_layout.addRow(self.export_plan)
        options.addTab(references, 'Источники и рисунки')
        page.addWidget(options)
        page.addStretch()

        for signal in (self.work_type.currentIndexChanged, self.title_template.currentIndexChanged,
                       self.project_frame.currentIndexChanged, self.update_word.toggled,
                       self.source.editor.textChanged, self.output.editor.textChanged):
            signal.connect(self.sync)
        self.sync()

    def sync(self):
        batch = self.folder_mode.isChecked()
        self.source.mode = 'folder' if batch else 'open'
        self.source.title = 'Папка с исходниками' if batch else 'Исходный DOCX'
        self.source.editor.setPlaceholderText('Выберите или перетащите папку' if batch else 'Выберите или перетащите DOCX')
        self.output.mode = 'folder' if batch else 'save'
        self.output.title = 'Папка результатов' if batch else 'Готовый документ'
        self.common.setRowVisible(self.report, not batch)
        self.run_button.setText('Оформить папку' if batch else 'Оформить документ')
        source = self.source.path()
        default_output = ''
        if source:
            path = Path(source)
            if batch:
                default_output = str(path)
            elif path.name:
                default_output = str(path.with_name(path.stem + '_СТО' + path.suffix))
        self.output.default = default_output
        output = self.output.path() or default_output
        self.report.default = str(Path(output).with_suffix('')) + '_report.txt' if output and Path(output).name and not batch else ''
        self.title_info.setEnabled(bool(self.title_template.currentData()))
        project = self.work_type.currentData() in ('kp', 'dp')
        self.project_frame.setEnabled(project)
        self.project_standard.setEnabled(project and self.project_frame.currentData() == 'standard')
        self.project_info.setEnabled(project)
        for flag in ('--fit-title', '--complex-tables'):
            self.flags[flag].setEnabled(self.update_word.isChecked())
        self.figure_layout.setEnabled(not batch)
        self.export_plan.setEnabled(not batch and bool(source))
        self.figure_action.setEnabled(not batch and bool(source))

    def source_path(self):
        source = self.source.path()
        if self.folder_mode.isChecked():
            if not source or not Path(source).is_dir():
                raise ValueError('Выберите существующую папку с документами DOCX.')
        elif not source or not Path(source).is_file() or Path(source).suffix.lower() != '.docx':
            raise ValueError('Выберите существующий файл DOCX.')
        return source

    def arguments(self):
        source = self.source_path()
        batch = self.folder_mode.isChecked()
        output = self.output.path()
        if output and not batch and Path(output).suffix.lower() != '.docx':
            raise ValueError('Укажите имя результата с расширением .docx.')
        if output and batch and Path(output).exists() and not Path(output).is_dir():
            raise ValueError('Для пакетного результата укажите папку.')
        # Сначала параметры, затем позиционные пути после разделителя argparse.
        args = ['--batch'] if batch else []
        for flag, value in (
            ('--type', self.work_type.currentData()), ('--replace-title', self.title_template.currentData()),
            ('--title-info', self.title_info.path() if self.title_info.isEnabled() else ''),
            ('--project-info', self.project_info.path() if self.project_info.isEnabled() else ''),
            ('--project-frame', self.project_frame.currentData() if self.project_frame.isEnabled() else ''),
            ('--project-standard', self.project_standard.currentData() if self.project_standard.isEnabled() else ''),
            ('--bib-reorder', self.bib_reorder.currentData()),
            ('--figure-layout', self.figure_layout.path() if not batch else ''),
            ('--report', self.report.path() if not batch else ''),
        ):
            if value:
                args.extend((flag, value))
        if not self.update_word.isChecked():
            args.append('--no-word-update')
        if not self.auto_layout.isChecked():
            args.append('--no-auto-layout')
        args.extend(flag for flag, checkbox in self.flags.items() if checkbox.isEnabled() and checkbox.isChecked())
        return args + ['--', source] + ([output] if output else [])

    def run(self):
        try:
            args = self.arguments()
        except ValueError as error:
            QMessageBox.warning(self, 'Оформление DOCX', str(error))
            return
        self.dispatch('Оформление папки' if self.folder_mode.isChecked() else 'Оформление документа', args)

    def export_figures(self):
        try:
            source = self.source_path()
        except ValueError as error:
            QMessageBox.warning(self, 'План рисунков', str(error))
            return
        output = save_as(self, 'Сохранить план рисунков', str(Path(source).with_suffix('.figures.json')), JSON_OUTPUT_FILTER, '.json')
        if output:
            self.dispatch('Экспорт плана рисунков', ['--export-figure-layout', output, '--', source])

    def edit_figures(self):
        try:
            editor = FigureLayoutEditor(self.figure_layout, self.source_path())
        except Exception as error:
            QMessageBox.warning(self, 'План рисунков', f'Не удалось открыть DOCX. {error}')
            return
        edit_json_field(self.figure_layout, editor)

    def _dropped_path(self, event):
        urls = event.mimeData().urls()
        if len(urls) == 1 and urls[0].isLocalFile():
            path = Path(urls[0].toLocalFile())
            if path.is_dir() or (path.is_file() and path.suffix.lower() == '.docx'):
                return path
        return None

    def dragEnterEvent(self, event):
        if self._dropped_path(event) is not None:
            event.acceptProposedAction()

    def dropEvent(self, event):
        path = self._dropped_path(event)
        if path is not None:
            (self.folder_mode if path.is_dir() else self.file_mode).setChecked(True)
            self.source.editor.setText(str(path))
            event.acceptProposedAction()


class TitlePage(QWidget):
    def __init__(self, start_task):
        super().__init__()
        self.start_task = start_task
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(14)
        layout.addWidget(heading('Титульные листы'))
        layout.addWidget(hint('Создайте отдельный бланк DOCX с реквизитами или оставьте поля пустыми.'))
        card = QFrame()
        card.setObjectName('surface')
        fields = form()
        card.setLayout(fields)
        fields.setContentsMargins(17, 17, 17, 17)
        self.template = choices(work_choices(TITLE_DEFINITIONS))
        self.info = PathField('Реквизиты титула', 'Оставьте пустым для чистого бланка', file_filter=JSON_FILTER)
        self.info.add_action('Заполнить…', lambda: edit_title_info(self.info))
        fields.addRow('Тип бланка', self.template)
        fields.addRow('Реквизиты', self.info)
        layout.addWidget(card)
        button = QPushButton('Сохранить титульный лист…')
        button.setObjectName('primary')
        button.clicked.connect(self.export)
        layout.addWidget(button)
        layout.addStretch()

    def export(self):
        kind, info = self.template.currentData(), self.info.path()
        path = save_as(self, 'Сохранить титул', f'{kind}_title.docx', DOCX_FILTER, '.docx')
        if not path:
            return

        def create(log):
            doc = build_title_page_doc(kind, TITLE_DEFINITIONS[kind])
            if info:
                values = load_title_info(info)
                used = fill_title_info(doc, values, kind)
                unused = sorted({
                    f'{key}.{field}' for key, value in values.items() if isinstance(value, dict) for field in value
                } | {key for key, value in values.items() if not isinstance(value, dict)})
                unused = [key for key in unused if key not in used]
                if unused:
                    log('В бланке нет полей: ' + ', '.join(unused))
            doc.save(path)
            log(f'Титульный лист сохранён: {path}')
            return {'output': path}

        self.start_task('Создание титульного листа', create)
