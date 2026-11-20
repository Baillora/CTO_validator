"""Рабочее окно, фоновые операции и просмотр отчёта."""
from functools import partial
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import traceback

from PySide6.QtCore import QSettings, QThread, QUrl, Qt, Signal
from PySide6.QtGui import QDesktopServices, QFontDatabase
from PySide6.QtWidgets import (
    QButtonGroup, QFrame, QHBoxLayout, QLabel, QMainWindow, QMessageBox, QPlainTextEdit,
    QProgressBar, QPushButton, QScrollArea, QSplitter, QStackedWidget, QTabWidget, QVBoxLayout, QWidget,
)

from .. import __version__
from ..colors import strip_ansi
from ..updater import RELEASE_URL, check_for_updates
from .bibliography import BibliographyPage
from .documents import DocumentPage, TitlePage
from .widgets import apply_theme, choices, hint


def run_formatter(arguments, log):
    """В отдельном процессе Word и ошибки CLI изолированы от интерфейса."""
    command = [sys.executable]
    if not getattr(sys, 'frozen', False):
        command += ['-u', str(Path(__file__).resolve().parents[2] / 'main.py')]
    with TemporaryDirectory(prefix='sto-') as directory:
        result = Path(directory) / 'outputs.json'
        with subprocess.Popen(
            command + ['--_gui-job', str(result), *arguments], stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding='utf-8', errors='replace',
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
        ) as process:
            for line in process.stdout:
                log(strip_ansi(line.rstrip('\r\n')))
            success = process.wait() == 0
        outputs = json.loads(result.read_text(encoding='utf-8')) if result.is_file() else {}
        if not success and not outputs:
            log(f'Код завершения: {process.returncode}')
        return success, outputs


class Task(QThread):
    message = Signal(str)

    def __init__(self, operation, debug, on_success, parent):
        super().__init__(parent)
        self.operation = operation
        self.debug = debug
        self.on_success = on_success
        self.success, self.outputs = False, {}

    def run(self):
        try:
            result = self.operation(self.message.emit)
            if isinstance(result, tuple):
                self.success, self.outputs = result
            else:
                self.success, self.outputs = True, result
        except Exception as error:
            self.message.emit(str(error) or type(error).__name__)
            if self.debug:
                self.message.emit(traceback.format_exc())


class ResultsPanel(QFrame):
    def __init__(self):
        super().__init__()
        self.setObjectName('surface')
        self.setMinimumWidth(265)
        self.outputs = {}
        layout = QVBoxLayout(self)
        layout.setContentsMargins(15, 15, 15, 15)
        layout.setSpacing(10)
        title = QLabel('Результат')
        title.setObjectName('panelTitle')
        layout.addWidget(title)
        self.status = QLabel('Ожидание запуска')
        self.status.setWordWrap(True)
        self.status.setObjectName('status')
        layout.addWidget(self.status)
        self.progress = QProgressBar()
        self.progress.setAccessibleName('Выполняется обработка')
        self.progress.setRange(0, 0)
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(6)
        self.progress.hide()
        layout.addWidget(self.progress)

        self.tabs = QTabWidget()
        self.log = QPlainTextEdit()
        self.log.setAccessibleName('Журнал')
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(1600)
        self.report = QPlainTextEdit()
        self.report.setAccessibleName('Отчёт нормоконтроля')
        self.report.setReadOnly(True)
        self.report.setFont(QFontDatabase.systemFont(QFontDatabase.SystemFont.FixedFont))
        self.tabs.addTab(self.log, 'Журнал')
        self.tabs.addTab(self.report, 'Отчёт')
        self.tabs.setTabEnabled(1, False)
        layout.addWidget(self.tabs, 1)
        buttons = QHBoxLayout()
        self.open_file = QPushButton('Файл')
        self.open_file.setAccessibleName('Открыть готовый файл')
        self.open_report = QPushButton('Отчёт')
        self.open_report.setAccessibleName('Открыть отчёт')
        self.open_folder = QPushButton('Папка')
        self.open_folder.setAccessibleName('Открыть папку результата')
        for button, key in ((self.open_file, 'output'), (self.open_report, 'report'), (self.open_folder, 'folder')):
            buttons.addWidget(button)
            button.clicked.connect(partial(self.open_path, key))
        layout.addLayout(buttons)
        self.open_release = QPushButton('Открыть релиз на GitHub')
        self.open_release.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(self.outputs.get('release', RELEASE_URL))))
        self.open_release.hide()
        layout.addWidget(self.open_release)
        self.set_outputs({})

    def set_status(self, text, *, error=False):
        self.status.setText(text)
        self.status.setObjectName('error' if error else 'status')
        self.status.style().unpolish(self.status)
        self.status.style().polish(self.status)

    def set_outputs(self, outputs):
        self.outputs = {name: path for name, path in outputs.items()
                        if name == 'release' or os.path.isfile(path)}
        path = self.outputs.get('output') or self.outputs.get('report')
        if path:
            self.outputs['folder'] = os.path.dirname(os.path.abspath(path))
        for button, key in ((self.open_file, 'output'), (self.open_report, 'report'), (self.open_folder, 'folder')):
            button.setEnabled(key in self.outputs)
            button.setToolTip(self.outputs.get(key, ''))
        self.open_release.setVisible('release' in self.outputs)
        self.tabs.setTabEnabled(1, False)
        self.report.clear()
        report = self.outputs.get('report')
        if report:
            try:
                with open(report, encoding='utf-8-sig', errors='replace') as stream:
                    text = stream.read(500001)
                if len(text) > 500000:
                    text = text[:500000] + '\n\nДля просмотра полного текста откройте файл отчёта.'
                self.report.setPlainText(text)
                self.tabs.setTabEnabled(1, True)
                self.tabs.setCurrentWidget(self.report)
            except OSError as error:
                self.log.appendPlainText(f'Не удалось загрузить отчёт: {error}')

    def open_path(self, key):
        path = self.outputs.get(key)
        if path and not QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.abspath(path))):
            QMessageBox.warning(self, 'Открытие файла', f'Не удалось открыть {path}')


class MainWindow(QMainWindow):
    def __init__(self, app):
        super().__init__()
        self.app = app
        self.settings = QSettings('Baillora', 'STO-validator')
        self.task = None
        self.setWindowTitle(f'СТО-валидатор {__version__}')
        self.setMinimumSize(900, 640)
        self.resize(1200, 770)

        root = QWidget()
        layout = QHBoxLayout(root)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        self.setCentralWidget(root)

        sidebar = QWidget()
        sidebar.setObjectName('sidebar')
        sidebar.setFixedWidth(190)
        navigation = QVBoxLayout(sidebar)
        navigation.setContentsMargins(15, 21, 15, 17)
        navigation.setSpacing(10)
        brand = QLabel('СТО-валидатор')
        brand.setObjectName('brand')
        navigation.addWidget(brand)
        navigation.addWidget(hint('СТО 7.5.04–2019'))
        navigation.addSpacing(14)
        self.pages = QStackedWidget()
        tabs = QButtonGroup(self)
        self.documents = DocumentPage(self.start_command)
        self.bibliography = BibliographyPage(self.start_task)
        self.titles = TitlePage(self.start_task)
        for index, (text, page) in enumerate((('Оформление', self.documents),
                                               ('Библиография', self.bibliography),
                                               ('Титульные листы', self.titles))):
            tab = QPushButton(text)
            tab.setObjectName('nav')
            tab.setCheckable(True)
            tabs.addButton(tab, index)
            navigation.addWidget(tab)
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setWidget(page)
            self.pages.addWidget(scroll)
        tabs.button(0).setChecked(True)
        tabs.idClicked.connect(self.pages.setCurrentIndex)
        navigation.addStretch()
        self.theme = choices([('Как в системе', 'system'), ('Светлая тема', 'light'), ('Тёмная тема', 'dark')])
        self.theme.setAccessibleName('Оформление окна')
        selected = self.theme.findData(self.settings.value('theme', 'system'))
        self.theme.setCurrentIndex(max(selected, 0))
        self.theme.currentIndexChanged.connect(lambda: self.set_theme(self.theme.currentData()))
        navigation.addWidget(self.theme)
        self.update_button = QPushButton('Обновления')
        self.update_button.setToolTip('Проверить новую версию на GitHub')
        self.update_button.clicked.connect(self.check_update)
        navigation.addWidget(self.update_button)
        help_button = QPushButton('Справка')
        help_button.clicked.connect(self.show_help)
        navigation.addWidget(help_button)
        navigation.addWidget(hint(f'Версия {__version__}'))
        layout.addWidget(sidebar)

        self.debug = self.menuBar().addMenu('Настройки').addAction('Подробная диагностика')
        self.debug.setCheckable(True)
        workspace = QWidget()
        workspace_layout = QHBoxLayout(workspace)
        workspace_layout.setContentsMargins(19, 17, 19, 17)
        split = QSplitter(Qt.Orientation.Horizontal)
        split.setChildrenCollapsible(False)
        split.setHandleWidth(18)
        split.addWidget(self.pages)
        self.results = ResultsPanel()
        split.addWidget(self.results)
        split.setStretchFactor(0, 3)
        split.setStretchFactor(1, 2)
        split.setSizes([545, 370])
        workspace_layout.addWidget(split)
        layout.addWidget(workspace, 1)
        self.set_theme(self.theme.currentData())
        app.styleHints().colorSchemeChanged.connect(self.refresh_theme)

    def refresh_theme(self):
        apply_theme(self.app, self.theme.currentData())

    def set_theme(self, theme):
        self.settings.setValue('theme', theme)
        apply_theme(self.app, theme)

    def start_command(self, title, arguments):
        options = (['--debug'] if self.debug.isChecked() else []) + arguments
        self.start_task(title, partial(run_formatter, options))

    def start_task(self, title, operation, *, on_success=None):
        if self.task is not None:
            return
        self.pages.setEnabled(False)
        self.update_button.setEnabled(False)
        self.results.set_outputs({})
        self.results.log.clear()
        self.results.set_status(title + '…')
        self.results.progress.show()
        self.task = Task(operation, self.debug.isChecked(), on_success, self)
        self.task.message.connect(self.results.log.appendPlainText)
        self.task.finished.connect(self.task_finished)
        self.task.start()

    def task_finished(self):
        task, self.task = self.task, None
        self.pages.setEnabled(True)
        self.update_button.setEnabled(True)
        self.results.progress.hide()
        self.results.set_outputs(task.outputs)
        status = 'Готово' if task.success else 'Операция завершилась с ошибкой. Подробности в журнале.'
        self.results.set_status(status, error=not task.success)
        on_success = task.on_success if task.success else None
        task.deleteLater()
        if on_success is not None:
            on_success()

    def closeEvent(self, event):
        if self.task is not None:
            self.results.set_status('Дождитесь завершения операции и сохранения файлов.')
            event.ignore()
            return
        if self.bibliography.has_unsaved_entries():
            dialog = QMessageBox(self)
            dialog.setWindowTitle('Список литературы')
            dialog.setText('Сохранить список источников перед закрытием?')
            save = dialog.addButton('Сохранить JSON…', QMessageBox.ButtonRole.AcceptRole)
            export = dialog.addButton('Сохранить DOCX…', QMessageBox.ButtonRole.ActionRole)
            discard = dialog.addButton('Закрыть без сохранения', QMessageBox.ButtonRole.DestructiveRole)
            cancel = dialog.addButton('Отмена', QMessageBox.ButtonRole.RejectRole)
            dialog.setDefaultButton(save)
            dialog.setEscapeButton(cancel)
            dialog.exec()
            if dialog.clickedButton() is not discard:
                event.ignore()
                if dialog.clickedButton() is save:
                    self.bibliography.export('.json', after_save=self.close)
                elif dialog.clickedButton() is export:
                    self.bibliography.export('.docx', after_save=self.close)
                return
        super().closeEvent(event)

    def check_update(self):
        def check(log):
            info = check_for_updates()
            if info is None:
                raise OSError('Не удалось проверить обновления на GitHub.')
            if info.newer:
                log(f'Доступна версия {info.latest_version}.')
                return {'release': info.html_url}
            log(f'Установлена актуальная версия {__version__}.')
            return {}

        self.start_task('Проверка обновлений', check)

    def show_help(self):
        QDesktopServices.openUrl(QUrl('https://github.com/Baillora/CTO_validator/blob/main/docs/gui.md'))
