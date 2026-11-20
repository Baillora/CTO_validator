"""Элементы форм и темы окна."""
import os

from PySide6.QtCore import QDir, Qt
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import (
    QComboBox, QFileDialog, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPushButton, QWidget,
)

DOCX_FILTER = 'Документы Word (*.docx)'
JSON_FILTER = 'JSON (*.json *.json.example)'
JSON_OUTPUT_FILTER = 'JSON (*.json)'
TEXT_FILTER = 'Текстовые файлы (*.txt)'
SORT_ORDERS = (
    ('По группам СТО', 'sto'), ('По алфавиту', 'alpha'),
    ('По году издания', 'chrono'), ('В исходном порядке', 'as_is'),
)


def choices(items):
    combo = QComboBox()
    for label, value in items:
        combo.addItem(label, value)
    combo.setMaxVisibleItems(16)
    combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
    combo.setMinimumContentsLength(10)
    return combo


def heading(title):
    label = QLabel(title)
    label.setObjectName('heading')
    return label


def hint(text):
    label = QLabel(text)
    label.setObjectName('hint')
    label.setWordWrap(True)
    return label


def path_value(text):
    text = text.strip().strip('"')
    return os.path.abspath(os.path.expanduser(text)) if text else ''


def save_as(parent, title, suggested, file_filter, suffix):
    path, _ = QFileDialog.getSaveFileName(parent, title, suggested, file_filter)
    if path and not path.lower().endswith(suffix):
        path += suffix
        if os.path.exists(path):
            offer = QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            if QMessageBox.question(parent, title, f'Заменить файл «{path}»?', offer,
                                    QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
                return ''
    return path


class PathField(QWidget):
    def __init__(self, title, placeholder, *, mode='open', file_filter=DOCX_FILTER, suffix='.docx'):
        super().__init__()
        self.title = title
        self.mode = mode
        self.file_filter = file_filter
        self.suffix = suffix
        self.default = ''
        self.editor = QLineEdit()
        self.editor.setPlaceholderText(placeholder)
        self.editor.setAccessibleName(title)
        self.editor.setAcceptDrops(False)
        button = QPushButton('Обзор…')
        button.setAccessibleName(f'Выбрать: {title.lower()}')
        button.clicked.connect(self.browse)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self.editor, 1)
        layout.addWidget(button)

    def add_action(self, label, callback):
        button = QPushButton(label)
        button.setAccessibleName(f'{label.rstrip("…")}: {self.title.lower()}')
        button.clicked.connect(callback)
        self.layout().addWidget(button)
        return button

    def path(self):
        return path_value(self.editor.text())

    def browse(self):
        initial = self.path() or self.default or QDir.homePath()
        if self.mode == 'folder':
            path = QFileDialog.getExistingDirectory(self, self.title, initial)
        elif self.mode == 'save':
            path = save_as(self, self.title, initial, self.file_filter, self.suffix)
        else:
            path, _ = QFileDialog.getOpenFileName(self, self.title, initial, self.file_filter)
        if path:
            self.editor.setText(QDir.toNativeSeparators(path))


def apply_theme(app, theme):
    dark = theme == 'dark' or (theme == 'system' and app.styleHints().colorScheme() == Qt.ColorScheme.Dark)
    if dark:
        canvas, surface, field, border = '#161c28', '#1e2635', '#141b27', '#384559'
        text, muted, hover, accent, accent_hover = '#edf1f8', '#a7b5c9', '#29384f', '#91b5ff', '#b2caff'
        accent_text, selection = '#152541', '#263d65'
    else:
        canvas, surface, field, border = '#f1f4f9', '#ffffff', '#fbfcfe', '#ccd5e4'
        text, muted, hover, accent, accent_hover = '#19263b', '#52637b', '#e5edf9', '#255ac5', '#1948a6'
        accent_text, selection = '#ffffff', '#dfebff'
    palette = QPalette()
    roles = {
        QPalette.ColorRole.Window: canvas, QPalette.ColorRole.Base: field,
        QPalette.ColorRole.AlternateBase: surface, QPalette.ColorRole.Button: surface,
        QPalette.ColorRole.WindowText: text, QPalette.ColorRole.Text: text,
        QPalette.ColorRole.ButtonText: text, QPalette.ColorRole.PlaceholderText: muted,
        QPalette.ColorRole.Highlight: accent, QPalette.ColorRole.HighlightedText: accent_text,
        QPalette.ColorRole.Link: accent, QPalette.ColorRole.ToolTipBase: surface,
        QPalette.ColorRole.ToolTipText: text,
    }
    for role, color in roles.items():
        palette.setColor(role, QColor(color))
    for role in (QPalette.ColorRole.WindowText, QPalette.ColorRole.Text, QPalette.ColorRole.ButtonText):
        palette.setColor(QPalette.ColorGroup.Disabled, role, QColor(muted))
    app.setPalette(palette)
    app.setStyleSheet(f"""
        QWidget#sidebar, QFrame#surface {{ background: {surface}; border: 1px solid {border}; }}
        QFrame#surface {{ border-radius: 12px; }}
        QLabel#heading {{ font-size: 25px; font-weight: 700; }}
        QLabel#brand {{ font-size: 18px; font-weight: 700; }}
        QLabel#panelTitle {{ font-size: 17px; font-weight: 650; }}
        QLabel#hint {{ color: {muted}; }}
        QLabel#status {{ color: {text}; background: {selection}; border-radius: 6px; padding: 8px 10px; }}
        QLabel#error {{ color: {text}; background: {'#502f38' if dark else '#ffebe9'};
                       border-radius: 6px; padding: 8px 10px; }}
        QScrollArea {{ border: none; }}
        QLineEdit, QComboBox, QPlainTextEdit, QListWidget {{
            background: {field}; border: 1px solid {border}; border-radius: 6px; padding: 6px 8px;
        }}
        QLineEdit:focus, QComboBox:focus, QPlainTextEdit:focus, QListWidget:focus {{
            border-color: {accent};
        }}
        QComboBox {{ min-height: 20px; padding-right: 20px; }}
        QPushButton {{
            background: {surface}; border: 1px solid {border}; border-radius: 6px;
            min-height: 22px; padding: 4px 10px;
        }}
        QPushButton:hover {{ background: {hover}; }}
        QPushButton:focus {{ border-color: {accent}; }}
        QPushButton:disabled {{ color: {muted}; background: {canvas}; }}
        QPushButton#primary {{ background: {accent}; color: {accent_text}; font-weight: 650;
                                border-color: {accent}; min-height: 28px; padding: 5px 14px; }}
        QPushButton#primary:hover {{ background: {accent_hover}; }}
        QPushButton#primary:disabled {{ color: {muted}; background: {canvas}; border-color: {border}; }}
        QPushButton#nav {{ text-align: left; background: transparent; border-color: transparent; padding: 8px 9px; }}
        QPushButton#nav:hover, QPushButton#nav:checked, QPushButton#mode:checked {{
            background: {selection}; border-color: {border};
        }}
        QTabWidget::pane {{ border: 1px solid {border}; border-radius: 6px; }}
        QTabBar::tab {{ background: transparent; border: 0; padding: 7px 10px; color: {muted}; }}
        QTabBar::tab:disabled {{ color: {muted}; }}
        QTabBar::tab:selected {{ color: {text}; border-bottom: 2px solid {accent}; }}
        QCheckBox {{ spacing: 7px; padding: 2px 0; }}
        QListWidget::item {{ padding: 6px 4px; }}
        QToolTip {{ color: {text}; background: {surface}; border: 1px solid {border}; }}
    """)
