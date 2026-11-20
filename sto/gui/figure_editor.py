"""Редактор порядка и подписей картинок одного DOCX."""
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from PySide6.QtCore import QSignalBlocker, Qt
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView, QCheckBox, QFormLayout, QHeaderView, QHBoxLayout, QLabel, QLineEdit,
    QListWidget, QListWidgetItem, QPushButton, QSplitter, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from ..figure_layout import export_figure_layout, load_figure_layout, validate_figure_layout
from .json_editor import JsonDialog
from .widgets import choices, hint


@dataclass
class FigureGroup:
    images: list
    mode: str
    placement: str
    custom_captions: bool
    shared_caption: str = ''
    captions_by_id: dict = field(default_factory=dict)

    @classmethod
    def from_plan(cls, group):
        captions = group['captions']
        result = cls(list(group['images']), group['mode'], group['placement'], bool(captions))
        if captions:
            if result.mode == 'group':
                result.shared_caption = captions[0]
            else:
                result.captions_by_id = dict(zip(result.images, captions))
        return result

    def to_plan(self):
        captions = []
        if self.custom_captions:
            captions = [self.shared_caption] if self.mode == 'group' else [
                self.captions_by_id.get(identifier, '') for identifier in self.images
            ]
        return dict(images=self.images, mode=self.mode, placement=self.placement, captions=captions)


class FigureLayoutEditor(JsonDialog):
    read_data = staticmethod(load_figure_layout)

    def __init__(self, parent, source):
        source = Path(source)
        super().__init__(parent, 'План рисунков', str(source.with_suffix('.figures.json')))
        self.resize(870, 610)
        self.document = Document(source)
        self.paragraphs = self.document.paragraphs
        exported = export_figure_layout(self.document)
        self.inventory, self.defaults = exported['inventory'], exported['groups']
        self.records = {}
        for record in self.inventory:
            self.records.setdefault(record['paragraph'], {})[record['id']] = record
        self.paragraph_numbers = list(self.records)
        self.current = -1
        self.rendering = False

        instructions = hint(
            f'{source.name}\nОтметьте абзацы для плана. Картинки можно переставлять внутри своего абзаца.'
            if self.defaults else f'{source.name}\nВ основной части и приложениях нет рисунков для плана.'
        )
        instructions.setTextFormat(Qt.TextFormat.PlainText)
        self.content.addWidget(instructions)
        split = QSplitter()
        split.setChildrenCollapsible(False)
        self.group_list = QListWidget()
        self.group_list.setAccessibleName('Абзацы с рисунками')
        self.group_list.setMinimumWidth(145)
        for number, group in zip(self.paragraph_numbers, self.defaults):
            item = QListWidgetItem(f'Абзац {number} · {len(group["images"])} изобр.')
            item.setCheckState(Qt.CheckState.Unchecked)
            item.setToolTip(self.paragraphs[number - 1].text[:300])
            self.group_list.addItem(item)
        split.addWidget(self.group_list)

        self.options = QWidget()
        settings = QVBoxLayout(self.options)
        settings.setContentsMargins(8, 0, 0, 0)
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        self.mode = choices([('Общий рисунок', 'group'), ('Отдельные рисунки', 'separate')])
        self.placement = choices([('После текста', 'after_text'), ('Перед текстом', 'before_text')])
        self.custom_captions = QCheckBox('Задать подписи')
        self.custom_captions.setToolTip('Пустое название при включённой настройке оставляет место для подписи.')
        self.shared_caption = QLineEdit()
        self.shared_caption.setAccessibleName('Общая подпись')
        form.addRow('Группировка', self.mode)
        form.addRow('Расположение', self.placement)
        form.addRow(self.custom_captions)
        form.addRow('Общая подпись', self.shared_caption)
        self.fields = form
        settings.addLayout(form)

        self.images = QTableWidget(0, 2)
        self.images.setAccessibleName('Порядок изображений и подписи')
        self.images.setHorizontalHeaderLabels(['Изображение', 'Подпись'])
        self.images.verticalHeader().hide()
        self.images.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.images.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.images.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        settings.addWidget(self.images, 1)

        action_row = QHBoxLayout()
        self.up = QPushButton('Выше')
        self.down = QPushButton('Ниже')
        self.up.clicked.connect(lambda: self.move_image(-1))
        self.down.clicked.connect(lambda: self.move_image(1))
        action_row.addWidget(self.up)
        action_row.addWidget(self.down)
        action_row.addStretch()
        self.preview = QLabel()
        self.preview.setFixedSize(150, 100)
        self.preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview.setAccessibleName('Миниатюра изображения')
        action_row.addWidget(self.preview)
        settings.addLayout(action_row)
        split.addWidget(self.options)
        split.setSizes([180, 630])
        self.content.addWidget(split, 1)

        self.group_list.currentRowChanged.connect(self.select_group)
        self.images.currentCellChanged.connect(self.refresh_selection)
        self.images.itemChanged.connect(self.mark_in_plan)
        self.mode.currentIndexChanged.connect(self.options_changed)
        self.placement.currentIndexChanged.connect(self.mark_in_plan)
        self.custom_captions.toggled.connect(self.options_changed)
        self.shared_caption.textEdited.connect(self.mark_in_plan)
        self.populate({'groups': []})

    def populate(self, data):
        indices = {}
        for index, default in enumerate(self.defaults):
            indices.setdefault(frozenset(default['images']), []).append(index)
        groups = [FigureGroup.from_plan(group) for group in self.defaults]
        included = set()
        for group in data['groups']:
            candidates = indices.get(frozenset(group['images']), ())
            if len(candidates) != 1 or len(group['images']) != len(groups[candidates[0]].images):
                raise ValueError('ID группы не совпадают с полным набором картинок одного абзаца выбранного DOCX.')
            index = candidates[0]
            groups[index] = FigureGroup.from_plan(group)
            included.add(index)
        self.groups = groups
        self.current = -1
        with QSignalBlocker(self.group_list):
            for index in range(self.group_list.count()):
                checked = Qt.CheckState.Checked if index in included else Qt.CheckState.Unchecked
                self.group_list.item(index).setCheckState(checked)
            self.group_list.setCurrentRow(0 if groups else -1)
        self.select_group(self.group_list.currentRow())

    def collect(self):
        self.save_group()
        groups = [group.to_plan() for index, group in enumerate(self.groups)
                  if self.group_list.item(index).checkState() == Qt.CheckState.Checked]
        data = validate_figure_layout({'groups': groups})
        data['inventory'] = self.inventory
        return data

    def save_group(self):
        if self.current < 0:
            return
        group = self.groups[self.current]
        group.mode = self.mode.currentData()
        group.placement = self.placement.currentData()
        group.custom_captions = self.custom_captions.isChecked()
        group.shared_caption = self.shared_caption.text()
        group.images = [self.images.item(row, 0).data(Qt.ItemDataRole.UserRole) for row in range(self.images.rowCount())]
        group.captions_by_id = {identifier: self.images.item(row, 1).text()
                                for row, identifier in enumerate(group.images)}

    def select_group(self, index):
        self.save_group()
        self.current = index
        self.options.setEnabled(index >= 0)
        if index < 0:
            return
        group = self.groups[index]
        records = self.records[self.paragraph_numbers[index]]
        self.rendering = True
        try:
            self.mode.setCurrentIndex(self.mode.findData(group.mode))
            self.placement.setCurrentIndex(self.placement.findData(group.placement))
            self.custom_captions.setChecked(group.custom_captions)
            self.shared_caption.setText(group.shared_caption)
            self.images.setRowCount(len(group.images))
            for row, identifier in enumerate(group.images):
                info = records[identifier]
                item = QTableWidgetItem(f'ID {identifier} · {info["name"] or "Изображение"}')
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                item.setData(Qt.ItemDataRole.UserRole, identifier)
                item.setToolTip(info['description'] or info['name'])
                self.images.setItem(row, 0, item)
                self.images.setItem(row, 1, QTableWidgetItem(group.captions_by_id.get(identifier, '')))
            self.options_changed()
        finally:
            self.rendering = False
        self.images.setCurrentCell(0, 0)
        self.refresh_selection()

    def options_changed(self):
        enabled = self.custom_captions.isChecked()
        shared = self.mode.currentData() == 'group'
        self.fields.setRowVisible(self.shared_caption, enabled and shared)
        self.images.setColumnHidden(1, not (enabled and not shared))
        self.mark_in_plan()

    def mark_in_plan(self):
        if not self.rendering and self.current >= 0:
            self.group_list.item(self.current).setCheckState(Qt.CheckState.Checked)

    def move_image(self, offset):
        row = self.images.currentRow()
        target = row + offset
        if row < 0 or not 0 <= target < self.images.rowCount():
            return
        with QSignalBlocker(self.images):
            for column in (0, 1):
                first = self.images.takeItem(row, column)
                second = self.images.takeItem(target, column)
                self.images.setItem(row, column, second)
                self.images.setItem(target, column, first)
        self.images.setCurrentCell(target, 0)
        self.mark_in_plan()
        self.refresh_selection()

    def refresh_selection(self):
        row = self.images.currentRow()
        self.up.setEnabled(row > 0)
        self.down.setEnabled(0 <= row < self.images.rowCount() - 1)
        if self.rendering or self.current < 0 or row < 0:
            return
        item = self.images.item(row, 0)
        if item is None:
            return
        identifier = item.data(Qt.ItemDataRole.UserRole)
        paragraph = self.paragraphs[self.paragraph_numbers[self.current] - 1]
        pixmap = QPixmap()
        for props in paragraph._p.xpath('.//w:drawing/*/wp:docPr'):
            if props.get('id') != identifier:
                continue
            blip = next(props.getparent().iter(qn('a:blip')), None)
            part = paragraph.part.related_parts.get(blip.get(qn('r:embed'))) if blip is not None else None
            if part is not None and part.content_type.startswith('image/'):
                pixmap.loadFromData(part.blob)
            break
        if pixmap.isNull():
            self.preview.setText('Нет миниатюры')
        else:
            self.preview.setPixmap(pixmap.scaled(self.preview.size(), Qt.AspectRatioMode.KeepAspectRatio,
                                                 Qt.TransformationMode.SmoothTransformation))
