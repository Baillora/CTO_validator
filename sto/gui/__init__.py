"""Графическая оболочка СТО-валидатора."""
import sys
from pathlib import Path

from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication


def run_gui():
    from .window import MainWindow

    app = QApplication([sys.argv[0]])
    app.setOrganizationName('Baillora')
    app.setApplicationName('СТО-валидатор')
    icon = Path(__file__).resolve().parents[1] / 'assets' / 'sto.ico'
    app.setWindowIcon(QIcon(str(icon)))
    app.setStyle('Fusion')
    font = app.font()
    if 0 < font.pointSizeF() < 10:
        font.setPointSize(10)
        app.setFont(font)
    window = MainWindow(app)
    window.show()
    return app.exec()
