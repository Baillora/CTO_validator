import os
from setuptools import setup, find_packages

version_file = os.path.join(os.path.dirname(__file__), ".version")
version = open(version_file, "r", encoding="utf-8").read().strip() if os.path.exists(version_file) else "1.8.3.1"

setup(
    name="sto-validator",
    version=version,
    description="Автоматический нормоконтроль и форматирование DOCX по СТО 7.5.04–2019 (СибГУ)",
    author="Baillora",
    packages=find_packages(include=["sto", "sto.*"]),
    package_data={"sto": ["assets/*.docx", "assets/sto.ico"]},
    py_modules=["main"],
    install_requires=[
        "python-docx>=1.1.0",
        "lxml>=5.0.0",
        "pywin32>=306; sys_platform == 'win32'",
    ],
    entry_points={
        "console_scripts": [
            "sto=main:main",
            "cto=main:main",
            "sto-format=main:main",
        ]
    },
    python_requires=">=3.8",
)
