from setuptools import setup, find_packages

setup(
    name="sto-validator",
    version="1.0.0",
    description="Автоматический нормоконтроль и форматирование DOCX по СТО 7.5.04–2019 (СибГУ)",
    author="Baillora",
    packages=find_packages(),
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
