from setuptools import setup, find_packages

setup(
    name="sibau-sto-formatter",
    version="2.0.0",
    description="Автоматический нормоконтролер и форматер DOCX по СТО 7.5.04–2019 (СибГУ)",
    author="Baillora",
    py_modules=["main", "formatter", "validator", "classifier", "typography", "xml_helpers", "sto_config"],
    install_requires=[
        "python-docx>=1.1.0",
        "lxml>=5.0.0"
    ],
    entry_points={
        "console_scripts": [
            "sto=main:main",
            "sto-format=main:main"
        ]
    },
    python_requires=">=3.8",
)
