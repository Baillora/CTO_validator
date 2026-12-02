"""Точка входа консольной сборки."""
import sys

from main import run_cli


if __name__ == '__main__':
    run_cli(sys.argv[1:], console_only=True)
