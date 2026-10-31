"""Запуск четырёх проверок Word с диагностикой и сохранением DOCX: Windows only."""
import argparse
import contextlib
import os
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def main():
    parser = argparse.ArgumentParser(description='Проверки Microsoft Word с логом и сохранением тестовых документов')
    parser.add_argument('--output', default=str(ROOT / 'word-test-results'), help='Папка для лога и DOCX')
    parser.add_argument('--test', action='append', metavar='NAME',
                        help='Запустить только указанный метод теста Word (можно повторить)')
    args = parser.parse_args()
    if sys.platform != 'win32':
        parser.error('Нужны Windows и установленный настольный Microsoft Word')
    from sto import config as cfg
    from sto.colors import enable_ansi_support, strip_ansi
    enable_ansi_support()
    cfg.DEBUG_MODE = True
    os.environ['STO_WORD_INTEGRATION'] = '1'
    folder = Path(args.output).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    os.environ['STO_WORD_TEST_ARTIFACTS'] = str(folder)
    log_path = folder / 'tests-word-debug.log'
    console = sys.stdout
    with log_path.open('w', encoding='utf-8') as log:
        class Tee:
            def write(self, value):
                console.write(value)
                log.write(strip_ansi(value))
                self.flush()
                return len(value)
            def flush(self):
                console.flush()
                log.flush()
            def isatty(self):
                return False
        tee = Tee()
        with contextlib.redirect_stdout(tee), contextlib.redirect_stderr(tee):
            print(f'СТО {cfg.VERSION}; Python {sys.version}')
            print(f'Лог и тестовые DOCX: {folder}')
            if args.test:
                names = ['tests.test_word_integration.WordIntegrationTests.' + name for name in args.test]
            else:
                names = ['tests.test_word_integration']
            suite = unittest.defaultTestLoader.loadTestsFromNames(names)
            result = unittest.TextTestRunner(stream=tee, verbosity=2).run(suite)
    print(f'Лог сохранён: {log_path}')
    return 0 if result.wasSuccessful() else 1


if __name__ == '__main__':
    raise SystemExit(main())
