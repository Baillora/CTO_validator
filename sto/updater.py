"""Проверка публичного GitHub-релиза; установка обновлений не выполняется."""
from dataclasses import dataclass
import json
import re
import threading
import time
from typing import Callable, Optional, Tuple
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from . import config as cfg
from .colors import debug, debug_exception

API_URL = 'https://api.github.com/repos/Baillora/CTO_validator/releases/latest'
RELEASES_URL = 'https://github.com/Baillora/CTO_validator/releases'
RELEASE_URL = f'{RELEASES_URL}/latest'
TAG_URL = f'{RELEASES_URL}/tag/'
TIMEOUT = 4


def parse_version_tuple(v_str: str) -> Tuple[int, ...]:
    """Числовые версии проекта, включая четвертую компоненту (v1.3.3.2).

    Неизвестный формат не превращаем молча в нулевую версию.
    """
    if not isinstance(v_str, str) or not re.fullmatch(r'v?\d+(?:\.\d+)*', v_str.strip(), re.ASCII):
        raise ValueError(f'Неподдерживаемая версия: {v_str!r}')
    return tuple(int(part) for part in v_str.strip().lstrip('v').split('.'))


def is_newer_version(latest: str, current: str) -> bool:
    new, old = parse_version_tuple(latest), parse_version_tuple(current)
    debug(f'Версии: latest={new}, current={old}')
    count = max(len(new), len(old))
    return new + (0,) * (count - len(new)) > old + (0,) * (count - len(old))


@dataclass(frozen=True)
class UpdateInfo:
    latest_version: str
    html_url: str
    newer: bool


def check_for_updates(current_version: Optional[str] = None) -> Optional[UpdateInfo]:
    """None означает недоступность проверки, а не актуальную версию."""
    for endpoint, label, accept in (
        (API_URL, 'GitHub API', 'application/vnd.github+json'),
        (RELEASE_URL, 'Страница релиза GitHub', 'text/html'),
    ):
        started = time.monotonic()
        debug(f'Проверка обновлений: GET {endpoint}, timeout={TIMEOUT} с')
        try:
            request = Request(endpoint, headers={'User-Agent': 'CTO-Validator-CLI', 'Accept': accept})
            with urlopen(request, timeout=TIMEOUT) as response:
                debug(f'{label}: HTTP {response.status}')
                if endpoint == API_URL:
                    release = json.loads(response.read(1024 * 1024).decode('utf-8'))
                    tag = release['tag_name']
                    url = release.get('html_url')
                else:
                    url = response.geturl()
                    if not isinstance(url, str) or not url.startswith(TAG_URL):
                        raise ValueError('GitHub не перенаправил запрос на страницу тега')
                    tag = url[len(TAG_URL):]
            newer = is_newer_version(tag, current_version or cfg.VERSION)
            if url != TAG_URL + tag:
                url = RELEASE_URL
            return UpdateInfo(tag, url, newer)
        except HTTPError as error:
            debug(f'{label}: HTTP {error.code}')
            debug_exception()
        except (URLError, OSError, ValueError, KeyError, TypeError) as error:
            debug(f'{label}: {type(error).__name__}: {error}')
            debug_exception()
        finally:
            debug(f'{label}: время отклика {time.monotonic() - started:.3f} с')
    return None


def start_update_check(on_update: Callable[[UpdateInfo], None]) -> threading.Thread:
    """Проверка не блокирует ввод и не удерживает процесс при выходе из меню."""
    def worker():
        try:
            result = check_for_updates()
            if result is not None and result.newer:
                on_update(result)
        except Exception:
            debug_exception()

    thread = threading.Thread(target=worker, name='sto-update-check', daemon=True)
    thread.start()
    return thread
