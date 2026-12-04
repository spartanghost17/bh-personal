"""Bounded retries for transient Windows sharing locks on migration handoff files."""

from __future__ import annotations

import json
import time
from pathlib import Path
from typing import Any


def _sharing_lock(error: OSError) -> bool:
    return isinstance(error, PermissionError) or getattr(error, "winerror", None) in {32, 33}


def _retry(operation, attempts: int = 25) -> Any:
    for attempt in range(attempts):
        try:
            return operation()
        except OSError as error:
            if not _sharing_lock(error) or attempt == attempts - 1:
                raise
            time.sleep(min(0.1 * 1.5 ** attempt, 0.5))


def read_text_with_retry(path: Path) -> str:
    path = Path(path)
    return _retry(lambda: path.read_text(encoding="utf-8"))


def read_json_with_retry(path: Path) -> Any:
    return json.loads(read_text_with_retry(path))


def replace_with_retry(source: Path, destination: Path) -> None:
    source, destination = Path(source), Path(destination)
    _retry(lambda: source.replace(destination))
