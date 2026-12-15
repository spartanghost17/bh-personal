"""Locate the local input folder and resolve paths from saved migration runs."""

from pathlib import Path
import re


def source_root(project_root: Path) -> Path:
    preferred = project_root / "data-input"
    previous = project_root / "data"
    return previous if previous.is_dir() and not preferred.is_dir() else preferred


def source_relative_path(value: str | Path) -> Path | None:
    """Return the path under either input folder, including the source year."""
    parts = Path(str(value).replace("\\", "/")).parts
    for index, part in enumerate(parts[:-2]):
        if part.casefold() in {"data", "data-input"} and re.fullmatch(r"20\d{2}", parts[index + 1]):
            tail = parts[index + 1:]
            if ".." not in tail:
                return Path(*tail)
    return None


def local_source_path(value: str | Path, project_root: Path) -> Path:
    """Use the matching local source when a saved path is no longer available."""
    recorded = Path(value)
    if not recorded.is_file():
        relative = source_relative_path(value)
        if relative is not None:
            candidate = source_root(project_root) / relative
            if candidate.is_file():
                return candidate
    return recorded
