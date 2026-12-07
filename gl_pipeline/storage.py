"""
Where the mapping workbook and the published files are read from and written to.

Every other module goes through these functions and never opens those files directly, so moving to
SharePoint means adding a backend here (Microsoft Graph: download the workbook at the start, upload
the published files at the end) and setting GL_STORAGE=sharepoint. Nothing else changes.

Raw pulls (raw/, staging/) always stay on the data volume and are not handled here.
"""
from __future__ import annotations

import os
import tempfile
from contextlib import contextmanager
from pathlib import Path

import config


class LocalStorage:
    """Files on the data volume (/data in the container)."""

    # ----- mapping workbook -----
    @contextmanager
    def mapping_workbook(self):
        """Yields a local path to read the mapping workbook from."""
        path = Path(config.MAPPING_WORKBOOK_PATH)
        if not path.exists():
            raise FileNotFoundError(f"Mapping workbook not found: {path}")
        yield path

    def save_mapping_workbook(self, workbook) -> None:
        """Save an openpyxl workbook over the mapping workbook (used to fill its Changes sheet).
        Raises PermissionError if the file is open or locked."""
        _swap_in(Path(config.MAPPING_WORKBOOK_PATH), workbook.save)

    # ----- published files -----
    def write(self, name: str, write_fn) -> Path:
        """Write a published file. write_fn(tmp_path) writes the content; the file is then swapped in,
        so a reader never sees a half-written file."""
        path = config.PUBLISH_DIR / name
        _swap_in(path, write_fn)
        return path

    def append_line(self, name: str, header: list, row: list) -> None:
        """Append one CSV line to a published file (RunLog), writing the header first if the file is new."""
        import csv
        path = config.PUBLISH_DIR / name
        path.parent.mkdir(parents=True, exist_ok=True)
        new = not path.exists()
        with open(path, "a", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            if new:
                writer.writerow(header)
            writer.writerow(row)

    def read_bytes(self, name: str) -> bytes | None:
        """Content of a published file (e.g. to attach to the email), or None if it does not exist."""
        path = config.PUBLISH_DIR / name
        return path.read_bytes() if path.exists() else None

    def location(self, name: str = "") -> str:
        """Human-readable place of a published file, for notices and logs."""
        return str(config.PUBLISH_DIR / name)


def _swap_in(path: Path, write_fn) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=path.parent, prefix=f".{path.stem}.", suffix=path.suffix + ".tmp")
    os.close(fd)
    try:
        write_fn(tmp)
        os.replace(tmp, path)
    except Exception:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


_BACKENDS = {"local": LocalStorage}


def get_storage():
    try:
        return _BACKENDS[config.STORAGE_BACKEND]()
    except KeyError:
        raise ValueError(f"Unknown GL_STORAGE '{config.STORAGE_BACKEND}'. Available: {', '.join(_BACKENDS)}")
