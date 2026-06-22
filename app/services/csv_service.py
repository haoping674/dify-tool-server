import csv
import io
import os
import re
import tempfile
import uuid
from pathlib import Path
from typing import Any

from fastapi import HTTPException, UploadFile

from app.core.config import settings

_SAFE_NAME_RE = re.compile(r"[^\w.-]+", re.UNICODE)
_FILE_ID_RE = re.compile(r"[a-f0-9]{32}")


def sanitize_filename(filename: str) -> str:
    filename = Path(filename).name.strip() or "data.csv"
    filename = _SAFE_NAME_RE.sub("_", filename)
    if not filename.lower().endswith(".csv"):
        filename += ".csv"
    return filename


def csv_path(file_id: str) -> Path:
    if not _FILE_ID_RE.fullmatch(file_id):
        raise HTTPException(status_code=400, detail="Invalid file_id")
    return settings.storage_dir / f"{file_id}.csv"


def require_csv_path(file_id: str) -> Path:
    path = csv_path(file_id)
    if not path.exists():
        raise HTTPException(status_code=404, detail="CSV file not found")
    return path


def metadata_path(file_id: str) -> Path:
    return settings.storage_dir / f"{file_id}.csv.name"


def save_filename(file_id: str, filename: str) -> None:
    metadata_path(file_id).write_text(sanitize_filename(filename), encoding="utf-8")


def read_filename(file_id: str) -> str:
    meta = metadata_path(file_id)
    if meta.exists():
        return meta.read_text(encoding="utf-8").strip() or f"{file_id}.csv"
    return f"{file_id}.csv"


def _to_csv_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (str, int, float)):
        return str(value)
    raise HTTPException(status_code=400, detail="CSV values must be strings, numbers, booleans, or null")


def _normalize_rows(rows: list[list[Any]]) -> list[list[str]]:
    return [[_to_csv_value(value) for value in row] for row in rows]


def _read_rows(path: Path) -> list[list[str]]:
    try:
        with path.open("r", encoding="utf-8-sig", newline="") as file:
            return list(csv.reader(file))
    except UnicodeDecodeError as exc:
        raise HTTPException(status_code=400, detail="CSV file must use UTF-8 encoding") from exc
    except csv.Error as exc:
        raise HTTPException(status_code=400, detail=f"Invalid CSV file: {exc}") from exc


def _write_rows(path: Path, rows: list[list[str]]) -> None:
    settings.storage_dir.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(prefix=f".{path.stem}-", suffix=".tmp", dir=settings.storage_dir)
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as file:
            csv.writer(file, lineterminator="\n").writerows(rows)
        os.replace(temp_name, path)
    except Exception:
        Path(temp_name).unlink(missing_ok=True)
        raise


def create_csv(filename: str, headers: list[str] | None, rows: list[list[Any]]) -> tuple[str, str]:
    file_id = uuid.uuid4().hex
    clean_name = sanitize_filename(filename)
    all_rows: list[list[Any]] = []
    if headers:
        all_rows.append(headers)
    all_rows.extend(rows)
    _write_rows(csv_path(file_id), _normalize_rows(all_rows))
    save_filename(file_id, clean_name)
    return file_id, clean_name


async def upload_csv(file: UploadFile) -> tuple[str, str]:
    original_name = file.filename or "uploaded.csv"
    if Path(original_name).suffix.lower() != ".csv":
        raise HTTPException(status_code=400, detail="Only .csv files are supported")

    raw = await file.read()
    max_bytes = settings.max_upload_mb * 1024 * 1024
    if len(raw) > max_bytes:
        raise HTTPException(status_code=413, detail=f"File too large. Max {settings.max_upload_mb} MB")

    try:
        text = raw.decode("utf-8-sig")
        rows = list(csv.reader(io.StringIO(text, newline="")))
    except (UnicodeDecodeError, csv.Error) as exc:
        raise HTTPException(status_code=400, detail=f"Invalid UTF-8 CSV file: {exc}") from exc

    file_id = uuid.uuid4().hex
    clean_name = sanitize_filename(original_name)
    _write_rows(csv_path(file_id), rows)
    save_filename(file_id, clean_name)
    return file_id, clean_name


def list_csv_files() -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    paths = sorted(settings.storage_dir.glob("*.csv"), key=lambda path: path.stat().st_mtime, reverse=True)
    for path in paths:
        stat = path.stat()
        items.append({
            "file_id": path.stem,
            "filename": read_filename(path.stem),
            "size_bytes": stat.st_size,
            "modified_at": stat.st_mtime,
        })
    return items


def delete_csv(file_id: str) -> None:
    require_csv_path(file_id).unlink()
    metadata_path(file_id).unlink(missing_ok=True)


def read_rows(file_id: str, start_row: int, limit: int) -> tuple[list[list[str]], int]:
    if start_row < 1 or limit < 1 or limit > 1000:
        raise HTTPException(status_code=400, detail="start_row must be >= 1 and limit must be 1..1000")
    rows = _read_rows(require_csv_path(file_id))
    return rows[start_row - 1:start_row - 1 + limit], len(rows)


def append_row(file_id: str, values: list[Any]) -> int:
    path = require_csv_path(file_id)
    rows = _read_rows(path)
    rows.append(_normalize_rows([values])[0])
    _write_rows(path, rows)
    return len(rows)


def update_row(file_id: str, row_index: int, values: list[Any]) -> None:
    if row_index < 1:
        raise HTTPException(status_code=400, detail="row_index must be >= 1")
    path = require_csv_path(file_id)
    rows = _read_rows(path)
    if row_index > len(rows):
        raise HTTPException(status_code=404, detail="Row not found")
    rows[row_index - 1] = _normalize_rows([values])[0]
    _write_rows(path, rows)


def delete_row(file_id: str, row_index: int) -> None:
    if row_index < 1:
        raise HTTPException(status_code=400, detail="row_index must be >= 1")
    path = require_csv_path(file_id)
    rows = _read_rows(path)
    if row_index > len(rows):
        raise HTTPException(status_code=404, detail="Row not found")
    del rows[row_index - 1]
    _write_rows(path, rows)
