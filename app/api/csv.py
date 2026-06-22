from fastapi import APIRouter, File, UploadFile
from fastapi.responses import FileResponse

from app.core.config import settings
from app.schemas.csv import (
    CsvCreateRequest,
    CsvDeleteResponse,
    CsvFileInfo,
    CsvFileResponse,
    CsvRowMutationResponse,
    CsvRowRequest,
    CsvRowsResponse,
)
from app.services import csv_service as svc

router = APIRouter(prefix="/csv", tags=["csv"])


def download_url(file_id: str) -> str:
    return f"{settings.api_prefix}/csv/files/{file_id}/download"


@router.post("/files", response_model=CsvFileResponse, operation_id="create_csv_file")
def create_csv(payload: CsvCreateRequest):
    """Create a UTF-8 CSV file from JSON headers and rows."""
    file_id, filename = svc.create_csv(payload.filename, payload.headers, payload.rows)
    return {"file_id": file_id, "filename": filename, "download_url": download_url(file_id)}


@router.get("/files", response_model=list[CsvFileInfo], operation_id="list_csv_files")
def list_csv_files():
    """List the CSV files currently stored by this tool server."""
    return svc.list_csv_files()


@router.post("/files/upload", response_model=CsvFileResponse, operation_id="upload_csv_file")
async def upload_csv(file: UploadFile = File(...)):
    """Upload an existing UTF-8 encoded .csv file."""
    file_id, filename = await svc.upload_csv(file)
    return {"file_id": file_id, "filename": filename, "download_url": download_url(file_id)}


@router.get("/files/{file_id}/download", operation_id="download_csv_file")
def download_csv(file_id: str):
    """Download a stored CSV file using its file_id."""
    return FileResponse(
        path=svc.require_csv_path(file_id),
        filename=svc.read_filename(file_id),
        media_type="text/csv; charset=utf-8",
    )


@router.delete("/files/{file_id}", response_model=CsvDeleteResponse, operation_id="delete_csv_file")
def delete_csv(file_id: str):
    """Permanently delete a stored CSV file."""
    svc.delete_csv(file_id)
    return {"ok": True, "file_id": file_id}


@router.get("/files/{file_id}/rows", response_model=CsvRowsResponse, operation_id="read_csv_rows")
def read_rows(file_id: str, start_row: int = 1, limit: int = 50):
    """Read up to 1000 rows. start_row is 1-based and includes the optional header row."""
    rows, total_rows = svc.read_rows(file_id, start_row, limit)
    return {"file_id": file_id, "start_row": start_row, "total_rows": total_rows, "rows": rows}


@router.post("/files/{file_id}/rows", response_model=CsvRowMutationResponse, operation_id="append_csv_row")
def append_row(file_id: str, payload: CsvRowRequest):
    """Append one row and return its 1-based row_index."""
    row_index = svc.append_row(file_id, payload.values)
    return {"ok": True, "file_id": file_id, "row_index": row_index}


@router.put(
    "/files/{file_id}/rows/{row_index}",
    response_model=CsvRowMutationResponse,
    operation_id="update_csv_row",
)
def update_row(file_id: str, row_index: int, payload: CsvRowRequest):
    """Replace an entire row at the given 1-based row_index."""
    svc.update_row(file_id, row_index, payload.values)
    return {"ok": True, "file_id": file_id, "row_index": row_index}


@router.delete(
    "/files/{file_id}/rows/{row_index}",
    response_model=CsvRowMutationResponse,
    operation_id="delete_csv_row",
)
def delete_row(file_id: str, row_index: int):
    """Delete the row at the given 1-based row_index."""
    svc.delete_row(file_id, row_index)
    return {"ok": True, "file_id": file_id, "row_index": row_index}
