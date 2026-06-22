from typing import Any

from pydantic import BaseModel, Field


class CsvCreateRequest(BaseModel):
    filename: str = Field(default="data.csv", description="CSV filename. .csv will be appended if omitted.")
    headers: list[str] | None = Field(default=None, description="Optional header row")
    rows: list[list[Any]] = Field(default_factory=list, description="Optional initial rows")


class CsvFileResponse(BaseModel):
    file_id: str
    filename: str
    download_url: str


class CsvFileInfo(BaseModel):
    file_id: str
    filename: str
    size_bytes: int
    modified_at: float


class CsvRowRequest(BaseModel):
    values: list[Any] = Field(description="Values for one CSV row")


class CsvRowsResponse(BaseModel):
    file_id: str
    start_row: int
    total_rows: int
    rows: list[list[str]]


class CsvDeleteResponse(BaseModel):
    ok: bool
    file_id: str


class CsvRowMutationResponse(CsvDeleteResponse):
    row_index: int
