from __future__ import annotations

from typing import Any, Optional

from fastapi import APIRouter, Depends, File, HTTPException, Query, Request, Response, UploadFile, status
from pydantic import BaseModel, Field

from backend.app.excel.reader import InvalidWorkbookError, inspect_workbook_bytes, preview_sheet
from backend.app.storage.uploads import UploadStore

MAX_XLSX_UPLOAD_BYTES = 25 * 1024 * 1024
UPLOAD_CHUNK_BYTES = 1024 * 1024


async def _read_bounded(file: UploadFile) -> bytes:
    chunks: list[bytes] = []
    total = 0
    while chunk := await file.read(UPLOAD_CHUNK_BYTES):
        total += len(chunk)
        if total > MAX_XLSX_UPLOAD_BYTES:
            raise HTTPException(
                status_code=status.HTTP_413_CONTENT_TOO_LARGE,
                detail="Source File exceeds the 25 MiB upload limit.",
            )
        chunks.append(chunk)
    return b"".join(chunks)


class SheetSummaryDTO(BaseModel):
    name: str
    row_count: int


class UploadResponseDTO(BaseModel):
    upload_id: str
    filename: str
    sheets: list[SheetSummaryDTO]


class RawRowDTO(BaseModel):
    row_number: int
    cells: list[Any]


class MergedRegionDTO(BaseModel):
    id: str
    min_row: int
    max_row: int
    min_col: int
    max_col: int
    direction: str
    anchor_value: Any = None
    column_header: Optional[str] = None


class SheetPreviewDTO(BaseModel):
    upload_id: str
    sheet: str
    header_row: int
    headers: list[str]
    raw_rows: list[RawRowDTO]
    total_rows: int
    total_sheet_rows: int = 0
    page: int = 1
    page_size: int = 50
    merged_regions: list[MergedRegionDTO] = Field(default_factory=list)


class SheetPreviewQuery:
    def __init__(
        self,
        header_row: int = Query(default=1, ge=1),
        page: int = Query(default=1, ge=1),
        page_size: int = Query(default=50, ge=1, le=200),
    ) -> None:
        self.header_row = header_row
        self.page = page
        self.page_size = page_size


router = APIRouter(prefix="/api/uploads", tags=["uploads"])


def _store(request: Request) -> UploadStore:
    return request.app.state.upload_store


@router.post("", response_model=UploadResponseDTO, status_code=status.HTTP_201_CREATED)
async def upload_source_file(request: Request, file: UploadFile = File(...)) -> dict[str, Any]:
    filename = (file.filename or "").strip()
    if not filename.lower().endswith(".xlsx"):
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Only .xlsx Source Files are supported.",
        )

    content = await _read_bounded(file)
    try:
        sheets = inspect_workbook_bytes(content)
    except InvalidWorkbookError as exc:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_CONTENT,
            detail=str(exc),
        ) from exc

    upload_id, _ = _store(request).save(content)
    return {
        "upload_id": upload_id,
        "filename": filename,
        "sheets": sheets,
    }


@router.delete("/{upload_id}", status_code=status.HTTP_204_NO_CONTENT)
def delete_source_file(upload_id: str, request: Request) -> Response:
    deleted = _store(request).delete(upload_id)
    if not deleted:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail="Source File not found.",
        )
    return Response(status_code=status.HTTP_204_NO_CONTENT)


@router.get("/{upload_id}/sheets/{sheet}/preview", response_model=SheetPreviewDTO)
def get_sheet_preview(
    upload_id: str,
    sheet: str,
    request: Request,
    query: SheetPreviewQuery = Depends(),
) -> dict[str, Any]:
    path = _store(request).get_path(upload_id)
    if path is None:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail="Source File not found or expired.",
        )

    try:
        preview = preview_sheet(
            path,
            sheet_name=sheet,
            header_row=query.header_row,
            page=query.page,
            page_size=query.page_size,
        )
    except KeyError as exc:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail=str(exc),
        ) from exc
    except (InvalidWorkbookError, ValueError) as exc:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_CONTENT,
            detail=str(exc),
        ) from exc

    return {"upload_id": upload_id, **preview}
