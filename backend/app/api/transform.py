from __future__ import annotations

import json
from typing import Any, Literal, Optional

from fastapi import APIRouter, HTTPException, Request, Response, status
from pydantic import BaseModel, Field

from backend.app.api.cleanup_schemas import (
    MergeFillRulesDTO,
    RowIgnoreRulesDTO,
)
from backend.app.api.common_schemas import TargetFieldDTO
from backend.app.excel.reader import InvalidWorkbookError, read_table_rows_with_cleanup
from backend.app.mapping.engine import (
    FieldMappingRule,
    TargetFieldSpec,
    build_field_error_summary,
    transform_table_rows_detailed,
)
from backend.app.storage.uploads import UploadStore


class TableTransformInputDTO(BaseModel):
    upload_id: str = Field(..., min_length=1)
    source_file: Optional[str] = None
    sheet: str = Field(..., min_length=1)
    header_row: int = Field(default=1, ge=1)
    mappings: list[FieldMappingRule] = Field(default_factory=list)
    merge_rules: Optional[MergeFillRulesDTO] = None
    ignore_rules: Optional[RowIgnoreRulesDTO] = None


class TransformPreviewRequestDTO(BaseModel):
    schema_id: Optional[str] = None
    fields: Optional[list[TargetFieldDTO]] = None
    tables: list[TableTransformInputDTO] = Field(default_factory=list)
    page: int = Field(default=1, ge=1)
    page_size: int = Field(default=25, ge=1, le=500)
    only_errors: bool = False


class TransformExportRequestDTO(BaseModel):
    schema_id: Optional[str] = None
    fields: Optional[list[TargetFieldDTO]] = None
    tables: list[TableTransformInputDTO] = Field(default_factory=list)
    mode: Literal["skip_invalid", "fallback"] = "fallback"
    pretty: bool = True


class TransformErrorDTO(BaseModel):
    table_id: str
    upload_id: str
    source_file: Optional[str] = None
    sheet: str
    row_number: int
    target_path: str
    message: str
    raw_value: Any = None


class PreviewRowMetaDTO(BaseModel):
    table_id: str
    upload_id: str
    source_file: str
    sheet: str
    row_number: int
    is_valid: bool
    errors: list[TransformErrorDTO]


class FieldErrorSummaryDTO(BaseModel):
    count: int
    sample_raw_value: Any = None
    sample_message: str


class IgnoredRowDTO(BaseModel):
    table_id: str
    upload_id: str
    source_file: str
    sheet: str
    row_number: int
    reason_type: Literal["manual", "column_rule", "blank", "horizontal_merge"]
    reason_label: str
    rule_column: Optional[str] = None
    rule_value: Optional[str] = None
    raw_values: dict[str, Any] = Field(default_factory=dict)


class TransformPreviewResponseDTO(BaseModel):
    records: list[dict[str, Any]]
    row_meta: list[PreviewRowMetaDTO]
    total_rows: int
    valid_rows: int
    invalid_rows: int
    ignored_count: int = 0
    ignored_rows: list[IgnoredRowDTO] = Field(default_factory=list)
    filtered_total: int
    page: int
    page_size: int
    errors: list[TransformErrorDTO]
    field_error_summary: dict[str, FieldErrorSummaryDTO]


router = APIRouter(prefix="/api/transform", tags=["transform"])


def _resolve_target_fields(
    schema_id: Optional[str],
    fields: Optional[list[TargetFieldDTO]],
    request: Request,
) -> list[TargetFieldSpec]:
    if fields is not None:
        return [TargetFieldSpec(**f.model_dump()) for f in fields]
    if schema_id:
        schema = request.app.state.schema_repo.get_schema(schema_id)
        if not schema:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="Target Schema not found.",
            )
        return [TargetFieldSpec(**f) for f in schema["fields"]]
    raise HTTPException(
        status_code=status.HTTP_422_UNPROCESSABLE_CONTENT,
        detail="Either schema_id or fields must be provided.",
    )


def _transform_single_table(
    table: TableTransformInputDTO,
    target_fields: list[TargetFieldSpec],
    upload_store: UploadStore,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    path = upload_store.get_path(table.upload_id)
    if path is None:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail=f"Source File '{table.upload_id}' not found or expired.",
        )
    try:
        _, rows, ignored = read_table_rows_with_cleanup(
            path,
            sheet_name=table.sheet,
            header_row=table.header_row,
            merge_rules=table.merge_rules.model_dump() if table.merge_rules else None,
            ignore_rules=table.ignore_rules.model_dump() if table.ignore_rules else None,
        )
    except KeyError as exc:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail=str(exc)) from exc
    except (InvalidWorkbookError, ValueError) as exc:
        raise HTTPException(status_code=status.HTTP_422_UNPROCESSABLE_CONTENT, detail=str(exc)) from exc

    table_id = f"{table.upload_id}::{table.sheet}"
    source_file = table.source_file or table.upload_id
    table_ignored = [
        {
            "table_id": table_id,
            "upload_id": table.upload_id,
            "source_file": source_file,
            "sheet": table.sheet,
            **item,
        }
        for item in ignored
    ]
    table_rows, table_errors = transform_table_rows_detailed(
        upload_id=table.upload_id,
        source_file=table.source_file,
        sheet=table.sheet,
        fields=target_fields,
        mappings=table.mappings,
        rows=rows,
    )
    return table_rows, table_errors, table_ignored


def _run_tables_transform(
    tables: list[TableTransformInputDTO],
    target_fields: list[TargetFieldSpec],
    request: Request,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    upload_store = request.app.state.upload_store
    combined_rows: list[dict[str, Any]] = []
    combined_errors: list[dict[str, Any]] = []
    combined_ignored: list[dict[str, Any]] = []

    for table in tables:
        table_rows, table_errors, table_ignored = _transform_single_table(
            table, target_fields, upload_store
        )
        combined_rows.extend(table_rows)
        combined_errors.extend(table_errors)
        combined_ignored.extend(table_ignored)

    return combined_rows, combined_errors, combined_ignored


@router.post("/preview", response_model=TransformPreviewResponseDTO)
def preview_transform(payload: TransformPreviewRequestDTO, request: Request) -> dict[str, Any]:
    target_fields = _resolve_target_fields(payload.schema_id, payload.fields, request)
    combined_rows, combined_errors, combined_ignored = _run_tables_transform(
        payload.tables, target_fields, request
    )

    total_rows = len(combined_rows)
    valid_rows = sum(1 for item in combined_rows if item["is_valid"])
    invalid_rows = total_rows - valid_rows

    filtered_rows = [
        item for item in combined_rows if (not payload.only_errors or not item["is_valid"])
    ]
    filtered_total = len(filtered_rows)

    start = (payload.page - 1) * payload.page_size
    end = start + payload.page_size
    paged_rows = filtered_rows[start:end]
    paged_errors = [err for item in paged_rows for err in item["errors"]]

    return {
        "records": [item["record"] for item in paged_rows],
        "row_meta": [
            {
                "table_id": item["table_id"],
                "upload_id": item["upload_id"],
                "source_file": item["source_file"],
                "sheet": item["sheet"],
                "row_number": item["row_number"],
                "is_valid": item["is_valid"],
                "errors": item["errors"],
            }
            for item in paged_rows
        ],
        "total_rows": total_rows,
        "valid_rows": valid_rows,
        "invalid_rows": invalid_rows,
        "ignored_count": len(combined_ignored),
        "ignored_rows": combined_ignored[:500],
        "filtered_total": filtered_total,
        "page": payload.page,
        "page_size": payload.page_size,
        "errors": paged_errors,
        "field_error_summary": build_field_error_summary(combined_errors),
    }


@router.post("/export")
def export_transform(payload: TransformExportRequestDTO, request: Request) -> Response:
    target_fields = _resolve_target_fields(payload.schema_id, payload.fields, request)
    combined_rows, _, combined_ignored = _run_tables_transform(
        payload.tables, target_fields, request
    )

    if payload.mode == "skip_invalid":
        exported_records = [item["record"] for item in combined_rows if item["is_valid"]]
        skipped_rows = len(combined_rows) - len(exported_records)
    else:
        exported_records = [item["record"] for item in combined_rows]
        skipped_rows = 0

    if payload.pretty:
        body = json.dumps(exported_records, indent=2, ensure_ascii=False)
    else:
        body = json.dumps(exported_records, separators=(",", ":"), ensure_ascii=False)

    return Response(
        content=body,
        media_type="application/json",
        headers={
            "X-Total-Records": str(len(exported_records)),
            "X-Skipped-Rows": str(skipped_rows),
            "X-Ignored-Rows": str(len(combined_ignored)),
        },
    )
