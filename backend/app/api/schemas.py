from __future__ import annotations

from typing import Any

from fastapi import APIRouter, HTTPException, Request, Response, status
from pydantic import BaseModel, Field, field_validator

from backend.app.api.common_schemas import TargetFieldDTO
from backend.app.mapping.infer import MAX_INFERRED_FIELDS, infer_fields_from_sample
from backend.app.storage.db import SchemaRepository


class TargetSchemaWriteDTO(BaseModel):
    name: str = Field(..., min_length=1)
    fields: list[TargetFieldDTO] = Field(default_factory=list, max_length=MAX_INFERRED_FIELDS)

    @field_validator("name")
    @classmethod
    def validate_name(cls, value: str) -> str:
        cleaned = value.strip()
        if not cleaned:
            raise ValueError("Target Schema name cannot be empty.")
        return cleaned


class TargetSchemaDTO(TargetSchemaWriteDTO):
    id: str
    created_at: str
    updated_at: str


class InferSchemaRequestDTO(BaseModel):
    sample: Any


class InferSchemaResponseDTO(BaseModel):
    fields: list[TargetFieldDTO]


router = APIRouter(prefix="/api/schemas", tags=["schemas"])


def _repo(request: Request) -> SchemaRepository:
    return request.app.state.schema_repo


@router.get("", response_model=list[TargetSchemaDTO])
def list_schemas(request: Request) -> list[dict[str, Any]]:
    return _repo(request).list_schemas()


@router.post("", response_model=TargetSchemaDTO, status_code=status.HTTP_201_CREATED)
def create_schema(payload: TargetSchemaWriteDTO, request: Request) -> dict[str, Any]:
    return _repo(request).create_schema(
        name=payload.name,
        fields=[f.model_dump() for f in payload.fields],
    )


@router.post("/infer", response_model=InferSchemaResponseDTO)
def infer_schema(payload: InferSchemaRequestDTO) -> dict[str, Any]:
    try:
        fields = infer_fields_from_sample(payload.sample)
    except (ValueError, RecursionError) as exc:
        detail = "Sample JSON is too deeply nested." if isinstance(exc, RecursionError) else str(exc)
        raise HTTPException(status_code=status.HTTP_422_UNPROCESSABLE_CONTENT, detail=detail) from exc
    return {"fields": fields}


@router.get("/{schema_id}", response_model=TargetSchemaDTO)
def get_schema(schema_id: str, request: Request) -> dict[str, Any]:
    schema = _repo(request).get_schema(schema_id)
    if not schema:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Target Schema not found.")
    return schema


@router.put("/{schema_id}", response_model=TargetSchemaDTO)
def update_schema(schema_id: str, payload: TargetSchemaWriteDTO, request: Request) -> dict[str, Any]:
    updated = _repo(request).update_schema(
        schema_id=schema_id,
        name=payload.name,
        fields=[f.model_dump() for f in payload.fields],
    )
    if not updated:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Target Schema not found.")
    return updated


@router.delete("/{schema_id}", status_code=status.HTTP_204_NO_CONTENT)
def delete_schema(schema_id: str, request: Request) -> Response:
    deleted = _repo(request).delete_schema(schema_id)
    if not deleted:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Target Schema not found.")
    return Response(status_code=status.HTTP_204_NO_CONTENT)
