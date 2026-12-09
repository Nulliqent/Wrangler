from __future__ import annotations

import logging
import os
from pathlib import Path
from typing import Any

from fastapi import FastAPI, HTTPException, Request, status
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from backend.app.api.profiles import router as profiles_router
from backend.app.api.schemas import router as schemas_router
from backend.app.api.transform import router as transform_router
from backend.app.api.uploads import router as uploads_router
from backend.app.security.csp import ContentSecurityPolicyMiddleware
from backend.app.security.egress_guard import EGRESS_GUARD
from backend.app.security.egress_policy import EgressPolicy, parse_egress_policy
from backend.app.storage.db import SchemaRepository
from backend.app.storage.profiles import ProfileRepository
from backend.app.storage.uploads import UploadStore

MAX_REQUEST_BODY_BYTES = 25 * 1024 * 1024
_LIMITED_WRITE_METHODS = frozenset({"POST", "PUT", "PATCH"})


class _PayloadTooLargeError(Exception):
    """Raised when a bounded request stream exceeds MAX_REQUEST_BODY_BYTES."""


def _parse_content_length(headers: list[tuple[bytes, bytes]]) -> int | None:
    for key, raw_value in headers:
        if key.lower() == b"content-length":
            try:
                parsed = int(raw_value.decode("ascii"))
            except (UnicodeDecodeError, ValueError):
                return None
            return parsed if parsed >= 0 else None
    return None


async def _send_payload_too_large(scope: dict[str, Any], receive: Any, send: Any) -> None:
    response = JSONResponse(
        status_code=status.HTTP_413_CONTENT_TOO_LARGE,
        content={"detail": "Request body exceeds the 25 MiB limit."},
    )
    await response(scope, receive, send)


class _RequestSizeLimitMiddleware:
    def __init__(self, app: Any, max_bytes: int = MAX_REQUEST_BODY_BYTES) -> None:
        self.app = app
        self.max_bytes = max_bytes

    async def __call__(self, scope: dict[str, Any], receive: Any, send: Any) -> None:
        path = str(scope.get("path") or "")
        method = str(scope.get("method") or "").upper()
        is_api_write = (
            scope.get("type") == "http"
            and method in _LIMITED_WRITE_METHODS
            and (path == "/api" or path.startswith("/api/"))
        )
        if not is_api_write:
            await self.app(scope, receive, send)
            return

        content_length = _parse_content_length(scope.get("headers") or [])
        if content_length is not None and content_length > self.max_bytes:
            await _send_payload_too_large(scope, receive, send)
            return

        seen = 0

        async def bounded_receive() -> dict[str, Any]:
            nonlocal seen
            message = await receive()
            if message.get("type") == "http.request":
                seen += len(message.get("body") or b"")
                if seen > self.max_bytes:
                    raise _PayloadTooLargeError()
            return message

        try:
            await self.app(scope, bounded_receive, send)
        except _PayloadTooLargeError:
            await _send_payload_too_large(scope, receive, send)


def _resolve_static_file(static_root: Path, full_path: str) -> Path | None:
    if not full_path or "\x00" in full_path:
        return None
    try:
        candidate = (static_root / full_path).resolve()
        if (
            candidate != static_root
            and candidate.is_relative_to(static_root)
            and candidate.is_file()
        ):
            return candidate
    except (ValueError, OSError):
        return None
    return None


def _mount_static_spa(application: FastAPI, resolved_static: str) -> None:
    if not resolved_static:
        return
    static_path = Path(resolved_static)
    if not static_path.is_dir():
        return
    static_root = static_path.resolve()
    assets_dir = static_path / "assets"
    if assets_dir.is_dir():
        application.mount("/assets", StaticFiles(directory=str(assets_dir)), name="assets")

    index_file = static_path / "index.html"

    @application.get("/{full_path:path}")
    def serve_spa(full_path: str) -> FileResponse:
        if full_path == "api" or full_path.startswith("api/"):
            raise HTTPException(status_code=404, detail="API route not found.")
        candidate = _resolve_static_file(static_root, full_path)
        return FileResponse(str(candidate or index_file))


def _ensure_wrangler_log_handler() -> None:
    """Make `wrangler.*` INFO logs visible under uvicorn, which only configures its own loggers."""
    wrangler_logger = logging.getLogger("wrangler")
    if wrangler_logger.handlers:
        return
    handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("%(levelname)s:     %(name)s - %(message)s"))
    wrangler_logger.addHandler(handler)
    wrangler_logger.setLevel(logging.INFO)


def _install_egress_guard(policy: EgressPolicy | None) -> None:
    resolved = policy if policy is not None else parse_egress_policy(os.environ)
    EGRESS_GUARD.apply(resolved)
    logging.getLogger("wrangler.egress").info(resolved.describe())


def create_app(
    db_path: str | None = None,
    static_dir: str | None = None,
    upload_dir: str | None = None,
    upload_ttl_seconds: int = 86400,
    egress_policy: EgressPolicy | None = None,
) -> FastAPI:
    _ensure_wrangler_log_handler()
    _install_egress_guard(egress_policy)
    resolved_db = db_path or os.getenv("WRANGLER_DB_PATH", "/tmp/wrangler-dev.db")
    resolved_static = static_dir if static_dir is not None else os.getenv("WRANGLER_STATIC_DIR", "")
    resolved_upload_dir = upload_dir or os.getenv("WRANGLER_UPLOAD_DIR", "/tmp/wrangler")

    application = FastAPI(title="Wrangler API", version="0.1.0")
    application.state.schema_repo = SchemaRepository(resolved_db)
    application.state.profile_repo = ProfileRepository(resolved_db)
    application.state.upload_store = UploadStore(resolved_upload_dir, ttl_seconds=upload_ttl_seconds)

    application.add_middleware(_RequestSizeLimitMiddleware, max_bytes=MAX_REQUEST_BODY_BYTES)
    application.add_middleware(ContentSecurityPolicyMiddleware)

    @application.exception_handler(RecursionError)
    def handle_recursion_error(_request: Request, _exc: RecursionError) -> JSONResponse:
        return JSONResponse(
            status_code=status.HTTP_422_UNPROCESSABLE_CONTENT,
            content={"detail": "Sample JSON is too deeply nested."},
        )

    @application.get("/api/health")
    def health() -> dict[str, str]:
        return {"status": "ok"}

    application.include_router(schemas_router)
    application.include_router(profiles_router)
    application.include_router(uploads_router)
    application.include_router(transform_router)
    _mount_static_spa(application, resolved_static)
    return application


app = create_app()

