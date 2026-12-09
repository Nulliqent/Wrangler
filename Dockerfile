# Stage 1: Build React + Vite frontend
FROM node:26-alpine AS frontend-build
WORKDIR /app/frontend
COPY frontend/package.json frontend/package-lock.json* ./
RUN npm ci
COPY frontend/ ./
RUN npm run build

# Stage 2: Python FastAPI backend + static frontend
FROM python:3.14-slim AS runtime
WORKDIR /app

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    WRANGLER_DB_PATH=/data/wrangler.db \
    WRANGLER_UPLOAD_DIR=/tmp/wrangler \
    WRANGLER_STATIC_DIR=/app/static \
    WRANGLER_EGRESS_GUARD=on

COPY backend/requirements.txt ./backend/requirements.txt
RUN pip install --no-cache-dir -r backend/requirements.txt

COPY backend/ ./backend/
COPY --from=frontend-build /app/frontend/dist ./static

RUN mkdir -p /data /tmp/wrangler

EXPOSE 8000
# Plain asyncio loop: uvloop connects inside libuv and would bypass the egress guard (ADR-0005).
CMD ["uvicorn", "backend.app.main:app", "--host", "0.0.0.0", "--port", "8000", "--loop", "asyncio"]
