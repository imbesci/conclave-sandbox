# sandbox-mcp and the reaper. Build from the folder holding both repos (shared packages come from conclave-core):
#   docker build -f conclave-sandbox/Dockerfile -t conclave-sandbox-mcp .
FROM python:3.13-slim AS build
COPY --from=ghcr.io/astral-sh/uv:0.9 /uv /bin/uv
ENV UV_LINK_MODE=copy UV_COMPILE_BYTECODE=1
WORKDIR /src/conclave-sandbox
COPY conclave-core/packages /src/conclave-core/packages
COPY conclave-core/services /src/conclave-core/services
COPY conclave-sandbox/pyproject.toml conclave-sandbox/uv.lock ./
COPY conclave-sandbox/services services
RUN uv sync --frozen --no-default-groups --all-packages --no-editable

FROM python:3.13-slim
RUN useradd --uid 10001 --create-home conclave
COPY --from=build --chown=conclave /src/conclave-sandbox/.venv /app/.venv
WORKDIR /app
ENV PATH=/app/.venv/bin:$PATH PYTHONUNBUFFERED=1 HOST=0.0.0.0
USER 10001
EXPOSE 8080
CMD ["sandbox-mcp"]
