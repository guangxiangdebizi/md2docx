FROM python:3.13.3-slim-bookworm
ARG PANDOC_VERSION=3.7.0.2
ARG TARGETARCH=amd64
RUN apt-get update && apt-get install -y --no-install-recommends ca-certificates curl \
    && curl -fsSL --retry 2 "https://github.com/jgm/pandoc/releases/download/${PANDOC_VERSION}/pandoc-${PANDOC_VERSION}-linux-${TARGETARCH}.tar.gz" \
       | tar -xz --strip-components=1 -C /usr/local \
    && apt-get purge -y curl && apt-get autoremove -y && rm -rf /var/lib/apt/lists/*
WORKDIR /app
COPY pyproject.toml README.md LICENSE requirements.lock ./
COPY md2docx ./md2docx
RUN pip install --no-cache-dir -r requirements.lock && pip install --no-cache-dir --no-deps . \
    && useradd --create-home app \
    && mkdir -p /app/output /app/input && chown -R app:app /app/output /app/input
USER app
ENV MCP_TRANSPORT=http PORT=8000 INPUT_DIR=/app/input OUTPUT_DIR=/app/output
EXPOSE 8000
CMD ["md2docx-mcp"]
