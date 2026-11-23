"""Official Python SDK high-level MCP server (FastMCP renamed MCPServer in v2)."""

from __future__ import annotations

import functools
import logging
import os
import re
import sys
import threading
from pathlib import Path
from typing import Annotated, Literal

import anyio
from mcp.server import MCPServer
from mcp.server.mcpserver.tools import Tool
from mcp.types import CallToolResult, ResourceLink, TextContent, ToolAnnotations
from pydantic import BaseModel, ConfigDict, Field
from starlette.requests import Request
from starlette.responses import FileResponse, JSONResponse

from . import __version__, core

LOG = logging.getLogger(__name__)


class ImageAttachment(BaseModel):
    model_config = ConfigDict(extra="forbid")
    name: str = Field(description="Relative image target as used in Markdown, e.g. figures/loss.png")
    path: str | None = Field(default=None, description="Existing image in INPUT_DIR or a returned artifact path")
    data_base64: str | None = Field(default=None, description="Raw base64 image bytes, mutually exclusive with path")


class Artifact(BaseModel):
    id: str
    name: str
    path: str
    downloadUrl: str | None = None
    bytes: int
    sha256: str


class Warning(BaseModel):
    code: str
    message: str


class Failure(BaseModel):
    code: str
    field: str
    message: str
    retryable: bool
    retry_after_s: int | None = None


class Result(BaseModel):
    ok: bool
    summary: str
    artifacts: dict[str, Artifact] = Field(default_factory=dict)
    counts: dict[str, int] = Field(default_factory=dict)
    template: str | None = None
    templates: list[dict] | None = None
    assets: list[Artifact] = Field(default_factory=list)
    text: str | None = None
    preview: str | None = None
    truncated: bool = False
    warnings: list[Warning] = Field(default_factory=list)
    fallback: str | None = None
    error: Failure | None = None


def message(data: dict) -> CallToolResult:
    validated = Result.model_validate(data).model_dump(mode="json", exclude_none=True)
    content = [TextContent(type="text", text=data["summary"])]
    for artifact in data.get("artifacts", {}).values():
        if artifact.get("downloadUrl"):
            content.append(ResourceLink(type="resource_link", name=artifact["name"], uri=artifact["downloadUrl"]))
    return CallToolResult(content=content, structured_content=validated, is_error=not data["ok"])


def resolve_input(path: str) -> str:
    input_root = Path(os.environ.get("INPUT_DIR", ".")).resolve()
    candidate = Path(path)
    candidate = (candidate if candidate.is_absolute() else input_root / candidate).resolve()
    roots = [input_root, core.ArtifactStore().root]
    if not any(candidate.is_relative_to(root) for root in roots):
        raise core.ConversionError("INPUT_OUTSIDE_ROOT", "Input must be inside INPUT_DIR or OUTPUT_DIR.", "input_path")
    return str(candidate)


def build_server() -> MCPServer:
    capacity = int(os.environ.get("MAX_CONCURRENCY", "2"))
    if not 1 <= capacity <= 16:
        raise ValueError("MAX_CONCURRENCY must be between 1 and 16")
    gate = threading.BoundedSemaphore(capacity)

    def execute(operation, **kwargs):
        if not gate.acquire(blocking=False):
            return message({"ok": False, "summary": "Server is busy; retry in 2 seconds.",
                            "error": {"code": "BUSY", "field": "request", "message": "Conversion capacity reached.",
                                      "retryable": True, "retry_after_s": 2}})
        try:
            return message(operation(**kwargs))
        except core.ConversionError as exc:
            return message({"ok": False, "summary": str(exc), "error": {
                "code": exc.code, "field": exc.field, "message": str(exc),
                "retryable": exc.code in ("TIMEOUT", "PUBLISH_FAILED")}})
        except Exception:
            LOG.exception("Conversion failed")
            return message({"ok": False, "summary": "Conversion failed; inspect server stderr.", "error": {
                "code": "INTERNAL_ERROR", "field": "request", "message": "Unexpected conversion failure.", "retryable": False}})
        finally:
            gate.release()

    async def markdown_to_docx(
        markdown: Annotated[str | None, Field(description="Markdown text; supply this OR input_path")] = None,
        input_path: Annotated[str | None, Field(description="Markdown file in INPUT_DIR; relative images resolve beside it")] = None,
        assets: list[ImageAttachment] | None = None,
        template: Literal["academic", "report", "official", "simple"] = "report",
        reference_docx: Annotated[str | None, Field(description="Custom Word reference in INPUT_DIR; preserves its margins, header and table styles")] = None,
        toc_depth: Annotated[int | None, Field(ge=0, le=6, description="0 disables TOC; omitted uses template default")] = None,
        number_sections: bool = False,
        filename: str = "document.docx",
        encoding: Literal["utf-8", "gb18030"] | None = None,
    ) -> CallToolResult:
        """Convert a complete Markdown draft to editable Word in one call. Attach images by relative name with path or base64. Missing images fail explicitly. Returns file metadata, counts and degradation warnings; no model key."""
        def convert():
            parsed = [core.Asset(a.name, path=resolve_input(a.path) if a.path else None, data_base64=a.data_base64) for a in assets or []]
            return core.markdown_to_docx(markdown=markdown, input_path=resolve_input(input_path) if input_path else None,
                                         assets=parsed, template=template,
                                         reference_docx=resolve_input(reference_docx) if reference_docx else None,
                                         toc_depth=toc_depth, number_sections=number_sections, filename=filename, encoding=encoding)
        return await anyio.to_thread.run_sync(functools.partial(execute, convert))

    async def docx_to_markdown(input_path: str, bundle: bool = True) -> CallToolResult:
        """Read an existing Word file from INPUT_DIR or a returned artifact path. Returns portable Markdown plus media assets; bundle=true also produces document.zip with document.md and media/. Reuse returned assets in markdown_to_docx."""
        return await anyio.to_thread.run_sync(functools.partial(
            execute, lambda: core.docx_to_markdown(resolve_input(input_path), bundle=bundle)))

    def list_templates() -> CallToolResult:
        """List the four built-in Chinese Word templates, typography and default TOC depth."""
        return message({"ok": True, "summary": "4 templates: academic, report, official, simple.", "templates": core.list_templates()})

    registered = []
    for fn in (markdown_to_docx, docx_to_markdown, list_templates):
        tool = Tool.from_function(fn, annotations=ToolAnnotations(
            read_only_hint=fn is list_templates, destructive_hint=False, open_world_hint=False,
        ))
        tool.fn_metadata.output_schema = Result.model_json_schema()
        tool.fn_metadata.output_model = Result
        tool.fn_metadata.arg_model.model_config["extra"] = "forbid"
        tool.fn_metadata.arg_model.model_rebuild(force=True)
        tool.parameters = tool.fn_metadata.arg_model.model_json_schema()
        registered.append(tool)
    server = MCPServer("md2docx", version=__version__, tools=registered,
                       instructions="Convert existing drafts without generating content. Return artifacts and warnings to the user. INPUT_DIR is the platform attachment mount; OUTPUT_DIR holds downloads.")

    @server.custom_route("/files/{identifier}/{name:path}", methods=["GET"])
    async def download(request: Request):
        identifier, name = request.path_params["identifier"], request.path_params["name"]
        if not re.fullmatch(r"[0-9a-f]{32}", identifier):
            return JSONResponse({"error": "NOT_FOUND"}, status_code=404)
        try:
            name = core.safe_name(name)
        except core.ConversionError:
            return JSONResponse({"error": "NOT_FOUND"}, status_code=404)
        root = core.ArtifactStore().root / identifier
        target = (root / name).resolve()
        if not target.is_relative_to(root) or not target.is_file():
            return JSONResponse({"error": "NOT_FOUND"}, status_code=404)
        return FileResponse(target, filename=target.name, headers={"X-Content-Type-Options": "nosniff"})

    return server


def main():
    logging.basicConfig(stream=sys.stderr, level=logging.INFO)
    core.check_engine()
    server = build_server()
    transport = os.environ.get("MCP_TRANSPORT", "stdio")
    if transport == "stdio":
        server.run(transport="stdio")
    elif transport == "http":
        server.run(transport="streamable-http", host=os.environ.get("HOST", "0.0.0.0"),
                   port=int(os.environ.get("PORT", "8000")), stateless_http=True,
                   json_response=True, max_request_body_size=40 * 1024 * 1024)
    else:
        raise ValueError("MCP_TRANSPORT must be stdio or http")


if __name__ == "__main__":
    main()
