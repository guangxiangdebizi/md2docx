import asyncio
import base64
import hashlib
import io
import os
import socket
import subprocess
import sys
import time
import urllib.error
import urllib.request
import zipfile

import pytest
from docx import Document
from mcp import Client, StdioServerParameters
from PIL import Image

from md2docx import core
from md2docx.mcp_server import build_server


def image_data(color="blue"):
    image = io.BytesIO()
    Image.new("RGB", (80, 40), color).save(image, "PNG")
    return base64.b64encode(image.getvalue()).decode("ascii")


async def exercise(client, http=False):
    tools = (await client.list_tools()).tools
    assert {t.name for t in tools} == {"markdown_to_docx", "docx_to_markdown", "list_templates"}
    assert all(t.output_schema for t in tools)
    templates = await client.call_tool("list_templates", {})
    assert len(templates.structured_content["templates"]) == 4
    failed = await client.call_tool("markdown_to_docx", {"markdown": "![x](missing.png)"})
    assert failed.is_error and failed.structured_content["error"]["code"] == "MISSING_ASSET"
    result = await client.call_tool("markdown_to_docx", {
        "markdown": '# 结果\n\n公式 $x^2$。\n中文续行。\n\nEnglish\nwords.\n\n![图](loss.png)\n\n| a | b |\n|---|---|\n| 1 | −0.50% |',
        "assets": [{"name": "loss.png", "data_base64": image_data()}], "toc_depth": 0,
    })
    assert not result.is_error, result.content
    data = result.structured_content
    assert data["counts"]["editable_equations"] == 1
    word = data["artifacts"]["word"]
    document = Document(word["path"])
    assert document.tables[0].cell(1, 1).text == "−0.50%"
    assert "English words." in [p.text for p in document.paragraphs]
    assert any(p.text.endswith("。中文续行。") and not p._p.xpath(".//w:br") for p in document.paragraphs)
    if http:
        with urllib.request.urlopen(word["downloadUrl"], timeout=10) as response:
            content = response.read()
            assert "Mcp-Session-Id" not in response.headers
        assert hashlib.sha256(content).hexdigest() == word["sha256"]
        assert any(c.type == "resource_link" for c in result.content)
    imported = await client.call_tool("docx_to_markdown", {"input_path": word["path"]})
    assert not imported.is_error, imported.content
    restored = imported.structured_content
    assert "media/" in restored["text"] and restored["assets"]
    again = await client.call_tool("markdown_to_docx", {
        "markdown": restored["text"], "assets": [{"name": a["name"], "path": a["path"]} for a in restored["assets"]],
        "template": "academic", "toc_depth": 0,
    })
    assert not again.is_error, again.content
    assert again.structured_content["counts"]["images"] == 1
    assert again.structured_content["counts"]["editable_equations"] == 1
    if http:
        with urllib.request.urlopen(restored["artifacts"]["bundle"]["downloadUrl"], timeout=10) as response:
            with zipfile.ZipFile(io.BytesIO(response.read())) as bundle:
                assert "document.md" in bundle.namelist()
                assert any(name.startswith("media/") for name in bundle.namelist())


async def test_real_stdio_client(tmp_path):
    (tmp_path / "relative.md").write_text("# Relative input", encoding="utf-8")
    params = StdioServerParameters(command=sys.executable, args=["-m", "md2docx.mcp_server"],
                                   env={**os.environ, "MCP_TRANSPORT": "stdio", "OUTPUT_DIR": str(tmp_path / "out"),
                                        "INPUT_DIR": str(tmp_path), "PYTHONUTF8": "1"})
    async with Client(params, read_timeout_seconds=60) as client:
        await exercise(client)
        result = await client.call_tool("markdown_to_docx", {"input_path": "relative.md"})
        assert not result.is_error, result.content
        invalid = tmp_path / "invalid.docx"
        invalid.write_bytes(b"not a Word file")
        error = await client.call_tool("docx_to_markdown", {"input_path": str(invalid)})
        assert error.is_error and error.structured_content["error"]["code"] == "INVALID_DOCX"
        error = await client.call_tool("markdown_to_docx", {"markdown": "x" * (core.MAX_MARKDOWN + 1)})
        assert error.is_error and error.structured_content["error"]["code"] == "INPUT_TOO_LARGE"
        assert not (await client.call_tool("markdown_to_docx", {"markdown": "# Recovered"})).is_error


async def test_real_http_client_and_downloads(tmp_path):
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        port = sock.getsockname()[1]
    base = f"http://127.0.0.1:{port}"
    env = {**os.environ, "MCP_TRANSPORT": "http", "PORT": str(port), "HOST": "127.0.0.1",
           "OUTPUT_DIR": str(tmp_path / "out"), "INPUT_DIR": str(tmp_path), "PUBLIC_BASE_URL": base, "PYTHONUTF8": "1"}
    with (tmp_path / "server.log").open("w", encoding="utf-8") as log:
        process = subprocess.Popen([sys.executable, "-m", "md2docx.mcp_server"], env=env, stdout=log, stderr=log)
        try:
            for _ in range(300):
                if process.poll() is not None:
                    pytest.fail((tmp_path / "server.log").read_text("utf-8"))
                try:
                    with socket.create_connection(("127.0.0.1", port), timeout=0.1):
                        break
                except OSError:
                    await asyncio.sleep(0.1)
            else:
                pytest.fail("HTTP server startup timeout")
            async with Client(base + "/mcp", read_timeout_seconds=60) as client:
                await exercise(client, http=True)
            with pytest.raises(urllib.error.HTTPError) as error:
                urllib.request.urlopen(base + "/files/not-an-id/document.docx", timeout=10)
            assert error.value.code == 404
        finally:
            if sys.platform == "win32":
                # A Windows venv python.exe can be a redirector with a child process.
                subprocess.run(["taskkill", "/PID", str(process.pid), "/T", "/F"], capture_output=True, check=False)
            else:
                process.terminate()
            try:
                process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait(timeout=5)


async def test_busy_and_concurrent_same_names(tmp_path, monkeypatch):
    monkeypatch.setenv("OUTPUT_DIR", str(tmp_path / "out"))
    monkeypatch.setenv("MAX_CONCURRENCY", "1")
    original = core.markdown_to_docx

    def slow(**kwargs):
        time.sleep(0.2)
        return original(**kwargs)

    monkeypatch.setattr(core, "markdown_to_docx", slow)
    async with Client(build_server()) as client:
        first, second = await asyncio.gather(
            client.call_tool("markdown_to_docx", {"markdown": "# First"}),
            client.call_tool("markdown_to_docx", {"markdown": "# Second"}),
        )
        assert sorted([first.structured_content["ok"], second.structured_content["ok"]]) == [False, True]
        busy = first if first.is_error else second
        assert busy.structured_content["error"]["code"] == "BUSY"
        assert not (await client.call_tool("markdown_to_docx", {"markdown": "# Recovered"})).is_error
    monkeypatch.setenv("MAX_CONCURRENCY", "2")
    async with Client(build_server()) as client:
        results = await asyncio.gather(*[
            client.call_tool("markdown_to_docx", {"markdown": f"# {name}\n\n![x](x.png)",
                "assets": [{"name": "x.png", "data_base64": image_data(color)}]})
            for name, color in (("First", "red"), ("Second", "green"))
        ])
        paths = [r.structured_content["artifacts"]["word"]["path"] for r in results]
        assert paths[0] != paths[1]
        assert any(p.text == "First" and p.style.name == "Heading 1" for p in Document(paths[0]).paragraphs)
        assert any(p.text == "Second" and p.style.name == "Heading 1" for p in Document(paths[1]).paragraphs)
        media = []
        for path in paths:
            with zipfile.ZipFile(path) as archive:
                media.append([archive.read(name) for name in archive.namelist() if name.startswith("word/media/")])
        assert media[0] != media[1]
