# md2docx 2.0
Convert complete Markdown drafts with equations, tables, code, footnotes and images into editable Chinese Word documents, or turn Word back into Markdown.
Portable image ZIPs, CLI, optional desktop GUI, stdio and HTTP MCP; no model, API key or account required.

[简体中文](README.md) · [Source Markdown](docs/examples/sample.md) · [Image](docs/examples/loss.png) · [Round-trip ZIP](docs/examples/roundtrip.zip)

## Real Word output: four genres

Each template has a Chinese genre-specific source: a short paper, quarterly report, official notice or product guide. Both opening pages are real Word 16 COM exports through PDF to PNG. Example data is labeled in the sources.

| Academic: abstract, numbered headings, three-line tables | Report: cover, separate TOC, theme accents |
|---|---|
| [Download Word](docs/examples/academic.docx) | [Download Word](docs/examples/report.docx) |
| ![Academic Word page](docs/academic-page-1.png) | ![Report Word page](docs/report-page-1.png) |
| ![Academic page two](docs/academic-page-2.png) | ![Report page two](docs/report-page-2.png) |
| [Paper source](docs/examples/academic.md) | [Report source](docs/examples/report.md) |

| Official: red authority masthead, FangSong, outer page numbers | Simple: sans-serif, generous spacing |
|---|---|
| [Download Word](docs/examples/official.docx) | [Download Word](docs/examples/simple.docx) |
| ![Official Word page](docs/official-page-1.png) | ![Simple Word page](docs/simple-page-1.png) |
| ![Official page two](docs/official-page-2.png) | ![Simple page two](docs/simple-page-2.png) |
| [Notice source](docs/examples/official.md) | [Product guide source](docs/examples/simple.md) |

## Install and use

Requires Python 3.11+ and Pandoc. Tested with Python 3.13.3 and Pandoc 3.7.0.2. The core, CLI and MCP need neither Word nor Tk; Word is only used to generate the screenshots. Tk is optional for the GUI.

```powershell
git clone https://github.com/guangxiangdebizi/md2docx.git
cd md2docx
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install .
winget install --id JohnMacFarlane.Pandoc --exact
pandoc --version
md2docx to-docx docs/examples/sample.md --template academic --toc-depth 0 -o sample.docx
md2docx to-md sample.docx -o restored/document.md
md2docx templates
```

On Linux/macOS use `source .venv/bin/activate` and install Pandoc using your package manager or the [official release](https://github.com/jgm/pandoc/releases/tag/3.7.0.2). Reproducible dependencies: `pip install -r requirements.lock`, then `pip install --no-deps .`; alternatively `uv sync --frozen`.

```sh
md2docx to-docx draft.md --template report --asset figures/loss.png=/mounted/loss.png
md2docx to-docx draft.md --reference institution.docx --toc-depth 3 --number-sections
md2docx to-docx legacy.md --encoding gb18030
md2docx to-md report.docx --no-bundle -o restored/document.md
python gui_converter.py
# Installed GUI command: md2docx-gui
```

CLI stdout is UTF-8 JSON; failures exit with code 1. `-o` also copies the artifact to your destination, including `media/` for reverse conversion. Every conversion publishes its complete output under `OUTPUT_DIR/<random-id>/`. The GUI calls the same core on a background thread and displays warnings.

## MCP setup

On 2026-11-23, `pip index versions mcp` reported **2.3.0** as the current stable official SDK. This project pins it. The [official SDK README](https://github.com/modelcontextprotocol/python-sdk#installation) recommends installing `mcp`; v2 renamed the high-level `FastMCP` class to `MCPServer`. This project uses that official high-level API, not the separate third-party package.

### stdio

This config matches the Windows checkout used for verification. Replace the executable and mount paths on other machines.

```json
{
  "mcpServers": {
    "md2docx": {
      "command": "D:/Business/kuku-upgrade/md2docx/.venv/Scripts/md2docx-mcp.exe",
      "env": {
        "MCP_TRANSPORT": "stdio",
        "INPUT_DIR": "D:/Business/kuku-upgrade/md2docx/docs/examples",
        "OUTPUT_DIR": "D:/Business/kuku-upgrade/md2docx/output"
      }
    }
  }
}
```

### Streamable HTTP

```powershell
$env:MCP_TRANSPORT = "http"
$env:PORT = "8000"
$env:INPUT_DIR = (Resolve-Path docs/examples).Path
$env:OUTPUT_DIR = "$PWD/output"
$env:PUBLIC_BASE_URL = "http://localhost:8000"
md2docx-mcp
```

```json
{"mcpServers":{"md2docx":{"url":"http://localhost:8000/mcp"}}}
```

For containers run `docker compose up --build` and place attachments in `./input`. Compose stores artifacts in the named volume `artifacts`; download them using returned links. Grant the container user write access when replacing it with a platform bind mount. The headless image pins Python 3.13.3 and Pandoc 3.7.0.2. Once built or pre-pulled, it can start directly. Put public deployments behind the platform's HTTPS reverse proxy and expose the service only to trusted platform callers.

### Tools

| Tool | Inputs and result |
|---|---|
| `markdown_to_docx` | Exactly one of `markdown` or `input_path`; optional `assets`, `template` (default `report`), `reference_docx`, `toc_depth` 0–6, `number_sections`, `filename`, `encoding`. |
| `docx_to_markdown` | Required `input_path`; `bundle=true` adds a ZIP containing `document.md` and `media/`. With bundling disabled, MD and individual images are still published. |
| `list_templates` | No arguments; returns font, margin, version and default TOC settings for all four templates. |

Image attachments accept `{"name":"figures/loss.png","path":"/app/input/loss.png"}` or `{"name":"figures/loss.png","data_base64":"..."}`. Use the same relative name as in Markdown; `path` and `data_base64` are mutually exclusive. Pillow-decodable raster formats include PNG, JPEG, GIF, BMP and TIFF. For Markdown file input, images can also resolve relative to its folder. Remote image fetching is disabled.

One call with text and an image, followed by import (start HTTP first):

```python
import asyncio
import base64
from pathlib import Path
from mcp import Client

async def main():
    folder = Path("docs/examples")
    async with Client("http://localhost:8000/mcp") as client:
        result = await client.call_tool("markdown_to_docx", {
            "markdown": (folder / "sample.md").read_text("utf-8"),
            "assets": [{"name": "loss.png", "data_base64":
                base64.b64encode((folder / "loss.png").read_bytes()).decode()}],
            "template": "academic", "toc_depth": 0
        })
        if result.is_error:
            raise RuntimeError(result.structured_content)
        word = result.structured_content["artifacts"]["word"]
        print(word["downloadUrl"], word["sha256"])
        imported = await client.call_tool("docx_to_markdown", {"input_path": word["path"]})
        data = imported.structured_content
        print(data["artifacts"]["bundle"]["downloadUrl"])
        # Re-export the complete MD artifact, never a potentially truncated preview.
        again = await client.call_tool("markdown_to_docx", {
            "input_path": data["artifacts"]["markdown"]["path"], "toc_depth": 0
        })
        print(again.structured_content["summary"])

asyncio.run(main())
```

### Results and recoverable errors

Each tool declares `outputSchema` and returns a concise text summary plus `structuredContent`. Configured HTTP downloads also appear as resource links. Artifact metadata contains `id`, `name`, `path`, `bytes`, `sha256`, and `downloadUrl` when `PUBLIC_BASE_URL` is set. Download paths are `/files/<random-id>/<filename>`.

Export results include the applied `template`, input object `counts`, actual `editable_equations`, and `warnings`. Import results add `assets`, `text` and `truncated`. Text over 32 KiB is represented by a short `preview`; the Markdown artifact always contains the complete text. See the real downloadable artifacts above.

- Missing images return `isError=true`, `MISSING_ASSET`, and the resource name; no incomplete Word file is published.
- Missing or invalid references return `TEMPLATE_NOT_FOUND` / `INVALID_DOCX` instead of silently changing templates.
- Failed equations remain text and produce `FORMULA_CONVERSION_FAILED` plus Pandoc's warning; counts report the actual editable formula total.
- Automatic GB18030 decoding produces `ENCODING_FALLBACK`; invalid encodings and binary inputs return `INVALID_ENCODING`.
- Limits, timeouts and overload return `INPUT_TOO_LARGE` / `DOCX_TOO_LARGE` / `TIMEOUT` / `BUSY`; busy results include `retry_after_s=2`.
- There is no low-fidelity plain-text fallback. Core results use `fallback=null`; reverse conversion failures return explicit errors.

## Templates and formatting

| ID | Default TOC | Body / margins (top, bottom, left, right, cm) |
|---|---:|---|
| `academic` | Off | Song 12pt, 1.5 spacing; 2.54, 2.54, 3, 3; 1 / 1.1 / 1.1.1 headings, numbered captions, three-line tables and hanging references. |
| `report` | 3 levels | Microsoft YaHei 11pt; 2.3, 2.3, 2.5, 2.5; cover, separate TOC, heading rules, shaded table headers, report-name header. |
| `official` | Off | FangSong_GB2312 or FangSong 16pt, exact 28.35pt spacing (about 28 characters by 22 lines); 3.7, 3.5, 2.8, 2.6; 22pt title and outer 14pt Song page numbers. |
| `simple` | Off | Microsoft YaHei 11pt, 1.5 spacing; 2.54 on all sides; monochrome sans-serif. |

Supply a YAML front matter `title` for the document title; do not repeat it as a level-one heading. Report covers use `title`, `organization`, and `date`. Set `toc_depth=0` to disable the TOC.

Official metadata supports optional `issuing_authority` (red masthead), `document_number`, `signature`, and `date`. Use `# 一、标题`, `## （一）标题`, and `### 1. 标题` for 16pt Hei, Kai and bold FangSong headings. Windows checks installed fonts: the title falls back from Fangzheng Xiaobiao Song to STZhongsong, then bold Song; body falls back to FangSong. Fallbacks produce `FONT_FALLBACK`. Other systems use FangSong and bold Song.

Academic metadata supports `author`, `affiliation`, `abstract`, and `keywords`; abstract and keywords use 10.5pt Kai. See the four source links above for complete front matter examples.

Use `![caption](loss.png)` for figure captions and a separate `: caption` line after tables. Academic output adds Chinese figure/table numbers automatically; other templates retain supplied captions. Use `$...$` / `$$...$$` for editable OMML equations, language-tagged fenced code for highlighting, and `[^1]` for Word footnotes. Code pipes and blank lines remain intact. TOCs are Word fields: press Ctrl+A, F9 after opening.

A custom `reference_docx` keeps its fonts, heading colors, margins, header and table styles. Only repeating table headers, image width limits and field-update markers are applied. References supply styles, not mail-merge or cover placeholders.

## Kuku platform integration

Mount platform attachments under `INPUT_DIR`, invoke a tool, then show the returned download link or upload the returned `path` into the platform's attachment system. Users need no tokens. HTTP `/mcp` is stateless; output lives under `OUTPUT_DIR/<random-id>/`; `GET /files/<random-id>/<filename>` downloads it.

| Variable | Default | Meaning |
|---|---|---|
| `MCP_TRANSPORT` | `stdio` | `stdio` or `http` |
| `HOST` / `PORT` | `0.0.0.0` / `8000` | HTTP bind address and port |
| `INPUT_DIR` | Working directory | MCP input root; reading returned `OUTPUT_DIR` artifacts is also allowed |
| `OUTPUT_DIR` | `./output` | Writable output root |
| `PUBLIC_BASE_URL` | Unset | Public download base URL, including any reverse-proxy prefix |
| `PANDOC_PATH` | `pandoc` | Engine executable |
| `CONVERSION_TIMEOUT` | `60` | Seconds allowed per Pandoc subprocess |
| `MAX_CONCURRENCY` | `2` | Concurrent conversions per instance, 1–16 |

Limits: 2 MiB Markdown, 25 MiB combined images, 25 MiB DOCX / 100 MiB expanded content, 40 MiB HTTP body. Conversion and validation happen in private temporary directories before atomic publication. Same-name files do not overwrite one another. Mount inputs read-only; remote images, user filters and raw embedded instructions are not loaded.

## Tests and screenshot reproduction

```sh
pip install ".[test]"
pytest
```

Tests use real Pandoc and official MCP Clients over stdio and HTTP, download and inspect actual DOCX / ZIP files, move extracted media to a new directory, and re-export them. They also cover missing images, encoding fallback, custom style preservation, timeout recovery, formula degradation and concurrent same-name files. No model or external service is required.

Single newlines inside paragraphs are soft breaks: adjacent Chinese text joins directly, and English words receive one space. Explicit hard breaks (two trailing spaces or a backslash) and code-block newlines are preserved. Built-in templates use Word compatibility mode 15, enable East Asian line-breaking rules and hanging punctuation, and disable document-grid snapping. Custom templates retain their compatibility mode and layout settings.

On Windows with Word installed, run `pip install ".[preview]"` and `python scripts/render_examples.py`. The script exports PDFs through Word, checks every page for forbidden line-start punctuation, and renders the first two pages of each template. Source, images, DOCX and reverse ZIP files are in `docs/examples/`; screenshots are in `docs/`; intermediate PDFs remain in ignored `output/render/`.

## Limitations

- Word, WPS and LibreOffice differ in font substitution and pagination; install the template fonts, including Song, Hei, YaHei and FangSong_GB2312, on the rendering machine.
- Markdown cannot losslessly represent revisions, comments, text boxes or complex merged tables; detected features are reported as import warnings.
- HTML and raw TeX embedding instructions are not executable layout content; convert SVG to a raster image first.
- Download routes do not implement user authentication, expiry or cleanup; the platform owns access controls, retention and final attachment integration.

MIT License · [Pandoc](https://pandoc.org/) provides semantic conversion; python-docx handles Word styles and object postprocessing.
