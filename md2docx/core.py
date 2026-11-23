"""Deterministic, bounded Pandoc conversion; no GUI or server dependencies."""

from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import shutil
import subprocess
import tempfile
import uuid
import zipfile
from dataclasses import dataclass
from importlib.resources import files
from pathlib import Path, PurePosixPath
from urllib.parse import quote, unquote

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree
from PIL import Image

from .layouts import available_font, layout_document, prepare, set_font, style_reference

READER = "markdown+east_asian_line_breaks+tex_math_dollars+footnotes+pipe_tables+implicit_figures-raw_html-raw_tex"
MAX_MARKDOWN = 2 * 1024 * 1024
MAX_ASSETS = 25 * 1024 * 1024
MAX_DOCX = 100 * 1024 * 1024
XML = etree.XMLParser(resolve_entities=False, no_network=True)


class ConversionError(Exception):
    def __init__(self, code: str, message: str, field: str = "source"):
        super().__init__(message)
        self.code, self.field = code, field


@dataclass(frozen=True)
class Asset:
    name: str
    path: str | None = None
    data_base64: str | None = None


def list_templates() -> list[dict]:
    return json.loads(files("md2docx").joinpath("templates/manifest.json").read_text("utf-8"))


def pandoc(args: list[str], cwd: Path, text: str | None = None) -> tuple[str, list[dict]]:
    try:
        result = subprocess.run(
            [os.environ.get("PANDOC_PATH", "pandoc"), *args], input=text,
            cwd=cwd, capture_output=True, check=False, text=True, encoding="utf-8",
            errors="replace", timeout=float(os.environ.get("CONVERSION_TIMEOUT", "60")),
        )
    except FileNotFoundError as exc:
        raise ConversionError("ENGINE_MISSING", "Install Pandoc or set PANDOC_PATH.") from exc
    except subprocess.TimeoutExpired as exc:
        raise ConversionError("TIMEOUT", "Pandoc exceeded CONVERSION_TIMEOUT.") from exc
    if result.returncode:
        raise ConversionError("CONVERSION_FAILED", result.stderr.strip()[-2000:])
    warnings = [{"code": "PANDOC_WARNING", "message": line} for line in result.stderr.splitlines() if line.strip()]
    return result.stdout, warnings


def check_engine() -> str:
    return pandoc(["--version"], Path.cwd())[0].splitlines()[0]


def read_markdown(path: Path, encoding: str | None = None) -> tuple[str, list[dict]]:
    data = read_bounded(path, MAX_MARKDOWN)
    if b"\0" in data:
        raise ConversionError("INVALID_ENCODING", "Binary or UTF-16 input is not Markdown. Use UTF-8 or GB18030.")
    encodings = [encoding] if encoding else ["utf-8-sig", "gb18030"]
    if encoding and encoding not in ("utf-8", "utf-8-sig", "gb18030"):
        raise ConversionError("INVALID_ENCODING", "Supported encodings: utf-8, gb18030.", "encoding")
    for codec in encodings:
        try:
            text = data.decode(codec)
            if any(ord(c) < 32 and c not in "\t\r\n" for c in text):
                raise ValueError("control characters")
            warnings = [] if codec.startswith("utf-8") else [{"code": "ENCODING_FALLBACK", "message": "Decoded Markdown as GB18030."}]
            return text.lstrip("\ufeff"), warnings
        except (UnicodeDecodeError, ValueError):
            continue
    raise ConversionError("INVALID_ENCODING", "Input is not valid UTF-8 or GB18030 Markdown.")


def read_bounded(path: Path, limit: int) -> bytes:
    try:
        with path.open("rb") as stream:
            data = stream.read(limit + 1)
    except OSError as exc:
        raise ConversionError("INPUT_NOT_FOUND", f"Cannot read input: {path.name}") from exc
    if len(data) > limit:
        raise ConversionError("INPUT_TOO_LARGE", f"Input exceeds {limit} bytes.")
    return data


def safe_name(name: str) -> str:
    decoded = unquote(name)
    parts = PurePosixPath(decoded).parts
    if (not parts or "\\" in decoded or ":" in decoded or "\0" in decoded
            or decoded.startswith("/") or any(p in ("..", ".") for p in parts)
            or decoded != str(PurePosixPath(decoded))):
        raise ConversionError("INVALID_ASSET_PATH", "Use a normalized relative image name.", "assets")
    return decoded


def validate_docx(path: Path) -> None:
    read_bounded(path, MAX_ASSETS)
    try:
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
            if "word/document.xml" not in names or "[Content_Types].xml" not in names:
                raise ValueError("Not a DOCX archive")
            if len(names) != len(set(names)) or sum(i.file_size for i in archive.infolist()) > MAX_DOCX:
                raise ConversionError("DOCX_TOO_LARGE", "DOCX expanded size exceeds 100 MiB or has duplicate entries.")
            for item in archive.infolist():
                safe_name(item.filename.rstrip("/"))
                if item.filename.endswith(".xml") or item.filename.endswith(".rels"):
                    data = archive.read(item)
                    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
                        raise ValueError("DTD is not supported")
                    etree.fromstring(data, XML)
            Document(path)
    except ConversionError:
        raise
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, etree.XMLSyntaxError) as exc:
        raise ConversionError("INVALID_DOCX", "Input is not a readable DOCX archive.") from exc


def walk(value):
    if isinstance(value, dict):
        if "t" in value:
            yield value
        for child in value.values():
            yield from walk(child)
    elif isinstance(value, list):
        for child in value:
            yield from walk(child)


def font(style, east_asia: str, size: float | None = None):
    set_font(style, east_asia, size or 12)
    style.font.name = "Times New Roman"
    style.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), east_asia)
    if size:
        style.font.size = Pt(size)


def create_reference(target: Path, template: dict, work: Path):
    pandoc(["-f", "markdown", "-t", "docx", "-o", str(target)], work, "")
    doc = Document(target)
    for section in doc.sections:
        section.page_width, section.page_height = Cm(21), Cm(29.7)
        top, bottom, left, right = template["margins_cm"]
        section.top_margin, section.bottom_margin = Cm(top), Cm(bottom)
        section.left_margin, section.right_margin = Cm(left), Cm(right)
    for name in ("Normal", "Body Text", "First Paragraph", "Compact"):
        style = doc.styles[name]
        font(style, template["body_font"], template["size"])
        style.paragraph_format.line_spacing = template["line_spacing"]
        style.paragraph_format.space_after = Pt(6 if template["id"] != "official" else 0)
    for index in range(1, 7):
        style = doc.styles[f"Heading {index}"]
        font(style, template["heading_font"], max(template["size"], 20 - index * 2))
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(template["color"])
        style.paragraph_format.keep_with_next = True
    font(doc.styles["Title"], template["heading_font"], 24)
    doc.styles["Title"].font.color.rgb = RGBColor.from_string(template["color"])
    for name in ("Caption", "Image Caption", "Table Caption"):
        style = next((s for s in doc.styles if s.name == name or s.style_id == name.replace(" ", "")), None)
        if style is not None:
            font(style, template["body_font"], 10)
            style.paragraph_format.alignment = 1
    for name in ("Source Code", "Verbatim Char"):
        doc.styles[name].font.name = "Consolas"
        doc.styles[name].font.size = Pt(9)
    code_pr = doc.styles["Source Code"].element.get_or_add_pPr()
    shade = OxmlElement("w:shd")
    shade.set(qn("w:fill"), "F3F5F7")
    code_pr.append(shade)
    style_reference(doc, template)
    doc.save(target)


def finish_docx(path: Path, template: dict | None, metadata=None, depth=0):
    doc = Document(path)
    width = min(s.page_width - s.left_margin - s.right_margin for s in doc.sections)
    for table in doc.tables:
        if template:
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False
            weights = [column.width or 1 for column in table.columns]
            widths = [int(width * value / sum(weights)) for value in weights]
            for column, col_width in zip(table.columns, widths):
                column.width = col_width
                for cell in column.cells:
                    cell.width = col_width
            borders = OxmlElement("w:tblBorders")
            for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                border = OxmlElement(f"w:{edge}")
                border.set(qn("w:val"), "single" if edge in ("top", "bottom") or not template["three_line"] else "nil")
                border.set(qn("w:sz"), "8" if template["three_line"] else "4")
                border.set(qn("w:color"), template["color"])
                borders.append(border)
            for old in table._tbl.tblPr.findall(qn("w:tblBorders")):
                table._tbl.tblPr.remove(old)
            table._tbl.tblPr.append(borders)
            for i, row in enumerate(table.rows):
                for cell in row.cells:
                    if i == 0:
                        if template["id"] == "report":
                            shade = OxmlElement("w:shd")
                            shade.set(qn("w:fill"), "E3EDF5")
                            cell._tc.get_or_add_tcPr().append(shade)
                        cell_borders = OxmlElement("w:tcBorders")
                        bottom = OxmlElement("w:bottom")
                        bottom.set(qn("w:val"), "single")
                        bottom.set(qn("w:sz"), "4")
                        cell_borders.append(bottom)
                        cell._tc.get_or_add_tcPr().append(cell_borders)
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            if i == 0:
                                run.bold = True
                            run.font.name = "Times New Roman"
                            run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), template["heading_font"] if i == 0 else template["body_font"])
        if table.rows:
            marker = OxmlElement("w:tblHeader")
            table.rows[0]._tr.get_or_add_trPr().append(marker)
    # Scale against the narrowest section, including custom reference page geometry.
    for shape in doc.inline_shapes:
        if shape.width > width:
            shape.height = int(shape.height * width / shape.width)
            shape.width = width
    if template:
        layout_document(doc, template, metadata or {}, depth)
        for paragraph in doc.paragraphs:
            if paragraph._p.xpath(".//w:drawing"):
                paragraph.alignment = 1
                paragraph.paragraph_format.line_spacing = 1.0
                paragraph.paragraph_format.space_before = Pt(8)
                paragraph.paragraph_format.space_after = Pt(4)
    settings = OxmlElement("w:updateFields")
    settings.set(qn("w:val"), "true")
    doc.settings.element.append(settings)
    doc.save(path)


class ArtifactStore:
    def __init__(self, output_dir: str | Path | None = None):
        self.root = Path(output_dir or os.environ.get("OUTPUT_DIR", "./output")).resolve()
        self.base_url = os.environ.get("PUBLIC_BASE_URL", "").rstrip("/")

    def publish(self, work: Path, names: list[str]) -> dict:
        self.root.mkdir(parents=True, exist_ok=True)
        identifier = uuid.uuid4().hex
        staged = self.root / f".{identifier}"
        target = self.root / identifier
        try:
            shutil.copytree(work, staged)
            staged.rename(target)
        except OSError as exc:
            shutil.rmtree(staged, ignore_errors=True)
            raise ConversionError("PUBLISH_FAILED", "Cannot publish to OUTPUT_DIR.") from exc
        result = {}
        for name in names:
            data = (target / name).read_bytes()
            result[name] = {"id": identifier, "name": name, "path": str(target / name),
                            "downloadUrl": f"{self.base_url}/files/{identifier}/{quote(name)}" if self.base_url else None,
                            "bytes": len(data), "sha256": hashlib.sha256(data).hexdigest()}
        return result


def markdown_to_docx(
    markdown: str | None = None, input_path: str | None = None,
    assets: list[Asset] | None = None, template: str = "report",
    reference_docx: str | None = None, toc_depth: int | None = None,
    number_sections: bool = False, filename: str = "document.docx",
    encoding: str | None = None, output_dir: str | Path | None = None,
) -> dict:
    if (markdown is None) == (input_path is None):
        raise ConversionError("INVALID_SOURCE", "Supply exactly one of markdown or input_path.")
    if toc_depth is not None and (isinstance(toc_depth, bool) or not 0 <= toc_depth <= 6):
        raise ConversionError("INVALID_OPTIONS", "toc_depth must be between 0 and 6.", "toc_depth")
    if Path(filename).name != filename or not filename.lower().endswith(".docx") or ":" in filename or "\\" in filename:
        raise ConversionError("INVALID_FILENAME", "filename must be a .docx basename.", "filename")
    warnings = []
    source_dir = None
    if input_path is not None:
        source = Path(input_path).resolve()
        markdown, warnings = read_markdown(source, encoding)
        source_dir = source.parent
    if len(markdown.encode("utf-8")) > MAX_MARKDOWN:
        raise ConversionError("INPUT_TOO_LARGE", "Markdown exceeds 2 MiB.")
    selected = next((t for t in list_templates() if t["id"] == template), None)
    if selected is None:
        raise ConversionError("UNKNOWN_TEMPLATE", f"Unknown template: {template}", "template")
    selected = dict(selected)
    if template == "official" and not reference_docx:
        for key, candidates in (("body_font", ["仿宋_GB2312", "仿宋"]),
                                ("title_font", ["方正小标宋简体", "方正小标宋_GBK", "华文中宋", "宋体"])):
            selected[key] = available_font(candidates)
            if selected[key] != candidates[0]:
                warnings.append({"code": "FONT_FALLBACK", "message": f"{candidates[0]} -> {selected[key]}"})
    if reference_docx:
        reference = Path(reference_docx).resolve()
        if not reference.is_file():
            raise ConversionError("TEMPLATE_NOT_FOUND", "Requested reference DOCX does not exist.", "reference_docx")
        validate_docx(reference)
    with tempfile.TemporaryDirectory(prefix="md2docx-") as temp:
        work = Path(temp)
        ast_text, info = pandoc(["-f", READER, "-t", "json"], work, markdown)
        warnings.extend(info)
        ast = json.loads(ast_text)
        # The reader removes CJK-to-CJK soft breaks; all others separate words.
        # Leave explicit LineBreaks, code and math content untouched.
        for node in walk(ast):
            if node["t"] == "SoftBreak":
                node["t"] = "Space"
        metadata = prepare(ast, template) if not reference_docx else {}
        # Metadata is content, never a way to inject Pandoc file/options settings.
        for key in ("bibliography", "csl", "include-before", "include-after", "header-includes", "reference-doc", "toc", "numbersections"):
            ast["meta"].pop(key, None)
        nodes = list(walk(ast))
        images = [n for n in nodes if n["t"] == "Image"]
        counts = {"images": len(images), "tables": sum(n["t"] == "Table" for n in nodes),
                  "equations": sum(n["t"] == "Math" for n in nodes),
                  "code_blocks": sum(n["t"] == "CodeBlock" for n in nodes),
                  "footnotes": sum(n["t"] == "Note" for n in nodes)}
        bindings = {}
        total_bytes = 0
        for asset in assets or []:
            name = safe_name(asset.name)
            if name in bindings or (asset.path is None) == (asset.data_base64 is None):
                raise ConversionError("INVALID_ASSET", "Image names must be unique; supply path or data_base64.", "assets")
            if asset.path is not None:
                data = read_bounded(Path(asset.path).resolve(), MAX_ASSETS)
            else:
                if len(asset.data_base64) > MAX_ASSETS * 4 // 3 + 4:
                    raise ConversionError("INPUT_TOO_LARGE", "Image attachment exceeds 25 MiB.", "assets")
                try:
                    data = base64.b64decode(asset.data_base64, validate=True)
                except ValueError as exc:
                    raise ConversionError("INVALID_ASSET", "Image data is not valid base64.", "assets") from exc
            total_bytes += len(data)
            if total_bytes > MAX_ASSETS:
                raise ConversionError("INPUT_TOO_LARGE", "Image attachments exceed 25 MiB.", "assets")
            bindings[name] = data
        resource_dir = work / "resources"
        resource_dir.mkdir()
        saved = {}
        for image in images:
            target = image["c"][2][0]
            name = safe_name(target)
            if name not in saved:
                data = bindings.get(name)
                if data is None and source_dir:
                    path = (source_dir / name).resolve()
                    if not path.is_relative_to(source_dir):
                        raise ConversionError("INVALID_ASSET_PATH", "Image escapes the Markdown folder.", name)
                    data = read_bounded(path, MAX_ASSETS) if path.is_file() else None
                    if data is not None:
                        total_bytes += len(data)
                if data is None:
                    raise ConversionError("MISSING_ASSET", f"MISSING_ASSET:{name}", name)
                if total_bytes > MAX_ASSETS:
                    raise ConversionError("INPUT_TOO_LARGE", "Image attachments exceed 25 MiB.", "assets")
                try:
                    with Image.open(io.BytesIO(data)) as picture:
                        picture.verify()
                except Exception as exc:
                    raise ConversionError("INVALID_IMAGE", f"Cannot decode image: {name}", name) from exc
                dest = resource_dir / f"{len(saved)}{Path(name).suffix.lower()}"
                dest.write_bytes(data)
                saved[name] = str(dest)
            image["c"][2][0] = saved[name]
        if total_bytes > MAX_ASSETS:
            raise ConversionError("INPUT_TOO_LARGE", "Image attachments exceed 25 MiB.", "assets")
        if not reference_docx:
            reference = work / "reference.docx"
            create_reference(reference, selected, work)
        output = work / "publish"
        output.mkdir()
        target = output / filename
        depth = toc_depth if toc_depth is not None else (0 if reference_docx else selected["toc_depth"])
        args = ["-f", "json", "-t", "docx", "--standalone", "--reference-doc", str(reference),
                "--highlight-style=pygments", "--resource-path", str(resource_dir), "-o", str(target)]
        if depth:
            args += ["--toc", f"--toc-depth={depth}", "-M", "toc-title=目录"]
        if number_sections and (reference_docx or template != "academic"):
            args.append("--number-sections")
        _, info = pandoc(args, work, json.dumps(ast, ensure_ascii=False))
        warnings.extend(info)
        finish_docx(target, None if reference_docx else selected, metadata, depth)
        with zipfile.ZipFile(target) as archive:
            xml = etree.fromstring(archive.read("word/document.xml"), XML)
            actual_math = len(xml.xpath("//*[local-name()='oMath']"))
            if actual_math != counts["equations"]:
                warnings.append({"code": "FORMULA_CONVERSION_FAILED", "message": f"{counts['equations'] - actual_math} equations remained text; see Pandoc warnings."})
            if len(xml.xpath("//*[local-name()='drawing']")) != counts["images"]:
                raise ConversionError("OUTPUT_VALIDATION_FAILED", "Not every input image was embedded.")
            if len(xml.xpath("//*[local-name()='tbl']")) != counts["tables"]:
                raise ConversionError("OUTPUT_VALIDATION_FAILED", "Not every input table was preserved.")
        if depth:
            warnings.append({"code": "TOC_UPDATE_REQUIRED", "message": "Update fields in Word to populate the table of contents and page numbers."})
        artifacts = ArtifactStore(output_dir).publish(output, [filename])
    return {"ok": True, "summary": f"Created Word: {counts['images']} images, {counts['tables']} tables, {actual_math} editable equations.",
            "artifacts": {"word": artifacts[filename]}, "template": "custom" if reference_docx else template,
            "counts": {**counts, "editable_equations": actual_math}, "warnings": warnings, "fallback": None}


def docx_to_markdown(input_path: str, bundle: bool = True, output_dir: str | Path | None = None) -> dict:
    source = Path(input_path).resolve()
    validate_docx(source)
    warnings = []
    with zipfile.ZipFile(source) as archive:
        docxml = etree.fromstring(archive.read("word/document.xml"), XML)
        for tag, code in (("ins", "TRACKED_CHANGES"), ("del", "TRACKED_CHANGES"), ("txbxContent", "TEXT_BOX"), ("gridSpan", "MERGED_TABLE")):
            if docxml.xpath(f"//*[local-name()='{tag}']"):
                warnings.append({"code": code, "message": "Markdown cannot fully preserve this Word feature."})
        if "word/comments.xml" in archive.namelist():
            warnings.append({"code": "COMMENTS", "message": "Word comments are not preserved in Markdown."})
        for name in archive.namelist():
            if name.endswith(".rels"):
                rels = etree.fromstring(archive.read(name), XML)
                for rel in rels:
                    if rel.get("TargetMode") == "External" and rel.get("Type", "").endswith(("/image", "/oleObject", "/aFChunk")):
                        raise ConversionError("EXTERNAL_RESOURCE", "DOCX contains an external image or embedded object.")
    with tempfile.TemporaryDirectory(prefix="docx2md-") as temp:
        work = Path(temp)
        copied = work / "source.docx"
        shutil.copyfile(source, copied)
        ast_text, info = pandoc(["--sandbox", str(copied), "-t", "json", "--extract-media=assets"], work)
        warnings.extend(info)
        ast = json.loads(ast_text)
        nodes = list(walk(ast))
        images = [n for n in nodes if n["t"] == "Image"]
        output = work / "publish"
        output.mkdir()
        media = []
        for node in images:
            target = node["c"][2][0]
            path = (work / target).resolve()
            if not path.is_relative_to(work / "assets") or not path.is_file():
                raise ConversionError("MISSING_ASSET", "Could not extract a Word image.")
            relative = f"media/{path.name}"
            dest = output / relative
            dest.parent.mkdir(exist_ok=True)
            shutil.copyfile(path, dest)
            node["c"][2][0] = relative
            if relative not in media:
                media.append(relative)
        text, info = pandoc(["--sandbox", "-f", "json", "-t", "markdown-raw_html", "--wrap=none"], work, json.dumps(ast))
        warnings.extend(info)
        (output / "document.md").write_text(text, encoding="utf-8")
        names = ["document.md", *media]
        if bundle:
            with zipfile.ZipFile(output / "document.zip", "w", zipfile.ZIP_DEFLATED) as archive:
                for name in names:
                    archive.write(output / name, name)
            names.append("document.zip")
        published = ArtifactStore(output_dir).publish(output, names)
        assets = [{"name": name, **published[name]} for name in media]
    truncated = len(text.encode("utf-8")) > 32768
    return {"ok": True, "summary": f"Extracted Markdown and {len(media)} portable images.",
            "artifacts": {"markdown": published["document.md"], **({"bundle": published["document.zip"]} if bundle else {})},
            "assets": assets, "text": None if truncated else text, "preview": text[:4000] if truncated else None,
            "truncated": truncated, "warnings": warnings, "fallback": None}
