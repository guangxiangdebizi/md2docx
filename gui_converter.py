#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
增强版双向文档转换器 - 图形界面版
支持 Markdown ↔ Word 文档互相转换。

重点增强：
1. Markdown → DOCX：内置高质量 reference.docx 模板；
2. Markdown → DOCX：更完整的 Pandoc Markdown 扩展参数；
3. Markdown → DOCX：转换后用 python-docx 二次美化标题、正文、表格、图片、代码块；
4. DOCX → Markdown：优先使用 Pandoc，保留标题、列表、加粗、图片等格式；
5. GUI：转换放到后台线程，避免大文件转换时界面卡死。
"""

import os
import sys
import re
import codecs
import shutil
import queue
import tempfile
import threading
import subprocess
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

# python-docx：用于 DOCX 后处理、样式模板生成、兜底 DOCX->MD
try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_ALIGN_VERTICAL
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, Inches, RGBColor
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P

    PYTHON_DOCX_AVAILABLE = True
except ImportError:
    PYTHON_DOCX_AVAILABLE = False

# mdutils：只作为 DOCX->MD 的兜底方案。优先推荐 Pandoc。
try:
    from mdutils.mdutils import MdUtils

    MDUTILS_AVAILABLE = True
except ImportError:
    MDUTILS_AVAILABLE = False

DOCX_TO_MD_FALLBACK_AVAILABLE = PYTHON_DOCX_AVAILABLE and MDUTILS_AVAILABLE


# =========================
# 基础工具函数
# =========================

def check_pandoc_installed():
    """检查 pandoc 是否已安装。"""
    try:
        subprocess.run(
            ["pandoc", "--version"],
            check=True,
            capture_output=True,
            encoding="utf-8",
            errors="replace",
        )
        return True
    except (subprocess.CalledProcessError, FileNotFoundError):
        return False


def run_subprocess(cmd, cwd=None):
    """统一执行外部命令，避免中文编码异常。"""
    return subprocess.run(
        cmd,
        check=True,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        cwd=cwd,
    )


def set_east_asian_font(style, latin_font="Times New Roman", east_asian_font="宋体"):
    """给 Word 样式同时设置西文字体和中文字体。"""
    if not PYTHON_DOCX_AVAILABLE:
        return
    if style is None:
        return
    try:
        style.font.name = latin_font
        style._element.rPr.rFonts.set(qn("w:eastAsia"), east_asian_font)
    except Exception:
        pass


def set_paragraph_spacing(style, before=0, after=6, line_spacing=1.5):
    """设置段落间距与行距。"""
    try:
        pf = style.paragraph_format
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = line_spacing
    except Exception:
        pass


def safe_get_style(doc, style_name):
    """安全获取 Word 样式。"""
    try:
        return doc.styles[style_name]
    except Exception:
        return None


def add_or_get_paragraph_style(doc, style_name, base_style="Normal"):
    """获取样式；不存在则创建。"""
    from docx.enum.style import WD_STYLE_TYPE

    try:
        return doc.styles[style_name]
    except Exception:
        try:
            style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
            base = safe_get_style(doc, base_style)
            if base is not None:
                style.base_style = base
            return style
        except Exception:
            return None


def set_cell_shading(cell, fill="F2F2F2"):
    """设置表格单元格底纹。"""
    try:
        tc_pr = cell._tc.get_or_add_tcPr()
        shd = tc_pr.find(qn("w:shd"))
        if shd is None:
            shd = OxmlElement("w:shd")
            tc_pr.append(shd)
        shd.set(qn("w:fill"), fill)
    except Exception:
        pass


def set_table_borders(table, color="808080", size="4"):
    """设置表格边框。size=4 约等于 0.5pt。"""
    try:
        tbl = table._tbl
        tbl_pr = tbl.tblPr
        borders = tbl_pr.first_child_found_in("w:tblBorders")
        if borders is None:
            borders = OxmlElement("w:tblBorders")
            tbl_pr.append(borders)

        for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
            tag = "w:" + edge
            element = borders.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                borders.append(element)
            element.set(qn("w:val"), "single")
            element.set(qn("w:sz"), size)
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), color)
    except Exception:
        pass


def set_repeat_table_header(row):
    """让表格首行跨页重复。"""
    try:
        tr_pr = row._tr.get_or_add_trPr()
        tbl_header = OxmlElement("w:tblHeader")
        tbl_header.set(qn("w:val"), "true")
        tr_pr.append(tbl_header)
    except Exception:
        pass


def paragraph_has_image(paragraph):
    """判断段落里是否有图片。"""
    try:
        return bool(paragraph._p.xpath(".//w:drawing"))
    except Exception:
        return False


# =========================
# Markdown 预处理
# =========================

def is_table_row(line):
    """检查一行是否是 Markdown 表格行。"""
    stripped = line.strip()
    if not stripped:
        return False
    if "|" in stripped:
        if re.match(r"^\|?[\s\-:]+\|[\s\-:|]+\|?$", stripped):
            return True
        if stripped.startswith("|") or stripped.endswith("|"):
            return True
    return False


def fix_markdown_tables(content):
    """确保 Markdown 表格前后有空行，降低 Pandoc 解析失败概率。"""
    lines = content.split("\n")
    result = []

    for i, line in enumerate(lines):
        current_is_table = is_table_row(line)
        prev_is_table = is_table_row(lines[i - 1]) if i > 0 else False
        prev_is_empty = (lines[i - 1].strip() == "") if i > 0 else True

        if current_is_table and not prev_is_table and not prev_is_empty:
            result.append("")
        result.append(line)

        next_is_table = is_table_row(lines[i + 1]) if i < len(lines) - 1 else False
        next_is_empty = (lines[i + 1].strip() == "") if i < len(lines) - 1 else True
        if current_is_table and not next_is_table and not next_is_empty:
            result.append("")

    return "\n".join(result)


def normalize_markdown_content(content):
    """统一处理 Markdown 内容。"""
    content = content.replace("\r\n", "\n").replace("\r", "\n")
    content = fix_markdown_tables(content)
    return content


def preprocess_markdown(input_file, temp_dir=None):
    """
    读取 Markdown，统一编码为 UTF-8，并写入临时文件。
    """
    created_temp_dir = False
    if temp_dir is None:
        temp_dir = tempfile.mkdtemp(prefix="md2docx_")
        created_temp_dir = True

    temp_file = os.path.join(temp_dir, "temp_content.md")

    try:
        content = None
        encodings = ["utf-8-sig", "utf-8", "gb18030", "gbk", "iso-8859-1"]
        for encoding in encodings:
            try:
                with codecs.open(input_file, "r", encoding=encoding) as f:
                    content = f.read()
                break
            except UnicodeDecodeError:
                continue

        if content is None:
            raise ValueError(f"无法以常见编码读取文件: {input_file}")

        content = normalize_markdown_content(content)
        with codecs.open(temp_file, "w", encoding="utf-8") as f:
            f.write(content)

        return temp_file, created_temp_dir
    except Exception:
        if created_temp_dir:
            shutil.rmtree(temp_dir, ignore_errors=True)
        raise


# =========================
# reference.docx 模板生成与 DOCX 后处理
# =========================

def create_polished_reference_docx(target_dir=None, status_callback=None):
    """
    创建内置美化 reference.docx。
    先从 Pandoc 默认 reference.docx 获取基础模板，再用 python-docx 改样式。
    """
    if target_dir is None:
        target_dir = Path.cwd()
    else:
        target_dir = Path(target_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    ref_docx_path = target_dir / "reference_polished_zh.docx"

    if ref_docx_path.exists():
        return str(ref_docx_path)

    if not check_pandoc_installed():
        return None

    try:
        result = subprocess.run(
            ["pandoc", "--print-default-data-file=reference.docx"],
            check=True,
            capture_output=True,
        )
        ref_docx_path.write_bytes(result.stdout)
    except Exception as e:
        if status_callback:
            status_callback(f"警告: 生成 Pandoc 默认参考模板失败: {e}")
        return None

    if not PYTHON_DOCX_AVAILABLE:
        if status_callback:
            status_callback("提示: 未安装 python-docx，已生成默认 reference.docx，但无法进一步美化模板。")
        return str(ref_docx_path)

    try:
        doc = Document(str(ref_docx_path))

        # 页面设置
        for section in doc.sections:
            section.top_margin = Inches(0.85)
            section.bottom_margin = Inches(0.85)
            section.left_margin = Inches(0.9)
            section.right_margin = Inches(0.9)

        # 正文
        normal = safe_get_style(doc, "Normal")
        if normal:
            set_east_asian_font(normal, "Times New Roman", "宋体")
            normal.font.size = Pt(11)
            normal.font.color.rgb = RGBColor(30, 30, 30)
            set_paragraph_spacing(normal, before=0, after=6, line_spacing=1.45)

        # 标题
        heading_specs = [
            ("Heading 1", "黑体", 18, 18, 10),
            ("Heading 2", "黑体", 15, 14, 8),
            ("Heading 3", "黑体", 13, 10, 6),
            ("Heading 4", "黑体", 11, 8, 4),
        ]
        for name, zh_font, size, before, after in heading_specs:
            style = safe_get_style(doc, name)
            if style:
                set_east_asian_font(style, "Times New Roman", zh_font)
                style.font.size = Pt(size)
                style.font.bold = True
                style.font.color.rgb = RGBColor(20, 20, 20)
                set_paragraph_spacing(style, before=before, after=after, line_spacing=1.25)

        # 代码块样式
        source_code = safe_get_style(doc, "Source Code") or add_or_get_paragraph_style(doc, "Source Code")
        if source_code:
            set_east_asian_font(source_code, "Consolas", "等线")
            source_code.font.size = Pt(9.5)
            source_code.font.color.rgb = RGBColor(40, 40, 40)
            set_paragraph_spacing(source_code, before=4, after=4, line_spacing=1.15)

        # 引用块
        block_text = safe_get_style(doc, "Block Text")
        if block_text:
            set_east_asian_font(block_text, "Times New Roman", "楷体")
            block_text.font.size = Pt(10.5)
            block_text.font.color.rgb = RGBColor(80, 80, 80)
            block_text.paragraph_format.left_indent = Inches(0.25)
            set_paragraph_spacing(block_text, before=4, after=4, line_spacing=1.35)

        # 题注
        caption = safe_get_style(doc, "Caption")
        if caption:
            set_east_asian_font(caption, "Times New Roman", "宋体")
            caption.font.size = Pt(9)
            caption.font.italic = False
            caption.font.color.rgb = RGBColor(90, 90, 90)
            caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_spacing(caption, before=3, after=6, line_spacing=1.1)

        doc.save(str(ref_docx_path))
        return str(ref_docx_path)
    except Exception as e:
        if status_callback:
            status_callback(f"警告: 美化 reference.docx 失败，仍将使用基础模板: {e}")
        return str(ref_docx_path)


def beautify_docx(docx_path, status_callback=None):
    """
    转换后对 DOCX 进行二次美化：表格、图片、代码块、段落间距。
    """
    if not PYTHON_DOCX_AVAILABLE:
        if status_callback:
            status_callback("提示: 未安装 python-docx，跳过 DOCX 二次美化。")
        return False

    try:
        doc = Document(docx_path)

        # 页面边距
        for section in doc.sections:
            section.top_margin = Inches(0.85)
            section.bottom_margin = Inches(0.85)
            section.left_margin = Inches(0.9)
            section.right_margin = Inches(0.9)

        # 段落处理
        for para in doc.paragraphs:
            style_name = para.style.name if para.style else ""

            # 图片段落居中
            if paragraph_has_image(para):
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                para.paragraph_format.space_before = Pt(6)
                para.paragraph_format.space_after = Pt(6)

            # 代码块底纹
            if "Source Code" in style_name or "Code" in style_name:
                para.paragraph_format.space_before = Pt(3)
                para.paragraph_format.space_after = Pt(3)
                for run in para.runs:
                    run.font.name = "Consolas"
                    try:
                        run._element.rPr.rFonts.set(qn("w:eastAsia"), "等线")
                    except Exception:
                        pass
                    run.font.size = Pt(9.5)

                p_pr = para._p.get_or_add_pPr()
                shd = p_pr.find(qn("w:shd"))
                if shd is None:
                    shd = OxmlElement("w:shd")
                    p_pr.append(shd)
                shd.set(qn("w:fill"), "F6F6F6")

            # 正文中文字体兜底
            if style_name in ("Normal", "Body Text") or not style_name:
                for run in para.runs:
                    if run.text.strip():
                        if not run.font.size:
                            run.font.size = Pt(11)
                        try:
                            run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
                        except Exception:
                            pass

        # 图片最大宽度控制
        try:
            section = doc.sections[0]
            max_width = section.page_width - section.left_margin - section.right_margin
            max_width = int(max_width * 0.92)
            for shape in doc.inline_shapes:
                if shape.width and shape.width > max_width:
                    ratio = max_width / shape.width
                    shape.width = max_width
                    shape.height = int(shape.height * ratio)
        except Exception:
            pass

        # 表格处理
        for table in doc.tables:
            table.autofit = True
            set_table_borders(table)

            if table.rows:
                set_repeat_table_header(table.rows[0])
                for cell in table.rows[0].cells:
                    set_cell_shading(cell, "EDEDED")
                    for p in cell.paragraphs:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for run in p.runs:
                            run.bold = True
                            run.font.size = Pt(10.5)
                            try:
                                run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
                            except Exception:
                                pass

            for row in table.rows:
                for cell in row.cells:
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    for p in cell.paragraphs:
                        p.paragraph_format.space_before = Pt(0)
                        p.paragraph_format.space_after = Pt(0)
                        p.paragraph_format.line_spacing = 1.2
                        for run in p.runs:
                            if not run.font.size:
                                run.font.size = Pt(10)
                            try:
                                run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
                            except Exception:
                                pass

        doc.save(docx_path)
        if status_callback:
            status_callback("✓ 已完成 Word 文档二次美化：表格、图片、代码块、段落样式。")
        return True
    except Exception as e:
        if status_callback:
            status_callback(f"警告: DOCX 二次美化失败，但转换文件已生成: {e}")
        return False


# =========================
# Markdown -> DOCX
# =========================

def convert_markdown_to_docx(
    input_file,
    output_file,
    reference_docx=None,
    use_builtin_reference=True,
    enable_toc=True,
    toc_depth=3,
    number_sections=False,
    beautify_after=True,
    status_callback=None,
):
    """将 Markdown 文件转换为 Word 文档。"""
    if not os.path.exists(input_file):
        if status_callback:
            status_callback(f"错误: 找不到输入文件 {input_file}")
        return False

    temp_dir = tempfile.mkdtemp(prefix="md2docx_")
    cmd = []

    try:
        if status_callback:
            status_callback(f"正在预处理 Markdown: {input_file}")
        temp_file, _ = preprocess_markdown(input_file, temp_dir)

        output_path = Path(output_file)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        temp_output = os.path.join(temp_dir, "output.docx")

        input_dir = str(Path(input_file).resolve().parent)
        resource_path = os.pathsep.join([input_dir, temp_dir])

        # 优先级：用户指定 reference.docx > 内置美化模板 > Pandoc 默认样式
        effective_reference = None
        if reference_docx and os.path.exists(reference_docx):
            effective_reference = reference_docx
        elif use_builtin_reference:
            template_dir = Path.home() / ".md_docx_converter"
            effective_reference = create_polished_reference_docx(template_dir, status_callback)

        markdown_extensions = (
            "markdown"
            "+pipe_tables"
            "+grid_tables"
            "+fenced_code_blocks"
            "+tex_math_dollars"
            "+raw_html"
            "+yaml_metadata_block"
            "+table_captions"
            "+implicit_figures"
            "+smart"
        )

        cmd = [
            "pandoc",
            temp_file,
            f"--from={markdown_extensions}",
            "--to=docx",
            "--standalone",
            "--wrap=none",
            f"--resource-path={resource_path}",
            "--metadata=lang:zh-CN",
            "-o",
            temp_output,
        ]

        if enable_toc:
            cmd.extend(["--toc", f"--toc-depth={toc_depth}"])
        if number_sections:
            cmd.append("--number-sections")
        if effective_reference:
            cmd.extend(["--reference-doc", effective_reference])

        if status_callback:
            status_callback("开始调用 Pandoc 转换 Markdown → Word。")
            if effective_reference:
                status_callback(f"使用样式模板: {effective_reference}")

        run_subprocess(cmd, cwd=input_dir)

        if not os.path.exists(temp_output):
            if status_callback:
                status_callback("错误: Pandoc 执行完成，但没有生成 DOCX 文件。")
            return False

        shutil.copy2(temp_output, output_file)

        if beautify_after:
            beautify_docx(output_file, status_callback)

        if status_callback:
            status_callback(f"✓ 转换成功! 已生成: {output_file}")
        return True

    except subprocess.CalledProcessError as e:
        if status_callback:
            status_callback(f"错误: Pandoc 转换失败。\n命令: {' '.join(cmd)}\n详细信息: {e.stderr}")
        return False
    except Exception as e:
        if status_callback:
            status_callback(f"错误: {str(e)}")
        return False
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


# =========================
# DOCX -> Markdown
# =========================

def convert_docx_to_markdown_by_pandoc(input_file, output_file, images_folder=None, status_callback=None):
    """优先使用 Pandoc 将 DOCX 转 Markdown。"""
    if not check_pandoc_installed():
        return False

    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    if images_folder is None:
        images_folder = output_path.parent / "images"
    images_folder = Path(images_folder)
    images_folder.mkdir(parents=True, exist_ok=True)

    cmd = [
        "pandoc",
        input_file,
        "--from=docx",
        "--to=gfm+tex_math_dollars",
        "--wrap=none",
        f"--extract-media={images_folder}",
        "-o",
        output_file,
    ]

    if status_callback:
        status_callback("开始调用 Pandoc 转换 Word → Markdown。")
        status_callback(f"图片将提取到: {images_folder}")

    try:
        run_subprocess(cmd, cwd=str(Path(input_file).resolve().parent))
        if status_callback:
            status_callback(f"✓ 转换成功! 已生成: {output_file}")
        return True
    except subprocess.CalledProcessError as e:
        if status_callback:
            status_callback(f"警告: Pandoc DOCX→MD 转换失败，将尝试 python-docx 兜底。\n{e.stderr}")
        return False


def iter_block_items(doc):
    """按顺序生成文档中的段落和表格，供兜底方案使用。"""
    body = doc.element.body
    for child in body.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, doc)
        elif isinstance(child, CT_Tbl):
            yield Table(child, doc)


def process_paragraph_images(para, md_file, image_index, images_folder):
    """兜底方案：处理段落中的图片。"""
    for run in para.runs:
        try:
            drawings = run._element.xpath(".//w:drawing")
        except Exception:
            drawings = []
        for drawing in drawings:
            try:
                blip_ids = drawing.xpath(".//a:blip/@r:embed")
                if not blip_ids:
                    continue
                image_index += 1
                image_filename = Path(images_folder) / f"image_{image_index}.png"
                image_rel = run.part.related_parts[blip_ids[0]]
                image_bytes = image_rel.blob
                with open(image_filename, "wb") as img_file:
                    img_file.write(image_bytes)
                md_file.new_paragraph(f"![图片{image_index}]({image_filename.as_posix()})")
            except Exception as e:
                print(f"提取图片时出错: {e}")
    return image_index


def process_table(table, md_file):
    """兜底方案：处理表格。"""
    rows = len(table.rows)
    cols = len(table.columns)
    if rows <= 0 or cols <= 0:
        return

    headers = [cell.text.strip() for cell in table.rows[0].cells]
    table_data = []
    for i in range(1, rows):
        row_data = [cell.text.strip() for cell in table.rows[i].cells]
        if any(row_data):
            table_data.append(row_data)

    if headers and table_data:
        flat_text = headers + [item for row in table_data for item in row]
        md_file.new_table(columns=len(headers), rows=len(table_data) + 1, text=flat_text)


def convert_docx_to_markdown_fallback(input_file, output_file, images_folder=None, status_callback=None):
    """python-docx + mdutils 兜底转换。格式保留能力弱于 Pandoc。"""
    if not DOCX_TO_MD_FALLBACK_AVAILABLE:
        if status_callback:
            status_callback("错误: 缺少必要库，请安装: pip install python-docx mdutils pillow")
        return False

    try:
        output_path = Path(output_file)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        if images_folder is None:
            images_folder = output_path.parent / "images"
        images_folder = Path(images_folder)
        images_folder.mkdir(parents=True, exist_ok=True)

        md_file = MdUtils(file_name=str(output_path.with_suffix("")), title="")
        doc = Document(input_file)
        image_index = 0

        for block in iter_block_items(doc):
            if isinstance(block, Paragraph):
                text = block.text.strip()
                if text:
                    style_name = block.style.name if block.style else ""
                    if style_name.startswith("Heading"):
                        level_match = re.search(r"(\d+)", style_name)
                        level = int(level_match.group(1)) if level_match else 1
                        md_file.new_header(level=min(level, 6), title=text)
                    else:
                        md_file.new_paragraph(text)
                image_index = process_paragraph_images(block, md_file, image_index, images_folder)
            elif isinstance(block, Table):
                process_table(block, md_file)

        md_file.create_md_file()
        if status_callback:
            status_callback(f"✓ 兜底转换成功! 已生成: {output_file}")
            if image_index > 0:
                status_callback(f"✓ 提取了 {image_index} 张图片到 {images_folder}")
        return True
    except Exception as e:
        if status_callback:
            status_callback(f"错误: {str(e)}")
        return False


def convert_docx_to_markdown(input_file, output_file, images_folder=None, status_callback=None):
    """DOCX 转 Markdown。优先 Pandoc，失败再兜底。"""
    if not os.path.exists(input_file):
        if status_callback:
            status_callback(f"错误: 找不到输入文件 {input_file}")
        return False

    success = convert_docx_to_markdown_by_pandoc(input_file, output_file, images_folder, status_callback)
    if success:
        return True
    return convert_docx_to_markdown_fallback(input_file, output_file, images_folder, status_callback)


# =========================
# Tkinter GUI
# =========================

class DocumentConverter(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("增强版双向文档转换器 (Markdown ↔ Word)")
        self.geometry("820x680")
        self.configure(padx=15, pady=15)

        self.conversion_direction = tk.StringVar(value="md_to_docx")
        self.input_file = tk.StringVar()
        self.output_file = tk.StringVar()
        self.reference_file = tk.StringVar()
        self.images_folder = tk.StringVar()
        self.auto_open = tk.BooleanVar(value=True)

        self.use_builtin_reference = tk.BooleanVar(value=True)
        self.enable_toc = tk.BooleanVar(value=True)
        self.toc_depth = tk.IntVar(value=3)
        self.number_sections = tk.BooleanVar(value=False)
        self.beautify_after = tk.BooleanVar(value=True)

        self.log_queue = queue.Queue()
        self.worker_thread = None
        self.convert_button = None

        self.create_widgets()
        self.check_dependencies()
        self.conversion_direction.trace_add("write", self.on_direction_change)

    def create_widgets(self):
        header = tk.Label(self, text="增强版双向文档转换工具", font=("Microsoft YaHei UI", 16, "bold"))
        header.pack(pady=(0, 16))

        main_frame = ttk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True)

        direction_frame = ttk.LabelFrame(main_frame, text="转换方向")
        direction_frame.pack(fill=tk.X, pady=(0, 10))
        direction_inner = ttk.Frame(direction_frame)
        direction_inner.pack(pady=10)
        ttk.Radiobutton(direction_inner, text="Markdown → Word (.docx)", variable=self.conversion_direction,
                        value="md_to_docx").pack(side=tk.LEFT, padx=20)
        ttk.Radiobutton(direction_inner, text="Word (.docx) → Markdown", variable=self.conversion_direction,
                        value="docx_to_md").pack(side=tk.LEFT, padx=20)

        self.input_frame = ttk.LabelFrame(main_frame, text="输入文件")
        self.input_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Entry(self.input_frame, textvariable=self.input_file, width=80).pack(side=tk.LEFT, padx=5, pady=10,
                                                                              fill=tk.X, expand=True)
        ttk.Button(self.input_frame, text="浏览...", command=self.browse_input_file).pack(side=tk.RIGHT, padx=5,
                                                                                          pady=10)

        self.output_frame = ttk.LabelFrame(main_frame, text="输出文件")
        self.output_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Entry(self.output_frame, textvariable=self.output_file, width=80).pack(side=tk.LEFT, padx=5, pady=10,
                                                                                fill=tk.X, expand=True)
        ttk.Button(self.output_frame, text="浏览...", command=self.browse_output_file).pack(side=tk.RIGHT, padx=5,
                                                                                            pady=10)

        self.ref_frame = ttk.LabelFrame(main_frame, text="参考样式文件 reference.docx（可选；不选则使用内置美化模板）")
        self.ref_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Entry(self.ref_frame, textvariable=self.reference_file, width=80).pack(side=tk.LEFT, padx=5, pady=10,
                                                                                 fill=tk.X, expand=True)
        ttk.Button(self.ref_frame, text="浏览...", command=self.browse_reference_file).pack(side=tk.RIGHT, padx=5,
                                                                                            pady=10)

        self.images_frame = ttk.LabelFrame(main_frame, text="图片保存文件夹（Word→Markdown 时使用）")
        ttk.Entry(self.images_frame, textvariable=self.images_folder, width=80).pack(side=tk.LEFT, padx=5, pady=10,
                                                                                   fill=tk.X, expand=True)
        ttk.Button(self.images_frame, text="浏览...", command=self.browse_images_folder).pack(side=tk.RIGHT, padx=5,
                                                                                              pady=10)

        self.options_frame = ttk.LabelFrame(main_frame, text="Markdown→Word 排版选项")
        self.options_frame.pack(fill=tk.X, pady=(0, 10))

        row1 = ttk.Frame(self.options_frame)
        row1.pack(fill=tk.X, padx=8, pady=(8, 2))
        ttk.Checkbutton(row1, text="使用内置中文美化模板", variable=self.use_builtin_reference).pack(side=tk.LEFT,
                                                                                                    padx=(0, 18))
        ttk.Checkbutton(row1, text="生成目录", variable=self.enable_toc).pack(side=tk.LEFT, padx=(0, 18))
        ttk.Label(row1, text="目录层级:").pack(side=tk.LEFT)
        ttk.Spinbox(row1, from_=1, to=6, textvariable=self.toc_depth, width=4).pack(side=tk.LEFT, padx=(5, 18))
        ttk.Checkbutton(row1, text="标题自动编号", variable=self.number_sections).pack(side=tk.LEFT, padx=(0, 18))

        row2 = ttk.Frame(self.options_frame)
        row2.pack(fill=tk.X, padx=8, pady=(2, 8))
        ttk.Checkbutton(row2, text="转换后自动美化表格、图片、代码块", variable=self.beautify_after).pack(side=tk.LEFT)

        ttk.Checkbutton(main_frame, text="转换完成后自动打开文档", variable=self.auto_open).pack(anchor=tk.W,
                                                                                                  pady=(0, 10))

        self.convert_button = ttk.Button(main_frame, text="开始转换", command=self.start_conversion)
        self.convert_button.pack(pady=(8, 14))

        self.progress = ttk.Progressbar(main_frame, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(0, 10))

        status_frame = ttk.LabelFrame(main_frame, text="状态信息")
        status_frame.pack(fill=tk.BOTH, expand=True)
        status_scroll_frame = ttk.Frame(status_frame)
        status_scroll_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        scrollbar = ttk.Scrollbar(status_scroll_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.status_text = tk.Text(status_scroll_frame, height=10, wrap=tk.WORD, yscrollcommand=scrollbar.set)
        self.status_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.status_text.yview)

        self.footer = tk.Label(self, text="")
        self.footer.pack(side=tk.BOTTOM, pady=(10, 0))

        self.on_direction_change()

    def on_direction_change(self, *args):
        direction = self.conversion_direction.get()
        if direction == "md_to_docx":
            self.input_frame.config(text="输入文件 (Markdown)")
            self.output_frame.config(text="输出文件 (Word DOCX)")
            self.ref_frame.pack(fill=tk.X, pady=(0, 10), before=self.options_frame)
            self.images_frame.pack_forget()
            self.options_frame.pack(fill=tk.X, pady=(0, 10))
            self.footer.config(text="提示: Markdown→Word 依赖 Pandoc；美化功能建议安装 python-docx。")
        else:
            self.input_frame.config(text="输入文件 (Word DOCX)")
            self.output_frame.config(text="输出文件 (Markdown)")
            self.ref_frame.pack_forget()
            self.options_frame.pack_forget()
            self.images_frame.pack(fill=tk.X, pady=(0, 10), before=self.options_frame)
            self.footer.config(text="提示: Word→Markdown 优先使用 Pandoc，失败后才使用 python-docx 兜底。")

        self.input_file.set("")
        self.output_file.set("")
        self.reference_file.set("")
        self.images_folder.set("")

    def check_dependencies(self):
        missing_deps = []
        if not check_pandoc_installed():
            missing_deps.append("Pandoc")
        if not PYTHON_DOCX_AVAILABLE:
            missing_deps.append("python-docx（用于 Word 美化和兜底转换）")
        if not MDUTILS_AVAILABLE:
            missing_deps.append("mdutils（仅兜底 DOCX→MD 需要）")

        if missing_deps:
            self.update_status("警告: 检测到以下依赖可能缺失：")
            for dep in missing_deps:
                self.update_status(f"• {dep}")
            self.update_status("建议安装：pip install python-docx mdutils pillow")
        else:
            self.update_status("依赖检查通过：Pandoc、python-docx、mdutils 均可用。")

    def browse_input_file(self):
        direction = self.conversion_direction.get()
        if direction == "md_to_docx":
            filename = filedialog.askopenfilename(
                title="选择 Markdown 文件",
                filetypes=(("Markdown 文件", "*.md *.markdown *.mdown"), ("文本文件", "*.txt"), ("所有文件", "*.*")),
            )
            if filename:
                self.input_file.set(filename)
                self.output_file.set(str(Path(filename).with_suffix(".docx")))
        else:
            filename = filedialog.askopenfilename(
                title="选择 Word 文档",
                filetypes=(("Word 文档", "*.docx"), ("所有文件", "*.*")),
            )
            if filename:
                input_path = Path(filename)
                self.input_file.set(filename)
                self.output_file.set(str(input_path.with_suffix(".md")))
                self.images_folder.set(str(input_path.parent / "images"))

    def browse_output_file(self):
        direction = self.conversion_direction.get()
        if direction == "md_to_docx":
            filename = filedialog.asksaveasfilename(
                title="保存 Word 文件",
                defaultextension=".docx",
                filetypes=(("Word 文档", "*.docx"), ("所有文件", "*.*")),
            )
        else:
            filename = filedialog.asksaveasfilename(
                title="保存 Markdown 文件",
                defaultextension=".md",
                filetypes=(("Markdown 文件", "*.md"), ("文本文件", "*.txt"), ("所有文件", "*.*")),
            )
        if filename:
            self.output_file.set(filename)

    def browse_reference_file(self):
        filename = filedialog.askopenfilename(
            title="选择 reference.docx 样式文件",
            filetypes=(("Word 文档", "*.docx"), ("所有文件", "*.*")),
        )
        if filename:
            self.reference_file.set(filename)

    def browse_images_folder(self):
        folder = filedialog.askdirectory(title="选择图片保存文件夹")
        if folder:
            self.images_folder.set(folder)

    def update_status(self, message):
        self.status_text.insert(tk.END, str(message) + "\n")
        self.status_text.see(tk.END)
        self.update_idletasks()

    def queue_status(self, message):
        self.log_queue.put(str(message))

    def poll_log_queue(self):
        while True:
            try:
                msg = self.log_queue.get_nowait()
            except queue.Empty:
                break
            self.update_status(msg)

        if self.worker_thread and self.worker_thread.is_alive():
            self.after(100, self.poll_log_queue)
        else:
            self.progress.stop()
            self.convert_button.config(state=tk.NORMAL)
            self.poll_log_queue_once_more()

    def poll_log_queue_once_more(self):
        while True:
            try:
                msg = self.log_queue.get_nowait()
            except queue.Empty:
                break
            self.update_status(msg)

    def validate_before_conversion(self):
        input_file = self.input_file.get().strip()
        output_file = self.output_file.get().strip()
        direction = self.conversion_direction.get()

        if not input_file:
            messagebox.showerror("错误", "请选择输入文件")
            return False
        if not output_file:
            messagebox.showerror("错误", "请指定输出文件路径")
            return False
        if not os.path.exists(input_file):
            messagebox.showerror("错误", f"输入文件不存在: {input_file}")
            return False
        if direction == "md_to_docx" and not check_pandoc_installed():
            messagebox.showerror("错误", "Markdown→Word 转换需要 Pandoc，请先安装。")
            return False
        if direction == "docx_to_md" and not check_pandoc_installed() and not DOCX_TO_MD_FALLBACK_AVAILABLE:
            messagebox.showerror("错误", "Word→Markdown 至少需要 Pandoc，或安装 python-docx + mdutils。")
            return False

        try:
            output_dir = os.path.dirname(output_file) or "."
            os.makedirs(output_dir, exist_ok=True)
            test_file = os.path.join(output_dir, ".write_test")
            with open(test_file, "w", encoding="utf-8") as f:
                f.write("test")
            os.remove(test_file)
        except Exception as e:
            messagebox.showerror("错误", f"输出目录无法写入: {str(e)}")
            return False

        return True

    def start_conversion(self):
        if not self.validate_before_conversion():
            return

        self.status_text.delete(1.0, tk.END)
        self.progress.start()
        self.convert_button.config(state=tk.DISABLED)

        input_file = self.input_file.get().strip()
        output_file = self.output_file.get().strip()
        direction = self.conversion_direction.get()

        self.queue_status(f"开始处理: {input_file}")
        self.queue_status(f"输出位置: {output_file}")

        def worker():
            try:
                if direction == "md_to_docx":
                    reference_file = self.reference_file.get().strip() or None
                    success = convert_markdown_to_docx(
                        input_file=input_file,
                        output_file=output_file,
                        reference_docx=reference_file,
                        use_builtin_reference=self.use_builtin_reference.get(),
                        enable_toc=self.enable_toc.get(),
                        toc_depth=self.toc_depth.get(),
                        number_sections=self.number_sections.get(),
                        beautify_after=self.beautify_after.get(),
                        status_callback=self.queue_status,
                    )
                else:
                    images_folder = self.images_folder.get().strip() or None
                    success = convert_docx_to_markdown(
                        input_file=input_file,
                        output_file=output_file,
                        images_folder=images_folder,
                        status_callback=self.queue_status,
                    )

                if success:
                    self.queue_status("全部完成。")
                    self.after(0, lambda: messagebox.showinfo("成功", f"转换完成!\n已生成: {output_file}"))
                    if self.auto_open.get():
                        self.after(0, lambda: self.open_output_file(output_file))
                else:
                    self.after(0, lambda: messagebox.showerror("错误", "转换失败，请查看状态信息。"))
            except Exception as e:
                self.queue_status(f"错误: {e}")
                self.after(0, lambda: messagebox.showerror("错误", f"转换过程中发生异常: {e}"))

        self.worker_thread = threading.Thread(target=worker, daemon=True)
        self.worker_thread.start()
        self.after(100, self.poll_log_queue)

    def open_output_file(self, output_file):
        try:
            if sys.platform == "win32":
                os.startfile(output_file)
            elif sys.platform == "darwin":
                subprocess.call(["open", output_file])
            else:
                subprocess.call(["xdg-open", output_file])
        except Exception as e:
            self.update_status(f"警告: 无法自动打开文件: {e}")


def main():
    try:
        app = DocumentConverter()
        app.mainloop()
        return 0
    except Exception as e:
        print(f"程序启动错误: {str(e)}")
        if sys.platform == "win32":
            input("按回车键退出...")
        return 1


if __name__ == "__main__":
    sys.exit(main())
