#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
双向文档转换器 - 图形界面版
支持 Markdown ↔ Word 文档互相转换
使用tkinter创建简单图形界面，便于无需命令行即可转换文档
支持中文内容和路径，解决乱码问题
"""

import os
import sys
import subprocess
import tkinter as tk
import tempfile
import shutil
import re
import codecs
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

# 尝试导入docx转markdown需要的库
try:
    from docx import Document
    from mdutils.mdutils import MdUtils
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import _Cell, Table
    from docx.text.paragraph import Paragraph

    DOCX_TO_MD_AVAILABLE = True
except ImportError:
    DOCX_TO_MD_AVAILABLE = False


def check_pandoc_installed():
    """检查pandoc是否已安装"""
    try:
        result = subprocess.run(['pandoc', '--version'], check=True, capture_output=True, encoding='utf-8')
        return True
    except (subprocess.CalledProcessError, FileNotFoundError):
        return False


def create_reference_docx():
    """创建参考docx文件，用于设置自定义格式"""
    ref_docx_path = 'reference.docx'
    if not os.path.exists(ref_docx_path):
        try:
            # 使用pandoc生成默认参考文档
            subprocess.run(['pandoc', '--print-default-data-file=reference.docx',
                            '-o', ref_docx_path], check=True, encoding='utf-8')
            return ref_docx_path
        except subprocess.CalledProcessError:
            return None
    return ref_docx_path


def is_table_row(line):
    """检查一行是否是Markdown表格行"""
    stripped = line.strip()
    # 表格行以|开头或结尾，且中间包含|
    if not stripped:
        return False
    # 检查是否是表格行（包含多个|分隔符）
    if '|' in stripped:
        # 分隔符行（如 |---|---|）
        if re.match(r'^\|?[\s\-:]+\|[\s\-:|]+\|?$', stripped):
            return True
        # 数据行（如 | a | b |）
        if stripped.startswith('|') or stripped.endswith('|'):
            return True
    return False


def fix_markdown_tables(content):
    """
    修复Markdown表格格式，确保表格前后有空行
    这是Pandoc正确解析表格所必需的
    """
    lines = content.split('\n')
    result = []

    for i, line in enumerate(lines):
        current_is_table = is_table_row(line)
        prev_is_table = is_table_row(lines[i - 1]) if i > 0 else False
        prev_is_empty = (lines[i - 1].strip() == '') if i > 0 else True

        # 如果当前行是表格行，但前一行不是表格行也不是空行
        # 需要在表格前插入空行
        if current_is_table and not prev_is_table and not prev_is_empty:
            result.append('')  # 插入空行

        result.append(line)

        # 如果当前行是表格行，检查下一行
        if current_is_table and i < len(lines) - 1:
            next_line = lines[i + 1]
            next_is_table = is_table_row(next_line)
            next_is_empty = (next_line.strip() == '')
            # 如果下一行不是表格行也不是空行，需要在表格后插入空行
            # 这个在下一次循环中会自动处理，所以这里不需要额外操作

    return '\n'.join(result)


def preprocess_markdown(input_file, temp_dir=None):
    """
    预处理Markdown文件，确保正确的编码和处理

    Args:
        input_file: 原始Markdown文件路径
        temp_dir: 临时目录，如果为None则创建新的

    Returns:
        tuple: (临时文件路径, 是否创建了临时目录)
    """
    created_temp_dir = False
    if temp_dir is None:
        temp_dir = tempfile.mkdtemp(prefix="md2docx_")
        created_temp_dir = True

    # 创建临时文件名（无中文路径）
    temp_file = os.path.join(temp_dir, "temp_content.md")

    try:
        # 读取原始文件内容（尝试不同编码）
        content = None
        encodings = ['utf-8', 'gb18030', 'gbk', 'iso-8859-1']

        for encoding in encodings:
            try:
                with codecs.open(input_file, 'r', encoding=encoding) as f:
                    content = f.read()
                break
            except UnicodeDecodeError:
                continue

        if content is None:
            raise ValueError(f"无法以任何已知编码读取文件: {input_file}")

        # 修复Markdown表格格式（确保表格前后有空行）
        content = fix_markdown_tables(content)

        # 将处理后的内容写入临时文件
        with codecs.open(temp_file, 'w', encoding='utf-8') as f:
            f.write(content)

        return temp_file, created_temp_dir
    except Exception as e:
        if created_temp_dir:
            try:
                shutil.rmtree(temp_dir)
            except:
                pass
        raise e


def convert_markdown_to_docx(input_file, output_file, reference_docx=None, status_callback=None):
    """
    将Markdown文件转换为Word文档(.docx)

    Args:
        input_file: Markdown文件路径
        output_file: 输出Word文件路径
        reference_docx: 可选的参考docx文件路径，用于设置样式
        status_callback: 用于更新状态的回调函数
    """
    if not os.path.exists(input_file):
        if status_callback:
            status_callback(f"错误: 找不到输入文件 {input_file}")
        return False

    # 创建临时目录
    temp_dir = tempfile.mkdtemp(prefix="md2docx_")
    temp_file = None
    created_temp = False

    try:
        # 预处理Markdown文件
        if status_callback:
            status_callback(f"正在处理文件: {input_file}")

        temp_file, created_temp = preprocess_markdown(input_file, temp_dir)

        # 准备输出路径
        output_path = Path(output_file)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        # 创建临时输出文件（避免中文路径问题）
        temp_output = os.path.join(temp_dir, "output.docx")

        # Pandoc 会相对于当前 Markdown 文件的位置解析相对图片路径。
        # 这里 Markdown 被复制到了临时目录，如果不额外指定资源搜索路径，
        # 像 images/foo.png 这样的引用会在临时目录下查找，最终导致 DOCX 丢图。
        input_dir = str(Path(input_file).resolve().parent)
        resource_path = os.pathsep.join([input_dir, temp_dir])

        # 准备命令
        cmd = [
            'pandoc',
            temp_file,
            '--from=markdown-smart',  # 使用标准markdown解析，避免smart扩展
            '--to=docx',
            '--standalone',
            '--wrap=none',
            '--toc',  # 添加目录
            f'--resource-path={resource_path}',
            '-o', temp_output,
            '--metadata=lang:zh-CN',  # 指定中文元数据
        ]

        # 如果存在参考样式文件
        if reference_docx and os.path.exists(reference_docx):
            cmd.extend(['--reference-doc', reference_docx])

        if status_callback:
            status_callback(f"开始转换: {input_file} -> {output_file}")
            status_callback(f"执行命令: {' '.join(cmd)}")

        # 执行转换
        result = subprocess.run(
            cmd,
            check=True,
            capture_output=True,
            text=True,
            encoding='utf-8',
            cwd=input_dir
        )

        # 将临时输出文件复制到最终位置
        if os.path.exists(temp_output):
            shutil.copy2(temp_output, output_file)
            if status_callback:
                status_callback(f"✓ 转换成功! 已生成: {output_file}")
            return True
        else:
            if status_callback:
                status_callback(f"错误: 未生成输出文件，命令执行成功但无输出")
            return False

    except subprocess.CalledProcessError as e:
        if status_callback:
            status_callback(f"错误: 转换失败\n命令: {' '.join(cmd)}\n详细信息: {e.stderr}")
        return False
    except Exception as e:
        if status_callback:
            status_callback(f"错误: {str(e)}")
        return False
    finally:
        # 清理临时目录
        try:
            if temp_dir and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir)
        except Exception as e:
            if status_callback:
                status_callback(f"警告: 清理临时文件失败: {str(e)}")


def iter_block_items(doc):
    """
    按顺序生成文档中的段落和表格
    """
    # 直接使用文档对象的各个部分
    all_blocks = []

    # 获取所有段落
    for paragraph in doc.paragraphs:
        all_blocks.append(('paragraph', paragraph))

    # 获取所有表格
    for table in doc.tables:
        all_blocks.append(('table', table))

    # 根据元素在文档中的顺序排序
    # 使用元素在XML中的位置作为排序依据
    try:
        all_blocks.sort(key=lambda x: x[1]._element.getparent().index(x[1]._element))
    except:
        # 如果排序失败，保持原顺序
        pass

    # 返回排序后的元素
    for block_type, block in all_blocks:
        if block_type == 'paragraph':
            yield Paragraph(block._element, block._parent)
        elif block_type == 'table':
            yield Table(block._element, block._parent)


def process_paragraph_images(para, md_file, image_index, images_folder):
    """处理段落中的图片并返回最新的image_index"""
    for run in para.runs:
        if hasattr(run, '_element') and run._element.drawing_lst:
            for drawing in run._element.drawing_lst:
                # 保存图片
                image_index += 1
                image_filename = f"{images_folder}/image_{image_index}.png"

                # 从文档中提取图片
                try:
                    # 使用包关系来获取图片
                    doc_part = run.part
                    image_rel = doc_part.related_parts[drawing.xpath('.//a:blip/@r:embed')[0]]
                    image_bytes = image_rel.blob

                    # 保存图片文件
                    with open(image_filename, 'wb') as img_file:
                        img_file.write(image_bytes)

                    # 添加图片到 Markdown
                    md_file.new_paragraph(f"![图片{image_index}]({image_filename})")
                except Exception as e:
                    print(f"提取图片时出错: {e}")
    return image_index


def process_table(table, md_file):
    """处理表格并添加到Markdown文件"""
    rows = len(table.rows)
    cols = len(table.columns)

    if rows > 0 and cols > 0:
        # 获取表头
        headers = []
        for cell in table.rows[0].cells:
            headers.append(cell.text.strip())

        # 获取表格数据
        table_data = []
        for i in range(1, rows):
            row_data = []
            for cell in table.rows[i].cells:
                row_data.append(cell.text.strip())
            if any(row_data):  # 只添加非空行
                table_data.append(row_data)

        # 添加表格到 Markdown
        if headers and table_data:
            md_file.new_table(columns=len(headers), rows=len(table_data) + 1,
                              text=headers + [item for sublist in table_data for item in sublist])


def convert_docx_to_markdown(input_file, output_file, images_folder=None, status_callback=None):
    """
    将Word文档(.docx)转换为Markdown文件

    Args:
        input_file: Word文件路径
        output_file: 输出Markdown文件路径
        images_folder: 图片保存文件夹，默认为输出文件同目录下的images文件夹
        status_callback: 用于更新状态的回调函数
    """
    if not DOCX_TO_MD_AVAILABLE:
        if status_callback:
            status_callback("错误: 缺少必要的库，请安装: pip install python-docx mdutils pillow")
        return False

    if not os.path.exists(input_file):
        if status_callback:
            status_callback(f"错误: 找不到输入文件 {input_file}")
        return False

    try:
        # 设置图片文件夹
        if images_folder is None:
            output_path = Path(output_file)
            images_folder = output_path.parent / "images"

        # 创建图片文件夹（如果不存在）
        os.makedirs(images_folder, exist_ok=True)

        if status_callback:
            status_callback(f"开始转换: {input_file} -> {output_file}")
            status_callback(f"图片将保存到: {images_folder}")

        # 创建 Markdown 文件
        md_file = MdUtils(file_name=output_file.replace('.md', ''), title="")

        # 打开 Word 文档
        doc = Document(input_file)

        # 按文档顺序处理所有元素
        image_index = 0
        try:
            for block in iter_block_items(doc):
                if isinstance(block, Paragraph):
                    # 处理段落文本
                    text = block.text.strip()
                    if text:
                        md_file.new_paragraph(text)

                    # 处理段落中的图片
                    image_index = process_paragraph_images(block, md_file, image_index, images_folder)

                elif isinstance(block, Table):
                    # 处理表格
                    process_table(block, md_file)
        except Exception as e:
            if status_callback:
                status_callback(f"处理文档内容时出错: {e}")
                status_callback("尝试使用替代方法...")

            # 如果上面的方法失败，回退到分开处理段落和表格
            # 处理所有段落和图片
            for para in doc.paragraphs:
                text = para.text.strip()
                if text:
                    md_file.new_paragraph(text)

                # 处理图片
                image_index = process_paragraph_images(para, md_file, image_index, images_folder)

            # 处理所有表格
            for table in doc.tables:
                process_table(table, md_file)

        # 保存 Markdown 到文件
        md_file.create_md_file()

        if status_callback:
            status_callback(f"✓ 转换成功! 已生成: {output_file}")
            if image_index > 0:
                status_callback(f"✓ 提取了 {image_index} 张图片到 {images_folder}")

        return True

    except Exception as e:
        if status_callback:
            status_callback(f"错误: {str(e)}")
        return False


class DocumentConverter(tk.Tk):
    def __init__(self):
        super().__init__()

        # 窗口设置
        self.title("双向文档转换器 (Markdown ↔ Word)")
        self.geometry("750x600")
        self.configure(padx=15, pady=15)

        # 初始化变量
        self.conversion_direction = tk.StringVar(value="md_to_docx")
        self.input_file = tk.StringVar()
        self.output_file = tk.StringVar()
        self.reference_file = tk.StringVar()
        self.images_folder = tk.StringVar()
        self.auto_open = tk.BooleanVar(value=True)

        # 创建界面
        self.create_widgets()

        # 检查依赖
        self.check_dependencies()

        # 绑定方向改变事件
        self.conversion_direction.trace('w', self.on_direction_change)

    def create_widgets(self):
        # 设置字体
        header_font = ('Arial', 12, 'bold')

        # 标题
        header = tk.Label(self, text="双向文档转换工具", font=('Arial', 16, 'bold'))
        header.pack(pady=(0, 20))

        # 主框架
        main_frame = ttk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 转换方向选择
        direction_frame = ttk.LabelFrame(main_frame, text="转换方向")
        direction_frame.pack(fill=tk.X, pady=(0, 10))

        direction_inner = ttk.Frame(direction_frame)
        direction_inner.pack(pady=10)

        ttk.Radiobutton(direction_inner, text="Markdown → Word (.docx)",
                        variable=self.conversion_direction, value="md_to_docx").pack(side=tk.LEFT, padx=20)
        ttk.Radiobutton(direction_inner, text="Word (.docx) → Markdown",
                        variable=self.conversion_direction, value="docx_to_md").pack(side=tk.LEFT, padx=20)

        # 输入文件区域
        self.input_frame = ttk.LabelFrame(main_frame, text="输入文件")
        self.input_frame.pack(fill=tk.X, pady=(0, 10))

        input_entry = ttk.Entry(self.input_frame, textvariable=self.input_file, width=70)
        input_entry.pack(side=tk.LEFT, padx=5, pady=10, fill=tk.X, expand=True)

        input_button = ttk.Button(self.input_frame, text="浏览...", command=self.browse_input_file)
        input_button.pack(side=tk.RIGHT, padx=5, pady=10)

        # 输出文件区域
        self.output_frame = ttk.LabelFrame(main_frame, text="输出文件")
        self.output_frame.pack(fill=tk.X, pady=(0, 10))

        output_entry = ttk.Entry(self.output_frame, textvariable=self.output_file, width=70)
        output_entry.pack(side=tk.LEFT, padx=5, pady=10, fill=tk.X, expand=True)

        output_button = ttk.Button(self.output_frame, text="浏览...", command=self.browse_output_file)
        output_button.pack(side=tk.RIGHT, padx=5, pady=10)

        # 参考样式文件区域 (MD->DOCX时显示)
        self.ref_frame = ttk.LabelFrame(main_frame, text="参考样式文件 (可选)")
        self.ref_frame.pack(fill=tk.X, pady=(0, 10))

        ref_entry = ttk.Entry(self.ref_frame, textvariable=self.reference_file, width=70)
        ref_entry.pack(side=tk.LEFT, padx=5, pady=10, fill=tk.X, expand=True)

        ref_button = ttk.Button(self.ref_frame, text="浏览...", command=self.browse_reference_file)
        ref_button.pack(side=tk.RIGHT, padx=5, pady=10)

        # 图片文件夹区域 (DOCX->MD时显示)
        self.images_frame = ttk.LabelFrame(main_frame, text="图片保存文件夹 (可选)")

        images_entry = ttk.Entry(self.images_frame, textvariable=self.images_folder, width=70)
        images_entry.pack(side=tk.LEFT, padx=5, pady=10, fill=tk.X, expand=True)

        images_button = ttk.Button(self.images_frame, text="浏览...", command=self.browse_images_folder)
        images_button.pack(side=tk.RIGHT, padx=5, pady=10)

        # 自动打开选项
        auto_open_check = ttk.Checkbutton(main_frame, text="转换完成后自动打开文档",
                                          variable=self.auto_open)
        auto_open_check.pack(anchor=tk.W, pady=(0, 10))

        # 转换按钮
        convert_button = ttk.Button(main_frame, text="开始转换", command=self.start_conversion)
        convert_button.pack(pady=(10, 20))

        # 进度条
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.pack(fill=tk.X, pady=(0, 10))

        # 状态信息
        status_frame = ttk.LabelFrame(main_frame, text="状态信息")
        status_frame.pack(fill=tk.BOTH, expand=True)

        # 先创建包含滚动条的框架
        status_scroll_frame = ttk.Frame(status_frame)
        status_scroll_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 添加滚动条
        scrollbar = ttk.Scrollbar(status_scroll_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 创建文本框并连接滚动条
        self.status_text = tk.Text(status_scroll_frame, height=8, wrap=tk.WORD,
                                   yscrollcommand=scrollbar.set)
        self.status_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.status_text.yview)

        # 底部信息
        self.footer = tk.Label(self, text="")
        self.footer.pack(side=tk.BOTTOM, pady=(10, 0))

        # 初始化界面状态
        self.on_direction_change()

    def on_direction_change(self, *args):
        """当转换方向改变时更新界面"""
        direction = self.conversion_direction.get()

        if direction == "md_to_docx":
            # MD转DOCX模式
            self.input_frame.config(text="输入文件 (Markdown)")
            self.output_frame.config(text="输出文件 (Word DOCX)")
            self.ref_frame.pack(fill=tk.X, pady=(0, 10))
            self.images_frame.pack_forget()
            self.footer.config(text="注意: Markdown→Word 功能依赖于Pandoc")
        else:
            # DOCX转MD模式
            self.input_frame.config(text="输入文件 (Word DOCX)")
            self.output_frame.config(text="输出文件 (Markdown)")
            self.ref_frame.pack_forget()
            self.images_frame.pack(fill=tk.X, pady=(0, 10))
            self.footer.config(text="注意: Word→Markdown 功能依赖于python-docx和mdutils库")

        # 清空文件路径
        self.input_file.set("")
        self.output_file.set("")
        self.reference_file.set("")
        self.images_folder.set("")

    def check_dependencies(self):
        """检查依赖"""
        missing_deps = []

        # 检查pandoc (MD->DOCX需要)
        if not check_pandoc_installed():
            missing_deps.append("Pandoc (用于MD→DOCX转换)")

        # 检查python库 (DOCX->MD需要)
        if not DOCX_TO_MD_AVAILABLE:
            missing_deps.append("python-docx, mdutils (用于DOCX→MD转换)")

        if missing_deps:
            deps_text = "\n".join([f"• {dep}" for dep in missing_deps])
            self.update_status(f"警告: 缺少以下依赖:\n{deps_text}")

            if "Pandoc" in str(missing_deps):
                self.update_status("安装Pandoc: https://pandoc.org/installing.html")
            if "python-docx" in str(missing_deps):
                self.update_status("安装Python库: pip install python-docx mdutils pillow")

    def browse_input_file(self):
        """浏览并选择输入文件"""
        direction = self.conversion_direction.get()

        if direction == "md_to_docx":
            filename = filedialog.askopenfilename(
                title="选择Markdown文件",
                filetypes=(("Markdown文件", "*.md *.markdown *.mdown"), ("文本文件", "*.txt"), ("所有文件", "*.*"))
            )
            if filename:
                self.input_file.set(filename)
                # 自动设置输出文件名
                input_path = Path(filename)
                output_path = input_path.with_suffix('.docx')
                self.output_file.set(str(output_path))
        else:
            filename = filedialog.askopenfilename(
                title="选择Word文档",
                filetypes=(("Word文档", "*.docx"), ("所有文件", "*.*"))
            )
            if filename:
                self.input_file.set(filename)
                # 自动设置输出文件名
                input_path = Path(filename)
                output_path = input_path.with_suffix('.md')
                self.output_file.set(str(output_path))
                # 自动设置图片文件夹
                images_path = input_path.parent / "images"
                self.images_folder.set(str(images_path))

    def browse_output_file(self):
        """浏览并选择输出文件路径"""
        direction = self.conversion_direction.get()

        if direction == "md_to_docx":
            filename = filedialog.asksaveasfilename(
                title="保存Word文件",
                defaultextension=".docx",
                filetypes=(("Word文档", "*.docx"), ("所有文件", "*.*"))
            )
        else:
            filename = filedialog.asksaveasfilename(
                title="保存Markdown文件",
                defaultextension=".md",
                filetypes=(("Markdown文件", "*.md"), ("文本文件", "*.txt"), ("所有文件", "*.*"))
            )

        if filename:
            self.output_file.set(filename)

    def browse_reference_file(self):
        """浏览并选择参考样式文件"""
        filename = filedialog.askopenfilename(
            title="选择参考样式文件",
            filetypes=(("Word文档", "*.docx"), ("所有文件", "*.*"))
        )
        if filename:
            self.reference_file.set(filename)

    def browse_images_folder(self):
        """浏览并选择图片保存文件夹"""
        folder = filedialog.askdirectory(title="选择图片保存文件夹")
        if folder:
            self.images_folder.set(folder)

    def update_status(self, message):
        """更新状态信息"""
        self.status_text.insert(tk.END, message + "\n")
        self.status_text.see(tk.END)  # 滚动到最新消息
        self.update()  # 更新界面

    def start_conversion(self):
        """开始转换过程"""
        input_file = self.input_file.get()
        output_file = self.output_file.get()
        direction = self.conversion_direction.get()

        # 验证输入
        if not input_file:
            messagebox.showerror("错误", "请选择输入文件")
            return

        if not output_file:
            messagebox.showerror("错误", "请指定输出文件路径")
            return

        # 检查文件是否存在
        if not os.path.exists(input_file):
            messagebox.showerror("错误", f"输入文件不存在: {input_file}")
            return

        # 检查依赖
        if direction == "md_to_docx" and not check_pandoc_installed():
            messagebox.showerror("错误", "Markdown→Word转换需要Pandoc，请先安装")
            return

        if direction == "docx_to_md" and not DOCX_TO_MD_AVAILABLE:
            messagebox.showerror("错误", "Word→Markdown转换需要安装: pip install python-docx mdutils pillow")
            return

        # 检查输出目录是否可写
        try:
            output_dir = os.path.dirname(output_file)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir)
            # 测试写入权限
            test_file = os.path.join(output_dir, ".write_test")
            with open(test_file, 'w') as f:
                f.write("test")
            os.remove(test_file)
        except Exception as e:
            messagebox.showerror("错误", f"输出目录无法写入: {str(e)}")
            return

        # 开始进度条
        self.progress.start()

        # 清除之前的状态信息
        self.status_text.delete(1.0, tk.END)

        # 更新状态
        self.update_status(f"开始处理: {input_file}")
        self.update_status(f"输出位置: {output_file}")

        # 执行转换
        try:
            success = False

            if direction == "md_to_docx":
                reference_file = self.reference_file.get() if self.reference_file.get() else None
                if reference_file:
                    self.update_status(f"参考样式: {reference_file}")

                success = convert_markdown_to_docx(
                    input_file, output_file, reference_file,
                    status_callback=self.update_status
                )
            else:  # docx_to_md
                images_folder = self.images_folder.get() if self.images_folder.get() else None
                if images_folder:
                    self.update_status(f"图片保存到: {images_folder}")

                success = convert_docx_to_markdown(
                    input_file, output_file, images_folder,
                    status_callback=self.update_status
                )

            # 停止进度条
            self.progress.stop()

            # 显示结果
            if success:
                messagebox.showinfo("成功", f"转换完成!\n已生成: {output_file}")

                # 如果勾选了自动打开，则打开生成的文档
                if self.auto_open.get():
                    try:
                        if sys.platform == 'win32':
                            os.startfile(output_file)
                        elif sys.platform == 'darwin':  # macOS
                            subprocess.call(['open', output_file])
                        else:  # Linux
                            subprocess.call(['xdg-open', output_file])
                    except Exception as e:
                        self.update_status(f"警告: 无法自动打开文件: {e}")
            else:
                messagebox.showerror("错误", "转换失败，请查看状态信息以获取详情")
        except Exception as e:
            self.progress.stop()
            self.update_status(f"错误: {str(e)}")
            messagebox.showerror("错误", f"转换过程中发生异常: {str(e)}")


def main():
    try:
        app = DocumentConverter()
        app.mainloop()
        return 0
    except Exception as e:
        print(f"程序启动错误: {str(e)}")
        if sys.platform == 'win32':
            input("按回车键退出...")
        return 1


if __name__ == "__main__":
    sys.exit(main()) 
