# md2docx

**双向文档转换器** — 一个带图形界面的 Markdown 与 Word (.docx) 双向转换工具。

专为中文用户优化，解决了中文编码和中文路径导致的常见乱码问题。

## 功能特性

- **Markdown → Word**：基于 Pandoc，支持自定义样式模板、自动生成目录
- **Word → Markdown**：基于 python-docx，支持提取嵌入图片、保留表格结构
- **中文友好**：自动检测文件编码（UTF-8 / GB18030 / GBK），中文路径安全处理
- **图形界面**：基于 tkinter，无需命令行操作
- **跨平台**：支持 Windows / macOS / Linux

## 截图

> 启动后的主界面：

![screenshot](docs/screenshot.png)

*（如果你还没有截图，运行程序后截一张放到 `docs/` 目录即可）*

## 安装

### 前置依赖

- **Python 3.7+**
- **Pandoc**（Markdown → Word 方向需要）

  下载安装：[https://pandoc.org/installing.html](https://pandoc.org/installing.html)

### 安装 Python 依赖

```bash
pip install -r requirements.txt
```

## 使用方法

### 图形界面

```bash
python gui_converter.py
```

1. 选择转换方向（Markdown → Word 或 Word → Markdown）
2. 选择输入文件
3. 输出文件路径会自动生成，也可手动修改
4. （可选）选择参考样式文件或图片保存目录
5. 点击"开始转换"

### 作为模块调用

```python
from gui_converter import convert_markdown_to_docx, convert_docx_to_markdown

# Markdown → Word
convert_markdown_to_docx("input.md", "output.docx")

# Word → Markdown
convert_docx_to_markdown("input.docx", "output.md", images_folder="./images")
```

## 依赖说明

| 依赖 | 用途 | 必须？ |
|------|------|--------|
| Python 3.7+ | 运行环境 | 是 |
| tkinter | 图形界面 | 是（通常随 Python 安装） |
| Pandoc | MD → DOCX 转换引擎 | MD → DOCX 方向需要 |
| python-docx | 读取 Word 文档 | DOCX → MD 方向需要 |
| mdutils | 生成 Markdown 文件 | DOCX → MD 方向需要 |
| Pillow | 图片处理 | DOCX → MD 方向推荐 |

## 项目结构

```
md2docx/
├── gui_converter.py    # 主程序（GUI + 转换逻辑）
├── requirements.txt    # Python 依赖
├── LICENSE             # MIT 许可证
└── README.md           # 本文件
```

## 常见问题

### Pandoc 未安装

如果只需要 Word → Markdown 方向，可以不安装 Pandoc。程序启动时会自动检测并提示。

### 中文乱码

程序会自动尝试 UTF-8、GB18030、GBK、ISO-8859-1 等编码读取文件。如果仍有问题，请确保源文件以 UTF-8 编码保存。

### 表格转换异常

Pandoc 要求 Markdown 表格前后必须有空行，程序已内置自动修复逻辑。如果表格仍然异常，请检查源文件的表格格式是否规范。

## 贡献

欢迎提交 Issue 和 Pull Request！

1. Fork 本仓库
2. 创建你的特性分支 (`git checkout -b feature/amazing-feature`)
3. 提交你的修改 (`git commit -m 'Add some amazing feature'`)
4. 推送到分支 (`git push origin feature/amazing-feature`)
5. 提交 Pull Request

## 许可证

本项目基于 [MIT 许可证](LICENSE) 开源。

## 作者

[@guangxiangdebizi](https://github.com/guangxiangdebizi)
