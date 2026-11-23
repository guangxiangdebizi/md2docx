# md2docx 2.0
把带公式、表格、代码、脚注和配图的 Markdown 一次转成可编辑中文 Word，也能把 Word 转回 Markdown。
图片随 Markdown 打包为可搬移 ZIP；提供 CLI、桌面 GUI、stdio / HTTP MCP，无需模型、API Key 或账号。

[English](README.en.md) · [Markdown 原稿](docs/examples/sample.md) · [配图](docs/examples/loss.png) · [逆向 ZIP](docs/examples/roundtrip.zip)

## 四套模板的真实效果

四套模板分别使用小论文、季度总结、安全检查通知和产品说明。以下每列展示前两页，由 Microsoft Word 16 COM 更新目录、导出 PDF，再转 PNG；截图未重绘，示例数据在原稿中标明。

| 学术论文：摘要、分级编号、三线表 | 工作报告：封面、独立目录、主题色 |
|---|---|
| [下载 Word](docs/examples/academic.docx) | [下载 Word](docs/examples/report.docx) |
| ![学术论文 Word 实际渲染](docs/academic-page-1.png) | ![工作报告 Word 实际渲染](docs/report-page-1.png) |
| ![学术论文第二页](docs/academic-page-2.png) | ![工作报告第二页](docs/report-page-2.png) |
| [论文原稿](docs/examples/academic.md) | [报告原稿](docs/examples/report.md) |

| 公文：红色机关标志、仿宋、外侧页码 | 简洁通用：无衬线、宽行距 |
|---|---|
| [下载 Word](docs/examples/official.docx) | [下载 Word](docs/examples/simple.docx) |
| ![公文 Word 实际渲染](docs/official-page-1.png) | ![简洁通用 Word 实际渲染](docs/simple-page-1.png) |
| ![公文第二页](docs/official-page-2.png) | ![简洁通用第二页](docs/simple-page-2.png) |
| [公文原稿](docs/examples/official.md) | [产品说明原稿](docs/examples/simple.md) |

## 安装与命令行

要求 Python 3.11+、Pandoc；实测版本为 Python 3.13.3、Pandoc 3.7.0.2。转换服务不需要 Word、桌面或 tkinter；GUI 需要本机 Tk。Word 仅用于生成上面的截图。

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

Linux/macOS 使用 `source .venv/bin/activate`，通过系统包管理器或 [Pandoc 官方发行页](https://github.com/jgm/pandoc/releases/tag/3.7.0.2) 安装引擎。锁定依赖安装：`pip install -r requirements.lock` 后 `pip install --no-deps .`；使用 uv 时执行 `uv sync --frozen`。

```sh
md2docx to-docx draft.md --template report --asset figures/loss.png=/mounted/loss.png
md2docx to-docx draft.md --reference institution.docx --toc-depth 3 --number-sections
md2docx to-docx legacy.md --encoding gb18030
md2docx to-md report.docx --no-bundle -o restored/document.md
python gui_converter.py
# 安装后的 GUI 入口：md2docx-gui
```

CLI 在 stdout 返回 UTF-8 JSON，失败退出码为 1。`-o` 把产物复制到指定路径；逆向时同时复制 `media/`。所有调用还会在 `OUTPUT_DIR/<随机id>/` 发布完整产物。GUI 使用同一个核心，后台转换并显示警告。

## MCP 接入

2026-11-23 通过 `pip index versions mcp` 复核，官方 Python SDK 稳定版为 **2.3.0**，本项目固定该版本。[官方 SDK README](https://github.com/modelcontextprotocol/python-sdk#installation) 推荐安装 `mcp`；v2 将原来的高层 `FastMCP` 更名为 `MCPServer`，这里使用该高层 API，不使用第三方同名包。

### stdio

以下配置可直接用于本次 Windows 工作目录。其他机器只需替换可执行文件与挂载目录。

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

容器：`docker compose up --build`，把输入附件放进 `./input`。Compose 将产物保存在命名卷 `artifacts`，通过返回链接下载；替换为平台挂载目录时，给容器用户授予写权限。镜像固定 Python 3.13.3 与 Pandoc 3.7.0.2，不安装桌面组件。预拉取/构建镜像后可直接启动。公网部署由平台反向代理提供 HTTPS；只向受信平台开放服务端口。

### 三个工具

| 工具 | 输入与用途 |
|---|---|
| `markdown_to_docx` | `markdown` 文本或 `input_path` 文件二选一；`assets` 可选；`template` 默认 `report`；可指定 `reference_docx`、`toc_depth` 0–6、`number_sections`、`filename`、`encoding`。 |
| `docx_to_markdown` | `input_path` 必填；`bundle=true` 默认生成含 `document.md` 和 `media/` 的 ZIP；关闭后仍返回 MD 和各张图片。 |
| `list_templates` | 无参数，返回四套模板的字体、页边距、版本和默认目录层级。 |

图片附件格式：`{"name":"figures/loss.png","path":"/app/input/loss.png"}` 或 `{"name":"figures/loss.png","data_base64":"..."}`。`name` 必须对应 Markdown 的相对图片地址；两种数据来源互斥。支持 PNG、JPEG、GIF、BMP、TIFF 等 Pillow 可解码位图。输入为 Markdown 文件时，也会自动绑定该文件所在目录内的相对图片；不会访问外网图片。

一次传入文本和图片，下载后再读回（先启动上面的 HTTP 服务）：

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
        # 再导出时使用完整 MD 产物，而不是可能截断的 preview。
        again = await client.call_tool("markdown_to_docx", {
            "input_path": data["artifacts"]["markdown"]["path"], "toc_depth": 0
        })
        print(again.structured_content["summary"])

asyncio.run(main())
```

### 返回结构与可恢复错误

每个工具都有 `outputSchema`。MCP 同时返回一句可读摘要和 `structuredContent`；配置下载地址后还返回文件链接。

```json
{
  "ok": true,
  "summary": "Created Word: 1 images, 1 tables, 1 editable equations.",
  "artifacts": {"word": {
    "id": "随机32位十六进制id", "name": "document.docx",
    "path": "OUTPUT_DIR/<id>/document.docx",
    "downloadUrl": "PUBLIC_BASE_URL/files/<id>/document.docx",
    "bytes": 15000, "sha256": "实际文件的SHA-256"
  }},
  "template": "academic",
  "counts": {"images":1,"tables":1,"equations":1,"editable_equations":1,"code_blocks":1,"footnotes":1},
  "warnings": []
}
```

上面是字段示意，真实文件见页面顶部的下载链接。未配置 `PUBLIC_BASE_URL` 时不生成 `downloadUrl`。导入结果还含 `assets`、`text`、`truncated`；正文超过 32 KiB 时仅给 `preview`，完整正文始终在 Markdown 产物中。

- 缺图：`isError=true`，错误码 `MISSING_ASSET`，定位到资源名，不发布残缺 Word。
- 模板不存在或无效：`TEMPLATE_NOT_FOUND` / `INVALID_DOCX`，不静默换模板。
- 公式未转换：`FORMULA_CONVERSION_FAILED` 加 Pandoc 原警告；`editable_equations` 给出实际原生公式数，保留文本回退。
- 编码自动回退 GB18030：`ENCODING_FALLBACK`；二进制或错误编码返回 `INVALID_ENCODING`。
- 超限、超时和忙碌：`INPUT_TOO_LARGE` / `DOCX_TOO_LARGE` / `TIMEOUT` / `BUSY`；忙碌结果提供 `retry_after_s=2`。
- 不启用低保真纯文本兜底；核心结果的 `fallback` 为 `null`。逆向失败直接返回错误。

## 模板和排版

| ID | 默认目录 | 正文 / 页边距（上、下、左、右，cm） |
|---|---:|---|
| `academic` | 关闭 | 宋体 12pt、1.5 倍行距；2.54、2.54、3、3；1 / 1.1 / 1.1.1 标题、三线表、图表自动编号、参考文献悬挂缩进。 |
| `report` | 3 级 | 微软雅黑 11pt；2.3、2.3、2.5、2.5；封面、目录独立成页，标题下划线、表头底纹、报告名页眉。 |
| `official` | 关闭 | 仿宋_GB2312 16pt（回退仿宋）、固定 28.35pt 行距，约 28 字 × 22 行；3.7、3.5、2.8、2.6；22pt 小标宋标题，回退华文中宋或宋体加粗；奇偶页外侧宋体 14pt 页码。 |
| `simple` | 关闭 | 微软雅黑 11pt、1.5 倍行距；各 2.54；黑白无衬线样式。 |

内置模板通过 YAML front matter 传入文档信息。`title` 为文档题目，不需要再写一遍同名一级标题。报告使用 `title` 生成封面；`toc_depth=0` 可关闭目录。

```yaml
---
title: 关于开展2026年冬季安全生产检查的通知
issuing_authority: 青禾园区管理委员会文件
document_number: 青园管〔2026〕18号
signature: 青禾园区管理委员会
date: 2026年11月23日
---
```

公文正文用 `# 一、总体要求`、`## （一）检查范围`、`### 1. 建立台账` 分别对应黑体、楷体、仿宋加粗，均为 16pt。机关标志、发文字号、落款和日期均可省略。Windows 自动检查公文字体，回退时返回 `FONT_FALLBACK`；其他系统使用仿宋与宋体加粗回退。

学术元数据使用 `author`、`affiliation`、`abstract`、`keywords`；摘要和关键词为 10.5pt 楷体。报告使用 `organization`、`date`。完整写法见上面的四份原稿。

图题写作 `![说明](loss.png)`，表题写在表格后的独立行 `: 说明`。学术模板分别自动添加「图 1」「表 1」，其余模板保留原题注。使用 `$...$` / `$$...$$` 生成可编辑 OMML 公式，带语言标记的围栏代码保留语法高亮和竖线，`[^1]` 生成 Word 脚注。目录为 Word 域，打开后按 Ctrl+A、F9 更新。

自带 `reference_docx` 时，以参考文件的字体、标题色、页边距、页眉和表格样式为准；只处理跨页表头、图片限宽和域更新标记。它是样式参考，不负责填充封面或占位符。

## 库库平台封装

平台把附件挂载到 `INPUT_DIR`，调用工具并向用户展示返回的下载链接；不需要用户申请 Token。HTTP `/mcp` 无会话状态，产物位于 `OUTPUT_DIR/<随机id>/`；`GET /files/<随机id>/<文件名>` 返回文件。平台也可直接取 `path` 上传到自己的附件服务。

| 环境变量 | 默认值 | 用途 |
|---|---|---|
| `MCP_TRANSPORT` | `stdio` | `stdio` 或 `http` |
| `HOST` / `PORT` | `0.0.0.0` / `8000` | HTTP 监听地址与端口 |
| `INPUT_DIR` | 当前目录 | MCP 可读输入根目录；同时允许读回 `OUTPUT_DIR` 产物 |
| `OUTPUT_DIR` | `./output` | 产物目录，必须可写 |
| `PUBLIC_BASE_URL` | 未设置 | 外部下载根地址，可含反向代理前缀 |
| `PANDOC_PATH` | `pandoc` | Pandoc 可执行文件 |
| `CONVERSION_TIMEOUT` | `60` | 每个 Pandoc 子进程的秒数上限 |
| `MAX_CONCURRENCY` | `2` | 每实例同时转换数，范围 1–16 |

上限：Markdown 2 MiB，图片附件合计 25 MiB，DOCX 输入 25 MiB / 展开 100 MiB，HTTP 请求 40 MiB。先在临时目录转换和校验，再原子发布；每次调用使用独立目录，同名文件不会覆盖。只读挂载输入；转换不加载远程图片、用户过滤器或原始嵌入指令。

## 测试与示例复现

```sh
pip install ".[test]"
pytest
```

测试使用真实 Pandoc、官方 MCP Client 的 stdio 和 HTTP 连接、真实 HTTP 下载、DOCX XML / 表格读回、ZIP 换目录后再次导出；同时验证缺图、编码、模板保留、超时恢复、公式降级和并发同名产物。无需模型或网络服务。

段落内的单个换行按软换行处理：中文之间直接连接，英文之间保留一个空格；两个尾随空格或反斜杠指定的硬换行、代码块换行仍然保留。内置模板使用 Word 兼容模式 15，启用中文避头尾与标点溢出，并关闭文档网格吸附；自带模板保留其兼容模式和排版设置。

Windows 上重建四套截图：安装 Word 后执行 `pip install ".[preview]"`，再运行 `python scripts/render_examples.py`。脚本通过 Word 导出 PDF，检查各页行首标点，再生成每套前两页截图。DOCX、原稿、图片和往返 ZIP 在 `docs/examples/`，PNG 在 `docs/`，中间 PDF 在忽略的 `output/render/`。

## 局限

- Word、WPS、LibreOffice 的字体回退和分页不同，目标机器需要安装宋体、黑体、微软雅黑与仿宋_GB2312 等所用字体。
- Markdown 不能无损表达修订、批注、文本框或复杂合并表格，导入会列出检测到的特性警告。
- HTML 和原始 TeX 嵌入指令不作为可执行排版内容处理；SVG 请先转成位图。
- 下载路由不提供用户鉴权、链接过期或定时清理；平台负责访问控制、附件保留策略及最终上传下载联调。

MIT License · [Pandoc](https://pandoc.org/) 执行语义转换，python-docx 负责 Word 样式与对象后处理。
