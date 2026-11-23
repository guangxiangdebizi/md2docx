import hashlib
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm, RGBColor
from lxml import etree
from PIL import Image

from md2docx import core


@pytest.fixture
def source(tmp_path):
    Image.new("RGB", (160, 80), "#194e78").save(tmp_path / "chart.png")
    text = """# 结果

第一段中英混排 Results。公式 $E=mc^2$ 与 $a+b$。[^1]

$$
\\int_0^1 x^2 dx=\\frac{1}{3}
$$

![图 1：结果](chart.png)

| 名称 | 指标 |
|---|---:|
| **模型A** | −0.50% |
| 模型B | 94.80% |

: 表 1：结果表

```python
a = 1
print("a|b")

# retained blank line
```

[^1]: 脚注内容。
"""
    path = tmp_path / "source.md"
    path.write_text(text, encoding="utf-8")
    return path


def xml(path, member="word/document.xml"):
    with zipfile.ZipFile(path) as archive:
        return etree.fromstring(archive.read(member))


@pytest.mark.parametrize("template", ["academic", "report", "official", "simple"])
def test_real_conversion_and_portable_roundtrip(source, tmp_path, template):
    result = core.markdown_to_docx(input_path=str(source), template=template, toc_depth=2,
                                  output_dir=tmp_path / "out")
    word = Path(result["artifacts"]["word"]["path"])
    assert result["counts"] == dict(images=1, tables=1, equations=3, code_blocks=1, footnotes=1, editable_equations=3)
    assert result["artifacts"]["word"]["sha256"] == hashlib.sha256(word.read_bytes()).hexdigest()
    doc = xml(word)
    assert len(doc.xpath("//*[local-name()='oMath']")) == 3
    assert len(doc.xpath("//*[local-name()='drawing']")) == 1
    assert "TOC" in "".join(doc.xpath("//*[local-name()='instrText']/text()"))
    assert xml(word, "word/footnotes.xml").xpath("//*[local-name()='t' and contains(text(), '脚注内容')]")
    assert doc.xpath("//*[local-name()='rStyle' and @*[local-name()='val']='StringTok']")
    styles = xml(word, "word/styles.xml")
    assert styles.xpath("//*[local-name()='style' and @*[local-name()='styleId']='StringTok']//*[local-name()='color']")
    assert doc.xpath("//*[local-name()='tblHeader']")
    spec = next(t for t in core.list_templates() if t["id"] == template)
    expected_font = core.available_font(["仿宋_GB2312", "仿宋"]) if template == "official" else spec["body_font"]
    assert Document(word).styles["Normal"].element.rPr.rFonts.get(qn("w:eastAsia")) == expected_font
    assert "a|b" in "".join(doc.xpath("//*[local-name()='t']/text()"))
    assert Document(word).tables[0].cell(1, 1).text == "−0.50%"
    assert Document(word).tables[0].cell(1, 0).paragraphs[0].runs[0].bold
    assert Document(word).tables[0].cell(2, 1).text == "94.80%"
    back = core.docx_to_markdown(str(word), output_dir=tmp_path / "out")
    moved = tmp_path / "moved"
    with zipfile.ZipFile(back["artifacts"]["bundle"]["path"]) as bundle:
        bundle.extractall(moved)
    text = (moved / "document.md").read_text("utf-8")
    assert "a|b" in text and "脚注内容" in text
    assert str(tmp_path) not in text and "media/" in text and "file:" not in text
    again = core.markdown_to_docx(input_path=str(moved / "document.md"), toc_depth=0, output_dir=tmp_path / "out")
    assert again["counts"]["images"] == 1
    assert again["counts"]["tables"] == 1
    assert again["counts"]["editable_equations"] == 3


def test_failures_and_encoding(source, tmp_path, monkeypatch):
    with pytest.raises(core.ConversionError, match="MISSING_ASSET:missing.png"):
        core.markdown_to_docx(markdown="![missing](missing.png)", output_dir=tmp_path / "out")
    assert not (tmp_path / "out").exists()
    with pytest.raises(core.ConversionError) as error:
        core.markdown_to_docx(markdown="# x", reference_docx=str(tmp_path / "absent.docx"))
    assert error.value.code == "TEMPLATE_NOT_FOUND"
    path = tmp_path / "gb.md"
    path.write_bytes("# 中文\n\n编码测试。".encode("gb18030"))
    result = core.markdown_to_docx(input_path=str(path), output_dir=tmp_path / "out")
    assert result["warnings"][0]["code"] == "ENCODING_FALLBACK"
    path.write_bytes(b"PK\x00\x01")
    with pytest.raises(core.ConversionError) as error:
        core.markdown_to_docx(input_path=str(path))
    assert error.value.code == "INVALID_ENCODING"
    with pytest.raises(core.ConversionError) as error:
        core.docx_to_markdown(str(path))
    assert error.value.code == "INVALID_DOCX"
    with pytest.raises(core.ConversionError) as error:
        core.markdown_to_docx(markdown="x" * (core.MAX_MARKDOWN + 1))
    assert error.value.code == "INPUT_TOO_LARGE"
    for target in ("https://example.com/a.png", "../chart.png", "C:/chart.png"):
        with pytest.raises(core.ConversionError):
            core.markdown_to_docx(markdown=f"![x]({target})")
    monkeypatch.setenv("CONVERSION_TIMEOUT", "0.000001")
    with pytest.raises(core.ConversionError) as error:
        core.markdown_to_docx(markdown="# Timeout")
    assert error.value.code == "TIMEOUT"
    monkeypatch.setenv("CONVERSION_TIMEOUT", "60")
    assert core.markdown_to_docx(markdown="# Recovered", output_dir=tmp_path / "out")["ok"]


def test_custom_template_is_not_overwritten(source, tmp_path):
    reference = tmp_path / "reference.docx"
    doc = Document()
    doc.sections[0].left_margin = Cm(4)
    doc.sections[0].header.paragraphs[0].text = "Institution header"
    doc.styles["Heading 1"].font.color.rgb = RGBColor.from_string("AA00AA")
    doc.styles["Normal"].font.name = "Courier New"
    compat = doc.settings.element.find(qn("w:compat"))
    mode = core.OxmlElement("w:compatSetting")
    for name, value in (("name", "compatibilityMode"),
                        ("uri", "http://schemas.microsoft.com/office/word"), ("val", "14")):
        mode.set(qn(f"w:{name}"), value)
    for old in compat.findall(qn("w:compatSetting")):
        if old.get(qn("w:name")) == "compatibilityMode":
            compat.remove(old)
    compat.append(mode)
    for name, value in (("kinsoku", "0"), ("overflowPunct", "0"), ("snapToGrid", "1")):
        node = core.OxmlElement(f"w:{name}")
        node.set(qn("w:val"), value)
        doc.styles["Normal"].element.get_or_add_pPr().append(node)
    grid = doc.sections[0]._sectPr.find(qn("w:docGrid"))
    grid.set(qn("w:type"), "linesAndChars")
    doc.save(reference)
    result = core.markdown_to_docx(input_path=str(source), reference_docx=str(reference), output_dir=tmp_path / "out")
    converted = Document(result["artifacts"]["word"]["path"])
    assert abs(converted.sections[0].left_margin.cm - 4) < 0.01
    assert converted.sections[0].header.paragraphs[0].text == "Institution header"
    assert str(converted.styles["Heading 1"].font.color.rgb) == "AA00AA"
    assert converted.styles["Normal"].font.name == "Courier New"
    assert converted.settings.element.xpath("./w:compat/w:compatSetting[@w:name='compatibilityMode' and @w:val='14']")
    for name, value in (("kinsoku", "0"), ("overflowPunct", "0"), ("snapToGrid", "1")):
        assert converted.styles["Normal"].element.pPr.find(qn(f"w:{name}")).get(qn("w:val")) == value
    assert converted.sections[0]._sectPr.find(qn("w:docGrid")).get(qn("w:type")) == "linesAndChars"
    assert not converted.tables[0]._tbl.tblPr.findall(qn("w:tblBorders"))
    assert result["template"] == "custom"


@pytest.mark.parametrize("from_file", [False, True])
def test_soft_breaks_join_without_changing_explicit_breaks(tmp_path, from_file):
    markdown = (
        "中文\n连续段落。\n\nEnglish\nwords stay together.\n\n"
        "中英\nEnglish\n混排。\n\n中文**强调\n内容**继续。\n\n"
        "第 $i$ 名学生\n的得分。\n\n显式  \n硬换行。\n\n"
        "显式\\\n反斜杠换行。\n\n"
        "> 引用\n> 连续。\n\n- 列表\n  连续。\n\n"
        "脚注。[^1]\n\n[^1]: English\n    footnote.\n\n"
        "```text\nfirst|line\nsecond line\n```\n"
    )
    if from_file:
        source = tmp_path / "wrapped.md"
        source.write_text(markdown, encoding="utf-8")
        args = {"input_path": str(source)}
    else:
        args = {"markdown": markdown}
    result = core.markdown_to_docx(**args, template="simple", output_dir=tmp_path / "out")
    path = result["artifacts"]["word"]["path"]
    paragraphs = [p.text for p in Document(path).paragraphs]
    for expected in ("中文连续段落。", "English words stay together.", "中英 English 混排。",
                     "中文强调内容继续。", "显式\n硬换行。", "显式\n反斜杠换行。", "引用连续。", "列表连续。"):
        assert expected in paragraphs
    # python-docx omits OMML text; check both sides and the editable math node.
    assert "第  名学生的得分。" in paragraphs
    document = xml(path)
    assert len(document.xpath("//*[local-name()='oMath']")) == 1
    assert len(document.xpath("//*[local-name()='br' and not(@*[local-name()='type'])]")) == 3
    assert "first|line\nsecond line" in paragraphs
    footnotes = xml(path, "word/footnotes.xml")
    assert "English footnote." in "".join(footnotes.xpath("//*[local-name()='t']/text()"))
    assert not footnotes.xpath("//*[local-name()='br']")


def test_original_fixture_missing_then_complete(tmp_path):
    source = Path(__file__).resolve().parents[1] / "test.md"
    with pytest.raises(core.ConversionError, match="MISSING_ASSET:test_image.png"):
        core.markdown_to_docx(input_path=str(source))
    image = tmp_path / "image.png"
    Image.new("RGB", (80, 40), "green").save(image)
    result = core.markdown_to_docx(input_path=str(source), assets=[core.Asset("test_image.png", path=str(image))], output_dir=tmp_path / "out")
    assert result["counts"]["tables"] == 2
    assert result["counts"]["images"] == 1
    assert result["counts"]["editable_equations"] == 4


def test_cli_and_headless_import(source, tmp_path):
    subprocess.run([sys.executable, "-c", "import md2docx.core, sys; assert 'tkinter' not in sys.modules"], check=True)
    target = tmp_path / "cli.docx"
    subprocess.run([sys.executable, "-m", "md2docx.cli", "to-docx", str(source), "-o", str(target),
                    "--output-dir", str(tmp_path / "out")], check=True, capture_output=True)
    assert Document(target).tables
    subprocess.run([sys.executable, "-m", "md2docx.cli", "to-md", str(target), "-o", str(tmp_path / "restored.md"),
                    "--output-dir", str(tmp_path / "out")], check=True, capture_output=True)
    assert (tmp_path / "restored.md").is_file()
    assert list((tmp_path / "media").glob("*"))


def test_formula_degradation_is_reported(tmp_path):
    result = core.markdown_to_docx(markdown=r"Unsupported $\notARealMathCommand{x}$.",
                                  output_dir=tmp_path / "out")
    assert result["ok"]
    assert result["counts"]["editable_equations"] == 0
    assert any(w["code"] == "FORMULA_CONVERSION_FAILED" for w in result["warnings"])
    assert any(w["code"] == "PANDOC_WARNING" for w in result["warnings"])


def test_optional_gui_uses_core(source, tmp_path, monkeypatch):
    import time
    try:
        from md2docx.gui import DocumentConverter
        app = DocumentConverter()
    except Exception as exc:
        if isinstance(exc, ImportError) or exc.__class__.__name__ == "TclError":
            pytest.skip("Tk/display unavailable")
        raise
    monkeypatch.setenv("OUTPUT_DIR", str(tmp_path / "out"))
    app.withdraw()
    try:
        word = tmp_path / "gui.docx"
        app.source.set(str(source))
        app.destination.set(str(word))
        app.convert()
        deadline = time.monotonic() + 30
        while str(app.button["state"]) != "normal" and time.monotonic() < deadline:
            app.update()
            time.sleep(0.02)
        assert word.is_file()
        assert "Created Word" in app.log.get("1.0", "end")
        restored = tmp_path / "gui-restored.md"
        app.direction.set("to-md")
        app.source.set(str(word))
        app.destination.set(str(restored))
        app.convert()
        deadline = time.monotonic() + 30
        while str(app.button["state"]) != "normal" and time.monotonic() < deadline:
            app.update()
            time.sleep(0.02)
        assert restored.is_file()
        assert list((tmp_path / "media").glob("*"))
    finally:
        app.destroy()


@pytest.mark.skipif(sys.platform != "win32", reason="Word COM is Windows-only")
def test_word_can_update_real_table_of_contents(source, tmp_path):
    pytest.importorskip("win32com.client")
    result = core.markdown_to_docx(input_path=str(source), toc_depth=2, output_dir=tmp_path / "out")
    # Keep Word's COM apartment separate from Tk and async test event loops.
    script = '''
import sys
import win32com.client
import pywintypes
try:
    word = win32com.client.DispatchEx("Word.Application")
except pywintypes.com_error:
    sys.exit(77)
word.Visible = False
word.DisplayAlerts = 0
try:
    doc = word.Documents.Open(sys.argv[1], AddToRecentFiles=False)
    try:
        assert doc.CompatibilityMode == 15
        assert doc.TablesOfContents.Count == 1
        doc.TablesOfContents(1).Update()
        doc.Repaginate()
        text = doc.TablesOfContents(1).Range.Text
        assert sys.argv[2] in text
        assert any(c.isdigit() for c in text)
        print("TOC_UPDATED")
    finally:
        doc.Close(False)
        doc = None
finally:
    word.Quit()
    word = None
'''
    process = subprocess.run([sys.executable, "-c", script, result["artifacts"]["word"]["path"], "结果"],
                             capture_output=True, timeout=60, check=False)
    if process.returncode == 77:
        pytest.skip("Word is not installed")
    assert process.returncode == 0, process.stderr.decode("utf-8", errors="replace")
    assert b"TOC_UPDATED" in process.stdout
