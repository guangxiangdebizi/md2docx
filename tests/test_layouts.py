from pathlib import Path
import zipfile

import pytest
from docx import Document
from docx.oxml.ns import qn

from md2docx.core import markdown_to_docx


@pytest.mark.parametrize("template", ["official", "academic", "report", "simple"])
def test_real_genre_examples(template, tmp_path):
    source = Path(__file__).resolve().parents[1] / "docs/examples" / f"{template}.md"
    result = markdown_to_docx(input_path=str(source), template=template, output_dir=tmp_path)
    doc = Document(result["artifacts"]["word"]["path"])
    paragraphs = "\n".join(p.text for p in doc.paragraphs)
    normal = doc.styles["Normal"]
    assert doc.settings.element.xpath("./w:compat/w:compatSetting[@w:name='compatibilityMode' and @w:val='15']")
    for paragraph in doc.element.body.xpath(".//w:p"):
        for name, value in (("kinsoku", "1"), ("overflowPunct", "1"), ("snapToGrid", "0")):
            assert paragraph.pPr.find(qn(f"w:{name}")).get(qn("w:val")) == value
    for name in ("Normal", "Body Text", "First Paragraph", "Heading 1", "Title", "Image Caption"):
        for option, value in (("kinsoku", "1"), ("overflowPunct", "1"), ("snapToGrid", "0")):
            assert doc.styles[name].element.pPr.find(qn(f"w:{option}")).get(qn("w:val")) == value
    assert all(s._sectPr.find(qn("w:docGrid")).get(qn("w:type")) == "default" for s in doc.sections)
    if template == "official":
        section = doc.sections[0]
        assert [round(getattr(section, side + "_margin").cm, 2) for side in ("top", "bottom", "left", "right")] == [3.7, 3.5, 2.8, 2.6]
        assert normal.font.size.pt == 16
        assert abs(normal.paragraph_format.line_spacing.pt - 28.35) < 0.1
        assert doc.styles["Title"].font.size.pt == 22
        assert doc.styles["Heading 1"].font.name == "黑体"
        assert doc.styles["Heading 1"].element.rPr.rFonts.get(qn("w:eastAsiaTheme")) is None
        assert doc.styles["Heading 2"].font.name == "楷体"
        assert doc.styles["Heading 3"].font.bold
        assert "青园管〔2026〕18号" in paragraphs
        assert paragraphs.rstrip().endswith("2026年11月23日")
        assert section.footer.paragraphs[0].alignment == 2
        assert section.even_page_footer.paragraphs[0].alignment == 0
        assert "PAGE" in section.footer._element.xml
        assert doc.styles["Footer"].font.size.pt == 14
        assert doc.settings.odd_and_even_pages_header_footer
    elif template == "academic":
        assert normal.font.size.pt == 12 and normal.paragraph_format.line_spacing == 1.5
        assert "摘要：" in paragraphs and "关键词：" in paragraphs
        assert "2.1.1 均值计算" in paragraphs
        assert "表 1" in paragraphs and "图 1" in paragraphs
        refs = [p for p in doc.paragraphs if p.text.startswith("[1]")]
        assert refs[0].paragraph_format.first_line_indent.pt == -21
        borders = doc.tables[0]._tbl.tblPr.find(qn("w:tblBorders"))
        assert borders.find(qn("w:insideV")).get(qn("w:val")) == "nil"
    elif template == "report":
        assert "2026年第三季度工作总结" in paragraphs
        assert "青禾产品与运营中心" in paragraphs and "2026年10月15日" in paragraphs
        assert len(doc.element.body.xpath(".//w:br[@w:type='page']")) >= 2
        assert "TOC" in doc.element.body.xml
        assert doc.styles["Heading 1"].element.pPr.find(qn("w:pBdr")) is not None
        assert doc.tables[0].cell(0, 0)._tc.get_or_add_tcPr().find(qn("w:shd")) is not None
        assert doc.sections[0].header.paragraphs[0].text == "2026年第三季度工作总结"
    else:
        assert normal.font.name == "微软雅黑"
        assert normal.paragraph_format.line_spacing == 1.5
    with zipfile.ZipFile(result["artifacts"]["word"]["path"]) as archive:
        assert archive.testzip() is None
