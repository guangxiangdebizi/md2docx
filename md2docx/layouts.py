"""Genre-specific layout for built-in templates only."""

import os
import re

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


def text(value):
    if isinstance(value, dict):
        if value.get("t") == "Str":
            return value["c"]
        if value.get("t") in ("Space", "SoftBreak", "LineBreak"):
            return " "
        return text(value.get("c", ""))
    if isinstance(value, list):
        return "".join(text(v) for v in value)
    return value if isinstance(value, str) else ""


def prepare(ast, identifier):
    metadata = {key: text(value) for key, value in ast["meta"].items()}
    blocks = ast["blocks"]
    # Render metadata ourselves so Pandoc cannot place a second title block.
    ast["meta"] = {}
    if identifier == "academic":
        counters = [0, 0, 0]
        figures, tables = 0, 0

        def visit(node):
            nonlocal figures, tables
            if isinstance(node, dict):
                kind, content = node.get("t"), node.get("c")
                if kind == "Header" and content[0] <= 3:
                    level = content[0] - 1
                    label = text(content[2])
                    if label not in ("参考文献", "References"):
                        counters[level] += 1
                        counters[level + 1:] = [0] * (2 - level)
                        prefix = ".".join(str(max(1, n)) for n in counters[:level + 1])
                        if not re.match(r"^\d+(?:\.\d+)*\s", label):
                            content[2][:0] = [{"t": "Str", "c": prefix}, {"t": "Space"}]
                elif kind == "Figure":
                    figures += 1
                    caption = re.sub(r"^图\s*\d+\s*[:：]?\s*", "", text(content[1][1]))
                    content[1] = [None, [{"t": "Plain", "c": [{"t": "Str", "c": f"图 {figures}　{caption}"}]}]]
                elif kind == "Table":
                    tables += 1
                    caption = re.sub(r"^表\s*\d+\s*[:：]?\s*", "", text(content[1][1]))
                    content[1] = [None, [{"t": "Plain", "c": [{"t": "Str", "c": f"表 {tables}　{caption}"}]}]]
                for child in node.values():
                    visit(child)
            elif isinstance(node, list):
                for child in node:
                    visit(child)

        visit(blocks)
    return metadata


def set_font(target, name, size, bold=False, color="000000"):
    target.font.name = name
    target.font.size = Pt(size)
    target.font.bold = bold
    target.font.color.rgb = RGBColor.from_string(color)
    properties = target.element.get_or_add_rPr()
    properties.rFonts.set(qn("w:eastAsia"), name)
    # Theme fonts override explicit families in Word, including eastAsia.
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        properties.rFonts.attrib.pop(qn(f"w:{key}"), None)
    language = properties.find(qn("w:lang"))
    if language is None:
        language = OxmlElement("w:lang")
        properties.append(language)
    language.set(qn("w:val"), "zh-CN")
    language.set(qn("w:eastAsia"), "zh-CN")


def available_font(candidates):
    if os.name == "nt":
        import winreg
        names = []
        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                    for index in range(winreg.QueryInfoKey(key)[1]):
                        names.append(winreg.EnumValue(key, index)[0].lower())
            except OSError:
                pass
        for candidate in candidates:
            if any(candidate.lower() in name for name in names):
                return candidate
    return candidates[-1]


def style_reference(doc, template):
    # Without this setting Word uses legacy mode 12 and breaks mixed CJK runs.
    compat = doc.settings.element.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        doc.settings.element.append(compat)
    mode = next((node for node in compat if node.get(qn("w:name")) == "compatibilityMode"), None)
    if mode is None:
        mode = OxmlElement("w:compatSetting")
        compat.append(mode)
    for name, value in (("name", "compatibilityMode"),
                        ("uri", "http://schemas.microsoft.com/office/word"), ("val", "15")):
        mode.set(qn(f"w:{name}"), value)
    for style in doc.styles:
        if style.type == WD_STYLE_TYPE.PARAGRAPH:
            chinese_line_breaks(style.element.get_or_add_pPr())
    for section in doc.sections:
        grid = section._sectPr.find(qn("w:docGrid"))
        if grid is None:
            grid = OxmlElement("w:docGrid")
            section._sectPr.append(grid)
        grid.set(qn("w:type"), "default")
    identifier = template["id"]
    if identifier == "official":
        for name in ("Normal", "Body Text", "First Paragraph", "Compact"):
            style = doc.styles[name]
            style.paragraph_format.line_spacing = Pt(28.35)
            style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            style.paragraph_format.first_line_indent = Pt(32)
            style.paragraph_format.space_before = Pt(0)
            style.paragraph_format.space_after = Pt(0)
        for level, name in enumerate(("黑体", "楷体", template["body_font"]), 1):
            style = doc.styles[f"Heading {level}"]
            set_font(style, name, 16, level == 3)
            style.paragraph_format.line_spacing = Pt(28.35)
            style.paragraph_format.space_before = Pt(0)
            style.paragraph_format.space_after = Pt(0)
            style.paragraph_format.first_line_indent = Pt(32)
        set_font(doc.styles["Title"], template["title_font"], 22, template["title_font"] == "宋体")
    elif identifier == "report":
        for level in range(1, 4):
            border = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            for key, value in (("val", "single"), ("sz", "12"), ("color", template["color"]), ("space", "6")):
                bottom.set(qn(f"w:{key}"), value)
            border.append(bottom)
            doc.styles[f"Heading {level}"].element.get_or_add_pPr().append(border)
    elif identifier == "simple":
        for name in ("Normal", "Body Text", "First Paragraph", "Compact"):
            set_font(doc.styles[name], template["body_font"], template["size"])


def field(paragraph, instruction):
    node = OxmlElement("w:fldSimple")
    node.set(qn("w:instr"), instruction)
    paragraph._p.append(node)


def chinese_line_breaks(properties):
    for name, value in (("kinsoku", "1"), ("overflowPunct", "1"), ("snapToGrid", "0")):
        node = properties.find(qn(f"w:{name}"))
        if node is None:
            node = OxmlElement(f"w:{name}")
            properties.append(node)
        node.set(qn("w:val"), value)


def layout_document(doc, template, metadata, depth):
    identifier = template["id"]
    title = metadata.get("title", "")
    # Insert the front matter ahead of the existing body/TOC in stable order.
    anchor = doc.element.body[0]

    def front(value="", style=None, size=None, face=None, bold=False, color="000000"):
        p = doc.add_paragraph(style=style)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        run = p.add_run(value)
        if size:
            set_font(run, face or template["heading_font"], size, bold, color)
        anchor.addprevious(p._p)
        return p

    if identifier == "official":
        if metadata.get("issuing_authority"):
            front(metadata["issuing_authority"], size=30, face=template["title_font"], color="CC0000")
        if metadata.get("document_number"):
            p = front(metadata["document_number"], size=16, face=template["body_font"])
            border = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            for key, value in (("val", "single"), ("sz", "12"), ("color", "CC0000")):
                bottom.set(qn(f"w:{key}"), value)
            border.append(bottom)
            p._p.get_or_add_pPr().append(border)
        if title:
            p = front(title, "Title")
            set_font(p.runs[0], template["title_font"], 22, template["title_font"] == "宋体")
            p.paragraph_format.line_spacing = Pt(32)
            p.paragraph_format.space_after = Pt(20)
        doc.settings.odd_and_even_pages_header_footer = True
        if "Footer" not in doc.styles:
            doc.styles.add_style("Footer", WD_STYLE_TYPE.PARAGRAPH)
        for section in doc.sections:
            section.footer_distance = Pt(28)
            for footer, align in ((section.footer, WD_ALIGN_PARAGRAPH.RIGHT),
                                  (section.even_page_footer, WD_ALIGN_PARAGRAPH.LEFT)):
                p = footer.paragraphs[0]
                p.style = doc.styles["Footer"]
                p.alignment = align
                p.paragraph_format.first_line_indent = Pt(0)
                set_font(p.style, "宋体", 14)
                set_font(p.add_run("— "), "宋体", 14)
                field(p, "PAGE")
                set_font(p.add_run(" —"), "宋体", 14)
        for key in ("signature", "date"):
            if metadata.get(key):
                p = doc.add_paragraph(metadata[key])
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
    elif identifier == "academic":
        if title:
            front(title, "Title")
        if metadata.get("author"):
            front(metadata["author"], size=12, face="宋体")
        if metadata.get("affiliation"):
            front(metadata["affiliation"], size=10.5, face="楷体")
        for key, label in (("abstract", "摘要："), ("keywords", "关键词：")):
            if metadata.get(key):
                p = front(label + metadata[key], size=10.5, face="楷体")
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        references = False
        for p in doc.paragraphs:
            if p.style.name.startswith("Heading"):
                references = p.text.strip() in ("参考文献", "References")
            elif references and p.text:
                p.paragraph_format.left_indent = Pt(21)
                p.paragraph_format.first_line_indent = Pt(-21)
                p.paragraph_format.line_spacing = 1.0
    elif identifier == "report":
        # A cover is useful only when a document title is supplied.
        if title:
            p = front("工作报告", size=16, color=template["color"])
            p.paragraph_format.space_before = Pt(100)
            p = front(title, size=30, bold=True, color=template["color"])
            p.paragraph_format.space_after = Pt(90)
            front(metadata.get("organization", ""), size=16)
            front(metadata.get("date", ""), size=12)
            front().add_run().add_break(WD_BREAK.PAGE)
        if depth:
            # Pandoc's TOC is a content control. Keep it on a separate page.
            for sdt in doc.element.body.findall(qn("w:sdt")):
                if sdt.xpath(".//*[local-name()='instrText' and contains(text(), 'TOC')]"):
                    p = doc.add_paragraph()
                    p.add_run().add_break(WD_BREAK.PAGE)
                    sdt.addnext(p._p)
                    break
        if title:
            for section in doc.sections:
                section.different_first_page_header_footer = True
                p = section.header.paragraphs[0]
                p.text = title
                set_font(p.runs[0], template["body_font"], 9, color=template["color"])
    elif title:
        front(title, "Title")
    # Cover metadata, TOC entries and table cells also need the same rules.
    for paragraph in doc.element.body.xpath(".//w:p"):
        chinese_line_breaks(paragraph.get_or_add_pPr())
