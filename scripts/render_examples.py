"""Generate real example files and Word COM -> PDF -> PNG previews (Windows)."""

import json
import shutil
from pathlib import Path

import pymupdf
import win32com.client
from PIL import Image, ImageDraw, ImageFont

from md2docx.core import docx_to_markdown, list_templates, markdown_to_docx


def main():
    root = Path(__file__).resolve().parents[1]
    examples = root / "docs" / "examples"
    # These are example data, drawn locally; Word page previews below are real renders.
    image = Image.new("RGB", (900, 260), "white")
    draw = ImageDraw.Draw(image)
    label_font = ImageFont.truetype("arial.ttf", 26)
    draw.line((65, 20, 65, 220, 850, 220), fill="#667788", width=3)
    points = [(75, 45), (210, 100), (345, 145), (480, 172), (615, 188), (750, 198), (840, 202)]
    draw.line(points, fill="#194E78", width=5)
    for x, y in points:
        draw.ellipse((x-5, y-5, x+5, y+5), fill="#194E78")
    draw.text((90, 0), "Loss (example data)", fill="#194E78", font=label_font)
    draw.text((760, 228), "Epoch", fill="#194E78", font=label_font)
    image.save(examples / "loss.png")
    render_dir = root / "output" / "render"
    render_dir.mkdir(parents=True, exist_ok=True)
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        for template in list_templates():
            identifier = template["id"]
            result = markdown_to_docx(input_path=str(examples / f"{identifier}.md"), template=identifier,
                                      filename=f"{identifier}.docx")
            target = examples / f"{identifier}.docx"
            shutil.copyfile(result["artifacts"]["word"]["path"], target)
            doc = word.Documents.Open(str(target), ReadOnly=False, AddToRecentFiles=False)
            try:
                assert doc.CompatibilityMode == 15, f"{identifier}: legacy Word layout mode"
                doc.Fields.Update()
                for toc in doc.TablesOfContents:
                    toc.Update()
                doc.Repaginate()
                doc.Save()
                pdf = render_dir / f"{identifier}.pdf"
                doc.ExportAsFixedFormat(str(pdf), 17)
            finally:
                doc.Close(False)
            with pymupdf.open(pdf) as rendered:
                pages = []
                assert len(rendered) >= 2, f"{identifier}: example needs at least two pages"
                for index, page in enumerate(rendered):
                    for block in page.get_text("dict")["blocks"]:
                        if block["type"] != 0:
                            continue
                        for line in block["lines"]:
                            text = "".join(span["text"] for span in line["spans"]).strip()
                            assert not text or text[0] not in "，。！？；：、）》】」』〕〉", (
                                f"{identifier} page {index+1}: forbidden line-start punctuation: {text}"
                            )
                    if index >= 2:
                        continue
                    destination = root / "docs" / f"{identifier}-page-{index+1}.png"
                    page.get_pixmap(matrix=pymupdf.Matrix(1.25, 1.25)).save(destination)
                    pages.append(str(destination.relative_to(root)))
                print(json.dumps({"template": identifier, "pages": len(rendered), "screenshots": pages,
                                  "counts": result["counts"]}, ensure_ascii=False))
        reverse = docx_to_markdown(str(examples / "academic.docx"))
        shutil.copyfile(reverse["artifacts"]["bundle"]["path"], examples / "roundtrip.zip")
    finally:
        word.Quit()


if __name__ == "__main__":
    main()
