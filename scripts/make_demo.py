"""Create a deliberately messy, fully synthetic DOCX for demos and QA."""

from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt


def build(path: Path) -> None:
    document = Document()
    normal = document.styles["Normal"]
    normal.font.name = "Microsoft JhengHei"
    normal.font.size = Pt(11)

    title = document.add_paragraph()
    title.alignment = 1
    title.add_run("合成論文排版測試").bold = True
    document.add_paragraph("本文件只含程式生成的假資料").alignment = 1
    document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    document.add_paragraph("摘要")
    document.add_paragraph(
        "　　這是一段使用兩個全形空白假裝首行縮排的合成摘要文字，"
        "目的是測試 DocxFix 是否只調整版面、不改寫內容。"
    )
    document.add_paragraph("    一、          研究背景")
    document.add_paragraph("（一）      問題意識")
    document.add_paragraph("1、 使用空白鍵排版")
    document.add_paragraph("（1） 換電腦後容易跑掉")
    document.add_paragraph("甲、 合成補充說明")
    for number in range(1, 9):
        document.add_paragraph(
            f"　　這是第 {number} 段完全合成的正文，用來讓內容自然延伸到下一頁。"
        )

    document.add_paragraph("二、 表格跨頁測試")
    table = document.add_table(rows=1, cols=3)
    headers = ("編號", "測試項目", "完全合成的說明")
    for cell, text in zip(table.rows[0].cells, headers, strict=True):
        cell.text = text
    for number in range(1, 46):
        cells = table.add_row().cells
        cells[0].text = str(number)
        cells[1].text = "跨頁表格"
        cells[2].text = f"第 {number} 列假資料，沒有任何真實個人或機關資訊。"

    for row in table.rows:
        row.height = Inches(0.22)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = True

    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(path)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    build(args.output)


if __name__ == "__main__":
    main()
