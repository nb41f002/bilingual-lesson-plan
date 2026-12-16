#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
教案 Markdown → Word (.docx) 轉換器
=====================================
用途：把依空白範本欄位寫好的教案 Markdown（含 | 表格）轉成可繳交的 .docx。

用法：
    python md_to_docx.py input.md output.docx

需求：python-docx（>=1.1）。
    沒有安裝時可用：
    uv run --with python-docx python md_to_docx.py input.md output.docx

規則：
- 以管線 | 開頭的行視為表格列；--- 分隔列會略過。
- 表格中欄位數比最寬列少的列，最後一格自動合併到表格右緣。
- 支援 **粗體**、*斜體*、***粗斜體***、# 標題、- 清單、> 引用。
- 預設 A4、中文微軟正黑體、表格網格線。
"""
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT_CJK = "微軟正黑體"
FONT_LATIN = "Calibri"
BASE_SIZE = Pt(10.5)
TABLE_SIZE = Pt(9)


# ---------- inline markdown ----------
TOKEN_RE = re.compile(r"(\*\*\*.+?\*\*\*|\*\*.+?\*\*|\*[^*\n]+?\*)")


def add_runs(paragraph, text, base_bold=False, size=None):
    """把含 markdown 的行內文字寫成 runs，回傳 paragraph。"""
    text = text.replace("\r", "")
    parts = TOKEN_RE.split(text)
    for part in parts:
        if not part:
            continue
        bold = base_bold
        italic = False
        if part.startswith("***") and part.endswith("***") and len(part) > 6:
            part = part[3:-3]
            bold = True
            italic = True
        elif part.startswith("**") and part.endswith("**") and len(part) > 4:
            part = part[2:-2]
            bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            part = part[1:-1]
            italic = True
        # 清掉殘留的星號標記與全形空白
        part = part.replace("\\*", "*")
        if not part:
            continue
        run = paragraph.add_run(part)
        run.bold = bold
        run.italic = italic
        set_run_font(run, size=size)
    return paragraph


def set_run_font(run, size=None):
    run.font.name = FONT_LATIN
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_CJK)
    if size is not None:
        run.font.size = size


def style_paragraph(p, size=None, space_after=2):
    pf = p.paragraph_format
    pf.space_before = Pt(1)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.15
    return p


# ---------- table helpers ----------
def set_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "808080")
        borders.append(el)
    tblPr.append(borders)


def set_cell_width(cell, cm):
    cell.width = Cm(cm)


def shade_cell(cell, fill="D9E2F3"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def split_row(line):
    """| a | b | c | → ['a', 'b', 'c']，保留 | 前後空白"""
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def is_separator_row(cells):
    return all(re.fullmatch(r":?-{2,}:?", c.strip()) for c in cells if c.strip() != "") and any(
        c.strip() for c in cells
    )


def add_table(doc, rows):
    raw = [split_row(r) for r in rows]
    raw = [r for r in raw if not is_separator_row(r)]
    if not raw:
        return
    ncols = max(len(r) for r in raw)
    table = doc.add_table(rows=0, cols=ncols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    set_table_borders(table)

    for ri, cells in enumerate(raw):
        row = table.add_row()
        # 欄位數不足：最後一格合併到右緣
        short = len(cells) < ncols
        for ci in range(ncols):
            text = cells[ci] if ci < len(cells) else ""
            row.cells[ci].text = ""
            p = row.cells[ci].paragraphs[0]
            style_paragraph(p, space_after=0)
            add_runs(p, text, size=TABLE_SIZE)
        if short and ncols > 1:
            merged_ci = max(len(cells) - 1, 0)
            if merged_ci < ncols - 1:
                a = row.cells[merged_ci]
                b = row.cells[ncols - 1]
                a.merge(b)
    # 首列若全為粗體感（標題列）加淺色底
    first = table.rows[0]
    first_text = "".join(c.text for c in first.cells)
    if first_text.strip():
        for c in first.cells:
            shade_cell(c)
    doc.add_paragraph()


# ---------- render ----------
def convert(md_path: Path, docx_path: Path):
    text = md_path.read_text(encoding="utf-8-sig").replace("\r\n", "\n").replace("\r", "\n")
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.6)
    sec.bottom_margin = Cm(1.6)
    sec.left_margin = Cm(1.6)
    sec.right_margin = Cm(1.6)

    style = doc.styles["Normal"]
    style.font.name = FONT_LATIN
    style.font.size = BASE_SIZE
    style.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_CJK)

    lines = text.split("\n")
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # table block
        if stripped.startswith("|"):
            block = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                block.append(lines[i])
                i += 1
            add_table(doc, block)
            continue

        if not stripped:
            i += 1
            continue

        # headings
        m = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if m:
            level = len(m.group(1))
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(re.sub(r"\*+", "", m.group(2)))
            run.bold = True
            run.font.size = Pt(max(16 - level * 1.5, 11))
            set_run_font(run)
            i += 1
            continue

        # bullet
        if re.match(r"^[-*+]\s+", stripped):
            p = doc.add_paragraph(style="List Bullet")
            style_paragraph(p, space_after=1)
            add_runs(p, re.sub(r"^[-*+]\s+", "", stripped))
            i += 1
            continue

        # numbered list
        if re.match(r"^\d+[.)]\s+", stripped):
            p = doc.add_paragraph(style="List Number")
            style_paragraph(p, space_after=1)
            add_runs(p, re.sub(r"^\d+[.)]\s+", "", stripped))
            i += 1
            continue

        # blockquote
        if stripped.startswith(">"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            style_paragraph(p)
            add_runs(p, stripped.lstrip(">").strip())
            i += 1
            continue

        # horizontal rule
        if re.fullmatch(r"-{3,}|\*{3,}|_{3,}", stripped):
            i += 1
            continue

        # plain paragraph
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        style_paragraph(p)
        add_runs(p, stripped)
        i += 1

    doc.save(str(docx_path))
    return docx_path


def main():
    if len(sys.argv) < 3:
        print("用法：python md_to_docx.py input.md output.docx")
        sys.exit(2)
    src = Path(sys.argv[1])
    dst = Path(sys.argv[2])
    convert(src, dst)
    print("已輸出：", dst)


if __name__ == "__main__":
    main()
