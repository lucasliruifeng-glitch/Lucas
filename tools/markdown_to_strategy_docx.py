from __future__ import annotations

import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENTATION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
INK = RGBColor(20, 32, 45)
MUTED = RGBColor(90, 100, 112)
TABLE_HEADER = "F2F4F7"
TABLE_BORDER = "D9DEE7"
CALLOUT_FILL = "F5F8FB"
WARNING_FILL = "FFF7E6"


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_borders(table, color=TABLE_BORDER, size="4") -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_table_width(table, width_dxa: int) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.first_child_found_in("w:tblW")
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(width_dxa))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_layout = tbl_pr.first_child_found_in("w:tblLayout")
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")


def set_cell_width(cell, width_dxa: int) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.first_child_found_in("w:tcW")
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width_dxa))
    tc_w.set(qn("w:type"), "dxa")


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_keep_with_next(paragraph, value=True) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    keep = p_pr.find(qn("w:keepNext"))
    if keep is None:
        keep = OxmlElement("w:keepNext")
        p_pr.append(keep)
    keep.set(qn("w:val"), "1" if value else "0")


def set_run_font(run, size=None, bold=False, italic=False, color=None, font="Microsoft YaHei") -> None:
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    if size is not None:
        run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def add_inline_runs(paragraph, text: str, base_size=11, color=INK, bold_default=False) -> None:
    text = text.replace("<br>", "\n")
    parts = re.split(r"(\*\*.*?\*\*|`.*?`)", text)
    for part in parts:
        if not part:
            continue
        bold = bold_default
        font_color = color
        if part.startswith("**") and part.endswith("**"):
            part = part[2:-2]
            bold = True
        elif part.startswith("`") and part.endswith("`"):
            part = part[1:-1]
            font_color = RGBColor(120, 75, 40)
        fragments = part.split("\n")
        for idx, fragment in enumerate(fragments):
            if idx:
                paragraph.add_run().add_break()
            if fragment:
                run = paragraph.add_run(fragment)
                set_run_font(run, size=base_size, bold=bold, color=font_color)


def clean_heading(text: str) -> str:
    return re.sub(r"^\s*#+\s*", "", text).strip()


def clean_list_text(text: str) -> str:
    text = re.sub(r"^\s*[-*]\s+", "", text)
    text = re.sub(r"^\s*\d+[.)]\s+", "", text)
    text = re.sub(r"^\[\s?\]\s*", "☐ ", text)
    text = re.sub(r"^\[x\]\s*", "☑ ", text, flags=re.I)
    return text.strip()


def is_table_separator(line: str) -> bool:
    stripped = line.strip()
    if not stripped.startswith("|"):
        return False
    body = stripped.strip("|").strip()
    return bool(body) and all(set(part.strip()) <= set("-: ") and "-" in part for part in body.split("|"))


def parse_table(lines: list[str], start: int) -> tuple[list[list[str]], int]:
    rows: list[list[str]] = []
    idx = start
    while idx < len(lines) and lines[idx].strip().startswith("|"):
        if not is_table_separator(lines[idx]):
            rows.append([cell.strip() for cell in lines[idx].strip().strip("|").split("|")])
        idx += 1
    return rows, idx


def table_col_widths(rows: list[list[str]], total_width_dxa: int) -> list[int]:
    cols = max(len(row) for row in rows)
    weights = [1.0] * cols
    for c in range(cols):
        sample = [row[c] if c < len(row) else "" for row in rows]
        max_len = max(len(re.sub(r"[*`]", "", x)) for x in sample)
        avg_len = sum(len(re.sub(r"[*`]", "", x)) for x in sample) / max(1, len(sample))
        if max_len <= 5:
            weights[c] = 0.75
        elif avg_len > 28 or max_len > 55:
            weights[c] = 1.65
        elif avg_len > 16:
            weights[c] = 1.25
    total_weight = sum(weights)
    widths = [max(720, int(total_width_dxa * w / total_weight)) for w in weights]
    diff = total_width_dxa - sum(widths)
    widths[-1] += diff
    return widths


def apply_paragraph_style(paragraph, before=0, after=6, line=1.10, keep_next=False) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line
    if keep_next:
        set_keep_with_next(paragraph)


def configure_document(document: Document) -> None:
    section = document.sections[0]
    section.orientation = WD_ORIENTATION.LANDSCAPE
    section.page_width = Inches(11)
    section.page_height = Inches(8.5)
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.72)
    section.right_margin = Inches(0.72)
    section.header_distance = Inches(0.35)
    section.footer_distance = Inches(0.35)

    styles = document.styles
    normal = styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = INK
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    title = styles["Title"]
    title.font.name = "Microsoft YaHei"
    title._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    title.font.size = Pt(24)
    title.font.bold = True
    title.font.color.rgb = RGBColor(11, 37, 69)
    title.paragraph_format.space_after = Pt(8)

    for name, size, color, before, after in (
        ("Heading 1", 16, BLUE, 16, 8),
        ("Heading 2", 13, BLUE, 12, 6),
        ("Heading 3", 12, DARK_BLUE, 8, 4),
    ):
        style = styles[name]
        style.font.name = "Microsoft YaHei"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = color
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True


def add_metadata_block(document: Document, lines: list[str]) -> None:
    table = document.add_table(rows=len(lines), cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_width(table, 13500)
    set_table_borders(table, color="DDE6F0", size="4")
    for row, line in zip(table.rows, lines):
        cell = row.cells[0]
        set_cell_shading(cell, CALLOUT_FILL)
        set_cell_margins(cell, top=70, bottom=70, start=140, end=140)
        p = cell.paragraphs[0]
        apply_paragraph_style(p, after=0, line=1.10)
        add_inline_runs(p, line, base_size=9.5, color=MUTED)


def add_callout(document: Document, lines: list[str], warning=False) -> None:
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_width(table, 13500)
    set_table_borders(table, color="E1E7EF", size="4")
    cell = table.rows[0].cells[0]
    set_cell_shading(cell, WARNING_FILL if warning else CALLOUT_FILL)
    set_cell_margins(cell, top=110, bottom=110, start=150, end=150)
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        apply_paragraph_style(p, after=2, line=1.12)
        add_inline_runs(p, line, base_size=10, color=INK)


def add_markdown_table(document: Document, rows: list[list[str]]) -> None:
    if not rows:
        return
    cols = max(len(row) for row in rows)
    table = document.add_table(rows=len(rows), cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    total_width = 13500
    set_table_width(table, total_width)
    set_table_borders(table)
    widths = table_col_widths(rows, total_width)
    for r_idx, row in enumerate(rows):
        for c_idx in range(cols):
            cell = table.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_width(cell, widths[c_idx])
            set_cell_margins(cell)
            if r_idx == 0:
                set_cell_shading(cell, TABLE_HEADER)
            text = row[c_idx] if c_idx < len(row) else ""
            p = cell.paragraphs[0]
            apply_paragraph_style(p, after=0, line=1.08)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(text) <= 14 and c_idx != 1 else WD_ALIGN_PARAGRAPH.LEFT
            add_inline_runs(p, text, base_size=8.4 if cols >= 6 else 9.2, color=INK, bold_default=(r_idx == 0))
    set_repeat_table_header(table.rows[0])
    document.add_paragraph()


def add_footer(document: Document) -> None:
    section = document.sections[0]
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run("纽贝维产品分析规划报告  |  ")
    set_run_font(run, size=8.5, color=MUTED)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run = p.add_run()
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)
    set_run_font(run, size=8.5, color=MUTED)


def build_docx(md_path: Path, output_path: Path) -> None:
    text = md_path.read_text(encoding="utf-8")
    lines = text.splitlines()

    document = Document()
    configure_document(document)
    add_footer(document)

    i = 0
    metadata_lines: list[str] = []
    while i < len(lines):
        raw = lines[i]
        line = raw.rstrip()
        stripped = line.strip()

        if not stripped:
            i += 1
            continue
        if stripped == "---":
            i += 1
            continue

        if stripped.startswith("# "):
            title_text = clean_heading(stripped)
            p = document.add_paragraph(style="Title")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            add_inline_runs(p, title_text, base_size=24, color=RGBColor(11, 37, 69), bold_default=True)
            i += 1
            while i < len(lines) and lines[i].strip().startswith(">"):
                metadata_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            if metadata_lines:
                add_metadata_block(document, metadata_lines)
            continue

        if stripped.startswith("|"):
            rows, i = parse_table(lines, i)
            add_markdown_table(document, rows)
            continue

        if stripped.startswith(">"):
            quote_lines = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                quote_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            add_callout(document, quote_lines, warning=any("风险" in x or "⚠" in x for x in quote_lines))
            continue

        if stripped.startswith("#### "):
            p = document.add_paragraph(style="Heading 3")
            add_inline_runs(p, clean_heading(stripped), base_size=11.5, color=DARK_BLUE, bold_default=True)
            i += 1
            continue
        if stripped.startswith("### "):
            p = document.add_paragraph(style="Heading 2")
            add_inline_runs(p, clean_heading(stripped), base_size=13, color=BLUE, bold_default=True)
            i += 1
            continue
        if stripped.startswith("## "):
            p = document.add_paragraph(style="Heading 1")
            add_inline_runs(p, clean_heading(stripped), base_size=16, color=BLUE, bold_default=True)
            i += 1
            continue

        if re.match(r"^\s*[-*]\s+", line):
            p = document.add_paragraph(style="List Bullet")
            apply_paragraph_style(p, after=4, line=1.12)
            add_inline_runs(p, clean_list_text(stripped), base_size=10, color=INK)
            i += 1
            continue

        if re.match(r"^\s*\d+[.)]\s+", line):
            p = document.add_paragraph(style="List Number")
            apply_paragraph_style(p, after=4, line=1.12)
            add_inline_runs(p, clean_list_text(stripped), base_size=10, color=INK)
            i += 1
            continue

        paragraph_lines = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if (
                not nxt
                or nxt.startswith("#")
                or nxt.startswith("|")
                or nxt.startswith(">")
                or nxt == "---"
                or re.match(r"^\s*[-*]\s+", lines[i])
                or re.match(r"^\s*\d+[.)]\s+", lines[i])
            ):
                break
            paragraph_lines.append(nxt)
            i += 1
        paragraph_text = " ".join(paragraph_lines)
        p = document.add_paragraph()
        apply_paragraph_style(p, after=6, line=1.12)
        add_inline_runs(p, paragraph_text, base_size=10.5, color=INK)

    document.save(output_path)


def main() -> None:
    if len(sys.argv) != 3:
        raise SystemExit("usage: markdown_to_strategy_docx.py input.md output.docx")
    build_docx(Path(sys.argv[1]), Path(sys.argv[2]))


if __name__ == "__main__":
    main()
