#!/usr/bin/env python3
"""Convert a Markdown report to a DOCX using the user's default report style."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from urllib.parse import unquote

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


TITLE_PT = 18
HEADING1_PT = 16
HEADING2_PT = 14
BODY_PT = 12
SMALL_PT = 10.5
CHINESE_FONT = "SimSun"
LATIN_FONT = "Times New Roman"
CODE_FONT = "Consolas"

CJK_RE = re.compile(
    r"[\u2e80-\u2eff\u3000-\u303f\u3400-\u4dbf\u4e00-\u9fff"
    r"\uf900-\ufaff\uff00-\uffef]+"
)
INLINE_RE = re.compile(
    r"(!?\[[^\]]*\]\([^)]+\)|\*\*[^*]+\*\*|__[^_]+__|`[^`]+`|"
    r"(?<!\*)\*[^*\n]+\*(?!\*)|(?<!_)_[^_\n]+_(?!_))"
)


def set_run_fonts(run, size=BODY_PT, bold=None, italic=None, code=False):
    font = CODE_FONT if code else LATIN_FONT
    run.font.name = font
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic

    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), font)
    r_fonts.set(qn("w:hAnsi"), font)
    r_fonts.set(qn("w:eastAsia"), CODE_FONT if code else CHINESE_FONT)
    r_fonts.set(qn("w:cs"), font)


def add_mixed_text(paragraph, text, size=BODY_PT, bold=False, italic=False, code=False):
    if not text:
        return
    cursor = 0
    for match in CJK_RE.finditer(text):
        if match.start() > cursor:
            run = paragraph.add_run(text[cursor : match.start()])
            set_run_fonts(run, size, bold, italic, code)
        run = paragraph.add_run(match.group(0))
        set_run_fonts(run, size, bold, italic, code)
        cursor = match.end()
    if cursor < len(text):
        run = paragraph.add_run(text[cursor:])
        set_run_fonts(run, size, bold, italic, code)


def add_hyperlink(paragraph, text, url, size=BODY_PT):
    part = paragraph.part
    relation_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relation_id)
    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    size_element = OxmlElement("w:sz")
    size_element.set(qn("w:val"), str(int(size * 2)))
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), LATIN_FONT)
    fonts.set(qn("w:hAnsi"), LATIN_FONT)
    fonts.set(qn("w:eastAsia"), CHINESE_FONT)
    r_pr.extend([fonts, color, underline, size_element])
    run.append(r_pr)
    text_element = OxmlElement("w:t")
    text_element.text = text
    run.append(text_element)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_inline(paragraph, text, size=BODY_PT):
    cursor = 0
    for match in INLINE_RE.finditer(text):
        if match.start() > cursor:
            add_mixed_text(paragraph, text[cursor : match.start()], size)
        token = match.group(0)
        image_match = re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", token)
        link_match = re.fullmatch(r"\[([^\]]*)\]\(([^)]+)\)", token)
        if image_match:
            add_mixed_text(paragraph, image_match.group(1) or image_match.group(2), size)
        elif link_match:
            add_hyperlink(paragraph, link_match.group(1), link_match.group(2), size)
        elif token.startswith(("**", "__")):
            add_mixed_text(paragraph, token[2:-2], size, bold=True)
        elif token.startswith("`"):
            add_mixed_text(paragraph, token[1:-1], size, code=True)
        else:
            add_mixed_text(paragraph, token[1:-1], size, italic=True)
        cursor = match.end()
    if cursor < len(text):
        add_mixed_text(paragraph, text[cursor:], size)


def set_paragraph_body(paragraph, indent=True, line_spacing=1.5):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    fmt.line_spacing = line_spacing
    fmt.first_line_indent = Pt(24) if indent else Pt(0)


def set_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = qn(f"w:{edge}")
        element = borders.find(tag)
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "8")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")


def repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def configure_styles(document):
    styles = document.styles

    normal = styles["Normal"]
    normal.font.name = LATIN_FONT
    normal.font.size = Pt(BODY_PT)
    normal._element.rPr.rFonts.set(qn("w:ascii"), LATIN_FONT)
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), LATIN_FONT)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), CHINESE_FONT)

    for style_name, size in (("Heading 1", HEADING1_PT), ("Heading 2", HEADING2_PT)):
        style = styles[style_name]
        style.font.name = LATIN_FONT
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = None
        style._element.rPr.rFonts.set(qn("w:ascii"), LATIN_FONT)
        style._element.rPr.rFonts.set(qn("w:hAnsi"), LATIN_FONT)
        style._element.rPr.rFonts.set(qn("w:eastAsia"), CHINESE_FONT)
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.keep_together = True
        style.paragraph_format.space_before = Pt(12 if style_name == "Heading 1" else 6)
        style.paragraph_format.space_after = Pt(6)
        style.paragraph_format.line_spacing = 1.5


def add_page_number(document):
    section = document.sections[0]
    paragraph = section.footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    fld_char_begin = OxmlElement("w:fldChar")
    fld_char_begin.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = " PAGE "
    fld_char_end = OxmlElement("w:fldChar")
    fld_char_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_char_begin, instr_text, fld_char_end])
    set_run_fonts(run, SMALL_PT)


def configure_document(document, page_number=True):
    section = document.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)
    configure_styles(document)
    if page_number:
        add_page_number(document)


def add_title(document, title):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(18)
    paragraph.paragraph_format.line_spacing = 1.5
    add_mixed_text(paragraph, title, TITLE_PT, bold=True)


def add_heading(document, text, level):
    level = 1 if level <= 1 else 2
    paragraph = document.add_paragraph(style=f"Heading {level}")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_mixed_text(
        paragraph,
        text.strip(),
        HEADING1_PT if level == 1 else HEADING2_PT,
        bold=True,
    )
    return paragraph


def add_body_paragraph(document, text, reference_mode=False):
    paragraph = document.add_paragraph()
    set_paragraph_body(paragraph, indent=not reference_mode)
    if reference_mode:
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        paragraph.paragraph_format.left_indent = Pt(21)
        paragraph.paragraph_format.first_line_indent = Pt(-21)
        add_inline(paragraph, text, SMALL_PT)
    else:
        add_inline(paragraph, text, BODY_PT)
    return paragraph


def parse_table_row(line):
    stripped = line.strip().strip("|")
    return [cell.strip().replace(r"\|", "|") for cell in stripped.split("|")]


def is_table_separator(line):
    cells = parse_table_row(line)
    return bool(cells) and all(re.fullmatch(r":?-{3,}:?", cell or "") for cell in cells)


def add_table(document, rows):
    width = max(len(row) for row in rows)
    normalized = [row + [""] * (width - len(row)) for row in rows]
    table = document.add_table(rows=len(normalized), cols=width)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    set_table_borders(table)
    repeat_table_header(table.rows[0])

    for row_index, values in enumerate(normalized):
        for column_index, value in enumerate(values):
            cell = table.cell(row_index, column_index)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER
                if row_index == 0 or len(value) <= 18
                else WD_ALIGN_PARAGRAPH.LEFT
            )
            paragraph.paragraph_format.space_before = Pt(2)
            paragraph.paragraph_format.space_after = Pt(2)
            paragraph.paragraph_format.line_spacing = 1.15
            add_inline(paragraph, value, SMALL_PT)

    following = document.add_paragraph()
    following.paragraph_format.space_after = Pt(0)
    return table


def resolve_image_path(source, markdown_path):
    source = unquote(source.strip().strip("<>"))
    if re.match(r"^[a-z]+://", source, re.I):
        return None
    path = Path(source)
    if not path.is_absolute():
        path = markdown_path.parent / path
    return path.resolve()


def add_image(document, source, alt, markdown_path):
    image_path = resolve_image_path(source, markdown_path)
    if image_path is None or not image_path.exists():
        paragraph = document.add_paragraph()
        set_paragraph_body(paragraph, indent=False)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_mixed_text(paragraph, f"[图片未找到：{source}]", SMALL_PT)
        return
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    run.add_picture(str(image_path), width=Cm(15.5))


def add_code_block(document, code):
    paragraph = document.add_paragraph()
    fmt = paragraph.paragraph_format
    fmt.left_indent = Pt(12)
    fmt.right_indent = Pt(12)
    fmt.first_line_indent = Pt(0)
    fmt.space_before = Pt(6)
    fmt.space_after = Pt(6)
    fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    fmt.keep_together = True
    add_mixed_text(paragraph, code.rstrip(), 10, code=True)


def set_paragraph_shading(paragraph, fill):
    p_pr = paragraph._p.get_or_add_pPr()
    shd = p_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        p_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def add_list_item(document, text, ordered=False, reference_mode=False):
    if reference_mode:
        return add_body_paragraph(document, text, reference_mode=True)
    style = "List Number" if ordered else "List Bullet"
    paragraph = document.add_paragraph(style=style)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    add_inline(paragraph, text, BODY_PT)
    return paragraph


def strip_frontmatter(lines):
    if lines and lines[0].strip() == "---":
        for index in range(1, min(len(lines), 100)):
            if lines[index].strip() == "---":
                return lines[index + 1 :]
    return lines


def convert(markdown_path, output_path, title_override=None, page_number=True):
    lines = strip_frontmatter(markdown_path.read_text(encoding="utf-8-sig").splitlines())
    document = Document()
    configure_document(document, page_number)

    title = title_override
    title_line_index = None
    if not title:
        for index, line in enumerate(lines):
            match = re.match(r"^#\s+(.+?)\s*$", line)
            if match:
                title = match.group(1)
                title_line_index = index
                break
    title = title or markdown_path.stem
    add_title(document, title)

    index = 0
    reference_mode = False
    while index < len(lines):
        raw = lines[index]
        stripped = raw.strip()

        if index == title_line_index:
            index += 1
            continue
        if not stripped:
            index += 1
            continue
        if stripped.lower() in ("<!-- pagebreak -->", r"\pagebreak"):
            document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            index += 1
            continue

        fence = re.match(r"^```", stripped)
        if fence:
            code_lines = []
            index += 1
            while index < len(lines) and not re.match(r"^```", lines[index].strip()):
                code_lines.append(lines[index])
                index += 1
            index += 1
            add_code_block(document, "\n".join(code_lines))
            continue

        heading = re.match(r"^(#{1,6})\s+(.+?)\s*$", raw)
        if heading:
            marks, text = heading.groups()
            if len(marks) == 1:
                level = 1
            elif len(marks) == 2:
                level = 1
            else:
                level = 2
            add_heading(document, text, level)
            reference_mode = "参考文献" in text or text.strip().lower() == "references"
            index += 1
            continue

        image = re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", stripped)
        if image:
            add_image(document, image.group(2), image.group(1), markdown_path)
            index += 1
            continue

        if (
            "|" in raw
            and index + 1 < len(lines)
            and "|" in lines[index + 1]
            and is_table_separator(lines[index + 1])
        ):
            rows = [parse_table_row(raw)]
            index += 2
            while index < len(lines) and "|" in lines[index] and lines[index].strip():
                rows.append(parse_table_row(lines[index]))
                index += 1
            add_table(document, rows)
            continue

        unordered = re.match(r"^\s*[-+*]\s+(.+)$", raw)
        ordered = re.match(r"^\s*\d+[.)]\s+(.+)$", raw)
        if unordered or ordered:
            add_list_item(
                document,
                (unordered or ordered).group(1),
                ordered=bool(ordered),
                reference_mode=reference_mode,
            )
            index += 1
            continue

        quote = re.match(r"^\s*>\s?(.*)$", raw)
        if quote:
            paragraph = document.add_paragraph()
            paragraph.paragraph_format.left_indent = Pt(24)
            paragraph.paragraph_format.right_indent = Pt(12)
            paragraph.paragraph_format.first_line_indent = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.5
            set_paragraph_shading(paragraph, "F2F2F2")
            add_inline(paragraph, quote.group(1), BODY_PT)
            index += 1
            continue

        paragraph_lines = [stripped]
        index += 1
        while index < len(lines):
            candidate = lines[index]
            candidate_stripped = candidate.strip()
            if not candidate_stripped:
                break
            if re.match(r"^(#{1,6})\s+", candidate):
                break
            if re.match(r"^```", candidate_stripped):
                break
            if re.match(r"^\s*(?:[-+*]|\d+[.)])\s+", candidate):
                break
            if re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", candidate_stripped):
                break
            if (
                "|" in candidate
                and index + 1 < len(lines)
                and is_table_separator(lines[index + 1])
            ):
                break
            paragraph_lines.append(candidate_stripped)
            index += 1
        text = " ".join(paragraph_lines)
        caption_like = bool(re.match(r"^(图|表)\s*\d", text))
        paragraph = add_body_paragraph(document, text, reference_mode=reference_mode)
        if caption_like:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.first_line_indent = Pt(0)
            for run in paragraph.runs:
                set_run_fonts(run, SMALL_PT)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)
    return document


def audit(document):
    errors = []
    heading3 = [
        paragraph.text
        for paragraph in document.paragraphs
        if paragraph.style and paragraph.style.name.startswith("Heading 3")
    ]
    if heading3:
        errors.append(f"发现三级标题段落: {len(heading3)}")

    for table_index, table in enumerate(document.tables, start=1):
        borders = table._tbl.tblPr.find(qn("w:tblBorders"))
        if borders is None:
            errors.append(f"表格 {table_index} 缺少边框定义")
            continue
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            element = borders.find(qn(f"w:{edge}"))
            if element is None or element.get(qn("w:val")) != "single":
                errors.append(f"表格 {table_index} 的 {edge} 不是实线")

    return errors


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Input Markdown file")
    parser.add_argument("output", type=Path, help="Output DOCX file")
    parser.add_argument("--title", help="Override report title")
    parser.add_argument("--no-page-number", action="store_true")
    return parser.parse_args()


def main():
    args = parse_args()
    if not args.input.exists():
        print(f"Input not found: {args.input}", file=sys.stderr)
        return 2
    document = convert(
        args.input.resolve(),
        args.output.resolve(),
        title_override=args.title,
        page_number=not args.no_page_number,
    )
    errors = audit(document)
    if errors:
        print("Structural audit failed:", file=sys.stderr)
        for error in errors:
            print(f"- {error}", file=sys.stderr)
        return 1
    print(f"Created: {args.output.resolve()}")
    print(f"Paragraphs: {len(document.paragraphs)}")
    print(f"Tables: {len(document.tables)}")
    print("Structural audit: PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
