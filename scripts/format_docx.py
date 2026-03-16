#!/usr/bin/env python3
"""Format DOCX files to the recommended government layout.

Supports:
- Single file or batch folder
- Optional template for page setup
- Heading level detection and font assignment
- Fixed line spacing and character spacing
- First line indent
- Separate fonts for Chinese and numbers
- Page numbers (basic implementation)
"""
import argparse
import os
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_LINE_SPACING, WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# --- Spec constants ---
FONT_TITLE = "方正小标宋简体"
FONT_BODY = "方正仿宋简体"
FONT_BODY_EN = "Times New Roman"  # For numbers/English
FONT_H1 = "方正黑体简体"
FONT_H2 = "方正楷体简体"

SIZE_TITLE = Pt(22)  # 2号
SIZE_BODY = Pt(16)   # 3号

LINE_TITLE = Pt(36)
LINE_BODY = Pt(29.5)

CHAR_SPACING_PT = 0.5  # expanded
CHAR_SPACING_VAL = str(int(CHAR_SPACING_PT * 20))  # OOXML in twips (1/20 pt)

FIRST_LINE_INDENT = Cm(1.0)  # 2 characters

MARGINS = {
    "top": Cm(3.5),
    "bottom": Cm(3.3),
    "left": Cm(2.7),
    "right": Cm(2.7),
    "header": Cm(1.5),
    "footer": Cm(2.5),
}

RE_H1_CN = re.compile(r"^[一二三四五六七八九十]+、")
RE_H2_CN = re.compile(r"^（[一二三四五六七八九十]+）")
RE_H1_NUM = re.compile(r"^\d+\.")
RE_H2_NUM = re.compile(r"^\d+\.\d+")
RE_DIGIT = re.compile(r'\d+')


def iter_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
                for nested in cell.tables:
                    for p in iter_table_paragraphs(nested):
                        yield p


def iter_table_paragraphs(table):
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                yield p
            for nested in cell.tables:
                for p in iter_table_paragraphs(nested):
                    yield p


def set_char_spacing(run):
    rPr = run._element.get_or_add_rPr()
    spacing = rPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        rPr.append(spacing)
    spacing.set(qn("w:val"), CHAR_SPACING_VAL)


def set_font(run, name, size, set_spacing=True):
    run.font.name = name
    run.font.size = size
    # set East Asia font explicitly
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    if set_spacing:
        set_char_spacing(run)


def set_font_for_text(run, text, size):
    """Set font based on text content: Chinese vs Numbers/English"""
    if RE_DIGIT.search(text):
        # Numbers/English: Times New Roman
        run.font.name = FONT_BODY_EN
        run.font.size = size
    else:
        # Chinese: 方正仿宋简体
        run.font.name = FONT_BODY
        run.font.size = size
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn('w:eastAsia'), FONT_BODY)
        set_char_spacing(run)


def detect_role(p, index):
    text = (p.text or "").strip()
    if not text:
        return None
    style = (p.style.name if p.style else "").lower()

    # Explicit styles
    if "title" in style:
        return "title"
    if "heading 1" in style:
        return "h1"
    if "heading 2" in style:
        return "h2"

    # Numbering patterns
    if RE_H1_CN.match(text) or RE_H1_NUM.match(text):
        return "h1"
    if RE_H2_CN.match(text) or RE_H2_NUM.match(text):
        return "h2"

    # Visual heuristics for title
    if index == 0 and (p.alignment == WD_ALIGN_PARAGRAPH.CENTER or len(text) < 20):
        return "title"

    return "body"


def apply_paragraph_format(p, role):
    if role is None:
        return
    pf = p.paragraph_format
    if role == "title":
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = LINE_TITLE
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            set_font(run, FONT_TITLE, SIZE_TITLE)
    elif role == "h1":
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = LINE_BODY
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for run in p.runs:
            set_font(run, FONT_H1, SIZE_BODY)
    elif role == "h2":
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = LINE_BODY
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for run in p.runs:
            set_font(run, FONT_H2, SIZE_BODY)
    else:  # body
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = LINE_BODY
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # First line indent: 2 characters
        pf.first_line_indent = FIRST_LINE_INDENT
        # Split text and apply different fonts for numbers vs Chinese
        text = (p.text or "").strip()
        if text:
            # Clear existing runs and recreate with proper fonts
            for run in p.runs:
                run.clear()
            parts = RE_DIGIT.split(text)
            for part in parts:
                if not part:
                    continue
                run = p.add_run(part)
                set_font_for_text(run, part, SIZE_BODY)


def apply_page_setup(doc, template_doc=None):
    if template_doc is not None:
        tsec = template_doc.sections[0]
        sec = doc.sections[0]
        sec.top_margin = tsec.top_margin
        sec.bottom_margin = tsec.bottom_margin
        sec.left_margin = tsec.left_margin
        sec.right_margin = tsec.right_margin
        sec.header_distance = tsec.header_distance
        sec.footer_distance = tsec.footer_distance
        return
    sec = doc.sections[0]
    sec.top_margin = MARGINS["top"]
    sec.bottom_margin = MARGINS["bottom"]
    sec.left_margin = MARGINS["left"]
    sec.right_margin = MARGINS["right"]
    sec.header_distance = MARGINS["header"]
    sec.footer_distance = MARGINS["footer"]


def add_page_numbers(doc):
    """Add page numbers to footer: — 1 —, right aligned, 11pt Times New Roman
    
    Note: This creates a placeholder. Actual page numbers need Word to calculate.
    For dynamic page numbers, user should insert via Word.
    """
    for section in doc.sections:
        footer = section.footer
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.clear()
        
        # Create placeholder showing the format
        run = p.add_run("— 1 —")
        run.font.name = FONT_BODY_EN
        run.font.size = Pt(11)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def process_docx(input_path, output_path, template_path=None, add_page_numbers_flag=False):
    doc = Document(input_path)
    template_doc = Document(template_path) if template_path else None
    apply_page_setup(doc, template_doc)

    for idx, p in enumerate(iter_paragraphs(doc)):
        role = detect_role(p, idx)
        apply_paragraph_format(p, role)

    if add_page_numbers_flag:
        add_page_numbers(doc)

    doc.save(output_path)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=False)
    parser.add_argument("--output", required=False)
    parser.add_argument("--template", required=False)
    parser.add_argument("--batch", required=False, help="Folder of .docx files to process")
    parser.add_argument("--page-numbers", action="store_true", help="Add page numbers if >2 pages")
    args = parser.parse_args()

    if args.batch:
        src = Path(args.batch)
        if not src.exists():
            raise SystemExit("Batch folder not found")
        for file in src.glob("*.docx"):
            out = file.with_stem(file.stem + "_格式化")
            process_docx(str(file), str(out), args.template, args.page_numbers)
        return

    if not args.input or not args.output:
        raise SystemExit("--input and --output are required for single file")

    process_docx(args.input, args.output, args.template, args.page_numbers)


if __name__ == "__main__":
    main()
