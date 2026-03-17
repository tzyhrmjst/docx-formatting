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

Heading detection rules:
- Title: First paragraph or explicit "标题" style
- H1 (一级标题): "一、", "二、", ... or "1.", "2.", ...
- H2 (二级标题): "（一）", "（二）", ... or "1.1", "2.1", ...
- Body: All other paragraphs with first-line indent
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
FONT_H1 = "方正黑体简体"  # 一级标题
FONT_H2 = "方正楷体简体"  # 二级标题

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

# Heading detection patterns
# 一级标题: 一、二、三... 或 1.、2.、3.
RE_H1_CN = re.compile(r"^[一二三四五六七八九十]+、")
RE_H1_NUM = re.compile(r"^\d+\.[\s　]")

# 二级标题: （一）（二）（三）... 或 1.1、2.1、3.1
RE_H2_CN = re.compile(r"^（[一二三四五六七八九十]+）")
RE_H2_NUM = re.compile(r"^\d+\.\d+[\s　]")

# 三级序号（正文内）
RE_H3_NUM = re.compile(r"^\d+\.")

# Digits only
RE_DIGIT = re.compile(r'\d+')


def iter_paragraphs(doc):
    """Iterate through all paragraphs in document including tables."""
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
    """Iterate paragraphs in nested tables."""
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                yield p
            for nested in table.tables:
                for p in iter_table_paragraphs(nested):
                    yield p


def set_char_spacing(run):
    """Set character spacing (expanded) for a run."""
    rPr = run._element.get_or_add_rPr()
    spacing = rPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        rPr.append(spacing)
    spacing.set(qn("w:val"), CHAR_SPACING_VAL)


def set_font(run, name, size, set_spacing=True):
    """Set font for a run, including East Asia font."""
    run.font.name = name
    run.font.size = size
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name)
    if set_spacing:
        set_char_spacing(run)


def set_font_for_text(run, text, size):
    """Set font based on text content: Chinese vs Numbers/English
    
    For body text: Chinese uses 方正仿宋, numbers use Times New Roman
    """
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


def detect_role(p, index, prev_role=None):
    """Detect paragraph role: title, h1, h2, or body
    
    Detection order:
    1. Title: First paragraph or explicit style
    2. H1: 一、二、... or 1. 2. ...
    3. H2: （一）（二）... or 1.1 2.1 ...
    4. Body: Everything else
    """
    text = (p.text or "").strip()
    if not text:
        return None
    
    style = (p.style.name if p.style else "").lower()
    
    # Explicit Word styles
    if "title" in style:
        return "title"
    if "heading 1" in style:
        return "h1"
    if "heading 2" in style:
        return "h2"
    
    # Check for heading patterns
    # 一级标题: "一、", "二、", ... or "1.", "2.", "3."
    if RE_H1_CN.match(text) or RE_H1_NUM.match(text):
        return "h1"
    
    # 二级标题: "（一）", "（二）", ... or "1.1", "2.1"
    if RE_H2_CN.match(text) or RE_H2_NUM.match(text):
        return "h2"
    
    # First paragraph is likely title if short
    if index == 0 and len(text) < 30:
        return "title"
    
    return "body"


def apply_paragraph_format(p, role):
    """Apply formatting based on paragraph role."""
    if role is None:
        return
    
    pf = p.paragraph_format
    
    if role == "title":
        # 主标题：2号 方正小标宋简体，居中，行距36磅
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = LINE_TITLE
        pf.first_line_indent = None  # No indent for title
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            set_font(run, FONT_TITLE, SIZE_TITLE)
    
    elif role == "h1":
        # 一级标题：3号 方正黑体简体，左对齐，行距29.5磅
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = LINE_BODY
        pf.first_line_indent = None  # No indent for headings
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for run in p.runs:
            set_font(run, FONT_H1, SIZE_BODY)
    
    elif role == "h2":
        # 二级标题：3号 方正楷体简体，左对齐，行距29.5磅
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = LINE_BODY
        pf.first_line_indent = None  # No indent for headings
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for run in p.runs:
            set_font(run, FONT_H2, SIZE_BODY)
    
    else:  # body
        # 正文：3号 方正仿宋简体，左对齐，行距29.5磅，首行缩进2字符
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = LINE_BODY
        pf.first_line_indent = FIRST_LINE_INDENT  # 2 character indent
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        
        # For body text, split numbers and Chinese to apply different fonts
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
    """Apply page setup (margins, header/footer)."""
    if template_doc is not None:
        # Use template's page settings
        tsec = template_doc.sections[0]
        sec = doc.sections[0]
        sec.top_margin = tsec.top_margin
        sec.bottom_margin = tsec.bottom_margin
        sec.left_margin = tsec.left_margin
        sec.right_margin = tsec.right_margin
        sec.header_distance = tsec.header_distance
        sec.footer_distance = tsec.footer_distance
        return
    
    # Default margins for official documents
    sec = doc.sections[0]
    sec.top_margin = MARGINS["top"]
    sec.bottom_margin = MARGINS["bottom"]
    sec.left_margin = MARGINS["left"]
    sec.right_margin = MARGINS["right"]
    sec.header_distance = MARGINS["header"]
    sec.footer_distance = MARGINS["footer"]


def add_page_numbers(doc):
    """Add page numbers to footer.
    
    Format: — 1 — (right aligned, 11pt Times New Roman)
    Note: This creates a placeholder. Word will calculate actual page numbers.
    """
    for section in doc.sections:
        footer = section.footer
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.clear()
        
        # Placeholder showing the format
        run = p.add_run("— 1 —")
        run.font.name = FONT_BODY_EN
        run.font.size = Pt(11)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def split_mixed_paragraph_text(text):
    """Split a single merged paragraph into title/headings/body chunks.

    Many source DOCX files paste the whole document into a few giant paragraphs.
    This helper splits common government heading markers into separate logical blocks.
    """
    text = (text or "").strip()
    if not text:
        return []

    markers = list(re.finditer(r'(?:[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）)', text))
    if not markers:
        return [("body", text)]

    chunks = []
    # text before first marker is usually title/opening/body
    prefix = text[:markers[0].start()].strip()
    if prefix:
        chunks.append(("title_or_body", prefix))

    for i, m in enumerate(markers):
        start = m.start()
        end = markers[i + 1].start() if i + 1 < len(markers) else len(text)
        seg = text[start:end].strip()
        if seg.startswith("（"):
            chunks.append(("h2_block", seg))
        else:
            chunks.append(("h1_block", seg))
    return chunks


def expand_block(role, text):
    """Split heading block into heading paragraph + body paragraph when needed."""
    text = text.strip()
    if role == "h1_block":
        m = re.match(r'^([一二三四五六七八九十]+、[^。；：\n]{0,40})', text)
        if m:
            heading = m.group(1).strip()
            body = text[len(heading):].strip()
            result = [("h1", heading)]
            if body:
                result.append(("body", body))
            return result
        return [("h1", text)]
    if role == "h2_block":
        m = re.match(r'^(（[一二三四五六七八九十]+）[^。；：\n]{0,40})', text)
        if m:
            heading = m.group(1).strip()
            body = text[len(heading):].strip()
            result = [("h2", heading)]
            if body:
                result.append(("body", body))
            return result
        return [("h2", text)]
    return [("body", text)]


def process_docx(input_path, output_path, template_path=None, add_page_numbers_flag=False):
    """Process a DOCX file with official document formatting."""
    src = Document(input_path)
    template_doc = Document(template_path) if template_path else None
    doc = Document()
    apply_page_setup(doc, template_doc)

    logical_blocks = []
    for idx, p in enumerate(iter_paragraphs(src)):
        text = (p.text or "").strip()
        if not text:
            continue
        pieces = split_mixed_paragraph_text(text)
        for role, piece in pieces:
            if role == "title_or_body":
                if not logical_blocks:
                    logical_blocks.append(("title", piece))
                else:
                    logical_blocks.append(("body", piece))
            else:
                logical_blocks.extend(expand_block(role, piece))

    if not logical_blocks:
        doc.save(output_path)
        print(f"Formatted: {input_path} -> {output_path}")
        return

    for idx, (role, text) in enumerate(logical_blocks):
        p = doc.add_paragraph()
        p.add_run(text)
        apply_paragraph_format(p, role)

    if add_page_numbers_flag:
        add_page_numbers(doc)

    doc.save(output_path)
    print(f"Formatted: {input_path} -> {output_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Format DOCX files to Chinese government official document layout"
    )
    parser.add_argument("--input", help="Input DOCX file")
    parser.add_argument("--output", help="Output DOCX file")
    parser.add_argument("--template", help="Template DOCX for page setup")
    parser.add_argument("--batch", help="Folder of DOCX files to process")
    parser.add_argument(
        "--page-numbers", 
        action="store_true", 
        help="Add page numbers (— 1 — format)"
    )
    args = parser.parse_args()

    if args.batch:
        # Batch processing
        src = Path(args.batch)
        if not src.exists():
            raise SystemExit(f"Batch folder not found: {src}")
        
        for file in src.glob("*.docx"):
            out = file.with_stem(file.stem + "_格式化")
            process_docx(str(file), str(out), args.template, args.page_numbers)
        print(f"Batch complete: {len(list(src.glob('*.docx')))} files processed")
        return

    if not args.input or not args.output:
        parser.print_help()
        raise SystemExit("--input and --output are required for single file")

    process_docx(args.input, args.output, args.template, args.page_numbers)


if __name__ == "__main__":
    main()
