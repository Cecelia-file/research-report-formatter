import os
import re
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt


FONT_NAME = "微软雅黑"

# Word Chinese font sizes:
# 一号 26pt, 二号 22pt, 三号 16pt, 四号 14pt.
TITLE_SIZE = 26
BODY_SIZE = 14
HEADING_SIZE_BY_LEVEL = {
    1: 26,
    2: 22,
    3: 16,
    4: 14,
    5: 14,
    6: 14,
}


def set_run_font(run, size=BODY_SIZE, bold=False):
    """Set Western and East Asian font consistently."""
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold

    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    r_fonts.set(qn("w:eastAsia"), FONT_NAME)
    r_fonts.set(qn("w:ascii"), FONT_NAME)
    r_fonts.set(qn("w:hAnsi"), FONT_NAME)


def set_style_font(style, size=BODY_SIZE, bold=False):
    font = style.font
    font.name = FONT_NAME
    font.size = Pt(size)
    font.bold = bold

    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    r_fonts.set(qn("w:eastAsia"), FONT_NAME)
    r_fonts.set(qn("w:ascii"), FONT_NAME)
    r_fonts.set(qn("w:hAnsi"), FONT_NAME)


def iter_paragraphs_in_container(container):
    for paragraph in container.paragraphs:
        yield paragraph

    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs_in_container(cell)


def iter_all_paragraphs(doc):
    yield from iter_paragraphs_in_container(doc)

    for section in doc.sections:
        yield from iter_paragraphs_in_container(section.header)
        yield from iter_paragraphs_in_container(section.footer)


def paragraph_has_image(paragraph):
    xml = paragraph._element.xml
    return "w:drawing" in xml or "w:pict" in xml


def normalize_paragraph_spacing(paragraph):
    paragraph.paragraph_format.first_line_indent = None
    paragraph.paragraph_format.left_indent = None
    paragraph.paragraph_format.right_indent = None


def get_style_heading_level(paragraph):
    style_name = paragraph.style.name.lower() if paragraph.style else ""

    if style_name.startswith("heading"):
        numbers = re.findall(r"\d+", style_name)
        return int(numbers[0]) if numbers else 1

    if "标题" in style_name:
        numbers = re.findall(r"\d+", style_name)
        return int(numbers[0]) if numbers else 1

    return 0


def get_text_heading_level(text):
    """Infer heading levels when the source document did not use Word heading styles."""
    stripped = text.strip()
    if not stripped:
        return 0

    if len(stripped) > 80:
        return 0

    if re.match(r"^第[一二三四五六七八九十百千万0-9]+[章节部分篇]\s*", stripped):
        return 2

    if re.match(r"^\d+\.\d+\.\d+\.\d+\s*\S+", stripped):
        return 4

    if re.match(r"^\d+\.\d+\.\d+\s*\S+", stripped):
        return 3

    if re.match(r"^\d+\.\d+\s*\S+", stripped):
        return 2

    if re.match(r"^\d+[、.．]\s*\S+", stripped):
        return 2

    if re.match(r"^[一二三四五六七八九十]+[、.．]\s*\S+", stripped):
        return 2

    return 0


def looks_like_numbered_heading(text):
    stripped = text.strip()
    return bool(
        re.match(r"^\d+([.．]\d+)*[.．、]?\s*\S+", stripped)
        or re.match(r"^[一二三四五六七八九十]+[、.．]\s*\S+", stripped)
        or re.match(r"^第[一二三四五六七八九十百千万0-9]+[章节部分篇]\s*", stripped)
    )


def get_heading_level(paragraph, is_document_title=False):
    if is_document_title and not looks_like_numbered_heading(paragraph.text):
        return 1

    style_level = get_style_heading_level(paragraph)
    if style_level:
        # The first real document title is handled separately as level 1.
        # Existing Heading 1 paragraphs after that become second-level report headings.
        return min(style_level + 1, 6)

    return get_text_heading_level(paragraph.text)


def remove_all_runs(paragraph):
    for run in list(paragraph.runs):
        run._element.getparent().remove(run._element)


def bold_before_first_colon(paragraph):
    """Bold the logical label before the first colon in body text."""
    text = paragraph.text.strip()
    if not text or paragraph_has_image(paragraph):
        return

    positions = [pos for pos in (text.find("："), text.find(":")) if pos >= 0]
    if not positions:
        return

    colon_index = min(positions)
    if colon_index <= 0:
        return

    prefix = text[:colon_index]

    # Avoid bolding most of a long paragraph just because it contains a colon.
    if len(prefix) > 40:
        return

    remove_all_runs(paragraph)

    prefix_run = paragraph.add_run(prefix)
    set_run_font(prefix_run, size=BODY_SIZE, bold=True)

    suffix_run = paragraph.add_run(text[colon_index:])
    set_run_font(suffix_run, size=BODY_SIZE, bold=False)


def format_heading(paragraph, level):
    normalize_paragraph_spacing(paragraph)
    paragraph.paragraph_format.space_before = Pt(14)
    paragraph.paragraph_format.space_after = Pt(14)

    if level == 1:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        size = TITLE_SIZE
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        size = HEADING_SIZE_BY_LEVEL.get(level, BODY_SIZE)

    for run in paragraph.runs:
        set_run_font(run, size=size, bold=True)


def format_body(paragraph):
    normalize_paragraph_spacing(paragraph)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)

    for run in paragraph.runs:
        set_run_font(run, size=BODY_SIZE, bold=False)

    bold_before_first_colon(paragraph)


def format_document(input_path, output_path):
    doc = Document(input_path)

    set_style_font(doc.styles["Normal"], size=BODY_SIZE, bold=False)
    for style_name in ("Title", "Heading 1", "Heading 2", "Heading 3", "Heading 4"):
        if style_name in doc.styles:
            set_style_font(doc.styles[style_name], size=BODY_SIZE, bold=True)

    first_body_text_seen = False

    for paragraph in iter_all_paragraphs(doc):
        if paragraph_has_image(paragraph):
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

        text = paragraph.text.strip()
        if not text:
            continue

        is_document_title = False
        if not first_body_text_seen:
            is_document_title = True
            first_body_text_seen = True

        heading_level = get_heading_level(paragraph, is_document_title=is_document_title)
        if heading_level:
            format_heading(paragraph, heading_level)
        else:
            format_body(paragraph)

    doc.save(output_path)


def main():
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    input_path = os.path.join(desktop, "gtm初稿.docx")
    output_path = os.path.join(desktop, "格式化_gtm初稿.docx")

    if not os.path.exists(input_path):
        raise FileNotFoundError(f"未找到原文件：{input_path}")

    format_document(input_path, output_path)
    print(f"排版完成：{output_path}")
    print("原文件未做任何修改。")


if __name__ == "__main__":
    main()
