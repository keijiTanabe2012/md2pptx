from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Literal, Optional, Tuple
import re

BlockType = Literal["paragraph", "list", "image", "code", "quote", "table"]


@dataclass
class Block:
    type: BlockType
    content: object


@dataclass
class Slide:
    title: str
    blocks: List[Block] = field(default_factory=list)


@dataclass
class Section:
    title: str
    slides: List[Slide] = field(default_factory=list)
    toc_enabled: bool = True


@dataclass
class Document:
    sections: List[Section] = field(default_factory=list)


SECTION_RE = re.compile(r"^##\s+(.*)")
SLIDE_RE = re.compile(r"^#\s+(.*)")
TOC_OFF_RE = re.compile(r"<!--\s*toc:off\s*-->")

IMAGE_RE = re.compile(r"^!\[(.*?)\]\((.*?)\)")


def parse_markdown(text: str) -> Document:
    doc = Document()
    current_section = Section(title="", toc_enabled=True)
    doc.sections.append(current_section)

    current_slide: Optional[Slide] = None
    in_code = False
    code_lang = ""
    code_lines: List[str] = []

    list_items: List[Tuple[int, str]] = []

    def flush_list() -> None:
        nonlocal list_items
        if list_items and current_slide:
            current_slide.blocks.append(Block("list", list_items))
        list_items = []

    def flush_code() -> None:
        nonlocal code_lines, code_lang
        if code_lines and current_slide:
            current_slide.blocks.append(
                Block("code", {"lang": code_lang, "code": "\n".join(code_lines)})
            )
        code_lines = []
        code_lang = ""

    def ensure_slide() -> None:
        nonlocal current_slide
        if current_slide is None:
            current_slide = Slide(title="Untitled")
            current_section.slides.append(current_slide)

    lines = text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip("\n")
        stripped = line.strip()

        if stripped.startswith("```"):
            if in_code:
                flush_code()
                in_code = False
            else:
                in_code = True
                code_lang = stripped[3:].strip()
            i += 1
            continue

        if in_code:
            code_lines.append(line)
            i += 1
            continue

        m = SECTION_RE.match(stripped)
        if m:
            flush_list()
            title = m.group(1).strip()
            toc_enabled = not TOC_OFF_RE.search(stripped)
            current_section = Section(title=title, toc_enabled=toc_enabled)
            doc.sections.append(current_section)
            current_slide = None
            i += 1
            continue

        m = SLIDE_RE.match(stripped)
        if m:
            flush_list()
            title = m.group(1).strip()
            current_slide = Slide(title=title)
            current_section.slides.append(current_slide)
            i += 1
            continue

        if stripped == "":
            flush_list()
            i += 1
            continue

        m = IMAGE_RE.match(stripped)
        if m:
            ensure_slide()
            flush_list()
            alt, path = m.group(1), m.group(2)
            current_slide.blocks.append(Block("image", {"alt": alt, "path": path}))
            i += 1
            continue

        if stripped.startswith(">"):
            ensure_slide()
            flush_list()
            current_slide.blocks.append(Block("quote", stripped[1:].strip()))
            i += 1
            continue

        if "|" in stripped and i + 1 < len(lines):
            next_line = lines[i + 1].strip()
            if re.match(r"^\|?\s*[-:]+\s*(\|\s*[-:]+\s*)+\|?$", next_line):
                ensure_slide()
                flush_list()
                header = [c.strip() for c in stripped.strip("|").split("|")]
                rows: List[List[str]] = []
                i += 2
                while i < len(lines):
                    row_line = lines[i].strip()
                    if row_line == "" or "|" not in row_line:
                        break
                    rows.append([c.strip() for c in row_line.strip("|").split("|")])
                    i += 1
                current_slide.blocks.append(Block("table", {"header": header, "rows": rows}))
                continue

        if stripped.startswith("- ") or stripped.startswith("* "):
            ensure_slide()
            indent = len(line) - len(line.lstrip(" "))
            text_item = stripped[2:].strip()
            list_items.append((indent, text_item))
            i += 1
            continue

        ensure_slide()
        flush_list()
        current_slide.blocks.append(Block("paragraph", stripped))
        i += 1

    if in_code:
        flush_code()
    flush_list()

    return doc


def insert_section_toc(doc: Document) -> None:
    for section in doc.sections:
        if not section.toc_enabled:
            continue
        if not section.title or not section.slides:
            continue
        toc_items = [s.title for s in section.slides]
        toc_slide = Slide(title=section.title)
        toc_slide.blocks.append(Block("list", [(0, t) for t in toc_items]))
        section.slides.insert(0, toc_slide)


def render_pptx(doc: Document, output_path: str) -> None:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor

    pres = Presentation()
    pres.slide_width = Inches(13.33)
    pres.slide_height = Inches(7.5)

    theme = {
        "font_name": "Calibri",
        "title_size": Pt(36),
        "body_size": Pt(20),
        "code_size": Pt(16),
        "quote_size": Pt(20),
        "line_spacing": Pt(28),
        "text_margin": Pt(6),
        "title_color": RGBColor(0x11, 0x11, 0x11),
        "body_color": RGBColor(0x22, 0x22, 0x22),
        "quote_color": RGBColor(0x44, 0x44, 0x44),
        "code_bg": RGBColor(0xF2, 0xF2, 0xF2),
    }

    for section in doc.sections:
        for slide_model in section.slides:
            layout_kind = decide_layout(slide_model)
            slide = add_slide(pres, slide_model, layout_kind, theme)

    pres.save(output_path)


def decide_layout(slide: Slide) -> str:
    if not slide.blocks:
        return "title"
    has_image = any(b.type == "image" for b in slide.blocks)
    if has_image and len(slide.blocks) == 1:
        return "title_image"
    if has_image:
        return "title_body_image"
    return "title_body"


def add_slide(pres, slide_model: Slide, layout_kind: str, theme: dict):
    from pptx.util import Inches, Pt
    from pptx.enum.text import PP_ALIGN

    slide = pres.slides.add_slide(pres.slide_layouts[6])

    title_box = slide.shapes.add_textbox(Inches(0.7), Inches(0.3), Inches(12.0), Inches(0.8))
    title_tf = title_box.text_frame
    title_tf.clear()
    apply_text_frame_defaults(title_tf, theme)
    title_p = title_tf.paragraphs[0]
    title_p.text = slide_model.title
    title_p.alignment = PP_ALIGN.LEFT
    title_p.font.name = theme["font_name"]
    title_p.font.size = theme["title_size"]
    title_p.font.color.rgb = theme["title_color"]

    if layout_kind == "title":
        return slide

    if layout_kind == "title_image":
        content_rect = (Inches(0.7), Inches(1.3), Inches(12.0), Inches(5.7))
        add_blocks(slide, slide_model.blocks, content_rect, theme)
        return slide

    if layout_kind == "title_body_image":
        text_rect = (Inches(0.7), Inches(1.3), Inches(7.5), Inches(5.7))
        image_rect = (Inches(8.4), Inches(1.3), Inches(4.3), Inches(5.7))
        add_blocks(slide, [b for b in slide_model.blocks if b.type != "image"], text_rect, theme)
        add_blocks(slide, [b for b in slide_model.blocks if b.type == "image"], image_rect, theme)
        return slide

    content_rect = (Inches(0.7), Inches(1.3), Inches(12.0), Inches(5.7))
    add_blocks(slide, slide_model.blocks, content_rect, theme)
    return slide


def add_blocks(slide, blocks: List[Block], rect, theme: dict) -> None:
    from pptx.util import Pt
    from pptx.enum.text import PP_ALIGN

    x, y, w, h = rect
    text_box = None
    text_tf = None

    for block in blocks:
        if block.type in ("paragraph", "list", "quote"):
            if text_box is None:
                text_box = slide.shapes.add_textbox(x, y, w, h)
                text_tf = text_box.text_frame
                text_tf.clear()
                apply_text_frame_defaults(text_tf, theme)

            if block.type == "paragraph":
                p = text_tf.add_paragraph()
                p.text = str(block.content)
                p.level = 0
                p.font.name = theme["font_name"]
                p.font.size = theme["body_size"]
                p.font.color.rgb = theme["body_color"]
                p.alignment = PP_ALIGN.LEFT
                p.line_spacing = theme["line_spacing"]

            elif block.type == "list":
                for indent, text in block.content:
                    p = text_tf.add_paragraph()
                    p.text = text
                    p.level = 1 if indent >= 2 else 0
                    p.font.name = theme["font_name"]
                    p.font.size = theme["body_size"]
                    p.font.color.rgb = theme["body_color"]
                    p.alignment = PP_ALIGN.LEFT
                    p.line_spacing = theme["line_spacing"]

            elif block.type == "quote":
                p = text_tf.add_paragraph()
                p.text = str(block.content)
                p.level = 0
                p.font.name = theme["font_name"]
                p.font.size = theme["quote_size"]
                p.font.color.rgb = theme["quote_color"]
                p.alignment = PP_ALIGN.LEFT
                p.line_spacing = theme["line_spacing"]

        elif block.type == "code":
            add_code_box(slide, block.content, rect, theme)

        elif block.type == "image":
            add_image(slide, block.content, rect)

        elif block.type == "table":
            add_table(slide, block.content, rect, theme)


def add_code_box(slide, content: dict, rect, theme: dict) -> None:
    from pptx.util import Pt
    from pptx.dml.color import RGBColor

    x, y, w, h = rect
    box = slide.shapes.add_textbox(x, y, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = theme["code_bg"]

    tf = box.text_frame
    tf.clear()
    apply_text_frame_defaults(tf, theme)
    p = tf.paragraphs[0]
    p.text = content.get("code", "")
    p.font.name = "Consolas"
    p.font.size = theme["code_size"]
    p.font.color.rgb = RGBColor(0x11, 0x11, 0x11)


def add_image(slide, content: dict, rect) -> None:
    x, y, w, h = rect
    path = content.get("path")
    if not path:
        return
    try:
        slide.shapes.add_picture(path, x, y, width=w, height=h)
    except FileNotFoundError:
        box = slide.shapes.add_textbox(x, y, w, h)
        tf = box.text_frame
        tf.text = f"[missing image] {path}"


def add_table(slide, content: dict, rect, theme: dict) -> None:
    x, y, w, h = rect
    header = content.get("header", [])
    rows = content.get("rows", [])
    if not header:
        return

    row_count = len(rows) + 1
    col_count = len(header)
    table = slide.shapes.add_table(row_count, col_count, x, y, w, h).table

    for c, text in enumerate(header):
        cell = table.cell(0, c)
        cell.text = text
        p = cell.text_frame.paragraphs[0]
        p.font.name = theme["font_name"]
        p.font.size = theme["body_size"]
        p.font.bold = True
        p.line_spacing = theme["line_spacing"]

    for r, row in enumerate(rows, start=1):
        for c, text in enumerate(row):
            cell = table.cell(r, c)
            cell.text = text
            p = cell.text_frame.paragraphs[0]
            p.font.name = theme["font_name"]
            p.font.size = theme["body_size"]
            p.line_spacing = theme["line_spacing"]


def apply_text_frame_defaults(text_frame, theme: dict) -> None:
    text_frame.word_wrap = True
    text_frame.margin_left = theme["text_margin"]
    text_frame.margin_right = theme["text_margin"]
    text_frame.margin_top = theme["text_margin"]
    text_frame.margin_bottom = theme["text_margin"]


def markdown_to_pptx(markdown_text: str, output_path: str) -> None:
    doc = parse_markdown(markdown_text)
    insert_section_toc(doc)
    render_pptx(doc, output_path)


def main() -> None:
    sample_md = """\
## 第1部：概要
# はじめに
これはサンプルです。
- 箇条書き1
- 箇条書き2

# 画像
![demo](./demo.png)

## 第2部：詳細
# コード
```python
print("hello")
```
"""
    markdown_to_pptx(sample_md, "output.pptx")


if __name__ == "__main__":
    main()
