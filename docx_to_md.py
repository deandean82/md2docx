import itertools
import os
import re
from pathlib import Path
import argparse

import mammoth
from mammoth.documents import Break, Hyperlink, Image, Paragraph, Run, Table, Tab, Text



HEADING_LEVEL_UP = re.compile(r"^(#{1,5})(\s)")


def _transform_outside_fences(text, fn):
    """Apply fn to every line that is not inside a ``` fenced code block"""
    out = []
    in_fence = False
    for line in text.splitlines():
        if line.lstrip().startswith("```"):
            in_fence = not in_fence
            out.append(line)
            continue
        out.append(line if in_fence else fn(line))
    return "\n".join(out)


def _promote_title(md_text):
    """First entirely-bold line becomes the '# ' document title"""
    lines = md_text.splitlines()
    for i, line in enumerate(lines):
        if not line.strip():
            continue
        m = re.match(r"^\*\*(.+?)\*\*$", line.strip())
        if m:
            lines[i] = f"# {m.group(1)}"
            return "\n".join(lines)
        break  # first non-empty line is not a bold-only line
    return md_text


def _escape_table_text(value):
    """Escape only characters that would break a Markdown pipe-table cell."""
    value = str(value)
    value = value.replace("\\", "\\\\").replace("|", "\\|")
    value = value.replace("`", "\\`").replace("*", "\\*").replace("_", "\\_")
    value = value.replace("[", "\\[").replace("]", "\\]")
    value = value.replace("<", "\\<").replace(">", "\\>")
    return value


def _render_table_inline(children, save_image, bold=False, italic=False):
    parts = []
    for node in children:
        if isinstance(node, Text):
            parts.append(_escape_table_text(node.value))
        elif isinstance(node, Run):
            run_bold = bold or node.is_bold
            run_italic = italic or node.is_italic
            text = _render_table_inline(node.children, save_image, run_bold, run_italic)
            if text and run_bold:
                text = f"**{text}**"
            if text and run_italic:
                text = f"*{text}*"
            parts.append(text)
        elif isinstance(node, Hyperlink):
            href = node.href or (f"#{node.anchor}" if node.anchor else "")
            label = _render_table_inline(node.children, save_image, bold, italic)
            if href:
                parts.append(f"[{label}]({_escape_table_text(href)})")
            else:
                parts.append(label)
        elif isinstance(node, Image):
            attrs = save_image(node)
            alt = _escape_table_text(node.alt_text or "")
            parts.append(f"![{alt}]({attrs['src']})")
        elif isinstance(node, Break):
            parts.append("<br>")
        elif isinstance(node, Tab):
            parts.append(" ")
    return "".join(parts)


def _render_table_cell(cell, save_image):
    parts = []
    for node in cell.children:
        if isinstance(node, Paragraph):
            text = _render_table_inline(node.children, save_image)
            if text:
                parts.append(text)
        elif not isinstance(node, Table):
            text = _render_table_inline([node], save_image)
            if text:
                parts.append(text)
    return "<br>".join(parts).strip()


def _table_to_markdown(table, save_image):
    """Convert a Mammoth table model into a GitHub-style pipe table."""
    rows = list(table.children)
    if not rows:
        return ""

    ncols = max(sum(cell.colspan for cell in row.children) for row in rows)
    matrix = [[""] * ncols for _ in rows]
    occupied = set()

    for r_idx, row in enumerate(rows):
        col_idx = 0
        for cell in row.children:
            while (r_idx, col_idx) in occupied:
                col_idx += 1
            matrix[r_idx][col_idx] = _render_table_cell(cell, save_image)
            for r_span in range(cell.rowspan):
                for c_span in range(cell.colspan):
                    if r_span or c_span:
                        occupied.add((r_idx + r_span, col_idx + c_span))
            col_idx += cell.colspan

    width = max(ncols, 1)
    lines = ["| " + " | ".join(matrix[0] + [""] * (width - len(matrix[0]))) + " |"]
    lines.append("| " + " | ".join(["---"] * width) + " |")
    for row in matrix[1:]:
        lines.append("| " + " | ".join(row + [""] * (width - len(row))) + " |")
    return "\n".join(lines)


def _replace_tables_with_placeholders(document, save_image):
    """Mammoth has no Markdown table writer; render tables separately."""
    converted = []

    def placeholder(index):
        marker = f"@@MAMMOTHTABLE{index}@@"
        run = Run(
            children=[Text(marker)], style_id=None, style_name=None,
            is_bold=False, is_italic=False, is_underline=False,
            is_strikethrough=False, is_all_caps=False, is_small_caps=False,
            vertical_alignment=None, font=None, font_size=None, highlight=None,
        )
        return Paragraph(
            children=[run], style_id=None, style_name=None, numbering=None,
            alignment=None, indent=None,
        )

    def walk(children):
        for index, child in enumerate(children):
            if isinstance(child, Table):
                converted.append(_table_to_markdown(child, save_image))
                children[index] = placeholder(len(converted) - 1)
            elif hasattr(child, "children"):
                walk(child.children)

    walk(document.children)
    return converted

def convert(src_word):
    """
    Convert docx to markdown with images

    Args:
        src_word (str): source docx file path
    """
    MEDIA = "images"

    if Path(src_word).exists() is False:
        print("File not found")
        return
    if Path(src_word).suffix != ".docx":
        print("File is not a docx file")
        return

    tgt_md = Path(src_word).with_suffix(".md")

    os.makedirs(MEDIA, exist_ok=True)
    counter = itertools.count(1)
    ext_map = {
        "image/jpeg": ".jpg",
        "image/png": ".png",
        "image/gif": ".gif",
        "image/bmp": ".bmp",
    }


    def save_image(image):
        n = next(counter)
        ext = ext_map.get(image.content_type, ".img")
        rel_path = f"{MEDIA}/image{n}{ext}"
        with image.open() as src, open(rel_path, "wb") as dst:
            dst.write(src.read())
        return {"src": rel_path}


    table_markdown = []

    def transform_document(document):
        table_markdown.extend(_replace_tables_with_placeholders(document, save_image))
        return document

    with open(src_word, "rb") as f:
        result = mammoth.convert_to_markdown(
            f, convert_image=mammoth.images.img_element(save_image),
            transform_document=transform_document
        )

    # mammoth emits "__" for bold, but markdown cannot close "__" when a
    # letter/digit follows CJK text (e.g. __账号/密码：__jz001), so use "**"
    md_text = result.value.replace("__", "**")

    # unified heading convention: '# ' = document title, so Word headings
    # shift down one level (H1 -> '##', H2 -> '###', ...) and the Word
    # title (first entirely-bold line) becomes '# '
    md_text = _transform_outside_fences(
        md_text, lambda ln: HEADING_LEVEL_UP.sub(r"#\1\2", ln)
    )
    md_text = _promote_title(md_text)

    for index, table_md in enumerate(table_markdown):
        md_text = md_text.replace(f"@@MAMMOTHTABLE{index}@@", table_md)

    with open(tgt_md, "w", encoding="utf-8") as out:
        out.write(md_text)

    print(f"images extracted: {next(counter) - 1}")
    print(f"output: {tgt_md}")
    if result.messages:
        print("warnings:", len(result.messages))

def args_get():
    parser = argparse.ArgumentParser()
    parser.add_argument("-s", required=True, help="source docx file path")
    return parser.parse_args()


if __name__ == "__main__":
    # src_word = "设计数据上传操作说明.docx"
    args = args_get()
    convert(args.s)