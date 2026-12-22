import itertools
import os
import re
from pathlib import Path
import argparse

import mammoth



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


    with open(src_word, "rb") as f:
        result = mammoth.convert_to_markdown(
            f, convert_image=mammoth.images.img_element(save_image)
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