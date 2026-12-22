import itertools
import os
from pathlib import Path
import argparse

import mammoth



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