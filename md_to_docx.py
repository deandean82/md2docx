import argparse
import os
import re
import tempfile
import tomllib
from pathlib import Path

import docx
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor

import pypandoc

STYLE_FILE = "style.toml"
NUM_ID = 90  # id of the generated Heading 1 numbering definition

# built-in defaults; a style.toml next to this script overrides them
DEFAULT_CONFIG = {
    "page": {
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 31.75,
        "margin_right_mm": 31.75,
    },
    "body": {"east_asia_font": "宋体", "latin_font": "Consolas", "size_pt": 10.5},
    "title": {
        "east_asia_font": "宋体",
        "latin_font": "宋体",
        "size_pt": 16,
        "center": True,
        "bold": True,
    },
    "heading1": {
        "east_asia_font": "宋体",
        "latin_font": "宋体",
        "size_pt": 16,
        "bold": True,
        "auto_number": True,
        "space_before_pt": 17,
        "space_after_pt": 16.5,
        "line_spacing": 2.4,
        "blank_line_before": True,
    },
    "heading2": {"east_asia_font": "宋体", "latin_font": "宋体", "size_pt": 15, "bold": True},
    "heading3": {"east_asia_font": "宋体", "latin_font": "宋体", "size_pt": 14, "bold": True},
    "heading4": {"east_asia_font": "宋体", "latin_font": "宋体", "size_pt": 12, "bold": True},
    "heading5": {"east_asia_font": "宋体", "latin_font": "宋体", "size_pt": 10.5, "bold": True},
    "heading6": {"east_asia_font": "黑体", "latin_font": "Arial", "size_pt": 9, "bold": True},
    "code": {"east_asia_font": "宋体", "latin_font": "Consolas", "size_pt": 7.5, "highlight": False},
}

# pandoc syntax-highlighting token styles; pre-defining them plain (based on
# Verbatim Char, no colors) stops pandoc from injecting its colored defaults
TOKEN_STYLES = [
    "NormalTok", "IdentifierTok", "KeywordTok", "DataTypeTok", "DecValTok",
    "BaseNTok", "FloatTok", "CharTok", "StringTok", "VerbatimStringTok",
    "SpecialStringTok", "SpecialCharTok", "ConstantTok", "CommentTok",
    "DocumentationTok", "AnnotationTok", "CommentVarTok", "OtherTok",
    "FunctionTok", "VariableTok", "ControlFlowTok", "OperatorTok",
    "BuiltInTok", "ExtensionTok", "PreprocessorTok", "AttributeTok",
    "RegionMarkerTok", "InformationTok", "WarningTok", "AlertTok", "ErrorTok",
    "ImportTok",
]

# manual "N." prefixes on Heading 1 lines are stripped before conversion: the
# template numbers Heading 1 automatically, a literal number would double it
# (handles both mammoth's escaped "1\." and a plain "1.")
H1_MANUAL_NUMBER = re.compile(r"^# (\d+)(\\?[.、．])\s+")
HEADING_LINE = re.compile(r"^(#{1,6})\s")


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


def _uses_title_convention(text):
    """True for mds where '# ' is the document title: at most one '# '
    heading and, if present, it is the first one (the standard emitted by
    docx_to_md.py); older mds with several '# ' headings stay as they are
    """
    h1_count = 0
    first_is_h1 = None
    in_fence = False
    for line in text.splitlines():
        if line.lstrip().startswith("```"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        m = HEADING_LINE.match(line)
        if m:
            if first_is_h1 is None:
                first_is_h1 = m.group(1) == "#"
            if m.group(1) == "#":
                h1_count += 1
    return h1_count == 0 or (h1_count == 1 and first_is_h1)


def _demote_to_title_convention(text):
    """'# ' title line becomes a bold paragraph (the title rule picks it up)
    and all other headings move up one level (## -> #, ### -> ##, ...)"""
    def fn(line):
        if line.startswith("# "):
            return f"**{line[2:].strip()}**"
        if re.match(r"^#{2,6}\s", line):
            return line[1:]
        return line

    return _transform_outside_fences(text, fn)


def deep_merge(base, override):
    out = dict(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


def load_config(path=None):
    """-c file > style.toml next to this script > built-in defaults"""
    candidates = [Path(path)] if path else []
    candidates.append(Path(__file__).with_name(STYLE_FILE))
    for c in candidates:
        if not c.exists():
            continue
        with open(c, "rb") as f:
            return deep_merge(DEFAULT_CONFIG, tomllib.load(f))
    if path:
        print(f"Config not found: {path}")
    return DEFAULT_CONFIG


def _set_east_asia(style, font_name):
    style.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font_name)


def _add_style(doc, name, kind):
    try:
        return doc.styles.add_style(name, kind)
    except ValueError:
        return doc.styles[name]


def _inject_h1_numbering(doc):
    """Add a decimal auto-number definition and link it to Heading 1"""
    numbering = doc.part.part_related_by(RT.NUMBERING).element
    abstract = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{NUM_ID}">'
        '<w:multiLevelType w:val="singleLevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/>'
        '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/>'
        '<w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>'
        "</w:abstractNum>"
    )
    num = parse_xml(
        f'<w:num {nsdecls("w")} w:numId="{NUM_ID}">'
        f'<w:abstractNumId w:val="{NUM_ID}"/></w:num>'
    )
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract)  # schema order: abstractNum* before num*
    else:
        numbering.append(abstract)
    numbering.append(num)
    numpr = doc.styles["Heading 1"].element.get_or_add_pPr().get_or_add_numPr()
    numpr.get_or_add_numId().val = NUM_ID


def build_reference(config, ref_path):
    """Generate a pandoc reference docx from config (no template file needed)"""
    doc = docx.Document()

    pg = config["page"]
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(pg["margin_top_mm"])
    sec.bottom_margin = Mm(pg["margin_bottom_mm"])
    sec.left_margin = Mm(pg["margin_left_mm"])
    sec.right_margin = Mm(pg["margin_right_mm"])

    body = config["body"]
    normal = doc.styles["Normal"]
    normal.font.name = body["latin_font"]
    normal.font.size = Pt(body["size_pt"])
    _set_east_asia(normal, body["east_asia_font"])

    for i in range(1, 7):
        h = config[f"heading{i}"]
        st = doc.styles[f"Heading {i}"]
        st.font.name = h.get("latin_font", body["latin_font"])
        st.font.size = Pt(h["size_pt"])
        st.font.bold = h.get("bold", True)
        st.font.color.rgb = RGBColor(0, 0, 0)
        _set_east_asia(st, h.get("east_asia_font", body["east_asia_font"]))

    h1 = config["heading1"]
    pf = doc.styles["Heading 1"].paragraph_format
    pf.space_before = Pt(h1["space_before_pt"])
    pf.space_after = Pt(h1["space_after_pt"])
    pf.line_spacing = h1["line_spacing"]
    if h1.get("auto_number", True):
        _inject_h1_numbering(doc)

    # styles pandoc assigns to generated content
    for name in ("Body Text", "First Paragraph", "Compact"):
        _add_style(doc, name, WD_STYLE_TYPE.PARAGRAPH).base_style = normal

    code = config["code"]
    sc = _add_style(doc, "Source Code", WD_STYLE_TYPE.PARAGRAPH)
    sc.base_style = normal
    sc.font.name = code["latin_font"]
    sc.font.size = Pt(code["size_pt"])
    _set_east_asia(sc, code["east_asia_font"])

    vc = _add_style(doc, "Verbatim Char", WD_STYLE_TYPE.CHARACTER)
    vc.font.name = code["latin_font"]
    _set_east_asia(vc, code["east_asia_font"])

    if not code.get("highlight", False):
        for tok in TOKEN_STYLES:
            st = _add_style(doc, tok, WD_STYLE_TYPE.CHARACTER)
            st.base_style = vc

    hl = _add_style(doc, "Hyperlink", WD_STYLE_TYPE.CHARACTER)
    hl.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
    hl.font.underline = True

    doc.save(ref_path)


def prepare_reference(template, ref_path, config):
    """Copy a user-supplied template docx and add the styles pandoc expects"""
    doc = docx.Document(template)
    for name, base_name, kind in (
        ("Body Text", "Normal", WD_STYLE_TYPE.PARAGRAPH),
        ("First Paragraph", "Normal", WD_STYLE_TYPE.PARAGRAPH),
        ("Compact", "Normal", WD_STYLE_TYPE.PARAGRAPH),
        ("Source Code", "code", WD_STYLE_TYPE.PARAGRAPH),
        ("Verbatim Char", "Normal", WD_STYLE_TYPE.CHARACTER),
    ):
        if name in [s.name for s in doc.styles]:
            continue
        st = _add_style(doc, name, kind)
        try:
            st.base_style = doc.styles[base_name]
        except KeyError:
            pass
        if name in ("Source Code", "Verbatim Char"):
            st.font.name = config["code"]["latin_font"]
            _set_east_asia(st, config["code"]["east_asia_font"])
    doc.save(ref_path)


def preprocess_md(src_md, tmp_md, auto_number=True):
    """Normalize the md to the standard heading convention and strip manual
    Heading 1 numbers before pandoc sees it"""
    text = src_md.read_text(encoding="utf-8")
    if _uses_title_convention(text):
        text = _demote_to_title_convention(text)
    if auto_number:
        text = _transform_outside_fences(
            text, lambda ln: H1_MANUAL_NUMBER.sub("# ", ln)
        )
    tmp_md.write_text(text, encoding="utf-8")


def apply_title_format(tgt_docx, config):
    """Apply the fixed title format to the document title

    The title is the first non-empty paragraph, when it is an entirely bold
    body paragraph; nothing is applied if the document starts with a heading
    or a non-bold paragraph
    """
    t = config["title"]
    doc = docx.Document(tgt_docx)
    for p in doc.paragraphs:
        if not p.text.strip():
            continue
        if p.style.name.startswith(("Heading", "Title")):
            return
        runs = [r for r in p.runs if r.text.strip()]
        if not runs or not all(r.font.bold for r in runs):
            return
        if t.get("center", True):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in runs:
            r.font.name = t.get("latin_font", "宋体")
            r.font.size = Pt(t["size_pt"])
            r.font.bold = t.get("bold", True)
            r.element.get_or_add_rPr().get_or_add_rFonts().set(
                qn("w:eastAsia"), t.get("east_asia_font", "宋体")
            )
        break
    doc.save(tgt_docx)


def apply_heading_layout(tgt_docx, config):
    """Apply the fixed Heading 1 spacing and insert an empty line before
    each level-1 heading"""
    h1 = config["heading1"]
    doc = docx.Document(tgt_docx)
    if "space_before_pt" in h1:
        pf = doc.styles["Heading 1"].paragraph_format
        pf.space_before = Pt(h1["space_before_pt"])
        pf.space_after = Pt(h1["space_after_pt"])
        pf.line_spacing = h1["line_spacing"]
    if h1.get("blank_line_before", True):
        for p in list(doc.paragraphs):
            if p.style.name == "Heading 1":
                p.insert_paragraph_before()
    doc.save(tgt_docx)


def convert(src_md, tgt_docx=None, template=None, config=None):
    """
    Convert markdown to docx following the configured standard

    Args:
        src_md (str): source md file path
        tgt_docx (str): target docx file path (default: same name as src_md)
        template (str): optional reference docx (default: generated from config)
        config (dict): loaded config (default: load_config())
    """
    if config is None:
        config = DEFAULT_CONFIG

    if not Path(src_md).exists():
        print("File not found")
        return
    if Path(src_md).suffix != ".md":
        print("File is not a md file")
        return
    if template is not None and not Path(template).exists():
        print(f"Template not found: {template}")
        return

    if tgt_docx is None:
        tgt_docx = Path(src_md).with_suffix(".docx")

    src_md = Path(src_md).resolve()
    tgt_docx = Path(tgt_docx).resolve()

    # pandoc resolves relative image paths against the working directory,
    # so switch to the md file's folder
    cwd = os.getcwd()
    os.chdir(src_md.parent)
    try:
        tmp = tempfile.NamedTemporaryFile(suffix=".docx", delete=False)
        tmp.close()
        # temp md must live next to the source so image paths still resolve
        tmp_md = tempfile.NamedTemporaryFile(
            suffix=".md", dir=str(src_md.parent), delete=False
        )
        tmp_md.close()
        try:
            if template is None:
                build_reference(config, tmp.name)
            else:
                prepare_reference(template, tmp.name, config)
            preprocess_md(
                src_md,
                Path(tmp_md.name),
                config["heading1"].get("auto_number", True),
            )
            pypandoc.convert_file(
                tmp_md.name,
                "docx",
                # no implicit figures: plain inline images, no caption paragraphs
                format="markdown-implicit_figures",
                outputfile=str(tgt_docx),
                extra_args=[f"--reference-doc={tmp.name}"],
            )
        finally:
            os.unlink(tmp.name)
            os.unlink(tmp_md.name)
    finally:
        os.chdir(cwd)

    apply_title_format(tgt_docx, config)
    apply_heading_layout(tgt_docx, config)
    print(f"output: {tgt_docx}")


def args_get():
    parser = argparse.ArgumentParser()
    parser.add_argument("-s", required=True, help="source md file path")
    parser.add_argument("-o", default=None, help="target docx file path")
    parser.add_argument(
        "-t", "--template",
        default=None,
        help="optional reference docx (default: generated from the config)",
    )
    parser.add_argument(
        "-c", "--config",
        default=None,
        help=f"TOML config file (default: {STYLE_FILE} next to this script)",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = args_get()
    config = load_config(args.config)
    convert(args.s, args.o, args.template, config)
