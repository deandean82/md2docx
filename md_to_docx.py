#!/usr/bin/env python3
"""Markdown -> DOCX, styled only by a small TOML config (heading + body).

Usage:
    python md2docx.py INPUT.md [-o OUTPUT.docx] [-c CONFIG.toml]

Without -c, ./style.toml is used if present, else built-in defaults
(the same values as the shipped style.toml).
"""
import argparse
import copy
import sys
from urllib.parse import unquote
from pathlib import Path

try:
    import tomllib
except ModuleNotFoundError:  # Python < 3.11
    import tomli as tomllib

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt, RGBColor
from markdown_it import MarkdownIt

DEFAULTS = {
    "body": {
        "latin_font": "Consolas",
        "east_asia_font": "宋体",
        "size_pt": 10.5,
        "bold": False,
        "color": "000000",
        "line_spacing": 1.5,
        "space_before_pt": 0,
        "space_after_pt": 6,
    },
    "heading": {
        "latin_font": "Consolas",
        "east_asia_font": "宋体",
        "bold": True,
        "color": "000000",
        "line_spacing": 1.5,
        "space_before_pt": 12,
        "space_after_pt": 6,
        "sizes": {"1": 16, "2": 14, "3": 12, "4": 11, "5": 11, "6": 11},
    },
}

# Word's built-in list styles and the numbering definition each one uses.
_LIST_BASE_NUM = {
    "List Bullet": 1, "List Bullet 2": 2, "List Bullet 3": 3,
    "List Number": 5, "List Number 2": 6, "List Number 3": 7,
}
_MAX_IMAGE_WIDTH = Inches(6)  # local images wider than this are scaled down
_CODE_SIZE_PT = 9          # code (inline + fenced) is always small-five (9 pt)
_CODE_FILL = "D9D9D9"     # light gray background for code


def _merge(base, override):
    out = copy.deepcopy(base)
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(out.get(key), dict):
            out[key] = _merge(out[key], value)
        else:
            out[key] = value
    return out


def load_config(path=None):
    """Merge a TOML file over DEFAULTS. Missing file (default lookup) = defaults."""
    if path is None:
        candidate = Path("style.toml")
        if not candidate.exists():
            return copy.deepcopy(DEFAULTS)
        path = candidate
    with open(path, "rb") as fh:
        data = tomllib.load(fh)
    cfg = _merge(DEFAULTS, data)
    if cfg["body"]["size_pt"] <= 0:
        raise ValueError("[body] size_pt must be > 0")
    sizes = cfg["heading"]["sizes"]
    if any(int(k) not in range(1, 7) or sizes[str(k)] <= 0 for k in range(1, 7)):
        raise ValueError("[heading.sizes] needs positive sizes for levels 1-6")
    return cfg


def _rgb(hex_color):
    return RGBColor.from_string(str(hex_color).lstrip("#").upper())


def _set_rfonts(rpr, latin, east_asia):
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), east_asia)
    rfonts.set(qn("w:cs"), latin)


def _apply_style(style, cfg, size_pt, set_indents=True):
    style.font.name = cfg["latin_font"]
    style.font.size = Pt(size_pt)
    style.font.bold = cfg["bold"]
    style.font.color.rgb = _rgb(cfg["color"])
    _set_rfonts(style.element.get_or_add_rPr(), cfg["latin_font"], cfg["east_asia_font"])
    pf = style.paragraph_format
    pf.line_spacing = cfg["line_spacing"]
    pf.space_before = Pt(cfg["space_before_pt"])
    pf.space_after = Pt(cfg["space_after_pt"])
    if set_indents:
        pf.first_line_indent = Pt(0)  # never indent the first line
        pf.left_indent = Pt(0)


def _format_paragraph(p, cfg, keep_indent=False):
    pf = p.paragraph_format
    pf.line_spacing = cfg["line_spacing"]
    pf.space_before = Pt(cfg["space_before_pt"])
    pf.space_after = Pt(cfg["space_after_pt"])
    if not keep_indent:  # list paragraphs keep the numbering style's indents
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)
    return p


def _shade_run(run, fill=_CODE_FILL):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    run._element.get_or_add_rPr().append(shd)


def _shade_paragraph(p, fill=_CODE_FILL):
    """Shade the whole paragraph (all lines), not just the text runs."""
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    p._p.get_or_add_pPr().insert_element_before(
        shd, "w:spacing", "w:ind", "w:jc", "w:rPr", "w:sectPr")


def _make_run(p, text, cfg, size_pt=None, bold=None, italic=None, code=False):
    run = p.add_run(text)
    latin = cfg["latin_font"]
    east = cfg["east_asia_font"] if not code else cfg["latin_font"]  # code: pure monospace
    run.font.name = latin
    run.font.size = Pt(_CODE_SIZE_PT if code else (size_pt if size_pt is not None else cfg["size_pt"]))
    run.bold = cfg["bold"] if bold is None else bold
    run.italic = bool(italic)
    run.font.color.rgb = _rgb(cfg["color"])
    _set_rfonts(run._element.get_or_add_rPr(), latin, east)
    if code:
        _shade_run(run)
    return run


def _new_hyperlink(p, url):
    if not url:
        return None
    r_id = p.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    p._p.append(hyperlink)
    return hyperlink


def _resolve_image(src, base_dir):
    """Find a local image. markdown-it URL-encodes src (%5C, %E6...), and
    absolute paths often point at a folder the file has since moved from,
    so fall back to the file name (searched recursively under base_dir)."""
    if not src or src.startswith(("http://", "https://", "//", "data:")):
        return None
    decoded = unquote(src)
    root = Path(base_dir) if base_dir else Path.cwd()
    candidates = [Path(decoded), root / decoded, root / Path(decoded).name]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    try:
        matches = sorted(root.rglob(Path(decoded).name))
    except OSError:
        return None
    return matches[0] if matches else None


def _add_image(p, src, alt, cfg, size_pt, bold, italic, base_dir):
    path = _resolve_image(src, base_dir)
    if path is None:  # remote or missing: keep the alt text instead of dropping it
        if alt:
            _make_run(p, alt, cfg, size_pt, bold, italic)
        return
    shape = p.add_run().add_picture(str(path))
    if shape.width > _MAX_IMAGE_WIDTH:  # scale down, keep the aspect ratio
        ratio = _MAX_IMAGE_WIDTH / shape.width
        shape.height = Emu(int(shape.height * ratio))
        shape.width = _MAX_IMAGE_WIDTH


def _add_inline(p, inline, cfg, size_pt=None, bold_base=None, italic_base=False, base_dir=None):
    bold = bool(bold_base)
    italic = bool(italic_base)
    hyperlink_el = None

    def emit(run):
        if hyperlink_el is not None:
            run.underline = True
            hyperlink_el.append(run._element)  # move the run inside the link
        return run

    for child in inline.children or []:
        if child.type == "text":
            emit(_make_run(p, child.content, cfg, size_pt, bold, italic))
        elif child.type in ("softbreak", "hardbreak"):
            emit(p.add_run()).add_break()
        elif child.type == "strong_open":
            bold = True
        elif child.type == "strong_close":
            bold = False
        elif child.type == "em_open":
            italic = True
        elif child.type == "em_close":
            italic = False
        elif child.type == "code_inline":
            emit(_make_run(p, child.content, cfg, size_pt, bold, italic, code=True))
        elif child.type == "link_open":
            hyperlink_el = _new_hyperlink(p, child.attrGet("href"))
        elif child.type == "link_close":
            hyperlink_el = None
        elif child.type == "image":
            _add_image(p, child.attrGet("src"), child.content or "", cfg,
                       size_pt, bold, italic, base_dir)


def _new_num_id(doc, base_num_id):
    """Clone a built-in numbering definition so each list restarts numbering."""
    try:
        numbering = doc.part.numbering_part.element
    except AttributeError:
        return None
    template = next((n for n in numbering.findall(qn("w:num"))
                     if n.get(qn("w:numId")) == str(base_num_id)), None)
    if template is None:
        return None
    new_id = max(int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))) + 1
    clone = copy.deepcopy(template)
    clone.set(qn("w:numId"), str(new_id))
    numbering.append(clone)
    return new_id


def _set_num_pr(p, num_id, ilvl=0):
    num_pr = p._p.get_or_add_pPr().get_or_add_numPr()
    for child in list(num_pr):
        num_pr.remove(child)
    ilvl_el = OxmlElement("w:ilvl")
    ilvl_el.set(qn("w:val"), str(ilvl))
    num_id_el = OxmlElement("w:numId")
    num_id_el.set(qn("w:val"), str(num_id))
    num_pr.append(ilvl_el)
    num_pr.append(num_id_el)


def _create_heading_num_id(doc):
    """Create one 5-level numbering definition for headings 2-6: 1. / 1.1 / 1.1.1 ..."""
    try:
        numbering = doc.part.numbering_part.element
    except AttributeError:
        return None
    abstracts = numbering.findall(qn("w:abstractNum"))
    abstract_id = max((int(a.get(qn("w:abstractNumId"))) for a in abstracts), default=-1) + 1
    num_id = max((int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))),
                 default=-1) + 1

    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    multi = OxmlElement("w:multiLevelType")
    multi.set(qn("w:val"), "multilevel")
    abstract.append(multi)
    for ilvl in range(5):
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), str(ilvl))
        start = OxmlElement("w:start")
        start.set(qn("w:val"), "1")
        fmt = OxmlElement("w:numFmt")
        fmt.set(qn("w:val"), "decimal")
        lvl.append(start)
        lvl.append(fmt)
        if ilvl:  # restart this level whenever the previous level changes
            restart = OxmlElement("w:lvlRestart")
            restart.set(qn("w:val"), str(ilvl - 1))
            lvl.append(restart)
        text = OxmlElement("w:lvlText")
        text.set(qn("w:val"), "%1." if ilvl == 0 else ".".join(f"%{k + 1}" for k in range(ilvl + 1)))
        lvl.append(text)
        jc = OxmlElement("w:lvlJc")
        jc.set(qn("w:val"), "left")
        lvl.append(jc)
        p_pr = OxmlElement("w:pPr")
        tabs = OxmlElement("w:tabs")
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), "left")
        tab.set(qn("w:pos"), "360")  # half the default 720 twips tab stop
        tabs.append(tab)
        p_pr.append(tabs)
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), "360")
        ind.set(qn("w:hanging"), "360")
        p_pr.append(ind)
        lvl.append(p_pr)
        abstract.append(lvl)

    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        numbering.insert(numbering.index(first_num), abstract)
    else:
        numbering.append(abstract)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    ref = OxmlElement("w:abstractNumId")
    ref.set(qn("w:val"), str(abstract_id))
    num.append(ref)
    numbering.append(num)
    return num_id


def _list_style_name(ordered, depth):
    kind = "List Number" if ordered else "List Bullet"
    return kind if depth <= 1 else f"{kind} {min(depth, 3)}"


def _add_hr(doc):
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    borders = pPr.makeelement(qn("w:pBdr"), {})
    bottom = pPr.makeelement(qn("w:bottom"), {
        qn("w:val"): "single", qn("w:sz"): "6",
        qn("w:space"): "1", qn("w:color"): "000000",
    })
    borders.append(bottom)
    pPr.append(borders)
    return p


def convert(md_text, cfg=None, base_dir=None, *, config=None):
    """Convert Markdown to a Document.

    GUI-compatible entry: convert(md_path, config=cfg)
    Lower-level entry: convert(md_text, cfg, base_dir=...)
    """
    output = None
    if config is not None:
        src = Path(md_text)
        md_text = src.read_text(encoding="utf-8")
        cfg = config
        base_dir = base_dir or src.parent
        output = src.with_suffix(".docx")
    doc = Document()
    _apply_style(doc.styles["Normal"], cfg["body"], cfg["body"]["size_pt"])
    for level in range(1, 7):
        _apply_style(doc.styles[f"Heading {level}"], cfg["heading"],
                     cfg["heading"]["sizes"][str(level)])
    for name in _LIST_BASE_NUM:
        try:
            _apply_style(doc.styles[name], cfg["body"], cfg["body"]["size_pt"],
                         set_indents=False)
        except KeyError:
            pass
    doc.styles["Normal"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    # The document title is the level-1 heading: centered (others stay left).
    doc.styles["Heading 1"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

    md = MarkdownIt()
    md.enable("table")
    tokens = md.parse(md_text)

    heading_num_id, heading_num_ready = None, False
    list_stack = []          # each: {"ordered": bool, "num_id": int | None}
    blockquote_depth = 0
    first_para_in_item = False
    table_rows, current_row, in_header = None, None, False

    i = 0
    while i < len(tokens):
        tok = tokens[i]

        if tok.type == "heading_open":
            level = int(tok.tag[1:])
            if level >= 2 and (doc.paragraphs or doc.tables):
                # One blank line between preceding content and this heading
                # (level 1 is the document title: never preceded by one).
                blank = doc.add_paragraph()
                blank.paragraph_format.space_before = Pt(0)
                blank.paragraph_format.space_after = Pt(0)
                blank.paragraph_format.line_spacing = 1.0
                blank.paragraph_format.first_line_indent = Pt(0)
                blank.paragraph_format.left_indent = Pt(0)
            p = _format_paragraph(doc.add_paragraph(style=f"Heading {level}"),
                                  cfg["heading"], keep_indent=(level >= 2))
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
            if level >= 2:  # level 1 is the document title: never numbered
                if not heading_num_ready:
                    heading_num_id = _create_heading_num_id(doc)
                    heading_num_ready = True
                if heading_num_id is not None:
                    _set_num_pr(p, heading_num_id, ilvl=level - 2)
            _add_inline(p, tokens[i + 1], cfg["heading"],
                        cfg["heading"]["sizes"][str(level)], bold_base=True,
                        base_dir=base_dir)
            i += 2  # skip inline + heading_close
            continue

        if tok.type == "paragraph_open":
            inline = tokens[i + 1]
            if list_stack and first_para_in_item:
                top = list_stack[-1]
                p = _format_paragraph(
                    doc.add_paragraph(style=_list_style_name(top["ordered"], len(list_stack))),
                    cfg["body"], keep_indent=True)
                if top["num_id"] is not None:
                    _set_num_pr(p, top["num_id"])
                _add_inline(p, inline, cfg["body"], base_dir=base_dir)
                first_para_in_item = False
            elif blockquote_depth:
                p = _format_paragraph(doc.add_paragraph(), cfg["body"])
                p.paragraph_format.left_indent = Pt(18)
                _add_inline(p, inline, cfg["body"], italic_base=True, base_dir=base_dir)
            else:
                p = _format_paragraph(doc.add_paragraph(), cfg["body"])
                _add_inline(p, inline, cfg["body"], base_dir=base_dir)
            i += 2  # skip inline + paragraph_close
            continue

        if tok.type in ("bullet_list_open", "ordered_list_open"):
            ordered = tok.type == "ordered_list_open"
            style_name = _list_style_name(ordered, len(list_stack) + 1)
            num_id = _new_num_id(doc, _LIST_BASE_NUM[style_name])
            list_stack.append({"ordered": ordered, "num_id": num_id})
        elif tok.type in ("bullet_list_close", "ordered_list_close"):
            list_stack.pop()
        elif tok.type == "list_item_open":
            first_para_in_item = True
        elif tok.type == "blockquote_open":
            blockquote_depth += 1
        elif tok.type == "blockquote_close":
            blockquote_depth -= 1
        elif tok.type == "fence":
            p = _format_paragraph(doc.add_paragraph(), cfg["body"])
            _shade_paragraph(p)  # gray the whole block, lines join into one band
            lines = tok.content.rstrip("\n").split("\n")
            for n, line in enumerate(lines):
                if n:
                    p.add_run().add_break()
                _make_run(p, line, cfg["body"], code=True)
        elif tok.type == "hr":
            _add_hr(doc)
        elif tok.type == "table_open":
            table_rows, in_header = [], False
        elif tok.type == "thead_open":
            in_header = True
        elif tok.type == "tbody_open":
            in_header = False
        elif tok.type == "tr_open":
            current_row = []
        elif tok.type in ("th_open", "td_open"):
            current_row.append((tokens[i + 1], in_header))
            i += 1  # skip the cell's inline token
        elif tok.type == "tr_close":
            table_rows.append(current_row)
        elif tok.type == "table_close":
            ncols = max(len(r) for r in table_rows)
            table = doc.add_table(rows=len(table_rows), cols=ncols)
            try:
                table.style = "Table Grid"
            except KeyError:
                pass
            for r_idx, row in enumerate(table_rows):
                for c_idx, (inline, header) in enumerate(row):
                    cell = table.cell(r_idx, c_idx)
                    cell.text = ""
                    p = cell.paragraphs[0]
                    _format_paragraph(p, cfg["body"])
                    _add_inline(p, inline, cfg["body"], bold_base=header, base_dir=base_dir)
            table_rows = None
        # html_block / html_inline / stray closes: ignored (shortcut: no raw HTML)
        i += 1

    if output is not None:
        doc.save(output)
        print(f"Wrote {output}")
    return doc


def main(argv=None):
    parser = argparse.ArgumentParser(description="Convert Markdown to DOCX using a TOML style config.")
    parser.add_argument("input", help="Input .md file")
    parser.add_argument("-o", "--output", help="Output .docx (default: input name with .docx)")
    parser.add_argument("-c", "--config", help="Config .toml (default: ./style.toml if present)")
    args = parser.parse_args(argv)

    src = Path(args.input)
    if not src.is_file():
        parser.error(f"input file not found: {src}")
    try:
        cfg = load_config(args.config)
    except Exception as exc:
        parser.error(f"bad config: {exc}")
    out = Path(args.output) if args.output else src.with_suffix(".docx")
    convert(src.read_text(encoding="utf-8"), cfg, base_dir=src.parent).save(out)
    print(f"Wrote {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
