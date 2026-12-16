# -*- coding: utf-8 -*-
"""Generate a Word problem-analysis report from a Markdown file.

Usage:
    python generate_report.py <input.md> [--out PATH] [--template PATH] [--overwrite]

By default, builds a clean neutral document with a cover, revision history,
TOC field, styled headings/tables, and photo placeholders.

``--template`` is optional and only for user-supplied templates compatible
with this layout: table 0 is a 4-row cover table and table 1 is a 7-column
revision-history table with a header row and a data row.
"""
import argparse
import datetime
import glob
import os
import re
import shutil
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

for stream in (sys.stdout, sys.stderr):
    if hasattr(stream, "reconfigure"):
        stream.reconfigure(encoding="utf-8")

REPORT_TYPE = "问题说明报告"

# --- MD helpers ----------------------------------------------------------
def parse_header(text):
    """Parse leading '# 字段: 值' lines before the first '---'."""
    fields = {}
    for raw in text.splitlines():
        line = raw.strip()
        if line.startswith("---"):
            break
        m = re.match(r"^#\s*(.+?)[:：]\s*(.*)$", line)
        if m:
            fields[m.group(1).strip()] = m.group(2).strip()
    return fields

def split_sections(md_text):
    """Parse body into chapters with ordered content blocks.

    Each block is a dict: kind = para|list|num|bold|image|sub_title|hr
    Chapters are yielded in document order with their raw titles.
    """
    lines = md_text.splitlines()
    # Skip header zone
    i = 0
    while i < len(lines) and not lines[i].strip().startswith("---"):
        i += 1
    i += 1  # skip the '---'

    chapters = []
    cur = None
    cur_sub = None

    while i < len(lines):
        line = lines[i]
        i += 1
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("---"):
            continue
        if stripped.startswith("## "):
            cur = {"raw": stripped[3:].strip(), "blocks": []}
            cur_sub = None
            chapters.append(cur)
            continue
        if stripped.startswith("### "):
            if cur is None:
                cur = {"raw": "未命名", "blocks": []}
                chapters.append(cur)
            cur_sub = {"kind": "sub", "title": stripped[4:].strip(), "blocks": []}
            cur["blocks"].append(cur_sub)
            continue
        target = cur_sub if cur_sub is not None else (cur or {"blocks": []})
        if target is None or "blocks" not in target:
            continue

        if stripped.startswith("|"):
            header = None
            rows = []
            while True:
                cells = [c.strip() for c in stripped.strip("|").split("|")]
                if all(re.fullmatch(r":?-{2,}:?", c) for c in cells):
                    pass
                elif header is None:
                    header = cells
                else:
                    rows.append(cells)
                if i >= len(lines) or not lines[i].strip().startswith("|"):
                    break
                stripped = lines[i].strip()
                i += 1
            if header:
                target["blocks"].append({"kind": "table", "headers": header, "rows": rows})
            continue

        if stripped == "<!-- pagebreak -->":
            target["blocks"].append({"kind": "pagebreak"})
            continue

        img = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)$", stripped)
        if img:
            target["blocks"].append({"kind": "image", "alt": img.group(1).strip(), "src": img.group(2).strip()})
            continue

        m = re.match(r"^\*\*(.+?)[:：]\*\*\s*(.*)$", stripped)
        if m:
            target["blocks"].append({"kind": "bold", "label": m.group(1).strip(),
                                     "value": m.group(2).strip()})
            continue

        if re.match(r"^\d+\s*[.、]", stripped):
            target["blocks"].append({"kind": "num", "text": stripped})
        elif stripped.startswith("- "):
            target["blocks"].append({"kind": "list", "text": stripped[2:].strip()})
        else:
            target["blocks"].append({"kind": "para", "text": stripped})
    return chapters

CHAPTER_MAP = [
    ("问题描述", "二"),
    ("排查过程", "三"),
    ("原因分析", "四"),
    ("解决措施", "五"),
    ("长期措施", "六"),
    ("长期预防措施", "六"),
]

def map_chapter(raw):
    for key, num in CHAPTER_MAP:
        if raw == key or raw.startswith(key):
            cn = {"二": 2, "三": 3, "四": 4, "五": 5, "六": 6}[num]
            return cn, num, (raw if raw in ("长期预防措施",) else key)
    return None

CN_NUMS = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]

# --- docx helpers ---------------------------------------------------------
def set_font(run, cn="仿宋_GB2312", en="Times New Roman", size=Pt(16), bold=False, color=None):
    run.font.name = en
    run.font.size = size
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), en)
    rFonts.set(qn("w:hAnsi"), en)
    rFonts.set(qn("w:eastAsia"), cn)

def set_spacing(p, before=0, after=0, exact=28.9):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if exact:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(exact)

def set_indent(p, cm=0.81):
    p.paragraph_format.first_line_indent = Cm(cm)

def outline(p, level):
    pPr = p._p.get_or_add_pPr()
    el = OxmlElement("w:outlineLvl")
    el.set(qn("w:val"), str(level))
    pPr.append(el)

def add_h1(doc, text):
    p = doc.add_paragraph()
    try:
        p.style = doc.styles["Heading 1"]
    except Exception:
        pass
    r = p.add_run(text)
    set_font(r, cn="黑体", bold=True)
    set_spacing(p, before=14, after=7)
    outline(p, 0)
    return p

def add_h2(doc, text):
    p = doc.add_paragraph()
    try:
        p.style = doc.styles["Heading 2"]
    except Exception:
        pass
    r = p.add_run(text)
    set_font(r, cn="楷体_GB2312", bold=True)
    set_spacing(p, before=7, after=3)
    outline(p, 1)
    return p

def add_body(doc, text, indent=True):
    p = doc.add_paragraph()
    r = p.add_run(text)
    set_font(r)
    set_spacing(p)
    if indent:
        set_indent(p)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p

def add_bold_field(doc, label, value):
    p = doc.add_paragraph()
    r1 = p.add_run(f"{label}：")
    set_font(r1, bold=True)
    r2 = p.add_run(value)
    set_font(r2)
    set_spacing(p)
    set_indent(p)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p

def add_table(doc, headers, rows, widths=None, size=None):
    if size is None:
        size = 14 if len(headers) <= 4 else (12 if len(headers) <= 7 else 9)
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    if widths is None:
        ncol = len(headers)
        first_cm = 15.6 * (0.40 if ncol <= 5 else 0.22)
        rest_cm = (15.6 - first_cm) / max(ncol - 1, 1)
        widths = [Cm(first_cm)] + [Cm(rest_cm)] * (ncol - 1)
    t.autofit = False
    for ci, h in enumerate(headers):
        cell = t.rows[0].cells[ci]
        cell.width = widths[ci]
        p = cell.paragraphs[0]
        r = p.add_run(h)
        set_font(r, cn="黑体", size=Pt(size), bold=True)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        cell.vertical_alignment = 1  # center
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = t.rows[ri + 1].cells[ci]
            cell.width = widths[ci]
            p = cell.paragraphs[0]
            r = p.add_run(str(val))
            set_font(r, size=Pt(size))
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            cell.vertical_alignment = 1
    return t

def find_photo(md_dir, name):
    """Locate a photo near the Markdown file or in a conventional photos folder."""
    base = os.path.basename(name)
    candidates = []
    for d in [md_dir,
              os.path.join(md_dir, "photos"),
              os.path.join(md_dir, "images"),
              os.path.abspath(os.path.join(md_dir, "..", "photos")),
              os.path.abspath(os.path.join(md_dir, "..", "images")),
              *sorted(glob.glob(os.path.join(md_dir, "[0-9][0-9]-photos"))),
              *sorted(glob.glob(os.path.join(md_dir, "..", "[0-9][0-9]-photos")))]:
        candidates.append(os.path.join(d, name))
        candidates.append(os.path.join(d, base))
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None

def add_photo_block(doc, md_dir, src, alt):
    img = find_photo(md_dir, src)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(6)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    if img:
        r = p.add_run()
        try:
            r.add_picture(img, width=Cm(13))
        except Exception as exc:  # corrupted image file
            t = p.add_run(f"【待补充照片：{alt}（文件损坏）】")
            set_font(t, size=Pt(14), color=RGBColor(0xFF, 0x99, 0x00))
        return
    r = p.add_run(f"【待补充照片：{alt}】")
    set_font(r, size=Pt(14), color=RGBColor(0xFF, 0x99, 0x00))
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "6")
        b.set(qn("w:space"), "6")
        b.set(qn("w:color"), "FF9900")
        pBdr.append(b)
    pPr.append(pBdr)

def add_page_break(doc):
    p = doc.add_paragraph()
    r = p.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r._element.append(br)

def add_toc(doc):
    # 目录域。注意：不要在 separate 与 end 之间放占位文字——Word 更新域后
    # 该文字会残留在目录末尾，逐页核对时会被当成多余一行。
    p = doc.add_paragraph()
    r = p.add_run()
    set_font(r, size=Pt(12))
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-2" \\h \\z \\u '
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    r._element.append(fld_begin)
    r._element.append(instr)
    r._element.append(fld_sep)
    r._element.append(fld_end)

def cell_set(cell, text):
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        p.runs[0].font.bold = False
        p.runs[0].font.size = Pt(14)
    else:
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(14)
        rPr = r._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:eastAsia"), "仿宋_GB2312")

def create_generic_document():
    """Create a neutral, brand-free report base with compatible cover/history tables."""
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3.7)
    section.bottom_margin = Cm(3.5)
    section.left_margin = Cm(2.8)
    section.right_margin = Cm(2.6)

    cover = doc.add_table(rows=4, cols=3)
    cover.autofit = False
    cover_widths = [Cm(0.5), Cm(0.5), Cm(14.6)]
    for column, width in zip(cover.columns, cover_widths):
        column.width = width
    for row in cover.rows:
        for cell, width in zip(row.cells, cover_widths):
            cell.width = width
    title_cell = cover.rows[0].cells[2]
    p0 = title_cell.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = p0.add_run("文档标题")
    set_font(r0, cn="黑体", size=Pt(28), bold=True)
    p1 = title_cell.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p1.add_run("副标题")
    set_font(r1, cn="黑体", size=Pt(26), bold=True)

    info_cell = cover.rows[3].cells[2]
    info_p = info_cell.paragraphs[0]
    info_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ir = info_p.add_run("编制人员：待填写")
    set_font(ir, size=Pt(14))
    date_p = info_cell.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dr = date_p.add_run("编制日期：待填写")
    set_font(dr, size=Pt(14))

    add_page_break(doc)

    history = doc.add_table(rows=2, cols=7)
    history.style = "Table Grid"
    headers = ["文档版本", "变化状态", "使用状态", "修改简述", "修订人", "审核人", "修订日期"]
    values = ["V1.0", "C", "正常", "创建文档", "待填写", "待填写", "待填写"]
    for ci, (header, value) in enumerate(zip(headers, values)):
        hp = history.rows[0].cells[ci].paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hr = hp.add_run(header)
        set_font(hr, cn="黑体", size=Pt(10.5), bold=True)
        vp = history.rows[1].cells[ci].paragraphs[0]
        vp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        vr = vp.add_run(value)
        set_font(vr, size=Pt(10.5))
    return doc

# --- main ----------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("md_path")
    ap.add_argument("--template", default=None, help="optional compatible user-supplied .docx template")
    ap.add_argument("--out", default=None, help="override output file path")
    ap.add_argument("--overwrite", action="store_true", help="allow replacing an existing output file")
    args = ap.parse_args()

    md_path = os.path.abspath(args.md_path)
    md_dir = os.path.dirname(md_path)
    md_name = os.path.basename(md_path)
    doc_name = os.path.splitext(md_name)[0]

    with open(md_path, "r", encoding="utf-8") as f:
        md_text = f.read()

    fields = parse_header(md_text)
    product_name = fields.get("产品名称", doc_name)
    report_type = fields.get("报告类型", REPORT_TYPE)
    version = fields.get("版本号", "1.0")
    test_date_raw = fields.get("测试日期", "")
    location = fields.get("地点", "")
    personnel = fields.get("测试人员", "")
    environment = fields.get("环境条件", "")
    author = fields.get("编制人员") or personnel or "待填写"
    reviewer = fields.get("审核人员") or fields.get("审核人") or "待填写"

    try:
        d = datetime.datetime.strptime(test_date_raw, "%Y-%m-%d")
        test_date = d.strftime("%Y-%m-%d")
        cover_date = d.strftime("%Y/%m/%d")
    except Exception:
        test_date = test_date_raw
        cover_date = test_date_raw.replace("-", "/")

    # --- output location: same folder as the MD file (or --out override)
    base_name = doc_name
    if not re.search(rf"(?i)(?:^|[_\-\s])v{re.escape(version)}$", base_name):
        base_name = f"{base_name}_V{version}"
    out_path = os.path.join(md_dir, base_name + ".docx")
    if args.out:
        out_path = os.path.abspath(args.out)
    if os.path.exists(out_path) and not args.overwrite:
        ap.error(f"output exists: {out_path} (pass --overwrite to replace intentionally)")
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    if args.template:
        template = os.path.abspath(args.template)
        if not os.path.isfile(template):
            ap.error(f"template not found: {template}")
        if os.path.abspath(out_path) == template:
            ap.error("output path must differ from template path")
        shutil.copy2(template, out_path)
        doc = Document(out_path)
    else:
        doc = create_generic_document()

    # Cover title -------------------------------------------------------
    cover = doc.tables[0]
    prod_short = product_name.split("，")[0].split(",")[0].strip()
    # build line2 from remainder / report type
    base_wo_type = doc_name
    for suf in ("_V" + version, report_type):
        base_wo_type = base_wo_type.replace(suf, "")
    prod_no_space = re.sub(r"\s+", "", prod_short)
    base_no_space = re.sub(r"\s+", "", base_wo_type)
    issue = base_no_space.replace(prod_no_space, "") if prod_no_space and prod_no_space in base_no_space else ""
    line2 = (issue + report_type) if issue else report_type

    title_cell = cover.rows[0].cells[2]
    paras = [p for p in title_cell.paragraphs if p.runs]
    if len(paras) >= 2:
        paras[0].runs[0].text = prod_short
        paras[1].runs[0].text = line2
        # 副标题可能较长，压到 26pt 避免换行溢出
        paras[1].runs[0].font.size = Pt(26)

    info_cell = cover.rows[3].cells[2]
    for p in info_cell.paragraphs:
        for r in p.runs:
            if any(key in r.text for key in ("汇报人员", "编制人员", "编制人")):
                r.text = f"编制人员：{author}"
            elif any(key in r.text for key in ("汇报日期", "编制日期")):
                r.text = f"编制日期：{cover_date}"

    # Revision history ----------------------------------------------------
    vh = doc.tables[1]
    cell_set(vh.rows[1].cells[0], f"V{version}")
    cell_set(vh.rows[1].cells[1], "C")
    cell_set(vh.rows[1].cells[2], "正常")
    cell_set(vh.rows[1].cells[3], "创建文档")
    cell_set(vh.rows[1].cells[4], author)
    cell_set(vh.rows[1].cells[5], reviewer)
    cell_set(vh.rows[1].cells[6], test_date)

    # Strip original body after revision table ---------------------------
    body = doc.element.body
    vh_el = doc.tables[1]._tbl
    children = list(body)
    vh_idx = children.index(vh_el)
    for child in children[vh_idx + 1:]:
        tag = child.tag.split("}")[-1]
        if tag != "sectPr":
            body.remove(child)

    add_page_break(doc)
    # TOC page
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = tp.add_run("目  录")
    set_font(tr, cn="黑体", bold=True)
    set_spacing(tp, after=12)
    add_toc(doc)
    add_page_break(doc)

    # Chapter 1: overview info table -------------------------------------
    add_h1(doc, "一、概述")
    add_table(doc, ["项目", "内容"], [
        ["产品名称", product_name],
        ["报告类型", report_type],
        ["测试日期", test_date or "待填写"],
        ["地点", location or "待填写"],
        ["编制人员", author],
        ["审核人员", reviewer],
        ["环境条件", environment or "待填写"],
        ["文档版本", f"V{version}"],
    ])
    doc.add_paragraph()

    # Remaining chapters --------------------------------------------------
    chapters = split_sections(md_text)
    used_nums = set()
    for ch in chapters:
        mapped = map_chapter(ch["raw"])
        if not mapped:
            continue
        order, num, display = mapped
        used_nums.add(num)
        add_h1(doc, f"{num}、{display}")

        sub_idx = 0
        for blk in ch["blocks"]:
            if blk["kind"] == "sub":
                sub_idx += 1
                add_h2(doc, f"{order}.{sub_idx} {blk['title']}")
                for sb in blk["blocks"]:
                    if sb["kind"] in ("para", "num", "list"):
                        add_body(doc, sb["text"])
                    elif sb["kind"] == "pagebreak":
                        add_page_break(doc)
                    elif sb["kind"] == "table":
                        add_table(doc, sb["headers"], sb["rows"])
                    elif sb["kind"] == "bold":
                        add_bold_field(doc, sb["label"], sb["value"])
                    elif sb["kind"] == "image":
                        add_photo_block(doc, md_dir, sb["src"], sb["alt"])
                continue
            if blk["kind"] in ("para", "num", "list"):
                add_body(doc, blk["text"])
            elif blk["kind"] == "pagebreak":
                add_page_break(doc)
            elif blk["kind"] == "table":
                add_table(doc, blk["headers"], blk["rows"])
            elif blk["kind"] == "bold":
                add_bold_field(doc, blk["label"], blk["value"])
            elif blk["kind"] == "image":
                add_photo_block(doc, md_dir, blk["src"], blk["alt"])

    doc.save(out_path)
    print(f"Report saved: {out_path}")
    print(f"Product : {product_name}")
    print(f"Version : V{version}")
    print(f"Cover   : {prod_short} / {line2}")

if __name__ == "__main__":
    main()
