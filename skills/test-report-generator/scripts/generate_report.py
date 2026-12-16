# -*- coding: utf-8 -*-
"""Generate a Word problem-analysis report from a Markdown file.

Usage:
    python generate_report.py <input.md> [--out PATH] [--template PATH]
                              [--generic] [--overwrite]

By default, uses the bundled neutralized V1.6 report template under
``assets/``, which keeps the V1.6 layout (cover styling, revision table,
header rule, page numbering) without company names, logos, watermarks,
or staff details.

``--template`` is optional and only for user-supplied templates compatible
with this layout: table 0 is a cover table and table 1 is a 7-column
revision-history table with a header row and a data row. ``--generic``
builds a minimal plain document instead of using the bundled template.
"""
import argparse
import datetime
import glob
import os
import re
import shutil
import sys

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

for stream in (sys.stdout, sys.stderr):
    if hasattr(stream, "reconfigure"):
        stream.reconfigure(encoding="utf-8")

REPORT_TYPE = "问题说明报告"
BUNDLED_TEMPLATE = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "assets",
    "报告模板.docx",
)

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

def strip_numbering(title):
    s = title.strip()
    s = re.sub(r"^第[一二三四五六七八九十百0-9]+[章节]\s*", "", s)
    s = re.sub(r"^[一二三四五六七八九十]+[、.．]\s*", "", s)
    s = re.sub(r"^\d+(?:\.\d+)+\s*", "", s)
    s = re.sub(r"^\d+[.、]\s*", "", s)
    s = re.sub(r"^\d+\s+", "", s)
    return s.strip()

# --- docx helpers ---------------------------------------------------------
def set_font(run, cn="宋体", en="Times New Roman", size=Pt(12), bold=False, color=None):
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
    rFonts.set(qn("w:cs"), en)

def heading_has_numbering(doc, style_name):
    try:
        style = doc.styles[style_name]
    except KeyError:
        return False
    pPr = style.element.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:numPr")) is not None

def add_h1(doc, text):
    try:
        p = doc.add_paragraph(text, style="Heading 1")
    except KeyError:
        p = doc.add_paragraph()
        r = p.add_run(text)
        set_font(r, cn="黑体", size=Pt(18), bold=True)
    return p

def add_h2(doc, text):
    try:
        p = doc.add_paragraph(text, style="Heading 2")
    except KeyError:
        p = doc.add_paragraph()
        r = p.add_run(text)
        set_font(r, cn="黑体", size=Pt(16), bold=False)
    return p

def add_body(doc, text, indent=True):
    try:
        p = doc.add_paragraph(style="Normal")
    except KeyError:
        p = doc.add_paragraph()
    p.add_run(text)
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    return p

def add_bold_field(doc, label, value):
    try:
        p = doc.add_paragraph(style="Normal")
    except KeyError:
        p = doc.add_paragraph()
    r1 = p.add_run(f"{label}：")
    r1.font.bold = True
    r2 = p.add_run(value)
    return p

def set_cell_bottom_border(cell, sz="8"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcPr.append(borders)
    bottom = borders.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        borders.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "0")
    bottom.set(qn("w:color"), "000000")

def add_table(doc, headers, rows, widths=None, size=None):
    ncol = len(headers)
    if ncol == 0:
        return None
    if size is None:
        size = 10.5 if ncol <= 4 else (9 if ncol <= 6 else 8)
    total_twips = 8192
    if widths is None:
        weights = [1.0] * ncol
        if ncol >= 3:
            weights[0] = 0.6 if headers[0] in ("序号", "编号", "ID", "版本") else 1.45
            if any(k in headers[-1] for k in ("说明", "备注", "验证", "用途")):
                weights[-1] = 1.2
        col_twips = [int(total_twips * w / sum(weights)) for w in weights]
        col_twips[-1] += total_twips - sum(col_twips)
    else:
        col_twips = [int(w.twips) for w in widths]
        total_twips = sum(col_twips)

    t = doc.add_table(rows=1 + len(rows), cols=ncol)
    t.style = None
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False

    tblPr = t._tbl.tblPr
    for tag in ("w:tblBorders", "w:tblLayout", "w:tblCellMar", "w:tblW", "w:jc"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_twips))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tblPr.append(jc)
    borders = OxmlElement("w:tblBorders")
    for side, val, sz in [
        ("top", "single", "12"), ("left", "none", "0"), ("bottom", "single", "12"),
        ("right", "none", "0"), ("insideH", "none", "0"), ("insideV", "none", "0"),
    ]:
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), val)
        b.set(qn("w:sz"), sz)
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "000000" if val == "single" else "auto")
        borders.append(b)
    tblPr.append(borders)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    margins = OxmlElement("w:tblCellMar")
    for side, w in [("top", "0"), ("left", "108"), ("bottom", "0"), ("right", "108")]:
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:w"), w)
        e.set(qn("w:type"), "dxa")
        margins.append(e)
    tblPr.append(margins)

    grid = t._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc, w in zip(grid.findall(qn("w:gridCol")), col_twips):
            gc.set(qn("w:w"), str(w))

    def fill_row(row_idx, values, is_header):
        trPr = t.rows[row_idx]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if is_header:
            trPr.append(OxmlElement("w:tblHeader"))
        row_jc = OxmlElement("w:jc")
        row_jc.set(qn("w:val"), "center")
        trPr.append(row_jc)
        for ci in range(ncol):
            val = values[ci] if ci < len(values) else ""
            cell = t.cell(row_idx, ci)
            cell.width = Pt(col_twips[ci] / 20)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_header:
                set_cell_bottom_border(cell, sz="8")
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if is_header or len(str(val)) <= 20 else WD_ALIGN_PARAGRAPH.LEFT
            pf = p.paragraph_format
            pf.first_line_indent = Cm(0)
            pf.space_before = Pt(3)
            pf.space_after = Pt(3)
            pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
            r = p.add_run(str(val))
            set_font(r, cn="宋体", en="宋体", size=Pt(size), bold=is_header)

    fill_row(0, headers, True)
    for ri, row in enumerate(rows, 1):
        fill_row(ri, row, False)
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
    pf.space_after = Pt(3 if img and alt else 6)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf.first_line_indent = Cm(0)
    pf.keep_with_next = bool(img and alt)
    if img:
        r = p.add_run()
        try:
            r.add_picture(img, width=Cm(14.45))
        except Exception as exc:  # corrupted image file
            t = p.add_run(f"【待补充照片：{alt}（文件损坏）】")
            set_font(t, size=Pt(10.5), color=RGBColor(0xFF, 0x99, 0x00))
        else:
            if alt:
                cap = doc.add_paragraph()
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cpf = cap.paragraph_format
                cpf.first_line_indent = Cm(0)
                cpf.space_before = Pt(0)
                cpf.space_after = Pt(6)
                cpf.line_spacing_rule = WD_LINE_SPACING.SINGLE
                cr = cap.add_run(alt)
                set_font(cr, cn="宋体", en="宋体", size=Pt(10.5))
        return
    r = p.add_run(f"【待补充照片：{alt}】")
    set_font(r, size=Pt(10.5), color=RGBColor(0xFF, 0x99, 0x00))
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
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    r = p.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r._element.append(br)

def add_toc(doc):
    # 目录域。注意：不要在 separate 与 end 之间放占位文字——Word 更新域后
    # 该文字会残留在目录末尾，逐页核对时会被当成多余一行。
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pPr = p._p.get_or_add_pPr()
    ind = OxmlElement("w:ind")
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:firstLineChars"), "0")
    pPr.append(ind)
    r = p.add_run()
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin"); fld_begin.set(qn("w:dirty"), "true")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-2" \\h \\z \\u '
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    r._element.append(fld_begin)
    r._element.append(instr)
    r._element.append(fld_sep)
    r._element.append(fld_end)

def unique_cells(table):
    seen = set()
    for row in table.rows:
        for cell in row.cells:
            key = id(cell._tc)
            if key not in seen:
                seen.add(key)
                yield cell

def clear_cell_runs(cell):
    for p in cell.paragraphs:
        for r in p.runs:
            r.text = ""

def cell_set(cell, text):
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for extra in p.runs[1:]:
            extra._element.getparent().remove(extra._element)
    else:
        r = p.add_run(text)
        set_font(r, cn="宋体", en="宋体", size=Pt(10.5), bold=False)

def configure_generic_styles(doc):
    styles = [
        ("Normal", "宋体", 12, False, 3.5, 5.0, 1.5, True),
        ("Heading 1", "黑体", 18, True, 5.0, 5.0, 1.5, False),
        ("Heading 2", "黑体", 16, False, 2.5, 2.5, 1.5, False),
        ("Heading 3", "楷体_GB2312", 14, True, 2.5, 2.5, 1.5, False),
    ]
    for name, cn, size, bold, before, after, line, indent in styles:
        try:
            st = doc.styles[name]
        except KeyError:
            continue
        st.font.name = "Times New Roman"
        st.font.size = Pt(size)
        st.font.bold = bold
        st.font.color.rgb = RGBColor(0, 0, 0)
        rPr = st.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:ascii"), "Times New Roman")
        rFonts.set(qn("w:hAnsi"), "Times New Roman")
        rFonts.set(qn("w:eastAsia"), cn)
        pf = st.paragraph_format
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = line
        pf.first_line_indent = Cm(0.85) if indent else Cm(0)
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if indent else WD_ALIGN_PARAGRAPH.LEFT
        pf.keep_with_next = not indent

def create_generic_document():
    """Create a neutral, brand-free report base with compatible cover/history tables."""
    doc = Document()
    configure_generic_styles(doc)
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.5)

    cover = doc.add_table(rows=5, cols=3)
    cover.autofit = False
    cover_widths = [Cm(0.5), Cm(0.5), Cm(14.2)]
    for column, width in zip(cover.columns, cover_widths):
        column.width = width
    for row in cover.rows:
        for cell, width in zip(row.cells, cover_widths):
            cell.width = width
    title_cell = cover.rows[0].cells[2]
    p0 = title_cell.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r0 = p0.add_run("产品名称")
    set_font(r0, cn="黑体", size=Pt(32), bold=True, color=RGBColor(0x82, 0x4C, 0xBF))
    p1 = title_cell.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r1 = p1.add_run("全过程测试报告")
    set_font(r1, cn="黑体", size=Pt(32), bold=True, color=RGBColor(0x82, 0x4C, 0xBF))

    info_cell = cover.rows[3].cells[2]
    info_p = info_cell.paragraphs[0]
    info_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    ir = info_p.add_run("编制人员：待填写")
    set_font(ir, size=Pt(15))
    date_p = info_cell.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    dr = date_p.add_run("编制日期：待填写")
    set_font(dr, size=Pt(15))
    org_p = info_cell.add_paragraph()
    org_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    org_r = org_p.add_run("编制单位：待填写")
    set_font(org_r, size=Pt(15))

    add_page_break(doc)

    history = doc.add_table(rows=2, cols=7)
    history.style = None
    headers = ["版本", "变更", "状态", "修改简述", "修订人", "审核人", "修订日期"]
    values = ["V1.0", "C", "正常", "创建文档", "待填写", "待填写", "待填写"]
    for ci, (header, value) in enumerate(zip(headers, values)):
        hp = history.rows[0].cells[ci].paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hr = hp.add_run(header)
        set_font(hr, cn="宋体", en="宋体", size=Pt(10.5), bold=True)
        vp = history.rows[1].cells[ci].paragraphs[0]
        vp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        vr = vp.add_run(value)
        set_font(vr, cn="宋体", en="宋体", size=Pt(10.5))
    return doc

# --- main ----------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("md_path")
    ap.add_argument("--template", default=None, help="optional compatible user-supplied .docx template")
    ap.add_argument("--generic", action="store_true", help="ignore the bundled report template and use a minimal plain layout")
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
    organization = fields.get("编制单位") or fields.get("单位") or "待填写"

    try:
        d = datetime.datetime.strptime(test_date_raw, "%Y-%m-%d")
        test_date = d.strftime("%Y-%m-%d")
        cover_date = d.strftime("%Y/%m/%d")
    except Exception:
        test_date = test_date_raw
        cover_date = test_date_raw.replace("-", "/")
    if not cover_date:
        cover_date = "待填写"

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

    if args.template and args.generic:
        ap.error("--template and --generic cannot be used together")
    template = None
    if args.template:
        template = os.path.abspath(args.template)
        template_label = template
    elif not args.generic and os.path.isfile(BUNDLED_TEMPLATE):
        template = BUNDLED_TEMPLATE
        template_label = "bundled neutral report template"
    elif args.generic:
        template_label = "generic plain layout"
    else:
        ap.error(f"bundled template not found: {BUNDLED_TEMPLATE} (pass --generic to use the plain layout)")

    if template:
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
    subtitle = fields.get("副标题") or fields.get("报告副标题") or ""

    cover_cells = list(unique_cells(cover))
    title_cell = next(
        (c for c in cover_cells if any(k in c.text for k in ("产品名称", "文档标题", "全过程测试报告"))),
        cover.rows[0].cells[min(2, len(cover.rows[0].cells) - 1)],
    )
    title_paras = [p for p in title_cell.paragraphs if p.runs]
    if len(title_paras) == 1:
        runs = title_paras[0].runs
        if runs:
            runs[0].text = f"{prod_short}\n{line2}".strip()
            for extra in runs[1:]:
                extra._element.getparent().remove(extra._element)
    elif len(title_paras) >= 2:
        for para, text in ((title_paras[0], prod_short), (title_paras[1], line2)):
            para.runs[0].text = text
            for extra in para.runs[1:]:
                extra._element.getparent().remove(extra._element)
    elif title_paras:
        title_paras[0].runs[0].text = f"{prod_short} {line2}".strip()

    subtitle_cell = next(
        (c for c in cover_cells if c is not title_cell and any(k in c.text for k in ("功能、网络与道路性测试", "副标题"))),
        None,
    )
    if subtitle_cell is not None:
        for p in subtitle_cell.paragraphs:
            if p.runs:
                p.runs[0].text = subtitle
                for extra in p.runs[1:]:
                    extra._element.getparent().remove(extra._element)

    info_cell = next(
        (c for c in cover_cells if any(k in c.text for k in ("汇报人员", "编制人员", "汇报日期", "编制日期"))),
        cover.rows[min(3, len(cover.rows) - 1)].cells[min(2, len(cover.rows[0].cells) - 1)],
    )
    for p in info_cell.paragraphs:
        for r in p.runs:
            if any(key in r.text for key in ("汇报人员", "编制人员", "编制人")):
                r.text = f"编制人员：{author}"
            elif any(key in r.text for key in ("汇报日期", "编制日期")):
                r.text = f"编制日期：{cover_date}"

    for cell in cover_cells:
        for p in cell.paragraphs:
            for r in p.runs:
                if "编制单位" in r.text:
                    r.text = f"编制单位：{organization}"

    # Revision history ----------------------------------------------------
    vh = doc.tables[1]
    for row in vh.rows[1:]:
        for cell in row.cells:
            clear_cell_runs(cell)
    cell_set(vh.rows[1].cells[0], f"V{version}")
    cell_set(vh.rows[1].cells[1], "C")
    cell_set(vh.rows[1].cells[2], "正常")
    cell_set(vh.rows[1].cells[3], "创建文档")
    cell_set(vh.rows[1].cells[4], author)
    cell_set(vh.rows[1].cells[5], reviewer)
    cell_set(vh.rows[1].cells[6], test_date or "待填写")

    # Strip template TOC/body while keeping version-history notes (V1.6 layout)
    body = doc.element.body
    vh_el = doc.tables[1]._tbl
    children = list(body)
    vh_idx = children.index(vh_el)
    last_keep = vh_idx
    for i in range(vh_idx + 1, len(children)):
        txt = "".join(t.text or "" for t in children[i].iter(qn("w:t")))
        if "如果是多个审核人或进行多人评审" in txt:
            last_keep = i
    for child in children[last_keep + 1:]:
        tag = child.tag.split("}")[-1]
        if tag != "sectPr":
            body.remove(child)

    # TOC page (start on a new page; no extra blank paragraph)
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tp.paragraph_format.page_break_before = True
    tp.paragraph_format.first_line_indent = Cm(0)
    tp.paragraph_format.space_before = Pt(0)
    tp.paragraph_format.space_after = Pt(12)
    tp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    tr = tp.add_run("目  录")
    set_font(tr, cn="黑体", size=Pt(14), bold=True)
    add_toc(doc)

    # Chapters ------------------------------------------------------------
    chapters = split_sections(md_text)
    has_overview = bool(chapters) and any(
        key in strip_numbering(chapters[0]["raw"])
        for key in ("概述", "总体结论")
    )
    chapter_items = chapters if has_overview else [{"raw": "概述", "blocks": [], "_overview": True}] + chapters
    auto_h1 = heading_has_numbering(doc, "Heading 1")
    auto_h2 = heading_has_numbering(doc, "Heading 2")

    def render_blocks(blocks):
        for blk in blocks:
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

    for chapter_idx, ch in enumerate(chapter_items, 1):
        chapter_title = strip_numbering(ch["raw"])
        h1 = add_h1(doc, chapter_title if auto_h1 else f"{chapter_idx} {chapter_title}")
        h1.paragraph_format.page_break_before = True
        if ch.get("_overview"):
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
            continue

        sub_idx = 0
        remaining = []
        for blk in ch["blocks"]:
            if blk["kind"] == "sub":
                if remaining:
                    render_blocks(remaining)
                    remaining = []
                sub_idx += 1
                sub_title = strip_numbering(blk["title"])
                add_h2(doc, sub_title if auto_h2 else f"{chapter_idx}.{sub_idx} {sub_title}")
                render_blocks(blk["blocks"])
            else:
                remaining.append(blk)
        if remaining:
            render_blocks(remaining)

    doc.save(out_path)
    print(f"Report saved: {out_path}")
    print(f"Product : {product_name}")
    print(f"Version : V{version}")
    print(f"Cover   : {prod_short} / {line2}")
    print(f"Layout  : {template_label}")

if __name__ == "__main__":
    main()
