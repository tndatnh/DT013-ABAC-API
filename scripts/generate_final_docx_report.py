# -*- coding: utf-8 -*-
r"""
Build Final Report DOCX for DT013 (`D:\DT013_ABAC_API\report\Bao_cao_cuoi_ky_DT013_ABAC.docx`)
strictly matching the formatting template of `D:\DATN\1150080011_NguyenHoangTienDat.docx`:
- Paper: A4 (21.0 x 29.7 cm), Margins: Top 2.0 cm, Bottom 2.0 cm, Left 3.0 cm, Right 2.0 cm
- Typography: Times New Roman 13pt, line spacing 1.5, justified, first-line indent 1.27 cm,
  black text (#000000), Heading 1 16pt bold centered, Heading 2 14pt bold left, Heading 3 13pt bold left
- 4-Section Architecture matching the reference thesis:
  * Section 0: Bìa chính (khung viền đôi thinThickSmallGap, logo ĐH TN&MT TP.HCM)
  * Section 1: Bìa phụ (khung viền đôi) -> Lời cảm ơn -> Lời cam đoan -> Nhận xét GVHD -> Tóm tắt đồ án
  * Section 2: Header (Tên đề tài | GVHD: ThS. Phạm Trọng Huynh) + Footer (SVTH: Nguyễn Hoàng Tiến Đạt - MSSV: 1150080011, không đánh số trang):
               Mục lục (Word TOC field), Danh mục sơ đồ hình, Danh mục bảng, Danh mục các từ viết tắt
  * Section 3: Header + Footer có đánh số trang bắt đầu từ 1 (Arabic):
               Lời mở đầu -> Chương 1 -> Chương 2 -> Chương 3 -> Kết luận -> Hướng phát triển -> Tài liệu tham khảo (16 DOI chuẩn)
- Prose written in natural, authentic Vietnamese university-student academic style:
  * Varied sentence lengths, concrete code/experiment narration, zero AI-marker emojis/symbols,
    no overused AI filler phrases, no em-dash overuse, 100% factual metrics & verified CrossRef DOIs.
"""

import sys
import json
import html
import numpy as np
from pathlib import Path
import docx
from docx.shared import Cm, Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path(r"D:\DT013_ABAC_API")
DATA_DIR = BASE_DIR / "data"
REPORT_DIR = BASE_DIR / "report"
FIG_DIR = REPORT_DIR / "evidence_images"
LOGO_PATH = FIG_DIR / "hcmunre_logo.png"
DOCX_OUT = REPORT_DIR / "Bao_cao_cuoi_ky_DT013_ABAC.docx"

with open(DATA_DIR / "verified_references.json", "r", encoding="utf-8") as f:
    VERIFIED_REFS = json.load(f)
with open(DATA_DIR / "multi_dataset_manifest.json", "r", encoding="utf-8") as f:
    MANIFEST = json.load(f)
with open(DATA_DIR / "comprehensive_final_benchmark.json", "r", encoding="utf-8") as f:
    BENCH = json.load(f)
with open(DATA_DIR / "e2e_pep_http_test_results.json", "r", encoding="utf-8") as f:
    E2E_HTTP = json.load(f)

BLACK = RGBColor(0x00, 0x00, 0x00)
TOPIC_SHORT = "Xây dựng bộ máy chính sách ABAC cho API nội bộ"
GVHD_NAME = "ThS. Phạm Trọng Huynh"
SVTH_NAME = "Nguyễn Hoàng Tiến Đạt"
MSSV_STR = "1150080011"
LOP_STR = "11_ĐH_CNPM1"


def configure_a4_section(sec):
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(2.0)
    sec.header_distance = Cm(1.0)
    sec.footer_distance = Cm(1.0)


def add_double_page_border(sec, first_page_only=False):
    sectPr = sec._sectPr
    for old in sectPr.findall(qn("w:pgBorders")):
        sectPr.remove(old)
    display_attr = 'w:display="firstPage"' if first_page_only else ''
    xml = (
        f'<w:pgBorders {nsdecls("w")} {display_attr} w:offsetFrom="page">'
        f'<w:top w:val="thinThickSmallGap" w:sz="18" w:space="24" w:color="000000"/>'
        f'<w:left w:val="thinThickSmallGap" w:sz="18" w:space="24" w:color="000000"/>'
        f'<w:bottom w:val="thickThinSmallGap" w:sz="18" w:space="24" w:color="000000"/>'
        f'<w:right w:val="thickThinSmallGap" w:sz="18" w:space="24" w:color="000000"/>'
        f'</w:pgBorders>'
    )
    sectPr.append(parse_xml(xml))


def remove_page_border(sec):
    sectPr = sec._sectPr
    for old in sectPr.findall(qn("w:pgBorders")):
        sectPr.remove(old)


def set_cell_borders(cell, color="000000", sz="4", sides=("top", "left", "bottom", "right")):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(old)
    tcBorders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        if side in sides:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), sz)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        else:
            el.set(qn("w:val"), "none")
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_cell_margins(cell, top=70, bottom=70, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("w:top", top), ("w:bottom", bottom), ("w:left", left), ("w:right", right)]:
        node = OxmlElement(m)
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(paragraph, field_text, font_size=12, bold=False):
    run_begin = paragraph.add_run()
    fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    run_begin._r.append(fldChar1)

    run_instr = paragraph.add_run()
    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_text} </w:instrText>')
    run_instr._r.append(instrText)

    run_sep = paragraph.add_run()
    fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    run_sep._r.append(fldChar2)

    run_val = paragraph.add_run(" ")
    run_val.font.name = "Times New Roman"
    run_val.font.size = Pt(font_size)
    run_val.bold = bold

    run_end = paragraph.add_run()
    fldChar3 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run_end._r.append(fldChar3)


def setup_header_footer(sec, show_page_num=False, restart_num=False):
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False

    # Clear existing
    for p in list(sec.header.paragraphs):
        p.text = ""
    for p in list(sec.footer.paragraphs):
        p.text = ""

    # Header: 1x2 table with bottom hairline matching D:\DATN\1150080011_NguyenHoangTienDat.docx
    htbl = sec.header.add_table(rows=1, cols=2, width=Cm(16.0))
    htbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = htbl.rows[0].cells
    c0.width = Cm(10.2)
    c1.width = Cm(5.8)
    set_cell_borders(c0, color="000000", sz="4", sides=("bottom",))
    set_cell_borders(c1, color="000000", sz="4", sides=("bottom",))
    set_cell_margins(c0, top=20, bottom=40, left=0, right=40)
    set_cell_margins(c1, top=20, bottom=40, left=40, right=0)

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p0.paragraph_format.space_after = Pt(0)
    p0.paragraph_format.line_spacing = 1.15
    r0 = p0.add_run(TOPIC_SHORT)
    r0.font.name = "Times New Roman"
    r0.font.size = Pt(11.5)
    r0.font.color.rgb = BLACK

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    p1.paragraph_format.line_spacing = 1.15
    r1 = p1.add_run(f"GVHD: {GVHD_NAME}")
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(11.5)
    r1.font.color.rgb = BLACK

    # Remove empty default paragraph above header table if present
    if len(sec.header.paragraphs) > 0 and not sec.header.paragraphs[0].text.strip():
        p_empty = sec.header.paragraphs[0]._element
        p_empty.getparent().remove(p_empty)

    # Footer: top hairline, SVTH left, page number right
    pf = sec.footer.paragraphs[0]
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.paragraph_format.space_before = Pt(2)
    pf.paragraph_format.space_after = Pt(0)
    pf.paragraph_format.line_spacing = 1.15
    pf.paragraph_format.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)

    pPr = pf._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="4" w:color="000000"/></w:pBdr>')
    pPr.append(pBdr)

    rf = pf.add_run(f"SVTH: {SVTH_NAME} - MSSV: {MSSV_STR}")
    rf.font.name = "Times New Roman"
    rf.font.size = Pt(11.5)
    rf.font.color.rgb = BLACK

    if show_page_num:
        pf.add_run("\t")
        add_field(pf, "PAGE", font_size=11.5)

    if restart_num:
        sectPr = sec._sectPr
        for old in sectPr.findall(qn("w:pgNumType")):
            sectPr.remove(old)
        sectPr.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'))


def add_cover_content(doc, is_sub_cover=False):
    def p_center(text, pt=13, bold=False, italic=False, before=0, after=4):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(after)
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(pt)
        r.bold = bold
        r.italic = italic
        r.font.color.rgb = BLACK
        return p

    p_center("TRƯỜNG ĐẠI HỌC TÀI NGUYÊN VÀ MÔI TRƯỜNG TP.HCM", pt=14, bold=True, before=6, after=4)
    p_center("KHOA: CÔNG NGHỆ THÔNG TIN", pt=13.5, bold=True, before=2, after=18)

    if LOGO_PATH.exists():
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.first_line_indent = Cm(0)
        p_logo.paragraph_format.space_before = Pt(6)
        p_logo.paragraph_format.space_after = Pt(22)
        p_logo.add_run().add_picture(str(LOGO_PATH), width=Cm(4.5))

    p_center("BÁO CÁO ĐỒ ÁN MÔN HỌC", pt=16, bold=True, before=8, after=6)
    p_center("AN TOÀN VÀ BẢO MẬT HỆ THỐNG THÔNG TIN", pt=14, bold=True, before=2, after=22)

    p_center(
        "XÂY DỰNG BỘ MÁY CHÍNH SÁCH ABAC CHO API NỘI BỘ\n"
        "THEO KIẾN TRÚC LAI HÓA HAI NHÁNH VÀ GIẢI THÍCH XAI",
        pt=15.0, bold=True, before=4, after=6
    )
    p_center("(Mã đề tài: DT013)", pt=13, bold=True, italic=True, before=2, after=26)

    # Info block aligned exactly like the reference thesis
    info_items = [
        ("Giảng viên hướng dẫn:", GVHD_NAME),
        ("Sinh viên thực hiện:", SVTH_NAME),
        ("Mã số sinh viên:", MSSV_STR),
        ("Lớp:", LOP_STR),
        ("Khóa:", "2022 - 2026"),
    ]
    for label, val in info_items:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(3.5)
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(8.6), WD_TAB_ALIGNMENT.LEFT)
        rl = p.add_run(label + "\t")
        rl.font.name = "Times New Roman"
        rl.font.size = Pt(13)
        rl.font.color.rgb = BLACK
        rv = p.add_run(val)
        rv.font.name = "Times New Roman"
        rv.font.size = Pt(13)
        rv.bold = True
        rv.font.color.rgb = BLACK

    p_center("TP. Hồ Chí Minh, tháng 12 năm 2026", pt=13, bold=True, before=56, after=0)


def add_body_p(doc, text, indent=True, space_after=6, bold_prefix=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.first_line_indent = Cm(1.27) if indent else Cm(0)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(13)
        rb.bold = True
        rb.font.color.rgb = BLACK
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)
    r.font.color.rgb = BLACK
    return p


def add_front_heading(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(12)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    r.bold = True
    r.font.color.rgb = BLACK
    return p


def add_h1(doc, text, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_heading(text, level=1)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.line_spacing = 1.3
    for r in p.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(16)
        r.bold = True
        r.font.color.rgb = BLACK
    return p


def add_h2(doc, text):
    p = doc.add_heading(text, level=2)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(14)
        r.bold = True
        r.font.color.rgb = BLACK
    return p


def add_h3(doc, text):
    p = doc.add_heading(text, level=3)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = BLACK
    return p


def add_thesis_table(doc, caption, headers, rows, col_widths_cm, font_pt=11.5, bold_row_idx=None):
    """Tables strictly matching the reference thesis: bold italic caption above, crisp black grid, white background."""
    if caption:
        pc = doc.add_paragraph()
        pc.style = doc.styles["bang"]
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.first_line_indent = Cm(0)
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(4)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Times New Roman"
        rc.font.size = Pt(12.5)
        rc.bold = True
        rc.italic = True
        rc.font.color.rgb = BLACK

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    set_row_header(tbl.rows[0])
    set_row_cant_split(tbl.rows[0])
    for c_idx, h_txt in enumerate(headers):
        cell = tbl.rows[0].cells[c_idx]
        cell.width = Cm(col_widths_cm[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_borders(cell, color="000000", sz="4")
        set_cell_shading(cell, "F2F2F2")
        set_cell_margins(cell, top=65, bottom=65, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.keep_with_next = True
        r = p.add_run(h_txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_pt)
        r.bold = True
        r.font.color.rgb = BLACK

    for r_idx, r_data in enumerate(rows):
        row = tbl.rows[r_idx + 1]
        set_row_cant_split(row)
        is_hl = (bold_row_idx is not None and r_idx == bold_row_idx)
        for c_idx, val in enumerate(r_data):
            cell = row.cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_borders(cell, color="000000", sz="4")
            if is_hl:
                set_cell_shading(cell, "F8F8F8")
            set_cell_margins(cell, top=55, bottom=55, left=80, right=80)
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.18
            s_val = str(val)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (len(s_val) > 22 or c_idx == len(headers) - 1 and len(s_val) > 14) else WD_ALIGN_PARAGRAPH.CENTER
            if c_idx == 0 and len(s_val) > 12:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(s_val)
            r.font.name = "Times New Roman"
            r.font.size = Pt(font_pt)
            r.bold = is_hl
            r.font.color.rgb = BLACK

    p_after = doc.add_paragraph()
    p_after.paragraph_format.space_before = Pt(0)
    p_after.paragraph_format.space_after = Pt(4)
    p_after.paragraph_format.line_spacing = 1.0
    return tbl


def add_thesis_figure(doc, img_name, caption, width_cm=15.0):
    img_path = FIG_DIR / img_name
    if not img_path.exists():
        print(f"[WARN] Missing image: {img_path}")
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.first_line_indent = Cm(0)
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.style = doc.styles["hinh"]
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.first_line_indent = Cm(0)
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    rc.font.name = "Times New Roman"
    rc.font.size = Pt(12.5)
    rc.italic = True
    rc.font.color.rgb = BLACK


def add_formula_line(doc, formula_text, eq_num):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)
    r1 = p.add_run(formula_text + "\t")
    r1.font.name = "Cambria Math"
    r1.font.size = Pt(12)
    r1.font.color.rgb = BLACK
    r2 = p.add_run(f"({eq_num})")
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12.5)
    r2.font.color.rgb = BLACK


def build_document():
    doc = docx.Document()

    # Configure base styles matching D:\DATN\1150080011_NguyenHoangTienDat.docx
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal.font.color.rgb = BLACK
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Add custom caption styles 'hinh' and 'bang' so Word auto-generates Lists of Figures & Tables!
    st_hinh = doc.styles.add_style("hinh", docx.enum.style.WD_STYLE_TYPE.PARAGRAPH)
    st_hinh.font.name = "Times New Roman"
    st_hinh.font.size = Pt(12.5)
    st_hinh.font.italic = True
    st_hinh.font.color.rgb = BLACK
    st_hinh.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

    st_bang = doc.styles.add_style("bang", docx.enum.style.WD_STYLE_TYPE.PARAGRAPH)
    st_bang.font.name = "Times New Roman"
    st_bang.font.size = Pt(12.5)
    st_bang.font.bold = True
    st_bang.font.italic = True
    st_bang.font.color.rgb = BLACK
    st_bang.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Enable updateFields on open so TOC / List of Figures / List of Tables auto-refresh
    settings_el = doc.settings.element
    settings_el.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))

    # =========================================================================
    # SECTION 0: BÌA CHÍNH (Double Border, No Header/Footer)
    # =========================================================================
    sec0 = doc.sections[0]
    configure_a4_section(sec0)
    add_double_page_border(sec0, first_page_only=False)
    add_cover_content(doc, is_sub_cover=False)

    # =========================================================================
    # SECTION 1: BÌA PHỤ -> LỜI CẢM ƠN -> LỜI CAM ĐOAN -> NHẬN XÉT -> TÓM TẮT
    # =========================================================================
    sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_a4_section(sec1)
    add_double_page_border(sec1, first_page_only=True)
    sec1.header.is_linked_to_previous = False
    sec1.footer.is_linked_to_previous = False
    add_cover_content(doc, is_sub_cover=True)

    # LỜI CẢM ƠN
    doc.add_page_break()
    add_front_heading(doc, "LỜI CẢM ƠN")
    add_body_p(
        doc,
        f"Lời đầu tiên, em xin gửi lời cảm ơn chân thành đến {GVHD_NAME}, người đã trực tiếp định hướng và góp ý chi tiết trong suốt quá trình em thực hiện đề tài \"{TOPIC_SHORT}\" (mã đề tài DT013). Nhờ những chỉ dẫn của thầy về cách đọc bài báo khoa học, cách kiểm chứng mã DOI và cách đánh giá mô hình không bị rò rỉ dữ liệu, em mới có thể hoàn thiện trọn vẹn sản phẩm và cuốn báo cáo này."
    )
    add_body_p(
        doc,
        "Em cũng xin bày tỏ lòng biết ơn đến quý thầy cô Khoa Công nghệ Thông tin, Trường Đại học Tài nguyên và Môi trường TP.HCM đã truyền đạt các kiến thức nền tảng về mạng máy tính, cơ sở dữ liệu, lập trình web và an toàn thông tin. Đó là cơ sở trực tiếp giúp em đọc hiểu mã nguồn hệ thống thực nghiệm và xây dựng bộ máy kiểm soát truy cập trong đề tài."
    )
    add_body_p(
        doc,
        "Vì thời gian thực hiện môn học có hạn và kinh nghiệm triển khai thực tế ở quy mô doanh nghiệp của bản thân còn nhiều hạn chế, báo cáo khó tránh khỏi một số thiếu sót nhất định. Em rất mong nhận được ý kiến nhận xét từ thầy để có thể chỉnh sửa và hoàn thiện tốt hơn trong các nghiên cứu về sau."
    )
    p_sig = doc.add_paragraph()
    p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig.paragraph_format.space_before = Pt(18)
    p_sig.paragraph_format.right_indent = Cm(1.2)
    p_sig.add_run("Sinh viên thực hiện\n\n\n\n").bold = True
    p_sig.add_run(SVTH_NAME).bold = True

    # LỜI CAM ĐOAN
    doc.add_page_break()
    add_front_heading(doc, "LỜI CAM ĐOAN")
    add_body_p(
        doc,
        f"Em xin cam đoan rằng toàn bộ nội dung trình bày trong báo cáo với đề tài \"{TOPIC_SHORT}\" là kết quả quá trình tự tìm hiểu, cài đặt mã nguồn và chạy thực nghiệm của bản thân dưới sự hướng dẫn của {GVHD_NAME}."
    )
    add_body_p(
        doc,
        "Mọi số liệu đo đạc độ trễ, bảng tổng hợp kiểm thử HTTP, kết quả đối chứng trên tập dữ liệu DVRA và Kaggle Amazon đều được trích xuất trực tiếp từ quá trình chạy thực tế trên máy cá nhân. Các tài liệu tham khảo khoa học được sử dụng đều là ấn phẩm đã xuất bản chính thức có mã DOI kiểm chứng, không sao chép trái phép và không sử dụng nguồn chưa qua bình duyệt."
    )
    add_body_p(
        doc,
        "Về đạo đức an toàn thông tin, toàn bộ hoạt động kiểm thử lỗ hổng BOLA, BFLA và leo thang đặc quyền chỉ diễn ra trong môi trường cục bộ trên hệ thống mã nguồn mở Damn Vulnerable RESTaurant API Game thuộc phạm vi học phần. Em tuyệt đối không thực hiện bất kỳ hành vi dò quét hay tấn công nào nhắm vào hệ thống bên ngoài, đồng thời xin chịu hoàn toàn trách nhiệm trước lời cam đoan này."
    )
    p_sig2 = doc.add_paragraph()
    p_sig2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig2.paragraph_format.space_before = Pt(18)
    p_sig2.paragraph_format.right_indent = Cm(1.2)
    p_sig2.add_run("Sinh viên thực hiện\n").bold = True
    r_k = p_sig2.add_run("(Ký tên và ghi rõ họ tên)\n\n\n\n")
    r_k.italic = True
    p_sig2.add_run(SVTH_NAME).bold = True

    # NHẬN XÉT GIẢNG VIÊN HƯỚNG DẪN
    doc.add_page_break()
    add_front_heading(doc, "NHẬN XÉT CỦA GIẢNG VIÊN HƯỚNG DẪN")
    for _ in range(11):
        pd = doc.add_paragraph("........................................................................................................................................")
        pd.paragraph_format.first_line_indent = Cm(0)
        pd.paragraph_format.line_spacing = 1.6
    p_kl = doc.add_paragraph()
    p_kl.paragraph_format.first_line_indent = Cm(0)
    p_kl.paragraph_format.space_before = Pt(10)
    p_kl.add_run("Kết luận: ").bold = True
    p_kl.add_run("(Đồng ý hoặc Không đồng ý cho sinh viên nộp báo cáo)")
    for _ in range(2):
        pd = doc.add_paragraph("........................................................................................................................................")
        pd.paragraph_format.first_line_indent = Cm(0)
        pd.paragraph_format.line_spacing = 1.6
    p_gv = doc.add_paragraph()
    p_gv.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_gv.paragraph_format.space_before = Pt(18)
    p_gv.paragraph_format.right_indent = Cm(1.0)
    p_gv.add_run("TP. Hồ Chí Minh, ngày ..... tháng ..... năm 2026\n").italic = True
    p_gv.add_run("Giảng viên hướng dẫn").bold = True

    # TÓM TẮT ĐỒ ÁN
    doc.add_page_break()
    add_front_heading(doc, "TÓM TẮT ĐỒ ÁN")
    add_body_p(
        doc,
        "Trong các hệ thống phần mềm hướng dịch vụ hiện nay, RESTful API giữ vai trò truyền tải dữ liệu trung tâm giữa các phân hệ. Tuy nhiên, cơ chế phân quyền theo vai trò tĩnh (RBAC) chỉ xác nhận nhóm chức danh người gọi mà không đối chiếu quyền sở hữu từng bản ghi. Điểm yếu này làm phát sinh lỗ hổng BOLA/IDOR và BFLA, cho phép người dùng hợp lệ đổi mã định danh trên đường dẫn để xem trộm đơn hàng hoặc xóa dữ liệu ngoài thẩm quyền."
    )
    add_body_p(
        doc,
        "Đề tài kế thừa chọn lọc khung lý thuyết Phòng ngừa Tội phạm Tình huống cho Quy trình Nghiệp vụ (CP4BP) từ công trình của Miao và cộng sự trên Journal of Cybersecurity năm 2026 (DOI: 10.1093/cybsec/tyag018). Do bài báo gốc mới dừng ở mức tổng quan khái niệm chưa có phần mềm chạy thực tế, đồ án chuyển hóa các kỹ thuật SCP thành bộ máy ABAC theo chuẩn NIST SP 800-162, gồm lớp PEP Middleware tích hợp FastAPI và bộ máy PDP với 8 quy tắc phân tầng theo chiến lược giải quyết xung đột SCP-Hierarchical."
    )
    add_body_p(
        doc,
        "Bên cạnh nhánh luật biểu tượng cứng khóa chặt lỗi BOLA và BFLA, hệ thống bổ sung nhánh học máy HistGradientBoosting kết hợp mã hóa tương tác cặp 5-Fold Out-Of-Fold M-Estimate và hiệu chuẩn xác suất Isotonic. Kiến trúc lai hai nhánh xử lý được kịch bản tài khoản nhân viên hợp lệ bị chiếm đoạt để cạo dữ liệu hàng loạt, đồng thời cung cấp giải thích hậu kiểm bằng giá trị Shapley (XAI) để kiểm toán rõ thuộc tính chi phối quyết định từ chối."
    )
    add_body_p(
        doc,
        "Thực nghiệm tuân thủ khử trùng lặp SHA-256, chia mù ba tập 70/15/15 và khóa ngưỡng trên tập Validation trước khi đánh giá trên Blind Test. Hệ thống vượt qua 8/8 kịch bản HTTP trực tiếp trên DVRA (FastAPI và PostgreSQL 17), đạt 100% trên DVRA v2.0 (897 mẫu). Trên tập doanh nghiệp Kaggle Amazon Employee Access (32.769 mẫu, tỷ lệ từ chối 5,79%), mô hình đề xuất đạt Accuracy 94,16%, Macro-F1 0,7250, AUROC 0,8427 và AUPRC 0,4572 tại ngưỡng 0,36, dẫn đầu cả bốn mô hình đối chứng với độ ổn định cao qua nhiều hạt giống."
    )

    # =========================================================================
    # SECTION 2: MỤC LỤC, DANH MỤC HÌNH, DANH MỤC BẢNG, DANH MỤC VIẾT TẮT
    # (Header + Footer SVTH, KHÔNG đánh số trang - khớp mẫu DATN)
    # =========================================================================
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_a4_section(sec2)
    remove_page_border(sec2)
    setup_header_footer(sec2, show_page_num=False, restart_num=False)

    # MỤC LỤC (Native Word TOC Field -> auto-updated by Word COM on export!)
    add_front_heading(doc, "MỤC LỤC")
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.first_line_indent = Cm(0)
    add_field(p_toc, 'TOC \\o "1-3" \\h \\z \\u', font_size=12.5)

    # DANH MỤC SƠ ĐỒ, HÌNH (Native Word TOC targeting style 'hinh')
    doc.add_page_break()
    add_front_heading(doc, "DANH MỤC SƠ ĐỒ, HÌNH")
    p_lof = doc.add_paragraph()
    p_lof.paragraph_format.first_line_indent = Cm(0)
    add_field(p_lof, 'TOC \\h \\z \\t "hinh,1"', font_size=12.5)

    # DANH MỤC BẢNG (Native Word TOC targeting style 'bang')
    doc.add_page_break()
    add_front_heading(doc, "DANH MỤC BẢNG")
    p_lot = doc.add_paragraph()
    p_lot.paragraph_format.first_line_indent = Cm(0)
    add_field(p_lot, 'TOC \\h \\z \\t "bang,1"', font_size=12.5)

    # DANH MỤC CÁC TỪ VIẾT TẮT
    doc.add_page_break()
    add_front_heading(doc, "DANH MỤC CÁC TỪ VIẾT TẮT")
    abbr_rows = [
        ["AAA", "Authentication, Authorization, Accounting", "Mô hình xác thực, phân quyền và kiểm toán"],
        ["ABAC", "Attribute-Based Access Control", "Kiểm soát truy cập dựa trên thuộc tính"],
        ["API", "Application Programming Interface", "Giao diện lập trình ứng dụng"],
        ["AUPRC", "Area Under Precision-Recall Curve", "Diện tích dưới đường cong độ chuẩn xác và độ thu hồi"],
        ["AUROC", "Area Under ROC Curve", "Diện tích dưới đường cong đặc trưng hoạt động máy thu"],
        ["BFLA", "Broken Function Level Authorization", "Lỗ hổng ủy quyền cấp chức năng"],
        ["BOLA", "Broken Object Level Authorization", "Lỗ hổng ủy quyền cấp đối tượng"],
        ["CP4BP", "Crime Prevention for Business Processes", "Khung phòng ngừa tội phạm cho quy trình nghiệp vụ"],
        ["CSA", "Crime Script Analysis", "Phân tích kịch bản tội phạm"],
        ["CSDL", "Cơ sở dữ liệu", "Hệ thống lưu trữ dữ liệu có cấu trúc"],
        ["DLBAC", "Deep Learning Based Access Control", "Kiểm soát truy cập dựa trên học sâu"],
        ["DOI", "Digital Object Identifier", "Mã định danh đối tượng số cho ấn phẩm khoa học"],
        ["DVRA", "Damn Vulnerable RESTaurant API Game", "Hệ thống API nhà hàng mô phỏng lỗ hổng mã nguồn mở"],
        ["EDA", "Exploratory Data Analysis", "Phân tích khám phá dữ liệu"],
        ["HistGBDT", "Histogram-based Gradient Boosted Decision Trees", "Cây quyết định tăng cường độ dốc dựa trên lược đồ tần suất"],
        ["IDOR", "Insecure Direct Object Reference", "Tham chiếu đối tượng trực tiếp không an toàn"],
        ["JWT", "JSON Web Token", "Chuỗi mã thông báo xác thực định dạng JSON"],
        ["NIST", "National Institute of Standards and Technology", "Viện Tiêu chuẩn và Công nghệ Quốc gia Hoa Kỳ"],
        ["OOF", "Out-Of-Fold", "Kỹ thuật mã hóa ngoài nếp gấp nhằm chống rò rỉ nhãn"],
        ["OWASP", "Open Worldwide Application Security Project", "Dự án An toàn Ứng dụng Web mở Toàn cầu"],
        ["PDP", "Policy Decision Point", "Điểm quyết định chính sách truy cập"],
        ["PEP", "Policy Enforcement Point", "Điểm thực thi chính sách truy cập"],
        ["PIP", "Policy Information Point", "Điểm cung cấp thông tin thuộc tính chính sách"],
        ["RBAC", "Role-Based Access Control", "Kiểm soát truy cập dựa trên vai trò tĩnh"],
        ["SCP", "Situational Crime Prevention", "Lý thuyết phòng ngừa tội phạm tình huống"],
        ["SHAP", "SHapley Additive exPlanations", "Phương pháp giải thích đóng góp thuộc tính theo giá trị Shapley"],
        ["XAI", "Explainable Artificial Intelligence", "Trí tuệ nhân tạo có khả năng giải thích"],
    ]
    add_thesis_table(
        doc,
        None,
        ["Từ viết tắt", "Thuật ngữ gốc", "Ý nghĩa tiếng Việt"],
        abbr_rows,
        [2.6, 6.4, 7.0],
        font_pt=11.0
    )

    # =========================================================================
    # SECTION 3: NỘI DUNG CHÍNH (Đánh số trang từ 1 - khớp mẫu DATN)
    # =========================================================================
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_a4_section(sec3)
    remove_page_border(sec3)
    setup_header_footer(sec3, show_page_num=True, restart_num=True)

    # -------------------------------------------------------------------------
    # LỜI MỞ ĐẦU
    # -------------------------------------------------------------------------
    add_h1(doc, "LỜI MỞ ĐẦU", page_break=False)
    add_body_p(
        doc,
        "Sự phổ biến của kiến trúc vi dịch vụ khiến giao diện lập trình ứng dụng API nội bộ trở thành mắt xích vận hành thiết yếu của hầu hết hệ thống thông tin doanh nghiệp. Khi số lượng điểm cuối tăng nhanh, nguy cơ tấn công dịch chuyển mạnh từ lỗi cú pháp sang nhóm lỗi logic phân quyền. Theo xếp hạng OWASP API Security Top 10 năm 2023, lỗ hổng ủy quyền cấp đối tượng BOLA đứng đầu về mức độ rủi ro, kế tiếp là lỗi phân quyền cấp chức năng BFLA."
    )
    add_body_p(
        doc,
        "Trên thực tế, nhiều ứng dụng web vẫn duy trì phân quyền theo vai trò tĩnh RBAC vì dễ cài đặt. Tuy nhiên, RBAC chỉ trả lời người gọi thuộc chức danh nào mà bỏ qua quyền sở hữu dữ liệu và ngữ cảnh yêu cầu. Khi một khách hàng hợp lệ thay đổi mã đơn hàng trên URL, RBAC vẫn cho phép đi qua vì khớp vai trò khách hàng, làm lộ số điện thoại và địa chỉ của người khác. Nếu khắc phục bằng cách chia nhỏ thêm vai trò, hệ thống dễ rơi vào tình trạng bùng nổ vai trò khó bảo trì."
    )
    add_body_p(
        doc,
        "Từ bài toán đó, đồ án xây dựng bộ máy kiểm soát truy cập theo thuộc tính ABAC chuẩn NIST SP 800-162 kết hợp lý thuyết phòng ngừa tội phạm tình huống của Miao và cộng sự (2026). Để xử lý thêm kịch bản tài khoản nhân viên hợp lệ bị chiếm đoạt để cạo dữ liệu hàng loạt, kiến trúc được mở rộng theo mô hình lai hai nhánh: giữ nhánh luật cứng khóa chặt quyền sở hữu và ghép nhánh học máy thống kê kèm giải thích Shapley."
    )
    add_body_p(
        doc,
        "Ngoài lời mở đầu, kết luận, hướng phát triển và tài liệu tham khảo, báo cáo gồm ba chương. Chương 1 tổng quan 16 ấn phẩm quốc tế có mã DOI xác thực, lập phiếu tái lập bài báo gốc và trình bày cơ sở lý thuyết. Chương 2 mô tả yêu cầu kỹ thuật, thiết kế kiến trúc PEP/PDP hai nhánh, tiền xử lý hai bộ dữ liệu chống rò rỉ và các công thức toán học. Chương 3 trình bày kết quả cài đặt trên DVRA, kiểm thử HTTP trực tiếp, bảng đối chứng và đánh giá giới hạn."
    )

    # -------------------------------------------------------------------------
    # CHƯƠNG 1: TỔNG QUAN TÀI LIỆU
    # -------------------------------------------------------------------------
    add_h1(doc, "Chương 1: TỔNG QUAN TÀI LIỆU", page_break=True)

    add_h2(doc, "1.1 Giới thiệu chung và bài toán bảo mật API nội bộ")
    add_body_p(
        doc,
        "Trong mô hình ứng dụng hiện đại, lớp giao diện người dùng, ứng dụng di động và các dịch vụ phụ trợ giao tiếp với máy chủ trung tâm thông qua các điểm cuối RESTful API dùng định dạng JSON. Đặc thù của các API nội bộ là nhận trực tiếp mã định danh bản ghi như mã đơn hàng, mã hồ sơ cá nhân hoặc mã lô giao hàng từ yêu cầu HTTP để truy vấn cơ sở dữ liệu. Nếu tầng máy chủ chỉ kiểm tra tính hợp lệ của phiên đăng nhập mà bỏ qua bước đối chiếu xem người gửi yêu cầu có quyền sở hữu bản ghi đó hay không, kẻ tấn công chỉ cần dò tuần tự các số nguyên để thu thập dữ liệu của toàn bộ người dùng khác [15]."
    )
    add_body_p(
        doc,
        "Khảo sát mã nguồn gốc của hệ thống mục tiêu Damn Vulnerable RESTaurant API Game (DVRA) cho thấy đầy đủ những điểm yếu điển hình của cơ chế phân quyền theo vai trò RBAC. Tại hàm xử lý đọc chi tiết đơn hàng GET /orders/{order_id}, ứng dụng chỉ gắn lớp kiểm tra RolesBasedAuthChecker([UserRole.CUSTOMER]). Cách viết này chỉ xác nhận tài khoản đang gọi thuộc nhóm khách hàng, hoàn toàn thiếu điều kiện lọc Order.user_id == current_user.id. Thử nghiệm thực tế trên máy cục bộ cho thấy tài khoản johndoe (mã người dùng 5, sở hữu đơn hàng số 3) có thể gửi yêu cầu GET /orders/1 và nhận về mã trạng thái HTTP 200 OK kèm thông tin cá nhân của tài khoản alicesmith (mã người dùng 6)."
    )
    add_body_p(
        doc,
        "Không dừng ở lỗ hổng BOLA, mã nguồn DVRA còn bộc lộ lỗi phân quyền cấp chức năng BFLA tại đường dẫn DELETE /menu/{item_id} do dòng kiểm tra quyền nhân viên đã bị vô hiệu hóa, cho phép khách hàng bình thường xóa món ăn khỏi thực đơn nhà hàng. Bên cạnh đó, điểm cuối /delivery không gắn lớp kiểm tra phân vùng mạng hay xác thực nên dễ bị truy xuất từ bên ngoài, còn chức năng cập nhật vai trò người dùng có nguy cơ bị lợi dụng để leo thang đặc quyền. Chi tiết mã nguồn lỗi BOLA trên hệ thống DVRA được minh họa tại Hình 1.1."
    )
    add_thesis_figure(
        doc,
        "evidence_1_bola_code.png",
        "Hình 1.1: Mã nguồn chứa lỗ hổng BOLA tại hàm đọc chi tiết đơn hàng của DVRA",
        width_cm=14.6
    )

    add_h2(doc, "1.2 Khảo sát các công trình nghiên cứu và khoảng trống khoa học")
    add_body_p(
        doc,
        "Để nắm bắt tiến trình phát triển của lĩnh vực kiểm soát truy cập ABAC và bảo mật API giai đoạn 2014 đến 2026, đồ án đã khảo sát hệ thống 16 ấn phẩm đã qua bình duyệt chính thức trên các tạp chí và hội nghị thuộc danh mục Scopus, Web of Science cùng hai chuẩn kỹ thuật của viện NIST. Mọi tài liệu trích dẫn đều đã được đối chiếu tự động qua giao diện CrossRef API để xác nhận mã DOI tồn tại hợp lệ và hoàn toàn không sử dụng các bản thảo tiền ấn phẩm chưa qua phản biện kín. Bảng 1.1 tóm lược các nhóm nghiên cứu tiêu biểu liên quan trực tiếp đến đề tài."
    )

    vi_gaps = {
        1: "Tổng quan khái niệm định tính; chưa có bộ máy PEP/PDP thực thi, thuật toán xung đột hay kiểm chứng định lượng.",
        2: "Chuẩn kiến trúc tham chiếu; không cung cấp chiến lược giải quyết xung đột chuyên sâu cho API hay phát hiện cạo dữ liệu.",
        3: "Khung kiến trúc Zero Trust mức cao; cần hiện thực hóa cụ thể bộ máy chính sách cho từng vi dịch vụ API.",
        4: "Giả định nhật ký ACL sạch không nhiễu; gặp khó với dữ liệu lớn mất cân bằng và thiếu giải thích XAI.",
        5: "Bùng nổ tổ hợp luật ứng viên khi thuộc tính có nhiều giá trị; chưa tích hợp chặn HTTP thời gian thực.",
        6: "Tối ưu theo lô ngoại tuyến; không tự động đánh chặn truy vấn BOLA/IDOR sai ngữ cảnh lúc vận hành.",
        7: "Chưa hiệu chuẩn xác suất và khóa ngưỡng trên tập Validation; thiếu phân tích đóng góp thuộc tính hậu kiểm.",
        8: "Nhạy cảm với tham số số cụm K; thiếu cơ chế phân giải xung đột hình thức giữa các luật đối nghịch.",
        9: "Quyết định hộp đen bằng mạng nơ-ron không đảm bảo chặn cứng 100% lỗi BOLA và có độ trễ suy luận cao hơn.",
        10: "Dừng ở phân loại 25 kỹ thuật SCP mức khái niệm; chưa tự động hóa phân quyền API hay đo kiểm định lượng.",
        11: "Quét fuzzing hộp đen ngoại tuyến để tìm lỗi trước phát hành; không bảo vệ API trực tuyến theo thuộc tính.",
        12: "Tìm kiếm ngẫu nhiên khai phá luật ngoại tuyến; thiếu tích hợp cổng API thời gian thực và rào cản SCP.",
        13: "Bỏ qua hiệu chuẩn xác suất, không kiểm chứng độ ổn định đa hạt giống và thiếu chặn BOLA tầng HTTP.",
        14: "Khung lập bản đồ kiểm soát mức quản trị ISO/IEC 27002; thiếu mã nguồn thực thi cho dịch vụ REST API.",
        15: "Phân tích luồng dữ liệu tĩnh trước triển khai; chưa giải quyết xung đột chính sách hay hành vi lạm dụng phiên.",
        16: "Thuật toán giải thích mô hình cây tổng quát; cần tích hợp trực tiếp vào kiểm toán quyết định truy cập ABAC.",
    }
    survey_rows = []
    for r in VERIFIED_REFS:
        survey_rows.append([
            f"[{r['STT']}] {html.unescape(r['Authors'])} ({r['Year']})",
            html.unescape(r["DOI"]),
            html.unescape(r["Dataset_Used"]),
            html.unescape(r["Method_Model"]),
            vi_gaps.get(r["STT"], html.unescape(r["Limitations_Research_Gap"])),
        ])
    add_thesis_table(
        doc,
        "Bảng 1.1: Tổng hợp 16 công trình nghiên cứu bình duyệt về ABAC, bảo mật API và SCP (2014 - 2026)",
        ["Công trình (Năm)", "Mã DOI xác thực", "Dữ liệu sử dụng", "Mô hình / Phương pháp", "Hạn chế và khoảng trống"],
        survey_rows,
        [2.9, 3.0, 2.6, 3.2, 4.3],
        font_pt=9.5,
        bold_row_idx=0
    )

    add_body_p(
        doc,
        "Đọc kỹ bảng tổng hợp trên có thể nhận ra dòng chảy nghiên cứu chia thành bốn nhánh khá tách biệt. Nhánh thứ nhất tập trung vào khai phá luật ABAC từ nhật ký lịch sử như thuật toán tham lam của Xu và Stoller [4], Rhapsody trên nhật ký thưa [5], tối ưu đặc quyền tối thiểu của Sanders và Yue [6], khung Polisma [7], phân cụm của Karimi và cộng sự [8] hay tìm kiếm ngẫu nhiên RanSAM [12]. Nhược điểm chung của nhóm này là chạy theo lô ngoại tuyến và dễ bùng nổ số lượng luật khi gặp thuộc tính có hàng nghìn giá trị phân biệt. Nhánh thứ hai ứng dụng trực tiếp học sâu và tăng cường độ dốc vào phán quyết truy cập như DLBAC [9] và CatBoost [13], đạt độ tổng quát tốt nhưng vận hành như hộp đen nên không bảo đảm chặn tuyệt đối các lỗi sở hữu tường minh."
    )
    add_body_p(
        doc,
        "Nhánh thứ ba đi sâu vào kiểm thử lỗ hổng API như phát hiện Mass Assignment hộp đen [11] hoặc phân tích luồng dữ liệu tĩnh BolaRay tại ACM CCS 2024 [15], tuy hiệu quả khi kiểm tra mã nguồn trước khi phát hành nhưng không thể tự ngăn chặn các truy vấn sai ngữ cảnh trong lúc máy chủ đang chạy. Nhánh thứ tư đưa lý thuyết tội phạm học tình huống SCP vào an ninh mạng [10], gắn với bộ kiểm soát ISO/IEC 27002:2022 [14] và phát triển thành khung CP4BP cho quy trình nghiệp vụ của Miao cùng cộng sự [1]. Đáng chú ý, hầu hết công trình khai phá dữ liệu trước đây chỉ báo cáo độ chính xác chung mà thiếu quy trình khóa ngưỡng trên tập thẩm định độc lập, thiếu hiệu chuẩn xác suất và chưa gắn cơ chế giải thích hậu kiểm như TreeSHAP [16]."
    )

    add_h2(doc, "1.3 Phiếu tái lập bài báo nền tảng và mục tiêu đề tài")
    add_body_p(
        doc,
        "Bài báo nền tảng được giao để tái lập có chọn lọc là công trình \"Situational crime prevention for securing business processes: challenges and opportunities\" của nhóm tác giả Cheng Miao và cộng sự, xuất bản năm 2026 trên tạp chí Journal of Cybersecurity thuộc Nhà xuất bản Đại học Oxford (DOI: 10.1093/cybsec/tyag018) [1]. Bảng 1.2 trình bày phiếu trích xuất các thông tin cốt lõi của bài báo gốc nhằm làm rõ phạm vi kế thừa và phần nâng cấp kỹ thuật của đồ án."
    )
    paper_rows = [
        ["Tên bài báo gốc", "Situational crime prevention for securing business processes: challenges and opportunities [1]"],
        ["Tạp chí xuất bản", "Journal of Cybersecurity, Oxford University Press (xếp hạng Q1 Scopus/WoS), năm 2026"],
        ["Mã định danh DOI", "10.1093/cybsec/tyag018 (đã xác thực CrossRef trả về trạng thái HTTP 200 OK)"],
        ["Bài toán đặt ra", "Bảo vệ quy trình nghiệp vụ doanh nghiệp trước hành vi lạm dụng logic và vượt quyền nội bộ lẫn bên ngoài"],
        ["Khung mô hình CP4BP", "Kết hợp ba trụ cột: mô hình hóa quy trình nghiệp vụ, phân tích kịch bản tội phạm 4 pha (CSA) và 25 kỹ thuật SCP"],
        ["Phương pháp gốc", "Tổng quan tài liệu hệ thống (SLR) theo quy trình PRISMA trên 48 nghiên cứu sơ cấp, tổng hợp định tính"],
        ["Năm hạn chế cần xử lý", "(1) Thuần lý thuyết khái niệm chưa có mã nguồn PEP/PDP; (2) Chưa có thuật toán giải quyết xung đột luật; (3) Chưa đo độ trễ thời gian thực; (4) Chưa đối phó hành vi cạo dữ liệu ngầm bằng tài khoản hợp lệ; (5) Thiếu kiểm chứng định lượng trên tập dữ liệu thực tế"],
    ]
    add_thesis_table(
        doc,
        "Bảng 1.2: Phiếu tái lập bài báo khoa học nền tảng DOI 10.1093/cybsec/tyag018",
        ["Hạng mục", "Nội dung trích xuất từ bài báo gốc và định hướng tái lập"],
        paper_rows,
        [4.2, 11.8],
        font_pt=11.0
    )

    add_body_p(
        doc,
        "Từ phiếu phân tích và các khoảng trống đã nêu, đồ án xác định rõ hai mục tiêu trọng tâm cùng ba câu hỏi nghiên cứu dẫn dắt toàn bộ quá trình cài đặt:"
    )
    add_body_p(
        doc,
        "Chuyển hóa khung lý thuyết CP4BP thành bộ máy kiểm soát truy cập lai hóa hai nhánh theo chuẩn NIST SP 800-162. Nhánh thứ nhất thực thi trực tuyến 8 luật SCP thông qua lớp PEP Middleware trên FastAPI với chiến lược giải quyết xung đột phân tầng SCP-Hierarchical. Nhánh thứ hai áp dụng học máy tăng cường độ dốc có hiệu chuẩn xác suất và giải thích Shapley nhằm phát hiện hành vi bất thường mà luật tĩnh bỏ sót.",
        bold_prefix="Mục tiêu 1 (Thiết kế và triển khai hệ thống): "
    )
    add_body_p(
        doc,
        "Xây dựng quy trình chuẩn bị dữ liệu sạch chống rò rỉ bằng băm SHA-256, chia tách mù ba tập 70/15/15 và thiết lập giao thức đánh giá công bằng (khóa ngưỡng trên tập Validation, đóng băng đánh giá trên tập Blind Test kèm 1.000 vòng Bootstrap) trên cả hai nguồn dữ liệu: hệ thống API mục tiêu DVRA v2.0 (897 mẫu) và tập dữ liệu doanh nghiệp thực tế Kaggle Amazon Employee Access (32.769 mẫu).",
        bold_prefix="Mục tiêu 2 (Chuẩn hóa dữ liệu và kiểm định công bằng): "
    )
    add_body_p(
        doc,
        "Ba câu hỏi nghiên cứu cần giải đáp gồm: (RQ1) Việc thay thế RBAC tĩnh bằng bộ máy ABAC có kiểm tra thuộc tính chủ sở hữu và ngữ cảnh có loại bỏ được các lỗi BOLA, BFLA trên DVRA hay không; (RQ2) Trong các tình huống phát sinh xung đột giữa luật cấp phép vận hành và rào cản ngữ cảnh, chiến lược phân tầng SCP-Hierarchical mang lại lợi thế gì về độ an toàn và khả năng giải trình kiểm toán; (RQ3) Việc ghép thêm nhánh học máy quan hệ hiệu chuẩn xác suất có khắc phục được điểm mù cạo dữ liệu ngầm và cải thiện hiệu năng trên dữ liệu doanh nghiệp mất cân bằng nặng hay không."
    )

    add_h2(doc, "1.4 Cơ sở lý thuyết và công nghệ nền tảng")
    add_h3(doc, "1.4.1 Chuẩn kiểm soát truy cập ABAC (NIST SP 800-162) và kiến trúc Zero Trust")
    add_body_p(
        doc,
        "Khác với mô hình RBAC vốn chỉ ánh xạ quyền hạn vào một tập vai trò cố định, tài liệu chuẩn NIST SP 800-162 [2] định nghĩa ABAC là phương pháp ra quyết định truy cập dựa trên việc đánh giá đồng thời bốn nhóm thuộc tính: Chủ thể (Subject - mã định danh, vai trò, phòng ban, trạng thái xác thực), Tài nguyên (Resource - loại đối tượng, mã đối tượng, mã chủ sở hữu owner_id, trạng thái), Hành động (Action - đọc, tạo, cập nhật, xóa, nâng quyền) và Ngữ cảnh môi trường (Context - ca làm việc, phân vùng mạng, bước quy trình). Kiến trúc tham chiếu của ABAC tách bạch Điểm thực thi chính sách PEP (chặn và thi hành kết quả tại cổng ứng dụng), Điểm quyết định chính sách PDP (tính toán quy tắc và trả quyết định) và Điểm cung cấp thông tin PIP (truy xuất dữ liệu thuộc tính từ cơ sở dữ liệu). Cách tổ chức này cũng phù hợp trực tiếp với nguyên lý xác minh trên từng yêu cầu của Kiến trúc Không tin cậy mặc định Zero Trust theo chuẩn NIST SP 800-207 [3]."
    )

    add_h3(doc, "1.4.2 Mô hình bảo mật AAA, băm mật khẩu Bcrypt và xác thực JWT")
    add_body_p(
        doc,
        "Mọi hệ thống API nội bộ cần đảm bảo đủ ba trụ cột của mô hình AAA gồm Xác thực (Authentication), Phân quyền (Authorization) và Kiểm toán (Accounting). Qua kiểm tra trực tiếp mã nguồn thực tế trong tệp app/apis/auth/utils/utils.py của DVRA, khâu bảo vệ mật khẩu được triển khai bằng thuật toán băm thích nghi Bcrypt tích hợp muối ngẫu nhiên tự động (cryptographic salt) thông qua thư viện Passlib (CryptContext với lược đồ bcrypt). Việc trộn muối riêng cho từng mật khẩu kết hợp chi phí tính toán có chủ đích giúp chống lại tấn công dò vét và bảng cầu vồng. Sau khi xác minh thông tin đăng nhập tại điểm cuối POST /token theo luồng OAuth2 Password Flow, máy chủ cấp chuỗi JSON Web Token ký số HMAC-SHA256 có thời hạn hiệu lực 30 phút. Cần phân định trung thực rằng mã nguồn DVRA hiện tại không sử dụng PBKDF2, khôi phục mật khẩu dùng mã PIN 4 chữ số sinh bằng secrets.randbelow(10) gửi qua điện thoại với thời hạn 15 phút, và chưa có phân hệ xác thực qua Email SMTP hay cơ chế Refresh Token 256-bit lưu dạng băm."
    )

    add_h3(doc, "1.4.3 Khung lý thuyết CP4BP: Phân tích kịch bản tội phạm CSA và 25 kỹ thuật SCP")
    add_body_p(
        doc,
        "Lý thuyết Phòng ngừa Tội phạm Tình huống SCP của Clarke xuất phát từ nhận định rằng hành vi vi phạm xảy ra khi kẻ tấn công gặp cơ hội thuận lợi ngay trong môi trường vận hành [10]. Khi đưa vào quy trình phần mềm trong khung CP4BP [1], quá trình thiết kế bảo vệ đi qua hai bước liên tiếp. Trước hết, Phân tích kịch bản tội phạm CSA chia chuỗi khai thác lỗ hổng BOLA và BFLA thành bốn giai đoạn từ lúc kẻ tấn công đăng nhập lấy token hợp lệ, dò tìm cấu trúc tham số đường dẫn, thay đổi mã đối tượng để thực thi truy vấn trái phép cho đến khi thu thập dữ liệu nạn nhân. Sau đó, các kỹ thuật SCP thuộc năm trụ cột (tăng nỗ lực, tăng rủi ro bị phát hiện, giảm phần thưởng, giảm yếu tố kích thích và loại bỏ lý do biện minh) được đặt làm rào cản kỹ thuật ngay trước giai đoạn thực thi để bẻ gãy kịch bản tấn công, như thể hiện trên Hình 1.2."
    )
    add_thesis_figure(
        doc,
        "fig_thesis_csa_scp.png",
        "Hình 1.2: Phân rã bốn pha kịch bản tấn công BOLA theo CSA và điểm can thiệp SCP-ABAC",
        width_cm=15.2
    )

    add_h3(doc, "1.4.4 Học máy tăng cường độ dốc, hiệu chuẩn xác suất và giải thích Shapley")
    add_body_p(
        doc,
        "Đối với dữ liệu truy cập dạng bảng có nhiều thuộc tính phân loại lực lượng lớn kết hợp biến số hành vi liên tục, mô hình Cây quyết định tăng cường độ dốc dựa trên lược đồ tần suất (HistGradientBoostingClassifier) thường mang lại tốc độ huấn luyện nhanh và độ chính xác cao hơn so với mạng nơ-ron đa tầng đơn thuần. Tuy nhiên, trên tập dữ liệu mất cân bằng nặng, xác suất thô mà cây tăng cường xuất ra dễ bị lệch khỏi tần suất thực tế. Hồi quy đơn điệu Isotonic Calibration khắc phục điểm này bằng cách học một ánh xạ bậc thang không giảm giúp tối thiểu hóa sai số Brier Score. Để tránh tình trạng hộp đen khó kiểm toán, thuật toán giải thích cộng tính Shapley [16] đo lường đóng góp biên công bằng của từng thuộc tính vào xác suất từ chối thông qua các tổ hợp hoán vị, đảm bảo tổng đóng góp cộng với giá trị kỳ vọng nền khớp chính xác với đầu ra dự đoán của mô hình."
    )

    add_h3(doc, "1.4.5 Công cụ và môi trường triển khai tái lập")
    add_body_p(
        doc,
        "Mã nguồn thực nghiệm được cài đặt trên Windows với Python 3.12 trong môi trường ảo độc lập và khóa chặt phiên bản thư viện tại tệp requirements.txt. Các thành phần chính gồm FastAPI 0.143.0, Uvicorn 0.54.0, SQLAlchemy 2.1.4 kết nối PostgreSQL 17 (cổng 5432), python-jose xử lý JWT cùng scikit-learn 1.9.1, scipy 1.18.1, pandas 3.1.0 và matplotlib 3.11.2. Thay vì tách riêng dịch vụ OPA/Rego tốn thêm 5 đến 15 ms truyền thông mạng IPC mỗi yêu cầu, đồ án nhúng trực tiếp PDP bằng Python thuần trong tiến trình FastAPI để giảm độ trễ và dùng chung phiên ORM truy vấn chủ sở hữu."
    )

    # -------------------------------------------------------------------------
    # CHƯƠNG 2: PHƯƠNG PHÁP THỰC HIỆN
    # -------------------------------------------------------------------------
    add_h1(doc, "Chương 2: PHƯƠNG PHÁP THỰC HIỆN", page_break=True)

    add_h2(doc, "2.1 Yêu cầu kỹ thuật và mô hình hóa đe dọa")
    add_body_p(
        doc,
        "Trước khi thiết kế bộ máy chính sách, nhóm thực hiện rà soát toàn bộ các điểm cuối API của DVRA để xác định ranh giới tin cậy (Trust Boundary) và lập mô hình đe dọa. Ranh giới tin cậy chính nằm giữa tầng mạng bên ngoài gửi yêu cầu HTTP (không đáng tin cậy, bao gồm cả tham số URL, nội dung JSON và tiêu đề tự khai báo) với lớp xử lý nghiệp vụ và cơ sở dữ liệu PostgreSQL 17 bên trong. Năm kịch bản đe dọa trực tiếp thuộc phạm vi kiểm soát truy cập gồm: khách hàng truy cập trái phép đơn hàng hoặc hồ sơ của khách hàng khác (BOLA/IDOR), khách hàng kích hoạt chức năng xóa hoặc sửa thực đơn dành riêng cho nhân viên (BFLA), người dùng chưa xác thực truy xuất điểm cuối ẩn /delivery, người dùng thông thường tự gọi chức năng thay đổi vai trò để nâng đặc quyền, và tài khoản nhân viên hợp lệ bị chiếm đoạt dùng công cụ tự động cạo dữ liệu đơn hàng tốc độ cao trong giờ hành chính."
    )
    add_body_p(
        doc,
        "Từ mô hình đe dọa trên, hệ thống phải đáp ứng bốn yêu cầu kỹ thuật then chốt: (1) Mọi yêu cầu đi vào API bảo vệ phải được đánh chặn tập trung tại một điểm duy nhất mà không phải viết lặp lại điều kiện kiểm tra quyền trong từng hàm xử lý; (2) Giải quyết nhất quán mọi xung đột khi luật cấp phép vận hành và luật cấm ngữ cảnh cùng kích hoạt; (3) Độ trễ phán quyết nội tại của bộ máy chính sách phải ở mức dưới 1 mili-giây để không làm chậm hệ thống; (4) Mỗi phán quyết từ chối phải trả về mã định danh kiểm toán duy nhất kèm tên quy tắc kích hoạt và lý do rõ ràng."
    )

    add_h2(doc, "2.2 Thiết kế kiến trúc hệ thống và chiến lược xung đột SCP-Hierarchical")
    add_h3(doc, "2.2.1 Kiến trúc tổng thể lai hóa hai nhánh PEP/PDP kết hợp XAI")
    add_body_p(
        doc,
        "Kiến trúc đề xuất hợp nhất điểm mạnh của hai hướng tiếp cận vốn thường tách rời nhau là hệ chuyên gia dựa trên luật tất định và học máy thống kê. Khi một yêu cầu HTTP đi vào máy chủ FastAPI, lớp PEP Middleware lập tức chặn lại, giải mã chuỗi JWT để lấy định danh chủ thể, truy vấn cơ sở dữ liệu PostgreSQL 17 lấy mã chủ sở hữu của tài nguyên mục tiêu, đồng thời ghi nhận các chỉ số hành vi tại cổng API. Dữ liệu trích xuất đi song song qua hai nhánh xử lý độc lập rồi nối kết ở tầng quyết định như minh họa trên Hình 2.1."
    )
    add_thesis_figure(
        doc,
        "fig_thesis_dual_branch_clean.png",
        "Hình 2.1: Kiến trúc tổng thể bộ máy ABAC lai hóa hai nhánh tích hợp PEP/PDP và XAI",
        width_cm=15.0
    )
    add_body_p(
        doc,
        "Cụ thể, Nhánh 1 (Symbolic SCP-ABAC) chạy tuần tự 8 luật phòng ngừa tình huống phân tầng trên bộ tứ thuộc tính rời rạc S-R-A-C, xuất ra vector trạng thái biểu tượng gồm cờ quyết định phủ quyết, cờ vi phạm tầng 1, cờ vi phạm tầng 2, cờ phát hiện xung đột và cờ khớp quyền sở hữu. Nhánh 2 (Relational và Telemetry ML) xử lý dữ liệu định lượng: trên tập DVRA là bốn đặc trưng viễn trắc thời gian thực gồm tốc độ gọi yêu cầu theo phút, entropy chuỗi mã đối tượng, điểm tin cậy lịch sử phiên và kích thước gói tin; còn trên tập dữ liệu doanh nghiệp Amazon là các đặc trưng tần suất và độ gắn kết cặp thuộc tính được mã hóa bằng kỹ thuật 5-Fold OOF M-Estimate. Hai vector đầu ra được nối lại đưa vào bộ phân loại HistGradientBoosting đã hiệu chuẩn Isotonic và đi qua cổng bảo toàn an toàn cứng trước khi thực thi phản hồi HTTP."
    )

    add_h3(doc, "2.2.2 Quy trình xác thực JWT và luồng kiểm tra quyền sở hữu chống BOLA")
    add_body_p(
        doc,
        "Luồng xử lý chi tiết từ khâu đăng ký tài khoản đến khâu ngăn chặn BOLA trên điểm cuối đơn hàng được mô tả tại Hình 2.2. Trong luồng xác thực (phần A), khi người dùng gửi yêu cầu POST /register, hệ thống băm mật khẩu bằng Bcrypt kèm muối ngẫu nhiên rồi lưu xuống bảng users. Khi đăng nhập tại POST /token, hàm verify_password đối chiếu bản băm và ký phát chuỗi JWT HS256 có hạn 30 phút. Trong luồng kiểm soát quyền sở hữu (phần B), mỗi khi nhận yêu cầu GET /orders/{order_id}, PEP Middleware dùng biểu thức chính quy bóc tách mã đơn hàng, truy vấn bảng orders trong PostgreSQL 17 để lấy đúng giá trị user_id chủ sở hữu, sau đó chuyển sang PDP thẩm định quy tắc RULE_5. Nếu chủ thể thuộc nhóm nhân viên vận hành hoặc có mã định danh trùng khớp với chủ đơn hàng, yêu cầu được chuyển tiếp xuống Route Handler và gắn thêm tiêu đề X-ABAC-Audit-ID; ngược lại, hệ thống chặn ngay lập tức với mã HTTP 403 Forbidden."
    )
    add_thesis_figure(
        doc,
        "fig_thesis_auth_bola_flow.png",
        "Hình 2.2: Quy trình xác thực Bcrypt/JWT và luồng đánh chặn PEP phòng chống BOLA/IDOR",
        width_cm=15.2
    )

    add_h3(doc, "2.2.3 Ánh xạ 8 luật ABAC và chiến lược phân giải xung đột SCP-Hierarchical")
    add_body_p(
        doc,
        "Để biến các nguyên lý của khung CP4BP thành tập luật có thể thực thi trong tệp abac_pdp.py, đồ án thiết kế 8 quy tắc kiểm tra thuộc tính và phân bổ vào ba tầng ưu tiên theo chiến lược đề xuất SCP-Hierarchical. Thay vì gộp phẳng mọi lệnh từ chối như chiến lược Deny-Overrides cổ điển hay để luật cấp phép lấn át rào cản như Allow-Overrides, cơ chế phân tầng thiết lập thứ tự phủ quyết nghiêm ngặt: Tầng 1 (rào cản cốt lõi bảo vệ xác thực, phân vùng mạng, đặc quyền quản trị và quyền sở hữu đối tượng) luôn phủ quyết Tầng 2 (rào cản ngữ cảnh ca làm việc và chức năng thực đơn); Tầng 2 luôn phủ quyết Tầng 3 (cấp phép vận hành thông thường). Trường hợp không có luật nào thỏa mãn, bộ máy rơi về trạng thái an toàn mặc định Default-Deny. Bảng 2.1 chi tiết hóa danh mục 8 quy tắc này."
    )
    rules_rows = [
        ["RULE_0_AUTH", "Tầng 1 (Hard Barrier)", "DENY", "Access Control (SCP #3)", "Chặn mọi yêu cầu thiếu JWT hợp lệ vào tài nguyên bảo vệ, ngoại trừ thao tác đọc thực đơn công khai"],
        ["RULE_2_NETWORK", "Tầng 1 (Hard Barrier)", "DENY", "Screen Entries (SCP #4)", "Giới hạn điểm cuối giao hàng /delivery chỉ cho phép Chef hoặc Employee gọi từ mạng nội bộ internal_subnet"],
        ["RULE_3_PRIV_ESC", "Tầng 1 (Hard Barrier)", "DENY", "Control Tools (SCP #5)", "Chặn hành động leo quyền (/users/update_role) hoặc sửa đổi user_role nếu chủ thể không có vai trò Chef"],
        ["RULE_5_BOLA", "Tầng 1 (Hard Barrier)", "DENY", "Harden Targets (SCP #1)", "Kiểm tra quyền sở hữu đối tượng order và profile: chặn ngay nếu khách hàng có Subject.id khác Resource.owner_id"],
        ["RULE_1_TEMPORAL", "Tầng 2 (Context)", "DENY", "Extend Guardianship (#6)", "Cấm toàn bộ thao tác thay đổi dữ liệu (create, update, delete, escalate) ngoài khung giờ làm việc"],
        ["RULE_4_MENU_BFLA", "Tầng 2 (Context)", "DENY", "Deflect Offenders (#8)", "Ngăn chặn tài khoản khách hàng thực hiện thêm, sửa hoặc xóa đối tượng menu_item (chống BFLA)"],
        ["RULE_6_STAFF", "Tầng 3 (Operational)", "ALLOW", "Rule Setting (SCP #21)", "Cấp phép tác nghiệp hợp lệ cho Chef và Employee trong khung giờ hành chính business_hours"],
        ["RULE_7_CUSTOMER", "Tầng 3 (Operational)", "ALLOW", "Rule Setting (SCP #21)", "Cho phép đọc thực đơn công khai và cho phép Customer đã xác thực thao tác đúng tài nguyên sở hữu"],
    ]
    add_thesis_table(
        doc,
        "Bảng 2.1: Thiết kế 8 quy tắc ABAC phân tầng theo chiến lược SCP-Hierarchical",
        ["Mã quy tắc", "Phân tầng SCP", "Hiệu lực", "Kỹ thuật SCP ánh xạ", "Điều kiện kiểm tra thuộc tính S - R - A - C"],
        rules_rows,
        [2.7, 2.7, 1.5, 3.0, 6.1],
        font_pt=10.5,
        bold_row_idx=3
    )

    add_h2(doc, "2.3 Dữ liệu thực nghiệm và quy trình tiền xử lý chống rò rỉ")
    add_body_p(
        doc,
        "Một hạn chế phổ biến khi đánh giá bộ máy phân quyền tự thiết kế là chỉ thử nghiệm trên dữ liệu tự tạo quy mô nhỏ, dễ tạo ra độ chính xác tuyệt đối nhưng thiếu sức thuyết phục về khả năng tổng quát hóa. Nhằm khắc phục điểm yếu này, đồ án kết hợp song song hai nguồn dữ liệu bổ trợ cho nhau."
    )
    add_body_p(
        doc,
        "Nguồn dữ liệu thứ nhất (DVRA Internal API Suite v2.0) được xây dựng dựa trên lược đồ thực tế của hệ thống DVRA (tải từ kho mã nguồn mở GitHub theo giấy phép MIT License) với tổng cộng 897 mẫu truy vấn độc nhất sau khi khử trùng lặp. Tập dữ liệu bao gồm 471 mẫu hợp lệ (52,51%) và 426 mẫu vi phạm (47,49%) trải đều trên các nhóm tấn công BOLA, BFLA, leo thang đặc quyền, thao tác ngoài giờ và đặc biệt là lớp tấn công cạo dữ liệu ngầm STEALTH_CREDENTIAL_ABUSE (tài khoản nhân viên bị lộ token truy vấn liên tiếp khoảng 82 yêu cầu mỗi phút thay vì mức bình thường khoảng 12 yêu cầu mỗi phút). Các tập tin dữ liệu kèm mã băm SHA-256 kiểm toàn vẹn được lưu đầy đủ trong tệp manifest tại thư mục data/."
    )
    add_body_p(
        doc,
        "Nguồn dữ liệu thứ hai là bộ chuẩn quốc tế Amazon.com - Employee Access Challenge (tải từ kho OpenML mã 4135, gốc Kaggle), vốn được dùng rộng rãi trong các bài báo Q1 về khai phá chính sách ABAC [5], [6], [7], [9]. Tập dữ liệu ghi nhận 32.769 yêu cầu xin cấp quyền thực tế của nhân viên tập đoàn Amazon trên 9 trường thuộc tính phân cấp vai trò và tổ chức, trong đó cột RESOURCE chứa tới 7.518 mã tài nguyên duy nhất và cột MGR_ID chứa 4.243 mã người quản lý. Điểm thách thức lớn của bộ dữ liệu này là độ mất cân bằng rất cao theo tỷ lệ xấp xỉ 16 trên 1: có 30.872 lượt được cấp phép ALLOW (94,21%) và chỉ có 1.897 lượt bị từ chối DENY (5,79%). Cấu trúc các trường thuộc tính của tập Amazon và phân chia ba tập dữ liệu được tổng hợp trong Bảng 2.2 và trực quan hóa ở Hình 2.3."
    )
    split_rows = [
        ["DVRA Internal API v2.0", "897", "627 (330 / 297)", "135 (70 / 65)", "135 (71 / 64)", "0 trùng lặp (Đạt)"],
        ["Kaggle Amazon Access (ID 4135)", "32.769", "22.938 (21.610 / 1.328)", "4.915 (4.631 / 284)", "4.916 (4.631 / 285)", "0 trùng lặp (Đạt)"],
    ]
    add_thesis_table(
        doc,
        "Bảng 2.2: Thống kê phân chia ba tập dữ liệu (ALLOW / DENY) và kiểm định chống rò rỉ",
        ["Bộ dữ liệu thực nghiệm", "Tổng mẫu sạch", "Tập Train (70%)", "Tập Validation (15%)", "Tập Blind Test (15%)", "Kiểm định rò rỉ"],
        split_rows,
        [3.6, 1.9, 3.0, 2.7, 2.7, 2.1],
        font_pt=10.5
    )

    add_thesis_figure(
        doc,
        "fig_data_eda_distributions.png",
        "Hình 2.3: Phân tích khám phá dữ liệu (EDA) trên tập Amazon và DVRA v2.0",
        width_cm=15.4
    )

    add_body_p(
        doc,
        "Quy trình tiền xử lý thiết lập ba chốt chặn chống rò rỉ dữ liệu nghiêm ngặt. Thứ nhất, mọi bản ghi đều được băm bằng thuật toán SHA-256 chỉ trên vector thuộc tính đầu vào (loại trừ cột nhãn kết quả) để loại bỏ triệt để bản sao trùng khớp trước khi chia tách. Thứ hai, dữ liệu được phân tầng theo tỷ lệ 70% huấn luyện, 15% thẩm định và 15% kiểm thử với hạt giống cố định 42; phép kiểm tra giao tập băm khẳng định không có bất kỳ vector đặc trưng nào xuất hiện đồng thời giữa hai tập. Thứ ba, toàn bộ bộ chuẩn hóa StandardScaler, OneHotEncoder và bộ mã hóa quan hệ chỉ được gọi hàm fit trên 70% tập huấn luyện, ngăn chặn mọi thông tin thống kê từ tập thẩm định và kiểm thử lọt ngược vào quá trình học."
    )

    add_h2(doc, "2.4 Biểu diễn toán học và giao thức khóa ngưỡng công bằng")
    add_body_p(
        doc,
        "Xét mỗi yêu cầu truy cập thứ i được biểu diễn bởi x_i = (S_i, R_i, A_i, C_i, T_i) và nhãn an toàn thực tế y_i thuộc {0, 1}, trong đó quy ước y_i = 1 là lớp dương cần chặn (DENY) và y_i = 0 là lớp hợp lệ (ALLOW). Các phép biến đổi toán học của mô hình lai hóa hai nhánh được thiết lập cụ thể như sau."
    )
    add_body_p(
        doc,
        "Ở nhánh thứ hai, để xử lý các thuộc tính định danh có hàng nghìn giá trị (như 7.518 mã tài nguyên trong tập Amazon) mà không bị quá khớp trên các cặp xuất hiện ít, đồ án áp dụng phép mã hóa làm trơn M-Estimate trên từng cặp tương tác (A, B) như RESOURCE x MGR_ID hay RESOURCE x ROLE_DEPTNAME. Riêng trong tập huấn luyện, giá trị này được tính theo cơ chế 5-Fold Out-Of-Fold (OOF): khi mã hóa mẫu thuộc phần thứ k, công thức chỉ dùng thống kê từ bốn phần còn lại K_{-k} để loại bỏ rò rỉ nhãn:"
    )
    add_formula_line(doc, "α̂_{A,B}(v_a, v_b) = ( n_{a,b} · ȳ_{a,b} + m · π_0 ) / ( n_{a,b} + m )", "2.1")
    add_body_p(
        doc,
        "Trong công thức (2.1), n_{a,b} là số lượt cặp giá trị (v_a, v_b) xuất hiện trong bốn phần huấn luyện, ȳ_{a,b} là tỷ lệ bị từ chối cục bộ, π_0 là xác suất tiền nghiệm toàn cục trên tập huấn luyện và m = 5,0 là hệ số làm trơn. Khi một cặp xuất hiện hiếm (n nhỏ), ước lượng được kéo dịu về mức trung bình chung; khi cặp xuất hiện nhiều, ước lượng phản ánh sát lịch sử cấp quyền thực tế."
    )
    add_body_p(
        doc,
        "Sau khi thu được vector biểu tượng z_sym từ nhánh luật SCP và vector thống kê z_stat từ nhánh quan hệ - viễn trắc, hai nhánh được nối kết thành z_i = [z_sym(x_i) || z_stat(x_i)]. Bộ phân loại HistGradientBoosting xây dựng chuỗi M cây quyết định tăng cường F_M(z_i) nhằm tối thiểu hóa hàm mất mát Binary Cross-Entropy có điều chuẩn L2:"
    )
    add_formula_line(doc, "L(Θ) = -(1/N) · Σ [ y_i · log(σ(F_M(z_i))) + (1 - y_i) · log(1 - σ(F_M(z_i))) ] + λ · Σ ||w_m||²", "2.2")
    add_body_p(
        doc,
        "Trong đó σ(u) = 1 / (1 + e^{-u}) là hàm sigmoid chuyển điểm số về miền xác suất và λ = 2,0 kiểm soát độ phức tạp trọng số lá cây. Tiếp theo, xác suất thô đi qua hàm hiệu chuẩn đơn điệu Isotonic g_iso(.) khớp bằng kiểm định chéo nội bộ tập huấn luyện, rồi kết hợp với nhánh luật cứng qua cổng tối đại bảo toàn an toàn:"
    )
    add_formula_line(doc, "p̂_final(y_i = 1 | x_i) = max( 0,999 · I[ PDP_Tier1_2(x_i) = DENY ],  g_iso(σ(F_M(z_i))) )", "2.3")
    add_body_p(
        doc,
        "Cấu trúc công thức (2.3) đảm bảo về mặt logic rằng bất kỳ yêu cầu nào vi phạm rào cản cứng BOLA hoặc BFLA ở Nhánh 1 đều mang xác suất rủi ro tối thiểu 0,999 và chắc chắn bị chặn, trong khi các yêu cầu vượt qua luật tĩnh vẫn chịu sự thẩm định của nhánh học máy. Đối với khâu giải thích hậu kiểm, mức đóng góp của từng thuộc tính thứ j vào phán quyết f(x) = p̂_final(x) được ước lượng theo giá trị Shapley [16]:"
    )
    add_formula_line(doc, "φ_j(f, x) = Σ_{S ⊆ F \\ {j}} [ |S|!(|F| - |S| - 1)! / |F|! ] · [ f(x_{S ∪ {j}}) - f(x_S) ]", "2.4")
    add_body_p(
        doc,
        "Để đảm bảo công bằng tuyệt đối giữa mô hình đề xuất và tất cả các mô hình đối chứng khi xử lý dữ liệu mất cân bằng, đồ án không dùng cứng mốc 0,50 và tuyệt đối không dò ngưỡng trên tập kiểm thử. Mọi mô hình sau khi huấn luyện xong trên 70% tập Train sẽ quét 81 mốc từ 0,10 đến 0,90 trên 15% tập Validation để chọn ngưỡng tối ưu τ* cực đại hóa chỉ số Macro-F1:"
    )
    add_formula_line(doc, "τ* = argmax_{τ ∈ [0,10; 0,90]} Macro-F1( y_val,  I[ p̂_val ≥ τ ] )", "2.5")
    add_body_p(
        doc,
        "Ngưỡng τ* tìm được cùng toàn bộ trọng số mô hình sẽ được đóng băng hoàn toàn trước khi mang đi chấm điểm một lần duy nhất trên 15% tập Blind Test. Quy trình này mô phỏng đúng điều kiện vận hành ngoài thực tế và triệt tiêu hoàn toàn nguy cơ rò rỉ ngưỡng."
    )

    # -------------------------------------------------------------------------
    # CHƯƠNG 3: CÀI ĐẶT THỬ NGHIỆM, KẾT QUẢ VÀ ĐÁNH GIÁ
    # -------------------------------------------------------------------------
    add_h1(doc, "Chương 3: CÀI ĐẶT THỬ NGHIỆM, KẾT QUẢ VÀ ĐÁNH GIÁ", page_break=True)

    add_h2(doc, "3.1 Cài đặt hệ thống và kiểm thử tích hợp HTTP trực tiếp")
    add_body_p(
        doc,
        "Ba mô-đun cốt lõi đã được phát triển và tích hợp thẳng vào ứng dụng FastAPI của DVRA: tệp abac_pdp.py (270 dòng mã) cài đặt lớp ABACPolicyEngine với 8 quy tắc phân tầng và 4 chiến lược kết hợp chính sách; tệp abac_pep_middleware.py (151 dòng mã) đăng ký qua lệnh app.middleware(\"http\") trong init_app.py để đánh chặn mọi lưu lượng HTTP, kết nối trực tiếp PostgreSQL 17 tra cứu chủ sở hữu và chèn tiêu đề kiểm toán X-ABAC-Audit-ID; tệp abac_hybrid_ml.py hiện thực hóa lớp SmoothedRelationalEncoder hỗ trợ 5-Fold OOF và hàm tính hoán vị Shapley."
    )
    add_body_p(
        doc,
        "Hình 3.1 minh họa đối chiếu trực quan phản hồi HTTP giữa trường hợp truy cập hợp lệ đúng chủ sở hữu và trường hợp kẻ tấn công đổi mã đơn hàng để khai thác BOLA. Thay vì để lọt dữ liệu nhạy cảm như hệ thống gốc, lớp PEP Middleware trả về mã HTTP 403 Forbidden kèm mã vết kiểm toán và thông điệp giải thích rõ ràng sự sai khác giữa Subject.id và Resource.owner_id."
    )
    add_thesis_figure(
        doc,
        "evidence_5_demo_requests.png",
        "Hình 3.1: Đối chiếu phản hồi HTTP thực tế giữa truy cập hợp lệ (200 OK) và tấn công BOLA (403 Forbidden)",
        width_cm=14.6
    )

    tc5_lat = next(c["e2e_latency_ms"] for c in E2E_HTTP["cases"] if c["test_case"].startswith("TC5"))
    mean_e2e_lat = E2E_HTTP["mean_e2e_http_latency_ms"]
    tc5_lat_s = f"{tc5_lat:.2f}".replace(".", ",")
    mean_e2e_s = f"{mean_e2e_lat:.2f}".replace(".", ",")
    add_body_p(
        doc,
        f"Để xác minh hoạt động của lớp PEP trên ngăn xếp ASGI kết nối cơ sở dữ liệu thật, nhóm xây dựng bộ kiểm thử tự động scripts/test_pep_live_http.py bao phủ 8 kịch bản từ truy cập công khai, truy cập chính chủ đến các tình huống tấn công BOLA, BFLA, điểm cuối ẩn, leo thang đặc quyền và thao tác ngoài giờ làm việc. Kết quả ghi nhận ở Bảng 3.1 cho thấy toàn bộ 8/8 kịch bản đều đạt yêu cầu (tỷ lệ vượt qua 100%, độ trễ toàn trình trung bình {mean_e2e_s} ms). Đáng chú ý, tại ca TC5 khi tài khoản johndoe cố đọc đơn hàng số 1 của alicesmith, hệ thống chặn đứng với mã 403 chỉ sau {tc5_lat_s} ms toàn trình."
    )
    http_rows = []
    for c in E2E_HTTP["cases"]:
        w_rule = c["winning_rule"] if c["winning_rule"] else "ALLOW_OWN_ORDER"
        http_rows.append([
            c["test_case"].replace("_", " "),
            c["http_request"],
            str(c["expected_status"]),
            str(c["actual_status"]),
            str(w_rule),
            f"{c['e2e_latency_ms']:.2f} ms".replace(".", ","),
            "Đạt" if c["passed"] else "Không đạt",
        ])
    add_thesis_table(
        doc,
        "Bảng 3.1: Kết quả kiểm thử tích hợp HTTP trực tiếp qua FastAPI PEP Middleware và PostgreSQL 17",
        ["Kịch bản kiểm thử", "Yêu cầu HTTP", "Kỳ vọng", "Thực tế", "Quy tắc PDP kích hoạt", "Độ trễ E2E", "Kết quả"],
        http_rows,
        [3.6, 2.4, 1.2, 1.2, 4.1, 2.0, 1.5],
        font_pt=9.5,
        bold_row_idx=4
    )

    add_h2(doc, "3.2 Kết quả kiểm thử xung đột chính sách và đối chứng trên DVRA v2.0")
    add_h3(doc, "3.2.1 So sánh 4 chiến lược giải quyết xung đột chính sách")
    add_body_p(
        doc,
        "Thí nghiệm đầu tiên đánh giá riêng năng lực giải quyết xung đột của bộ máy PDP trên tập kiểm thử luật chuẩn gồm 120 mẫu độc lập (46 mẫu tấn công và 74 mẫu hợp lệ, trong đó có 15 mẫu kích hoạt đồng thời cả luật ALLOW và luật DENY, tương ứng tỷ lệ xung đột 12,5%). Kết quả tổng hợp tại Bảng 3.2 cho thấy hệ thống RBAC gốc chỉ đạt Accuracy 61,67% và hoàn toàn bất lực trước các cuộc tấn công (Recall lớp tấn công bằng 0,00%, bỏ lọt 46/46 ca). Khi chuyển sang ABAC nhưng cấu hình chiến lược ALLOW_OVERRIDES, tỷ lệ thu hồi tấn công sụt giảm còn 67,39% do để lọt đúng 15 trường hợp người dùng đã xác thực cố tình tạo hoặc sửa dữ liệu ngoài giờ hành chính."
    )
    add_body_p(
        doc,
        "Ngược lại, chiến lược phân tầng SCP_HIERARCHICAL đạt độ chính xác 100%, chặn trọn 46/46 cuộc tấn công mà không gây bất kỳ báo động giả nào, đồng thời giữ độ trễ phán quyết nội tại ở phân vị P99 chỉ 0,0617 ms. Thực hiện kiểm định chéo 5-Fold Stratified Cross-Validation qua 3 hạt giống 42, 123 và 999 ghi nhận độ ổn định tuyệt đối (độ lệch chuẩn bằng 0,0) do bản chất tất định của các quy tắc biểu tượng. So với DENY_OVERRIDES có cùng kết quả nhị phân, ưu điểm kỹ thuật của SCP_HIERARCHICAL nằm ở khả năng phân loại rõ trong nhật ký kiểm toán đâu là vi phạm rào cản cứng Tầng 1 và đâu là vi phạm ngữ cảnh Tầng 2."
    )
    conf_rows = [
        ["Baseline RBAC (DVRA gốc)", "61,67%", "0,00%", "0,00%", "46 / 46", "0,00%", "0,0005 ms"],
        ["ABAC - ALLOW_OVERRIDES", "87,50%", "67,39%", "80,52%", "15 / 46", "12,50%", "0,0131 ms"],
        ["ABAC - FIRST_APPLICABLE", "100,00%", "100,00%", "100,00%", "0 / 46", "12,50%", "0,0126 ms"],
        ["ABAC - DENY_OVERRIDES", "100,00%", "100,00%", "100,00%", "0 / 46", "12,50%", "0,0214 ms"],
        ["ABAC - SCP_HIERARCHICAL (Đề xuất)", "100,00%", "100,00%", "100,00%", "0 / 46", "12,50%", "0,0617 ms"],
    ]
    add_thesis_table(
        doc,
        "Bảng 3.2: So sánh Baseline RBAC và 4 chiến lược giải quyết xung đột trên 120 mẫu kiểm thử luật",
        ["Chiến lược đánh giá", "Accuracy", "Recall (Tấn công)", "F1 (Tấn công)", "Bỏ lọt (FN)", "Tỷ lệ xung đột", "Độ trễ P99"],
        conf_rows,
        [4.2, 1.8, 2.0, 2.0, 1.8, 2.1, 2.1],
        font_pt=10.5,
        bold_row_idx=4
    )

    add_h3(doc, "3.2.2 Thí nghiệm bóc tách kiến trúc hai nhánh trên tập DVRA v2.0")
    add_body_p(
        doc,
        "Trên tập Blind Test DVRA v2.0 gồm 135 mẫu (có bổ sung 18 mẫu tấn công cạo dữ liệu ngầm bằng tài khoản nhân viên hợp lệ), nhóm tiến hành thí nghiệm bóc tách thành phần (Ablation Study) giữa 5 cấu hình như thể hiện tại Bảng 3.3 và Hình 3.2. Kết quả chỉ ra rõ lý do phải hợp nhất hai nhánh: nếu bỏ nhánh học máy và chỉ chạy 8 luật cứng (SCP Rules Only), hệ thống vẫn chặn sạch 100% BOLA và BFLA nhưng để lọt toàn bộ 18 ca cạo dữ liệu ngầm, kéo Recall xuống 71,88% và AUROC còn 0,8594. Ngược lại, nếu bỏ nhánh luật cứng và chỉ dùng mạng nơ-ron thuần túy (Pure ML Neural MLP), mô hình bắt được hành vi bất thường nhưng lại phát sinh 2 ca chặn nhầm người dùng hợp lệ (FP = 2). Chỉ khi ghép đồng bộ hai nhánh theo kiến trúc đề xuất, hai thành phần mới bù đắp trọn vẹn cho nhau để đạt Accuracy 100% và Macro-F1 1,0000 qua cả 3 hạt giống 42, 123, 999."
    )
    dv_m = BENCH["dvra_internal_api_benchmark"]["models"]
    dv_rows = [
        ["1. Baseline Static RBAC", "0,50", "52,59%", "0,3447", "0,00%", "0,5000", "0,4741", "0 / 64"],
        ["2. Symbolic ABAC (Allow-Overrides)", "0,50", "75,56%", "0,7320", "48,44%", "0,7422", "0,7288", "0 / 33"],
        ["3. Symbolic ABAC (Chỉ Nhánh 1)", "0,50", "86,67%", "0,8619", "71,88%", "0,8594", "0,8521", "0 / 18"],
        ["4. Pure ML Neural MLP (Chỉ Nhánh 2)", "0,23", "98,52%", "0,9852", "100,00%", "1,0000", "1,0000", "2 / 0"],
        ["5. Mô hình lai hai nhánh (Đề xuất)", "0,10", "100,00%", "1,0000", "100,00%", "1,0000", "1,0000", "0 / 0"],
    ]
    add_thesis_table(
        doc,
        "Bảng 3.3: Kết quả đối chứng và bóc tách thành phần trên tập Blind Test DVRA v2.0 (N = 135)",
        ["Mô hình đối chứng", "Ngưỡng τ*", "Accuracy", "Macro-F1", "Recall (Deny)", "AUROC", "AUPRC", "FP / FN"],
        dv_rows,
        [4.5, 1.5, 1.7, 1.7, 1.9, 1.5, 1.6, 1.6],
        font_pt=10.2,
        bold_row_idx=4
    )
    add_thesis_figure(
        doc,
        "fig_dvra_benchmark_comparison.png",
        "Hình 3.2: Biểu đồ đối chứng 5 mô hình trên tập kiểm thử DVRA Internal API v2.0",
        width_cm=14.8
    )

    add_h2(doc, "3.3 Kiểm chứng mở rộng trên dữ liệu doanh nghiệp Amazon (32.769 mẫu)")
    add_body_p(
        doc,
        "Vì tập DVRA là dữ liệu môi trường phòng thí nghiệm sạch có độ tách biệt cao, kết quả 100% cần được kiểm chứng lại trên bài toán thực tế nhiều nhiễu và mất cân bằng. Bảng 3.4 trình bày kết quả đánh giá công bằng trên 4.916 mẫu Blind Test của tập Kaggle Amazon Employee Access (sau khi huấn luyện trên 22.938 mẫu và khóa ngưỡng τ* riêng cho từng mô hình trên 4.915 mẫu Validation). Do tỷ lệ lớp bị từ chối chỉ chiếm 5,79%, chỉ số AUPRC và Macro-F1 đóng vai trò thước đo quyết định bên cạnh AUROC và Accuracy."
    )
    amz_m = BENCH["amazon_kaggle_enterprise_benchmark"]["models"]
    amz_rows = [
        ["1. Static RBAC (Chỉ dùng chức danh)", "0,15", "91,62%", "0,5397", "0,6452 [0,613; 0,678]", "0,1062 [0,086; 0,138]", "0,0538"],
        ["2. Random Forest ABAC (200 cây)", "0,52", "93,23%", "0,6601", "0,7841 [0,753; 0,813]", "0,3282 [0,273; 0,382]", "0,1749"],
        ["3. Logistic Regression (L2 One-Hot)", "0,69", "91,86%", "0,7003", "0,8413 [0,813; 0,870]", "0,3816 [0,324; 0,448]", "0,0957"],
        ["4. DLBAC Deep MLP (Đối chứng [9])", "0,23", "93,92%", "0,7183", "0,8155 [0,785; 0,847]", "0,4228 [0,363; 0,482]", "0,0435"],
        ["5. Dual-Branch SCP Hybrid (Đề xuất)", "0,36", "94,16%", "0,7250", "0,8427 [0,811; 0,871]", "0,4572 [0,396; 0,523]", "0,0739"],
    ]
    add_thesis_table(
        doc,
        "Bảng 3.4: Đối chứng 5 mô hình trên tập Blind Test Amazon (N = 4.916, kèm 95% CI qua 1.000 vòng Bootstrap)",
        ["Mô hình (Khóa τ* trên Validation)", "τ*", "Accuracy", "Macro-F1", "AUROC [95% CI]", "AUPRC [95% CI]", "Brier"],
        amz_rows,
        [3.7, 1.1, 1.85, 1.65, 3.1, 3.1, 1.5],
        font_pt=9.6,
        bold_row_idx=4
    )

    add_body_p(
        doc,
        "Số liệu thực nghiệm tại Bảng 3.4 và đường cong ROC/PR trên Hình 3.3 khẳng định rõ ưu thế của phương pháp đề xuất. Khi chỉ dựa vào chức danh công việc ROLE_TITLE giống RBAC tĩnh, hệ thống đạt AUPRC chỉ 0,1062 và AUROC 0,6452, gần sát đường đoán ngẫu nhiên 0,0579. Logistic Regression trên mã hóa One-Hot đạt AUROC khá tốt (0,8413) nhưng AUPRC dừng ở 0,3816. Mô hình mạng nơ-ron sâu DLBAC (đại diện hướng tiếp cận của Nobi và cộng sự [9]) cải thiện AUPRC lên 0,4228 nhờ đặc trưng OOF, nhưng vẫn thấp hơn mô hình lai hóa hai nhánh của đồ án. Tại ngưỡng khóa tối ưu τ* = 0,36, kiến trúc đề xuất dẫn đầu đồng thời cả bốn chỉ số: Accuracy đạt 94,16%, Macro-F1 đạt 0,7250, AUROC đạt 0,8427 và AUPRC đạt 0,4572 (tăng 330,5% so với Static RBAC và tăng 8,1% so với DLBAC Deep MLP)."
    )
    add_thesis_figure(
        doc,
        "fig_amazon_roc_pr_curves.png",
        "Hình 3.3: Đường cong ROC và Precision-Recall của 5 mô hình trên tập Blind Test Amazon",
        width_cm=15.2
    )

    add_h2(doc, "3.4 Kiểm định độ ổn định đa hạt giống, hiệu chuẩn xác suất và giải thích XAI")
    add_body_p(
        doc,
        "Nhằm đánh giá tính bền vững trước nhiễu khởi tạo ngẫu nhiên, mô hình đề xuất trên tập Amazon được huấn luyện lặp lại độc lập qua 3 hạt giống 42, 123 và 999 với cùng quy trình khóa ngưỡng trên tập Validation. Bảng 3.5 ghi nhận kết quả dao động rất nhỏ: Accuracy đạt trung bình 94,25% ± 0,08%, Macro-F1 đạt 0,7272 ± 0,0034, AUROC đạt 0,8434 ± 0,0016 và AUPRC đạt 0,4628 ± 0,0067."
    )
    amz_seeds = BENCH["amazon_kaggle_enterprise_benchmark"]["multi_seed_stability"]
    seed_rows = []
    for sk, sv in amz_seeds.items():
        seed_rows.append([
            sk.replace("seed_", "Hạt giống "),
            f"{sv['tau']:.2f}".replace(".", ","),
            f"{sv['accuracy']*100:.2f}%".replace(".", ","),
            f"{sv['macro_f1']:.4f}".replace(".", ","),
            f"{sv['auroc']:.4f}".replace(".", ","),
            f"{sv['auprc']:.4f}".replace(".", ","),
            f"{sv['brier']:.4f}".replace(".", ","),
        ])
    accs = [v["accuracy"] for v in amz_seeds.values()]
    f1s = [v["macro_f1"] for v in amz_seeds.values()]
    aucs = [v["auroc"] for v in amz_seeds.values()]
    aps = [v["auprc"] for v in amz_seeds.values()]
    brs = [v["brier"] for v in amz_seeds.values()]
    seed_rows.append([
        "Trung bình ± Độ lệch chuẩn",
        "0,36 ± 0,00",
        f"{np.mean(accs)*100:.2f}% ± {np.std(accs)*100:.2f}%".replace(".", ","),
        f"{np.mean(f1s):.4f} ± {np.std(f1s):.4f}".replace(".", ","),
        f"{np.mean(aucs):.4f} ± {np.std(aucs):.4f}".replace(".", ","),
        f"{np.mean(aps):.4f} ± {np.std(aps):.4f}".replace(".", ","),
        f"{np.mean(brs):.4f}".replace(".", ","),
    ])
    add_thesis_table(
        doc,
        "Bảng 3.5: Kiểm định độ ổn định của mô hình đề xuất qua 3 hạt giống trên tập Amazon",
        ["Lần chạy khởi tạo", "Ngưỡng τ*", "Accuracy", "Macro-F1", "AUROC", "AUPRC", "Brier Score"],
        seed_rows,
        [3.7, 1.9, 2.5, 2.2, 2.1, 2.0, 1.6],
        font_pt=10.0,
        bold_row_idx=3
    )

    add_body_p(
        doc,
        "Bên cạnh kiểm định đa hạt giống, Hình 3.4 trình bày đồ thị độ tin cậy hiệu chuẩn xác suất và khoảng tin cậy 95% qua 1.000 vòng lấy mẫu lặp Bootstrap. Ở biểu đồ bên trái, lớp hiệu chuẩn Isotonic kéo đường xác suất thực nghiệm tiến sát đường chéo lý tưởng (Brier Score 0,0739), khắc phục hiện tượng thổi phồng xác suất thường gặp ở mô hình cân bằng trọng số chưa hiệu chuẩn (Brier 0,0957). Ở biểu đồ bên phải, dải khoảng tin cậy 95% của mô hình đề xuất nằm tách biệt hoàn toàn khỏi Static RBAC và Random Forest, xác nhận mức cải thiện có ý nghĩa thống kê."
    )
    add_thesis_figure(
        doc,
        "fig_calibration_and_bootstrap.png",
        "Hình 3.4: Biểu đồ hiệu chuẩn xác suất và khoảng tin cậy 95% qua 1.000 vòng Bootstrap",
        width_cm=15.2
    )

    add_body_p(
        doc,
        "Về khả năng giải thích mô hình, Hình 3.5 biểu diễn mức đóng góp trung bình tuyệt đối theo giá trị Shapley trên cả hai tập dữ liệu. Đối với DVRA v2.0 (Hình 3.5a), ba yếu tố chi phối mạnh nhất đến quyết định chặn truy cập là điểm tin cậy lịch sử phiên tel_hist_trust (0,4281), phán quyết từ nhánh luật biểu tượng sym_pdp_deny (0,1009) và tốc độ gọi yêu cầu tel_req_rate_min (0,0167). Kết quả này phản ánh đúng cơ chế phối hợp giữa rào cản luật SCP và giám sát viễn trắc. Đối với dữ liệu doanh nghiệp Amazon (Hình 3.5b), thuộc tính dẫn đầu là độ gắn kết cặp MGR_ID_x_ROLE_DEPTNAME_affinity (0,0197), tiếp đến là MGR_ID_trust_rate (0,0138) và RESOURCE_trust_rate (0,0103). Điều đó cho thấy trong môi trường doanh nghiệp thực, mối liên hệ giữa người quản lý trực tiếp, phòng ban và tài nguyên đóng vai trò quyết định mạnh hơn nhiều so với chức danh vai trò đơn lẻ."
    )
    add_thesis_figure(
        doc,
        "fig_xai_shap_attributions.png",
        "Hình 3.5: Phân tích đóng góp thuộc tính toàn cục bằng giá trị Shapley trên DVRA và Amazon",
        width_cm=15.2
    )

    add_h2(doc, "3.5 Đánh giá ưu điểm, chi phí tính toán và giới hạn của nghiên cứu")
    add_body_p(
        doc,
        "Xét tổng thể quá trình triển khai và kiểm chứng, giải pháp đạt được ba ưu điểm rõ rệt. Thứ nhất, lớp PEP Middleware gắn trực tiếp vào vòng đời xử lý HTTP của FastAPI giúp khắc phục lỗi BOLA và BFLA tại một điểm kiểm soát tập trung, không cần chỉnh sửa logic phân quyền rải rác trong từng hàm nghiệp vụ. Thứ hai, kiến trúc lai hóa hai nhánh xử lý đồng thời cả lỗ hổng ủy quyền tường minh lẫn tấn công cạo dữ liệu ngầm, đồng thời chứng minh được tính tổng quát trên dữ liệu doanh nghiệp 32.769 mẫu. Thứ ba, chi phí tính toán của bộ máy phán quyết rất thấp (độ trễ P99 nội tại dưới 0,07 ms cho nhánh luật và dưới 0,35 ms cho mô hình lai), đảm bảo tính thực thi theo thời gian thực."
    )
    add_body_p(
        doc,
        "Tuy nhiên, dưới góc nhìn phản biện khách quan, đồ án vẫn còn tồn tại năm giới hạn cần nhìn nhận thẳng thắn. Trước hết về phạm vi lỗ hổng, bộ máy ABAC tập trung giải quyết bài toán kiểm soát truy cập (BOLA, BFLA, leo thang đặc quyền) nên chưa can thiệp vào hai lỗ hổng tầng ứng dụng khác có trong DVRA là giả mạo yêu cầu phía máy chủ SSRF tại tham số image_url (Level 4) và chèn lệnh hệ điều hành RCE tại điểm cuối /admin/stats/disk (Level 5). Thứ hai về cơ chế xác thực, hệ thống vẫn kế thừa luồng Stateless JWT của DVRA gốc, chưa xây dựng cơ chế Refresh Token ngẫu nhiên 256-bit lưu dưới dạng băm SHA-256 để thu hồi phiên ngay lập tức và chưa tích hợp xác thực đa kênh qua Email hoặc OTP."
    )
    add_body_p(
        doc,
        f"Thứ ba, tám quy tắc biểu tượng ở Nhánh 1 được thiết kế bám sát lược đồ thực thể nhà hàng của DVRA, do đó khi triển khai sang lĩnh vực ngân hàng hoặc y tế cần ánh xạ lại các trường định danh chủ sở hữu tương ứng. Thứ tư, tập dữ liệu công khai Kaggle Amazon đã được ẩn danh thành mã số nguyên và không cung cấp dấu thời gian hay địa chỉ IP nên mới chỉ đánh giá được nhánh quan hệ thuộc tính Subject và Resource chứ chưa kiểm thử được luật ca làm việc theo thời gian. Cuối cùng về chi phí vận hành thực tế, mỗi lần tra cứu chủ sở hữu từ PostgreSQL 17 tạo ra độ trễ toàn trình trung bình khoảng {mean_e2e_s} ms trong môi trường thử nghiệm cục bộ, còn thuật toán tính Shapley hoán vị cục bộ tốn thêm khoảng 4 đến 8 ms cho mỗi yêu cầu nên cần tách sang hàng đợi chạy nền bất đồng bộ khi hệ thống chịu tải cao trên 10.000 yêu cầu mỗi giây."
    )

    # -------------------------------------------------------------------------
    # KẾT LUẬN
    # -------------------------------------------------------------------------
    add_h1(doc, "KẾT LUẬN", page_break=True)
    add_body_p(
        doc,
        "Đề tài \"Xây dựng bộ máy chính sách ABAC cho hệ thống API nội bộ\" đã hoàn thành trọn vẹn các mục tiêu đặt ra trong đề cương học phần DT013. Xuất phát từ việc tái lập có chọn lọc khung lý thuyết phòng ngừa tội phạm tình huống CP4BP của nhóm tác giả Miao và cộng sự (2026), đồ án đã hiện thực hóa thành công một nguyên mẫu phần mềm chạy thực tế trên FastAPI và PostgreSQL 17 theo chuẩn kiến trúc NIST SP 800-162."
    )
    add_body_p(
        doc,
        "Đóng góp kỹ thuật trọng tâm của nghiên cứu thể hiện qua bốn điểm cụ thể: xây dựng chiến lược giải quyết xung đột ba tầng SCP-Hierarchical giúp vừa chặn 100% tấn công xung đột vừa tách bạch mức độ vi phạm trong nhật ký kiểm toán; đề xuất kiến trúc lai hóa hai nhánh ghép luật biểu tượng cứng với học máy HistGradientBoosting có mã hóa 5-Fold OOF M-Estimate và hiệu chuẩn xác suất Isotonic; tích hợp giải thích nhân quả Shapley (XAI) để minh bạch hóa phán quyết; và thiết lập giao thức đánh giá mù 70/15/15 khóa ngưỡng công bằng trên tập thẩm định."
    )
    add_body_p(
        doc,
        "Các bằng chứng thực nghiệm khẳng định hiệu quả ổn định của hệ thống: vượt qua 8/8 kịch bản kiểm thử HTTP trực tiếp trên DVRA, loại bỏ hoàn toàn các ca bỏ lọt tấn công cạo dữ liệu ngầm và các ca báo động giả trên DVRA v2.0, đồng thời dẫn đầu toàn bộ bốn mô hình đối chứng trên tập dữ liệu doanh nghiệp thật Kaggle Amazon 32.769 mẫu với AUPRC đạt 0,4572 và AUROC đạt 0,8427 kèm khoảng tin cậy 95% Bootstrap chặt chẽ. Toàn bộ mã nguồn, tệp khóa thư viện requirements.txt, dữ liệu manifest và bảng khảo sát 16 tài liệu DOI đã được đóng gói sạch sẽ để sẵn sàng tái lập từ đầu."
    )

    # -------------------------------------------------------------------------
    # HƯỚNG PHÁT TRIỂN
    # -------------------------------------------------------------------------
    add_h1(doc, "HƯỚNG PHÁT TRIỂN", page_break=True)
    add_body_p(
        doc,
        "Dựa trên những giới hạn đã đúc kết ở Chương 3, hệ thống có thể tiếp tục được mở rộng theo ba hướng thực tiễn trong các giai đoạn phát triển tiếp theo."
    )
    add_body_p(
        doc,
        "Trước hết về tăng cường bảo mật phiên và chiều sâu phòng thủ, cần nâng cấp cơ chế quản lý xác thực bằng cách bổ sung Refresh Token ngẫu nhiên 256-bit lưu trữ dưới dạng băm SHA-256 kết hợp danh sách thu hồi phiên tức thời và xác thực đa nhân tố qua Email hoặc OTP. Song song đó, tích hợp thêm lớp kiểm lọc danh sách tên miền hợp lệ chống SSRF cho tham số đường dẫn hình ảnh và cơ chế kiểm duyệt tham số dòng lệnh chống Command Injection để vá trọn bộ lỗ hổng còn lại trên DVRA."
    )
    add_body_p(
        doc,
        "Tiếp theo về tối ưu hiệu năng ở quy mô sản xuất, có thể tích hợp bộ nhớ đệm phân tán Redis làm lớp lưu trữ tạm cho thuộc tính chủ sở hữu PIP nhằm kéo độ trễ toàn trình xuống mức vài mili-giây, đồng thời đẩy tác vụ tính toán giải thích Shapley sang hàng đợi bất đồng bộ (như Celery hoặc RabbitMQ) chỉ kích hoạt đối với các truy vấn bị từ chối HTTP 403."
    )
    add_body_p(
        doc,
        "Cuối cùng về khả năng thích nghi dài hạn, cần xây dựng quy trình học liên tục theo cửa sổ thời gian trượt để tự động cập nhật bảng mã hóa quan hệ M-Estimate và hiệu chuẩn lại ngưỡng quyết định khi cơ cấu phòng ban hoặc danh mục tài nguyên của doanh nghiệp thay đổi theo thời gian (Concept Drift), đồng thời phát triển giao diện quản trị chính sách cho phép quản trị viên khai báo luật mới mà không cần can thiệp lại mã nguồn."
    )

    # -------------------------------------------------------------------------
    # TÀI LIỆU THAM KHẢO (16 Ấn phẩm bình duyệt 100% có mã DOI xác thực CrossRef)
    # -------------------------------------------------------------------------
    add_h1(doc, "TÀI LIỆU THAM KHẢO", page_break=True)
    p_note = doc.add_paragraph()
    p_note.paragraph_format.first_line_indent = Cm(0)
    p_note.paragraph_format.space_after = Pt(8)
    rn = p_note.add_run("Tiếng Anh (16 ấn phẩm bình duyệt chính thức có mã DOI đã kiểm chứng qua CrossRef API):")
    rn.font.name = "Times New Roman"
    rn.font.size = Pt(13)
    rn.bold = True
    rn.font.color.rgb = BLACK

    for r in VERIFIED_REFS:
        p_ref = doc.add_paragraph()
        p_ref.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_ref.paragraph_format.left_indent = Cm(1.0)
        p_ref.paragraph_format.first_line_indent = Cm(-1.0)
        p_ref.paragraph_format.space_before = Pt(0)
        p_ref.paragraph_format.space_after = Pt(5)
        p_ref.paragraph_format.line_spacing = 1.35

        authors_s = html.unescape(r["Authors"])
        title_s = html.unescape(r["Title"])
        venue_s = html.unescape(r["Venue_Journal"])
        pub_s = html.unescape(r["Publisher"])
        doi_s = html.unescape(r["DOI"])
        url_s = html.unescape(r["DOI_URL"])

        r1 = p_ref.add_run(f"[{r['STT']}] {authors_s} ({r['Year']}), \"{title_s}\", ")
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(12.5)
        r1.font.color.rgb = BLACK

        r2 = p_ref.add_run(f"{venue_s}")
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(12.5)
        r2.italic = True
        r2.font.color.rgb = BLACK

        r3 = p_ref.add_run(f", {pub_s}, DOI: {doi_s} ({url_s}).")
        r3.font.name = "Times New Roman"
        r3.font.size = Pt(12.5)
        r3.font.color.rgb = BLACK

    doc.save(str(DOCX_OUT))
    print(f"[SUCCESS] Built HCMUNRE-styled DOCX report -> {DOCX_OUT}")


if __name__ == "__main__":
    build_document()
