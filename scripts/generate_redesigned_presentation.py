# -*- coding: utf-8 -*-
"""
Generate Editable Academic PowerPoint Report for DT013 Information System Security Project
faithfully replicating the exact visual design language of `BaoCao-09.8.2025.pptx` while making
EVERY text box, academic three-line table, architecture diagram, AAA/auth flow, and BOLA ownership
flowchart 100% natively editable in Microsoft PowerPoint (no baked slide-background screenshots!).

Strict Academic Honesty Guarantees:
- Only documents technologies genuinely present in the DVRA + ABAC Hybrid codebase:
  * Bcrypt salted password hashing (`passlib.context.CryptContext(schemes=["bcrypt"])`)
  * OAuth2 Password Flow (`POST /token`) + JWT HS256 (`python-jose`, 30-min expiry)
  * 4-digit PIN password reset via `secrets.randbelow(10)` (15-min expiry, phone-based; explicitly notes
    email verification & SHA-256 hashed 256-bit refresh tokens are NOT in base DVRA and listed in Limitations/Future Work)
  * FastAPI HTTP PEP Middleware + 8-rule SCP-Hierarchical PDP + Dual-Branch HistGBDT/Isotonic + Shapley XAI
  * Real metrics from `comprehensive_final_benchmark.json` and `e2e_pep_http_test_results.json`
  * Real CrossRef-verified DOIs (0% arXiv, 0% fabricated citations)
"""

import sys
import json
from pathlib import Path
import pptx
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
REPORT_DIR = BASE_DIR / "report"
FIG_DIR = REPORT_DIR / "evidence_images"
LOGO_PATH = FIG_DIR / "hutech_logo_template.png"

OUT_PPTX = REPORT_DIR / "Bao_cao_cuoi_ky_DT013_Slide.pptx"

with open(DATA_DIR / "comprehensive_final_benchmark.json", "r", encoding="utf-8") as f:
    BENCH = json.load(f)
with open(DATA_DIR / "e2e_pep_http_test_results.json", "r", encoding="utf-8") as f:
    E2E = json.load(f)
with open(DATA_DIR / "verified_references.json", "r", encoding="utf-8") as f:
    REFS = json.load(f)

# Exact Template Color Palette (sampled from BaoCao-09.8.2025.pptx)
C_RED = RGBColor(192, 0, 0)        # #C00000 Chapter & Takeaway Red
C_NAVY = RGBColor(0, 32, 96)       # #002060 Deep Academic Navy
C_BLUE = RGBColor(29, 78, 216)     # #1D4ED8 Technical Diagram Blue
C_BLACK = RGBColor(17, 17, 17)     # #111111 Crisp Body Text
C_GRAY = RGBColor(102, 102, 102)   # #666666 Footer & Captions
C_WHITE = RGBColor(255, 255, 255)  # #FFFFFF Pure White Background

# Subtle diagram fills (light academic tints with crisp solid borders, no AI gradients)
BG_NAVY_TINT = RGBColor(238, 242, 255)
BG_RED_TINT = RGBColor(254, 242, 242)
BG_GREEN_TINT = RGBColor(240, 253, 244)
BG_AMBER_TINT = RGBColor(255, 251, 235)
BG_SLATE_TINT = RGBColor(248, 250, 252)
BD_GREEN = RGBColor(22, 101, 52)
BD_AMBER = RGBColor(180, 83, 9)
BD_SLATE = RGBColor(100, 116, 139)

FONT_SAN = "Arial"
FONT_SERIF = "Times New Roman"

prs = pptx.Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def set_white_bg(slide):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = C_WHITE


def add_logo_and_footer(slide, slide_num: int, total_slides: int, show_logo: bool = True, show_footer: bool = True):
    set_white_bg(slide)
    if show_logo and LOGO_PATH.exists():
        slide.shapes.add_picture(str(LOGO_PATH), Inches(0.18), Inches(0.14), width=Inches(2.45))
    if show_footer:
        tb_d = slide.shapes.add_textbox(Inches(0.65), Inches(7.05), Inches(3.0), Inches(0.32))
        p_d = tb_d.text_frame.paragraphs[0]
        p_d.text = "07/12/2026  |  Đồ án AT&BMHTTT (DT013)"
        p_d.font.name = FONT_SAN
        p_d.font.size = Pt(10.5)
        p_d.font.color.rgb = C_GRAY

        tb_n = slide.shapes.add_textbox(Inches(11.8), Inches(6.98), Inches(1.2), Inches(0.38))
        p_n = tb_n.text_frame.paragraphs[0]
        p_n.alignment = PP_ALIGN.RIGHT
        p_n.text = f"{slide_num}"
        p_n.font.name = FONT_SAN
        p_n.font.size = Pt(14)
        p_n.font.color.rgb = C_GRAY


def add_chapter_header(slide, chapter_title: str, sub_diamond: str = None, serif_upper: bool = False):
    """Matches template centered Red Chapter Title + optional left-aligned '❖ Subheading'."""
    tb = slide.shapes.add_textbox(Inches(2.65), Inches(0.18), Inches(9.8), Inches(0.72))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.text = chapter_title
    p.font.name = FONT_SERIF if serif_upper else FONT_SAN
    p.font.size = Pt(27 if not serif_upper else 25)
    p.font.bold = True
    p.font.color.rgb = C_RED

    if sub_diamond:
        tb_sub = slide.shapes.add_textbox(Inches(0.55), Inches(0.92), Inches(12.2), Inches(0.45))
        p_s = tb_sub.text_frame.paragraphs[0]
        p_s.text = f"❖ {sub_diamond}"
        p_s.font.name = FONT_SAN
        p_s.font.size = Pt(19)
        p_s.font.bold = True
        p_s.font.color.rgb = C_RED


def add_bullets_block(slide, left: float, top: float, width: float, height: float, items: list, base_pt: float = 15.5):
    """
    Renders structured multi-level academic bullets matching BaoCao-09.8.2025.pptx:
    Each item is a tuple: (level, prefix_bold, body_text, highlight_color)
      level='q' -> '❑ ' Navy Bold section lead
      level=1   -> '▪ ' Bold prefix (Black/Navy) + Black body
      level=2   -> '   o ' Sub-item
      level='takeaway' -> '➢ ' Red/Navy bold takeaway conclusion
    """
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True

    for idx, item in enumerate(items):
        lvl, b_pre, body = item[0], item[1], item[2]
        custom_col = item[3] if len(item) > 3 else None
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.line_spacing = 1.22

        if lvl == "q":
            p.space_before = Pt(6 if idx > 0 else 0)
            p.space_after = Pt(5)
            r = p.add_run()
            r.text = f"❑ {b_pre}" + (f": {body}" if body else "")
            r.font.name = FONT_SAN
            r.font.size = Pt(base_pt + 1.5)
            r.font.bold = True
            r.font.color.rgb = custom_col or C_NAVY
        elif lvl == 1:
            p.space_before = Pt(3)
            p.space_after = Pt(5)
            r1 = p.add_run()
            r1.text = f"  ▪ {b_pre}: " if b_pre else "  ▪ "
            r1.font.name = FONT_SAN
            r1.font.size = Pt(base_pt)
            r1.font.bold = True
            r1.font.color.rgb = custom_col or C_BLACK
            if body:
                r2 = p.add_run()
                r2.text = body
                r2.font.name = FONT_SAN
                r2.font.size = Pt(base_pt)
                r2.font.color.rgb = C_BLACK
        elif lvl == 2:
            p.space_before = Pt(1)
            p.space_after = Pt(4)
            r1 = p.add_run()
            r1.text = f"      ○ {b_pre}: " if b_pre else "      ○ "
            r1.font.name = FONT_SAN
            r1.font.size = Pt(base_pt - 1.0)
            r1.font.bold = bool(b_pre)
            r1.font.color.rgb = C_NAVY if b_pre else C_BLACK
            if body:
                r2 = p.add_run()
                r2.text = body
                r2.font.name = FONT_SAN
                r2.font.size = Pt(base_pt - 1.0)
                r2.font.color.rgb = C_BLACK
        elif lvl == "takeaway":
            p.space_before = Pt(8)
            p.space_after = Pt(4)
            r1 = p.add_run()
            r1.text = f"➢ {b_pre}: " if b_pre else "➢ "
            r1.font.name = FONT_SAN
            r1.font.size = Pt(base_pt)
            r1.font.bold = True
            r1.font.color.rgb = custom_col or C_RED
            if body:
                r2 = p.add_run()
                r2.text = body
                r2.font.name = FONT_SAN
                r2.font.size = Pt(base_pt)
                r2.font.bold = True
                r2.font.color.rgb = custom_col or C_NAVY


def set_academic_cell_border(cell, top_w=0, bottom_w=0):
    """Applies clean LaTeX/Booktabs academic three-line horizontal borders (no vertical clutter)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ["lnL", "lnR", "lnT", "lnB"]:
        for el in tcPr.findall(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag}"):
            tcPr.remove(el)

    def make_ln(tag, width_pt):
        if width_pt <= 0:
            return parse_xml(f'<a:{tag} {nsdecls("a")} w="0"><a:noFill/></a:{tag}>')
        w_emu = int(width_pt * 12700)
        return parse_xml(
            f'<a:{tag} {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="111111"/></a:solidFill></a:{tag}>'
        )

    tcPr.append(make_ln("lnL", 0))
    tcPr.append(make_ln("lnR", 0))
    tcPr.append(make_ln("lnT", top_w))
    tcPr.append(make_ln("lnB", bottom_w))


def add_three_line_table(slide, caption: str, left: float, top: float, col_widths: list, headers: list, rows: list, font_pt: float = 12.0, highlight_row_idx: int = None):
    """Creates an editable PowerPoint Table styled identically to Bảng 3 & Bảng 4 in BaoCao-09.8.2025.pptx."""
    total_w = sum(col_widths)
    if caption:
        tb_c = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(total_w), Inches(0.38))
        p_c = tb_c.text_frame.paragraphs[0]
        r_b = p_c.add_run()
        parts = caption.split(".", 1) if "." in caption[:12] else [caption, ""]
        r_b.text = parts[0] + ("." if len(parts) > 1 and parts[1] else "")
        r_b.font.name = FONT_SERIF
        r_b.font.size = Pt(font_pt + 3.0)
        r_b.font.bold = True
        r_b.font.color.rgb = C_BLACK
        if len(parts) > 1 and parts[1]:
            r_t = p_c.add_run()
            r_t.text = parts[1]
            r_t.font.name = FONT_SERIF
            r_t.font.size = Pt(font_pt + 3.0)
            r_t.font.color.rgb = C_BLACK
        top += 0.40

    row_h = 0.42 if len(rows) <= 6 else 0.36
    tbl_shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(left), Inches(top), Inches(total_w), Inches(row_h * (len(rows) + 1)))
    tbl = tbl_shape.table

    for i, w in enumerate(col_widths):
        tbl.columns[i].width = Inches(w)

    # Header Row: Top thick line (1.75pt), Bottom medium line (1.0pt)
    for c_idx, h_text in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_WHITE
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_academic_cell_border(cell, top_w=1.8, bottom_w=1.1)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h_text
        r.font.name = FONT_SERIF
        r.font.size = Pt(font_pt + 0.5)
        r.font.bold = True
        r.font.color.rgb = C_BLACK

    # Data Rows
    for r_idx, r_data in enumerate(rows):
        is_last = (r_idx == len(rows) - 1)
        is_hl = (highlight_row_idx is not None and r_idx == highlight_row_idx)
        for c_idx, val in enumerate(r_data):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = BG_NAVY_TINT if is_hl else C_WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_academic_cell_border(cell, top_w=0, bottom_w=1.8 if is_last else 0.25)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if (c_idx == 0 or (len(headers) == 2) or (len(str(val)) > 26)) else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(val)
            r.font.name = FONT_SERIF
            r.font.size = Pt(font_pt)
            r.font.bold = is_hl
            r.font.color.rgb = C_NAVY if is_hl else C_BLACK


def add_diagram_box(slide, left: float, top: float, width: float, height: float, title: str, subtitle: str = "", fill_rgb=BG_SLATE_TINT, border_rgb=C_NAVY, title_rgb=C_NAVY, title_pt=12.0, sub_pt=10.5, rounded=True):
    shape_kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_kind, Inches(left), Inches(top), Inches(width), Inches(height))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_rgb
    shp.line.color.rgb = border_rgb
    shp.line.width = Pt(1.5)
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r0 = p0.add_run()
    r0.text = title
    r0.font.name = FONT_SAN
    r0.font.size = Pt(title_pt)
    r0.font.bold = True
    r0.font.color.rgb = title_rgb

    if subtitle:
        p1 = tf.add_paragraph()
        p1.alignment = PP_ALIGN.CENTER
        p1.space_before = Pt(3)
        r1 = p1.add_run()
        r1.text = subtitle
        r1.font.name = FONT_SAN
        r1.font.size = Pt(sub_pt)
        r1.font.color.rgb = C_BLACK
    return shp


def add_arrow_shape(slide, left: float, top: float, width: float, height: float, direction="right", fill_rgb=C_NAVY, label=""):
    kind_map = {
        "right": MSO_SHAPE.RIGHT_ARROW,
        "down": MSO_SHAPE.DOWN_ARROW,
        "left": MSO_SHAPE.LEFT_ARROW,
        "up": MSO_SHAPE.UP_ARROW,
    }
    arr = slide.shapes.add_shape(kind_map[direction], Inches(left), Inches(top), Inches(width), Inches(height))
    arr.fill.solid()
    arr.fill.fore_color.rgb = fill_rgb
    arr.line.color.rgb = fill_rgb
    if label:
        p = arr.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = label
        r.font.name = FONT_SAN
        r.font.size = Pt(9.5)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
    return arr


def add_fig_caption(slide, left: float, top: float, width: float, fig_num: str, text: str):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.45))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r1 = p.add_run()
    r1.text = f"{fig_num}: "
    r1.font.name = FONT_SERIF
    r1.font.size = Pt(12.0)
    r1.font.bold = True
    r1.font.color.rgb = C_BLACK
    r2 = p.add_run()
    r2.text = text
    r2.font.name = FONT_SERIF
    r2.font.size = Pt(12.0)
    r2.font.color.rgb = C_BLACK


def set_notes(slide, text: str):
    slide.notes_slide.notes_text_frame.text = text


TOTAL_SLIDES = 24

# ==============================================================================
# SLIDE 1: TITLE SLIDE (Matches Template Slide 1 Clean Academic HUTECH Cover)
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s1, 1, TOTAL_SLIDES, show_logo=True, show_footer=False)

tb_dept = s1.shapes.add_textbox(Inches(3.1), Inches(0.32), Inches(9.5), Inches(0.45))
p_dept = tb_dept.text_frame.paragraphs[0]
p_dept.alignment = PP_ALIGN.RIGHT
p_dept.text = "KHOA CÔNG NGHỆ THÔNG TIN  •  BÁO CÁO ĐỒ ÁN AN TOÀN & BẢO MẬT HTTT"
p_dept.font.name = FONT_SAN
p_dept.font.size = Pt(12.5)
p_dept.font.bold = True
p_dept.font.color.rgb = C_RED

tb_t1 = s1.shapes.add_textbox(Inches(1.1), Inches(1.75), Inches(11.1), Inches(2.55))
tf_t1 = tb_t1.text_frame
tf_t1.word_wrap = True
p_t1 = tf_t1.paragraphs[0]
p_t1.alignment = PP_ALIGN.CENTER
p_t1.line_spacing = 1.25
p_t1.text = (
    "Xây Dựng Bộ Máy Chính Sách ABAC Lai Hóa Hai Nhánh\n"
    "(Dual-Branch Symbolic SCP-ABAC & Calibrated ML/XAI)\n"
    "Bảo Vệ Hệ Thống API Nội Bộ Chống Lỗ Hổng BOLA/IDOR"
)
p_t1.font.name = FONT_SAN
p_t1.font.size = Pt(28)
p_t1.font.bold = True
p_t1.font.color.rgb = C_NAVY

tb_sub1 = s1.shapes.add_textbox(Inches(1.5), Inches(4.45), Inches(10.3), Inches(0.75))
p_sub1 = tb_sub1.text_frame.paragraphs[0]
p_sub1.alignment = PP_ALIGN.CENTER
p_sub1.text = "Kế thừa khung Phòng ngừa Tội phạm Tình huống CP4BP (Journal of Cybersecurity, 2026, DOI: 10.1093/cybsec/tyag018)\nThực nghiệm trên Damn Vulnerable RESTaurant API (DVRA) & Kaggle Amazon Employee Access (N = 32,769)"
p_sub1.font.name = FONT_SERIF
p_sub1.font.size = Pt(14.5)
p_sub1.font.italic = True
p_sub1.font.color.rgb = C_BLACK

add_three_line_table(
    s1, "", 2.55, 5.42, [2.7, 5.5],
    ["Thông tin học phần", "Chi tiết thực hiện"],
    [
        ["Mã đề tài & Học phần", "DT013 — An toàn và Bảo mật Hệ thống Thông tin"],
        ["Sinh viên thực hiện", "Nguyễn Hoàng Tiến Đạt  (MSSV: 1150080011 — Lớp: 11_ĐH_CNPM1)"],
        ["Giảng viên hướng dẫn", "ThS. Phạm Trọng Huynh"],
    ],
    font_pt=12.0
)
set_notes(s1, "Kính chào thầy. Em là Nguyễn Hoàng Tiến Đạt, MSSV 1150080011. Hôm nay em xin báo cáo đồ án học phần An toàn và Bảo mật Hệ thống Thông tin (mã đề tài DT013): Xây dựng bộ máy chính sách ABAC lai hóa hai nhánh bảo vệ API nội bộ chống lỗ hổng BOLA/IDOR.")


# ==============================================================================
# SLIDE 2: PHẦN 1. GIỚI THIỆU - Bối cảnh & Vấn đề bảo mật API nội bộ
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s2, 2, TOTAL_SLIDES)
add_chapter_header(s2, "1. Giới thiệu")

add_bullets_block(s2, 0.55, 1.05, 6.25, 5.70, [
    ("q", "Bối cảnh & Lý do lựa chọn đề tài", ""),
    (1, "Sự dịch chuyển kiến trúc API", "Microservices và RESTful API trở thành trục giao tiếp chính của hệ thống thông tin nội bộ doanh nghiệp."),
    (1, "Đe dọa ủy quyền đứng số 1 OWASP", "Theo OWASP API Security Top 10 (2023), lỗ hổng BOLA/IDOR (API1:2023) và BFLA (API5:2023) chiếm nguy cơ thất thoát dữ liệu cao nhất."),
    ("q", "Vấn đề bảo mật trên hệ thống mục tiêu DVRA", ""),
    (1, "Mù quyền sở hữu đối tượng (RBAC Blindness)", "RolesBasedAuthChecker chỉ kiểm tra vai trò tĩnh (Customer/Employee/Chef), không đối chiếu Subject.id với Resource.owner_id."),
    (1, "Lộ chức năng & lạm dụng hành vi", "Khách hàng xóa được thực đơn (DELETE /menu/{id}), lộ endpoint /delivery và rủi ro cạo dữ liệu khi token nhân viên bị lộ."),
    ("takeaway", "Yêu cầu đặt ra", "Chuyển dịch từ RBAC tĩnh sang bộ máy ABAC đa thuộc tính kết hợp kiểm soát ngữ cảnh và hành vi."),
], base_pt=13.5)

s2.shapes.add_picture(str(FIG_DIR / "evidence_1_bola_code.png"), Inches(6.95), Inches(1.25), width=Inches(5.85))
add_fig_caption(s2, 6.95, 4.72, 5.85, "Hình 1", "Lỗ hổng BOLA thực tế trong mã nguồn gốc DVRA (get_order_service.py)")

add_diagram_box(
    s2, 6.95, 5.25, 5.85, 1.35,
    "Hệ quả khai thác thực tế trên DVRA (Port 8091)",
    "Tài khoản johndoe (User ID = 5, chủ Order #3) gửi GET /orders/1\n-> Hệ thống gốc trả về HTTP 200 OK kèm SĐT & địa chỉ của alicesmith (User ID = 6)!",
    fill_rgb=BG_RED_TINT, border_rgb=C_RED, title_rgb=C_RED, title_pt=12.5, sub_pt=11.0
)
set_notes(s2, "Phần 1 giới thiệu bối cảnh an toàn API nội bộ. Trên hệ thống thực nghiệm DVRA, Hình 1 chỉ ra lỗi BOLA ngay tại hàm get_order: hệ thống chỉ kiểm tra role Customer mà thiếu mệnh đề kiểm tra chủ sở hữu, khiến khách hàng John đọc trộm được đơn hàng số 1 của Alice.")


# ==============================================================================
# SLIDE 3: PHẦN 1. GIỚI THIỆU - Bảng khảo sát các công trình & cơ sở dữ liệu (100% DOI)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s3, 3, TOTAL_SLIDES)
add_chapter_header(s3, "1. Giới thiệu")

add_three_line_table(
    s3,
    "Bảng 1. Tổng hợp các công trình tiêu biểu về kiểm soát truy cập ABAC & bảo mật API (100% DOI xác thực)",
    0.55, 1.05,
    [2.15, 2.10, 2.05, 2.55, 3.35],
    ["Công trình (Năm)", "Mã DOI xuất bản", "Dữ liệu thực nghiệm", "Phương pháp / Mô hình", "Hạn chế cốt lõi"],
    [
        ["Hu et al. — NIST (2014)", "10.6028/NIST.SP.800-162", "Kiến trúc tham chiếu IAM", "Khung chuẩn PDP/PEP S-R-A-C", "Khung kiến trúc vĩ mô, chưa định nghĩa ML/XAI"],
        ["Xu & Stoller (2015)", "10.1109/TDSC.2014.2369048", "University, Healthcare", "Khai phá luật ABAC tham lam", "Giả định log sạch, nhạy nhiễu, thiếu PEP online"],
        ["Abu Jabal et al. (2020)", "10.1007/978-3-030-58951-6_26", "Amazon Kaggle & Synth.", "Polisma (Mining + Thống kê)", "Chưa khóa ngưỡng τ* độc lập & thiếu hiệu chuẩn"],
        ["Nobi et al. (2022)", "10.1145/3508398.3511497", "Amazon Kaggle & ABAC", "DLBAC (Mạng nơ-ron sâu)", "Hộp đen, không cam kết chặn tuyệt đối BOLA"],
        ["Huang et al. (2024)", "10.1145/3658644.3690227", "Ứng dụng Web/API CSDL", "BolaRay (Phân tích luồng tĩnh)", "Chỉ quét mã tĩnh offline, không chặn ngữ cảnh động"],
        ["Miao et al. (2026) [Gốc]", "10.1093/cybsec/tyag018", "SLR 48 nghiên cứu sơ cấp", "Khung lý thuyết CP4BP (CSA+SCP)", "Thuần lý thuyết khái niệm, thiếu engine thực thi"],
    ],
    font_pt=11.0,
    highlight_row_idx=5
)

add_bullets_block(s3, 0.55, 5.75, 12.2, 1.15, [
    ("takeaway", "Nhận xét tổng quan (16 ấn phẩm bình duyệt, 0% nguồn arXiv)", "Các nghiên cứu hiện tại phân cực giữa khung lý thuyết phòng ngừa tình huống (CP4BP) chưa có phần mềm thực thi và các mô hình học máy hộp đen thiếu rào cản bảo mật tất định."),
], base_pt=14.5)
set_notes(s3, "Bảng 1 trích xuất 6 công trình tiêu biểu từ tổng số 16 bài báo quốc tế có mã DOI đã kiểm chứng CrossRef 100% trong báo cáo Word. Trong đó bài báo gốc Q1 của Miao et al. năm 2026 đề xuất khung CP4BP nhưng hoàn toàn chưa có bộ máy thực thi kỹ thuật.")


# ==============================================================================
# SLIDE 4: PHẦN 1. GIỚI THIỆU - Khoảng trống nghiên cứu & Hạn chế phương pháp cũ
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s4, 4, TOTAL_SLIDES)
add_chapter_header(s4, "KHOẢNG TRỐNG TRONG NGHIÊN CỨU HIỆN TẠI", serif_upper=True)

add_bullets_block(s4, 0.70, 1.15, 11.9, 5.65, [
    ("q", "1. Khoảng trống về thực thi trực tuyến & giải quyết xung đột chính sách", ""),
    (1, "Thiếu bộ máy PEP/PDP thực chiến", "Khung CP4BP (Miao et al., 2026) dừng ở mức phân tích định tính 25 kỹ thuật SCP, chưa được cụ thể hóa thành Middleware chặn HTTP request thời gian thực."),
    (1, "Xung đột giữa luật cấp phép và rào cản ngữ cảnh", "Khi luật cho phép nhân viên tác nghiệp xung đột với luật cấm ngoài giờ hành chính, chiến lược Allow-Overrides truyền thống gây lọt tấn công."),
    ("q", "2. Khoảng trống giữa Luật biểu tượng cứng (Symbolic Rules) và Học máy (ML)", ""),
    (1, "ABAC thuần luật tĩnh", "Chặn chính xác BOLA/BFLA tường minh nhưng mù trước hành vi dùng tài khoản nhân viên hợp lệ để cạo dữ liệu hàng loạt (Stealth Credential Abuse)."),
    (1, "Học máy thuần túy (DLBAC)", "Bắt được bất thường thống kê nhưng dễ phát sinh báo động giả (False Positives) và suy giảm trên dữ liệu mất cân bằng nặng (5.79% Deny của Amazon)."),
    ("q", "3. Khoảng trống trong giao thức đánh giá công bằng", ""),
    (1, "Thiếu khóa ngưỡng τ* & kiểm định thống kê", "Nhiều nghiên cứu chỉ báo cáo Accuracy đơn lẻ, chưa tách tập Validation độc lập để khóa ngưỡng τ*, thiếu hiệu chuẩn Brier và khoảng tin cậy Bootstrap."),
    ("takeaway", "Định hướng cốt lõi", "Kết hợp rào cản cứng SCP-ABAC với nhánh học máy quan hệ hiệu chuẩn xác suất trên một giao thức đánh giá mù hoàn toàn."),
], base_pt=14.2)
set_notes(s4, "Slide 4 hệ thống hóa 3 nhóm khoảng trống lớn: thiếu bộ máy PEP/PDP phân giải xung đột trực tuyến, sự tách rời giữa luật cứng và học máy, cùng sự thiếu vắng giao thức khóa ngưỡng công bằng trên tập Validation.")


# ==============================================================================
# SLIDE 5: PHẦN 2. MỤC TIÊU NGHIÊN CỨU - Mục tiêu tổng quát, cụ thể, Phạm vi & Đối tượng
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s5, 5, TOTAL_SLIDES)
add_chapter_header(s5, "2. Mục tiêu và Phạm vi nghiên cứu")

add_bullets_block(s5, 0.55, 1.10, 6.25, 5.75, [
    ("q", "Mục tiêu tổng quát", ""),
    (1, "Xây dựng bộ máy chính sách ABAC lai hóa hai nhánh", "Kế thừa khung lý thuyết CP4BP (Oxford Q1, 2026) kết hợp học máy có hiệu chuẩn xác suất và XAI để bảo vệ hệ thống API nội bộ trước lỗ hổng ủy quyền."),
    ("q", "Các mục tiêu cụ thể", ""),
    (1, "Triển khai PEP/PDP chuẩn NIST SP 800-162", "Tích hợp Middleware đánh chặn trực tiếp trên FastAPI với 8 luật SCP và chiến lược phân tầng SCP-Hierarchical."),
    (1, "Phát triển nhánh Học máy Quan hệ & Shapley XAI", "Mã hóa tương tác cặp thuộc tính 5-Fold OOF M-Estimate kết hợp HistGBDT hiệu chuẩn Isotonic và giải thích nhân quả Shapley."),
    (1, "Thiết lập giao thức kiểm định đa tập dữ liệu", "Chống rò rỉ SHA-256, chia mù 70/15/15, khóa ngưỡng τ* trên Validation và kiểm định 1.000 vòng Bootstrap 95% CI."),
], base_pt=14.0)

add_diagram_box(
    s5, 7.05, 1.18, 5.70, 2.55,
    "❑ Đối tượng nghiên cứu",
    "• Mô hình thuộc tính Subject – Resource – Action – Context (S-R-A-C) và cơ chế kiểm tra quyền sở hữu thực thể (BOLA/IDOR).\n"
    "• Các chiến lược phân giải xung đột chính sách ABAC (Deny-Overrides, Allow-Overrides, First-Applicable, SCP-Hierarchical).\n"
    "• Mô hình lai hóa Luật biểu tượng + Học máy GBDT trên dữ liệu mất cân bằng.",
    fill_rgb=BG_NAVY_TINT, border_rgb=C_NAVY, title_rgb=C_NAVY, title_pt=14.5, sub_pt=12.0
)

add_diagram_box(
    s5, 7.05, 4.00, 5.70, 2.75,
    "❑ Phạm vi nghiên cứu & Ràng buộc đạo đức",
    "• Hệ thống mục tiêu: Damn Vulnerable RESTaurant API Game (DVRA) chạy cục bộ trên FastAPI 0.143 + PostgreSQL 17 (127.0.0.1:8091).\n"
    "• Dữ liệu đối chứng mở rộng: Tập dữ liệu doanh nghiệp công khai Kaggle/OpenML Amazon.com Employee Access (N = 32,769 mẫu).\n"
    "• Ràng buộc an toàn: Chỉ kiểm thử trên môi trường local hợp pháp; không tấn công hệ thống thật; không can thiệp tầng OS/RCE ngoài phạm vi ABAC.",
    fill_rgb=BG_RED_TINT, border_rgb=C_RED, title_rgb=C_RED, title_pt=14.5, sub_pt=12.0
)
set_notes(s5, "Phần 2 xác lập rõ mục tiêu tổng quát, 3 mục tiêu cụ thể, đối tượng và phạm vi nghiên cứu gói gọn trên hệ thống local DVRA và tập dữ liệu chuẩn quốc tế Amazon Employee Access.")


# ==============================================================================
# SLIDE 6: PHẦN 3. CƠ SỞ LÝ THUYẾT & PHƯƠNG PHÁP - Mô hình AAA, Bcrypt & JWT thực tế
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s6, 6, TOTAL_SLIDES)
add_chapter_header(s6, "3. Cơ sở lý thuyết và Phương pháp", sub_diamond="Mô hình bảo mật AAA & Cơ chế xác thực thực tế trong dự án")

# Top editable 3-pillar AAA Architecture flow
add_diagram_box(
    s6, 0.55, 1.50, 3.75, 2.15,
    "1. AUTHENTICATION (Xác thực)",
    "• Băm mật khẩu: Bcrypt + Salt tự động\n  (passlib CryptContext, schemes=['bcrypt'])\n• Cấp phát Token: POST /token (OAuth2)\n• Chuẩn Token: JWT HS256 (hạn 30 phút)",
    fill_rgb=BG_NAVY_TINT, border_rgb=C_NAVY, title_rgb=C_NAVY, title_pt=13.0, sub_pt=11.0
)
add_arrow_shape(s6, 4.38, 2.38, 0.38, 0.38, "right", C_NAVY)

add_diagram_box(
    s6, 4.82, 1.50, 3.75, 2.15,
    "2. AUTHORIZATION (Phân quyền)",
    "• Đánh chặn tại FastAPI PEP Middleware\n• Thẩm định 4 chiều: Subject, Resource,\n  Action, Context (NIST SP 800-162)\n• Chốt chặn sở hữu: s.id == r.owner_id",
    fill_rgb=BG_RED_TINT, border_rgb=C_RED, title_rgb=C_RED, title_pt=13.0, sub_pt=11.0
)
add_arrow_shape(s6, 8.65, 2.38, 0.38, 0.38, "right", C_RED)

add_diagram_box(
    s6, 9.08, 1.50, 3.70, 2.15,
    "3. ACCOUNTING (Kiểm toán & XAI)",
    "• Sinh mã định danh UUIDv4 duy nhất:\n  Header X-ABAC-Audit-ID & Latency-MS\n• Lưu vết winning_rule, tầng vi phạm SCP\n• Giải thích đóng góp thuộc tính Shapley",
    fill_rgb=BG_GREEN_TINT, border_rgb=BD_GREEN, title_rgb=BD_GREEN, title_pt=13.0, sub_pt=11.0
)

add_bullets_block(s6, 0.55, 3.85, 12.2, 3.05, [
    ("q", "Đối chiếu trung thực các cơ chế bảo mật thông tin xác thực trong mã nguồn DVRA", ""),
    (1, "Bảo vệ mật khẩu (Đã triển khai — app/apis/auth/utils/utils.py)", "Sử dụng thuật toán băm thích nghi Bcrypt tích hợp muối ngẫu nhiên (per-password cryptographic salt) qua Passlib, chống tấn công bảng cầu vồng (Rainbow Tables)."),
    (1, "Quản lý phiên & Khôi phục mật khẩu hiện có", "Sử dụng Stateless JWT ký số HMAC-SHA256 (SECRET_KEY, thời hạn 30 phút). Chức năng quên mật khẩu gốc dùng mã PIN 4 chữ số sinh bởi secrets.randbelow(10) gửi qua SĐT (hết hạn sau 15 phút)."),
    (1, "Phân định rõ với các cơ chế chưa triển khai (Hướng nâng cấp)", "Hệ thống DVRA thực tế KHÔNG sử dụng PBKDF2, chưa có xác thực qua Email SMTP và chưa lưu Refresh Token 256-bit dạng băm trong CSDL (được phân tích trung thực tại Phần 6 - Giới hạn nghiên cứu)."),
], base_pt=13.5)
set_notes(s6, "Ở Phần 3, em trình bày mô hình AAA bám sát 100% mã nguồn thực tế của dự án: mật khẩu được bảo vệ bằng Bcrypt có Salt tự động chứ không phải PBKDF2; xác thực dùng OAuth2 JWT HS256 30 phút; khôi phục mật khẩu dùng mã PIN 4 số qua số điện thoại; còn xác thực Email và Refresh Token 256-bit lưu băm được phân tách trung thực sang phần hướng phát triển.")


# ==============================================================================
# SLIDE 7: PHẦN 3. CƠ SỞ LÝ THUYẾT - Lỗ hổng BOLA/IDOR & Khung phòng ngừa CP4BP (CSA + SCP)
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s7, 7, TOTAL_SLIDES)
add_chapter_header(s7, "3. Cơ sở lý thuyết và Phương pháp", sub_diamond="Phân tích kịch bản tấn công BOLA/IDOR theo khung lý thuyết CP4BP")

# 4-stage Crime Script Analysis (CSA) horizontal editable diagram
stages = [
    ("Pha 1: Preparation", "Kẻ tấn công đăng ký/đăng nhập tài khoản Customer hợp lệ (POST /token) để lấy JWT.", BG_SLATE_TINT, BD_SLATE),
    ("Pha 2: Pre-condition", "Thu thập cấu trúc đường dẫn REST API (/orders/{id}, /menu/{id}) có tham số tuần tự.", BG_AMBER_TINT, BD_AMBER),
    ("Pha 3: Execution", "Thay đổi tham số ID sang tài nguyên của nạn nhân (GET /orders/1) hoặc gọi DELETE /menu/1.", BG_RED_TINT, C_RED),
    ("Pha 4: Post-condition", "RBAC gốc chỉ kiểm tra role='Customer' -> Trả về dữ liệu nhạy cảm (Chiếm đoạt thành công).", BG_RED_TINT, C_RED),
]
for idx, (st_title, st_desc, f_col, b_col) in enumerate(stages):
    x_pos = 0.55 + idx * 3.12
    add_diagram_box(s7, x_pos, 1.48, 2.82, 1.85, st_title, st_desc, fill_rgb=f_col, border_rgb=b_col, title_rgb=b_col, title_pt=12.5, sub_pt=10.5)
    if idx < 3:
        add_arrow_shape(s7, x_pos + 2.86, 2.25, 0.22, 0.30, "right", C_NAVY)

add_bullets_block(s7, 0.55, 3.52, 6.30, 3.35, [
    ("q", "Kỹ thuật hóa Khung CP4BP (Miao et al., 2026)", ""),
    (1, "Bản chất lỗ hổng BOLA & BFLA", "Phát sinh khi hệ thống tách rời danh tính người gọi (Subject) khỏi thuộc tính chủ sở hữu của bản ghi dữ liệu (Resource.owner_id)."),
    (1, "Can thiệp Phòng ngừa Tình huống (SCP)", "Đặt rào cản kiểm soát thuộc tính ngay trước tầng xử lý nghiệp vụ để bẻ gãy Pha 3 (Execution):"),
    (2, "Tăng nỗ lực (Increase Effort)", "Gia cố mục tiêu (Harden Targets) bằng kiểm tra khớp chủ sở hữu và cô lập mạng nội bộ."),
    (2, "Tăng rủi ro bị phát hiện (Increase Risk)", "Gắn mã giám sát kiểm toán Audit ID và đo lường bất thường tần suất truy vấn."),
], base_pt=13.5)

s7.shapes.add_picture(str(FIG_DIR / "evidence_2_bfla_code.png"), Inches(7.05), Inches(3.58), width=Inches(5.70))
add_fig_caption(s7, 7.05, 6.62, 5.70, "Hình 2", "Lỗi vô hiệu hóa kiểm tra quyền chức năng BFLA (delete_menu_item_service.py)")
set_notes(s7, "Slide 7 mô hình hóa chuỗi tấn công BOLA và BFLA theo đúng 4 pha Crime Script Analysis của bài báo gốc CP4BP, đồng thời đối chiếu bằng chứng mã nguồn thực tế tại Hình 2.")


# ==============================================================================
# SLIDE 8: PHẦN 3. CƠ SỞ LÝ THUYẾT - Bộ 8 Luật ABAC & Chiến lược phân tầng SCP-Hierarchical
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s8, 8, TOTAL_SLIDES)
add_chapter_header(s8, "3. Cơ sở lý thuyết và Phương pháp", sub_diamond="Thiết kế 8 Luật ABAC & Chiến lược xung đột SCP-Hierarchical")

add_three_line_table(
    s8,
    "Bảng 2. Ánh xạ 25 kỹ thuật SCP sang 8 quy tắc chính sách ABAC trong bộ máy PDP (abac_pdp.py)",
    0.55, 1.42,
    [1.85, 1.85, 0.95, 2.25, 5.30],
    ["Mã Luật (Rule ID)", "Phân tầng ưu tiên", "Hiệu lực", "Kỹ thuật SCP (CP4BP)", "Điều kiện thẩm định thuộc tính S – R – A – C"],
    [
        ["RULE_0_AUTH", "Tầng 1 (Hard Barrier)", "DENY", "Access Control (#3)", "Chặn yêu cầu thiếu JWT hợp lệ (trừ GET /menu công khai)"],
        ["RULE_2_NETWORK", "Tầng 1 (Hard Barrier)", "DENY", "Screen Entries (#4)", "Cô lập /delivery chỉ cho phép Chef/Employee từ internal_subnet"],
        ["RULE_3_PRIV_ESC", "Tầng 1 (Hard Barrier)", "DENY", "Control Tools (#5)", "Chặn hành động escalate (/users/update_role) nếu role != Chef"],
        ["RULE_5_BOLA", "Tầng 1 (Hard Barrier)", "DENY", "Harden Targets (#1)", "Chặn truy cập order/profile khi Customer có s.id != r.owner_id"],
        ["RULE_1_TEMPORAL", "Tầng 2 (Context)", "DENY", "Extend Guardianship (#6)", "Cấm thao tác create/update/delete khi time == after_hours"],
        ["RULE_4_MENU_BFLA", "Tầng 2 (Context)", "DENY", "Deflect Offenders (#8)", "Chặn Customer gọi create/update/delete trên tài nguyên menu_item"],
        ["RULE_6_STAFF", "Tầng 3 (Operational)", "ALLOW", "Rule Setting (#21)", "Cho phép Chef/Employee tác nghiệp hợp lệ trong business_hours"],
        ["RULE_7_CUSTOMER", "Tầng 3 (Operational)", "ALLOW", "Rule Setting (#21)", "Cho phép đọc menu công khai & Customer thao tác đúng tài nguyên sở hữu"],
    ],
    font_pt=10.8,
    highlight_row_idx=3
)

add_bullets_block(s8, 0.55, 5.92, 12.2, 0.95, [
    ("takeaway", "Đóng góp biến thể SCP-Hierarchical", "Phân giải xung đột theo thứ tự nghiêm ngặt Tầng 1 (Rào cản cốt lõi) > Tầng 2 (Ngữ cảnh ca trực/chức năng) > Tầng 3 (Cấp phép vận hành) > Default-Deny."),
], base_pt=14.0)
set_notes(s8, "Bảng 2 trình bày toàn bộ 8 quy tắc đã lập trình trong file abac_pdp.py, chia làm 3 tầng ưu tiên phòng ngừa tình huống rõ rệt để giải quyết triệt để bài toán xung đột chính sách.")


# ==============================================================================
# SLIDE 9: PHẦN 3. PHƯƠNG PHÁP - Sơ đồ Kiến trúc Hệ thống Lai hóa Hai Nhánh (Editable Native Diagram)
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s9, 9, TOTAL_SLIDES)
add_chapter_header(s9, "3. Cơ sở lý thuyết và Phương pháp", sub_diamond="Kiến trúc hệ thống PEP/PDP kết hợp Mô hình Lai hóa Hai Nhánh & XAI")

# Left bullets matching Slide 11 of template
add_bullets_block(s9, 0.50, 1.45, 4.65, 5.35, [
    ("q", "Kiến trúc tổng thể", ""),
    (1, "Điểm thực thi PEP Middleware", "Đánh chặn mọi HTTP Request trên FastAPI, trích xuất [S, R, A, C] từ JWT & PostgreSQL 17."),
    (1, "Nhánh 1 — Symbolic SCP-ABAC", "Thực thi 8 luật phân tầng SCP -> xuất vector trạng thái biểu tượng z_sym (5 chiều)."),
    (1, "Nhánh 2 — Relational & Telemetry", "Mã hóa độ gắn kết cặp thuộc tính 5-Fold OOF M-Estimate + 4 biến hành vi -> xuất z_stat."),
    (1, "Hợp nhất & Giải thích hậu kiểm", "Nối [z_sym || z_stat] qua HistGBDT hiệu chuẩn Isotonic + Cổng an toàn cứng & Shapley XAI."),
], base_pt=13.2)

# Right Native Editable Multi-Branch Block Diagram (modeled on Template Slide 11 BiModalNet diagram!)
add_diagram_box(s9, 5.35, 1.45, 7.45, 0.62, "HTTP Request  ->  FastAPI PEP Middleware (Trích xuất JWT, CSDL PostgreSQL & Viễn trắc)", "", fill_rgb=BG_SLATE_TINT, border_rgb=C_NAVY, title_rgb=C_NAVY, title_pt=11.5)
add_arrow_shape(s9, 6.85, 2.12, 0.28, 0.28, "down", C_NAVY)
add_arrow_shape(s9, 10.95, 2.12, 0.28, 0.28, "down", C_BLUE)

# Branch 1 (Left column of diagram)
add_diagram_box(s9, 5.35, 2.45, 3.35, 0.72, "Nhánh 1: Thuộc tính Rời rạc", "Subject, Resource, Action, Context", fill_rgb=BG_RED_TINT, border_rgb=C_RED, title_rgb=C_RED, title_pt=11.0, sub_pt=9.8)
add_arrow_shape(s9, 6.90, 3.20, 0.24, 0.22, "down", C_RED)
add_diagram_box(s9, 5.35, 3.45, 3.35, 0.80, "Bộ máy PDP 8 Luật SCP", "Phân giải 3 tầng SCP-Hierarchical\nVector biểu tượng z_sym", fill_rgb=BG_RED_TINT, border_rgb=C_RED, title_rgb=C_RED, title_pt=11.0, sub_pt=9.8)

# Branch 2 (Right column of diagram)
add_diagram_box(s9, 9.45, 2.45, 3.35, 0.72, "Nhánh 2: Quan hệ & Viễn trắc", "Cặp (Resource×Mgr/Dept) + Telemetry", fill_rgb=BG_NAVY_TINT, border_rgb=C_BLUE, title_rgb=C_BLUE, title_pt=11.0, sub_pt=9.8)
add_arrow_shape(s9, 11.00, 3.20, 0.24, 0.22, "down", C_BLUE)
add_diagram_box(s9, 9.45, 3.45, 3.35, 0.80, "5-Fold OOF M-Estimate Encoder", "Làm trơn tần suất + Chuẩn hóa số\nVector thống kê z_stat", fill_rgb=BG_NAVY_TINT, border_rgb=C_BLUE, title_rgb=C_BLUE, title_pt=11.0, sub_pt=9.8)

# Arrows converging to Fusion Center
add_arrow_shape(s9, 7.15, 4.30, 0.28, 0.26, "down", C_NAVY)
add_arrow_shape(s9, 10.75, 4.30, 0.28, 0.26, "down", C_NAVY)

add_diagram_box(
    s9, 5.85, 4.60, 6.45, 0.82,
    "Tầng Hợp nhất Nối kết:  z = Concatenate( z_sym , z_stat )",
    "Calibrated HistGradientBoosting (Isotonic)  +  Hard Safety Max-Gate (@ ngưỡng khóa τ*)",
    fill_rgb=BG_GREEN_TINT, border_rgb=BD_GREEN, title_rgb=BD_GREEN, title_pt=11.5, sub_pt=10.2
)
add_arrow_shape(s9, 7.45, 5.46, 0.26, 0.24, "down", BD_GREEN)
add_arrow_shape(s9, 10.45, 5.46, 0.26, 0.24, "down", BD_AMBER)

add_diagram_box(s9, 5.35, 5.74, 3.55, 0.72, "Thực thi Phán quyết HTTP", "ALLOW (200 OK) / DENY (403)\nHeader: X-ABAC-Audit-ID", fill_rgb=BG_GREEN_TINT, border_rgb=BD_GREEN, title_rgb=BD_GREEN, title_pt=11.0, sub_pt=9.5)
add_diagram_box(s9, 9.25, 5.74, 3.55, 0.72, "Giải thích Hậu kiểm XAI", "Exact Coalition Shapley (φ_j)\n+ Lý do Tầng vi phạm SCP", fill_rgb=BG_AMBER_TINT, border_rgb=BD_AMBER, title_rgb=BD_AMBER, title_pt=11.0, sub_pt=9.5)

add_fig_caption(s9, 5.35, 6.55, 7.45, "Hình 3", "Sơ đồ kiến trúc bộ máy ABAC lai hóa hai nhánh tích hợp PEP/PDP và XAI")
set_notes(s9, "Hình 3 trình bày sơ đồ kiến trúc hai nhánh hoàn toàn có thể chỉnh sửa trực tiếp trên PowerPoint: Nhánh 1 xử lý 8 luật biểu tượng SCP, Nhánh 2 mã hóa quan hệ OOF và viễn trắc, sau đó nối kết qua bộ phân loại HistGBDT hiệu chuẩn Isotonic và giải thích Shapley.")


# ==============================================================================
# SLIDE 10: PHẦN 3. PHƯƠNG PHÁP - Sơ đồ Quy trình Xác thực & Luồng Kiểm tra Quyền Sở hữu (BOLA)
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s10, 10, TOTAL_SLIDES)
add_chapter_header(s10, "3. Cơ sở lý thuyết và Phương pháp", sub_diamond="Quy trình xác thực JWT & Luồng kiểm tra quyền sở hữu phòng chống BOLA")

# Row 1: Registration & JWT Login Flow
tb_r1 = s10.shapes.add_textbox(Inches(0.55), Inches(1.38), Inches(12.0), Inches(0.35))
p_r1 = tb_r1.text_frame.paragraphs[0]
p_r1.text = "❑ A. Quy trình Đăng ký, Băm mật khẩu Bcrypt & Cấp phát JWT (Authentication Flow)"
p_r1.font.name = FONT_SAN
p_r1.font.size = Pt(14.5)
p_r1.font.bold = True
p_r1.font.color.rgb = C_NAVY

auth_steps = [
    ("1. POST /register", "Nhận username, password,\nhọ tên, số điện thoại", BG_SLATE_TINT, C_NAVY),
    ("2. Bcrypt + Salt", "passlib CryptContext.hash()\nlưu chuỗi băm vào bảng users", BG_NAVY_TINT, C_NAVY),
    ("3. POST /token", "Xác minh verify_password()\ntheo chuẩn OAuth2 Form", BG_NAVY_TINT, C_BLUE),
    ("4. Ký JWT HS256", "Đóng gói claim {'sub': user}\nhết hạn sau 30 phút", BG_GREEN_TINT, BD_GREEN),
]
for idx, (t_s, d_s, fc, bc) in enumerate(auth_steps):
    xp = 0.55 + idx * 3.12
    add_diagram_box(s10, xp, 1.80, 2.80, 1.25, t_s, d_s, fill_rgb=fc, border_rgb=bc, title_rgb=bc, title_pt=12.0, sub_pt=10.2)
    if idx < 3:
        add_arrow_shape(s10, xp + 2.85, 2.28, 0.22, 0.28, "right", C_NAVY)

# Row 2: Object Ownership Verification Flow (Anti-BOLA/IDOR)
tb_r2 = s10.shapes.add_textbox(Inches(0.55), Inches(3.25), Inches(12.2), Inches(0.35))
p_r2 = tb_r2.text_frame.paragraphs[0]
p_r2.text = "❑ B. Luồng đánh chặn PEP & Kiểm tra quyền sở hữu đối tượng phòng chống BOLA/IDOR (GET /orders/{order_id})"
p_r2.font.name = FONT_SAN
p_r2.font.size = Pt(14.5)
p_r2.font.bold = True
p_r2.font.color.rgb = C_NAVY

add_diagram_box(s10, 0.55, 3.72, 2.25, 1.55, "1. Client Request", "GET /orders/{id}\nHeader: Bearer <JWT>\nIP & Thời gian gọi", fill_rgb=BG_SLATE_TINT, border_rgb=C_NAVY, title_rgb=C_NAVY, title_pt=11.5, sub_pt=10.0)
add_arrow_shape(s10, 2.84, 4.35, 0.24, 0.28, "right", C_NAVY)

add_diagram_box(s10, 3.12, 3.72, 2.55, 1.55, "2. PEP Trích xuất", "• Giải mã JWT -> Subject.id, role\n• Truy vấn bảng orders:\n  lấy Resource.owner_id", fill_rgb=BG_NAVY_TINT, border_rgb=C_BLUE, title_rgb=C_BLUE, title_pt=11.5, sub_pt=10.0)
add_arrow_shape(s10, 5.71, 4.35, 0.24, 0.28, "right", C_BLUE)

add_diagram_box(s10, 5.99, 3.72, 2.85, 1.55, "3. PDP Thẩm định RULE_5", "Kiểm tra vai trò & sở hữu:\nRole ∈ {Chef, Employee}\nHOẶC Subject.id == owner_id ?", fill_rgb=BG_AMBER_TINT, border_rgb=BD_AMBER, title_rgb=BD_AMBER, title_pt=11.5, sub_pt=10.0)

# Two outcomes: Allow vs Deny
add_arrow_shape(s10, 8.90, 3.95, 0.35, 0.26, "right", BD_GREEN)
add_diagram_box(s10, 9.30, 3.55, 3.45, 1.05, "KHỚP (ALLOW) -> HTTP 200 OK", "Chuyển tiếp xuống Route Handler\nĐính kèm X-ABAC-Audit-ID", fill_rgb=BG_GREEN_TINT, border_rgb=BD_GREEN, title_rgb=BD_GREEN, title_pt=11.2, sub_pt=9.8)

add_arrow_shape(s10, 8.90, 4.88, 0.35, 0.26, "right", C_RED)
add_diagram_box(s10, 9.30, 4.72, 3.45, 1.15, "SAI KHÁC (DENY) -> HTTP 403", "Chặn đứng trước khi chạm Route!\nTrả JSON: RULE_5_BOLA_OWNERSHIP\n+ Audit ID & Lý do Tầng 1 SCP", fill_rgb=BG_RED_TINT, border_rgb=C_RED, title_rgb=C_RED, title_pt=11.2, sub_pt=9.8)

add_bullets_block(s10, 0.55, 5.98, 12.2, 0.90, [
    ("takeaway", "Ưu điểm kiến trúc Middleware", "Khắc phục lỗ hổng BOLA tập trung tại một điểm kiểm soát duy nhất (Single Point of Enforcement), không cần sửa từng hàm API riêng lẻ."),
], base_pt=13.8)
set_notes(s10, "Slide 10 minh họa chi tiết hai luồng xử lý cốt lõi: luồng đăng ký băm Bcrypt - cấp JWT ở nửa trên, và luồng PEP truy vấn owner_id từ PostgreSQL để chặn đứng BOLA ngay tại tầng Middleware ở nửa dưới.")


# ==============================================================================
# SLIDE 11: PHẦN 3. DỮ LIỆU & TIỀN XỬ LÝ - Hai bộ dữ liệu & Chống rò rỉ 70/15/15
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s11, 11, TOTAL_SLIDES)
add_chapter_header(s11, "3. Dữ liệu và Quy trình Tiền xử lý", sub_diamond="Đa tập dữ liệu thực nghiệm & Kiểm soát chống rò rỉ dữ liệu (Anti-Leakage)")

add_bullets_block(s11, 0.50, 1.42, 5.65, 5.45, [
    ("q", "1. Tập dữ liệu DVRA API v2.0 (N = 897 mẫu)", ""),
    (1, "Cấu trúc thuộc tính", "Bộ tứ [Subject, Resource, Action, Context] + 4 đặc trưng viễn trắc (req_rate/phút, entropy chuỗi ID, trust score, payload_kb)."),
    (1, "Phân bố nhãn", "471 mẫu hợp lệ ALLOW (52.51%) và 426 mẫu tấn công DENY (47.49%: BOLA, BFLA, Escalation, After-hours, Stealth Scraping)."),
    ("q", "2. Tập dữ liệu doanh nghiệp Amazon (N = 32,769)", ""),
    (1, "Nguồn công khai chuẩn hóa", "Kaggle / OpenML ID 4135; gồm 9 thuộc tính phân cấp vai trò và 7.518 mã tài nguyên nội bộ (RESOURCE)."),
    (1, "Mất cân bằng khắc nghiệt", "30.872 ALLOW (94.21%) vs 1.897 DENY (5.79%)."),
    ("q", "3. Tách tập mù 70/15/15 chống rò rỉ", ""),
    (1, "Khử trùng lặp SHA-256 trên X", "Giao tập băm Train ∩ Val = Train ∩ Test = Val ∩ Test = 0 tuyệt đối."),
], base_pt=13.0)

s11.shapes.add_picture(str(FIG_DIR / "fig_data_eda_distributions.png"), Inches(6.25), Inches(1.42), width=Inches(6.55))
add_fig_caption(s11, 6.25, 6.22, 6.55, "Hình 4", "Phân bố lực lượng thuộc tính, tỷ lệ phân tầng 70/15/15 và mật độ viễn trắc thực tế")
set_notes(s11, "Slide 11 trình bày đặc trưng của 2 bộ dữ liệu thực nghiệm: tập DVRA v2.0 gồm 897 mẫu và tập dữ liệu thực tế của tập đoàn Amazon gồm 32.769 mẫu với 7.518 tài nguyên, được chia mù 70% Train, 15% Validation và 15% Test không trùng lặp.")


# ==============================================================================
# SLIDE 12: PHẦN 3. PHƯƠNG PHÁP HUẤN LUYỆN - Công thức toán học & Giao thức khóa ngưỡng τ*
# ==============================================================================
s12 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s12, 12, TOTAL_SLIDES)
add_chapter_header(s12, "3. Cơ sở lý thuyết và Phương pháp", sub_diamond="Biểu diễn toán học, Hàm mất mát & Quy trình khóa ngưỡng τ* công bằng")

add_bullets_block(s12, 0.55, 1.42, 6.45, 5.40, [
    ("q", "Đầu ra mô hình & Hàm mất mát (Loss Function)", ""),
    (1, "Mã hóa quan hệ 5-Fold OOF M-Estimate", "Ước lượng rủi ro cặp thuộc tính (A, B) chỉ trên các fold huấn luyện (m = 5.0):\nα_AB = (n_ab · y_bar_ab + m · π_0) / (n_ab + m)"),
    (1, "Hàm mất mát Binary Cross-Entropy + Điều chuẩn L2", "Tối ưu chuỗi cây tăng cường F_M(z) trên không gian nối kết z = [z_sym || z_stat]:\nL(Θ) = - (1/N) Σ [ y_i log p_i + (1 - y_i) log(1 - p_i) ] + λ Σ ||w_m||²"),
    (1, "Cổng hợp nhất bảo toàn an toàn & Isotonic Calibration", "p_final(x) = max( 0.999 · I[PDP_Tier1_2(x) == DENY],  g_iso(σ(F_M(z))) )\n-> Cam kết chặn 100% vi phạm luật cứng đồng thời phát hiện bất thường hành vi."),
], base_pt=13.2)

add_diagram_box(
    s12, 7.20, 1.48, 5.55, 4.55,
    "❑ Quy trình khóa ngưỡng τ* (Chuẩn vận hành công bằng)",
    "1. Huấn luyện độc lập trên tập Train (70%):\n"
    "   • Toàn bộ bộ mã hóa OOF, OneHotEncoder, Scaler và trọng số mô hình chỉ được khớp trên tập Train.\n\n"
    "2. Chọn và khóa ngưỡng τ* trên Validation (15%):\n"
    "   • Tìm τ* = argmax_τ Macro-F1(y_val, I[p_val ≥ τ]).\n"
    "   • Mỗi mô hình baseline và mô hình đề xuất đều tìm τ* riêng trên chính tập Validation của mình.\n\n"
    "3. Đóng băng hoàn toàn khi đánh giá Blind Test (15%):\n"
    "   • Giữ cố định trọng số và τ* khi chạy Test; kèm 1.000 vòng Bootstrap ước lượng khoảng tin cậy 95%.",
    fill_rgb=BG_NAVY_TINT, border_rgb=C_NAVY, title_rgb=C_NAVY, title_pt=13.5, sub_pt=11.5
)

add_bullets_block(s12, 0.55, 6.18, 12.2, 0.75, [
    ("takeaway", "Ý nghĩa học thuật", "Loại bỏ hoàn toàn hiện tượng tinh chỉnh ngưỡng ngầm trên tập Test (Test-set Threshold Leakage), đảm bảo so sánh minh bạch."),
], base_pt=13.8)
set_notes(s12, "Tương tự phong cách trình bày phương pháp toán học trong mẫu, Slide 12 nêu rõ công thức làm trơn M-estimate OOF, hàm mất mát Binary Cross-Entropy, cổng hợp nhất an toàn và giao thức khóa ngưỡng τ* trên tập Validation.")


# ==============================================================================
# SLIDE 13: PHẦN 4. KẾT QUẢ THỰC NGHIỆM - Triển khai PEP/PDP & Kiểm thử BOLA trực tiếp
# ==============================================================================
s13 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s13, 13, TOTAL_SLIDES)
add_chapter_header(s13, "4. Kết quả thực nghiệm", sub_diamond="Hiện thực hóa PEP Middleware & Minh chứng chặn tấn công BOLA/IDOR")

add_bullets_block(s13, 0.50, 1.42, 5.35, 5.35, [
    ("q", "Các thành phần bảo mật đã triển khai thực tế", ""),
    (1, "ABAC PDP Engine (abac_pdp.py — 270 dòng)", "Hiện thực hóa 8 quy tắc SCP và 4 chiến lược kết hợp chính sách (Deny-Overrides, Allow-Overrides, First-Applicable, SCP-Hierarchical)."),
    (1, "FastAPI PEP Middleware (abac_pep_middleware.py)", "Đăng ký trực tiếp vào init_app.py; tự động giải mã JWT, truy vấn chủ sở hữu đơn hàng từ PostgreSQL 17 và trả JSON giải thích lỗi 403."),
    (1, "Dual-Branch ML & XAI (abac_hybrid_ml.py)", "Bộ mã hóa quan hệ SmoothedRelationalEncoder (5-Fold OOF) và hàm tính giá trị Shapley hoán vị chính xác."),
    ("takeaway", "Kết quả đối chứng", "Truy cập đúng chủ sở hữu trả về 200 OK; đổi ID sang đơn hàng người khác bị chặn đứng 403 Forbidden kèm Audit ID."),
], base_pt=12.8)

s13.shapes.add_picture(str(FIG_DIR / "evidence_5_demo_requests.png"), Inches(6.05), Inches(1.50), width=Inches(6.75))
add_fig_caption(s13, 6.05, 5.38, 6.75, "Hình 5", "Đối chiếu phản hồi HTTP thực tế: Hợp lệ (200 OK) vs Tấn công BOLA (403 Forbidden)")
set_notes(s13, "Bước sang Phần 4 Kết quả thực nghiệm, Slide 13 trình bày các module mã nguồn đã triển khai thực tế trong FastAPI và ảnh chụp kết quả kiểm thử đối đầu giữa request chính chủ và request tấn công BOLA.")


# ==============================================================================
# SLIDE 14: PHẦN 4. KẾT QUẢ THỰC NGHIỆM - Bảng tổng hợp 8 ca kiểm thử tích hợp HTTP Live
# ==============================================================================
s14 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s14, 14, TOTAL_SLIDES)
add_chapter_header(s14, "4. Kết quả thực nghiệm")

http_rows = []
for c in E2E["cases"]:
    http_rows.append([
        c["test_case"].replace("_", " "),
        c["http_request"],
        str(c["expected_status"]),
        str(c["actual_status"]),
        str(c["winning_rule"]),
        f"{c['e2e_latency_ms']:.2f} ms",
        "PASS" if c["passed"] else "FAIL"
    ])

add_three_line_table(
    s14,
    "Bảng 3. Kết quả kiểm thử tích hợp HTTP trực tiếp qua FastAPI PEP Middleware + PostgreSQL 17 (8/8 kịch bản)",
    0.50, 1.05,
    [3.25, 2.05, 0.95, 0.95, 2.35, 1.35, 1.35],
    ["Kịch bản kiểm thử bảo mật", "HTTP Request", "Kỳ vọng", "Thực tế", "Luật PDP kích hoạt", "Độ trễ E2E", "Kết quả"],
    http_rows,
    font_pt=10.8,
    highlight_row_idx=4
)

add_bullets_block(s14, 0.55, 5.80, 12.2, 1.05, [
    ("takeaway", "Đánh giá kiểm thử tích hợp (scripts/test_pep_live_http.py)", f"Đạt tỷ lệ vượt qua {E2E['passed_tests']}/{E2E['total_tests']} kịch bản (100% PASS) trên ngăn xếp ASGI/PostgreSQL thật; chặn chính xác BOLA, BFLA, Dark Endpoint, Leo quyền và thao tác ngoài giờ."),
], base_pt=14.0)
set_notes(s14, "Bảng 3 tổng hợp toàn bộ 8 trường hợp kiểm thử HTTP thực tế chạy trực tiếp trên ứng dụng FastAPI kết nối PostgreSQL 17. Cả 8 kịch bản đều đạt PASS 100%, bao gồm ca kiểm thử BOLA của tài khoản johndoe truy cập trái phép đơn hàng số 1.")


# ==============================================================================
# SLIDE 15: PHẦN 4. KẾT QUẢ THỰC NGHIỆM - Phân tích 4 Chiến lược xung đột chính sách
# ==============================================================================
s15 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s15, 15, TOTAL_SLIDES)
add_chapter_header(s15, "4. Kết quả thực nghiệm", sub_diamond="Đánh giá 4 chiến lược giải quyết xung đột chính sách ABAC (120 mẫu chuẩn)")

conf_res = BENCH["abac_conflict_resolution_ablation"]
add_three_line_table(
    s15,
    "Bảng 4. So sánh Baseline RBAC và 4 chiến lược phân giải xung đột trên tập kiểm thử luật chuẩn (N = 120, tỷ lệ xung đột 12.5%)",
    0.55, 1.42,
    [2.85, 1.35, 1.55, 1.45, 1.55, 1.55, 1.90],
    ["Chiến lược chính sách", "Accuracy", "Recall (Attack)", "F1 (Attack)", "Lọt tấn công (FN)", "Tỷ lệ xung đột", "Độ trễ PDP P99"],
    [
        ["Baseline RBAC (DVRA gốc)", "61.67%", "0.00%", "0.00%", "46 / 46", "0.00%", "0.0005 ms"],
        ["ABAC — ALLOW_OVERRIDES", "87.50%", "67.39%", "80.52%", "15 / 46", "12.50% (15 ca)", "0.0131 ms"],
        ["ABAC — FIRST_APPLICABLE", "100.00%", "100.00%", "100.00%", "0 / 46", "12.50% (15 ca)", "0.0126 ms"],
        ["ABAC — DENY_OVERRIDES", "100.00%", "100.00%", "100.00%", "0 / 46", "12.50% (15 ca)", "0.0214 ms"],
        ["ABAC — SCP_HIERARCHICAL (Đề xuất)", "100.00%", "100.00%", "100.00%", "0 / 46", "12.50% (15 ca)", "0.0617 ms"],
    ],
    font_pt=11.2,
    highlight_row_idx=4
)

add_bullets_block(s15, 0.55, 4.70, 12.2, 2.15, [
    ("q", "Phân tích nguyên nhân lỗi xung đột & ưu thế của SCP-Hierarchical", ""),
    (1, "Vì sao ALLOW_OVERRIDES thất bại (lọt 15/46 ca)?", "Trong 15 mẫu xung đột (khách hàng/nhân viên đã xác thực gửi yêu cầu biến đổi dữ liệu ngoài giờ làm việc), RULE_7/RULE_6 (ALLOW) ghi đè lên RULE_1_TEMPORAL (DENY), làm thủng rào cản ngữ cảnh."),
    (1, "Khác biệt cốt lõi của SCP_HIERARCHICAL so với DENY_OVERRIDES", "Cùng đạt độ đóng an toàn 100% (FN = 0), nhưng SCP_HIERARCHICAL phân tách tường minh nhãn kiểm toán '[SCP Tier 1 Hard Barrier]' (tấn công sở hữu/xác thực) và '[SCP Tier 2 Context Barrier]' (vi phạm ca trực), trong khi độ trễ CPU nội tại P99 chỉ tốn 0.0617 ms."),
], base_pt=13.5)
set_notes(s15, "Bảng 4 trình bày kết quả thực nghiệm kiểm thử xung đột chính sách: có 15/120 mẫu kích hoạt đồng thời luật Allow và luật Deny. Chiến lược Allow-Overrides để lọt toàn bộ 15 ca này, trong khi SCP-Hierarchical chặn đứng 100% kèm phân tầng mức độ nghiêm trọng cho SOC.")


# ==============================================================================
# SLIDE 16: PHẦN 4. KẾT QUẢ THỰC NGHIỆM - Đối chứng 5 Mô hình trên DVRA v2.0 (Có Stealth Abuse)
# ==============================================================================
s16 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s16, 16, TOTAL_SLIDES)
add_chapter_header(s16, "4. Kết quả thực nghiệm")

dv_m = BENCH["dvra_internal_api_benchmark"]["models"]
add_three_line_table(
    s16,
    "Bảng 5. Kết quả đối chứng 5 mô hình trên tập Blind Test DVRA v2.0 (N_test = 135, khóa ngưỡng τ* từ Validation)",
    0.55, 0.98,
    [3.35, 1.05, 1.30, 1.30, 1.45, 1.25, 1.25, 1.25],
    ["Mô hình đối chứng", "τ* (Val)", "Accuracy", "Macro-F1", "Recall (Deny)", "AUROC", "AUPRC", "FP / FN"],
    [
        ["Proposed Dual-Branch Hybrid (Ours)", "0.10", "100.00%", "1.0000", "100.00%", "1.0000", "1.0000", "0 / 0"],
        ["Pure ML Neural MLP (Không có SCP)", "0.23", "98.52%", "0.9852", "100.00%", "1.0000", "1.0000", "2 / 0"],
        ["Symbolic ABAC (SCP Rules Only)", "0.50", "86.67%", "0.8619", "71.88%", "0.8594", "0.8521", "0 / 18"],
        ["Symbolic ABAC (Allow-Overrides)", "0.50", "75.56%", "0.7320", "48.44%", "0.7422", "0.7288", "0 / 33"],
        ["Baseline Static RBAC (DVRA gốc)", "0.50", "52.59%", "0.3447", "0.00%", "0.5000", "0.4741", "0 / 64"],
    ],
    font_pt=11.0,
    highlight_row_idx=0
)

s16.shapes.add_picture(str(FIG_DIR / "fig_dvra_benchmark_comparison.png"), Inches(0.55), Inches(3.85), width=Inches(6.65))
add_bullets_block(s16, 7.35, 3.90, 5.45, 2.95, [
    ("q", "Phân tích đóng góp từng nhánh (Ablation)", ""),
    (1, "Nếu bỏ nhánh ML (chỉ giữ SCP Rules)", "Chặn 100% BOLA/BFLA (FP=0) nhưng bỏ lọt 18 ca dùng token nhân viên hợp lệ cạo đơn hàng tốc độ cao (Recall giảm còn 71.88%)."),
    (1, "Nếu bỏ nhánh SCP (chỉ dùng Pure ML)", "Bắt được cạo dữ liệu ngầm nhưng chặn nhầm 2 yêu cầu hợp lệ (FP=2)."),
    ("takeaway", "Kết hợp hai nhánh", "Đạt 100% trên tập Test DVRA v2.0 (FP=0, FN=0)."),
], base_pt=12.8)
set_notes(s16, "Slide 16 chứng minh vai trò không thể thay thế của kiến trúc hai nhánh trên tập DVRA mở rộng có tấn công cạo dữ liệu ngầm: dùng riêng luật tĩnh thì lọt 18 ca hành vi, dùng riêng mạng nơ-ron thì bị 2 ca báo động giả, còn hợp nhất hai nhánh loại bỏ hoàn toàn cả FP và FN.")


# ==============================================================================
# SLIDE 17: PHẦN 4. KẾT QUẢ THỰC NGHIỆM - Đối chứng trên Kaggle Amazon Access (N = 32,769)
# ==============================================================================
s17 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s17, 17, TOTAL_SLIDES)
add_chapter_header(s17, "4. Kết quả thực nghiệm")

amz_m = BENCH["amazon_kaggle_enterprise_benchmark"]["models"]
add_bullets_block(s17, 0.55, 0.95, 12.2, 1.25, [
    ("q", "Đối chứng quy mô doanh nghiệp trên tập dữ liệu công khai Kaggle Amazon Employee Access (N = 32,769)", ""),
    (1, "Giao thức mù hoàn toàn", "Huấn luyện trên 22.938 mẫu Train, tối ưu và khóa ngưỡng τ* trên 4.915 mẫu Validation, đóng băng đánh giá trên 4.916 mẫu Blind Test (tỷ lệ lớp dương DENY chỉ chiếm 5.79%)."),
], base_pt=14.0)

add_three_line_table(
    s17,
    "Bảng 6. Kết quả tổng hợp trên tập Blind Test Amazon (N_test = 4.916, kèm khoảng tin cậy 95% qua 1.000 vòng Bootstrap)",
    0.55, 2.28,
    [3.35, 0.95, 1.20, 1.20, 2.20, 2.20, 1.10],
    ["Mô hình (Khóa τ* từ Validation)", "τ*", "TEST_ACC", "Macro-F1", "AUROC [95% CI]", "AUPRC [95% CI]", "Brier↓"],
    [
        ["Proposed Dual-Branch SCP Hybrid (Ours)", "0.36", "94.16%", "0.7250", "0.8427 [0.811, 0.871]", "0.4572 [0.396, 0.523]", "0.0739"],
        ["DLBAC Deep MLP (CODASPY'22 Proxy)", "0.23", "93.92%", "0.7183", "0.8155 [0.785, 0.847]", "0.4228 [0.363, 0.482]", "0.0435"],
        ["Logistic Regression (L2 One-Hot)", "0.69", "91.86%", "0.7003", "0.8413 [0.813, 0.870]", "0.3816 [0.324, 0.448]", "0.0957"],
        ["Random Forest ABAC (200 Trees)", "0.52", "93.23%", "0.6601", "0.7841 [0.753, 0.813]", "0.3282 [0.273, 0.382]", "0.1749"],
        ["Static RBAC Baseline (Role Title Only)", "0.15", "91.62%", "0.5397", "0.6452 [0.613, 0.678]", "0.1062 [0.086, 0.138]", "0.0538"],
    ],
    font_pt=11.2,
    highlight_row_idx=0
)

add_bullets_block(s17, 0.55, 5.55, 12.2, 1.35, [
    ("takeaway", "Kết quả nổi bật", "Mô hình đề xuất dẫn đầu đồng thời cả 4 chỉ số ACC (94.16%), Macro-F1 (0.7250), AUROC (0.8427) và AUPRC (0.4572 — tăng +330.5% so với Static RBAC và +8.1% so với DLBAC Deep MLP)."),
], base_pt=14.2)
set_notes(s17, "Bố cục Slide 17 được thiết kế chuẩn theo Bảng 4 của slide mẫu: kiểm chứng khách quan trên 4.916 mẫu test thực tế của Amazon, nơi mô hình đề xuất đứng đầu toàn diện trên cả Accuracy, Macro-F1, AUROC và AUPRC.")


# ==============================================================================
# SLIDE 18: PHẦN 4. KẾT QUẢ - Đường cong ROC / PR trên dữ liệu mất cân bằng (Matches Template Slide 16)
# ==============================================================================
s18 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s18, 18, TOTAL_SLIDES)
add_chapter_header(s18, "4. Kết quả thực nghiệm")

add_bullets_block(s18, 0.50, 1.10, 4.75, 5.75, [
    ("q", "Bộ chỉ số: AUROC / AUPRC & ACC@τ*", ""),
    (1, "AUROC (0.8427)", "Đo khả năng phân biệt tổng thể trên toàn miền ngưỡng; vượt trội rõ rệt so với chỉ dùng chức danh vai trò RBAC (0.6452)."),
    (1, "AUPRC (0.4572 vs 0.0579 random)", "Thước đo quyết định khi dữ liệu mất cân bằng nặng (chỉ 5.79% mẫu bị từ chối DENY). Đường cong đỏ của mô hình đề xuất duy trì Precision cao nhất ở vùng Recall trung – cao."),
    (1, "Điểm vận hành ACC@τ* (94.16%)", "Đánh giá đúng tại ngưỡng τ* = 0.36 đã khóa cứng từ tập Validation, phản ánh trung thực hiệu quả khi đưa vào vận hành thực tế."),
], base_pt=13.5)

s18.shapes.add_picture(str(FIG_DIR / "fig_amazon_roc_pr_curves.png"), Inches(5.35), Inches(1.30), width=Inches(7.45))
add_fig_caption(s18, 5.35, 4.95, 7.45, "Hình 6", "Đường cong ROC (trái) và Precision–Recall (phải) của 5 mô hình trên tập Blind Test Amazon")
set_notes(s18, "Slide 18 phân tích sâu đường cong ROC và Precision-Recall tương tự Slide 16 của file mẫu. Đặc biệt trên dữ liệu mất cân bằng 5.79% của Amazon, chỉ số AUPRC 0.4572 cao gấp gần 8 lần mức ngẫu nhiên.")


# ==============================================================================
# SLIDE 19: PHẦN 4. KẾT QUẢ - Hiệu chuẩn xác suất, Bootstrap CI & Ổn định theo Seed
# ==============================================================================
s19 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s19, 19, TOTAL_SLIDES)
add_chapter_header(s19, "4. Kết quả thực nghiệm")

add_bullets_block(s19, 0.50, 1.05, 5.05, 5.80, [
    ("q", "Hiệu chuẩn xác suất & Độ ổn định đa Seed", ""),
    (1, "Hiệu chuẩn Isotonic (Brier = 0.0739)", "Đường Reliability (xanh lá) bám sát đường chéo lý tưởng y = x, khắc phục hiện tượng lệch xác suất của Logistic cân bằng trọng số (Brier = 0.0957)."),
    (1, "Bootstrap phi tham số 1.000 vòng", "Khoảng tin cậy 95% của AUROC [0.811, 0.871] và Macro-F1 [0.697, 0.752] tách biệt hoàn toàn khỏi Static RBAC và Random Forest."),
    (1, "Ổn định qua 3 Seeds {42, 123, 999}", "Huấn luyện lặp lại độc lập cho kết quả hội tụ rất hẹp:\n• ACC: 94.25% ± 0.08%\n• AUROC: 0.8434 ± 0.0016\n• Macro-F1: 0.7272 ± 0.0034"),
    ("takeaway", "Độ tin cậy vận hành", "Xác suất đầu ra phản ánh đúng mức rủi ro thực nghiệm, cho phép thiết lập chính sách kiểm soát theo ngưỡng rủi ro."),
], base_pt=13.0)

s19.shapes.add_picture(str(FIG_DIR / "fig_calibration_and_bootstrap.png"), Inches(5.65), Inches(1.28), width=Inches(7.15))
add_fig_caption(s19, 5.65, 4.78, 7.15, "Hình 7", "Biểu đồ hiệu chuẩn xác suất (Reliability Diagram) và khoảng tin cậy 95% Bootstrap")

add_three_line_table(
    s19, "", 5.65, 5.20, [1.85, 1.15, 1.35, 1.35, 1.45],
    ["Hạt giống (Seed)", "τ* (Val)", "Accuracy", "Macro-F1", "AUROC"],
    [
        ["Seed = 42", "0.36", "94.14%", "0.7227", "0.8412"],
        ["Seed = 123", "0.36", "94.32%", "0.7281", "0.8450"],
        ["Seed = 999", "0.36", "94.28%", "0.7308", "0.8440"],
    ],
    font_pt=10.5
)
set_notes(s19, "Slide 19 tổng hợp kết quả hiệu chuẩn xác suất, khoảng tin cậy Bootstrap 1.000 lần và bảng kiểm tra độ ổn định qua 3 hạt giống ngẫu nhiên 42, 123 và 999 với độ lệch chuẩn AUROC chỉ 0.0016.")


# ==============================================================================
# SLIDE 20: PHẦN 4. KẾT QUẢ - Giải thích hậu kiểm XAI bằng giá trị Shapley (Matches Template Slide 24)
# ==============================================================================
s20 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s20, 20, TOTAL_SLIDES)
add_chapter_header(s20, "4. Kết quả thực nghiệm")

add_bullets_block(s20, 0.50, 1.08, 4.75, 5.75, [
    ("q", "Giải thích hậu kiểm XAI: Coalition Shapley", ""),
    (1, "Trên hệ thống API nội bộ DVRA (Hình a)", "Điểm tin cậy lịch sử phiên tel_hist_trust (|φ| = 0.4281), nhánh luật biểu tượng sym_pdp_deny (|φ| = 0.1009) và tốc độ truy vấn tel_req_rate_min (|φ| = 0.0167) giữ vai trò trụ cột quyết định."),
    (1, "Trên dữ liệu doanh nghiệp Amazon (Hình b)", "Tương tác cặp MGR_ID × ROLE_DEPTNAME (|φ| = 0.0197), độ tin cậy quản lý MGR_ID_trust_rate (0.0138) và RESOURCE_trust_rate (0.0103) dẫn đầu mức đóng góp Shapley."),
    ("takeaway", "Bằng chứng cơ chế bảo mật thực", "XAI chứng minh mô hình ra quyết định dựa trên kết hợp rào cản luật SCP, hành vi phiên và quan hệ Quản lý – Phòng ban – Tài nguyên thực sự."),
], base_pt=13.0)

s20.shapes.add_picture(str(FIG_DIR / "fig_xai_shap_attributions.png"), Inches(5.35), Inches(1.30), width=Inches(7.45))
add_fig_caption(s20, 5.35, 4.95, 7.45, "Hình 8", "Đóng góp trung bình |Shapley Value| của các thuộc tính trên DVRA v2.0 (a) và Amazon Access (b)")
set_notes(s20, "Slide 20 trình bày kết quả giải thích hậu kiểm bằng giá trị Shapley, làm sáng tỏ cơ chế ra quyết định bên trong mô hình ở cả hai bộ dữ liệu.")


# ==============================================================================
# SLIDE 21: PHẦN 5. THẢO LUẬN (Matches Template Slide 26 style)
# ==============================================================================
s21 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s21, 21, TOTAL_SLIDES)
add_chapter_header(s21, "5. Thảo luận")

add_bullets_block(s21, 0.65, 1.12, 12.0, 5.75, [
    ("q", "Phân tích hiệu quả bảo mật & Những vấn đề đã giải quyết được", ""),
    (1, "Triệt tiêu lỗ hổng ủy quyền cấp đối tượng & chức năng", "Chuyển hóa thành công khung lý thuyết CP4BP (Miao et al., 2026) thành bộ máy PEP/PDP chặn đứng 100% kịch bản BOLA, BFLA, Dark Endpoint và leo quyền trên FastAPI (8/8 kịch bản HTTP thật đạt PASS)."),
    (1, "Bù đắp khuyết điểm giữa Luật tĩnh và Học máy", "Trên DVRA v2.0, kiến trúc hai nhánh khắc phục trọn vẹn 18 ca lọt cạo dữ liệu ngầm của ABAC thuần luật và loại bỏ 2 ca chặn nhầm (FP) của mạng nơ-ron đơn nhánh; trên tập Amazon 32.769 mẫu, cải thiện AUPRC lên 0.4572 (+8.1% so với DLBAC)."),
    (1, "Độ trễ vận hành thời gian thực", "Độ trễ phán quyết nội tại của PDP thuần luật đạt P99 = 0.0617 ms và mô hình lai đạt P99 < 0.35 ms, hoàn toàn không gây nghẽn cổ chai cho API Gateway."),
    ("q", "Đánh giá ưu điểm, hạn chế khi triển khai & khả năng ứng dụng thực tế", ""),
    (1, "Ưu điểm triển khai", "Kiến trúc Middleware độc lập giúp tích hợp vào các hệ thống FastAPI/Microservices hiện hữu mà không phải viết lại logic kiểm tra quyền rải rác trong từng controller; hỗ trợ sẵn header kiểm toán X-ABAC-Audit-ID cho SOC."),
    (1, "Đánh đổi thực tế", "Mỗi request tới tài nguyên đơn hàng cần 1 truy vấn tra cứu owner_id trong PostgreSQL (độ trễ toàn trình E2E trung bình ~71.7 ms trong môi trường test local), có thể tối ưu thêm bằng bộ đệm Redis ở quy mô lớn."),
], base_pt=13.8)
set_notes(s21, "Phần 5 thảo luận tổng hợp hiệu quả của giải pháp, lý giải sự cộng hưởng giữa hai nhánh, đồng thời đánh giá khách quan chi phí truy vấn cơ sở dữ liệu khi triển khai PEP Middleware thực tế.")


# ==============================================================================
# SLIDE 22: PHẦN 6. GIỚI HẠN CỦA NGHIÊN CỨU (Matches Template Slide 27 style)
# ==============================================================================
s22 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s22, 22, TOTAL_SLIDES)
add_chapter_header(s22, "6. Giới hạn của nghiên cứu")

add_bullets_block(s22, 0.65, 1.12, 12.0, 5.75, [
    ("q", "1. Giới hạn về phạm vi lỗ hổng & Các cơ chế xác thực chưa triển khai", ""),
    (1, "Phạm vi lỗ hổng chưa can thiệp trong DVRA", "Bộ máy ABAC tập trung giải quyết bài toán kiểm soát truy cập (BOLA, BFLA, Privilege Escalation); chưa xử lý lỗ hổng SSRF qua tham số image_url (Level 4) và Command Injection / RCE tại endpoint /admin/stats/disk (Level 5)."),
    (1, "Cơ chế quản lý Token & Xác thực tài khoản", "Hệ thống vẫn dùng Stateless JWT của DVRA gốc (chưa triển khai cơ chế Refresh Token ngẫu nhiên 256-bit lưu dưới dạng băm SHA-256 để thu hồi phiên tức thời, và chưa có xác thực đa kênh qua Email/OTP chuẩn)."),
    ("q", "2. Giới hạn về dữ liệu thực nghiệm & Chi phí tính toán XAI", ""),
    (1, "Tính phụ thuộc miền của nhánh luật cứng", "8 quy tắc biểu tượng ở Nhánh 1 được thiết kế chuyên biệt cho miền nghiệp vụ nhà hàng DVRA; khi áp dụng sang miền y tế hoặc tài chính cần ánh xạ lại lược đồ thuộc tính sở hữu."),
    (1, "Thiếu ngữ cảnh thời gian/mạng trong tập Amazon", "Dữ liệu công khai Kaggle Amazon (32.769 mẫu) đã ẩn danh hóa thành mã số nguyên và không có trường timestamp/IP, nên chỉ kiểm chứng được nhánh quan hệ thuộc tính Subject–Resource."),
    (1, "Chi phí giải thích Shapley trực tuyến", "Tính hoán vị Shapley cục bộ tốn khoảng 4–8 ms/request; ở tải cao (>10.000 RPS) cần tách sang hàng đợi kiểm toán bất đồng bộ (Async Worker) chỉ chạy cho các truy vấn bị từ chối."),
], base_pt=13.6)
set_notes(s22, "Phần 6 trình bày thẳng thắn và trung thực các giới hạn của đồ án: những lỗ hổng ngoài phạm vi phân quyền như SSRF/RCE, những tính năng như Refresh Token 256-bit lưu băm hay xác thực Email chưa có trong bản hiện tại, cũng như giới hạn ẩn danh của tập dữ liệu Amazon.")


# ==============================================================================
# SLIDE 23: PHẦN 7. KẾT LUẬN & TÀI LIỆU THAM KHẢO CHỌN LỌC (Matches Template Slide 28-29)
# ==============================================================================
s23 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s23, 23, TOTAL_SLIDES)
add_chapter_header(s23, "7. Kết luận & Tài liệu tham khảo")

add_bullets_block(s23, 0.55, 1.02, 12.2, 2.85, [
    ("q", "Tổng kết kết quả đạt được & Hướng phát triển", ""),
    (1, "Kết quả cốt lõi", "Xây dựng hoàn chỉnh bộ máy PEP/PDP chuẩn NIST SP 800-162 kết hợp nhánh học máy quan hệ hiệu chuẩn Isotonic và Shapley XAI; khóa ngưỡng τ* công bằng trên Validation đạt 100% trên DVRA v2.0 (8/8 live HTTP tests PASS) và đạt AUPRC = 0.4572, AUROC = 0.8427 dẫn đầu trên tập Amazon (N = 32.769)."),
    (1, "Hướng phát triển", "(i) Bổ sung cơ chế Refresh Token 256-bit lưu trữ dạng băm kèm thu hồi phiên (Token Revocation) và xác thực Email/MFA; (ii) Tích hợp bộ nhớ đệm Redis cho thuộc tính PIP và hàng đợi XAI bất đồng bộ; (iii) Kết hợp kiểm soát đầu vào chống SSRF/Command Injection."),
], base_pt=13.0)

# Academic Reference Box matching Slide 29 of Template (100% real verified DOIs)
tb_ref_h = s23.shapes.add_textbox(Inches(0.55), Inches(3.85), Inches(12.2), Inches(0.38))
p_rh = tb_ref_h.text_frame.paragraphs[0]
p_rh.text = "❑ Tài liệu tham khảo tiêu biểu (Trích từ 16 ấn phẩm bình duyệt có DOI xác thực 100% trong Báo cáo Word)"
p_rh.font.name = FONT_SAN
p_rh.font.size = Pt(14)
p_rh.font.bold = True
p_rh.font.color.rgb = C_RED

selected_refs = [
    "[1] Miao, C., et al. (2026). Situational crime prevention for securing business processes: challenges and opportunities. Journal of Cybersecurity, Oxford University Press. https://doi.org/10.1093/cybsec/tyag018",
    "[2] Hu, V. C., et al. (2014). Guide to Attribute Based Access Control (ABAC) Definition and Considerations. NIST Special Publication 800-162. https://doi.org/10.6028/NIST.SP.800-162",
    "[3] Rose, S., et al. (2020). Zero Trust Architecture. NIST Special Publication 800-207. https://doi.org/10.6028/NIST.SP.800-207",
    "[4] Huang, Y., et al. (2024). Detecting Broken Object-Level Authorization Vulnerabilities in Database-Backed Applications. ACM CCS '24. https://doi.org/10.1145/3658644.3690227",
    "[5] Nobi, M. N., et al. (2022). Toward Deep Learning Based Access Control (DLBAC). ACM CODASPY '22, 143–154. https://doi.org/10.1145/3508398.3511497",
    "[6] Abu Jabal, A., et al. (2020). Polisma - A Framework for Learning Attribute-Based Access Control Policies. ESORICS 2020 (LNCS). https://doi.org/10.1007/978-3-030-58951-6_26",
    "[7] Lundberg, S. M., et al. (2020). From local explanations to global understanding with explainable AI for trees. Nature Machine Intelligence, 2, 56–67. https://doi.org/10.1038/s42256-019-0138-9",
]
tb_refs = s23.shapes.add_textbox(Inches(0.65), Inches(4.22), Inches(12.0), Inches(2.70))
tf_refs = tb_refs.text_frame
tf_refs.word_wrap = True
for idx, r_line in enumerate(selected_refs):
    pr = tf_refs.paragraphs[0] if idx == 0 else tf_refs.add_paragraph()
    pr.space_after = Pt(3)
    pr.line_spacing = 1.12
    run = pr.add_run()
    run.text = r_line
    run.font.name = FONT_SERIF
    run.font.size = Pt(11.0)
    run.font.color.rgb = C_BLACK
set_notes(s23, "Slide 23 tổng kết toàn bộ đóng góp kỹ thuật, lộ trình nâng cấp hệ thống trong tương lai và liệt kê các tài liệu tham khảo cốt lõi có mã DOI kiểm chứng 100%.")


# ==============================================================================
# SLIDE 24: THANK YOU SLIDE (Matches Template Slide 30 Minimalist Academic Closing)
# ==============================================================================
s24 = prs.slides.add_slide(BLANK)
add_logo_and_footer(s24, 24, TOTAL_SLIDES, show_logo=True, show_footer=True)

tb_ty = s24.shapes.add_textbox(Inches(1.5), Inches(2.75), Inches(10.333), Inches(1.2))
p_ty = tb_ty.text_frame.paragraphs[0]
p_ty.alignment = PP_ALIGN.CENTER
p_ty.text = "Trân trọng cảm ơn!"
p_ty.font.name = FONT_SAN
p_ty.font.size = Pt(40)
p_ty.font.bold = True
p_ty.font.italic = True
p_ty.font.color.rgb = C_NAVY

tb_sub_ty = s24.shapes.add_textbox(Inches(2.0), Inches(4.05), Inches(9.333), Inches(0.95))
p_sty = tb_sub_ty.text_frame.paragraphs[0]
p_sty.alignment = PP_ALIGN.CENTER
p_sty.line_spacing = 1.3
p_sty.text = "Em rất mong nhận được ý kiến nhận xét và góp ý của Thầy!\nSinh viên thực hiện: Nguyễn Hoàng Tiến Đạt  •  MSSV: 1150080011"
p_sty.font.name = FONT_SAN
p_sty.font.size = Pt(14.5)
p_sty.font.color.rgb = C_GRAY
set_notes(s24, "Bài trình bày của em đến đây là kết thúc. Em xin trân trọng cảm ơn thầy đã lắng nghe và rất mong nhận được sự góp ý của thầy ạ!")

prs.save(str(OUT_PPTX))
print(f"[SUCCESS] Generated 24-slide fully editable academic presentation -> {OUT_PPTX}")
