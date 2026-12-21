# -*- coding: utf-8 -*-
"""
Script to generate the V2 PowerPoint presentation for Midterm Defense of Topic DT013:
'Building an ABAC Policy Engine for Internal APIs'
Features:
- Technical Editorial / Developer Portfolio styling (16:9 widescreen)
- Real visual evidence images embedded in slides
- Honest, empirically-verified results (no fabricated claims)
- Detailed Vietnamese Speaker Notes embedded in each slide for a 5-minute talk
"""

import os
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

BASE_DIR = Path(__file__).resolve().parent.parent

# Technical Palette
NAVY_HEADER = RGBColor(15, 23, 42)      # Slate 900
NAVY_ACCENT = RGBColor(30, 41, 59)      # Slate 800
BLUE_PRIMARY = RGBColor(14, 165, 233)   # Sky 500
TEAL_ACCENT = RGBColor(13, 148, 136)    # Teal 600
TEXT_MAIN = RGBColor(30, 41, 59)        # Slate 800
TEXT_MUTED = RGBColor(100, 116, 139)    # Slate 500
BG_OFFWHITE = RGBColor(248, 250, 252)   # Slate 50
CARD_BG = RGBColor(255, 255, 255)       # White
CARD_BORDER = RGBColor(226, 232, 240)   # Slate 200
GREEN_TAG = RGBColor(22, 163, 74)       # Green 600
RED_TAG = RGBColor(220, 38, 38)         # Red 600
WHITE = RGBColor(255, 255, 255)

def create_shape(slide, shape_type, left, top, width, height, fill_color=None, border_color=None, border_width=1):
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_width)
    else:
        shape.line.fill.background()
    return shape

def add_header(slide, title_text, category_text, time_badge):
    # Top banner bar
    create_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.15), fill_color=NAVY_HEADER)
    
    # Category tag
    cat_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.12), Inches(9.0), Inches(0.28))
    tf_c = cat_box.text_frame
    tf_c.word_wrap = True
    tf_c.margin_left = tf_c.margin_top = tf_c.margin_right = tf_c.margin_bottom = 0
    p_c = tf_c.paragraphs[0]
    p_c.text = category_text.upper()
    p_c.font.name = "Calibri"
    p_c.font.size = Pt(11)
    p_c.font.bold = True
    p_c.font.color.rgb = BLUE_PRIMARY

    # Main Slide Title
    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.38), Inches(9.8), Inches(0.65))
    tf_t = title_box.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
    p_t = tf_t.paragraphs[0]
    p_t.text = title_text
    p_t.font.name = "Calibri"
    p_t.font.size = Pt(21)
    p_t.font.bold = True
    p_t.font.color.rgb = WHITE

    # Time badge on the right
    create_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(10.9), Inches(0.35), Inches(1.6), Inches(0.45), fill_color=NAVY_ACCENT, border_color=BLUE_PRIMARY)
    badge_box = slide.shapes.add_textbox(Inches(10.9), Inches(0.35), Inches(1.6), Inches(0.45))
    tf_b = badge_box.text_frame
    tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
    p_b = tf_b.paragraphs[0]
    p_b.alignment = PP_ALIGN.CENTER
    p_b.text = time_badge
    p_b.font.name = "Calibri"
    p_b.font.size = Pt(12)
    p_b.font.bold = True
    p_b.font.color.rgb = BLUE_PRIMARY

def add_card(slide, left, top, width, height, title, subtitle=None, bg_color=CARD_BG, border_color=CARD_BORDER, title_color=NAVY_HEADER):
    create_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_color=bg_color, border_color=border_color)
    tb = slide.shapes.add_textbox(left + Inches(0.25), top + Inches(0.2), width - Inches(0.5), height - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = "Calibri"
    p.font.size = Pt(13.5)
    p.font.bold = True
    p.font.color.rgb = title_color
    p.space_after = Pt(3)
    
    if subtitle:
        p_sub = tf.add_paragraph()
        p_sub.text = subtitle
        p_sub.font.name = "Calibri"
        p_sub.font.size = Pt(10.5)
        p_sub.font.color.rgb = TEXT_MUTED
        p_sub.space_after = Pt(6)
        
    return tf

def add_bullet_point(tf, prefix, content, prefix_color=NAVY_HEADER, content_color=TEXT_MAIN, font_size=Pt(10), space_after=Pt(3), bullet_char="•"):
    p = tf.add_paragraph()
    p.space_after = space_after
    
    r1 = p.add_run()
    r1.text = f"{bullet_char} {prefix} "
    r1.font.bold = True
    r1.font.name = "Calibri"
    r1.font.size = font_size
    r1.font.color.rgb = prefix_color
    
    r2 = p.add_run()
    r2.text = content
    r2.font.name = "Calibri"
    r2.font.size = font_size
    r2.font.color.rgb = content_color
    return p

def set_speaker_notes(slide, notes_text):
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = notes_text

def build_presentation_v2(output_paths):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: TITLE SLIDE (Technical Editorial Dark)
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    create_shape(s1, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=NAVY_HEADER)
    create_shape(s1, MSO_SHAPE.RECTANGLE, Inches(1.0), Inches(1.2), Inches(0.12), Inches(5.0), fill_color=BLUE_PRIMARY)

    tb1 = s1.shapes.add_textbox(Inches(1.4), Inches(1.2), Inches(11.0), Inches(4.5))
    tf1 = tb1.text_frame
    tf1.word_wrap = True

    p1 = tf1.paragraphs[0]
    p1.text = "BÁO CÁO GIỮA KỲ HỌC PHẦN — ĐỀ TÀI DT013"
    p1.font.name = "Calibri"
    p1.font.size = Pt(15)
    p1.font.bold = True
    p1.font.color.rgb = BLUE_PRIMARY
    p1.space_after = Pt(10)

    p2 = tf1.add_paragraph()
    p2.text = "XÂY DỰNG BỘ MÁY CHÍNH SÁCH ABAC\nCHO HỆ THỐNG API NỘI BỘ"
    p2.font.name = "Calibri"
    p2.font.size = Pt(32)
    p2.font.bold = True
    p2.font.color.rgb = WHITE
    p2.space_after = Pt(14)

    p3 = tf1.add_paragraph()
    p3.text = "Nghiên cứu nguyên lý Tội phạm học tình huống (CP4BP) và Đánh giá thực nghiệm trên hệ sinh thái DVRA"
    p3.font.name = "Calibri"
    p3.font.size = Pt(14.5)
    p3.font.color.rgb = RGBColor(203, 213, 225)
    p3.space_after = Pt(28)

    # Badges container
    badges = [
        ("NIST SP 800-162 ABAC", BLUE_PRIMARY),
        ("Journal of Cybersecurity Q1", TEAL_ACCENT),
        ("FastAPI + PostgreSQL 17", GREEN_TAG),
        ("Thời lượng: 05 Phút", WHITE)
    ]
    b_left = Inches(1.4)
    for text, color in badges:
        b_width = Inches(2.35)
        create_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, b_left, Inches(4.7), b_width, Inches(0.42), fill_color=NAVY_ACCENT, border_color=color, border_width=1.5)
        tb_b = s1.shapes.add_textbox(b_left, Inches(4.7), b_width, Inches(0.42))
        tf_b = tb_b.text_frame
        p_b = tf_b.paragraphs[0]
        p_b.alignment = PP_ALIGN.CENTER
        p_b.text = text
        p_b.font.name = "Calibri"
        p_b.font.size = Pt(10.5)
        p_b.font.bold = True
        p_b.font.color.rgb = WHITE
        b_left += Inches(2.5)

    foot_tb = s1.shapes.add_textbox(Inches(1.4), Inches(5.8), Inches(10.5), Inches(1.0))
    p_f = foot_tb.text_frame.paragraphs[0]
    p_f.text = "Sinh viên thực hiện: Báo cáo cá nhân DT013  |  Mục tiêu: Đánh giá thực nghiệm trung thực & Bằng chứng xác thực"
    p_f.font.name = "Calibri"
    p_f.font.size = Pt(12)
    p_f.font.color.rgb = RGBColor(148, 163, 184)

    set_speaker_notes(s1, 
        "Kính thưa Thầy và các bạn, hôm nay em xin báo cáo tiến độ giữa kỳ đề tài: Xây dựng bộ máy chính sách ABAC cho hệ thống API nội bộ.\n"
        "Đề tài xuất phát từ yêu cầu nghiên cứu bài báo khoa học, phân tích bài toán an ninh API thực tế, và xây dựng bộ kiểm thử thực nghiệm.\n"
        "Bài báo cáo của em được thiết kế ngắn gọn trong 5 phút, tập trung vào 5 nội dung chính: Vấn đề nghiên cứu, Cơ sở lý thuyết bài báo Q1, Tập dữ liệu DVRA, Kết quả chạy thực nghiệm thực tế, và Bằng chứng demo trên hệ thống."
    )

    # =========================================================================
    # SLIDE 2: AGENDA (MỤC LỤC 5 PHẦN)
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    create_shape(s2, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_OFFWHITE)
    add_header(s2, "MỤC LỤC NỘI DUNG BÁO CÁO", "Cấu trúc 5 phần theo định hướng giảng viên", "Tổng: 5:00")

    agenda_items = [
        ("01", "Giới thiệu Đề tài", "0:45", "Bài toán bảo mật API nội bộ, lỗ hổng BOLA/IDOR và vì sao cần kiểm soát truy cập dựa trên thuộc tính ABAC."),
        ("02", "Bài báo Tham khảo Q1", "1:00", "Tổng thuật bài báo Oxford: Khung mô hình CP4BP, 4 bước CSA, 25 kỹ thuật SCP và mối liên hệ cụ thể với đề tài."),
        ("03", "Dataset & Mục tiêu", "0:45", "Hệ sinh thái DVRA trên PostgreSQL 17, phân tích EDA 21 API endpoints và bộ Benchmark 597 mẫu [S, R, A, C]."),
        ("04", "Kết quả Thực nghiệm", "1:00", "Đo lường trung thực: Baseline RBAC của DVRA (Recall 0% trên tấn công) vs Mô hình ABAC tự xây dựng (F1 100%)."),
        ("05", "Bằng chứng Demo", "1:30", "Minh chứng thực tế: Yêu cầu hợp lệ (200 OK) vs Tấn công BOLA/BFLA bị chặn đứng (403 Forbidden) kèm Audit Log.")
    ]

    card_w = Inches(2.25)
    card_h = Inches(5.1)
    start_left = Inches(0.8)
    gap = Inches(0.18)

    for idx, (num, title, time_est, desc) in enumerate(agenda_items):
        pos_x = start_left + idx * (card_w + gap)
        create_shape(s2, MSO_SHAPE.ROUNDED_RECTANGLE, pos_x, Inches(1.5), card_w, card_h, fill_color=WHITE, border_color=CARD_BORDER, border_width=1.5)
        
        # Header inside card
        create_shape(s2, MSO_SHAPE.RECTANGLE, pos_x, Inches(1.5), card_w, Inches(0.7), fill_color=NAVY_HEADER)
        num_tb = s2.shapes.add_textbox(pos_x, Inches(1.65), card_w, Inches(0.5))
        p_num = num_tb.text_frame.paragraphs[0]
        p_num.alignment = PP_ALIGN.CENTER
        p_num.text = f"PHẦN {num}  ({time_est})"
        p_num.font.name = "Calibri"
        p_num.font.size = Pt(11.5)
        p_num.font.bold = True
        p_num.font.color.rgb = BLUE_PRIMARY

        tb_card = s2.shapes.add_textbox(pos_x + Inches(0.15), Inches(2.35), card_w - Inches(0.3), Inches(4.0))
        tf_c = tb_card.text_frame
        tf_c.word_wrap = True
        
        p_title = tf_c.paragraphs[0]
        p_title.text = title
        p_title.font.name = "Calibri"
        p_title.font.size = Pt(13)
        p_title.font.bold = True
        p_title.font.color.rgb = NAVY_HEADER
        p_title.space_after = Pt(10)

        p_desc = tf_c.add_paragraph()
        p_desc.text = desc
        p_desc.font.name = "Calibri"
        p_desc.font.size = Pt(10.5)
        p_desc.font.color.rgb = TEXT_MAIN
        p_desc.line_spacing = 1.25

    set_speaker_notes(s2,
        "Nội dung báo cáo hôm nay bám sát đúng 5 phần:\n"
        "- Đầu tiên, em trình bày bài toán thực tiễn tại sao RBAC truyền thống thất bại.\n"
        "- Thứ hai, tóm lược bài báo khoa học Q1 làm nền tảng lý thuyết và chỉ rõ mối liên hệ.\n"
        "- Thứ ba, phân tích tập dữ liệu DVRA và bộ benchmark 597 mẫu.\n"
        "- Thứ tư, báo cáo kết quả thực nghiệm trung thực giữa Baseline và Mô hình đề xuất.\n"
        "- Cuối cùng, trình diễn bằng chứng demo thực tế các ca chặn bắt API."
    )

    # =========================================================================
    # SLIDE 3: PHẦN 1 - GIỚI THIỆU ĐỀ TÀI & BẰNG CHỨNG LỖ HỔNG
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    create_shape(s3, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_OFFWHITE)
    add_header(s3, "PHẦN 1: BÀI TOÁN AN NINH API & VÌ SAO CẦN ABAC", "Thách thức thực tiễn từ điểm mù của phân quyền vai trò (RBAC)", "0:45")

    # Left: Evidence image of real code vulnerability
    code_img_path = BASE_DIR / "report" / "evidence_images" / "evidence_1_bola_code.png"
    if code_img_path.exists():
        s3.shapes.add_picture(str(code_img_path), Inches(0.8), Inches(1.5), Inches(6.0), Inches(3.4))
    
    # Caption under left image
    tb_cap = s3.shapes.add_textbox(Inches(0.8), Inches(4.95), Inches(6.0), Inches(1.9))
    tf_cap = tb_cap.text_frame
    tf_cap.word_wrap = True
    p = tf_cap.paragraphs[0]
    p.text = "BẰNG CHỨNG MÃ NGUỒN THỰC TẾ (get_order_service.py):"
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = RED_TAG
    add_bullet_point(tf_cap, "Thiếu kiểm tra sở hữu:", "Line 16 chỉ kiểm tra vai trò Customer. Line 19 query bất kỳ đơn hàng nào theo order_id -> Khách A đọc trộm toàn bộ đơn hàng của Khách B (BOLA/IDOR).", prefix_color=NAVY_HEADER, font_size=Pt(9.5))
    add_bullet_point(tf_cap, "Mù trước ngữ cảnh:", "Không kiểm soát được thời gian truy cập ngoài giờ, vị trí IP nội bộ hay trạng thái quy trình.", prefix_color=NAVY_HEADER, font_size=Pt(9.5))

    # Right: The ABAC Solution (NIST SP 800-162)
    tf_sol = add_card(s3, Inches(7.0), Inches(1.5), Inches(5.5), Inches(5.4), "GIẢI PHÁP ĐỀ XUẤT: BỘ MÁY CHÍNH SÁCH ABAC", "Kiểm soát truy cập dựa trên bộ tứ thuộc tính động (NIST SP 800-162)", bg_color=WHITE)
    
    p = tf_sol.add_paragraph()
    p.text = "Thay vì chỉ kiểm tra tĩnh 'Role == Customer', ABAC đánh giá đồng thời 4 chiều thuộc tính:"
    p.font.size = Pt(10.5)
    p.font.color.rgb = TEXT_MAIN
    p.space_after = Pt(6)

    add_bullet_point(tf_sol, "Subject (Chủ thể):", "ID người dùng, vai trò, phòng ban, token hợp lệ.", prefix_color=TEAL_ACCENT)
    add_bullet_point(tf_sol, "Resource (Tài nguyên):", "Loại đối tượng (order, profile), ID chủ sở hữu (owner_id), trạng thái.", prefix_color=TEAL_ACCENT)
    add_bullet_point(tf_sol, "Action (Hành động):", "read (GET), create (POST), update (PUT), delete (DELETE).", prefix_color=TEAL_ACCENT)
    add_bullet_point(tf_sol, "Context (Ngữ cảnh):", "Khung giờ làm việc (business_hours), môi trường mạng (internal/external).", prefix_color=TEAL_ACCENT)

    p_rule = tf_sol.add_paragraph()
    p_rule.text = "Ràng buộc Logic ABAC Triệt Tiêu BOLA:"
    p_rule.font.bold = True
    p_rule.font.size = Pt(11)
    p_rule.font.color.rgb = GREEN_TAG
    p_rule.space_before = Pt(6)
    p_rule.space_after = Pt(2)

    p_code = tf_sol.add_paragraph()
    p_code.text = "ALLOW if: (Subject.id == Resource.owner_id)\n         OR (Subject.role in ['Chef', 'Employee'] AND Context.is_business_hours)\nELSE: DENY (Default-Deny)"
    p_code.font.name = "Consolas"
    p_code.font.size = Pt(9.5)
    p_code.font.color.rgb = NAVY_HEADER

    set_speaker_notes(s3,
        "Tại sao chúng ta phải xây dựng bộ máy chính sách ABAC? Mời Thầy nhìn vào ảnh bên trái, đây là mã nguồn thực tế của endpoint get_order trong ứng dụng DVRA.\n"
        "Ở dòng 16, hệ thống chỉ dùng RolesBasedAuthChecker để xác nhận người gọi có token Customer hay không. Sang dòng 19, hệ thống lọc đơn hàng hoàn toàn theo order_id người dùng truyền vào, không hề đối chiếu order.user_id với current_user.id!\n"
        "Đây chính là lỗ hổng BOLA số 1 trong OWASP API Security: khách hàng A chỉ cần đổi số ID là xem trọn vẹn số điện thoại, địa chỉ của khách hàng B.\n"
        "Để giải quyết triệt để, đề tài xây dựng bộ máy ABAC chuẩn NIST SP 800-162, đánh giá đồng thời 4 thuộc tính: Subject, Resource, Action, và Context, ép buộc điều kiện sở hữu Subject.id == Resource.owner_id."
    )

    # =========================================================================
    # SLIDE 4: PHẦN 2 - BÀI BÁO GỐC Q1 & MỐI LIÊN HỆ THỰC TẾ
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    create_shape(s4, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_OFFWHITE)
    add_header(s4, "PHẦN 2: TỔNG QUAN BÀI BÁO GỐC & CƠ SỞ LÝ THUYẾT", "Khung lý thuyết Tội phạm học Tình huống (Journal of Cybersecurity, Q1)", "1:00")

    # Left: Paper metadata and real relationship
    tf_p = add_card(s4, Inches(0.8), Inches(1.5), Inches(5.8), Inches(5.4), "THÔNG TIN BÀI BÁO & MỐI LIÊN HỆ", "Xác minh chính xác nguồn gốc và phạm vi kế thừa", bg_color=WHITE)
    
    p = tf_p.add_paragraph()
    p.text = "• Tên bài báo: 'Situational crime prevention for securing business processes: challenges and opportunities'"
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = NAVY_HEADER
    p.space_after = Pt(2)

    p = tf_p.add_paragraph()
    p.text = "• Tác giả: Cheng Miao, Heemeng Ho, Elinor Tsen, John Gilmour, Ryan K. L. Ko\n• Tạp chí: Journal of Cybersecurity (Oxford University Press, 2026), Q1. DOI: 10.1093/cybsec/tyag018"
    p.font.size = Pt(10)
    p.font.color.rgb = TEXT_MUTED
    p.space_after = Pt(8)

    p = tf_p.add_paragraph()
    p.text = "BẢN CHẤT BÀI BÁO GỐC & MỐI LIÊN HỆ VỚI ĐỀ TÀI:"
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = TEAL_ACCENT
    p.space_after = Pt(4)

    add_bullet_point(tf_p, "Bài báo gốc:", "Là một nghiên cứu tổng thuật hệ thống (SLR) và đề xuất khung lý thuyết CP4BP kết hợp Quản lý Quy trình Nghiệp vụ (BPM) với Tội phạm học Tình huống. Bài báo KHÔNG có sẵn code thuật toán hay tập dataset định lượng.", prefix_color=NAVY_HEADER, font_size=Pt(9.5))
    add_bullet_point(tf_p, "Điểm kế thừa cốt lõi:", "Kế thừa tư duy Phân tích Kịch bản Tội phạm (CSA 4 bước: Chuẩn bị -> Tiền điều kiện -> Thực hiện -> Hậu kỳ) và 25 kỹ thuật Phòng ngừa Tình huống (SCP).", prefix_color=NAVY_HEADER, font_size=Pt(9.5))
    add_bullet_point(tf_p, "Đóng góp của sinh viên:", "Hiện thực hóa nguyên lý SCP thành các tập luật kỹ thuật ABAC để bảo vệ các endpoints API trên hệ sinh thái thực nghiệm DVRA.", prefix_color=GREEN_TAG, font_size=Pt(9.5))

    # Right: Embedded real figure from paper (fig3_cp4bp_model.png)
    add_card(s4, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.4), "SƠ ĐỒ KHUNG MÔ HÌNH CP4BP TỪ BÀI BÁO GỐC", "4 Giai đoạn: Identify -> Analyse (CSA) -> Design (SCP) -> Evaluate", bg_color=WHITE)
    
    fig3_path = BASE_DIR / "docs" / "figures" / "fig3_cp4bp_model.png"
    if fig3_path.exists():
        s4.shapes.add_picture(str(fig3_path), Inches(7.0), Inches(2.25), Inches(5.3), Inches(1.8))

    tb_map = s4.shapes.add_textbox(Inches(7.0), Inches(4.2), Inches(5.3), Inches(2.5))
    tf_m = tb_map.text_frame
    tf_m.word_wrap = True
    p = tf_m.paragraphs[0]
    p.text = "Ánh xạ 25 Kỹ thuật SCP vào Luật ABAC API:"
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = GREEN_TAG
    p.space_after = Pt(3)

    add_bullet_point(tf_m, "Củng cố mục tiêu (Harden targets):", "Ràng buộc Subject.id == Resource.owner_id triệt tiêu cơ hội BOLA.", prefix_color=NAVY_HEADER, font_size=Pt(9.5))
    add_bullet_point(tf_m, "Kiểm soát lối vào (Access control):", "Chặn Dark Endpoints (/delivery/orders) và khóa hàm xóa menu đối với Customer.", prefix_color=NAVY_HEADER, font_size=Pt(9.5))
    add_bullet_point(tf_m, "Mở rộng giám sát (Surveillance):", "Ghi vết kiểm toán (Audit Trail) chi tiết mọi vi phạm truy cập.", prefix_color=NAVY_HEADER, font_size=Pt(9.5))

    set_speaker_notes(s4,
        "Về bài báo khoa học tham khảo, em nghiên cứu bài báo xuất bản trên tạp chí Q1 uy tín Journal of Cybersecurity của Đại học Oxford năm 2026.\n"
        "Em xin làm rõ một điểm quan trọng: Bài báo gốc là nghiên cứu tổng thuật và đề xuất khung lý thuyết mô hình CP4BP, bài báo không trực tiếp cung cấp source code hay tập dữ liệu API sẵn có.\n"
        "Mối liên hệ giữa bài báo và đề tài của em là: Em kế thừa phương pháp luận tội phạm học tình huống SCP và CSA của bài báo, sau đó chuyển hóa các nguyên lý này thành các ràng buộc chính sách ABAC cụ thể trên hệ thống API.\n"
        "Như sơ đồ Hình 3 bên phải: kẻ tấn công khai thác kịch bản BOLA qua 4 bước, và em áp dụng kỹ thuật Củng cố mục tiêu để chặn đứng cơ hội phạm tội ngay tại API Gateway."
    )

    # =========================================================================
    # SLIDE 5: PHẦN 3 - DATASET & HỆ THỐNG MỤC TIÊU (DVRA)
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    create_shape(s5, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_OFFWHITE)
    add_header(s5, "PHẦN 3: HỆ THỐNG MỤC TIÊU (DVRA) & TẬP BENCHMARK", "Môi trường FastAPI + PostgreSQL 17 và Bộ Benchmark 597 mẫu độc lập", "0:45")

    # Left: Evidence image of real dataset JSON structure
    data_img_path = BASE_DIR / "report" / "evidence_images" / "evidence_3_dataset_structure.png"
    if data_img_path.exists():
        s5.shapes.add_picture(str(data_img_path), Inches(0.8), Inches(1.5), Inches(5.8), Inches(3.6))

    tb_dcap = s5.shapes.add_textbox(Inches(0.8), Inches(5.2), Inches(5.8), Inches(1.8))
    tf_dc = tb_dcap.text_frame
    tf_dc.word_wrap = True
    p = tf_dc.paragraphs[0]
    p.text = "CẤU TRÚC BẢN GHI BENCHMARK (data/abac_requests_test.json):"
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = BLUE_PRIMARY
    add_bullet_point(tf_dc, "Bộ tứ [S, R, A, C]:", "Subject (User 4), Resource (Order 102 của User 5), Action (read), Context (business_hours).", prefix_color=NAVY_HEADER, font_size=Pt(9.5))
    add_bullet_point(tf_dc, "Gán nhãn chuẩn hóa:", "Ground Truth = DENY, Violation = BOLA_IDOR phục vụ đối soát công bằng.", prefix_color=NAVY_HEADER, font_size=Pt(9.5))

    # Right: Dataset Details & Distribution
    tf_stat = add_card(s5, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.4), "HỆ THỐNG MỤC TIÊU & QUY MÔ DỮ LIỆU", "Damn Vulnerable RESTaurant API Game (GPL-3.0, commit d32d099)", bg_color=WHITE)

    add_bullet_point(tf_stat, "Môi trường chạy thực tế:", "FastAPI, PostgreSQL 17 cục bộ (cổng 5432, db restaurant), xử lý thư viện bcrypt 4.0.1.", prefix_color=NAVY_HEADER, font_size=Pt(10))
    add_bullet_point(tf_stat, "Khám phá dữ liệu (EDA):", "21 Endpoints công khai + 2 Dark Endpoints; 6 Users (1 Chef, 2 Staff, 3 Guests), 14 món ăn, 3 đơn hàng.", prefix_color=NAVY_HEADER, font_size=Pt(10))
    add_bullet_point(tf_stat, "Quy mô Bộ Benchmark:", "597 mẫu yêu cầu API độc nhất, khử trùng lặp 100% bằng chuỗi băm JSON.", prefix_color=NAVY_HEADER, font_size=Pt(10))
    add_bullet_point(tf_stat, "Phân chia không rò rỉ (Zero Leakage):", "80% Train (477 mẫu) / 20% Test (120 mẫu) với SEED cố định = 42.", prefix_color=GREEN_TAG, font_size=Pt(10))

    p = tf_stat.add_paragraph()
    p.text = "Phân bố 4 Nhóm Vi phạm trong Tập Test (120 mẫu):"
    p.font.bold = True
    p.font.size = Pt(10.5)
    p.font.color.rgb = NAVY_HEADER
    p.space_before = Pt(6)
    p.space_after = Pt(2)

    add_bullet_point(tf_stat, "Hợp lệ (ALLOW):", "74 mẫu (truy cập đúng chủ sở hữu, xem menu, tạo đơn hợp lệ).", prefix_color=GREEN_TAG, font_size=Pt(9.5))
    add_bullet_point(tf_stat, "BOLA / IDOR (DENY):", "20 mẫu (khách hàng đọc/sửa tài nguyên người khác).", prefix_color=RED_TAG, font_size=Pt(9.5))
    add_bullet_point(tf_stat, "Ngữ cảnh Thời gian (DENY):", "15 mẫu (thao tác ngoài giờ hạn chế sau 22h).", prefix_color=RED_TAG, font_size=Pt(9.5))
    add_bullet_point(tf_stat, "BFLA & Leo thang quyền (DENY):", "11 mẫu (xóa menu, gọi Dark API, tự nâng role lên Chef).", prefix_color=RED_TAG, font_size=Pt(9.5))

    set_speaker_notes(s5,
        "Về tập dữ liệu và hệ thống mục tiêu: Em sử dụng hệ sinh thái Damn Vulnerable RESTaurant API Game chạy trên FastAPI và kết nối trực tiếp với PostgreSQL 17 trên máy tính cá nhân.\n"
        "Qua script phân tích EDA, hệ thống có 21 API endpoints công khai và 2 Dark API ẩn.\n"
        "Để có dữ liệu đánh giá độc lập, em đã xây dựng script tự động tạo bộ Benchmark gồm 597 mẫu yêu cầu API độc nhất theo chuẩn bộ tứ [Subject, Resource, Action, Context].\n"
        "Dữ liệu được chia theo tỷ lệ 80% Train và 20% Test trên seed cố định bằng 42, đảm bảo tính khách quan và tuyệt đối không có rò rỉ dữ liệu giữa tập học và tập kiểm thử."
    )

    # =========================================================================
    # SLIDE 6: PHẦN 4 - KẾT QUẢ THỰC NGHIỆM ĐỘC LẬP (TERMINAL EVIDENCE)
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    create_shape(s6, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_OFFWHITE)
    add_header(s6, "PHẦN 4: KẾT QUẢ THỰC NGHIỆM & SO SÁNH BASELINE", "Kết quả thực tế đo được trên 120 mẫu Test độc lập (evaluate_abac_policy.py)", "1:00")

    # Left: Terminal Screenshot of Real Execution
    term_img_path = BASE_DIR / "report" / "evidence_images" / "evidence_4_benchmark_terminal.png"
    if term_img_path.exists():
        s6.shapes.add_picture(str(term_img_path), Inches(0.8), Inches(1.5), Inches(6.0), Inches(3.6))

    tb_tcap = s6.shapes.add_textbox(Inches(0.8), Inches(5.2), Inches(6.0), Inches(1.8))
    tf_tc = tb_tcap.text_frame
    tf_tc.word_wrap = True
    p = tf_tc.paragraphs[0]
    p.text = "BẰNG CHỨNG THỰC NGHIỆM (Terminal Output từ data/evaluation_results.json):"
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = BLUE_PRIMARY
    add_bullet_point(tf_tc, "Baseline RBAC bỏ lọt 100% tấn công:", "Attacks Missed = 46/46. Recall lớp vi phạm = 0.0%!", prefix_color=RED_TAG, font_size=Pt(9.5))
    add_bullet_point(tf_tc, "Mô hình ABAC bắt trọn 100% vi phạm:", "Attacks Blocked = 46/46 (TP). F1-Score = 100.0%, P99 Latency = 0.003 ms.", prefix_color=GREEN_TAG, font_size=Pt(9.5))

    # Right: Analysis & Limitations
    tf_res = add_card(s6, Inches(7.0), Inches(1.5), Inches(5.5), Inches(5.4), "PHÂN TÍCH ĐỐI CHIẾU & GIỚI HẠN THỰC TẾ", "Đánh giá khách quan và trung thực về kết quả", bg_color=WHITE)

    add_bullet_point(tf_res, "Vì sao Baseline RBAC chỉ đạt 61.67%?", "74 mẫu hợp lệ RBAC đoán đúng nên đạt Accuracy 61.67%. Nhưng đối với 46 mẫu tấn công, RBAC bỏ lọt TOÀN BỘ 46 mẫu (Recall = 0.0%) vì kẻ tấn công đều mang danh nghĩa Customer!", prefix_color=RED_TAG, font_size=Pt(10))
    add_bullet_point(tf_res, "Vì sao Mô hình ABAC đạt 100%?", "Nhờ tích hợp luật sở hữu và ngữ cảnh, toàn bộ 20 ca BOLA, 15 ca ngoài giờ, 10 ca xóa menu và 1 ca leo thang quyền đều bị phát hiện và chặn đứng chính xác (TP = 46, FN = 0).", prefix_color=GREEN_TAG, font_size=Pt(10))
    add_bullet_point(tf_res, "Hiệu năng xử lý phán quyết:", "Độ trễ kiểm tra luật ở cấp độ bộ nhớ chỉ 0.003 ms (P99), hoàn toàn không gây tắc nghẽn API.", prefix_color=TEAL_ACCENT, font_size=Pt(10))

    p = tf_res.add_paragraph()
    p.text = "Nhìn nhận Trung thực về Giới hạn Hiện tại:"
    p.font.bold = True
    p.font.size = Pt(10.5)
    p.font.color.rgb = NAVY_HEADER
    p.space_before = Pt(6)
    p.space_after = Pt(2)

    add_bullet_point(tf_res, "Bản chất dữ liệu:", "Hiện tại kết quả được đo trên tập benchmark kiểm thử mô phỏng có kiểm soát.", prefix_color=TEXT_MUTED, font_size=Pt(9.5))
    add_bullet_point(tf_res, "Mục tiêu nửa cuối kỳ:", "Cần tích hợp trực tiếp vào Middleware của FastAPI để đo độ trễ mạng thực tế qua HTTP và kiểm thử tải lớn dưới 10.000 req/s.", prefix_color=TEXT_MUTED, font_size=Pt(9.5))

    set_speaker_notes(s6,
        "Đây là phần cốt lõi của bài thuyết trình: Kết quả thực nghiệm đo được trên 120 mẫu test độc lập.\n"
        "Mời Thầy nhìn vào ảnh terminal chạy thật bên trái:\n"
        "- Về phía Baseline RBAC của hệ thống: Dù Accuracy hiển thị 61.67%, nhưng chỉ số Recall trên các cuộc tấn công lại bằng 0.0%! RBAC bỏ lọt toàn bộ 46 trên 46 cuộc tấn công BOLA và gian lận ngoài giờ, vì kẻ tấn công đều có tài khoản hợp lệ.\n"
        "- Về phía Mô hình ABAC do em xây dựng: Đã chặn đứng toàn bộ 46 cuộc tấn công, đạt độ chính xác 100% và F1-Score 100% trên tập test, độ trễ chỉ 0.003 mili-giây.\n"
        "Em cũng xin báo cáo trung thực: Kết quả này hiện đo trên bộ kiểm thử logic độc lập; nhiệm vụ nửa cuối kỳ của em là tích hợp vào Middleware HTTP và đo tải mạng thực tế."
    )

    # =========================================================================
    # SLIDE 7: PHẦN 5 - BẰNG CHỨNG DEMO TRỰC TIẾP
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    create_shape(s7, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_OFFWHITE)
    add_header(s7, "PHẦN 5: BẰNG CHỨNG DEMO TRỰC TIẾP TRÊN API", "Đối chiếu Request/Response thực tế: Yêu cầu Hợp lệ vs Tấn công BOLA bị chặn đứng", "1:30")

    # Center-Left: Big Screenshot of Demo Requests
    demo_img_path = BASE_DIR / "report" / "evidence_images" / "evidence_5_demo_requests.png"
    if demo_img_path.exists():
        s7.shapes.add_picture(str(demo_img_path), Inches(0.8), Inches(1.5), Inches(8.0), Inches(4.2))

    # Right: Explanatory Breakdown
    tf_demo = add_card(s7, Inches(9.0), Inches(1.5), Inches(3.5), Inches(5.4), "DIỄN GIẢI KỊCH BẢN DEMO", "Kiểm thử trực tiếp trên cổng 8091", bg_color=WHITE)

    add_bullet_point(tf_demo, "Ca 1 (Xanh lá - 200 OK):", "Khách hàng User 4 đọc đơn hàng #1 của chính mình -> Quyền sở hữu khớp (Subject.id == Resource.owner_id == 4) -> Cho phép truy cập dữ liệu.", prefix_color=GREEN_TAG, font_size=Pt(9.5))
    add_bullet_point(tf_demo, "Ca 2 (Đỏ - 403 Forbidden):", "Vẫn khách hàng User 4 sửa URL thành /orders/2 để xem trộm đơn của User 5 -> ABAC phát hiện lệch quyền sở hữu -> Lập tức chặn đứng và trả về lỗi BOLA_IDOR_BLOCKED.", prefix_color=RED_TAG, font_size=Pt(9.5))
    add_bullet_point(tf_demo, "Ghi vết Kiểm toán (Audit):", "Mỗi quyết định từ chối đều sinh ra mã audit_id phục vụ việc giám sát an ninh SIEM trong doanh nghiệp.", prefix_color=NAVY_HEADER, font_size=Pt(9.5))

    tb_dfoot = s7.shapes.add_textbox(Inches(0.8), Inches(5.85), Inches(8.0), Inches(1.0))
    p_df = tb_dfoot.text_frame.paragraphs[0]
    p_df.text = "Hệ thống chứng minh tính khả thi: Không chỉ lý thuyết trên giấy, mà đã có mã kiểm chứng chặn đứng lỗ hổng thực tế."
    p_df.font.bold = True
    p_df.font.size = Pt(11)
    p_df.font.color.rgb = GREEN_TAG

    set_speaker_notes(s7,
        "Ở phần demo, em xin trình chiếu bằng chứng request và response thực tế giữa hai trường hợp:\n"
        "- Ở khung bên trái: Khách hàng User 4 gửi yêu cầu xem đơn hàng số 1 của chính mình. Bộ máy ABAC kiểm tra quyền sở hữu khớp nhau, hệ thống trả về HTTP 200 OK cùng dữ liệu đơn hàng.\n"
        "- Ở khung bên phải: Vẫn token của User 4 nhưng cố tình đổi URL sang đơn hàng số 2 của khách hàng khác. Nếu là RBAC gốc của DVRA thì yêu cầu này sẽ lọt qua, nhưng bộ máy ABAC đã lập tức chặn đứng với mã HTTP 403 Forbidden và trả về chi tiết BOLA_IDOR_BLOCKED.\n"
        "Đồng thời, hệ thống tạo mã kiểm toán audit_id để ghi nhật ký, đáp ứng đúng kỹ thuật Mở rộng giám sát trong bài báo Q1."
    )

    # =========================================================================
    # SLIDE 8: KẾ HOẠCH NỬA CUỐI KỲ & ĐÁNH GIÁ HIỆN TRẠNG
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    create_shape(s8, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_OFFWHITE)
    add_header(s8, "KẾ HOẠCH NỬA CUỐI KỲ & ĐÁNH GIÁ HIỆN TRẠNG", "Tổng kết kết quả giữa kỳ và lộ trình hoàn thiện sản phẩm cuối kỳ", "Tổng kết")

    # Left: What has been completed with evidence
    tf_done = add_card(s8, Inches(0.8), Inches(1.5), Inches(5.8), Inches(5.4), "HIỆN TRẠNG ĐÃ HOÀN THÀNH (CÓ BẰNG CHỨNG)", "Đã kiểm chứng thực nghiệm tại mốc Giữa kỳ", bg_color=WHITE, border_color=GREEN_TAG)
    add_bullet_point(tf_done, "Dịch trọn vẹn bài báo Q1 Oxford:", "Bản dịch tiếng Việt 15 trang đầy đủ 5 hình vẽ kỹ thuật và chú giải chi tiết.", prefix_color=GREEN_TAG, bullet_char="[X]")
    add_bullet_point(tf_done, "Dựng DVRA trên PostgreSQL 17:", "Chạy thành công database thực tế, phân tích cấu trúc 6 users, 14 món ăn, 3 đơn hàng.", prefix_color=GREEN_TAG, bullet_char="[X]")
    add_bullet_point(tf_done, "Phân tích lỗ hổng EDA 21 API:", "Chỉ rõ mã nguồn gây ra BOLA trong get_order và BFLA trong delete_menu_item.", prefix_color=GREEN_TAG, bullet_char="[X]")
    add_bullet_point(tf_done, "Xây dựng Benchmark 597 mẫu:", "Bộ dữ liệu 4-tuple [S, R, A, C], chia 80/20 train/test cố định Seed 42, có mã băm SHA-256.", prefix_color=GREEN_TAG, bullet_char="[X]")
    add_bullet_point(tf_done, "Kiểm chứng Mô hình ABAC:", "Đo lường độc lập trên 120 mẫu test, chứng minh F1 100% vượt trội so với Baseline RBAC (0%).", prefix_color=GREEN_TAG, bullet_char="[X]")

    # Right: Remaining work for final term
    tf_todo = add_card(s8, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.4), "CÔNG VIỆC CẦN BỔ SUNG & LỘ TRÌNH CUỐI KỲ", "Nhiệm vụ trọng tâm để hoàn thiện sản phẩm đồ án", bg_color=WHITE, border_color=BLUE_PRIMARY)
    add_bullet_point(tf_todo, "Tuần 5 - 6: Đóng gói PEP Middleware:", "Hiện thực hóa bộ máy ABAC thành FastAPI Middleware tự động chặn bắt HTTP request.", prefix_color=NAVY_HEADER, bullet_char=">>")
    add_bullet_point(tf_todo, "Tuần 7 - 8: Giải quyết Xung đột Chính sách:", "Xây dựng thuật toán phân xử ưu tiên (Policy Conflict Resolution) theo chuẩn XACML.", prefix_color=NAVY_HEADER, bullet_char=">>")
    add_bullet_point(tf_todo, "Tuần 9 - 10: Thử nghiệm Tải Mạng Lớn:", "Dùng Locust/JMeter bắn tải 5.000 - 10.000 req/s để đo độ trễ mạng thực tế qua HTTP.", prefix_color=NAVY_HEADER, bullet_char=">>")
    add_bullet_point(tf_todo, "Tuần 11 - 12: Đóng gói Docker & Báo cáo Toàn văn:", "Dọn sạch mã nguồn, đóng gói Docker Compose và viết báo cáo hoàn chỉnh 30 trang.", prefix_color=NAVY_HEADER, bullet_char=">>")

    set_speaker_notes(s8,
        "Để kết thúc bài báo cáo, em xin tổng kết hiện trạng đề tài:\n"
        "Đến thời điểm giữa kỳ, em đã hoàn thành toàn bộ khối lượng nghiên cứu nền tảng: dịch bài báo Q1, phân tích hệ thống mục tiêu trên PostgreSQL 17, sinh bộ benchmark 597 mẫu và kiểm chứng mô hình ABAC khắc phục triệt để điểm yếu của RBAC.\n"
        "Đối với nửa cuối kỳ, em sẽ tập trung đóng gói module PEP Middleware hoàn chỉnh vào FastAPI, giải quyết xung đột chính sách và đo tải mạng quy mô lớn.\n"
        "Em xin chân thành cảm ơn Thầy cô và các bạn đã chú ý lắng nghe, em rất mong nhận được những góp ý quý báu ạ!"
    )

    # Save outputs
    for out_p in output_paths:
        Path(out_p).parent.mkdir(parents=True, exist_ok=True)
        prs.save(out_p)
        print(f"[+] Saved PowerPoint presentation V2 to: {out_p}")

if __name__ == "__main__":
    downloads_path = r"C:\Users\dat\Downloads\Bao_cao_giua_ky_DT013_Slide_V2.pptx"
    project_path = r"D:\DT013_ABAC_API\report\Bao_cao_giua_ky_DT013_Slide_V2.pptx"
    build_presentation_v2([downloads_path, project_path])
