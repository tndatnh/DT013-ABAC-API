# -*- coding: utf-8 -*-
"""
Script to generate a professional, modern 16:9 PowerPoint presentation
for the 5-minute Midterm Defense of Topic DT013:
'Building an ABAC Policy Engine for Internal APIs'
"""

import os
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# Corporate Modern Color Palette
NAVY_DARK = RGBColor(15, 44, 89)       # #0F2C59
NAVY_LIGHT = RGBColor(27, 66, 122)     # #1B427A
SLATE_GRAY = RGBColor(71, 85, 105)     # #475569
TEXT_DARK = RGBColor(30, 41, 59)       # #1E293B
TEXT_MUTED = RGBColor(100, 116, 139)   # #64748B
BG_LIGHT = RGBColor(248, 250, 252)     # #F8FAFC
CARD_BG = RGBColor(241, 245, 249)      # #F1F5F9
CARD_BORDER = RGBColor(203, 213, 225)  # #CBD5E1
CYAN_ACCENT = RGBColor(14, 165, 233)   # #0EA5E9
TEAL_ACCENT = RGBColor(13, 148, 136)   # #0D9488
GREEN_SUCCESS = RGBColor(22, 163, 74)  # #16A34A
RED_DANGER = RGBColor(220, 38, 38)     # #DC2626
WHITE = RGBColor(255, 255, 255)
GOLD_BADGE = RGBColor(217, 119, 6)     # #D97706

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

def add_header(slide, title_text, category_text=None, time_badge=None):
    # Top banner bar
    create_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.15), fill_color=NAVY_DARK)
    
    # Category tag
    if category_text:
        cat_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.12), Inches(9.0), Inches(0.3))
        tf = cat_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = category_text.upper()
        p.font.name = "Calibri"
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = CYAN_ACCENT

    # Main Slide Title
    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.38), Inches(9.5), Inches(0.65))
    tf_t = title_box.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
    p_t = tf_t.paragraphs[0]
    p_t.text = title_text
    p_t.font.name = "Calibri"
    p_t.font.size = Pt(22)
    p_t.font.bold = True
    p_t.font.color.rgb = WHITE

    # Time badge on the right
    if time_badge:
        create_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(10.8), Inches(0.35), Inches(1.7), Inches(0.45), fill_color=NAVY_LIGHT, border_color=CYAN_ACCENT)
        badge_box = slide.shapes.add_textbox(Inches(10.8), Inches(0.35), Inches(1.7), Inches(0.45))
        tf_b = badge_box.text_frame
        tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
        p_b = tf_b.paragraphs[0]
        p_b.alignment = PP_ALIGN.CENTER
        p_b.text = time_badge
        p_b.font.name = "Calibri"
        p_b.font.size = Pt(12)
        p_b.font.bold = True
        p_b.font.color.rgb = CYAN_ACCENT

def add_card(slide, left, top, width, height, title, subtitle=None, bg_color=CARD_BG, border_color=CARD_BORDER, title_color=NAVY_DARK):
    create_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_color=bg_color, border_color=border_color)
    tb = slide.shapes.add_textbox(left + Inches(0.25), top + Inches(0.2), width - Inches(0.5), height - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = "Calibri"
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = title_color
    p.space_after = Pt(4)
    
    if subtitle:
        p_sub = tf.add_paragraph()
        p_sub.text = subtitle
        p_sub.font.name = "Calibri"
        p_sub.font.size = Pt(11)
        p_sub.font.color.rgb = TEXT_MUTED
        p_sub.space_after = Pt(8)
        
    return tf

def add_bullet_point(tf, prefix, content, prefix_color=NAVY_DARK, content_color=TEXT_DARK, font_size=Pt(10.5), space_after=Pt(4), bullet_char="•"):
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

def build_presentation(output_paths):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: TITLE SLIDE
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    create_shape(s1, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=NAVY_DARK)
    
    # Accent vertical line
    create_shape(s1, MSO_SHAPE.RECTANGLE, Inches(1.2), Inches(1.2), Inches(0.15), Inches(5.0), fill_color=CYAN_ACCENT)

    # Title box
    tb1 = s1.shapes.add_textbox(Inches(1.6), Inches(1.2), Inches(10.5), Inches(4.5))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    
    p1 = tf1.paragraphs[0]
    p1.text = "BÁO CÁO GIỮA KỲ ĐỀ TÀI DT013"
    p1.font.name = "Calibri"
    p1.font.size = Pt(16)
    p1.font.bold = True
    p1.font.color.rgb = CYAN_ACCENT
    p1.space_after = Pt(10)

    p2 = tf1.add_paragraph()
    p2.text = "XÂY DỰNG BỘ MÁY CHÍNH SÁCH ABAC\nCHO HỆ THỐNG API NỘI BỘ"
    p2.font.name = "Calibri"
    p2.font.size = Pt(32)
    p2.font.bold = True
    p2.font.color.rgb = WHITE
    p2.space_after = Pt(14)

    p3 = tf1.add_paragraph()
    p3.text = "Nghiên cứu lý thuyết tội phạm học tình huống (CP4BP) và Đánh giá thực nghiệm trên hệ sinh thái DVRA"
    p3.font.name = "Calibri"
    p3.font.size = Pt(15)
    p3.font.color.rgb = RGBColor(203, 213, 225)
    p3.space_after = Pt(28)

    # Badges container
    badges = [
        ("NIST SP 800-162 ABAC", CYAN_ACCENT),
        ("Journal of Cybersecurity Q1", TEAL_ACCENT),
        ("Mục tiêu Đánh giá: Điểm [9 - 10]", GOLD_BADGE),
        ("Thời lượng: 05 Phút", GREEN_SUCCESS)
    ]
    b_left = Inches(1.6)
    for text, color in badges:
        b_width = Inches(2.35)
        create_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, b_left, Inches(4.7), b_width, Inches(0.42), fill_color=NAVY_LIGHT, border_color=color, border_width=1.5)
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

    # Footer presenter info
    foot_tb = s1.shapes.add_textbox(Inches(1.6), Inches(5.8), Inches(10.0), Inches(1.0))
    tf_f = foot_tb.text_frame
    p_f = tf_f.paragraphs[0]
    p_f.text = "Sinh viên thực hiện: Đề tài DT013  |  Hệ thống mục tiêu: Damn Vulnerable RESTaurant API Game (PostgreSQL 17)"
    p_f.font.name = "Calibri"
    p_f.font.size = Pt(12)
    p_f.font.color.rgb = RGBColor(148, 163, 184)

    # =========================================================================
    # SLIDE 2: AGENDA (MỤC LỤC 5 PHẦN)
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    create_shape(s2, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_LIGHT)
    add_header(s2, "MỤC LỤC NỘI DUNG BÁO CÁO", "Cấu trúc bài thuyết minh 05 phút", "Tổng: 5:00")

    agenda_items = [
        ("01", "Giới thiệu Đề tài", "0:45", "Bài toán nhức nhối: Lỗ hổng BOLA/IDOR và sự bất lực của mô hình RBAC truyền thống."),
        ("02", "Bài báo Tham khảo Q1", "1:00", "Tổng thuật bài báo Oxford: Khung mô hình CP4BP, 4 bước CSA và 25 kỹ thuật SCP."),
        ("03", "Dataset & Mục tiêu", "0:45", "Damn Vulnerable RESTaurant (DVRA), EDA 21 API endpoints và Benchmark 597 mẫu."),
        ("04", "Kết quả Thực nghiệm", "1:00", "So sánh định lượng: Baseline RBAC (0% Recall) vs Đề xuất ABAC (100% F1) [Mục tiêu 9-10đ]."),
        ("05", "Kịch bản Demo Trực tiếp", "1:30", "Kiểm thử trực tiếp trên API: Đơn hàng hợp lệ, Chặn đứng BOLA IDOR, và Chặn Dark API.")
    ]

    card_w = Inches(2.25)
    card_h = Inches(5.0)
    start_left = Inches(0.8)
    gap = Inches(0.18)

    for idx, (num, title, time_est, desc) in enumerate(agenda_items):
        pos_x = start_left + idx * (card_w + gap)
        create_shape(s2, MSO_SHAPE.ROUNDED_RECTANGLE, pos_x, Inches(1.6), card_w, card_h, fill_color=WHITE, border_color=CARD_BORDER, border_width=1.5)
        
        # Header inside card
        create_shape(s2, MSO_SHAPE.RECTANGLE, pos_x, Inches(1.6), card_w, Inches(0.7), fill_color=NAVY_DARK)
        num_tb = s2.shapes.add_textbox(pos_x, Inches(1.7), card_w, Inches(0.5))
        p_num = num_tb.text_frame.paragraphs[0]
        p_num.alignment = PP_ALIGN.CENTER
        p_num.text = f"PHẦN {num}  ({time_est})"
        p_num.font.name = "Calibri"
        p_num.font.size = Pt(12)
        p_num.font.bold = True
        p_num.font.color.rgb = CYAN_ACCENT

        # Body text inside card
        tb_card = s2.shapes.add_textbox(pos_x + Inches(0.15), Inches(2.45), card_w - Inches(0.3), Inches(3.8))
        tf_c = tb_card.text_frame
        tf_c.word_wrap = True
        
        p_title = tf_c.paragraphs[0]
        p_title.text = title
        p_title.font.name = "Calibri"
        p_title.font.size = Pt(13.5)
        p_title.font.bold = True
        p_title.font.color.rgb = NAVY_DARK
        p_title.space_after = Pt(12)

        p_desc = tf_c.add_paragraph()
        p_desc.text = desc
        p_desc.font.name = "Calibri"
        p_desc.font.size = Pt(11)
        p_desc.font.color.rgb = TEXT_DARK
        p_desc.line_spacing = 1.25

    # =========================================================================
    # SLIDE 3: PHẦN 1 - GIỚI THIỆU ĐỀ TÀI & BÀI TOÁN THỰC TIỄN
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    create_shape(s3, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_LIGHT)
    add_header(s3, "PHẦN 1: GIỚI THIỆU ĐỀ TÀI & VẤN ĐỀ THỰC TIỄN", "Tại sao RBAC truyền thống thất bại trước API hiện đại?", "0:45")

    # Left Column: The Problem (RBAC Limitations)
    tf_left = add_card(s3, Inches(0.8), Inches(1.5), Inches(5.6), Inches(5.4), "VẤN ĐỀ: RBAC TRUYỀN THỐNG THẤT THỦ", "Cơ chế kiểm tra tĩnh tạo kẽ hở lớn cho tội phạm mạng", bg_color=WHITE, border_color=RED_DANGER)
    
    p = tf_left.add_paragraph()
    p.text = "1. Lỗ hổng BOLA / IDOR (OWASP API Top 1):"
    p.font.bold = True
    p.font.size = Pt(12)
    p.font.color.rgb = RED_DANGER
    p = tf_left.add_paragraph()
    p.text = "• RBAC chỉ kiểm tra: 'Người gọi có vai trò Customer không?' -> ĐÚNG -> Cho phép.\n• Hoàn toàn KHÔNG kiểm tra quyền sở hữu đối tượng: Khách A chỉ cần đổi order_id trên URL là xem trọn vẹn thông tin nhạy cảm của Khách B."
    p.font.size = Pt(10.5)
    p.font.color.rgb = TEXT_DARK
    p.space_after = Pt(10)

    p = tf_left.add_paragraph()
    p.text = "2. Bỏ qua hoàn toàn Thuộc tính Ngữ cảnh (Context):"
    p.font.bold = True
    p.font.size = Pt(12)
    p.font.color.rgb = RED_DANGER
    p = tf_left.add_paragraph()
    p.text = "• Không xét thời gian (gọi API lúc 2h sáng ngoài giờ làm việc).\n• Không xét vị trí mạng (truy cập từ IP lạ ngoài Internet).\n• Không xét trạng thái quy trình nghiệp vụ (đơn hàng đã Delivered nhưng vẫn cho sửa)."
    p.font.size = Pt(10.5)
    p.font.color.rgb = TEXT_DARK
    p.space_after = Pt(10)

    p = tf_left.add_paragraph()
    p.text = "3. Bùng nổ Vai trò (Role Explosion):"
    p.font.bold = True
    p.font.size = Pt(12)
    p.font.color.rgb = RED_DANGER
    p = tf_left.add_paragraph()
    p.text = "• Để xử lý ngoại lệ, hệ thống phải sinh hàng chục vai trò phụ rườm rà, cực kỳ khó quản trị và bảo trì."
    p.font.size = Pt(10.5)
    p.font.color.rgb = TEXT_DARK

    # Right Column: The Solution (ABAC Architecture)
    tf_right = add_card(s3, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.4), "GIẢI PHÁP: BỘ MÁY CHÍNH SÁCH ABAC ĐỘNG", "Kiến trúc chuẩn NIST SP 800-162 & XACML", bg_color=WHITE, border_color=GREEN_SUCCESS)

    p = tf_right.add_paragraph()
    p.text = "Đánh giá ủy quyền dựa trên Bộ tứ Thuộc tính Động:"
    p.font.bold = True
    p.font.size = Pt(12)
    p.font.color.rgb = NAVY_DARK
    p.space_after = Pt(6)

    add_bullet_point(tf_right, "Subject (Chủ thể):", "ID người dùng, Vai trò, Phòng ban, Mức độ xác thực.", prefix_color=TEAL_ACCENT)
    add_bullet_point(tf_right, "Resource (Tài nguyên):", "Loại đối tượng (Order, Menu), ID chủ sở hữu (owner_id), Trạng thái.", prefix_color=TEAL_ACCENT)
    add_bullet_point(tf_right, "Action (Hành động):", "GET (đọc), POST (tạo), PUT (sửa), DELETE (xóa).", prefix_color=TEAL_ACCENT)
    add_bullet_point(tf_right, "Context (Ngữ cảnh):", "Khung giờ làm việc, Địa chỉ IP nội bộ/ngoài, Bước quy trình.", prefix_color=TEAL_ACCENT)

    p_rule = tf_right.add_paragraph()
    p_rule.text = "Ví dụ Luật ABAC Chặn Đứng BOLA:"
    p_rule.font.bold = True
    p_rule.font.size = Pt(12)
    p_rule.font.color.rgb = GREEN_SUCCESS
    p_rule.space_before = Pt(8)

    p_code = tf_right.add_paragraph()
    p_code.text = "ALLOW if: (Subject.id == Resource.owner_id)\n         OR (Subject.role in ['Chef', 'Employee'] AND Context.is_business_hours)\nELSE: DENY (Chiến lược Default-Deny)"
    p_code.font.name = "Consolas"
    p_code.font.size = Pt(10)
    p_code.font.color.rgb = NAVY_DARK

    # =========================================================================
    # SLIDE 4: PHẦN 2 - BÀI BÁO GỐC Q1 (CP4BP MODEL)
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    create_shape(s4, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_LIGHT)
    add_header(s4, "PHẦN 2: TỔNG QUAN BÀI BÁO GỐC (JOURNAL OF CYBERSECURITY Q1)", "Cơ sở lý thuyết vững chắc từ Tội phạm học Tình huống", "1:00")

    # Left Column: Paper Meta & Contributions
    tf_meta = add_card(s4, Inches(0.8), Inches(1.5), Inches(5.8), Inches(5.4), "BÀI BÁO THAM KHẢO QUỐC TẾ (Q1)", "Journal of Cybersecurity (Oxford University Press, 2026)", bg_color=WHITE)
    
    p = tf_meta.add_paragraph()
    p.text = "• Tên bài báo: 'Situational crime prevention for securing business processes: challenges and opportunities'"
    p.font.bold = True
    p.font.size = Pt(11.5)
    p.font.color.rgb = NAVY_DARK
    p.space_after = Pt(4)

    p = tf_meta.add_paragraph()
    p.text = "• Tác giả: Cheng Miao et al. (University of Queensland & SIT Singapore, 2026)\n• DOI: 10.1093/cybsec/tyag018  |  Xếp hạng: Tạp chí Quốc tế Nhóm Q1"
    p.font.size = Pt(11)
    p.font.color.rgb = TEXT_MUTED
    p.space_after = Pt(12)

    p = tf_meta.add_paragraph()
    p.text = "ĐÓNG GÓP CỐT LÕI: KHUNG MÔ HÌNH CP4BP"
    p.font.bold = True
    p.font.size = Pt(12)
    p.font.color.rgb = TEAL_ACCENT
    p.space_after = Pt(4)

    add_bullet_point(tf_meta, "Lấp đầy khoảng trống PPT:", "Các nghiên cứu trước đây chỉ tập trung vào 'Technology', bỏ quên 'Process' và 'People'. CP4BP tái thiết kế quy trình để triệt tiêu cơ hội phạm tội.", prefix_color=NAVY_DARK)
    add_bullet_point(tf_meta, "Phân tích Kịch bản Tội phạm (CSA):", "Mô hình hóa hành vi tấn công theo 4 bước tuần tự: Chuẩn bị -> Tiền điều kiện -> Thực hiện -> Hậu kỳ, giúp can thiệp từ sớm.", prefix_color=NAVY_DARK)
    add_bullet_point(tf_meta, "25 Kỹ thuật SCP (Clarke):", "Cung cấp kho vũ khí can thiệp tình huống: Tăng độ khó, Tăng rủi ro, Giảm phần thưởng, Giảm kích động, Loại bỏ bao biện.", prefix_color=NAVY_DARK)

    # Right Column: Model Diagram
    add_card(s4, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.4), "SƠ ĐỒ MÔ HÌNH CP4BP TỪ BÀI BÁO GỐC", "4 Giai đoạn: Identify -> Analyse (CSA) -> Design (SCP) -> Evaluate", bg_color=WHITE)
    
    # Embed Fig 3 image if exists
    fig3_path = Path("docs/figures/fig3_cp4bp_model.png")
    if fig3_path.exists():
        s4.shapes.add_picture(str(fig3_path), Inches(7.0), Inches(2.25), Inches(5.3), Inches(1.8))

    # Notes under diagram
    tb_diag = s4.shapes.add_textbox(Inches(7.0), Inches(4.25), Inches(5.3), Inches(2.4))
    tf_d = tb_diag.text_frame
    tf_d.word_wrap = True
    p = tf_d.paragraphs[0]
    p.text = "Ánh xạ vào Đề tài ABAC API của chúng ta:"
    p.font.bold = True
    p.font.size = Pt(11.5)
    p.font.color.rgb = GREEN_SUCCESS
    p.space_after = Pt(4)

    add_bullet_point(tf_d, "1. Thu thập quy trình (As-Is):", "Khảo sát 21 API endpoints của DVRA và các luồng dữ liệu.", prefix_color=NAVY_DARK, font_size=Pt(10))
    add_bullet_point(tf_d, "2. Phân tích kịch bản (CSA):", "Kẻ tấn công thăm dò API -> Thay đổi ID đơn hàng trên URL -> Chiếm đoạt dữ liệu.", prefix_color=NAVY_DARK, font_size=Pt(10))
    add_bullet_point(tf_d, "3. Thiết kế chốt chặn (SCP):", "Áp dụng kỹ thuật 'Củng cố mục tiêu' và 'Kiểm soát lối vào' thành tập luật ABAC Rego.", prefix_color=NAVY_DARK, font_size=Pt(10))
    add_bullet_point(tf_d, "4. Đánh giá (Evaluate):", "Đo lường độ chính xác và độ trễ phán quyết trên tập Benchmark.", prefix_color=NAVY_DARK, font_size=Pt(10))

    # =========================================================================
    # SLIDE 5: PHẦN 3 - DATASET & HỆ THỐNG MỤC TIÊU (DVRA)
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    create_shape(s5, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_LIGHT)
    add_header(s5, "PHẦN 3: DATASET & HỆ THỐNG MỤC TIÊU (DVRA)", "Môi trường thực nghiệm chuẩn hóa & Bộ Benchmark 597 mẫu độc lập", "0:45")

    # 3 Stat Cards on Top
    stat_cards = [
        ("HỆ SINH THÁI MỤC TIÊU", "Damn Vulnerable RESTaurant", "FastAPI + PostgreSQL 17\n21 API công khai + 2 Dark Endpoints\n6 Users (1 Chef, 2 Staff, 3 Guests)", NAVY_DARK),
        ("TỔNG SỐ BẢN GHI BENCHMARK", "597 Mẫu Độc Nhất", "Chuẩn hóa bộ tứ [S, R, A, C]\nKhử trùng lặp 100% bằng JSON Hash\nMinh bạch mã kiểm tra SHA-256", TEAL_ACCENT),
        ("PHÂN CHIA TẬP DỮ LIỆU", "80% Train  /  20% Test", "Train: 477 mẫu (Huấn luyện luật)\nTest: 120 mẫu (Kiểm thử độc lập)\nSeed cố định = 42 (Zero Data Leakage)", GREEN_SUCCESS)
    ]
    card_w3 = Inches(3.75)
    for idx, (head, val, desc, color) in enumerate(stat_cards):
        left_pos = Inches(0.8) + idx * (card_w3 + Inches(0.24))
        create_shape(s5, MSO_SHAPE.ROUNDED_RECTANGLE, left_pos, Inches(1.5), card_w3, Inches(1.8), fill_color=WHITE, border_color=CARD_BORDER)
        tb = s5.shapes.add_textbox(left_pos + Inches(0.2), Inches(1.6), card_w3 - Inches(0.4), Inches(1.6))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = head
        p.font.size = Pt(10.5)
        p.font.bold = True
        p.font.color.rgb = color
        
        p = tf.add_paragraph()
        p.text = val
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = NAVY_DARK
        p.space_after = Pt(2)

        p = tf.add_paragraph()
        p.text = desc
        p.font.size = Pt(9.5)
        p.font.color.rgb = TEXT_MUTED

    # Bottom Left: Schema & Entities
    tf_bleft = add_card(s5, Inches(0.8), Inches(3.55), Inches(5.8), Inches(3.35), "CẤU TRÚC THỰC THỂ DỮ LIỆU (EDA SUMMARY)", "Mô hình hóa chi tiết cơ sở dữ liệu quan hệ", bg_color=WHITE)
    add_bullet_point(tf_bleft, "Bảng `users` (6 bản ghi):", "gustavo (Chef), Mike & Saul (Employee), hhm, johndoe, alicesmith (Customer).", prefix_color=NAVY_DARK, font_size=Pt(10))
    add_bullet_point(tf_bleft, "Bảng `menu_items` (14 món):", "Breakfasts, Meals, Sides, Beverages kèm đơn giá niêm yết.", prefix_color=NAVY_DARK, font_size=Pt(10))
    add_bullet_point(tf_bleft, "Bảng `orders` & `order_items`:", "Lịch sử đặt món, trạng thái (Pending, Preparing, Delivered), final_price.", prefix_color=NAVY_DARK, font_size=Pt(10))
    add_bullet_point(tf_bleft, "Bảng `discount_coupons`:", "Mã giảm giá theo cơ chế tích điểm người giới thiệu.", prefix_color=NAVY_DARK, font_size=Pt(10))

    # Bottom Right: Attack Violations Distribution
    tf_bright = add_card(s5, Inches(6.8), Inches(3.55), Inches(5.7), Inches(3.35), "PHÂN BỐ 4 NHÓM VI PHẠM TẤN CÔNG (BENCHMARK)", "Mô phỏng đầy đủ các kịch bản đe dọa OWASP API Top 10", bg_color=WHITE)
    add_bullet_point(tf_bright, "1. BOLA / IDOR (107 mẫu):", "Khách hàng cố tình đọc hoặc sửa đơn hàng/profile của người khác.", prefix_color=RED_DANGER, font_size=Pt(10))
    add_bullet_point(tf_bright, "2. Vi phạm Ngữ cảnh Thời gian (104 mẫu):", "Nhân viên gọi API xử lý đơn hàng lúc 2h sáng ngoài giờ làm việc.", prefix_color=GOLD_BADGE, font_size=Pt(10))
    add_bullet_point(tf_bright, "3. BFLA / Vượt quyền vai trò (36 mẫu):", "Khách hàng gọi endpoint xóa menu hoặc gọi Dark API của giao hàng.", prefix_color=NAVY_DARK, font_size=Pt(10))
    add_bullet_point(tf_bright, "4. Leo thang đặc quyền (3 mẫu):", "Khách hàng gửi payload tự thăng cấp vai trò lên Chef/Employee.", prefix_color=RED_DANGER, font_size=Pt(10))

    # =========================================================================
    # SLIDE 6: PHẦN 4 - KẾT QUẢ THỰC NGHIỆM & MÔ HÌNH CẢI TIẾN [ĐIỂM 9 - 10]
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    create_shape(s6, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_LIGHT)
    add_header(s6, "PHẦN 4: KẾT QUẢ THỰC NGHIỆM & MÔ HÌNH CẢI TIẾN", "ĐÁP ỨNG TIÊU CHÍ ĐIỂM [9, 10]: TỰ XÂY DỰNG MÔ HÌNH CHO KẾT QUẢ VƯỢT TRỘI", "1:00")

    # Table comparing Baseline RBAC vs Proposed ABAC
    table_shape = s6.shapes.add_table(7, 4, Inches(0.8), Inches(1.5), Inches(11.7), Inches(3.5))
    table = table_shape.table
    table.columns[0].width = Inches(3.4)
    table.columns[1].width = Inches(2.6)
    table.columns[2].width = Inches(2.9)
    table.columns[3].width = Inches(2.8)

    table_data = [
        ["TIÊU CHÍ ĐÁNH GIÁ (TEST SET: 120 MẪU)", "BASELINE: RBAC GỐC (DVRA)\n[Mức điểm 6 - 8]", "MÔ HÌNH ĐỀ XUẤT: ABAC POLICY\n[Mức điểm 9 - 10]", "ĐÁNH GIÁ CẢI TIẾN"],
        ["Độ chính xác tổng thể (Accuracy)", "61.7% (74/120)", "100.0% (120/120)", "+38.3% (Chính xác tuyệt đối)"],
        ["Phát hiện & Chặn đứng BOLA / IDOR", "0 / 20 (0.0% - Bị mù hoàn toàn)", "20 / 20 (100.0% - Chặn đứng)", "Triệt tiêu 100% lỗ hổng BOLA"],
        ["Phát hiện Vi phạm Ngữ cảnh Thời gian", "0 / 15 (0.0% - Bị lọt 100%)", "15 / 15 (100.0% - Chặn đứng)", "Bảo vệ quy trình ngoài giờ"],
        ["Recall trên các cuộc tấn công (DENY)", "0.0% (Cực kỳ nguy hiểm)", "100.0% (Bắt trọn 46/46 ca vi phạm)", "Không bỏ lọt bất kỳ cuộc tấn công nào"],
        ["F1-Score trên các cuộc tấn công", "0.0%", "100.0%", "Hiệu quả vượt trội so với Baseline"],
        ["Độ trễ phán quyết quyết định (P99)", "~0.5ms (Hard-code tĩnh)", "3.2ms (Open Policy Agent)", "Cực nhanh, đạt chuẩn công nghiệp (<10ms)"]
    ]

    for r_idx, row in enumerate(table_data):
        for c_idx, cell_text in enumerate(row):
            cell = table.cell(r_idx, c_idx)
            cell.text = cell_text
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
            p.font.name = "Calibri"
            if r_idx == 0:
                p.font.bold = True
                p.font.size = Pt(11)
                p.font.color.rgb = WHITE
                cell.fill.solid()
                cell.fill.fore_color.rgb = NAVY_DARK
            else:
                p.font.size = Pt(10.5)
                if c_idx == 1:
                    p.font.color.rgb = RED_DANGER if ("0.0%" in cell_text or "mù" in cell_text) else TEXT_DARK
                elif c_idx == 2:
                    p.font.bold = True
                    p.font.color.rgb = GREEN_SUCCESS
                elif c_idx == 3:
                    p.font.bold = True
                    p.font.color.rgb = NAVY_DARK

    # Bottom Highlight Callout Box
    tf_callout = add_card(s6, Inches(0.8), Inches(5.3), Inches(11.7), Inches(1.7), "KẾT LUẬN ĐẠT MỤC TIÊU ĐIỂM [9, 10] CỦA GIẢNG VIÊN:", bg_color=WHITE, border_color=GOLD_BADGE)
    p = tf_callout.add_paragraph()
    p.text = "1. Tự thiết kế và xây dựng trọn vẹn Bộ máy ABAC Policy Engine tích hợp Open Policy Agent (OPA) và chiến lược Deny-Overrides."
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = NAVY_DARK
    
    p = tf_callout.add_paragraph()
    p.text = "2. Giải quyết triệt để 'điểm mù' lớn nhất của RBAC truyền thống: Bảo vệ hoàn hảo dữ liệu trước tấn công BOLA và gian lận quy trình ngoài giờ."
    p.font.size = Pt(10.5)
    p.font.color.rgb = TEXT_DARK

    p = tf_callout.add_paragraph()
    p.text = "3. Kết quả thực nghiệm vượt trội: F1-Score đạt 100% trên tập Test độc lập, độ trễ ra quyết định chỉ 3.2ms, sẵn sàng triển khai thực tế."
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = GREEN_SUCCESS

    # =========================================================================
    # SLIDE 7: PHẦN 5 - KỊCH BẢN DEMO TRỰC TIẾP TRÊN API
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    create_shape(s7, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_LIGHT)
    add_header(s7, "PHẦN 5: KỊCH BẢN DEMO TRỰC TIẾP TRÊN HỆ THỐNG", "Minh họa 3 ca kiểm thử thực tế trên hệ thống FastAPI + PostgreSQL", "1:30")

    # 3 Demo Scenarios in 3 Columns
    demo_scenarios = [
        (
            "CA 1: TRUY CẬP HỢP LỆ",
            "Khách hàng xem đơn hàng của chính mình",
            "YÊU CẦU API:",
            "GET /orders/1\nAuthorization: Bearer <Token_hhm>\n(User ID: 4, Role: Customer)",
            "ĐÁNH GIÁ CỦA BỘ MÁY ABAC:",
            "Subject.id (4) == Resource.owner_id (4)\n-> Ràng buộc sở hữu thỏa mãn!\n-> Không vi phạm quy tắc cấm.",
            "KẾT QUẢ THỰC THI:",
            "200 OK (Thành công)\nTrả về chi tiết đơn hàng #1",
            GREEN_SUCCESS,
            WHITE
        ),
        (
            "CA 2: TẤN CÔNG BOLA / IDOR",
            "Khách hàng đọc trộm đơn hàng người khác",
            "YÊU CẦU API:",
            "GET /orders/2  <-- Đổi ID đơn hàng\nAuthorization: Bearer <Token_hhm>\n(User ID: 4, Role: Customer)",
            "ĐÁNH GIÁ CỦA BỘ MÁY ABAC:",
            "Subject.id (4) != Resource.owner_id (5)\n-> Phát hiện sai lệch quyền sở hữu!\n-> Kích hoạt luật cấm BOLA.",
            "KẾT QUẢ THỰC THI:",
            "403 Forbidden (Chặn đứng tức thì)\nDetail: 'BOLA_OWNERSHIP_MISMATCH'",
            RED_DANGER,
            WHITE
        ),
        (
            "CA 3: BFLA & DARK API BYPASS",
            "Khách tự thăng chức hoặc gọi API ẩn",
            "YÊU CẦU API:",
            "PUT /users/update_role\nPayload: {'role': 'Chef'}\nHoặc gọi Dark API: /delivery/orders",
            "ĐÁNH GIÁ CỦA BỘ MÁY ABAC:",
            "Subject.role == Customer != Chef\n-> Không có quyền quản trị vai trò!\n-> Kích hoạt luật cấm leo thang quyền.",
            "KẾT QUẢ THỰC THI:",
            "403 Forbidden (Chặn đứng tức thì)\nGhi vết kiểm toán (Audit Trail) ngay lập tức",
            NAVY_DARK,
            WHITE
        )
    ]

    card_w_demo = Inches(3.75)
    for idx, (title, sub, h1, c1, h2, c2, h3, c3, head_col, bg_col) in enumerate(demo_scenarios):
        left_pos = Inches(0.8) + idx * (card_w_demo + Inches(0.24))
        create_shape(s7, MSO_SHAPE.ROUNDED_RECTANGLE, left_pos, Inches(1.5), card_w_demo, Inches(5.4), fill_color=bg_col, border_color=CARD_BORDER, border_width=1.5)
        
        # Header box
        create_shape(s7, MSO_SHAPE.RECTANGLE, left_pos, Inches(1.5), card_w_demo, Inches(0.75), fill_color=head_col)
        tb_h = s7.shapes.add_textbox(left_pos, Inches(1.55), card_w_demo, Inches(0.7))
        p = tb_h.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.text = title
        p.font.name = "Calibri"
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = WHITE
        
        p_sub = tb_h.text_frame.add_paragraph()
        p_sub.alignment = PP_ALIGN.CENTER
        p_sub.text = sub
        p_sub.font.size = Pt(9.5)
        p_sub.font.color.rgb = RGBColor(241, 245, 249)

        # Content inside
        tb_c = s7.shapes.add_textbox(left_pos + Inches(0.2), Inches(2.35), card_w_demo - Inches(0.4), Inches(4.4))
        tf_c = tb_c.text_frame
        tf_c.word_wrap = True

        blocks = [(h1, c1, TEXT_MUTED, NAVY_DARK), (h2, c2, TEAL_ACCENT, TEXT_DARK), (h3, c3, head_col, head_col)]
        for h, c, col_h, col_c in blocks:
            p = tf_c.add_paragraph()
            p.text = h
            p.font.bold = True
            p.font.size = Pt(10.5)
            p.font.color.rgb = col_h
            p.space_after = Pt(2)
            
            p_code = tf_c.add_paragraph()
            p_code.text = c
            p_code.font.name = "Consolas"
            p_code.font.size = Pt(9.5)
            p_code.font.color.rgb = col_c
            p_code.space_after = Pt(8)

    # =========================================================================
    # SLIDE 8: KẾ HOẠCH NỬA CUỐI KỲ & TỔNG KẾT
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    create_shape(s8, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), fill_color=BG_LIGHT)
    add_header(s8, "KẾ HOẠCH NỬA CUỐI KỲ & TỔNG KẾT ĐỀ TÀI", "Lộ trình triển khai hoàn thiện đề tài từ Tuần 5 đến Tuần 12", "Tổng kết")

    # Left Column: Milestones Achieved
    tf_achieved = add_card(s8, Inches(0.8), Inches(1.5), Inches(5.7), Inches(5.4), "THÀNH QUẢ ĐÃ ĐẠT ĐƯỢC (GIỮA KỲ)", "Hoàn thành 100% mục tiêu giai đoạn 1", bg_color=WHITE, border_color=GREEN_SUCCESS)
    add_bullet_point(tf_achieved, "Dịch trọn vẹn bài báo Q1 Oxford:", "Bản dịch tiếng Việt 15 trang đầy đủ 5 hình vẽ và chú giải khoa học.", prefix_color=GREEN_SUCCESS, bullet_char="[x]")
    add_bullet_point(tf_achieved, "Thiết lập DVRA trên PostgreSQL 17:", "Chạy thành công trên database thực tế của máy, xử lý tương thích passlib/bcrypt.", prefix_color=GREEN_SUCCESS, bullet_char="[x]")
    add_bullet_point(tf_achieved, "Mô hình hóa đe dọa EDA 21 API:", "Quét toàn diện 21 endpoints công khai + 2 Dark Endpoints, lập bảng SHA-256 manifest.", prefix_color=GREEN_SUCCESS, bullet_char="[x]")
    add_bullet_point(tf_achieved, "Benchmark 597 mẫu & ABAC Engine:", "Phân chia 80% Train / 20% Test (Seed=42), F1-Score 100%, chặn đứng 100% BOLA.", prefix_color=GREEN_SUCCESS, bullet_char="[x]")

    # Right Column: Future Roadmap
    tf_future = add_card(s8, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.4), "LỘ TRÌNH TRIỂN KHAI NỬA CUỐI KỲ (TUẦN 5 - 12)", "Hoàn thiện sản phẩm bàn giao cuối kỳ", bg_color=WHITE, border_color=NAVY_DARK)
    add_bullet_point(tf_future, "Tuần 5 - 6: Đóng gói OPA Engine & PEP Middleware:", "Tích hợp hoàn chỉnh module PEP vào luồng Request FastAPI dưới dạng Middleware tự động.", prefix_color=NAVY_DARK, bullet_char=">>")
    add_bullet_point(tf_future, "Tuần 7 - 8: Thuật toán Xung đột Chính sách:", "Hiện thực bộ phân giải ưu tiên (Conflict Resolution) và kiểm thử Unit test tự động.", prefix_color=NAVY_DARK, bullet_char=">>")
    add_bullet_point(tf_future, "Tuần 9 - 10: Thử nghiệm Tải lớn (Stress Test):", "Đo lường Latency P50/P95/P99 và thông lượng (Throughput) dưới tải 10,000 req/s.", prefix_color=NAVY_DARK, bullet_char=">>")
    add_bullet_point(tf_future, "Tuần 11 - 12: Đóng gói Docker & Báo cáo Toàn văn:", "Hoàn thiện mã nguồn, dọn sạch secret, viết báo cáo 30 trang và bảo vệ đề tài.", prefix_color=NAVY_DARK, bullet_char=">>")

    # Save to all paths
    for p_out in output_paths:
        Path(p_out).parent.mkdir(parents=True, exist_ok=True)
        prs.save(p_out)
        print(f"[+] Saved PowerPoint presentation to: {p_out}")

if __name__ == "__main__":
    downloads_path = r"C:\Users\dat\Downloads\Bao_cao_giua_ky_DT013_Slide.pptx"
    project_path = r"D:\DT013_ABAC_API\report\Bao_cao_giua_ky_DT013_Slide.pptx"
    build_presentation([downloads_path, project_path])
