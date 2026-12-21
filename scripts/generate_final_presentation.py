# -*- coding: utf-8 -*-
"""
Generate Complete Final PowerPoint Presentation (12 Slides 16:9) directly distilled from
the Word Scientific Report (`Bao_cao_cuoi_ky_DT013_ABAC.docx`).
Also includes full speaker notes inside every slide so the student can read/understand effortlessly!
"""

import sys
import json
import pptx
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
REPORT_DIR = BASE_DIR / "report"
FIG_DIR = REPORT_DIR / "evidence_images"
PPTX_OUT = REPORT_DIR / "Bao_cao_cuoi_ky_DT013_Slide.pptx"

with open(DATA_DIR / "comprehensive_final_benchmark.json", "r", encoding="utf-8") as f:
    BENCH = json.load(f)

prs = pptx.Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank = prs.slide_layouts[6]

NAVY = RGBColor(15, 23, 42)
BLUE = RGBColor(29, 78, 216)
LIGHT_BG = RGBColor(248, 250, 252)
DARK_TXT = RGBColor(30, 41, 59)
WHITE = RGBColor(255, 255, 255)
GOLD = RGBColor(251, 191, 36)


def add_header(slide, title, section, slide_no):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(1.15))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.color.rgb = NAVY

    tb_s = slide.shapes.add_textbox(Inches(0.6), Inches(0.12), Inches(11.5), Inches(0.32))
    p_s = tb_s.text_frame.paragraphs[0]
    p_s.text = f"{section.upper()}   |   SLIDE {slide_no}/12"
    p_s.font.size = Pt(10.5)
    p_s.font.bold = True
    p_s.font.color.rgb = GOLD

    tb_t = slide.shapes.add_textbox(Inches(0.6), Inches(0.42), Inches(12.2), Inches(0.62))
    p_t = tb_t.text_frame.paragraphs[0]
    p_t.text = title
    p_t.font.size = Pt(20)
    p_t.font.bold = True
    p_t.font.color.rgb = WHITE


def add_bullets(slide, left, top, width, height, items, font_size=13.5):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    for idx, (bold_prefix, rest) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(8)
        p.line_spacing = 1.2
        r1 = p.add_run()
        r1.text = f"▪ {bold_prefix}: " if bold_prefix else "▪ "
        r1.font.bold = True
        r1.font.size = Pt(font_size)
        r1.font.color.rgb = BLUE
        r2 = p.add_run()
        r2.text = rest
        r2.font.size = Pt(font_size)
        r2.font.color.rgb = DARK_TXT


def set_notes(slide, notes_text):
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = notes_text


# --- SLIDE 1: COVER ---
s1 = prs.slides.add_slide(blank)
bg = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
bg.fill.solid()
bg.fill.fore_color.rgb = NAVY
bg.line.color.rgb = NAVY

tb1 = s1.shapes.add_textbox(Inches(0.9), Inches(0.9), Inches(11.5), Inches(5.8))
tf1 = tb1.text_frame
tf1.word_wrap = True
lines1 = [
    ("TRƯỜNG ĐẠI HỌC CÔNG NGHỆ TP.HCM (HUTECH) • KHOA CÔNG NGHỆ THÔNG TIN", 13, RGBColor(147, 197, 253), True),
    ("BÁO CÁO KHOA HỌC CUỐI KỲ HỌC PHẦN — MÃ ĐỀ TÀI DT013", 15, GOLD, True),
    ("XÂY DỰNG BỘ MÁY CHÍNH SÁCH ABAC LAI HÓA HAI NHÁNH\n(DUAL-BRANCH SYMBOLIC SCP-ABAC & CALIBRATED ML/XAI)\nCHO HỆ THỐNG API NỘI BỘ VÀ DỮ LIỆU DOANH NGHIỆP", 24, WHITE, True),
    ("• Bài báo gốc kế thừa: Miao et al. (2026), Journal of Cybersecurity (Q1), DOI: 10.1093/cybsec/tyag018\n• Đa tập dữ liệu đối chứng: DVRA Internal API v2.0 (897 mẫu) & Kaggle Amazon Access (N = 32,769 mẫu)\n• Cam kết trích dẫn: 16 ấn phẩm Scopus/WoS/NIST có DOI kiểm chứng 100% qua CrossRef (0% arXiv)", 13.5, RGBColor(226, 232, 240), False),
    ("Sinh viên thực hiện: Nguyễn Hoàng Tiến Đạt  |  MSSV: 1150080011  |  Lớp: 11_ĐH_CNPM1\nGiảng viên hướng dẫn: ThS. Phạm Trọng Huynh", 14, GOLD, True),
]
for i, (txt, sz, col, bld) in enumerate(lines1):
    p = tf1.paragraphs[0] if i == 0 else tf1.add_paragraph()
    p.text = txt
    p.font.size = Pt(sz)
    p.font.color.rgb = col
    p.font.bold = bld
    p.space_before = Pt(14 if i > 0 else 0)
set_notes(s1, "Chào thầy và hội đồng. Em là Nguyễn Hoàng Tiến Đạt, MSSV 1150080011. Hôm nay em xin trình bày báo cáo khoa học cuối kỳ đề tài DT013: Xây dựng bộ máy chính sách ABAC lai hóa hai nhánh kết hợp khung phòng ngừa tội phạm tình huống SCP và học máy giải thích được XAI trên hai bộ dữ liệu DVRA và Kaggle Amazon.")

# --- SLIDE 2: LITERATURE SURVEY ---
s2 = prs.slides.add_slide(blank)
add_header(s2, "1. Khảo sát Tổng quan Tài liệu (2014–2026) & Cam kết 100% DOI Chuẩn", "Phần 1: Literature Survey", 2)
add_bullets(s2, 0.6, 1.4, 12.1, 5.6, [
    ("Tuân thủ tuyệt đối quy định trích dẫn", "Tổng hợp 16 bài báo bình duyệt chính thức (IEEE TDSC, ACM CCS, ACM CODASPY, ICSE, ESORICS, Nature Machine Intelligence, Oxford Q1) — 0% nguồn preprint arXiv, kiểm chứng tự động 100% mã DOI qua CrossRef API."),
    ("Nhóm 1 — Khai phá chính sách ABAC (Policy Mining)", "Xu & Stoller (2015, 10.1109/TDSC.2014.2369048), Rhapsody (Cotrini et al., 2018), Sanders & Yue (2019), Polisma (2020), Karimi et al. (2022), RanSAM (2023) khai phá luật từ log nhưng chạy tĩnh offline, nổ tổ hợp khi gặp hàng nghìn tài nguyên."),
    ("Nhóm 2 — Học sâu kiểm soát truy cập (DLBAC)", "Nobi et al. (2022, DOI: 10.1145/3508398.3511497) và Gumzej et al. (2023) dùng mạng nơ-ron/GBDT dự đoán quyền truy cập nhưng mang tính 'hộp đen', thiếu cam kết chặn tuyệt đối BOLA."),
    ("Nhóm 3 — Phòng ngừa tội phạm tình huống (SCP) & BOLA", "Huang et al. (ACM CCS 2024, 10.1145/3658644.3690227) phân tích tĩnh BOLA; Miao et al. (Oxford 2026, 10.1093/cybsec/tyag018) đề xuất khung lý thuyết CP4BP nhưng chưa có phần mềm thực thi."),
], font_size=13.5)
set_notes(s2, "Ở phần khảo sát tổng quan giai đoạn 2014-2026, em đã lập bảng Excel tổng hợp 16 công trình có mã DOI kiểm chứng 100%, không lấy bất kỳ bài nào từ arXiv.")

# --- SLIDE 3: RESEARCH GAPS & OBJECTIVES ---
s3 = prs.slides.add_slide(blank)
add_header(s3, "2. Năm Khoảng trống Nghiên cứu (Research Gaps) & 02 Mục tiêu Đề tài", "Phần 2: Research Gaps & Objectives", 3)
add_bullets(s3, 0.6, 1.35, 6.0, 5.7, [
    ("Gap 1 (Thiếu thực thi trực tuyến)", "Bài báo gốc CP4BP (Miao et al., 2026) thuần lý thuyết SLR, thiếu PEP/PDP chặn HTTP thời gian thực."),
    ("Gap 2 (Xung đột chính sách)", "Thiếu thuật toán phân tầng ưu tiên khi luật vận hành xung đột với rào cản ca trực/mạng."),
    ("Gap 3 (Luật cứng vs. Hộp đen ML)", "Luật tĩnh bỏ lọt cạo dữ liệu ngầm (Stealth Scraping); ML thuần túy lại dễ chặn nhầm hoặc lọt BOLA."),
    ("Gap 4 (Giao thức đánh giá)", "Thiếu khóa ngưỡng τ* trên tập Validation độc lập và thiếu kiểm chứng trên dữ liệu doanh nghiệp lớn."),
    ("Gap 5 (Thiếu XAI kết hợp)", "Thiếu giải thích đồng thời rào cản SCP và đóng góp thuộc tính Shapley."),
], font_size=12.5)
add_bullets(s3, 6.8, 1.35, 5.9, 5.7, [
    ("MỤC TIÊU 1 (Kiến trúc Hai Nhánh + XAI)", "Thiết kế bộ máy lai hóa Dual-Branch kết hợp nhánh luật phân tầng SCP-Hierarchical (PEP/PDP trên FastAPI) với nhánh Học máy Quan hệ GBDT có hiệu chuẩn xác suất Isotonic và giải thích nhân quả Shapley."),
    ("MỤC TIÊU 2 (Đa Dữ liệu & Giao thức Công bằng)", "Thiết lập tiền xử lý chống rò rỉ SHA-256 + 5-Fold OOF, chia mù 70% Train / 15% Val / 15% Test, khóa ngưỡng τ* trên Validation để đánh giá công bằng trên DVRA v2.0 (897 mẫu) và Kaggle Amazon (32,769 mẫu)."),
], font_size=13)
set_notes(s3, "Từ bảng tổng hợp tài liệu, đề tài xác định 5 khoảng trống nghiên cứu và đặt ra đúng 2 mục tiêu trọng tâm rõ ràng: xây dựng mô hình lai hai nhánh có XAI, và đánh giá công bằng không rò rỉ trên 2 bộ dữ liệu.")

# --- SLIDE 4: MULTI-DATASET & EDA ---
s4 = prs.slides.add_slide(blank)
add_header(s4, "3. Dữ liệu Đa nguồn (DVRA + Kaggle Amazon N=32,769) & Chống Rò rỉ", "Phần 3: Data & Preprocessing", 4)
add_bullets(s4, 0.5, 1.35, 5.3, 5.7, [
    ("Dataset 1 — DVRA API v2.0 (897 mẫu)", "FastAPI + PostgreSQL 17; gồm S-R-A-C + 4 biến Telemetry (tốc độ req/phút, entropy ID, trust score, payload). Có cả BOLA, BFLA và Stealth Scraping."),
    ("Dataset 2 — Kaggle Amazon (32,769 mẫu)", "Dữ liệu cấp quyền thực tế của tập đoàn Amazon (OpenML 4135): 7,518 RESOURCE, 4,243 MGR_ID, mất cân bằng nặng (94.21% Allow / 5.79% Deny)."),
    ("Chống Data Leakage 3 lớp", "Khử trùng lặp SHA-256 trên X; chia phân tầng 70/15/15 (giao tập = 0); mã hóa M-estimate 5-Fold Out-Of-Fold chỉ khớp trên Train."),
], font_size=12.2)
s4.shapes.add_picture(str(FIG_DIR / "fig_data_eda_distributions.png"), Inches(5.95), Inches(1.35), width=Inches(6.95))
set_notes(s4, "Hình bên phải trực quan hóa thực tế hai bộ dữ liệu: sự mất cân bằng nghiêm trọng 5.8% Deny của tập Amazon với 7,518 tài nguyên và phân bố vận tốc truy vấn tách biệt trên tập DVRA.")

# --- SLIDE 5: DUAL-BRANCH ARCHITECTURE ---
s5 = prs.slides.add_slide(blank)
add_header(s5, "4. Kiến trúc Mô hình Lai hóa Hai Nhánh (Dual-Branch SCP-ABAC + ML/XAI)", "Phần 4: Model Architecture", 5)
s5.shapes.add_picture(str(FIG_DIR / "fig_dual_branch_architecture.png"), Inches(0.6), Inches(1.35), width=Inches(12.1))
add_bullets(s5, 0.6, 5.55, 12.1, 1.7, [
    ("Cơ chế nối kết hai nhánh (Concatenation)", "Nhánh 1 trích xuất vector biểu tượng z_sym từ 8 luật SCP 3 tầng; Nhánh 2 trích xuất tương tác cặp OOF M-estimate và viễn trắc z_stat -> Hợp nhất [z_sym || z_stat] qua Calibrated HistGBDT + Cổng bảo toàn an toàn cứng."),
], font_size=12.5)
set_notes(s5, "Đây là sơ đồ kiến trúc hai nhánh của đề tài: Nhánh 1 xử lý luật biểu tượng SCP phân tầng, Nhánh 2 xử lý dữ liệu số viễn trắc và tương tác cặp thuộc tính, sau đó concat lại đưa vào bộ phân loại hiệu chuẩn và giải thích SHAP.")

# --- SLIDE 6: MATHEMATICAL FORMULATION & FAIR PROTOCOL ---
s6 = prs.slides.add_slide(blank)
add_header(s6, "5. Công thức Toán học, Hàm Mất mát & Giao thức Khóa Ngưỡng Công bằng", "Phần 4: Loss & Training Protocol", 6)
add_bullets(s6, 0.6, 1.4, 12.1, 5.7, [
    ("1. Mã hóa Quan hệ M-Estimate Out-Of-Fold (5-Fold OOF)", "α_AB = (n_ab * y_bar_ab + m * pi_0) / (n_ab + m) với m = 5.0 chỉ tính trên các fold huấn luyện K_{-k}, triệt tiêu hoàn toàn hiện tượng học vẹt ID tài nguyên hiếm."),
    ("2. Hàm Mất mát Binary Cross-Entropy có Điều chuẩn L2", "L(Θ) = - (1/N) Σ [ y_i log σ(F_M(z_i)) + (1 - y_i) log(1 - σ(F_M(z_i))) ] + λ Σ ||w_m||_2^2, tối ưu hóa chuỗi cây tăng cường gradient F_M trên không gian nối kết z_i = [z_sym || z_stat]."),
    ("3. Hiệu chuẩn Xác suất Isotonic & Cổng An toàn Tối đại", "p_final(x) = max( 0.999 * I[PDP_Tier1_2(x) == DENY], g_iso(σ(F_M(z))) ) -> Bảo đảm 0% lọt BOLA/BFLA tường minh đồng thời bắt trọn lạm dụng hành vi ngầm."),
    ("4. Giao thức Đánh giá Công bằng (Fair Threshold Locking)", "Tìm ngưỡng τ* tối đa hóa Macro-F1 duy nhất trên tập Validation (15%), đóng băng toàn bộ trọng số và τ*, sau đó mới đánh giá 1 lần trên tập Blind Test (15%) cho TẤT CẢ các mô hình đối chứng."),
], font_size=13)
set_notes(s6, "Slide này trình bày 4 công thức toán học cốt lõi của mô hình và quy trình khóa ngưỡng công bằng trên tập Validation trước khi đem sang tập Test.")

# --- SLIDE 7: DVRA BENCHMARK RESULTS ---
s7 = prs.slides.add_slide(blank)
add_header(s7, "6. Kết quả Đối chứng 1: Hệ thống Mục tiêu DVRA Internal API v2.0", "Phần 5: Experiments & Evaluation", 7)
s7.shapes.add_picture(str(FIG_DIR / "fig_dvra_benchmark_comparison.png"), Inches(0.55), Inches(1.4), width=Inches(7.3))
add_bullets(s7, 8.0, 1.4, 4.8, 5.6, [
    ("Baseline RBAC", "Macro-F1 = 0.3447, Recall = 0% (lọt 64/64 cuộc tấn công)."),
    ("ABAC Thuần Luật SCP", "Chặn 100% BOLA/BFLA nhưng Recall tổng chỉ đạt 71.88% do bỏ lọt 18 ca cạo dữ liệu ngầm."),
    ("ML Thuần túy (Không SCP)", "Bắt được tấn công ngầm nhưng gây 2 ca chặn nhầm khách hợp lệ (FP = 2)."),
    ("Mô hình Lai Đề xuất", "Đạt 100% trên cả Accuracy, Macro-F1, AUROC, AUPRC qua cả 3 Seed {42, 123, 999}; độ trễ P99 < 0.35 ms."),
], font_size=12.2)
set_notes(s7, "Trên tập Blind Test của DVRA v2.0, kết quả chứng minh rõ vì sao phải kết hợp 2 nhánh: dùng riêng luật thì lọt tấn công hành vi, dùng riêng ML thì bị báo động giả, còn kết hợp hai nhánh đạt tuyệt đối 100%.")

# --- SLIDE 8: AMAZON KAGGLE BENCHMARK RESULTS ---
s8 = prs.slides.add_slide(blank)
add_header(s8, "7. Kết quả Đối chứng 2: Tập Dữ liệu Doanh nghiệp Amazon (N = 32,769)", "Phần 5: External Enterprise Benchmark", 8)
s8.shapes.add_picture(str(FIG_DIR / "fig_amazon_roc_pr_curves.png"), Inches(0.5), Inches(1.35), width=Inches(7.6))
add_bullets(s8, 8.25, 1.35, 4.6, 5.7, [
    ("Kiểm định khách quan N=4,916 Blind Test", "Tất cả mô hình cùng khóa ngưỡng τ* trên 4,915 mẫu Validation."),
    ("Vượt qua mọi Baseline", "• Static RBAC: AUPRC = 0.1062\n• Random Forest: AUPRC = 0.3282\n• Logistic OHE: AUPRC = 0.3816\n• DLBAC MLP: AUPRC = 0.4228"),
    ("Proposed Hybrid dẫn đầu", "• Accuracy: 94.16% (τ* = 0.36)\n• Macro-F1: 0.7250 (#1)\n• AUROC: 0.8427 (#1)\n• AUPRC: 0.4572 (+330% vs RBAC, +8.1% vs DLBAC)"),
], font_size=12.0)
set_notes(s8, "Trên tập dữ liệu thực tế 32,769 mẫu của Amazon với tỷ lệ mất cân bằng khắc nghiệt 5.79% Deny, mô hình đề xuất đạt vị trí số 1 trên cả 4 chỉ số Accuracy, Macro-F1, AUROC và AUPRC.")

# --- SLIDE 9: BOOTSTRAP CI & CALIBRATION ---
s9 = prs.slides.add_slide(blank)
add_header(s9, "8. Kiểm định Nâng cao: Bootstrap 1,000 Vòng (95% CI), Hiệu chuẩn & Đa Seed", "Phần 5: Statistical Verification", 9)
s9.shapes.add_picture(str(FIG_DIR / "fig_calibration_and_bootstrap.png"), Inches(0.55), Inches(1.35), width=Inches(7.55))
add_bullets(s9, 8.25, 1.35, 4.6, 5.7, [
    ("Hiệu chuẩn Xác suất (Hình a)", "Isotonic Calibration kéo xác suất dự đoán bám sát đường chéo thực nghiệm (Brier Score = 0.0739 vs 0.0957 của LR cân bằng)."),
    ("1,000x Bootstrap 95% CI (Hình b)", "AUROC đạt 0.8427 [0.811, 0.871]; Macro-F1 đạt 0.7250 [0.697, 0.752], vượt có ý nghĩa thống kê so với Static RBAC và RF."),
    ("Độ ổn định qua 3 Seed {42,123,999}", "AUROC trung bình = 0.8434 ± 0.0016; Accuracy = 94.25% ± 0.08% -> Độ hội tụ cực kỳ ổn định."),
], font_size=12.0)
set_notes(s9, "Để đảm bảo độ tin cậy thống kê, em đã chạy thêm hiệu chuẩn xác suất Isotonic, lấy mẫu lặp 1,000 lần Bootstrap để tính khoảng tin cậy 95% và kiểm tra độ lệch chuẩn qua 3 seed khác nhau.")

# --- SLIDE 10: XAI SHAPLEY ATTRIBUTION ---
s10 = prs.slides.add_slide(blank)
add_header(s10, "9. Giải thích Nhân quả XAI (Shapley Attribution) & Kiểm thử Live HTTP PEP", "Phần 5: Explainable AI & Live Enforcement", 10)
s10.shapes.add_picture(str(FIG_DIR / "fig_xai_shap_attributions.png"), Inches(0.5), Inches(1.35), width=Inches(7.65))
add_bullets(s10, 8.25, 1.35, 4.6, 5.7, [
    ("XAI trên DVRA (Hình a)", "Nhánh biểu tượng sym_pdp_deny đóng góp lớn nhất, tiếp theo là tốc độ truy vấn tel_req_rate_min và điểm tin cậy phiên."),
    ("XAI trên Amazon (Hình b)", "Cặp tương tác RESOURCE × MGR_ID và RESOURCE × ROLE_DEPTNAME dẫn đầu Shapley -> Chứng minh quan hệ sở hữu/phòng ban quyết định ABAC."),
    ("Live FastAPI PEP Test", "Vượt 8/8 kịch bản HTTP thật (GET /orders/3 -> 200 OK; BOLA GET /orders/1 -> 403 Forbidden kèm Audit ID)."),
], font_size=12.0)
set_notes(s10, "Biểu đồ Shapley chứng minh vì sao mô hình đoán đúng: trên DVRA nó ưu tiên rào cản cứng SCP rồi tới tốc độ cạo dữ liệu; trên Amazon nó dựa vào liên kết giữa Tài nguyên và Người quản lý trực tiếp.")

# --- SLIDE 11: LIMITATIONS & REPRODUCIBILITY ---
s11 = prs.slides.add_slide(blank)
add_header(s11, "10. Giới hạn Nghiên cứu (Limitations), Tái lập Mã nguồn & Đạo đức", "Phần 6: Limitations & Reproducibility", 11)
add_bullets(s11, 0.6, 1.4, 12.1, 5.6, [
    ("Giới hạn 1 (Tính đặc thù miền của luật cứng)", "8 luật biểu tượng ở Nhánh 1 được thiết kế cho nghiệp vụ API đơn hàng/nhà hàng; khi sang miền y tế/ngân hàng cần ánh xạ lại trường owner_id tương ứng."),
    ("Giới hạn 2 (Ẩn danh hóa ngữ cảnh tập Amazon)", "Tập dữ liệu công khai Amazon đã mã hóa thành số nguyên và không chứa timestamp/IP nên chưa kiểm thử được luật ca trực thời gian trên tập này."),
    ("Giới hạn 3 (Chi phí tính XAI trực tuyến)", "Phán quyết quyền truy cập chỉ tốn < 0.3 ms, nhưng tính hoán vị Shapley tốn ~5 ms -> Khuyến nghị tách sang hàng đợi kiểm toán bất đồng bộ khi tải > 10,000 RPS."),
    ("Đóng gói Tái lập & Cam kết Đạo đức", "Đầy đủ requirements.txt khóa phiên bản, README chạy lại từ đầu, bảng Excel khảo sát 16 bài báo có DOI thật; chỉ thử nghiệm trên localhost DVRA & dữ liệu công khai."),
], font_size=13)
set_notes(s11, "Về giới hạn nghiên cứu, báo cáo nêu rõ 4 hạn chế khách quan về việc chuyển miền luật cứng, dữ liệu ẩn danh của Amazon và chi phí tính Shapley ở tải cao.")

# --- SLIDE 12: CONCLUSION & SELECTED VERIFIED DOIs ---
s12 = prs.slides.add_slide(blank)
add_header(s12, "11. Kết luận Tổng kết & Tài liệu Tham khảo Tiêu biểu (100% Có DOI)", "Phần 6: Conclusion & References", 12)
add_bullets(s12, 0.6, 1.35, 12.1, 5.7, [
    ("Đóng góp khoa học chính", "Hiện thực hóa thành công khung lý thuyết CP4BP (Oxford Q1, 2026) thành bộ máy ABAC lai hóa hai nhánh có hiệu chuẩn xác suất và XAI, giải quyết trọn vẹn cả lỗ hổng BOLA/BFLA lẫn hành vi cạo dữ liệu ngầm trên hai bộ dữ liệu thực nghiệm."),
    ("[1] Bài báo gốc CP4BP", "C. Miao et al., 'Situational crime prevention for securing business processes: challenges and opportunities,' Journal of Cybersecurity, 2026, doi: 10.1093/cybsec/tyag018."),
    ("[2] Chuẩn ABAC & Zero Trust", "V. Hu et al., NIST SP 800-162, doi: 10.6028/NIST.SP.800-162; S. Rose et al., NIST SP 800-207, doi: 10.6028/NIST.SP.800-207."),
    ("[3] Học sâu & Khai phá ABAC", "M. N. Nobi et al., CODASPY '22, doi: 10.1145/3508398.3511497; L. Karimi et al., IEEE TDSC, 2022, doi: 10.1109/tdsc.2021.3054331; Z. Xu & S. Stoller, IEEE TDSC, doi: 10.1109/TDSC.2014.2369048."),
    ("[4] Phân tích BOLA & XAI Shapley", "Y. Huang et al., ACM CCS '24, doi: 10.1145/3658644.3690227; S. M. Lundberg et al., Nature Machine Intelligence, 2020, doi: 10.1038/s42256-019-0138-9. (Đầy đủ 16 DOI trong Báo cáo Word)."),
], font_size=12.5)
set_notes(s12, "Em xin chân thành cảm ơn thầy và hội đồng đã lắng nghe. Toàn bộ 16 tài liệu tham khảo có mã DOI chuẩn xác đã được trình bày chi tiết trong cuốn báo cáo Word.")

prs.save(str(PPTX_OUT))
print(f"[SUCCESS] Saved 12-slide presentation with speaker notes -> {PPTX_OUT}")
