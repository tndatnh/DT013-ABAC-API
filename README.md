# DT013: Xây dựng bộ máy chính sách ABAC cho API nội bộ theo kiến trúc lai hóa hai nhánh và giải thích XAI

**Môn học:** An toàn và Bảo mật Hệ thống Thông tin (Năm 2026)  
**Trường:** Đại học Tài nguyên và Môi trường TP.HCM (HCMUNRE) — Khoa Công nghệ Thông tin  
**Giảng viên hướng dẫn:** ThS. Phạm Trọng Huynh  
**Sinh viên thực hiện:** Nguyễn Hoàng Tiến Đạt — MSSV: `1150080011` — Lớp: `11_ĐH_CNPM1`  

> Kế thừa chọn lọc bài báo Q1 Oxford *Journal of Cybersecurity* (Miao et al., 2026, DOI: [`10.1093/cybsec/tyag018`](https://doi.org/10.1093/cybsec/tyag018)) và chuẩn NIST SP 800-162 / SP 800-207.  
> Thực nghiệm trên hai nguồn dữ liệu: **DVRA Internal API v2.0** (`N = 897`) & **Kaggle Amazon Employee Access** (`N = 32,769`, OpenML ID `4135`).

---

## 1. Tổng quan giải pháp

1. **Khảo sát 16 ấn phẩm bình duyệt có mã DOI xác thực CrossRef (`HTTP 200 OK`, không sử dụng preprint chưa bình duyệt):** tổng hợp tại [`data/survey_literature_dt013.xlsx`](data/survey_literature_dt013.xlsx) và [`data/verified_references.json`](data/verified_references.json).
2. **Kiến trúc lai hóa hai nhánh (Dual-Branch ABAC + ML/XAI):**
   - **Nhánh 1 (Symbolic SCP-ABAC — Tất định):** 8 quy tắc phòng ngừa tội phạm tình huống phân 3 tầng ưu tiên (`SCP-Hierarchical`), nhúng trực tiếp vào **FastAPI PEP Middleware** để chặn tức thì BOLA/IDOR, BFLA, điểm cuối ẩn `/delivery`, leo thang đặc quyền và thao tác ngoài giờ làm việc.
   - **Nhánh 2 (Relational & Telemetry ML — Học máy thống kê):** Mã hóa tương tác cặp thuộc tính có làm trơn **5-Fold Out-Of-Fold (OOF) M-Estimate** kết hợp đặc trưng viễn trắc, huấn luyện **HistGradientBoosting** có hiệu chuẩn xác suất **Isotonic** và giải thích hậu kiểm bằng **Shapley Values (XAI)** để phát hiện hành vi cạo dữ liệu ngầm bằng tài khoản nhân viên hợp lệ.
3. **Giao thức đánh giá công bằng, chống rò rỉ dữ liệu:**
   - Khử trùng lặp bằng băm `SHA-256` trên vector đầu vào, chia phân tầng **70% Train / 15% Validation / 15% Blind Test** (giao tập bằng `0`).
   - Khóa ngưỡng quyết định tối ưu $\tau^*$ duy nhất trên tập **Validation**, đóng băng toàn bộ trọng số trước khi chấm điểm trên **Blind Test**, kèm **1.000 vòng Bootstrap 95% CI** và kiểm định ổn định 3 hạt giống `{42, 123, 999}`.

---

## 2. Cấu trúc thư mục repository

```text
DT013_ABAC_API/
├── Damn-Vulnerable-RESTaurant-API-Game/     # Hệ thống API mục tiêu (FastAPI + PostgreSQL 17, MIT License)
│   └── app/
│       ├── .env.example                     # Mẫu cấu hình kết nối CSDL (không chứa mật khẩu thật)
│       └── apis/auth/utils/
│           ├── abac_pdp.py                  # Nhánh 1: Bộ máy PDP 8 luật & chiến lược SCP-Hierarchical
│           ├── abac_hybrid_ml.py            # Nhánh 2: Bộ mã hóa 5-Fold OOF M-Estimate & Shapley XAI
│           └── abac_pep_middleware.py       # Điểm thực thi PEP Middleware gắn trực tiếp vào FastAPI
├── data/
│   ├── survey_literature_dt013.xlsx         # Bảng Excel khảo sát 16 bài báo quốc tế có DOI xác thực
│   ├── verified_references.json             # Metadata CrossRef của 16 tài liệu tham khảo
│   ├── multi_dataset_manifest.json          # Manifest SHA-256 & thống kê chống rò rỉ 2 bộ dữ liệu
│   ├── amazon_employee_access_clean.csv     # Tập dữ liệu Kaggle Amazon (32.769 mẫu) + train/val/test
│   ├── dvra_v2_train.json / val / test      # Tập dữ liệu DVRA v2.0 (897 mẫu chia 70/15/15)
│   ├── comprehensive_final_benchmark.json   # Kết quả đối chứng, Bootstrap 95% CI, Multi-seed & XAI
│   ├── e2e_pep_http_test_results.json       # Kết quả 8/8 kịch bản kiểm thử HTTP trực tiếp qua PEP
│   └── figures/                             # Các biểu đồ thực nghiệm chuẩn xuất bản (300 DPI)
├── report/
│   ├── Bao_cao_cuoi_ky_DT013_ABAC.docx      # Báo cáo cuối kỳ định dạng Microsoft Word (41 trang)
│   ├── Bao_cao_cuoi_ky_DT013_ABAC.pdf       # Bản PDF xuất từ báo cáo Word để đối chiếu
│   ├── Bao_cao_cuoi_ky_DT013_Slide.pptx     # Slide thuyết trình báo cáo cuối kỳ
│   ├── diagrams/                            # File sơ đồ gốc Draw.io (Hình 1.2, 2.1, 2.2)
│   └── evidence_images/                     # Toàn bộ hình ảnh, sơ đồ và biểu đồ chèn trong báo cáo
├── scripts/
│   ├── prepare_datasets_and_survey.py       # Xác thực 16 DOI qua CrossRef, tiền xử lý & chia mù 70/15/15
│   ├── run_comprehensive_benchmark.py       # Huấn luyện, khóa ngưỡng Val, Bootstrap 1000x & XAI
│   ├── test_pep_live_http.py                # Kiểm thử tích hợp 8 kịch bản HTTP trên FastAPI + PostgreSQL 17
│   ├── generate_scientific_charts.py        # Vẽ biểu đồ ROC/PR, Calibration, Bootstrap & Shapley
│   ├── generate_thesis_diagrams.py          # Vẽ sơ đồ kiến trúc CSA/SCP, Dual-Branch & BOLA Flow
│   ├── generate_final_docx_report.py        # Tạo file báo cáo Word chuẩn mẫu HCMUNRE
│   └── setup_postgres.py                    # Khởi tạo database PostgreSQL đọc cấu hình qua biến môi trường
├── requirements.txt                         # Khóa phiên bản thư viện Python 3.12
├── run_app.bat                              # Script khởi chạy nhanh máy chủ FastAPI cục bộ
└── README.md
```

---

## 3. Hướng dẫn cài đặt và chạy tái lập từ đầu

### Bước 1: Tạo môi trường ảo và cài đặt thư viện
```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### Bước 2: Cấu hình kết nối PostgreSQL cục bộ (chỉ cần khi chạy kiểm thử HTTP trực tiếp trên DVRA)
1. Sao chép tệp mẫu `Damn-Vulnerable-RESTaurant-API-Game/app/.env.example` thành `.env` và điền thông tin PostgreSQL cục bộ của bạn.
2. Tạo cơ sở dữ liệu `restaurant`:
```powershell
$env:POSTGRES_PASSWORD="your_local_password"
python scripts/setup_postgres.py
```

### Bước 3: Chạy quy trình thực nghiệm và kiểm thử
```powershell
# 1. Kiểm chứng 16 DOI qua CrossRef & chuẩn bị dữ liệu sạch (70/15/15)
python scripts/prepare_datasets_and_survey.py

# 2. Chạy thực nghiệm đối chứng đa tập dữ liệu, khóa ngưỡng Validation, Bootstrap 1000x & XAI
python scripts/run_comprehensive_benchmark.py

# 3. Kiểm thử tích hợp 8/8 kịch bản HTTP trực tiếp qua FastAPI PEP Middleware + PostgreSQL 17
python scripts/test_pep_live_http.py

# 4. Sinh lại các biểu đồ 300 DPI và sơ đồ kiến trúc
python scripts/generate_scientific_charts.py
python scripts/generate_thesis_diagrams.py
```

---

## 4. Tóm tắt kết quả thực nghiệm chính

- **Kiểm thử HTTP trực tiếp qua FastAPI PEP Middleware + PostgreSQL 17 (`scripts/test_pep_live_http.py`):** đạt **8/8 PASS (100%)**, độ trễ E2E trung bình **89,77 ms**, chặn tấn công BOLA (`GET /orders/1`) trả về `HTTP 403 Forbidden` với quy tắc `RULE_5_BOLA_OWNERSHIP` trong **7,51 ms**.
- **Xung đột chính sách (120 mẫu kiểm thử luật, tỷ lệ xung đột 12,5%):** `SCP_HIERARCHICAL` đạt Accuracy **100%**, Recall tấn công **100%**, độ trễ P99 nội tại **0,0617 ms** (so với Baseline RBAC `61,67%` và `ALLOW_OVERRIDES` bỏ lọt 15 ca).
- **DVRA Internal API v2.0 Blind Test (`N = 135`):** Mô hình lai hai nhánh đạt **100,00%** Accuracy, **1,0000** Macro-F1 (0 FP, 0 FN), khắc phục toàn bộ 18 ca cạo dữ liệu ngầm mà luật tĩnh bỏ sót và 2 ca chặn nhầm của mạng MLP thuần.
- **Kaggle Amazon Employee Access Blind Test (`N = 4.916`, tỷ lệ DENY `5,79%`):**

| Mô hình đối chứng (Khóa $\tau^*$ trên Validation) | $\tau^*$ | Accuracy | Macro-F1 | AUROC [95% CI] | AUPRC [95% CI] | Brier |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| 1. Static RBAC (Chỉ dùng chức danh) | 0,15 | 91,62% | 0,5397 | 0,6452 [0,613; 0,678] | 0,1062 [0,086; 0,138] | 0,0538 |
| 2. Random Forest ABAC (200 cây) | 0,52 | 93,23% | 0,6601 | 0,7841 [0,753; 0,813] | 0,3282 [0,273; 0,382] | 0,1749 |
| 3. Logistic Regression (L2 One-Hot) | 0,69 | 91,86% | 0,7003 | 0,8413 [0,813; 0,870] | 0,3816 [0,324; 0,448] | 0,0957 |
| 4. DLBAC Deep MLP (Đối chứng [9]) | 0,23 | 93,92% | 0,7183 | 0,8155 [0,785; 0,847] | 0,4228 [0,363; 0,482] | 0,0435 |
| **5. Dual-Branch SCP Hybrid (Đề xuất)** | **0,36** | **94,16%** | **0,7250** | **0,8427 [0,811; 0,871]** | **0,4572 [0,396; 0,523]** | **0,0739** |

- **Độ ổn định đa hạt giống `{42, 123, 999}` trên Amazon:** Accuracy `94,25% ± 0,08%`, Macro-F1 `0,7272 ± 0,0034`, AUROC `0,8434 ± 0,0016`, AUPRC `0,4628 ± 0,0067`.

---

## 5. Ràng buộc đạo đức & Bản quyền

- Hệ thống thử nghiệm kế thừa mã nguồn mở [Damn Vulnerable RESTaurant API Game](https://github.com/theowni/Damn-Vulnerable-RESTaurant-API-Game) theo giấy phép **MIT License**.
- Toàn bộ hoạt động kiểm thử bảo mật chỉ được thực hiện cục bộ trong môi trường học tập, không tấn công hay dò quét bất kỳ hệ thống thực tế nào.
