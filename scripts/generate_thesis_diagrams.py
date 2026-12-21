# -*- coding: utf-8 -*-
"""
Generate clean, monochrome/minimalist academic UML/Flowchart technical diagrams
matching the formal engineering thesis style of `1150080011_NguyenHoangTienDat.docx`
(crisp rectangular boxes, orthogonal connectors, standard decision diamonds,
PostgreSQL cylinder, white background, 300 DPI, zero AI gradient clutter).
"""

import sys
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

OUT_DIR = Path(r"D:\DT013_ABAC_API\report\evidence_images")
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.rcParams["font.family"] = "DejaVu Sans"


def draw_rect(ax, x, y, w, h, title, body="", fc="#FFFFFF", ec="#1E293B", lw=1.4, t_size=9.5, b_size=8.2, bold_title=True):
    rect = patches.Rectangle((x, y), w, h, facecolor=fc, edgecolor=ec, linewidth=lw)
    ax.add_patch(rect)
    if body:
        ax.text(x + w / 2, y + h * 0.72, title, ha="center", va="center", fontsize=t_size, fontweight="bold" if bold_title else "normal", color="#0F172A")
        ax.text(x + w / 2, y + h * 0.32, body, ha="center", va="center", fontsize=b_size, color="#1E293B", linespacing=1.28)
    else:
        ax.text(x + w / 2, y + h / 2, title, ha="center", va="center", fontsize=t_size, fontweight="bold" if bold_title else "normal", color="#0F172A")


def draw_diamond(ax, cx, cy, hw, hh, text, fc="#FFFBEB", ec="#92400E", size=8.3):
    poly = patches.Polygon([(cx, cy + hh), (cx + hw, cy), (cx, cy - hh), (cx - hw, cy)], closed=True, facecolor=fc, edgecolor=ec, linewidth=1.4)
    ax.add_patch(poly)
    ax.text(cx, cy, text, ha="center", va="center", fontsize=size, fontweight="bold", color="#0F172A", linespacing=1.22)


def draw_cylinder(ax, x, y, w, h, text):
    body = patches.Rectangle((x, y + 0.8), w, h - 1.6, facecolor="#F1F5F9", edgecolor="#334155", linewidth=1.3)
    bot = patches.Ellipse((x + w / 2, y + 0.8), w, 1.6, facecolor="#F1F5F9", edgecolor="#334155", linewidth=1.3)
    top = patches.Ellipse((x + w / 2, y + h - 0.8), w, 1.6, facecolor="#E2E8F0", edgecolor="#334155", linewidth=1.3)
    ax.add_patch(bot)
    ax.add_patch(body)
    ax.add_patch(top)
    ax.text(x + w / 2, y + h * 0.45, text, ha="center", va="center", fontsize=8.0, fontweight="bold", color="#0F172A")


def draw_arrow(ax, x1, y1, x2, y2, color="#1E293B", ls="-", lw=1.4, both=False):
    style = "<->,head_width=0.28,head_length=0.35" if both else "->,head_width=0.28,head_length=0.35"
    ax.annotate("", xy=(x2, y2), xytext=(x1, y1), arrowprops=dict(arrowstyle=style, color=color, lw=lw, linestyle=ls))


def make_fig_auth_and_bola_flow():
    fig, ax = plt.subplots(figsize=(12.2, 6.8))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 56)
    ax.axis("off")

    # Swimlane A
    ax.add_patch(patches.Rectangle((1.5, 36.5), 97, 17.5, facecolor="#F8FAFC", edgecolor="#64748B", lw=1.1, ls="--"))
    ax.text(3.0, 52.3, "A. Quy trình Đăng ký, Băm mật khẩu Bcrypt và Cấp phát JWT (Authentication Flow)", fontsize=9.8, fontweight="bold", color="#0F172A", va="center")

    draw_rect(ax, 3.5, 39.0, 19.5, 10.5, "1. POST /register", "Nhận username, password,\nhọ tên, số điện thoại", fc="#FFFFFF", ec="#1E293B")
    draw_rect(ax, 27.5, 39.0, 20.5, 10.5, "2. Bcrypt + Salt", "passlib CryptContext.hash()\nLưu bản băm vào bảng users", fc="#EFF6FF", ec="#1D4ED8")
    draw_rect(ax, 52.5, 39.0, 20.5, 10.5, "3. POST /token", "Xác minh verify_password()\ntheo chuẩn OAuth2 Form", fc="#EFF6FF", ec="#1D4ED8")
    draw_rect(ax, 77.5, 39.0, 19.0, 10.5, "4. Ký JWT HS256", "Đóng gói claim {'sub': user}\nHết hạn sau 30 phút", fc="#F0FDF4", ec="#15803D")

    draw_arrow(ax, 23.0, 44.2, 27.3, 44.2)
    draw_arrow(ax, 48.0, 44.2, 52.3, 44.2)
    draw_arrow(ax, 73.0, 44.2, 77.3, 44.2)

    # Swimlane B
    ax.add_patch(patches.Rectangle((1.5, 2.0), 97, 32.0, facecolor="#F8FAFC", edgecolor="#64748B", lw=1.1, ls="--"))
    ax.text(3.0, 32.2, "B. Luồng đánh chặn PEP và Kiểm tra quyền sở hữu đối tượng phòng chống BOLA/IDOR (GET /orders/{order_id})", fontsize=9.8, fontweight="bold", color="#0F172A", va="center")

    draw_rect(ax, 3.5, 15.5, 16.5, 11.5, "1. Client Request", "GET /orders/{id}\nHeader: Bearer <JWT>\nIP & Thời gian gọi", fc="#FFFFFF", ec="#1E293B")
    draw_rect(ax, 24.0, 15.5, 21.0, 11.5, "2. PEP Trích xuất", "Giải mã JWT -> Subject.id, role\nTruy vấn bảng orders lấy\nResource.owner_id", fc="#EFF6FF", ec="#1D4ED8")
    draw_cylinder(ax, 28.0, 3.8, 13.0, 7.5, "PostgreSQL 17\n(users, orders)")

    draw_diamond(ax, 57.5, 21.2, 10.6, 7.6, "3. PDP RULE_5\nRole in {Chef, Emp}\nHOẶC\ns.id == owner_id ?", size=7.4)

    draw_rect(ax, 73.5, 20.5, 23.5, 8.8, "ALLOW -> HTTP 200 OK", "Chuyển tiếp xuống Route Handler\nGắn Header X-ABAC-Audit-ID", fc="#F0FDF4", ec="#15803D", t_size=8.6)
    draw_rect(ax, 73.5, 5.2, 23.5, 10.5, "DENY -> HTTP 403 Forbidden", "Chặn đứng trước khi chạm Route\nJSON: RULE_5_BOLA_OWNERSHIP\n+ Audit ID & Lý do Tầng 1 SCP", fc="#FEF2F2", ec="#B91C1C", t_size=8.4)

    draw_arrow(ax, 20.0, 21.2, 23.8, 21.2)
    draw_arrow(ax, 34.5, 15.3, 34.5, 11.5, color="#475569", ls="--", lw=1.2, both=True)
    ax.text(35.3, 13.4, "SQL Query", fontsize=7.6, color="#475569")
    draw_arrow(ax, 45.0, 21.2, 46.8, 21.2)

    # Orthogonal branches from diamond
    ax.plot([68.1, 70.5, 70.5], [21.2, 21.2, 24.9], color="#15803D", lw=1.6)
    draw_arrow(ax, 70.5, 24.9, 73.3, 24.9, color="#15803D", lw=1.6)
    ax.text(68.2, 26.2, "Đúng", fontsize=8.2, fontweight="bold", color="#15803D")

    ax.plot([68.1, 70.5, 70.5], [21.2, 21.2, 10.4], color="#B91C1C", lw=1.6)
    draw_arrow(ax, 70.5, 10.4, 73.3, 10.4, color="#B91C1C", lw=1.6)
    ax.text(67.2, 12.2, "Sai khác", fontsize=8.2, fontweight="bold", color="#B91C1C")

    fig.savefig(OUT_DIR / "fig_thesis_auth_bola_flow.png", dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("[+] Saved fig_thesis_auth_bola_flow.png")


def make_fig_dual_branch_clean():
    fig, ax = plt.subplots(figsize=(11.5, 6.4))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 56)
    ax.axis("off")

    draw_rect(ax, 18, 46.5, 64, 7.0, "HTTP Request  ->  FastAPI PEP Middleware", "Trích xuất JWT, truy vấn thuộc tính PostgreSQL 17 và thu thập viễn trắc API Gateway", fc="#F1F5F9", ec="#1E293B", lw=1.5)

    # Branch 1 dashed box
    ax.add_patch(patches.Rectangle((5, 22.5), 41, 20.0, facecolor="#FFF5F5", edgecolor="#B91C1C", lw=1.1, ls="--"))
    ax.text(25.5, 40.8, "Nhánh 1: Luật biểu tượng SCP-ABAC (Tất định)", fontsize=8.6, fontweight="bold", color="#991B1B", ha="center")
    draw_rect(ax, 8.5, 32.5, 34, 6.5, "Thuộc tính rời rạc S-R-A-C", "Subject, Resource, Action, Context", fc="#FFFFFF", ec="#B91C1C", t_size=9.0, b_size=8.0)
    draw_rect(ax, 8.5, 24.0, 34, 6.8, "Bộ máy PDP 8 luật phân tầng", "Chiến lược SCP-Hierarchical -> z_sym", fc="#FEE2E2", ec="#B91C1C", t_size=9.0, b_size=8.0)
    draw_arrow(ax, 25.5, 32.5, 25.5, 31.0, color="#B91C1C")

    # Branch 2 dashed box
    ax.add_patch(patches.Rectangle((54, 22.5), 41, 20.0, facecolor="#EFF6FF", edgecolor="#1D4ED8", lw=1.1, ls="--"))
    ax.text(74.5, 40.8, "Nhánh 2: Quan hệ & Viễn trắc (Học máy)", fontsize=8.6, fontweight="bold", color="#1E40AF", ha="center")
    draw_rect(ax, 57.5, 32.5, 34, 6.5, "Tương tác cặp & Viễn trắc", "Cặp (Resource x Mgr/Dept) + Telemetry", fc="#FFFFFF", ec="#1D4ED8", t_size=9.0, b_size=8.0)
    draw_rect(ax, 57.5, 24.0, 34, 6.8, "Mã hóa 5-Fold OOF M-Estimate", "Làm trơn tần suất + Chuẩn hóa -> z_stat", fc="#DBEAFE", ec="#1D4ED8", t_size=9.0, b_size=8.0)
    draw_arrow(ax, 74.5, 32.5, 74.5, 31.0, color="#1D4ED8")

    # Fusion
    draw_rect(ax, 15, 11.5, 70, 7.5, "Hợp nhất nối kết: z = Concatenate(z_sym, z_stat)", "Calibrated HistGradientBoosting (Isotonic) + Cổng an toàn tối đại (Max-Gate) tại ngưỡng khóa tau*", fc="#F0FDF4", ec="#15803D", lw=1.5)

    # Outputs
    draw_rect(ax, 12, 1.5, 34, 7.0, "Thực thi phán quyết HTTP (PEP)", "ALLOW (200 OK) / DENY (403 Forbidden)\nĐính kèm Header X-ABAC-Audit-ID", fc="#DCFCE7", ec="#15803D", t_size=9.0, b_size=7.8)
    draw_rect(ax, 54, 1.5, 34, 7.0, "Giải thích hậu kiểm XAI", "Exact Coalition Shapley (phi_j)\n+ Nhãn tầng rào cản SCP vi phạm", fc="#FEF3C7", ec="#B45309", t_size=9.0, b_size=7.8)

    # Orthogonal connectors
    ax.plot([50, 50, 25.5], [46.5, 44.5, 44.5], color="#1E293B", lw=1.4)
    draw_arrow(ax, 25.5, 44.5, 25.5, 42.6)
    ax.plot([50, 74.5], [44.5, 44.5], color="#1E293B", lw=1.4)
    draw_arrow(ax, 74.5, 44.5, 74.5, 42.6)

    draw_arrow(ax, 25.5, 22.5, 25.5, 19.2)
    draw_arrow(ax, 74.5, 22.5, 74.5, 19.2)

    draw_arrow(ax, 29, 11.5, 29, 8.7, color="#15803D")
    draw_arrow(ax, 71, 11.5, 71, 8.7, color="#B45309")

    fig.savefig(OUT_DIR / "fig_thesis_dual_branch_clean.png", dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("[+] Saved fig_thesis_dual_branch_clean.png")


def make_fig_csa_scp_intervention():
    fig, ax = plt.subplots(figsize=(11.8, 3.9))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 32)
    ax.axis("off")

    boxes = [
        (2.0, "Pha 1: Chuẩn bị\n(Preparation)", "Kẻ tấn công đăng nhập\ntài khoản Customer hợp lệ\nlấy chuỗi JWT.", "#F8FAFC", "#475569"),
        (26.5, "Pha 2: Tiền điều kiện\n(Pre-condition)", "Khảo sát đường dẫn API\n/orders/{id}, /menu/{id}\ncó tham số ID tuần tự.", "#FFFBEB", "#B45309"),
        (51.0, "Pha 3: Thực thi\n(Execution)", "Thay đổi tham số ID\nđọc trộm GET /orders/1\nhoặc gọi DELETE /menu/1.", "#FEF2F2", "#B91C1C"),
        (75.5, "Pha 4: Hậu quả\n(Post-condition)", "RBAC gốc chỉ kiểm tra\nvai trò Customer -> Trả về\ndữ liệu nhạy cảm.", "#FEF2F2", "#991B1B"),
    ]
    for x, t, b, fc, ec in boxes:
        draw_rect(ax, x, 14.5, 21.5, 15.0, t, b, fc=fc, ec=ec, t_size=8.8, b_size=7.8)

    draw_arrow(ax, 23.5, 22.0, 26.3, 22.0)
    draw_arrow(ax, 48.0, 22.0, 50.8, 22.0)
    draw_arrow(ax, 72.5, 22.0, 75.3, 22.0, color="#B91C1C")

    draw_rect(ax, 40.0, 1.5, 43.5, 7.8, "Điểm can thiệp Phòng ngừa Tình huống (PEP + SCP-ABAC)", "Chặn đứng Pha 3 bằng RULE_5 (s.id == r.owner_id), RULE_4 (BFLA) và gắn X-ABAC-Audit-ID", fc="#F0FDF4", ec="#15803D", lw=1.6, t_size=8.8, b_size=7.8)
    draw_arrow(ax, 61.75, 9.3, 61.75, 14.3, color="#15803D", lw=1.8)
    ax.text(63.0, 11.4, "Bẻ gãy kịch bản tấn công", fontsize=8.0, fontweight="bold", color="#15803D")

    fig.savefig(OUT_DIR / "fig_thesis_csa_scp.png", dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("[+] Saved fig_thesis_csa_scp.png")


if __name__ == "__main__":
    make_fig_auth_and_bola_flow()
    make_fig_dual_branch_clean()
    make_fig_csa_scp_intervention()
