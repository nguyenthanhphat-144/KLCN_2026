# -*- coding: utf-8 -*-
"""
Bộ sinh sơ đồ & biểu đồ học thuật chuẩn mực (Academic Monochrome / Grayscale Standard - High Legibility)
- 100% font Times New Roman, 100% Tiếng Việt.
- Tông màu hàn lâm cổ điển: Trắng (#FFFFFF), Xám nhạt (#EAEAEA, #F5F5F5), Đen (#000000), Viền đen sắc nét.
- Hoàn toàn KHÔNG dùng màu sắc sặc sỡ, loại bỏ hoàn toàn cảm giác "AI-generated".
- Tỷ lệ khung vẽ chuẩn mực, kích thước chữ to rõ (9.0pt - 11.5pt), căn chỉnh tuyệt đối không tràn viền.
- Đảm bảo khi chèn vào trang Word A4 chữ hiển thị to rõ, cực kỳ sắc nét và dễ đọc.
"""
import os
import json
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import numpy as np

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
IMAGES_DIR = os.path.join(BASE_DIR, "images")
BENCH_JSON = os.path.join(BASE_DIR, "docs", "du_lieu", "Ket_Qua_Thuc_Nghiem_So_Sanh_2_Mo_Hinh.json")
if not os.path.exists(BENCH_JSON):
    BENCH_JSON = os.path.join(BASE_DIR, "docs", "Ket_Qua_Thuc_Nghiem_So_Sanh_2_Mo_Hinh.json")

os.makedirs(IMAGES_DIR, exist_ok=True)

plt.rcParams["font.family"] = "Times New Roman"
plt.rcParams["font.serif"] = ["Times New Roman"]
plt.rcParams["font.sans-serif"] = ["Times New Roman"]
plt.rcParams["mathtext.fontset"] = "stix"
plt.rcParams["text.color"] = "#000000"
plt.rcParams["axes.labelcolor"] = "#000000"
plt.rcParams["xtick.color"] = "#000000"
plt.rcParams["ytick.color"] = "#000000"


# ============================================================
#  1. SƠ ĐỒ USE-CASE TỔNG QUÁT (Hình 2.1)
# ============================================================
def create_diagram_usecase():
    fig, ax = plt.subplots(figsize=(8.8, 5.8), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    # Khung biên hệ thống
    sys_box = patches.Rectangle((22, 2), 56, 96, facecolor="#ffffff", edgecolor="#000000", linewidth=1.5, zorder=1)
    ax.add_patch(sys_box)

    # Tiêu đề hệ thống
    sys_hdr = patches.Rectangle((22, 91.5), 56, 6.5, facecolor="#eaeaea", edgecolor="#000000", linewidth=1.0, zorder=2)
    ax.add_patch(sys_hdr)
    ax.text(50, 94.7, "HỆ THỐNG HỖ TRỢ QUẢN LÝ HỒ SƠ KH&CN TÍCH HỢP AI",
            ha="center", va="center", fontsize=11.0, weight="bold", color="#000000", zorder=3)

    # 3 Tác nhân
    actors = [
        (1.5, 63.0, 18.5, 25.0, "Giảng viên /\nTác giả\n(TacGia)"),
        (1.5, 17.0, 18.5, 25.0, "Cán bộ xét duyệt\nKH&CN\n(CanBo)"),
        (80.0, 40.0, 18.5, 25.0, "Quản trị viên\nhệ thống\n(Admin)"),
    ]
    for x, y, w, h, label in actors:
        box = patches.Rectangle((x, y), w, h, facecolor="#f5f5f5", edgecolor="#000000", linewidth=1.3, zorder=2)
        ax.add_patch(box)
        ax.text(x + w / 2, y + h - 4.5, "«Tác nhân»", ha="center", va="center",
                fontsize=9.5, style="italic", color="#333333", zorder=3)
        ax.text(x + w / 2, y + h / 2 - 1.8, label, ha="center", va="center",
                fontsize=10.8, weight="bold", color="#000000", zorder=3)

    # 7 Use Cases
    usecases = [
        (50.0, 84.0, 50.0, 8.5, "UC01: Đăng nhập, phân quyền RBAC & Bảo mật"),
        (50.0, 72.5, 50.0, 8.5, "UC02: Kê khai hồ sơ động 3 nhóm & Gợi ý PhoBERT"),
        (50.0, 61.0, 50.0, 8.5, "UC03: Tra cứu đa tiêu chí, xem PDF & Xuất báo cáo"),
        (50.0, 49.5, 50.0, 8.5, "UC04: Xét duyệt 5 bước, thông báo & Lưu vết"),
        (50.0, 38.0, 50.0, 8.5, "UC05: Xác nhận / hiệu chỉnh nhãn AI & Giải trừ rủi ro"),
        (50.0, 26.5, 50.0, 8.5, "UC06: Phát hiện bất thường đa tầng & Hàng đợi ưu tiên"),
        (50.0, 15.0, 50.0, 8.5, "UC07: Quản trị người dùng, 4 danh mục & Thẩm định AI"),
    ]

    for cx, cy, ew, eh, label in usecases:
        el = patches.Ellipse((cx, cy), ew, eh, facecolor="#ffffff", edgecolor="#000000", linewidth=1.2, zorder=2)
        ax.add_patch(el)
        ax.text(cx, cy, label, ha="center", va="center", fontsize=9.8, weight="bold", color="#000000", zorder=3)

    # Đường nối
    for uy in [84.0, 72.5, 61.0]:
        ax.plot([20.0, 25.0], [75.5, uy], color="#000000", lw=1.2, zorder=4)
    for uy in [84.0, 61.0, 49.5, 38.0, 26.5]:
        ax.plot([20.0, 25.0], [29.5, uy], color="#000000", lw=1.2, zorder=4)
    for uy in [84.0, 72.5, 61.0, 49.5, 38.0, 26.5, 15.0]:
        ax.plot([80.0, 75.0], [52.5, uy], color="#000000", lw=1.2, zorder=4)

    plt.tight_layout()
    plt.savefig(os.path.join(IMAGES_DIR, "hinh_usecase.png"), dpi=300, bbox_inches="tight")
    plt.close()
    print("Generated images/hinh_usecase.png")


# ============================================================
#  2. QUY TRÌNH 5 BƯỚC XÉT DUYỆT (Hình 2.2)
# ============================================================
def create_diagram_workflow():
    fig, ax = plt.subplots(figsize=(8.8, 4.6), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    steps_data = [
        ("BƯỚC 1", "Tiếp nhận &\nKhóa trạng thái",
         ["• Lấy từ Hàng đợi ưu tiên",
          "• Tự chuyển trạng thái:",
          "  \"Đang xét duyệt\"",
          "• Khóa quyền sửa tác giả"]),
        ("BƯỚC 2", "Thẩm định &\nTham vấn AI",
         ["• Soát tệp minh chứng",
          "• Tham vấn PhoBERT",
          "  (Lĩnh vực & Loại CT)",
          "• Rà soát cảnh báo rủi ro"]),
        ("BƯỚC 3", "Quyết định\n3 nhánh",
         ["• [1] Đã duyệt (Hợp lệ)",
          "• [2] Từ chối (nêu lý do)",
          "• [3] Yêu cầu bổ sung",
          "  (yêu cầu tác giả sửa)"]),
        ("BƯỚC 4", "Lưu vết lịch sử\nbất biến",
         ["• Ghi LichSuXetDuyet",
          "  (Kiểm toán quy trình)",
          "• Ghi nhật ký PhanHoiAI",
          "• Gửi thông báo tác giả"]),
        ("BƯỚC 5", "Bổ sung &\nNộp lại hồ sơ",
         ["• Tác giả cập nhật",
          "• Hệ thống phân tích lại",
          "• Tự động chuyển về:",
          "  \"Chờ xét duyệt\""]),
    ]

    box_w = 17.2
    box_h = 63.0
    y_top = 94.0
    y_box = y_top - box_h
    xs = [2.0 + i * 19.8 for i in range(5)]

    for i, (b_hdr, b_title, b_lines) in enumerate(steps_data):
        x = xs[i]

        main_box = patches.Rectangle((x, y_box), box_w, box_h,
                                     facecolor="#ffffff", edgecolor="#000000", linewidth=1.3, zorder=2)
        ax.add_patch(main_box)

        # Header banner
        hdr_h = 10.0
        hdr_rect = patches.Rectangle((x, y_top - hdr_h), box_w, hdr_h,
                                     facecolor="#eaeaea", edgecolor="#000000", linewidth=1.0, zorder=3)
        ax.add_patch(hdr_rect)
        ax.text(x + box_w / 2, y_top - hdr_h / 2, b_hdr,
                ha="center", va="center", fontsize=11.2, weight="bold", color="#000000", zorder=4)

        # Title
        ax.text(x + box_w / 2, y_top - hdr_h - 6.5, b_title,
                ha="center", va="center", fontsize=10.2, weight="bold", color="#000000", zorder=4)

        ax.plot([x + 1.0, x + box_w - 1.0], [y_top - hdr_h - 13.5, y_top - hdr_h - 13.5],
                color="#000000", linewidth=0.8, zorder=3)

        # Bullet items
        text_y = y_top - hdr_h - 18.0
        for line in b_lines:
            weight = "bold" if "[1]" in line or "Đang xét duyệt" in line or "Chờ xét duyệt" in line else "normal"
            ax.text(x + 1.0, text_y, line,
                    ha="left", va="top", fontsize=9.5, weight=weight, color="#000000", zorder=4)
            text_y -= 6.8

        if i < 4:
            ax.annotate("", xy=(xs[i+1] - 0.5, y_box + box_h * 0.52),
                        xytext=(x + box_w + 0.5, y_box + box_h * 0.52),
                        arrowprops=dict(arrowstyle="->", lw=1.5, color="#000000"), zorder=5)

    # Return loop
    ax.annotate("", xy=(xs[0] + box_w / 2, y_box - 0.5),
                xytext=(xs[4] + box_w / 2, y_box - 0.5),
                arrowprops=dict(arrowstyle="->", lw=1.4, color="#000000",
                                connectionstyle="arc3,rad=-0.16", linestyle="--"),
                zorder=5)

    loop_lbl = patches.Rectangle((20.0, 3.0), 60.0, 8.5,
                                 facecolor="#f5f5f5", edgecolor="#000000", linewidth=1.1, zorder=6)
    ax.add_patch(loop_lbl)
    ax.text(50.0, 7.2, "Vòng lặp nộp lại: Tác giả bổ sung hồ sơ (Bước 5) → Tự động gửi lại Bước 1",
            ha="center", va="center", fontsize=10.2, weight="bold", color="#000000", zorder=7)

    plt.tight_layout()
    plt.savefig(os.path.join(IMAGES_DIR, "hinh1_quytrinh_5buoc.png"), dpi=300, bbox_inches="tight")
    plt.close()
    print("Generated images/hinh1_quytrinh_5buoc.png")


# ============================================================
#  3. SƠ ĐỒ PHÂN TÍCH LỚP BCE (Hình 2.3) - CHỮ TO RÕ, ĐƠN SẮC
# ============================================================
def create_diagram_bce():
    fig, ax = plt.subplots(figsize=(9.6, 7.2), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    cols = [
        (2.0, 3.0, 30.0, 94.0, "LỚP BIÊN (BOUNDARY)", [
            ("LoginView", "login.html (Xác thực tài khoản)"),
            ("DashboardView", "dashboard.html (KPI & Biểu đồ)"),
            ("HoSoFormView", "hoso_form.html (Biểu mẫu 3 nhóm)"),
            ("HoSoListView", "hoso_list.html (Bộ lọc đa tiêu chí)"),
            ("HoSoDetailView", "hoso_detail.html (Thẩm định hồ sơ)"),
            ("CatalogManageView", "catalogs.html (Quản trị 4 danh mục)"),
            ("AICenterView", "ai_center.html (Giám sát mô hình AI)"),
        ]),
        (35.0, 3.0, 30.0, 94.0, "LỚP ĐIỀU KHIỂN (CONTROL)", [
            ("AuthRBACController", "app.py (Xác thực & Phân quyền)"),
            ("HoSoWorkflowController", "app.py (Điều phối quy trình 5 bước)"),
            ("CatalogCRUDController", "app.py (Quản lý danh mục CSDL)"),
            ("KHCNAIEngine", "ai_engine.py (Tổng hợp AI & Rủi ro)"),
            ("PhoBERTClassifier", "phobert_finetune.py (Đa nhiệm)"),
            ("ModelBenchmark", "model_benchmark.py (Kiểm định F1)"),
            ("ReportingService", "reporting_service.py (Xuất PDF/XLS)"),
        ]),
        (68.0, 3.0, 30.0, 94.0, "LỚP THỰC THỂ (ENTITY)", [
            ("NguoiDung", "Bảng tài khoản & Phân quyền RBAC"),
            ("HoSoKHCN", "Bảng trung tâm 13 trường chuẩn"),
            ("LinhVuc & LoaiCongTrinh", "Danh mục chuẩn & Giờ NCKH"),
            ("TapChiHopLe & TacGia", "ISSN uy tín & Danh mục tác giả"),
            ("LichSuXetDuyet", "Lưu vết kiểm toán bất biến"),
            ("PhanHoiAI", "Nhật ký phản hồi Retrain AI"),
            ("ThucNghiemMoHinhAI", "Chỉ số F1, Accuracy, độ trễ ms"),
        ]),
    ]

    for x, y, w, h, col_title, items in cols:
        col_box = patches.Rectangle((x, y), w, h, facecolor="#fafafa", edgecolor="#000000", linewidth=1.3, zorder=2)
        ax.add_patch(col_box)

        hdr_h = 7.0
        hdr_rect = patches.Rectangle((x, y + h - hdr_h), w, hdr_h, facecolor="#eaeaea", edgecolor="#000000", linewidth=1.0, zorder=3)
        ax.add_patch(hdr_rect)
        ax.text(x + w / 2, y + h - hdr_h / 2, col_title,
                ha="center", va="center", fontsize=11.2, weight="bold", color="#000000", zorder=4)

        item_h = 10.2
        for idx, (cls_name, cls_desc) in enumerate(items):
            iy = y + h - hdr_h - 2.5 - idx * (item_h + 1.8)
            ibox = patches.Rectangle((x + 1.2, iy - item_h), w - 2.4, item_h,
                                     facecolor="#ffffff", edgecolor="#333333", linewidth=0.9, zorder=4)
            ax.add_patch(ibox)
            ax.text(x + 2.5, iy - item_h * 0.35, cls_name,
                    ha="left", va="center", fontsize=10.5, weight="bold", color="#000000", zorder=5)
            ax.text(x + 2.5, iy - item_h * 0.72, cls_desc,
                    ha="left", va="center", fontsize=9.2, weight="normal", color="#333333", zorder=5)

    def arrow_conn(x1, x2, label):
        ax.annotate("", xy=(x2, 50), xytext=(x1, 50),
                    arrowprops=dict(arrowstyle="<->", lw=1.4, color="#000000"), zorder=6)
        ax.text((x1 + x2) / 2, 53, label, ha="center", va="bottom",
                fontsize=9.5, weight="bold", color="#000000", rotation=90, zorder=6)

    arrow_conn(32.0, 35.0, "Sự kiện / Dữ liệu")
    arrow_conn(65.0, 68.0, "Truy vấn CSDL")

    plt.tight_layout()
    plt.savefig(os.path.join(IMAGES_DIR, "hinh_bce.png"), dpi=300, bbox_inches="tight")
    plt.close()
    print("Generated images/hinh_bce.png")


# ============================================================
#  4. KIẾN TRÚC HỆ THỐNG 3 TẦNG (Hình 3.1) - CHỮ TO RÕ, ĐƠN SẮC
# ============================================================
def create_diagram_system_architecture():
    fig, ax = plt.subplots(figsize=(9.8, 7.4), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    tiers = [
        # Tầng 1: Trình diễn (y: 69 to 98, h=29)
        (1.5, 69, 97, 29, "TẦNG TRÌNH DIỄN (PRESENTATION TIER) — GIAO DIỆN WEB (HTML5, BOOTSTRAP 5, CHART.JS)", [
            (3.0, 70.5, 22.5, 21.0, "Tổng quan & Báo cáo", [
                "• Dashboard KPI 7 chỉ số",
                "• Biểu đồ phân bố Chart.js",
                "• Xuất Excel & PDF đa trang",
            ]),
            (27.5, 70.5, 22.5, 21.0, "Kê khai 3 nhóm hồ sơ", [
                "• Form động Bài báo/Đề tài",
                "• Gợi ý PhoBERT tức thời",
                "• Tải lên minh chứng PDF",
            ]),
            (52.0, 70.5, 22.5, 21.0, "Xét duyệt & Danh mục", [
                "• Giao diện duyệt 5 bước",
                "• Thẩm định minh chứng số",
                "• Quản trị 4 danh mục chuẩn",
            ]),
            (76.5, 70.5, 20.5, 21.0, "Phân tích & Kiểm định", [
                "• Đối sánh PhoBERT - SVM",
                "• Giám sát rủi ro đa tầng",
                "• Kích hoạt Active Learning",
            ]),
        ]),
        # Tầng 2: Nghiệp vụ & AI (y: 35.5 to 64.5, h=29)
        (1.5, 35.5, 97, 29, "TẦNG XỬ LÝ NGHIỆP VỤ & TRÍ TUỆ NHÂN TẠO (APPLICATION & AI TIER) — FLASK & PYTORCH", [
            (3.0, 37.0, 22.5, 21.0, "Điều phối nghiệp vụ", [
                "• Xác thực PBKDF2 & RBAC",
                "• Kiểm soát 5 trạng thái",
                "• Lưu vết kiểm toán bất biến",
            ]),
            (27.5, 37.0, 22.5, 21.0, "Tiền xử lý tiếng Việt", [
                "• Hợp nhất 5 trường văn bản",
                "• Tách từ ghép PyVi",
                "• Lọc từ dừng học thuật",
            ]),
            (52.0, 37.0, 22.5, 21.0, "Phân loại đa nhiệm", [
                "• Chính: PhoBERT (vinai)",
                "• Đối chứng: TF-IDF + SVM",
                "• 6 Lĩnh vực & 3 Nhóm loại",
            ]),
            (76.5, 37.0, 20.5, 21.0, "Phát hiện bất thường", [
                "• Đồ thị tri thức NetworkX",
                "• Rừng cô lập Isolation Forest",
                "• Deep Autoencoder (PyTorch)",
            ]),
        ]),
        # Tầng 3: Lưu trữ (y: 2 to 31, h=29)
        (1.5, 2, 97, 29, "TẦNG LƯU TRỮ DỮ LIỆU & TRỌNG SỐ MÔ HÌNH (DATA & PERSISTENCE TIER) — SQLITE 3 & MODELS", [
            (3.0, 3.5, 30.5, 21.0, "CSDL SQLite 3 (khcn_system.db)", [
                "• 10 bảng quan hệ chuẩn hóa 3NF",
                "• Khóa ngoại toàn vẹn, chỉ mục tối ưu",
                "• Bảng trung tâm HoSoKHCN (13 trường)",
            ]),
            (35.5, 3.5, 30.5, 21.0, "Trọng số AI & Minh chứng", [
                "• Checkpoint phobert_classifier.pt (55MB)",
                "• Pipeline đối chứng svm_pipeline.joblib",
                "• Thư mục lưu minh chứng uploads/",
            ]),
            (68.0, 3.5, 29.0, 21.0, "Dữ liệu thực nghiệm & Báo cáo", [
                "• Bộ chuẩn hóa 240 mẫu 13 trường",
                "• Nhật ký đối sánh F1-Score (JSON)",
                "• Biểu mẫu xuất kết quả Excel & PDF",
            ]),
        ]),
    ]

    for tx, ty, tw, th, title, cards in tiers:
        tier_box = patches.Rectangle((tx, ty), tw, th, facecolor="#fafafa", edgecolor="#000000", linewidth=1.3, zorder=2)
        ax.add_patch(tier_box)
        hdr_h = 5.6
        hdr_rect = patches.Rectangle((tx, ty + th - hdr_h), tw, hdr_h, facecolor="#eaeaea", edgecolor="#000000", linewidth=1.0, zorder=3)
        ax.add_patch(hdr_rect)
        ax.text(tx + tw / 2, ty + th - hdr_h / 2, title,
                ha="center", va="center", fontsize=10.5, weight="bold", color="#000000", zorder=4)

        for cx, cy, cw, ch, c_title, c_bullets in cards:
            cbox = patches.Rectangle((cx, cy), cw, ch, facecolor="#ffffff", edgecolor="#333333", linewidth=0.9, zorder=4)
            ax.add_patch(cbox)
            c_hdr_h = 4.8
            chdr = patches.Rectangle((cx, cy + ch - c_hdr_h), cw, c_hdr_h, facecolor="#f2f2f2", edgecolor="#333333", linewidth=0.8, zorder=5)
            ax.add_patch(chdr)
            ax.text(cx + cw / 2, cy + ch - c_hdr_h / 2, c_title,
                    ha="center", va="center", fontsize=9.8, weight="bold", color="#000000", zorder=6)
            by = cy + ch - c_hdr_h - 3.2
            for b in c_bullets:
                ax.text(cx + 1.2, by, b, ha="left", va="top",
                        fontsize=8.8, color="#000000", zorder=6)
                by -= 4.8

    def arrow_two_way(x, y1, y2, label):
        ax.annotate("", xy=(x, y2), xytext=(x, y1),
                    arrowprops=dict(arrowstyle="<->", lw=1.4, color="#000000"), zorder=7)
        ax.text(x + 1.5, (y1 + y2) / 2, label, ha="left", va="center",
                fontsize=9.2, weight="bold", color="#000000", zorder=7)

    arrow_two_way(50, 69, 64.5, "▲▼ HTTP REST / JSON & Giao diện Web (HTML5/Bootstrap)")
    arrow_two_way(50, 35.5, 31, "▲▼ SQLAlchemy / SQLite & PyTorch Tensor I/O")

    plt.tight_layout()
    plt.savefig(os.path.join(IMAGES_DIR, "hinh3_kientruc_he_thong.png"), dpi=300, bbox_inches="tight")
    plt.close()
    print("Generated images/hinh3_kientruc_he_thong.png")


# ============================================================
#  5. KIẾN TRÚC PIPELINE PHÂN LOẠI AI (Hình 3.3)
# ============================================================
def create_diagram_pipeline(bench):
    pho_f1 = bench["phobert_metrics"]["f1_score"]
    svm_f1 = bench["svm_metrics"]["f1_score"]
    delta_f1 = bench["selected_model"]["delta_f1"]

    fig, ax = plt.subplots(figsize=(8.8, 4.8), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    boxes = [
        (2.0, 26.0, 16.5, 50.0, "Hồ sơ KH&CN\nĐầu vào", [
            "• 13 trường chuẩn:",
            "  - Tiêu đề",
            "  - Tóm tắt",
            "  - Từ khóa",
            "  - Tác giả",
            "  - Đơn vị chủ trì",
            "  - Minh chứng PDF"
        ]),
        (20.5, 26.0, 17.5, 50.0, "Tiền xử lý NLP\nDùng chung", [
            "• Hợp nhất văn bản",
            "  (5 trường thông tin)",
            "• Tách từ ghép PyVi",
            "  (Fallback Regex 60+)",
            "• Lọc từ dừng học thuật",
            "• Chuẩn hóa Unicode"
        ]),
        (40.5, 51.0, 25.0, 45.0, "Mô hình chính: PhoBERT\n(PyTorch Transformer)", [
            "• vinai/phobert-base (768d)",
            "• Đóng băng 10 tầng dưới",
            "• Fine-tune 2 tầng trên (10, 11)",
            f"• F1 Lĩnh vực: {pho_f1:.2f}%",
            "• F1 Loại CT: 100.0%"
        ]),
        (40.5, 3.0, 25.0, 45.0, "Mô hình đối chứng:\nTF-IDF + LinearSVC", [
            "• TfidfVectorizer (n-gram 1-2)",
            "• Bộ phân loại LinearSVC",
            "• Platt Scaling (Sigmoid)",
            f"• F1 Lĩnh vực: {svm_f1:.2f}%",
            "• F1 Loại CT: 100.0%"
        ]),
        (68.0, 28.0, 14.5, 46.0, "Lựa chọn &\nĐánh giá", [
            "• Chọn PhoBERT",
            f"  (+{delta_f1:.2f}% F1)",
            "• Đối sánh độ lệch",
            "  giữa 2 mô hình",
            "• Cảnh báo nếu",
            "  tin cậy < 60%"
        ]),
        (85.0, 28.0, 13.0, 46.0, "Đầu ra\nĐa nhiệm", [
            "• 6 Lĩnh vực",
            "• 3 Nhóm loại",
            "• Độ tin cậy",
            "• Gợi ý tức thời"
        ]),
    ]

    for x, y, w, h, title, bullets in boxes:
        card = patches.Rectangle((x, y), w, h, facecolor="#ffffff", edgecolor="#000000", linewidth=1.2, zorder=2)
        ax.add_patch(card)

        hdr_h = 10.5 if "\n" in title else 8.5
        chdr = patches.Rectangle((x, y + h - hdr_h), w, hdr_h, facecolor="#eaeaea", edgecolor="#000000", linewidth=1.0, zorder=3)
        ax.add_patch(chdr)
        ax.text(x + w / 2, y + h - hdr_h / 2, title,
                ha="center", va="center", fontsize=10.0, weight="bold", color="#000000", zorder=4)

        by = y + h - hdr_h - 3.5
        for b in bullets:
            weight = "bold" if "F1" in b or "PhoBERT" in b else "normal"
            ax.text(x + 1.0, by, b, ha="left", va="top",
                    fontsize=9.0, weight=weight, color="#000000", zorder=4)
            by -= 5.8

    def arr(x1, y1, x2, y2):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="->", lw=1.3, color="#000000"), zorder=5)

    arr(18.5, 51.0, 20.5, 51.0)
    arr(38.0, 57.0, 40.5, 73.0)
    arr(38.0, 45.0, 40.5, 26.0)
    arr(65.5, 73.0, 68.0, 56.0)
    arr(65.5, 26.0, 68.0, 48.0)
    arr(82.5, 51.0, 85.0, 51.0)

    plt.tight_layout()
    plt.savefig(os.path.join(IMAGES_DIR, "hinh2_kientruc_ai_pipeline.png"), dpi=300, bbox_inches="tight")
    plt.close()
    print("Generated images/hinh2_kientruc_ai_pipeline.png")


# ============================================================
#  6. SƠ ĐỒ PHÁT HIỆN BẤT THƯỜNG ĐA TẦNG (Hình 3.4)
# ============================================================
def create_diagram_anomaly():
    fig, ax = plt.subplots(figsize=(8.8, 5.4), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    modules = [
        (2.0, 54.0, 30.0, 42.0, "Đồ thị tri thức NetworkX", [
            "• Đỉnh: Hồ sơ, Tác giả, Lĩnh vực, Tạp chí",
            "• Cạnh: Đồng tác giả, Công bố tại",
            "• Đo độ trung tâm bậc (Degree Centrality)",
            "• Phát hiện lệch chuyên môn lịch sử tác giả"
        ]),
        (35.0, 54.0, 30.0, 42.0, "Rừng cô lập Isolation Forest", [
            "• 100 cây cô lập (n_estimators=100)",
            "• Tham số Contamination = 0.25",
            "• Đo độ sâu đường đi trung bình h(x)",
            "• Chuẩn hóa điểm bất thường về [0, 1]"
        ]),
        (68.0, 54.0, 30.0, 42.0, "Deep Autoencoder (PyTorch)", [
            "• Cấu trúc nén: 6 → 16 → 4 → 16 → 6",
            "• Tối ưu hàm MSELoss (250 epochs)",
            "• Phát hiện tương quan phi tuyến bất thường",
            "• Nút thắt cổ chai 4 chiều (Bottleneck)"
        ]),
        (2.0, 4.0, 30.0, 42.0, "Kiểm tra Trùng lặp & Quy tắc", [
            "• Độ tương đồng Cosine TF-IDF ≥ 62.0%",
            "• Đối chiếu danh mục Tạp chí Predatory",
            "• Phát hiện khai báo lệch lĩnh vực đăng ký",
            "• Kiểm tra định dạng & thiếu minh chứng"
        ]),
        (35.0, 4.0, 30.0, 42.0, "Hợp nhất Điểm rủi ro liên tục", [
            "• Tổ hợp tuyến tính 3 thành phần:",
            "  Score = 35% IF + 35% AE + 30% Rules",
            "• Ngưỡng bật cờ cảnh báo: Score ≥ 0.50",
            "• Hỗ trợ giải trình & xác nhận của Cán bộ"
        ]),
        (68.0, 4.0, 30.0, 42.0, "Hàng đợi Xét duyệt ưu tiên", [
            "• Sắp xếp hồ sơ chờ xử lý giảm dần",
            "  theo Điểm rủi ro tổng hợp",
            "• Cán bộ ưu tiên rà soát hồ sơ nguy cơ",
            "• Tối ưu hóa thời gian & nâng cao chất lượng"
        ]),
    ]

    for x, y, w, h, title, bullets in modules:
        card = patches.Rectangle((x, y), w, h, facecolor="#ffffff", edgecolor="#000000", linewidth=1.3, zorder=2)
        ax.add_patch(card)

        hdr_h = 8.8
        chdr = patches.Rectangle((x, y + h - hdr_h), w, hdr_h, facecolor="#eaeaea", edgecolor="#000000", linewidth=1.0, zorder=3)
        ax.add_patch(chdr)
        ax.text(x + w / 2, y + h - hdr_h / 2, title,
                ha="center", va="center", fontsize=10.5, weight="bold", color="#000000", zorder=4)

        by = y + h - hdr_h - 4.2
        for b in bullets:
            weight = "bold" if "Score =" in b or "≥ 0.50" in b else "normal"
            ax.text(x + 1.2, by, b, ha="left", va="top",
                    fontsize=9.2, weight=weight, color="#000000", zorder=4)
            by -= 7.0

    def arr(x1, y1, x2, y2):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="->", lw=1.3, color="#000000"), zorder=5)

    arr(17.0, 54.0, 45.0, 46.0)
    arr(50.0, 54.0, 50.0, 46.0)
    arr(83.0, 54.0, 55.0, 46.0)
    arr(32.0, 25.0, 35.0, 25.0)
    arr(65.0, 25.0, 68.0, 25.0)

    plt.tight_layout()
    plt.savefig(os.path.join(IMAGES_DIR, "hinh2_phat_hien_bat_thuong.png"), dpi=300, bbox_inches="tight")
    plt.close()
    print("Generated images/hinh2_phat_hien_bat_thuong.png")


# ============================================================
#  7. SƠ ĐỒ ERD CƠ SỞ DỮ LIỆU VẬT LÝ (Hình 3.2) - CHỮ TO RÕ, ĐƠN SẮC
# ============================================================
def create_diagram_erd():
    fig, ax = plt.subplots(figsize=(9.6, 7.8), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    def draw_table(x, y, w, h, name, fields):
        shadow = patches.Rectangle((x+0.3, y-0.4), w, h, facecolor="#e5e5e5", edgecolor="none", zorder=1)
        ax.add_patch(shadow)
        body = patches.Rectangle((x, y), w, h, facecolor="#ffffff", edgecolor="#000000", linewidth=1.2, zorder=2)
        ax.add_patch(body)
        hdr_h = 4.6
        hdr = patches.Rectangle((x, y + h - hdr_h), w, hdr_h, facecolor="#eaeaea", edgecolor="#000000", linewidth=1.0, zorder=3)
        ax.add_patch(hdr)
        ax.text(x + w / 2, y + h - hdr_h / 2, name,
                ha="center", va="center", fontsize=10.0, weight="bold", color="#000000", zorder=4)
        
        available_h = h - hdr_h - 2.0
        line_step = min(available_h / max(len(fields), 1), 3.0)
        fy = y + h - hdr_h - 2.0
        
        for fld in fields:
            weight = "bold" if "[PK]" in fld or "[FK]" in fld or "[AI]" in fld or "--" in fld else "normal"
            ax.text(x + 1.2, fy, fld, ha="left", va="top",
                    fontsize=8.6, weight=weight, color="#000000", zorder=4)
            fy -= line_step

    # Left Column (4 Catalogs): x=1.5, w=26.0, y=3, 27, 51, 75, h=22
    draw_table(1.5, 75, 26.0, 22, "LinhVuc", [
        "[PK] maLinhVuc : INT",
        "  maCode : VARCHAR UNIQUE",
        "  tenLinhVuc : NVARCHAR",
        "  moTa, tuKhoaDacTrung",
        "  trangThai : INT (1/0)",
    ])
    draw_table(1.5, 51, 26.0, 22, "LoaiCongTrinh", [
        "[PK] maLoai : INT",
        "  maCodeLoai : VARCHAR UNIQUE",
        "  tenLoai : NVARCHAR",
        "  nhomCongTrinh : NVARCHAR",
        "  gioChuanQuyDoi : REAL",
    ])
    draw_table(1.5, 27, 26.0, 22, "TapChiHopLe", [
        "[PK] maTapChi : INT",
        "  tenTapChi, chiSoISSN",
        "  xepHang : NVARCHAR",
        "[FK] maLinhVuc -> LinhVuc",
        "  uyTin : INT (1-Hợp lệ, 0-Cảnh báo)",
    ])
    draw_table(1.5, 3, 26.0, 22, "DanhMucTacGia", [
        "[PK] maTacGia : INT (Auto)",
        "  maCodeTG : VARCHAR UNIQUE",
        "  hoTen, hocHamHocVi",
        "[FK] maLinhVucChinh -> LinhVuc",
        "  donViCongTac, email, orcid",
    ])

    # Center Column (Central HoSoKHCN & Benchmark): x=29.5, w=41.0
    draw_table(29.5, 23, 41.0, 74, "HoSoKHCN (Bảng trung tâm 13 trường)", [
        "[PK] maHoSo : VARCHAR(30) (HS-2026-xxxx)",
        "[FK] maNguoiNop -> NguoiDung(maNguoiDung)",
        "[FK] maLinhVuc -> LinhVuc(maLinhVuc)",
        "[FK] maLoai -> LoaiCongTrinh(maLoai)",
        "[FK] maTapChi -> TapChiHopLe(maTapChi)",
        "--------------------------------------------------",
        "13 Trường: tieuDe, tomTat, tuKhoa,",
        "  thongTinTacGia, donViChuTri, namCongBo,",
        "  kyBaoCao, fileDinhKem, isDeleted...",
        "--------------------------------------------------",
        "Bài báo: doi, tapSo, trangBaiBao",
        "Đề tài: maDeTai, capDeTai, kinhPhi",
        "--------------------------------------------------",
        "[AI] maLinhVucAI, doTinCayAI (PhoBERT: 89.92%)",
        "[AI] nhomCongTrinhAI, doTinCayLoaiAI (100.0%)",
        "[AI] maLinhVucSVM, doTinCaySVM (Baseline: 82.26%)",
        "--------------------------------------------------",
        "trangThai (5 bước thẩm định quy trình)",
        "diemBatThuong (Điểm rủi ro tổng hợp 3 tầng)",
        "coCanhBao (0/1), doTuongDongMax (Cosine TF-IDF)",
    ])
    draw_table(29.5, 3, 41.0, 18, "ThucNghiemMoHinhAI", [
        "[PK] maThucNghiem : INT | tenMoHinh",
        "  precisionScore, recallScore, f1Score",
        "  accuracyScore, thoiGianPhanHoiMs",
    ])

    # Right Column (Users, Alerts, Audit): x=72.5, w=26.0, y=3, 27, 51, 75, h=22
    draw_table(72.5, 75, 26.0, 22, "NguoiDung (RBAC 3 vai trò)", [
        "[PK] maNguoiDung : INT",
        "  hoTen, email UNIQUE",
        "  matKhau (PBKDF2 Hashed)",
        "  vaiTro (Admin/CanBo/TacGia)",
        "  hocHamHocVi, donViCongTac",
    ])
    draw_table(72.5, 51, 26.0, 22, "ThongBao (Nội bộ)", [
        "[PK] maThongBao : INT",
        "[FK] maNguoiNhan -> NguoiDung",
        "[FK] maHoSo -> HoSoKHCN",
        "  noiDung, daDoc (0/1)",
        "  loaiThongBao, ngayTao",
    ])
    draw_table(72.5, 27, 26.0, 22, "LichSuXetDuyet (Kiểm toán)", [
        "[PK] maLichSu : INT",
        "[FK] maHoSo -> HoSoKHCN",
        "[FK] maCanBo -> NguoiDung",
        "  trangThaiCu, trangThaiMoi",
        "  yKienDanhGia, thoiGian",
    ])
    draw_table(72.5, 3, 26.0, 22, "PhanHoiAI (Active Learning)", [
        "[PK] maPhanHoi : INT",
        "[FK] maHoSo -> HoSoKHCN",
        "[FK] maCanBo -> NguoiDung",
        "  maLinhVucAI, maLinhVucThucTe",
        "  ketQuaKhop, vanBanHuanLuyen",
    ])

    # Connecting arrows
    def link_arr(x1, y1, x2, y2):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="->", lw=1.3, color="#000000"), zorder=5)

    # Catalogs -> HoSoKHCN
    link_arr(27.5, 86, 29.5, 82)
    link_arr(27.5, 62, 29.5, 68)
    link_arr(27.5, 38, 29.5, 48)
    link_arr(14.5, 25, 14.5, 27)

    # NguoiDung -> HoSoKHCN & ThongBao
    link_arr(72.5, 82, 70.5, 82)
    link_arr(85.5, 75, 85.5, 73)

    # HoSoKHCN -> ThongBao, LichSu, PhanHoi
    link_arr(70.5, 62, 72.5, 62)
    link_arr(70.5, 38, 72.5, 38)
    link_arr(70.5, 25, 72.5, 14)

    plt.tight_layout()
    plt.savefig(os.path.join(IMAGES_DIR, "hinh_erd.png"), dpi=300, bbox_inches="tight")
    plt.close()
    print("Generated images/hinh_erd.png")


# ============================================================
#  8. BIỂU ĐỒ ĐÁNH GIÁ HIỆU NĂNG THỰC NGHIỆM (Hình 4.1)
# ============================================================
def create_diagram_performance(bench):
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.4), dpi=300)

    # Left: Tổng thể 60 mẫu
    categories = ["Độ chính xác\n(Accuracy)", "Độ chuẩn xác\n(Precision)", "Độ phủ\n(Recall)", "Điểm F1\n(Macro F1)"]
    pho_vals = [90.00, 90.91, 90.00, 89.92]
    svm_vals = [81.67, 84.70, 81.67, 82.26]
    base_vals = [73.33, 81.28, 73.33, 73.94]

    x = np.arange(len(categories))
    w = 0.26

    b1 = ax1.bar(x - w, pho_vals, w, label="PhoBERT (Mô hình chính)", color="#1a1a1a", edgecolor="#000000", lw=1.0)
    b2 = ax1.bar(x, svm_vals, w, label="TF-IDF + LinearSVC (Đối chứng)", color="#666666", edgecolor="#000000", lw=1.0)
    b3 = ax1.bar(x + w, base_vals, w, label="Phân loại thủ công", color="#d5d5d5", edgecolor="#000000", lw=1.0)

    for bar in b1:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width()/2., h + 0.8, f"{h:.1f}%", ha='center', va='bottom', fontsize=9.2, weight='bold')
    for bar in b2:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width()/2., h + 0.8, f"{h:.1f}%", ha='center', va='bottom', fontsize=8.6)
    for bar in b3:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width()/2., h + 0.8, f"{h:.1f}%", ha='center', va='bottom', fontsize=8.6)

    ax1.set_title("Đối sánh trên tập kiểm thử độc lập (60 mẫu)", fontsize=11.2, weight='bold', pad=10)
    ax1.set_ylabel("Tỷ lệ (%)", fontsize=11.0, weight='bold')
    ax1.set_xticks(x)
    ax1.set_xticklabels(categories, fontsize=9.5)
    ax1.set_ylim(60, 105)
    ax1.grid(axis='y', linestyle='--', alpha=0.5, color="#888888")
    ax1.legend(loc='lower right', fontsize=8.8, framealpha=0.9, edgecolor="#000000")

    # Right: F1 theo 6 lĩnh vực
    domains = ["CNTT", "DDT", "CKD", "KTQL", "HSMT", "XHNV"]
    pho_f1_dom = [85.7, 100.0, 100.0, 82.3, 95.2, 76.2]
    svm_f1_dom = [72.7, 82.3, 100.0, 88.9, 80.0, 69.6]

    x2 = np.arange(len(domains))
    w2 = 0.35

    bd1 = ax2.bar(x2 - w2/2, pho_f1_dom, w2, label="PhoBERT (Mô hình chính)", color="#1a1a1a", edgecolor="#000000", lw=1.0)
    bd2 = ax2.bar(x2 + w2/2, svm_f1_dom, w2, label="TF-IDF + LinearSVC", color="#666666", edgecolor="#000000", lw=1.0)

    for bar in bd1:
        h = bar.get_height()
        ax2.text(bar.get_x() + bar.get_width()/2., h + 0.8, f"{h:.1f}%", ha='center', va='bottom', fontsize=8.8, weight='bold')
    for bar in bd2:
        h = bar.get_height()
        ax2.text(bar.get_x() + bar.get_width()/2., h + 0.8, f"{h:.1f}%", ha='center', va='bottom', fontsize=8.6)

    ax2.set_title("Điểm F1 theo 6 lĩnh vực chuyên ngành", fontsize=11.2, weight='bold', pad=10)
    ax2.set_ylabel("Điểm F1 (%)", fontsize=11.0, weight='bold')
    ax2.set_xticks(x2)
    ax2.set_xticklabels(domains, fontsize=10.0, weight='bold')
    ax2.set_ylim(55, 110)
    ax2.grid(axis='y', linestyle='--', alpha=0.5, color="#888888")
    ax2.legend(loc='lower right', fontsize=8.8, framealpha=0.9, edgecolor="#000000")

    plt.tight_layout()
    plt.savefig(os.path.join(IMAGES_DIR, "hinh5_danhgia_hieunang.png"), dpi=300, bbox_inches="tight")
    plt.close()
    print("Generated images/hinh5_danhgia_hieunang.png")


# ============================================================
#  MAIN EXECUTION
# ============================================================
if __name__ == "__main__":
    print("=== Đang sinh toàn bộ sơ đồ học thuật đơn sắc chuẩn (Academic Monochrome) ===")

    if os.path.exists(BENCH_JSON):
        with open(BENCH_JSON, "r", encoding="utf-8") as f:
            bench = json.load(f)
    else:
        bench = {
            "phobert_metrics": {"f1_score": 89.92},
            "svm_metrics": {"f1_score": 82.26},
            "selected_model": {"delta_f1": 7.66}
        }

    create_diagram_usecase()
    create_diagram_workflow()
    create_diagram_bce()
    create_diagram_system_architecture()
    create_diagram_pipeline(bench)
    create_diagram_anomaly()
    create_diagram_erd()
    create_diagram_performance(bench)

    print("\n=== Hoàn tất sinh toàn bộ sơ đồ học thuật ===")
