# -*- coding: utf-8 -*-
"""
CHƯƠNG 4: CÀI ĐẶT HỆ THỐNG
Bao gồm:
- 4.1 Môi trường cài đặt và cấu hình phần mềm
  - Bảng 4.1: Bảng đặc tả môi trường phần cứng, phần mềm và các thư viện chuyên dụng
- 4.2 Cấu trúc thư mục và đặc tả các module mã nguồn
- 4.3 Hiện thực các phân hệ chức năng cốt lõi và giao diện hệ thống
  - Hình 4.1: Giao diện Tổng quan Bảng điều khiển (Dashboard) và Chỉ số KPI Nghiên cứu
  - Hình 4.2: Giao diện Biểu mẫu Khai báo Hồ sơ KH&CN tích hợp Gợi ý AI thời gian thực (Live AI Preview)
  - Hình 4.3: Giao diện Chi tiết Xét duyệt Hồ sơ với Quy trình 5 bước và Kiểm tra Bất thường
  - Hình 4.4: Giao diện Trung tâm AI & Phân tích Đánh giá Hiệu năng Mô hình
"""

import os
from docx.shared import Pt, Cm, RGBColor

def add_chuong_4(doc, helpers):
    add_chapter_title = helpers["add_chapter_title"]
    add_h1 = helpers["add_h1"]
    add_h2 = helpers["add_h2"]
    add_h3 = helpers["add_h3"]
    add_body = helpers["add_body"]
    add_bullet_1 = helpers["add_bullet_1"]
    add_bullet_2 = helpers["add_bullet_2"]
    add_figure_custom = helpers["add_figure_custom"]
    add_table_custom = helpers["add_table_custom"]

    # ==================== BẮT ĐẦU CHƯƠNG 4 ====================
    add_chapter_title(doc, "CHƯƠNG 4: CÀI ĐẶT HỆ THỐNG")

    # 4.1 MÔI TRƯỜNG CÀI ĐẶT
    add_h1(doc, "4.1. MÔI TRƯỜNG CÀI ĐẶT VÀ CẤU HÌNH PHẦN MỀM")
    add_body(doc, "Toàn bộ hệ thống quản lý hồ sơ KH&CN tích hợp AI được cài đặt, huấn luyện mô hình và kiểm thử vận hành thực tế trên môi trường máy chủ thử nghiệm đạt các tiêu chuẩn kỹ thuật sau:")

    t41_headers = ["Hạng mục thành phần", "Thông số kỹ thuật chi tiết", "Vai trò và ghi chú trong hệ thống"]
    t41_data = [
        ["Bộ vi xử lý (CPU)", "Intel Core i7-12700H (14 nhân, 20 luồng, xung nhịp lên tới 4.7 GHz)", "Xử lý đa luồng máy chủ web Flask, truy vấn CSDL và tiền xử lý văn bản PyVi"],
        ["Bộ nhớ trong (RAM)", "16.0 GB DDR4 Bus 3200 MHz", "Nạp mô hình ngôn ngữ PhoBERT vào bộ nhớ và duy trì hàng đợi đệm dữ liệu"],
        ["Bộ xử lý đồ họa (GPU)", "NVIDIA GeForce RTX 3050 Laptop GPU (4GB VRAM GDDR6)", "Tăng tốc độ tính toán ma trận trong quá trình fine-tuning PhoBERT và Deep Autoencoder"],
        ["Hệ điều hành", "Microsoft Windows 11 Pro 64-bit / Tương thích hoàn toàn Ubuntu Linux 22.04 LTS", "Môi trường thực thi máy chủ ứng dụng"],
        ["Môi trường thực thi chính", "Python 3.12 64-bit", "Ngôn ngữ lập trình cốt lõi của toàn bộ hệ thống"],
        ["Vi khung Web & Bảo mật", "Flask 3.0.x, Werkzeug Security (WSGI Server)", "Điều phối 37 route HTTP/JSON, phiên Session, băm mật khẩu và RBAC"],
        ["Hệ quản trị CSDL", "SQLite 3.42+ (hỗ trợ chuyển đổi Microsoft SQL Server)", "Lưu trữ 10 bảng chuẩn 3NF, giao dịch ACID và toàn vẹn khóa ngoại"],
        ["Thư viện Học sâu (Deep Learning)", "PyTorch 2.4.x / Transformers (Hugging Face) 4.40+", "Hiện thực mạng phân loại đa nhiệm PhoBERT và Deep Autoencoder"],
        ["Thư viện Học máy truyền thống", "Scikit-learn 1.5.x, NumPy, SciPy, Joblib", "Hiện thực TF-IDF, LinearSVC, Platt Scaling và Isolation Forest"],
        ["Thư viện Xử lý tiếng Việt", "PyVi (kèm cơ chế từ điển ghép dự phòng an toàn WDAC)", "Tách từ ghép tiếng Việt học thuật ổn định trên Windows 11 & Linux"],
        ["Thư viện Phân tích Đồ thị", "NetworkX 3.2+", "Xây dựng đồ thị liên kết học thuật (113 đỉnh, 159 cạnh) & Centrality"],
        ["Giao diện & Báo cáo tài liệu", "Bootstrap 5.3, Bootstrap Icons, Chart.js, openpyxl, reportlab", "Giao diện không gian làm việc ngoại tuyến, xuất Excel (.xlsx) và PDF"]
    ]
    add_table_custom(doc, 4, "Bảng đặc tả môi trường phần cứng, phần mềm và các thư viện chuyên dụng",
                     t41_headers, t41_data, col_widths=[4.0, 5.5, 6.5])

    # 4.2 CẤU TRÚC THƯ MỤC VÀ ĐẶC TẢ CÁC MODULE
    add_h1(doc, "4.2. CẤU TRÚC THƯ MỤC VÀ ĐẶC TẢ CÁC MODULE MÃ NGUỒN")
    add_body(doc, "Dự án được tổ chức khoa học theo mô hình cấu trúc mô-đun hóa cao, phân định ranh giới rõ ràng giữa tầng điều khiển web, động cơ AI, cơ sở dữ liệu, dịch vụ báo cáo, giao diện khuôn mẫu và bộ kiểm thử tự động:")

    add_bullet_1(doc, "Module điều phối máy chủ web Flask chính với 37 endpoint nghiệp vụ và API: đăng nhập/đăng ký tài khoản (/login, /register), quản lý hồ sơ cá nhân & đổi mật khẩu (/tai-khoan, /doi-mat-khau), quản trị người dùng (/quan-tri/nguoi-dung), CRUD hồ sơ & xem trước minh chứng PDF bảo mật (/hoso/<ma_ho_so>/tep-dinh-kem), quy trình xét duyệt 5 bước, trung tâm thông báo thời gian thực (/thong-bao), quản lý 04 danh mục (/danh-muc), Trung tâm AI (/ai-center) và xuất báo cáo (/bao-cao/excel, /bao-cao/pdf).", bold_prefix="app.py: ")
    add_bullet_1(doc, "Module quản trị cơ sở dữ liệu quan hệ khcn_system.db (10 bảng chuẩn 3NF), tự động kiểm tra nâng cấp lược đồ (schema migration), thực thi khóa ngoại, hỗ trợ kết nối kép SQLite / SQL Server và khởi tạo dữ liệu chuẩn hóa ẩn danh.", bold_prefix="database.py & db_config.py: ")
    add_bullet_1(doc, "Động cơ Trí tuệ Nhân tạo trung tâm (lớp KHCNAIEngine): hợp nhất văn bản công bằng, tách từ tiếng Việt (tích hợp cơ chế dự phòng từ điển ghép khi chính sách Windows Smart App Control chặn thư viện nhị phân), suy luận đa nhiệm PhoBERT & TF-IDF + LinearSVC, đồng thời vận hành trọn vẹn pipeline phát hiện bất thường đa tầng gồm NetworkX, Isolation Forest và Deep Autoencoder (PyTorch 6 -> 16 -> 4 -> 16 -> 6).", bold_prefix="ai_engine.py: ")
    add_bullet_1(doc, "Bộ module huấn luyện tinh chỉnh thực tế trọng số vinai/phobert-base bằng PyTorch (lưu checkpoint phobert_classifier.pt) và chạy thực nghiệm đối sánh khách quan trên bộ 240 mẫu chuẩn hóa 13 trường (xuất kết quả ra docs/Ket_Qua_Thuc_Nghiem_So_Sanh_2_Mo_Hinh.json).", bold_prefix="phobert_finetune.py & model_benchmark.py: ")
    add_bullet_1(doc, "Module kết xuất báo cáo thống kê chuyên nghiệp ra tập tin bảng tính Microsoft Excel (.xlsx đa trang tính) và báo cáo tổng hợp PDF tiếng Việt chuẩn phông chữ học thuật.", bold_prefix="reporting_service.py: ")
    add_bullet_1(doc, "Thư mục chứa 13 khuôn mẫu giao diện HTML Jinja2 thuần Việt (base.html, dashboard.html, hoso_list.html, hoso_form.html, hoso_detail.html, ai_center.html, catalogs.html, users.html, login.html, register.html, account_profile.html, change_password.html, notifications.html).", bold_prefix="templates/: ")
    add_bullet_1(doc, "Thư mục tài nguyên tĩnh gồm bảng kiểu không gian làm việc css/workspace.css, kịch bản tương tác js/workspace.js (xử lý đóng mở sidebar, xem ẩn/hiện mật khẩu, bộ lọc) và thư mục vendor/ đóng gói ngoại tuyến hoàn toàn Bootstrap 5, Bootstrap Icons và Chart.js.", bold_prefix="static/ & scripts/: ")

    # 4.3 HIỆN THỰC CÁC PHÂN HỆ VÀ GIAO DIỆN
    add_h1(doc, "4.3. HIỆN THỰC CÁC PHÂN HỆ CHỨC NĂNG CỐT LÕI VÀ GIAO DIỆN HỆ THỐNG")
    add_body(doc, "Dưới đây là hình ảnh chụp giao diện thực tế từ không gian làm việc HUIT Research đang vận hành hoàn chỉnh trên cơ sở dữ liệu 35 hồ sơ nghiên cứu chọn lọc:")

    add_h2(doc, "4.3.1. Phân hệ Bảng điều khiển Tổng quan (Dashboard) và Hàng đợi Xét duyệt Ưu tiên")
    add_body(doc, "Giao diện Tổng quan cung cấp thanh điều hướng dọc trực quan, chuông thông báo thời gian thực, 04 thẻ chỉ số KPI cốt lõi (35 tổng hồ sơ, tỷ lệ duyệt, hồ sơ chờ xử lý, 13 hồ sơ rủi ro bất thường), Bảng xét duyệt ưu tiên xếp hạng giảm dần theo điểm rủi ro R_i, cùng biểu đồ thống kê theo 06 lĩnh vực chuyên ngành và nút kết xuất nhanh báo cáo Excel/PDF:")

    add_figure_custom(doc, "images/hinh4_dashboard_overview.jpg", 4,
                      "Giao diện Bảng điều khiển Tổng quan (Dashboard) và Chỉ số KPI Nghiên cứu", width_cm=15.0)

    add_h2(doc, "4.3.2. Phân hệ Khai báo Hồ sơ KH&CN tích hợp Gợi ý AI thời gian thực (Live AI Preview)")
    add_body(doc, "Trên biểu mẫu khai báo hồ sơ mới (/hoso/them-moi), ngay khi giảng viên nhập tiêu đề, tóm tắt và từ khóa công trình, khung 'Gợi ý phân loại tự động (PhoBERT)' ở cột phải lập tức phân tích ngữ cảnh tiếng Việt sau 350ms, hiển thị rõ Lĩnh vực gợi ý, Nhóm loại công trình dự đoán, kết quả đối chứng TF-IDF + SVM và nút áp dụng nhanh nhãn gợi ý vào biểu mẫu:")

    add_figure_custom(doc, "images/hinh4_hoso_form_ai.jpg", 4,
                      "Giao diện Biểu mẫu Khai báo Hồ sơ KH&CN tích hợp Gợi ý AI thời gian thực (Live AI Preview)", width_cm=15.0)

    add_h2(doc, "4.3.3. Phân hệ Chi tiết Xét duyệt Hồ sơ theo Quy trình 5 bước và Kiểm tra Bất thường")
    add_body(doc, "Màn hình thẩm định chi tiết hồ sơ (minh họa ca thực tế HS-2026-0011 của tác giả ẩn danh Hoàng Minh Đ) trình bày đồng bộ thông tin hồ sơ, nút xem/tải minh chứng PDF, khung đối sánh kết quả PhoBERT và TF-IDF + SVM kèm chức năng xác nhận/điều chỉnh nhãn AI, bảng chỉ số phát hiện bất thường (Điểm rủi ro 0.79, Isolation Forest 0.986, Autoencoder MSE 0.1194, Độ tương đồng 4.5%) và lịch sử xét duyệt minh bạch:")

    add_figure_custom(doc, "images/hinh4_hoso_detail_review.jpg", 4,
                      "Giao diện Chi tiết Xét duyệt Hồ sơ với Quy trình 5 bước và Kiểm tra Bất thường", width_cm=15.0)

    add_h2(doc, "4.3.4. Phân hệ Trung tâm AI & Đánh giá Hiệu năng So sánh Mô hình")
    add_body(doc, "Giao diện Phân tích & Kiểm định (/ai-center) cho phép quản trị viên và cán bộ kiểm định trực tiếp bộ dữ liệu chuẩn 240 mẫu (6 lĩnh vực x 40 mẫu), chạy riêng hoặc đối sánh song song Tinh chỉnh PhoBERT với TF-IDF + LinearSVC và quy trình phân loại thủ công, đồng thời theo dõi bảng so sánh hai mô hình Isolation Forest – Deep Autoencoder cùng thống kê Đồ thị liên kết học thuật NetworkX:")

    add_figure_custom(doc, "images/hinh4_ai_center.jpg", 4,
                      "Giao diện Trung tâm AI & Phân tích Đánh giá Hiệu năng Mô hình", width_cm=15.0)

    return
