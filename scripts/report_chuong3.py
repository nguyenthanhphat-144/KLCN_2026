# -*- coding: utf-8 -*-
"""
CHƯƠNG 3: THIẾT KẾ HỆ THỐNG
Bao gồm:
- 3.1 Thiết kế kiến trúc tổng thể hệ thống (3-Tier MVC)
  - Hình 3.1: Kiến trúc phân tầng (3-Tier Architecture) của hệ thống
- 3.2 Thiết kế cơ sở dữ liệu quan hệ (SQLite 3, chuẩn 3NF)
  - Hình 3.2: Sơ đồ quan hệ thực thể (ERD) cơ sở dữ liệu hệ thống
  - Bảng 3.1: Đặc tả cấu trúc bảng trung tâm hồ sơ khoa học công nghệ (HoSoKHCN)
  - Bảng 3.2: Đặc tả cấu trúc bảng lưu vết xét duyệt (LichSuXetDuyet) và thông báo thời gian thực (ThongBao)
- 3.3 Thiết kế kiến trúc phân hệ Trí tuệ Nhân tạo (AI Engine)
  - Hình 3.3: Pipeline xử lý và phân loại tự động hồ sơ bằng mô hình PhoBERT và SVM
  - Hình 3.4: Quy trình đa tầng phát hiện bất thường và tính điểm rủi ro tổng hợp
- 3.4 Thiết kế giao diện người dùng và tương tác thời gian thực
"""

import os
from docx.shared import Pt, Cm, RGBColor

def add_chuong_3(doc, helpers):
    add_chapter_title = helpers["add_chapter_title"]
    add_h1 = helpers["add_h1"]
    add_h2 = helpers["add_h2"]
    add_h3 = helpers["add_h3"]
    add_body = helpers["add_body"]
    add_bullet_1 = helpers["add_bullet_1"]
    add_bullet_2 = helpers["add_bullet_2"]
    add_figure_custom = helpers["add_figure_custom"]
    add_table_custom = helpers["add_table_custom"]

    # ==================== BẮT ĐẦU CHƯƠNG 3 ====================
    add_chapter_title(doc, "CHƯƠNG 3: THIẾT KẾ HỆ THỐNG")

    # 3.1 THIẾT KẾ KIẾN TRÚC TỔNG THỂ HỆ THỐNG
    add_h1(doc, "3.1. THIẾT KẾ KIẾN TRÚC TỔNG THỂ HỆ THỐNG")
    add_body(doc, "Nhằm đáp ứng các yêu cầu cao về tính sẵn sàng, khả năng mở rộng, khả năng bảo trì và tách biệt rõ ràng các mối quan tâm (Separation of Concerns), hệ thống được thiết kế theo mô hình Kiến trúc 3 tầng (3-Tier Architecture) kết hợp mẫu hình MVC (Model - View - Controller). Kiến trúc tổng thể được biểu diễn trong sơ đồ phân tầng sau:")

    add_figure_custom(doc, "images/hinh3_kientruc_he_thong.png", 3,
                      "Kiến trúc phân tầng (3-Tier Architecture) của hệ thống quản lý hồ sơ KH&CN", width_cm=14.5)

    add_body(doc, "Các tầng kiến trúc trong hệ thống đảm nhiệm các vai trò cụ thể như sau:")
    add_bullet_1(doc, "Tầng Trình diễn (Presentation Layer / View): Xây dựng trên nền tảng HTML5, CSS3 (static/css/workspace.css), JavaScript (static/js/workspace.js) cùng bộ thư viện ngoại tuyến Bootstrap 5, Bootstrap Icons và Chart.js (static/vendor/). Tầng này cung cấp giao diện không gian làm việc học thuật (HUIT Research Workspace) gồm: Bảng điều khiển KPI & Hàng đợi ưu tiên, Biểu mẫu khai báo hồ sơ động tích hợp Live AI Preview, Màn hình thẩm định chi tiết kèm trình xem PDF trực tuyến, Trung tâm thông báo thời gian thực và Trung tâm kiểm định mô hình AI.", bold_prefix="Tầng 1: ")
    add_bullet_1(doc, "Tầng Nghiệp vụ và Động cơ Trí tuệ Nhân tạo (Application & AI Engine Layer / Controller): Phát triển bằng Python 3.12 và vi khung Flask. Tầng này điều phối xác thực RBAC 3 vai trò, quy trình xét duyệt 5 bước, phát sự kiện thông báo tự động, kết xuất báo cáo Excel/PDF (reporting_service.py), đồng thời vận hành động cơ AI chuyên sâu (ai_engine.py): tiền xử lý tiếng Việt ViTokenizer, mô hình chính đa nhiệm VinAI PhoBERT trên PyTorch, mô hình đối chứng TF-IDF + LinearSVC, cùng pipeline phát hiện bất thường kết hợp NetworkX, Isolation Forest và Deep Autoencoder.", bold_prefix="Tầng 2: ")
    add_bullet_1(doc, "Tầng Dữ liệu và Lưu trữ (Data Persistence Layer / Model): Sử dụng hệ quản trị CSDL quan hệ SQLite 3 (khcn_system.db, hỗ trợ chuyển đổi trực tiếp sang Microsoft SQL Server qua db_config.py) với 10 bảng chuẩn hóa đạt Dạng chuẩn 3 (3NF), kết hợp lưu trữ trọng số mô hình (models/phobert_khcn/phobert_classifier.pt, models/tfidf_svm/svm_pipeline.joblib) và kho tệp minh chứng số bảo mật (uploads/).", bold_prefix="Tầng 3: ")

    # 3.2 THIẾT KẾ CƠ SỞ DỮ LIỆU QUAN HỆ
    add_h1(doc, "3.2. THIẾT KẾ CƠ SỞ DỮ LIỆU QUAN HỆ (SQLite 3)")
    add_body(doc, "Cơ sở dữ liệu khcn_system.db được thiết kế gồm 10 bảng quan hệ chuẩn hóa 3NF với ràng buộc khóa ngoại nghiêm ngặt (PRAGMA foreign_keys = ON), bao gồm: NguoiDung, LinhVuc, LoaiCongTrinh, TapChiHopLe, DanhMucTacGia, HoSoKHCN, LichSuXetDuyet, PhanHoiAI, ThucNghiemMoHinhAI và ThongBao. Sơ đồ quan hệ thực thể (ERD) tổng thể được trình bày trong hình sau:")

    add_figure_custom(doc, "images/hinh_erd.png", 3,
                      "Sơ đồ quan hệ thực thể (ERD) cơ sở dữ liệu hệ thống", width_cm=14.5)

    add_body(doc, "Dưới đây là bảng đặc tả chi tiết cấu trúc trường dữ liệu của bảng trung tâm HoSoKHCN và nhóm bảng lưu vết xét duyệt – thông báo thời gian thực (LichSuXetDuyet, ThongBao):")

    t31_headers = ["Tên trường (Column)", "Kiểu dữ liệu", "Ràng buộc", "Mô tả ý nghĩa nghiệp vụ"]
    t31_data = [
        ["maHoSo", "TEXT", "PRIMARY KEY", "Mã định danh duy nhất của hồ sơ (VD: HS-2026-0011)"],
        ["tieuDe", "TEXT", "NOT NULL", "Tiêu đề bài báo / Tên đề tài NCKH / Tên sáng chế"],
        ["tomTat, tuKhoa", "TEXT", "NOT NULL", "Tóm tắt học thuật và từ khóa chuyên ngành phục vụ suy luận AI"],
        ["thongTinTacGia", "TEXT", "NOT NULL", "Danh sách tác giả / nhóm tác giả (chuẩn hóa ẩn danh học thuật)"],
        ["donViChuTri", "TEXT", "NOT NULL", "Khoa / Viện / Trung tâm chủ trì thực hiện công trình"],
        ["namCongBo, kyBaoCao", "INTEGER / TEXT", "DEFAULT 2026", "Năm công bố và đợt báo cáo thống kê quy đổi giờ NCKH"],
        ["maNguoiNop", "INTEGER", "FK -> NguoiDung", "Liên kết tài khoản giảng viên / tác giả nộp hồ sơ"],
        ["maLinhVuc, maLoai", "INTEGER", "FK -> LinhVuc, LoaiCongTrinh", "Lĩnh vực nghiên cứu và loại công trình đăng ký / được duyệt"],
        ["maTapChi", "INTEGER", "FK -> TapChiHopLe (NULL)", "Liên kết tạp chí xuất bản (kiểm tra ISSN và cờ uyTin)"],
        ["maLinhVucAI, doTinCayAI", "INTEGER / REAL", "FK -> LinhVuc", "Lĩnh vực do PhoBERT dự đoán và độ tin cậy xác suất (%)"],
        ["nhomCongTrinhAI", "TEXT", "DEFAULT ''", "Nhóm loại công trình do đầu phân loại thứ hai của PhoBERT dự đoán"],
        ["maLinhVucSVM, doTinCaySVM", "INTEGER / REAL", "FK -> LinhVuc", "Nhãn lĩnh vực và độ tin cậy của mô hình đối chứng TF-IDF + SVM"],
        ["trangThai", "TEXT", "CHECK (5 trạng thái)", "'Chờ xét duyệt', 'Đang xét duyệt', 'Yêu cầu bổ sung', 'Đã duyệt', 'Từ chối'"],
        ["diemBatThuong, coCanhBao", "REAL / INTEGER", "DEFAULT 0.0 / 0", "Điểm rủi ro tổng hợp R_i thuộc [0, 0.99] và cờ bật cảnh báo"],
        ["chiTietCanhBao", "TEXT (JSON)", "DEFAULT '[]'", "Mảng JSON lưu chi tiết các cảnh báo (IF, AE_MSE, MaxSim, NetworkX)"],
        ["fileDinhKem, isDeleted", "TEXT / INTEGER", "DEFAULT 0", "Tên tệp minh chứng PDF lưu trữ và cờ xóa mềm bảo toàn lịch sử"]
    ]
    add_table_custom(doc, 3, "Đặc tả cấu trúc bảng trung tâm hồ sơ khoa học công nghệ (HoSoKHCN)",
                     t31_headers, t31_data, col_widths=[3.9, 2.5, 3.7, 5.9])

    t32_headers = ["Bảng.Trường dữ liệu", "Kiểu dữ liệu", "Ràng buộc", "Mô tả ý nghĩa nghiệp vụ"]
    t32_data = [
        ["LichSuXetDuyet.maLichSu", "INTEGER", "PRIMARY KEY AUTOINCREMENT", "Định danh bản ghi nhật ký kiểm toán xét duyệt bất biến"],
        ["LichSuXetDuyet.maHoSo", "TEXT", "FK -> HoSoKHCN(maHoSo)", "Mã hồ sơ KH&CN được tác động chuyển bước quy trình"],
        ["LichSuXetDuyet.maCanBo", "INTEGER", "FK -> NguoiDung(maNguoiDung)", "Cán bộ xét duyệt hoặc tác giả nộp bổ sung thực hiện thao tác"],
        ["LichSuXetDuyet.trangThaiMoi", "TEXT", "NOT NULL", "Trạng thái mới sau khi chuyển bước (lưu kèm trangThaiCu)"],
        ["LichSuXetDuyet.yKienDanhGia", "TEXT", "NOT NULL", "Nội dung nhận xét chuyên môn hoặc yêu cầu chỉnh sửa chi tiết"],
        ["ThongBao.maThongBao", "INTEGER", "PRIMARY KEY AUTOINCREMENT", "Định danh thông báo nội bộ theo thời gian thực"],
        ["ThongBao.maNguoiNhan", "INTEGER", "FK -> NguoiDung(maNguoiDung)", "Người nhận thông báo (Tác giả hoặc Cán bộ QLKH / Admin)"],
        ["ThongBao.maHoSo, loaiThongBao", "TEXT", "NOT NULL", "Mã hồ sơ liên kết và phân loại sự kiện (hoso_new, hoso_status, system)"],
        ["ThongBao.noiDung, daDoc", "TEXT / INTEGER", "CHECK (daDoc IN (0, 1))", "Nội dung thông báo hiển thị và trạng thái đã đọc / chưa đọc"]
    ]
    add_table_custom(doc, 3, "Đặc tả cấu trúc bảng lưu vết xét duyệt (LichSuXetDuyet) và thông báo thời gian thực (ThongBao)",
                     t32_headers, t32_data, col_widths=[4.2, 2.4, 3.8, 5.6])

    # 3.3 THIẾT KẾ PHÂN HỆ AI
    add_h1(doc, "3.3. THIẾT KẾ KIẾN TRÚC PHÂN HỆ TRÍ TUỆ NHÂN TẠO (AI ENGINE)")
    add_body(doc, "Phân hệ Trí tuệ Nhân tạo (KHCNAIEngine trong ai_engine.py) bao gồm hai module phối hợp chặt chẽ: (1) Module Phân loại tự động đa nhiệm và (2) Module Phát hiện bất thường đa tầng.")

    add_h2(doc, "3.3.1. Thiết kế Pipeline xử lý và phân loại văn bản tự động")
    add_body(doc, "Pipeline phân loại văn bản được thiết kế với chuỗi bước chuẩn hóa khép kín: Dữ liệu hồ sơ từ bộ 13 trường chuẩn hóa -> Hợp nhất 5 trường văn bản ngữ nghĩa (Tiêu đề, Tóm tắt, Từ khóa, Tác giả, Đơn vị chủ trì) không rò rỉ cột nhãn -> Làm sạch ký tự nhiễu và tách từ ghép tiếng Việt bằng ViTokenizer -> Trích xuất biểu diễn ngữ cảnh -> Đưa vào mạng đa nhiệm PhoBERT và mô hình đối chứng TF-IDF + LinearSVC -> Xuất nhãn dự đoán 6 lĩnh vực & 3 nhóm loại công trình kèm độ tin cậy:")

    add_figure_custom(doc, "images/hinh2_kientruc_ai_pipeline.png", 3,
                      "Pipeline xử lý và phân loại tự động hồ sơ bằng mô hình PhoBERT và SVM", width_cm=14.5)

    add_body(doc, "Cả hai mô hình đều dùng chung duy nhất một hàm ghép nối văn bản đầu vào (combine_fair_input_text) để bảo đảm sự công bằng tuyệt đối trong đánh giá so sánh hiệu năng thực nghiệm.")

    add_h2(doc, "3.3.2. Thiết kế Kiến trúc phát hiện bất thường đa tầng")
    add_body(doc, "Kiến trúc phát hiện bất thường hoạt động theo cơ chế kiểm tra đa tầng liên hoàn, kết hợp giữa đồ thị tri thức học thuật, các luật kiểm tra chuyên gia và hai mô hình học máy không giám sát:")

    add_figure_custom(doc, "images/hinh2_phat_hien_bat_thuong.png", 3,
                      "Quy trình đa tầng phát hiện bất thường và tính điểm rủi ro tổng hợp", width_cm=14.5)

    add_body(doc, "Quy trình bao gồm 4 tầng rà soát phối hợp:")
    add_bullet_1(doc, "Tầng 1 – Kiểm tra quy chuẩn tạp chí, lĩnh vực & minh chứng: Đối chiếu tạp chí đăng ký với danh mục TapChiHopLe (cờ uyTin = 0 cảnh báo tạp chí không uy tín / ngừng chỉ mục), kiểm tra độ lệch giữa lĩnh vực kê khai và lĩnh vực PhoBERT dự đoán, đồng thời kiểm tra tình trạng đính kèm tệp minh chứng.", bold_prefix="Tầng 1: ")
    add_bullet_1(doc, "Tầng 2 – Phát hiện trùng lặp văn bản học thuật: Trích xuất vector TF-IDF và tính độ tương đồng góc Cosine giữa hồ sơ hiện tại với toàn bộ các hồ sơ trong CSDL để phát hiện sao chép hoặc nộp trùng công trình.", bold_prefix="Tầng 2: ")
    add_bullet_1(doc, "Tầng 3 – Khai phá đồ thị tri thức (NetworkX): Xây dựng đồ thị đa thực thể (Tác giả – Hồ sơ – Lĩnh vực – Tạp chí), đo độ trung tâm bậc liên kết (Degree Centrality) và phát hiện trường hợp tác giả chuyển đột ngột sang lĩnh vực mới chưa từng có công trình hoặc đồng tác giả liên quan.", bold_prefix="Tầng 3: ")
    add_bullet_1(doc, "Tầng 4 – Mô hình học máy phát hiện dị biệt (Isolation Forest & Deep Autoencoder): Tính điểm bất thường s_IF từ thuật toán Isolation Forest (100 cây) và sai số tái tạo đặc trưng MSE_AE từ mô hình Deep Autoencoder (PyTorch 6 -> 16 -> 4 -> 16 -> 6), sau đó hợp nhất tuyến tính thành Điểm rủi ro tổng hợp R_i để sắp xếp Hàng đợi xét duyệt ưu tiên.", bold_prefix="Tầng 4: ")

    # 3.4 THIẾT KẾ GIAO DIỆN NGƯỜI DÙNG VÀ TƯƠNG TÁC THỜI GIAN THỰC
    add_h1(doc, "3.4. THIẾT KẾ GIAO DIỆN NGƯỜI DÙNG VÀ TƯƠNG TÁC THỜI GIAN THỰC")
    add_body(doc, "Giao diện hệ thống được thiết kế theo phong cách Không gian làm việc Học thuật Chuyên nghiệp (Institutional Academic Workspace) tối ưu hóa trải nghiệm thực tế cho giảng viên và cán bộ quản lý khoa học:")
    add_bullet_1(doc, "Bố cục thanh điều hướng dọc cố định (Sidebar Workspace Navigation) kết hợp màn hình xác thực chia đôi (Split-Screen Auth): Phân tách rõ nhóm chức năng Nghiệp vụ (Tổng quan, Hồ sơ KH&CN kèm huy hiệu đếm số hồ sơ chờ duyệt, Khai báo mới, Phân tích & Kiểm định) và Quản trị (Danh mục, Người dùng), tích hợp chuông thông báo thời gian thực trên thanh tiêu đề.", bold_prefix="Không gian làm việc trực quan: ")
    add_bullet_1(doc, "Cơ chế Live AI Preview với kỹ thuật Trì hoãn sự kiện (Debounce 350ms): Khi người dùng dừng gõ tiêu đề/tóm tắt sau 350ms, trình khách JavaScript tự động gọi bất đồng bộ Fetch API tới /api/ai/classify-preview để hiển thị thẻ gợi ý PhoBERT kèm nút áp dụng nhanh một chạm.", bold_prefix="Debounce 350ms: ")
    add_bullet_1(doc, "Trình xem minh chứng PDF trực tuyến & Vận hành ngoại tuyến 100%: Cán bộ thẩm định mở xem trực tiếp tệp PDF minh chứng ngay từ màn hình chi tiết hồ sơ; toàn bộ thư viện Bootstrap 5, Bootstrap Icons và Chart.js được đóng gói cục bộ trong static/vendor/ giúp hệ thống hiển thị sắc nét ngay cả trong mạng nội bộ không có Internet.", bold_prefix="Xem trước PDF & Offline-ready: ")

    return
