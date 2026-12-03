# -*- coding: utf-8 -*-
"""
CHƯƠNG 2: PHÂN TÍCH HỆ THỐNG
Bao gồm:
- 2.1 Xác định các tác nhân và mô hình phân quyền (RBAC)
  - Bảng 2.1: Danh sách các tác nhân người dùng tham gia tương tác trong hệ thống
  - Bảng 2.2: Ma trận phân quyền chi tiết (RBAC) trên các phân hệ chức năng
- 2.2 Đặc tả yêu cầu chức năng hệ thống (Đầy đủ 6 phân hệ)
- 2.3 Đặc tả yêu cầu phi chức năng
- 2.4 Biểu đồ Use Case và đặc tả Use Case chính
  - Hình 2.1: Biểu đồ Use Case tổng thể hệ thống quản lý hồ sơ KH&CN
  - Đặc tả Use Case UC01, UC02, UC03
- 2.5 Quy trình nghiệp vụ xét duyệt hồ sơ 5 bước và phân tích lớp BCE
  - Hình 2.2: Quy trình nghiệp vụ 5 bước xét duyệt tính hợp lệ của hồ sơ KH&CN
  - Hình 2.3: Sơ đồ phân tích lớp Boundary - Control - Entity (BCE)
"""

import os
from docx.shared import Pt, Cm, RGBColor

def add_chuong_2(doc, helpers):
    add_chapter_title = helpers["add_chapter_title"]
    add_h1 = helpers["add_h1"]
    add_h2 = helpers["add_h2"]
    add_h3 = helpers["add_h3"]
    add_body = helpers["add_body"]
    add_bullet_1 = helpers["add_bullet_1"]
    add_bullet_2 = helpers["add_bullet_2"]
    add_figure_custom = helpers["add_figure_custom"]
    add_table_custom = helpers["add_table_custom"]

    # ==================== BẮT ĐẦU CHƯƠNG 2 ====================
    add_chapter_title(doc, "CHƯƠNG 2: PHÂN TÍCH HỆ THỐNG")

    # 2.1 XÁC ĐỊNH TÁC NHÂN VÀ MÔ HÌNH PHÂN QUỀN RBAC
    add_h1(doc, "2.1. XÁC ĐỊNH CÁC TÁC NHÂN VÀ MÔ HÌNH PHÂN QUYỀN (RBAC)")
    add_body(doc, "Dựa trên kết quả khảo sát thực tế cơ cấu tổ chức, đề cương chi tiết CNTT-KLCN001 và quy trình phân định trách nhiệm trong công tác quản lý nghiên cứu khoa học tại Trường Đại học Công Thương TP. Hồ Chí Minh, hệ thống chuẩn hóa 03 vai trò người dùng (Actors) cốt lõi trực tiếp tương tác trên cơ sở dữ liệu (vaiTro thuộc {'TacGia', 'CanBo', 'Admin'}):")

    t21_headers = ["Tác nhân (Vai trò hệ thống)", "Mô tả vai trò trong trường đại học", "Mục đích sử dụng chính"]
    t21_data = [
        ["Giảng viên / Tác giả nghiên cứu (TacGia)", "Cán bộ giảng dạy, nghiên cứu viên, sinh viên NCKH thuộc các Khoa, Viện, Trung tâm trực thuộc trường", "Tự đăng ký tài khoản (/register), khai báo hồ sơ KH&CN kèm Live AI Preview, xem/tải minh chứng PDF hợp lệ, nhận thông báo tiến độ thời gian thực và bổ sung hồ sơ khi được yêu cầu"],
        ["Cán bộ xét duyệt & Hội đồng QLKH (CanBo)", "Chuyên viên Phòng Quản lý Khoa học & HTQT, thành viên Hội đồng thẩm định và Lãnh đạo đơn vị chuyên môn", "Rà soát hồ sơ theo Hàng đợi xét duyệt ưu tiên, kiểm tra minh chứng PDF trực tuyến, xem phân tích rủi ro AI đa tầng, xác nhận/điều chỉnh nhãn AI, chuyển bước quy trình 5 bước và xuất báo cáo Excel/PDF"],
        ["Quản trị viên hệ thống (Admin)", "Chuyên viên quản trị hệ thống phần mềm và dữ liệu KH&CN cấp Trường", "Toàn quyền quản lý tài khoản người dùng (/quan-tri/nguoi-dung), khóa/mở khóa và cấp quyền RBAC, quản trị CRUD 04 danh mục chuẩn hóa, vận hành Trung tâm AI kiểm định mô hình và sao lưu/đồng bộ dữ liệu"]
    ]
    add_table_custom(doc, 2, "Danh sách các tác nhân người dùng tham gia tương tác trong hệ thống",
                     t21_headers, t21_data, col_widths=[4.2, 5.3, 6.5])

    add_body(doc, "Nhằm bảo đảm an toàn thông tin, bảo mật dữ liệu cá nhân và ngăn chặn truy cập trái phép vượt thẩm quyền (bao gồm cả việc truy cập trực tiếp đường dẫn tệp đính kèm), hệ thống áp dụng nghiêm ngặt mô hình Kiểm soát truy cập dựa trên vai trò (Role-Based Access Control - RBAC) qua các bộ lọc trạng thái phiên làm việc (@login_required, @role_required). Ma trận phân quyền chi tiết được quy định như sau:")

    t22_headers = ["Phân hệ / Chức năng nghiệp vụ", "Tác giả (TacGia)", "Cán bộ duyệt (CanBo)", "Quản trị viên (Admin)"]
    t22_data = [
        ["Đăng ký (/register), Hồ sơ cá nhân (/tai-khoan) & Đổi mật khẩu", "Toàn quyền cá nhân", "Toàn quyền cá nhân", "Toàn quyền & Quản trị User"],
        ["Xem Dashboard KPI & Thông báo thời gian thực (/thong-bao)", "Xem số liệu & TB cá nhân", "Xem toàn trường & TB duyệt", "Xem toàn quyền hệ thống"],
        ["Khai báo hồ sơ KH&CN mới tích hợp Live AI Preview", "Toàn quyền thực hiện", "Toàn quyền thực hiện", "Toàn quyền thực hiện"],
        ["Chỉnh sửa hồ sơ & Xem/Tải tệp minh chứng PDF an toàn", "Hồ sơ cá nhân (Chờ duyệt / Yêu cầu bổ sung)", "Xem mọi minh chứng & Cập nhật", "Toàn quyền sửa / Xóa mềm"],
        ["Thực hiện Quy trình xét duyệt 5 bước & Ghi lịch sử", "Chỉ theo dõi tiến độ", "Toàn quyền thẩm định", "Toàn quyền thẩm định"],
        ["Xác nhận / Hiệu chỉnh nhãn AI (Feedback Loop) & Xem rủi ro", "Xem gợi ý phân loại", "Toàn quyền xác nhận & Cảnh báo", "Toàn quyền & Chạy lại AI"],
        ["Quản lý 04 Danh mục chuẩn hóa (Thêm / Sửa / Ẩn-Hiện)", "Tra cứu khi kê khai", "Thêm mới & Cập nhật danh mục", "Toàn quyền CRUD danh mục"],
        ["Lọc đa tiêu chí, Xuất báo cáo Excel/PDF & Trung tâm AI", "Lọc & Tra cứu hồ sơ", "Xuất báo cáo & Kiểm định AI", "Toàn quyền quản trị & AI"]
    ]
    add_table_custom(doc, 2, "Ma trận phân quyền chi tiết (RBAC) trên các phân hệ chức năng",
                     t22_headers, t22_data, col_widths=[5.2, 3.6, 3.6, 3.6])

    # 2.2 ĐẶC TẢ YÊU CẦU CHỨC NĂNG
    add_h1(doc, "2.2. ĐẶC TẢ YÊU CẦU CHỨC NĂNG HỆ THỐNG")
    add_body(doc, "Bên cạnh nền tảng quản lý tài khoản an toàn (tự đăng ký tài khoản tác giả với chính sách mật khẩu mạnh, cập nhật thông tin cá nhân, quản trị người dùng và hệ thống thông báo nội bộ theo thời gian thực), hệ thống hiện thực hóa đầy đủ 06 phân hệ chức năng cốt lõi theo đúng đề cương CNTT-KLCN001:")

    add_h2(doc, "2.2.1. Phân hệ 1: Quản lý hồ sơ KH&CN đa loại hình tích hợp Live AI Preview")
    add_bullet_1(doc, "Hỗ trợ khai báo toàn diện cả 03 nhóm loại công trình nghiên cứu: (1) Bài báo khoa học (tạp chí quốc tế Scopus/WoS, tạp chí trong nước HĐGSNN, kỷ yếu hội thảo); (2) Đề tài NCKH (cấp Trường/Sinh viên, cấp Bộ, cấp Tỉnh/Thành phố, cấp Nhà nước); (3) Sáng chế và Giải pháp hữu ích.", bold_prefix="Hỗ trợ đa loại hình: ")
    add_bullet_1(doc, "Biểu mẫu nhập liệu động (hoso_form.html), tự động hiển thị các trường thông tin đặc thù theo nhóm công trình (như mã DOI, tập/số, trang bài báo, chỉ mục tạp chí đối với bài báo; mã đề tài, cấp quản lý, chủ nhiệm, kinh phí và sản phẩm dự kiến đối với đề tài/sáng chế).", bold_prefix="Biểu mẫu linh hoạt: ")
    add_bullet_1(doc, "Tích hợp tính năng Gợi ý trực tuyến thời gian thực (Live AI Preview): khi giảng viên nhập tiêu đề, tóm tắt và từ khóa, hệ thống kích hoạt API nền (/api/ai/classify-preview) phản hồi tức thì đề xuất Lĩnh vực nghiên cứu và Nhóm loại công trình kèm độ tin cậy phần trăm (%) chỉ sau khoảng trễ chống dội 350ms.", bold_prefix="Live AI Preview: ")
    add_bullet_1(doc, "Hỗ trợ đính kèm tệp minh chứng điện tử (PDF, Word, ảnh scan tối đa 16MB), đồng thời cung cấp tính năng Xem trước trực tuyến ('Mở PDF' inline) và tải xuống có kiểm soát phân quyền RBAC chặt chẽ qua endpoint /hoso/<ma_ho_so>/tep-dinh-kem.", bold_prefix="Minh chứng điện tử an toàn: ")

    add_h2(doc, "2.2.2. Phân hệ 2: Quản lý 04 danh mục dữ liệu chuẩn hóa")
    add_bullet_1(doc, "Danh mục Lĩnh vực nghiên cứu (LinhVuc): Quản lý 06 nhóm lĩnh vực trọng điểm (mã code LV-CNTT đến LV-XHNV, tên lĩnh vực, mô tả chuyên môn, từ khóa đặc trưng và trạng thái hoạt động).", bold_prefix="Danh mục 1: ")
    add_bullet_1(doc, "Danh mục Loại công trình (LoaiCongTrinh): Quản lý mã loại, tên loại công trình chi tiết thuộc 03 nhóm chính và định mức giờ chuẩn nghiên cứu khoa học quy đổi.", bold_prefix="Danh mục 2: ")
    add_bullet_1(doc, "Danh mục Tạp chí / Hội thảo hợp lệ (TapChiHopLe): Quản lý tên tạp chí, chỉ số chuẩn quốc tế ISSN, mức xếp hạng (WoS/Scopus Q1–Q4, HĐGSNN) và cờ đánh dấu mức độ uy tín (uyTin = 1 hợp lệ / uyTin = 0 cảnh báo ngừng chỉ mục hoặc săn mồi).", bold_prefix="Danh mục 3: ")
    add_bullet_1(doc, "Danh mục Tác giả (DanhMucTacGia): Quản lý định danh nhà khoa học ẩn danh chuẩn mực (Mã tác giả, Học hàm/Học vị, Họ tên chuẩn hóa, Email, Đơn vị công tác, Lĩnh vực chính và mã ORCID).", bold_prefix="Danh mục 4: ")
    add_bullet_1(doc, "Toàn bộ 04 danh mục hỗ trợ đầy đủ thao tác Thêm mới, Chỉnh sửa và Bật/Tắt trạng thái hiển thị (trangThai = 1/0) giúp mở rộng linh hoạt theo thời gian mà không phá vỡ toàn vẹn khóa ngoại lịch sử.", bold_prefix="Quy chuẩn quản trị: ")

    add_h2(doc, "2.2.3. Phân hệ 3: Quy trình 5 bước xét duyệt tính hợp lệ, Lưu vết và Thông báo")
    add_body(doc, "Quy trình thẩm định tính hợp lệ của hồ sơ được thiết kế khép kín theo 5 bước nghiệp vụ gắn với 5 trạng thái chuẩn hóa trong CSDL ('Chờ xét duyệt', 'Đang xét duyệt', 'Yêu cầu bổ sung', 'Đã duyệt', 'Từ chối'):")
    add_bullet_1(doc, "Bước 1 – Nộp & Phân tích tự động (Trạng thái khởi tạo: 'Chờ xét duyệt'): Tác giả gửi hồ sơ; hệ thống chạy tự động pipeline phân loại PhoBERT/SVM, chấm điểm rủi ro R_i, xếp vào Hàng đợi ưu tiên và phát thông báo thời gian thực tới tất cả Cán bộ xét duyệt.", bold_prefix="Bước 1: ")
    add_bullet_1(doc, "Bước 2 – Tiếp nhận & Rà soát sơ bộ (Trạng thái: 'Đang xét duyệt'): Cán bộ Phòng QLKH tiếp nhận hồ sơ từ hàng đợi ưu tiên, kiểm tra tệp minh chứng PDF trực tuyến và đối chiếu các cảnh báo AI.", bold_prefix="Bước 2: ")
    add_bullet_1(doc, "Bước 3 – Phản hồi chỉnh sửa, bổ sung (Trạng thái nhánh: 'Yêu cầu bổ sung'): Khi hồ sơ thiếu minh chứng hoặc khai sai thông tin, cán bộ chuyển trạng thái 'Yêu cầu bổ sung' kèm ý kiến cụ thể; tác giả nhận thông báo tức thời để chỉnh sửa và nộp lại ngay trên mã hồ sơ gốc.", bold_prefix="Bước 3: ")
    add_bullet_1(doc, "Bước 4 – Thẩm định chuyên môn & Hiệu chỉnh nhãn AI: Cán bộ/Hội đồng xác nhận nhãn gợi ý của PhoBERT hoặc điều chỉnh lại lĩnh vực/loại công trình thực tế (lưu vào PhanHoiAI).", bold_prefix="Bước 4: ")
    add_bullet_1(doc, "Bước 5 – Phê duyệt quyết định cuối cùng & Lưu vết (Trạng thái kết thúc: 'Đã duyệt' hoặc 'Từ chối'): Ghi nhận kết quả chính thức để tính giờ chuẩn NCKH, ghi bản ghi bất biến vào LichSuXetDuyet và gửi thông báo kết quả về hộp thư thông báo (/thong-bao) của tác giả.", bold_prefix="Bước 5: ")

    add_h2(doc, "2.2.4. Phân hệ 4: Tra cứu, lọc đa tiêu chí và kết xuất báo cáo thống kê")
    add_bullet_1(doc, "Bộ lọc tìm kiếm mạnh mẽ: cho phép tra cứu kết hợp đồng thời theo Từ khóa (trong tên hoặc tóm tắt), Tác giả, Đơn vị công tác, Lĩnh vực chuyên ngành, Nhóm loại công trình, Năm công bố, Trạng thái thẩm định, và Mức độ cảnh báo rủi ro AI.", bold_prefix="Lọc đa tiêu chí: ")
    add_bullet_1(doc, "Kết xuất dữ liệu linh hoạt: hỗ trợ xuất danh sách hồ sơ lọc được ra định dạng bảng tính Microsoft Excel (.xlsx) chuẩn cấu trúc báo cáo của Bộ GD&ĐT và định dạng tài liệu PDF có định dạng chữ ký số thẩm định.", bold_prefix="Kết xuất báo cáo: ")

    add_h2(doc, "2.2.5. Phân hệ 5: Tích hợp mô hình AI phân loại tự động và Vòng lặp phản hồi")
    add_bullet_1(doc, "Phân loại tự động Lĩnh vực chuyên môn và Nhóm loại công trình bằng mô hình học sâu VinAI PhoBERT đạt F1-score 89.92% kèm mô hình đối chứng TF-IDF + LinearSVC (F1-score 82.26%).", bold_prefix="Động cơ AI phân loại: ")
    add_bullet_1(doc, "Giao diện Trung tâm AI cho phép chuyên viên chạy thử nghiệm so sánh trực tiếp hai thuật toán trên cùng một tập dữ liệu hoặc từng hồ sơ đơn lẻ, hiển thị trực quan biểu đồ độ tin cậy và ma trận nhầm lẫn.", bold_prefix="Trung tâm AI so sánh: ")
    add_bullet_1(doc, "Cơ chế Vòng lặp phản hồi tích cực (Feedback Loop): khi chuyên viên thẩm định điều chỉnh nhãn phân loại do AI gợi ý, hệ thống tự động ghi nhận mẫu dữ liệu hiệu chỉnh vào kho dữ liệu Active Learning để tái huấn luyện tinh chỉnh mô hình định kỳ.", bold_prefix="Feedback Loop: ")

    add_h2(doc, "2.2.6. Phân hệ 6: Phát hiện bất thường đa tầng và Hàng đợi xét duyệt ưu tiên")
    add_bullet_1(doc, "Tự động kích hoạt chuỗi kiểm tra đa tầng ngay khi hồ sơ được nộp: kiểm tra trùng lặp nội dung (Cosine Similarity), kiểm tra tạp chí săn mồi qua CSDL ISSN, phân tích mạng lưới đồng tác giả (NetworkX), và phát hiện dị biệt tham số qua thuật toán Isolation Forest và mô hình PyTorch Deep Autoencoder.", bold_prefix="Kiểm tra đa tầng: ")
    add_bullet_1(doc, "Tính toán Điểm rủi ro tổng hợp (Composite Risk Score từ 0.00 đến 0.99) và xếp hạng hồ sơ trong Hàng đợi xét duyệt ưu tiên (Priority Review Queue), giúp chuyên viên nhận diện ngay các hồ sơ rủi ro cao để ưu tiên thẩm định trước.", bold_prefix="Hàng đợi ưu tiên: ")

    # 2.3 ĐẶC TẢ YÊU CẦU PHI CHỨC NĂNG
    add_h1(doc, "2.3. ĐẶC TẢ YÊU CẦU PHI CHỨC NĂNG")
    add_bullet_1(doc, "Thời gian tải trang ban đầu dưới 1.5 giây; thời gian phản hồi của các thao tác lọc, tìm kiếm và duyệt hồ sơ dưới 150ms; thời gian suy luận (Inference Time) của mô hình PhoBERT dưới 120ms/hồ sơ trên phần cứng tiêu chuẩn.", bold_prefix="Yêu cầu hiệu năng (Performance): ")
    add_bullet_1(doc, "Giao diện hoàn toàn bằng tiếng Việt, thiết kế thích ứng (Responsive) chuẩn Bootstrap 5, tối ưu hóa công thái học trải nghiệm người dùng, tương thích hoàn hảo trên các trình duyệt hiện đại (Chrome, Edge, Firefox, Safari).", bold_prefix="Tính khả dụng (Usability): ")
    add_bullet_1(doc, "Độ sẵn sàng hệ thống đạt tối thiểu 99.5%, cơ chế sao lưu cơ sở dữ liệu định kỳ tự động, tính toàn vẹn khóa ngoại được thực thi nghiêm ngặt trong SQLite 3 (PRAGMA foreign_keys = ON).", bold_prefix="Độ tin cậy (Reliability): ")
    add_bullet_1(doc, "Mã hóa mật khẩu bằng thuật toán băm an toàn Werkzeug Scrypt/PBKDF2 kết hợp chính sách mật khẩu mạnh (tối thiểu 8 ký tự gồm chữ hoa, chữ thường, chữ số và ký tự đặc biệt); kiểm soát RBAC đối với mọi tệp minh chứng đính kèm; lọc sạch dữ liệu đầu vào chống SQL Injection (Parameterized Queries) và XSS.", bold_prefix="Bảo mật và An toàn (Security): ")
    add_bullet_1(doc, "Kiến trúc mô-đun hóa cao, đóng gói ngoại tuyến toàn bộ tài nguyên giao diện (Offline-ready Vendor Assets) và hỗ trợ chuyển đổi linh hoạt tầng CSDL giữa SQLite 3 và Microsoft SQL Server thông qua cấu hình db_config.py.", bold_prefix="Khả năng mở rộng (Scalability): ")

    # 2.4 BIỂU ĐỒ USE CASE VÀ ĐẶC TẢ
    add_h1(doc, "2.4. BIỂU ĐỒ USE CASE VÀ ĐẶC TẢ USE CASE CHÍNH")
    add_body(doc, "Dưới đây là Biểu đồ Use Case tổng thể mô tả mối quan hệ tương tác giữa 03 vai trò người dùng hệ thống với các nhóm chức năng nghiệp vụ và phân hệ Trí tuệ Nhân tạo:")

    add_figure_custom(doc, "images/hinh_usecase.png", 2,
                      "Biểu đồ Use Case tổng thể hệ thống quản lý hồ sơ KH&CN", width_cm=14.5)

    add_h2(doc, "2.4.1. Đặc tả Use Case UC01: Khai báo hồ sơ KH&CN trực tuyến")
    add_bullet_1(doc, "Giảng viên / Tác giả nghiên cứu (TacGia – đã xác thực phiên đăng nhập).", bold_prefix="Tác nhân: ")
    add_bullet_1(doc, "Tác giả mở màn hình 'Khai báo mới' (/hoso/them-moi) -> Chọn loại công trình -> Nhập tiêu đề, tóm tắt, từ khóa, nhóm tác giả, đơn vị chủ trì -> Tiến trình Live AI Preview tự động gọi PhoBERT hiển thị gợi ý Lĩnh vực nghiên cứu và Nhóm loại công trình kèm độ tin cậy (%) -> Tác giả áp dụng gợi ý hoặc chọn thủ công -> Đính kèm tệp minh chứng PDF -> Nhấn 'Lưu & Gửi xét duyệt'.", bold_prefix="Luồng sự kiện chính: ")
    add_bullet_1(doc, "Nếu tệp đính kèm vượt quá 16MB hoặc sai định dạng cho phép, hệ thống cảnh báo tức thời và giữ nguyên dữ liệu biểu mẫu để người dùng chọn lại tệp hợp lệ.", bold_prefix="Luồng sự kiện ngoại lệ: ")
    add_bullet_1(doc, "Hồ sơ được cấp mã định danh tự động (HS-2026-xxxx) ở trạng thái 'Chờ xét duyệt', Điểm rủi ro R_i được tính toán đầy đủ và thông báo mới được đẩy tới hộp thư của đội ngũ Cán bộ xét duyệt.", bold_prefix="Hậu điều kiện: ")

    add_h2(doc, "2.4.2. Đặc tả Use Case UC02: Xét duyệt hồ sơ theo quy trình 5 bước và gửi thông báo")
    add_bullet_1(doc, "Cán bộ Phòng QLKH / Hội đồng xét duyệt (CanBo), Quản trị viên (Admin).", bold_prefix="Tác nhân: ")
    add_bullet_1(doc, "Cán bộ mở Bảng xét duyệt ưu tiên -> Chọn hồ sơ có điểm rủi ro cao ở đầu hàng đợi -> Nhấn 'Mở PDF' xem trước trực tuyến tệp minh chứng và đối chiếu bảng phân tích bất thường AI -> Xác nhận hoặc điều chỉnh nhãn lĩnh vực AI -> Chọn trạng thái mới ('Đang xét duyệt', 'Yêu cầu bổ sung', 'Đã duyệt' hoặc 'Từ chối') kèm ý kiến thẩm định -> Nhấn 'Cập nhật xét duyệt'.", bold_prefix="Luồng sự kiện chính: ")
    add_bullet_1(doc, "Khi chuyển sang 'Yêu cầu bổ sung' hoặc 'Từ chối', cán bộ ghi rõ nội dung cần hoàn thiện để tác giả nắm bắt chính xác căn cứ điều chỉnh.", bold_prefix="Luồng sự kiện nhánh: ")
    add_bullet_1(doc, "Trạng thái hồ sơ được cập nhật, bản ghi bất biến được thêm vào bảng LichSuXetDuyet, đồng thời bản ghi ThongBao được khởi tạo tự động gửi tới người nộp hồ sơ.", bold_prefix="Hậu điều kiện: ")

    add_h2(doc, "2.4.3. Đặc tả Use Case UC03: Phân tích AI đa nhiệm và phát hiện cảnh báo rủi ro")
    add_bullet_1(doc, "Động cơ KHCNAIEngine (tự động khi nộp/cập nhật hồ sơ) hoặc Cán bộ / Quản trị viên kích hoạt kiểm định.", bold_prefix="Tác nhân: ")
    add_bullet_1(doc, "Hệ thống hợp nhất chuỗi văn bản chuẩn hóa và tách từ ghép tiếng Việt (ViTokenizer) -> Chạy đồng thời mô hình chính PhoBERT đa nhiệm và mô hình đối chứng TF-IDF + LinearSVC -> Đối chiếu uy tín tạp chí ISSN, đo độ tương đồng Cosine TF-IDF với kho hồ sơ hiện hữu, phân tích đồ thị NetworkX, chạy thuật toán Isolation Forest và mô hình Deep Autoencoder -> Hợp nhất Điểm rủi ro R_i và xuất danh sách cảnh báo chi tiết dạng JSON lên giao diện thẩm định.", bold_prefix="Luồng sự kiện chính: ")

    # 2.5 QUY TRÌNH NGHIỆP VỤ 5 BƯỚC VÀ PHÂN TÍCH LỚP BCE
    add_h1(doc, "2.5. QUY TRÌNH NGHIỆP VỤ XÉT DUYỆT HỒ SƠ 5 BƯỚC VÀ PHÂN TÍCH LỚP BCE")
    add_body(doc, "Để bảo đảm tính minh bạch, khách quan và loại bỏ hoàn toàn các lỗ hổng tắc trách trong xét duyệt, hệ thống chuẩn hóa luồng công việc thành Quy trình 5 bước chặt chẽ, được mô hình hóa bằng sơ đồ hoạt động (Activity Diagram) dưới đây:")

    add_figure_custom(doc, "images/hinh1_quytrinh_5buoc.png", 2,
                      "Quy trình nghiệp vụ 5 bước xét duyệt tính hợp lệ của hồ sơ KH&CN", width_cm=14.5)

    add_body(doc, "Đặc điểm ưu việt nổi bật của quy trình là nhánh xử lý 'Yêu cầu bổ sung' kết hợp thông báo hai chiều tại Bước 3: khi phát hiện thiếu minh chứng hoặc thông tin kê khai chưa đầy đủ, chuyên viên yêu cầu bổ sung kèm ghi chú rõ ràng để giảng viên cập nhật và gửi duyệt lại ngay trên cùng một hồ sơ mà không phải kê khai lại từ đầu.")
    add_body(doc, "Nhằm phân rã rõ ràng ranh giới giữa giao diện người dùng, logic xử lý nghiệp vụ và thực thể dữ liệu, hệ thống áp dụng mẫu kiến trúc phân tích lớp Biên - Điều khiển - Thực thể (Boundary - Control - Entity - BCE). Sơ đồ BCE của hệ thống được thể hiện trong hình sau:")

    add_figure_custom(doc, "images/hinh_bce.png", 2,
                      "Sơ đồ phân tích lớp Biên - Điều khiển - Thực thể (BCE) cho chức năng Xét duyệt và Phân tích AI", width_cm=14.5)

    add_body(doc, "Trong mô hình BCE của hệ thống:")
    add_bullet_1(doc, "Lớp Giao diện (Boundary Classes): Bao gồm các khuôn mẫu giao diện tương tác người dùng như AuthView (login.html, register.html), DashboardView (dashboard.html), HoSoListView (hoso_list.html), HoSoFormView (hoso_form.html), HoSoDetailView (hoso_detail.html), CatalogManageView (catalogs.html) và AICenterView (ai_center.html).", bold_prefix="Boundary: ")
    add_bullet_1(doc, "Lớp Điều khiển (Control Classes): Gồm AuthRBACController, HoSoWorkflowController, CatalogCRUDController (trong app.py), KHCNAIEngine (ai_engine.py), PhoBERTClassifier (phobert_finetune.py), ModelBenchmark (model_benchmark.py) và ReportingService (reporting_service.py), điều phối toàn bộ luồng xét duyệt, kiểm tra phân quyền, suy luận AI và kết xuất báo cáo.", bold_prefix="Control: ")
    add_bullet_1(doc, "Lớp Thực thể (Entity Classes): Ánh xạ trực tiếp tới 10 bảng thực thể chuẩn 3NF trong CSDL gồm NguoiDung, HoSoKHCN, LinhVuc, LoaiCongTrinh, TapChiHopLe, DanhMucTacGia, LichSuXetDuyet, PhanHoiAI, ThucNghiemMoHinhAI và ThongBao.", bold_prefix="Entity: ")

    return
