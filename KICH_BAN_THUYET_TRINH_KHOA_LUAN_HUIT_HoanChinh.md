# KỊCH BẢN THUYẾT TRÌNH BÁO CÁO KHÓA LUẬN TỐT NGHIỆP
## ĐỀ TÀI: HỖ TRỢ QUẢN LÝ HỒ SƠ KHOA HỌC CÔNG NGHỆ BẰNG PHƯƠNG PHÁP PHÂN LOẠI TỰ ĐỘNG VÀ PHÁT HIỆN BẤT THƯỜNG
**Mã đề tài:** CNTT-KLCN001  
**Đơn vị:** Khoa Công nghệ Thông tin – Trường Đại học Công Thương TP. Hồ Chí Minh (HUIT)  
**Giảng viên hướng dẫn:** ThS. Bùi Công Danh  
**Nhóm sinh viên thực hiện:**
- Nguyễn Thành Phát (MSSV: 2001230641 – Lớp: 14DHTH11, Nhóm trưởng)
- Lê Thanh Phong (MSSV: 2001230669 – Lớp: 14DHTH10)
- Nguyễn Thành Tài (MSSV: 2001230767 – Lớp: 14DHTH13)

---

### SLIDE 01: TRANG BÌA KHÓA LUẬN
- **Thời lượng dự kiến:** 45 giây
- **Người trình bày:** Nguyễn Thành Phát (Nhóm trưởng)
- **Nội dung thuyết minh:**
  "Kính thưa Quý Thầy/Cô trong Hội đồng chấm Khóa luận tốt nghiệp cùng toàn thể quý vị đại biểu!
  Lời đầu tiên, thay mặt nhóm sinh viên thực hiện đề tài gồm em là Nguyễn Thành Phát, bạn Lê Thanh Phong và bạn Nguyễn Thành Tài, chúng em xin gửi tới Quý Thầy Cô lời kính chúc sức khỏe và lời chào trân trọng nhất.
  Hôm nay, nhóm chúng em xin phép được báo cáo kết quả nghiên cứu và hiện thực khóa luận tốt nghiệp với đề tài: **'Hỗ trợ quản lý hồ sơ khoa học công nghệ bằng phương pháp phân loại tự động và phát hiện bất thường'**, dưới sự chỉ dẫn khoa học tận tình của Thầy hướng dẫn ThS. Bùi Công Danh."

---

### SLIDE 02: BỐ CỤC BÀI BÁO CÁO (TỔNG QUAN 6 PHẦN)
- **Thời lượng dự kiến:** 45 giây
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Nội dung bài báo cáo của nhóm được kết cấu bám sát toàn bộ bản báo cáo 78 trang thành 6 phần trọng tâm:
  - **Phần 1: Mở đầu & Tính cấp thiết:** Phân tích thực trạng quản lý thủ công và xác định mục tiêu nghiên cứu.
  - **Phần 2: Cơ sở lý thuyết:** Trình bày nền tảng toán học của mô hình học sâu VinAI PhoBERT, SVM và các thuật toán phát hiện bất thường đa tầng.
  - **Phần 3: Phân tích hệ thống:** Đặc tả yêu cầu nghiệp vụ, mô hình RBAC 3 vai trò, biểu đồ Use Case và quy trình xét duyệt 5 bước.
  - **Phần 4: Thiết kế hệ thống:** Kiến trúc 3 tầng 3-Tier MVC, CSDL 10 bảng đạt chuẩn 3NF và kiến trúc AI Engine.
  - **Phần 5: Cài đặt & Hiện thực:** Trực quan hóa các phân hệ Dashboard KPI, Live AI Preview 350ms, Thẩm định hồ sơ và Trung tâm AI.
  - **Phần 6: Thử nghiệm & Đánh giá:** Công bố các kết quả thực nghiệm 240 mẫu, đối chuẩn mô hình, khảo sát SUS 86.5 và Kết luận."

---

### SLIDE 03: TÍNH CẤP THIẾT & THỰC TRẠNG QUẢN LÝ THỦ CÔNG
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Thưa Quý Thầy Cô, theo định hướng đại học tự chủ và đại học nghiên cứu tại Trường Đại học Công Thương TP. HCM, khối lượng bài báo, đề tài NCKH và sáng chế tăng trưởng rất nhanh. Tuy nhiên, quy trình xử lý tại đa số các đơn vị hiện nay vẫn dựa trên bảng tính Excel và văn bản giấy phân tán.
  Qua khảo sát thực tế, chúng em nhận diện 4 nút thắt lớn:
  1. Thời gian thẩm định kéo dài từ 15 đến 30 ngày cho mỗi đợt quyết toán kinh phí.
  2. Phân loại chuyên môn bằng cảm tính thủ công dẫn đến 26.67% tỷ lệ nhầm lẫn giữa các ngành liên kết (như CNTT ứng dụng trong Chế biến Thực phẩm, Công nghệ Sinh học).
  3. Nguy cơ kê khai xuất bản trên tạp chí săn mồi (predatory journals) hoặc các tạp chí bị ngừng chỉ mục.
  4. Trùng lặp công trình và sai lệch giờ chuẩn NCKH gây rủi ro thanh tra học thuật."

---

### SLIDE 04: ĐỐI CHIẾU HIỆN TRẠNG THỦ CÔNG & GIẢI PHÁP ỨNG DỤNG AI (BẢNG 1.1)
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Trên slide là Bảng đối chiếu toàn diện giữa phương thức quản lý thủ công hiện tại và giải pháp phần mềm tự động hóa tích hợp AI mà nhóm đề xuất.
  - Thời gian xử lý được rút ngắn từ 15–30 ngày xuống chỉ còn 1–3 phút.
  - Khâu phân loại chuyên ngành được tự động hóa hoàn toàn bằng mô hình PhoBERT với Macro F1 đạt 89.92%.
  - Cơ sở dữ liệu ISSN chuẩn hóa tự động cảnh báo tạp chí không uy tín.
  - Độ tương đồng Cosine TF-IDF quét sạch nguy cơ trùng lặp hồ sơ.
  - Đồ thị đồng tác giả NetworkX hỗ trợ phát hiện các liên kết chéo ảo.
  - Lịch sử xét duyệt được lưu vết bất biến 100% phục vụ kiểm toán."

---

### SLIDE 05: MỤC TIÊU ĐỀ TÀI & PHẠM VI NGHIÊN CỨU
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Để giải quyết triệt để các nút thắt trên, đề tài xác định 3 mục tiêu cụ thể:
  - **Mục tiêu 1:** Ứng dụng mô hình học sâu VinAI PhoBERT phân loại đa nhiệm đồng thời Lĩnh vực chuyên ngành và Nhóm loại công trình, đảm bảo Macro F1 >= 89% và phản hồi tức thời dưới 0.5s.
  - **Mục tiêu 2:** Xây dựng cơ chế phòng vệ rủi ro đa tầng kết hợp Luật cứng, Rừng cô lập (Isolation Forest), Deep Autoencoder PyTorch và Đồ thị NetworkX, tính Điểm rủi ro tổng hợp (CRS) sắp xếp Hàng đợi ưu tiên.
  - **Mục tiêu 3:** Hoàn thiện ứng dụng web số hóa quy trình 5 bước, phân quyền RBAC 3 vai trò và thử nghiệm trên 6 lĩnh vực trọng điểm tại HUIT."

---

### SLIDE 06: CƠ SỞ LÝ THUYẾT: TF-IDF & LINEARSVC VỚI PLATT SCALING
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Tài
- **Nội dung thuyết minh:**
  "Kính thưa Hội đồng, em là Nguyễn Thành Tài xin phép tiếp nối phần Cơ sở lý thuyết của hệ thống.
  Đầu tiên, nhóm xây dựng mô hình cơ sở (Baseline) kết hợp không gian vector TF-IDF và thuật toán Support Vector Machine (LinearSVC).
  - Thuật toán tìm siêu phẳng phân cách tối ưu nhằm cực đại hóa khoảng cách lề giữa các lớp dữ liệu.
  - Nhằm cung cấp độ tin cậy xác suất cho chuyên viên, nhóm tích hợp kỹ thuật hiệu chỉnh Platt Scaling thông qua hàm Sigmoid.
  - Mô hình SVM có ưu thế về tốc độ suy luận siêu tốc (10.94 ms/hồ sơ), tuy nhiên do bản chất là mô hình túi từ (Bag-of-Words), nó đánh mất ngữ cảnh trật tự từ và F1 chỉ dừng ở mức 82.26%."

---

### SLIDE 07: CƠ SỞ LÝ THUYẾT: TRANSFORMER & VINAI PHOBERT TIẾNG VIỆT
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Nguyễn Thành Tài
- **Nội dung thuyết minh:**
  "Khắc phục nhược điểm của túi từ, nhóm đề xuất ứng dụng mô hình học sâu Transformer tiền huấn luyện chuyên sâu cho tiếng Việt VinAI PhoBERT (phiên bản phobert-base).
  - Mô hình gồm 12 lớp Transformer, 768 chiều ẩn, 12 attention heads và 135 triệu tham số, được tiền huấn luyện trên 20GB văn bản tiếng Việt.
  - Nhóm thiết kế một Kiến trúc phân loại đa nhiệm (Multi-task Head) kế thừa vector ngữ cảnh h_CLS: đồng thời rẽ nhánh phân loại 6 Lĩnh vực nghiên cứu và 3 Nhóm loại công trình.
  - Mô hình được huấn luyện tinh chỉnh End-to-End dựa trên hàm mất mát liên hợp tổng: L_total = L_field + 0.5 * L_type, giúp tối ưu tài nguyên tính toán và phản hồi chỉ sau 197 ms."

---

### SLIDE 08: CƠ SỞ LÝ THUYẾT: PHÁT HIỆN BẤT THƯỜNG & ĐỒ THỊ TRI THỨC
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Lê Thanh Phong
- **Nội dung thuyết minh:**
  "Kính thưa Thầy Cô, em là Lê Thanh Phong xin phép trình bày phân hệ Phát hiện bất thường và Đồ thị tri thức.
  Hệ thống xây dựng cơ chế giám sát rủi ro đa tầng kết hợp:
  1. **Rừng cô lập (Isolation Forest):** Sử dụng 100 cây cô lập để phát hiện các ngoại lai cấu trúc dựa trên độ sâu đường đi trung bình h(x).
  2. **Deep Autoencoder (PyTorch):** Mạng nơ-ron sâu [6 -> 16 -> 4 -> 16 -> 6] nén đặc trưng định lượng vào không gian tiềm ẩn 4 chiều; dữ liệu bất thường tương quan sẽ có sai số tái tạo MSE tăng vọt.
  3. **Đồ thị tri thức (NetworkX):** Phân tích mạng lưới đồng tác giả thông qua độ đo Degree Centrality và kiểm tra trùng lặp Cosine TF-IDF.
  Tất cả các nguồn tín hiệu được hợp nhất theo công thức Điểm rủi ro tổng hợp (CRS) gồm 35% IF, 35% Autoencoder và 30% Luật chuyên gia."

---

### SLIDE 09: PHÂN TÍCH HỆ THỐNG: MÔ HÌNH PHÂN QUYỀN RBAC 3 VAI TRÒ
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Hệ thống chuẩn hóa 3 vai trò người dùng cốt lõi:
  - **Tác giả / Giảng viên (TacGia):** Khai báo hồ sơ trực tuyến, tương tác Live AI Preview, theo dõi tiến độ xét duyệt và bổ sung minh chứng PDF.
  - **Cán bộ xét duyệt (CanBo):** Tiếp nhận hồ sơ từ Hàng đợi ưu tiên, kiểm tra minh chứng PDF trực tuyến, tham vấn rủi ro AI, phê duyệt và kết xuất báo cáo.
  - **Quản trị viên (Admin):** Quản trị tài khoản, phân quyền RBAC, quản lý 04 danh mục dữ liệu chuẩn hóa và kiểm định mô hình AI.
  Ma trận phân quyền chi tiết được kiểm soát chặt chẽ ở mọi endpoint và đường dẫn tệp đính kèm."

---

### SLIDE 10: PHÂN TÍCH HỆ THỐNG: BIỂU ĐỒ USE CASE & ĐẶC TẢ NGHIỆP VỤ
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Trên slide là Biểu đồ Use Case tổng thể mô hình hóa sự tương tác của 3 tác nhân với 7 nhóm chức năng hệ thống.
  Trong đó, 3 Use Case trọng tâm nhất gồm:
  - **UC01 - Khai báo hồ sơ:** Hỗ trợ nhập liệu động 3 nhóm công trình và nhận phản hồi gợi ý tức thời từ Live AI Preview.
  - **UC02 - Xét duyệt hồ sơ 5 bước:** Quy trình thẩm định khép kín kèm lưu vết kiểm toán bất biến.
  - **UC03 - Phân tích AI & Rủi ro:** Tự động chạy PhoBERT, đối chiếu CSDL ISSN và tính toán Điểm rủi ro CRS."

---

### SLIDE 11: QUY TRÌNH NGHIỆP VỤ XÉT DUYỆT HỒ SƠ 5 BƯỚC KHÉP KÍN
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Lê Thanh Phong
- **Nội dung thuyết minh:**
  "Quy trình xét duyệt được chuẩn hóa thành 5 bước liên hoàn:
  - **Bước 1:** Tác giả gửi hồ sơ -> Hệ thống tự động phân tích AI, chấm điểm rủi ro và chuyển trạng thái 'Chờ xét duyệt'.
  - **Bước 2:** Cán bộ tiếp nhận từ Hàng đợi ưu tiên, chuyển trạng thái 'Đang xét duyệt' và khóa quyền sửa của tác giả.
  - **Bước 3 - Quyết định 3 nhánh:** Cán bộ thẩm định có thể chọn Đã duyệt, Từ chối hoặc Yêu cầu bổ sung.
  - **Bước 4:** Lưu vết kiểm toán bất biến vào bảng LichSuXetDuyet và gửi thông báo tác giả.
  - **Bước 5:** Tác giả nhận thông báo, cập nhật minh chứng bổ sung và gửi lại ngay trên mã hồ sơ gốc."

---

### SLIDE 12: PHÂN TÍCH LỚP BIÊN - ĐIỀU KHIỂN - THỰC THỂ (BCE)
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Mô hình phân tích lớp BCE bảo đảm tính tường minh và độc lập giữa các tầng:
  - **Lớp Biên (Boundary):** Gồm 13 khuôn mẫu giao diện Jinja2 như DashboardView, HoSoFormView, HoSoDetailView, AICenterView.
  - **Lớp Điều khiển (Control):** Gồm AuthRBACController, HoSoWorkflowController, KHCNAIEngine, PhoBERTClassifier và ReportingService.
  - **Lớp Thực thể (Entity):** Ánh xạ trực tiếp tới 10 bảng thực thể CSDL chuẩn 3NF."

---

### SLIDE 13: THIẾT KẾ KIẾN TRÚC TỔNG THỂ HỆ THỐNG (3-TIER)
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Kiến trúc 3 tầng tổng thể của hệ thống bao gồm:
  - **Tầng Trình diễn (Presentation Tier):** Giao diện web Responsive HTML5, Bootstrap 5 ngoại tuyến, FontAwesome và Chart.js.
  - **Tầng Nghiệp vụ & AI (Application & AI Tier):** Máy chủ Flask điều phối 37 routes nghiệp vụ kết hợp PyTorch, Scikit-learn và NetworkX.
  - **Tầng Dữ liệu (Data Tier):** Cơ sở dữ liệu SQLite 3 chuẩn hóa 10 bảng 3NF, lưu trữ checkpoint mô hình và kho minh chứng PDF an toàn."

---

### SLIDE 14: THIẾT KẾ CƠ SỞ DỮ LIỆU QUAN HỆ (ERD - CHUẨN 3NF)
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Cơ sở dữ liệu khcn_system.db được chuẩn hóa đạt Dạng chuẩn 3 (3NF) gồm 10 bảng quan hệ với ràng buộc khóa ngoại nghiêm ngặt:
  - Bảng trung tâm **HoSoKHCN** lưu trữ chuẩn hóa bộ 13 trường dữ liệu, kết quả dự đoán của PhoBERT, SVM và các cờ cảnh báo rủi ro.
  - Các bảng danh mục chuẩn hóa: **LinhVuc**, **LoaiCongTrinh**, **TapChiHopLe**, **DanhMucTacGia**.
  - Các bảng lưu vết nghiệp vụ và thông báo: **LichSuXetDuyet**, **ThongBao**, **PhanHoiAI** và **ThucNghiemMoHinhAI**.
  Hệ thống hỗ trợ chuyển đổi linh hoạt sang Microsoft SQL Server qua cấu hình db_config.py."

---

### SLIDE 15: THIẾT KẾ PIPELINE AI & KIẾN TRÚC PHÁT HIỆN RỦI RO
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Nguyễn Thành Tài & Lê Thanh Phong
- **Nội dung thuyết minh:**
  "Pipeline xử lý AI được thiết kế khép kín:
  - Dữ liệu 13 trường đầu vào được trích xuất 5 trường văn bản công bằng (không rò rỉ nhãn), tách từ ghép tiếng Việt bằng ViTokenizer.
  - Đưa song song vào mô hình chính PhoBERT và mô hình đối chứng LinearSVC để xuất nhãn Lĩnh vực và Loại công trình.
  - Đồng thời, chuỗi kiểm tra rủi ro 4 tầng thực hiện đối chiếu CSDL ISSN tạp chí, tính độ tương đồng Cosine TF-IDF, phân tích đồ thị NetworkX, chạy Isolation Forest và Deep Autoencoder để tính Điểm rủi ro CRS."

---

### SLIDE 16: HIỆN THỰC: BẢNG ĐIỀU KHIỂN TỔNG QUAN (DASHBOARD) & KPI
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Bắt đầu từ Phần 5 là giao diện hiện thực thực tế của phần mềm.
  Màn hình Dashboard cung cấp cái nhìn toàn cảnh về hoạt động NCKH:
  - 4 Thẻ chỉ số KPI trực quan trên tập 35 hồ sơ thực tế (28 hồ sơ đã duyệt đạt 80%, 3 đang duyệt, 3 chờ tiếp nhận).
  - Biểu đồ Doughnut và biểu đồ cột trực quan hóa phân bố theo 6 lĩnh vực chuyên ngành.
  - Hộp cảnh báo rủi ro màu đỏ và Hàng đợi xét duyệt ưu tiên liệt kê tức thì 13 hồ sơ cần lưu ý để cán bộ rà soát kỹ lưỡng."

---

### SLIDE 17: HIỆN THỰC: KHAI BÁO HỒ SƠ & GỢI Ý LIVE AI PREVIEW (350MS)
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Tài
- **Nội dung thuyết minh:**
  "Biểu mẫu khai báo hồ sơ trực tuyến tích hợp tính năng đột phá Live AI Preview:
  - Khi giảng viên nhập tiêu đề và tóm tắt, kỹ thuật Debounce 350ms tự động kích hoạt API phân tích nền.
  - Khung gợi ý hiển thị thanh độ tin cậy phần trăm của PhoBERT cho cả Lĩnh vực và Nhóm công trình.
  - Tự động điền khuyết thiếu thông tin tạp chí qua ISSN và cảnh báo sớm nếu tiêu đề có nguy cơ trùng lặp."

---

### SLIDE 18: HIỆN THỰC: THẨM ĐỊNH HỒ SƠ 5 BƯỚC & PHÂN TÍCH RỦI RO
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Lê Thanh Phong
- **Nội dung thuyết minh:**
  "Màn hình thẩm định hồ sơ minh họa ca thực tế HS-2026-0011 của tác giả Hoàng Minh Đ:
  - Thanh tiến trình 5 bước hiển thị rõ ràng vị trí hồ sơ.
  - Bảng phân tích rủi ro đa chiều hiển thị Điểm rủi ro CRS = 0.79, chi tiết các chỉ số IF = 0.986, Autoencoder MSE = 0.1194 và Cosine Sim = 4.5%.
  - Cơ chế hỗ trợ ra quyết định Human-in-the-loop giúp Hội đồng kiểm tra sâu minh chứng gốc và phê duyệt hợp lệ, tránh bác bỏ máy móc các đề tài mới đột phá.
  - Toàn bộ thao tác được ghi vết bất biến vào LichSuXetDuyet."

---

### SLIDE 19: HIỆN THỰC: TRUNG TÂM AI & ĐÁNH GIÁ MÔ HÌNH ĐỐI SÁNH
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Tài
- **Nội dung thuyết minh:**
  "Trung tâm AI (/ai-center) là công cụ chuyên sâu dành cho Cán bộ và Quản trị viên:
  - Cho phép chạy thử nghiệm so sánh song song giữa PhoBERT và SVM trên từng văn bản hoặc toàn bộ 240 mẫu.
  - Trực quan hóa ma trận nhầm lẫn (Confusion Matrix) giữa 6 lĩnh vực nghiên cứu.
  - Cơ chế Feedback Loop: khi chuyên viên điều chỉnh nhãn phân loại, hệ thống tự động ghi nhận dữ liệu hiệu chỉnh vào kho Active Learning để tái huấn luyện nâng cao."

---

### SLIDE 20: TẬP DỮ LIỆU THỰC NGHIỆM 240 MẪU & MÔI TRƯỜNG KIỂM CHUẨN
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Tài
- **Nội dung thuyết minh:**
  "Phần 6 là các kết quả thử nghiệm thực nghiệm khách quan.
  Tập dữ liệu nghiên cứu gồm 240 mẫu hồ sơ khoa học chuẩn hóa, phân bố cân bằng tuyệt đối giữa 6 lĩnh vực chuyên môn (40 mẫu/lĩnh vực) và 3 nhóm loại công trình (120 bài báo, 72 đề tài, 48 sáng chế).
  - Tỷ lệ phân chia: 75% huấn luyện (180 mẫu) và 25% kiểm thử độc lập (60 mẫu).
  - Môi trường thử nghiệm phần cứng: CPU Intel Core i7-12700H, RAM 16GB, GPU RTX 3050 Laptop 4GB GDDR6."

---

### SLIDE 21: KẾT QUẢ ĐỐI SÁNH HIỆU NĂNG: PHOBERT VS. LINEARSVC
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Nguyễn Thành Tài
- **Nội dung thuyết minh:**
  "Kết quả thực nghiệm trên 60 mẫu test độc lập khẳng định ưu thế vượt trội của mô hình học sâu đề xuất:
  - **Độ chính xác (Precision):** PhoBERT đạt 90.91% (+6.21% so với SVM).
  - **Độ bao phủ (Recall):** PhoBERT đạt 90.00% (+8.33% so với SVM).
  - **Macro F1-score:** PhoBERT đạt **89.92%**, vượt trội hơn **+7.66%** so với Baseline SVM (82.26%).
  - **F1 Nhóm công trình:** Cả hai mô hình đều đạt độ chính xác tuyệt đối **100.0%**.
  - Thời gian suy luận trung bình của PhoBERT là 197.75 ms, đáp ứng hoàn hảo yêu cầu thời gian thực dưới 0.2s."

---

### SLIDE 22: 5 LÝ DO KHOA HỌC LỰA CHỌN PHOBERT LÀM MÔ HÌNH CHÍNH
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Nguyễn Thành Tài
- **Nội dung thuyết minh:**
  "Quyết định lựa chọn PhoBERT làm mô hình cốt lõi được bảo vệ bởi 5 căn cứ khoa học:
  1. Độ chính xác F1-score 89.92% cao nhất trên cùng tập dữ liệu chuẩn mực.
  2. Cơ chế Self-Attention hai chiều nắm bắt chính xác cú pháp đề tài liên ngành, phân biệt rõ phương pháp chủ đạo với lĩnh vực ứng dụng.
  3. Tiền huấn luyện trên 20GB tiếng Việt kết hợp PyVi hiểu sâu sắc thuật ngữ chuyên ngành phức tạp.
  4. Kiến trúc Multi-task head tối ưu tài nguyên, suy luận đồng thời Lĩnh vực và Loại công trình chỉ trong 1 lần chuyển tiếp.
  5. Khả năng tự hoàn thiện liên tục thông qua vòng lặp phản hồi Active Learning."

---

### SLIDE 23: PHÁT HIỆN BẤT THƯỜNG & ĐIỀN KHUYẾT THIẾU LĨNH VỰC
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Lê Thanh Phong
- **Nội dung thuyết minh:**
  "Về năng lực phát hiện rủi ro và bất thường:
  - Trên 40 mẫu thử các dạng vi phạm, hệ thống phát hiện chính xác **38/40 ca (đạt tỷ lệ 95.0%)**, trong đó phát hiện tạp chí săn mồi, trùng lặp và thiếu minh chứng đạt độ chính xác tuyệt đối 100%.
  - Tính năng tự động điền khuyết thiếu: Thử nghiệm trên 10 hồ sơ thực tế khuyết thiếu nhãn từ các Khoa Luật, Ngoại ngữ, May, Du lịch & Ẩm thực, PhoBERT suy luận chính xác **10/10 hồ sơ (100%)** với độ tin cậy trung bình 94.7%, trong khi SVM chỉ đạt 4/10."

---

### SLIDE 24: CẢI THIỆN NGHIỆP VỤ, KIỂM THỬ TỰ ĐỘNG & KHẢO SÁT SUS
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Hiệu quả ứng dụng thực tiễn của đề tài:
  - Thời gian xử lý trung bình mỗi hồ sơ giảm từ 135 giây xuống chỉ còn **0.1978 giây** (nhanh hơn gấp **682.7 lần**).
  - Tỷ lệ nhầm lẫn liên ngành giảm từ 26.67% xuống 10.0%, tiết kiệm trên 85% nhân lực rà soát.
  - Vượt qua tuyệt đối **7/7 kịch bản kiểm thử tự động (100% PASS)**, chịu tải 100 yêu cầu đồng thời đạt 285 req/s.
  - Khảo sát trải nghiệm người dùng theo thang đo SUS trên 18 giảng viên và cán bộ đạt điểm trung bình **86.5/100 (Xếp loại Xuất sắc - Grade A)**."

---

### SLIDE 25: PHÂN CÔNG NHIỆM VỤ & ĐÓNG GÓP CỦA CÁC THÀNH VIÊN
- **Thời lượng dự kiến:** 1 phút
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Để hoàn thành khối lượng công việc lớn trong 12 tuần, nhóm đã phân công nhiệm vụ cụ thể:
  - **Nguyễn Thành Phát (Nhóm trưởng):** Khảo sát hiện trạng, thiết kế kiến trúc 3 tầng, CSDL quan hệ 10 bảng chuẩn 3NF, phân hệ RBAC, 04 danh mục và Dashboard KPI.
  - **Lê Thanh Phong:** Hiện thực mô hình Isolation Forest, Deep Autoencoder PyTorch, Đồ thị NetworkX, công thức CRS, màn hình Thẩm định 5 bước và Audit Log.
  - **Nguyễn Thành Tài:** Thu thập và chuẩn hóa 240 mẫu học máy & 35 hồ sơ thực tế, fine-tuning mô hình PhoBERT, mô hình baseline SVM và tính năng Live AI Preview 350ms."

---

### SLIDE 26: KẾT LUẬN & HƯỚNG PHÁT TRIỂN TIẾP THEO CỦA ĐỀ TÀI
- **Thời lượng dự kiến:** 1 phút 15 giây
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Tổng kết lại, đề tài đã hoàn thành xuất sắc 100% mục tiêu cam kết trong đề cương, xây dựng thành công giải pháp AI tiên phong kết hợp hiểu ngữ cảnh tiếng Việt và phát hiện bất thường đa tầng, sẵn sàng chuyển giao công nghệ tại HUIT.
  Bên cạnh đó, nhóm thẳng thắn nhìn nhận các hạn chế và đề xuất 4 hướng phát triển:
  1. Tích hợp OCR và mô hình ngôn ngữ lớn (LLM) để tự động bóc tách toàn văn tệp PDF minh chứng.
  2. Liên thông API trực tiếp với các cơ sở dữ liệu Scopus, Web of Science và Cổng KH&CN Quốc gia.
  3. Ứng dụng kỹ thuật PEFT LoRA/QLoRA để giảm 90% chi phí phần cứng khi tái huấn luyện.
  4. Mở rộng hệ thống thành nền tảng đám mây Multi-tenant SaaS phục vụ khối các trường đại học trực thuộc Bộ Công Thương."

---

### SLIDE 27: LỜI CẢM ƠN & PHIÊN HỎI ĐÁP (Q&A)
- **Thời lượng dự kiến:** 45 giây
- **Người trình bày:** Nguyễn Thành Phát
- **Nội dung thuyết minh:**
  "Để đạt được kết quả ngày hôm nay, chúng em xin trân trọng gửi lời cảm ơn sâu sắc nhất tới Thầy hướng dẫn ThS. Bùi Công Danh đã luôn tận tình định hướng khoa học và động viên nhóm trong suốt quá trình làm khóa luận.
  Chúng em xin chân thành cảm ơn Quý Thầy/Cô trong Hội đồng chấm Khóa luận tốt nghiệp đã dành thời gian theo dõi và lắng nghe bài báo cáo.
  Kính mời Quý Thầy/Cô trong Hội đồng đặt câu hỏi và đóng góp ý kiến để đề tài của chúng em được hoàn thiện hơn nữa. Chúng em xin trân trọng cảm ơn!"
