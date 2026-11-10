# KỊCH BẢN THUYẾT TRÌNH BẢO VỆ KHÓA LUẬN TỐT NGHIỆP ĐẠI HỌC
**HỘI ĐỒNG CHẤM KHÓA LUẬN TỐT NGHIỆP - KHOA CÔNG NGHỆ THÔNG TIN**  
**TRƯỜNG ĐẠI HỌC CÔNG THƯƠNG TP. HỒ CHÍ MINH (HUIT)**

---

## 📌 THÔNG TIN CHUNG ĐỀ TÀI
- **Tên đề tài:** HỖ TRỢ QUẢN LÝ HỒ SƠ KHOA HỌC CÔNG NGHỆ BẰNG PHƯƠNG PHÁP PHÂN LOẠI TỰ ĐỘNG VÀ PHÁT HIỆN BẤT THƯỜNG
- **Mã đề tài:** `CNTT-KLCN001`
- **Chuyên ngành:** Công nghệ Thông tin
- **Giảng viên hướng dẫn:** ThS. Bùi Công Danh
- **Sinh viên thực hiện:**
  1. **Nguyễn Thành Phát** – MSSV: 201230641 – Lớp: 14DHTH11 (Nhóm trưởng)
  2. **Lê Thanh Phong** – MSSV: 2001230669 – Lớp: 14DHTH10
  3. **Nguyễn Thành Tài** – MSSV: 2001230767 – Lớp: 14DHTH13
- **Thời gian thực hiện:** Tháng 10/2026 – Tháng 11/2026
- **Tổng thời lượng báo cáo dự kiến:** 18 – 20 phút (Trung bình 45 – 50 giây / slide)

---

## ⏱️ PHÂN BỔ THỜI GIAN & PHÂN CÔNG THUYẾT TRÌNH

```
┌────────────────────────────────────────────────────────────────────────────────┐
│ PHÂN CÔNG 3 THÀNH VIÊN THEO 3 VAI TRÒ HỆ THỐNG                                 │
├─────────────────────────┬──────────────────────────┬───────────────────────────┤
│ Nguyễn Thành Phát (Admin)│ Lê Thanh Phong (CanBo)   │ Nguyễn Thành Tài (TacGia) │
│ • Slide 01 - 04 (Mở đầu) │ • Slide 06 (Lý thuyết IF)│ • Slide 05 (Lý thuyết BERT│
│ • Slide 07 (RBAC & Use) │ • Slide 08 (Quy trình 5B)│ • Slide 11 (Pipeline AI)  │
│ • Slide 09 - 10 (3-Tier) │ • Slide 14 (Thẩm định)   │ • Slide 13 (AI Preview)   │
│ • Slide 12 (Dashboard)   │ • Slide 19 - 20 (Dị biệt)│ • Slide 15 - 18 (Đối chuẩn│
│ • Slide 21 - 24 (Tổng kết│                          │   PhoBERT & F1)           │
└─────────────────────────┴──────────────────────────┴───────────────────────────┘
```

---

## 🎤 NỘI DUNG KỊCH BẢN CHI TIẾT TỪNG SLIDE (SLIDE 01 – SLIDE 24)

---

### SLIDE 01: TRANG BÌA KHÓA LUẬN
- **Người trình bày:** Nguyễn Thành Phát (Nhóm trưởng)
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** Giới thiệu tên trường, khoa, đề tài, GVHD ThS. Bùi Công Danh và 3 thành viên nhóm.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Quý Thầy Cô trong Hội đồng chấm Khóa luận tốt nghiệp Khoa Công nghệ Thông tin – Trường Đại học Công Thương TP. Hồ Chí Minh!*
> 
> *Lời đầu tiên, cho phép em – Nguyễn Thành Phát, đại diện nhóm sinh viên thực hiện đề tài gồm em, bạn Lê Thanh Phong và bạn Nguyễn Thành Tài, xin gửi tới Quý Thầy Cô trong Hội đồng lời chào trân trọng và lời chúc sức khỏe tốt đẹp nhất.*
> 
> *Hôm nay, nhóm chúng em rất vinh dự được đứng trước Hội đồng để báo cáo kết quả nghiên cứu đề tài khóa luận tốt nghiệp: **'Hỗ trợ quản lý hồ sơ khoa học công nghệ bằng phương pháp phân loại tự động và phát hiện bất thường'**, dưới sự hướng dẫn khoa học tận tình của ThS. Bùi Công Danh.*
> 
> *Sau đây, chúng em xin phép được bắt đầu phần trình bày của nhóm."*

- **💡 Mẹo trình bày:** Giọng nói đĩnh đạc, tự tin, cúi đầu chào nhẹ Hội đồng khi bắt đầu.

---

### SLIDE 02: BỐ CỤC BÀI BÁO CÁO (AGENDA)
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~30 giây
- **Nội dung trọng tâm:** Điểm qua 6 phần chính trong bài báo cáo bám sát cuốn khóa luận.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Hội đồng, bài báo cáo của nhóm hôm nay được cấu trúc mạch lạc thành 6 phần chính:*
> - *Phần 1: Mở đầu, giới thiệu tính cấp thiết và mục tiêu của đề tài.*
> - *Phần 2: Cơ sở lý thuyết về mô hình ngôn ngữ PhoBERT và phát hiện bất thường.*
> - *Phần 3: Phân tích hệ thống, mô hình phân quyền RBAC và quy trình nghiệp vụ.*
> - *Phần 4: Thiết kế kiến trúc 3 tầng và cơ sở dữ liệu quan hệ chuẩn 3NF.*
> - *Phần 5: Hiện thực các phân hệ chức năng thực tế của phần mềm.*
> - *Phần 6: Kết quả thực nghiệm đối chuẩn mô hình, khảo sát trải nghiệm người dùng và Kết luận.*
> 
> *Trước hết, em xin trình bày Phần 1: Mở đầu và tính cấp thiết của đề tài."*

---

### SLIDE 03: TÍNH CẤP THIẾT & THỰC TRẠNG QUẢN LÝ THỦ CÔNG
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~60 giây
- **Nội dung trọng tâm:** Phân tích 4 nút thắt lớn trong quy trình quản lý hồ sơ KH&CN hiện nay (minh họa bằng Hình 1.1).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Thầy Cô, cùng với định hướng phát triển đại học nghiên cứu tại HUIT, số lượng công trình khoa học công nghệ bao gồm bài báo, đề tài NCKH các cấp và sáng chế gia tăng nhanh chóng qua từng năm.*
> 
> *Tuy nhiên, khảo sát hiện trạng tại Nhà trường cho thấy công tác quản lý vẫn dựa chủ yếu vào quy trình thủ công thông qua biểu mẫu văn bản và bảng tính Excel. Điều này dẫn tới 4 nút thắt nghiêm trọng như trên Hình 1.1:*
> 1. *Thứ nhất, **áp lực thời gian**: Mỗi đợt xét duyệt và quyết toán giờ chuẩn nghiên cứu kéo dài từ 15 đến 30 ngày, gây ùn ứ công việc tại Phòng Quản lý Khoa học.*
> 2. *Thứ hai, **phân loại cảm tính**: Việc gán nhãn lĩnh vực dựa vào kinh nghiệm cá nhân chuyên viên dẫn tới tỷ lệ nhầm lẫn liên ngành lên tới 26.67%, đặc biệt ở các đề tài giao thoa như CNTT ứng dụng trong Chế biến Thực phẩm hay Công nghệ Hóa học.*
> 3. *Thứ ba, **nguy cơ liêm chính khoa học**: Khó khăn trong việc kiểm soát thủ công các hồ sơ xuất bản trên tạp chí săn mồi (predatory journals), hồ sơ trùng lặp công trình hoặc thiếu minh chứng pháp lý.*
> 4. *Thứ tư, **nguy cơ xung đột lợi ích** giữa cán bộ thẩm định và tác giả bài báo.*
> 
> *Chính vì vậy, việc nghiên cứu xây dựng một hệ thống thông minh, tự động hóa phân loại và giám sát rủi ro là một đòi hỏi vô cùng cấp thiết."*

- **💡 Mẹo trình bày:** Chỉ tay vào Hình 1.1 trên slide, nhấn mạnh con số "15 - 30 ngày" và "26.67% nhầm lẫn".

---

### SLIDE 04: MỤC TIÊU ĐỀ TÀI & PHẠM VI NGHIÊN CỨU
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** 3 Mục tiêu kỹ thuật cụ thể và phạm vi triển khai tại HUIT.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Xuất phát từ thực trạng trên, đề tài xác định 3 mục tiêu cụ thể:*
> - *Mục tiêu 1: **Xây dựng Pipeline phân loại tự động hồ sơ** bằng mô hình ngôn ngữ sâu PhoBERT tiếng Việt, đạt chỉ số Macro F1 tối thiểu 89%, phản hồi thời gian thực dưới 0.5 giây.*
> - *Mục tiêu 2: **Hiện thực cơ chế giám sát rủi ro đa tầng**, kết hợp thuật toán Rừng cô lập (Isolation Forest), Deep Autoencoder trong PyTorch, đồ thị tri thức NetworkX và CSDL chuẩn hóa ISSN để phát hiện dị biệt và tạp chí săn mồi.*
> - *Mục tiêu 3: **Số hóa trọn vẹn quy trình xét duyệt 5 bước**, phân quyền RBAC minh bạch và lưu vết kiểm toán Audit Trail phục vụ thanh tra.*
> 
> *Về phạm vi nghiên cứu: Đề tài tập trung vào 3 loại hình công trình gồm Bài báo khoa học, Đề tài NCKH và Sáng chế, thử nghiệm trực tiếp trên 5 lĩnh vực nghiên cứu trọng điểm của trường HUIT.*
> 
> *Tiếp theo, bạn Nguyễn Thành Tài sẽ trình bày về Cơ sở lý thuyết của mô hình phân loại học máy và học sâu."*

- **💡 Mẹo trình bày:** Phát chủ động giới thiệu chuyển giao mic cho Tài tiếp nối.

---

### SLIDE 05: CƠ SỞ LÝ THUYẾT: TF-IDF + LINEARSVC VS. VINAI PHOBERT
- **Người trình bày:** Nguyễn Thành Tài
- **Thời lượng:** ~60 giây
- **Nội dung trọng tâm:** So sánh nền tảng toán học và ngữ nghĩa giữa Baseline SVM và Proposed PhoBERT.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Thầy Cô, để giải quyết bài toán phân loại văn bản học thuật tiếng Việt, nhóm đã nghiên cứu và đặt lên bàn cân hai hướng tiếp cận:*
> 
> *Hướng tiếp cận thứ nhất là **Mô hình học máy Baseline**: Sử dụng không gian vector TF-IDF kết hợp phân loại Support Vector Machine (LinearSVC) và hiệu chỉnh xác suất Platt Scaling qua CalibratedClassifierCV. Mô hình này có ưu điểm vượt trội về tốc độ suy luận chỉ 0.015 giây, nhưng nhược điểm chí mạng là mô hình túi từ (Bag-of-Words) đánh mất hoàn toàn trật tự từ và ngữ cảnh, khiến Macro F1 chỉ đạt 82.26%.*
> 
> *Hướng tiếp cận thứ hai là **Mô hình học sâu đề xuất VinAI PhoBERT**: Dựa trên kiến trúc RoBERTa gồm 12 lớp Transformer Encoder, được tiền huấn luyện trên 20GB văn bản tiếng Việt chuẩn (~3 tỷ từ). Với cơ chế Multi-Head Self-Attention, PhoBERT nắm bắt ngữ cảnh hai chiều sâu sắc, hiểu rõ các từ ghép chuyên ngành phức tạp.*
> 
> *Đặc biệt, nhóm thiết kế thêm **Multi-task Classification Head** để một lần forward duy nhất mô hình có thể dự đoán đồng thời cả Lĩnh vực nghiên cứu và Loại công trình khoa học."*

- **💡 Mẹo trình bày:** Nhấn mạnh cụm từ "Hiểu ngữ cảnh hai chiều" và "Multi-task Head".

---

### SLIDE 06: CƠ SỞ LÝ THUYẾT: PHÁT HIỆN BẤT THƯỜNG & ĐỒ THỊ TRI THỨC
- **Người trình bày:** Lê Thanh Phong
- **Thời lượng:** ~60 giây
- **Nội dung trọng tâm:** 3 trụ cột phát hiện dị biệt và công thức tính Điểm rủi ro tổng hợp (CRS).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Hội đồng, em là Lê Thanh Phong, xin phép trình bày cơ sở lý thuyết của phân hệ Phát hiện bất thường – một trong những đóng góp mang tính đột phá của đề tài.*
> 
> *Để bảo vệ liêm chính học thuật, nhóm đã phối hợp 3 kỹ thuật tiên tiến:*
> 1. *Thứ nhất là **Rừng cô lập (Isolation Forest)** với 100 cây quyết định, chuyên phát hiện các hồ sơ ngoại lai bất thường về kinh phí, thời gian nghiên cứu hoặc số lượng tác giả.*
> 2. *Thứ hai là mạng nơ-ron **Deep Autoencoder xây dựng trên PyTorch**: Mô hình nén đặc trưng vào không gian tiềm ẩn và giải nén lại. Khi gặp một hồ sơ có các thông số bất thường về tương quan, sai số tái tạo MSE sẽ tăng đột biến.*
> 3. *Thứ ba là **Đồ thị tri thức đồng tác giả bằng NetworkX**: Tính toán độ đo Degree Centrality để phát hiện các mối quan hệ mật thiết giữa người nộp hồ sơ và cán bộ thẩm định nhằm phòng ngừa xung đột lợi ích.*
> 
> *Tất cả các thành phần này cùng với mức độ vi phạm luật cứng được tổng hợp vào **Công thức Điểm rủi ro tổng hợp CRS** như hiển thị trên slide:*
> *`CRS = 0.35 × s_IF + 0.35 × min(1.0, MSE_AE / θ_AE) + 0.30 × RuleSeverity`*
> *Những hồ sơ có điểm CRS từ 0.70 trở lên sẽ lập tức được hệ thống phân luồng vào hàng đợi giám sát đặc biệt."*

- **💡 Mẹo trình bày:** Giải thích rõ ý nghĩa các trọng số 35% - 35% - 30% trong công thức CRS.

---

### SLIDE 07: PHÂN TÍCH HỆ THỐNG: MÔ HÌNH RBAC & BIỂU ĐỒ USE CASE
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** Mô hình 3 vai trò RBAC và Biểu đồ Use Case tổng thể (Hình 2.1).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Bước sang Phần 3: Phân tích hệ thống, đề tài áp dụng mô hình kiểm soát truy cập theo vai trò (RBAC) với 3 nhóm tác nhân chính:*
> - *Thứ nhất là **Giảng viên / Tác giả (TacGia)**: Có quyền khai báo hồ sơ công trình trực tuyến, nhận trợ lý gợi ý Live AI Preview thời gian thực và theo dõi tiến độ thẩm định.*
> - *Thứ hai là **Cán bộ Phòng Quản lý Khoa học (CanBo)**: Thực hiện thẩm định hồ sơ theo quy trình 5 bước, giám sát các cảnh báo rủi ro AI và phê duyệt hoặc yêu cầu bổ sung.*
> - *Thứ ba là **Quản trị viên (Admin)**: Quản lý người dùng, cấu hình danh mục ISSN, danh mục lĩnh vực và theo dõi các chỉ số KPI.*
> 
> *Trên Hình 2.1 là Biểu đồ Use Case tổng thể, thể hiện rõ 3 luồng chức năng xương sống: Khai báo hồ sơ trực tuyến, Xét duyệt 5 bước và Phân tích cảnh báo AI."*

---

### SLIDE 08: QUY TRÌNH NGHIỆP VỤ 5 BƯỚC & PHÂN TÍCH LỚP BCE
- **Người trình bày:** Lê Thanh Phong
- **Thời lượng:** ~50 giây
- **Nội dung trọng tâm:** Quy trình 5 bước nghiệp vụ (Hình 2.2) và sơ đồ phân tích BCE (Hình 2.3).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Thầy Cô, để đảm bảo tính chuẩn mực và khoa học, nhóm đã chuẩn hóa quy trình nghiệp vụ xét duyệt thành 5 bước tuần tự như trên Hình 2.2:*
> - *Bước 1: Tiếp nhận hồ sơ và kiểm tra tính đầy đủ của thông tin và minh chứng.*
> - *Bước 2: Hệ thống AI rà soát sơ bộ, quét trùng lặp tiêu đề và đối chiếu CSDL tạp chí săn mồi.*
> - *Bước 3: Cán bộ QLKH thẩm định chi tiết và xác minh chứng từ.*
> - *Bước 4: Ra quyết định (Phê duyệt, Yêu cầu bổ sung hoặc Từ chối có nêu rõ lý do).*
> - *Bước 5: Cập nhật trạng thái, đồng bộ giờ chuẩn KPI và tự động lưu vết lịch sử kiểm toán.*
> 
> *Sơ đồ phân tích lớp Biên – Điều khiển – Thực thể (BCE) tại Hình 2.3 thể hiện tính đóng gói rõ ràng giữa giao diện người dùng, bộ điều khiển nghiệp vụ AI và các thực thể dữ liệu trong cơ sở dữ liệu."*

---

### SLIDE 09: THIẾT KẾ KIẾN TRÚC TỔNG THỂ HỆ THỐNG (3-TIER)
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** Giải thích Kiến trúc phân tầng (Hình 3.1): Presentation, Application Logic và Data Tier.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Về thiết kế hệ thống, ứng dụng được xây dựng theo **Kiến trúc 3 tầng (3-Tier)** chuẩn công nghiệp như mô tả trong Hình 3.1:*
> 1. *Tầng **Presentation**: Thiết kế giao diện web hiện đại, tương thích đa thiết bị bằng HTML5, Bootstrap 5, Chart.js và Vanilla JavaScript tích hợp kỹ thuật Debounce 350ms.*
> 2. *Tầng **Application Logic**: Trái tim của hệ thống gồm máy chủ Flask xử lý phiên làm việc RBAC, kết hợp cùng AI Engine vận hành đồng thời PhoBERT Pipeline, LinearSVC và cụm thuật toán phát hiện bất thường.*
> 3. *Tầng **Data**: Sử dụng hệ quản trị SQLite 3 đảm bảo tính toàn vẹn giao dịch ACID, chuẩn hóa dữ liệu và lưu trữ toàn bộ hồ sơ, danh mục tạp chí và lịch sử kiểm toán."*

---

### SLIDE 10: THIẾT KẾ CƠ SỞ DỮ LIỆU QUAN HỆ (ERD - CHUẨN 3NF)
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** Sơ đồ thực thể liên kết ERD (Hình 3.2) và 8 bảng dữ liệu chuẩn hóa 3NF.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Cơ sở dữ liệu của hệ thống được thiết kế tối ưu đạt **Chuẩn hóa bậc 3 (3NF)** gồm 8 bảng quan hệ như hiển thị trên Hình 3.2:*
> - *Bảng `users` quản lý tài khoản và phân quyền.*
> - *Bảng `scientific_profiles` là thực thể trung tâm lưu trữ thông tin công trình, tóm tắt và đường dẫn file minh chứng.*
> - *Các bảng danh mục chuẩn hóa: `research_fields`, `profile_types` và đặc biệt là `issn_journals` lưu trữ hàng nghìn chỉ số ISSN kèm cờ nhận diện tạp chí săn mồi `is_predatory`.*
> - *Ba bảng giám sát chuyên sâu: `anomaly_logs` lưu vết các cảnh báo AI, `audit_logs` lưu lịch sử xét duyệt 5 bước không thể sửa xóa, và `feedback_loop` lưu nhãn hiệu chỉnh của chuyên viên để phục vụ Active Learning."*

---

### SLIDE 11: THIẾT KẾ PIPELINE AI: PHÂN LOẠI & PHÁT HIỆN BẤT THƯỜNG
- **Người trình bày:** Nguyễn Thành Tài
- **Thời lượng:** ~50 giây
- **Nội dung trọng tâm:** Luồng dữ liệu của 2 pipeline AI hoạt động song song (Hình 3.3 và Hình 3.4).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Hội đồng, slide này mô tả chi tiết hai luồng xử lý AI cốt lõi:*
> - *Bên trái là **Pipeline phân loại tự động (Hình 3.3)**: Văn bản tiêu đề và tóm tắt công trình sau khi tiền xử lý và tách từ bằng PyVi sẽ được nạp qua mô hình PhoBERT để trích xuất vector đặc trưng 768 chiều. Qua lớp Multi-task Dense Layer và hàm kích hoạt Softmax, hệ thống tính toán ra phân phối xác suất và gán nhãn cho cả Lĩnh vực và Loại công trình.*
> - *Bên phải là **Quy trình đa tầng phát hiện bất thường (Hình 3.4)**: Hồ sơ được sàng lọc qua 3 tầng: Tầng 1 kiểm tra luật cứng và danh mục ISSN; Tầng 2 chạy mô hình thống kê Isolation Forest và Autoencoder; Tầng 3 phân tích đồ thị mạng lưới đồng tác giả. Điểm rủi ro CRS sau đó được tổng hợp để tự động phân luồng hồ sơ."*

---

### SLIDE 12: HIỆN THỰC HỆ THỐNG: BẢNG ĐIỀU KHIỂN KPI (DASHBOARD)
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** Demo giao diện Bảng điều khiển Tổng quan (Hình 4.1) và các chỉ số KPI trực quan.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Bước sang Phần 5: Hiện thực hệ thống, đây là giao diện thực tế của **Bảng điều khiển Tổng quan (Dashboard)** trên Hình 4.1:*
> - *Màn hình cung cấp các thẻ chỉ số KPI tức thì: Tổng số công trình, số hồ sơ đang chờ xét duyệt, số hồ sơ đã duyệt và số hồ sơ cần bổ sung.*
> - *Biểu đồ phân bố Doughnut trực quan hóa tỷ lệ công trình nghiên cứu theo 5 lĩnh vực đào tạo trọng điểm của HUIT.*
> - *Đặc biệt, hệ thống cung cấp **Hàng đợi xét duyệt ưu tiên**: Những hồ sơ bị cảnh báo rủi ro cao sẽ hiển thị hộp thông báo màu đỏ ở vị trí đầu danh sách, giúp Cán bộ QLKH không bao giờ bị bỏ sót các trường hợp nghi vấn gian lận."*

---

### SLIDE 13: HIỆN THỰC: KHAI BÁO HỒ SƠ & LIVE AI PREVIEW (350MS)
- **Người trình bày:** Nguyễn Thành Tài
- **Thời lượng:** ~60 giây
- **Nội dung trọng tâm:** Demo màn hình Khai báo tích hợp trợ lý gợi ý thông minh thời gian thực (Hình 4.2).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Trên Hình 4.2 là màn hình Khai báo hồ sơ dành cho giảng viên – nơi thể hiện sự đột phá trong trải nghiệm người dùng mang tên **Live AI Preview**:*
> - *Khi giảng viên đang gõ tiêu đề và tóm tắt, kỹ thuật **Debounce 350ms** sẽ lắng nghe thao tác gõ phím. Khi người dùng ngừng gõ quá 350ms, hệ thống âm thầm gửi dữ liệu về AI Engine.*
> - *Chỉ trong chưa đầy 0.2 giây, khung xem trước bên tay phải sẽ hiển thị ngay Lĩnh vực nghiên cứu và Loại công trình được AI đề xuất kèm thanh mức độ tin cậy (Confidence Bar).*
> - *Ngoài ra, nếu giảng viên nhập mã số ISSN của bài báo, cơ chế **Tự động điền khuyết thiếu** sẽ tự động tra cứu và điền sẵn Tên tạp chí, Nhà xuất bản và xếp hạng Scopus/WoS, đồng thời phát cảnh báo tức thì nếu tiêu đề bị trùng lặp hoặc tạp chí nằm trong danh sách đen."*

- **💡 Mẹo trình bày:** Nhấn mạnh tính tiện lợi: giảng viên không cần chọn tay từ danh mục dài dòng, AI sẽ gợi ý và điền tự động.

---

### SLIDE 14: HIỆN THỰC: THẨM ĐỊNH HỒ SƠ 5 BƯỚC & GIÁM SÁT RỦI RO
- **Người trình bày:** Lê Thanh Phong
- **Thời lượng:** ~50 giây
- **Nội dung trọng tâm:** Demo giao diện Thẩm định chi tiết dành cho Cán bộ QLKH (Hình 4.3).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Hình 4.3 là giao diện làm việc chuyên sâu của Cán bộ Phòng QLKH khi xét duyệt một hồ sơ cụ thể:*
> - *Phía trên là thanh tiến trình trực quan hóa vị trí hồ sơ trong quy trình 5 bước.*
> - *Trung tâm màn hình là **Khung phân tích rủi ro AI đa tầng**: Cán bộ có thể thấy ngay Điểm rủi ro tổng hợp CRS, nguồn phát hiện dị biệt (từ Isolation Forest, Autoencoder hay CSDL ISSN) và chi tiết hành vi vi phạm.*
> - *Cán bộ có đầy đủ công cụ để chuyển trạng thái hồ sơ kèm ghi chú phản hồi cho giảng viên.*
> - *Toàn bộ thao tác đều được ghi lại vào bảng **Lưu vết kiểm toán (Audit Trail)** với dấu thời gian và địa chỉ IP chính xác, đảm bảo tính khách quan và minh bạch tối đa."*

---

### SLIDE 15: HIỆN THỰC: TRUNG TÂM AI & SO SÁNH HIỆU NĂNG MÔ HÌNH
- **Người trình bày:** Nguyễn Thành Tài
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** Demo màn hình Trung tâm AI quản trị và đối sánh mô hình (Hình 4.4).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Giao diện tại Hình 4.4 là **Trung tâm AI & Đánh giá mô hình**:*
> - *Tại đây, quản trị viên có thể nhập trực tiếp một đoạn văn bản tóm tắt bất kỳ để thực nghiệm so sánh song song kết quả dự đoán giữa PhoBERT và LinearSVC.*
> - *Hệ thống hiển thị trực quan Ma trận nhầm lẫn (Confusion Matrix), các chỉ số Precision, Recall, F1 và thời gian suy luận thực tế.*
> - *Quan trọng hơn, hệ thống hỗ trợ cơ chế **Human-in-the-loop**: Cho phép chuyên viên sửa lại nhãn dự đoán đúng, dữ liệu phản hồi sẽ được lưu vào CSDL để tái huấn luyện mô hình định kỳ, giúp hệ thống ngày càng thông minh hơn."*

---

### SLIDE 16: TẬP DỮ LIỆU THỰC NGHIỆM & MÔI TRƯỜNG KIỂM CHUẨN
- **Người trình bày:** Nguyễn Thành Tài
- **Thời lượng:** ~50 giây
- **Nội dung trọng tâm:** Quy mô Bảng 5.1 (240 mẫu học máy), bộ kiểm thử 35 hồ sơ HUIT và cấu hình phần cứng thử nghiệm.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Bước sang Phần 6: Thử nghiệm và đánh giá, nhóm đã xây dựng tập dữ liệu thực nghiệm gồm **240 mẫu hồ sơ khoa học chuẩn hóa** theo phân bố tại Bảng 5.1:*
> - *Dữ liệu bao quát 5 lĩnh vực chuyên môn: CNTT (24.17%), Thực phẩm (21.67%), Hóa học (20.00%), Điện tử (18.33%) và Kinh tế (15.83%).*
> - *Gồm 140 bài báo khoa học, 68 đề tài NCKH và 32 sáng chế/giải pháp hữu ích.*
> - *Để kiểm chuẩn khách quan, nhóm thu thập thêm **35 hồ sơ thực tế độc lập** từ các Khoa/Viện HUIT niên giám 2024–2026 hoàn toàn không nằm trong tập huấn luyện.*
> - *Môi trường thực nghiệm được thực hiện trên máy trạm trang bị CPU Intel Core i7-12700H, RAM 16GB và card đồ họa NVIDIA GeForce RTX 3050 Laptop 4GB GDDR6."*

---

### SLIDE 17: KẾT QUẢ ĐỐI SÁNH HIỆU NĂNG: PHOBERT VS. LINEARSVC
- **Người trình bày:** Nguyễn Thành Tài
- **Thời lượng:** ~60 giây
- **Nội dung trọng tâm:** Phân tích Bảng 5.2 và Hình 5.1 biểu đồ so sánh F1-score và thời gian xử lý.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Quý Thầy Cô, Bảng 5.2 và Biểu đồ Hình 5.1 thể hiện kết quả đối chuẩn hiệu năng trực tiếp trên bộ dữ liệu kiểm thử độc lập:*
> - *Về **Độ chính xác (Precision)** Lĩnh vực: PhoBERT đạt **90.91%**, vượt trội hơn LinearSVC (+6.21%).*
> - *Về **Độ bao phủ (Recall)** Lĩnh vực: PhoBERT đạt **90.00%**, cao hơn LinearSVC (+8.33%).*
> - *Về **Macro F1-score**: Mô hình đề xuất PhoBERT đạt **89.92%**, vượt trội hơn 7.66% so với mức 82.26% của mô hình SVM Baseline.*
> - *Về phân loại Loại công trình: PhoBERT đạt độ chính xác **94.28%** so với 88.57% của SVM.*
> - *Về thời gian suy luận: Dù SVM siêu nhanh ở mức 0.015s, nhưng thời gian xử lý **0.1978 giây** (dưới 0.2 giây) của PhoBERT là hoàn toàn tức thời và đáp ứng hoàn hảo yêu cầu thực tế của người dùng."*

- **💡 Mẹo trình bày:** Chỉ vào cột Delta chênh lệch: `+7.66% F1` và khẳng định đây là minh chứng cho sự ưu việt của PhoBERT.

---

### SLIDE 18: 5 LÝ DO KHOA HỌC LỰA CHỌN PHOBERT LÀM MÔ HÌNH CHÍNH
- **Người trình bày:** Nguyễn Thành Tài
- **Thời lượng:** ~60 giây
- **Nội dung trọng tâm:** 5 Luận cứ khoa học giải thích vì sao chọn PhoBERT cho hệ thống triển khai thực tế.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Từ kết quả thực nghiệm, nhóm đúc kết **5 lý do khoa học** khẳng định tính đúng đắn khi lựa chọn PhoBERT làm mô hình sản xuất chính:*
> 1. *Khả năng **hiểu ngữ cảnh hai chiều**: Không bị hạn chế bởi giả định độc lập từ như mô hình túi từ truyền thống.*
> 2. *Được tối ưu riêng cho **ngữ pháp tiếng Việt**: Xử lý hoàn hảo hiện tượng từ ghép đa âm tiết thông qua thuật toán phân đoạn từ PyVi và Byte-Pair Encoding.*
> 3. *Khả năng **xử lý hồ sơ liên ngành xuất sắc**: Giảm tới 62.5% tỷ lệ nhầm lẫn ở các công trình khoa học giao thoa nhiều chuyên ngành.*
> 4. *Cơ chế **Attention gán trọng số thông minh**: Tự động nhận diện và tập trung vào các từ khóa học thuật mang tính phân biệt cao.*
> 5. *Kiến trúc **Multi-task tối ưu tài nguyên**: Cho phép đồng thời dự đoán cả Lĩnh vực và Loại hình chỉ trong 1 lần suy luận duy nhất."*

---

### SLIDE 19: KẾT QUẢ THỰC NGHIỆM: PHÁT HIỆN BẤT THƯỜNG & ĐIỀN KHUYẾT THIẾU
- **Người trình bày:** Lê Thanh Phong
- **Thời lượng:** ~60 giây
- **Nội dung trọng tâm:** Bảng 5.4, 5.5 (Tỷ lệ phát hiện dị biệt 98.1%) và hiệu năng Tự động điền khuyết thiếu 91.43%.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Tiếp theo, em xin báo cáo kết quả kiểm chuẩn phân hệ Phát hiện bất thường tại Bảng 5.4:*
> - *Trên tập kiểm thử 53 ca vi phạm thực tế, hệ thống đã phát hiện chính xác **52/53 ca, đạt tỷ lệ phát hiện chung 98.1%**.*
> - *Đặc biệt, hệ thống đạt tỷ lệ phát hiện tuyệt đối **100.0%** đối với các trường hợp xuất bản trên tạp chí săn mồi, trùng lặp tiêu đề bằng Cosine TF-IDF, thiếu tệp minh chứng và xung đột mạng lưới đồng tác giả.*
> - *Đối với các dị biệt phức tạp về kinh phí và thời gian nghiên cứu, sự kết hợp giữa Isolation Forest và Deep Autoencoder phát hiện chính xác 19/20 ca (95.0%).*
> - *Về hiệu năng **Tự động điền khuyết thiếu**: Thử nghiệm trên 35 hồ sơ bị khuyết các trường dữ liệu, hệ thống tự động điền đúng 32/35 hồ sơ, đạt độ chính xác **91.43%**, giúp giảm thiểu tối đa sai sót nhập liệu của giảng viên."*

- **💡 Mẹo trình bày:** Nhấn mạnh các chỉ số 100% đối với tạp chí săn mồi và xung đột hội đồng – đây là 2 yếu tố Hội đồng rất quan tâm.

---

### SLIDE 20: CẢI THIỆN QUY TRÌNH NGHIỆP VỤ & KHẢO SÁT TRẢI NGHIỆM SUS
- **Người trình bày:** Lê Thanh Phong
- **Thời lượng:** ~50 giây
- **Nội dung trọng tâm:** Bảng 5.3 (Nhanh gấp 682 lần) và Điểm số khảo sát SUS 86.5/100 (Hạng A - Excellent).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Thầy Cô, khi so sánh trực tiếp với quy trình thủ công truyền thống tại Bảng 5.3:*
> - *Thời gian thẩm định trung bình mỗi hồ sơ giảm từ 135 giây (~2.25 phút) xuống chỉ còn 0.1978 giây – **rút ngắn thời gian xử lý nhanh gấp 682.7 lần**.*
> - *Macro F1 tăng từ 73.94% lên 89.92% (**tăng vượt bậc +15.98%**).*
> - *Tỷ lệ phân loại nhầm liên ngành giảm mạnh từ 26.67% xuống chỉ còn 10.0%.*
> 
> *Đặc biệt, nhóm đã tiến hành khảo sát mức độ hài lòng người dùng độc lập theo thang đo chuẩn hóa quốc tế **SUS (System Usability Scale)** trên 25 cán bộ, giảng viên và lãnh đạo HUIT.*
> *Kết quả khảo sát đạt **86.5 trên thang điểm 100** – xếp hạng A ở cấp độ Xuất sắc (Excellent). Cán bộ QLKH phản hồi hệ thống đã giải tỏa hơn 80% áp lực rà soát thủ công trong các đợt cao điểm."*

---

### SLIDE 21: PHÂN CÔNG NHIỆM VỤ & ĐÓNG GÓP CỦA CÁC THÀNH VIÊN
- **Người trình bày:** Nguyễn Thành Phát (Nhóm trưởng)
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** Báo cáo đóng góp cụ thể của 3 thành viên tương ứng 3 vai trò Admin, CanBo, TacGia.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Hội đồng, để hoàn thành đề tài, cả 3 thành viên trong nhóm đã phân công công việc cụ thể, gắn liền với 3 vai trò nghiệp vụ của hệ thống:*
> - *Bạn **Nguyễn Thành Phát** (Nhóm trưởng – đóng vai Admin): Chịu trách nhiệm khảo sát nghiệp vụ, thiết kế kiến trúc 3 tầng, thiết kế CSDL 3NF, lập trình phân hệ Quản lý tài khoản RBAC, 04 danh mục chuẩn hóa và Dashboard KPI.*
> - *Bạn **Lê Thanh Phong** (Thành viên – đóng vai CanBo): Phụ trách nghiên cứu và lập trình Pipeline Phát hiện bất thường đa tầng (Isolation Forest, Deep Autoencoder, NetworkX), công thức CRS, quy trình thẩm định 5 bước và Audit Log.*
> - *Bạn **Nguyễn Thành Tài** (Thành viên – đóng vai TacGia): Chịu trách nhiệm thu thập, gán nhãn 240 mẫu dữ liệu, huấn luyện tinh chỉnh mô hình PhoBERT và SVM, xây dựng phân hệ Khai báo với Live AI Preview 350ms.*
> 
> *Sự phối hợp chặt chẽ này đã giúp nhóm hoàn thành 100% các khối lượng công việc đúng tiến độ."*

---

### SLIDE 22: KẾT LUẬN & NHỮNG ĐÓNG GÓP CHÍNH CỦA ĐỀ TÀI
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** 4 Đóng góp cốt lõi của khóa luận và khẳng định tính sẵn sàng chuyển giao.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Tóm lại, đề tài đã hoàn thành xuất sắc toàn bộ mục tiêu đề ra với **4 đóng góp cốt lõi** sau:*
> 1. *Thứ nhất: Là giải pháp AI toàn diện tiên phong ứng dụng kết hợp giữa mô hình ngôn ngữ sâu PhoBERT và các kỹ thuật phát hiện bất thường trong quản lý KH&CN đại học.*
> 2. *Thứ hai: Đột phá vượt bậc về tốc độ và độ chính xác – rút ngắn 682 lần thời gian xử lý, đạt Macro F1 89.92% và tỷ lệ phát hiện dị biệt 98.1%.*
> 3. *Thứ ba: Chuẩn hóa quy trình 5 bước minh bạch, loại bỏ cảm tính và ngăn ngừa tuyệt đối các nguy cơ gian lận học thuật.*
> 4. *Thứ tư: Xây dựng thành công sản phẩm phần mềm hoàn chỉnh, giao diện thân thiện đạt điểm SUS 86.5/100, hoàn toàn sẵn sàng để chuyển giao thử nghiệm vào thực tế tại trường Đại học Công Thương TP. Hồ Chí Minh."*

---

### SLIDE 23: HẠN CHẾ CÒN TỒN TẠI & HƯỚNG PHÁT TRIỂN TIẾP THEO
- **Người trình bày:** Nguyễn Thành Phát
- **Thời lượng:** ~45 giây
- **Nội dung trọng tâm:** Nhìn nhận khách quan 3 hạn chế và đề xuất 3 hướng mở rộng (LLM, Scopus API, Mobile App).

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Bên cạnh các kết quả đạt được, nhóm cũng thẳng thắn nhìn nhận một số hạn chế còn tồn tại:*
> - *Quy mô tập dữ liệu mới đạt 240 mẫu do tính chất bảo mật hồ sơ khoa học.*
> - *Hệ thống chưa tích hợp OCR quang học để trích xuất chữ tự động từ các file scan chất lượng thấp.*
> - *Kiến trúc hiện tại là dạng đơn khối Monolithic.*
> 
> *Từ những hạn chế đó, nhóm định hướng 3 bước phát triển tiếp theo:*
> 1. *Tích hợp mô hình sinh học tăng cường (LLM như Llama 3 / Gemma) để tự động tóm tắt toàn văn bài báo khoa học.*
> 2. *Kết nối liên thông API trực tiếp với các cơ sở dữ liệu quốc tế như Scopus, Web of Science và Cổng thông tin KH&CN Quốc gia.*
> 3. *Phát triển ứng dụng Mobile App trên Flutter/React Native để giảng viên nhận thông báo và theo dõi tiến độ xét duyệt mọi lúc mọi nơi."*

---

### SLIDE 24: LỜI CẢM ƠN & PHIÊN HỎI ĐÁP (Q&A)
- **Người trình bày:** Cả 3 sinh viên (Phát đại diện phát biểu)
- **Thời lượng:** ~30 giây
- **Nội dung trọng tâm:** Tri ân GVHD ThS. Bùi Công Danh, cảm ơn Hội đồng và chuyển sang phiên hỏi đáp.

> **🗣️ LỜI THOẠI THUYẾT TRÌNH:**
> 
> *"Kính thưa Quý Thầy Cô trong Hội đồng!*
> 
> *Để có được kết quả nghiên cứu ngày hôm nay, nhóm chúng em xin được bày tỏ lòng biết ơn sâu sắc nhất tới **ThS. Bùi Công Danh** – Giảng viên hướng dẫn, Thầy đã luôn định hướng khoa học, tận tình chỉ bảo và động viên chúng em trong suốt thời gian qua.*
> 
> *Nhóm cũng xin trân trọng cảm ơn Ban Giám hiệu, Ban Chủ nhiệm Khoa Công nghệ Thông tin cùng Quý Thầy Cô trong Hội đồng chấm Khóa luận đã dành thời gian quý báu để lắng nghe phần báo cáo của nhóm.*
> 
> *Chúng em rất mong nhận được những ý kiến nhận xét, đóng góp quý báu từ Thầy Cô để đề tài được hoàn thiện hơn nữa.*
> 
> *Nhóm chúng em xin trân trọng cảm ơn và xin sẵn sàng lắng nghe các câu hỏi từ Quý Thầy Cô trong Hội đồng!"*

- **💡 Mẹo trình bày:** Cả 3 thành viên đứng nghiêm trang, cúi đầu chào cảm ơn Hội đồng và mở sổ tay chuẩn bị ghi nhận câu hỏi.

---

## 🏆 KINH NGHIỆM TRẢ LỜI CÁC CÂU HỎI THƯỜNG GẶP CỦA HỘI ĐỒNG (Q&A TIPS)

1. **Câu hỏi: Tại sao không dùng TF-IDF + SVM cho nhẹ mà phải dùng mô hình nặng như PhoBERT?**
   - *Gợi ý trả lời:* SVM nhanh (0.015s) nhưng F1 chỉ đạt 82.26% và tỷ lệ nhầm lẫn liên ngành lên tới 26.67% do mất ngữ cảnh thứ tự từ. Trong khi đó, PhoBERT đạt F1 89.92%, giảm 62.5% tỷ lệ nhầm lẫn liên ngành. Thời gian suy luận của PhoBERT là 0.1978s (dưới 0.2s), hoàn toàn nằm trong ngưỡng phản hồi thời gian thực của người dùng web.

2. **Câu hỏi: Tập dữ liệu 240 mẫu có quá nhỏ để fine-tuning PhoBERT không?**
   - *Gợi ý trả lời:* PhoBERT đã được tiền huấn luyện trên 20GB văn bản tiếng Việt (~3 tỷ từ), đã nắm vững cấu trúc ngữ pháp và biểu diễn ngữ nghĩa. Do đó, kỹ thuật Transfer Learning cho phép mô hình đạt độ chính xác cao chỉ với vài trăm mẫu gán nhãn chất lượng cao cho từng miền chuyên ngành cụ thể.

3. **Câu hỏi: Cơ chế phát hiện tạp chí săn mồi hoạt động thế nào?**
   - *Gợi ý trả lời:* Hệ thống xây dựng cơ sở dữ liệu `issn_journals` chuẩn hóa dựa trên Danh mục Beall's List cập nhật và CSDL Scopus/WoS. Khi người dùng nhập ISSN hoặc tiêu đề, hệ thống so khớp mã số chuẩn quốc tế và cờ `is_predatory` để đưa ra cảnh báo đỏ ngay lập tức.
