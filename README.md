# HỆ THỐNG HỖ TRỢ QUẢN LÝ HỒ SƠ KHOA HỌC CÔNG NGHỆ BẰNG PHƯƠNG PHÁP PHÂN LOẠI TỰ ĐỘNG VÀ PHÁT HIỆN BẤT THƯỜNG (CNTT-KLCN001)

Dự án Khóa luận Tốt nghiệp Đại học Công Thương TP. Hồ Chí Minh (HUIT), triển khai theo đề cương chính thức **`CNTT-KLCN001_BuiCongDanh`** dưới sự hướng dẫn của **ThS. Bùi Công Danh**. Hệ thống tích hợp phân loại tự động đa mục tiêu (**Lĩnh vực** & **Nhóm công trình**) bằng mô hình ngôn ngữ tiếng Việt `VinAI PhoBERT-base` (PyTorch) đối sánh với `TF-IDF + LinearSVC`, kết hợp phát hiện bất thường và tính điểm rủi ro đa tầng bằng đồ thị tri thức `NetworkX`, thuật toán rừng cô lập `Isolation Forest` và mạng nơ-ron nén phi tuyến `Deep Autoencoder`.

---

## 📁 Cấu trúc Thư mục Dự án Chuẩn mực

Thư mục dự án được cấu trúc logic, phân định rõ ràng giữa mã nguồn ứng dụng, tài liệu học thuật, sơ đồ thiết kế và kịch bản kiểm thử:

```text
d:\Aziel\KLTN_2026\
├── app.py                      # [Flask Web Core] Máy chủ web, định tuyến API, kiểm soát phiên và phân quyền RBAC
├── ai_engine.py                # [AI Inference Engine] Pipeline PhoBERT, SVM, Isolation Forest, Autoencoder, NetworkX
├── database.py                 # [Database Access] Cấu hình SQLAlchemy, kết nối SQLite và 10 bảng chuẩn hóa 3NF
├── db_config.py                # [Configuration] Cấu hình tham số môi trường, trọng số rủi ro và đường dẫn
├── model_benchmark.py          # [AI Benchmark] Module đo đạc và đối sánh hiệu năng độc lập (F1, Accuracy, Latency)
├── phobert_finetune.py         # [PyTorch Training] Fine-tune VinAI PhoBERT đa nhiệm (đóng băng tầng dưới, tune 2 tầng trên)
├── reporting_service.py        # [Report Generator] Xuất báo cáo thống kê định dạng Excel (.xlsx) và PDF hành chính
├── khcn_system.db              # [Active Database] CSDL SQLite 3 chuẩn 3NF (10 bảng quan hệ, dữ liệu thực nghiệm 240 hồ sơ)
├── Bao_Cao_Khoa_Luan.docx       # [Báo cáo Khóa luận] Bản tài liệu Word hoàn chỉnh, cập nhật hình ảnh học thuật đơn sắc
├── requirements.txt            # [Dependencies] Danh mục thư viện Python (Flask, PyTorch, Transformers, Scikit-learn...)
├── README.md                   # [Overview] Tài liệu hướng dẫn cài đặt và tổng quan dự án
├── HUONG_DAN_KIEM_THU.md       # [Testing Guide] Hướng dẫn chạy các kịch bản kiểm thử tự động
├── BAO_CAO_CAP_NHAT_HE_THONG.md# [Changelog] Nhật ký nâng cấp tính năng hệ thống
│
├── docs/                       # [Hồ sơ Tài liệu Khóa luận & Dữ liệu Thực nghiệm]
│   ├── CNTT-KLCN001_BuiCongDanh.docx    # Báo cáo khóa luận chính thức theo mã đề tài (Word)
│   ├── CNTT-KLCN001_BuiCongDanh.pdf     # Bản xuất PDF hoàn chỉnh của báo cáo khóa luận
│   ├── De_Cuong_Nhiem_Vu_Khoa_Luan.pdf # Bản đề cương và nhiệm vụ khóa luận ban đầu
│   ├── Mo_Ta_Nghiep_Vu.docx             # Bản đặc tả mô tả nghiệp vụ ban đầu
│   ├── Ket_Qua_Thuc_Nghiem_So_Sanh_2_Mo_Hinh.json # Kết quả benchmark đo thực tế giữa PhoBERT, SVM và Thủ công
│   ├── Mau_Nhap_Lieu_HoSo_KHCN.xlsx     # Biểu mẫu nhập liệu Excel chuẩn hóa
│   ├── Tap_Du_Lieu_Huan_Luyen_Chuan_12Truong.xlsx # Bộ dữ liệu 240 mẫu chuẩn hóa 13 trường (Train 180 / Test 60)
│   └── backups/                         # Bản sao lưu CSDL trước khi nhập liệu và sao lưu sơ đồ
│
├── diagrams/                   # [Hệ thống Sơ đồ Kiến trúc & Thiết kế (.drawio)]
│   ├── 01_UseCase_NghiepVu_TongQuan.drawio          # Sơ đồ Use-Case nghiệp vụ tổng quan 3 vai trò
│   ├── 02_UseCase_HeThong_ChiTiet.drawio            # Sơ đồ Use-Case phân rã chi tiết các ca sử dụng
│   ├── 03_Analysis_Class_Diagram_BCE.drawio         # Sơ đồ lớp phân tích Boundary - Control - Entity
│   ├── 04_ERD_CoSoDuLieu_VatLy.drawio               # Sơ đồ quan hệ thực thể (ERD) 10 bảng CSDL
│   ├── 05_Wireframe_GiaoDien_HeThong.drawio         # Bản vẽ Wireframe các màn hình cốt lõi
│   └── 06_KienTruc_AI_PhanLoai_Va_BatThuong.drawio  # Sơ đồ kiến trúc Pipeline AI và phát hiện bất thường
│
├── images/                     # [Hình ảnh & Biểu đồ Khoa học chèn trong Báo cáo]
│   ├── hinh_usecase.png               # Hình 2.1: Sơ đồ Use-Case tổng quát (Academic Monochrome)
│   ├── hinh1_quytrinh_5buoc.png       # Hình 2.2: Quy trình nghiệp vụ 5 bước xét duyệt hồ sơ
│   ├── hinh_bce.png                   # Hình 2.3: Sơ đồ lớp phân tích BCE
│   ├── hinh3_kientruc_he_thong.png    # Hình 3.1: Kiến trúc phân tầng 3-Tier của hệ thống
│   ├── hinh_erd.png                   # Hình 3.2: Sơ đồ ERD cơ sở dữ liệu vật lý (10 bảng)
│   ├── hinh2_kientruc_ai_pipeline.png # Hình 3.3: Kiến trúc Pipeline AI (PhoBERT vs LinearSVC)
│   ├── hinh2_phat_hien_bat_thuong.png # Hình 3.4: Sơ đồ phát hiện bất thường đa tầng & Điểm rủi ro
│   ├── hinh4_dashboard_overview.jpg   # Hình 4.1: Giao diện Bảng điều khiển Tổng quan (KPI 7 thẻ)
│   ├── hinh4_hoso_form_ai.jpg         # Hình 4.2: Giao diện Kê khai hồ sơ & Gợi ý Live AI
│   ├── hinh4_hoso_detail_review.jpg   # Hình 4.3: Giao diện Thẩm định hồ sơ 5 bước
│   ├── hinh4_ai_center.jpg            # Hình 4.4: Giao diện Trung tâm AI & Kiểm định mô hình
│   ├── hinh5_danhgia_hieunang.png     # Hình 5.1: Biểu đồ cột đối sánh hiệu năng thực nghiệm
│   ├── hinh1_hien_trang_thu_cong.png  # Hình 1.1: Quy trình rà soát thủ công truyền thống
│   └── logo_huit.png                  # Logo Trường Đại học Công Thương TP. HCM
│
├── models/                     # [Trọng số và Checkpoints Mô hình AI]
│   ├── phobert_khcn/           # Checkpoint PyTorch đã fine-tune (phobert_classifier.pt)
│   └── tfidf_svm/              # Pipeline Scikit-learn đã huấn luyện (svm_pipeline.joblib)
│
├── sql/                        # [Kịch bản CSDL Quan hệ Đa Nền tảng]
│   ├── 01_SQLServer_SSMS_Database.sql         # Script tạo CSDL cho Microsoft SQL Server
│   ├── 02_MySQL_Workbench_XAMPP_Database.sql   # Script tạo CSDL cho MySQL / MariaDB (XAMPP)
│   └── 03_SQLite_DBBrowser_Database.sql        # Script tạo CSDL cho SQLite (DB Browser)
│
├── templates/                  # [Giao diện Web HTML5 - Jinja2 Templates (13 views)]
├── static/                     # [Tài nguyên tĩnh: CSS, JavaScript, Fonts, Bootstrap 5]
├── uploads/                    # [Thư mục lưu trữ an toàn tệp minh chứng số PDF tải lên]
│
└── scripts/                    # [Bộ công cụ Kịch bản Tự động hóa & Kiểm thử Toàn diện]
    ├── generate_report_diagrams.py     # Tự động vẽ 8 sơ đồ học thuật đơn sắc chất lượng cao
    ├── generate_bao_cao_khoa_luan.py   # Kịch bản sinh khung báo cáo Word tự động
    ├── report_chapters.py              # Module điều phối nội dung các chương báo cáo
    ├── report_chuong1.py .. chuong5.py # Chi tiết nội dung 5 chương lý thuyết và thực nghiệm
    ├── report_closing.py               # Kết luận, hướng phát triển và tài liệu tham khảo
    ├── run_all_tests.py                # Chạy toàn bộ 7 bộ kiểm thử hệ thống tự động
    ├── test_*.py                       # Kiểm thử đơn vị từng phân hệ (CSDL, AI, RBAC, Báo cáo...)
    ├── import_mau_nhap_lieu.py         # Nạp dữ liệu hồ sơ chuẩn từ Excel vào CSDL SQLite
    └── archive/                        # Lưu trữ các script thăm dò và xử lý dữ liệu trước đây
```

---

## 🚀 Hướng dẫn Khởi chạy Ứng dụng

```powershell
# 1. Cài đặt các thư viện phụ thuộc
pip install -r requirements.txt

# 2. Khởi chạy máy chủ Web Flask
python app.py
```

Truy cập ứng dụng tại trình duyệt: **`http://127.0.0.1:5000`**

### 🔑 Tài khoản Mẫu Phân quyền RBAC (HUIT Research):
- **Quản trị viên (Admin):** `admin@uni.edu.vn` / `Admin@123` (Nguyễn Thành Phát)
- **Cán bộ xét duyệt (CanBo):** `canbo@uni.edu.vn` / `CanBo@123` (Lê Thanh Phong)
- **Tác giả / Giảng viên (TacGia):** `tacgia@uni.edu.vn` / `TacGia@123` (Nguyễn Thành Tài)

---

## 🧪 Kiểm thử Hệ thống Tự động

Để kiểm tra toàn diện tính toàn vẹn CSDL, pipeline AI và các phân hệ:

```powershell
python scripts/run_all_tests.py
```
*(Đã đạt 7/7 bộ kiểm thử - 100% PASS)*
