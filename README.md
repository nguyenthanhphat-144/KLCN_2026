# Hệ thống Quản lý Hồ sơ Khoa học Công nghệ — Tích hợp AI

**Khóa luận tốt nghiệp — Mã đề tài CNTT-KLCN001**  
Trường Đại học Công Thương TP.HCM (HUIT)  
Giảng viên hướng dẫn: **ThS. Bùi Công Danh**

---

## Giới thiệu

Hệ thống web hỗ trợ quản lý hồ sơ khoa học công nghệ, tích hợp:

- **Phân loại tự động** lĩnh vực & nhóm công trình bằng PhoBERT và TF-IDF + SVM
- **Phát hiện bất thường** đa tầng bằng đồ thị tri thức NetworkX, Isolation Forest và Deep Autoencoder
- **Phân quyền RBAC** 3 vai trò: Admin, Cán bộ, Tác giả
- **Quy trình xét duyệt** 5 trạng thái với log kiểm toán đầy đủ

---

## Cài đặt & Khởi chạy

Xem chi tiết tại [HUONG_DAN_CAI_DAT.md](HUONG_DAN_CAI_DAT.md), hoặc chạy nhanh:

```
install.bat        ← Cài đặt tự động (1 lần)
run.bat            ← Khởi chạy server
```

Truy cập: **http://127.0.0.1:5000**

---

## Tài khoản demo

| Vai trò | Email | Mật khẩu |
|--------|-------|----------|
| Admin | `admin@uni.edu.vn` | `Admin@123` |
| Cán bộ | `canbo@uni.edu.vn` | `CanBo@123` |
| Tác giả | `tacgia@uni.edu.vn` | `TacGia@123` |

---

## Công nghệ sử dụng

| Tầng | Công nghệ |
|------|----------|
| Frontend | HTML5, Bootstrap 5, Chart.js, Jinja2 |
| Backend | Python Flask, SQLAlchemy |
| AI / ML | PhoBERT (PyTorch), TF-IDF + SVM (Scikit-learn) |
| Phát hiện bất thường | NetworkX, Isolation Forest, Deep Autoencoder |
| CSDL | SQLite 3 (10 bảng, chuẩn hóa 3NF) |
| Báo cáo | ReportLab (PDF), OpenPyXL (Excel) |

---

## Cấu trúc thư mục

```
KLTN_2026/
│
├── app.py                      ← Ứng dụng web Flask (RBAC, routing, API)
├── ai_engine.py                ← Pipeline AI: phân loại & phát hiện bất thường
├── database.py                 ← Khởi tạo & thao tác CSDL (10 bảng)
├── db_config.py                ← Cấu hình tham số & trọng số rủi ro
├── model_benchmark.py          ← Đối sánh hiệu năng PhoBERT vs SVM
├── phobert_finetune.py         ← Fine-tune PhoBERT đa nhiệm
├── reporting_service.py        ← Xuất báo cáo Excel & PDF
│
├── khcn_system.db              ← CSDL SQLite (có sẵn dữ liệu mẫu)
├── requirements.txt            ← Danh sách 14 thư viện Python
│
├── templates/                  ← 11 trang giao diện HTML (Jinja2)
├── static/                     ← CSS, JS, Bootstrap 5, Chart.js (offline)
├── uploads/                    ← Lưu trữ file minh chứng PDF
│
├── models/                     ← Trọng số AI đã huấn luyện
│   ├── phobert_khcn/           ←   PhoBERT classifier (55 MB)
│   └── tfidf_svm/              ←   TF-IDF + SVM pipeline
│
├── sql/                        ← Script SQL cho 3 hệ quản trị
│   ├── 01_SQLServer_SSMS_Database.sql
│   ├── 02_MySQL_Workbench_XAMPP_Database.sql
│   └── 03_SQLite_DBBrowser_Database.sql
│
├── scripts/                    ← Kiểm thử & tiện ích
│   ├── run_all_tests.py        ←   Chạy toàn bộ 7 bộ test
│   ├── test_*.py               ←   7 bộ test từng phân hệ
│   ├── import_mau_nhap_lieu.py ←   Nạp dữ liệu từ Excel
│   └── archive/                ←   Script cũ (lưu trữ)
│
├── docs/                       ← Tài liệu & dữ liệu thực nghiệm
│   ├── De_Cuong_Nhiem_Vu_Khoa_Luan.pdf
│   ├── Mo_Ta_Nghiep_Vu.docx
│   ├── Tap_Du_Lieu_Huan_Luyen.xlsx
│   ├── Mau_Nhap_Lieu_HoSo_KHCN.xlsx
│   ├── Ket_Qua_Thuc_Nghiem_*.json
│   └── backups/                ←   Bản sao lưu CSDL & sơ đồ
│
├── diagrams/                   ← 6 sơ đồ thiết kế (.drawio)
├── images/                     ← Hình ảnh trong báo cáo
│
├── install.bat                 ← Script cài đặt tự động
├── run.bat                     ← Script khởi chạy nhanh
├── HUONG_DAN_CAI_DAT.md        ← Hướng dẫn cài đặt chi tiết
├── HUONG_DAN_KIEM_THU.md       ← Hướng dẫn kiểm thử
└── BAO_CAO_CAP_NHAT_HE_THONG.md ← Nhật ký cập nhật hệ thống
```

---

## Kiểm thử

Xem chi tiết tại [HUONG_DAN_KIEM_THU.md](HUONG_DAN_KIEM_THU.md), hoặc chạy nhanh:

```
venv\Scripts\activate
python scripts/run_all_tests.py
```

Kết quả: **7/7 PASS (100%)**

| Mã | Nội dung | Kết quả |
|----|---------|---------|
| TEST-1 | Toàn vẹn CSDL | PASS |
| TEST-2 | Pipeline AI | PASS |
| TEST-3 | Xuất báo cáo Excel & PDF | PASS |
| TEST-4 | Phân quyền RBAC | PASS |
| TEST-5 | Quy trình xét duyệt 5 bước | PASS |
| TEST-6 | Tìm kiếm & bộ lọc | PASS |
| TEST-7 | PhoBERT pipeline | PASS |

---

*Khóa luận tốt nghiệp — Ngành Công nghệ Thông tin — HUIT — 2026*
