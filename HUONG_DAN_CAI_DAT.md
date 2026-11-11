# Hướng dẫn Cài đặt & Chạy Hệ thống

**Hệ thống Quản lý Hồ sơ Khoa học Công nghệ — Tích hợp AI**  
Trường Đại học Công Thương TP.HCM (HUIT)

---

## Yêu cầu hệ thống

| Thành phần | Yêu cầu tối thiểu |
|-----------|-------------------|
| Hệ điều hành | Windows 10/11 (64-bit) |
| Python | 3.10 trở lên |
| RAM | 4 GB (khuyến nghị 8 GB nếu dùng PhoBERT) |
| Dung lượng | ~500 MB (bao gồm thư viện + trọng số AI) |
| Trình duyệt | Chrome, Edge, hoặc Firefox (phiên bản mới) |

---

## Cài đặt nhanh (1 lệnh)

```
install.bat
```

Script sẽ tự động: tạo môi trường ảo → cài thư viện → kiểm tra CSDL.

---

## Cài đặt thủ công (từng bước)

### Bước 1 — Kiểm tra Python

Mở **Command Prompt** hoặc **PowerShell**, gõ:

```
python --version
```

Kết quả mong đợi: `Python 3.10.x` trở lên.  
Nếu chưa có, tải tại: https://www.python.org/downloads/

> **Lưu ý:** Khi cài Python, nhớ chọn **"Add Python to PATH"**.

### Bước 2 — Tạo môi trường ảo

```
cd KLTN_2026
python -m venv venv
```

### Bước 3 — Kích hoạt môi trường ảo

```
venv\Scripts\activate
```

Khi thành công, dấu nhắc sẽ hiện `(venv)` ở đầu dòng.

### Bước 4 — Cài đặt thư viện

```
pip install -r requirements.txt
```

Danh sách 14 thư viện sẽ được cài:

| Thư viện | Công dụng |
|---------|----------|
| Flask, Werkzeug, Jinja2 | Web framework |
| torch, transformers | Mô hình PhoBERT |
| scikit-learn, joblib | Mô hình SVM |
| numpy, pandas | Xử lý dữ liệu |
| networkx | Đồ thị tri thức (phát hiện bất thường) |
| pyvi | Tách từ tiếng Việt |
| openpyxl | Xuất báo cáo Excel |
| reportlab | Xuất báo cáo PDF |
| python-docx | Đọc file Word |

### Bước 5 — Chạy chương trình

```
python app.py
```

Kết quả:

```
 * Running on http://127.0.0.1:5000
```

Mở trình duyệt, truy cập: **http://127.0.0.1:5000**

---

## Khởi chạy nhanh (sau khi đã cài đặt)

```
run.bat
```

Hoặc thủ công:

```
venv\Scripts\activate
python app.py
```

---

## Tài khoản đăng nhập

Hệ thống có sẵn **3 nhóm tài khoản** với vai trò khác nhau:

| Vai trò | Email | Mật khẩu | Quyền hạn |
|--------|-------|----------|----------|
| **Admin** | `admin@uni.edu.vn` | `Admin@123` | Toàn quyền quản trị |
| **Cán bộ** | `canbo@uni.edu.vn` | `CanBo@123` | Xét duyệt hồ sơ |
| **Tác giả** | `tacgia@uni.edu.vn` | `TacGia@123` | Kê khai hồ sơ NCKH |

---

## Cấu trúc thư mục

```
KLTN_2026/
├── app.py                  ← Ứng dụng web chính (Flask)
├── ai_engine.py            ← Module AI: phân loại & phát hiện bất thường
├── database.py             ← Khởi tạo & thao tác CSDL
├── db_config.py            ← Cấu hình kết nối CSDL
├── model_benchmark.py      ← Đối sánh mô hình AI
├── requirements.txt        ← Danh sách thư viện
├── khcn_system.db          ← CSDL SQLite (có sẵn dữ liệu mẫu)
│
├── models/                 ← Trọng số AI đã huấn luyện
│   ├── phobert_khcn/       ←   PhoBERT classifier (55 MB)
│   └── tfidf_svm/          ←   TF-IDF + SVM pipeline
│
├── templates/              ← Giao diện HTML (11 trang)
├── static/                 ← CSS, JS, thư viện frontend
├── sql/                    ← Script SQL cho 3 hệ quản trị DB
├── scripts/                ← Script kiểm thử & tiện ích
├── docs/                   ← Tài liệu, dataset, kết quả thực nghiệm
├── diagrams/               ← Sơ đồ thiết kế (.drawio)
└── images/                 ← Hình ảnh trong báo cáo
```

---

## Xử lý sự cố

| Lỗi | Nguyên nhân | Cách khắc phục |
|-----|------------|---------------|
| `python` không nhận | Chưa cài hoặc chưa thêm PATH | Cài lại Python, chọn "Add to PATH" |
| `pip install` lỗi timeout | Mạng chậm hoặc bị chặn | Thêm `--timeout 120` hoặc dùng mirror: `pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple` |
| `torch` cài lâu / lỗi | File lớn (~2 GB) | Đảm bảo ổ đĩa còn trống ≥ 5 GB |
| Port 5000 bị chiếm | Ứng dụng khác đang dùng | Đổi port: `python app.py` rồi sửa dòng cuối `app.py` thành `port=5001` |
| Trang web trắng | Trình duyệt cache cũ | Nhấn `Ctrl + Shift + R` để tải lại |

---

## Chạy kiểm thử

```
venv\Scripts\activate
python scripts/run_all_tests.py
```

Kết quả mong đợi: **7/7 PASS (100%)**

---

*Khóa luận tốt nghiệp — Ngành Công nghệ Thông tin — HUIT — 2026*
