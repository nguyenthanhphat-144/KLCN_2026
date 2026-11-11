# Hướng dẫn Kiểm thử Hệ thống

**Hệ thống Quản lý Hồ sơ Khoa học Công nghệ — Tích hợp AI**  
Trường Đại học Công Thương TP.HCM (HUIT)

---

## Tổng quan

Hệ thống bao gồm **7 bộ kiểm thử tự động**, bao phủ toàn bộ các phân hệ: CSDL, AI, phân quyền, nghiệp vụ, tìm kiếm và báo cáo. Tất cả đều chạy **chế độ chỉ đọc** — không làm thay đổi dữ liệu.

---

## Chạy nhanh

```
venv\Scripts\activate
python scripts/run_all_tests.py
```

Kết quả mong đợi: **7/7 PASS (100%)**

---

## Danh sách 7 bộ kiểm thử

| Mã | Script | Nội dung kiểm thử | Thời gian |
|----|--------|--------------------|-----------|
| TEST-1 | `test_db_integrity.py` | Toàn vẹn 10 bảng CSDL, khóa ngoại, 3 vai trò RBAC | ~0.2s |
| TEST-2 | `test_ai_inference.py` | Pipeline AI: PyVi, TF-IDF+SVM, PhoBERT, Isolation Forest, NetworkX | ~24s |
| TEST-3 | `test_report_generation.py` | Xuất báo cáo Excel (.xlsx) và PDF tiếng Việt | ~1.7s |
| TEST-4 | `test_rbac_access_control.py` | Phân quyền RBAC: Admin, CanBo, TacGia + mã hóa PBKDF2 | ~0.2s |
| TEST-5 | `test_hoso_workflow.py` | Quy trình 5 trạng thái hồ sơ + log xét duyệt | ~0.1s |
| TEST-6 | `test_search_filter.py` | Tìm kiếm từ khóa, bộ lọc đa tiêu chí, phân trang | ~0.2s |
| TEST-7 | `test_phobert_pipeline.py` | Cấu hình PhoBERT, ánh xạ 6 nhãn, fallback an toàn | ~10s |

---

## Chạy từng bộ riêng lẻ

```
venv\Scripts\activate

python scripts/test_db_integrity.py
python scripts/test_ai_inference.py
python scripts/test_report_generation.py
python scripts/test_rbac_access_control.py
python scripts/test_hoso_workflow.py
python scripts/test_search_filter.py
python scripts/test_phobert_pipeline.py
```

---

## Đặc điểm an toàn

| Đặc điểm | Mô tả |
|----------|-------|
| Chỉ đọc CSDL | Kết nối SQLite với cờ `mode=ro`, không ghi/xóa dữ liệu |
| Chạy ngoại tuyến | Cờ `HF_HUB_OFFLINE=1` + `TRANSFORMERS_OFFLINE=1`, không cần Internet |
| Không ảnh hưởng | Không tạo file tạm, không thay đổi trọng số AI |

---

## Xử lý sự cố

| Lỗi | Cách khắc phục |
|-----|---------------|
| `ModuleNotFoundError` | Chạy `pip install -r requirements.txt` |
| TEST-2 hoặc TEST-7 chậm | Bình thường — PyTorch cần thời gian load trọng số |
| `UnicodeDecodeError` | Chạy với cờ: `python -X utf8 scripts/run_all_tests.py` |
| `database is locked` | Đóng ứng dụng web (nếu đang chạy) rồi test lại |

---

*Khóa luận tốt nghiệp — Ngành Công nghệ Thông tin — HUIT — 2026*
