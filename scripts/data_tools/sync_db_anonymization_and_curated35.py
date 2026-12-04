# -*- coding: utf-8 -*-
"""
Đồng bộ hóa CSDL khcn_system.db theo quy chuẩn mới nhất từ GitHub:
1. Giữ đúng bộ 35 hồ sơ chuẩn hóa (HS-2026-0001 .. HS-2026-0035), loại bỏ bản ghi nháp HS-2026-0036 (MinhChung_MacDinh.pdf).
2. Giữ nguyên 100% tên thật 3 thành viên đồ án: Nguyễn Thành Phát, Lê Thanh Phong, Nguyễn Thành Tài.
3. Ẩn danh chuẩn hóa toàn bộ giảng viên / tác giả khác trong NguoiDung, DanhMucTacGia, HoSoKHCN theo quy tắc:
   [Học hàm/Học vị] + [Họ] + [Tên đệm] + [Ký tự đầu của tên chính].
4. Tái đồng bộ đồ thị tri thức NetworkX, Isolation Forest và Deep Autoencoder trên CSDL đã chuẩn hóa.
"""
import os
import re
import sys
import sqlite3

sys.stdout.reconfigure(encoding="utf-8")
BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from database import get_db_connection
from ai_engine import ai_engine

PROTECTED_NAMES = {
    "nguyễn thành phát",
    "lê thanh phong",
    "nguyễn thành tài",
    "bùi công danh",
}

PREFIX_PATTERN = re.compile(r"^((?:PGS\.TS\.|GS\.TS\.|TS\.|ThS\.|CN\.|KS\.|SV\.)\s*)(.+)$", flags=re.IGNORECASE)


def anonymize_single_person(raw_name: str) -> str:
    s = re.sub(r"\s+", " ", (raw_name or "").strip()).strip(",;")
    if not s:
        return ""
    if s.lower().startswith("cán bộ "):
        return s

    # Tách hậu tố trong ngoặc nếu có, ví dụ "(GV Kinh tế)"
    suffix = ""
    m_suf = re.search(r"(\s*\([^)]+\))\s*$", s)
    if m_suf:
        suffix = m_suf.group(1)
        s = s[:m_suf.start()].strip()

    prefix = ""
    m_pre = PREFIX_PATTERN.match(s)
    if m_pre:
        prefix = m_pre.group(1)
        core = m_pre.group(2).strip()
    else:
        core = s

    if core.lower() in PROTECTED_NAMES:
        return f"{prefix}{core}{suffix}"

    parts = core.split()
    if len(parts) <= 1:
        return f"{prefix}{core}{suffix}"

    last_word = parts[-1]
    # Nếu đã ẩn danh sẵn (1 ký tự chữ cái)
    if len(last_word) == 1 and last_word.isalpha():
        return f"{prefix}{' '.join(parts)}{suffix}"

    first_char = last_word[0].upper()
    anon_core = " ".join(parts[:-1] + [first_char])
    return f"{prefix}{anon_core}{suffix}"


def anonymize_author_list(raw_text: str) -> str:
    if not raw_text:
        return ""
    chunks = re.split(r"[,;\n]+", str(raw_text))
    cleaned = []
    for ch in chunks:
        a = anonymize_single_person(ch)
        if a and a not in cleaned:
            cleaned.append(a)
    return ", ".join(cleaned)


def main():
    conn = get_db_connection()
    cur = conn.cursor()

    # 1. Xóa bản ghi nháp HS-2026-0036 nếu tồn tại để giữ chuẩn 35 hồ sơ
    cur.execute("DELETE FROM HoSoKHCN WHERE maHoSo = 'HS-2026-0036'")
    if cur.rowcount > 0:
        print("-> Đã xóa bản ghi nháp HS-2026-0036 (MinhChung_MacDinh.pdf), giữ chuẩn 35 hồ sơ.")

    # 2. Đồng bộ NguoiDung
    cur.execute("SELECT maNguoiDung, hoTen FROM NguoiDung")
    for r in cur.fetchall():
        new_name = anonymize_single_person(r["hoTen"])
        if new_name != r["hoTen"]:
            cur.execute("UPDATE NguoiDung SET hoTen = ? WHERE maNguoiDung = ?", (new_name, r["maNguoiDung"]))

    # 3. Đồng bộ DanhMucTacGia
    cur.execute("SELECT maTacGia, hoTen, hocHamHocVi FROM DanhMucTacGia")
    for r in cur.fetchall():
        # Nếu hoTen có chứa nhiều dòng thì lấy tác giả chính đầu tiên
        first_raw = re.split(r"[,;\n]+", str(r["hoTen"] or ""))[0].strip()
        # Bỏ prefix học vị bị lặp trong hoTen nếu hocHamHocVi đã lưu riêng
        m_pre = PREFIX_PATTERN.match(first_raw)
        hoc_vi = r["hocHamHocVi"] or "TS."
        if m_pre:
            hoc_vi = m_pre.group(1).strip()
            first_raw = m_pre.group(2).strip()
        new_name = anonymize_single_person(first_raw)
        cur.execute(
            "UPDATE DanhMucTacGia SET hoTen = ?, hocHamHocVi = ? WHERE maTacGia = ?",
            (new_name, hoc_vi, r["maTacGia"]),
        )

    # 4. Đồng bộ HoSoKHCN
    cur.execute("SELECT maHoSo, thongTinTacGia, chuNhiemDeTai, thanhVienThamGia FROM HoSoKHCN")
    for r in cur.fetchall():
        new_tg = anonymize_author_list(r["thongTinTacGia"])
        new_cn = anonymize_author_list(r["chuNhiemDeTai"]) if r["chuNhiemDeTai"] else ""
        new_tv = anonymize_author_list(r["thanhVienThamGia"]) if r["thanhVienThamGia"] else ""
        cur.execute(
            """
            UPDATE HoSoKHCN
            SET thongTinTacGia = ?, chuNhiemDeTai = ?, thanhVienThamGia = ?
            WHERE maHoSo = ?
            """,
            (new_tg, new_cn, new_tv, r["maHoSo"]),
        )

    conn.commit()

    # 5. Tính toán lại đồ thị NetworkX & Phát hiện bất thường trên 35 hồ sơ
    ai_engine.train_and_evaluate(db_conn=conn, mode="load_or_init")
    summary = ai_engine.build_networkx_graph_and_detect_anomalies(conn)
    print("-> Đã tái đồng bộ AI & Đồ thị NetworkX:", summary)

    cur.execute("SELECT COUNT(*) FROM HoSoKHCN WHERE isDeleted = 0")
    total_hs = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM HoSoKHCN WHERE isDeleted = 0 AND coCanhBao = 1")
    warn_hs = cur.fetchone()[0]
    print(f"-> Tổng số hồ sơ hiện hành: {total_hs} | Số hồ sơ có cảnh báo: {warn_hs}")

    cur.execute("SELECT maHoSo, thongTinTacGia, diemBatThuong, coCanhBao, chiTietCanhBao FROM HoSoKHCN WHERE maHoSo = 'HS-2026-0011'")
    r11 = dict(cur.fetchone())
    print("-> HS-2026-0011:", r11)

    conn.close()


if __name__ == "__main__":
    main()
