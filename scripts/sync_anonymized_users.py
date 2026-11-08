# -*- coding: utf-8 -*-
import sqlite3
import sys

sys.stdout.reconfigure(encoding='utf-8')
conn = sqlite3.connect('khcn_system.db')
c = conn.cursor()
c.execute("UPDATE NguoiDung SET hoTen = 'Nguyễn Thành Phát' WHERE email = 'admin@uni.edu.vn'")
c.execute("UPDATE NguoiDung SET hoTen = 'Lê Thanh Phong' WHERE email = 'canbo@uni.edu.vn'")
c.execute("UPDATE NguoiDung SET hoTen = 'Nguyễn Thành Tài' WHERE email = 'tacgia@uni.edu.vn'")
c.execute("UPDATE NguoiDung SET hoTen = 'PGS.TS. Lê Hoàng V (Cán bộ duyệt)' WHERE email = 'vietlh@uni.edu.vn'")
c.execute("UPDATE NguoiDung SET hoTen = 'ThS. Đặng Thị Mai H (GV Kinh tế)' WHERE email = 'huongdtm@uni.edu.vn'")
c.execute("UPDATE NguoiDung SET hoTen = 'TS. Vũ Đình T (GV Điện - ĐT)' WHERE email = 'trongvd@uni.edu.vn'")
c.execute("UPDATE NguoiDung SET hoTen = 'PGS.TS. Ngô Thanh H (GV Hóa - Sinh)' WHERE email = 'hant@uni.edu.vn'")
c.execute("UPDATE NguoiDung SET hoTen = 'TS. Hoàng Gia H (GV Cơ khí)' WHERE email = 'huyhg@uni.edu.vn'")
conn.commit()
print("Synced NguoiDung accounts successfully:")
for r in c.execute("SELECT maNguoiDung, hoTen, email, vaiTro FROM NguoiDung").fetchall():
    print(" ", r)
conn.close()
