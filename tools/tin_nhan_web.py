# -*- coding: utf-8 -*-
"""Mã hoá tin nhắn NỘI BỘ của ngày cho trang docs/tin_nhan.html (gửi Zalo một chạm trên điện thoại).
Đọc tin_nhan_noibo.txt (do build_monitor.py / zalo_msg.py tạo) + matkhau.txt  ->  docs/tin_nhan.enc.js
Dùng chung mật khẩu với Monitor. Không có tin nhắn thì bỏ qua, không báo lỗi."""
import datetime as dt, json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import aes_ctr


def main():
    src = os.path.join(ROOT, "tin_nhan_noibo.txt")
    pwf = os.path.join(ROOT, "matkhau.txt")
    if not os.path.exists(src):
        print("  ℹ Chưa có tin_nhan_noibo.txt - bỏ qua trang Tin nhắn")
        return
    pw = open(pwf, encoding="utf-8").read().strip() if os.path.exists(pwf) else ""
    if not pw:
        print("  ⚠ Chưa có matkhau.txt - bỏ qua trang Tin nhắn")
        return
    text = open(src, encoding="utf-8").read().strip()
    payload = {"noibo": text, "tao_luc": dt.datetime.now().strftime("%Y-%m-%dT%H:%M")}
    enc = aes_ctr.encrypt(json.dumps(payload, ensure_ascii=False).encode("utf-8"), pw)
    out = os.path.join(ROOT, "docs", "tin_nhan.enc.js")
    with open(out, "w", encoding="utf-8") as f:
        f.write("window.OCAR_MSG=" + json.dumps(enc) + ";\n")
    print("✔ Đã ghi docs/tin_nhan.enc.js (trang gửi Zalo một chạm, đã mã hoá)")


if __name__ == "__main__":
    main()
