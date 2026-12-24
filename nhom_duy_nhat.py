# -*- coding: utf-8 -*-
"""(24/12/2026) BOT CHỈ Ở 1 NHÓM DUY NHẤT — anh Quí yêu cầu.

- Nhóm giữ lại: NHOM_GIU (= nhóm lịch bận, Ca86dd4b...).
- Mọi nhóm khác: bot KHÔNG đọc, KHÔNG trả lời, KHÔNG gửi gì vào nữa.
- Bot gom danh sách các nhóm khác nó biết (biến GROUP_ID trên Railway + nhóm nào
  có tin nhắn tới), gửi riêng anh Quí tên từng nhóm 1 lần. Anh nhắn "thoát"
  (chat riêng với bot) -> bot rời hết. Sau đó nhóm khác nào có tin nhắn tới,
  hoặc ai thêm bot vào nhóm mới -> bot tự rời ngay.
"""
import os
import re
import unicodedata
from datetime import datetime

import storage

NHOM_GIU = os.environ.get("LICH_BAN_GROUP_ID", "Ca86dd4b91c82b2bc3af529fdb2901fa8").strip()

_LENH_THOAT = re.compile(r"^\s*thoat\s*(nhom)?\s*[.!]*\s*$")
_LENH_DS = re.compile(r"^\s*(ds|danh\s*sach)\s*nhom(\s*bot)?\s*$")


def _khong_dau(s):
    s = unicodedata.normalize("NFD", s or "")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D").lower()


def la_lenh_thoat(text):
    return bool(_LENH_THOAT.match(_khong_dau(text)))


def la_lenh_ds(text):
    return bool(_LENH_DS.match(_khong_dau(text)))


def la_nhom_ngoai(to):
    """True nếu 'to' là 1 nhóm (C...) hoặc phòng chat (R...) KHÁC nhóm giữ lại."""
    to = (to or "").strip()
    return bool(to) and to[0] in "CR" and to != NHOM_GIU


def _conn():
    conn = storage._connect()
    conn.execute("""CREATE TABLE IF NOT EXISTS nhom_ngoai (
        gid TEXT PRIMARY KEY, ten TEXT, lan_cuoi TEXT, da_thoat INTEGER DEFAULT 0, ket_qua TEXT)""")
    conn.execute("CREATE TABLE IF NOT EXISTS nhom_ngoai_cau_hinh (k TEXT PRIMARY KEY, v TEXT)")
    return conn


def _now():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def ghi_nhom(gid, ten=None):
    """Ghi nhận 1 nhóm ngoài (chưa có thì thêm). Trả True nếu là nhóm MỚI."""
    if not la_nhom_ngoai(gid):
        return False
    conn = _conn()
    try:
        r = conn.execute("SELECT gid FROM nhom_ngoai WHERE gid=?", (gid,)).fetchone()
        if r:
            conn.execute("UPDATE nhom_ngoai SET lan_cuoi=? WHERE gid=?", (_now(), gid))
            if ten:
                conn.execute("UPDATE nhom_ngoai SET ten=? WHERE gid=?", (ten, gid))
            conn.commit()
            return False
        conn.execute("INSERT INTO nhom_ngoai (gid, ten, lan_cuoi) VALUES (?,?,?)", (gid, ten, _now()))
        conn.commit()
        return True
    finally:
        conn.close()


def dat_ten(gid, ten):
    conn = _conn()
    try:
        conn.execute("UPDATE nhom_ngoai SET ten=? WHERE gid=?", (ten, gid))
        conn.commit()
    finally:
        conn.close()


def danh_sach(chua_thoat=True):
    conn = _conn()
    try:
        sql = "SELECT gid, ten, da_thoat, ket_qua FROM nhom_ngoai"
        if chua_thoat:
            sql += " WHERE da_thoat=0"
        return [{"gid": r[0], "ten": r[1], "da_thoat": r[2], "ket_qua": r[3]}
                for r in conn.execute(sql + " ORDER BY rowid").fetchall()]
    finally:
        conn.close()


def danh_dau_thoat(gid, ket_qua):
    conn = _conn()
    try:
        conn.execute("UPDATE nhom_ngoai SET da_thoat=1, ket_qua=? WHERE gid=?", (ket_qua, gid))
        conn.commit()
    finally:
        conn.close()


def _cau_hinh(k, v=None):
    conn = _conn()
    try:
        if v is None:
            r = conn.execute("SELECT v FROM nhom_ngoai_cau_hinh WHERE k=?", (k,)).fetchone()
            return r[0] if r else None
        conn.execute("INSERT OR REPLACE INTO nhom_ngoai_cau_hinh (k, v) VALUES (?,?)", (k, v))
        conn.commit()
        return v
    finally:
        conn.close()


def da_duyet_thoat():
    """True sau khi anh đã nhắn 'thoát' -> từ đó nhóm ngoài nào có tin tới là tự rời."""
    return _cau_hinh("da_duyet_thoat") == "1"


def dat_duyet_thoat():
    _cau_hinh("da_duyet_thoat", "1")


def da_bao_anh():
    return _cau_hinh("da_bao_anh") == "1"


def dat_da_bao_anh():
    _cau_hinh("da_bao_anh", "1")


def _ten_hien(n):
    return n.get("ten") or "(không lấy được tên nhóm)"


def tin_bao_anh(ds):
    dong = [f"{i}. {_ten_hien(n)}" for i, n in enumerate(ds, 1)]
    return ("🚪 Ngoài nhóm chính, bot còn đang ở trong " + str(len(ds)) + " nhóm khác:\n"
            + "\n".join(dong)
            + "\n\nTừ giờ bot KHÔNG đọc và KHÔNG gửi gì vào các nhóm này nữa."
            + "\nAnh nhắn \"thoát\" ở đây để bot rời hết các nhóm trên."
            + "\n(Nhóm chính được giữ nguyên.)")


def tin_ket_qua(ok, loi):
    dong = []
    if ok:
        dong.append(f"✅ Bot đã rời {len(ok)} nhóm:")
        dong += [f"• {_ten_hien(n)}" for n in ok]
    if loi:
        dong.append(f"⚠️ {len(loi)} nhóm chưa rời được (bot có thể đã không còn trong nhóm):")
        dong += [f"• {_ten_hien(n)}" for n in loi]
    if not ok and not loi:
        dong.append("Bot không còn ở nhóm nào khác ngoài nhóm chính.")
    dong.append("\nTừ giờ bot chỉ hoạt động trong nhóm chính. Ai thêm bot vào nhóm khác, bot sẽ tự rời ngay.")
    return "\n".join(dong)
