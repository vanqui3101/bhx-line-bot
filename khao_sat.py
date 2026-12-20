"""
khao_sat.py - (20/12/2026) KHẢO SÁT TẤT NIÊN 2026 (anh Quí duyệt)

- Gửi riêng cho 8 bạn (thẻ có nút bấm) ngay khi code lên bot (trong khung MO_GUI -> HAN_CHOT), kèm 1 tin nhắc.
- Câu 1: có đi ăn tất niên không (Có / Không). Câu 2: ăn ở Sóc Trăng hay Cần Thơ.
  Chọn "Không" thì không cần câu 2. Bấm lại nút khác -> lấy lựa chọn mới nhất.
- Hạn chót 21h 21/12/2026: bot nhắn riêng anh Quí bảng tổng hợp. Trả lời sau hạn vẫn ghi + báo anh thêm 1 dòng.
File này chỉ có nội dung tin, thẻ, lưu SQLite. Gửi tin + hẹn giờ nằm trong app.py.
"""
from datetime import datetime

import storage
from lich_ban import danh_xung

MA = "tn2026"
DS_BAN = ["Mi", "Quyên", "Sang", "Thi", "Ánh", "Linh", "Tiền", "Son"]
# (20/12/2026 12h09) Khảo sát ĐÃ GỬI xong 8 bạn lúc 12h10 -> khóa không gửi lại (MO_GUI năm 2099).
# (20/12/2026 12h16) Anh Quí chốt: đủ 8 bạn trả lời xong là gửi tổng hợp ngay; chậm nhất 21h HÔM NAY 20/12.
MO_GUI = datetime(2099, 1, 1, 0, 0)
HAN_CHOT = datetime(2026, 12, 20, 21, 0)
NHAN = {"co": "Có", "khong": "Không", "st": "Sóc Trăng", "ct": "Cần Thơ"}


def _bo_tz(now):
    return now.replace(tzinfo=None) if getattr(now, "tzinfo", None) else now


def _conn():
    conn = storage._connect()
    conn.execute("""CREATE TABLE IF NOT EXISTS khao_sat (
        ma TEXT NOT NULL, ten TEXT NOT NULL, user_id TEXT, q1 TEXT, q2 TEXT, gio TEXT, tre INTEGER DEFAULT 0,
        PRIMARY KEY (ma, ten))""")
    conn.execute("CREATE TABLE IF NOT EXISTS khao_sat_moc (ma TEXT NOT NULL, moc TEXT NOT NULL, PRIMARY KEY (ma, moc))")
    return conn


def danh_dau(moc):
    """True nếu mốc (gui / tong_hop) ĐÃ làm trước đó -> không làm lại."""
    conn = _conn()
    try:
        with conn:
            cur = conn.execute("INSERT OR IGNORE INTO khao_sat_moc (ma, moc) VALUES (?, ?)", (MA, moc))
        return cur.rowcount == 0
    finally:
        conn.close()


def da_lam(moc):
    """Mốc đã làm chưa (chỉ xem, không đánh dấu)."""
    conn = _conn()
    try:
        return conn.execute("SELECT 1 FROM khao_sat_moc WHERE ma=? AND moc=?", (MA, moc)).fetchone() is not None
    finally:
        conn.close()


def du_8_ban():
    """Đủ cả 8 bạn trả lời xong: chọn Không, hoặc chọn Có + đã chọn nơi ăn."""
    kq = lay_tat_ca()
    for t in DS_BAN:
        r = kq.get(t) or {}
        if not (r.get("q1") == "khong" or (r.get("q1") == "co" and r.get("q2"))):
            return False
    return True


def can_gui(now):
    now = _bo_tz(now)
    return MO_GUI <= now < HAN_CHOT


# (20/12/2026 17h03) Anh Quí bảo gửi lại cho 2 bạn chưa nhận được tin (Ánh, Son) + kiểm tra tin có đi không
GUI_LAI = ["Ánh", "Son"]
GUI_LAI_TU = datetime(2026, 12, 20, 17, 0)


def can_gui_lai(now):
    now = _bo_tz(now)
    return GUI_LAI_TU <= now < HAN_CHOT


def can_tong_hop(now):
    return _bo_tz(now) >= HAN_CHOT


def ghi(ten, uid, cau, gt, now):
    """cau: 'q1'/'q2'. Trả về bản ghi sau khi ghi {q1, q2, tre}."""
    now = _bo_tz(now)
    tre = 1 if now >= HAN_CHOT else 0
    conn = _conn()
    try:
        with conn:
            conn.execute("INSERT OR IGNORE INTO khao_sat (ma, ten, user_id) VALUES (?, ?, ?)", (MA, ten, uid))
            conn.execute(f"UPDATE khao_sat SET {cau}=?, user_id=?, gio=?, tre=MAX(tre, ?) WHERE ma=? AND ten=?",
                         (gt, uid, now.strftime("%H:%M %d/%m"), tre, MA, ten))
        r = conn.execute("SELECT q1, q2, tre FROM khao_sat WHERE ma=? AND ten=?", (MA, ten)).fetchone()
        return {"q1": r[0], "q2": r[1], "tre": r[2]}
    finally:
        conn.close()


def lay_tat_ca():
    conn = _conn()
    try:
        rows = conn.execute("SELECT ten, q1, q2, gio, tre FROM khao_sat WHERE ma=?", (MA,)).fetchall()
    finally:
        conn.close()
    return {r[0]: {"q1": r[1], "q2": r[2], "gio": r[3], "tre": r[4]} for r in rows}


def doc_postback(data):
    """'ks|tn2026|q1|co' -> ('q1', 'co'); không phải khảo sát này -> None."""
    p = (data or "").split("|")
    if len(p) == 4 and p[0] == "ks" and p[1] == MA and p[2] in ("q1", "q2") and p[3] in NHAN:
        return p[2], p[3]
    return None


# ---------------------------------------------------------------------------
# Nội dung
# ---------------------------------------------------------------------------
def _nut(nhan, cau, gt, mau):
    return {"type": "button", "style": "primary", "color": mau, "height": "sm", "flex": 1,
            "action": {"type": "postback", "label": nhan, "data": f"ks|{MA}|{cau}|{gt}", "displayText": nhan}}


def _chu(text, size="sm", bold=False, color="#333333", margin=None):
    d = {"type": "text", "text": text, "size": size, "wrap": True, "color": color}
    if bold:
        d["weight"] = "bold"
    if margin:
        d["margin"] = margin
    return d


def the_khao_sat(ten):
    X, x = danh_xung(ten)
    goi = f"{X} {ten}"
    return {
        "type": "flex", "altText": "Khảo sát tất niên 2026 – anh/chị bấm chọn giúp em nha",
        "contents": {
            "type": "bubble",
            "header": {"type": "box", "layout": "vertical", "backgroundColor": "#F6D365", "paddingAll": "14px",
                       "contents": [_chu("🎉 KHẢO SÁT TẤT NIÊN 2026", "md", True, "#5A3E00")]},
            "body": {"type": "box", "layout": "vertical", "spacing": "sm", "contents": [
                _chu(f"{goi} ơi, anh Quí muốn hỏi ý {x} về buổi ăn tất niên ạ."),
                _chu("📌 Anh Quí lo tiền xe. Tiền ăn, tiền chơi và các chi phí khác cả team chia nhau tự túc.",
                     "sm", False, "#555555", "md"),
                _chu(f"⏰ {X} trả lời giúp em trước 21h ngày mai (21/12) nha.", "sm", False, "#555555"),
                {"type": "separator", "margin": "lg"},
                _chu(f"Câu 1: {X} có muốn đi ăn tất niên không?", "sm", True, "#222222", "lg"),
                {"type": "box", "layout": "horizontal", "spacing": "sm", "margin": "sm", "contents": [
                    _nut("✅ Có", "q1", "co", "#2E9E5B"), _nut("❌ Không", "q1", "khong", "#9A9A9A")]},
                _chu(f"Câu 2: {X} muốn ăn ở đâu?", "sm", True, "#222222", "lg"),
                {"type": "box", "layout": "horizontal", "spacing": "sm", "margin": "sm", "contents": [
                    _nut("Sóc Trăng", "q2", "st", "#E08A1E"), _nut("Cần Thơ", "q2", "ct", "#2F7FC1")]},
                _chu("Chọn \"Không\" thì không cần trả lời câu 2 ạ.", "xs", False, "#999999", "md"),
            ]},
        },
    }


def tin_nhac(ten):
    X, _ = danh_xung(ten)
    return (f"1 năm mình cùng nhau tiệc tùng có 1 lần à, không có nhiều đâu. "
            f"{X} dành ít thời gian hoàn tất sớm giúp em nha 🥰")


def tin_xac_nhan(ten, r):
    _, x = danh_xung(ten)
    if r["q1"] == "khong":
        return f"Dạ em ghi nhận {x} không đi ạ. Em cảm ơn {x}."
    if r["q1"] == "co" and r["q2"]:
        return f"Dạ em ghi nhận {x} đi, ăn ở {NHAN[r['q2']]} ạ. Em cảm ơn {x} 🎉"
    if r["q1"] == "co":
        return f"Dạ em ghi nhận {x} đi ạ. {x.capitalize()} chọn giúp em nơi ăn ở câu 2 nha."
    return f"Dạ em ghi nhận {x} chọn {NHAN[r['q2']]} ạ. {x.capitalize()} chọn giúp em câu 1 (có đi không) nha."


def tin_tong_hop(ly_do="chốt 21h 20/12"):
    kq = lay_tat_ca()
    di = [t for t in DS_BAN if kq.get(t, {}).get("q1") == "co"]
    khong = [t for t in DS_BAN if kq.get(t, {}).get("q1") == "khong"]
    st = [t for t in di if kq[t].get("q2") == "st"]
    ct = [t for t in di if kq[t].get("q2") == "ct"]
    chua_chon_noi = [t for t in di if not kq[t].get("q2")]
    chua = [t for t in DS_BAN if t not in di and t not in khong]
    d = [f"📋 TỔNG HỢP KHẢO SÁT TẤT NIÊN ({ly_do})",
         f"✅ Đi: {len(di)} bạn" + (f" ({', '.join(di)})" if di else ""),
         f"❌ Không đi: {len(khong)} bạn" + (f" ({', '.join(khong)})" if khong else ""),
         "",
         f"📍 Sóc Trăng: {len(st)}" + (f" ({', '.join(st)})" if st else ""),
         f"📍 Cần Thơ: {len(ct)}" + (f" ({', '.join(ct)})" if ct else "")]
    if chua_chon_noi:
        d.append(f"• Đi nhưng chưa chọn nơi: {', '.join(chua_chon_noi)}")
    if chua:
        d.append(f"⏳ Chưa trả lời: {', '.join(chua)}")
    if len(st) != len(ct) and di:
        d.append("")
        d.append(f"👉 Đa số chọn {'Sóc Trăng' if len(st) > len(ct) else 'Cần Thơ'}.")
    elif di and st:
        d.append("")
        d.append("👉 Sóc Trăng và Cần Thơ bằng nhau, anh quyết giúp team nha.")
    return "\n".join(d)


def tin_tre_bao_anh(ten, r):
    tl = NHAN.get(r["q1"], "—") + (f", {NHAN[r['q2']]}" if r.get("q2") else "")
    return f"✏️ {ten} trả lời/đổi ý khảo sát tất niên SAU khi em đã tổng hợp: {tl}"


# (20/12/2026 17h38) Anh Quí cần bảng tổng hợp KHÔNG GHI TÊN, bot gửi riêng cho anh 1 lần
GUI_AN_DANH_TU = datetime(2026, 12, 20, 17, 38)


def can_gui_an_danh(now):
    return _bo_tz(now) >= GUI_AN_DANH_TU


def tin_tong_hop_an_danh():
    kq = lay_tat_ca()
    tong = len(DS_BAN)
    di = [t for t in DS_BAN if kq.get(t, {}).get("q1") == "co"]
    khong = [t for t in DS_BAN if kq.get(t, {}).get("q1") == "khong"]
    st = len([t for t in di if kq[t].get("q2") == "st"])
    ct = len([t for t in di if kq[t].get("q2") == "ct"])
    chua = tong - len(di) - len(khong)
    pt = lambda n, m: f"{round(n * 100 / m)}%" if m else "0%"
    d = ["📋 KẾT QUẢ KHẢO SÁT TẤT NIÊN 2026 (không ghi tên)",
         f"✅ Đi: {len(di)}/{tong} bạn ({pt(len(di), tong)})",
         f"❌ Không đi: {len(khong)} bạn"]
    if chua:
        d.append(f"⏳ Chưa trả lời: {chua} bạn")
    d += ["", f"📍 Cần Thơ: {ct} bạn ({pt(ct, len(di))})", f"📍 Sóc Trăng: {st} bạn ({pt(st, len(di))})"]
    if ct != st:
        d += ["", f"👉 Nhiều bạn chọn {'Cần Thơ' if ct > st else 'Sóc Trăng'} hơn."]
    return "\n".join(d)
