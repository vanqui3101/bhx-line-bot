"""
TỒN KHO DÀI HẠN (TKDH) — 27/11/2026, anh Quí.

- Nguồn danh sách: file công ty "20261126_TỒN KHO DÀI HẠN.xlsx" (sheet "Chi tiết ST"), lọc siêu thị 8363 -> 20 mã.
  Mỗi mã có: tồn ST chốt 26/11, SL cần duy trì (cần giữ), SL cần xử lý.
- Anh Quí: KHÔNG chạy theo tuần (tuần 1 nước, tuần 2 hóa phẩm…) — chạy TẤT CẢ 20 mã cùng lúc cho tới khi xử lý hết
  phần cần xử lý (tồn về mức "cần giữ").
- SL cần xử lý = theo file công ty (tồn chốt 26/11 − mức cần giữ) -> bán từ 27/11 là bắt đầu tính đã xử lý.
- Anh Quí: hàng này KHÔNG điều chuyển, chỉ bán tại siêu thị -> mỗi ngày chỉ cần nạp POS 76.
- Tồn hôm nay = tồn POS 322 mới nhất (mốc có sẵn: 18:46 27/11, Claude lấy trên POS — Coke Sleek 27/11 bán 99 thùng
  đơn BHX Online nên còn 335 lon) trừ số bán POS 76 các ngày SAU ngày mốc. Nếu sau này anh gửi thêm file POS 322 thì
  bot lấy mốc mới.
- Còn phải xử lý = max(tồn hôm nay − cần giữ, 0). Mã nào về 0 là XONG.
- Lệnh: "TKDH" / "TỒN KHO DÀI HẠN".
"""
import re
import unicodedata
from datetime import datetime, timedelta

import storage

MA_ST = "8363"
NGAY_CHOT = "2026-11-26"      # tồn đầu kỳ trong file TKDH
TINH_TU = "2026-11-27"        # bắt đầu tính số đã xử lý

# model: (tên ngắn, ngành, trạng thái, quy cách thùng, tồn chốt 26/11 (file), cần giữ, cần xử lý (file))
DANH_SACH = {
    "1607002279": ("Coke Sleek lon 330ml", "nuoc", "KD", 24, 4320, 89, 4231),
    "1607002399": ("Nutri Boost dâu 297ml", "nuoc", "KD", 24, 1629, 48, 1581),
    "1607002175": ("C2 chanh 500ml", "nuoc", "KD", 24, 1033, 95, 938),
    "1607002398": ("Nutri Boost cam 297ml", "nuoc", "KD", 24, 493, 11, 482),
    "2604001002": ("Nước mắm cá hồi D-Shining 500ml", "thuc_pham", "Xả tồn", 12, 150, 7, 143),
    "1802001090": ("Sốt thịt nướng ngũ vị Barona", "thuc_pham", "KD", 80, 109, 22, 87),
    "1709000610": ("Cá nục sốt cà Lilly 155g", "thuc_pham", "KD", 100, 143, 97, 46),
    "1712000577": ("Xốt bò kho Barona", "thuc_pham", "KD", 80, 71, 30, 41),
    "1607000580": ("Cá hộp 3 Cô Gái 190g", "thuc_pham", "KD", 48, 42, 9, 33),
    "1812002489": ("Knorr canh chua 30g", "thuc_pham", "KD", 60, 68, 39, 29),
    "2307003356": ("Cốt bún riêu Ông Chà Và", "thuc_pham", "KD", 60, 40, 16, 24),
    "2307003361": ("Sốt xá xíu Ông Chà Và", "thuc_pham", "KD", 60, 44, 20, 24),
    "1703001335": ("Sốt sườn chua ngọt Barona", "thuc_pham", "KD", 80, 47, 25, 22),
    "2307003355": ("Cốt hủ tiếu Nam Vang Ông Chà Và", "thuc_pham", "KD", 60, 38, 16, 22),
    "1806000066": ("Tắm gội Carrie Junior cherry", "my_pham", "Ngưng KD", 24, 203, 39, 164),
    "1607000568": ("BVS Laurier hằng ngày 20m", "my_pham", "KD", 48, 82, 28, 54),
    "1607004723": ("BVS Laurier siêu mỏng cánh 20m", "my_pham", "KD", 45, 45, 15, 30),
    "2605001355": ("Bàn chải Colgate Slim Soft 1+1", "my_pham", "Xả tồn", 36, 36, 7, 29),
    "2309017023": ("Nước giặt Lix ngàn hoa 3.5kg", "hoa_pham", "KD", 4, 36, 7, 29),
    "2001000002": ("Xả vải IZI Home 2.4L", "hoa_pham", "KD", 6, 31, 7, 24),
}
NGANH = [("nuoc", "THỨC UỐNG GIẢI KHÁT"), ("thuc_pham", "THỰC PHẨM - GIA VỊ"),
         ("my_pham", "MỸ PHẨM"), ("hoa_pham", "HÓA PHẨM")]
QUY_CACH = {m: v[3] for m, v in DANH_SACH.items()}

# (27/11/2026) Mốc tồn thật POS 322 lúc 18:46 27/11 (không tính hàng đi đường) — dùng khi chưa có file POS 322 mới hơn
NGAY_MOC, GIO_MOC = "2026-11-27", "18:46"
# (29/11/2026) mã đã xả xong -> không cộng vào mục tiêu ngày T12 (Coke còn 1 lon; đơn thùng online sẽ làm số ảo)
DA_XONG_KHONG_TINH = {"1607002279"}
TON_MOC = {"1607002279": 335, "1607002399": 1628, "1607002175": 1033, "1607002398": 493, "2604001002": 150,
           "1802001090": 109, "1709000610": 143, "1712000577": 71, "1607000580": 42, "1812002489": 68,
           "2307003356": 40, "2307003361": 44, "1703001335": 47, "2307003355": 38, "1806000066": 203,
           "1607000568": 82, "1607004723": 45, "2605001355": 36, "2309017023": 36, "2001000002": 31}   # excel_reader dùng để quy THÙNG -> đơn vị lẻ


def he_so_don_vi(model, don_vi, ten=""):
    """Số đơn vị lẻ (chai/lon/gói) của 1 dòng bán/tồn: THÙNG -> nhân quy cách; LỐC -> số trong tên "LỐC 6"
    (không ghi thì 6) — (01/12/2026) anh Quí: 1 sp tính 1, bán 1 lốc 6 chai = 6 sp; còn lại tính 1."""
    dv = unicodedata.normalize("NFC", str(don_vi or "")).upper()
    if "THÙNG" in dv:
        return QUY_CACH.get(model, 1)
    if "LỐC" in dv:
        m = re.search(r"LỐC\s*(\d+)", unicodedata.normalize("NFC", str(ten or "")).upper())
        return int(m.group(1)) if m else 6
    return 1


def _conn():
    conn = storage._connect()
    conn.execute("""CREATE TABLE IF NOT EXISTS tkdh_ton (
        ngay TEXT, model TEXT, ton REAL, gio TEXT, PRIMARY KEY (ngay, model))""")
    return conn


def luu_ton(stock_payload, ngay_str, gio=None):
    """Gọi khi bot nhận file POS 322 (BC tồn theo model): lưu tồn của 20 mã TKDH theo ngày.
    Mã không có trong file: nếu là file tồn ĐẦY ĐỦ cả siêu thị (> 500 dòng) -> coi như tồn 0 (đã hết);
    file lọc ít dòng -> không ghi mã đó (giữ cách tính cũ, tránh báo "xong" sai)."""
    rows = stock_payload.get("rows") or []
    if not rows:
        return 0
    file_day_du = len(rows) > 500
    ton = {m: 0.0 for m in DANH_SACH} if file_day_du else {}
    for r in rows:
        m = str(r.get("model") or "").strip()
        if m.endswith(".0"):
            m = m[:-2]
        if m in DANH_SACH:
            ton[m] = ton.get(m, 0.0) + float(r.get("ton_kho") or 0) * he_so_don_vi(m, r.get("don_vi"))
    if not ton:
        return 0
    conn = _conn()
    with conn:
        conn.execute("DELETE FROM tkdh_ton WHERE ngay = ?", (ngay_str,))
        conn.executemany("INSERT INTO tkdh_ton (ngay, model, ton, gio) VALUES (?, ?, ?, ?)",
                         [(ngay_str, m, v, gio) for m, v in ton.items()])
    conn.close()
    return len(ton)


def _ton_moi_nhat():
    conn = _conn()
    row = conn.execute("SELECT MAX(ngay) FROM tkdh_ton WHERE ngay >= ?", (TINH_TU,)).fetchone()
    if not row or not row[0] or row[0] < NGAY_MOC:
        conn.close()
        return NGAY_MOC, GIO_MOC, dict(TON_MOC)
    ngay = row[0]
    rs = conn.execute("SELECT model, ton, gio FROM tkdh_ton WHERE ngay = ?", (ngay,)).fetchall()
    conn.close()
    return ngay, (rs[0][2] if rs else None), {m: t for m, t, _g in rs}


def _d(s):
    return datetime.strptime(s, "%Y-%m-%d").date()


def tinh(hom_nay_str):
    reports = storage.get_category_reports_range(TINH_TU, hom_nay_str) or {}
    ban_ngay = {}
    thieu = []
    d = _d(TINH_TU)
    while d <= _d(hom_nay_str):
        ns = d.strftime("%Y-%m-%d")
        p = reports.get(ns)
        if p is not None and "tkdh_ban" in p:
            ban_ngay[ns] = p.get("tkdh_ban") or {}
        elif d < _d(hom_nay_str):
            thieu.append(d.strftime("%d/%m"))
        d += timedelta(days=1)
    so_den = max(ban_ngay) if ban_ngay else None

    ngay_ton, gio_ton, ton_file = _ton_moi_nhat()
    if ngay_ton:  # ngày đã nằm trong mốc tồn POS 322 thì không cần số bán POS 76 nữa
        thieu = [t for t in thieu if datetime.strptime(t + "/" + hom_nay_str[:4], "%d/%m/%Y").strftime("%Y-%m-%d") > ngay_ton]
    dong = []
    for m, (ten, nganh, tt, qc, ton_dau, can_giu, can_xl) in DANH_SACH.items():
        if ngay_ton and m in ton_file:
            goc = ton_file[m]
            ban_sau = sum(b.get(m, 0) for n, b in ban_ngay.items() if n > ngay_ton)
        else:
            goc = ton_dau
            ban_sau = sum(b.get(m, 0) for b in ban_ngay.values())
        ban_tong = sum(b.get(m, 0) for b in ban_ngay.values())
        ton_nay = max(goc - ban_sau, 0)
        con = max(ton_nay - can_giu, 0)
        da = max(can_xl - con, 0)
        dong.append({"model": m, "ten": ten, "nganh": nganh, "tt": tt, "qc": qc, "ton_dau": ton_dau,
                     "can_giu": can_giu, "can_xl": can_xl, "ton_nay": ton_nay, "con": con, "da": da,
                     "ban": ban_tong, "pct": (da / can_xl * 100) if can_xl else 100.0, "xong": con <= 0})
    tong_can = sum(x["can_xl"] for x in dong)
    tong_da = sum(x["da"] for x in dong)
    return {"ngay": hom_nay_str, "dong": dong, "so_xong": sum(1 for x in dong if x["xong"]),
            "tong_can": tong_can, "tong_da": tong_da, "thieu": thieu, "so_den": so_den,
            "ngay_ton": ngay_ton, "gio_ton": gio_ton}


def build_the(kq):
    import menu_bot as mb
    from muc_tieu_flex import _bubble, _sec, _hang, _t, _o_tieu_de, _hop_canh_bao, NEN_TONG
    from flex_builder import GRAY, GREEN, BLACK, RED, MTKM_HL_BG, MTKM_GOLD_TEXT

    def so(v):
        return f"{v:,.0f}".replace(",", ".")

    def mau(p):
        return GREEN if p >= 100 - 1e-9 else (mb.VANG if p >= 50 else RED)

    body = []
    if kq["thieu"]:
        body.append(_hop_canh_bao([f"⚠ Chưa có số bán POS 76 ngày {', '.join(kq['thieu'][:8])}"
                                   f"{'…' if len(kq['thieu']) > 8 else ''} – đang tính là chưa bán, anh nạp thêm "
                                   "file POS 76 các ngày này"]))
    p_tong = kq["tong_da"] / kq["tong_can"] * 100 if kq["tong_can"] else 0
    # (27/11/2026) anh Quí: 3 cột SL cần xử lý · SL đã xử lý · Tỉ lệ hoàn thành
    w = (40, 20, 20, 20)
    body += [_sec(f"TỔNG 20 MÃ · XONG {kq['so_xong']}/{len(kq['dong'])} MÃ"),
             mb._bang([_hang([_o_tieu_de(["Tổng"], w[0], "start"), _o_tieu_de(["SL cần", "xử lý"], w[1], "end"),
                              _o_tieu_de(["SL đã", "xử lý"], w[2], "end"), _o_tieu_de(["Tỉ lệ", "hoàn thành"], w[3], "end")],
                             MTKM_HL_BG, "4px"),
                       _hang([_t("20 mã", "sm", BLACK, True, flex=w[0]),
                              _t(so(kq["tong_can"]), "sm", GRAY, False, "end", w[1]),
                              _t(so(kq["tong_da"]), "sm", BLACK, True, "end", w[2]),
                              _t(f"{p_tong:.1f}%".replace(".", ","), "sm", mau(p_tong), True, "end", w[3])],
                             NEN_TONG, "4px")])]
    body2 = []
    for nk, ten_ng in NGANH:
        ds = sorted([x for x in kq["dong"] if x["nganh"] == nk and not x["xong"]], key=lambda x: -x["can_xl"])
        if not ds:
            continue
        rows = [_hang([_o_tieu_de(["Sản phẩm"], w[0], "start"), _o_tieu_de(["SL cần", "xử lý"], w[1], "end"),
                       _o_tieu_de(["SL đã", "xử lý"], w[2], "end"), _o_tieu_de(["Tỉ lệ", "hoàn thành"], w[3], "end")],
                      MTKM_HL_BG, "4px")]
        for x in ds:
            nhan = x["ten"] + (f" ({x['tt']})" if x["tt"] != "KD" else "")
            rows.append(_hang([_t(nhan, "xs", MTKM_GOLD_TEXT, True, flex=w[0]),
                               _t(so(x["can_xl"]), "xs", GRAY, False, "end", w[1]),
                               _t(so(x["da"]), "xs", BLACK, True, "end", w[2]),
                               _t(f"{x['pct']:.0f}%", "xs", mau(x["pct"]), True, "end", w[3])], None, "4px"))
        (body if nk in ("nuoc", "thuc_pham") else body2).extend([_sec(f"{ten_ng} · {len(ds)} mã"), mb._bang(rows)])
    # thẻ 1: tổng + nước + thực phẩm; thẻ 2: mỹ phẩm, hóa phẩm, ghi chú
    xong = [x for x in kq["dong"] if x["xong"]]
    if xong:
        body2.append(mb._ghi_chu("✅ Đã xử lý xong: " + " · ".join(x["ten"] for x in xong)))
    # nhận xét
    nuoc = [x for x in kq["dong"] if x["nganh"] == "nuoc"]
    can_nuoc = sum(x["can_xl"] for x in nuoc)
    con_tong = sum(x["con"] for x in kq["dong"])
    nx = (f"Còn {so(con_tong)} phải xử lý, trong đó 4 mã nước chiếm "
          f"{(sum(x['con'] for x in nuoc) / con_tong * 100) if con_tong else 0:.0f}% "
          f"({so(sum(x['con'] for x in nuoc))} chai/lon) – chỉ bán tại siêu thị nên phải chưng ụ lớn ngay "
          "quầy thu ngân + mời từng khách (C2 chanh còn cộng luôn vào mục tiêu C2). "
          "Các mã gia vị, mỹ phẩm nhỏ: chưng ụ + mời tại quầy là hết.") if kq["tong_can"] else ""
    if nx:
        body2.append(mb._nhan_xet(nx))
    nguon = []
    if kq["ngay_ton"]:
        nguon.append(f"tồn POS 322 ngày {_d(kq['ngay_ton']).strftime('%d/%m')}"
                     + (f" {kq['gio_ton']}" if kq.get("gio_ton") else ""))
    else:
        nguon.append("tồn chốt 26/11 (file công ty) trừ số bán")
    if kq["so_den"]:
        nguon.append(f"bán POS 76 đến {_d(kq['so_den']).strftime('%d/%m')}")
    body2.append(mb._ghi_chu("SL cần xử lý = tồn mốc − mức cần giữ (file công ty) · Tỉ lệ hoàn thành = SL đã xử lý ÷ SL cần xử lý · "
                            "Nguồn: " + " · ".join(nguon) + ". Mỗi ngày chỉ cần nạp POS 76."))
    phu = f"Ngày {_d(kq['ngay']).strftime('%d/%m/%Y')} · 20 mã · không chia tuần, chạy đến hết tồn"
    # (27/11/2026) 1 thẻ vượt giới hạn 30KB của LINE -> tách 2 thẻ (vuốt ngang)
    return [_bubble("TỒN KHO DÀI HẠN · 8363 (1/2)", [phu], body),
            _bubble("TỒN KHO DÀI HẠN · 8363 (2/2)", [phu], body2)]
