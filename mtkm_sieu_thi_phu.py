"""
MTKM CHO SIÊU THỊ PHỤ (15/11/2026) — anh Quí làm giúp siêu thị bạn, TÁCH RIÊNG HOÀN TOÀN khỏi 8363.

- Hiện có: 14536 Mỹ Xuyên — chỉ đo NẤM (mục tiêu doanh thu nấm cả tháng 10,6tr).
- Nguồn: file POS 76 (Doanh thu chi tiết) của siêu thị đó; nấm = Nhóm hàng "Nấm Các Loại" (giống 8363),
  tiền = "Thành tiền phải thu khách hàng (chưa VAT)".
- Số lưu riêng ở bảng mtkm_st_phu (ma_st, ngay) — không ghi vào bảng MTKM/thưởng/chốt số/mục tiêu của 8363.
- Mục tiêu ngày lăn: (mục tiêu tháng − lũy kế tới hết hôm trước) ÷ số ngày còn lại (tính cả hôm nay)
  -> bán dư/thiếu hôm nay thì ngày sau tự giảm/tăng.
- Chia theo ca: sáng 40% / chiều 60%, mỗi ca 3 bạn chia đều (thu ngân và fresh cùng ca như nhau, không ghi tên).
- Lệnh: "MTKM 14536" / "MTKM MX" / "MTKM Mỹ Xuyên". Gửi file POS 76 của 14536 vào chat -> bot trả ngay bảng.
"""
import calendar
import re
import unicodedata
from datetime import datetime, timedelta

import openpyxl

import storage

MA_ST_CHINH = "8363"
CAU_HINH = {
    "14536": {
        "ten": "MỸ XUYÊN",
        "bi_danh": ["14536", "mx", "my xuyen"],
        "muc_tieu_nam_thang": 10_600_000,
        "so_ban_moi_ca": 3,
        "ty_le_sang": 0.4,
        # (02/12/2026) anh Quí: từ T12 Mỹ Xuyên đo 3 mục theo MỤC TIÊU NGÀY CỐ ĐỊNH, chỉ chia ca (không chia từng bạn):
        #   ca sáng 30% / chiều 70%. Ngày nào thiếu -> phần thiếu chia đều cho các ngày còn lại của tháng
        #   (cộng thêm vào mục tiêu cố định); bán dư thì bù phần thiếu, không bao giờ thấp hơn mục tiêu cố định.
        "thang": {
            "2026-12": {"tu": "2026-12-02", "ty_le_sang": 0.3,
                        "muc": [("ca_trung", "Cá + trứng", "tien", 1_800_000),
                                ("thit", "Thịt", "kg", 39),
                                ("nam", "Nấm", "tien", 400_000),
                                # (02/12/2026) táo chạy giống 8363: Táo Nam Phi 500g, 02–09/12, cố định 10 hộp/ngày,
                                # thiếu thì chia đều cho các ngày còn lại tới 09/12 (làm tròn lên hộp)
                                ("tao", "Táo Nam Phi 500g", "hop", 10, {"tu": "2026-12-02", "den": "2026-12-09"})]},
        },
    },
}
NHOM_NAM = "Nấm Các Loại"
NGANH_CA = "thủy hải sản các loại"      # cá = Ngành hàng Thủy hải sản
PT_TRUNG = "trứng các loại"             # trứng = "Ngành hàng - Phân tích" (file MX ghi Ngành hàng trứng là "Rau củ")
NGANH_THIT = "thịt gia cầm gia súc các loại"
COT_MOI = ("ca_trung", "thit", "tao")
COT_SO = ("nam",) + COT_MOI
_COT_CAN = ("Ngày xuất", "Mã siêu thị", "Nhóm hàng", "Thành tiền phải thu khách hàng (chưa VAT)")


def _conn():
    conn = storage._connect()
    conn.execute("""CREATE TABLE IF NOT EXISTS mtkm_st_phu (
        ma_st TEXT, ngay TEXT, ten_st TEXT, nam REAL, gio TEXT, PRIMARY KEY (ma_st, ngay))""")
    cot = {r[1] for r in conn.execute("PRAGMA table_info(mtkm_st_phu)")}
    for c in COT_MOI:  # (02/12/2026) thêm cá+trứng (tiền), thịt (kg), táo Nam Phi 500g (hộp)
        if c not in cot:
            conn.execute(f"ALTER TABLE mtkm_st_phu ADD COLUMN {c} REAL")
    return conn


def _ma(v):
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def _khong_dau(s):
    s = unicodedata.normalize("NFD", str(s or "").lower().replace("đ", "d"))
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def _ngay_str(v):
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    s = str(v or "").strip()
    for f in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s[:10], f).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def doc_file(path):
    """Đọc file POS 76. Trả về (theo_st, cac_ma):
      theo_st = {ma_st phụ: {"ten_st": .., "ngay": {yyyy-mm-dd: tiền nấm}}}  (chỉ siêu thị trong CAU_HINH)
      cac_ma  = tập mã siêu thị có trong file; None nếu không phải file POS 76."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        try:
            header = [str(c).strip() if c is not None else "" for c in next(it)]
        except StopIteration:
            return {}, None
        if not all(c in header for c in _COT_CAN):
            return {}, None
        i_ng, i_st, i_nh, i_tt = (header.index(c) for c in _COT_CAN)
        i_ten = header.index("Tên siêu thị") if "Tên siêu thị" in header else None
        hx = lambda c: header.index(c) if c in header else None  # noqa: E731
        i_nganh, i_pt, i_dv, i_sp, i_sl, i_ht = (hx("Ngành hàng"), hx("Ngành hàng - Phân tích"), hx("Đơn vị"),
                                                 hx("Tên sản phẩm"), hx("SL thực xuất"), hx("Tên hình thức xuất bán"))
        co_moi = None not in (i_nganh, i_pt, i_dv, i_sp, i_sl)
        from excel_reader import he_so_kg_thit, TAO_NAM_PHI_500_RE

        def _o(row, i):
            return row[i] if (i is not None and i < len(row)) else None
        theo_st, cac_ma = {}, set()
        for row in it:
            if i_st >= len(row) or row[i_st] in (None, ""):
                continue
            ma = _ma(row[i_st])
            cac_ma.add(ma)
            if ma not in CAU_HINH:
                continue
            ngay = _ngay_str(row[i_ng])
            if not ngay:
                continue
            o = theo_st.setdefault(ma, {"ten_st": "", "ngay": {}})
            if not o["ten_st"] and i_ten is not None and row[i_ten]:
                o["ten_st"] = str(row[i_ten]).strip()
            v = o["ngay"].setdefault(ngay, {"nam": 0.0, **{c: (0.0 if co_moi else None) for c in COT_MOI}})
            try:
                tt = float(row[i_tt] or 0)
            except (TypeError, ValueError):
                tt = 0.0
            ten_sp = unicodedata.normalize("NFC", str(_o(row, i_sp) or "")).strip().upper()
            # (29/11/2026) nấm không tính miến tươi (giống 8363)
            if str(row[i_nh] or "").strip() == NHOM_NAM and "MIẾN" not in ten_sp:
                v["nam"] += tt
            if not co_moi:
                continue
            nganh = unicodedata.normalize("NFC", str(_o(row, i_nganh) or "")).strip().lower()
            pt = unicodedata.normalize("NFC", str(_o(row, i_pt) or "")).strip().lower()
            la_tang = "TẶNG" in unicodedata.normalize("NFC", str(_o(row, i_ht) or "")).upper()
            try:
                sl = float(_o(row, i_sl) or 0)
            except (TypeError, ValueError):
                sl = 0.0
            if pt == PT_TRUNG or nganh == NGANH_CA:
                v["ca_trung"] += tt
            elif nganh == NGANH_THIT and not la_tang:
                v["thit"] += sl * he_so_kg_thit(str(_o(row, i_dv) or ""), ten_sp)
            if not la_tang and TAO_NAM_PHI_500_RE.search(ten_sp):  # giống 8363: số hộp trả tiền
                v["tao"] += sl
        return theo_st, cac_ma
    finally:
        wb.close()


def luu(theo_st, gio):
    conn = _conn()
    with conn:
        for ma, o in theo_st.items():
            for ngay, v in o["ngay"].items():
                if not isinstance(v, dict):
                    v = {"nam": v}
                # Số bán trong ngày chỉ tăng dần theo giờ xuất file -> giữ số LỚN HƠN từng mục, để file cũ nạp sau
                # (vd file sáng nạp qua Drive sau file chiều gửi LINE) không đè số mới.
                cu = conn.execute(f"SELECT {', '.join(COT_SO)}, gio FROM mtkm_st_phu WHERE ma_st = ? AND ngay = ?",
                                  (ma, ngay)).fetchone()
                moi = {k: v.get(k) for k in COT_SO}
                g = gio
                if cu:
                    for i, k in enumerate(COT_SO):
                        if cu[i] is not None and (moi[k] is None or cu[i] > moi[k]):
                            moi[k] = cu[i]
                    if cu[0] is not None and v.get("nam", 0) < cu[0]:
                        g = cu[len(COT_SO)]  # file cũ hơn -> giữ giờ cập nhật cũ
                moi["nam"] = moi["nam"] or 0.0
                conn.execute(f"INSERT INTO mtkm_st_phu (ma_st, ngay, ten_st, {', '.join(COT_SO)}, gio) "
                             f"VALUES (?, ?, ?, {', '.join('?' for _ in COT_SO)}, ?) ON CONFLICT(ma_st, ngay) DO UPDATE SET "
                             "ten_st=excluded.ten_st, " + ", ".join(f"{k}=excluded.{k}" for k in COT_SO)
                             + ", gio=excluded.gio",
                             (ma, ngay, o["ten_st"], *(moi[k] for k in COT_SO), g))
    conn.close()


def tom_tat(theo_st):
    ds = []
    for ma, o in theo_st.items():
        ngay = sorted(o["ngay"])
        ds.append(f"{ma} {CAU_HINH[ma]['ten']} ({len(ngay)} ngày "
                  f"{datetime.strptime(ngay[0], '%Y-%m-%d').strftime('%d/%m')}–"
                  f"{datetime.strptime(ngay[-1], '%Y-%m-%d').strftime('%d/%m')})")
    return "✅ Đã cập nhật MTKM siêu thị " + ", ".join(ds) + "."


def nhan_dien_lenh(text):
    """'MTKM 14536' / 'MTKM MX' / 'MTKM Mỹ Xuyên' -> mã siêu thị phụ; không phải thì None."""
    t = re.sub(r"\s+", " ", _khong_dau(text)).strip()
    m = re.match(r"^(mtkm|muc tieu khuyen mai)\s+(.+)$", t)
    if not m:
        return None
    du = m.group(2).strip()
    for ma, ch in CAU_HINH.items():
        if du in ch["bi_danh"]:
            return ma
    return None


def _tinh_theo_ngay(ma_st, ch, cfg, rows):
    """(02/12/2026) Kiểu T12: mục tiêu ngày CỐ ĐỊNH từng mục + dồn phần thiếu (chia đều các ngày còn lại tháng).
    rows: [(ngay, nam, ca_trung, thit, tao, gio)] đã sắp xếp. Ngày không có số của 1 mục thì bỏ qua (không tính thiếu).
    Mục có giai đoạn riêng ({"tu","den"}, vd táo 02–09/12): chỉ hiện trong giai đoạn, phần thiếu chia cho các ngày
    còn lại tới "den". Mục đếm hộp ("hop") làm tròn LÊN số nguyên."""
    import math
    ngay_bc, gio = rows[-1][0], rows[-1][-1]
    d = datetime.strptime(ngay_bc, "%Y-%m-%d").date()
    tu = max(datetime.strptime(cfg["tu"], "%Y-%m-%d").date(), d.replace(day=1))
    cuoi = d.replace(day=calendar.monthrange(d.year, d.month)[1])
    con_ngay = (cuoi - d).days + 1
    theo = {r[0]: dict(zip(COT_SO, r[1:-1])) for r in rows}
    thieu_file = []
    x = tu
    while x < d:
        if x.strftime("%Y-%m-%d") not in theo:
            thieu_file.append(x.strftime("%d/%m"))
        x += timedelta(days=1)
    muc = []
    for key, ten, kieu, co_dinh, *gd in cfg["muc"]:
        gd = gd[0] if gd else {}
        tu_m = max(tu, datetime.strptime(gd["tu"], "%Y-%m-%d").date()) if gd.get("tu") else tu
        den_m = min(cuoi, datetime.strptime(gd["den"], "%Y-%m-%d").date()) if gd.get("den") else cuoi
        if not (tu_m <= d <= den_m):
            continue  # ngoài giai đoạn của mục -> không hiện
        con_m = (den_m - d).days + 1
        no = 0.0  # tổng thiếu (+) / dư (−) các ngày trước
        x = tu_m
        while x < d:
            v = (theo.get(x.strftime("%Y-%m-%d")) or {}).get(key)
            if v is not None:
                no += co_dinh - v
            x += timedelta(days=1)
        mt = max(co_dinh, co_dinh + no / con_m)
        if kieu == "hop":
            mt = math.ceil(mt - 1e-9)
            sang = round(mt * cfg["ty_le_sang"])
            chieu = mt - sang
        else:
            sang, chieu = mt * cfg["ty_le_sang"], mt * (1 - cfg["ty_le_sang"])
        hn = (theo.get(ngay_bc) or {}).get(key)
        muc.append({"key": key, "ten": ten, "kieu": kieu, "co_dinh": co_dinh, "mt": mt, "no": max(no, 0.0),
                    "sang": sang, "chieu": chieu, "hom_nay": hn, "con_ngay": con_m,
                    "den": den_m.strftime("%d/%m") if gd.get("den") else None,
                    "pct": (hn / mt * 100) if (hn is not None and mt) else None})
    return {"kieu": "ngay", "ma_st": ma_st, "ten": ch["ten"], "ngay": ngay_bc, "gio": gio or "",
            "ty_le_sang": cfg["ty_le_sang"], "con_ngay": con_ngay, "muc": muc, "thieu": thieu_file}


def tinh(ma_st):
    """Số cho thẻ: ngày báo cáo = ngày mới nhất đã có số của siêu thị đó."""
    ch = CAU_HINH[ma_st]
    conn = _conn()
    try:
        rows_moi = conn.execute(f"SELECT ngay, {', '.join(COT_SO)}, gio FROM mtkm_st_phu WHERE ma_st = ? "
                                "ORDER BY ngay", (ma_st,)).fetchall()
    finally:
        conn.close()
    if rows_moi:
        cfg = (ch.get("thang") or {}).get(rows_moi[-1][0][:7])
        if cfg:
            return _tinh_theo_ngay(ma_st, ch, cfg, rows_moi)
    conn = _conn()
    try:
        rows = conn.execute("SELECT ngay, nam, gio, ten_st FROM mtkm_st_phu WHERE ma_st = ? ORDER BY ngay",
                            (ma_st,)).fetchall()
    finally:
        conn.close()
    if not rows:
        return None
    ngay_bc, nam_bc, gio, _ten = rows[-1]
    d = datetime.strptime(ngay_bc, "%Y-%m-%d")
    dau = d.replace(day=1)
    so_ngay_thang = calendar.monthrange(d.year, d.month)[1]
    theo_ngay = {r[0]: r[1] for r in rows}
    truoc = [dau + timedelta(days=i) for i in range(d.day - 1)]
    lk_truoc = sum(theo_ngay.get(x.strftime("%Y-%m-%d"), 0.0) for x in truoc)
    thieu = [x.strftime("%d/%m") for x in truoc if x.strftime("%Y-%m-%d") not in theo_ngay]
    mt_thang = ch["muc_tieu_nam_thang"]
    con_ngay = so_ngay_thang - d.day + 1
    mt_ngay = max(mt_thang - lk_truoc, 0) / con_ngay
    sang = mt_ngay * ch["ty_le_sang"]
    return {
        "ma_st": ma_st, "ten": ch["ten"], "ngay": ngay_bc, "gio": gio or "", "mt_thang": mt_thang,
        "lk_truoc": lk_truoc, "hom_nay": nam_bc, "mt_ngay": mt_ngay, "con_ngay": con_ngay,
        "so_ngay_truoc": d.day - 1, "can_pct": (d.day - 1) / so_ngay_thang * 100,
        "sang": sang, "chieu": mt_ngay - sang, "so_ban": ch["so_ban_moi_ca"], "thieu": thieu,
        "ty_le_sang": ch["ty_le_sang"],
    }


def _build_the_ngay(kq):
    """(02/12/2026) Thẻ T12: (1) siêu thị — MT ngày · đã bán · %; (2) MT ca sáng · ca chiều."""
    import menu_bot as m
    from muc_tieu_flex import _bubble, _sec, _hang, _t, _o_tieu_de, _hop_canh_bao
    from flex_builder import GRAY, GREEN, BLACK, RED, MTKM_HL_BG, MTKM_GOLD_TEXT

    def f(v, kieu):
        if v is None:
            return "–"
        if kieu == "kg":
            return f"{v:.1f}".replace(".", ",")
        if kieu == "hop":
            return f"{v:.0f}"
        return (f"{v / 1e6:.2f}tr".replace(".", ",") if v >= 1_000_000
                else f"{v / 1000:,.0f}k".replace(",", "."))

    def dv(kieu):
        return {"kg": " (kg)", "hop": " (hộp)"}.get(kieu, "")

    def du(kieu):  # đơn vị sau số trong ghi chú
        return {"kg": "kg", "hop": " hộp"}.get(kieu, "")

    d = datetime.strptime(kq["ngay"], "%Y-%m-%d")
    ps = round(kq["ty_le_sang"] * 100)
    # 1. Siêu thị: mục tiêu ngày + đã bán
    w = (34, 24, 24, 18)
    r1 = [_hang([_o_tieu_de(["Mục"], w[0], "start"), _o_tieu_de(["Mục tiêu", "ngày"], w[1], "end"),
                 _o_tieu_de(["Đã bán"], w[2], "end"), _o_tieu_de(["% đạt"], w[3], "end")], MTKM_HL_BG, "4px")]
    for x in kq["muc"]:
        p = x["pct"]
        mau = GRAY if p is None else (GREEN if p >= 100 else (m.VANG if p >= 80 else RED))
        r1.append(_hang([_t(x["ten"] + dv(x["kieu"]), "xs", MTKM_GOLD_TEXT, True, flex=w[0]),
                         _t(f(x["mt"], x["kieu"]), "sm", GRAY, False, "end", w[1]),
                         _t(f(x["hom_nay"], x["kieu"]), "sm", BLACK, True, "end", w[2]),
                         _t(f"{p:.0f}%" if p is not None else "–", "sm", mau, True, "end", w[3])], None, "4px"))
    # 2. Chia ca
    w2 = (34, 33, 33)
    r2 = [_hang([_o_tieu_de(["Mục"], w2[0], "start"), _o_tieu_de(["Ca sáng", f"{ps}%"], w2[1], "end"),
                 _o_tieu_de(["Ca chiều", f"{100 - ps}%"], w2[2], "end")], MTKM_HL_BG, "4px")]
    for x in kq["muc"]:
        r2.append(_hang([_t(x["ten"] + dv(x["kieu"]), "xs", MTKM_GOLD_TEXT, True, flex=w2[0]),
                         _t(f(x["sang"], x["kieu"]), "sm", BLACK, True, "end", w2[1]),
                         _t(f(x["chieu"], x["kieu"]), "sm", BLACK, True, "end", w2[2])], None, "4px"))
    body = []
    if kq["thieu"]:
        body.append(_hop_canh_bao([f"⚠ Chưa có số ngày {', '.join(kq['thieu'][:8])} – anh gửi thêm file POS 76 "
                                   "các ngày này (ngày thiếu số chưa tính dồn)"]))
    body += [_sec(f"1. MỤC TIÊU NGÀY {d.strftime('%d/%m')} · SIÊU THỊ"), m._bang(r1)]
    co_dinh = " · ".join(f"{x['ten']} {f(x['co_dinh'], x['kieu'])}{du(x['kieu'])}"
                         + (f" (tới {x['den']})" if x.get("den") else "") for x in kq["muc"])
    ghi = (f"Mục tiêu cố định mỗi ngày: {co_dinh} · ngày nào thiếu thì phần thiếu chia đều cho các ngày còn lại "
           "của tháng (táo: tới hết đợt)")
    dang_don = [f"{x['ten']} thiếu {f(x['no'], x['kieu'])}{du(x['kieu'])} → +"
                f"{f(x['mt'] - x['co_dinh'], x['kieu'])}{du(x['kieu'])}/ngày"
                for x in kq["muc"] if x["mt"] > x["co_dinh"] + 1e-9]
    if dang_don:
        ghi += " · đang dồn: " + "; ".join(dang_don)
    body.append(m._ghi_chu(ghi))
    body += [_sec("2. MỤC TIÊU THEO CA"), m._bang(r2),
             m._ghi_chu(f"Ca sáng {ps}% · ca chiều {100 - ps}% mục tiêu ngày của siêu thị (đã gồm phần dồn)")]
    # nhận xét
    gio = kq["gio"]
    dat = [x["ten"] for x in kq["muc"] if (x["pct"] or 0) >= 100]
    chua = [x for x in kq["muc"] if (x["pct"] or 0) < 100 and x["hom_nay"] is not None]
    cau = []
    if dat:
        cau.append("Đã đạt: " + ", ".join(dat))
    if chua:
        if gio and gio < "14:00":
            sau = [f"{x['ten']} {f(x['hom_nay'], x['kieu'])}/{f(x['sang'], x['kieu'])}" for x in chua
                   if x["hom_nay"] < x["sang"]]
            if sau:
                cau.append(f"tới {gio} chưa đủ phần ca sáng: " + ", ".join(sau))
        else:
            cau.append("còn thiếu: " + ", ".join(f"{x['ten']} {f(x['mt'] - x['hom_nay'], x['kieu'])}"
                                                 f"{du(x['kieu'])}" for x in chua))
    if cau:
        body.append(m._nhan_xet("; ".join(cau) + "."))
    phu = f"Ngày {d.strftime('%d/%m/%Y')}" + (f" · cập nhật {gio}" if gio else "") + " · nguồn POS 76"
    return _bubble(f"MTKM · {kq['ma_st']} {kq['ten']}", [phu], body)


def build_the(kq):
    if kq.get("kieu") == "ngay":
        return _build_the_ngay(kq)
    import menu_bot as m
    from muc_tieu_flex import _bubble, _sec, _hang, _t, _o_tieu_de, _hop_canh_bao, NEN_TONG
    from flex_builder import GRAY, GREEN, BLACK, RED, MTKM_HL_BG, MTKM_GOLD_TEXT

    def k(v):
        return f"{v / 1000:,.0f}k".replace(",", ".")

    def tr(v):
        return f"{v / 1e6:.2f}tr".replace(".", ",")

    def mau(p, can):
        return GREEN if p >= can - 1e-9 else (m.VANG if p >= can * 0.8 else RED)

    d = datetime.strptime(kq["ngay"], "%Y-%m-%d")
    lk = kq["lk_truoc"] + kq["hom_nay"]
    p_ngay = kq["hom_nay"] / kq["mt_ngay"] * 100 if kq["mt_ngay"] else 100.0
    p_thang = lk / kq["mt_thang"] * 100 if kq["mt_thang"] else 0.0
    can = kq["can_pct"]
    body = []
    if kq["thieu"]:
        body.append(_hop_canh_bao([f"⚠ Chưa có số ngày {', '.join(kq['thieu'][:8])}"
                                   f"{'…' if len(kq['thieu']) > 8 else ''} – đang tính là 0, anh gửi thêm file "
                                   "POS 76 các ngày này"]))
    w = (30, 24, 24, 22)
    r1 = [_hang([_o_tieu_de(["Mục"], w[0], "start"), _o_tieu_de(["Mục tiêu"], w[1], "end"),
                 _o_tieu_de(["Đã bán"], w[2], "end"), _o_tieu_de(["% đạt"], w[3], "end")], MTKM_HL_BG, "4px"),
          _hang([_t(f"Nấm · ngày {d.strftime('%d/%m')}", "xs", MTKM_GOLD_TEXT, True, flex=w[0]),
                 _t(k(kq["mt_ngay"]), "sm", GRAY, False, "end", w[1]),
                 _t(k(kq["hom_nay"]), "sm", BLACK, True, "end", w[2]),
                 _t(f"{p_ngay:.0f}%", "sm", mau(p_ngay, 100), True, "end", w[3])], None, "4px"),
          _hang([_t("Nấm · lũy kế tháng", "xs", MTKM_GOLD_TEXT, True, flex=w[0]),
                 _t(tr(kq["mt_thang"]), "sm", GRAY, False, "end", w[1]),
                 _t(tr(lk), "sm", BLACK, True, "end", w[2]),
                 _t(f"{p_thang:.0f}%", "sm", mau(p_thang, can), True, "end", w[3])], NEN_TONG, "4px")]
    con_thieu = max(kq["mt_thang"] - kq["lk_truoc"], 0)
    body += [_sec("1. MTKM NGÀY · SIÊU THỊ"), m._bang(r1),
             m._ghi_chu(f"Mục tiêu tháng {tr(kq['mt_thang'])} · còn thiếu {tr(con_thieu)} chia đều "
                        f"{kq['con_ngay']} ngày còn lại → ngày {d.strftime('%d/%m')} cần {k(kq['mt_ngay'])} · "
                        f"tiến độ cần {can:.0f}%")]
    n = kq["so_ban"]
    ps = round(kq["ty_le_sang"] * 100)
    w2 = (30, 24, 24, 22)
    r2 = [_hang([_o_tieu_de(["Ca"], w2[0], "start"), _o_tieu_de(["Mục tiêu", "cả ca"], w2[1], "end"),
                 _o_tieu_de(["Thu ngân", "mỗi bạn"], w2[2], "end"), _o_tieu_de(["Fresh", "mỗi bạn"], w2[3], "end")],
                MTKM_HL_BG, "4px")]
    for ten, v in ((f"Sáng ({ps}%)", kq["sang"]), (f"Chiều ({100 - ps}%)", kq["chieu"])):
        r2.append(_hang([_t(ten, "xs", MTKM_GOLD_TEXT, True, flex=w2[0]), _t(k(v), "sm", GRAY, False, "end", w2[1]),
                         _t(k(v / n), "sm", BLACK, True, "end", w2[2]), _t(k(v / n), "sm", BLACK, True, "end", w2[3])],
                        None, "4px"))
    body += [_sec("2. MỤC TIÊU NGÀY · THU NGÂN / FRESH"), m._bang(r2),
             m._ghi_chu(f"Mỗi ca {n} bạn, chia đều mục tiêu ca · bán dư/thiếu hôm nay thì ngày mai tự giảm/tăng")]
    # nhận xét
    nx = f"Lũy kế {p_thang:.0f}% (cần {can:.0f}%)"
    if kq["so_ngay_truoc"]:
        tb = kq["lk_truoc"] / kq["so_ngay_truoc"]
        lech = (kq["mt_ngay"] / tb * 100 - 100) if tb else 0
        nx += (f": {kq['so_ngay_truoc']} ngày TB {k(tb)}/ngày, từ nay cần {k(kq['mt_ngay'])}/ngày "
               f"({'+' if lech >= 0 else '−'}{abs(lech):.0f}%)")
    gio = kq["gio"]
    if kq["hom_nay"] >= kq["mt_ngay"]:
        nx += f". Ngày {d.strftime('%d/%m')} đã đạt mục tiêu ({k(kq['hom_nay'])})."
    elif gio and gio < "14:00" and kq["hom_nay"] < kq["sang"]:
        nx += (f". Tới {gio} bán {k(kq['hom_nay'])}, ca sáng cần {k(kq['sang'])} – còn thiếu "
               f"{k(kq['sang'] - kq['hom_nay'])} trước khi đổi ca.")
    else:
        nx += (f". {'Tới ' + gio + ' b' if gio else 'B'}án {k(kq['hom_nay'])}/{k(kq['mt_ngay'])} – còn thiếu "
               f"{k(kq['mt_ngay'] - kq['hom_nay'])}.")
    body.append(m._nhan_xet(nx))
    phu = f"Ngày {d.strftime('%d/%m/%Y')}" + (f" · cập nhật {gio}" if gio else "") + " · nguồn POS 76"
    return _bubble(f"MTKM · {kq['ma_st']} {kq['ten']}", [phu], body)
