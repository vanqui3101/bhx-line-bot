"""
(04/12/2026) HOẠT NÁO 05–06/12 — Gói 2 (kỳ vọng 80tr), 16 mã của 8363 + mì Hảo Hảo thùng (thêm 22h16), GIAO THU NGÂN.
anh Quí chốt:
  - Lấy đúng 16 mã trong bảng "MỤC TIÊU – TỒN KHO – GIÁ BÁN · HÀNG HOẠT NÁO" (bỏ 8 mã thùng/lốc của gói).
  - Bảng 1 cột MỤC TIÊU + 1 cột ĐÃ BÁN theo SỐ LƯỢNG (không chia từng bạn).
  - MỖI NGÀY ĐỦ SỐ (05/12 và 06/12 mỗi ngày đều = số trong bảng, không dồn).
  - Chỉ đếm hàng TRẢ TIỀN, không đếm hàng tặng (quy tắc chung từ 21/11).
  - Hết 06/12 tự tắt (không hiện nữa).
Số bán lấy từ file POS 76 (excel_reader đếm theo TÊN sản phẩm -> payload["hoat_nao"]).
Bảng hiện: (1) thẻ thứ 3 khi đăng bài phân line / nút "mục tiêu từng bạn" của ngày có hoạt náo,
(2) lệnh "HOẠT NÁO" (hôm nay) hoặc "HOẠT NÁO dd/mm", (3) kèm thẻ CHỐT SỐ của ngày đó.
"""
import re
import unicodedata

# (tu, den) các ngày chạy — mục tiêu là MỖI NGÀY
DOT = {"tu": "2026-12-05", "den": "2026-12-06"}
# (11/12/2026) anh Quí: hoạt náo chạy lại 12–13/12 (T7 + CN), giữ Y NHƯ đợt 05–06/12 (Gói 2, 17 mã, mục tiêu từng mã,
#   bạn hoạt náo 40tr/ngày) -> danh sách các đợt
# (11/12/2026 16h30) anh Quí: đợt 12–13/12 mục tiêu doanh thu bạn hoạt náo 15tr/ngày (đợt 05–06/12 giữ 40tr)
# (11/12/2026 16h34) anh Quí: bảng đợt 12–13/12 gọn lại — bỏ các mã đợt trước không bán được, chỉ giữ mì, bia, nước
#   (C2, bỏ nước suối), dầu ăn, nước rửa chén, 888, Đầu Bếp tôm, giấy rút Lency
CAC_DOT = [dict(DOT, mt_ngay=40_000_000),
           {"tu": "2026-12-12", "den": "2026-12-13", "mt_ngay": 15_000_000,
            "ma": ["haohao", "tiger", "heineken", "c2", "meizan", "sieusach", "surf", "ng888", "daubep", "lency"]},
           # (19/12/2026 07h) anh Quí: hoạt náo chạy tiếp 19–20/12 (T7 + CN), giữ Y NHƯ đợt 12–13/12
           {"tu": "2026-12-19", "den": "2026-12-20", "mt_ngay": 15_000_000,
            "ma": ["haohao", "tiger", "heineken", "c2", "meizan", "sieusach", "surf", "ng888", "daubep", "lency"]}]

# key, tên hiện, đơn vị, mục tiêu/ngày, deal, mẫu tên POS (chữ HOA, có dấu)
SAN_PHAM = [
    ("hura_hd", "Bông lan cuộn Hura kem hạt dẻ 144g", "hộp", 40, "Mua 2 tặng 1", r"HURA.*HẠT DẺ"),
    ("hura_hs", "Bông lan cuộn Hura kem hạt sen 144g", "hộp", 40, "Mua 2 tặng 1", r"HURA.*HẠT SEN"),
    ("cf_muoi", "Cà phê muối Ông Bầu 220g", "hộp", 24, "35.000đ", r"CÀ PHÊ MUỐI.*ÔNG BẦU|ÔNG BẦU.*CÀ PHÊ MUỐI"),
    ("cf_suada", "Cà phê sữa đá Ông Bầu 240g", "hộp", 24, "35.000đ",
     r"CÀ PHÊ SỮA ĐÁ.*ÔNG BẦU|ÔNG BẦU.*CÀ PHÊ SỮA ĐÁ"),
    ("janbee", "Dầu đậu nành Janbee 2L", "chai", 30, "Mua 2L tặng 1L", r"JANBEE.*\b2\s*L\b"),
    ("omo", "Nước giặt OMO cửa trước oải hương 2.1kg", "túi", 50, "199.000đ / 2 túi",
     r"NƯỚC GIẶT OMO.*CỬA TRƯỚC.*OẢI HƯƠNG.*2[.,]1\s*KG"),
    ("sieusach", "Nước rửa chén Siêu Sạch chanh 3.5kg", "túi", 30, "99.000đ / 2 túi",
     r"RỬA CHÉN SIÊU SẠCH.*CHANH.*3[.,]5\s*KG"),
    ("orion", "Bộ quà Tết Orion Phúc 2", "hộp", 24, "99.000đ khi kèm bill bánh kẹo 100k", r"ORION PHÚC"),
    ("neptune", "Gạo thơm Neptune ST25+ Extra 5kg", "túi", 20, "234.000đ / 2 túi", r"NEPTUNE.*ST25.*5\s*KG"),
    ("st25hs", "Gạo thơm ST25 hương sữa 5kg", "túi", 20, "99.000đ", r"ST25 HƯƠNG SỮA.*5\s*KG"),
    ("meizan", "Dầu nành Meizan 2L", "chai", 30, "99.000đ", r"DẦU NÀNH MEIZAN.*\b2\s*L\b"),
    # file chương trình ghi "nước chấm cá cơm Đầu Bếp 800ml", 8363 đang bán "Đầu Bếp tôm 800ml" -> tính cả 2
    ("daubep", "Nước chấm Đầu Bếp 800ml", "chai", 40, "Mua 2 tặng 1", r"NƯỚC CHẤM.*ĐẦU BẾP.*800\s*ML"),
    ("thuanphat", "Nước mắm Thuận Phát 40N 610ml", "chai", 40, "Chai thứ 2 giảm 50%", r"THUẬN PHÁT 40N"),
    ("lency", "Giấy đa năng Lency 320 tờ 4 lớp", "gói", 160, "89.000đ / 4 gói", r"LENCY 320 TỜ 4 LỚP"),
    ("surf", "Nước rửa chén Surf chanh sả 3.2kg", "túi", 30, "99.000đ / 2 túi",
     r"RỬA CHÉN SURF CHANH SẢ.*3[.,]2\s*KG"),
    ("ng888", "Nước giặt xả 888 phấn thơm 3.2kg", "túi", 50, "169.000đ / 2 túi",
     r"888 HƯƠNG PHẤN THƠM.*3[.,]2\s*KG"),
    # (04/12/2026 22h16) anh Quí thêm: mì Hảo Hảo tôm chua cay THÙNG 30 gói — đếm THÙNG (gói lẻ không tính)
    ("haohao", "Mì Hảo Hảo tôm chua cay 75g thùng 30", "thùng", 30, "119.000đ / thùng",
     r"MÌ HẢO HẢO TÔM CHUA CAY 75\s*G\s*TH\s*30"),
    # (11/12/2026) đợt 12–13/12 thêm bia + nước theo poster hoạt náo — tính THÙNG 24 (lon/chai lẻ, lốc 6 cộng dồn
    #   cả ngày, đủ 24 tính 1 thùng); (11/12 16h50) anh Quí giao mỗi loại 10 thùng/ngày
    ("tiger", "Bia Tiger bạc lon 250ml", "thùng", 10, "Thùng 24 lon", r"BIA TIGER BẠC LON 250\s*ML"),
    ("heineken", "Bia Heineken Silver lon 250ml", "thùng", 10, "Thùng 24 lon", r"HEINEKEN SILVER LON 250\s*ML"),
    ("c2", "Trà xanh C2 chanh 225ml", "thùng", 10, "Giảm 10.000đ khi mua 2 thùng", r"C2 VỊ CHANH CHAI 225\s*ML"),
]
QUY_THUNG = {"tiger": 24, "heineken": 24, "c2": 24}  # (11/12/2026) đếm lon/chai rồi đổi ra thùng (phần lẻ bỏ)
KHONG_QUY_DOI = {"haohao"}  # mã tính theo thùng: 1 thùng = 1 (không nhân 30)
# (04/12/2026 22h20) anh Quí: Hảo Hảo bán GÓI LẺ thì cộng gói cả ngày, đủ 20 gói tính 1 thùng (20 -> 1, 40 -> 2,
#   55 -> 2, dưới 20 không tính). POS 76 chỉ có tổng gói/ngày nên tính theo tổng ngày.
_HAOHAO_GOI = re.compile(r"MÌ HẢO HẢO TÔM CHUA CAY 75\s*G(?!\s*TH)")
GOI_MOT_THUNG = 20
# (04/12/2026 22h20) BẠN HOẠT NÁO: bài phân line có mục "HOẠT NÁO" + 1 bạn (cả ngày) -> bạn đó nhận ĐỦ mục tiêu
#   doanh thu 40tr/ngày (80tr kỳ vọng / 2 ngày); cuối ngày bạn nhắn "hôm nay em hoạt náo được ..." (tổng doanh thu
#   bạn bán được — bot ghi số bạn báo, không đối chiếu POS được). Chỉ ăn 2 ngày hoạt náo.
MT_DOANH_THU_NGAY = 40_000_000


def mt_doanh_thu_ngay(ngay_str):
    """(11/12/2026) Mục tiêu doanh thu/ngày của bạn hoạt náo theo đợt."""
    for d in CAC_DOT:
        if d["tu"] <= (ngay_str or "") <= d["den"]:
            return d.get("mt_ngay", MT_DOANH_THU_NGAY)
    return MT_DOANH_THU_NGAY
_MAU = [(k, re.compile(p)) for k, _t, _dv, _mt, _deal, p in SAN_PHAM]
TEN_NGAN = {"hura_hd": "Hura hạt dẻ", "hura_hs": "Hura hạt sen", "cf_muoi": "CF muối", "cf_suada": "CF sữa đá",
            "janbee": "Janbee", "omo": "OMO", "sieusach": "Siêu Sạch", "orion": "Orion Phúc 2",
            "neptune": "Gạo Neptune", "st25hs": "Gạo ST25 hương sữa", "meizan": "Meizan", "daubep": "Đầu Bếp",
            "thuanphat": "Thuận Phát", "lency": "Lency", "surf": "Surf", "ng888": "888", "haohao": "Mì Hảo Hảo",
            "tiger": "Tiger bạc", "heineken": "Heineken Silver", "c2": "C2 chanh"}
_DV_NHIEU = ("THÙNG", "LỐC", "COMBO")  # đơn vị gộp nhiều cái -> nhân theo số trong tên (TH10, LỐC 4, COMBO 2)


def _nfc_hoa(s):
    return unicodedata.normalize("NFC", str(s or "")).upper()


def he_so(don_vi, ten_hoa):
    dv = _nfc_hoa(don_vi)
    if not any(x in dv for x in _DV_NHIEU):
        return 1
    m = re.search(r"(?:\bTH|LỐC|COMBO|\bX)\s*\*?\s*(\d+)", ten_hoa)
    return int(m.group(1)) if m else 1


def dem(ten_sp, don_vi, sl):
    """Trả về (key, số lượng quy đổi) nếu là mã hoạt náo, không thì (None, 0). Gọi cho dòng KHÔNG phải hàng tặng."""
    t = _nfc_hoa(ten_sp)
    for k, mau in _MAU:
        if mau.search(t):
            return k, (sl if k in KHONG_QUY_DOI else sl * he_so(don_vi, t))
    if _HAOHAO_GOI.search(t) and "GÓI" in _nfc_hoa(don_vi):
        return "haohao_goi", sl  # gói lẻ: đổi ra thùng ở chot_ngay()
    return None, 0


def chot_ngay(ban, tien_ma):
    """Cuối 1 ngày trong file: gói lẻ Hảo Hảo -> thùng (mỗi 20 gói = 1 thùng, phần lẻ bỏ).
    ban/tien_ma: {key: số lượng / tiền}. Trả về (ban_da_doi, tong_tien) — tiền gói lẻ chỉ tính phần đã đổi ra thùng."""
    ban = dict(ban)
    tien_ma = dict(tien_ma)
    goi = ban.pop("haohao_goi", 0.0)
    tien_goi = tien_ma.pop("haohao_goi", 0.0)
    if goi > 0:
        thung = int(goi // GOI_MOT_THUNG)
        if thung:
            ban["haohao"] = ban.get("haohao", 0.0) + thung
            tien_ma["haohao"] = tien_ma.get("haohao", 0.0) + tien_goi * (thung * GOI_MOT_THUNG / goi)
    for k, n in QUY_THUNG.items():  # (11/12/2026) bia/C2: lon -> thùng (đủ 24 mới tính 1), doanh thu giữ đủ
        if k in ban:
            ban[k] = float(int(ban[k] // n))
    return ({k: round(v, 3) for k, v in ban.items()}, round(sum(tien_ma.values())),
            {k: round(v) for k, v in tien_ma.items()})


def ban_hoat_nao_tu_phan_line(pl):
    """Tên các bạn ở mục HOẠT NÁO của bài phân line (đã lưu)."""
    import storage
    ten = []
    for x in (pl or {}).get("hoat_nao") or []:
        t = x.get("ten") or (storage.get_ten_ngan_tu_user_id(x["uid"]) if x.get("uid") else None)
        if t and t not in ten:
            ten.append(t)
    return ten


def dot_cua(ngay_str):
    return next((d for d in CAC_DOT if d["tu"] <= (ngay_str or "") <= d["den"]), None)


def co_hoat_nao(ngay_str):
    return any(d["tu"] <= (ngay_str or "") <= d["den"] for d in CAC_DOT)


def tinh(ngay_str):
    """Mục tiêu + đã bán từng mã của 1 ngày hoạt náo. None nếu ngày đó không có hoạt náo."""
    if not co_hoat_nao(ngay_str):
        return None
    import storage
    payload = storage.get_category_reports_range(ngay_str, ngay_str).get(ngay_str)
    gio = None
    try:
        ng, _st, _p, g = storage.get_latest_category_report()
        if ng == ngay_str:
            gio = g
    except Exception:
        pass
    co_so = bool(payload) and isinstance(payload.get("hoat_nao"), dict)
    ban = (payload or {}).get("hoat_nao") or {}
    dong = []
    ds_ma = (dot_cua(ngay_str) or {}).get("ma")
    for k, ten, dv, mt, deal, _p in SAN_PHAM:
        if ds_ma is None and k in QUY_THUNG:
            continue  # đợt cũ không có bia/C2
        if ds_ma is not None and k not in ds_ma:
            continue
        hn = float(ban.get(k, 0)) if co_so else None
        dong.append({"key": k, "ten": ten, "dv": dv, "mt": mt, "deal": deal, "ban": hn,
                     "pct": (hn / mt * 100) if (hn is not None and mt) else None})
    tien = float((payload or {}).get("hoat_nao_tien") or 0) if co_so else None
    tien_ma = (payload or {}).get("hoat_nao_tien_ma")
    if co_so and ds_ma is not None and isinstance(tien_ma, dict):  # (11/12/2026) chỉ cộng các mã của đợt
        tien = float(sum(v for k, v in tien_ma.items() if k in ds_ma))
    if ds_ma is not None:  # giữ đúng thứ tự anh liệt kê
        dong.sort(key=lambda x: ds_ma.index(x["key"]))    # bạn hoạt náo (bài phân line) + số bạn báo
    pl = storage.get_phan_line(ngay_str)
    bc = storage.get_bao_cao_ban_hang(ngay_str)
    ban_hn = []
    for t in ban_hoat_nao_tu_phan_line(pl):
        bao = ((bc.get(t) or {}).get("items") or {}).get("hoatnao")
        mt_hn = mt_doanh_thu_ngay(ngay_str)
        ban_hn.append({"ten": t, "mt": mt_hn, "bao": bao,
                       "pct": (bao / mt_hn * 100) if bao is not None else None})
    return {"ngay": ngay_str, "mt_hn": mt_doanh_thu_ngay(ngay_str), "dong": dong, "co_so": co_so, "gio": gio if co_so else None, "tien": tien,
            "co_phan_line": bool(pl), "ban_hn": ban_hn}


def build_the(kq):
    from muc_tieu_flex import _bubble, _hang, _t, _o_tieu_de, _hop_canh_bao, _sec, VANG, NEN_XANH, CHU_XANH
    from flex_builder import GRAY, GREEN, BLACK, RED, MTKM_HL_BG, MTKM_GOLD_TEXT

    def so(v):
        return "–" if v is None else (f"{v:.0f}" if abs(v - round(v)) < 1e-9 else f"{v:.1f}".replace(".", ","))

    # (04/12/2026) anh Quí: 1 cột MỤC TIÊU + 1 cột ĐÃ BÁN (số lượng) — đã bán tô màu theo mức đạt (bỏ cột % cho thẻ gọn)
    w = (54, 23, 23)
    rows = [_hang([_o_tieu_de(["Sản phẩm"], w[0], "start"), _o_tieu_de(["Mục tiêu"], w[1], "end"),
                   _o_tieu_de(["Đã bán"], w[2], "end")], MTKM_HL_BG, "4px")]
    for x in kq["dong"]:
        p = x["pct"]
        mau = GRAY if p is None else (GREEN if p >= 100 else (VANG if p >= 80 else RED))
        o_ten = {"type": "box", "layout": "vertical", "flex": w[0], "contents": [
            _t(x["ten"], "xs", MTKM_GOLD_TEXT, True), _t(x["deal"], "xxs", GRAY)]}
        rows.append(_hang([o_ten,
                           _t(f"{x['mt']} {x['dv']}" if x["mt"] else f"– {x['dv']}", "xs", GRAY, False, "end", w[1]),
                           _t(so(x["ban"]), "md", mau, True, "end", w[2])], None, "4px"))
    # (04/12/2026) anh Quí: cuối bảng thêm doanh thu tổng hôm nay nhờ bán các mã này
    t = kq.get("tien")
    rows.append(_hang([_t(f"DOANH THU HÔM NAY ({len(kq['dong'])} mã)", "sm", MTKM_GOLD_TEXT, True,
                          flex=w[0] + w[1] // 2),
                       _t("–" if t is None else (f"{t / 1e6:.2f}tr".replace(".", ",") if t >= 1e6
                                                  else f"{t / 1000:,.0f}k".replace(",", ".")),
                          "md", CHU_XANH, True, "end", w[2] + w[1] - w[1] // 2)], MTKM_HL_BG, "6px"))
    bang = {"type": "box", "layout": "vertical", "contents": rows, "borderWidth": "1px",
            "borderColor": "#E6DCC8", "cornerRadius": "6px"}

    def tien_txt(v):
        return f"{v / 1e6:.1f}tr".replace(".", ",").replace(",0tr", "tr") if v >= 1e6 else f"{v / 1000:,.0f}k".replace(",", ".")

    # (04/12/2026 22h20) 1. BẠN HOẠT NÁO — mục tiêu doanh thu 40tr/ngày, số bạn tự báo
    body = [_sec("1. BẠN HOẠT NÁO · MỤC TIÊU DOANH THU")]
    if kq["ban_hn"]:
        w2 = (34, 22, 26, 18)
        r2 = [_hang([_o_tieu_de(["Bạn"], w2[0], "start"), _o_tieu_de(["Mục tiêu"], w2[1], "end"),
                     _o_tieu_de(["Bạn báo"], w2[2], "end"), _o_tieu_de(["% đạt"], w2[3], "end")], MTKM_HL_BG, "4px")]
        for b in kq["ban_hn"]:
            p = b["pct"]
            mau = GRAY if p is None else (GREEN if p >= 100 else (VANG if p >= 80 else RED))
            r2.append(_hang([_t(b["ten"] + " (cả ngày)", "sm", MTKM_GOLD_TEXT, True, flex=w2[0]),
                             _t(tien_txt(b["mt"]), "sm", GRAY, False, "end", w2[1]),
                             _t("chưa báo" if b["bao"] is None else tien_txt(b["bao"]), "sm",
                                GRAY if b["bao"] is None else BLACK, b["bao"] is not None, "end", w2[2]),
                             _t(f"{p:.0f}%" if p is not None else "–", "sm", mau, True, "end", w2[3])], None, "5px"))
        body.append({"type": "box", "layout": "vertical", "contents": r2, "borderWidth": "1px",
                     "borderColor": "#E6DCC8", "cornerRadius": "6px"})
        body.append(_t("Cuối ngày bạn hoạt náo nhắn vào nhóm: \"hôm nay em hoạt náo được …\" (tổng doanh thu bạn "
                       "bán được, VD 35tr2)", "xxs", GRAY, margin="sm"))
    else:
        body.append(_hop_canh_bao(["Bài phân line chưa có mục HOẠT NÁO – anh thêm dòng \"HOẠT NÁO\" + tên bạn "
                                   f"(1 bạn cả ngày, nhận đủ {kq['mt_hn'] / 1e6:g}tr)" if kq["co_phan_line"] else
                                   f"Chưa có bài phân line ngày này – có mục HOẠT NÁO + tên bạn thì bot giao "
                                   f"{kq['mt_hn'] / 1e6:g}tr"]))
    # 2. 17 MÃ HOẠT NÁO — số lượng theo POS
    body += [_sec(f"2. {len(kq['dong'])} MÃ HOẠT NÁO · SỐ BÁN THEO POS"), bang]
    ngay_txt = f"{kq['ngay'][8:10]}/{kq['ngay'][5:7]}"
    if kq["co_so"]:
        dat = sum(1 for x in kq["dong"] if (x["pct"] or 0) >= 100)
        co_mt = sum(1 for x in kq["dong"] if x["mt"])
        chua_ban = [TEN_NGAN.get(x["key"], x["ten"]) for x in kq["dong"] if not x["ban"]]
        dong_tt = [_t(f"Đạt {dat}/{co_mt} mã có mục tiêu" + (f" · số POS lúc {kq['gio']}" if kq.get("gio") else ""),
                      "sm", CHU_XANH, True)]
        if chua_ban:
            dong_tt.append(_t("Chưa bán được: " + ", ".join(chua_ban), "xxs", RED))
        body.append({"type": "box", "layout": "vertical", "paddingAll": "8px", "backgroundColor": NEN_XANH,
                     "cornerRadius": "6px", "contents": dong_tt, "margin": "md"})
    else:
        body.append(_hop_canh_bao([f"Chưa có số bán ngày {ngay_txt} – anh nạp file POS 76 để bot cập nhật cột Đã bán"]))
    body.append(_t("Mục tiêu tính cho MỖI NGÀY hoạt náo (không dồn) · chỉ đếm hàng trả tiền, không đếm hàng "
                   "tặng · combo/thùng/lốc quy ra từng cái · Hảo Hảo gói lẻ: đủ 20 gói tính 1 thùng · bia, C2 lon/chai "
                   "lẻ: đủ 24 tính 1 thùng · doanh thu "
                   "chưa VAT theo POS · gõ HOẠT NÁO để xem số mới nhất", "xxs", GRAY, margin="md"))
    # (04/12/2026) anh Quí: tiêu đề "HOẠT NÁO NGÀY dd/mm", dưới là "Gói 2 · doanh thu kỳ vọng 80tr"
    return _bubble(f"HOẠT NÁO NGÀY {ngay_txt}/{kq['ngay'][:4]}", ["Gói 2 · doanh thu kỳ vọng 80tr"], body)


def the_ngay(ngay_str):
    """(alt, bubble) của ngày hoạt náo, None nếu ngày đó không có hoạt náo."""
    kq = tinh(ngay_str)
    if kq is None:
        return None
    return f"Hoạt náo {ngay_str[8:10]}/{ngay_str[5:7]}", build_the(kq)
