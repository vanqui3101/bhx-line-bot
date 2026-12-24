# -*- coding: utf-8 -*-
"""(24/12/2026) BẢNG ĐO LƯỜNG TỪNG BẠN THEO THÁNG — anh Quí chốt.

Mỗi bạn 1 bảng tháng gồm 3 phần (không có tỉ lệ / điểm tổng):
  • BÁN KM   : % đạt mục tiêu KM (mỗi mục tối đa 100% rồi lấy trung bình; không báo cáo = 0%),
               trung bình các ngày có mục tiêu; tách theo vị trí; 3 mục yếu nhất.
  • BÁO CÁO  : số ngày có gửi báo cáo bán cuối ngày / số ngày có mục tiêu.
  • CHẤP HÀNH: chấm công (trễ / bỏ ca / không chấm), NVĐD xác nhận hoàn tất CV siêu thị,
               lịch bận (nộp trễ / trùng off), chấm điểm siêu thị (Thi).
Bảng từng ngày: Ngày | Vị trí | Bán KM | Báo cáo | Chấm công | Việc giao.

Menu (anh gõ "menu nhân viên" trong nhóm): 7 nút tên (trừ Son).
  - Anh Quí bấm tên ai -> bảng bạn đó hiện TRONG NHÓM.
  - Bạn bấm tên MÌNH -> bot GỬI RIÊNG bảng cho bạn đó.
  - Bạn bấm tên người khác -> báo lỗi ngay trong nhóm.
Cuối tháng 21h05 bot gửi riêng anh bảng xếp hạng (Bán KM thấp -> cao).
"""
import calendar
import json
from datetime import datetime, timedelta

import storage
import muc_tieu_ngay
import cham_cong
import lich_ban

NV = ["Mi", "Quyên", "Sang", "Thi", "Ánh", "Linh", "Tiền"]  # có mục tiêu (xếp hạng tháng)
NV_CHAM_CONG = ["Son"]  # (24/12/2026) không có mục tiêu -> bảng chỉ có chấm công
MENU = NV + NV_CHAM_CONG
VT_TEN = {"thu_ngan": "Thu ngân", "fresh": "Fresh", "fmcg": "FMCG"}
XANH, DO, XAM, CHU, NEN = "#0F6E56", "#E24B4A", "#999999", "#333333", "#F1EFE8"


# ---------------------------------------------------------------------------
# LƯU SỐ MỖI NGÀY (để bài phân line bị xóa vẫn còn mục tiêu từng bạn)
# ---------------------------------------------------------------------------
def _tinh_snapshot(ngay):
    kq = muc_tieu_ngay.tinh_chot_so(ngay)
    if kq is None or not kq.get("co_phan_line"):
        return None
    luu = {vt: [{k: d.get(k) for k in ("ten", "ca", "mt", "bc", "pct", "da_bao")}
                for d in kq["bang"].get(vt, {}).get("dong", [])]
           for vt in ("thu_ngan", "fresh")}
    luu["bao_vuot"] = kq.get("bao_vuot") or []
    luu["fmcg"] = kq.get("fmcg") or {}
    return luu


def luu_ngay(ngay):
    """Lưu số mục tiêu + báo cáo từng bạn của 1 ngày (ghi đè). True nếu đã lưu."""
    luu = _tinh_snapshot(ngay)
    if not luu:
        return False
    storage.save_chot_so(ngay, luu)
    return True


def so_lieu_ngay(ngay):
    """Còn bài phân line -> tính trực tiếp (có cả báo cáo sửa sau); không thì lấy số đã lưu."""
    if storage.get_phan_line(ngay):
        try:
            s = _tinh_snapshot(ngay)
            if s:
                return s
        except Exception:
            pass
    snap = dict(storage.get_chot_so_gan_nhat(ngay, 1)).get(ngay)
    return snap


# ---------------------------------------------------------------------------
# GHÉP SỐ TỪNG BẠN
# ---------------------------------------------------------------------------
def _ban_ngay(snap, ten):
    """-> {"vt": [..], "pct": % | None, "da_bao": bool, "mt": {}, "bc": {}} hoặc None (không có trong line)."""
    if not snap:
        return None
    vts, mt, bc, da_bao, co = [], {}, {}, False, False
    for vt in ("thu_ngan", "fresh"):
        for d in snap.get(vt) or []:
            if d.get("ten") != ten:
                continue
            m = {k: v for k, v in (d.get("mt") or {}).items() if v}
            if not m:
                continue
            co = True
            vts.append(vt)
            for k, v in m.items():
                mt[k] = mt.get(k, 0) + v
                bc[k] = bc.get(k, 0) + (((d.get("bc") or {}).get(k)) or 0)
            da_bao = da_bao or bool(d.get("da_bao"))
    fmcg = snap.get("fmcg") or {}
    if any(ten in (fmcg.get(ca) or []) for ca in ("sang", "chieu")):
        vts.append("fmcg")
    if not vts:
        return None
    pct = None
    if co:
        ps = [min(bc.get(k, 0) / v, 1.0) for k, v in mt.items()]
        pct = (sum(ps) / len(ps) * 100) if (ps and da_bao) else 0.0
    return {"vt": vts, "pct": pct, "da_bao": da_bao, "mt": mt if da_bao else mt, "bc": bc if da_bao else {}}


def _cham_cong_ngay(ngay):
    """{ten: {"kq": dung/tre/bo_ca/khong_cham/off, "phut": n, "luc": "HH:MM"}} hoặc {} nếu chưa có số."""
    data, luc_nap, _, _ = cham_cong.lay(ngay)
    if not data:
        return {}
    gio = {c["ma"]: c["luc"] for c in data["cham"]}
    kq = {}
    for p in data["phan_ca"]:
        if not p["cas"]:
            kq[p["ten"]] = {"kq": "off"}
    for ma, ct in cham_cong.danh_gia(data, luc_nap)["chi_tiet"].items():
        if ct["kq"]:
            kq[ct["ten"]] = {"kq": ct["kq"], "phut": ct["phut"], "luc": gio.get(ma, "")}
    return kq


def _viec_giao_thang(nam, thang):
    """{(ngay, ten): [(loai, ok)]} từ nhắc việc NVĐD / chấm điểm."""
    conn = storage._connect()
    try:
        try:
            rows = conn.execute("SELECT ngay, loai, ten, xac_nhan_luc FROM nhac_viec_xac_nhan WHERE ngay LIKE ?",
                                (f"{nam:04d}-{thang:02d}-%",)).fetchall()
        except Exception:
            rows = []
    finally:
        conn.close()
    kq = {}
    for ngay, loai, ten, luc in rows:
        if ten in NV:
            kq.setdefault((ngay, ten), []).append((loai, bool(luc)))
    return kq


def _lich_ban_thang(nam, thang):
    """-> (số đợt trong tháng, {ten: số lỗi}) — lỗi = nộp sau giờ chốt / trùng off."""
    conn = lich_ban._conn()
    try:
        dots = [r[0] for r in conn.execute("SELECT tuan_bd FROM lich_ban_dot WHERE tuan_bd LIKE ?",
                                           (f"{nam:04d}-{thang:02d}-%",)).fetchall()]
        try:
            tre = conn.execute("SELECT tuan_bd, ten FROM lich_ban_tre_log WHERE tuan_bd LIKE ?",
                               (f"{nam:04d}-{thang:02d}-%",)).fetchall()
        except Exception:
            tre = []
    finally:
        conn.close()
    loi = {}
    for tuan, ten in set(tre):
        loi[ten] = loi.get(ten, 0) + 1
    for tuan in dots:
        dk = lich_ban.lay_dang_ky(tuan)
        for ten in dk:
            if lich_ban.tim_trung_off(dk, ten):
                loi[ten] = loi.get(ten, 0) + 1
    return len(dots), loi


def _ngay_den(nam, thang, hom_nay):
    if (nam, thang) == (hom_nay.year, hom_nay.month):
        return hom_nay.day
    return calendar.monthrange(nam, thang)[1]


def tinh_ban(ten, nam, thang, hom_nay, _cache=None):
    """Toàn bộ số tháng của 1 bạn."""
    c = _cache if _cache is not None else {}
    den = _ngay_den(nam, thang, hom_nay)
    if "viec" not in c:
        c["viec"] = _viec_giao_thang(nam, thang)
        c["lich"] = _lich_ban_thang(nam, thang)
        c["ngay"] = {}
    ngays = []
    for d in range(1, den + 1):
        ngay = f"{nam:04d}-{thang:02d}-{d:02d}"
        if ngay not in c["ngay"]:
            c["ngay"][ngay] = (so_lieu_ngay(ngay), _cham_cong_ngay(ngay))
        snap, cc = c["ngay"][ngay]
        ban = _ban_ngay(snap, ten)
        ch = cc.get(ten)
        viec = c["viec"].get((ngay, ten), [])
        if ban is None and not ch and not viec:
            trang = "chua_co" if not cc and not snap else "off"
        elif ch and ch.get("kq") == "off" and (ban is None or ban["pct"] is None) and not viec:
            trang = "off"
        else:
            trang = "lam"
        ngays.append({"ngay": ngay, "trang": trang, "ban": ban, "cham": ch, "viec": viec})
    # tổng hợp
    lam = [x for x in ngays if x["trang"] == "lam"]
    co_mt = [x for x in lam if x["ban"] and x["ban"]["pct"] is not None]
    ban_km = (sum(x["ban"]["pct"] for x in co_mt) / len(co_mt)) if co_mt else None
    bao_cao = (sum(1 for x in co_mt if x["ban"]["da_bao"]) / len(co_mt) * 100) if co_mt else None
    theo_vt = {}
    for x in co_mt:
        vt = next((v for v in x["ban"]["vt"] if v != "fmcg"), "thu_ngan")
        t = theo_vt.setdefault(vt, [0.0, 0])
        t[0] += x["ban"]["pct"]
        t[1] += 1
    muc = {}
    for x in co_mt:
        for k, v in x["ban"]["mt"].items():
            m = muc.setdefault(k, [0.0, 0.0])
            m[0] += min(x["ban"]["bc"].get(k, 0), v)
            m[1] += v
    yeu = sorted(((k, m[0] / m[1] * 100) for k, m in muc.items() if m[1]), key=lambda t: t[1])[:3]
    cc_dg = [x["cham"] for x in lam if x["cham"] and x["cham"].get("kq") in ("dung", "tre", "bo_ca", "khong_cham")]
    tre = [x for x in cc_dg if x["kq"] == "tre"]
    nv = [ok for x in ngays for loai, ok in x["viec"] if loai == "nvdd"]
    cd = [ok for x in ngays for loai, ok in x["viec"] if loai == "cham_diem"]
    so_dot, loi_lich = c["lich"]
    lb_loi = min(loi_lich.get(ten, 0), so_dot) if so_dot else loi_lich.get(ten, 0)
    tong = len(cc_dg) + len(nv) + len(cd) + so_dot
    dat = (sum(1 for x in cc_dg if x["kq"] == "dung") + sum(nv) + sum(cd) + max(so_dot - lb_loi, 0))
    return {
        "ten": ten, "nam": nam, "thang": thang, "den": den, "ngays": ngays,
        "so_lam": len(lam), "so_off": sum(1 for x in ngays if x["trang"] == "off"),
        "ban_km": ban_km, "bao_cao": bao_cao, "so_bao": sum(1 for x in co_mt if x["ban"]["da_bao"]),
        "so_mt": len(co_mt),
        "chap_hanh": (dat / tong * 100) if tong else None,
        "cc": {"dung": len(cc_dg) - len(tre) - sum(1 for x in cc_dg if x["kq"] in ("bo_ca", "khong_cham")),
               "tong": len(cc_dg), "tre": len(tre), "phut": sum(x.get("phut", 0) for x in tre),
               "bo_ca": sum(1 for x in cc_dg if x["kq"] == "bo_ca"),
               "khong_cham": sum(1 for x in cc_dg if x["kq"] == "khong_cham")},
        "nvdd": (sum(nv), len(nv)), "cham_diem": (sum(cd), len(cd)), "lich_ban": (max(so_dot - lb_loi, 0), so_dot),
        "theo_vt": {vt: (t[0] / t[1], t[1]) for vt, t in theo_vt.items()},
        "yeu": [((muc_tieu_ngay.MUC.get(k) or {}).get("ten", k), p) for k, p in yeu],
    }


# ---------------------------------------------------------------------------
# THẺ FLEX
# ---------------------------------------------------------------------------
def _t(text, **kw):
    o = {"type": "text", "text": str(text) if str(text) else " ", "wrap": True}
    o.update(kw)
    return o


def _pt(p):
    return "—" if p is None else f"{round(p)}%"


def _mau_pct(p, nguong=80):
    return XAM if p is None else (XANH if p >= nguong else DO)


def _ty(a, b):
    return f"{a}/{b}"


def _the_tong(kq):
    t = kq["ten"]
    ca = kq["cc"]
    kpi = {"type": "box", "layout": "horizontal", "spacing": "sm", "contents": [
        {"type": "box", "layout": "vertical", "backgroundColor": NEN, "cornerRadius": "8px", "paddingAll": "8px",
         "flex": 1, "contents": [_t(ten, size="xxs", color=XAM), _t(_pt(p), size="lg", weight="bold", color=_mau_pct(p, ng))]}
        for ten, p, ng in (("Bán KM", kq["ban_km"], 80), ("Báo cáo", kq["bao_cao"], 90),
                           ("Chấp hành", kq["chap_hanh"], 90))]}
    cc_txt = f"đúng giờ {ca['dung']}/{ca['tong']}"
    loi = []
    if ca["tre"]:
        loi.append(f"trễ {ca['tre']} lần ({ca['phut']}p)")
    if ca["bo_ca"]:
        loi.append(f"bỏ ca {ca['bo_ca']}")
    if ca["khong_cham"]:
        loi.append(f"không chấm {ca['khong_cham']}")
    ch = [_t("Chấp hành gồm:", size="sm", weight="bold", color=CHU),
          _t("• Chấm công: " + (" · ".join(loi) + " · " if loi else "") + (cc_txt if ca["tong"] else "chưa có số"),
             size="sm", color=DO if loi else CHU)]
    for nhan, (a, b) in (("NVĐD xác nhận hoàn tất CV siêu thị", kq["nvdd"]),
                         ("Lịch bận đúng hạn, không trùng off", kq["lich_ban"])):
        if b:
            ch.append(_t(f"• {nhan}: {_ty(a, b)}", size="sm", color=DO if a < b else CHU))
    if kq["cham_diem"][1]:
        a, b = kq["cham_diem"]
        ch.append(_t(f"• Báo xong chấm điểm siêu thị: {_ty(a, b)}", size="sm", color=DO if a < b else CHU))
    vt = " · ".join(f"{VT_TEN.get(v, v)} {_pt(p)} ({n} ngày)" for v, (p, n) in
                    sorted(kq["theo_vt"].items(), key=lambda x: -x[1][1])) or "chưa có mục tiêu"
    yeu = " · ".join(f"{ten} {_pt(p)}" for ten, p in kq["yeu"]) or "—"
    body = [kpi, {"type": "separator", "margin": "md"}, {"type": "box", "layout": "vertical", "margin": "md",
                                                          "spacing": "xs", "contents": ch},
            {"type": "separator", "margin": "md"},
            _t(f"Bán KM theo vị trí: {vt}", size="sm", color=CHU, margin="md"),
            _t(f"Mục yếu nhất: {yeu}", size="sm", color=CHU),
            _t(f"Báo cáo bán cuối ngày: {kq['so_bao']}/{kq['so_mt']} ngày", size="sm", color=CHU)]
    return {"type": "bubble", "size": "giga",
            "header": {"type": "box", "layout": "vertical", "backgroundColor": "#E1F5EE", "contents": [
                _t(f"📊 {t.upper()} – THÁNG {kq['thang']}/{kq['nam']}", weight="bold", size="lg", color="#085041"),
                _t(f"Tính tới {kq['den']:02d}/{kq['thang']:02d} · {kq['so_lam']} ngày làm · {kq['so_off']} ngày off",
                   size="sm", color=XANH)]},
            "body": {"type": "box", "layout": "vertical", "contents": body},
            "footer": {"type": "box", "layout": "vertical", "contents": [
                _t("Bán KM: mỗi mục tối đa 100% rồi lấy trung bình · Không báo cáo bán = 0% · Đỏ = chưa đạt",
                   size="xxs", color=XAM)]}}


def _o(text, flex, color=CHU, align="center", bold=False):
    return _t(text, flex=flex, size="xs", color=color, align=align, weight="bold" if bold else "regular")


def _dong_ngay(x):
    d = x["ngay"][8:10] + "/" + x["ngay"][5:7]
    if x["trang"] != "lam":
        return {"type": "box", "layout": "horizontal", "paddingTop": "4px", "paddingBottom": "4px", "contents": [
            _o(d, 3, XAM, "start"), _o("off" if x["trang"] == "off" else "chưa có số", 14, XAM, "start")]}
    b = x["ban"]
    vt = " ".join(VT_TEN[v] for v in b["vt"]) if b else "—"
    if b and b["pct"] is not None:
        ban, mb = _pt(b["pct"]), (DO if b["pct"] < 80 else CHU)
        bc, mbc = ("✓", XANH) if b["da_bao"] else ("✗", DO)
    else:
        ban, mb, bc, mbc = "—", XAM, "—", XAM
    ch = x["cham"] or {}
    k = ch.get("kq")
    if k == "dung":
        cc, mcc = ch.get("luc") or "✓", XANH
    elif k == "tre":
        cc, mcc = f"trễ {ch.get('phut')}p", DO
    elif k == "bo_ca":
        cc, mcc = "bỏ ca", DO
    elif k == "khong_cham":
        cc, mcc = "không chấm", DO
    else:
        cc, mcc = "—", XAM
    if x["viec"]:
        hong = [l for l, ok in x["viec"] if not ok]
        ten_v = {"nvdd": "NVĐD", "cham_diem": "chấm điểm"}
        vg = ("✗ " + ", ".join(ten_v.get(l, l) for l in hong)) if hong else "✓ " + ", ".join(
            ten_v.get(l, l) for l, _ in x["viec"])
        mvg = DO if hong else XANH
    else:
        vg, mvg = "—", XAM
    return {"type": "box", "layout": "horizontal", "paddingTop": "4px", "paddingBottom": "4px", "contents": [
        _o(d, 3, CHU, "start"), _o(vt, 3), _o(ban, 2, mb, bold=mb == DO), _o(bc, 2, mbc),
        _o(cc, 3, mcc), _o(vg, 3, mvg)]}


def _the_ngay(kq, tu, den):
    hdr = {"type": "box", "layout": "horizontal", "contents": [
        _o("Ngày", 3, XAM, "start"), _o("Vị trí", 3, XAM), _o("Bán KM", 2, XAM), _o("Báo cáo", 2, XAM),
        _o("Chấm công", 3, XAM), _o("Việc giao", 3, XAM)]}
    rows = [hdr, {"type": "separator", "margin": "sm"}]
    for x in kq["ngays"][tu:den]:
        rows.append(_dong_ngay(x))
    return {"type": "bubble", "size": "giga",
            "header": {"type": "box", "layout": "vertical", "contents": [
                _t(f"{kq['ten']} – ngày {tu + 1:02d}–{min(den, len(kq['ngays'])):02d}/{kq['thang']:02d}",
                   weight="bold", size="md", color=CHU)]},
            "body": {"type": "box", "layout": "vertical", "contents": rows}}


def the_ban(kq):
    """Carousel: thẻ tổng + các thẻ ngày (16 ngày/thẻ)."""
    the = [_the_tong(kq)]
    n = len(kq["ngays"])
    for tu in range(0, n, 16):
        the.append(_the_ngay(kq, tu, min(tu + 16, n)))
    return {"type": "flex", "altText": f"Bảng tháng {kq['thang']} của {kq['ten']}",
            "contents": {"type": "carousel", "contents": the}}


def the_menu(nam, thang):
    nut = [{"type": "button", "style": "secondary", "height": "sm", "flex": 1,
            "action": {"type": "postback", "label": ten, "data": f"mtnv|{ten}"}} for ten in MENU]
    hang = [{"type": "box", "layout": "horizontal", "spacing": "sm", "contents": nut[i:i + 2]}
            for i in range(0, len(nut), 2)]
    if len(MENU) % 2:
        hang[-1]["contents"].append({"type": "box", "layout": "vertical", "flex": 1, "contents": [_t(".", size="xs", color="#FFFFFF")]})
    hang.append({"type": "separator", "margin": "md"})
    hang.append({"type": "button", "style": "primary", "color": "#1D9E75", "height": "sm", "margin": "md",
                 "action": {"type": "postback", "label": "🏁 Xếp hạng tháng", "data": "mtnv_xh"}})
    return {"type": "flex", "altText": "Menu bảng tháng nhân viên",
            "contents": {"type": "bubble", "header": {"type": "box", "layout": "vertical",
                                                      "backgroundColor": "#E1F5EE", "contents": [
                _t(f"📊 BẢNG THÁNG {thang}/{nam}", weight="bold", size="lg", color="#085041"),
                _t("Bấm đúng tên của mình – bot gửi riêng bảng cho bạn", size="xs", color=XANH)]},
                         "body": {"type": "box", "layout": "vertical", "spacing": "sm", "contents": hang}}}


def xep_hang(nam, thang, hom_nay):
    c = {}
    ds = [tinh_ban(t, nam, thang, hom_nay, c) for t in NV]
    ds.sort(key=lambda k: (k["ban_km"] is None, k["ban_km"] if k["ban_km"] is not None else 0))
    return ds


def the_xep_hang(nam, thang, hom_nay):
    ds = xep_hang(nam, thang, hom_nay)
    hdr = {"type": "box", "layout": "horizontal", "contents": [
        _o("#", 1, XAM, "start"), _o("Tên", 3, XAM, "start"), _o("Bán KM", 3, XAM), _o("Báo cáo", 3, XAM),
        _o("Chấp hành", 3, XAM), _o("Vị trí mạnh", 4, XAM)]}
    rows = [hdr, {"type": "separator", "margin": "sm"}]
    for i, k in enumerate(ds, 1):
        manh = max(k["theo_vt"].items(), key=lambda x: (x[1][1] >= 3, x[1][0]))[0] if k["theo_vt"] else None
        rows.append({"type": "box", "layout": "horizontal", "paddingTop": "6px", "paddingBottom": "6px", "contents": [
            _o(i, 1, CHU, "start"), _o(k["ten"], 3, CHU, "start", True),
            _o(_pt(k["ban_km"]), 3, _mau_pct(k["ban_km"], 80), bold=True),
            _o(_pt(k["bao_cao"]), 3, _mau_pct(k["bao_cao"], 90)),
            _o(_pt(k["chap_hanh"]), 3, _mau_pct(k["chap_hanh"], 90)),
            _o(VT_TEN.get(manh, "—") if manh else "—", 4)]})
        rows.append({"type": "separator"})
    den = _ngay_den(nam, thang, hom_nay)
    return {"type": "flex", "altText": f"Xếp hạng tháng {thang}/{nam}",
            "contents": {"type": "bubble", "size": "giga",
                         "header": {"type": "box", "layout": "vertical", "backgroundColor": "#E1F5EE", "contents": [
                             _t(f"🏁 XẾP HẠNG THÁNG {thang}/{nam}", weight="bold", size="lg", color="#085041"),
                             _t(f"Tính tới {den:02d}/{thang:02d} · xếp theo Bán KM thấp → cao", size="sm", color=XANH)]},
                         "body": {"type": "box", "layout": "vertical", "contents": rows},
                         "footer": {"type": "box", "layout": "vertical", "contents": [
                             _t("Chấp hành gồm: chấm công (trễ / bỏ ca / không chấm), NVĐD xác nhận, lịch bận, "
                                "chấm điểm siêu thị · Đỏ = chưa đạt", size="xxs", color=XAM)]}}}


# ---------------------------------------------------------------------------
# (24/12/2026) BẢNG CHỈ CÓ CHẤM CÔNG (Son — không có mục tiêu)
# ---------------------------------------------------------------------------
def the_cham_cong(kq):
    ca = kq["cc"]
    pct = (ca["dung"] / ca["tong"] * 100) if ca["tong"] else None
    loi = []
    if ca["tre"]:
        loi.append(f"Trễ: {ca['tre']} lần ({ca['phut']} phút)")
    if ca["bo_ca"]:
        loi.append(f"Bỏ ca: {ca['bo_ca']}")
    if ca["khong_cham"]:
        loi.append(f"Không chấm: {ca['khong_cham']}")
    tong = {"type": "bubble", "size": "giga",
            "header": {"type": "box", "layout": "vertical", "backgroundColor": "#E1F5EE", "contents": [
                _t(f"🕐 {kq['ten'].upper()} – CHẤM CÔNG THÁNG {kq['thang']}/{kq['nam']}", weight="bold", size="lg",
                   color="#085041"),
                _t(f"Tính tới {kq['den']:02d}/{kq['thang']:02d} · {kq['so_lam']} ngày làm · {kq['so_off']} ngày off",
                   size="sm", color=XANH)]},
            "body": {"type": "box", "layout": "vertical", "spacing": "sm", "contents": [
                {"type": "box", "layout": "vertical", "backgroundColor": NEN, "cornerRadius": "8px", "paddingAll": "8px",
                 "contents": [_t("Đúng giờ", size="xxs", color=XAM),
                              _t(f"{_pt(pct)}  ({ca['dung']}/{ca['tong']} ngày)" if ca["tong"] else "chưa có số",
                                 size="lg", weight="bold", color=_mau_pct(pct, 90))]}]
                + [_t("• " + x, size="sm", color=DO) for x in loi]
                + ([] if loi or not ca["tong"] else [_t("👍 Không trễ, không bỏ ca.", size="sm", color=XANH)])},
            "footer": {"type": "box", "layout": "vertical", "contents": [
                _t("Trễ: chấm sau giờ vào ca bắt đầu · Bỏ ca: không có ca bắt đầu trong bản chấm", size="xxs", color=XAM)]}}
    the = [tong]
    n = len(kq["ngays"])
    for tu in range(0, n, 16):
        rows = [{"type": "box", "layout": "horizontal", "contents": [_o("Ngày", 3, XAM, "start"), _o("Chấm công", 6, XAM)]},
                {"type": "separator", "margin": "sm"}]
        for x in kq["ngays"][tu:min(tu + 16, n)]:
            d = x["ngay"][8:10] + "/" + x["ngay"][5:7]
            ch = x["cham"] or {}
            k = ch.get("kq")
            if k == "dung":
                v, m = ch.get("luc") or "✓", XANH
            elif k == "tre":
                v, m = f"{ch.get('luc')} · trễ {ch.get('phut')}p", DO
            elif k == "bo_ca":
                v, m = f"bỏ ca · chấm {ch.get('luc')}", DO
            elif k == "khong_cham":
                v, m = "không chấm", DO
            elif k == "off":
                v, m = "off", XAM
            else:
                v, m = "chưa có số", XAM
            rows.append({"type": "box", "layout": "horizontal", "paddingTop": "4px", "paddingBottom": "4px",
                         "contents": [_o(d, 3, CHU if k else XAM, "start"), _o(v, 6, m)]})
        the.append({"type": "bubble", "size": "giga",
                    "header": {"type": "box", "layout": "vertical", "contents": [
                        _t(f"{kq['ten']} – ngày {tu + 1:02d}–{min(tu + 16, n):02d}/{kq['thang']:02d}",
                           weight="bold", size="md", color=CHU)]},
                    "body": {"type": "box", "layout": "vertical", "contents": rows}})
    return {"type": "flex", "altText": f"Chấm công tháng {kq['thang']} của {kq['ten']}",
            "contents": {"type": "carousel", "contents": the}}


def the_cho(ten, nam, thang, hom_nay):
    """Thẻ đúng loại cho từng bạn (Son: chỉ chấm công)."""
    kq = tinh_ban(ten, nam, thang, hom_nay)
    return the_cham_cong(kq) if ten in NV_CHAM_CONG else the_ban(kq)
