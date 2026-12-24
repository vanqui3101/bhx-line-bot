# -*- coding: utf-8 -*-
"""(24/12/2026) KIỂM TRA CHẤM CÔNG HẰNG NGÀY — anh Quí yêu cầu.

Số lấy từ BHXWork (Phân ca tuần + Xác nhận công ca siêu thị) bằng việc chạy tự
động trên Chrome máy anh (mỗi tiếng 13h57–20h57), nạp lên bot qua /cham-cong/nap.
Bot đối chiếu:
  - TRỄ: có ca bắt đầu nhưng chấm sau giờ vào ca đó (ca 1 vào 5h30, chấm 5h31 là trễ).
  - BỎ CA: bản chấm không có ca bắt đầu (phân 1-2-3, chấm 2-3).
  - KHÔNG CHẤM: có phân ca, đã tới giờ vào ca mà không có tên trên trang chấm công.
Báo cáo nhắn riêng anh khi có số sau 17h55 (thường ~18h00), dự phòng 18h15.
Gõ "chấm công" trong nhóm (hoặc anh nhắn riêng) -> bot trả lời bảng mới nhất (miễn phí).
"""
import hashlib
import json
import re
import unicodedata
from datetime import datetime

import storage

# Chỉ lưu MÃ BĂM của khóa (khóa thật nằm trong việc chạy tự động trên máy anh).
KHOA_BAM = "856d7669f4e95fa79536196032339eacd2c753c174a790cb24e95c51df31e41f"
MA_QUAN_LY = "227216"  # anh Quí — không tính vào báo cáo
CA_BD = {1: "05:30", 2: "08:00", 3: "12:00", 4: "14:00", 5: "16:00", 6: "18:00"}
# (24/12/2026) anh Quí: giờ vào ca riêng từng bạn (theo mã NV, dự phòng theo tên) — Son vào ca 1 lúc 6h00
GIO_RIENG = {"237175": {1: "06:00"}}
GIO_RIENG_TEN = {"Son": {1: "06:00"}}


def gio_vao_ca(ma, ten, ca):
    """Giờ bắt đầu ca của 1 bạn (có giờ riêng thì lấy giờ riêng)."""
    rieng = GIO_RIENG.get(str(ma)) or GIO_RIENG_TEN.get(str(ten or "").strip()) or {}
    return rieng.get(ca, CA_BD[ca])
LUC_HET_NGAY = "23:59"  # nạp số ngày đã qua -> coi như đã hết ngày (xét đủ mọi ca)

_LENH = re.compile(r"^\s*cham\s*cong(?:\s+(\d{1,2})\s*[/-]\s*(\d{1,2}))?\s*[.!?]*\s*$")
_LENH_THANG = re.compile(r"^\s*cham\s*cong\s*thang(?:\s*(\d{1,2})(?:\s*[/-]\s*(\d{4}))?)?\s*[.!?]*\s*$")


def _khong_dau(s):
    s = unicodedata.normalize("NFD", s or "")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D").lower()


def doc_lenh(text):
    """None nếu không phải lệnh; (None, None) = hôm nay; (dd, mm) = ngày chỉ định."""
    m = _LENH.match(_khong_dau(text))
    if not m:
        return None
    return (int(m.group(1)), int(m.group(2))) if m.group(1) else (None, None)


def doc_lenh_thang(text):
    """None nếu không phải lệnh tháng; (None, None) = tháng này; (thang, nam|None)."""
    m = _LENH_THANG.match(_khong_dau(text))
    if not m:
        return None
    if not m.group(1):
        return (None, None)
    return (int(m.group(1)), int(m.group(2)) if m.group(2) else None)


def khoa_dung(khoa):
    return bool(khoa) and hashlib.sha256(str(khoa).encode()).hexdigest() == KHOA_BAM


def _conn():
    conn = storage._connect()
    conn.execute("""CREATE TABLE IF NOT EXISTS cham_cong (
        ngay TEXT PRIMARY KEY, data_json TEXT, luc_nap TEXT, loi TEXT, luc_loi TEXT)""")
    conn.execute("CREATE TABLE IF NOT EXISTS cham_cong_moc (ngay TEXT, moc TEXT, PRIMARY KEY (ngay, moc))")
    return conn


def luu_so(ngay, data, luc):
    conn = _conn()
    try:
        conn.execute("INSERT INTO cham_cong (ngay, data_json, luc_nap) VALUES (?,?,?) "
                     "ON CONFLICT(ngay) DO UPDATE SET data_json=excluded.data_json, luc_nap=excluded.luc_nap",
                     (ngay, json.dumps(data, ensure_ascii=False), luc))
        conn.commit()
    finally:
        conn.close()


def luu_loi(ngay, loi, luc):
    conn = _conn()
    try:
        conn.execute("INSERT INTO cham_cong (ngay, loi, luc_loi) VALUES (?,?,?) "
                     "ON CONFLICT(ngay) DO UPDATE SET loi=excluded.loi, luc_loi=excluded.luc_loi",
                     (ngay, str(loi)[:200], luc))
        conn.commit()
    finally:
        conn.close()


def lay(ngay):
    """(data | None, luc_nap, loi, luc_loi)"""
    conn = _conn()
    try:
        r = conn.execute("SELECT data_json, luc_nap, loi, luc_loi FROM cham_cong WHERE ngay=?", (ngay,)).fetchone()
    finally:
        conn.close()
    if not r:
        return None, None, None, None
    return (json.loads(r[0]) if r[0] else None), r[1], r[2], r[3]


def da_moc(ngay, moc):
    conn = _conn()
    try:
        return conn.execute("SELECT 1 FROM cham_cong_moc WHERE ngay=? AND moc=?", (ngay, moc)).fetchone() is not None
    finally:
        conn.close()


def dat_moc(ngay, moc):
    conn = _conn()
    try:
        conn.execute("INSERT OR IGNORE INTO cham_cong_moc (ngay, moc) VALUES (?,?)", (ngay, moc))
        conn.commit()
    finally:
        conn.close()


# ---------------------------------------------------------------------------
def kiem_tra_du_lieu(data):
    """Chuẩn hóa dữ liệu nạp lên. Trả (data_chuan, loi)."""
    if not isinstance(data, dict):
        return None, "du lieu khong hop le"
    phan_ca, cham = [], []
    for p in data.get("phan_ca") or []:
        ma = str(p.get("ma") or "").strip()
        if not ma:
            continue
        cas = sorted({int(c) for c in (p.get("cas") or []) if str(c).isdigit() and 1 <= int(c) <= 6})
        phan_ca.append({"ma": ma, "ten": str(p.get("ten") or ma).strip(), "cas": cas})
    for c in data.get("cham") or []:
        ma = str(c.get("ma") or "").strip()
        luc = str(c.get("luc") or "").strip()
        if not ma or not re.match(r"^\d{1,2}:\d{2}$", luc):
            continue
        cas = sorted({int(x) for x in (c.get("cas") or []) if str(x).isdigit() and 1 <= int(x) <= 6})
        cham.append({"ma": ma, "ten": str(c.get("ten") or ma).strip(), "cas": cas, "luc": luc.zfill(5)})
    if not phan_ca:
        return None, "khong doc duoc phan ca"
    if not any(p["cas"] for p in phan_ca if p["ma"] != MA_QUAN_LY):
        return None, "phan ca trong (trang chua tai xong)"
    return {"phan_ca": phan_ca, "cham": cham}, None


def gop_cham(cu, moi):
    """Gộp chấm công lần nạp trước + lần này: đã chấm thì không mất (trang tải thiếu vẫn giữ)."""
    gop = {c["ma"]: dict(c) for c in (cu or [])}
    for c in moi:
        g = gop.get(c["ma"])
        if not g:
            gop[c["ma"]] = dict(c)
            continue
        g["cas"] = sorted(set(g["cas"]) | set(c["cas"]))
        g["luc"] = min(g["luc"], c["luc"])
        g["ten"] = c["ten"] or g["ten"]
    return list(gop.values())


def _phut(hhmm):
    h, m = hhmm.split(":")
    return int(h) * 60 + int(m)


def _ds_ca(cas):
    return "-".join(str(c) for c in cas)


def danh_gia(data, luc_nap):
    """(24/12/2026, anh Quí chốt) Chỉ dựa vào LỊCH PHÂN CA, xét 2 yếu tố:
    - TRỄ: bản chấm CÓ ca bắt đầu (ca đầu tiên trong lịch phân) nhưng giờ chấm > giờ vào ca đó.
    - BỎ CA: bản chấm KHÔNG có ca bắt đầu (vd phân 1-2-3, chấm 2-3) -> chỉ ghi Bỏ ca, không ghi Trễ.
    Có phân ca mà không có tên trên trang chấm công (đã tới giờ vào ca) -> Không chấm.
    Chấm sớm không sao. Bạn vào ca sau giờ nạp số thì chưa xét (không ghi mục nào)."""
    cham = {c["ma"]: c for c in data["cham"]}
    kq = {"dung": [], "tre": [], "bo_ca": [], "khong_cham": [], "off": [], "chi_tiet": {}}
    for p in data["phan_ca"]:
        if p["ma"] == MA_QUAN_LY:
            continue
        ten, cas = p["ten"], p["cas"]
        if not cas:
            kq["off"].append(ten)
            continue
        ct = kq["chi_tiet"].setdefault(p["ma"], {"ten": ten, "kq": None, "phut": 0})
        ca_dau = cas[0]
        bd = gio_vao_ca(p["ma"], ten, ca_dau)
        c = cham.get(p["ma"])
        if not c:
            if luc_nap and _phut(luc_nap) < _phut(bd):
                kq["chi_tiet"].pop(p["ma"], None)
                continue  # chưa tới giờ vào ca lúc nạp số -> chưa xét
            kq["khong_cham"].append(f"{ten} (phân ca {_ds_ca(cas)})")
            ct["kq"] = "khong_cham"
            continue
        if ca_dau not in c["cas"]:
            kq["bo_ca"].append(f"{ten} – phân {_ds_ca(cas)}, bỏ ca {ca_dau}, chấm {c['luc']}")
            ct["kq"] = "bo_ca"
            continue
        tre = _phut(c["luc"]) - _phut(bd)
        if tre > 0:
            kq["tre"].append(f"{ten} chấm {c['luc']} – ca {ca_dau} vào {bd}, trễ {tre} phút")
            ct["kq"], ct["phut"] = "tre", tre
        else:
            kq["dung"].append(f"{ten} {c['luc']}")
            ct["kq"] = "dung"
    return kq


def tin_bao_cao(ngay, data, luc_nap):
    kq = danh_gia(data, luc_nap)
    d = datetime.strptime(ngay, "%Y-%m-%d").strftime("%d/%m")
    if luc_nap == LUC_HET_NGAY:
        dong = [f"📋 CHẤM CÔNG {d} (ngày đã qua, xét đủ ca)"]
    else:
        dong = [f"📋 CHẤM CÔNG {d} (số cập nhật lúc {luc_nap})"]

    def khoi(icon, tieu_de, ds, xuong_dong=True):
        if not ds:
            return
        if xuong_dong:
            dong.append(f"{icon} {tieu_de} ({len(ds)}):")
            dong.extend("• " + x for x in ds)
        else:
            dong.append(f"{icon} {tieu_de} ({len(ds)}): " + " · ".join(ds))

    khoi("✅", "Đúng giờ", kq["dung"], xuong_dong=False)
    khoi("⏰", "Trễ", kq["tre"])
    khoi("🚫", "Bỏ ca", kq["bo_ca"])
    khoi("❌", "Có phân ca mà không chấm", kq["khong_cham"])
    khoi("💤", "Không phân ca", kq["off"], xuong_dong=False)
    if not (kq["tre"] or kq["bo_ca"] or kq["khong_cham"]):
        dong.append("👍 Không ai trễ, không ai bỏ ca.")
    return "\n".join(dong)


def tin_chua_co(ngay, loi=None, luc_loi=None):
    d = datetime.strptime(ngay, "%Y-%m-%d").strftime("%d/%m")
    t = f"📋 Chưa có số chấm công {d}."
    if loi and "dang_xuat" in loi:
        t += f"\nBHXWork đã bị đăng xuất (lúc {luc_loi}) — anh đăng nhập lại trên Chrome giúp em, lần chạy kế tiếp em nạp số."
    elif loi:
        t += f"\nLần đọc gần nhất bị lỗi (lúc {luc_loi}): {loi}"
    else:
        t += "\nMáy tính chưa mở hoặc Chrome chưa chạy nên chưa nạp được số."
    return t


# ---------------------------------------------------------------------------
# (24/12/2026) BẢNG TỔNG HỢP THÁNG — số ngày làm, trễ (lần + tổng phút), bỏ ca, không chấm
# ---------------------------------------------------------------------------
def cac_ngay_trong_thang(nam, thang):
    conn = _conn()
    try:
        rows = conn.execute("SELECT ngay, data_json, luc_nap FROM cham_cong WHERE ngay LIKE ? AND data_json IS NOT NULL "
                            "ORDER BY ngay", (f"{nam:04d}-{thang:02d}-%",)).fetchall()
    finally:
        conn.close()
    return [(r[0], json.loads(r[1]), r[2]) for r in rows]


def thong_ke_thang(nam, thang):
    """Trả (danh sách dòng đã sắp xếp, số ngày có số)."""
    tk = {}
    ngays = cac_ngay_trong_thang(nam, thang)
    for ngay, data, luc in ngays:
        for ma, ct in danh_gia(data, luc)["chi_tiet"].items():
            if not ct["kq"]:
                continue
            d = tk.setdefault(ma, {"ten": ct["ten"], "ngay_lam": 0, "tre": 0, "phut": 0, "bo_ca": 0, "khong_cham": 0})
            d["ten"] = ct["ten"]
            d["ngay_lam"] += 1
            if ct["kq"] == "tre":
                d["tre"] += 1
                d["phut"] += ct["phut"]
            elif ct["kq"] in ("bo_ca", "khong_cham"):
                d[ct["kq"]] += 1
    ds = sorted(tk.values(), key=lambda d: (-(d["tre"] + d["bo_ca"] + d["khong_cham"]), -d["phut"], d["ten"]))
    return ds, len(ngays)


def the_thang(nam, thang, so_ngay_den):
    """Thẻ Flex bảng tháng. so_ngay_den: số ngày tính tới (tháng này = hôm nay, tháng cũ = số ngày của tháng)."""
    ds, co_so = thong_ke_thang(nam, thang)
    XANH, DO, XAM, CHU = "#1D9E75", "#E24B4A", "#999999", "#333333"

    def o(t, flex, mau=CHU, dam=False, canh="center", sz="sm"):
        return {"type": "text", "text": str(t), "flex": flex, "size": sz, "color": mau, "align": canh,
                "weight": "bold" if dam else "regular", "wrap": True}

    hang = [{"type": "box", "layout": "horizontal", "paddingBottom": "6px", "contents": [
        o("Tên", 3, XAM, canh="start", sz="xs"), o("Ngày có ca", 2, XAM, sz="xs"), o("Trễ", 3, XAM, sz="xs"),
        o("Bỏ ca", 2, XAM, sz="xs"), o("Không chấm", 2, XAM, sz="xs")]},
        {"type": "separator"}]
    for d in ds:
        tre = f"{d['tre']} lần · {d['phut']}p" if d["tre"] else "0"
        hang.append({"type": "box", "layout": "horizontal", "paddingTop": "8px", "paddingBottom": "8px", "contents": [
            o(d["ten"], 3, canh="start", dam=True), o(d["ngay_lam"], 2),
            o(tre, 3, DO if d["tre"] else XAM, dam=bool(d["tre"])),
            o(d["bo_ca"], 2, DO if d["bo_ca"] else XAM, dam=bool(d["bo_ca"])),
            o(d["khong_cham"], 2, DO if d["khong_cham"] else XAM, dam=bool(d["khong_cham"]))]})
        hang.append({"type": "separator"})
    if not ds:
        hang.append(o("Chưa có số chấm công nào trong tháng này.", 1, XAM, canh="start"))
    bubble = {"type": "bubble", "size": "giga",
              "header": {"type": "box", "layout": "vertical", "backgroundColor": "#E1F5EE", "contents": [
                  {"type": "text", "text": f"📋 CHẤM CÔNG THÁNG {thang}/{nam}", "weight": "bold", "size": "lg", "color": "#085041"},
                  {"type": "text", "text": f"BHX 8363 · đã có số {co_so}/{so_ngay_den} ngày", "size": "sm", "color": "#0F6E56"}]},
              "body": {"type": "box", "layout": "vertical", "contents": hang},
              "footer": {"type": "box", "layout": "vertical", "contents": [
                  {"type": "text", "wrap": True, "size": "xs", "color": XAM,
                   "text": "Xếp nhiều lỗi nhất lên đầu · Trễ: chấm sau giờ vào ca bắt đầu · Bỏ ca: không có ca bắt đầu trong bản chấm · Chỉ tính ngày đã có số"}]}}
    return {"type": "flex", "altText": f"Chấm công tháng {thang}/{nam}", "contents": bubble}
