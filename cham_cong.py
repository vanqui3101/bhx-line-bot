# -*- coding: utf-8 -*-
"""(24/12/2026) KIỂM TRA CHẤM CÔNG HẰNG NGÀY — anh Quí yêu cầu.

Số lấy từ BHXWork (Phân ca tuần + Xác nhận công ca siêu thị) bằng việc chạy tự
động trên Chrome máy anh (mỗi tiếng 13h57–20h57), nạp lên bot qua /cham-cong/nap.
Bot đối chiếu:
  - ĐI TRỄ: giờ chấm > giờ bắt đầu ca đầu tiên được phân (5h30 mà chấm 5h31 là trễ).
  - THIẾU CA: được phân ca 1-2-3 mà chấm chỉ có 2-3.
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
GIO_GUI_ANH = "17:55"   # có số từ giờ này trở đi -> gửi anh ngay (1 lần/ngày)
SOM_BAT_THUONG_PHUT = 60  # chấm sớm hơn giờ vào ca quá 60 phút -> ghi chú

_LENH = re.compile(r"^\s*cham\s*cong(?:\s+(\d{1,2})\s*[/-]\s*(\d{1,2}))?\s*[.!?]*\s*$")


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
    return {"phan_ca": phan_ca, "cham": cham}, None


def _phut(hhmm):
    h, m = hhmm.split(":")
    return int(h) * 60 + int(m)


def _ds_ca(cas):
    return "-".join(str(c) for c in cas)


def danh_gia(data, luc_nap):
    """Trả dict các nhóm kết quả (đã bỏ anh Quí)."""
    cham = {c["ma"]: c for c in data["cham"]}
    ten_ngan = {p["ma"]: p["ten"] for p in data["phan_ca"]}
    kq = {"dung": [], "tre": [], "thieu": [], "khac": [], "khong_cham": [], "chua_toi": [],
          "som": [], "off": [], "ngoai_phan_ca": []}
    for p in data["phan_ca"]:
        if p["ma"] == MA_QUAN_LY:
            continue
        ten, cas = p["ten"], p["cas"]
        if not cas:
            kq["off"].append(ten)
            continue
        bd = CA_BD[cas[0]]
        c = cham.get(p["ma"])
        if not c:
            if luc_nap and _phut(luc_nap) < _phut(bd):
                kq["chua_toi"].append(f"{ten} (vào ca {cas[0]} lúc {bd})")
            else:
                kq["khong_cham"].append(f"{ten} (phân ca {_ds_ca(cas)}, vào lúc {bd})")
            continue
        loi = False
        tre = _phut(c["luc"]) - _phut(bd)
        if tre > 0:
            kq["tre"].append(f"{ten} chấm {c['luc']} – ca {cas[0]} vào {bd}, trễ {tre} phút")
            loi = True
        thieu = [x for x in cas if x not in c["cas"]]
        them = [x for x in c["cas"] if x not in cas]
        if thieu:
            kq["thieu"].append(f"{ten}: phân ca {_ds_ca(cas)}, chấm {_ds_ca(c['cas']) or '—'} → thiếu ca {_ds_ca(thieu)}")
            loi = True
        if them:
            kq["khac"].append(f"{ten}: chấm thêm ca {_ds_ca(them)} (không có trong phân ca)")
            loi = True
        if -tre > SOM_BAT_THUONG_PHUT:
            kq["som"].append(f"{ten} chấm {c['luc']} (sớm {-tre} phút so với {bd})")
        if not loi:
            kq["dung"].append(f"{ten} {c['luc']}")
    for ma, c in cham.items():
        if ma != MA_QUAN_LY and ma not in ten_ngan:
            kq["ngoai_phan_ca"].append(f"{c['ten']} chấm {c['luc']} ca {_ds_ca(c['cas'])}")
    return kq


def tin_bao_cao(ngay, data, luc_nap):
    kq = danh_gia(data, luc_nap)
    d = datetime.strptime(ngay, "%Y-%m-%d").strftime("%d/%m")
    dong = [f"📋 CHẤM CÔNG {d} (số cập nhật lúc {luc_nap})"]

    def khoi(icon, tieu_de, ds, noi=" · "):
        if ds:
            if noi == "\n":
                dong.append(f"{icon} {tieu_de} ({len(ds)}):")
                dong.extend("• " + x for x in ds)
            else:
                dong.append(f"{icon} {tieu_de} ({len(ds)}): " + noi.join(ds))

    khoi("✅", "Đúng giờ, đủ ca", kq["dung"])
    khoi("⏰", "Đi trễ", kq["tre"], "\n")
    khoi("⚠️", "Thiếu ca so với phân ca", kq["thieu"], "\n")
    khoi("🔄", "Chấm khác phân ca", kq["khac"], "\n")
    khoi("❌", "Có phân ca mà KHÔNG chấm công", kq["khong_cham"], "\n")
    khoi("❓", "Chấm công nhưng không có trong phân ca", kq["ngoai_phan_ca"], "\n")
    khoi("⏳", "Chưa tới giờ vào ca", kq["chua_toi"], "\n")
    khoi("🌙", "Chấm sớm bất thường", kq["som"], "\n")
    khoi("💤", "Không phân ca", kq["off"])
    if not (kq["tre"] or kq["thieu"] or kq["khac"] or kq["khong_cham"] or kq["ngoai_phan_ca"]):
        dong.append("👍 Không ai trễ, không ai thiếu ca.")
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
