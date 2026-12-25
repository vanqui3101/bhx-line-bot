"""
lich_ban.py - (04/12/2026) LỊCH BẬN HÀNG TUẦN (theo yêu cầu anh Quí)

Quy trình:
- 9h00 THỨ 7: bot đăng thông báo vào ĐÚNG 1 nhóm (LICH_BAN_GROUP_ID) để các bạn
  ghi lịch bận cho tuần sau (thứ 2 -> chủ nhật).
- Từ lúc đăng tới 20h30 cùng ngày: các bạn nhắn tự do, KHÔNG cần tag bot.
  VD "Sang 11 xin làm sáng, 12 off, 13 làm chiều" / "11/12 xin off 13 xin làm chiều".
  + Hiểu được  -> bot xác nhận trong nhóm.
  + Không hiểu -> bot nhắn riêng 1-1 báo anh Quí (và nhắc bạn đó nhắn lại theo mẫu).
  + Nhắn lại lần nữa -> lấy TIN MỚI NHẤT, xoá hết tin cũ của bạn đó.
  + 2 bạn off trùng ngày -> cảnh báo trong nhóm, tag tên 2 bạn. Không sửa thì lúc
    chốt bot đánh dấu ⚠️ ngày đó cho anh biết.
- 20h30: bot gửi bảng tổng hợp vào nhóm, tag anh Quí.
- Sau 20h30 (tới hết tuần đó): bot KHÔNG ghi nữa, báo trễ -> chờ anh duyệt
  (anh nhắn "duyệt <tên>" / "không duyệt <tên>").

File này chỉ có phần đọc tin + lưu SQLite + dựng nội dung tin nhắn. Phần gửi lên
LINE và hẹn giờ nằm trong app.py.
"""
import json
import os
import re
import unicodedata
from datetime import datetime, timedelta

import storage

LICH_BAN_GROUP_ID = os.environ.get("LICH_BAN_GROUP_ID", "Ca86dd4b91c82b2bc3af529fdb2901fa8").strip()
MA_QUAN_LY = "227216"
# (25/12/2026) anh Quí: TẮT đăng ký lịch bận (không đăng thông báo thứ 7, không chốt, không ghi nhận tin nhắn).
# Muốn bật lại: đổi BAT = True.
BAT = False

GIO_THONG_BAO = (9, 0)     # thứ 7, 9h00
GIO_CHOT = (20, 30)        # 20h30 cùng ngày
THU_THONG_BAO = 5          # thứ 7 (thứ 2 = 0)

TEN_NHAN_VIEN = ["Mi", "Quyên", "Sang", "Thi", "Ánh", "Linh", "Tiền", "Son"]
# (05/12/2026) Giới tính để bot gọi đúng anh/chị (anh Quí chốt)
GIOI_TINH = {"Thi": "nu", "Quyên": "nu", "Ánh": "nu", "Mi": "nu", "Tiền": "nu",
             "Sang": "nam", "Linh": "nam", "Son": "nam"}


def danh_xung(ten):
    """-> (viết hoa, viết thường): ("Chị", "chị") / ("Anh", "anh"); không rõ -> ("Bạn", "bạn")."""
    g = GIOI_TINH.get(ten)
    if g == "nu":
        return "Chị", "chị"
    if g == "nam":
        return "Anh", "anh"
    return "Bạn", "bạn"


def goi(ten):
    """"Chị Mi" / "Anh Sang" (không rõ giới tính thì chỉ tên)."""
    X, _ = danh_xung(ten)
    return f"{X} {ten}" if ten in GIOI_TINH else (ten or "")
TEN_THU = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"]
NHAN_LOAI = {"off": "off", "sang": "chỉ làm sáng", "chieu": "chỉ làm chiều"}


# ---------------------------------------------------------------------------
# Tiện ích
# ---------------------------------------------------------------------------
def bo_dau(s):
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D").lower()


def _iso(d):
    return d.strftime("%Y-%m-%d")


def _tu_iso(s):
    return datetime.strptime(s, "%Y-%m-%d")


def nhan_ngay(iso):
    d = _tu_iso(iso)
    return f"{TEN_THU[d.weekday()]} {d.strftime('%d/%m')}"


def ngay_ngan(iso):
    return _tu_iso(iso).strftime("%d/%m")


def ngay_trong_tuan(tuan_bd):
    bd = _tu_iso(tuan_bd)
    return [_iso(bd + timedelta(days=i)) for i in range(7)]


def tuan_ke_tiep(now):
    """Thứ 2 của tuần SAU tính từ ngày now (thứ 7 -> +2 ngày, chủ nhật -> +1, thứ 2 -> +7)."""
    d = datetime(now.year, now.month, now.day)
    return _iso(d + timedelta(days=7 - d.weekday()))


def _bo_tz(now):
    return now.replace(tzinfo=None) if getattr(now, "tzinfo", None) else now


# ---------------------------------------------------------------------------
# SQLite
# ---------------------------------------------------------------------------
def _conn():
    conn = storage._connect()
    conn.execute("""CREATE TABLE IF NOT EXISTS lich_ban_dot (
        tuan_bd TEXT PRIMARY KEY, mo_luc TEXT NOT NULL, chot_luc TEXT NOT NULL, da_chot INTEGER NOT NULL DEFAULT 0)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS lich_ban_dang_ky (
        tuan_bd TEXT NOT NULL, ten TEXT NOT NULL, user_id TEXT, data_json TEXT NOT NULL, gio TEXT,
        PRIMARY KEY (tuan_bd, ten))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS lich_ban_tre (
        tuan_bd TEXT NOT NULL, ten TEXT NOT NULL, user_id TEXT, data_json TEXT NOT NULL, gio TEXT,
        PRIMARY KEY (tuan_bd, ten))""")
    conn.execute("CREATE TABLE IF NOT EXISTS lich_ban_cau_hinh (k TEXT PRIMARY KEY, v TEXT)")
    return conn


def get_quan_ly_uid():
    env = os.environ.get("QUAN_LY_USER_ID", "").strip()
    if env:
        return env
    conn = _conn()
    try:
        r = conn.execute("SELECT v FROM lich_ban_cau_hinh WHERE k='quan_ly_uid'").fetchone()
        return r[0] if r else None
    finally:
        conn.close()


def set_quan_ly_uid(uid):
    conn = _conn()
    with conn:
        conn.execute("INSERT INTO lich_ban_cau_hinh (k, v) VALUES ('quan_ly_uid', ?) "
                     "ON CONFLICT(k) DO UPDATE SET v=excluded.v", (uid,))
    conn.close()


def mo_dot(tuan_bd, now):
    """Mở đợt ghi lịch bận cho tuần tuan_bd. Hạn chót: 20h30 hôm nay (mở sau 20h30 thì 20h30 hôm sau).
    Trả về (chot_luc, mo_moi). Đợt đã mở rồi thì không mở lại."""
    now = _bo_tz(now)
    chot = now.replace(hour=GIO_CHOT[0], minute=GIO_CHOT[1], second=0, microsecond=0)
    if now >= chot:
        chot += timedelta(days=1)
    conn = _conn()
    try:
        r = conn.execute("SELECT chot_luc FROM lich_ban_dot WHERE tuan_bd=?", (tuan_bd,)).fetchone()
        if r:
            return datetime.fromisoformat(r[0]), False
        with conn:
            conn.execute("INSERT INTO lich_ban_dot (tuan_bd, mo_luc, chot_luc, da_chot) VALUES (?, ?, ?, 0)",
                         (tuan_bd, now.isoformat(timespec="seconds"), chot.isoformat(timespec="seconds")))
        return chot, True
    finally:
        conn.close()


def dot_gan_nhat():
    conn = _conn()
    try:
        r = conn.execute("SELECT tuan_bd, mo_luc, chot_luc, da_chot FROM lich_ban_dot "
                         "ORDER BY tuan_bd DESC LIMIT 1").fetchone()
        if not r:
            return None
        return {"tuan_bd": r[0], "mo_luc": datetime.fromisoformat(r[1]),
                "chot_luc": datetime.fromisoformat(r[2]), "da_chot": bool(r[3])}
    finally:
        conn.close()


def trang_thai(now):
    """("mo", dot)  -> đang trong giờ ghi lịch
       ("tre", dot) -> đã qua 20h30 nhưng tuần đó chưa hết -> báo trễ, chờ anh duyệt
       (None, None) -> không có đợt nào đang chạy"""
    now = _bo_tz(now)
    dot = dot_gan_nhat()
    if not dot:
        return None, None
    if dot["mo_luc"] <= now < dot["chot_luc"]:
        return "mo", dot
    het_tuan = _tu_iso(dot["tuan_bd"]) + timedelta(days=7)
    if dot["chot_luc"] <= now < het_tuan:
        return "tre", dot
    return None, None


def dot_can_chot(now):
    """Các đợt đã tới giờ chốt mà chưa gửi bảng tổng hợp."""
    now = _bo_tz(now)
    conn = _conn()
    try:
        rows = conn.execute("SELECT tuan_bd, chot_luc FROM lich_ban_dot WHERE da_chot=0").fetchall()
    finally:
        conn.close()
    return [r[0] for r in rows if datetime.fromisoformat(r[1]) <= now]


def danh_dau_da_chot(tuan_bd):
    conn = _conn()
    with conn:
        conn.execute("UPDATE lich_ban_dot SET da_chot=1 WHERE tuan_bd=?", (tuan_bd,))
    conn.close()


def can_mo_tu_dong(now):
    """Thứ 7 từ 9h00 tới trước 20h30 mà chưa mở đợt cho tuần sau -> trả tuan_bd cần mở (bù cả khi bot
    khởi động lại đúng lúc 9h). Ngược lại None."""
    now = _bo_tz(now)
    if now.weekday() != THU_THONG_BAO:
        return None
    mo = now.replace(hour=GIO_THONG_BAO[0], minute=GIO_THONG_BAO[1], second=0, microsecond=0)
    chot = now.replace(hour=GIO_CHOT[0], minute=GIO_CHOT[1], second=0, microsecond=0)
    if not (mo <= now < chot):
        return None
    tuan = tuan_ke_tiep(now)
    conn = _conn()
    try:
        r = conn.execute("SELECT 1 FROM lich_ban_dot WHERE tuan_bd=?", (tuan,)).fetchone()
    finally:
        conn.close()
    return None if r else tuan


def luu_dang_ky(tuan_bd, ten, uid, muc, gio):
    """Tin mới nhất thay HẾT tin cũ của bạn đó."""
    conn = _conn()
    with conn:
        conn.execute("INSERT INTO lich_ban_dang_ky (tuan_bd, ten, user_id, data_json, gio) VALUES (?, ?, ?, ?, ?) "
                     "ON CONFLICT(tuan_bd, ten) DO UPDATE SET user_id=excluded.user_id, "
                     "data_json=excluded.data_json, gio=excluded.gio",
                     (tuan_bd, ten, uid, json.dumps(muc, ensure_ascii=False), gio))
    conn.close()


def lay_dang_ky(tuan_bd):
    """{ten: {"uid":..., "muc": {iso: loai}, "gio":...}}"""
    conn = _conn()
    try:
        rows = conn.execute("SELECT ten, user_id, data_json, gio FROM lich_ban_dang_ky WHERE tuan_bd=?",
                            (tuan_bd,)).fetchall()
    finally:
        conn.close()
    return {r[0]: {"uid": r[1], "muc": json.loads(r[2]), "gio": r[3]} for r in rows}


def luu_tre(tuan_bd, ten, uid, muc, gio):
    conn = _conn()
    with conn:
        # (24/12/2026) nhật ký nộp trễ (giữ lại kể cả khi anh duyệt/xóa) — dùng cho bảng đo lường tháng
        conn.execute("CREATE TABLE IF NOT EXISTS lich_ban_tre_log (tuan_bd TEXT NOT NULL, ten TEXT NOT NULL, gio TEXT, "
                     "PRIMARY KEY (tuan_bd, ten))")
        conn.execute("INSERT OR IGNORE INTO lich_ban_tre_log (tuan_bd, ten, gio) VALUES (?, ?, ?)", (tuan_bd, ten, gio))
        conn.execute("INSERT INTO lich_ban_tre (tuan_bd, ten, user_id, data_json, gio) VALUES (?, ?, ?, ?, ?) "
                     "ON CONFLICT(tuan_bd, ten) DO UPDATE SET user_id=excluded.user_id, "
                     "data_json=excluded.data_json, gio=excluded.gio",
                     (tuan_bd, ten, uid, json.dumps(muc, ensure_ascii=False), gio))
    conn.close()


def lay_tre(tuan_bd):
    conn = _conn()
    try:
        rows = conn.execute("SELECT ten, user_id, data_json, gio FROM lich_ban_tre WHERE tuan_bd=? ORDER BY gio",
                            (tuan_bd,)).fetchall()
    finally:
        conn.close()
    return {r[0]: {"uid": r[1], "muc": json.loads(r[2]), "gio": r[3]} for r in rows}


def xoa_tre(tuan_bd, ten):
    conn = _conn()
    with conn:
        conn.execute("DELETE FROM lich_ban_tre WHERE tuan_bd=? AND ten=?", (tuan_bd, ten))
    conn.close()


def duyet_tre(tuan_bd, ten):
    """Anh duyệt: gộp các ngày báo trễ vào lịch đã ghi của bạn đó (ngày trùng thì lấy báo trễ)."""
    tre = lay_tre(tuan_bd).get(ten)
    if not tre:
        return None
    cu = lay_dang_ky(tuan_bd).get(ten)
    muc = dict(cu["muc"]) if cu else {}
    muc.update(tre["muc"])
    luu_dang_ky(tuan_bd, ten, tre["uid"] or (cu or {}).get("uid"), muc, tre["gio"])
    xoa_tre(tuan_bd, ten)
    return tre


# ---------------------------------------------------------------------------
# ĐỌC TIN NHẮN
# ---------------------------------------------------------------------------
_THU_SO = {"2": 0, "hai": 0, "3": 1, "ba": 1, "4": 2, "tu": 2, "5": 3, "nam": 3,
           "6": 4, "sau": 4, "7": 5, "bay": 5}
_RE_TOKEN = re.compile(
    r"(?P<ngaythang>(?<![\d/])(?P<d1>\d{1,2})\s*[/\-]\s*(?P<m1>\d{1,2})(?![\d/]))"
    r"|(?P<thu>\bthu\s*(?P<thuso>[2-7]|hai|ba|tu|nam|sau|bay)\b)"
    r"|(?P<tviet>\bt(?P<tso>[2-7])\b)"
    r"|(?P<cn>\bcn\b|\bchu\s*nhat\b)"
    r"|(?P<so>(?<![\d/.,])\b(?P<n>\d{1,2})\b(?!\s*(?:h\b|h\d|g\b|gio|k\b|tr|:|\.\d|,\d|%|lốc|loc|vi\b|kg)))"
    r"|(?P<off>\bof+\b|\bnghi\b)"
    r"|(?P<sang>\bsang\b)"
    r"|(?P<chieu>\bchieu\b)"
)
# Tin báo cáo bán hàng / mục tiêu -> không phải lịch bận. Dò trên bản CÓ dấu vì "bán" và "bận" bỏ dấu giống nhau.
_LOAI_TRU = re.compile(r"\bbán\b|\bbc\b|báo\s*cáo|bao\s*cao|mục\s*tiêu|muc\s*tieu|chỉ\s*tiêu|chi\s*tieu")


def _tach_ten_dau(text):
    """Tên nhân viên ở ĐẦU tin (VD "SANG 11 xin làm sáng"). Trả về (ten, phần còn lại).
    "anh" không dấu là đại từ, KHÔNG hiểu là Ánh; "Ánh" phải có dấu."""
    t = unicodedata.normalize("NFC", text or "").strip()
    m = re.match(r"^[\s\*\-•+·.>@]*([^\s,.:;!0-9]+)[\s,.:;!\-]*(.*)$", t, re.S)
    if not m:
        return None, t
    tu = m.group(1).lower()
    for ten in TEN_NHAN_VIEN:
        if tu == ten.lower():
            return ten, m.group(2)
    if tu == "anh" or bo_dau(tu) != tu:
        # "anh" là đại từ; chữ CÓ dấu mà không khớp đúng tên (VD "sáng") thì không phải tên
        return None, t
    khop = [ten for ten in TEN_NHAN_VIEN if bo_dau(ten) == tu]
    if len(khop) == 1:
        return khop[0], m.group(2)
    return None, t


def _doi_ngay(tok, tuan_bd):
    """Token ngày -> iso trong tuần tuan_bd, hoặc (None, lý do)."""
    ds = ngay_trong_tuan(tuan_bd)
    if tok["kieu"] == "thu":
        return ds[tok["gt"]], None
    if tok["kieu"] == "so":
        for iso in ds:
            if _tu_iso(iso).day == tok["gt"]:
                return iso, None
        return None, f"ngày {tok['gt']} không thuộc tuần {ngay_ngan(ds[0])} – {ngay_ngan(ds[-1])}"
    d, m = tok["gt"]
    for iso in ds:
        x = _tu_iso(iso)
        if x.day == d and x.month == m:
            return iso, None
    return None, f"ngày {d:02d}/{m:02d} không thuộc tuần {ngay_ngan(ds[0])} – {ngay_ngan(ds[-1])}"


def _doc_token(kd):
    toks = []
    for m in _RE_TOKEN.finditer(kd):
        if m.group("ngaythang"):
            toks.append({"kieu": "ngay", "loai": "dm", "gt": (int(m.group("d1")), int(m.group("m1")))})
        elif m.group("thu"):
            toks.append({"kieu": "ngay", "loai": "thu", "gt": _THU_SO[m.group("thuso")]})
        elif m.group("tviet"):
            toks.append({"kieu": "ngay", "loai": "thu", "gt": int(m.group("tso")) - 2})
        elif m.group("cn"):
            toks.append({"kieu": "ngay", "loai": "thu", "gt": 6})
        elif m.group("so"):
            toks.append({"kieu": "ngay", "loai": "so", "gt": int(m.group("n"))})
        elif m.group("off"):
            toks.append({"kieu": "loai", "gt": "off"})
        elif m.group("sang"):
            toks.append({"kieu": "loai", "gt": "sang"})
        elif m.group("chieu"):
            toks.append({"kieu": "loai", "gt": "chieu"})
    return toks


def _ghep(toks):
    """Ghép ngày với loại: mỗi loại (off/sáng/chiều) lấy các ngày ĐỨNG TRƯỚC nó (sau loại trước đó);
    không có ngày đứng trước thì lấy các ngày ĐỨNG SAU nó (tới loại kế tiếp). -> ([(token, loai)], loi)"""
    nhom = [[]]
    loai = []
    for t in toks:
        if t["kieu"] == "ngay":
            nhom[-1].append(t)
        else:
            loai.append(t["gt"])
            nhom.append([])
    da_dung = [False] * len(nhom)
    gan = []
    lay_sau = None  # (vị trí trong gan, số ngày) của loại trước vừa lấy các ngày ĐỨNG SAU nó
    for i, lo in enumerate(loai):
        if nhom[i] and not da_dung[i]:
            gan += [(t, lo) for t in nhom[i]]
            da_dung[i] = True
            lay_sau = None
        elif nhom[i + 1] and not da_dung[i + 1]:
            lay_sau = (len(gan), len(nhom[i + 1]))
            gan += [(t, lo) for t in nhom[i + 1]]
            da_dung[i + 1] = True
        elif lay_sau and lay_sau[1] >= 2:
            # "off ngày 8 9 làm chiều": loại trước lấy 8, 9 -> nhường ngày cuối (9) cho "chiều"
            t_cuoi, _ = gan[lay_sau[0] + lay_sau[1] - 1]
            gan[lay_sau[0] + lay_sau[1] - 1] = (t_cuoi, lo)
            lay_sau = None
        else:
            chu = "off" if lo == "off" else ("sáng" if lo == "sang" else "chiều")
            return [], f"chữ \"{chu}\" chưa rõ ngày nào"
    for i, g in enumerate(nhom):
        if g and not da_dung[i]:
            return [], "có ngày chưa ghi off / sáng / chiều"
    return gan, None


def doc_tin(text, tuan_bd):
    """Đọc 1 tin nhắn lịch bận.
    Trả về dict:
      la_lich: tin này có phải tin xin lịch bận không (không phải thì bot bỏ qua, im lặng)
      ten:     tên ghi ở đầu tin (None nếu không ghi -> dùng tên đã đăng ký của người gửi)
      muc:     {iso: "off" | "sang" | "chieu"}
      loi:     None nếu đọc được hết, ngược lại là lý do chưa hiểu"""
    kq = {"la_lich": False, "ten": None, "muc": {}, "loi": None}
    ten, con_lai = _tach_ten_dau(text)
    kq["ten"] = ten
    kd = bo_dau(con_lai)
    if _LOAI_TRU.search(unicodedata.normalize("NFC", con_lai).lower()):
        return kq
    # Tách theo dấu phẩy / chấm phẩy / xuống dòng: mỗi đoạn đọc riêng ("Quyên off t7, cn làm sáng").
    doan = [_doc_token(x) for x in re.split(r"[,;\n]+", kd)]
    toks = [t for d in doan for t in d]
    co_ngay = any(t["kieu"] == "ngay" for t in toks)
    co_loai = any(t["kieu"] == "loai" for t in toks)
    co_off = any(t["kieu"] == "loai" and t["gt"] == "off" for t in toks)
    if not ((co_ngay and co_loai) or co_off):
        return kq
    kq["la_lich"] = True
    if not co_ngay:
        kq["loi"] = "chưa ghi ngày nào"
        return kq
    # Đoạn thiếu ngày hoặc thiếu off/sáng/chiều thì nhập vào đoạn sau ("8, 9 off");
    # còn dư ở cuối thì nhập vào đoạn trước ("off 12, 13").
    cum, mang = [], []
    for d in doan:
        du = any(t["kieu"] == "ngay" for t in d) and any(t["kieu"] == "loai" for t in d)
        if du:
            cum.append(mang + d)
            mang = []
        else:
            mang += d
    if mang:
        if cum:
            cum[-1] += mang
        else:
            cum = [mang]
    gan = []
    for c in cum:
        g, loi = _ghep(c)
        if loi:
            kq["loi"] = loi
            break
        gan += g
    if not kq["loi"]:
        for t, lo in gan:
            iso, loi = _doi_ngay({"kieu": t["loai"], "gt": t["gt"]}, tuan_bd)
            if loi:
                kq["loi"] = loi
                break
            kq["muc"][iso] = lo
    if kq["loi"]:
        kq["muc"] = {}
        # Đọc không ra mà tin không có chữ "xin" / "off" / "nghỉ" -> coi là nói chuyện thường, bỏ qua
        # (VD "hôm nay 5 bạn làm sáng"), tránh báo anh nhầm.
        if not (co_off or re.search(r"\bxin\b", kd)):
            kq["la_lich"] = False
    return kq


# ---------------------------------------------------------------------------
# NỘI DUNG TIN NHẮN
# (chuỗi có {q} = tag anh Quí, {u0} {u1}... = tag nhân viên; app.py đổi sang tag thật)
# ---------------------------------------------------------------------------
def tom_tat_muc(muc):
    return " · ".join(f"{ngay_ngan(iso)} {NHAN_LOAI[lo].replace('chỉ ', '')}" for iso, lo in sorted(muc.items()))


def tin_thong_bao(tuan_bd, chot_luc, mo_luc):
    ds = ngay_trong_tuan(tuan_bd)
    gio = f"{chot_luc.hour}h{chot_luc.minute:02d}" if chot_luc.minute else f"{chot_luc.hour}h"
    hom = "hôm nay" if chot_luc.date() == _bo_tz(mo_luc).date() else f"ngày {chot_luc.strftime('%d/%m')}"
    return (f"📅 GHI LỊCH BẬN TUẦN {ngay_ngan(ds[0])} – {ngay_ngan(ds[-1])}\n"
            f"Anh chị cần xin off hoặc xin làm 1 ca ngày nào thì nhắn vào nhóm (không cần tag em).\n"
            f"VD: Sang 11 xin làm sáng, 12 off, 13 làm chiều\n"
            f"Nhắn lại lần nữa thì em lấy tin mới nhất.\n"
            f"⏰ Hạn chót: {gio} {hom}")


def tin_xac_nhan(ten, muc):
    _, x = danh_xung(ten)
    return f"✅ Đã ghi nhận lịch của {x} {ten}: {tom_tat_muc(muc)}" if ten in GIOI_TINH else \
        f"✅ Đã ghi nhận {ten}: {tom_tat_muc(muc)}"


def tin_khong_hieu_nhom(ten, loi=None, tuan_bd=None):
    _, x = danh_xung(ten) if ten else ("", "anh/chị")
    goi_dau = f"{goi(ten)} ơi, " if ten else ""
    if loi and "không thuộc tuần" in loi and tuan_bd:
        # (05/12/2026) báo rõ lý do: xin ngày của tuần khác -> chỉ ghi tuần này, tuần sau đăng ký lại
        ds = ngay_trong_tuan(tuan_bd)
        return (f"{goi_dau}đợt này em chỉ ghi lịch bận tuần {ngay_ngan(ds[0])} – {ngay_ngan(ds[-1])} thôi ạ "
                f"({loi}). Ngày của tuần sau {x} nhắn vào đợt thứ 7 tuần sau giúp em nha. "
                f"Em đã báo anh Quí biết rồi ạ.")
    if ten:
        dau = f"{goi(ten)} ơi, em chưa hiểu lịch bận này, {x} nhắn lại giúp em theo mẫu nha:\n"
    else:
        dau = "Em chưa hiểu lịch bận này, anh/chị nhắn lại giúp em theo mẫu nha:\n"
    return (f"{dau}"
            f"Tên + ngày + off / làm sáng / làm chiều\nVD: Sang 11 xin làm sáng, 12 off, 13 làm chiều")


def tin_khong_hieu_quan_ly(ten, gio, text, loi):
    ai = ten or "Chưa rõ bạn nào (tài khoản chưa đăng ký tên, tin không ghi tên)"
    return f"⚠️ LỊCH BẬN – nhắn chưa đúng\n• Bạn: {ai}\n• Lúc: {gio}\n• Tin: \"{text}\"\n• Lý do: {loi}"


def tim_trung_off(dang_ky, ten_moi):
    """Các ngày bạn ten_moi off mà có bạn khác cũng off. -> [(iso, [ten...])]"""
    moi = dang_ky.get(ten_moi)
    if not moi:
        return []
    kq = []
    for iso, lo in sorted(moi["muc"].items()):
        if lo != "off":
            continue
        cung = [t for t, v in dang_ky.items() if v["muc"].get(iso) == "off"]
        if len(cung) >= 2:
            kq.append((iso, cung))
    return kq


def tin_canh_bao_trung(iso, so_ban):
    """{u0} {u1} ... sẽ được thay bằng tag từng bạn."""
    tags = " ".join(f"{{u{i}}}" for i in range(so_ban))
    return (f"⚠️ {tags} Anh Quí không duyệt off {so_ban} bạn cùng ngày {ngay_ngan(iso)}, "
            f"anh chị sửa lịch lại giúp em nha. Em cảm ơn ạ.")


def tin_tong_hop(tuan_bd, tieu_de="TỔNG HỢP LỊCH BẬN", chot=True):
    """Bảng chốt gửi lúc 20h30. Trả về chuỗi có {q} để tag anh Quí."""
    dk = lay_dang_ky(tuan_bd)
    ds = ngay_trong_tuan(tuan_bd)
    dong = [f"📋 {tieu_de} {ngay_ngan(ds[0])} – {ngay_ngan(ds[-1])}",
            "{q} em chốt lịch bận tuần tới rồi ạ:" if chot else "{q} lịch bận em đang ghi nhận:"]
    canh_bao = []
    for iso in ds:
        off = [t for t in TEN_NHAN_VIEN + sorted(set(dk) - set(TEN_NHAN_VIEN)) if t in dk and dk[t]["muc"].get(iso) == "off"]
        sang = [t for t in dk if dk[t]["muc"].get(iso) == "sang"]
        chieu = [t for t in dk if dk[t]["muc"].get(iso) == "chieu"]
        phan = []
        if off:
            phan.append(", ".join(off) + " off")
        if sang:
            phan.append(", ".join(sang) + " chỉ sáng")
        if chieu:
            phan.append(", ".join(chieu) + " chỉ chiều")
        dau = " ⚠️" if len(off) >= 2 else ""
        dong.append(f"{nhan_ngay(iso)}: {' · '.join(phan) if phan else '—'}{dau}")
        if len(off) >= 2:
            canh_bao.append(f"⚠️ {ngay_ngan(iso)} có {len(off)} bạn off ({', '.join(off)}), anh cân nhắc khi sắp ca")
    if not dk:
        dong.append("Tuần này không bạn nào xin lịch bận.")
    dong += canh_bao
    khong = [t for t in TEN_NHAN_VIEN if t not in dk]
    if dk and khong:
        dong.append("👥 Không xin lịch bận: " + ", ".join(khong))
    tre = lay_tre(tuan_bd)
    if tre:
        dong.append("⏰ Đang chờ anh duyệt (báo trễ): " + ", ".join(tre))
    return "\n".join(dong)


def tin_tre_nhom(ten):
    return f"{goi(ten)} ơi, đã quá giờ chốt lịch bận (20h30) nên em chưa ghi, em báo anh Quí duyệt nha."


def tin_tre_quan_ly(ten, gio, muc):
    return (f"⏰ {{q}} {ten} báo lịch bận TRỄ ({gio}): {tom_tat_muc(muc)}\n"
            f"Anh nhắn \"duyệt {ten}\" hoặc \"không duyệt {ten}\" nha.")


_RE_DUYET = re.compile(r"^\s*(khong\s+)?duyet(?:\s+(.+?))?\s*$")


def doc_lenh_duyet(text):
    """"duyệt Sang" / "không duyệt Sang" / "duyệt" -> (dong_y: bool, ten hoặc None). Không phải lệnh -> None."""
    m = _RE_DUYET.match(bo_dau(unicodedata.normalize("NFC", text or "")))
    if not m:
        return None
    ten = None
    if m.group(2):
        khop = [t for t in TEN_NHAN_VIEN if bo_dau(t) == m.group(2).strip()]
        if not khop:
            return None
        ten = khop[0]
    return (not m.group(1)), ten


def chot_ngay(tuan_bd, now):
    """Anh gõ "chốt lịch bận": chốt luôn bây giờ (không đợi 20h30)."""
    now = _bo_tz(now)
    conn = _conn()
    with conn:
        conn.execute("UPDATE lich_ban_dot SET chot_luc=?, da_chot=1 WHERE tuan_bd=?",
                     (now.isoformat(timespec="seconds"), tuan_bd))
    conn.close()


def xoa_dot(tuan_bd):
    """Anh gõ "xoá lịch bận": xoá đợt đang chạy + mọi lịch đã ghi (dùng khi test)."""
    conn = _conn()
    with conn:
        for bang in ("lich_ban_dot", "lich_ban_dang_ky", "lich_ban_tre"):
            conn.execute(f"DELETE FROM {bang} WHERE tuan_bd=?", (tuan_bd,))
    conn.close()
