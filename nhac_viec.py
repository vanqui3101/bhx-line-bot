"""
nhac_viec.py - (04/12/2026) NHẮC VIỆC NHẮN RIÊNG 1-1 (theo yêu cầu anh Quí)

1. NVĐD (nhân viên đại diện) — bài phân line có thêm mục "NVDD" (tag tên bạn), có thể chia
   "NVDD ( sáng )" / "NVDD ( chiều )". 18h và 19h30 (đổi 05/12, trước là 20h) bot nhắn riêng nhắc:
     - có NVĐD ca chiều, hoặc NVDD (không ghi ca) mà bạn đó có làm ca chiều -> nhắc bạn đó
     - chỉ có NVĐD ca sáng / bài phân line không có mục NVDD -> nhắc anh Quí
   Bạn được nhắc trả lời (chữ hoặc sticker) -> bot báo anh đã xác nhận; 21h chưa trả lời -> báo anh.
   Đã xác nhận trước 19h30 thì 19h30 không nhắc lại. Bắt đầu chạy từ NGAY_BAT_DAU_NVDD.
2. CHẤM ĐIỂM SẠCH ĐẸP — nhắn riêng Thi 10h + 17h + 19h (08/12 đổi; đã "xong" thì các giờ sau không nhắc), anh Quí 19h.
   Thi trả lời "xong" -> báo anh; 21h chưa thấy -> báo anh.
(05/12/2026) Gọi anh/chị theo giới tính (lich_ban.GIOI_TINH); mỗi loại tin có nhiều câu, gửi XOAY VÒNG.

File này chỉ có phần chọn người nhận, nội dung tin, lưu SQLite. Gửi tin + hẹn giờ nằm trong app.py.
"""
import re
import unicodedata

import storage
from lich_ban import danh_xung

NGAY_BAT_DAU_NVDD = "2026-12-05"
TEN_CHAM_DIEM = "Thi"


def _bo_dau(s):
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D").lower()


def _dm(ngay):
    return f"{ngay[8:10]}/{ngay[5:7]}"


# ---------------------------------------------------------------------------
# SQLite
# ---------------------------------------------------------------------------
def _conn():
    conn = storage._connect()
    conn.execute("""CREATE TABLE IF NOT EXISTS nhac_viec_gui (
        ngay TEXT NOT NULL, slot TEXT NOT NULL, PRIMARY KEY (ngay, slot))""")
    conn.execute("CREATE TABLE IF NOT EXISTS nhac_viec_xoay (k TEXT PRIMARY KEY, n INTEGER NOT NULL)")
    conn.execute("""CREATE TABLE IF NOT EXISTS nhac_viec_xac_nhan (
        ngay TEXT NOT NULL, loai TEXT NOT NULL, user_id TEXT NOT NULL, ten TEXT,
        xac_nhan_luc TEXT, da_bao INTEGER NOT NULL DEFAULT 0,
        PRIMARY KEY (ngay, loai, user_id))""")
    return conn


def chon_xoay(k, ds):
    """Lấy lần lượt từng câu trong ds (xoay vòng, nhớ vị trí qua các lần khởi động lại bot)."""
    conn = _conn()
    try:
        r = conn.execute("SELECT n FROM nhac_viec_xoay WHERE k=?", (k,)).fetchone()
        n = r[0] if r else 0
        with conn:
            conn.execute("INSERT INTO nhac_viec_xoay (k, n) VALUES (?, ?) ON CONFLICT(k) DO UPDATE SET n=excluded.n",
                         (k, n + 1))
        return ds[n % len(ds)]
    finally:
        conn.close()


def da_gui(ngay, slot):
    """Đánh dấu đã chạy slot (VD "nvdd_18h") của ngày. Trả về True nếu TRƯỚC ĐÓ đã chạy rồi (để không gửi trùng)."""
    conn = _conn()
    try:
        with conn:
            cur = conn.execute("INSERT OR IGNORE INTO nhac_viec_gui (ngay, slot) VALUES (?, ?)", (ngay, slot))
        return cur.rowcount == 0
    finally:
        conn.close()


def cho_xac_nhan(ngay, loai, uid, ten):
    """Ghi 1 việc đang chờ bạn xác nhận (loai: nvdd / cham_diem)."""
    conn = _conn()
    with conn:
        conn.execute("INSERT OR IGNORE INTO nhac_viec_xac_nhan (ngay, loai, user_id, ten) VALUES (?, ?, ?, ?)",
                     (ngay, loai, uid, ten))
    conn.close()


def dang_cho(ngay, uid):
    """Các việc của uid trong ngày CHƯA xác nhận. -> [(loai, ten)]"""
    conn = _conn()
    try:
        return conn.execute("SELECT loai, ten FROM nhac_viec_xac_nhan WHERE ngay=? AND user_id=? "
                            "AND xac_nhan_luc IS NULL", (ngay, uid)).fetchall()
    finally:
        conn.close()


def da_xac_nhan(ngay, loai, uid):
    conn = _conn()
    try:
        r = conn.execute("SELECT xac_nhan_luc FROM nhac_viec_xac_nhan WHERE ngay=? AND loai=? AND user_id=?",
                         (ngay, loai, uid)).fetchone()
        return bool(r and r[0])
    finally:
        conn.close()


def ghi_xac_nhan(ngay, loai, uid, gio):
    conn = _conn()
    with conn:
        conn.execute("UPDATE nhac_viec_xac_nhan SET xac_nhan_luc=? WHERE ngay=? AND loai=? AND user_id=? "
                     "AND xac_nhan_luc IS NULL", (gio, ngay, loai, uid))
    conn.close()


def chua_xac_nhan_can_bao(ngay):
    """Lúc 21h: các việc chưa xác nhận và chưa báo anh -> [(loai, ten)]; đánh dấu đã báo."""
    conn = _conn()
    try:
        rows = conn.execute("SELECT loai, user_id, ten FROM nhac_viec_xac_nhan WHERE ngay=? "
                            "AND xac_nhan_luc IS NULL AND da_bao=0", (ngay,)).fetchall()
        with conn:
            conn.execute("UPDATE nhac_viec_xac_nhan SET da_bao=1 WHERE ngay=? AND xac_nhan_luc IS NULL", (ngay,))
        return [(r[0], r[2]) for r in rows]
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Chọn người nhận NVĐD
# ---------------------------------------------------------------------------
def _lam_ca_chieu(pl, uid, ten):
    p = (pl or {}).get("chieu") or {}
    for vt in ("thu_ngan", "fresh", "fmcg"):
        if ten and ten in (p.get(f"{vt}_names") or []):
            return True
        if uid and uid in (p.get(f"{vt}_users") or []):
            return True
    return uid is not None and uid in (p.get("thu_ngan_fresh_users") or [])


def nguoi_nhan_nvdd(pl):
    """-> {"uid":..., "ten":...} của NVĐD cần nhắc, hoặc None (= nhắc anh Quí)."""
    nv = (pl or {}).get("nvdd") or {}
    for x in nv.get("chieu") or []:
        if x.get("uid"):
            return x
    for x in nv.get("ca_ngay") or []:
        if x.get("uid") and _lam_ca_chieu(pl, x.get("uid"), x.get("ten")):
            return x
    return None


# ---------------------------------------------------------------------------
# Nội dung tin
# ---------------------------------------------------------------------------
# Câu nhắc NVĐD ({X} = Anh/Chị, {x} = anh/chị, {ten} = tên) — anh Quí duyệt 05/12/2026
CAU_NVDD_1 = [
    "{X} {ten} ơi, hôm nay {x} là nhân viên đại diện siêu thị. {X} hoàn tất công việc siêu thị và kiểm tra công việc hằng ngày giúp em nha.",
    "{X} {ten} ơi, nay {x} đại diện siêu thị nè. {X} rà lại giúp em: hoàn tất công việc siêu thị và kiểm tra công việc hằng ngày nha.",
    "Nhắc nhẹ {x} {ten} nè: hôm nay {x} là NVĐD, {x} hoàn tất công việc siêu thị và kiểm tra công việc hằng ngày giúp em với nha.",
]
CAU_NVDD_2 = [
    "{X} {ten} ơi, em nhắc lần 2 nè: công việc siêu thị và kiểm tra hằng ngày {x} hoàn tất chưa ạ?",
    "Sắp đóng cửa rồi {x} {ten} ơi, {x} kiểm tra lại công việc siêu thị giúp em lần cuối nha.",
    "{X} {ten} ơi, còn chút nữa là hết ngày, {x} rà lại công việc siêu thị và kiểm tra hằng ngày giúp em nha.",
]
# Câu nhắc Thi chấm điểm sạch đẹp — anh Quí duyệt 05/12/2026 (16h + 19h, xoay vòng 8 câu)
CAU_CHAM_DIEM = [
    "Chị Thi xinh đẹp ơi chấm điểm siêu thị dùm anh Quí nha, cảm ơn chị rất nhiều.",
    "Chị Thi ơi, tới giờ chấm điểm sạch đẹp rồi nè, chị chấm giúp anh Quí nha, cảm ơn chị nhiều lắm.",
    "Chị Thi dễ thương ơi, chị chấm điểm sạch đẹp siêu thị hôm nay giúp anh Quí với nha, cảm ơn chị ạ.",
    "Chị Thi ơi, em nhắc nhẹ nè: chị chấm điểm sạch đẹp cho siêu thị giúp anh Quí nha, có chị là yên tâm rồi.",
    "Chị Thi chăm chỉ ơi, hôm nay siêu thị sạch đẹp tới đâu rồi chị? Chị chấm điểm giúp anh Quí nha.",
    "Ting ting! Chị Thi ơi, tới giờ chị chấm điểm sạch đẹp siêu thị rồi nè, cảm ơn chị nhiều nha.",
    "Chị Thi ơi, nhờ chị chấm điểm sạch đẹp hôm nay giúp anh Quí nha, chị làm là chuẩn luôn.",
    "Chị Thi xinh gái ơi, chị dành chút thời gian chấm điểm sạch đẹp siêu thị giúp anh Quí nha, cảm ơn chị ạ.",
]


def cau_cuoi(ten):
    X, _ = danh_xung(ten)
    return f"{X} làm xong nhắn \"xong\" giúp em để em báo với anh Quí nha."


def tin_nvdd_ban(ten, ngay, lan):
    dau = f"🔔 Nhắc NVĐD ngày {_dm(ngay)}" if lan == 1 else f"🔔 Nhắc lần 2 – NVĐD ngày {_dm(ngay)}"
    X, x = danh_xung(ten)
    mau = chon_xoay("nvdd_1" if lan == 1 else "nvdd_2", CAU_NVDD_1 if lan == 1 else CAU_NVDD_2)
    cau = mau.format(X=X, x=x, ten=ten)
    return f"{dau}\n{cau}\n{cau_cuoi(ten)}"


def tin_nvdd_anh(ngay, lan, ly_do):
    dau = f"🔔 Nhắc NVĐD ngày {_dm(ngay)}" if lan == 1 else f"🔔 Nhắc lần 2 – NVĐD ngày {_dm(ngay)}"
    return f"{dau}\n{ly_do}, anh hoàn tất công việc siêu thị và kiểm tra công việc hằng ngày nha anh."


def ly_do_nhac_anh(pl):
    if not pl:
        return "Hôm nay chưa có bài phân line"
    nv = pl.get("nvdd") or {}
    if not any(nv.get(k) for k in ("sang", "chieu", "ca_ngay")):
        return "Bài phân line hôm nay chưa có mục NVDD"
    return "Ca chiều hôm nay không có NVĐD"


def tin_cham_diem_thi():
    return f"{chon_xoay('cham_diem', CAU_CHAM_DIEM)}\n{cau_cuoi(TEN_CHAM_DIEM)}"


def tin_cham_diem_anh(ngay):
    return f"🧹 Nhắc chấm điểm sạch đẹp ngày {_dm(ngay)}\nAnh nhớ chấm điểm sạch đẹp cho siêu thị hôm nay nha anh."


def tin_da_xac_nhan(loai, ten, gio):
    if loai == "cham_diem":
        return f"✅ {ten} đã chấm điểm sạch đẹp ({gio})"
    return f"✅ {ten} đã xác nhận hoàn tất NVĐD ({gio})"


def tin_chua_xac_nhan(ngay, ds):
    dong = [f"⚠️ Tới 21h chưa xác nhận ({_dm(ngay)}):"]
    for loai, ten in ds:
        dong.append(f"• {ten}: " + ("chưa phản hồi chấm điểm sạch đẹp" if loai == "cham_diem"
                                     else "chưa xác nhận hoàn tất NVĐD"))
    return "\n".join(dong)


def co_chu_xong(text):
    return bool(re.search(r"\bxong\b", _bo_dau(text)))
