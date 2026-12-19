"""
nhac_viec.py - (04/12/2026) NHẮC VIỆC NHẮN RIÊNG 1-1 (theo yêu cầu anh Quí)

1. NVĐD (nhân viên đại diện) — bài phân line có thêm mục "NVDD" (tag tên bạn), có thể chia
   "NVDD ( sáng )" / "NVDD ( chiều )". 18h và 19h30 (đổi 05/12, trước là 20h) bot nhắn riêng nhắc:
     - có NVĐD ca chiều, hoặc NVDD (không ghi ca) mà bạn đó có làm ca chiều -> nhắc bạn đó
     - chỉ có NVĐD ca sáng / bài phân line không có mục NVDD -> nhắc anh Quí
   Bạn được nhắc trả lời (chữ hoặc sticker) -> bot báo anh đã xác nhận; 21h chưa trả lời -> báo anh.
   Đã xác nhận trước 19h30 thì 19h30 không nhắc lại. Bắt đầu chạy từ NGAY_BAT_DAU_NVDD.
3. NHẮC THI ĐI NGỦ SỚM — 22h30 mỗi ngày, 30 câu xoay vòng, không cần trả lời (08/12).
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
    # (08/12/2026) thêm 22 câu, anh Quí duyệt
    "Chị Thi ơi, siêu thị mình sạch đẹp là nhờ chị đó, chị chấm điểm giúp anh Quí nha.",
    "Chị Thi tuyệt vời ơi, tới lượt chị chấm điểm sạch đẹp rồi nè, cảm ơn chị nhiều ạ.",
    "Chị Thi ơi, em là bot đây, nhắc chị chấm điểm sạch đẹp siêu thị giúp anh Quí nha.",
    "Chị Thi đáng yêu ơi, chị chấm điểm sạch đẹp hôm nay giúp anh Quí với nha, cảm ơn chị nhiều.",
    "Chị Thi ơi, chị bớt chút thời gian chấm điểm sạch đẹp siêu thị giúp anh Quí nha.",
    "Chị Thi giỏi giang ơi, việc chấm điểm sạch đẹp hôm nay nhờ chị hết nha, cảm ơn chị ạ.",
    "Chị Thi ơi, em nhắc chị chấm điểm sạch đẹp nè, chị làm giúp anh Quí là siêu thị mình 10 điểm luôn.",
    "Chị Thi xinh xắn ơi, chị chấm điểm sạch đẹp siêu thị giúp anh Quí nha, cảm ơn chị rất nhiều.",
    "Chị Thi ơi, anh Quí nhờ em nhắc chị chấm điểm sạch đẹp hôm nay nè, chị làm giúp nha.",
    "Chị Thi tận tâm ơi, chị kiểm tra và chấm điểm sạch đẹp siêu thị giúp anh Quí nha, cảm ơn chị ạ.",
    "Chị Thi ơi, tới giờ chấm điểm sạch đẹp rồi, chị làm giúp anh Quí là em yên tâm liền.",
    "Chị Thi siêng năng ơi, chị chấm điểm sạch đẹp siêu thị giúp anh Quí nha, cảm ơn chị nhiều.",
    "Ting ting! Có tin nhắn cho chị Thi: nhờ chị chấm điểm sạch đẹp siêu thị giúp anh Quí nha.",
    "Chị Thi ơi, siêu thị đẹp hay chưa là do chị chấm đó, chị chấm giúp anh Quí nha.",
    "Chị Thi dễ mến ơi, em nhắc nhỏ: chị chấm điểm sạch đẹp hôm nay giúp anh Quí nha.",
    "Chị Thi ơi, mọi người đang chờ điểm sạch đẹp của chị nè, chị chấm giúp anh Quí nha.",
    "Chị Thi chu đáo ơi, chị chấm điểm sạch đẹp siêu thị giúp anh Quí với nha, cảm ơn chị ạ.",
    "Chị Thi ơi, em gửi chị lời nhắc chấm điểm sạch đẹp nè, chị làm giúp anh Quí nha.",
    "Chị Thi xinh đẹp ơi, chị dành 5 phút chấm điểm sạch đẹp siêu thị giúp anh Quí nha.",
    "Chị Thi ơi, nhờ có chị mà siêu thị luôn sạch đẹp, chị chấm điểm hôm nay giúp anh Quí nha.",
    "Chị Thi nhanh nhẹn ơi, chị chấm điểm sạch đẹp siêu thị giúp anh Quí nha, cảm ơn chị nhiều lắm.",
    "Chị Thi ơi, em lại nhắc chị nè: chấm điểm sạch đẹp siêu thị giúp anh Quí nha, cảm ơn chị ạ.",
]
# (08/12/2026) Nhắc Thi đi ngủ sớm lúc 22h30 mỗi ngày — 30 câu xoay vòng, anh Quí duyệt. Không cần trả lời.
CAU_NGU = [
    "Chị Thi ơi, đã 10 giờ rưỡi tối rồi đó. Cả ngày nay chị đứng quầy, chạy việc cũng mệt lắm rồi, giờ chị cất điện thoại đi ngủ sớm để mai thức dậy thật khỏe nha. Chúc chị ngủ thật ngon ạ.",
    "Chị Thi ơi, hôm nay chị vất vả nhiều rồi. Giờ là lúc để cơ thể được nghỉ ngơi, chị đi ngủ sớm một chút nha, mai mình lại cùng nhau làm việc thật vui. Ngủ ngon chị nhé.",
    "Chị Thi ơi, trời khuya rồi đó chị. Thức khuya nhiều dễ mệt người lắm, chị tắt đèn nghỉ ngơi sớm giúp em nha. Chúc chị có một giấc ngủ thật sâu ạ.",
    "Chị Thi xinh đẹp ơi, ngủ sớm vừa khỏe người vừa đẹp da nữa đó chị. Giờ chị buông điện thoại xuống, nghỉ ngơi thật thoải mái nha. Chúc chị ngủ ngon và mơ thật đẹp.",
    "Chị Thi ơi, em nhắc nhẹ chị nè: tới giờ đi ngủ rồi. Mai còn một ngày làm việc nữa, chị ngủ đủ giấc để có thật nhiều năng lượng nha. Ngủ ngon chị ạ.",
    "Chị Thi ơi, 10 giờ rưỡi rồi chị ơi. Anh Quí với em chúc chị buổi tối thật bình yên, chị nghỉ ngơi sớm để giữ sức khỏe nha. Ngủ ngon chị nhé.",
    "Chị Thi chăm chỉ ơi, chị lo cho siêu thị cả ngày rồi, giờ tới lúc lo cho bản thân mình nè. Chị đi ngủ sớm, thả lỏng người cho thật thoải mái nha. Chúc chị ngủ ngon ạ.",
    "Ting ting! Giờ đi ngủ của chị Thi tới rồi nè. Hôm nay chị đã làm rất tốt, giờ chị nghỉ ngơi thật trọn vẹn nha. Chúc chị ngủ ngon và mai thức dậy thật tươi tỉnh.",
    "Chị Thi ơi, ngủ đủ giấc là bí quyết để khỏe mạnh đó chị. Chị đừng thức khuya quá nha, nghỉ sớm để mai đi làm thật vui vẻ. Chúc chị ngủ ngon ạ.",
    "Chị Thi dễ thương ơi, khuya rồi đó chị. Chị gác lại mọi việc, nghỉ ngơi sớm để mai thức dậy thật tươi tỉnh nha. Em chúc chị một đêm thật yên giấc.",
    "Chị Thi ơi, điện thoại cũng cần sạc pin mà người mình cũng cần nghỉ ngơi đó chị. Chị cắm sạc điện thoại rồi đi ngủ sớm nha. Chúc chị ngủ thật ngon ạ.",
    "Chị Thi ơi, em chúc chị đêm nay có một giấc ngủ thật sâu và thật ngon. Mai thức dậy chị sẽ thấy người nhẹ nhõm, tràn đầy năng lượng. Chị nghỉ sớm nha.",
    "Chị Thi ơi, đã 10 giờ rưỡi tối rồi đó. Chị nghỉ ngơi sớm để giữ sức khỏe nha, sức khỏe của chị là quan trọng nhất. Chúc chị ngủ ngon ạ.",
    "Chị Thi tuyệt vời ơi, hôm nay chị làm tốt lắm rồi. Giờ chị cho mình nghỉ ngơi một chút, đi ngủ sớm để mai tiếp tục tỏa sáng nha. Ngủ ngon chị nhé.",
    "Chị Thi ơi, em nhắc chị nè: tới giờ đi ngủ rồi đó. Chị tắt máy, đắp chăn, thả lỏng người cho thật thoải mái nha. Chúc chị ngủ thật ngon ạ.",
    "Chị Thi ơi, ngủ sớm để mai có thật nhiều năng lượng làm việc nha chị. Một giấc ngủ ngon sẽ giúp chị khỏe hơn nhiều đó. Chúc chị ngủ ngon.",
    "Chị Thi xinh xắn ơi, khuya rồi chị buông điện thoại xuống nghỉ ngơi thôi nè. Mắt cũng cần được nghỉ sau một ngày dài rồi chị. Ngủ ngon chị nhé.",
    "Chị Thi ơi, một ngày dài đã qua rồi. Chị nghỉ ngơi cho thật khỏe, để mai mình lại cùng nhau làm việc thật hăng say nha. Chúc chị ngủ ngon ạ.",
    "Chị Thi ơi, thức khuya không tốt cho sức khỏe đâu chị. Chị đi ngủ sớm giúp em nha, mai dậy sẽ thấy khỏe khoắn hơn nhiều. Ngủ ngon chị ạ.",
    "Chị Thi ơi, chúc chị buổi tối thật bình yên và một giấc ngủ thật ngon. Mai mình lại cùng cả nhà làm việc vui vẻ nha chị.",
    "Chị Thi đáng yêu ơi, tới giờ ngủ rồi nè. Chị nghỉ ngơi sớm để giữ gìn sức khỏe nha, có sức khỏe là có tất cả mà chị. Chúc chị ngủ ngon.",
    "Chị Thi ơi, em là bot TROLY đây. Em được anh Quí nhờ nhắc chị đi ngủ sớm nè, chị nghỉ ngơi cho khỏe nha. Ngủ ngon chị nhé.",
    "Chị Thi ơi, khuya rồi đó chị. Chị cho đôi mắt được nghỉ ngơi sau một ngày dài làm việc nha, ngủ sớm để mai thật tỉnh táo. Chúc chị ngủ ngon ạ.",
    "Chị Thi ơi, ngủ sớm dậy sớm thì người khỏe, tinh thần cũng vui hơn đó chị. Chị nghỉ ngơi sớm nha, mai đi làm thật tỉnh táo. Ngủ ngon chị ạ.",
    "Chị Thi siêng năng ơi, chị làm việc nhiều rồi, giờ phải ngủ bù cho cơ thể được nghỉ ngơi nha. Em chúc chị một giấc ngủ thật trọn vẹn.",
    "Chị Thi ơi, 10 giờ rưỡi rồi nè. Chị lên giường nghỉ ngơi, gác hết mọi lo lắng lại cho ngày mai nha. Chúc chị ngủ thật ngon.",
    "Chị Thi ơi, giữ sức khỏe đơn giản nhất là ngủ sớm và ngủ đủ đó chị. Chị nghỉ ngơi sớm nha, mai mình gặp nhau ở siêu thị. Ngủ ngon chị ạ.",
    "Chị Thi ơi, em chúc chị đêm nay ngủ thật ngon, sáng mai thức dậy thật vui. Chị nhớ đi ngủ sớm để giữ gìn sức khỏe nha.",
    "Chị Thi chu đáo ơi, cả ngày chị lo cho siêu thị rồi, giờ tới lúc lo cho mình nè. Chị đi ngủ sớm, nghỉ ngơi thật khỏe nha. Chúc chị ngủ ngon ạ.",
    "Chị Thi ơi, tắt điện thoại, đắp chăn thật ấm, rồi ngủ một giấc thật ngon thôi chị. Mai mình lại bắt đầu một ngày mới thật vui nha. Ngủ ngon chị ạ.",
]


def tin_ngu_thi():
    return chon_xoay("ngu_thi", CAU_NGU)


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


# (19/12/2026) Tin chúc sinh nhật Thi — nhắn riêng ĐÚNG 1 LẦN lúc 0h00 ngày 09/01/2027 (anh Quí duyệt)
NGAY_SINH_NHAT_THI = "2027-01-09"
TIN_SINH_NHAT_THI = (
    "🌙 Chị Thi ơi, giữa lúc cả thành phố đã ngủ, có một người vẫn thức để đợi đúng khoảnh khắc này. "
    "Chúc mừng sinh nhật chị! Mong tuổi mới của chị ngập tràn yêu thương, nụ cười lúc nào cũng rạng rỡ "
    "như cách chị đi làm vui tươi mỗi ngày. Chúc chị luôn khỏe mạnh, bình yên và được yêu thương thật nhiều. "
    "Ngủ ngon và mơ thật đẹp nha chị. 💖\n\n"
    "Anh Quí cảm ơn chị đã hỗ trợ trong thời gian qua, và chúc chị tất cả, trừ vất vả. 🎂"
)
