"""
excel_reader.py - Đọc 3 loại file Excel mà bot nhận:

1) File "doanh thu theo siêu thị" (nhiều dòng, mỗi dòng 1 siêu thị / 1 ngày)
   -> read_all_rows() (giữ nguyên logic cũ, không đổi)

2) File "doanh thu chi tiết" theo ngành hàng / sản phẩm (nhiều dòng, mỗi dòng
   1 sản phẩm bán ra trong ngày, cùng 1 siêu thị)
   -> read_category_rows() (phục vụ báo cáo "MỤC TIÊU KHUYẾN MÃI":
      Nấm / C2 các loại / Nước giặt 888)

3) File "BC tồn theo model" (tồn kho từng sản phẩm tại siêu thị)
   -> read_stock_rows() (mới thêm, phục vụ tính "% bán trên tồn" cho
      báo cáo MỤC TIÊU KHUYẾN MÃI — [02/10/2026] hiện thẻ MTKM bản mới
      không còn hiển thị cột % này nữa, xem ghi chú tại attach_stock_percentage)

detect_file_type() dùng để tự động phân biệt 3 loại file khi người dùng gửi
file vào bot, không cần người dùng khai báo loại file.
"""
import os
import openpyxl
import re
import unicodedata
from datetime import datetime

import ton_kho_dai_han  # (27/11/2026) 20 mã tồn kho dài hạn: đếm số bán theo model
import hoat_nao  # (04/12/2026) hoạt náo 05–06/12: đếm số bán 17 mã

# ---------------------------------------------------------------------------
# LOẠI 1: FILE DOANH THU THEO SIÊU THỊ (giữ nguyên như code cũ)
# ---------------------------------------------------------------------------
COL = {
    "ngay": "Ngày",
    "ma_st": "Mã siêu thị",
    "ten_st": "Tên siêu thị",
    # Dùng số liệu CHƯA VAT theo lựa chọn của anh
    "dt_offline": "Doanh thu offline",
    "dt_online": "Doanh thu Online",
    "bill_offline": "Tổng số bill",
    "bill_online": "Tổng số bill online",
    "tinh": "Tỉnh/TP",
}

# Cột đặc trưng của file "chi tiết ngành hàng" (per-product)
# (14/11/2026) Bot chỉ phục vụ 1 siêu thị. File POS có cột "Mã siêu thị" mà KHÔNG có dòng nào của
# siêu thị này (lỡ gửi file siêu thị khác) -> bot không nạp, tránh số MTKM/doanh thu bị đè sai.
MA_ST_CHINH = (os.environ.get("MA_SIEU_THI") or "8363").strip()
_NHAN_COT_MA_ST = ("Mã siêu thị", "Mã ST", "storeid")


def _chuan_ma_st(v):
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def kiem_tra_sieu_thi(path):
    """Trả về (hop_le, mo_ta). hop_le=False khi file có cột mã siêu thị nhưng không có dòng nào của
    MA_ST_CHINH; mo_ta = "mã - tên" siêu thị trong file. File không có cột mã siêu thị -> (True, "")."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        cot_ma = cot_ten = None
        khac = {}
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if cot_ma is None:
                if i >= 10:
                    return True, ""
                nhan = [str(c).strip() if c is not None else "" for c in row]
                for j, n in enumerate(nhan):
                    if n in _NHAN_COT_MA_ST:
                        cot_ma = j
                        break
                if cot_ma is not None and "Tên siêu thị" in nhan:
                    cot_ten = nhan.index("Tên siêu thị")
                continue
            if cot_ma >= len(row) or row[cot_ma] in (None, ""):
                continue
            ma = _chuan_ma_st(row[cot_ma])
            if ma == MA_ST_CHINH:
                return True, ""
            if ma not in khac:
                ten = row[cot_ten] if cot_ten is not None and cot_ten < len(row) else ""
                khac[ma] = f"{ma} - {str(ten or '').strip()}".strip(" -")
        if cot_ma is None or not khac:
            return True, ""
        return False, ", ".join(list(khac.values())[:3])
    finally:
        wb.close()


CATEGORY_COL = {
    "ngay": "Ngày xuất",
    "ten_st": "Tên siêu thị",
    "ma_sp": "Mã sản phẩm",
    "ten_sp": "Tên sản phẩm",
    "nganh_hang": "Ngành hàng",
    "nhom_hang": "Nhóm hàng",
    "ten_hang": "Tên Hãng",
    "don_vi": "Đơn vị",
    "sl_thuc_xuat": "SL thực xuất",
    "thanh_tien": "Thành tiền phải thu khách hàng (chưa VAT)",
    "hinh_thuc_xuat": "Tên hình thức xuất bán",
}

# (02/11/2026) Thi đua Celano tháng 11 (KV anh Nam) — 4 mã Model tính thưởng
CELANO_MODELS = {
    "2609001656",  # Yến mạch vị Café latte 180ml
    "2609001221",  # Yến mạch vị Matcha latte 180ml
    "2609001657",  # Yến mạch vị Nguyên bản 180ml
    "2609001223",  # Trà sữa vị Gạo rang có thạch 170ml
}
# (16/11/2026) Thi đua tuần 3 (16–22/11) anh Quí chốt: CHỈ 3 mã sữa tiệt trùng Celano CÓ THẠCH 170ml
# (KHÔNG tính gạo rang) — từ 16/11 trường celano_loc đếm 3 mã này.
CELANO_THACH_MODELS = {
    "2610000628",  # TUST tiệt trùng Celano mè đen có thạch hộp 170ml
    "2610000626",  # TUST tiệt trùng Celano đậu xanh có thạch hộp 170ml
    "2610000627",  # TUST tiệt trùng Celano cốm dừa có thạch hộp 170ml
}
NGAY_DOI_MA_CELANO = "2026-11-16"


def _ma_celano_theo_ngay(ngay_str):
    return CELANO_THACH_MODELS if ngay_str >= NGAY_DOI_MA_CELANO else CELANO_MODELS

# (08/11/2026) Thi đua tuần 2 (09–15/11): kem đánh răng P/S 2 mã — đếm số tuýp/hộp bán (anh Quí: bán hết tồn)
#   khớp theo "Mã sản phẩm" (anh đưa) hoặc mã Model tương ứng trong POS 76
KDR_PS_MA = {
    "9252712000461", "2208000817",   # P/S Muối hồng & hoa cúc hộp 230g
    "9252712000219", "2009001129",   # P/S Baking soda & hương thảo 230g
}

# (20/11/2026) Táo cherry hộp 500gr — mục tiêu thu ngân tối thiểu 12 hộp/ngày từ 21/11 (đếm số hộp bán)
TAO_CHERRY_HOP_MA = {"1232854000547", "2409000859"}

# (21/11/2026) Hổ báo T11: ĐẠI TIỆC SNACK CN 22/11 (mua 5 tặng 5, đồng giá 12k) — danh sách 9 SP áp dụng 22/11.
# Chỉ đếm GÓI KHÁCH TRẢ TIỀN (POS 76 không có dòng gói tặng): mua 5 tặng 5 -> tính 5.
SNACK_DAI_TIEC_RE = [re.compile(p) for p in (
    r"SWING.*NY ?STEAK", r"O'? ?STAR.*KIM ?CHI", r"O'? ?STAR.*TẢO BIỂN", r"KING MARINE", r"MASITA",
    r"O'? ?STAR.*MAYO", r"KARAMUCHO.*PH[OÔ] ?MAI", r"O'? ?STAR.*TRỨNG MUỐI", r"KARAMUCHO.*KHOAI TÂY.*CAY")]

# (29/11/2026) Đại tiệc snack CN tuần 2 (29/11): TẤT CẢ snack OISHI gói 63G/68G/75G đồng giá 12K, mua 5 tặng 5
#   (ảnh "Danh sách áp dụng ngày 29/11" — KHÔNG có Karamucho). 15 mã trong danh sách, 8363 chỉ có 10 mã dưới;
#   chưa có: bắp 4 lớp sriracha 68g, bắp socola 75g, khoai tây tự nhiên kem cheese / tảo biển 63g, tôm cay đặc biệt 68g.
SNACK_M5T5_THEO_NGAY = {"2026-11-29": {
    "2611005205", "2611005207", "2611005208",   # Oishi 68g: bí đỏ bò nướng, phồng mực, phomat miếng
    "2412000790", "2412000791", "2304001830",   # Oishi 65g: đậu xanh nước dừa, tôm xốt tương mật ong, vị tôm cay nồng
    "1811000823", "1607002744", "2609003608",   # Oishi nhân 75g: đậu phộng hải sản siêu cay, vị dừa, cốt dừa cà phê cộng
    "1607002743",                               # Oishi nhân socola
},
    # (06/12/2026) Snack CN 06/12: Oishi đồng giá 12k mua 5 tặng 5 (ảnh "Chủ nhật 06/12" trong data của Quí).
    #   Danh sách 20 dòng (cua xốt chua ngọt ghi 2 lần); 8363 có 13 mã gói lớn. Chưa có mã: tôm cay đặc biệt 68g,
    #   cà chua 68g, khoai tây tự nhiên tảo biển / kem cheese mật ong 63g, bắp socola 68g, bắp 4 lớp sriracha 68g.
    #   KHÔNG tính gói nhỏ 32–35g (không thuộc nhóm 12k) và Oishi nhân socola hazelnut (không có trong danh sách).
    "2026-12-06": {
        "2304001830", "2412000791", "2412000790",   # 65g: vị tôm cay nồng, tôm xốt tương mật ong, đậu xanh nước dừa
        "2611005207", "2611005208", "2611005882",   # 68g: phồng mực, phomat miếng, hành
        "2611005881", "2611005205", "2611005880",   # 68g: cua xốt chua ngọt, bí đỏ vị bò nướng, bắp ngọt
        "1607002744", "1607002743", "1811000823",   # nhân 75g: vị dừa, socola, đậu phộng hải sản siêu cay
        "2609003608",                               # nhân cốt dừa cà phê cộng 75g
    },
    # (10/12/2026) Snack CN 13/12: TẤT CẢ snack Oishi / Ostar / Swing đồng giá 12k mua 5 tặng 5 (ảnh poster "Áp dụng
    #   13/12" trong data của Quí). 8363 có 20 mã gói lớn 12k: 13 mã Oishi như 06/12 + 7 mã Orion (Swing, Ostar,
    #   Masita, King Marine Boy). Chưa có mã: Ostar xoài muối ớt 40g, Oishi tôm cay đặc biệt 68g, cà chua 68g,
    #   bắp socola 68g, bắp 4 lớp sriracha 68g. KHÔNG tính gói 32–35g (6k) và nhân socola hazelnut (không có trong poster).
    "2026-12-13": {
        "2304001830", "2412000791", "2412000790",   # Oishi 65g: vị tôm cay nồng, tôm xốt tương mật ong, đậu xanh nước dừa
        "2611005207", "2611005208", "2611005882",   # Oishi 68g: phồng mực, phomat miếng, hành
        "2611005881", "2611005205", "2611005880",   # Oishi 68g: cua xốt chua ngọt, bí đỏ vị bò nướng, bắp ngọt
        "1607002744", "1607002743", "1811000823",   # Oishi nhân 75g: vị dừa, socola, đậu phộng hải sản siêu cay
        "2609003608",                               # Oishi nhân cốt dừa cà phê cộng 75g
        "1607002777", "1607002756", "1607002750",   # Swing Nysteak, Ostar tảo biển, Ostar kimchi
        "2406001615", "2506001022",                 # Ostar sốt mayo Hàn Quốc 50g, O'Star khoai tây phô mai trứng muối 56g
        "2304016388", "2303017285",                 # Orion Masita bắp bơ Hàn Quốc 60g, King Marine Boy tảo biển 56g
    },
    # (18/12/2026) CN 20/12: TẤT CẢ snack OISHI/KARAMUCHO đồng giá 12k mua 5 tặng 5 (poster 21 mã). Chỉ lấy mã 8363
    #   có bán (POS 322 18/12); KHÔNG tính gói nhỏ 32–35g, socola hazelnut, đậu phộng Oishi. 6 mã trên poster 8363 không
    #   có hàng (tôm cay đặc biệt 68g, cà chua 68g, bắp socola, bắp 4 lớp sriracha, khoai tây kem cheese / tảo biển 63g).
    "2026-12-20": {
        "2304001830", "2412000791", "2412000790",   # Oishi 65g: vị tôm cay nồng, tôm xốt tương mật ong, đậu xanh nước dừa
        "2611005207", "2611005208", "2611005882",   # Oishi 68g: phồng mực, phomat miếng, hành
        "2611005881", "2611005205", "2611005880",   # Oishi 68g: cua xốt chua ngọt, bí đỏ vị bò nướng, bắp ngọt
        "1607002744", "1607002743", "1811000823",   # Oishi nhân 75g: vị dừa, socola, đậu phộng hải sản siêu cay
        "2609003608",                               # Oishi nhân cốt dừa cà phê cộng 75g
        "2505000704", "1807001236",                 # Karamucho: bắp phomai cay 60g, khoai tây vị cay 44g
    },
}

# (21/11/2026) CTKM bánh kẹo MUA 2 TẶNG 1 (file "CTKM MUA 2 TẶNG 1 _ BÁNH KẸO _ 19.11 - 30.11") — Model -> ngày kết thúc.
# Chỉ các mã áp dụng Miền Tây (bỏ Lotte Chocolat chỉ Miền Trung/Bắc, bỏ Poca đã hết 15/11). Đếm gói khách trả tiền.
BANH_M2T1_DEN = {
    # chạy tới 30/11
    "1703000994": "2026-11-30", "1703000995": "2026-11-30", "2310000268": "2026-11-30", "2310000269": "2026-11-30",
    "2407000053": "2026-11-30", "2411000034": "2026-11-30", "2607000805": "2026-11-30", "2304001142": "2026-11-30",
    "2607002565": "2026-11-30", "2607002566": "2026-11-30", "2606000809": "2026-11-30", "2610000436": "2026-11-30",
    "2610000731": "2026-11-30", "2605001484": "2026-11-30",
    # chỉ 20/11 -> 25/11
    "2310002450": "2026-11-25", "2309017129": "2026-11-25", "2604004517": "2026-11-25", "1803000432": "2026-11-25",
    "1608000819": "2026-11-25", "2611003912": "2026-11-25", "2611003913": "2026-11-25", "2611003911": "2026-11-25",
    "2609002328": "2026-11-25", "2609002338": "2026-11-25", "2405000267": "2026-11-25", "2405000268": "2026-11-25",
    "2508002911": "2026-11-25", "2607000922": "2026-11-25", "2607000923": "2026-11-25",
}
BANH_M2T1_TU = "2026-11-20"

# (21/11/2026) BẮP MỸ (TRÁI) — Model 1903000016 (gồm cả "COMBO 3 TRÁI BẮP MỸ" -> tính 3 trái)
BAP_MY_MODEL = "1903000016"
# (27/11/2026) Xả tồn trứng 28–30/11: anh Quí CHỈ tính TRỨNG GÀ HỘP 10 (Model 1608000786; combo N hộp tính N)
TRUNG_GA_H10_MODEL = "1608000786"
def he_so_kg_thit(don_vi, ten_upper):
    """(30/11/2026) Số kg của 1 đơn vị bán thịt: Kg -> 1; khay/túi -> theo "500G", "1KG", "TÚI 200GR" trên
    đơn vị/tên; không ghi trọng lượng (VD gà mía nguyên con) -> tạm 1 kg."""
    s = unicodedata.normalize("NFC", (don_vi or "") + " " + (ten_upper or "")).upper()
    if (don_vi or "").strip().upper() == "KG":
        return 1.0
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*KG", s)
    if m:
        return float(m.group(1).replace(",", "."))
    m = re.search(r"(\d+)\s*G(?:R)?\b", s)
    if m:
        return int(m.group(1)) / 1000
    return 1.0


# (03/12/2026) ĐẶT HÀNG GẤP 2 SỨC BÁN · 6 MÃ RAU CỦ T12 (file miền anh Hoàng) — đếm theo MÃ SẢN PHẨM, không tính tặng.
#   Bí đỏ hồ lô TRÁI · dưa leo kg · mướp hương kg · chanh không hạt kg · bắp Mỹ trái · bí xanh kg
# (06/12/2026) anh Quí: bí đỏ hồ lô chạy KG (mã 2701122051100 "BÍ ĐỎ HỒ LÔ" cân kg) — giữ mã trái 1233020000251
#   trong danh sách để số ngày 05/12 cũ vẫn đọc được
# (06/12/2026) + dưa lưới tròn ruột cam (kg, mã 9932855000009) — mục tiêu 07–08/12, đếm chung kiểu theo mã
# (06/12/2026) + chân giò heo (Đức) (kg, mã 1232848000103) — mục tiêu Fresh 07–09/12
RAU_X2_MA = ("1233020000251", "2701122051100", "2701122050100", "2701122049400", "1233020000236", "1232844000034",
             "2701122050000", "9932855000009", "1232848000103",
             "1232854000613",  # (10/12/2026) + quýt giống Úc túi 800g — mục tiêu thu ngân 11–16/12 theo lệnh hàng về
             "1232854000324",  # (16/12/2026) + quýt giống Úc BÁN KG (thùng 9kg) — mã thật từ POS 89
             "1233901000222",  # (19/12/2026) + gà mía Hàn Quốc (con) — lô gói KM 79k/con 18–20/12
             "1232854000058")  # (21/12/2026) + lê xanh (kg) — về 21/12, 23/12, 25/12

# (29/11/2026) Táo Nam Phi giòn ngọt HỘP 500gr (mã mới, về từ 02/12) — dò theo tên, bỏ túi 1kg
TAO_NAM_PHI_500_RE = re.compile(r"TÁO\s+NAM\s+PHI.*500\s*G")
# (14/12/2026) quýt giống Úc BÁN KG (về thùng 9kg, thưởng bán 17–19/12) — đếm theo TÊN + đơn vị Kg vì chưa có mã;
#   KHÔNG tính quýt túi 800g (mục "quyt" riêng)
QUYT_UC_KG_RE = re.compile(r"QUÝT\b.*\bÚC\b")
TRUNG_GA_H10_RE = re.compile(r"TRỨNG\s+GÀ\s+HỘP\s*10(?!\d)")

# (23/11/2026) TRI ÂN BÁNH TƯƠI — MUA 1 TẶNG 1 (thứ 3 hằng tuần) — 27 Model trong file "Danh sách bánh tươi KM 1+1".
# Đếm gói khách trả tiền (gói tặng không có trong POS 76): mua 1 tặng 1 -> tính 1.
# (23/11/2026) RAU LÁ GÓI 500G / 300G (Fresh) — 12 Model: cải thìa, cải ngọt, rau muống, cải bẹ xanh, mồng tơi,
# cải bẹ dún, rau dền, rau lang (500g) + xà lách lolo, xà lách búp mỡ, tần ô (300g). Không tính bún tươi, giá.
RAU_LA_GOI_MODELS = {"2201002380", "2201002379", "2201002383", "2504000368", "2201002378", "2201002382", "2504000120", "2201002377", "2201002381", "2504001369", "2201002389", "1607003809"}

BANH_TUOI_11_MODELS = {"1909000209", "1909000208", "2009000026", "2505001972", "2505001973", "2208001346", "2004000100", "1907001126", "2602000254", "2609003491", "2610000187", "2610000188", "2603001754", "2604000209", "2604004630", "2605002895", "2507002000", "2505002694", "2208001345", "2609004183", "1907001131", "2304001823", "2406001438", "2505002749", "2601001566", "2512000394", "2607005489"}

# Cột đặc trưng của file "BC tồn theo model" (tồn kho)
STOCK_COL = {
    "model": "Model",
    "ma_sp": "Mã sản phẩm",
    "ten_st": "Tên siêu thị",
    "ton_kho": "Tồn kho siêu thị",
    "don_vi": "Đơn vị",
}

def _header_row(ws):
    return [str(c.value).strip() if c.value is not None else "" for c in ws[1]]

def detect_file_type(input_path):
    """Trả về 'revenue', 'category', 'stock', 'fresh', hoặc None nếu không nhận diện được."""
    wb = openpyxl.load_workbook(input_path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    headers = set(_header_row(ws))
    wb.close()

    if {"SL hủy tồn", "SL mất mát kiểm kê", "ĐVT quy đổi"}.issubset(headers):
        return "fresh"
    if {"Doanh thu offline", "Doanh thu Online", "Mã siêu thị"}.issubset(headers):
        return "revenue"
    if {"Tên sản phẩm", "Ngành hàng", "Nhóm hàng"}.issubset(headers):
        return "category"
    if {"Tồn kho siêu thị", "Mã sản phẩm", "Model"}.issubset(headers):
        return "stock"
    return None

def _find_col_index(header_row, name):
    for i, cell in enumerate(header_row, start=1):
        if str(cell.value).strip() == name:
            return i
    return None

def read_all_rows(input_path):
    """Đọc toàn bộ dòng dữ liệu trong sheet đầu tiên (file doanh thu theo siêu thị).
    Trả về (ngay_str, list_of_dict) — mỗi dict là 1 siêu thị."""
    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.worksheets[0]
    header_row = list(ws[1])
    col_idx = {key: _find_col_index(header_row, label) for key, label in COL.items()}
    missing = [k for k, v in col_idx.items() if v is None]
    if missing:
        raise ValueError(
            f"Không tìm thấy các cột: {[COL[m] for m in missing]}. "
            "Kiểm tra lại file có đúng định dạng doanh thu theo siêu thị không."
        )
    rows = []
    for r in range(2, ws.max_row + 1):
        ma_st = ws.cell(row=r, column=col_idx["ma_st"]).value
        if ma_st is None:
            continue
        ngay = ws.cell(row=r, column=col_idx["ngay"]).value
        if isinstance(ngay, datetime):
            ngay_str = ngay.strftime("%Y-%m-%d")
        else:
            ngay_str = str(ngay)[:10]
        rows.append({
            "ngay": ngay_str,
            "ma_st": str(ma_st),
            "ten_st": ws.cell(row=r, column=col_idx["ten_st"]).value,
            "tinh": ws.cell(row=r, column=col_idx["tinh"]).value,
            "dt_offline": float(ws.cell(row=r, column=col_idx["dt_offline"]).value or 0),
            "dt_online": float(ws.cell(row=r, column=col_idx["dt_online"]).value or 0),
            "bill_offline": float(ws.cell(row=r, column=col_idx["bill_offline"]).value or 0),
            "bill_online": float(ws.cell(row=r, column=col_idx["bill_online"]).value or 0),
        })
    if not rows:
        raise ValueError("Không tìm thấy dòng dữ liệu nào trong file.")
    return rows[0]["ngay"], rows

# ---------------------------------------------------------------------------
# LOẠI 2: FILE CHI TIẾT NGÀNH HÀNG (Nấm / C2 các loại / Nước giặt 888)
# [02/10/2026] Đã bỏ BÁNH TRUNG THU (hết mùa, không còn dữ liệu bán từ
# 25/09) theo chốt với anh Quí, thay bằng NƯỚC GIẶT 888. C2 thu hẹp lại
# còn ĐÚNG 2 sản phẩm anh Quí yêu cầu theo dõi (trước đây theo dõi 7 sản
# phẩm C2 khác nhau).
# ---------------------------------------------------------------------------

# 2 sản phẩm C2 theo dõi cho MTKM (chốt với anh Quí 02/10/2026) — khớp theo
# CẢ 2 từ khóa cùng có trong tên sản phẩm (tránh lẫn giữa các sản phẩm C2
# có từ gần giống nhau, vd cùng có chữ "VẢI").
C2_TARGETS = [
    ("Trà hồng C2 vị vải chai 455ml", ["HỒNG", "VẢI"]),
    ("Nước sâm hoa cúc thảo mộc C2 Cool chai 280ml", ["SÂM", "CÚC"]),
]

# Nước giặt xả 888 theo dõi cho MTKM (mới 02/10/2026) — CHỈ 1 sản phẩm,
# đơn vị gốc là "túi", không cần quy đổi gì cả.
NUOC_GIAT_888_TEN = "Nước giặt xả 888 hương phấn thơm túi 3.2kg"
NUOC_GIAT_888_KEYWORDS = ["888", "GIẶT"]

UNIT_TO_CHAI = {
    "THÙNG": 24,
    "LỐC": 6,
    "CHAI": 1,
}

def _unit_multiplier(don_vi):
    if not don_vi:
        return 1
    key = str(don_vi).strip().upper()
    return UNIT_TO_CHAI.get(key, 1)

# 5 nhóm ngành hàng gộp theo yêu cầu, hiển thị trong bảng "DOANH THU THEO NGÀNH HÀNG"
# của thẻ báo cáo doanh thu. key = tên hiển thị, value = danh sách tên "Ngành hàng"
# gốc trong file cần cộng gộp lại.
NGANH_HANG_GROUPS = [
    ("Bia Nước", ["Bia Các Loại", "Thức uống giải khát các loại"]),
    ("Sữa - Đông Mát", ["Sữa - Thức uống bổ dưỡng các loại", "Thực phẩm đông lạnh - Hàng mát các loại"]),
    ("Thịt Gia Cầm", ["Thịt gia cầm gia súc các loại"]),
    ("Trái Cây - Rau Củ", ["Trái Cây Các Loại", "Rau Củ Các Loại"]),
    ("Thủy Hải Sản", ["Thủy Hải Sản Các Loại"]),
]

def _parse_ngay_xuat(ngay_val):
    """Chuẩn hóa ô "Ngày xuất" về chuỗi "YYYY-MM-DD".
    Nhận cả kiểu datetime của Excel lẫn chuỗi "dd/mm/yyyy" hoặc "yyyy-mm-dd"."""
    if isinstance(ngay_val, datetime):
        return ngay_val.strftime("%Y-%m-%d")
    if not ngay_val:
        return None
    s = str(ngay_val).strip()[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s


def _empty_day_acc():
    return {
        "ten_st": None,
        "nam": 0.0,
        "mien_tuoi_goi": 0.0,  # (06/12/2026) miến tươi (nhóm Nấm Các Loại) — số gói trả tiền
        "c2": {ten: {"sl": 0.0, "thanh_tien": 0.0} for ten, _ in C2_TARGETS},
        "ng888_sl": 0.0,
        "ng888_tien": 0.0,
        "nganh_hang": {},
        "phan_tich": {},
        "heo_cp_kg": 0.0,
        "c2_loc": 0.0,
        "trung_vi": 0.0,
        "trung_ga10_hop": 0.0,
        "trung_ga10_tien": 0.0,
        "heo_cp_damo_kg": 0.0,
        "celano_loc": 0.0,
        "celano_tien": 0.0,
        "kdr_ps_tuyp": 0.0,
        "tao_cherry_hop": 0.0,
        "tao_nam_phi_hop": 0.0,
        "thit_kg": 0.0,
        "snack_m5t5_goi": 0.0,
        "banh_m2t1_goi": 0.0,
        "bap_my_trai": 0.0,
        "banh_tuoi_goi": 0.0,
        "rau_la_goi": 0.0,
        "rau_x2": {ma: 0.0 for ma in RAU_X2_MA},
        "quyt_uc_kg": 0.0,  # (14/12/2026) quýt giống Úc bán kg
        "hoat_nao": {},  # (04/12/2026) hoạt náo 05–06/12: số bán trả tiền theo mã (hoat_nao.py)
        "hoat_nao_tien_ma": {},  # (04/12/2026) doanh thu (chưa VAT) từng mã hoạt náo
        "tkdh_ban": {},
    }


def _finish_day_payload(ngay_str, acc):
    import calendar

    c2_items = [
        {"ten": ten, "sl": v["sl"], "thanh_tien": v["thanh_tien"]}
        for ten, v in acc["c2"].items()
        if v["sl"] > 0
    ]
    nganh_hang_items = [
        {"ten": ten, "thanh_tien": tt}
        for ten, tt in sorted(acc["nganh_hang"].items(), key=lambda x: -x[1])
    ]
    ngay_dt = datetime.strptime(ngay_str, "%Y-%m-%d")
    so_ngay_ca_thang = calendar.monthrange(ngay_dt.year, ngay_dt.month)[1]
    sl888 = acc["ng888_sl"]
    return {
        "ngay": ngay_str,
        "ten_st": acc["ten_st"] or "—",
        **({"ma_st": acc["ma_st"]} if acc.get("ma_st") else {}),
        "nam": {"doanh_thu": acc["nam"]},
        "mien_tuoi_goi": acc["mien_tuoi_goi"],
        "c2": {
            "items": c2_items,
            "tong_sl": sum(i["sl"] for i in c2_items),
            "tong_tien": sum(i["thanh_tien"] for i in c2_items),
        },
        "nuoc_giat_888": {
            "ten": NUOC_GIAT_888_TEN,
            "sl": sl888,
            "thanh_tien": acc["ng888_tien"],
            "so_ngay_ca_thang": so_ngay_ca_thang,
            "du_kien_cuoi_thang": sl888 * so_ngay_ca_thang if sl888 > 0 else 0.0,
        },
        "nganh_hang": {
            "items": nganh_hang_items,
            "tong_tien": sum(i["thanh_tien"] for i in nganh_hang_items),
        },
        # (20/10/2026) Tổng tiền theo cột "Ngành hàng - Phân tích" (Trứng các
        # loại, Thịt nhập khẩu... nằm lẫn trong ngành hàng gốc khác nên phải
        # lấy theo cột này). Dùng cho thẻ MTKM mới.
        "phan_tich": dict(acc["phan_tich"]),
        # (01/11/2026) Sản lượng kg thịt heo C.P (tính cả da mỡ, quy đổi gói/túi theo gram)
        "heo_cp_kg": acc["heo_cp_kg"],
        # (01/11/2026) C2 quy ra LỐC (thùng TH24 = 4 lốc, chai lẻ = 1/6 lốc) và
        # TRỨNG quy ra VỈ (mỗi hộp/vỉ loại nào cũng = 1 vỉ, combo 2 hộp = 2 vỉ)
        "c2_loc": acc["c2_loc"],
        "trung_vi": acc["trung_vi"],
        # (27/11/2026) riêng trứng gà hộp 10 (số hộp khách trả tiền + doanh thu)
        "trung_ga10": {"hop": acc["trung_ga10_hop"], "tien": acc["trung_ga10_tien"]},
        "heo_cp_damo_kg": acc["heo_cp_damo_kg"],
        # (02/11/2026) Thi đua Celano 4 SKU (theo mã Model) — quy ra LỐC 4 hộp + doanh thu
        "celano_loc": acc["celano_loc"],
        "celano_tien": acc["celano_tien"],
        # (08/11/2026) Kem đánh răng P/S 2 mã thi đua tuần 2 — số tuýp/hộp bán ra
        "kdr_ps_tuyp": acc["kdr_ps_tuyp"],
        # (20/11/2026) Táo cherry hộp 500gr — số hộp bán
        "tao_cherry_hop": acc["tao_cherry_hop"],
        # (29/11/2026) táo Nam Phi giòn ngọt HỘP 500gr (thưởng bán 02–09/12) — không tính túi 1kg
        "tao_nam_phi_hop": acc["tao_nam_phi_hop"],
        # (30/11/2026) thi đua thịt T12: sản lượng KG cả ngành thịt (khay/túi quy theo gram trên tên)
        "thit_kg": round(acc["thit_kg"], 3),
        # (21/11/2026) Đại tiệc snack M5T5 + bánh M2T1 — số gói khách trả tiền
        "snack_m5t5_goi": acc["snack_m5t5_goi"],
        "banh_m2t1_goi": acc["banh_m2t1_goi"],
        # (21/11/2026) Bắp Mỹ — số trái (combo 3 tính 3)
        "bap_my_trai": acc["bap_my_trai"],
        # (23/11/2026) Bánh tươi mua 1 tặng 1 — số gói trả tiền
        "banh_tuoi_goi": acc["banh_tuoi_goi"],
        # (23/11/2026) Rau lá gói 500g/300g — số gói (Fresh)
        "rau_la_goi": acc["rau_la_goi"],
        # (03/12/2026) 6 mã rau củ x2 — số bán (trái / kg) theo mã sản phẩm
        "rau_x2": {ma: round(v, 3) for ma, v in acc["rau_x2"].items()},
        # (14/12/2026) quýt giống Úc bán kg (thùng 9kg) — số kg trả tiền
        "quyt_uc_kg": round(acc["quyt_uc_kg"], 3),
        # (04/12/2026) hoạt náo 05–06/12 — 17 mã, số lượng trả tiền (đã quy combo/thùng/lốc ra từng cái)
        **dict(zip(("hoat_nao", "hoat_nao_tien", "hoat_nao_tien_ma"),
                   hoat_nao.chot_ngay(acc["hoat_nao"], acc["hoat_nao_tien_ma"]))),
        # (27/11/2026) Tồn kho dài hạn — số bán theo từng model (đơn vị lẻ)
        "tkdh_ban": acc["tkdh_ban"],
        # (29/11/2026) tổng đơn vị bán của các mã TKDH còn phải xả (bỏ mã đã xả xong, VD Coke) — mục tiêu T12
        "tkdh_ban_tong": sum(v for m, v in acc["tkdh_ban"].items() if m not in ton_kho_dai_han.DA_XONG_KHONG_TINH),
    }


def read_category_rows_by_date(input_path):
    """Đọc file "doanh thu chi tiết" (POS 76) MỘT LẦN, tách số liệu theo TỪNG
    NGÀY có trong file. Trả về dict {"YYYY-MM-DD": payload_ngay}, mỗi
    payload_ngay có đúng cấu trúc như read_category_rows() trả về.

    (05/10/2026) Dùng cho thẻ MTKM mới có LŨY KẾ: file nhiều ngày (vd từ đầu
    tháng) được tách ra lưu đủ từng ngày, để bot tự cộng dồn — anh không cần
    nạp lại từ đầu tháng, chỉ cần nạp file ngày mới."""
    wb = openpyxl.load_workbook(input_path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows_iter = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(rows_iter)]
    col_idx = {}
    for key, label in CATEGORY_COL.items():
        col_idx[key] = header.index(label) if label in header else None
    missing = [k for k, v in col_idx.items() if v is None]
    if missing:
        wb.close()
        raise ValueError(
            f"Không tìm thấy các cột: {[CATEGORY_COL[m] for m in missing]}. "
            "Kiểm tra lại file có đúng định dạng chi tiết ngành hàng không."
        )
    # Cột không bắt buộc (file cũ có thể không có)
    i_phan_tich = header.index("Ngành hàng - Phân tích") if "Ngành hàng - Phân tích" in header else None
    i_model = header.index("Model") if "Model" in header else None
    i_ma_sp = header.index("Mã sản phẩm") if "Mã sản phẩm" in header else None
    i_ma_st = next((header.index(n) for n in _NHAN_COT_MA_ST if n in header), None)

    theo_ngay = {}
    # (07/12/2026) file POS 76 lúc 14h28 ngày 07/12 bị LẶP 2 LẦN toàn bộ dòng (366 dòng x2) -> MTKM ra gấp đôi
    #   (miến 40 thay vì 20...). POS 76 mỗi dòng = 1 sản phẩm/ngày/hình thức xuất nên 2 dòng giống hệt nhau
    #   là dòng lặp -> chỉ tính 1 lần.
    da_gap = set()
    for row in rows_iter:
        khoa_dong = tuple(row)
        if khoa_dong in da_gap:
            continue
        da_gap.add(khoa_dong)

        def cell(key):
            i = col_idx[key]
            return row[i] if i < len(row) else None

        ten_sp = cell("ten_sp")
        if ten_sp is None:
            continue
        # (14/11/2026) file nhiều siêu thị: chỉ lấy dòng của siêu thị mình
        if i_ma_st is not None and i_ma_st < len(row) and row[i_ma_st] not in (None, "") \
                and _chuan_ma_st(row[i_ma_st]) != MA_ST_CHINH:
            continue
        ngay_str = _parse_ngay_xuat(cell("ngay"))
        if not ngay_str:
            continue
        acc = theo_ngay.get(ngay_str)
        if acc is None:
            acc = theo_ngay[ngay_str] = _empty_day_acc()

        ten_sp_upper = str(ten_sp).strip().upper()
        if acc["ten_st"] is None and cell("ten_st"):
            acc["ten_st"] = str(cell("ten_st")).strip()
        if i_ma_st is not None:
            acc["ma_st"] = MA_ST_CHINH

        sl_thuc_xuat = float(cell("sl_thuc_xuat") or 0)
        thanh_tien = float(cell("thanh_tien") or 0)
        nhom_hang = str(cell("nhom_hang") or "").strip()
        ten_hang = str(cell("ten_hang") or "").strip().upper()
        hinh_thuc = str(cell("hinh_thuc_xuat") or "").strip().upper()
        la_tang = "TẶNG" in hinh_thuc

        # ---- NẤM ----
        # (29/11/2026) anh Quí: doanh thu NẤM không tính miến tươi (cùng nhóm "Nấm Các Loại")
        if nhom_hang == "Nấm Các Loại" and "MIẾN" not in unicodedata.normalize("NFC", ten_sp_upper):
            acc["nam"] += thanh_tien
        # ---- (06/12/2026) MIẾN TƯƠI: tính riêng với nấm, đếm GÓI trả tiền (Song Long 200gr + kiểu Hàn Quốc 200g) ----
        # (07/12/2026 15h20) anh Quí: gói nào có thành tiền là tính (mua 1 tặng 1 POS ghi cả 2 gói nửa giá -> tính 2),
        #   chỉ bỏ dòng xuất tặng
        if nhom_hang == "Nấm Các Loại" and "MIẾN" in unicodedata.normalize("NFC", ten_sp_upper) and not la_tang:
            acc["mien_tuoi_goi"] += sl_thuc_xuat

        # ---- TỔNG DOANH THU THEO NGÀNH HÀNG (tất cả ngành hàng) ----
        nganh_hang = str(cell("nganh_hang") or "").strip()
        if nganh_hang:
            acc["nganh_hang"][nganh_hang] = acc["nganh_hang"].get(nganh_hang, 0.0) + thanh_tien

        # ---- TỔNG THEO "NGÀNH HÀNG - PHÂN TÍCH" (Trứng, Thịt nhập khẩu...) ----
        if i_phan_tich is not None and i_phan_tich < len(row) and row[i_phan_tich]:
            pt = str(row[i_phan_tich]).strip()
            acc["phan_tich"][pt] = acc["phan_tich"].get(pt, 0.0) + thanh_tien

        # ---- C2 CÁC LOẠI (giữ lại cho các báo cáo khác, thẻ MTKM mới không hiện) ----
        if not la_tang and sl_thuc_xuat > 0 and (ten_hang == "C2" or "C2" in ten_sp_upper):
            for ten, keywords in C2_TARGETS:
                if all(kw in ten_sp_upper for kw in keywords):
                    acc["c2"][ten]["sl"] += sl_thuc_xuat
                    acc["c2"][ten]["thanh_tien"] += thanh_tien
                    break

        # ---- (01/11/2026) C2 quy ra LỐC cho bảng mục tiêu từng bạn ----
        if not la_tang and re.search(r"(?<![A-Z0-9])C2(?![0-9])", ten_sp_upper):
            don_vi_up = str(cell("don_vi") or "").strip().upper()
            if don_vi_up == "THÙNG":
                m_th = re.search(r"(?:TH|THÙNG)\s*(\d+)", ten_sp_upper)
                acc["c2_loc"] += sl_thuc_xuat * ((int(m_th.group(1)) if m_th else 24) / 6)
            elif don_vi_up == "CHAI":
                acc["c2_loc"] += sl_thuc_xuat / 6
            else:
                acc["c2_loc"] += sl_thuc_xuat
        # ---- (01/11/2026) TRỨNG quy ra VỈ ----
        if (not la_tang and i_phan_tich is not None and i_phan_tich < len(row)
                and str(row[i_phan_tich] or "").strip() == "Trứng Các Loại"):
            m_cb = re.search(r"COMBO\s*(\d+)", ten_sp_upper)
            sl_vi = sl_thuc_xuat * (int(m_cb.group(1)) if m_cb else 1)
            acc["trung_vi"] += sl_vi
            ma_tr = str(row[i_model] or "").strip() if (i_model is not None and i_model < len(row)) else ""
            if ma_tr == TRUNG_GA_H10_MODEL or TRUNG_GA_H10_RE.search(unicodedata.normalize("NFC", ten_sp_upper)):
                acc["trung_ga10_hop"] += sl_vi
                acc["trung_ga10_tien"] += thanh_tien

        # ---- (02/11/2026) CELANO 4 SKU thi đua (Model) -> lốc 4 hộp + doanh thu ----
        if (not la_tang and i_model is not None and i_model < len(row)
                and str(row[i_model] or "").strip() in _ma_celano_theo_ngay(ngay_str)):
            don_vi_up = str(cell("don_vi") or "").strip().upper()
            he_so = {"HỘP": 0.25, "THÙNG": 12}.get(don_vi_up, 1)
            acc["celano_loc"] += sl_thuc_xuat * he_so
            acc["celano_tien"] += thanh_tien

        # ---- (08/11/2026) KEM ĐÁNH RĂNG P/S 2 mã thi đua -> số tuýp/hộp ----
        if not la_tang and (
                (i_ma_sp is not None and i_ma_sp < len(row) and str(row[i_ma_sp] or "").strip() in KDR_PS_MA)
                or (i_model is not None and i_model < len(row) and str(row[i_model] or "").strip() in KDR_PS_MA)):
            acc["kdr_ps_tuyp"] += sl_thuc_xuat

        # ---- (20/11/2026) TÁO CHERRY HỘP 500GR -> số hộp ----
        if not la_tang and (
                (i_ma_sp is not None and i_ma_sp < len(row) and str(row[i_ma_sp] or "").strip() in TAO_CHERRY_HOP_MA)
                or (i_model is not None and i_model < len(row) and str(row[i_model] or "").strip() in TAO_CHERRY_HOP_MA)):
            acc["tao_cherry_hop"] += sl_thuc_xuat

        # ---- (21/11/2026) ĐẠI TIỆC SNACK (9 SP) -> số gói trả tiền ----
        ds_snack_ngay = SNACK_M5T5_THEO_NGAY.get(ngay_str or "")
        if ds_snack_ngay is not None:  # (29/11/2026) ngày có danh sách mã riêng
            if (not la_tang and i_model is not None and i_model < len(row)
                    and str(row[i_model] or "").strip() in ds_snack_ngay):
                acc["snack_m5t5_goi"] += sl_thuc_xuat
        elif not la_tang and ten_sp_upper.startswith("SNACK") and any(r_.search(ten_sp_upper) for r_ in SNACK_DAI_TIEC_RE):
            acc["snack_m5t5_goi"] += sl_thuc_xuat
        # ---- (21/11/2026) BÁNH M2T1 -> số gói trả tiền (chỉ trong thời gian CTKM của từng mã) ----
        if not la_tang and i_model is not None and i_model < len(row):
            den_m2t1 = BANH_M2T1_DEN.get(str(row[i_model] or "").strip())
            if den_m2t1 and ngay_str and BANH_M2T1_TU <= ngay_str <= den_m2t1:
                acc["banh_m2t1_goi"] += sl_thuc_xuat
        # ---- (21/11/2026) BẮP MỸ (TRÁI) -> số trái ----
        if not la_tang and i_model is not None and i_model < len(row) and str(row[i_model] or "").strip() == BAP_MY_MODEL:
            m_cb = re.search(r"COMBO\s*(\d+)", (str(cell("don_vi") or "") + " " + ten_sp_upper).upper())
            acc["bap_my_trai"] += sl_thuc_xuat * (int(m_cb.group(1)) if m_cb else 1)
        # ---- (23/11/2026) BÁNH TƯƠI 1+1 -> số gói trả tiền ----
        if not la_tang and i_model is not None and i_model < len(row) and str(row[i_model] or "").strip() in BANH_TUOI_11_MODELS:
            acc["banh_tuoi_goi"] += sl_thuc_xuat
        # ---- (30/11/2026) THỊT (cả ngành "Thịt gia cầm gia súc các loại") -> KG ----
        if not la_tang and nganh_hang == "Thịt gia cầm gia súc các loại":
            acc["thit_kg"] += sl_thuc_xuat * he_so_kg_thit(str(cell("don_vi") or ""), ten_sp_upper)
        # ---- (29/11/2026) TÁO NAM PHI HỘP 500GR -> số hộp trả tiền ----
        if not la_tang and TAO_NAM_PHI_500_RE.search(unicodedata.normalize("NFC", ten_sp_upper)):
            acc["tao_nam_phi_hop"] += sl_thuc_xuat
        # ---- (14/12/2026) QUÝT GIỐNG ÚC BÁN KG -> số kg (không tính túi 800g) ----
        if (not la_tang and unicodedata.normalize("NFC", str(cell("don_vi") or "")).strip().upper() == "KG"
                and "TÚI" not in unicodedata.normalize("NFC", ten_sp_upper)
                and QUYT_UC_KG_RE.search(unicodedata.normalize("NFC", ten_sp_upper))):
            acc["quyt_uc_kg"] += sl_thuc_xuat
        # ---- (04/12/2026) HOẠT NÁO 05–06/12: 17 mã, đếm theo tên, chỉ hàng trả tiền ----
        if not la_tang:
            k_hn, sl_hn = hoat_nao.dem(ten_sp_upper, cell("don_vi"), sl_thuc_xuat)
            if k_hn:
                acc["hoat_nao"][k_hn] = acc["hoat_nao"].get(k_hn, 0.0) + sl_hn
                acc["hoat_nao_tien_ma"][k_hn] = acc["hoat_nao_tien_ma"].get(k_hn, 0.0) + thanh_tien
        # ---- (03/12/2026) 6 MÃ RAU CỦ x2 -> số bán theo mã sản phẩm ----
        if not la_tang and i_ma_sp is not None and i_ma_sp < len(row):
            ma_x2 = str(row[i_ma_sp] or "").strip()
            if ma_x2 in acc["rau_x2"]:
                acc["rau_x2"][ma_x2] += sl_thuc_xuat
        # ---- (23/11/2026) RAU LÁ GÓI 500G/300G -> số gói ----
        if not la_tang and i_model is not None and i_model < len(row) and str(row[i_model] or "").strip() in RAU_LA_GOI_MODELS:
            acc["rau_la_goi"] += sl_thuc_xuat
        # ---- (27/11/2026) TỒN KHO DÀI HẠN (20 mã) -> số bán từng model, THÙNG quy ra đơn vị lẻ ----
        if not la_tang and i_model is not None and i_model < len(row):
            m_tk = str(row[i_model] or "").strip()
            if m_tk in ton_kho_dai_han.QUY_CACH:
                acc["tkdh_ban"][m_tk] = (acc["tkdh_ban"].get(m_tk, 0.0)
                                         + sl_thuc_xuat * ton_kho_dai_han.he_so_don_vi(m_tk, cell("don_vi"), ten_sp_upper))

        # ---- NƯỚC GIẶT 888 (đếm theo TÚI; thùng "TH4" quy đổi = 4 túi) ----
        if not la_tang and sl_thuc_xuat > 0 and all(kw in ten_sp_upper for kw in NUOC_GIAT_888_KEYWORDS):
            m_th = re.search(r"TH\s*(\d+)", ten_sp_upper)
            don_vi_up = str(cell("don_vi") or "").strip().upper()
            he_so = int(m_th.group(1)) if m_th else (4 if don_vi_up == "THÙNG" else 1)
            acc["ng888_sl"] += sl_thuc_xuat * he_so
            acc["ng888_tien"] += thanh_tien

        # ---- THỊT HEO C.P (kg) — mọi mã heo có chữ "C.P" trong tên ----
        if nhom_hang == "Thịt Heo Các Loại" and "C.P" in ten_sp_upper:
            don_vi_up = str(cell("don_vi") or "").strip().upper()
            if don_vi_up == "KG":
                kg_dong = sl_thuc_xuat
            else:
                m_g = re.search(r"(\d+)\s*G", ten_sp_upper)
                kg_dong = sl_thuc_xuat * (int(m_g.group(1)) / 1000 if m_g else 1)
            acc["heo_cp_kg"] += kg_dong
            if "DA" in ten_sp_upper and "MỠ" in ten_sp_upper:
                acc["heo_cp_damo_kg"] += kg_dong
    wb.close()

    return {ngay: _finish_day_payload(ngay, acc) for ngay, acc in theo_ngay.items()}


def read_category_rows(input_path, filter_date=None):
    """Đọc file chi tiết ngành hàng, trả về payload của 1 ngày (cấu trúc như
    _finish_day_payload). filter_date="YYYY-MM-DD" để lấy đúng ngày đó trong
    file nhiều ngày; để None thì lấy ngày MỚI NHẤT có trong file."""
    theo_ngay = read_category_rows_by_date(input_path)
    if not theo_ngay:
        raise ValueError("Không tìm thấy dữ liệu ngày trong file.")
    if filter_date is not None:
        if filter_date not in theo_ngay:
            raise ValueError(f"Không có dữ liệu ngày {filter_date} trong file.")
        return theo_ngay[filter_date]
    return theo_ngay[max(theo_ngay)]

# ---------------------------------------------------------------------------
# LOẠI 3: FILE TỒN KHO (BC tồn theo model)
# ---------------------------------------------------------------------------

def count_distinct_dates(input_path):
    """Đếm nhanh số ngày khác nhau trong cột 'Ngày xuất' của file category,
    dùng để phân biệt file 1 ngày (MTKM) và file nhiều ngày (báo cáo thưởng)."""
    wb = openpyxl.load_workbook(input_path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows_iter = ws.iter_rows(values_only=True)
    header = list(next(rows_iter))
    idx = header.index("Ngày xuất")
    dates = set()
    for row in rows_iter:
        v = row[idx]
        if v:
            d = v.date() if isinstance(v, datetime) else str(v)[:10]
            dates.add(d)
    wb.close()
    return len(dates)

# ---------------------------------------------------------------------------
# LOẠI 4: FILE HỦY TỒN + MẤT MÁT KIỂM KÊ (FRESH) - mới thêm
# File riêng biệt, có cột "Ngày" cụ thể từng dòng (khác file MTKM/THƯỞNG dùng
# cột "Ngày xuất"). Dùng cho: Doanh thu thủy hải sản, Công việc 1 (chi tiết
# từng sản phẩm), Công việc 2 (tổng theo nhóm), Phân tích số liệu.
# ---------------------------------------------------------------------------

FRESH_COL = {
    "ngay": "Ngày",
    "ten_sp": "Tên sản phẩm",
    "nh_phan_tich": "Ngành hàng - Phân tích",
    "sl_nhap": "SL thực nhập",
    "sl_xuat": "SL thực xuất",
    "sl_huy": "SL hủy tồn",
    "sl_mmkk": "SL mất mát kiểm kê",
    "dvt": "ĐVT quy đổi",
    "thanh_tien": "Thành tiền phải thu khách hàng (chưa VAT)",
}

# Nhóm lớn dùng cho Công việc 2 (tổng theo nhóm) + báo cáo Doanh thu thủy hải sản
FRESH_NHOM_LON = {
    "Rau Địa Phương": "Rau củ", "Rau Đà Lạt": "Rau củ",
    "Trái Cây Nhập Khẩu": "Trái cây", "Trái Cây Tập Trung": "Trái cây",
    "Thịt Địa Phương": "Thịt", "Thịt Nhập Khẩu": "Thịt",
    "Thủy Hải Sản Tập Trung": "Thủy hải sản", "Thủy Hải Sản Nhập Khẩu": "Thủy hải sản",
    "Trứng Các Loại": "Trứng",
}

def _detect_don_vi(ten_sp):
    """Suy ra đơn vị hiển thị gốc của sản phẩm từ tên (kg/hộp/gói/túi/vỉ/bó/trái).
    Ưu tiên "(KG)" trước tiên để tránh nhận nhầm (vd "BẮP CẢI TRÁI TIM (KG)")."""
    n = (ten_sp or "").upper()
    if "(KG)" in n:
        return "kg"
    if "HỘP" in n:
        return "hộp"
    if "GÓI" in n:
        return "gói"
    if "TÚI" in n:
        return "túi"
    if "VỈ" in n:
        return "vỉ"
    if "(TRÁI)" in n:
        return "trái"
    if "CÂY BÓ" in n:
        return "bó"
    return "kg"

def read_fresh_rows(input_path):
    """Đọc file hủy tồn + MMKK (FRESH), trả về list các dict, mỗi dict là 1
    dòng: {ngay, ten_sp, nganh_hang, don_vi, dvt, sl_nhap, sl_xuat, sl_huy,
    sl_mmkk, thanh_tien}. ngay ở dạng "YYYY-MM-DD"."""
    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.worksheets[0]
    header_row = list(ws[1])

    col_idx = {k: _find_col_index(header_row, v) for k, v in FRESH_COL.items()}
    missing = [k for k, v in col_idx.items() if v is None]
    if missing:
        raise ValueError(f"Không tìm thấy các cột: {[FRESH_COL[m] for m in missing]}.")

    def cell(r, key):
        return ws.cell(row=r, column=col_idx[key]).value

    rows = []
    for r in range(2, ws.max_row + 1):
        ten_sp = cell(r, "ten_sp")
        if ten_sp is None:
            continue
        ten_sp = str(ten_sp).strip()

        ngay_val = cell(r, "ngay")
        if isinstance(ngay_val, datetime):
            ngay = ngay_val.strftime("%Y-%m-%d")
        elif ngay_val:
            try:
                ngay = datetime.strptime(str(ngay_val)[:10], "%Y-%m-%d").strftime("%Y-%m-%d")
            except Exception:
                try:
                    ngay = datetime.strptime(str(ngay_val).strip(), "%d/%m/%Y").strftime("%Y-%m-%d")
                except Exception:
                    continue
        else:
            continue

        nganh_hang = str(cell(r, "nh_phan_tich") or "").strip()
        rows.append({
            "ngay": ngay,
            "ten_sp": ten_sp,
            "nganh_hang": nganh_hang,
            "don_vi": _detect_don_vi(ten_sp),
            "dvt": float(cell(r, "dvt") or 0),
            "sl_nhap": float(cell(r, "sl_nhap") or 0),
            "sl_xuat": float(cell(r, "sl_xuat") or 0),
            "sl_huy": float(cell(r, "sl_huy") or 0),
            "sl_mmkk": float(cell(r, "sl_mmkk") or 0),
            "thanh_tien": float(cell(r, "thanh_tien") or 0),
        })
    wb.close()
    if not rows:
        raise ValueError("Không tìm thấy dữ liệu trong file.")
    return rows

def read_stock_rows(input_path):
    """Đọc file "BC tồn theo model", trả về dict:
    {
        "ten_st": "BHX_STR_CLD - Thửa 1289 An Nghiệp",
        "ton_kho_map": {"8888077102092": 12.0, ...},  # mã sản phẩm (đã strip) -> tồn kho
        "rows": [{"model": "...", "ton_kho": 12.0}, ...],  # dùng để so khớp theo từ khóa (vd Trà C2)
    }
    """
    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.worksheets[0]
    header_row = list(ws[1])
    col_idx = {key: _find_col_index(header_row, label) for key, label in STOCK_COL.items()}
    missing = [k for k, v in col_idx.items() if v is None]
    if missing:
        raise ValueError(
            f"Không tìm thấy các cột: {[STOCK_COL[m] for m in missing]}. "
            "Kiểm tra lại file có đúng định dạng tồn kho (BC tồn theo model) không."
        )

    def cell(r, key):
        return ws.cell(row=r, column=col_idx[key]).value

    ten_st = None
    ton_kho_map = {}
    rows = []

    for r in range(2, ws.max_row + 1):
        ma_sp_val = cell(r, "ma_sp")
        if ma_sp_val is None:
            continue
        ma_sp = str(ma_sp_val).strip()
        if not ma_sp:
            continue

        if ten_st is None:
            v = cell(r, "ten_st")
            if v:
                ten_st = str(v).strip()

        ton_kho = float(cell(r, "ton_kho") or 0)
        ton_kho_map[ma_sp] = ton_kho_map.get(ma_sp, 0.0) + ton_kho

        model_val = cell(r, "model")
        model_str = str(model_val).strip() if model_val is not None else ""
        rows.append({"model": model_str, "ton_kho": ton_kho,
                     "don_vi": str(cell(r, "don_vi") or "").strip()})  # (27/11/2026) TKDH cần đơn vị để quy thùng

    if not ton_kho_map:
        raise ValueError("Không tìm thấy dòng dữ liệu tồn kho nào trong file.")

    return {"ten_st": ten_st or "—", "ton_kho_map": ton_kho_map, "rows": rows}

def attach_stock_percentage(category_payload, stock_data):
    """[02/10/2026] Thẻ MTKM bản mới KHÔNG còn hiển thị cột "% bán/nhập" cho
    C2 CÁC LOẠI / NƯỚC GIẶT 888 nữa (chốt với anh Quí — chỉ còn hiển thị SL
    bán). Giữ nguyên hàm này (không xoá hẳn, để không phải sửa chỗ gọi nó ở
    app.py) nhưng giờ chỉ trả về bản sao y nguyên payload, không gắn thêm gì
    cả. Nếu sau này cần lại % bán/nhập thì viết lại logic so khớp tồn kho ở
    đây (stock_data["ton_kho_map"] / stock_data["rows"] vẫn còn nguyên)."""
    import copy
    return copy.deepcopy(category_payload)

# ---------------------------------------------------------------------------
# BÁO CÁO THƯỞNG (lệnh "TD" / "THƯỞNG") — FRESH (thịt heo/gà nhập khẩu)
# + FMCG (Sữa-Kem-Đông-Mát, Bia-Nước, Trà C2)
#
# Dùng chung file "doanh thu chi tiết" như MTKM, nhưng có thể trải NHIỀU NGÀY
# trong 1 file (ví dụ từ đầu tháng đến hiện tại). Base của từng chương trình
# lấy theo mặc định đã tính sẵn từ dữ liệu thực tế các tháng trước — không
# cần người dùng tự nhập.
#
# LƯU Ý: danh sách THUONG_C2_TARGETS bên dưới là RIÊNG, KHÁC với C2_TARGETS
# dùng cho MTKM ở trên (lệnh TD/THƯỞNG vẫn tính thưởng theo đủ các sản phẩm
# C2 cũ, không bị ảnh hưởng bởi việc MTKM thu hẹp còn 2 sản phẩm).
# ---------------------------------------------------------------------------

import calendar
from datetime import date as _date

# ----- Base mặc định (đã tính sẵn từ dữ liệu tháng 5, 6, 7/2026 thực tế) -----
THUONG_BASE = {
    "fresh_kg": 930.6,  # TB tháng 5-6/2026 (thịt heo/gà nhập khẩu)
    "skdm_revenue": 426_257_994.0,  # Doanh thu Sữa-Kem-Đông-Mát tháng 7/2026
    "bianuoc_revenue": 175_070_233.0,  # Doanh thu Bia-Nước tháng 6/2026
}

SKDM_NGANH_HANG = {
    "Sữa - Thức uống bổ dưỡng các loại",
    "Thực phẩm đông lạnh - Hàng mát các loại",
    "Sản Phẩm Từ Sữa - Bảo Quản Mát",
    "Kem các loại",
}
BIANUOC_NGANH_HANG = {"Bia Các Loại", "Thức uống giải khát các loại"}

# (tên hiển thị, các từ khóa BẮT BUỘC cùng xuất hiện trong tên sản phẩm, đơn giá thưởng/chai)
THUONG_C2_TARGETS = [
    ("Freeze Chanh Tuyết", ["FREEZE", "TUYẾT"], 500),
    ("Freeze Dâu Anh Đào", ["FREEZE", "DÂU ANH ĐÀO"], 500),
    ("Tắc", ["TẮC"], 500),
    ("Freeze Vải", ["FREEZE", "VẢI"], 500),
    ("Sâm Cúc", ["SÂM"], 500),
]
THUONG_OLONG_KEYWORDS = ["OOLONG", "CHAI 1L"]
THUONG_OLONG_RATE = 1000

def _muc_thuong_fresh(pct):
    if pct >= 12:
        return 1000, "Mức cao nhất (≥12%)"
    if pct >= 8:
        return 800, "Mức 2 (≥8%)"
    if pct >= 5:
        return 300, "Mức 1 (≥5%)"
    return 0, "Chưa đạt mốc thưởng (<5%)"

def _muc_thuong_skdm(pct):
    if pct >= 10:
        return 0.005, "Mức 2 (≥10%)"
    if pct >= 5:
        return 0.0025, "Mức 1 (≥5%)"
    return 0.0, "Chưa đạt mốc thưởng (<5%)"

def _muc_thuong_bianuoc(pct):
    if pct >= 25:
        return 750_000, "Mức 3 (≥25%, cao nhất)"
    if pct >= 15:
        return 400_000, "Mức 2 (≥15%)"
    if pct >= 5:
        return 250_000, "Mức 1 (≥5%)"
    return 0, "Chưa đạt mốc thưởng (<5%)"

def read_thuong_period_rows(input_path):
    """Đọc file "doanh thu chi tiết" (có thể trải nhiều ngày, vd 01/08 -> hiện tại).
    Trả về dict payload đầy đủ số liệu FRESH + FMCG, đã áp base mặc định và
    quy đổi theo nhịp độ (số ngày đã qua -> ước cả tháng)."""
    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.worksheets[0]
    header_row = list(ws[1])

    col_map = {
        "ngay": "Ngày xuất", "ten_st": "Tên siêu thị", "ten_sp": "Tên sản phẩm",
        "nganh_hang": "Ngành hàng", "nhom_hang": "Nhóm hàng", "ten_hang": "Tên Hãng",
        "don_vi": "Đơn vị", "sl_thuc_xuat": "SL thực xuất",
        "thanh_tien": "Thành tiền phải thu khách hàng (chưa VAT)",
        "nh_phan_tich": "Ngành hàng - Phân tích",
    }
    col_idx = {k: _find_col_index(header_row, v) for k, v in col_map.items()}
    missing = [k for k, v in col_idx.items() if v is None]
    if missing:
        raise ValueError(f"Không tìm thấy các cột: {[col_map[m] for m in missing]}.")

    def cell(r, key):
        return ws.cell(row=r, column=col_idx[key]).value

    ten_st = None
    ngay_min = None
    ngay_max = None

    fresh_kg = 0.0
    fresh_tien = 0.0
    skdm_tien = 0.0
    bianuoc_tien = 0.0
    c2_chai = {label: 0.0 for label, _, _ in THUONG_C2_TARGETS}
    olong_chai = 0.0

    da_gap = set()  # (07/12/2026) bỏ dòng lặp y hệt (file POS 76 xuất bị lặp 2 lần)
    for r in range(2, ws.max_row + 1):
        ten_sp = cell(r, "ten_sp")
        if ten_sp is None:
            continue
        khoa_dong = tuple(c.value for c in ws[r])
        if khoa_dong in da_gap:
            continue
        da_gap.add(khoa_dong)
        ten_sp_upper = str(ten_sp).strip().upper()

        ngay_val = cell(r, "ngay")
        if isinstance(ngay_val, datetime):
            d = ngay_val.date()
        elif ngay_val:
            try:
                d = datetime.strptime(str(ngay_val)[:10], "%Y-%m-%d").date()
            except Exception:
                d = None
        else:
            d = None
        if d:
            ngay_min = d if ngay_min is None or d < ngay_min else ngay_min
            ngay_max = d if ngay_max is None or d > ngay_max else ngay_max

        if ten_st is None:
            v = cell(r, "ten_st")
            if v:
                ten_st = str(v).strip()

        thanh_tien = float(cell(r, "thanh_tien") or 0)
        sl = float(cell(r, "sl_thuc_xuat") or 0)
        nhom_hang = str(cell(r, "nhom_hang") or "").strip()
        nganh_hang = str(cell(r, "nganh_hang") or "").strip()
        nh_pt = str(cell(r, "nh_phan_tich") or "").strip()
        don_vi = str(cell(r, "don_vi") or "").strip().upper()
        ten_hang = str(cell(r, "ten_hang") or "").strip().upper()

        # ---- FRESH: thịt heo/gà nhập khẩu ----
        if nhom_hang in ("Thịt Heo Các Loại", "Thịt Gia Cầm Các Loại") and nh_pt == "Thịt Nhập Khẩu":
            fresh_tien += thanh_tien
            if don_vi == "KG":
                fresh_kg += sl

        # ---- SKDM ----
        if nganh_hang in SKDM_NGANH_HANG:
            skdm_tien += thanh_tien

        # ---- BIA-NUOC ----
        if nganh_hang in BIANUOC_NGANH_HANG:
            bianuoc_tien += thanh_tien

        # ---- TRÀ C2 (thưởng theo sản phẩm) ----
        if (ten_hang == "C2" or "C2" in ten_sp_upper) and sl > 0:
            mult = _unit_multiplier(don_vi)
            chai = sl * mult
            for label, keywords, _rate in THUONG_C2_TARGETS:
                if all(kw in ten_sp_upper for kw in keywords):
                    c2_chai[label] += chai
                    break

        # ---- OOLONG 1L (không thuộc nhãn C2, kiểm tra riêng) ----
        if sl > 0 and all(kw in ten_sp_upper for kw in THUONG_OLONG_KEYWORDS):
            mult = _unit_multiplier(don_vi)
            olong_chai += sl * mult

    if ngay_min is None:
        raise ValueError("Không tìm thấy dữ liệu ngày trong file.")

    so_ngay_da_qua = (ngay_max - ngay_min).days + 1
    so_ngay_ca_thang = calendar.monthrange(ngay_max.year, ngay_max.month)[1]
    he_so_quy_doi = so_ngay_ca_thang / so_ngay_da_qua if so_ngay_da_qua else 1.0

    # ----- FRESH -----
    fresh_proj_kg = fresh_kg * he_so_quy_doi
    fresh_pct = (fresh_proj_kg / THUONG_BASE["fresh_kg"] - 1) * 100 if THUONG_BASE["fresh_kg"] else 0
    fresh_rate, fresh_muc = _muc_thuong_fresh(fresh_pct)
    fresh_thuong = fresh_proj_kg * fresh_rate

    # ----- SKDM -----
    skdm_proj = skdm_tien * he_so_quy_doi
    skdm_pct = (skdm_proj / THUONG_BASE["skdm_revenue"] - 1) * 100 if THUONG_BASE["skdm_revenue"] else 0
    skdm_rate, skdm_muc = _muc_thuong_skdm(skdm_pct)
    skdm_thuong = skdm_proj * skdm_rate

    # ----- BIA-NUOC -----
    bianuoc_proj = bianuoc_tien * he_so_quy_doi
    bianuoc_pct = (bianuoc_proj / THUONG_BASE["bianuoc_revenue"] - 1) * 100 if THUONG_BASE["bianuoc_revenue"] else 0
    bianuoc_rate, bianuoc_muc = _muc_thuong_bianuoc(bianuoc_pct)
    bianuoc_thuong = bianuoc_rate  # cố định theo mức, không nhân doanh thu

    # ----- C2 -----
    c2_items = []
    tong_c2_thuong_mtd = 0.0
    tong_c2_thuong_proj = 0.0
    for label, _keywords, rate in THUONG_C2_TARGETS:
        chai_mtd = c2_chai[label]
        chai_proj = chai_mtd * he_so_quy_doi
        thuong_mtd = chai_mtd * rate
        thuong_proj = chai_proj * rate
        tong_c2_thuong_mtd += thuong_mtd
        tong_c2_thuong_proj += thuong_proj
        c2_items.append({
            "ten": label, "chai_mtd": chai_mtd, "chai_proj": chai_proj,
            "rate": rate, "thuong_mtd": thuong_mtd, "thuong_proj": thuong_proj,
        })
    olong_proj = olong_chai * he_so_quy_doi
    olong_thuong_mtd = olong_chai * THUONG_OLONG_RATE
    olong_thuong_proj = olong_proj * THUONG_OLONG_RATE
    tong_c2_thuong_mtd += olong_thuong_mtd
    tong_c2_thuong_proj += olong_thuong_proj
    c2_items.append({
        "ten": "Olong 1L các loại", "chai_mtd": olong_chai, "chai_proj": olong_proj,
        "rate": THUONG_OLONG_RATE, "thuong_mtd": olong_thuong_mtd, "thuong_proj": olong_thuong_proj,
    })

    tong_thuong_du_kien = fresh_thuong + skdm_thuong + bianuoc_thuong + tong_c2_thuong_proj

    return {
        "ten_st": ten_st or "—",
        "ngay_bat_dau": ngay_min.strftime("%Y-%m-%d"),
        "ngay_ket_thuc": ngay_max.strftime("%Y-%m-%d"),
        "so_ngay_da_qua": so_ngay_da_qua,
        "so_ngay_ca_thang": so_ngay_ca_thang,
        "fresh": {
            "base_kg": THUONG_BASE["fresh_kg"], "thuc_te_kg": fresh_kg, "thuc_te_tien": fresh_tien,
            "du_kien_kg": fresh_proj_kg, "pct": fresh_pct, "rate": fresh_rate, "muc": fresh_muc,
            "thuong_du_kien": fresh_thuong,
        },
        "skdm": {
            "base_tien": THUONG_BASE["skdm_revenue"], "thuc_te_tien": skdm_tien,
            "du_kien_tien": skdm_proj, "pct": skdm_pct, "rate": skdm_rate, "muc": skdm_muc,
            "thuong_du_kien": skdm_thuong,
        },
        "bianuoc": {
            "base_tien": THUONG_BASE["bianuoc_revenue"], "thuc_te_tien": bianuoc_tien,
            "du_kien_tien": bianuoc_proj, "pct": bianuoc_pct, "rate": bianuoc_rate, "muc": bianuoc_muc,
            "thuong_du_kien": bianuoc_thuong,
        },
        "c2": {
            "items": c2_items,
            "tong_thuong_mtd": tong_c2_thuong_mtd,
            "tong_thuong_du_kien": tong_c2_thuong_proj,
        },
        "tong_thuong_du_kien": tong_thuong_du_kien,
    }

# ---------------------------------------------------------------------------
# LỊCH HỖ TRỢ SIÊU THỊ KHÁC (Ngày | Tên | Ca làm) - mới thêm
# ---------------------------------------------------------------------------

SCHEDULE_COL_NAMES = {"ngay": "Ngày", "ten": "Tên", "ca": "Ca làm"}

def is_schedule_file(input_path):
    """Kiểm tra nhanh xem file có phải file 'lịch hỗ trợ' (Ngày/Tên/Ca làm) không."""
    wb = openpyxl.load_workbook(input_path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    headers = set(_header_row(ws))
    wb.close()
    return {"Ngày", "Tên", "Ca làm"}.issubset(headers)

def read_schedule_rows(input_path, default_year=None):
    """Đọc file lịch hỗ trợ (cột Ngày | Tên | Ca làm). Trả về list dict
    {"ngay": "YYYY-MM-DD", "ten": "...", "ca": "..."} — bỏ qua dòng trống."""
    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.worksheets[0]
    header_row = list(ws[1])
    col_idx = {k: _find_col_index(header_row, v) for k, v in SCHEDULE_COL_NAMES.items()}
    missing = [k for k, v in col_idx.items() if v is None]
    if missing:
        raise ValueError(f"Không tìm thấy các cột: {[SCHEDULE_COL_NAMES[m] for m in missing]}.")

    if default_year is None:
        default_year = datetime.now().year

    rows = []
    for r in range(2, ws.max_row + 1):
        ten = ws.cell(row=r, column=col_idx["ten"]).value
        ngay_val = ws.cell(row=r, column=col_idx["ngay"]).value
        if not ten or not ngay_val:
            continue
        if isinstance(ngay_val, datetime):
            ngay_str = ngay_val.strftime("%Y-%m-%d")
        else:
            s = str(ngay_val).strip()
            parts = s.replace("-", "/").split("/")
            if len(parts) == 2:
                day, month = int(parts[0]), int(parts[1])
                ngay_str = f"{default_year:04d}-{month:02d}-{day:02d}"
            elif len(parts) == 3:
                day, month, year = int(parts[0]), int(parts[1]), int(parts[2])
                if year < 100:
                    year += 2000
                ngay_str = f"{year:04d}-{month:02d}-{day:02d}"
            else:
                continue
        ca_val = ws.cell(row=r, column=col_idx["ca"]).value
        rows.append({"ngay": ngay_str, "ten": str(ten).strip(), "ca": str(ca_val).strip() if ca_val else ""})

    if not rows:
        raise ValueError("Không tìm thấy dòng dữ liệu nào trong file lịch hỗ trợ.")
    return rows

# ---------------------------------------------------------------------------
# LỊCH PHÂN CA (nhiều ngày x 6 ca/ngày) + TỰ ĐỘNG PHÂN LINE
# ---------------------------------------------------------------------------

# Mã nhân viên -> tên ngắn dùng trong quy tắc phân line
MA_NV_TO_TEN_NGAN = {
    "112006": "Mi",
    "158278": "Quyên",
    "198434": "Sang",
    "214480": "Thi",
    "237593": "Ánh",
    "249215": "Linh",
    # 237175 = Son (bảo vệ), 227216 = Quí (quản lý) -> KHÔNG đưa vào phân line
}
MA_NV_LOAI_TRU = {"237175", "227216"}

def is_ca_schedule_file(input_path):
    """Kiểm tra nhanh: file có phải bảng lịch phân ca (nhiều ngày x Ca 1-6) không."""
    wb = openpyxl.load_workbook(input_path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    row1 = [str(c.value) for c in next(ws.iter_rows(min_row=1, max_row=1)) if c.value]
    wb.close()
    return any("(" in v and ")" in v and "/" in v for v in row1)

def read_ca_schedule(input_path, nam_mac_dinh=None):
    """Đọc file lịch phân ca (giống bảng Quản Lý Phân Ca), trả về:
    {"2026-08-21": {"sang": ["Quyên","Sang","Thi","Linh"], "chieu": [...]}, ...}
    Chỉ lấy nhân viên có trong MA_NV_TO_TEN_NGAN (loại Quí, Son)."""
    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.worksheets[0]
    if nam_mac_dinh is None:
        nam_mac_dinh = datetime.now().year

    # Tìm các block ngày trên dòng 1: "T6 (21/08)" -> cột bắt đầu, ngày
    blocks = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v and "(" in str(v) and ")" in str(v):
            inside = str(v).split("(")[1].split(")")[0].strip()
            parts = inside.replace("-", "/").split("/")
            if len(parts) == 2:
                day, month = int(parts[0]), int(parts[1])
                ngay_str = f"{nam_mac_dinh:04d}-{month:02d}-{day:02d}"
                blocks.append((ngay_str, c))

    # Tìm dòng nhân viên: cột 2 = mã nhân viên
    ma_nv_rows = []
    for r in range(1, ws.max_row + 1):
        ma = ws.cell(row=r, column=2).value
        if ma and str(ma).strip() in MA_NV_TO_TEN_NGAN:
            ma_nv_rows.append((r, str(ma).strip()))

    result = {}
    for ngay_str, start_col in blocks:
        sang, chieu = [], []
        for r, ma in ma_nv_rows:
            ten_ngan = MA_NV_TO_TEN_NGAN[ma]
            ca_vals = [ws.cell(row=r, column=start_col + i).value for i in range(6)]
            if any(v is not None for v in ca_vals[0:3]):
                sang.append(ten_ngan)
            if any(v is not None for v in ca_vals[3:6]):
                chieu.append(ten_ngan)
        result[ngay_str] = {"sang": sang, "chieu": chieu}

    return result

# ---- Quy tắc phân line tự động (chốt cùng anh Quí) ----
def phan_line_assign(names_in_ca, rotation_picker):
    """Áp quy tắc phân line cho 1 ca (list tên ngắn có mặt ca đó).
    rotation_picker(candidates_sorted_list) -> trả về 1 tên được chọn (để xoay vòng công bằng,
    do storage.py quản lý trạng thái xoay vòng).
    Trả về dict {"THU_NGAN": [...], "FRESH": [...], "FMCG": [...]}.
    """
    remaining = set(names_in_ca)
    result = {"THU_NGAN": [], "FRESH": [], "FMCG": []}

    # FMCG: Linh > Sang > Thi
    for uu_tien in ("Linh", "Sang", "Thi"):
        if uu_tien in remaining:
            result["FMCG"].append(uu_tien)
            remaining.discard(uu_tien)
            break

    # Mi luôn cố định THU NGÂN
    if "Mi" in remaining:
        result["THU_NGAN"].append("Mi")
        remaining.discard("Mi")

    # Sang chỉ đứng THU NGÂN hoặc FMCG -> nếu còn lại (chưa bị chọn FMCG) thì vào THU NGÂN
    if "Sang" in remaining:
        result["THU_NGAN"].append("Sang")
        remaining.discard("Sang")

    so_nguoi = len(names_in_ca)
    target_thu_ngan = 3 if so_nguoi >= 5 else 2

    # Quyên ưu tiên đứng THU NGÂN hơn FRESH
    if "Quyên" in remaining and len(result["THU_NGAN"]) < target_thu_ngan:
        result["THU_NGAN"].append("Quyên")
        remaining.discard("Quyên")

    # Các slot THU NGÂN còn thiếu -> xoay vòng trong số còn lại
    while len(result["THU_NGAN"]) < target_thu_ngan and remaining:
        candidates = sorted(remaining)
        pick = rotation_picker(candidates)
        result["THU_NGAN"].append(pick)
        remaining.discard(pick)

    # Còn lại -> FRESH
    for p in sorted(remaining):
        result["FRESH"].append(p)

    return result

TEN_NGAN_TO_MA_NV = {v: k for k, v in MA_NV_TO_TEN_NGAN.items()}

NOI_DUNG_CA_MAC_DINH = {
    "THU_NGAN": {
        "sang": ["NẤM 150k", "C2 8 lốc", "Bánh trung thu 6 cái"],
        "chieu": ["NẤM 300k", "C2 12 lốc", "Bánh trung thu 6 cái"],
    },
    "FRESH": {
        "sang": ["=> BC LỰA TRÁI CÂY TRƯỚC 8h"],
        "chieu": ["HẾT THỊT - CÁ GIẢM GIÁ", "HẾT RAU LÁ"],
    },
    "FMCG": {
        "sang": ["Xử lí hàng FMCG ( nếu có )", "Bắn kệ , châm hàng", "Quét lau FMCG + Kho"],
        "chieu": ["Xử lí hàng FMCG ( nếu có )", "Dọn dẹp kho bãi gọn ràng có lối đi", "BC FMCG"],
    },
}
