"""
muc_tieu_ngay.py - MỤC TIÊU NGÀY TỪNG BẠN + CHỐT SỐ CUỐI NGÀY (bản 01/11/2026).

Quy trình anh Quí chốt 01/11/2026:
  1. Sáng anh đăng bài phân line (THU NGÂN / FRESH / FMCG theo ca sáng – chiều,
     tên gõ thường hoặc tag đều được) -> bot trả ngay THẺ "MỤC TIÊU NGÀY TỪNG BẠN"
     (thẻ riêng, KHÔNG dính thẻ MTKM theo dõi trong ngày).
  2. Cuối ngày (chậm nhất 21h45) từng bạn nhắn số bán được vào nhóm, viết tự do
     (VD "Nay em bán trứng đc 8 vỉ Đm 1079 skho 1504 c2 6 lốc") -> bot đọc số,
     trả 1 dòng nhắc lại số đã hiểu. Nhắn lại thì mục nào có trong tin mới được
     cập nhật.
  3. Anh nạp file POS 76 chốt + gõ "CHỐT SỐ" -> thẻ: mục tiêu ngày cửa hàng so với
     POS, MT ngày mai, từng bạn (mục tiêu / báo cáo / % đạt), đối chiếu tổng báo
     cáo với POS (ai báo cao hơn POS), và 1 dòng nhận xét tự động.

Cách tính:
  - MT ngày cửa hàng = (Mục tiêu tháng - đã bán từ đầu tháng tới hết hôm qua)
                        / số ngày còn lại (tính cả hôm nay)  -> thiếu/dư tự chia đều.
  - Từng bạn: ca sáng 40% / ca chiều 60% (ca nào không có người thì ca kia 100%),
    chia đều cho số bạn cùng vai trò trong ca; đứng 2 ca thì cộng 2 phần.
    Mục đếm số nguyên (C2 lốc, 888 túi, trứng vỉ) chia nguyên, tổng đúng bằng MT ngày.
  - % đạt từng bạn = trung bình % các mục được giao (mỗi mục tối đa 200%).

MUỐN ĐỔI MỤC TIÊU / THÊM THÁNG: sửa MUC_TIEU_THANG bên dưới.
"""
import math
import re
import unicodedata
from datetime import datetime, timedelta

import storage

# ---------------------------------------------------------------------------
# CẤU HÌNH
# ---------------------------------------------------------------------------
TY_LE_CA = {"sang": 0.4, "chieu": 0.6}
TEN_NHAN_VIEN = ["Mi", "Quyên", "Sang", "Thi", "Ánh", "Linh", "Tiền", "Son"]

# Thứ tự cột trên thẻ
# (06/11/2026) Bỏ hẳn Hóa mỹ phẩm (anh Quí chốt): không giao, không chốt số, không xếp hạng.
# Vẫn giữ từ khoá "hmp" trong bộ đọc báo cáo để số HMP các bạn lỡ báo không bị đọc nhầm sang mục khác.
# (08/11/2026) Tuần 2: thêm Nấm (tiền, tới hết tháng) và Kem đánh răng P/S (tuýp, thi đua 09–15/11) cho thu ngân
# (20/11/2026) Từ 21/11: bỏ ĐMSK (sữa khô + đông mát) khỏi thu ngân, thêm Táo cherry hộp 500gr (21–28/11, min 100 hộp)
# (21/11/2026) Hổ báo: Snack M5T5 (CN 22/11, 100 gói) + Bánh M2T1 (22–30/11, 20 gói/ngày) — chỉ đếm gói khách trả tiền
# (21/11/2026) + Bắp Mỹ 60 trái/ngày, chỉ 21–22/11 (cố định, không dồn)
# (23/11/2026) + Bánh tươi mua 1 tặng 1 thứ 3 24/11: 100 gói trả tiền (= 100 suất)
# (27/11/2026) Từ 28/11: bỏ Táo; thêm lại TRỨNG xả tồn — mục tiêu CHUNG thu ngân + fresh (có ở cả 2 danh sách)
# (29/11/2026) T12: + Tồn kho dài hạn (đếm từng đơn vị sp, giao thu ngân)
# (03/12/2026) T12: + 6 mã rau củ "đặt hàng gấp 2 sức bán" (miền anh Hoàng) theo lịch 05–25/12 — anh Quí chốt giao THU NGÂN
# (06/12/2026) T12: từ 07/12 bỏ tồn kho dài hạn, thêm MIẾN TƯƠI 20 gói/ngày (tính riêng với nấm) — giao thu ngân
# (06/12/2026 21h28) + dưa lưới tròn ruột cam 20 kg/ngày 07–08/12 (thu ngân)
MUC_THU_NGAN = ["sk", "dm", "snack", "bt", "banh", "trung", "bido", "dualuoi", "dualeo", "muop", "chanh", "bap", "bixanh",
                "tao", "quyt", "quytkg", "lexanh", "nam", "mien", "celano", "c2", "ng888", "tkdh", "kdr"]
# (23/11/2026) Fresh từ 24/11 chỉ bán RAU LÁ gói 500g/300g (min 40 gói/ngày); cá/trứng/heo đã ngưng
# (30/11/2026) T12: + Thịt (kg, cả ngành thịt) thi đua sản lượng — giao Fresh
# (06/12/2026 21h51) + chân giò heo Đức 15 kg/ngày 07–09/12 (Fresh)
MUC_FRESH = ["rau", "ca", "trung", "thit", "gamia", "changio", "heo"]

MUC = {
    "sk": {"ten": "Sữa khô", "don_vi": "tr", "vai_tro": "thu_ngan",
           "nganh": ["Sữa - Thức uống bổ dưỡng các loại"]},
    # (02/11/2026) Thi đua Celano 4 SKU (chu kỳ 02–08/11) — tính theo LỐC 4 hộp
    "celano": {"ten": "Celano", "don_vi": "lốc", "vai_tro": "thu_ngan", "truong": "celano_loc", "nguyen": True},
    "dm": {"ten": "Đông mát", "don_vi": "tr", "vai_tro": "thu_ngan",
           "nganh": ["Sản Phẩm Từ Sữa - Bảo Quản Mát", "Kem các loại",
                     "Thực phẩm đông lạnh - Hàng mát các loại"]},
    # (02/11/2026) Hoá mỹ phẩm = chăm sóc cá nhân + chăm sóc nhà cửa (giống POS 835)
    "hmp": {"ten": "Hóa mỹ phẩm", "don_vi": "tr", "vai_tro": "thu_ngan",
            "nganh": ["Mỹ phẩm các loại", "Làm Đẹp", "Trang Thiết Bị Y Tế",
                      "Hóa phẩm các loại", "Dụng cụ gia đình", "Dụng cụ nhà bếp"]},
    "c2": {"ten": "C2", "don_vi": "lốc", "vai_tro": "thu_ngan", "truong": "c2_loc", "nguyen": True},
    "ng888": {"ten": "888", "don_vi": "túi", "vai_tro": "thu_ngan", "truong": "nuoc_giat_888.sl", "nguyen": True},
    "nam": {"ten": "Nấm", "don_vi": "tr", "vai_tro": "thu_ngan", "truong": "nam.doanh_thu"},
    # (06/12/2026) miến tươi (nhóm Nấm Các Loại, không nằm trong doanh thu nấm) — đếm gói trả tiền
    "mien": {"ten": "Miến tươi", "don_vi": "gói", "vai_tro": "thu_ngan", "truong": "mien_tuoi_goi", "nguyen": True},
    "kdr": {"ten": "Kem đánh răng", "don_vi": "tuýp", "vai_tro": "thu_ngan", "truong": "kdr_ps_tuyp", "nguyen": True},
    # (20/11/2026) Táo cherry hộp 500gr (mã SP 1232854000547 / Model 2409000859) — đếm số hộp
    "tao": {"ten": "Táo", "don_vi": "hộp", "vai_tro": "thu_ngan", "truong": "tao_cherry_hop", "nguyen": True},
    # (10/12/2026) quýt giống Úc TÚI 800g (mã 1232854000613) — đếm túi trả tiền
    "quyt": {"ten": "Quýt Úc 800g", "don_vi": "túi", "vai_tro": "thu_ngan", "truong": "rau_x2.1232854000613",
             "nguyen": True},
    # (14/12/2026) quýt giống Úc BÁN KG (về thùng 9kg) — thưởng bán 17–19/12, đếm kg trả tiền (không tính túi 800g)
    #   (16/12) đã có mã thật 1232854000324 (POS 89 lệnh 17/12) -> đếm đúng mã thay cho đếm theo tên
    "quytkg": {"ten": "Quýt giống Úc", "don_vi": "kg", "vai_tro": "thu_ngan", "truong": "rau_x2.1232854000324",
               "nguyen": True},
    # (21/11/2026) chỉ tính gói khách trả tiền (M5T5 tính 5, M2T1 tính 2), không tính gói tặng
    "snack": {"ten": "Snack M5T5", "don_vi": "gói", "vai_tro": "thu_ngan", "truong": "snack_m5t5_goi", "nguyen": True},
    "banh": {"ten": "Bánh M2T1", "don_vi": "gói", "vai_tro": "thu_ngan", "truong": "banh_m2t1_goi", "nguyen": True},
    "bap": {"ten": "Bắp Mỹ", "don_vi": "trái", "vai_tro": "thu_ngan", "truong": "bap_my_trai", "nguyen": True},
    "rau": {"ten": "Rau lá gói 500g/300g", "don_vi": "gói", "vai_tro": "fresh", "truong": "rau_la_goi", "nguyen": True},
    "bt": {"ten": "Bánh tươi 1+1", "don_vi": "gói", "vai_tro": "thu_ngan", "truong": "banh_tuoi_goi", "nguyen": True},
    # (29/11/2026) Tồn kho dài hạn: tổng đơn vị bán (1 lon/chai/gói = 1, thùng quy ra lẻ) các mã còn phải xả
    "tkdh": {"ten": "Tồn kho dài hạn", "don_vi": "sp", "vai_tro": "thu_ngan", "truong": "tkdh_ban_tong", "nguyen": True},
    "ca": {"ten": "Cá", "don_vi": "tr", "vai_tro": "fresh", "nganh": ["Thủy hải sản các loại"]},
    # (27/11/2026) "chung": 1 mục tiêu cửa hàng chia đều đầu người cho TẤT CẢ thu ngân + fresh (không nhân đôi)
    "trung": {"ten": "Trứng", "don_vi": "vỉ", "vai_tro": "fresh", "truong": "trung_vi", "nguyen": True, "chung": True},
    "heo": {"ten": "Heo C.P", "don_vi": "kg", "vai_tro": "fresh", "truong": "heo_cp_kg"},
    # (30/11/2026) thi đua thịt T12 (heo + gà + bò, địa phương + nhập khẩu) tính KG; mục tiêu kg chẵn
    "thit": {"ten": "Thịt", "don_vi": "kg", "vai_tro": "fresh", "truong": "thit_kg", "nguyen": True},
    # (03/12/2026) Đặt hàng gấp 2 sức bán — 6 mã rau củ, đếm đúng MÃ SẢN PHẨM trong file của miền (POS 76, không tính tặng)
    # (06/12/2026) anh Quí: bí đỏ hồ lô chạy KG, không phải trái -> đếm mã 2701122051100 "BÍ ĐỎ HỒ LÔ" (Kg)
    "bido": {"ten": "Bí đỏ hồ lô", "don_vi": "kg", "vai_tro": "thu_ngan", "truong": "rau_x2.2701122051100",
             "nguyen": True},
    "dualeo": {"ten": "Dưa leo", "don_vi": "kg", "vai_tro": "thu_ngan", "truong": "rau_x2.2701122050100", "nguyen": True},
    "muop": {"ten": "Mướp hương", "don_vi": "kg", "vai_tro": "thu_ngan", "truong": "rau_x2.2701122049400", "nguyen": True},
    "chanh": {"ten": "Chanh không hạt", "don_vi": "kg", "vai_tro": "thu_ngan", "truong": "rau_x2.1233020000236", "nguyen": True},
    "bixanh": {"ten": "Bí xanh", "don_vi": "kg", "vai_tro": "thu_ngan", "truong": "rau_x2.2701122050000", "nguyen": True},
    # (06/12/2026) chân giò heo (ĐỨC) cân kg (mã 1232848000103) — không tính chân giò heo C.P
    # (21/12/2026) lê xanh bán KG (thu ngân) — đếm đúng mã, không tính lê đường / lê khác
    "lexanh": {"ten": "Lê xanh", "don_vi": "kg", "vai_tro": "thu_ngan", "truong": "rau_x2.1232854000058", "nguyen": True},
    # (19/12/2026) anh Quí: tính luôn hàng KM LÔ GÓI vào mục tiêu — gà mía Hàn Quốc 79k/con (Fresh, đếm con theo mã)
    "gamia": {"ten": "Gà mía Hàn Quốc", "don_vi": "con", "vai_tro": "fresh", "truong": "rau_x2.1233901000222",
              "nguyen": True},
    "changio": {"ten": "Chân giò heo Đức", "don_vi": "kg", "vai_tro": "fresh", "truong": "rau_x2.1232848000103",
                "nguyen": True},
    # (06/12/2026) dưa lưới TRÒN RUỘT CAM cân kg (mã 9932855000009) — không tính dưa lưới Hoàng Kim
    "dualuoi": {"ten": "Dưa lưới ruột cam", "don_vi": "kg", "vai_tro": "thu_ngan", "truong": "rau_x2.9932855000009",
                "nguyen": True},
    # (04/12/2026) HOẠT NÁO 05–06/12: chỉ để ĐỌC BÁO CÁO của bạn hoạt náo ("hôm nay em hoạt náo được 35tr") —
    #   không nằm trong mục tiêu thu ngân/fresh; mục tiêu 40tr/ngày + bảng ở hoat_nao.py
    "hoatnao": {"ten": "Hoạt náo", "don_vi": "tr", "vai_tro": "hoat_nao", "truong": None},
}


def vai_tro_muc(key, cfg_thang=None):
    """(03/12/2026) Vai trò của 1 mục trong tháng: MUC_TIEU_THANG[tháng][key]["vai_tro"] nếu có, không thì theo MUC
    (để sau này 1 mục đổi line theo tháng mà không ảnh hưởng số các tháng trước)."""
    return ((cfg_thang or {}).get(key) or {}).get("vai_tro") or MUC[key]["vai_tro"]

# Mục tiêu tháng (chốt với anh Quí 01/11/2026)
#  sk: base T9 x120% (chia theo tỉ trọng 4 ngành ĐMSK 471tr) · dm = sữa mát + kem + đông lạnh · hmp: base T10 x115%
#  c2: anh Quí chốt 01/11: trung bình 30 lốc/ngày (thùng TH24 = 4 lốc, tính cả online) · 888: tối thiểu 200 túi
#  trung: 25 vỉ/ngày (sáng 10 + chiều 15) · heo: T9 728,7kg x110%
#  ca: (06/11/2026, anh Quí chốt) doanh thu cá (ngành Thủy hải sản) T10 x 102%:
#      cá + trứng T10 74,464tr - trứng T10 16,150tr = cá T10 58,314tr -> x1,02 = 59,48tr.
#      MT ngày = (59,48tr - đã bán từ 01/11 tới hết hôm qua) / số ngày còn lại tính cả hôm nay; bán dư thì ngày sau giảm.
NHAN_NGAN = {"sk": "sữa khô", "celano": "Celano", "dm": "đông mát", "hmp": "hóa mỹ phẩm", "c2": "C2", "ng888": "888",
             "ca": "cá", "trung": "trứng", "heo": "heo C.P", "nam": "nấm", "mien": "miến tươi", "kdr": "kem đánh răng",
             "tao": "táo", "quyt": "quýt", "quytkg": "quýt Úc", "snack": "snack M5T5", "banh": "bánh M2T1",  # (02/12) táo T12 là Nam Phi -> ghi chung "táo"
             "bap": "bắp Mỹ", "bt": "bánh tươi 1+1",
             "rau": "rau lá", "tkdh": "tồn kho dài hạn", "thit": "thịt",
             "bido": "bí đỏ hồ lô", "dualeo": "dưa leo", "muop": "mướp hương", "chanh": "chanh không hạt",
             "bixanh": "bí xanh", "dualuoi": "dưa lưới", "changio": "chân giò Đức", "gamia": "gà mía", "lexanh": "lê xanh", "hoatnao": "hoạt náo"}

MUC_TIEU_THANG = {
    "2026-11": {
        # (20/11/2026) anh Quí: từ 21/11 bỏ ĐMSK khỏi mục tiêu thu ngân (không giao, không chốt số)
        "sk": {"muc_tieu": 231_864_000, "ngung_tu": "2026-11-21"},
        "dm": {"muc_tieu": 239_136_000, "ngung_tu": "2026-11-21"},
        # (20/11/2026) C2 đã vượt 900 lốc (nhờ đơn Online lớn 19/11) -> từ 21/11 giữ sàn 20 lốc/ngày cho thu ngân
        "c2": {"muc_tieu": 900, "san_ngay": 20, "san_tu": "2026-11-21"},
        # (20/11/2026) Táo cherry hộp 500gr: chạy 21–28/11, tối thiểu 100 hộp cả đợt, mỗi ngày không dưới 12 hộp
        #   MT ngày = (100 - đã bán từ 21/11 tới hết hôm qua) / số ngày còn lại tính cả hôm nay (thiếu thì dồn)
        # (21/11/2026) Đại tiệc snack CN 22/11: 20 suất = 100 gói trả tiền (200 gói ra quầy) — chỉ 1 ngày
        "snack": {"chi_trong_giai_doan": True,
                  "giai_doan": [{"tu": "2026-11-22", "den": "2026-11-22", "muc_tieu": 100},
                                # (29/11/2026) CN tuần 2: snack Oishi 63–75g đồng giá 12k, mua 5 tặng 5 (gói trả tiền)
                                #   tồn 6h19 chỉ 275 gói (10 mã) -> anh Quí chốt 27 suất = 135 gói trả tiền
                                {"tu": "2026-11-29", "den": "2026-11-29", "muc_tieu": 135}]},
        # (21/11/2026) Bánh M2T1 22–30/11: 20 gói/ngày x 9 ngày = 180 gói (thiếu thì dồn)
        # (27/11/2026) bán vượt nên phần dồn còn lại quá thấp (3 gói/bạn) -> anh Quí chốt sàn 30 gói/ngày từ 27/11
        "banh": {"chi_trong_giai_doan": True, "san_ngay": 30, "san_tu": "2026-11-27",
                 "giai_doan": [{"tu": "2026-11-22", "den": "2026-11-30", "muc_tieu": 180}]},
        # (21/11/2026) Bắp Mỹ (trái) CHỈ 21/11 + 22/11: cố định 60 trái MỖI NGÀY (không dồn) — giao thu ngân
        "bap": {"chi_trong_giai_doan": True, "mt_ngay_co_dinh": 60,
                "giai_doan": [{"tu": "2026-11-21", "den": "2026-11-22", "muc_tieu": 120}]},
        # (23/11/2026) Tri ân bánh tươi M1T1 thứ 3 24/11: 100 suất = 100 gói trả tiền (200 gói ra quầy) — chỉ 1 ngày
        # (23/11/2026) Fresh: rau lá gói 500g/300g, cố định tối thiểu 40 gói MỖI NGÀY 24–30/11 (không dồn — rau không để qua ngày)
        "rau": {"chi_trong_giai_doan": True, "mt_ngay_co_dinh": 40,
                "giai_doan": [{"tu": "2026-11-24", "den": "2026-11-30", "muc_tieu": 280}]},
        "bt": {"chi_trong_giai_doan": True,
               "giai_doan": [{"tu": "2026-11-24", "den": "2026-11-24", "muc_tieu": 100}]},
        # (23/11/2026) anh Quí nâng sàn táo lên 14 hộp/ngày từ 24/11 (trước: 12)
        # (27/11/2026) anh Quí bỏ táo khỏi mục tiêu từ 28/11 (27/11 đã giao nên vẫn chốt số)
        "tao": {"chi_trong_giai_doan": True, "san_ngay": 14, "san_tu": "2026-11-24", "ngung_tu": "2026-11-28",
                "giai_doan": [{"tu": "2026-11-21", "den": "2026-11-28", "muc_tieu": 100}]},
        # Thi đua Celano KV anh Nam: chu kỳ 02–08/11, mục tiêu 6.015.000đ (= 1,5 lần doanh thu T10 4,01tr)
        # quy ra 183 lốc theo giá TB T10 32.866đ/lốc. Chỉ tính trong chu kỳ.
        "celano": {"chi_trong_giai_doan": True,
                   "giai_doan": [{"tu": "2026-11-02", "den": "2026-11-08", "muc_tieu": 183,
                                  "muc_tieu_tien": 6_015_000},
                                 # (16/11/2026) Tuần 3: 3 mã sữa Celano CÓ THẠCH, 10 lốc/ngày -> 70 lốc 16–22/11
                                 {"tu": "2026-11-16", "den": "2026-11-22", "muc_tieu": 70}]},
        # (27/11/2026) anh Quí: 888 mặc định 15 túi/ngày từ 28/11 (cố định, không dồn phần thiếu tháng)
        "ng888": {"muc_tieu": 600, "mt_ngay_co_dinh": 15,
                  "giai_doan": [{"tu": "2026-11-28", "den": "2026-11-30", "muc_tieu": 45}]},  # (02/11/2026) anh nâng lên 20 túi/ngày x 30 ngày (trước: 200 túi/tháng)
        # (23/11/2026) anh Quí: từ 23/11 bỏ hết mục tiêu FRESH trong lịch phân ca — Heo C.P bỏ hẳn,
        #   Cá (thủy hải sản) + Trứng tạm ngưng, đầu tháng sau chạy lại
        "ca": {"muc_tieu": 59_480_000, "ngung_tu": "2026-11-23"},   # (06/11/2026) doanh thu cá T10 58,31tr x 102%
        # (27/11/2026) anh Quí: chạy lại TRỨNG 28–30/11 — bán HẾT số tồn hiện tại tới hết 30/11 (thiếu thì dồn),
        #   chia đều thu ngân + fresh. Mục tiêu = tồn lúc chụp - phần bán thêm sau giờ chụp của 27/11 (= tồn cuối ngày 27/11).
        #   Trước 23/11 vẫn giữ mục tiêu tháng 750 vỉ như cũ (để xem lại các ngày cũ không lệch).
        # (27/11/2026 19h49) anh Quí chốt lại: CHỈ TRỨNG GÀ HỘP 10 (bỏ vịt, cút, bắc thảo, gà ta)
        #   tồn POS 322 19h26 27/11 = 75 hộp, lúc đó 27/11 đã bán 35 hộp
        # (27/11/2026 19h55) anh Quí: mục tiêu tối thiểu 30 vỉ/ngày; hàng trứng về thêm thì kệ (chỉ tính tồn hiện tại)
        "trung": {"muc_tieu": 750, "chi_trong_giai_doan": "2026-11-23", "san_ngay": 30, "san_tu": "2026-11-28",
                  "giai_doan": [{"tu": "2026-11-28", "den": "2026-11-30", "ten": "Trứng gà hộp 10",
                                 "truong": "trung_ga10.hop", "truong_tien": "trung_ga10.tien",
                                 "ton_moc": {"ngay": "2026-11-27", "ton": 75, "da_ban": 35}}]},
        "heo": {"muc_tieu": 801.6, "ngung_tu": "2026-11-23"},
        # (08/11/2026) anh Quí chốt: Nấm phải đạt 25tr cả tháng, giao thu ngân từ 09/11
        #   (MT ngày = 25tr - đã bán từ 01/11 tới hết hôm qua, chia số ngày còn lại)
        "nam": {"muc_tieu": 25_000_000, "ap_dung_tu": "2026-11-09"},
        # (08/11/2026) Thi đua tuần 2: kem đánh răng P/S 2 mã phải bán HẾT TỒN trong tuần
        #   tồn POS 322 chiều 08/11: Muối hồng hoa cúc 18 hộp + Baking soda hương thảo 30 tuýp = 48
        "kdr": {"chi_trong_giai_doan": True,
                "giai_doan": [{"tu": "2026-11-09", "den": "2026-11-15", "muc_tieu": 48}]},
    },
    # ======================= THÁNG 12/2026 (anh Quí chốt 29/11) =======================
    # Số gốc T11 lấy ở T12_GOC (POS 76 cả tháng 11) — sửa T12_GOC là mục tiêu tự đổi theo.
    "2026-12": {
        # Cá (doanh thu) + Trứng các loại (vỉ): 01–14/12 bán cao hơn TB ngày T11 30%. Cá giao Fresh,
        #   trứng chung thu ngân + fresh. (15/12) 16–31/12: cố định TB ngày T11, không dồn (xem _ap_t12_goc).
        "ca": {"chi_trong_giai_doan": True,
               "giai_doan": [{"tu": "2026-12-01", "den": "2026-12-14", "muc_tieu": 0}]},
        # (30/11/2026 21h22) anh Quí: T12 trứng GOM HẾT cho Fresh (không chia thu ngân)
        "trung": {"chi_trong_giai_doan": True, "chi_fresh": True,
                  "giai_doan": [{"tu": "2026-12-01", "den": "2026-12-14", "muc_tieu": 0}]},
        # Nấm (không tính miến tươi) T11 +20% · C2 (lốc) T11 +20% (tính cả đơn online lớn) · 888 (túi) T11 +10%
        "nam": {"muc_tieu": 0},
        # (30/11/2026 21h31) anh Quí: TẠM TẮT C2 tháng 12 (tập trung tồn kho dài hạn) — cần thì bỏ "ngung_tu" là chạy lại
        "c2": {"muc_tieu": 0, "ngung_tu": "2026-12-01"},
        # (06/12/2026 21h54) anh Quí: từ 07/12 888 CỐ ĐỊNH 10 túi/ngày (không dồn) — trước 07/12 giữ cách tính cũ
        "ng888": {"muc_tieu": 0, "mt_ngay_co_dinh": 10,
                  "giai_doan": [{"tu": "2026-12-07", "den": "2026-12-31", "muc_tieu": 10 * 25}]},
        # Tồn kho dài hạn: phải xả HẾT trong T12 — tổng đơn vị còn phải xả lúc hết 30/11, chia đều ngày còn lại (dồn)
        # (06/12/2026 21h) anh Quí: BỎ tồn kho dài hạn từ 07/12 (thay bằng miến tươi)
        "tkdh": {"muc_tieu": 0, "ngung_tu": "2026-12-07"},
        # (06/12/2026 21h) anh Quí: MIẾN TƯƠI tính riêng với nấm — siêu thị 20 gói/ngày CỐ ĐỊNH (thiếu không dồn),
        #   07–31/12, giao thu ngân (chia ca sáng 40% / chiều 60%)
        # (16/12/2026) anh Quí: phải xử lý HẾT TỒN miến trước 30/12. POS 89: 16/12 về 400 gói Song Long; POS 322 tối
        #   16/12 tồn 372 gói (Song Long 370 + Kiểu HQ 2) -> 17–29/12 (13 ngày) bán hết 372 gói: chia đều, thiếu dồn /
        #   dư giảm cho các ngày còn lại (~29 gói/ngày). 07–16/12 và 30–31/12 giữ 20 gói/ngày cố định như cũ.
        "mien": {"chi_trong_giai_doan": True,
                 "giai_doan": [{"tu": "2026-12-07", "den": "2026-12-16", "muc_tieu": 200, "mt_ngay_co_dinh": 20},
                               # (16/12 20h18) anh Quí chốt lại: 25 gói/ngày cố định (không dồn) thay cho ~29 gói có dồn
                               {"tu": "2026-12-17", "den": "2026-12-29", "muc_tieu": 25 * 13, "mt_ngay_co_dinh": 25},
                               {"tu": "2026-12-30", "den": "2026-12-31", "muc_tieu": 40, "mt_ngay_co_dinh": 20}]},
        # (30/11/2026) Thi đua thịt cả ngành (kg): anh Quí chốt TB 85 kg/ngày x 31 ngày = 2.635 kg (gốc T10 ~2.328 kg,
        #   mốc thưởng +10% = 2.561 kg). Giao Fresh, thiếu thì dồn.
        "thit": {"muc_tieu": 85 * 31},
        # Thưởng bán táo Nam Phi giòn ngọt HỘP 500gr 02–09/12: mục tiêu ngày = số hộp về theo lịch (10/15) + dồn thiếu.
        #   100 hộp nhập, đạt thưởng khi bán > 90%. Chỉ giao thu ngân.
        "tao": {"chi_trong_giai_doan": True,
                # (06/12/2026 21h51) POS 89: táo 500g chỉ có đơn về tới 07/12 (tổng 75 hộp), 08–09/12 không có đơn
                #   -> anh Quí chốt DỪNG táo sau 07/12 (có hàng về thêm thì mở lại)
                "giai_doan": [{"tu": "2026-12-02", "den": "2026-12-07", "muc_tieu": 75, "ten": "Táo Nam Phi 500g",
                               "truong": "tao_nam_phi_hop",
                               "lich_ngay": {"2026-12-02": 10, "2026-12-03": 15, "2026-12-04": 10, "2026-12-05": 15,
                                             "2026-12-06": 10, "2026-12-07": 15}}]},
        # (11/12/2026) mướp hương đợt 12–15/12 áp THEO LỆNH HÀNG VỀ (POS 89) + thiếu dồn sang ngày sau (như dưa leo):
        #   12/12 về 12 kg (lệnh đặt 08/12), 13/12 về 2 kg; 14–15/12 chưa có lệnh (để 0, chỉ dồn thiếu)
        #   (14/12/2026 POS 89) 14/12 không có lệnh, 15/12 về thêm 2 kg
        "muop": {"chi_trong_giai_doan": True,
                 "giai_doan": [{"tu": "2026-12-12", "den": "2026-12-15", "muc_tieu": 16,
                                "lich_ngay": {"2026-12-12": 12, "2026-12-13": 2, "2026-12-15": 2}}]},
        # (14/12/2026) chanh không hạt đợt 16–18/12 áp THEO LỆNH HÀNG VỀ (POS 89) + thiếu dồn sang ngày sau (như mướp):
        #   16/12 về 4 kg (3 kg lệnh đặt gấp 11/12 + 1 kg lệnh thường); 17–18/12 chưa có lệnh (để 0, chỉ dồn) — có thì cập nhật
        "chanh": {"chi_trong_giai_doan": True,
                  "giai_doan": [{"tu": "2026-12-16", "den": "2026-12-18", "muc_tieu": 6,
                                 "lich_ngay": {"2026-12-16": 4, "2026-12-17": 1, "2026-12-18": 1}}]},  # (16/12) POS 89
        # (10/12/2026) anh Quí: quýt giống Úc túi 800g 11–16/12, giao THU NGÂN, mục tiêu ngày THEO LỆNH HÀNG VỀ (POS 89)
        #   + thiếu dồn sang ngày sau (như táo): 11/12: 16 · 12/12: 12 · 13/12: 16 · 14/12: 12 túi; 15–16/12 chưa có
        #   lệnh (để 0, chỉ dồn thiếu) — có lệnh thì cập nhật. (10/12 về 12 túi nhưng anh chốt bắt đầu tính từ 11/12)
        "quyt": {"chi_trong_giai_doan": True,
                 "giai_doan": [{"tu": "2026-12-11", "den": "2026-12-16", "muc_tieu": 56,
                                "lich_ngay": {"2026-12-11": 16, "2026-12-12": 12, "2026-12-13": 16,
                                              "2026-12-14": 12}}]},
        # (14/12/2026) anh Quí: "ĐẶT HÀNG THƯỞNG BÁN QUÝT GIỐNG ÚC 9KG" 17–19/12 (thưởng khi bán/nhập > 95%, giá bán
        #   TB 38k/kg sau VAT). 8363 đặt 1 thùng về 17/12 + 1 thùng về 18/12 (9kg/thùng). Giao THU NGÂN, mục tiêu ngày
        #   THEO HÀNG VỀ + thiếu dồn sang ngày sau (như quýt túi): 17/12: 9 kg · 18/12: 9 kg · 19/12: chỉ dồn phần thiếu
        "quytkg": {"chi_trong_giai_doan": True,
                   "giai_doan": [{"tu": "2026-12-17", "den": "2026-12-19", "muc_tieu": 18,
                                  "lich_ngay": {"2026-12-17": 9, "2026-12-18": 9}}]},  # (18/12) POS 89 cập nhật: thùng 2 về 18/12
        # Hổ báo: tri ân bánh tươi mua 1 tặng 1 thứ Ba 01/12 — 100 suất = 100 gói trả tiền
        "bt": {"chi_trong_giai_doan": True,
               "giai_doan": [{"tu": "2026-12-01", "den": "2026-12-01", "muc_tieu": 100}]},
        # (06/12/2026) Snack CN 06/12 Oishi 12k mua 5 tặng 5: tồn 6h05 sáng 06/12 = 369 gói (13 mã). anh Quí chốt
        #   mục tiêu = 90% tồn ra khỏi kệ = 332 gói, mua 5 tặng 5 nên TRẢ TIỀN 166 gói (≈ 33 suất) — giao thu ngân
        "snack": {"chi_trong_giai_doan": True,
                  "giai_doan": [{"tu": "2026-12-06", "den": "2026-12-06", "muc_tieu": 166},
                                # (10/12/2026) CN 13/12 snack Oishi/Ostar/Swing 12k M5T5, 20 mã — mục tiêu = 90% tồn ra
                                #   khỏi kệ, trả tiền 1/2. TẠM theo tồn 17h30 10/12 = 308 gói -> 277 ra kệ = 139 gói trả
                                #   tiền; tối thứ Bảy 12/12 lấy lại tồn rồi chốt số cuối (trước khi anh đăng phân line)
                                {"tu": "2026-12-13", "den": "2026-12-13", "muc_tieu": 139},
                                # (18/12/2026) CN 20/12 snack Oishi/Karamucho 12k M5T5, 15 mã 8363 có hàng (tạm 173 theo tồn 18/12)
                                # (19/12 19h58) CHỐT theo tồn POS 322 tối 19/12 = 409 gói (thêm hàng về: tôm mật ong 21, bắp
                                #   ngọt 68g 20, nhân vị dừa 24; bí đỏ 68g vẫn chưa có tồn) -> 90% = 368 -> 185 gói trả tiền
                                {"tu": "2026-12-20", "den": "2026-12-20", "muc_tieu": 185}]},
        # (03/12/2026) ĐẶT HÀNG GẤP 2 SỨC BÁN · 6 MÃ RAU CỦ · 3 CHU KỲ (file miền RSM anh Hoàng, sức bán TB 21–30/11,
        #   POS 3624). anh Quí chốt: mục tiêu ngày = cột "Đặt/ngày" của 8363, giao THU NGÂN (chỉ thu ngân),
        #   mỗi mã chỉ chạy đúng ngày bán, hết đợt thì tự ẩn (phần còn thiếu bỏ, không chuyển sang mã sau).
        #   Thiếu thì chia đều cho các ngày còn lại của đợt mã đó; bán dư không làm giảm (sàn = mục tiêu ngày).
        # (03/12/2026 09h) anh Quí chốt lại: hàng TRÁI x3 số Đặt/ngày (riêng bắp Mỹ x1,5); hàng KG làm tròn LÊN
        #   kg chẵn cho cả shop rồi chia nguyên cho từng bạn.
        # (03/12/2026 09h15) anh Quí: số nào DƯỚI 5 thì x3 (mướp 3 -> 9, chanh 1 -> 3, bí xanh 3 -> 9); dưa leo giữ 5kg.
        # (06/12/2026) bí đỏ hồ lô chạy KG (05/12 đo nhầm mã trái nên bỏ): 06/12 = 6 kg (Đặt/ngày 6);
        #   (06/12 21h28) anh Quí nâng 07–08/12 lên 10 kg/ngày CỐ ĐỊNH (thiếu không dồn), hết 08/12 là xong
        "bido": {"chi_trong_giai_doan": True,
                 "giai_doan": [{"tu": "2026-12-06", "den": "2026-12-06", "muc_tieu": 6},
                               {"tu": "2026-12-07", "den": "2026-12-08", "muc_tieu": 20, "mt_ngay_co_dinh": 10}]},
        # (06/12/2026 21h51) chân giò heo Đức 15 kg/ngày CỐ ĐỊNH 07–09/12, giao FRESH — sau 09/12 bỏ
        "changio": {"chi_trong_giai_doan": True,
                    "giai_doan": [{"tu": "2026-12-07", "den": "2026-12-09", "muc_tieu": 45, "mt_ngay_co_dinh": 15},
                                  # (19/12/2026) lô gói KM chân giò Đức 49k/kg 21–24/12 — theo lệnh hàng về POS 89
                                  #   (21: 10, 22: 16, 23: 10; 24/12 chưa có lệnh -> tạm 15 kg theo lịch lô gói) + dồn
                                  {"tu": "2026-12-21", "den": "2026-12-24", "muc_tieu": 51,
                                   "lich_ngay": {"2026-12-21": 10, "2026-12-22": 16, "2026-12-23": 10,
                                                 "2026-12-24": 15}}]},
        # (21/12/2026) anh Quí: thêm LÊ XANH — theo lệnh hàng về POS 89 (21: 17,5 kg · 23: 17,5 · 25: 35) + thiếu dồn,
        #   giao thu ngân; 21/12 về 17,5 kg đã bán hết 17,54 kg trong ngày
        # (24/12/2026) POS 89: 25/12 về 70 kg (thêm 1 lệnh 35 kg NCC khác, đặt 23/12) -> lịch 25/12 = 70 kg;
        #   25/12 tạm nghỉ MTKM nên 26/12 = phần còn lại (105 kg - đã bán 21–25/12)
        "lexanh": {"chi_trong_giai_doan": True,
                   "giai_doan": [{"tu": "2026-12-21", "den": "2026-12-26", "muc_tieu": 105,
                                  "lich_ngay": {"2026-12-21": 17.5, "2026-12-23": 17.5, "2026-12-25": 70}}]},
        # (19/12/2026) lô gói KM gà mía Hàn Quốc 79k/con 18–20/12 — theo lệnh hàng về POS 89 (18: 10, 19: 5, 20: 10) + dồn
        "gamia": {"chi_trong_giai_doan": True,
                  "giai_doan": [{"tu": "2026-12-18", "den": "2026-12-20", "muc_tieu": 25,
                                 "lich_ngay": {"2026-12-18": 10, "2026-12-19": 5, "2026-12-20": 10}}]},
        # (08/12/2026) anh Quí: dưa leo đợt 09–11/12 áp THEO LỆNH HÀNG VỀ (POS 89) + thiếu dồn sang ngày sau
        #   (như táo): 09/12 về 14 kg (lệnh đặt gấp 2, đặt 05/12), 10/12 về 2 kg, 11/12 không có lệnh
        "dualeo": {"chi_trong_giai_doan": True,
                   "giai_doan": [{"tu": "2026-12-09", "den": "2026-12-11", "muc_tieu": 16,
                                  "lich_ngay": {"2026-12-09": 14, "2026-12-10": 2}}]},
        # (06/12/2026 21h28) dưa lưới tròn ruột cam 20 kg/ngày CỐ ĐỊNH 07–08/12, giao thu ngân (08/12: hết 08/12 bỏ)
        "dualuoi": {"chi_trong_giai_doan": True,
                    "giai_doan": [{"tu": "2026-12-07", "den": "2026-12-08", "muc_tieu": 40, "mt_ngay_co_dinh": 20}]},
        # (18/12/2026) bắp Mỹ 19–22/12 + bí xanh 23–25/12 áp THEO LỆNH HÀNG VỀ (POS 89 xem 18/12 13h45) + thiếu dồn
        #   (thay cho x1,5 / x3 sức bán cũ). Bắp: 19/12 về 63 trái (51 đặt gấp + 12 thường), 20/12 về 12; 21–22 chưa có
        #   lệnh. Bí xanh: 23/12 về 6 kg; 24–25 chưa có lệnh. Có lệnh mới thì cập nhật lich_ngay.
        # (21/12/2026 22h59) anh Quí: BỎ bắp Mỹ từ 22/12 -> đợt kết thúc 21/12 (giữ lịch để số cũ không đổi)
        "bap": {"chi_trong_giai_doan": True,
                "giai_doan": [{"tu": "2026-12-19", "den": "2026-12-21", "muc_tieu": 87,
                               "lich_ngay": {"2026-12-19": 63, "2026-12-20": 12, "2026-12-21": 12,
                                             "2026-12-22": 12}}]},  # (19/12) +21, 22/12
        "bixanh": {"chi_trong_giai_doan": True,
                   "giai_doan": [{"tu": "2026-12-23", "den": "2026-12-25", "muc_tieu": 6,
                                  "lich_ngay": {"2026-12-23": 6}}]},
    },
}

# (29/11/2026) Số gốc tháng 11 để tính mục tiêu T12 (POS 76 01–30/11; nấm không tính miến tươi)
#   (chốt 30/11 21h: POS 76 01–30/11 · nấm 22,96tr không tính miến tươi · tồn kho dài hạn còn phải xả = POS 322 20h59 30/11)
T12_GOC = {"so_ngay_t11": 30, "ca_t11": 64_775_232, "trung_t11": 809, "nam_t11": 22_963_340, "c2_t11": 1_595,
           "ng888_t11": 502, "tkdh_con": 3_774}


def _ap_t12_goc():
    g, c = T12_GOC, MUC_TIEU_THANG["2026-12"]
    c["ca"]["giai_doan"][0]["muc_tieu"] = round(g["ca_t11"] / g["so_ngay_t11"] * 1.3 * 14)
    c["trung"]["giai_doan"][0]["muc_tieu"] = round(g["trung_t11"] / g["so_ngay_t11"] * 1.3 * 14)
    # (15/12/2026) anh Quí: 16–31/12 cá (THS) + trứng chạy lại, mục tiêu MẶC ĐỊNH mỗi ngày = TB ngày T11, KHÔNG dồn
    #   (cá 64,78tr/30 ≈ 2,16tr/ngày · trứng 809/30 ≈ 27 vỉ/ngày), giao Fresh như đợt 01–14/12
    for k, goc in (("ca", "ca_t11"), ("trung", "trung_t11")):
        mt = round(g[goc] / g["so_ngay_t11"])
        if k == "ca":
            c[k]["giai_doan"].append({"tu": "2026-12-16", "den": "2026-12-31", "muc_tieu": mt * 16, "mt_ngay_co_dinh": mt})
            continue
        # (21/12/2026 22h59) anh Quí: TRỨNG CÁC LOẠI phải xử lý HẾT TỒN trong 2–3 ngày, bán/nhập > 95%.
        #   Tồn POS 322 tối 21/12 = 40 hộp/vỉ (vịt hộp 10: 12, cút hộp 30: 13, gà ta hộp 6: 3, vịt bắc thảo: 14,
        #   gà hộp 10: -2) + lệnh về (POS 89) 22/12 gà ta 2, 23/12 vịt 5 + cút 5 = 52 -> 22–24/12 bán hết 52
        #   (chia đều, thiếu dồn / dư giảm). 16–21/12 giữ 27 vỉ/ngày cố định.
        #   (21/12 23h40) trứng gà hộp 10 NGƯNG tới khi có thông báo mở lại -> xả xong đợt này BỎ LUÔN mục tiêu trứng
        #   (hết 24/12 không còn giai đoạn -> trứng tự ẩn khỏi thẻ ngày + MTKM)
        c[k]["giai_doan"] += [{"tu": "2026-12-16", "den": "2026-12-21", "muc_tieu": mt * 6, "mt_ngay_co_dinh": mt},
                              {"tu": "2026-12-22", "den": "2026-12-24", "muc_tieu": 52}]
    c["nam"]["muc_tieu"] = round(g["nam_t11"] * 1.2)
    c["c2"]["muc_tieu"] = round(g["c2_t11"] * 1.2)
    c["ng888"]["muc_tieu"] = round(g["ng888_t11"] * 1.1)
    c["tkdh"]["muc_tieu"] = g["tkdh_con"]


_ap_t12_goc()


# ---------------------------------------------------------------------------
# TIỆN ÍCH
# ---------------------------------------------------------------------------
def _d(s):
    return datetime.strptime(s, "%Y-%m-%d").date()


def _s(d):
    return d.strftime("%Y-%m-%d")


# (24/12/2026) anh Quí: "tắt hết mục tiêu khuyến mãi tạm thời — 25/12 off 1 ngày, 26/12 làm lại".
#   Ngày nghỉ: không giao/chia mục tiêu, không nhận báo cáo, không CHỐT SỐ, thẻ MTKM chỉ ghi "tạm nghỉ".
#   Số POS bán ra ngày nghỉ VẪN cộng vào lũy kế + phần dồn -> ngày chạy lại tính tiếp từ số thật đã bán.
NGAY_NGHI_MTKM = {"2026-12-25"}


def la_ngay_nghi(ngay_str):
    return str(ngay_str)[:10] in NGAY_NGHI_MTKM


def tb_ngay_nghi(ngay_str):
    d = _d(str(ngay_str)[:10])
    sau = d + timedelta(days=1)
    while _s(sau) in NGAY_NGHI_MTKM:
        sau += timedelta(days=1)
    return f"📌 {d.strftime('%d/%m')} tạm nghỉ mục tiêu khuyến mãi – {sau.strftime('%d/%m')} chạy lại bình thường."


def bo_dau(s):
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D").lower()


def fmt_so(v, don_vi, gon=False):
    """tr -> triệu 2 số lẻ · kg -> 1 số lẻ · lốc/túi/vỉ -> số nguyên."""
    v = v or 0
    if don_vi == "tr":
        return f"{v / 1_000_000:.2f}".replace(".", ",")
    if don_vi == "kg":
        return f"{v:.1f}".replace(".", ",")
    return f"{v:.0f}"


def pct_txt(p):
    """% hiển thị: chưa tới 100 thì làm tròn XUỐNG (99,8% -> 99%), tránh hiện "100%" mà chưa đạt."""
    if p is None:
        return "–"
    return f"{math.floor(p) if p < 100 else round(p):.0f}%"


def fmt_co_don_vi(v, don_vi):
    if don_vi == "tr":
        return fmt_so(v, "tr") + "tr"
    if don_vi == "kg":
        return fmt_so(v, "kg") + "kg"
    return f"{fmt_so(v, don_vi)} {don_vi}"


def nhan_ten(doan):
    """Dò 1 tên nhân viên trong 1 đoạn chữ ngắn (VD "* mi", "Quyên", "anh").
    So khớp có dấu trước, rồi mới không dấu (chỉ khi ra đúng 1 tên)."""
    t = unicodedata.normalize("NFC", str(doan or "")).strip().lower()
    t = re.sub(r"^[\s\*\-•+·.>]+|[\s.:;,!]+$", "", t)
    if not t:
        return None
    for ten in TEN_NHAN_VIEN:
        if t == ten.lower():
            return ten
    khop = [ten for ten in TEN_NHAN_VIEN if bo_dau(ten) == bo_dau(t)]
    return khop[0] if len(khop) == 1 else None


def nhan_nhieu_ten(dong):
    """Dòng chỉ gồm tên (1 hoặc nhiều tên cách nhau dấu phẩy / và / &).
    Trả về list tên nếu MỌI phần đều là tên hợp lệ, ngược lại []."""
    t = re.sub(r"^[\s\*\-•+·.>]+", "", str(dong or "")).strip()
    if not t or len(t) > 40:
        return []
    phan = [p for p in re.split(r"\s*(?:,|/|&|\+|\bvà\b|\bva\b)\s*", t) if p.strip()]
    ten = [nhan_ten(p) for p in phan]
    return ten if ten and all(ten) else []


# ---------------------------------------------------------------------------
# 1. MỤC TIÊU NGÀY CỬA HÀNG
# ---------------------------------------------------------------------------
def _gia_tri(payload, key, truong=None):
    """Số của 1 mục trong 1 ngày từ payload POS 76 đã lưu. None nếu payload thiếu trường.
    truong: (27/11/2026) giai đoạn đổi trường đếm (Trứng 28–30/11 chỉ đếm trứng gà hộp 10)."""
    if payload is None:
        return None
    cfg = MUC[key]
    truong = truong or cfg.get("truong")
    if truong:
        cur = payload
        for k in truong.split("."):
            if not isinstance(cur, dict) or k not in cur:
                return None
            cur = cur[k]
        return float(cur or 0)
    ten_set = {t.lower() for t in cfg["nganh"]}
    items = (payload.get("nganh_hang") or {}).get("items") or []
    return sum(float(it.get("thanh_tien") or 0) for it in items if str(it.get("ten") or "").lower() in ten_set)


def _tien_trung(payload):
    if not payload:
        return None
    return float((payload.get("phan_tich") or {}).get("Trứng Các Loại", 0) or 0)


def _chi_gd(c, ngay):
    """chi_trong_giai_doan: True = chỉ chạy trong giai đoạn; "YYYY-MM-DD" = từ ngày đó mới chỉ chạy trong giai đoạn
    (trước ngày đó tính mục tiêu tháng như cũ). (27/11/2026) dùng cho Trứng chạy lại 28–30/11."""
    v = c.get("chi_trong_giai_doan")
    if isinstance(v, str):
        return ngay >= _d(v)
    return bool(v)


def _ap_ton_moc(c, key, da_luu):
    """(27/11/2026) Giai đoạn XẢ TỒN: mục tiêu = tồn lúc chụp (ton_moc.ton) trừ phần bán THÊM sau giờ chụp
    của ngày chụp (= POS cả ngày đó - da_ban lúc chụp) -> đúng bằng tồn cuối ngày chụp."""
    gds = c.get("giai_doan") or []
    if not any(g.get("ton_moc") for g in gds):
        return c
    moi = []
    for g in gds:
        tm = g.get("ton_moc")
        if tm:
            ban_ca_ngay = _gia_tri(da_luu.get(tm["ngay"]), key, g.get("truong")) or 0
            g = dict(g, muc_tieu=max(tm["ton"] - max(ban_ca_ngay - tm["da_ban"], 0), 0))
        moi.append(g)
    return dict(c, giai_doan=moi)


def _mt_con_lai(muc_tieu, theo_ngay, tu, den, ngay):
    """(Mục tiêu kỳ - đã bán từ 'tu' tới HẾT ngày trước 'ngay') / số ngày còn lại tính cả 'ngay'."""
    da_ban = sum(v for d, v in theo_ngay.items() if tu <= d < ngay)
    con = (den - ngay).days + 1
    return max(muc_tieu - da_ban, 0) / con if con > 0 else 0.0


def _mt_theo_lich(gd, theo_ngay, ngay):
    """Mục tiêu ngày = số hàng về hôm nay theo lịch + phần còn thiếu (lịch các ngày trước - đã bán từ đầu đợt)."""
    lich = {_d(k): v for k, v in gd["lich_ngay"].items()}
    tu = _d(gd["tu"])
    can_truoc = sum(v for d, v in lich.items() if d < ngay)
    da_ban = sum(v for d, v in theo_ngay.items() if tu <= d < ngay)
    return lich.get(ngay, 0) + max(can_truoc - da_ban, 0)


def _mt_ngay_muc(cfg_thang, key, theo_ngay, ngay, dau_thang, cuoi_thang):
    c = cfg_thang[key]
    gd = next((g for g in c.get("giai_doan", []) if _d(g["tu"]) <= ngay <= _d(g["den"])), None)
    v_thang = _mt_con_lai(c["muc_tieu"], theo_ngay, dau_thang, cuoi_thang, ngay) if c.get("muc_tieu") else 0
    if gd:
        v = _mt_con_lai(gd["muc_tieu"], theo_ngay, _d(gd["tu"]), _d(gd["den"]), ngay)
        # (06/11/2026) Giai đoạn đẩy nhanh (VD Cá tuần 1) mà đã gần đạt thì MT ngày còn lại tụt rất thấp
        # (Cá 06/11 chỉ còn 0,22tr) -> không bao giờ thấp hơn nhịp cần để đạt mục tiêu THÁNG.
        # Riêng thi đua theo chu kỳ (Celano) thì chỉ tính theo chu kỳ.
        if not _chi_gd(c, ngay):
            v = max(v, v_thang)
    else:
        v = v_thang
    # (21/11/2026) mục tiêu cố định mỗi ngày trong giai đoạn (Bắp Mỹ 60 trái) — không dồn thiếu/dư
    if gd and (gd.get("mt_ngay_co_dinh") or c.get("mt_ngay_co_dinh")):
        v = gd.get("mt_ngay_co_dinh") or c["mt_ngay_co_dinh"]  # (06/12/2026) cho phép cố định riêng từng giai đoạn
    # (29/11/2026) mục tiêu theo LỊCH HÀNG VỀ (táo Nam Phi 02–09/12: 10/15 hộp) + dồn phần còn thiếu của các ngày trước
    if gd and gd.get("lich_ngay"):
        v = _mt_theo_lich(gd, theo_ngay, ngay)
    # (20/11/2026) mức sàn mỗi ngày (VD C2 đã đạt tháng vẫn giữ 20 lốc/ngày)
    if c.get("san_ngay") and ngay >= _d(c.get("san_tu") or "2000-01-01"):
        v = max(v, c["san_ngay"])
    return math.ceil(v - 1e-9) if MUC[key].get("nguyen") else v


def tinh_cua_hang(ngay_str):
    """Mục tiêu ngày + số POS của cửa hàng tại 1 ngày.
    Trả về {"ngay", "ngay_thu", "so_ngay", "co_pos", "ngay_thieu", "muc": {key: {...}}} hoặc None nếu tháng chưa cài mục tiêu."""
    if la_ngay_nghi(ngay_str):
        return None  # (24/12/2026) ngày tạm nghỉ MTKM: không có mục tiêu (nơi gọi tự báo câu "tạm nghỉ")
    ngay = _d(ngay_str)
    cfg_thang = MUC_TIEU_THANG.get(ngay.strftime("%Y-%m"))
    if not cfg_thang:
        return None
    dau_thang = ngay.replace(day=1)
    cuoi_thang = (dau_thang.replace(day=28) + timedelta(days=4))
    cuoi_thang = cuoi_thang - timedelta(days=cuoi_thang.day)
    da_luu = storage.get_category_reports_range(_s(dau_thang), _s(ngay))
    p_hom_nay = da_luu.get(ngay_str)
    thieu = []
    muc = {}
    cfg_thang = {k: _ap_ton_moc(v, k, da_luu) for k, v in cfg_thang.items()}
    for key in dict.fromkeys(MUC_THU_NGAN + MUC_FRESH):  # (27/11/2026) Trứng có ở cả 2 danh sách -> tính 1 lần
        c = cfg_thang.get(key)
        if not c:
            continue
        gd_nay = next((g for g in c.get("giai_doan", []) if _d(g["tu"]) <= ngay <= _d(g["den"])), None)
        if _chi_gd(c, ngay) and not gd_nay:
            continue  # thi đua theo chu kỳ: ngoài chu kỳ thì không hiện
        if c.get("ap_dung_tu") and ngay < _d(c["ap_dung_tu"]):
            continue  # (08/11/2026) mục mới chỉ hiện từ ngày áp dụng (VD Nấm từ 09/11)
        if c.get("ngung_tu") and ngay >= _d(c["ngung_tu"]):
            continue  # (20/11/2026) mục đã bỏ (ĐMSK từ 21/11)
        theo_ngay = {}
        tr_gd = (gd_nay or {}).get("truong") if _chi_gd(c, ngay) else None  # (27/11/2026) trứng gà hộp 10
        d = dau_thang
        while d <= ngay:
            if _chi_gd(c, ngay) and d < _d(gd_nay["tu"]):
                theo_ngay[d] = 0.0  # trước chu kỳ thi đua: không cần số, không báo thiếu file
                d += timedelta(days=1)
                continue
            v = _gia_tri(da_luu.get(_s(d)), key, tr_gd)
            if v is None and d < ngay and _s(d) not in thieu:
                thieu.append(_s(d))
            theo_ngay[d] = v or 0.0
            d += timedelta(days=1)
        mt = _mt_ngay_muc(cfg_thang, key, theo_ngay, ngay, dau_thang, cuoi_thang)
        mai = ngay + timedelta(days=1)
        mt_mai = None
        # (06/12/2026) xét giai đoạn CỦA NGÀY MAI (bí đỏ 06/12 = 6 kg, 07–08/12 = 10 kg là 2 giai đoạn nối nhau)
        if (mai <= cuoi_thang and not la_ngay_nghi(_s(mai)) and not (_chi_gd(c, mai) and not any(_d(g["tu"]) <= mai <= _d(g["den"])
                                                                  for g in c.get("giai_doan", [])))
                and not (c.get("ngung_tu") and mai >= _d(c["ngung_tu"]))):
            theo_ngay_mai = dict(theo_ngay)
            mt_mai = _mt_ngay_muc(cfg_thang, key, theo_ngay_mai, mai, dau_thang, cuoi_thang)
        pos = _gia_tri(p_hom_nay, key, tr_gd) if p_hom_nay is not None else None
        muc[key] = {"mt_ngay": mt, "pos": pos, "mt_mai": mt_mai,
                    "pct": (pos / mt * 100) if (pos is not None and mt) else None}
        if tr_gd and gd_nay.get("ten"):
            muc[key]["ten"] = gd_nay["ten"]  # (27/11/2026) tên hiện trên thẻ trong giai đoạn (VD "Trứng gà hộp 10")
        if tr_gd and gd_nay.get("truong_tien"):
            tt = _gia_tri(p_hom_nay, key, gd_nay["truong_tien"])
            muc[key]["tien"] = tt
        if gd_nay and gd_nay.get("muc_tieu_tien"):
            # thi đua tính doanh thu: lũy kế tiền trong chu kỳ tới hôm nay
            d = _d(gd_nay["tu"])
            tien = 0.0
            while d <= ngay:
                tien += float((da_luu.get(_s(d)) or {}).get(f"{key}_tien") or 0)
                d += timedelta(days=1)
            muc[key]["chu_ky"] = {"tu": gd_nay["tu"], "den": gd_nay["den"], "tien": tien,
                                  "muc_tieu_tien": gd_nay["muc_tieu_tien"]}
    if "trung" in muc and "tien" not in muc["trung"]:
        muc["trung"]["tien"] = _tien_trung(p_hom_nay)
    if "heo" in muc:
        muc["heo"]["da_mo"] = (p_hom_nay or {}).get("heo_cp_damo_kg")
    mai_s = _s(ngay + timedelta(days=1))
    return {"ngay": ngay_str, "ngay_thu": ngay.day, "so_ngay": cuoi_thang.day,
            "co_pos": p_hom_nay is not None,
            "mai_nghi": tb_ngay_nghi(mai_s) if la_ngay_nghi(mai_s) else None,  # (24/12/2026)
            # các mục đang áp dụng hôm đó (thi đua theo chu kỳ chỉ có trong chu kỳ)
            # (30/11/2026) mục CHUNG (trứng) chỉ hiện ở thu ngân khi tháng đó còn chia chung (T12: trứng gom hết cho Fresh)
            "chung": [k for k in muc if MUC[k].get("chung") and not cfg_thang[k].get("chi_fresh")],
            "thu_ngan": [k for k in MUC_THU_NGAN if k in muc and (vai_tro_muc(k, cfg_thang) == "thu_ngan"
                         or (MUC[k].get("chung") and not cfg_thang[k].get("chi_fresh")))],
            # (03/12/2026) chỉ lấy mục vai trò fresh (hoặc mục chung) — Bắp Mỹ T11 là của thu ngân
            "fresh": [k for k in MUC_FRESH if k in muc and (vai_tro_muc(k, cfg_thang) == "fresh"
                                                             or MUC[k].get("chung"))],
            "ngay_thieu": [datetime.strptime(x, "%Y-%m-%d").strftime("%d/%m") for x in sorted(thieu)],
            "muc": muc}


# ---------------------------------------------------------------------------
# 2. CHIA MỤC TIÊU TỪNG BẠN THEO BÀI PHÂN LINE
# ---------------------------------------------------------------------------
def ds_theo_vai_tro(phan_line, vai_tro):
    """{"sang": [tên...], "chieu": [tên...]} của 1 vai trò (thu_ngan / fresh / fmcg) từ bài phân line đã lưu.
    Bài cũ (chỉ có user_id) thì đổi user_id -> tên đã đăng ký."""
    kq = {}
    for ca in ("sang", "chieu"):
        p = (phan_line or {}).get(ca) or {}
        ten = list(p.get(f"{vai_tro}_names") or [])
        if not ten:
            for uid in p.get(f"{vai_tro}_users") or []:
                t = storage.get_ten_ngan_tu_user_id(uid)
                if t and t not in ten:
                    ten.append(t)
        kq[ca] = ten
    return kq


def _chia_nguyen(tong, phan):
    """Chia số nguyên 'tong' theo tỉ lệ phan {ten: so_thuc} (phần dư lớn nhất được +1)."""
    nguyen = {k: math.floor(v + 1e-9) for k, v in phan.items()}
    con = int(round(tong)) - sum(nguyen.values())
    for k in sorted(phan, key=lambda k: -(phan[k] - nguyen[k]))[:max(con, 0)]:
        nguyen[k] += 1
    return nguyen


def chia_tung_ban(ch, phan_line):
    """ch: kết quả tinh_cua_hang(). Trả về {"thu_ngan": [...], "fresh": [...], "fmcg": {ca: [tên]}}.
    Mỗi bạn: {"ten", "ca": ["sang"/"chieu"], "mt": {key: số}}."""
    kq = {"thu_ngan": [], "fresh": [], "fmcg": ds_theo_vai_tro(phan_line, "fmcg")}
    cfg_thang = MUC_TIEU_THANG.get(ch["ngay"][:7], {})
    nguoi_vt, ca_vt = {}, {}
    for vai_tro, ds_muc in (("thu_ngan", ch["thu_ngan"]), ("fresh", ch["fresh"])):
        ds_ca = ds_theo_vai_tro(phan_line, vai_tro)
        co_ca = [ca for ca in ("sang", "chieu") if ds_ca[ca]]
        if not co_ca:
            continue
        ty_le = {ca: (TY_LE_CA[ca] if len(co_ca) == 2 else 1.0) for ca in co_ca}
        nguoi = {}
        for ca in co_ca:
            phan = ty_le[ca] / len(ds_ca[ca])
            for ten in ds_ca[ca]:
                n = nguoi.setdefault(ten, {"ten": ten, "ca": [], "he_so": 0.0, "mt": {}})
                if ca not in n["ca"]:
                    n["ca"].append(ca)
                n["he_so"] += phan
        nguoi_vt[vai_tro], ca_vt[vai_tro] = nguoi, ds_ca
        for key in ds_muc:
            giao_tu = (cfg_thang.get(key) or {}).get("giao_tu")
            if giao_tu and ch["ngay"] < giao_tu:
                continue  # mục mới thêm giữa tháng: chưa giao cho từng bạn ở các ngày trước
            if key in ch.get("chung", []):
                continue  # chia chung cả thu ngân + fresh ở dưới
            mt = ch["muc"][key]["mt_ngay"]
            if MUC[key].get("nguyen"):
                chia = _chia_nguyen(mt, {t: n["he_so"] * mt for t, n in nguoi.items()})
                for t, n in nguoi.items():
                    n["mt"][key] = chia[t]
            else:
                for n in nguoi.values():
                    n["mt"][key] = mt * n["he_so"]
        kq[vai_tro] = list(nguoi.values())
    # (27/11/2026) Mục CHUNG (Trứng xả tồn): 1 mục tiêu cửa hàng chia cho TẤT CẢ thu ngân + fresh —
    #   ca sáng 40% / chiều 60% (ca nào trống thì ca kia 100%), trong ca chia đều đầu người. Không nhân đôi.
    for key in dict.fromkeys(ch["thu_ngan"] + ch["fresh"]):
        if key not in ch.get("chung", []):
            continue
        vts = [vt for vt in ("thu_ngan", "fresh") if key in ch[vt] and vt in nguoi_vt]
        cho = {ca: [(vt, t) for vt in vts for t in ca_vt[vt][ca]] for ca in ("sang", "chieu")}
        co_ca = [ca for ca in ("sang", "chieu") if cho[ca]]
        if not co_ca:
            continue
        he_so = {}
        for ca in co_ca:
            phan = (TY_LE_CA[ca] if len(co_ca) == 2 else 1.0) / len(cho[ca])
            for o in cho[ca]:
                he_so[o] = he_so.get(o, 0.0) + phan
        mt = ch["muc"][key]["mt_ngay"]
        chia = (_chia_nguyen(mt, {o: h * mt for o, h in he_so.items()}) if MUC[key].get("nguyen")
                else {o: h * mt for o, h in he_so.items()})
        for (vt, t), v in chia.items():
            nguoi_vt[vt][t]["mt"][key] = v
    return kq


def ca_txt(ds_ca):
    if len(ds_ca) == 2:
        return "cả ngày"
    return "sáng" if ds_ca and ds_ca[0] == "sang" else "chiều"


# ---------------------------------------------------------------------------
# 3. ĐỌC TIN NHẮN BÁO CÁO CỦA CÁC BẠN (viết tự do)
# ---------------------------------------------------------------------------
# Từ khoá dò trên bản KHÔNG DẤU (giữ nguyên vị trí ký tự so với bản NFC)
_TU_KHOA = [
    # (08/11/2026) kem đánh răng đặt đầu để "kem" không bị hiểu sang mục khác
    ("kdr", r"kem\s*danh\s*rang|(?<![a-z0-9])kdr(?![a-z0-9])|(?<![a-z0-9])p\s?/\s?s(?![a-z0-9])|(?<![a-z0-9/])ps(?![a-z0-9])"),
    # (02/12/2026) "táo Nam Phi 500g 3 hộp": quy cách 500g là TÊN hàng, không phải số bán -> gộp vào từ khoá
    #   (trước đây bot đọc thành 500 hộp). Chỉ gộp số 3–4 chữ số + g/gr/gram (không gộp "2kg", "5 gói").
    ("quyt", r"(?<![a-z0-9])quyt(?:\s*uc)?(?![a-z0-9])"),
    ("lexanh", r"(?<![a-z0-9])le\s*xanh(?![a-z0-9])"),  # (21/12) "lê xanh 3kg" (không bắt "lê" trơn: dễ lẫn "lẻ")  # (10/12/2026)
    ("tao", r"(?:tao\s*cherry|cherry|tao\s*nam\s*phi|(?<![a-z0-9])tao(?![a-z0-9]))"
            r"(?:\s*(?:hop\s*)?[1-9]\d{2,3}\s*(?:gram|gam|gr|g)(?![a-z0-9]))?"),
    # (29/11/2026) tồn kho dài hạn (báo "tkdh 30", "tồn kho 30", "nutri 12")
    ("tkdh", r"(?<![a-z0-9])tkdh(?![a-z0-9])|ton\s*kho|hang\s*ton|nutri"),
    # (06/12/2026) miến tươi ("miến 5 gói", "miến tươi 3", "mien 4")
    ("mien", r"(?<![a-z0-9])mien(?:\s*tuoi)?(?![a-z0-9])"),
    # (21/11/2026) snack đại tiệc + bánh M2T1 (không bắt "bánh tươi" — chương trình khác)
    ("snack", r"snack|bim\s*bim|(?<![a-z0-9])m5t5(?![a-z0-9])|o\s*'?\s*star|karamucho|swing|oishi|masita|marine\s*boy"),  # (29/11) + oishi
    ("rau", r"rau\s*la|(?<![a-z0-9])rau(?![a-z0-9])(?!\s*cau)"),
    ("bt", r"banh\s*tuoi|(?<![a-z0-9])bt(?![a-z0-9])|(?<![a-z0-9])m1t1(?![a-z0-9])"),
    ("bap", r"bap\s*my|(?<![a-z0-9])bap(?![a-z0-9])"),
    # (04/12/2026) bạn hoạt náo báo tổng doanh thu: "hôm nay em hoạt náo được 35tr2"
    ("hoatnao", r"(?<![a-z0-9])hoat\s*nao(?![a-z0-9])"),
    # (03/12/2026) 6 mã rau củ x2 (bắp Mỹ dùng chung mục "bap" ở trên)
    ("bido", r"(?<![a-z0-9])bi\s*do(?:\s*ho\s*lo)?(?:\s*trai)?(?![a-z0-9])"),
    # (06/12/2026) chân giò heo Đức — đặt TRƯỚC "thịt" để chữ "heo" không bị hiểu sang mục thịt
    ("changio", r"(?<![a-z0-9])chan\s*gio(?:\s*heo)?(?:\s*duc)?(?![a-z0-9])"),
    ("gamia", r"(?<![a-z0-9])ga\s*mia(?:\s*han(?:\s*quoc)?)?(?![a-z0-9])"),  # (19/12) trước "thit" (thịt gà)
    # (06/12/2026) dưa lưới tròn ruột cam ("dưa lưới 3kg", "dua luoi ruot cam 2,5")
    ("dualuoi", r"(?<![a-z0-9])dua\s*luoi(?:\s*tron)?(?:\s*ruot\s*cam)?(?![a-z0-9])"),
    ("bixanh", r"(?<![a-z0-9])bi\s*xanh(?![a-z0-9])"),
    ("dualeo", r"(?<![a-z0-9])dua\s*leo(?![a-z0-9])"),
    ("muop", r"(?<![a-z0-9])muop(?:\s*huong)?(?![a-z0-9])"),
    # "chanh" của C2/trà (c2 chanh, trà xanh chanh, vị chanh, hương chanh) không phải chanh không hạt
    ("chanh", r"(?<![a-z0-9])(?<!c2 )(?<!c2)(?<!tra )(?<!xanh )(?<!vi )(?<!huong )(?<!up )"
              r"chanh(?:\s*khong\s*hat)?(?![a-z0-9])"),
    ("banh", r"(?<![a-z0-9])m2t1(?![a-z0-9])|(?<![a-z0-9])banh(?![a-z0-9])(?!\s*tuoi)"),
    ("celano", r"celano|(?<![a-z0-9])cel(?![a-z0-9])|co\s*thach|(?<![a-z0-9])thach(?![a-z0-9])"),
    ("hmp", r"hoa\s*my\s*pham|hoa\s*pham|my\s*pham|(?<![a-z0-9])hmp(?![a-z0-9])"),
    ("sk", r"sua\s*kho|skho|s\.\s*kho|(?<![a-z0-9])sk(?![a-z0-9])"),
    ("dm", r"dong\s*mat|d\.\s*mat|(?<![a-z0-9])dm(?![a-z0-9])"),
    ("c2", r"(?<![a-z0-9])c\s?2(?![0-9])"),
    ("ng888", r"nuoc\s*giat(?:\s*888)?|(?<![0-9])888(?![0-9])"),
    ("trung", r"trung(?:\s+cac?\s+loai)?"),
    ("ca", r"thuy\s*hai\s*san|hai\s*san|(?<![a-z0-9])ths(?![a-z0-9])"),
    # (30/11/2026) Heo C.P đã bỏ hẳn: "thịt", "thịt heo/gà/bò", "heo" -> mục THỊT (kg) của T12
    ("thit", r"thit(?:\s*(?:heo|ga|bo))?(?:\s*c\.?\s*p)?|(?<![a-z0-9])heo(?:\s*c\.?\s*p)?"),
]
_CA_CO_DAU = re.compile(r"(?<!\w)cá(?!\w)")  # "cá" phải dò trên bản CÓ dấu (tránh "các", "ca sáng")
_NAM_CO_DAU = re.compile(r"(?<!\w)nấm(?!\w)")  # (08/11/2026) "nấm" dò trên bản CÓ dấu (tránh "anh Nam", "năm")
_DON_VI_DEM = r"loc|vi|hop|tuyp|tub|tui|kg|ky|ki|cay|cai|thung|chai|khay|qua|goi|suat|trai|g"
_SO = re.compile(
    r"(?P<a>\d+(?:[.,]\d+)?)\s*(?:tr|trieu|cu)(?![a-z])\s*(?P<b>\d+)?"     # 2tr2 · 1tr972 · 1,5tr
    r"|(?P<c>\d+(?:[.,]\d+)?)\s*(?:k|nghin|ngan)(?![a-z])"                    # 500k · 750 nghìn
    r"|(?P<d>\d+(?:[.,]\d+)*)"                                                # số trơn
    r"(?:\s*(?P<u>" + _DON_VI_DEM + r")(?![a-z]))?"
)
_DON_VI_HIEN = {"loc": "lốc", "vi": "vỉ", "hop": "hộp", "tuyp": "tuýp", "tub": "tuýp", "cai": "cái",
                "tui": "túi", "kg": "kg", "ky": "kg", "ki": "kg",
                "cay": "cây", "thung": "thùng", "chai": "chai", "khay": "khay", "qua": "quả", "g": "g",
                "goi": "gói", "suat": "suất", "trai": "trái"}
_TU_BAO_CAO = re.compile(r"(?<!\w)(bán|ban|bc|báo cáo|bao cao|b/c|hoạt náo|hoat nao)(?!\w)")  # (04/12) + hoạt náo


def _so_tron(s):
    if re.fullmatch(r"\d{1,3}(?:[.,]\d{3})+", s):
        return float(re.sub(r"[.,]", "", s))
    return float(s.replace(",", "."))


def _doc_so(m):
    """-> (gia_tri, loai, don_vi): loai 'tien_tr' (đã ra triệu) | 'tron' | 'dem' (có đơn vị đếm)."""
    if m.group("a") is not None:
        a = _so_tron(m.group("a"))
        b = m.group("b")
        if b:
            a = float(f"{int(a)}.{b}")
        return a, "tien_tr", None
    if m.group("c") is not None:
        return _so_tron(m.group("c")) / 1000, "tien_tr", None
    v = _so_tron(m.group("d"))
    u = m.group("u")
    return v, ("dem" if u else "tron"), u


def _tien_tu_so_tron(v):
    """Số trơn -> triệu: >=100.000 là đồng · >=100 là nghìn (1079 = 1,079tr) · <100 là triệu."""
    if v >= 100_000:
        return v / 1_000_000
    if v >= 100:
        return v / 1000
    return v


def doc_bao_cao(text, che_doan=None):
    """Đọc 1 tin nhắn báo cáo. Trả về (items, ghi) — items {key: số}:
    tiền (sk/dm/ca) đơn vị ĐỒNG; c2 lốc; 888 túi; trứng vỉ; heo kg. ghi: list lưu ý (số không dùng được)."""
    nfc = unicodedata.normalize("NFC", text or "").lower()
    t = bo_dau(nfc)
    if len(t) != len(nfc):  # an toàn: phải giữ nguyên độ dài để khớp vị trí
        t = "".join(bo_dau(ch) or " " for ch in nfc)
    kw = []
    da_che = [False] * len(t)
    # che phần tag @tên (LINE cho biết vị trí) — trong tên tag có mã NV, không phải số bán
    for bd, kt in (che_doan or []):
        for i in range(max(bd, 0), min(kt, len(t))):
            da_che[i] = True
    t = "".join(" " if da_che[i] else ch for i, ch in enumerate(t))
    nfc = "".join(" " if da_che[i] else ch for i, ch in enumerate(nfc))
    da_che = [False] * len(t)
    for key, pat in _TU_KHOA:
        for m in re.finditer(pat, t):
            if any(da_che[m.start():m.end()]):
                continue
            kw.append((m.start(), m.end(), key))
            for i in range(m.start(), m.end()):
                da_che[i] = True
    for pat_cd, key_cd in ((_CA_CO_DAU, "ca"), (_NAM_CO_DAU, "nam")):
        for m in pat_cd.finditer(nfc):
            if not any(da_che[m.start():m.end()]):
                kw.append((m.start(), m.end(), key_cd))
                for i in range(m.start(), m.end()):
                    da_che[i] = True
    if not kw:
        return {}, []
    kw.sort()
    # (02/11/2026) che từ khoá bằng "#" (không phải dấu cách): "hmp 1tr c2 2 lốc" trước đây che "c2" thành
    # khoảng trắng -> "1tr    2" bị đọc thành 1tr2 (1,2tr) và C2 mất số
    che = "".join("#" if da_che[i] else ch for i, ch in enumerate(t))
    # che ngày / giờ / "ca 1" để không bị hiểu nhầm là số bán (VD "ngày 1/11", "21h30")
    che = re.sub(r"(?<![\d.,])\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?(?![\d.,])"      # ngày 1/11, 01-11-2026
                 r"|(?<![\d.,])\d{1,2}(?:h\d{0,2}|:\d{2})(?![a-z0-9])"              # 21h30, 21:30, 8h
                 r"|(?<![a-z])(?:ca|lan)\s?\d(?!\d)"                                  # ca 1, lần 2
                 r"|[_\-]\s?\d{6}(?!\d)|(?<!\d)\d{6}(?=\s?[_\-])",                   # mã NV trong tag (-112006, _227216_)
                 lambda m: " " * len(m.group(0)), che)
    so = [(m.start(), m) for m in _SO.finditer(che) if m.group(0).strip()]
    if not so:
        return {}, []
    kieu_kn = kw[0][0] < so[0][0]  # từ khoá đứng trước số -> "đm 1079"; ngược lại "1tr4 đm"
    dung = set()

    def _sau(i):
        bd, kt = kw[i][1], (kw[i + 1][0] if i + 1 < len(kw) else 10 ** 9)
        return [j for j, (p, _m) in enumerate(so) if bd <= p < kt and j not in dung]

    def _truoc(i):
        bd, kt = (kw[i - 1][1] if i > 0 else -1), kw[i][0]
        return [j for j, (p, _m) in enumerate(so) if bd <= p < kt and j not in dung]

    cap = []
    for i in range(len(kw)):
        a, b = (_sau(i), _truoc(i)) if kieu_kn else (_truoc(i), _sau(i))
        chon = (a[0] if kieu_kn else a[-1]) if a else ((b[-1] if kieu_kn else b[0]) if b else None)
        if chon is not None:
            dung.add(chon)
            cap.append((kw[i][2], so[chon][1]))
    items, ghi = {}, []
    for key, m in cap:
        v, loai, u = _doc_so(m)
        don_vi = MUC[key]["don_vi"]
        gt = None
        if don_vi == "tr":
            if loai == "tien_tr":
                gt = v * 1_000_000
            elif loai == "tron":
                gt = _tien_tu_so_tron(v) * 1_000_000
            else:
                ghi.append(f"{'Cá (THS)' if key == 'ca' else MUC[key]['ten']} {fmt_so(v, 'x')} "
                           f"{_DON_VI_HIEN.get(u, u)} – cần báo bằng tiền")
        elif don_vi == "kg":  # heo, thịt, (03/12) dưa leo, mướp, chanh, bí xanh — báo gram thì đổi ra kg
            if loai != "tien_tr":
                gt = v / 1000 if u == "g" else v
            elif key not in ("heo", "thit"):
                ghi.append(f"{MUC[key]['ten']} cần báo theo kg")
        else:  # c2 lốc · 888 túi · trứng vỉ
            if loai == "tien_tr":
                ghi.append(f"{MUC[key]['ten']} cần báo theo {don_vi}")
            elif u == "thung" and key in ("c2", "ng888"):
                gt = v * 4
            elif key == "celano" and u in ("hop", "thung"):
                gt = v / 4 if u == "hop" else v * 12
            elif u == "chai" and key == "c2":
                gt = v / 6
            elif u == "suat" and key in ("snack", "banh"):
                gt = v * (5 if key == "snack" else 2)  # (21/11/2026) 1 suất snack = 5 gói trả tiền, bánh = 2
            else:
                gt = v
        if gt is not None:
            items[key] = items.get(key, 0) + gt
    return items, ghi


_MUC_TIEU_RE = re.compile(r"m[ụu]c\s*ti[êe]u|ch[ỉi]\s*ti[êe]u|(?<!\w)nhận\s*(?:mt|line|ca)(?!\w)")


def la_tin_bao_cao(text, items=None, co_tag=False):
    """(02/11/2026) Chỉ coi là BÁO CÁO BÁN HÀNG khi tin có chữ "bán" / "BC" / "báo cáo" và có số các mục.
    Tin nhắc lại MỤC TIÊU (có chữ "mục tiêu", "chỉ tiêu"...) thì KHÔNG tính — tránh ghi nhầm mục tiêu
    thành số bán như trường hợp Thi ngày 01/11. (co_tag giữ cho tương thích, không còn dùng.)"""
    if not items:
        return False
    t = unicodedata.normalize("NFC", text or "").lower()
    if _MUC_TIEU_RE.search(t):
        return False
    return bool(_TU_BAO_CAO.search(t))


_DOI_KHOA = {"quyt": "quytkg"}  # (14/12/2026) từ khoá dùng chung: chữ "quýt" -> mục đang chạy trong ngày


def loc_theo_phan_line(ngay_str, ten, items):
    """(02/12/2026) anh Quí "đóng khung": CHỈ ghi số của bạn CÓ mục tiêu ngày trong bài phân line của ngày đó,
    và chỉ các mục được giao cho bạn (theo vai trò trong line: thu ngân / fresh; mục chung theo cả 2).
    Áp dụng cho bạn tự báo, báo lúc chưa DK (ghi khi DK) và anh nhập hộ "BC <tên>: ...".
    Trả về (items_ghi, bo, ly_do):
      ly_do None              -> ghi items_ghi; bo = các mục bạn báo mà không được giao (bỏ, không ghi)
      "chua_phan_line"        -> ngày đó chưa có bài phân line (hoặc tháng chưa cài mục tiêu) -> không ghi
      "khong_co_ten"          -> bạn không có trong line thu ngân / fresh (hoặc vai trò không có mục tiêu)
      "khong_muc_nao"         -> có trong line nhưng không mục nào bạn báo là mục được giao"""
    if la_ngay_nghi(ngay_str):
        return {}, list(items), "ngay_nghi"  # (24/12/2026) ngày tạm nghỉ MTKM -> không ghi
    ch = tinh_cua_hang(ngay_str)
    pl = storage.get_phan_line(ngay_str)
    if ch is None or not pl:
        return {}, list(items), "chua_phan_line"
    tb = chia_tung_ban(ch, pl)
    giao = set()
    for vt in ("thu_ngan", "fresh"):
        for n in tb[vt]:
            if n["ten"] == ten:
                giao |= set(n["mt"])
    # (04/12/2026) ngày hoạt náo: bạn có tên ở mục HOẠT NÁO của bài phân line được báo "hoạt náo"
    try:
        import hoat_nao
        if hoat_nao.co_hoat_nao(ngay_str) and ten in hoat_nao.ban_hoat_nao_tu_phan_line(pl):
            giao.add("hoatnao")
    except Exception:
        pass
    if not giao:
        return {}, list(items), "khong_co_ten"
    # (14/12/2026) cùng 1 chữ "quýt": ngày chạy quýt kg (17–19/12) mà bạn không được giao quýt túi -> ghi vào quýt kg
    items = {(_DOI_KHOA[k] if k not in giao and _DOI_KHOA.get(k) in giao else k): v for k, v in items.items()}
    ghi = {k: v for k, v in items.items() if k in giao}
    bo = [k for k in items if k not in giao]
    return ghi, bo, (None if ghi else "khong_muc_nao")


def tra_loi_loc(ten, ngay_str, items_ghi, bo, ly_do, ghi=None, hom_nay=True):
    """Câu bot trả lời sau khi lọc theo phân line."""
    ngay_txt = "hôm nay" if hom_nay else f"ngày {ngay_str[8:10]}/{ngay_str[5:7]}"
    ten_bo = ", ".join(NHAN_NGAN.get(k, k) for k in bo)
    if ly_do == "ngay_nghi":
        return f"{ten}: {tb_ngay_nghi(ngay_str)[2:]} Bạn không cần báo số hôm đó ạ."
    if ly_do == "chua_phan_line":
        return (f"❌ {ten}: {ngay_txt} chưa có bài phân line nên em chưa ghi nhận số này ạ – "
                "có phân line rồi bạn báo lại giúp em nhé.")
    if ly_do == "khong_co_ten":
        return f"❌ {ten}: {ngay_txt} bạn không được phân mục tiêu ngày của shop nên em không ghi nhận số này ạ."
    if ly_do == "khong_muc_nao":
        return (f"❌ {ten}: {ten_bo} không phải mục tiêu ngày được phân cho bạn {ngay_txt} "
                "nên em không ghi nhận ạ.")
    s = tom_tat_bao_cao(ten, items_ghi, ghi)
    if bo:
        s += f"\n❌ Không ghi {ten_bo}: {ngay_txt} bạn không được phân mục tiêu mục này."
    return s


def tom_tat_bao_cao(ten, items, ghi=None):
    phan = []
    for key in dict.fromkeys(MUC_THU_NGAN + MUC_FRESH + ["hoatnao"]):
        if key in items:
            ten_muc = NHAN_NGAN[key]
            v, dv = items[key], MUC[key]["don_vi"]
            # (02/12/2026) tiền dưới 1 triệu ghi "29k" (trước ghi "0,03tr" khó đọc, lệch số bạn báo)
            so = f"{v / 1000:,.0f}k".replace(",", ".") if (dv == "tr" and v < 1_000_000) else fmt_co_don_vi(v, dv)
            phan.append(f"{ten_muc} {so}")
    s = f"✅ {ten}: " + " · ".join(phan)
    if ghi:
        s += "\n⚠ " + " · ".join(ghi)
    return s


# ---------------------------------------------------------------------------
# 4. CHỐT SỐ CUỐI NGÀY
# ---------------------------------------------------------------------------
def _pct(bc, mt):
    if not mt:
        return None
    return min((bc or 0) / mt * 100, 200)


def tinh_chot_so(ngay_str):
    ch = tinh_cua_hang(ngay_str)
    if ch is None:
        return None
    phan_line = storage.get_phan_line(ngay_str)
    tb = chia_tung_ban(ch, phan_line)
    bao_cao = storage.get_bao_cao_ban_hang(ngay_str)
    kq = {"ch": ch, "co_phan_line": bool(phan_line), "fmcg": tb["fmcg"], "bang": {}, "chua_bao": [],
          "bao_vuot": [], "so_bao": 0, "so_nguoi": 0}
    ten_co_muc_tieu = set()
    trong_line = {n["ten"] for vt in ("thu_ngan", "fresh") for n in tb[vt]}
    for vai_tro, ds_muc in (("thu_ngan", ch["thu_ngan"]), ("fresh", ch["fresh"])):
        dong = []
        for n in tb[vai_tro]:
            if ds_muc:  # (23/11/2026) vai trò không còn mục tiêu (Fresh) -> không tính vào "chưa báo"
                ten_co_muc_tieu.add(n["ten"])
            bc = (bao_cao.get(n["ten"]) or {}).get("items") or {}
            bc_vt = {k: bc[k] for k in ds_muc if k in bc}
            pcts = [p for p in (_pct(bc_vt.get(k, 0), n["mt"].get(k)) for k in ds_muc) if p is not None]
            dong.append({"ten": n["ten"], "ca": ca_txt(n["ca"]), "mt": n["mt"], "bc": bc_vt,
                         "da_bao": n["ten"] in bao_cao, "gio": (bao_cao.get(n["ten"]) or {}).get("gio"),
                         "pct": sum(pcts) / len(pcts) if pcts and n["ten"] in bao_cao else None})
        # bạn không có trong phân line vai trò này nhưng có báo mục của vai trò này
        for ten, v in bao_cao.items():
            if any(d["ten"] == ten for d in dong):
                continue
            # (27/11/2026) mục CHUNG (trứng) của bạn đã có trong line vai trò kia -> không lặp thành "ngoài line"
            bc_vt = {k: v["items"][k] for k in ds_muc if k in (v.get("items") or {})
                     and not (k in ch.get("chung", []) and ten in trong_line)}
            if bc_vt:
                dong.append({"ten": ten, "ca": "ngoài line", "mt": {}, "bc": bc_vt, "da_bao": True, "pct": None,
                             "gio": v.get("gio")})
        dong.sort(key=lambda d: (d["pct"] is None, -(d["pct"] or 0)))
        tong_bc = {k: sum((d["bc"].get(k) or 0) for d in dong) for k in ds_muc}
        co_tu_van = {}
        for k in ds_muc:
            pos = ch["muc"][k]["pos"]
            co_tu_van[k] = (tong_bc[k] / pos * 100) if pos else None
            nguoi_bao = [d for d in dong if (d["bc"].get(k) or 0) > 0]
            if pos is not None and nguoi_bao and k not in ch.get("chung", []):
                # chừa sai số làm tròn: tiền 2% (tối thiểu 20.000đ), kg 2% (tối thiểu 0,5kg); đếm cái thì không chừa
                dung_sai = {"tr": max(pos * 0.02, 20_000), "kg": max(pos * 0.02, 0.5)}.get(MUC[k]["don_vi"], 0)
                if tong_bc[k] > pos + dung_sai:
                    mot_minh = [d["ten"] for d in nguoi_bao if d["bc"][k] > pos + dung_sai]
                    kq["bao_vuot"].append({"muc": k, "tong": tong_bc[k], "pos": pos,
                                           "ten": mot_minh or [d["ten"] for d in nguoi_bao],
                                           "chac": bool(mot_minh) or len(nguoi_bao) == 1})
        kq["bang"][vai_tro] = {"dong": dong, "tong_bc": tong_bc, "co_tu_van": co_tu_van}
    # (27/11/2026) mục CHUNG: so tổng báo của CẢ thu ngân + fresh (mỗi bạn tính 1 lần) với POS
    for k in dict.fromkeys(ch["thu_ngan"] + ch["fresh"]):
        pos = ch["muc"][k]["pos"]
        if k not in ch.get("chung", []) or pos is None:
            continue
        bao = {}
        for vt in ("thu_ngan", "fresh"):
            for d in (kq["bang"].get(vt) or {}).get("dong") or []:
                if (d["bc"].get(k) or 0) > 0:
                    bao[d["ten"]] = d["bc"][k]
        tong = sum(bao.values())
        if bao and tong > pos:
            mot_minh = [t for t, v in bao.items() if v > pos]
            kq["bao_vuot"].append({"muc": k, "tong": tong, "pos": pos, "ten": mot_minh or list(bao),
                                   "chac": bool(mot_minh) or len(bao) == 1})
    kq["so_nguoi"] = len(ten_co_muc_tieu)
    kq["chua_bao"] = sorted(t for t in ten_co_muc_tieu if t not in bao_cao)
    kq["so_bao"] = kq["so_nguoi"] - len(kq["chua_bao"])
    kq["nhan_xet"] = _nhan_xet(kq)
    return kq


def tinh_xep_hang(vai_tro, den_ngay, so_ngay=3):
    """(03/11/2026) Lệnh THU NGÂN / FRESH: tổng kết `so_ngay` ngày đã CHỐT SỐ gần nhất.
    % cả kỳ của mỗi bạn = với từng mục: tổng bán ÷ tổng mục tiêu các ngày (tối đa 200%/mục),
    rồi lấy trung bình các mục — cùng cách tính % đạt ngày. Ngày có mục tiêu mà không báo = bán 0."""
    snaps = storage.get_chot_so_gan_nhat(den_ngay, so_ngay)
    thu_tu_muc = MUC_THU_NGAN if vai_tro == "thu_ngan" else MUC_FRESH
    nguoi, co_muc = {}, set()
    for ngay, data in snaps:
        khong = {}  # tên -> [mục] bị BC KHỐNG (chắc chắn là bạn đó) trong ngày
        for b in data.get("bao_vuot") or []:
            if b.get("chac") and b.get("muc") in thu_tu_muc:
                for t in b.get("ten") or []:
                    khong.setdefault(t, []).append(b["muc"])
        for d in data.get(vai_tro) or []:
            mt = {k: v for k, v in (d.get("mt") or {}).items() if v and k in thu_tu_muc}  # bỏ mục đã ngưng (HMP)
            if not mt:  # báo ngoài line (không có mục tiêu) -> không xếp hạng
                continue
            x = nguoi.setdefault(d["ten"], {"ten": d["ten"], "ngay": {}, "mt": {}, "bc": {}, "khong": []})
            # % ngày tính lại chỉ trên các mục còn theo dõi (ngày cũ đã lưu có cả HMP)
            ps_ng = [_pct((((d.get("bc") or {}).get(k)) or 0), v) for k, v in mt.items()]
            ps_ng = [p for p in ps_ng if p is not None]
            x["ngay"][ngay] = {"pct": (sum(ps_ng) / len(ps_ng) if ps_ng else 0) if d.get("da_bao") else 0,
                               "da_bao": bool(d.get("da_bao")),
                               "ca": d.get("ca")}
            for k, v in mt.items():
                co_muc.add(k)
                x["mt"][k] = x["mt"].get(k, 0) + v
                x["bc"][k] = x["bc"].get(k, 0) + (((d.get("bc") or {}).get(k) or 0) if d.get("da_bao") else 0)
            if d["ten"] in khong:
                x["khong"].append((ngay, khong[d["ten"]]))
    for x in nguoi.values():
        x["muc_pct"] = {k: _pct(x["bc"][k], x["mt"][k]) for k in x["mt"]}
        ps = [p for p in x["muc_pct"].values() if p is not None]
        x["pct"] = sum(ps) / len(ps) if ps else 0
        x["chua_bao"] = [ng for ng, v in x["ngay"].items() if not v["da_bao"]]
    ds = sorted(nguoi.values(), key=lambda x: (-x["pct"], x["ten"]))
    return {"vai_tro": vai_tro, "ngays": [ng for ng, _ in snaps], "nguoi": ds,
            "muc": [k for k in thu_tu_muc if k in co_muc], "nhan_xet": _nhan_xet_xep_hang(ds)}


def tinh_tung_ban_ngay(vai_tro, ngay_str):
    """(04/11/2026) Lệnh "THU NGÂN dd/mm" / "FRESH dd/mm": mục tiêu + báo cáo từng bạn của 1 ngày.
    Còn bài phân line ngày đó -> tính lại từ dữ liệu hiện tại (gồm cả báo cáo sửa sau CHỐT SỐ);
    phân line đã bị xoá -> lấy kết quả đã lưu lúc CHỐT SỐ. Không có cả hai -> None."""
    ch = tinh_cua_hang(ngay_str)
    if ch is None:
        return None
    ds_muc = ch[vai_tro]
    if storage.get_phan_line(ngay_str):
        kq = tinh_chot_so(ngay_str)
        bang = kq["bang"][vai_tro]
        bao_vuot = kq["bao_vuot"]
    else:
        snap = dict(storage.get_chot_so_gan_nhat(ngay_str, 1)).get(ngay_str)
        if not snap:
            return None
        dong = []
        for d in snap.get(vai_tro) or []:  # bỏ mục đã ngưng (HMP) và tính lại % đạt
            mt_d = {k: v for k, v in (d.get("mt") or {}).items() if k in ds_muc}
            ps_d = [p for p in (_pct((((d.get("bc") or {}).get(k)) or 0), v) for k, v in mt_d.items() if v) if p is not None]
            dong.append(dict(d, gio=None, mt=mt_d,
                             pct=(sum(ps_d) / len(ps_d) if ps_d else None) if d.get("da_bao") else None))
        tong_bc = {k: sum(((d.get("bc") or {}).get(k) or 0) for d in dong) for k in ds_muc}
        co_tu_van = {k: (tong_bc[k] / ch["muc"][k]["pos"] * 100) if ch["muc"][k]["pos"] else None for k in ds_muc}
        bang = {"dong": dong, "tong_bc": tong_bc, "co_tu_van": co_tu_van}
        bao_vuot = snap.get("bao_vuot") or []
    co_mt = [d for d in bang["dong"] if d.get("mt")]
    return {"ngay": ngay_str, "vai_tro": vai_tro, "ch": ch, "bang": bang,
            "bao_vuot": [b for b in bao_vuot if b.get("muc") in ds_muc],
            "chua_bao": [d["ten"] for d in co_mt if not d.get("da_bao")],
            "so_nguoi": len(co_mt), "so_bao": sum(1 for d in co_mt if d.get("da_bao"))}


def _nhan_xet_xep_hang(ds):
    if not ds:
        return ""
    def _manh_yeu(x, manh):
        if len(x["chua_bao"]) == len(x["ngay"]):
            return " – không báo cáo ngày nào"
        ps = [(p, k) for k, p in x["muc_pct"].items() if p is not None]
        if not ps:
            return ""
        p, k = max(ps) if manh else min(ps)
        return f" – {'mạnh' if manh else 'yếu'} nhất {NHAN_NGAN[k]} {pct_txt(p)}"
    cau = [f"Cao nhất {ds[0]['ten']} {pct_txt(ds[0]['pct'])}" + _manh_yeu(ds[0], True)]
    if len(ds) > 1:
        cau.append(f"thấp nhất {ds[-1]['ten']} {pct_txt(ds[-1]['pct'])}" + _manh_yeu(ds[-1], False))
    chua = [f"{x['ten']} ({len(x['chua_bao'])} ngày)" for x in ds if x["chua_bao"]]
    if chua:
        cau.append("không báo cáo: " + ", ".join(chua))
    khong = [x["ten"] for x in ds if x["khong"]]
    if khong:
        cau.append("có ngày BC KHỐNG: " + ", ".join(khong) + " – % của bạn đó có thể cao hơn thực tế")
    return "; ".join(cau) + "."


def _nhan_xet(kq):
    ch = kq["ch"]
    cau = []
    if ch["co_pos"]:
        tat_ca = list(dict.fromkeys(ch["thu_ngan"] + ch["fresh"]))  # (27/11/2026) trứng chung chỉ đếm 1 lần
        dat = [MUC[k]["ten"] for k in tat_ca if (ch["muc"][k]["pct"] or 0) >= 100]
        thieu = sorted(((ch["muc"][k]["pct"] or 0, k) for k in tat_ca
                        if (ch["muc"][k]["pct"] or 0) < 100))
        s = f"Cửa hàng đạt {len(dat)}/{len(tat_ca)} mục tiêu ngày"
        if thieu:
            s += " – hụt nhiều nhất " + ", ".join(f"{MUC[k]['ten']} {pct_txt(p)}" for p, k in thieu[:2])
        cau.append(s)
    else:
        cau.append("Chưa có file POS hôm nay nên chưa so được mục tiêu ngày cửa hàng")
    nguoi = [d for vt in ("thu_ngan", "fresh") for d in kq["bang"][vt]["dong"] if d["pct"] is not None]
    if nguoi:
        cao = max(nguoi, key=lambda d: d["pct"])
        thap = min(nguoi, key=lambda d: d["pct"])
        cau.append(f"cao nhất {cao['ten']} {pct_txt(cao['pct'])}")
        if len(nguoi) > 1:
            yeu = min(((_pct(thap["bc"].get(k, 0), thap["mt"].get(k)) or 0, k) for k in thap["mt"] if thap["mt"].get(k)),
                      default=None)
            s = f"thấp nhất {thap['ten']} {pct_txt(thap['pct'])}"
            if yeu:
                s += f" (yếu {NHAN_NGAN[yeu[1]]})"
            cau.append(s)
    if kq["bao_vuot"]:
        theo_ten = {}
        nhom = []
        for b in kq["bao_vuot"]:
            if b["chac"]:
                for t in b["ten"]:
                    theo_ten.setdefault(t, []).append(NHAN_NGAN[b["muc"]])
            else:
                nhom.append(NHAN_NGAN[b["muc"]])
        if theo_ten:
            cau.append("BC KHỐNG: " + ", ".join(f"{t} ({', '.join(v)})" for t, v in theo_ten.items()))
        if nhom:
            cau.append("có BC KHỐNG ở " + ", ".join(nhom) + " (tổng báo cao hơn thực tế) – cần kiểm tra lại")
    if kq["chua_bao"]:
        cau.append("chưa báo: " + ", ".join(kq["chua_bao"]))
    s = "; ".join(cau) + "."
    return s[0].upper() + s[1:]
