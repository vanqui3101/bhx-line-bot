"""
mtkm_tracker.py - Tính MỤC TIÊU NGÀY + LŨY KẾ cho thẻ MTKM (bản 01/11/2026).

Thẻ MTKM tháng 11 (chốt với anh Quí 01/11/2026) — 1 bảng gọn, mỗi dòng:
  MT ngày | Hôm nay | % ngày | % tháng
Các dòng:
  Sữa khô · Sữa mát · Kem · Đông lạnh – hàng mát · Tổng ĐMSK   (base T9 × 120% = 471tr)
  Cá + Trứng   (base T10 × 102%; riêng tuần 1 01–07/11 phải chạy nhịp +15%)
  Heo C.P (kg) (base T9 728,7kg × 110%, tính cả da mỡ)
  Nước giặt 888 (túi) (mục tiêu 20 túi/ngày = 600 túi/tháng, từ 02/11/2026)
Kèm phần MỤC TIÊU TỪNG BẠN: đọc bài phân line của ngày, chia MT ngày
  - Thu ngân: sữa khô / sữa mát / kem / đông lạnh / 888
  - Fresh:    cá + trứng / heo C.P
  theo tỉ lệ ca sáng 40% – ca chiều 60%, rồi chia đều cho số bạn trong ca.

Cách tính mục tiêu ngày (dồn phần thiếu sang các ngày sau):
    MT ngày = (Mục tiêu kỳ - Lũy kế đến HẾT HÔM QUA) / Số ngày còn lại (tính cả hôm nay)

Nguồn số liệu: bảng category_reports (mỗi ngày 1 dòng, lưu từ file POS 76
"Doanh thu chi tiết"). Doanh thu = cột "Thành tiền phải thu khách hàng (chưa VAT)".

MUỐN ĐỔI MỤC TIÊU / THÊM THÁNG MỚI: chỉ sửa MUC_TIEU_THANG bên dưới.
"""
import math
from datetime import datetime, timedelta

import storage
from muc_tieu_ngay import MUC_TIEU_THANG as _MTN_THANG  # (29/11/2026) dùng chung số mục tiêu T12
from muc_tieu_ngay import MUC as _MTN_MUC  # (12/12/2026) mã/trường + vai trò các mục rau củ theo mã
from muc_tieu_ngay import la_ngay_nghi as _la_ngay_nghi, tb_ngay_nghi as _tb_ngay_nghi  # (24/12/2026)

_T12 = _MTN_THANG["2026-12"]

# ---------------------------------------------------------------------------
# CẤU HÌNH
# ---------------------------------------------------------------------------
NGANH_SUA_KHO = ["Sữa - Thức uống bổ dưỡng các loại"]
NGANH_SUA_MAT = ["Sản Phẩm Từ Sữa - Bảo Quản Mát"]
NGANH_KEM = ["Kem các loại"]
NGANH_DONG_LANH = ["Thực phẩm đông lạnh - Hàng mát các loại"]
NGANH_THUY_HAI_SAN = ["Thủy hải sản các loại"]
PT_TRUNG = ["Trứng Các Loại"]          # theo cột "Ngành hàng - Phân tích"

# Tỉ lệ chia mục tiêu ngày theo ca (anh Quí chốt 01/11/2026)
TY_LE_CA = {"sang": 0.4, "chieu": 0.6}

# Mỗi dòng: key, ten, nguon (nganh/pt hoặc truong trong payload), don_vi,
#   muc_tieu (cả kỳ), tu/den (kỳ), giai_doan (tuỳ chọn: mục tiêu riêng cho 1
#   đoạn ngày, dùng để tính MT ngày trong đoạn đó), cho (thu_ngan/fresh/None)
MUC_TIEU_THANG = {
    "2026-11": {
        "dong": [
            {"key": "sk", "ten": "Sữa khô", "nganh": NGANH_SUA_KHO, "don_vi": "tr",
             "muc_tieu": 231_864_000, "cho": "thu_ngan"},
            {"key": "sm", "ten": "Sữa mát", "nganh": NGANH_SUA_MAT, "don_vi": "tr",
             "muc_tieu": 104_808_000, "cho": "thu_ngan"},
            {"key": "kem", "ten": "Kem", "nganh": NGANH_KEM, "don_vi": "tr",
             "muc_tieu": 21_060_000, "cho": "thu_ngan"},
            {"key": "dl", "ten": "Đông lạnh", "nganh": NGANH_DONG_LANH, "don_vi": "tr",
             "muc_tieu": 113_268_000, "cho": "thu_ngan"},
            {"key": "dmsk", "ten": "Tổng ĐMSK", "gom": ["sk", "sm", "kem", "dl"], "don_vi": "tr",
             "muc_tieu": 471_000_000, "la_tong": True},
            # (06/11/2026) Bỏ Hóa mỹ phẩm khỏi thẻ MTKM (mục tiêu HMP từng bạn vẫn ở muc_tieu_ngay.py)
            # (06/11/2026) Tách Cá và Trứng thành 2 dòng: Cá tính tiền, Trứng tính vỉ (như mục tiêu từng bạn)
            # (06/11/2026) Cá: doanh thu cá T10 58,31tr x 102% = 59,48tr, bỏ mục tiêu riêng tuần 1.
            # MT ngày = (59,48tr - đã bán tới hết hôm qua) / số ngày còn lại tính cả hôm nay.
            # (23/11/2026) anh Quí: từ 23/11 bỏ Cá + Trứng (đầu tháng sau chạy lại) và bỏ hẳn Heo C.P
            {"key": "ca", "ten": "Cá (THS)", "nganh": NGANH_THUY_HAI_SAN, "don_vi": "tr",
             "muc_tieu": 59_480_000, "cho": "fresh", "ngung_tu": "2026-11-23"},
            # (27/11/2026) anh Quí: chạy lại TRỨNG 28–30/11 — bán HẾT tồn, chung thu ngân + fresh. Mục tiêu = tồn cuối ngày 27/11, thiếu thì dồn. Trước 23/11 giữ mục tiêu tháng cũ.
            {"key": "trung", "ten": "Trứng (vỉ)", "truong": "trung_vi", "don_vi": "vi",
             "muc_tieu": 750, "cho": "chung", "chi_trong_giai_doan": "2026-11-23",
             "san_ngay": 30, "san_tu": "2026-11-28",  # (27/11 19h55) tối thiểu 30 vỉ/ngày
             # (27/11/2026 19h49) anh Quí chốt: CHỈ trứng gà hộp 10 — tồn 19h26 75 hộp, lúc đó đã bán 35
             "giai_doan": [{"tu": "2026-11-28", "den": "2026-11-30", "nhan": "Xả tồn 28–30/11 · min 30 vỉ/ngày · chung TN + fresh",
                            "ten": "Trứng gà hộp 10 (vỉ)", "truong": "trung_ga10.hop",
                            "ton_moc": {"ngay": "2026-11-27", "ton": 75, "da_ban": 35}}]},
            {"key": "heo", "ten": "Heo C.P (kg)", "truong": "heo_cp_kg", "don_vi": "kg",
             "muc_tieu": 801.6, "cho": "fresh", "ngung_tu": "2026-11-23"},
            # (08/11/2026) Nấm: phải đạt 25tr cả tháng, hiện từ 09/11 (lũy kế tính từ 01/11)
            {"key": "nam", "ten": "Nấm", "truong": "nam.doanh_thu", "don_vi": "tr",
             "muc_tieu": 25_000_000, "cho": "thu_ngan", "ap_dung_tu": "2026-11-09"},
            # (02/11/2026) Nhóm đếm số lượng: Celano (sữa lốc, chỉ trong chu kỳ thi đua) · C2 · nước giặt 888
            # (16/11/2026) Tuần 3: thi đua 3 mã sữa Celano CÓ THẠCH (mè đen, đậu xanh, cốm dừa; không tính gạo rang)
            #   mục tiêu 10 lốc/ngày x 7 ngày = 70 lốc (16–22/11), giao thu ngân; thiếu thì dồn ngày sau
            {"key": "celano", "ten": "Celano có thạch (lốc)", "truong": "celano_loc", "don_vi": "loc", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [{"tu": "2026-11-02", "den": "2026-11-08", "muc_tieu": 183, "nhan": "Thi đua 02–08/11"},
                           {"tu": "2026-11-16", "den": "2026-11-22", "muc_tieu": 70, "nhan": "Thi đua 16–22/11"}]},
            # (21/11/2026) Hổ báo: Đại tiệc snack CN 22/11 (100 gói trả tiền) + Bánh M2T1 22–30/11 (180 gói) — giao thu ngân
            {"key": "snack", "ten": "Snack M5T5 (gói)", "truong": "snack_m5t5_goi", "don_vi": "goi", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [{"tu": "2026-11-22", "den": "2026-11-22", "muc_tieu": 100, "nhan": "Đại tiệc CN 22/11 · 20 suất"},
                           {"tu": "2026-11-29", "den": "2026-11-29", "muc_tieu": 135,  # 27 suất theo tồn
                            "nhan": "Đại tiệc CN 29/11 · 27 suất · Oishi 63–75g 12k"}]},
            {"key": "banh", "ten": "Bánh M2T1 (gói)", "truong": "banh_m2t1_goi", "don_vi": "goi", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True, "san_ngay": 30, "san_tu": "2026-11-27",  # (27/11) sàn 30 gói
             "giai_doan": [{"tu": "2026-11-22", "den": "2026-11-30", "muc_tieu": 180, "nhan": "22–30/11 · từ 27/11 tối thiểu 30 gói/ngày"}]},
            # (23/11/2026) Rau lá gói 500g/300g 24–30/11: min 40 gói/ngày (Fresh — chia từng bạn ở thẻ mục tiêu ngày)
            {"key": "rau", "ten": "Rau lá gói 500g/300g (gói)", "truong": "rau_la_goi", "don_vi": "goi", "muc_tieu": 0,
             "chi_trong_giai_doan": True, "mt_ngay_co_dinh": 40,
             "giai_doan": [{"tu": "2026-11-24", "den": "2026-11-30", "muc_tieu": 280, "nhan": "24–30/11 · 40 gói/ngày"}]},
            # (23/11/2026) Tri ân bánh tươi M1T1 thứ 3 24/11: 100 gói trả tiền — giao thu ngân
            {"key": "bt", "ten": "Bánh tươi 1+1 (gói)", "truong": "banh_tuoi_goi", "don_vi": "goi", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [{"tu": "2026-11-24", "den": "2026-11-24", "muc_tieu": 100, "nhan": "Tri ân bánh tươi T3 24/11 · 100 suất"}]},
            # (21/11/2026) Bắp Mỹ (trái) chỉ 21–22/11: cố định 60 trái/ngày — giao thu ngân
            {"key": "bap", "ten": "Bắp Mỹ (trái)", "truong": "bap_my_trai", "don_vi": "trai", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True, "mt_ngay_co_dinh": 60,
             "giai_doan": [{"tu": "2026-11-21", "den": "2026-11-22", "muc_tieu": 120, "nhan": "21–22/11 · 60 trái/ngày"}]},
            # (20/11/2026) Táo cherry hộp 500gr: chạy 21–28/11, tối thiểu 100 hộp (giao thu ngân), mỗi ngày không dưới 12 hộp
            {"key": "tao", "ten": "Táo cherry hộp 500gr (hộp)", "truong": "tao_cherry_hop", "don_vi": "hop", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True, "san_ngay": 14, "san_tu": "2026-11-24",  # (23/11) sàn 14 hộp
             "ngung_tu": "2026-11-28",  # (27/11/2026) anh Quí bỏ táo từ 28/11
             "giai_doan": [{"tu": "2026-11-21", "den": "2026-11-28", "muc_tieu": 100, "nhan": "Chạy 21–28/11 · min 100 hộp"}]},
            # (20/11/2026) C2 đã vượt 900 lốc -> từ 21/11 vẫn giữ sàn 20 lốc/ngày
            {"key": "c2", "ten": "C2 (lốc)", "truong": "c2_loc", "don_vi": "loc", "muc_tieu": 900,
             "san_ngay": 20, "san_tu": "2026-11-21"},
            {"key": "ng888", "ten": "888 (túi)", "truong": "nuoc_giat_888.sl", "don_vi": "tui",
             "muc_tieu": 600, "cho": "thu_ngan",  # (02/11/2026) 20 túi/ngày
             # (27/11/2026) anh Quí: mặc định 15 túi/ngày từ 28/11 (cố định, không dồn)
             "mt_ngay_co_dinh": 15,
             "giai_doan": [{"tu": "2026-11-28", "den": "2026-11-30", "muc_tieu": 45, "nhan": "Từ 28/11 · 15 túi/ngày"}]},
            # (08/11/2026) Thi đua tuần 2: kem đánh răng P/S 2 mã bán hết tồn (18 + 30 = 48 tuýp)
            {"key": "kdr", "ten": "Kem đánh răng P/S", "truong": "kdr_ps_tuyp", "don_vi": "tuyp", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [{"tu": "2026-11-09", "den": "2026-11-15", "muc_tieu": 48, "nhan": "Thi đua 09–15/11"}]},
        ],
    },
    # ======================= THÁNG 12/2026 (anh Quí chốt 29/11) =======================
    # Số mục tiêu lấy chung từ muc_tieu_ngay.MUC_TIEU_THANG["2026-12"] (gốc T11 ở muc_tieu_ngay.T12_GOC)
    "2026-12": {
        "dong": [
            {"key": "ca", "ten": "Cá (THS)", "nganh": NGANH_THUY_HAI_SAN, "don_vi": "tr", "muc_tieu": 0,
             "cho": "fresh", "chi_trong_giai_doan": True,
             "giai_doan": [{"tu": "2026-12-01", "den": "2026-12-14", "muc_tieu": _T12["ca"]["giai_doan"][0]["muc_tieu"],
                            "nhan": "01–14/12 · TB ngày T11 +30%"},
                           # (15/12/2026) 16–31/12: cố định TB ngày T11 (~2,16tr/ngày), không dồn
                           dict(_T12["ca"]["giai_doan"][1], nhan="16–31/12 · TB ngày T11, cố định, không dồn")]},
            # (30/11/2026) thi đua thịt cả ngành: TB 85 kg/ngày (mốc thưởng +10% so T10 = 2.561 kg)
            {"key": "thit", "ten": "Thịt cả ngành (kg)", "truong": "thit_kg", "don_vi": "kg",
             "muc_tieu": _T12["thit"]["muc_tieu"], "cho": "fresh"},
            {"key": "nam", "ten": "Nấm", "truong": "nam.doanh_thu", "don_vi": "tr",
             "muc_tieu": _T12["nam"]["muc_tieu"], "cho": "thu_ngan"},
            {"key": "c2", "ten": "C2 (lốc)", "truong": "c2_loc", "don_vi": "loc",
             "muc_tieu": _T12["c2"]["muc_tieu"], "cho": "thu_ngan", "ngung_tu": "2026-12-01"},  # (30/11) tạm tắt
            # (12/12/2026) anh Quí: phân mục tiêu có mướp hương mà bảng MTKM không có -> thêm đủ các mục rau củ
            #   theo mã (số lấy chung từ muc_tieu_ngay, đổi bên đó thì bảng này tự đổi theo; kg làm tròn lên như thẻ ngày)
            *[{"key": k, "ten": ten, "truong": _MTN_MUC[k]["truong"], "don_vi": dv, "muc_tieu": 0,
               "cho": _MTN_MUC[k]["vai_tro"], "chi_trong_giai_doan": True, "nguyen": True,
               "san_ngay": _T12[k].get("san_ngay"),
               "giai_doan": [dict(g, nhan=nh) for g, nh in zip(_T12[k]["giai_doan"], nhan)]}
              for k, ten, dv, nhan in (
                  ("bido", "Bí đỏ hồ lô (kg)", "kg", ("06/12 · 6 kg", "07–08/12 · 10 kg/ngày")),
                  ("dualuoi", "Dưa lưới ruột cam (kg)", "kg", ("07–08/12 · 20 kg/ngày",)),
                  ("changio", "Chân giò heo Đức (kg)", "kg", ("07–09/12 · 15 kg/ngày", "21–24/12 · lô gói theo hàng về")),
                  ("gamia", "Gà mía Hàn Quốc (con)", "con", ("18–20/12 · lô gói theo hàng về",)),
                  ("lexanh", "Lê xanh (kg)", "kg", ("21–26/12 · theo lệnh hàng về",)),
                  ("dualeo", "Dưa leo (kg)", "kg", ("09–11/12 · theo lệnh hàng về",)),
                  ("muop", "Mướp hương (kg)", "kg", ("12–15/12 · theo lệnh hàng về",)),
                  ("quytkg", "Quýt giống Úc (kg)", "kg", ("17–19/12 · theo hàng về (thùng 9kg)",)),
                  ("chanh", "Chanh không hạt (kg)", "kg", ("16–18/12 · theo lệnh hàng về",)),
                  ("bixanh", "Bí xanh (kg)", "kg", ("23–25/12 · theo lệnh hàng về",)),
              )],
            {"key": "ng888", "ten": "888 (túi)", "truong": "nuoc_giat_888.sl", "don_vi": "tui",
             "muc_tieu": _T12["ng888"]["muc_tieu"], "cho": "thu_ngan",
             # (06/12/2026) từ 07/12 cố định 10 túi/ngày
             "mt_ngay_co_dinh": 10,
             "giai_doan": [{"tu": "2026-12-07", "den": "2026-12-31", "muc_tieu": 250, "nhan": "Từ 07/12 · cố định 10 túi/ngày"}]},
            {"key": "trung", "ten": "Trứng (vỉ)", "truong": "trung_vi", "don_vi": "vi", "muc_tieu": 0,
             "cho": "fresh", "chi_trong_giai_doan": True,  # (30/11) gom hết cho Fresh
             "giai_doan": [{"tu": "2026-12-01", "den": "2026-12-14", "muc_tieu": _T12["trung"]["giai_doan"][0]["muc_tieu"],
                            "nhan": "01–14/12 · TB ngày T11 +30% · giao Fresh"},
                           # (15/12/2026) 16–31/12: cố định TB ngày T11 (27 vỉ/ngày), không dồn
                           dict(_T12["trung"]["giai_doan"][1], nhan="16–21/12 · 27 vỉ/ngày cố định · giao Fresh"),
                           # (21/12/2026) 22–24/12 xả hết tồn trứng các loại (52 vỉ/hộp gồm hàng về) — chia đều, thiếu dồn
                           dict(_T12["trung"]["giai_doan"][2], nhan="22–24/12 · xả hết tồn trứng · xong là bỏ")]},
            {"key": "tao", "ten": "Táo Nam Phi 500g (hộp)", "truong": "tao_nam_phi_hop", "don_vi": "hop", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [dict(_T12["tao"]["giai_doan"][0], nhan="02–07/12 · theo lịch hàng về 10/15 hộp")]},
            # (10/12/2026) quýt giống Úc túi 800g 11–16/12 theo lệnh hàng về
            {"key": "quyt", "ten": "Quýt Úc 800g (túi)", "truong": "rau_x2.1232854000613", "don_vi": "tui", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [dict(_T12["quyt"]["giai_doan"][0], nhan="11–16/12 · theo lệnh hàng về")]},
            # (12/12/2026) bắp Mỹ 19–22/12 (cùng số với phân mục tiêu)
            {"key": "bap", "ten": "Bắp Mỹ (trái)", "truong": _MTN_MUC["bap"]["truong"], "don_vi": "trai", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True, "nguyen": True, "san_ngay": _T12["bap"].get("san_ngay"),
             "giai_doan": [dict(_T12["bap"]["giai_doan"][0], nhan="19–21/12 · theo lệnh hàng về")]},
            {"key": "tkdh", "ten": "Tồn kho dài hạn (sp)", "truong": "tkdh_ban_tong", "don_vi": "sp",
             "muc_tieu": _T12["tkdh"]["muc_tieu"], "cho": "thu_ngan", "ngung_tu": "2026-12-07"},  # (06/12) bỏ từ 07/12
            # (06/12/2026) miến tươi tính riêng với nấm: 20 gói/ngày cố định 07–31/12
            {"key": "mien", "ten": "Miến tươi (gói)", "truong": "mien_tuoi_goi", "don_vi": "goi", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [dict(_T12["mien"]["giai_doan"][0], nhan="07–16/12 · 20 gói/ngày"),
                           # (16/12/2026) bán hết tồn 372 gói trước 30/12 (thiếu dồn)
                           dict(_T12["mien"]["giai_doan"][1], nhan="17–29/12 · xả tồn · 25 gói/ngày"),
                           dict(_T12["mien"]["giai_doan"][2], nhan="30–31/12 · 20 gói/ngày")]},
            {"key": "bt", "ten": "Bánh tươi 1+1 (gói)", "truong": "banh_tuoi_goi", "don_vi": "goi", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [{"tu": "2026-12-01", "den": "2026-12-01", "muc_tieu": 100, "nhan": "Tri ân bánh tươi T3 01/12 · 100 suất"}]},
            # (06/12/2026) Snack CN 06/12 Oishi 12k M5T5: 90% tồn 369 gói -> 166 gói trả tiền
            {"key": "snack", "ten": "Snack M5T5 (gói)", "truong": "snack_m5t5_goi", "don_vi": "goi", "muc_tieu": 0,
             "cho": "thu_ngan", "chi_trong_giai_doan": True,
             "giai_doan": [{"tu": "2026-12-06", "den": "2026-12-06", "muc_tieu": _T12["snack"]["giai_doan"][0]["muc_tieu"],
                            "nhan": "Snack Oishi CN 06/12 · 90% tồn 369 gói"},
                           {"tu": "2026-12-13", "den": "2026-12-13", "muc_tieu": _T12["snack"]["giai_doan"][1]["muc_tieu"],
                            "nhan": "Snack Oishi/Ostar/Swing CN 13/12 · 90% tồn"},
                           {"tu": "2026-12-20", "den": "2026-12-20", "muc_tieu": _T12["snack"]["giai_doan"][2]["muc_tieu"],
                            "nhan": "Snack Oishi/Karamucho CN 20/12 · 90% tồn"}]},
        ],
    },
}


# ---------------------------------------------------------------------------
# HÀM TÍNH
# ---------------------------------------------------------------------------
def _d(s):
    return datetime.strptime(s, "%Y-%m-%d").date()


def _s(d):
    return d.strftime("%Y-%m-%d")


def _chi_gd(dong, ngay):
    """chi_trong_giai_doan: True = chỉ hiện trong giai đoạn; "YYYY-MM-DD" = từ ngày đó mới chỉ hiện trong giai đoạn."""
    v = dong.get("chi_trong_giai_doan")
    if isinstance(v, str):
        return ngay >= _d(v)
    return bool(v)


def _ap_ton_moc(dong, da_luu):
    """(27/11/2026) Giai đoạn xả tồn: mục tiêu = tồn lúc chụp - phần bán thêm sau giờ chụp của ngày chụp."""
    gds = dong.get("giai_doan") or []
    if not any(g.get("ton_moc") for g in gds):
        return dong
    moi = []
    for g in gds:
        tm = g.get("ton_moc")
        if tm:
            p = da_luu.get(tm["ngay"])
            ban = (_gia_tri(p, dict(dong, truong=g.get("truong") or dong.get("truong"))) or 0) if p is not None else 0
            g = dict(g, muc_tieu=max(tm["ton"] - max(ban - tm["da_ban"], 0), 0))
        moi.append(g)
    return dict(dong, giai_doan=moi)


def _gia_tri(payload, dong):
    """Giá trị 1 dòng trong 1 ngày từ payload đã lưu. None nếu payload thiếu dữ liệu cần."""
    if "truong" in dong:
        cur = payload
        for k in dong["truong"].split("."):
            if not isinstance(cur, dict) or k not in cur:
                return None
            cur = cur[k]
        return float(cur or 0)
    tong = 0.0
    if dong.get("nganh"):
        ten_set = {t.lower() for t in dong["nganh"]}
        items = (payload.get("nganh_hang") or {}).get("items") or []
        tong += sum(float(it.get("thanh_tien") or 0) for it in items
                    if str(it.get("ten") or "").lower() in ten_set)
    if dong.get("pt"):
        pt = payload.get("phan_tich")
        if pt is None:
            return None
        ten_set = {t.lower() for t in dong["pt"]}
        tong += sum(float(v or 0) for k, v in pt.items() if str(k).lower() in ten_set)
    return tong


def _mt_ngay(muc_tieu, theo_ngay, tu, den, ngay_bc):
    luy_ke_truoc = sum(v for d, v in theo_ngay.items() if tu <= d < ngay_bc)
    so_ngay_con_lai = (den - ngay_bc).days + 1
    return max(muc_tieu - luy_ke_truoc, 0) / so_ngay_con_lai


def tinh_mtkm(ngay_bc_str):
    """Tính số liệu thẻ MTKM tại ngày báo cáo (ngày của file mới nhất anh nạp).
    Trả về {"ngay", "dong": [...], "tung_ban": [...], "ghi_chu": [...], "ngay_thieu": [...],
            "ngay_thu", "so_ngay_thang", "pct_tien_do"}"""
    ngay_bc = _d(ngay_bc_str)
    cau_hinh = MUC_TIEU_THANG.get(ngay_bc.strftime("%Y-%m"))
    dau_thang = ngay_bc.replace(day=1)
    cuoi_thang = (dau_thang.replace(day=28) + timedelta(days=4))
    cuoi_thang = cuoi_thang - timedelta(days=cuoi_thang.day)
    so_ngay_thang = cuoi_thang.day
    ngay_thu = ngay_bc.day
    ket_qua = {"ngay": ngay_bc_str, "dong": [], "tung_ban": [], "ghi_chu": [], "ngay_thieu": [],
               "ngay_thu": ngay_thu, "so_ngay_thang": so_ngay_thang,
               "pct_tien_do": ngay_thu / so_ngay_thang * 100}
    if not cau_hinh:
        ket_qua["ghi_chu"].append("Chưa cài mục tiêu MTKM cho tháng này")
        return ket_qua
    if _la_ngay_nghi(ngay_bc_str):
        # (24/12/2026) ngày tạm nghỉ MTKM: thẻ trong ngày chỉ ghi "tạm nghỉ"; lũy kế (menu) vẫn tính bình thường
        ket_qua["nghi"] = _tb_ngay_nghi(ngay_bc_str)

    da_luu = storage.get_category_reports_range(_s(dau_thang), _s(ngay_bc))
    theo_ngay = {}     # key -> {date: value}
    thieu = set()
    def _gd_cua(dong):
        return next((g for g in dong.get("giai_doan", []) if _d(g["tu"]) <= ngay_bc <= _d(g["den"])), None)

    ds_dong = [dg for dg in (_ap_ton_moc(x, da_luu) for x in cau_hinh["dong"])
               if not (_chi_gd(dg, ngay_bc) and not _gd_cua(dg))
               and not (dg.get("ap_dung_tu") and ngay_bc < _d(dg["ap_dung_tu"]))
               and not (dg.get("ngung_tu") and ngay_bc >= _d(dg["ngung_tu"]))]  # (23/11/2026) dòng đã ngưng
    # (27/11/2026) giai đoạn đổi trường đếm / tên dòng (Trứng 28–30/11 chỉ đếm trứng gà hộp 10)
    ds_dong = [dict(dg, truong=_gd_cua(dg)["truong"], ten=_gd_cua(dg).get("ten") or dg["ten"])
               if _chi_gd(dg, ngay_bc) and (_gd_cua(dg) or {}).get("truong") else dg for dg in ds_dong]
    for dong in ds_dong:
        if dong.get("la_tong"):
            continue
        theo_ngay[dong["key"]] = {}
        d = _d(_gd_cua(dong)["tu"]) if _chi_gd(dong, ngay_bc) else dau_thang
        while d <= ngay_bc:
            p = da_luu.get(_s(d))
            v = _gia_tri(p, dong) if p is not None else None
            if v is None:
                if d < ngay_bc or p is None:
                    thieu.add(d)
                v = 0.0
            theo_ngay[dong["key"]][d] = v
            d += timedelta(days=1)
    ket_qua["ngay_thieu"] = [x.strftime("%d/%m") for x in sorted(thieu)]

    for dong in ds_dong:
        if dong.get("la_tong"):
            gop = {}
            for kk in dong["gom"]:
                for dd, vv in theo_ngay[kk].items():
                    gop[dd] = gop.get(dd, 0.0) + vv
            tn = gop
        else:
            tn = theo_ngay[dong["key"]]
        # mục tiêu ngày: nếu đang trong 1 giai đoạn riêng (VD tuần 1) thì tính theo giai đoạn đó
        gd = next((g for g in dong.get("giai_doan", []) if _d(g["tu"]) <= ngay_bc <= _d(g["den"])), None)
        tien_do_rieng = None
        if gd:
            mt_ngay = _mt_ngay(gd["muc_tieu"], tn, _d(gd["tu"]), _d(gd["den"]), ngay_bc)
            # (06/11/2026) Giai đoạn đẩy nhanh (Cá tuần 1) đã gần đạt -> MT ngày không thấp hơn nhịp tháng
            # (trước đây Cá 06/11 ra 0,22tr vì tuần 1 chỉ còn thiếu 0,3tr). Thi đua chu kỳ (Celano) giữ nguyên.
            if not _chi_gd(dong, ngay_bc) and dong.get("muc_tieu"):
                mt_ngay = max(mt_ngay, _mt_ngay(dong["muc_tieu"], tn, dau_thang, cuoi_thang, ngay_bc))
            nhan_gd = gd.get("nhan") or f"Tuần 1 ({_d(gd['tu']).strftime('%d')}–{_d(gd['den']).strftime('%d/%m')})"
            if _chi_gd(dong, ngay_bc):
                # thi đua theo chu kỳ: % tính trên mục tiêu chu kỳ, tiến độ theo số ngày của chu kỳ
                so_ngay_gd = (_d(gd["den"]) - _d(gd["tu"])).days + 1
                tien_do_rieng = ((ngay_bc - _d(gd["tu"])).days + 1) / so_ngay_gd * 100
        else:
            mt_ngay = _mt_ngay(dong["muc_tieu"], tn, dau_thang, cuoi_thang, ngay_bc)
            nhan_gd = None
        # (21/11/2026) mục tiêu cố định mỗi ngày trong giai đoạn (Bắp Mỹ 60 trái)
        if gd and (gd.get("mt_ngay_co_dinh") or dong.get("mt_ngay_co_dinh")):
            mt_ngay = gd.get("mt_ngay_co_dinh") or dong["mt_ngay_co_dinh"]  # (12/12/2026) cố định riêng từng giai đoạn (bí đỏ 07–08/12)
        # (29/11/2026) theo lịch hàng về (táo Nam Phi): hàng về hôm nay + phần còn thiếu các ngày trước
        if gd and gd.get("lich_ngay"):
            lich = {_d(k): v for k, v in gd["lich_ngay"].items()}
            can_truoc = sum(v for dd, v in lich.items() if dd < ngay_bc)
            da_ban = sum(v for dd, v in tn.items() if _d(gd["tu"]) <= dd < ngay_bc)
            mt_ngay = lich.get(ngay_bc, 0) + max(can_truoc - da_ban, 0)
        # (20/11/2026) mức sàn mỗi ngày (C2 20 lốc, táo cherry 12 hộp) — (12/12) xét SAU cố định/lịch như thẻ ngày
        if dong.get("san_ngay") and ngay_bc >= _d(dong.get("san_tu") or "2000-01-01"):
            mt_ngay = max(mt_ngay, dong["san_ngay"])
        if dong["don_vi"] in ("tui", "loc", "vi", "tuyp", "hop", "goi", "trai", "sp") or dong.get("nguyen"):
            mt_ngay = math.ceil(mt_ngay - 1e-9)
        hom_nay = tn.get(ngay_bc, 0.0)
        luy_ke = sum(v for dd, v in tn.items() if dd <= ngay_bc)
        ket_qua["dong"].append({
            "key": dong["key"], "ten": dong["ten"], "don_vi": dong["don_vi"],
            "la_tong": dong.get("la_tong", False), "cho": dong.get("cho"),
            "muc_tieu": dong["muc_tieu"], "mt_ngay": mt_ngay, "hom_nay": hom_nay,
            "luy_ke": luy_ke, "nhan_gd": nhan_gd,
            "pct_ngay": (hom_nay / mt_ngay * 100) if mt_ngay else 100.0,
            "pct_thang": ((luy_ke / gd["muc_tieu"] * 100) if (tien_do_rieng is not None and gd["muc_tieu"])
                          else (luy_ke / dong["muc_tieu"] * 100) if dong["muc_tieu"] else 0.0),
            "tien_do_rieng": tien_do_rieng,
        })

    # (01/11/2026) Mục tiêu TỪNG BẠN đã tách sang thẻ riêng (muc_tieu_ngay.py — gửi khi anh đăng
    # phân line + lệnh CHỐT SỐ), thẻ MTKM chỉ còn theo dõi cửa hàng trong ngày.
    return ket_qua


def _ten(uid):
    try:
        return storage.get_ten_ngan_tu_user_id(uid) or "(chưa đăng ký tên)"
    except Exception:
        return "(chưa đăng ký tên)"


def chia_muc_tieu(dong_list, phan_line):
    """Chia MT ngày cho từng bạn theo bài phân line: ca sáng 40% – ca chiều 60%,
    chia đều trong ca. Ca nào không có người thì ca kia nhận 100%.
    Bạn có mặt cả 2 ca được cộng cả 2 phần. Trả về list theo thứ tự:
    thu ngân sáng → thu ngân chiều → fresh sáng → fresh chiều."""
    if not phan_line:
        return []
    ket_qua = []
    for vai_tro, nhan_vt in (("thu_ngan", "Thu ngân"), ("fresh", "Fresh")):
        ds_ca = {ca: list((phan_line.get(ca) or {}).get(f"{vai_tro}_users") or []) for ca in ("sang", "chieu")}
        co_ca = [ca for ca in ("sang", "chieu") if ds_ca[ca]]
        if not co_ca:
            continue
        ty_le = {ca: (TY_LE_CA[ca] if len(co_ca) == 2 else 1.0) for ca in co_ca}
        dong_cua_vt = [d for d in dong_list if d.get("cho") == vai_tro]
        if not dong_cua_vt:
            continue  # (23/11/2026) vai trò không còn mục nào (Fresh từ 23/11) -> không chia
        theo_nguoi = {}   # uid -> {"ca": [...], "mt": {key: value}}
        for ca in co_ca:
            phan = ty_le[ca] / len(ds_ca[ca])
            for uid in ds_ca[ca]:
                ng = theo_nguoi.setdefault(uid, {"ca": [], "mt": {}})
                ng["ca"].append(ca)
                for d in dong_cua_vt:
                    ng["mt"][d["key"]] = ng["mt"].get(d["key"], 0.0) + d["mt_ngay"] * phan
        # Dòng tính theo TÚI (888): chia số nguyên cho đủ đúng MT ngày (phần dư lớn nhất được +1)
        for d in dong_cua_vt:
            if d["don_vi"] != "tui" or not theo_nguoi:
                continue
            tong = int(round(d["mt_ngay"]))
            phan_nguyen = {u: math.floor(ng["mt"][d["key"]] + 1e-9) for u, ng in theo_nguoi.items()}
            con = tong - sum(phan_nguyen.values())
            du = sorted(theo_nguoi, key=lambda u: -(theo_nguoi[u]["mt"][d["key"]] - phan_nguyen[u]))
            for u in du[:max(con, 0)]:
                phan_nguyen[u] += 1
            for u in theo_nguoi:
                theo_nguoi[u]["mt"][d["key"]] = phan_nguyen[u]
        for uid, ng in theo_nguoi.items():
            ca_txt = "cả ngày" if len(ng["ca"]) == 2 else ("sáng" if ng["ca"][0] == "sang" else "chiều")
            ket_qua.append({
                "ten": _ten(uid), "vai_tro": f"{nhan_vt} {ca_txt}", "loai": vai_tro,
                "thu_tu": (0 if vai_tro == "thu_ngan" else 1, 0 if ng["ca"][0] == "sang" else 1),
                "mt": ng["mt"],
            })
    ket_qua.sort(key=lambda x: x["thu_tu"])
    return ket_qua


def _fmt(v, don_vi):
    if don_vi == "tr":
        return f"{v / 1_000_000:.2f}".replace(".", ",") + "tr"
    if don_vi == "kg":
        return f"{v:.1f}".replace(".", ",") + "kg"
    return f"{v:.0f} " + {"loc": "lốc", "vi": "vỉ", "tuyp": "tuýp", "hop": "hộp", "goi": "gói", "trai": "trái", "sp": "sp"}.get(don_vi, "túi")


def tom_tat_text(kq):
    """Bản chữ ngắn gọn (dùng cho tin xác nhận khi nạp file + AI phân tích)."""
    dong = []
    if kq.get("nghi"):  # (24/12/2026) ngày tạm nghỉ MTKM: chỉ báo lũy kế, không có MT ngày
        dong.append(kq["nghi"])
        for s in kq.get("dong", []):
            dong.append(f"{s['ten']}: hôm nay {_fmt(s['hom_nay'], s['don_vi'])} · lũy kế {_fmt(s['luy_ke'], s['don_vi'])}")
        return "\n".join(dong)
    for s in kq.get("dong", []):
        if s.get("tien_do_rieng") is not None:
            dong.append(f"{s['ten']}: hôm nay {_fmt(s['hom_nay'], s['don_vi'])} / MT ngày {_fmt(s['mt_ngay'], s['don_vi'])}"
                        f" ({s['pct_ngay']:.0f}%) · lũy kế chu kỳ {_fmt(s['luy_ke'], s['don_vi'])}")
            continue
        dong.append(
            f"{s['ten']}: hôm nay {_fmt(s['hom_nay'], s['don_vi'])} / MT ngày {_fmt(s['mt_ngay'], s['don_vi'])}"
            f" ({s['pct_ngay']:.0f}%) · lũy kế {_fmt(s['luy_ke'], s['don_vi'])} / {_fmt(s['muc_tieu'], s['don_vi'])}"
            f" ({s['pct_thang']:.1f}%, tiến độ cần {kq['pct_tien_do']:.0f}%)"
        )
    for b in kq.get("tung_ban", []):
        nhan = {"sk": "Sữa khô", "sm": "Sữa mát", "kem": "Kem", "dl": "Đông lạnh",
                "ng888": "888", "ca_trung": "Cá + trứng", "heo": "Heo C.P"}
        mt = " · ".join(f"{nhan.get(k, k)} {_fmt(v, 'tui' if k == 'ng888' else ('kg' if k == 'heo' else 'tr'))}"
                        for k, v in b["mt"].items())
        dong.append(f"- {b['ten']} ({b['vai_tro']}): {mt}")
    for g in kq.get("ghi_chu", []):
        dong.append(g)
    if kq.get("ngay_thieu"):
        dong.append(f"⚠ Chưa có dữ liệu ngày: {', '.join(kq['ngay_thieu'])} (đang tính = 0)")
    return "\n".join(dong)
