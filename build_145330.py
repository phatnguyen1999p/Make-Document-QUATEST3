# -*- coding: utf-8 -*-
"""
build_145330.py — Hồ sơ Q326D145330/3: Quan trắc môi trường lao động 2026 tại Nhà máy Bông Sen – Công ty TNHH
Nestlé Việt Nam (KCN Thăng Long II, Hưng Yên), đơn vị yêu cầu Công ty SGS Việt Nam TNHH. Dựng theo FORM MTLĐ
Biên Hòa (`MTLD/334N2.25DG - KTN Biên Hoà/334 - TBKQ/334-TBKQ (ban in).docx`), cùng khuôn `build_138842.py`.
(Nước thải /1 đầu vào, /2 đầu ra của cùng hồ sơ dựng bằng `HoSo/145330.yaml` — người dùng chốt số 19/12/2026.)

Nguồn (Input\\145330, chép từ Z `2026\\Q326D145330 - SGS - Nestle HY`, chỉ đọc)
-----------------------------------------------------------------------------
- `145330 - BBLM 2.pdf` (BM3030.02 số Q326D145330/1, 6 trang): PYC Q326D145330 ngày 12/11/2026; SGS, 198 Nguyễn Thị
  Minh Khai, phường Xuân Hòa, TP.HCM; địa điểm "Nhà máy Bông Sen – Công ty TNHH Nestlé Việt Nam - Lô đất số P1A, Khu
  công nghiệp Thăng Long II, huyện Mỹ Hào, tỉnh Hưng Yên"; 08h00 25/11/2026 – 17h00 27/11/2026; thiết bị skSATO
  SK-170GT, Climomaster 6501 / 6533-2G, Testo 440 Kit Lux, Extech EMF450, Rion VM-53, Rion NL-53, Temptop PMD 371,
  testo 440 CO2, Kitagawa ASP 1200 + ống phát hiện nhanh; khối lượng: vi khí hậu 78, ánh sáng 92 (90 + 2 vị trí thêm),
  điện từ trường 34, bức xạ nhiệt 5, rung 6, ồn 35, bụi toàn phần 18, hô hấp 15, silic 6, O2 3, CO2 39, CO 3, NO2 4,
  SO2 3, H2S 1, H2O2 3, Cl2 2, HNO3 3, Chloroform 1, Ethanol 3, n-Butanol 3, Ecgonomi 9, OWAS 9.
- Kế hoạch SGS `Jun 2026 - Working Environment Measurement-Plan_BSF.xlsx` (102 vị trí, TT = STT kế hoạch): tên vị trí,
  chỉ tiêu từng vị trí — số vị trí theo chỉ tiêu khớp BBLM.
- Số liệu chép tay (AI chép 17/12/2026): `ThucHien\\_checkpoint\\mtld_chep_tay.tsv` từ "bang chi tieu thuc hien.pdf"
  (bảng chính), "ghi chep 1.pdf" (bổ sung ô trống), "danh gia vi tri lao dong.pdf" (Ecgonomi 27/11/2026).
- Ồn: Rion NL-53 `KQDo On\\Auto_0219…0263` (Leq 1 phút), ghép theo số file trên bảng chỉ tiêu.
- KQTN (PTN Môi trường, ký 14–16/12/2026, µg/mẫu hoặc mg/L): MTTN26023801.01–.07 silic (.07 = 317 µg cao hơn
  .03–.06), MTTN26023822.01–.04 HNO3 (KPH, LOD 1 µg/mẫu), MTTN26023959.01–.03 clorua (298 mg/L; < 1,5 (LOQ); KPH).

Quyết định của người dùng (17/12/2026)
-------------------------------------
- "Báo cáo QTMTLĐ riêng", chỉ tiếng Việt; "Sử dụng form MTLD như của Biên Hòa nha".
- "Ừ dựng luôn đi, bụi thiếu để tô vàng".
- "Quy đổi uT sang A/m" -> từ trường ghi A/m = µT × 10/(4π) (≈ 0,7958), mức ≤ 80 A/m (QCVN 21:2016/BYT); phiếu tính
  toán giữ cột µT đọc trên máy + cột A/m công thức.
- "chỉ tiêu bụi Silic sẽ dùng kết quả từ máy PMD 371, so sánh tỉ lệ bụi Silic có qua % quy định trong QCVN để phân
  định ngưỡng" -> QCVN 02:2019/BYT mục 1.2.1: C silic tự do = C bụi (PMD 371) × % silic tự do / 100; giới hạn TWA
  0,3 mg/m³ (trong bụi toàn phần), 0,1 mg/m³ (trong bụi hô hấp); bụi có ≥ 1 % silic tự do mới là bụi silic (mục 3.3).
  % silic tự do = SiO2 trên mẫu (KQTN Si µg/mẫu trừ blank .07, × 60,08/28,09) / khối lượng bụi trên mẫu. Mẫu:
  TT4→.01, TT5→.02, TT6→.03, TT59→.04, TT64→.05, TT63→.06 (phiếu tay "Silic (ký hiệu mẫu)"), .07 = "Mẫu blank" (KQTN).
- "HNO3 mẫu cuối là blank" -> MTTN26023822.04 = blank; .01 / .02 / .03 = TT21 / TT22 / TT27 theo thứ tự BBLM.

Suy luận của AI (cần người dùng xác nhận — ô tô vàng)
----------------------------------------------------
- Bảng chỉ tiêu thực hiện là bản chính; ghi chép 1 chỉ điền ô bảng chính để trống (tô vàng). Ồn TT13 file 0232, TT15
  file 0230 theo bảng chính (ghi chép 1 ghi 0228 / 0227) — tô vàng.
- Số báo cáo Q326D145330/3 (người dùng chốt 19/12/2026: /1, /2 nước thải, /3 MTLĐ; BBLM MTLĐ ghi số /1). Header + bìa ghi ngày (ngoại lệ QTMTLĐ form riêng, AGENTS mục 2).
- Ngưỡng: vi khí hậu theo form (20 – 34 °C, 40 – 80 %, 0,1 – 1,5 m/s); ánh sáng ≥ 300 lux mọi vị trí (tô vàng ô mức —
  QCVN 22:2016/BYT có mức riêng theo khu vực); ồn ≤ 85 ⁽¹⁾, buồng điều khiển lò hơi ≤ 80 ⁽²⁾; bụi toàn phần ≤ 8,0, hô hấp
  ≤ 4,0 (bụi hữu cơ và vô cơ không có quy định khác); CO2 ≤ 9000 mg/m³; CO / NO2 / SO2 TWA QCVN 03:2019/BYT; STEL
  H2S 15, Cl2 3, HNO3 10, Chloroform 20, Ethanol 3000, n-Butanol 300 (mtld_calc); H2O2 STEL 2 (QĐ 3733, tô vàng);
  điện trường ≤ 5 kV/m (QCVN 21:2016/BYT); từ trường quy đổi A/m, ≤ 80 A/m (người dùng chốt 17/12). Bức xạ nhiệt (chỉ số WBGT, °C), rung (m/s²), O2 (%): chưa có mức -> số đo tô vàng, ô đạt / không đạt "………".
- Bụi: chỉ TT13, 14, 15 có số (ghi chép 1, cột "mg/m³") — tô vàng (đơn vị / chữ chưa chắc); vị trí khác "………".
- Hơi khí lấy mẫu (H2S, Cl2, HNO3, Chloroform, Ethanol, n-Butanol) và bụi silic: KQTN µg/mẫu / mg/L, chưa có thể tích
  lấy mẫu -> "………". Chỉ tiêu đo nhanh KPH (CO, NO2, SO2, H2O2) ghi "KPH" + Ghi chú "KPH: Không phát hiện." (như 138842).
- Tư thế Ecgonomi: phiếu không ghi đứng / ngồi -> "Đứng" (tipping, rework, process controller), tô vàng; OWAS 9 phiếu
  để trống -> "………"; Bảng 2 (ngồi) bỏ; Bảng 3 (đứng) chưa có số -> "………". Trí óc không có trong BBLM -> bỏ mục.
- Form không có bảng cho bức xạ nhiệt, rung, điện từ trường, silic, O2, CO, NO2, SO2, H2O2, H2S, Cl2, HNO3, Chloroform,
  Ethanol, n-Butanol -> thêm bảng chép khuôn bảng CO2 của form (người dùng giao dựng luôn, ghi trong báo cáo cuối).

Chạy
----
    python build_145330.py          # DOCX + XLSX
    python build_145330.py --pdf    # thêm PDF (Word / Excel COM)
"""
from __future__ import annotations

import copy
import csv
import math
import os
import re
import sys
from collections import Counter, OrderedDict
from datetime import date, datetime
from pathlib import Path

import docx
import docx.shared
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__NON_EXISTENT_Z_SYNC__"

from Core.Tools.mtld_form import (clear_row_keep, continue_section, date_line, drop_empty_sections,  # noqa: E402
                                  drop_page_break_before, equipment_row, fit_one_line, keep_heading, remove_between,
                                  tight_gap)
from build_mtld_catlai_2026 import (DOTS, co2_mg, fill_rows, find_total, n2, set_summary_lines,  # noqa: E402
                                    set_text, set_total, unique_cells, vn, vn_int)

SRC = ROOT / "MTLD" / "334N2.25DG - KTN Biên Hoà" / "334 - TBKQ" / "334-TBKQ (ban in).docx"
OUT_DIR = ROOT / "Input" / "145330"
TBKQ_DIR, TH_DIR, PDF_DIR = OUT_DIR / "TBKQ", OUT_DIR / "ThucHien", OUT_DIR / "pdf"
CODE = "Q326D145330"
SO = f"{CODE}/3"     # người dùng chốt 19/12/2026 (trước /1)
TODAY = date.today()
DATES = "từ ngày 25/11/2026 đến ngày 27/11/2026"
TSV = TH_DIR / "_checkpoint" / "mtld_chep_tay.tsv"
NOISE_DIR = OUT_DIR / "KQDo On"

SITE_VN = "Nhà máy Bông Sen – Công ty TNHH Nestlé Việt Nam"
SITE_ADDR = "Lô đất số P1A, Khu công nghiệp Thăng Long II, tỉnh Hưng Yên"   # BBLM ghi "huyện Mỹ Hào" — đã bỏ cấp huyện
CLIENT_VN = "Công ty SGS Việt Nam TNHH"
CLIENT_ADDR = "198 Nguyễn Thị Minh Khai, phường Xuân Hòa, Thành phố Hồ Chí Minh"

LIM_T, LIM_RH, LIM_V, LIM_LUX, LIM_CO2 = (20, 34), (40, 80), (0.1, 1.5), 300, 9000
LIM_RESP, LIM_TSP = 4.0, 8.0
OCT_BANDS = [("63Hz", ["50Hz", "63Hz", "80Hz"]), ("125Hz", ["100Hz", "125Hz", "160Hz"]),
             ("250Hz", ["200Hz", "250Hz", "315Hz"]), ("500Hz", ["400Hz", "500Hz", "630Hz"]),
             ("1kHz", ["800Hz", "1kHz", "1.25kHz"]), ("2kHz", ["1.6kHz", "2kHz", "2.5kHz"]),
             ("4kHz", ["3.15kHz", "4kHz", "5kHz"]), ("8kHz", ["6.3kHz", "8kHz", "10kHz"])]
OCT_LIM = [99, 92, 86, 83, 80, 78, 76, 74]

# ----------------------------------------------------------------------------------------------
# Kế hoạch SGS: TT -> (khu vực, vị trí, chỉ tiêu)
# ----------------------------------------------------------------------------------------------
KHO, SX, QA, ISB, VP = "Kho nhà máy", "Khu vực sản xuất", "QA Lab", "Khu phụ trợ (ISB)", "Văn phòng"
PLAN = {
    1: (KHO, "Charging area", "vkh lux emf"), 2: (KHO, "Văn phòng kho", "vkh lux emf co2"),
    3: (KHO, "Văn phòng Incoming cũ", "vkh lux emf co2"), 4: (KHO, "Cửa Dock 1", "vkh lux tsp resp silic"),
    5: (KHO, "Cửa Dock 2", "vkh lux tsp resp silic"), 6: (KHO, "Cửa Dock 3", "vkh lux tsp resp silic"),
    7: (KHO, "Khu thành phẩm cũ: sát IS", "vkh lux tsp"),
    8: (KHO, "Counter balance - Không tải trong kho", "rung"), 9: (KHO, "Counter balance - Có tải trong kho", "rung"),
    10: (KHO, "Counter balance - Không tải ngoài kho", "rung"), 11: (KHO, "Counter balance - Có tải ngoài kho", "rung"),
    12: (SX, "Blower", "lux on"), 13: (SX, "Tipping kit 6m - khu vực cân kit", "vkh lux on tsp resp co2"),
    14: (SX, "Tipping conveyor KV tipping 3,5m bên ngoài", "vkh lux on tsp resp"),
    15: (SX, "Tipping conveyor KV tipping 3,5m bên trong", "vkh lux on tsp resp co2"),
    16: (SX, "Mcc Powder", "lux emf"), 17: (SX, "Wet process area: Tiếp nguyên liệu", "vkh lux bxn on"),
    18: (SX, "Wet process (nito, palm oil, ….)", "o2"), 19: (SX, "CIP room", "lux on"),
    20: (SX, "Control room", "vkh lux emf co2"), 21: (SX, "Phòng Line lab", "vkh lux co2"),
    22: (SX, "Rework", "vkh lux co2"), 23: (SX, "Mcc Process", "lux emf"), 24: (SX, "IT room", "lux emf"),
    25: (SX, "UPS room", "lux emf"), 26: (SX, "UHT Area: Khu vực máy Homo", "vkh lux bxn on"),
    27: (SX, "UHT Area: khu vực máy UHT", "vkh lux bxn rung on"), 28: (SX, "Phòng chứa Peroxide", "vkh lux on"),
    29: (SX, "Tool cleaning", "vkh lux on"), 30: (SX, "Reel room: bàn làm việc", "vkh lux on"),
    31: (SX, "Khu vực máy fill 3: Vị trí thay giấy", "vkh lux on co2"),
    32: (SX, "Khu vực máy fill 5: Vị trí thay giấy", "vkh lux on co2"),
    33: (SX, "Khu vực máy fill 3: Vị trí cấp nito", "o2"), 34: (SX, "Khu vực máy fill 5: Vị trí cấp nito", "o2"),
    35: (SX, "Khu vực máy fill 3: Bảng điều khiển & bàn test mẫu", "vkh lux emf on"),
    36: (SX, "Khu vực máy fill 5: Bảng điều khiển & bàn test mẫu", "vkh lux emf on"),
    37: (SX, "Packaging line 3: Máy Helix", "vkh lux on"),
    38: (SX, "Packaging line 5: Khu vực điều khiển máy SA30", "vkh lux on"),
    39: (SX, "Packaging line 3: Bàn làm việc nhân viên Nestlé", "vkh lux on"),
    40: (SX, "Packaging line 3: Khu điều khiển máy gia nhiệt máy Cermex", "vkh lux on"),
    41: (SX, "Packaging line 3: Tiếp giấy Cermex", "vkh lux on tsp"),
    42: (SX, "Packaging line 5: Máy Helix", "vkh lux on"),
    43: (SX, "Packaging line 5: Khu vực điều khiển máy SA30", "vkh lux on"),
    44: (SX, "Packaging line 5: Bàn làm việc nhân viên Nestlé", "vkh lux on"),
    45: (SX, "Packaging line 5: Khu điều khiển máy gia nhiệt máy Cermex", "vkh lux on"),
    46: (SX, "Packaging line 5: Tiếp giấy Cermex", "vkh lux on tsp"),
    47: (QA, "General lab: Phòng hóa lý - General", "vkh lux emf co2"),
    48: (QA, "General lab: Media preparation", "vkh lux tsp resp co2"),
    49: (QA, "General lab: Khu vực washing", "vkh lux co2"), 50: (QA, "General lab: Phòng reading room", "vkh lux co2"),
    51: (QA, "General lab: Phòng phân tích", "vkh lux co2"), 52: (QA, "General lab P3: Phòng cutting sample", "vkh lux co2"),
    53: (QA, "General lab P3: Phòng ủ mẫu", "vkh lux co2"), 54: (ISB, "MDB room: khu vực phía trước MSB-1", "lux emf"),
    55: (ISB, "MDB room: khu vực phía sau MSB-1", "lux emf"), 56: (ISB, "Spare part Technical store", "vkh lux"),
    57: (ISB, "Technical store office", "vkh lux emf co2"), 58: (ISB, "TPMS store", "vkh lux"),
    59: (ISB, "Work shop: KV phay bào, hàn cắt", "lux tsp resp silic"), 60: (ISB, "Phòng in 3D", "vkh lux emf tsp resp"),
    61: (ISB, "Boiler house P1: KV phòng điều khiển", "vkh lux emf on co2"), 62: (ISB, "Boiler lab", "vkh lux co2"),
    63: (ISB, "Boiler house: khu vực lưu tro/biomass", "vkh lux on tsp resp silic"),
    64: (ISB, "Boiler house tầng 3 - vị trí check level nước", "vkh lux emf bxn on tsp resp silic co2"),
    65: (ISB, "Compress air: khu vực air compressor", "vkh lux emf rung on"),
    66: (ISB, "Chiller house: khu vực phòng máy chính", "vkh lux emf on"), 67: (ISB, "MCC Chiller", "lux emf"),
    68: (ISB, "Chiller house bên ngoài - giữa phòng bơm", "vkh lux on"), 69: (ISB, "Nhà RO", "vkh lux on"),
    70: (ISB, "Solid waste area: nhà rác không nguy hại", "tsp resp"), 71: (ISB, "Solid waste area: Nhà phế liệu", "tsp resp"),
    73: (ISB, "MCC Nước thải", "lux emf"), 74: (ISB, "Sludge dewatering - tầng 1", "tsp resp"),
    75: (ISB, "WWTP lab", "vkh lux emf"), 76: (ISB, "WWTP store", "vkh lux"), 77: (ISB, "Kho hóa chất sản xuất", "vkh lux"),
    78: (ISB, "Kho hóa chất ENG", "vkh lux"), 79: (VP, "Opening area office: đầu khu vực", "vkh lux emf co2"),
    80: (VP, "Opening area office: giữa khu vực", "vkh lux emf co2"),
    81: (VP, "Opening area office: khu vực máy in", "vkh lux emf co2"), 82: (VP, "Phòng FM", "vkh lux emf co2"),
    83: (VP, "WCO meeting room", "vkh lux"), 84: (VP, "Laundry", "vkh lux tsp resp co2"),
    85: (VP, "Bếp nấu: vị trí nấu", "vkh lux emf bxn on co2"), 86: (VP, "Phòng sơ chế: vị trí sơ chế", "vkh lux on co2"),
    87: (VP, "Locker nam", "vkh lux co2"), 88: (VP, "Locker nữ", "vkh lux co2"), 89: (VP, "Locker nhà thầu", "vkh lux co2"),
    90: (VP, "Kho staff use", "vkh lux"), 91: (VP, "Hành lang từ office đến production office", "on"),
    92: (VP, "Main IT Room", "lux emf"), 93: (VP, "M&I work shop", "vkh lux emf co2"),
    94: (VP, "M&I office", "vkh lux emf co2"), 95: (VP, "E&A office", "vkh lux emf co2"),
    96: (VP, "Security office gate 1", "vkh lux emf co2"), 97: (VP, "Security office gate 2", "vkh lux emf co2"),
    98: (VP, "Bus driver room", "vkh lux co2"), 99: (VP, "First aid Office", "vkh lux co2"),
    100: (VP, "Production Office", "vkh lux emf co2"), 101: (VP, "LLT DOR room", "vkh lux co2"), 102: (VP, "Canteen", "vkh lux"),
    "54b": (QA, "Sensory room", "lux"),   # dòng ghi tay "54 Sense room" — BBLM ánh sáng QA Lab "08 vị trí (+1 vị trí)"
}
POS = sorted(PLAN, key=lambda k: (int(str(k).rstrip("b")), str(k)))
LABEL_HL = {"54b"}                        # tên / khu vực suy luận
CO_POS, NO2_POS, SO2_POS = [60, 63, 64], [60, 63, 64, 81], [60, 63, 64]
H2O2_POS = [28, 29, 47]


POS_OF = {"co": CO_POS, "no2": NO2_POS, "so2": SO2_POS, "h2o2": H2O2_POS}


def name(tt):
    return f"{PLAN[tt][0]} - {PLAN[tt][1]}"


def has(tt, k):
    return k in PLAN[tt][2].split()


# ----------------------------------------------------------------------------------------------
# Số liệu chép tay
# ----------------------------------------------------------------------------------------------
def num(s):
    """'24,7?' -> (24.7, True); '-' / '(trống)' -> (None, False)."""
    s = (s or "").strip()
    m = re.match(r"^(\d+(?:,\d+)?)(\?)?", s)
    if not m:
        return None, False
    return float(m.group(1).replace(",", ".")), bool(m.group(2))


D = {}          # tt -> dict(t, rh, bxn, v, co2, lux, file, unc:set)
for ln in TSV.read_text(encoding="utf-8").splitlines():
    if not ln or ln.startswith("#"):
        continue
    c = ln.split("\t")
    tt = c[0] if c[0] == "54b" else int(c[0])
    rec = {"unc": set(), "note": ""}
    for k, s in zip(("t", "rh", "bxn", "v", "co2", "lux", "file"), (c + [""] * 9)[1:8]):
        if k == "file":
            rec[k] = s.strip() if re.fullmatch(r"\d{4}", s.strip()) else None
            continue
        v, u = num(s)
        rec[k] = v
        if u:
            rec["unc"].add(k)
    D[tt] = rec
D[64]["note"] = "không bật đèn"
# Ô bảng chính để trống -> lấy ghi chép 1 (tô vàng); 24: bảng chính 1559,9 lệch ghi chép 1 305,3 (tô vàng)
for tt, (t, rh, v, lux) in {93: (25.0, 40.5, 0.25, 441.3), 94: (25.0, 42.8, 0.24, 486.1), 95: (24.6, 42.1, 0.12, 480.4)}.items():
    D[tt].update(t=t, rh=rh, v=v, lux=lux)
    D[tt]["unc"] |= {"t", "rh", "v", "lux"}
for tt, lux in {23: 1815.4, 25: 681.2}.items():
    D[tt]["lux"] = lux
    D[tt]["unc"].add("lux")
D[24]["unc"].add("lux")
for tt, co2 in {13: 463, 15: 451, 93: 685, 94: 1041}.items():
    D[tt]["co2"] = co2
    D[tt]["unc"].add("co2")
for tt in (13, 15):
    D[tt]["unc"].add("file")            # ghi chép 1: 0228 / 0227

# Điện từ trường: TT -> (E kV/m, H µT, chưa chắc)
EMF = {1: (0.30, 0.03, "E"), 25: (0, 0.22, "H"), 35: (0, 0.22, ""), 36: (0, 0.12, ""), 47: (0, 0.10, ""),
       57: (0, 0.14, ""), 60: (0, 0.12, ""), 61: (0, 0.03, ""), 64: (0, 0.07, ""), 65: (3, 0.85, ""), 66: (0, 0.14, ""),
       82: (None, 0.04, "E"), 92: (None, 0.07, "E"), 96: (0, 0.05, ""), 97: (0, 0.06, ""), 100: (0, 0.16, ""),
       # ghi chép 1 tr. 6–7 (bảng chính trống) — tô vàng
       20: (3, 0.14, "EH"), 24: (0, 0.34, "EH"), 23: (0, 2.33, "EH"), 16: (3, 0.04, "EH"), 94: (3, 0.01, "EH"),
       93: (3, 0.32, "EH"), 95: (0, 0.02, "EH"), 54: (0, 2.5, "EH"), 67: (0, 1.02, "EH"), 55: (0, 0.59, "EH"),
       73: (0, 0.1, "EH"), 75: (0, 0.02, "EH")}
EMF_NOTE = {82: "E đọc được 22, chưa chắc", 92: "E đọc được '22? 0', chưa chắc", 25: "H ghi chép 1 ghi 0,28"}
RUNG = {8: 0.1937, 9: 0.3789, 10: 0.5771, 11: 0.4462, 27: 0.0893, 65: 0.0842}
O2 = {18: (20.9, True), 33: (20.9, False), 34: (20.9, False)}
DUST = {13: (6.8, 2.5), 14: (41.0, 21.3), 15: (0.9, 0.9)}      # (toàn phần, hô hấp) — ghi chép 1 tr. 10–11
NOISE_FILE = {17: "0219", 19: "0221", 27: "0222", 26: "0223", 12: "0224", 14: "0226", 15: "0230", 13: "0232",
              32: "0233", 36: "0234", 35: "0235", 31: "0236", 30: "0237", 29: "0238", 28: "0239", 37: "0240",
              38: "0241", 40: "0242", 41: "0243", 39: "0244", 42: "0245", 43: "0246", 44: "0247", 45: "0248",
              46: "0249", 85: "0251", 86: "0252", 69: "0253", 61: "0256", 63: "0257", 64: "0259", 65: "0260",
              68: "0261", 66: "0262", 91: "0263"}
def a_m(ut):
    """Từ trường µT -> A/m (H = B / µ0)."""
    return ut * 10 / (4 * math.pi)


NOISE_LIM = {61: (80, "⁽²⁾")}                                    # buồng điều khiển; còn lại 85 ⁽¹⁾

# Hơi khí lấy mẫu / đo nhanh: (khóa, tên bảng, tiêu chuẩn, mức, vị trí, kết quả)
GAS_KPH = "KPH"
SAMPLED = [
    ("h2s", "H2S – STEL", "QCVN 03:2019/BYT", "≤ 15", [49], None),
    ("cl2", "Cl2 – STEL", "QCVN 03:2019/BYT", "≤ 3", [47, 69], None),
    ("hno3", "HNO3 – STEL", "QCVN 01:2025/BYT", "≤ 10", [21, 22, 27], None),
    ("chcl3", "Chloroform – STEL", "QCVN 03:2019/BYT", "≤ 20", [47], None),
    ("etoh", "Ethanol – STEL", "QCVN 03:2019/BYT", "≤ 3000", [29, 47, 51], None),
    ("buoh", "n-Butanol – STEL", "QCVN 03:2019/BYT", "≤ 300", [35, 36, 47], None),
]

POS_OF.update({k: pos for k, _, _, _, pos, _ in SAMPLED})

# Ecgonomi — phiếu đánh giá vị trí lao động 27/11/2026: (nhãn, chiều cao, khoảng cách nhìn, góc nhìn đạt, ô chưa chắc)
ECG_VT = [   # nhãn ngắn như phiếu đánh giá (bảng hẹp — nhãn dài làm Bảng 1 tràn trang)
    (1, "Rework ca sáng"), (2, "Tipping 3,5 m ngoài ca 1"), (3, "Tipping 3,5 m trong ca 1"), (4, "Tipping 6 m ca 1"),
    (5, "Process controller"), (6, "Tipping 3,5 m ngoài ca 2"), (7, "Tipping 3,5 m trong ca 2"), (8, "Tipping 6 m ca 2"),
    (9, "Rework ca chiều")]
B1 = [
    ("VT1 - Rework ca sáng", 92, 45, True, {"h"}),
    ("VT2 - Tipping 3,5 m ngoài ca 1", 77, 70, True, set()),
    ("VT3 - Tipping 3,5 m trong ca 1", 76, 50, True, set()),
    ("VT4 - Tipping 6 m bàn đổ ca 1", 76, 70, True, set()),
    ("VT4 - Xe đẩy nguyên liệu", 40, 50, False, {"lab"}),
    ("VT4 - Nhận nguyên liệu (pallet)", 36, 46, False, set()),
    ("VT5 - Process controller", "50 – 60", 50, True, {"d"}),
    ("VT5 - Nạp bao tại máy", 90, 54, True, set()),
    ("VT6 - Tipping 3,5 m ngoài ca 2", 77, 80, True, {"h"}),
    ("VT7 - Tipping 3,5 m trong ca 2", 79, 70, True, set()),
    ("VT8 - Tipping 6 m bàn đổ ca 2", 76, 70, True, set()),
    ("VT8 - Xe đẩy nguyên liệu", 40, 45, False, set()),
    ("VT8 - Nhận nguyên liệu", 40, 50, False, set()),
    ("VT9 - Rework ca chiều", 92, 50, True, set()),
    ("VT9 - Rework ca chiều (vị trí 2)", 52, None, True, {"lab"}),
]

# ----------------------------------------------------------------------------------------------
# Ồn Rion NL-53
# ----------------------------------------------------------------------------------------------
NOISE = {}


def load_noise():
    for d in sorted(NOISE_DIR.glob("Auto_*")):
        f = next((d / "Auto_Leq").glob("*.rnd"), None)
        if f is None:
            continue
        rows = list(csv.reader(open(f, encoding="latin-1")))
        info = {r[0].strip(): r[1].strip() for r in rows if len(r) > 1}
        hdr = next(r for r in rows if len(r) > 3 and r[1].strip() == "Main")
        leq = next(r for r in rows if r and r[0].strip() == "Leq")
        vals = {h.strip(): v.strip() for h, v in zip(hdr, leq)}
        main = vals.get("Main", "-.-")
        if main in ("-.-", ""):
            lp = next((d / "Auto_Lp_01").glob("*.rnd"))
            lr = [r for r in csv.reader(open(lp, encoding="latin-1")) if r and r[0].strip().isdigit()]
            main = lr[-1][3].strip()
        octv = []
        for _, parts in OCT_BANDS:
            e = sum(10 ** (float(vals[b]) / 10) for b in parts if vals.get(b, "-.-") not in ("-.-", ""))
            octv.append(round(10 * math.log10(e), 1) if e else None)
        NOISE[d.name.split("_")[1]] = dict(start=datetime.strptime(info["Start Time"], "%Y/%m/%d %H:%M:%S"),
                                           leq=float(main), octave=octv, mt=info.get("Measurement Time", ""))


# ----------------------------------------------------------------------------------------------
# Tiện ích
# ----------------------------------------------------------------------------------------------
def R(label, txt, st, hl=False, lab_hl=False):
    """Một dòng kết quả: st = ok | ng | dots | nolim (chưa có mức: số đo tô vàng, ô đánh giá '………')."""
    return dict(label=label, txt=txt, st=st, hl=hl, lab_hl=lab_hl)


def w4(row, i, it):
    cs = unique_cells(row)
    set_text(cs[0], str(i))
    set_text(cs[1], it["label"], hl=it["lab_hl"])
    st, txt = it["st"], it["txt"]
    if st == "dots":
        set_text(cs[2], DOTS, bold=False, hl=True); set_text(cs[3], DOTS, bold=False, hl=True)
    elif st == "nolim":
        set_text(cs[2], txt, bold=False, hl=True); set_text(cs[3], DOTS, bold=False, hl=True)
    elif st == "ok":
        set_text(cs[2], txt, bold=False, hl=it["hl"]); set_text(cs[3], "-", bold=False)
    else:
        set_text(cs[2], "-", bold=False); set_text(cs[3], txt, bold=True, hl=it["hl"])


def stat(items):
    c = Counter(it["st"] for it in items)
    if c["dots"] or c["nolim"]:
        return (len(items), None, None) if not c["ng"] else (len(items), None, c["ng"])
    return (len(items), c["ok"], c["ng"])


def tot_txt(s):
    return [n2(s[1]) if s[1] is not None else DOTS, n2(s[2]) if s[2] is not None else DOTS]


def judge(val, ok, nd=None, fmt=None, unc=False):
    txt = fmt(val) if fmt else vn(val, nd)
    return txt, ("ok" if ok else "ng"), unc


def rewrite_summary(tb, kind, s):
    for r in tb.rows:
        tx = r.cells[0].text
        if tx.startswith("Tổng số mẫu") and "vượt" not in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu {kind}: {n2(s[0])} mẫu")
        elif tx.startswith("Tổng số mẫu") and "vượt" in tx:
            v = n2(s[2]) if s[2] is not None else DOTS
            set_text(unique_cells(r)[0], f"Tổng số mẫu {kind} vượt giới hạn cho phép: {v} mẫu", hl=(v == DOTS))


def add_note(tb, text):
    note = next((r for r in tb.rows if r.cells[0].text.strip().startswith("Ghi chú")), None)
    if note is None:
        return
    p_last = note.cells[0].paragraphs[-1]._p
    p_new = copy.deepcopy(p_last)
    p_last.addnext(p_new)
    runs = p_new.findall(qn("w:r"))
    for r_ in runs[1:]:
        p_new.remove(r_)
    runs[0].find(qn("w:t")).text = text


def drop_note(tb):
    for r in list(tb.rows):
        if r.cells[0].text.strip().startswith("Ghi chú"):
            r._tr.getparent().remove(r._tr)


def clone_table(proto_tbl, anchor_el, d, std, title, limit, items, kind, *, note_a=True, limit_hl=False,
                std_hl=False, kph=False):
    """Bảng 4 cột chép khuôn bảng CO2 của form, chèn sau `anchor_el`; trả (phần tử cuối, thống kê)."""
    gap = d.add_paragraph()._p
    anchor_el.addnext(gap)
    tight_gap(gap)
    tbl = copy.deepcopy(proto_tbl)
    gap.addnext(tbl)
    tb = docx.table.Table(tbl, d._body)
    set_text(unique_cells(tb.rows[0])[0], f"Giới hạn cho phép theo {std}", hl=std_hl)
    set_text(unique_cells(tb.rows[0])[-1], title)
    set_text(unique_cells(tb.rows[1])[-1], limit, hl=limit_hl)
    fill_rows(tb, 3, find_total(tb), items, w4)
    s = stat(items)
    set_total(tb, find_total(tb), tot_txt(s))
    rewrite_summary(tb, kind, s)
    if not note_a and kph:      # STEL: không dùng ghi chú (a) (giới hạn ca làm việc), chỉ giữ chú thích KPH
        note = next(r for r in tb.rows if r.cells[0].text.strip().startswith("Ghi chú"))
        _cell_plain(unique_cells(note)[0], "Ghi chú: KPH: Không phát hiện.")
    elif not note_a:
        drop_note(tb)
    elif kph:
        add_note(tb, "KPH: Không phát hiện.")
    return tbl, s


def _keep_next(tr_or_tbl, rows_slice=slice(None)):
    trs = tr_or_tbl.findall(qn("w:tr"))[rows_slice]
    for tr in trs:
        for p_ in tr.iter(qn("w:p")):
            docx.text.paragraph.Paragraph(p_, None).paragraph_format.keep_with_next = True


def multi_gas(d, anchor_el, p_tbl, p_sum, std, gases, G, *, kph, note_a):
    """Bảng nhiều chất theo khuôn form (T11: 2 chất, T13: 3 chất) + bảng "Tổng hợp kết quả quan trắc" đi kèm."""
    gap = d.add_paragraph()._p
    anchor_el.addnext(gap)
    tight_gap(gap)
    tbl, sm = copy.deepcopy(p_tbl), copy.deepcopy(p_sum)
    gap.addnext(tbl)
    tbl.addnext(sm)
    tb, ts = docx.table.Table(tbl, d._body), docx.table.Table(sm, d._body)
    cs0, cs1 = unique_cells(tb.rows[0]), unique_cells(tb.rows[1])
    _cell_plain(cs0[0], std)
    for k, (key, title, lim, _) in enumerate(gases):
        set_text(cs0[k + 1], title)
        set_text(cs1[k + 1], lim)
    for r in list(tb.rows)[3:]:          # bỏ hàng nhóm khu vực (QT, XD) của form
        tx = {c.text.strip() for c in r.cells}
        if len(tx) == 1 and not r.cells[0].text.strip().lower().startswith("tổng cộng"):
            r._tr.getparent().remove(r._tr)
    pos = [tt for tt in POS if any(tt in G[g[0]] for g in gases)]

    def w(row, i, tt):
        cs = unique_cells(row)
        for np_ in cs[0]._tc.xpath(".//w:numPr"):       # STT đánh số tự động của form chạy nối giữa các bảng
            np_.getparent().remove(np_)
        set_text(cs[0], str(i)); set_text(cs[1], name(tt))
        for k, (key, *_r) in enumerate(gases):
            it = G[key].get(tt)
            a, b = cs[2 + 2 * k], cs[3 + 2 * k]
            if it is None:
                set_text(a, "-", bold=False); set_text(b, "-", bold=False)
            elif it["st"] == "dots":
                set_text(a, DOTS, bold=False, hl=True); set_text(b, DOTS, bold=False, hl=True)
            elif it["st"] == "ok":
                set_text(a, it["txt"], bold=False, hl=it["hl"]); set_text(b, "-", bold=False)
            else:
                set_text(a, "-", bold=False); set_text(b, it["txt"], bold=True, hl=it["hl"])

    fill_rows(tb, 3, find_total(tb), pos, w)
    out, tot = {}, []
    for key, *_r in gases:
        out[key] = stat(list(G[key].values()))
        tot += tot_txt(out[key])
    set_total(tb, find_total(tb), tot)
    rows = list(ts.rows)
    proto = copy.deepcopy(rows[1]._tr)
    note = next(r for r in rows if r.cells[0].text.strip().startswith("Ghi chú"))
    for r in rows[1:]:
        if r._tr is not note._tr:
            r._tr.getparent().remove(r._tr)
    for key, _t, _l, kind in gases:
        s_ = out[key]
        for ln in (f"Tổng số mẫu {kind}: {n2(s_[0])} mẫu",
                   f"Tổng số mẫu {kind} vượt giới hạn cho phép: {n2(s_[2]) if s_[2] is not None else DOTS} mẫu"):
            tr = copy.deepcopy(proto)
            note._tr.addprevious(tr)
            set_text(unique_cells(docx.table._Row(tr, ts))[0], ln, hl=DOTS in ln)
    if note_a and kph:
        add_note(ts, "KPH: Không phát hiện.")
    elif kph:
        _cell_plain(unique_cells(note)[0], "Ghi chú: KPH: Không phát hiện.")
    elif not note_a:
        note._tr.getparent().remove(note._tr)
    _keep_next(tbl, slice(max(find_total(tb) - 1, 3), None))       # dòng cuối + Tổng cộng + bảng tổng hợp liền nhau
    _keep_next(sm, slice(0, -1))
    return sm, out


def para_starting(d, text):
    return next(p for p in d.paragraphs if p.text.strip().startswith(text))


def clone_heading(proto_p, anchor_el, text):
    p = copy.deepcopy(proto_p._p)
    anchor_el.addnext(p)
    set_text(docx.text.paragraph.Paragraph(p, proto_p._parent), text)
    return p


# ----------------------------------------------------------------------------------------------
# Kết quả theo chỉ tiêu
# ----------------------------------------------------------------------------------------------
def build_items():
    I = {}
    # vi khí hậu: tách theo đại lượng, dùng chung bảng 8 cột
    I["vkh"] = [tt for tt in POS if has(tt, "vkh")]
    # ánh sáng
    lx = []
    for tt in POS:
        if not has(tt, "lux"):
            continue
        rec = D.get(tt, {})
        v = rec.get("lux")
        lab = name(tt) + (f" ({rec['note']})" if rec.get("note") else "")
        if v is None:
            lx.append(R(lab, DOTS, "dots", lab_hl=tt in LABEL_HL))
        else:
            ok = round(v) >= LIM_LUX
            lx.append(R(lab, vn_int(v), "ok" if ok else "ng", hl="lux" in rec["unc"], lab_hl=tt in LABEL_HL))
    I["lux"] = lx
    # CO2
    cc = []
    for tt in POS:
        if not has(tt, "co2"):
            continue
        rec = D.get(tt, {})
        v = rec.get("co2")
        if v is None:
            cc.append(R(name(tt), DOTS, "dots"))
        else:
            mg = co2_mg(v)
            cc.append(R(name(tt), vn_int(mg), "ok" if mg <= LIM_CO2 else "ng", hl="co2" in rec["unc"]))
    I["co2"] = cc
    # ồn chung
    nz = []
    for tt in POS:
        if not has(tt, "on"):
            continue
        f = NOISE_FILE.get(tt)
        n = NOISE.get(f) if f else None
        if n is None:
            nz.append((tt, R(name(tt), DOTS, "dots")))
            continue
        lim, mark = NOISE_LIM.get(tt, (85, "⁽¹⁾"))
        nz.append((tt, R(name(tt), vn(n["leq"], 1) + mark, "ok" if n["leq"] <= lim else "ng",
                         hl="file" in D.get(tt, {}).get("unc", set()))))
    I["noise"] = nz
    # bức xạ nhiệt (WBGT), rung, O2: chưa có mức
    I["bxn"] = [R(name(tt), vn(D[tt]["bxn"], 1), "nolim") if D.get(tt, {}).get("bxn") is not None
                else R(name(tt), DOTS, "dots") for tt in POS if has(tt, "bxn")]
    I["rung"] = [R(name(tt), vn(RUNG[tt], 4), "nolim") if tt in RUNG else R(name(tt), DOTS, "dots")
                 for tt in POS if has(tt, "rung")]
    I["o2"] = [R(name(tt), vn(O2[tt][0], 1), "nolim") if tt in O2 else R(name(tt), DOTS, "dots")
               for tt in POS if has(tt, "o2")]
    # điện từ trường
    ee, hh = [], []
    for tt in POS:
        if not has(tt, "emf"):
            continue
        e, h, unc = EMF.get(tt, (None, None, ""))
        ee.append(R(name(tt), DOTS, "dots") if e is None else
                  R(name(tt), vn(e, 2) if e else "0", "ok" if e <= 5 else "ng", hl="E" in unc))
        hh.append(R(name(tt), DOTS, "dots") if h is None else
                  R(name(tt), vn(a_m(h), 2), "ok" if a_m(h) <= 80 else "ng", hl="H" in unc))
    I["emf_e"], I["emf_h"] = ee, hh
    # bụi
    for key, k_i, lim in (("tsp", 0, LIM_TSP), ("resp", 1, LIM_RESP)):
        lst = []
        for tt in POS:
            if not has(tt, key):
                continue
            if tt in DUST:
                v = DUST[tt][k_i]
                lst.append(R(name(tt), vn(v, 1) + ("⁽¹⁾" if key == "tsp" else "⁽¹⁾"), "ok" if v <= lim else "ng", hl=True))
            else:
                lst.append(R(name(tt), DOTS, "dots"))
        I[key] = lst
    I["silic_tp"] = [R(name(tt), DOTS, "dots") for tt in POS if has(tt, "silic")]   # chờ C bụi PMD 371 + % SiO2
    I["silic_hh"] = [R(name(tt), DOTS, "dots") for tt in POS if has(tt, "silic")]
    # đo nhanh KPH
    I["co"] = [R(name(tt), GAS_KPH, "ok") for tt in CO_POS]
    I["no2"] = [R(name(tt), GAS_KPH, "ok") for tt in NO2_POS]
    I["so2"] = [R(name(tt), GAS_KPH, "ok") for tt in SO2_POS]
    I["h2o2"] = [R(name(tt), GAS_KPH, "ok") for tt in H2O2_POS]
    for key, _, _, _, pos, _ in SAMPLED:
        I[key] = [R(name(tt), DOTS, "dots") for tt in pos]
    return I


# ----------------------------------------------------------------------------------------------
# Dựng báo cáo
# ----------------------------------------------------------------------------------------------
def build_tbkq():
    I = build_items()
    d = docx.Document(str(SRC))
    T = list(d.tables)
    body = d.element.body
    stats = OrderedDict()
    today = TODAY.strftime("%d/%m/%Y")

    for s in d.sections:
        for t in s.header.tables:
            for r in t.rows:
                for c in unique_cells(r):
                    if "0334N2.25DG" in c.text:
                        set_text(c, SO)
                    elif c.text.strip() == "30/06/2025":
                        set_text(c, today)

    # bìa
    t0 = T[0]
    cs = unique_cells(t0.rows[6])
    set_text(cs[1], f"Ngày {TODAY.day:02d}")
    set_text(cs[2], f"tháng {TODAY.month:02d}")
    set_text(cs[3], f"năm {TODAY.year}")
    set_text(unique_cells(t0.rows[10])[0], SITE_VN.upper())
    set_text(unique_cells(t0.rows[11])[1], SITE_ADDR, hl=True)
    set_text(unique_cells(t0.rows[13])[0], f"Năm {TODAY.year}")
    cs = unique_cells(T[1].rows[1])
    set_text(cs[0], f"Số: {SO}")
    set_text(cs[1], date_line(TODAY))
    fit_one_line(cs[1])

    # thông tin chung
    t2 = T[2]
    set_text(unique_cells(t2.rows[2])[0], "Địa chỉ: 49 Pasteur, phường Sài Gòn, Thành phố Hồ Chí Minh")
    set_text(unique_cells(t2.rows[4])[0],
             "Do Ông: Nguyễn Xuân Nam làm đại diện đã tiến hành quan trắc môi trường lao động tại:\n"
             f"{SITE_VN}\nĐịa chỉ: {SITE_ADDR}\n"
             f"Theo yêu cầu của {CLIENT_VN} – {CLIENT_ADDR} (hợp đồng số {CODE} ký ngày 12/11/2026)", hl=True)
    set_text(unique_cells(t2.rows[7])[0], f"Thời gian thực hiện\xa0: {DATES}")
    for r in list(t2.rows)[5:7]:
        r._tr.getparent().remove(r._tr)
    rows = list(t2.rows)
    i_hk = next(i for i, r in enumerate(rows) if len(unique_cells(r)) > 3 and unique_cells(r)[1].text.strip() == "Hơi khí độc"
                and "N2.TC" in unique_cells(r)[3].text)
    tr = copy.deepcopy(rows[i_hk]._tr)
    rows[i_hk]._tr.addnext(tr)
    cs = unique_cells(docx.table._Row(tr, t2))
    set_text(cs[1], "Điện từ trường, rung, bức xạ nhiệt", hl=True)
    set_text(cs[3], "N2.TC.03; N2.TC.05; N2.TC.08", hl=True)   # BBLM mục 8, chưa rõ chỉ tiêu ứng với từng quy trình
    rows = list(t2.rows)
    i_tb = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().startswith("Thiết bị đo"))
    i_yt = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().startswith("Thực hiện quan trắc"))
    equip = [   # BBLM mục 7
        ("Vi khí hậu", "Thiết bị đo nhiệt độ, độ ẩm, bức xạ nhiệt skSATO SK-170GT – Japan"),
        ("", "Máy đo tốc độ gió Kanomax Climomaster 6501, đầu đo 6533-2G – Japan"),
        ("Độ sáng", "Máy đo độ sáng Testo 440 Kit Lux – Germany"),
        ("Tiếng ồn", "Thiết bị đo mức âm thanh Rion NL-53 – Japan"),
        ("Rung", "Máy đo độ rung Rion VM-53 – Japan"),
        ("Điện từ trường", "Máy đo điện từ trường Extech EMF450"),
        ("Bụi", "Máy đo bụi Temptop PMD 371 – USA"),
        ("CO2", "Thiết bị đo nồng độ CO2 trong không khí Testo 440 – Germany"),
        ("Hơi khí độc", "Bơm lấy mẫu khí Kitagawa ASP 1200 – Japan"),
        ("", "Bơm hút khí Kitagawa và ống phát hiện nhanh chuyên dụng"),
        ("Ecgonomy", "Dụng cụ đo kích thước, đánh giá Ecgonomi vị trí lao động"),
    ]
    proto = copy.deepcopy(rows[i_tb + 1]._tr)
    anchor = rows[i_yt]._tr
    for r in rows[i_tb + 1:i_yt]:
        r._tr.getparent().remove(r._tr)
    for grp, nm in equip:
        tr = copy.deepcopy(proto)
        anchor.addprevious(tr)
        cs = unique_cells(docx.table._Row(tr, t2))
        set_text(cs[1], grp)
        equipment_row(cs, grp)
        set_text(cs[3], nm)
    for r in t2.rows:
        cs = unique_cells(r)
        if len(cs) < 4 or ":" not in cs[2].text:
            continue
        k = cs[1].text.strip()
        if k == "Yếu tố vi khí hậu":
            set_text(cs[3], "Nhiệt độ, độ ẩm, tốc độ gió, bức xạ nhiệt")
        elif k == "Yếu tố vật lý":
            set_text(cs[3], "Tiếng ồn, ánh sáng, rung, điện từ trường tần số công nghiệp")
        elif k == "Bụi":
            set_text(cs[3], "Bụi toàn phần, bụi hô hấp, bụi chứa silic")
        elif k == "Hơi khí độc":
            set_text(cs[3], "CO2, O2, CO, NO2, SO2, H2O2, H2S, Cl2, HNO3, Chloroform, Ethanol, n-Butanol\n"
                             "Ecgonomy: OWAS, vị trí lao động")

    # vi khí hậu
    t3 = T[3]
    set_text(unique_cells(t3.rows[3])[0], "Trong nhà\nNgày 25/11/2026 – 27/11/2026")
    cnt = Counter()

    def w3(row, i, tt):
        rec = D.get(tt, {"unc": set()})
        cs = unique_cells(row)
        set_text(cs[0], str(i))
        set_text(cs[1], name(tt))
        for key, (lo, hi), nd, ci in (("t", LIM_T, 1, 2), ("rh", LIM_RH, 1, 4), ("v", LIM_V, 2, 6)):
            val = rec.get(key)
            cnt[key + "_n"] += 1
            if val is None:
                cnt[key + "_dots"] += 1
                set_text(cs[ci], DOTS, bold=False, hl=True); set_text(cs[ci + 1], DOTS, bold=False, hl=True)
                continue
            ok = lo <= val <= hi
            cnt[key + ("_ok" if ok else "_ng")] += 1
            h = key in rec["unc"]
            if ok:
                set_text(cs[ci], vn(val, nd), bold=False, hl=h); set_text(cs[ci + 1], "-", bold=False)
            else:
                set_text(cs[ci], "-", bold=False); set_text(cs[ci + 1], vn(val, nd), bold=True, hl=h)

    fill_rows(t3, 4, find_total(t3), I["vkh"], w3)
    for k in ("t", "rh", "v"):
        stats[k] = (cnt[k + "_n"], None if cnt[k + "_dots"] else cnt[k + "_ok"], cnt[k + "_ng"])
    set_total(t3, find_total(t3), tot_txt(stats["t"]) + tot_txt(stats["rh"]) + tot_txt(stats["v"]))
    set_summary_lines(T[4], 1, [
        f"Tổng số mẫu nhiệt độ: {n2(cnt['t_n'])} mẫu",
        f"Tổng số mẫu nhiệt độ vượt giới hạn cho phép: {n2(cnt['t_ng'])} mẫu",
        f"Tổng số mẫu độ ẩm: {n2(cnt['rh_n'])} mẫu",
        f"Tổng số mẫu độ ẩm vượt giới hạn cho phép: {n2(cnt['rh_ng'])} mẫu",
        f"Tổng số mẫu tốc độ gió: {n2(cnt['v_n'])} mẫu",
        f"Tổng số mẫu tốc độ gió vượt giới hạn cho phép: {n2(cnt['v_ng'])} mẫu",
    ])
    # bức xạ nhiệt (WBGT): bảng chép khuôn CO2, đặt sau bảng tổng hợp vi khí hậu
    last, stats["bxn"] = clone_table(T[10]._tbl, T[4]._tbl, d, DOTS, "Chỉ số WBGT (°C)", DOTS, I["bxn"],
                                     "bức xạ nhiệt (WBGT)", note_a=False, limit_hl=True, std_hl=True)

    # ánh sáng
    t5 = T[5]
    set_text(unique_cells(t5.rows[1])[-1], f"≥ {LIM_LUX}", hl=True)
    fill_rows(t5, 3, find_total(t5), I["lux"], w4)
    stats["lux"] = stat(I["lux"])
    set_total(t5, find_total(t5), tot_txt(stats["lux"]))
    n = len(t5.rows)
    set_text(unique_cells(t5.rows[n - 2])[0], f"Tổng số mẫu ánh sáng: {n2(stats['lux'][0])} mẫu")
    set_text(unique_cells(t5.rows[n - 1])[0],
             f"Tổng số mẫu ánh sáng vượt giới hạn cho phép: {n2(stats['lux'][2])} mẫu")

    # ồn chung
    t6 = T[6]
    nz = [it for _, it in I["noise"]]
    fill_rows(t6, 3, find_total(t6), nz, w4)
    stats["noise"] = stat(nz)
    set_total(t6, find_total(t6), tot_txt(stats["noise"]))
    n = len(t6.rows)
    set_text(unique_cells(t6.rows[n - 2])[0], f"Tổng số mẫu độ ồn: {n2(stats['noise'][0])} mẫu")
    set_text(unique_cells(t6.rows[n - 1])[0], f"Tổng số mẫu độ ồn vượt giới hạn cho phép: {n2(stats['noise'][2])} mẫu")

    # ồn dải tần (35 vị trí)
    t7 = T[7]
    c7 = Counter()

    def w7(row, i, tt):
        cs = unique_cells(row)
        set_text(cs[0], str(i))
        set_text(cs[1], name(tt))
        n_ = NOISE.get(NOISE_FILE.get(tt, ""))
        if not n_:
            for c in cs[2:]:
                set_text(c, DOTS, hl=True)
            c7["dots"] += 1
            return
        vals = [n_["leq"]] + n_["octave"]
        bad = False
        hl = "file" in D.get(tt, {}).get("unc", set())
        for c, v, lm in zip(cs[2:], vals, [85] + OCT_LIM):
            over = v is not None and v > lm
            bad = bad or over
            set_text(c, vn(v, 1) if v is not None else "-", bold=over, hl=hl)
        c7["ng" if bad else "ok"] += 1

    oct_pos = [tt for tt, _ in I["noise"]]
    fill_rows(t7, 3, None, oct_pos, w7)
    stats["octave"] = (len(oct_pos), None if c7["dots"] else c7["ok"], c7["ng"])
    set_summary_lines(T[8], 1, [f"Tổng số mẫu độ ồn theo dải tần: {n2(len(oct_pos))} mẫu",
                                f"Tổng số mẫu độ ồn vượt giới hạn cho phép: {n2(c7['ng'])} mẫu"])
    # rung, điện trường, từ trường: sau bảng tổng hợp ồn dải tần
    last = T[8]._tbl
    last, stats["rung"] = clone_table(T[10]._tbl, last, d, "QCVN 27:2016/BYT", "Gia tốc rung trục Z (m/s2)", DOTS,
                                      I["rung"], "rung", note_a=False, limit_hl=True)
    last, stats["emf_e"] = clone_table(T[10]._tbl, last, d, "QCVN 21:2016/BYT", "Cường độ điện trường E (kV/m)", "≤ 5",
                                       I["emf_e"], "cường độ điện trường", note_a=False)
    last, stats["emf_h"] = clone_table(T[10]._tbl, last, d, "QCVN 21:2016/BYT", "Cường độ từ trường H (A/m)",
                                       "≤ 80", I["emf_h"], "cường độ từ trường", note_a=False)

    # bụi: hô hấp (chép bảng toàn phần) + toàn phần (form) + silic
    t9 = T[9]
    t9h = docx.table.Table(copy.deepcopy(t9._tbl), t9._parent)
    t9._tbl.addprevious(t9h._tbl)
    gap = d.add_paragraph()._p
    t9._tbl.addprevious(gap)
    tight_gap(gap)
    set_text(unique_cells(t9h.rows[0])[-1], "Bụi hô hấp (mg/m3)")
    _cell_plain(unique_cells(t9h.rows[1])[-1], "Bụi hữu cơ và vô cơ không có quy định khác ≤ 4,0⁽¹⁾")
    for tb, key, kind in ((t9h, "resp", "bụi hô hấp"), (t9, "tsp", "bụi toàn phần")):
        fill_rows(tb, 3, find_total(tb), I[key], w4)
        stats[key] = stat(I[key])
        set_total(tb, find_total(tb), tot_txt(stats[key]))
        rewrite_summary(tb, kind, stats[key])
    proto_h = para_starting(d, "Bụi không chứa Silic")
    h_el = clone_heading(proto_h, t9._tbl, "Bụi chứa Silic")
    # QCVN 02:2019/BYT mục 1.2.1: C silic tự do = C bụi × % silic tự do / 100 (người dùng chốt 17/12/2026)
    last, stats["silic_tp"] = clone_table(T[10]._tbl, h_el, d, "QCVN 02:2019/BYT (a)",
                                          "Silic tự do trong bụi toàn phần (mg/m3)", "≤ 0,3", I["silic_tp"],
                                          "silic tự do trong bụi toàn phần")
    last, stats["silic_hh"] = clone_table(T[10]._tbl, last, d, "QCVN 02:2019/BYT (a)",
                                          "Silic tự do trong bụi hô hấp (mg/m3)", "≤ 0,1", I["silic_hh"],
                                          "silic tự do trong bụi hô hấp")
    # gap thừa ngay sau tiêu đề silic
    g = h_el.getnext()
    if g is not None and g.tag == qn("w:p") and not "".join(g.itertext()).strip():
        g.getparent().remove(g)
    # bảng silic nhỏ (6 vị trí): tiêu đề mục + cả bảng liền một trang (không để 1 dòng lẻ cuối trang trước)
    docx.text.paragraph.Paragraph(h_el, None).paragraph_format.keep_with_next = True
    t_si = h_el.getnext()
    if t_si is not None and t_si.tag == qn("w:tbl"):
        _keep_next(t_si)

    # CO2
    t10 = T[10]
    fill_rows(t10, 3, find_total(t10), I["co2"], w4)
    stats["co2"] = stat(I["co2"])
    set_total(t10, find_total(t10), tot_txt(stats["co2"]))
    rewrite_summary(t10, "CO2", stats["co2"])
    # bỏ các bảng HKĐ / vi sinh / kim loại của form, thêm bảng theo hồ sơ
    P11, P12, P13, P14 = (copy.deepcopy(T[k]._tbl) for k in (11, 12, 13, 14))   # bảng nhiều chất của form
    STEL_STD = T[11].rows[0].cells[0].text
    remove_between(body, T[11]._tbl, T[31]._tbl)
    last = t10._tbl
    G = {k: dict(zip(POS_OF[k], I[k])) for k in POS_OF}
    last, stats["o2"] = clone_table(t10._tbl, last, d, DOTS, "O2 (%)", DOTS, I["o2"], "O2", note_a=False,
                                    limit_hl=True, std_hl=True)
    last, st_ = multi_gas(d, last, P13, P14, "Giới hạn cho phép \ntheo QCVN 03:2019/BYT (a)",
                          [("co", "CO (mg/m3)", "≤ 20", "CO"), ("no2", "NO2 (mg/m3)", "≤ 5", "NO2"),
                           ("so2", "SO2 (mg/m3)", "≤ 5", "SO2")], G, kph=True, note_a=True)
    stats.update(st_)
    last, stats["h2o2"] = clone_table(t10._tbl, last, d, "QĐ 3733/2002/QĐ-BYT", "H2O2 – STEL (mg/m3)", "≤ 2",
                                      I["h2o2"], "H2O2", kph=True, note_a=False, limit_hl=True)
    last, st_ = multi_gas(d, last, P13, P14, STEL_STD,
                          [("h2s", "H2S (mg/m3)", "≤ 15", "Hơi H2S"), ("cl2", "Cl2 (mg/m3)", "≤ 3", "Hơi Cl2"),
                           ("chcl3", "Chloroform (mg/m3)", "≤ 20", "Hơi Chloroform")], G, kph=False, note_a=False)
    stats.update(st_)
    last, stats["hno3"] = clone_table(t10._tbl, last, d, "QCVN 01:2025/BYT", "HNO3 – STEL (mg/m3)", "≤ 10",
                                      I["hno3"], "HNO3", note_a=False)
    last, st_ = multi_gas(d, last, P11, P12, STEL_STD,
                          [("etoh", "Ethanol (mg/m3)", "≤ 3000", "Hơi Ethanol"),
                           ("buoh", "n-Butanol (mg/m3)", "≤ 300", "Hơi n-Butanol")], G, kph=False, note_a=False)
    stats.update(st_)
    drop_empty_sections(body)

    # Ecgonomy: OWAS 9 vị trí (phiếu OWAS để trống -> "………")
    T = list(d.tables)
    owas = [t for t in T if t.rows[0].cells[0].text.startswith("VỊ TRÍ ĐÁNH GIÁ")]
    proto_tbl = copy.deepcopy(owas[0]._tbl)
    sep = owas[0]._tbl.getnext()
    proto_sep = copy.deepcopy(sep) if sep is not None and sep.tag == qn("w:p") else None
    marker = d.add_paragraph()._p
    owas[0]._tbl.addprevious(marker)
    for t in owas:
        nx = t._tbl.getnext()
        if nx is not None and nx.tag == qn("w:p") and not "".join(nx.itertext()).strip() and not nx.xpath(".//w:sectPr"):
            nx.getparent().remove(nx)
        t._tbl.getparent().remove(t._tbl)
    for vt, lab in ECG_VT:
        tr_ = copy.deepcopy(proto_tbl)
        marker.addprevious(tr_)
        if proto_sep is not None and vt != ECG_VT[-1][0]:
            marker.addprevious(copy.deepcopy(proto_sep))
        tb = docx.table.Table(tr_, d._body)
        set_text(tb.cell(1, 0), f"VT{vt} – Khu vực {lab}")
        for row_i in (2, 7, 11, 19):
            set_text(tb.cell(row_i, 4), DOTS, hl=True)
        set_text(tb.cell(1, 5), DOTS, hl=True)
        cs = unique_cells(tb.rows[23])
        set_text(cs[0], DOTS, hl=True); set_text(cs[-1], DOTS, hl=True)
        c_img = tb.cell(1, 1)
        for dr in c_img._tc.xpath(".//w:drawing"):
            r_ = dr.getparent(); r_.getparent().remove(r_)
        set_text(c_img, DOTS, hl=True)
    marker.getparent().remove(marker)
    stats["owas"] = (len(ECG_VT), None, None)

    T = list(d.tables)
    b1 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 1")
    b2 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 2")
    b3 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 3")
    c1 = Counter()

    def wb1(row, i, e):
        lab, h, dist, ang, unc = e
        cs = unique_cells(row)
        set_text(cs[0], str(i)); set_text(cs[1], lab, hl="lab" in unc); set_text(cs[2], "Đứng", hl=True)
        h_ok = (72 <= h <= 99) if isinstance(h, (int, float)) else False
        for val, ok, ci, key in ((h, h_ok, 3, "h"), (dist, dist is not None and 25 <= dist <= 50, 5, "d")):
            if val is None:
                c1[key + "dots"] += 1
                set_text(cs[ci], DOTS, hl=True); set_text(cs[ci + 1], DOTS, hl=True)
                continue
            c1[key + ("ok" if ok else "ng")] += 1
            set_text(cs[ci], str(val) if ok else "", bold=False, hl=key in unc and ok)
            set_text(cs[ci + 1], "" if ok else str(val), bold=not ok, hl=key in unc and not ok)
        c1["gok" if ang else "gng"] += 1
        set_text(cs[7], "Đ" if ang else ""); set_text(cs[8], "" if ang else "KĐ", bold=not ang)

    fill_rows(b1, 5, find_total(b1), B1, wb1)
    set_total(b1, find_total(b1), [n2(c1["hok"]), n2(c1["hng"]),
                                   DOTS if c1["ddots"] else n2(c1["dok"]), n2(c1["dng"]), n2(c1["gok"]), n2(c1["gng"])])
    # Bảng 2 (ngồi): không có vị trí ngồi -> bỏ; Bảng 3 (đứng): chưa có số đo
    nx = b2._tbl.getnext()                # đoạn trống của Bảng 2 (giữ 1 đoạn ngăn Bảng 1 / Bảng 3)
    while nx is not None and nx.tag == qn("w:p") and not "".join(nx.itertext()).strip() and not nx.xpath(".//w:sectPr"):
        nn = nx.getnext(); nx.getparent().remove(nx); nx = nn
    b2._tbl.getparent().remove(b2._tbl)

    def wb3(row, i, e):
        vt, lab = e
        cs = unique_cells(row)
        set_text(cs[0], str(i)); set_text(cs[1], f"VT{vt} - {lab}"); set_text(cs[2], "Đứng", hl=True)
        for ci in range(3, 9):
            set_text(cs[ci], DOTS, hl=True)

    fill_rows(b3, 5, find_total(b3), ECG_VT, wb3)
    set_total(b3, find_total(b3), [DOTS] * 6)
    n_b1 = len(B1) * 3
    stats["ecg"] = (len(ECG_VT) + n_b1 + len(ECG_VT) * 3, None, None)

    from Core.Styling.elements import is_blank_paragraph
    for p_ in list(d.paragraphs):
        if p_.text.strip().startswith(("Đánh giá vị trí lao động", "Đánh giá gánh nặng lao động trí óc")):
            prev = p_._p.getprevious()
            while prev is not None and prev.tag == qn("w:p") and not prev.xpath(".//w:sectPr") and is_blank_paragraph(prev):
                pp = prev.getprevious(); prev.getparent().remove(prev); prev = pp
    # trí óc: không có trong BBLM -> bỏ tiêu đề + bảng
    for t in list(d.tables):
        if t.rows[0].cells[0].text.strip() == "STT" and "Tên nhân viên" in t.rows[0].cells[2].text:
            t._tbl.getparent().remove(t._tbl)
    p_to = para_starting(d, "Đánh giá gánh nặng lao động trí óc")
    p_to._p.getparent().remove(p_to._p)
    drop_empty_sections(body)            # section ngang của mục trí óc chỉ còn đoạn trống

    # tổng hợp
    T = list(d.tables)
    sm = next(t for t in T if t.rows[0].cells[0].text.startswith("TỔNG HỢP KẾT QUẢ"))
    rows = list(sm.rows)
    p_simple, p_grp, p_sub = (copy.deepcopy(rows[i]._tr) for i in (3, 9, 10))
    p_dhdr, p_dsub = copy.deepcopy(rows[7]._tr), copy.deepcopy(rows[8]._tr)
    tot_i = find_total(sm)
    anchor = rows[tot_i]._tr
    for r in rows[3:tot_i]:
        r._tr.getparent().remove(r._tr)

    def add(proto_, vals):
        tr = copy.deepcopy(proto_)
        anchor.addprevious(tr)
        cs = unique_cells(docx.table._Row(tr, sm))
        for c, v in zip(cs, vals):
            set_text(c, v, hl=(v == DOTS))
        return cs

    def f3(s):
        return [n2(s[0]), n2(s[1]) if s[1] is not None else DOTS, n2(s[2]) if s[2] is not None else DOTS]

    k = 0
    for key, nm in (("t", "Nhiệt độ"), ("rh", "Độ ẩm"), ("v", "Tốc độ gió"), ("bxn", "Bức xạ nhiệt (WBGT)"),
                    ("lux", "Ánh sáng")):
        k += 1
        add(p_simple, [str(k), nm] + f3(stats[key]))
    k += 1
    add(p_grp, [str(k), "Ồn", "", "", ""])
    add(p_sub, ["", "–  Ồn chung"] + f3(stats["noise"]))
    add(p_sub, ["", "–  Ồn dải tần"] + f3(stats["octave"]))
    k += 1
    add(p_simple, [str(k), "Rung"] + f3(stats["rung"]))
    k += 1
    add(p_grp, [str(k), "Điện từ trường tần số công nghiệp", "", "", ""])
    add(p_sub, ["", "–  Cường độ điện trường"] + f3(stats["emf_e"]))
    add(p_sub, ["", "–  Cường độ từ trường"] + f3(stats["emf_h"]))
    k += 1
    cs = add(p_dhdr, [str(k), "Bụi"])
    for kind, key in (("–  Bụi hô hấp", "resp"), ("–  Bụi toàn phần", "tsp")):
        n_, ok_, ng_ = f3(stats[key])
        add(p_dsub, ["", kind, "-", n_, "-", ok_, ng_, "-"])
    for kind, key in (("–  Silic tự do / bụi toàn phần", "silic_tp"), ("–  Silic tự do / bụi hô hấp", "silic_hh")):
        n_, ok_, ng_ = f3(stats[key])
        add(p_dsub, ["", kind, n_, "-", ok_, "-", "-", ng_])
    k += 1
    add(p_grp, [str(k), "Hơi khí độc", "", "", ""])
    for key, nm in (("co2", "CO2"), ("o2", "O2"), ("co", "CO"), ("no2", "NO2"), ("so2", "SO2"), ("h2o2", "Hơi H2O2"),
                    ("h2s", "Hơi H2S"), ("cl2", "Hơi Cl2"), ("hno3", "Hơi HNO3"), ("chcl3", "Hơi Chloroform"),
                    ("etoh", "Hơi Ethanol"), ("buoh", "Hơi n-Butanol")):
        add(p_sub, ["", nm] + f3(stats[key]))
    k += 1
    add(p_simple, [str(k), "Ecgonomy"] + f3(stats["ecg"]))
    total_n = sum(v[0] for kk, v in stats.items() if kk not in ("owas",))
    cs = unique_cells(sm.rows[find_total(sm)])
    for c, v in zip(cs[-3:], [n2(total_n), DOTS, DOTS]):
        set_text(c, v, hl=(v == DOTS))
    stats["total"] = (total_n, None, None)

    # khuyến nghị: viết sau khi đủ kết quả
    kn = next(t for t in T if t.rows[0].cells[0].text.startswith("KHUYẾN NGHỊ"))
    for r in list(kn.rows)[1:6]:
        cs = unique_cells(r)
        head = cs[0].text.split("\n")[0]
        set_text(cs[0], f"{head}\n{DOTS} (viết sau khi có đủ kết quả bụi, hơi khí độc, Ecgonomy)", hl=True)

    for h in ("Tiếng ồn chung", "BỤI CÁC LOẠI", "Bụi không chứa Silic", "Bụi chứa Silic", "HƠI KHÍ ĐỘC", "Ánh sáng",
              "CÁC YẾU TỐ VẬT LÝ", "Đánh giá vị trí lao động", "Đánh giá nhanh tư thế", "KẾT QUẢ ĐÁNH GIÁ YẾU TỐ",
              "Tiếng ồn dải tần"):
        keep_heading(d, h)
    continue_section(d, "KẾT QUẢ ĐÁNH GIÁ YẾU TỐ TÂM SINH LÝ")
    # thông tin chung (11 thiết bị, 6 nhóm phương pháp) tràn sang trang 3 -> vi khí hậu chạy tiếp, không sang trang mới
    continue_section(d, "CÁC YẾU TỐ VI KHÍ HẬU")
    for t in d.tables:
        if len(t.rows) > 12 and "Silic tự do" not in t.rows[0].cells[-1].text:   # bảng silic 6 vị trí giữ liền
            clear_row_keep(t, 3, -2)
    # 2 dòng cuối + Tổng cộng + dòng tổng hợp / Ghi chú cùng trang (AGENTS mục 3) — tránh trang sau chỉ còn tiêu đề lặp
    for t in d.tables:
        try:
            ti = find_total(t)
        except Exception:
            ti = None
        if ti is None or ti < 4:
            continue
        trs = t._tbl.findall(qn("w:tr"))
        for tr in trs[(max(ti - 1, 3) if len(trs) <= 12 else max(ti - 2, 3)):len(trs) - 1]:
            for p_ in tr.iter(qn("w:p")):
                docx.text.paragraph.Paragraph(p_, None).paragraph_format.keep_with_next = True
    from build_138842 import owas_one_page   # mỗi bảng OWAS trọn 1 trang (người dùng 17/12/2026, hồ sơ 138842)
    owas_one_page(d)
    drop_page_break_before(d, "TÀI LIỆU THAM KHẢO")

    TBKQ_DIR.mkdir(parents=True, exist_ok=True)
    out = TBKQ_DIR / f"TBKQ - viet - 3 - mtld - {CODE}.docx"
    d.save(str(out))
    return out, stats


def _cell_plain(cell, text, hl=False):
    tc = cell._tc
    first_p = next(iter(tc.iter(qn("w:p"))))
    proto = copy.deepcopy(first_p)
    r_tpl = next(iter(proto.iter(qn("w:r"))), None)          # chỉ giữ pPr + 1 run mẫu (bỏ ins / smartTag sót chữ)
    r_tpl = copy.deepcopy(r_tpl) if r_tpl is not None else None
    for ch in list(proto):
        if ch.tag != qn("w:pPr"):
            proto.remove(ch)
    if r_tpl is not None:
        for ch in list(r_tpl):
            if ch.tag != qn("w:rPr"):
                r_tpl.remove(ch)
        proto.append(r_tpl)
    for ch in list(tc):
        if ch.tag != qn("w:tcPr"):
            tc.remove(ch)
    tc.append(proto)
    set_text(cell, text, hl=hl)


# ----------------------------------------------------------------------------------------------
# Phiếu tính toán (số liệu chép tay + công thức)
# ----------------------------------------------------------------------------------------------
def build_xlsx():
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from Core.Tools.excel_borders import thin_outside_borders
    from Core.Tools.excel_layout import spread_workbook_a4

    wb = openpyxl.Workbook()
    yl = PatternFill("solid", fgColor="FFFF00")
    ws = wb.active
    ws.title = "Do truc tiep"
    ws.append([f"Số: {SO}", "", "", "KẾT QUẢ ĐO TRỰC TIẾP MÔI TRƯỜNG LAO ĐỘNG", "", "", "", "", "", "", "", "",
               "", "", "Ngày 25/11/2026 – 27/11/2026"])
    ws.append(["TT", "Khu vực", "Vị trí", "t (°C)", "RH (%)", "WBGT (°C)", "Gió (m/s)", "Ánh sáng (Lux)",
               "Ồn - số file", "Ồn Leq (dBA)", "CO2 (ppm)", "CO2 (mg/m3)", "E (kV/m)", "H (µT)", "H (A/m)", "Rung Z (m/s2)",
               "O2 (%)", "Bụi toàn phần (mg/m3)", "Bụi hô hấp (mg/m3)", "Chỉ tiêu theo kế hoạch", "Ghi chú"])
    col = {"t": 4, "rh": 5, "bxn": 6, "v": 7, "lux": 8, "file": 9, "co2": 11}
    for tt in POS:
        rec = D.get(tt, {"unc": set(), "note": ""})
        r = ws.max_row + 1
        f = NOISE_FILE.get(tt)
        e, h, unc = EMF.get(tt, (None, None, ""))
        ws.append([str(tt), PLAN[tt][0], PLAN[tt][1], rec.get("t"), rec.get("rh"), rec.get("bxn"), rec.get("v"),
                   rec.get("lux"), f, NOISE[f]["leq"] if f in NOISE else None, rec.get("co2"),
                   f"=IF(K{r}=\"\",\"\",ROUND(K{r}*0.0409*44.02,0))", e, h, f"=IF(N{r}=\"\",\"\",ROUND(N{r}*10/(4*PI()),2))", RUNG.get(tt),
                   O2[tt][0] if tt in O2 else None,
                   DUST[tt][0] if tt in DUST else None, DUST[tt][1] if tt in DUST else None,
                   PLAN[tt][2], "; ".join(x for x in (rec.get("note"), EMF_NOTE.get(tt)) if x)])
        for k_ in rec.get("unc", ()):
            if k_ in col:
                ws.cell(r, col[k_]).fill = yl
        if "E" in unc:
            ws.cell(r, 13).fill = yl
        if "H" in unc:
            ws.cell(r, 14).fill = yl; ws.cell(r, 15).fill = yl
        if tt in DUST:
            ws.cell(r, 18).fill = yl; ws.cell(r, 19).fill = yl
    for c in ws[2]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for c_, w in zip("ABCDEFGHIJKLMNOPQRSTU", [5, 16, 34, 7, 7, 7, 7, 9, 7, 8, 8, 9, 8, 8, 8, 9, 7, 9, 9, 22, 30]):
        ws.column_dimensions[c_].width = w
    ws.print_title_rows = "2:2"

    wn = wb.create_sheet("On - file Rion")
    wn.append(["Số file", "Bắt đầu (giờ máy)", "Thời gian đo", "Leq A (dBA)", "63Hz", "125Hz", "250Hz", "500Hz", "1kHz",
               "2kHz", "4kHz", "8kHz", "Ghép với vị trí"])
    used = {f: f"TT{tt} {PLAN[tt][1]}" for tt, f in NOISE_FILE.items()}
    for k_, v in sorted(NOISE.items()):
        wn.append([k_, v["start"].strftime("%d/%m/%Y %H:%M:%S"), v["mt"].split()[-1] if v["mt"] else "", v["leq"]]
                  + v["octave"] + [used.get(k_, "không có trên bảng chỉ tiêu — không dùng")])
    for c in wn[1]:
        c.font = Font(bold=True)
    wn.column_dimensions["B"].width = 20
    wn.column_dimensions["M"].width = 40

    wk = wb.create_sheet("KQTN")
    wk.append(["Số phiếu KQTN", "Tên mẫu", "Chỉ tiêu", "Kết quả", "Đơn vị", "Phương pháp", "Ghi chú"])
    for suf, v in ((".01", "1,21 × 10³"), (".02", "1,14 × 10³"), (".03", "128"), (".04", "159"), (".05", "155"),
                   (".06", "196"), (".07", "317")):
        wk.append([f"MTTN26023801{suf}", "Bụi chứa silic", "Hàm lượng silic (Si)", v, "µg/mẫu", "NIOSH 7601 & US EPA 200.7",
                   {".01": "TT4", ".02": "TT5", ".03": "TT6", ".04": "TT59", ".05": "TT64", ".06": "TT63"}.get(
                       suf, "Mẫu blank (tên mẫu trên KQTN) — cao hơn .03–.06")])
    for suf, vt in ((".01", "TT21"), (".02", "TT22"), (".03", "TT27"), (".04", "mẫu blank (người dùng 17/12)")):
        wk.append([f"MTTN26023822{suf}", "Hơi HNO3", "Hàm lượng HNO₃", "KPH (LOD 1)", "µg/mẫu", "NIOSH 7907",
                   vt + ("" if "blank" in vt else "; chưa có thể tích lấy mẫu")])
    for suf, v in ((".01", "298"), (".02", "< 1,5 (LOQ)"), (".03", "KPH (LOD 0,5)")):
        wk.append([f"MTTN26023959{suf}", "Hơi Cl2", "Hàm lượng clorua (Cl⁻)", v, "mg/L", "SMEWW 4110B:2023",
                   "chưa có thể tích dung dịch hấp thụ / không khí; BBLM 2 mẫu + 1 (blank?)"])
    for c in wk[1]:
        c.font = Font(bold=True)

    # Silic tự do — QCVN 02:2019/BYT mục 1.2.1 (người dùng chốt 17/12/2026: dùng C bụi PMD 371 × % silic tự do)
    wsi = wb.create_sheet("Silic")
    wsi.append(["Silic tự do = C bụi (PMD 371) × % silic tự do / 100 — QCVN 02:2019/BYT mục 1.2.1; TWA ≤ 0,3 (bụi toàn "
                "phần), ≤ 0,1 mg/m3 (bụi hô hấp); bụi silic khi ≥ 1 % silic tự do (mục 3.3). Ô vàng = chờ số liệu."])
    wsi.append(["TT", "Vị trí", "Ký hiệu mẫu (KQTN)", "Si (µg/mẫu)", "Si blank .07 (µg/mẫu)", "Si trừ blank (µg)",
                "SiO2 (µg) = Si × 60,08/28,09", "Khối lượng bụi trên mẫu (mg)", "% silic tự do", "C bụi toàn phần PMD 371 (mg/m3)",
                "C bụi hô hấp PMD 371 (mg/m3)", "Silic tự do / bụi toàn phần (mg/m3)", "Silic tự do / bụi hô hấp (mg/m3)",
                "Đánh giá (≤ 0,3)", "Đánh giá (≤ 0,1)"])
    si = {4: (".01", 1210), 5: (".02", 1140), 6: (".03", 128), 59: (".04", 159), 64: (".05", 155), 63: (".06", 196)}
    for tt in (4, 5, 6, 59, 64, 63):
        r = wsi.max_row + 1
        suf, v = si[tt]
        dtp, dhh = DUST.get(tt, (None, None))
        wsi.append([str(tt), name(tt), f"MTTN26023801{suf}", v, 317, f"=MAX(0,D{r}-E{r})", f"=ROUND(F{r}*60.08/28.086,1)",
                    None, f'=IF(H{r}="","",ROUND(G{r}/1000/H{r}*100,2))', dtp, dhh,
                    f'=IF(OR(I{r}="",J{r}=""),"",ROUND(J{r}*I{r}/100,3))',
                    f'=IF(OR(I{r}="",K{r}=""),"",ROUND(K{r}*I{r}/100,3))',
                    f'=IF(L{r}="","",IF(L{r}<=0.3,"Đạt","Không đạt"))', f'=IF(M{r}="","",IF(M{r}<=0.1,"Đạt","Không đạt"))'])
        for c_ in (8, 10, 11):
            if wsi.cell(r, c_).value is None:
                wsi.cell(r, c_).fill = yl
    for c in wsi[2]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for c_, w in zip("ABCDEFGHIJKLMNO", [5, 34, 18, 9, 10, 10, 12, 12, 9, 12, 12, 13, 13, 10, 10]):
        wsi.column_dimensions[c_].width = w

    we = wb.create_sheet("Ecgonomy")
    we.append(["Vị trí lao động", "Tư thế", "Chiều cao bề mặt (cm)", "Khoảng cách nhìn (cm)", "Góc nhìn"])
    for lab, h, dist, ang, unc in B1:
        we.append([lab, "Đứng (suy luận)", h, dist, "< 45°" if ang else "> 45°"])
    for c in we[1]:
        c.font = Font(bold=True)
    we.column_dimensions["A"].width = 60

    thin = Side(style="thin")
    for sh in wb.worksheets:
        first = 2 if sh is ws else 1
        for row in sh.iter_rows(min_row=1, max_row=sh.max_row, max_col=sh.max_column):
            for c in row:
                c.font = Font(name="Times New Roman", size=11, bold=c.font.bold)
                if c.row >= first:
                    c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                    c.alignment = Alignment(vertical="center", wrap_text=True)
        sh.page_setup.orientation = "landscape"
    thin_outside_borders(wb)
    spread_workbook_a4(wb)
    TH_DIR.mkdir(parents=True, exist_ok=True)
    out = TH_DIR / f"{CODE} - 3 - TinhToanMTLD.xlsx"
    wb.save(str(out))
    return out


if __name__ == "__main__":
    load_noise()
    x = build_xlsx()
    print("[OK]", x)
    t, st = build_tbkq()
    print("[OK]", t)
    for k, v in st.items():
        print(f"  {k}: {v}")
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import (_restore_default_printer, avoid_label_printer, convert_docx_to_pdf,
                                                 convert_xlsx_to_pdf)
        PDF_DIR.mkdir(parents=True, exist_ok=True)
        avoid_label_printer()
        try:
            print("[OK]", convert_docx_to_pdf(str(t), str(PDF_DIR / (t.stem + ".pdf")), add_bg=False))
            print("[OK]", convert_xlsx_to_pdf(str(x), str(PDF_DIR / (x.stem + ".pdf"))))
        finally:
            _restore_default_printer()
