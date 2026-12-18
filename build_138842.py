# -*- coding: utf-8 -*-
"""
build_138842.py — Hồ sơ Q326D138842: Quan trắc môi trường lao động 2026 — Công ty Trách nhiệm hữu hạn Một thành viên
Kaken Vietnam. Dựng theo FORM MTLĐ (báo cáo kết quả QTMTLĐ 2025 của QUATEST 3,
`MTLD/334N2.25DG - KTN Biên Hoà/334 - TBKQ/334-TBKQ (ban in).docx`), cùng khuôn `build_mtld_catlai_2026.py`.

Nguồn
-----
- `Input/138842/Scan/20261205103151770.pdf` (22 trang, scan 05/12/2026): tr.1, 3, 5 danh sách vị trí quan trắc của
  khách hàng (tr.1 có ghi tay số + giờ cạnh 5 khu vực, tr.5 có dấu ✓); tr.7–9 BBLM BM3030.02 (ngày 23/11/2026,
  09h00 – 11h00, người thực hiện Nguyễn Tiến Phát, đại diện khách hàng Trần Trọng Thiện; PYC Q326D138842 ngày
  30/10/2026); tr.11–14 Ghi chép BM3030.01 (bảng khối lượng, bảng đo trực tiếp 10 vị trí, lấy mẫu HCl 01/02,
  H2SO4 01/02, HCl blank 03; bảng Ecgonomy / TXNN trang 4 để trống); tr.15, 17, 19 Đánh giá vị trí lao động
  Bảng 1–3; tr.21 OWAS (xoay ngang); các trang chẵn trắng.
- `Scan/Q326D138842 - Kaken Việt Nam - Scan PYC.pdf` (10 trang): PKSCV, PYC (MST 0318088302, người liên hệ Trần
  Trọng Thiện — QHSE, chứng thư **Tiếng Việt**, bản giấy), điều kiện chung, báo giá QONV26016824.
- `Scan/Ghi chép Economic.pdf` = `Scan/20261123131703695.pdf` (cùng 1 000 692 byte): bản scan cũ trang Ecgonomy —
  trùng nội dung tr.15–21 của scan 05/12, không dùng.
- Ồn: Rion NL-53 `KQDoOn/Auto_0208…0218` (Leq Main, 1 phút); ghép theo số file ghi trên phiếu (208, 210–218;
  file 209 lúc 09:37:37 không có trên phiếu -> không dùng).
- Bụi: Temtop PMD 371 `Thuc hien/KQ DO/TD3760205014-112320261132/Mass/202611.CSV` (µg/m³, mẫu 1 phút): bản ghi
  23/11/2026 từ 09:37 (bỏ 09:29, 09:30 — kiểm zero đầu loạt) ghép lần lượt với 10 giờ máy ghi trên phiếu (9h37 …
  10h32; lệch tối đa ~2,5 phút ở 10h15 ↔ 10:17:26, 10h26 ↔ 10:28:25). Bụi hô hấp = PM4.0, bụi toàn phần = TSP, ÷ 1000.
- KQTN `Input/138842/KQTN/KQ-Q326D138842-MTTN26022985.01–.03.pdf` (ký số, Z TBKQ/Edoc 10/12/2026; NIOSH 7903,
  µg/mẫu): .01 HCl 387, H2SO4 < 4 (LOQ); .02 HCl 268, H2SO4 < 4; .03 MẪU BLANK HCl 444, H2SO4 < 4. Tên mẫu trên
  phiếu chỉ ghi "KHÔNG KHÍ MÔI TRƯỜNG LAO ĐỘNG" -> ghép theo kí hiệu mẫu 1 / 2 / blank 03 của phiếu ghi chép tr.13–14.
- Ảnh Ecgonomy: `Photo/<n>. <tên>/` (mỗi người 2 ảnh, dùng ảnh đầu theo tên file).
- Đối chiếu MST 0318088302 (tax_helper 05/12/2026): EXACT_MATCH, NNT đang hoạt động; tên EN "KAKEN VIETNAM ONE
  MEMBER COMPANY LIMITED"; địa chỉ trùng BBLM.

Quyết định của người dùng (05/12/2026)
-------------------------------------
- "Chạy hồ sơ Kaken 138842, theo form MTLD, dữ liệu đo bụi t sẽ update sau".
- Trả lời câu hỏi gộp: máy bụi dùng Temtop (không phải Aerocet); số liệu bụi dùng file Temtop; "Số HS 138843"
  trên trang Ecgonomy là viết nhầm (đúng 138842); nhiệt độ vị trí 7 = 24,2 °C; Bảng 2: Minh Nhi chiều sâu sàn
  10 cm, Quang Phương 40 cm; mức ồn / ánh sáng / bụi hô hấp ≤ 4,0 OK; file ồn 209 không có trên phiếu -> không
  dùng; ghi chú "(a) 40 giờ/tuần" OK; người ký Nguyễn Xuân Nam / Trần Quốc Dũng OK. Còn chờ: rà soát lại ghép
  VT1–VT5 Ecgonomy ↔ khu vực; xem lại mục yếu tố tiếp xúc nghề nghiệp.

Suy luận của AI (cần người dùng xác nhận)
----------------------------------------
- Form MTLĐ: header + bìa ghi ngày (ngoại lệ MTLĐ, AGENTS mục 2); số báo cáo `Q326D138842/MTLĐ` như Cát Lái.
- Ngưỡng: vi khí hậu QCVN 26:2016/BYT 20 – 34 °C, 40 – 80 %, 0,1 – 1,5 m/s; ánh sáng ≥ 500 lux (QCVN 22:2016/BYT
  phòng thí nghiệm / văn phòng); ồn QCVN 24:2016/BYT — phòng thí nghiệm ≤ 80 ⁽²⁾, khu vực văn phòng ≤ 65 ⁽⁴⁾;
  CO2 ≤ 9000 mg/m³ (ppm × 0,0409 × 44,02); HCl ≤ 7,5, H2SO4 ≤ 2 mg/m³ (STEL, như form 2025).
- Ecgonomy: số 1–5 ghi tay cạnh khu vực ở tr.1 danh sách vị trí = người lao động 1–5 (1 Physical, 2 Color fastness,
  3 Washing, 4 Composition, 5 Analysis).
- (10/12/2026) H2SO4 = < 4 µg ÷ 6 L = < 0,67 mg/m³ (≤ 2, đạt, 2 chữ số có nghĩa như mtld_calc). HCl CHƯA điền:
  blank 444 µg cao hơn cả 2 mẫu (387, 268) -> không trừ blank: 65 / 45 mg/m³ (vượt 7,5); trừ blank: âm (không phát
  hiện) -> chờ người dùng chốt `HCL_CACH`.
- (11/12/2026, người dùng) "mẫu 3 là mẫu blank có giá trị cao hơn mẫu lấy, do đó biên luận để trả kết quả là không phát
  hiện" -> HCl 2 mẫu = KPH (đạt), Ghi chú bảng HCl "KPH: Không phát hiện.", biện luận ghi ở sheet "Hoi khi doc".
- Ô tô vàng = còn thiếu số liệu (bụi, HCl, H2SO4 chờ KQTN, TXNN) hoặc AI đọc chữ viết tay chưa chắc.

Chạy
----
    python build_138842.py          # DOCX + XLSX + Edoc
    python build_138842.py --pdf    # thêm PDF (Word / Excel COM); PDF TBKQ tên DocHub `pdf/Q326D138842.pdf`
                                    # (đổi từ `TBKQ - viet - mtld - Q326D138842.pdf`, người dùng đồng ý 17/12/2026)
"""
from __future__ import annotations

import copy
import csv
import os
import sys
from collections import Counter
from datetime import date, datetime
from pathlib import Path

import docx
import docx.shared
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__NON_EXISTENT_Z_SYNC__"

from Core.Tools.mtld_form import (continue_section, date_line, drop_empty_sections, drop_page_break_before,
                                  clear_row_keep, equipment_row, fit_one_line, set_col_widths, tight_gap,  # noqa: E402
                                  keep_heading, remove_between)
from build_mtld_catlai_2026 import (DOTS, co2_mg, fill_rows, find_total, n2, set_summary_lines,  # noqa: E402
                                    set_text, set_total, two_col, unique_cells, vn, vn_int)

SRC = ROOT / "MTLD" / "334N2.25DG - KTN Biên Hoà" / "334 - TBKQ" / "334-TBKQ (ban in).docx"
OUT_DIR = ROOT / "Input" / "138842"
TBKQ_DIR, TH_DIR, PDF_DIR = OUT_DIR / "TBKQ", OUT_DIR / "ThucHien", OUT_DIR / "pdf"
CODE = "Q326D138842"
SO = f"{CODE}/MTLĐ"
TODAY = date.today()
SAMPLE_DATE = "23/11/2026"
SCAN = OUT_DIR / "Scan" / "20261205103151770.pdf"
PYC = OUT_DIR / "Scan" / "Q326D138842 - Kaken Việt Nam - Scan PYC.pdf"

CLIENT_VN = "Công ty Trách nhiệm hữu hạn Một thành viên Kaken Vietnam"
ADDR_VN = ("Đơn vị 2 và Đơn vị 3, Tầng 3, Nhà xưởng tiêu chuẩn G, đường số 17, Khu chế xuất Tân Thuận, "
           "phường Tân Thuận, Thành phố Hồ Chí Minh")

LIM_T, LIM_RH, LIM_V, LIM_LUX, LIM_CO2 = (20, 34), (40, 80), (0.1, 1.5), 500, 9000
LAB, OFFICE = (80, "⁽²⁾"), (65, "⁽⁴⁾")   # QCVN 24:2016/BYT — mức theo bảng giới hạn in sẵn trong form

# ----------------------------------------------------------------------------------------------
# Số liệu chép tay — phiếu ghi chép tr.13 (đo trực tiếp 23/11/2026)
# (khu vực, vị trí, giờ đo, t, RH, v, lux, file ồn, giờ bụi (máy), CO2 ppm, văn phòng?, ô đọc chưa chắc)
# ----------------------------------------------------------------------------------------------
P = [
    ("Phòng Physical", "Bàn làm việc", "09h45", 22.8, 57.6, 0.35, 1381.3, "208", "9h37", 797, False, set()),
    ("Khu vực Color fastness", "Bàn làm việc", "09h47", 23.5, 58.6, 0.14, 1050, "210", "9h47", 716, False, set()),
    ("Khu vực Washing", "Bàn làm việc", "09h52", 25.0, 57.5, 0.15, 1005, "211", "9h51", 680, False, set()),
    ("Phòng Composition", "Bàn làm việc", "09h57", 25.1, 55.8, 0.30, 1184, "212", "9h56", 762, False, set()),
    ("Phòng Analysis", "Bàn làm việc", "10h05", 24.1, 57.1, 0.40, 1224, "213", "10h04", 768, False, set()),
    ("Phòng Analysis", "Khu vực tủ hút", "10h14", 23.8, 59.8, 0.36, 987.3, "214", "10h15", 752, False, set()),
    ("Phòng Composition", "Khu vực tủ hút", "10h18", 24.2, 59.8, 0.23, 1019, "215", "10h19", 741, False, set()),
    ("Khu vực Washing", "Khu vực máy giặt", "10h22", 25.0, 58.2, 0.22, 1112.7, "216", "10h24", 697, False, set()),
    ("Khu vực văn phòng", "Phòng nhân sự", "10h27", 25.9, 56.8, 0.12, 922.6, "217", "10h26", 659, True, set()),
    ("Khu vực văn phòng", "Khu vực bàn làm việc CSKH", "10h32", 25.3, 60.3, 0.15, 697.7, "218", "10h32", 619, True, set()),
]
KEYS = ("room", "loc", "time", "t", "rh", "v", "lux", "noise", "dust", "co2", "office", "unc")
P = [dict(zip(KEYS, p)) for p in P]

# Lấy mẫu hơi khí độc (phiếu ghi chép tr.13–14; 0,2 L/phút, 30 phút) — chờ KQTN
HKD = [("Phòng Composition", "Khu vực tủ hút", "HCl 01", "H2SO4 01"),
       ("Phòng Analysis", "Khu vực tủ hút", "HCl 02", "H2SO4 02")]
HKD_BLANK = "HCl 03 (mẫu blank)"
# KQTN MTTN26022985 (ký số, Z TBKQ/Edoc 10/12/2026; nhận mẫu 23/11, thử nghiệm 23/11 – 09/12/2026; NIOSH 7903,
# µg/mẫu, mỗi ống cho cả HCl và H2SO4): .01 = mẫu 1 Composition, .02 = mẫu 2 Analysis (kí hiệu mẫu 1, 2 trên phiếu
# ghi chép tr.13 — HCl /01 + H2SO4 /01 cùng ống), .03 = blank (HCl /03).
KQTN_HKD = "MTTN26022985"
HKD_KQ = [(".01", 387, "< 4"), (".02", 268, "< 4")]          # (đuôi phiếu, HCl µg/mẫu, H2SO4 µg/mẫu)
HKD_BLANK_KQ = (".03", 444, "< 4")
HKD_V_L = 0.2 * 30                                           # thể tích lấy mẫu (L) = 0,2 L/phút × 30 phút
H2SO4_LOQ_UG = 4
# Mẫu blank HCl 444 µg > mẫu 387 / 268 µg -> CHƯA điền HCl, chờ người dùng chốt (10/12/2026):
#   None = để "………" tô vàng; "khong_tru" = µg/mẫu ÷ thể tích như mtld_calc (65 / 45 mg/m³ > 7,5 -> không đạt);
#   "tru_blank" = (mẫu − blank) ÷ thể tích (âm -> không phát hiện, cần HCL_LOQ_UG để ghi "< LOQ").
# Người dùng chốt 11/12/2026: "mẫu 3 là mẫu blank có giá trị cao hơn mẫu lấy, do đó biên luận để trả kết quả là
# không phát hiện" -> trừ blank; KQTN không ghi LOQ cho HCl ("-") -> ghi "KPH" (không phát hiện), đạt.
HCL_CACH = "tru_blank"
HCL_LOQ_UG = None
HCL_KPH = "KPH"
HCL_BIEN_LUAN = ("Biện luận HCl: mẫu blank (HCl 03, phiếu MTTN26022985.03) 444 µg/mẫu cao hơn mẫu lấy tại Phòng "
                 "Composition (387 µg/mẫu, .01) và Phòng Analysis (268 µg/mẫu, .02) -> hiệu số mẫu − blank âm, "
                 "HCl trong không khí không phát hiện (KPH); KQTN không ghi giới hạn phát hiện / định lượng cho HCl.")


def sig2(x: float) -> str:
    """Làm tròn 2 chữ số có nghĩa (như mtld_calc), dấu phẩy thập phân."""
    from decimal import ROUND_HALF_UP, Decimal
    if x == 0:
        return "0"
    d = Decimal(str(x))
    q = Decimal(1).scaleb(d.adjusted() - 1)
    r = d.quantize(q, rounding=ROUND_HALF_UP)
    s = format(r, "f")
    return s.replace(".", ",")


def hkd_value(ug, blank_ug, lim, loq_ug):
    """(chuỗi kết quả mg/m³, không đạt?) hoặc (DOTS, False) khi chưa đủ căn cứ."""
    if isinstance(ug, str):                                   # "< 4" -> dưới LOQ
        return f"< {sig2(loq_ug / HKD_V_L)}", False
    if HCL_CACH == "khong_tru":
        c = ug / HKD_V_L
    elif HCL_CACH == "tru_blank" and not isinstance(blank_ug, str):
        net = ug - blank_ug
        if net <= 0:
            return (f"< {sig2(loq_ug / HKD_V_L)}", False) if loq_ug else (HCL_KPH, False)
        c = net / HKD_V_L
    else:
        return DOTS, False
    return sig2(c), c > lim

# Ecgonomy (tr.15, 17, 19, 21 — ngày 23/11/2026)
# (VT, khu vực (suy luận theo số ghi tay tr.1), tên, tư thế, cao bề mặt cm, mắt–vật cm, góc nhìn đạt, OWAS (lưng, tay, chân, vật, nhóm))
ECG = [
    (1, "Phòng Physical", "Trần Chí Lập", "Ngồi", 80, 47, True, (1, 1, 1, 1, 1)),
    (2, "Khu vực Color fastness", "Trần Minh Nhi", "Ngồi", 80, 40, True, (2, 1, 1, 1, 1)),
    (3, "Khu vực Washing", "Quỳnh Thị Như Thảo", "Đứng", 90, 50, True, (1, 1, 7, 1, 1)),
    (4, "Phòng Composition", "Lý Quang Phương", "Ngồi", 70, 40, True, (1, 1, 1, 1, 1)),
    (5, "Phòng Analysis", "Nguyễn Tiến Phúc", "Đứng", 90, 40, True, (1, 1, 7, 1, 1)),
]
# Bảng 2 (ngồi): giá trị ghi ở cột "không đạt"; cột đạt ghi số đo nếu phiếu có
SIT = {1: {"rong": ("Đ", None), "san": ("70", None), "goi": ("Đ", None)},
       2: {"rong": ("Đ", None), "san": (None, "10"), "goi": (None, "5")},
       4: {"rong": ("Đ", None), "san": (None, "40"), "goi": ("Đ", None)}}
SIT_UNC = set()
# Bảng 3 (đứng)
STAND = {3: {"sau": ("Đ", None), "cao": ("55", None), "lung": ("Đ", None)},
         5: {"sau": ("Đ", None), "cao": ("22", None), "lung": ("Đ", None)}}


DUST_CSV = OUT_DIR / "Thuc hien" / "KQ DO" / "TD3760205014-112320261132" / "Mass" / "202611.CSV"


def load_dust():
    """Ghép bản ghi Temtop 23/11/2026 (từ 09:35) lần lượt với giờ máy ghi trên phiếu; lệch > 3 phút -> dừng."""
    recs = []
    with open(DUST_CSV, encoding="utf-8-sig") as fh:
        rd = csv.reader(fh)
        next(rd)
        for r in rd:
            r = [x.strip() for x in r]
            if r and r[0] == "2026-11-23" and r[1] >= "09:35:00":
                recs.append(dict(time=r[1], pm4=float(r[4]), tsp=float(r[6])))
    assert len(recs) == len(P), (len(recs), len(P))
    for p, rc in zip(P, recs):
        h, m = (int(x) for x in p["dust"].split("h"))
        hh, mm, ss = (int(x) for x in rc["time"].split(":"))
        lech = abs((hh * 60 + mm + ss / 60) - (h * 60 + m))
        assert lech <= 3, (p["dust"], rc["time"])
        p["dust_rec"] = rc["time"]
        p["resp"] = rc["pm4"] / 1000
        p["tsp"] = rc["tsp"] / 1000


LIM_RESP, LIM_TSP = 4.0, 8.0


def label(p):
    return f"{p['room']} - {p['loc']}"


def noise_lim(p):
    return OFFICE if p["office"] else LAB


# ----------------------------------------------------------------------------------------------
# Ồn Rion NL-53
# ----------------------------------------------------------------------------------------------
NOISE = {}


def load_noise():
    for d in sorted((OUT_DIR / "KQDoOn").glob("Auto_*")):
        f = next((d / "Auto_Leq").glob("*.rnd"), None)
        if f is None:
            continue
        rows = list(csv.reader(open(f, encoding="latin-1")))
        info = {r[0].strip(): r[1].strip() for r in rows if len(r) > 1}
        hdr = next(r for r in rows if len(r) > 3 and r[1].strip() == "Main")
        leq = next(r for r in rows if r and r[0].strip() == "Leq")
        vals = {h.strip(): v.strip() for h, v in zip(hdr, leq)}
        NOISE[str(int(d.name.split("_")[1]))] = dict(
            start=datetime.strptime(info["Start Time"], "%Y/%m/%d %H:%M:%S"), leq=float(vals["Main"]),
            mt=info.get("Measurement Time", ""))
    for p in P:
        n = NOISE.get(p["noise"])
        p["noise_val"] = n["leq"] if n else None


# ----------------------------------------------------------------------------------------------
# Tiện ích Word riêng
# ----------------------------------------------------------------------------------------------
def hl_run(r):
    r.font.highlight_color = WD_COLOR_INDEX.YELLOW


def cell_plain(cell, text, hl=False):
    """Thay toàn bộ nội dung ô (kể cả bảng lồng) bằng một đoạn chữ, giữ định dạng đoạn đầu."""
    tc = cell._tc
    first_p = next(iter(tc.iter(qn("w:p"))))
    proto = copy.deepcopy(first_p)
    for ch in list(tc):
        if ch.tag != qn("w:tcPr"):
            tc.remove(ch)
    tc.append(proto)
    set_text(cell, text, hl=hl)








def para_starting(d, text):
    return next(p for p in d.paragraphs if p.text.strip().startswith(text))


def ecg_photo(vt):
    from PIL import Image, ImageOps
    folder = next((f for f in (OUT_DIR / "Photo").iterdir() if f.is_dir() and f.name.startswith(f"{vt}.")), None)
    if folder is None:
        return None
    imgs = sorted(f for f in folder.glob("*.jpg"))
    if not imgs:
        return None
    src = imgs[0]
    dst = OUT_DIR / "Photo" / "_optimized" / f"VT{vt}.jpg"
    if not dst.exists() or dst.stat().st_mtime < src.stat().st_mtime:
        dst.parent.mkdir(parents=True, exist_ok=True)
        im = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
        im.thumbnail((800, 800))
        im.save(dst, quality=85)
    return dst


def ecg_limited(e):
    vt, _, _, pos, h, dist, ang, _ = e
    lo, hi = (59, 83) if pos == "Ngồi" else (72, 99)
    bad = not (lo <= h <= hi) or not (25 <= dist <= 50) or not ang
    for k, (ok, ng) in (SIT.get(vt, {}) | STAND.get(vt, {})).items():
        bad = bad or ng is not None
    return bad


def owas_one_page(d) -> int:
    """Mỗi bảng OWAS (1 người) nằm trọn 1 trang (người dùng yêu cầu 17/12/2026: "format cho bảng OWAS nằm đúng
    trên 1 trang giấy"): bảng đầu sang trang mới cùng tiêu đề "KẾT QUẢ ĐÁNH GIÁ YẾU TỐ TÂM SINH LÝ…", các bảng
    sau bắt đầu trang mới (đoạn ngăn 1pt có ngắt trang trước); hàng không chẻ qua trang, cả bảng đi liền nhau.
    Không đổi cột, cỡ chữ, nội dung của form."""
    from docx.text.paragraph import Paragraph
    from docx.oxml import OxmlElement
    from Core.Tools.mtld_form import tight_gap as _tight

    owas = [t for t in d.tables if t.rows[0].cells[0].text.startswith("VỊ TRÍ ĐÁNH GIÁ")]
    for k, t in enumerate(owas):
        rows = t._tbl.findall(qn("w:tr"))
        for i, tr in enumerate(rows):
            trPr = tr.find(qn("w:trPr"))
            if trPr is None:
                trPr = OxmlElement("w:trPr"); tr.insert(0, trPr)
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.insert(0, OxmlElement("w:cantSplit"))
            for pp in tr.iter(qn("w:p")):
                Paragraph(pp, d._body).paragraph_format.keep_with_next = i < len(rows) - 1
        if k == 0:
            head = next(p for p in d.paragraphs if p.text.strip().startswith("KẾT QUẢ ĐÁNH GIÁ YẾU TỐ TÂM SINH LÝ"))
            head.paragraph_format.page_break_before = True
            continue
        prev = t._tbl.getprevious()
        if prev is None or prev.tag != qn("w:p") or "".join(prev.itertext()).strip():
            prev = OxmlElement("w:p"); t._tbl.addprevious(prev)
        _tight(prev)
        pf = Paragraph(prev, d._body).paragraph_format
        pf.page_break_before = True
        pf.keep_with_next = True
    return len(owas)


# ----------------------------------------------------------------------------------------------
# Dựng báo cáo
# ----------------------------------------------------------------------------------------------
def build_tbkq():
    d = docx.Document(str(SRC))
    T = list(d.tables)
    body = d.element.body
    stats = {}
    today = TODAY.strftime("%d/%m/%Y")

    # header các section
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
    set_text(unique_cells(t0.rows[10])[0], CLIENT_VN.upper())
    set_text(unique_cells(t0.rows[11])[1], ADDR_VN)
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
             f"{CLIENT_VN} – Phòng thí nghiệm và khu vực văn phòng\nĐịa chỉ: {ADDR_VN}")
    set_text(unique_cells(t2.rows[7])[0], f"Thời gian thực hiện\xa0: ngày {SAMPLE_DATE}")
    for r in list(t2.rows)[5:7]:
        r._tr.getparent().remove(r._tr)
    rows = list(t2.rows)
    i_tb = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().startswith("Thiết bị đo"))
    i_yt = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().startswith("Thực hiện quan trắc"))
    equip = [
        ("Vi khí hậu", "Máy đo nhiệt độ, độ ẩm Testo 625 – Germany", False),
        ("", "Máy đo tốc độ gió Kanomax Climomaster 6533 – 2G – Japan", False),
        ("Độ sáng", "Máy đo độ sáng Testo 440 Kit Lux – Germany", False),
        ("Tiếng ồn", "Máy đo độ ồn RION NL 53 (Class 1) – Japan", False),
        ("Bụi", "Máy đo nồng độ bụi Temtop PMD 371 – USA", False),   # người dùng chốt 05/12/2026
        ("CO2", "Máy đo nồng độ CO2 Testo 440 – Germany", False),
        ("Hơi khí độc", "Bơm lấy mẫu Buck Genie – USA", False),
        ("", "Bơm lấy mẫu SKC PCXR8 – USA", False),
        ("", "Bơm lấy mẫu Kitagawa ASP 1200 – Japan", False),
        ("", "Impinger + Cassette", False),
        ("Ecgonomy", "Thước dây, thước đo góc", False),
    ]
    proto = copy.deepcopy(rows[i_tb + 1]._tr)
    anchor = rows[i_yt]._tr
    for r in rows[i_tb + 1:i_yt]:
        r._tr.getparent().remove(r._tr)
    for grp, name, hl in equip:
        tr = copy.deepcopy(proto)
        anchor.addprevious(tr)
        cs = unique_cells(docx.table._Row(tr, t2))
        set_text(cs[1], grp)
        equipment_row(cs, grp)
        set_text(cs[3], name, hl=hl)
    for r in t2.rows:
        cs = unique_cells(r)
        if len(cs) < 4 or ":" not in cs[2].text:
            continue
        k = cs[1].text.strip()
        if k == "Bụi":
            set_text(cs[3], "Bụi hô hấp, bụi toàn phần")
        elif k == "Hơi khí độc":
            set_text(cs[3], "CO2 phát sinh từ người lao động; hơi HCl, hơi H2SO4\n"
                             "Ecgonomy: OWAS, vị trí lao động; đánh giá yếu tố tiếp xúc nghề nghiệp")

    # vi khí hậu
    t3 = T[3]
    set_text(unique_cells(t3.rows[3])[0], f"Trong nhà\nNgày {SAMPLE_DATE}")
    cnt = Counter()

    def w3(row, i, p):
        cs = unique_cells(row)
        set_text(cs[0], str(i))
        set_text(cs[1], label(p))
        for val, (lo, hi), nd, key, ci in ((p["t"], LIM_T, 1, "t", 2), (p["rh"], LIM_RH, 1, "rh", 4),
                                           (p["v"], LIM_V, 2, "v", 6)):
            ok = lo <= val <= hi
            cnt[key + "_n"] += 1
            cnt[key + ("_ok" if ok else "_ng")] += 1
            h = key in p["unc"]
            if ok:
                set_text(cs[ci], vn(val, nd), bold=False, hl=h); set_text(cs[ci + 1], "-", bold=False)
            else:
                set_text(cs[ci], "-", bold=False); set_text(cs[ci + 1], vn(val, nd), bold=True, hl=h)

    fill_rows(t3, 4, find_total(t3), P, w3)
    set_total(t3, find_total(t3), [n2(cnt[k]) for k in ("t_ok", "t_ng", "rh_ok", "rh_ng", "v_ok", "v_ng")])
    set_summary_lines(T[4], 1, [
        f"Tổng số mẫu nhiệt độ: {n2(cnt['t_n'])} mẫu",
        f"Tổng số mẫu nhiệt độ vượt giới hạn cho phép: {n2(cnt['t_ng'])} mẫu",
        f"Tổng số mẫu độ ẩm: {n2(cnt['rh_n'])} mẫu",
        f"Tổng số mẫu độ ẩm vượt giới hạn cho phép: {n2(cnt['rh_ng'])} mẫu",
        f"Tổng số mẫu tốc độ gió: {n2(cnt['v_n'])} mẫu",
        f"Tổng số mẫu tốc độ gió vượt giới hạn cho phép: {n2(cnt['v_ng'])} mẫu",
    ])
    for k in ("t", "rh", "v"):
        stats[k] = (cnt[k + "_n"], cnt[k + "_ok"], cnt[k + "_ng"])

    # ánh sáng
    t5 = T[5]
    set_text(unique_cells(t5.rows[1])[-1], f"≥ {LIM_LUX}")
    c5 = Counter()

    def w5(row, i, p):
        ok = round(p["lux"]) >= LIM_LUX
        c5["ok" if ok else "ng"] += 1
        two_col(row, i, label(p), vn_int(p["lux"]), not ok)

    fill_rows(t5, 3, find_total(t5), P, w5)
    set_total(t5, find_total(t5), [n2(c5["ok"]), n2(c5["ng"])])
    n = len(t5.rows)
    set_text(unique_cells(t5.rows[n - 2])[0], f"Tổng số mẫu ánh sáng: {n2(len(P))} mẫu")
    set_text(unique_cells(t5.rows[n - 1])[0], f"Tổng số mẫu ánh sáng vượt giới hạn cho phép: {n2(c5['ng'])} mẫu")
    stats["lux"] = (len(P), c5["ok"], c5["ng"])

    # ồn chung
    t6 = T[6]
    c6 = Counter()

    def w6(row, i, p):
        if p["noise_val"] is None:
            c6["miss"] += 1
            two_col(row, i, label(p), DOTS, False)
            return
        lim, mark = noise_lim(p)
        ok = p["noise_val"] <= lim
        c6["ok" if ok else "ng"] += 1
        two_col(row, i, label(p), vn(p["noise_val"], 1) + mark, not ok)

    fill_rows(t6, 3, find_total(t6), P, w6)
    set_total(t6, find_total(t6), [n2(c6["ok"]), n2(c6["ng"])])
    n = len(t6.rows)
    set_text(unique_cells(t6.rows[n - 2])[0], f"Tổng số mẫu độ ồn: {n2(len(P))} mẫu")
    set_text(unique_cells(t6.rows[n - 1])[0], f"Tổng số mẫu độ ồn vượt giới hạn cho phép: {n2(c6['ng'])} mẫu")
    stats["noise"] = (len(P), c6["ok"], c6["ng"])

    # ồn dải tần: không đo -> bỏ tiêu đề + 2 bảng
    remove_between(body, para_starting(d, "Tiếng ồn dải tần")._p, T[8]._tbl)

    # bụi: bảng toàn phần (form) + bảng hô hấp (chép từ bảng toàn phần) — số liệu chờ người dùng
    t9 = T[9]
    t9h = docx.table.Table(copy.deepcopy(t9._tbl), t9._parent)
    t9._tbl.addprevious(t9h._tbl)
    gap = d.add_paragraph()._p          # đoạn trống ngăn 2 bảng (không mang đánh số tiêu đề)
    t9._tbl.addprevious(gap)
    tight_gap(gap)                      # 1pt: bảng toàn phần lên được cuối trang bảng hô hấp ([Page Blank] 05/12/2026)
    docx.text.paragraph.Paragraph(gap, d._body).paragraph_format.keep_with_next = True
    for tr in t9._tbl.findall(qn("w:tr"))[:3]:
        for pp in tr.iter(qn("w:p")):
            docx.text.paragraph.Paragraph(pp, d._body).paragraph_format.keep_with_next = True
    set_text(unique_cells(t9h.rows[0])[-1], "Bụi hô hấp (mg/m3)")
    cell_plain(unique_cells(t9h.rows[1])[-1], "Bụi hữu cơ và vô cơ không có quy định khác ≤ 4,0⁽¹⁾")

    def dust_fill(tb, kind, key, lim):
        cc = Counter()

        def w(row, i, p):
            ok = round(p[key], 3) <= lim
            cc["ok" if ok else "ng"] += 1
            two_col(row, i, label(p), vn(p[key], 3) + "⁽¹⁾", not ok)
        fill_rows(tb, 3, find_total(tb), P, w)
        set_total(tb, find_total(tb), [n2(cc["ok"]), n2(cc["ng"])])
        for r in tb.rows:
            tx = r.cells[0].text
            if tx.startswith("Tổng số mẫu bụi") and "vượt" not in tx:
                set_text(unique_cells(r)[0], f"Tổng số mẫu bụi {kind}: {n2(len(P))} mẫu")
            elif tx.startswith("Tổng số mẫu bụi") and "vượt" in tx:
                set_text(unique_cells(r)[0], f"Tổng số mẫu bụi {kind} vượt giới hạn cho phép: {n2(cc['ng'])} mẫu")
        return (len(P), cc["ok"], cc["ng"])

    stats["resp"] = dust_fill(t9h, "hô hấp", "resp", LIM_RESP)
    stats["tsp"] = dust_fill(t9, "toàn phần", "tsp", LIM_TSP)

    # CO2
    t10 = T[10]
    c10 = Counter()

    def w10(row, i, p):
        mg = co2_mg(p["co2"])
        ok = mg <= LIM_CO2
        c10["ok" if ok else "ng"] += 1
        two_col(row, i, label(p), vn_int(mg), not ok)

    fill_rows(t10, 3, find_total(t10), P, w10)
    set_total(t10, find_total(t10), [n2(c10["ok"]), n2(c10["ng"])])
    for r in t10.rows:
        tx = r.cells[0].text
        if tx.startswith("Tổng số mẫu CO2") and "vượt" not in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu CO2: {n2(len(P))} mẫu")
        elif tx.startswith("Tổng số mẫu CO2") and "vượt" in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu CO2 vượt giới hạn cho phép: {n2(c10['ng'])} mẫu")
    stats["co2"] = (len(P), c10["ok"], c10["ng"])

    # HCl + H2SO4: dùng bảng Ethanol | HCl của form, đổi thành HCl | H2SO4; bỏ các bảng HKĐ / vi sinh / kim loại khác
    t11, t12 = T[11], T[12]
    cs = unique_cells(t11.rows[0])
    set_text(cs[1], "HCl\n(mg/m3)"); set_text(cs[2], "H2SO4\n(mg/m3)")
    cs = unique_cells(t11.rows[1])
    set_text(cs[1], "7,5"); set_text(cs[2], "2")
    rows = list(t11.rows)
    grp_proto = copy.deepcopy(rows[3]._tr)
    data_proto = copy.deepcopy(rows[4]._tr)
    tot_i = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().upper().startswith("TỔNG CỘNG"))
    anchor = rows[tot_i]._tr
    for r in rows[3:tot_i]:
        r._tr.getparent().remove(r._tr)
    def pair(c_ok, c_ng, txt, fail):
        if txt == DOTS:
            set_text(c_ok, DOTS, bold=False, hl=True); set_text(c_ng, DOTS, bold=False, hl=True)
        elif fail:
            set_text(c_ok, "-", bold=False); set_text(c_ng, txt, bold=True)
        else:
            set_text(c_ok, txt, bold=False); set_text(c_ng, "-", bold=False)

    cnt = {"hcl": Counter(), "h2so4": Counter()}
    for i, ((room, loc, s1, s2), (_, hcl_ug, h2_ug)) in enumerate(zip(HKD, HKD_KQ), 1):
        g = copy.deepcopy(grp_proto); anchor.addprevious(g)
        set_text(unique_cells(docx.table._Row(g, t11))[0], room)
        tr = copy.deepcopy(data_proto); anchor.addprevious(tr)
        cs = unique_cells(docx.table._Row(tr, t11))
        set_text(cs[0], str(i)); set_text(cs[1], f"+ {loc}")
        for key, ug, blank_ug, lim, loq, (c_ok, c_ng) in (
                ("hcl", hcl_ug, HKD_BLANK_KQ[1], 7.5, HCL_LOQ_UG, cs[2:4]),
                ("h2so4", h2_ug, HKD_BLANK_KQ[2], 2, H2SO4_LOQ_UG, cs[4:6])):
            txt, fail = hkd_value(ug, blank_ug, lim, loq)
            pair(c_ok, c_ng, txt, fail)
            cnt[key]["dots" if txt == DOTS else ("ng" if fail else "ok")] += 1

    def tot(key):
        c = cnt[key]
        return [DOTS, DOTS] if c["dots"] else [n2(c["ok"]), n2(c["ng"])]

    for c, v in zip(unique_cells(t11.rows[len(t11.rows) - 1])[1:], tot("hcl") + tot("h2so4")):
        set_text(c, v, bold=True, hl=(v == DOTS))
    set_text(unique_cells(t12.rows[1])[0], f"Tổng số mẫu hơi HCl: {n2(len(HKD))} mẫu")
    set_text(unique_cells(t12.rows[2])[0],
             f"Tổng số mẫu hơi HCl vượt giới hạn cho phép: {tot('hcl')[1]} mẫu\n"
             f"Tổng số mẫu hơi H2SO4: {n2(len(HKD))} mẫu\n"
             f"Tổng số mẫu hơi H2SO4 vượt giới hạn cho phép: {tot('h2so4')[1]} mẫu",
             hl=DOTS in tot("hcl") + tot("h2so4"))
    if cnt["hcl"]["ok"] and HCL_CACH == "tru_blank" and HCL_LOQ_UG is None:   # có ô "KPH" -> giải nghĩa ở Ghi chú
        note = next(r for r in t12.rows if r.cells[0].text.strip().startswith("Ghi chú"))
        p_last = note.cells[0].paragraphs[-1]._p
        p_new = copy.deepcopy(p_last); p_last.addnext(p_new)
        runs = p_new.findall(qn("w:r"))
        for r_ in runs[1:]:
            p_new.remove(r_)
        runs[0].find(qn("w:t")).text = "KPH: Không phát hiện."
    remove_between(body, T[13]._tbl, T[31]._tbl)
    drop_empty_sections(body)
    for key in ("hcl", "h2so4"):
        c = cnt[key]
        stats[key] = (len(HKD), None, None) if c["dots"] else (len(HKD), c["ok"], c["ng"])

    # Ecgonomy: OWAS (1 bảng / người, kèm ảnh)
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
    st = Counter()
    for e in ECG:
        vt, area, name = e[0], e[1], e[2]
        lung, tay, chan, vat, grp = e[7]
        tr_ = copy.deepcopy(proto_tbl)
        marker.addprevious(tr_)
        if proto_sep is not None and e is not ECG[-1]:
            marker.addprevious(copy.deepcopy(proto_sep))
        tb = docx.table.Table(tr_, d._body)
        set_text(tb.cell(1, 0), f"VT{vt} – {area} – {name}")
        for row_i, val in ((2, lung), (7, tay), (11, chan), (19, vat)):
            set_text(tb.cell(row_i, 4), str(val))
        set_text(tb.cell(1, 5), str(grp))
        st["owas_ok" if grp == 1 else "owas_ng"] += 1
        if ecg_limited(e):
            nx_, kn_ = (f"Xếp loại theo OWAS nhóm {grp}, tuy nhiên vị trí lao động còn hạn chế",
                        "Vị trí lao động cần cải thiện, xem thêm tại mục đánh giá vị trí lao động")
        else:
            nx_, kn_ = (f"Xếp loại theo OWAS nhóm {grp}, chưa cần cải tiến", "Chưa cần giải pháp")
        cs = unique_cells(tb.rows[23])
        set_text(cs[0], nx_); set_text(cs[-1], kn_)
        c_img = tb.cell(1, 1)
        for dr in c_img._tc.xpath(".//w:drawing"):
            r_ = dr.getparent(); r_.getparent().remove(r_)
        img = ecg_photo(vt)
        if img:
            c_img.paragraphs[0].add_run().add_picture(str(img), width=docx.shared.Cm(5.3))
            for sr in tb._tbl.xpath(".//a:srcRect"):
                sr.attrib.clear()
        else:
            set_text(c_img, DOTS, hl=True)
    marker.getparent().remove(marker)

    T = list(d.tables)
    b1 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 1")
    b2 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 2")
    b3 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 3")
    c1 = Counter()

    def lab_ecg(e):
        return f"VT{e[0]} - {e[1]} - {e[2]}"

    def wb1(row, i, e):
        vt, area, name, pos, h, dist, ang, _ = e
        cs = unique_cells(row)
        set_text(cs[0], str(i)); set_text(cs[1], lab_ecg(e)); set_text(cs[2], pos)
        lo, hi = (59, 83) if pos == "Ngồi" else (72, 99)
        for val, ok, ci, key in ((h, lo <= h <= hi, 3, "h"), (dist, 25 <= dist <= 50, 5, "d")):
            c1[key + ("ok" if ok else "ng")] += 1
            set_text(cs[ci], str(val) if ok else "", bold=False)
            set_text(cs[ci + 1], "" if ok else str(val), bold=not ok)
        c1["gok" if ang else "gng"] += 1
        set_text(cs[7], "Đ" if ang else ""); set_text(cs[8], "" if ang else "KĐ")

    fill_rows(b1, 5, find_total(b1), ECG, wb1)
    set_total(b1, find_total(b1), [n2(c1[k]) for k in ("hok", "hng", "dok", "dng", "gok", "gng")])

    def tbl23(tb, data, keys, n_ok_txt):
        cc = Counter()
        items = [e for e in ECG if e[0] in data]

        def w(row, i, e):
            vt = e[0]
            cs = unique_cells(row)
            set_text(cs[0], str(i)); set_text(cs[1], lab_ecg(e)); set_text(cs[2], e[3])
            for key, ci in zip(keys, (3, 5, 7)):
                ok, ng = data[vt][key]
                hl = (vt, key) in SIT_UNC
                if ng is not None:
                    cc[key + "ng"] += 1
                    set_text(cs[ci], ""); set_text(cs[ci + 1], ng, bold=True, hl=hl)
                else:
                    cc[key + "ok"] += 1
                    set_text(cs[ci], ok if ok not in ("Đ", None) else n_ok_txt[key], hl=hl); set_text(cs[ci + 1], "")

        fill_rows(tb, 5, find_total(tb), items, w)
        set_total(tb, find_total(tb), [n2(cc[k + s]) for k in keys for s in ("ok", "ng")])
        return cc

    c2 = tbl23(b2, SIT, ("rong", "san", "goi"), {"rong": "≥ 60", "san": "≥ 65", "goi": "≥ 45"})
    c3 = tbl23(b3, STAND, ("sau", "cao", "lung"), {"sau": "≥ 15", "cao": "≥ 15", "lung": "≥ 90"})
    allc = c1 + c2 + c3
    ok_ = st["owas_ok"] + sum(v for k, v in allc.items() if k.endswith("ok"))
    ng_ = st["owas_ng"] + sum(v for k, v in allc.items() if k.endswith("ng"))
    stats["ecg"] = (ok_ + ng_, ok_, ng_)

    # bỏ đoạn trống dồn trước các tiêu đề mục Ecgonomy
    from Core.Styling.elements import is_blank_paragraph
    for p_ in list(d.paragraphs):
        if p_.text.strip().startswith(("Đánh giá vị trí lao động", "Đánh giá gánh nặng lao động trí óc")):
            prev = p_._p.getprevious()
            while prev is not None and prev.tag == qn("w:p") and not prev.xpath(".//w:sectPr") and is_blank_paragraph(prev):
                pp = prev.getprevious(); prev.getparent().remove(prev); prev = pp

    # trí óc: không thực hiện -> bỏ bảng; tiêu đề đổi thành mục "Đánh giá yếu tố tiếp xúc nghề nghiệp" (chờ số liệu)
    for t in list(d.tables):
        if t.rows[0].cells[0].text.strip() == "STT" and "Tên nhân viên" in t.rows[0].cells[2].text:
            t._tbl.getparent().remove(t._tbl)
    p_to = para_starting(d, "Đánh giá gánh nặng lao động trí óc")
    set_text(p_to, "Đánh giá yếu tố tiếp xúc nghề nghiệp")
    new = copy.deepcopy(p_to._p)
    for np_ in list(new.iter(qn("w:numPr"))):
        np_.getparent().remove(np_)
    p_to._p.addnext(new)
    set_text(docx.text.paragraph.Paragraph(new, p_to._parent),
             f"{DOTS} 05 vị trí (Khu vực Washing, Khu vực Color fastness, Phòng Physical, Phòng Composition, "
             "Phòng Analysis) — phiếu ghi chép trang 4 để trống, chờ số liệu.", bold=False, hl=True)

    # tổng hợp
    T = list(d.tables)
    sm = next(t for t in T if t.rows[0].cells[0].text.startswith("TỔNG HỢP KẾT QUẢ"))

    def put(row, vals):
        cs = unique_cells(row)
        for c, v in zip(cs[-3:], vals):
            set_text(c, v, hl=(v == DOTS))

    def fmt(s):
        return [n2(x) if x is not None else DOTS for x in s]

    rows = list(sm.rows)
    name_of = lambda r: unique_cells(r)[1].text.strip() if len(unique_cells(r)) > 1 else ""
    for r in rows:
        nm = name_of(r)
        if nm == "Nhiệt độ":
            put(r, fmt(stats["t"]))
        elif nm == "Độ ẩm":
            put(r, fmt(stats["rh"]))
        elif nm == "Tốc độ gió":
            put(r, fmt(stats["v"]))
        elif nm == "Ánh sáng":
            put(r, fmt(stats["lux"]))
        elif "Bụi hô hấp" in nm:
            tp = copy.deepcopy(r._tr)
            r._tr.addnext(tp)
            for rr, kind, key in ((r, " –  Bụi hô hấp", "resp"), (docx.table._Row(tp, sm), " –  Bụi toàn phần", "tsp")):
                cs = unique_cells(rr)
                set_text(cs[1], kind)
                n_, ok_, ng_ = stats[key]
                for c, v in zip(cs[-6:], ["-", n2(n_), "-", n2(ok_), n2(ng_), "-"]):  # cột không đạt của form: Khác | Silic
                    set_text(c, v, hl=(v == DOTS))
        elif "Ồn chung" in nm:
            put(r, fmt(stats["noise"]))
        elif "Ồn dải tần" in nm:
            r._tr.getparent().remove(r._tr)
        elif nm == "CO2":
            put(r, fmt(stats["co2"]))
        elif nm == "Hơi HCl":
            put(r, fmt(stats["hcl"]))
        elif nm == "Hơi H2SO4":
            put(r, fmt(stats["h2so4"]))
        elif nm == "Ecgonomy":
            put(r, fmt(stats["ecg"]))
    rows = list(sm.rows)
    i_co2 = next(i for i, r in enumerate(rows) if name_of(r) == "CO2")
    i_ecg = next(i for i, r in enumerate(rows) if name_of(r) == "Ecgonomy")
    for r in rows[i_co2 + 1:i_ecg]:
        if name_of(r) not in ("Hơi HCl", "Hơi H2SO4"):
            r._tr.getparent().remove(r._tr)
    total_n = (stats["t"][0] + stats["rh"][0] + stats["v"][0] + stats["lux"][0] + 2 * len(P) + stats["noise"][0]
               + stats["co2"][0] + 2 * len(HKD) + stats["ecg"][0])
    put(sm.rows[find_total(sm)], [n2(total_n), DOTS, DOTS])
    stats["total"] = total_n

    # khuyến nghị: viết sau khi đủ kết quả (bụi, HKĐ, TXNN)
    kn = next(t for t in T if t.rows[0].cells[0].text.startswith("KHUYẾN NGHỊ"))
    for r in list(kn.rows)[1:6]:
        cs = unique_cells(r)
        head = cs[0].text.split("\n")[0]
        set_text(cs[0], f"{head}\n{DOTS} (viết sau khi có đủ kết quả HCl, yếu tố tiếp xúc nghề nghiệp)", hl=True)
    # người ký (Nguyễn Xuân Nam / Trần Quốc Dũng) và ghi chú (a) "40 giờ/tuần": người dùng chốt giữ như form 05/12/2026

    for h in ("Tiếng ồn chung", "BỤI CÁC LOẠI", "Bụi không chứa Silic", "HƠI KHÍ ĐỘC", "Ánh sáng",
              "CÁC YẾU TỐ VẬT LÝ", "Đánh giá vị trí lao động", "Đánh giá nhanh tư thế", "KẾT QUẢ ĐÁNH GIÁ YẾU TỐ"):
        keep_heading(d, h)

    # chống trang trống ([Page Blank], AGENTS mục 3, người dùng "Sửa rồi chép" 05/12/2026):
    # - phần Ecgonomy (cùng khổ dọc) nối tiếp trang tổng hợp kết quả, không sang trang mới;
    # - giữa Bảng 1 và Bảng 2 (QĐ 3733) chỉ giữ 1 đoạn trống nhỏ để Bảng 2 lên trang Bảng 1;
    # - Tài liệu tham khảo chạy tiếp sau Khuyến nghị (bỏ ngắt trang cứng của form).
    # Giữ ngắt section của form: sau trang "Thực hiện Nghị định…" và trước phần khổ ngang.
    continue_section(d, "KẾT QUẢ ĐÁNH GIÁ YẾU TỐ TÂM SINH LÝ")
    b1 = next(t for t in d.tables if t.rows[0].cells[0].text.startswith("Bảng 1"))
    el = b1._tbl.getnext()
    gaps = []
    while el is not None and el.tag == qn("w:p") and not "".join(el.itertext()).strip():
        gaps.append(el)
        el = el.getnext()
    for g in gaps[1:]:
        g.getparent().remove(g)
    if gaps:
        tight_gap(gaps[0])
    # Bảng 1: nới cột "Vị trí lao động" (rộng bằng Bảng 2) cho tên vị trí còn 2 dòng -> Bảng 2 lên trang Bảng 1
    w1 = [int(c.get(qn("w:w"))) for c in b1._tbl.find(qn("w:tblGrid"))]
    if len(w1) == 9 and w1[1] < 3000:
        set_col_widths(b1, [w1[0], 3137, w1[2]] + [w - 60 for w in w1[3:8]] + [w1[8] - 117])
    # bụi toàn phần: form giữ keepNext gần hết các hàng -> cả bảng nhảy trang; chỉ giữ 3 hàng tiêu đề + 2 hàng cuối
    tp = next(t for t in d.tables if "Bụi toàn phần" in t.rows[0].cells[-1].text)
    clear_row_keep(tp, 3, -2)
    # ánh sáng: hàng số liệu cao 1,2 cm cho bảng lấp trang (mục tiếng ồn sau đó không vừa phần trống)
    lx = next(t for t in d.tables if "Ánh sáng" in t.rows[0].cells[-1].text)
    for r in lx.rows[3:]:
        if r.height is not None and r.height < docx.shared.Cm(1.2):
            r.height = docx.shared.Cm(1.2)
    drop_page_break_before(d, "TÀI LIỆU THAM KHẢO")
    owas_one_page(d)

    TBKQ_DIR.mkdir(parents=True, exist_ok=True)
    out = TBKQ_DIR / f"TBKQ - viet - mtld - {CODE}.docx"
    d.save(str(out))
    return out, stats


# ----------------------------------------------------------------------------------------------
# Phiếu tính toán (số liệu chép tay + công thức)
# ----------------------------------------------------------------------------------------------
def build_xlsx():
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from Core.Tools.excel_borders import thin_outside_borders
    from Core.Tools.excel_layout import spread_workbook_a4

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Do truc tiep"
    yl = PatternFill("solid", fgColor="FFFF00")
    ws.append([f"Số: {CODE}", "", "", "KẾT QUẢ ĐO TRỰC TIẾP MÔI TRƯỜNG LAO ĐỘNG", "", "", "", "", "", "", "",
               "", "", "", f"Ngày {SAMPLE_DATE}"])
    hdr = ["STT", "Khu vực", "Vị trí", "Giờ đo", "t (°C)", "RH (%)", "Gió (m/s)", "Ánh sáng (Lux)",
           "Ồn - số file", "Ồn Leq (dBA)", "Mức ồn (dBA)", "Bụi - giờ máy", "Bụi hô hấp (mg/m3)",
           "Bụi toàn phần (mg/m3)", "CO2 (ppm)", "CO2 (mg/m3)", "Đánh giá vi khí hậu", "Đánh giá ánh sáng",
           "Đánh giá ồn", "Đánh giá CO2", "Bụi - bản ghi Temtop", "PM4.0 (µg/m3)", "TSP (µg/m3)",
           "Đánh giá bụi hô hấp", "Đánh giá bụi toàn phần"]
    ws.append(hdr)
    for i, p in enumerate(P, 1):
        r = i + 2
        lim, _ = noise_lim(p)
        ws.append([i, p["room"], p["loc"], p["time"], p["t"], p["rh"], p["v"], p["lux"], int(p["noise"]),
                   p["noise_val"], lim, p["dust"], f"=ROUND(V{r}/1000,3)", f"=ROUND(W{r}/1000,3)", p["co2"],
                   f"=ROUND(O{r}*0.0409*44.02,0)",
                   f'=IF(AND(E{r}>={LIM_T[0]},E{r}<={LIM_T[1]},F{r}>={LIM_RH[0]},F{r}<={LIM_RH[1]},'
                   f'G{r}>={LIM_V[0]},G{r}<={LIM_V[1]}),"Đạt","Không đạt")',
                   f'=IF(ROUND(H{r},0)>={LIM_LUX},"Đạt","Không đạt")',
                   f'=IF(J{r}<=K{r},"Đạt","Không đạt")',
                   f'=IF(P{r}<={LIM_CO2},"Đạt","Không đạt")'])
        ws.cell(r, 21, p["dust_rec"]); ws.cell(r, 22, p["resp"] * 1000); ws.cell(r, 23, p["tsp"] * 1000)
        ws.cell(r, 24, f'=IF(M{r}<={LIM_RESP},"Đạt","Không đạt")')
        ws.cell(r, 25, f'=IF(N{r}<={LIM_TSP},"Đạt","Không đạt")')
        if "t" in p["unc"]:
            ws.cell(r, 5).fill = yl
    for c in ws[2]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for col, w in zip("ABCDEFGHIJKLMNOPQRSTUVWXY", [5, 22, 24, 7, 7, 7, 7, 9, 7, 8, 8, 8, 10, 10, 8, 9, 11, 11, 10, 10,
                                                  10, 9, 9, 10, 10]):
        ws.column_dimensions[col].width = w
    ws.print_title_rows = "2:2"

    wn = wb.create_sheet("On - file Rion")
    wn.append(["Số file", "Bắt đầu (giờ máy)", "Thời gian đo", "Leq A (dBA)", "Ghép với vị trí"])
    used = {p["noise"]: label(p) for p in P}
    for k, v in sorted(NOISE.items(), key=lambda kv: int(kv[0])):
        wn.append([int(k), v["start"].strftime("%d/%m/%Y %H:%M:%S"), v["mt"].split()[-1] if v["mt"] else "",
                   v["leq"], used.get(k, "không có trên phiếu ghi chép — không dùng")])
    for c in wn[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDE", [8, 20, 12, 11, 46]):
        wn.column_dimensions[col].width = w

    wh = wb.create_sheet("Hoi khi doc")
    wh.append(["STT", "Khu vực", "Vị trí", "Mẫu", "Q (L/phút)", "Thời gian (phút)", "Thể tích (L)",
               "Số phiếu KQTN", "KQTN (µg/mẫu)", "Kết quả (mg/m3)"])
    k = 0
    for (room, loc, s1, s2), (suf, hcl_ug, h2_ug) in zip(HKD, HKD_KQ):
        for s, ug, blank_ug, lim, loq in ((s1, hcl_ug, HKD_BLANK_KQ[1], 7.5, HCL_LOQ_UG),
                                          (s2, h2_ug, HKD_BLANK_KQ[2], 2, H2SO4_LOQ_UG)):
            k += 1
            r = wh.max_row + 1
            txt, _ = hkd_value(ug, blank_ug, lim, loq)
            wh.append([k, room, loc, s, 0.2, 30, f"=E{r}*F{r}", KQTN_HKD + suf, ug, txt])
    suf, hcl_b, h2_b = HKD_BLANK_KQ
    wh.append([k + 1, "", "", HKD_BLANK, "", "", "", KQTN_HKD + suf, f"HCl {hcl_b}; H2SO4 {h2_b}", "-"])
    if HCL_CACH == "tru_blank":
        wh.append([HCL_BIEN_LUAN])
    for row in wh.iter_rows(min_row=2):
        if row[9].value == DOTS:
            row[9].fill = yl
    for c in wh[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEFGHIJ", [5, 20, 16, 18, 9, 10, 10, 18, 18, 14]):
        wh.column_dimensions[col].width = w

    we = wb.create_sheet("Ecgonomy")
    we.append(["VT", "Khu vực", "Người lao động", "Tư thế", "Lưng", "Tay", "Chân", "Vật nặng", "Nhóm OWAS",
               "Cao bề mặt (cm)", "Mắt–vật (cm)", "Góc nhìn"])
    for e in ECG:
        we.append([e[0], e[1], e[2], e[3], *e[7], e[4], e[5], "Đ" if e[6] else "KĐ"])
    for c in we[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEFGHIJKL", [5, 22, 22, 8, 6, 6, 6, 8, 9, 10, 10, 9]):
        we.column_dimensions[col].width = w

    from openpyxl.styles import Border, Side
    thin = Side(style="thin")
    for sh in wb.worksheets:
        first = 2 if sh is ws else 1
        for row in sh.iter_rows(min_row=1, max_row=sh.max_row, max_col=sh.max_column):
            for c in row:
                c.font = Font(name="Times New Roman", size=11, bold=c.font.bold)
                if c.row >= first:
                    c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                    if c.alignment is None or not c.alignment.wrap_text:
                        c.alignment = Alignment(vertical="center", wrap_text=True)
        if sh is not ws:
            sh.page_setup.orientation = "landscape"
    thin_outside_borders(wb)
    spread_workbook_a4(wb)
    TH_DIR.mkdir(parents=True, exist_ok=True)
    out = TH_DIR / f"{CODE} - TinhToanMTLD.xlsx"
    wb.save(str(out))
    return out


# ----------------------------------------------------------------------------------------------
# Edoc (AGENTS 8A): BBLM tr.7–9; Ghi chép tr.1, 3, 5 (danh sách vị trí có ghi tay) + 11–21; Khác = PYC
# ----------------------------------------------------------------------------------------------
def build_edoc():
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edir = TBKQ_DIR / "Edoc"
    edir.mkdir(parents=True, exist_ok=True)
    src = fitz.open(str(SCAN))
    outs = []
    for name, pages, extra in (("BBLM", [7, 8, 9], None),
                               ("Ghi Chep", [1, 3, 5] + list(range(11, 23)), None),
                               ("Khac", [], PYC)):
        doc = fitz.open()
        for pg in pages:
            doc.insert_pdf(src, from_page=pg - 1, to_page=pg - 1)
        if extra:
            doc.insert_pdf(fitz.open(str(extra)))
        finish_edoc(doc, str(OUT_DIR), name)
        out = edir / f"138842 - {name}.pdf"
        doc.save(str(out), garbage=3, deflate=True)
        outs.append(out)
    return outs


if __name__ == "__main__":
    load_noise()
    load_dust()
    x = build_xlsx()
    print("[OK]", x)
    t, st = build_tbkq()
    print("[OK]", t)
    for k, v in st.items():
        print(f"  {k}: {v}")
    for e in build_edoc():
        print("[OK]", e)
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import (_restore_default_printer, avoid_label_printer, convert_docx_to_pdf,
                                                 convert_xlsx_to_pdf)
        PDF_DIR.mkdir(parents=True, exist_ok=True)
        avoid_label_printer()
        try:
            # Tên PDF trình ký theo chuẩn DocHub (người dùng đồng ý đổi 17/12/2026: "Đổi tên đi"); DOCX giữ tên cũ
            # (báo cáo QTMTLĐ form riêng — AGENTS mục 1, 18).
            print("[OK]", convert_docx_to_pdf(str(t), str(PDF_DIR / f"{CODE}.pdf"), add_bg=False))
            print("[OK]", convert_xlsx_to_pdf(str(x), str(PDF_DIR / (x.stem + ".pdf"))))
        finally:
            _restore_default_printer()
