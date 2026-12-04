# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D136257 - Công ty Cổ phần Sản xuất - Thương mại Nhật Tân (17/11/2026) — khí nén, 4 vị trí KN1 – KN4,
1 chứng thư (VN + EN): nồng độ hạt (Lasair III 110 + HPD II), điểm sương (DP510 + CS16), tổng dầu, vi sinh khí nén.

Nguồn (Input/136257 — chép từ thư mục hồ sơ trên Z 23/11/2026, chỉ đọc):
  0. Q326D136257 - BBLM.pdf — BM3030.02 2 trang: ngày 17/11/2026; PYC Q326D136257 ngày 18/10/2026; Công Ty Cổ Phần Sản
      Xuất - Thương Mại Nhật Tân; địa chỉ = địa điểm "Số 29 đại lộ Tự Do, Khu công nghiệp Việt Nam - Singapore, Phường
      Bình Hòa, Tp Hồ Chí Minh"; "Lấy mẫu, đo nồng độ hạt bụi, nhiệt độ điểm sương, hàm lượng tổng dầu và độ nhiễm bẩn vi
      sinh trong khí nén"; 8h45 – 14h30; Pall + ORBO, Lasair III 110 + HPD II, DP 510 + CS16, Pinocchio Super II;
      N2.TC.KN.01; 4 vị trí viết tay (đọc chưa chắc): "Phòng máy nén khí", "Xưởng SX tủ nhựa", "Xưởng SX hương long(?)",
      "Xưởng SX ruột sơ(?)"; bụi 0,1 – 5,0 µm, điểm sương (đo), tổng dầu 1 → 4, vi sinh 1 → 4. Người thực hiện ký "NK Toàn".
  0. Q326D136257 - ghi chep.pdf — BM3030.01 5 trang (+1): vị trí 1 "Phòng máy nén khí - sau lọc TLCSS-004D"
      (điểm sương 14h43 – 14h58), 2 "Xưởng sản xuất tủ nhựa(?)" (13h56 – 14h13), 3 "Xưởng sản xuất hương long(?) - sau lọc
      Dyna MS020C" (11h07 – 11h25), 4 "Xưởng sản xuất hướng bột(?) - sau lọc Dyna MS020C" (10h31 – 10h50); tr. 5 sơ đồ hệ
      thống viết tay: 02 máy nén khí Hitachi(?) -> bình chứa -> tách ẩm Hitachi HDR-15A -> 03 lọc khí nén -> tách ẩm
      Desiccant TLC-30AW -> 02 lọc khí nén -> 01 lọc TLC SS-004D -> lọc Dyna gần điểm sử dụng (đọc chưa chắc).
  0. Q326D136257 - tinh toan diem suong.pdf (phiếu Q326D136257/1 ngày 22/11/2026, người dùng) + 1. Q326D136257 - KN1…KN4.xlsx.
  0. Q326D136257 - tinh toan bui.pdf (phiếu Q326D136257/2 ngày 22/11/2026, người dùng) + 1. Q326D136257 - tinh toan bui.xlsx
      (Lasair III Δ N/m³, quy đổi theo nhiệt độ khí lấy mẫu).
  Q326D136257 - thu nghiem/PYC-…N2.2/.3/.4.pdf — HDTN26014144 (dầu hạt 1–4, dự kiến 30/11/2026), MTTN26020702 (dầu hơi
      1–4 + Blank, dự kiến 21/11/2026), VSTN26028497 (VSKN1–4 + Blank, dự kiến 30/11/2026).
  photo/KN1…KN4.jpg — ảnh vị trí.  2. TBKQ / BCKQTĐ .docx — form hồ sơ khác (Olam), chỉ tham khảo.
  KQTN: vi sinh VSTN26028497 (26/11), tổng dầu HDTN26014144 + MTTN26020702 (30/11).

Quyết định của người dùng (23/11/2026):
  - Tên vị trí: "tự nhiên, hương lỏng, hương bột (tô vàng lên)" -> KN2 "Xưởng sản xuất tự nhiên", KN3 "Xưởng sản xuất
    hương lỏng - sau lọc Dyna MS020C", KN4 "Xưởng sản xuất hương bột - sau lọc Dyna MS020C" (tô vàng).
  - "giữ nguyên KQ tính bụi đi, TBKQ thì ghi theo thứ tự, phiếu /2 chỉ để lấy kết quả add vào TBKQ thôi, add đúng vị trí
    là được" -> số hạt TBKQ lấy đúng theo nhãn KN trên phiếu /2, xếp KN1 -> KN4.
  - Tên tiếng Anh khách hàng AI dịch: "oke, tô vàng lên".
  - (26/11/2026) "tên vị trí và sơ đồ tôi conform rồi" -> bỏ tô vàng tên vị trí, sơ đồ; khí nén không ghi hàm lượng nước
    (TBKQ / BCKQ hồ sơ này không có, template đã bỏ — AGENTS 13).

Quyết định của người dùng (27/11/2026): "có KQTN rồi" -> điền vi sinh VSTN26028497 (26/11/2026); KQTN dầu HDTN26014144,
  MTTN26020702 chưa có trên Z -> tổng dầu vẫn để trống, ngày ban hành = ngày dựng.

Suy luận của AI (cần người dùng xác nhận — tô vàng / ……… trong file):
  - KN1 – KN4 theo giờ đo điểm sương trên phiếu người dùng /1.
  - Sơ đồ hệ thống khí nén theo ghi chép tr. 5 (đọc chưa chắc).
  - 1 chứng thư cho 4 vị trí; TBKQ VN + EN. Trạng thái hệ thống / nhà xưởng: không đánh dấu -> ………
  - (đã xong) Tên tiếng Anh: người dùng 01/12/2026 cho MST 3700257687 -> tra MST: tên VN, tên quốc tế "NHAT TAN
    PRODUCTION - TRADING JOINT STOCK COMPANY", địa chỉ khớp 100 % (EXACT_MATCH), NNT đang hoạt động.
  - Số hạt bụi TBKQ ghi theo phiếu người dùng /2, nhưng phiếu có 2 điểm cần xem (tô vàng): (a) cột 0,1–0,5 µm của
    KN3, KN4 nhân hệ số nhiệt độ 1,0609 của KN2 (đúng: 1,0409 / 1,0193 -> 969 666 / 481 500); (b) phiếu /2 gán file
    09:53 (nhiệt độ 37,84 °C = nhiệt độ khí vị trí 1 trên ghi chép) cho KN2 và file 10:41 (34,47 °C = vị trí 2) cho KN1,
    trong khi phiếu điểm sương /1 KN1 = vị trí 1 (phòng máy nén khí).

Quyết định của người dùng (01/12/2026): "chạy hồ sơ 136257 … có KQTN rồi" -> điền tổng dầu HDTN26014144 + MTTN26020702
  (30/11/2026); ngày ban hành 30/11/2026; ngày yêu cầu cấp = ngày KQTN; ngày gửi mẫu = BBLM 17/11/2026 (phiếu KQTN dầu ghi
  ngày nhận mẫu 30/10/2026 — người dùng chốt ngày gửi mẫu 17/11/2026).
  Cùng ngày: phiếu tổng dầu /3 từ file Excel tính tổng dầu (form 110632, `tongdau_phieu.py`) -> BCKQ viện dẫn
  "phiếu Kết quả tính toán hàm lượng tổng dầu số Q326D136257/3 ngày 30/11/2026"; trạng thái hệ thống khí nén "Đang hoạt
  động", nhà xưởng "Đang vận hành".

Chạy:  python build_136257.py [--pdf]
"""

import os
import sys
import copy
import argparse
import tempfile
from datetime import date

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_ton_tai_Z"))

from docx import Document
from docx.oxml.ns import qn

from Core.Models import ClientInfo, PersonnelInfo, Equipment, assign_cert_numbers
from Core.Builders.bckq_builder import BCKQBuilder
from Core.Builders.handlers.compressed_air import CompressedAirHandler
from Core.Builders.tag_context import PLACEHOLDER, style_note_tables, shrink_cover_break
from Core.Styling.tables import add_tbl_header
from Core.Tools.khinen_calc import build_compressed_air_workbook, create_dossier_from_compressed_air_workbooks
from Core.Tools.qa_check import check_single_docx
from Core.Tools.equipment_names import eq
from Core.Tools.kqtn_late import tre_han_text
# tiện ích DOCX dùng chung với hồ sơ khí nén 128967 (cùng template, cùng cách dựng)
from build_128967 import (_jpg, _ptext, _keep, _keep_rows, _is_note_table, _set_text, _set_cell, _vmerge, note_rows,
                          _prev_text_p, _replace_in_paragraphs, _highlight_placeholders,
                          _fix_cover_lists, _keep_headings_with_tables, _superscript_note_marks,
                          _aerotrak_band_headers, _renumber_note3, _drop_system_and_photo)
from build_140349 import _highlight_text

CODE, CODE6 = "Q326D136257", "136257"
REG_DATE = "18/10/2026"            # BBLM mục 1
SAMPLE_DATE = "17/11/2026"         # BBLM, ghi chép
START, END = "08:45", "14:30"      # BBLM mục 6
CERT_DATE = "30/11/2026"           # ngày KQTN muộn nhất (HDTN26014144, MTTN26020702 — AGENTS mục 2)
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
SCAN_BBLM = os.path.join(INPUT_DIR, "0. Q326D136257 - BBLM.pdf")
SCAN_GC = os.path.join(INPUT_DIR, "0. Q326D136257 - ghi chep.pdf")
PHOTO_OPT = os.path.join(INPUT_DIR, "photo", "_optimized")
PHIEU_DEW = f"{CODE}/1 ngày 22/11/2026"      # phiếu người dùng
PHIEU_DUST = f"{CODE}/2 ngày 22/11/2026"
# phiếu tổng dầu /3: form người dùng (tongdau_phieu.py), người dùng 01/12/2026 "đổi tên thành file số /3 … rồi điền vào"
PHIEU_OIL = f"Kết quả tính toán hàm lượng tổng dầu số {CODE}/3 ngày 30/11/2026"
KQTN = {"dau_hat": ("HDTN26014144", "30/11/2026"), "dau_hoi": ("MTTN26020702", "21/11/2026"),
        "vi_sinh": ("VSTN26028497", "30/11/2026")}          # (mã ROD, ngày dự kiến trả) — PYC thử nghiệm

CLIENT = ClientInfo(
    name_vn="Công ty Cổ phần Sản xuất - Thương mại Nhật Tân",                              # BBLM
    name_en="Nhat Tan Production - Trading Joint Stock Company",                          # tên quốc tế theo MST 3700257687
    address_vn="Số 29 đại lộ Tự Do, Khu công nghiệp Việt Nam - Singapore, phường Bình Hòa, Thành phố Hồ Chí Minh",
    address_en="No. 29 Tu Do boulevard, Vietnam - Singapore Industrial Park, Binh Hoa ward, Ho Chi Minh City",
)
LOCATION_VN = f"Nhà máy của {CLIENT.name_vn} - {CLIENT.address_vn}"     # BBLM mục 5 = địa chỉ
LOCATION_EN = f"Factory of {CLIENT.name_en} - {CLIENT.address_en}"
EXECUTOR = "Toàn"                  # BBLM: ký "NK Toàn"
SCOPE_VN = "Lấy mẫu, đo nồng độ hạt bụi, nhiệt độ điểm sương, hàm lượng tổng dầu và độ nhiễm bẩn vi sinh trong khí nén"
SCOPE_EN = ("Sampling, measuring particle concentration, dew point, total oil content and microbial contamination in "
            "compressed air")
SYSTEM_VN = ["02 máy nén khí Hitachi", "Bình chứa", "Máy tách ẩm Hitachi HDR-15A", "03 lọc khí nén",
             "Máy tách ẩm Desiccant TLC-30AW", "02 lọc khí nén", "01 lọc TLC SS-004D", "Lọc Dyna MS020C", "Điểm sử dụng"]
SYSTEM_EN = ["02 Hitachi air compressors", "Receiver tank", "Hitachi HDR-15A dryer", "03 compressed air filters",
             "Desiccant dryer TLC-30AW", "02 compressed air filters", "01 TLC SS-004D filter", "Dyna MS020C filter",
             "Point of use"]
# người dùng 26/11/2026: "tên vị trí và sơ đồ tôi confirm rồi" -> bỏ tô vàng tên vị trí + sơ đồ; giữ tô vàng tên EN (AI dịch)
UNSURE = []    # tên EN đã đối chiếu MST 3700257687 (người dùng 01/12/2026): trùng tên quốc tế -> bỏ tô vàng

# dust: Δ N/m³ Lasair III (0,1 0,15 0,2 0,25 0,3 0,5 1 5 µm) — phiếu /2; expect: quy đổi (0,1–0,5, 0,5–1, 1–5, > 5)
POINTS = [
    {"sym": "KN1", "name_vn": "Phòng máy nén khí - sau lọc TLCSS-004D",
     "name_en": "Air compressor room - after TLCSS-004D filter",
     "dust": [478177, 337855, 234352, 378058, 701422, 172566, 25282, 28], "expect": [2259546, 181088, 26530, 29],
     "dew": {"dewp_start": -65.85, "dewp_end": -68.71, "temp_start": 38.12, "temp_end": 37.55,
             "pres_start": 6.96, "pres_end": 7.18, "time_start": "Lúc 14h43", "time_end": "Lúc 14h58"},
     "t2_user": -67.34, "photo": os.path.join(INPUT_DIR, "photo", "KN1.jpg")},
    {"sym": "KN2", "name_vn": "Xưởng sản xuất tự nhiên", "name_en": "Natural production workshop",
     "dust": [194434, 127255, 99387, 143495, 308416, 107759, 18784, 7], "expect": [926140, 114320, 19927, 7],
     "dew": {"dewp_start": -57.74, "dewp_end": -63.23, "temp_start": 34.42, "temp_end": 34.52,
             "pres_start": 7.10, "pres_end": 7.11, "time_start": "Lúc 13h56", "time_end": "Lúc 14h13"},
     "t2_user": -60.59, "photo": os.path.join(INPUT_DIR, "photo", "KN2.jpg")},
    {"sym": "KN3", "name_vn": "Xưởng sản xuất hương lỏng - sau lọc Dyna MS020C",
     "name_en": "Liquid flavor production workshop - after Dyna MS020C filter",
     "dust": [202156, 139074, 97673, 167880, 324793, 67645, 7433, 1], "expect": [988297, 70411, 7737, 1],
     "dew": {"dewp_start": -45.86, "dewp_end": -47.67, "temp_start": 31.55, "temp_end": 32.41,
             "pres_start": 7.09, "pres_end": 7.10, "time_start": "Lúc 11h07", "time_end": "Lúc 11h25"},
     "t2_user": -46.87, "photo": os.path.join(INPUT_DIR, "photo", "KN3.jpg")},
    {"sym": "KN4", "name_vn": "Xưởng sản xuất hương bột - sau lọc Dyna MS020C",
     "name_en": "Powder flavor production workshop - after Dyna MS020C filter",
     "dust": [111864, 63338, 43806, 77975, 175408, 49162, 5914, 2], "expect": [501153, 50110, 6028, 2],
     "dew": {"dewp_start": -41.38, "dewp_end": -46.45, "temp_start": 26.0, "temp_end": 25.3,
             "pres_start": 6.77, "pres_end": 6.77, "time_start": "Lúc 10h31", "time_end": "Lúc 10h50"},
     "t2_user": -43.67, "photo": os.path.join(INPUT_DIR, "photo", "KN4.jpg")},
]
# Vi sinh khí nén — KQTN VSTN26028497 (26/11/2026, nhận mẫu 17/11): VSKN1–4 = KN1–KN4 (đĩa 1–4 theo ghi chép), .05 Blank;
# 100 L/phút x 5 phút = 500 L (ghi chép). "< 1" CFU/đĩa -> "Không có chỉ thị"; KN2 nấm mốc 1 CFU/đĩa -> Feller (218 lỗ) / 0,5 m³ = 2.
MICRO_KQTN = ("VSTN26028497", "26/11/2026")
# Tổng dầu — KQTN 30/11/2026 (phiếu ghi ngày nhận mẫu 30/10/2026): dầu hạt HDTN26014144 M1–M3 KPH (LOD 0,01 mg), M4
# "< 0,02 (LOQ)"; dầu hơi MTTN26020702.01–.04 ("dầu hơi 1–4") KPH (LOD 5 µg/ống), .05 Blank KPH.
# M1–M4 / dầu hơi 1–4 = KN1–KN4 theo thứ tự (như VSKN1–4) — suy luận; mọi vị trí tổng dầu < 0,01 mg/m³ (Class 1).
OIL_KQTN_DATE = "30/11/2026"
OIL_HAT, OIL_HOI = "HDTN26014144", "MTTN26020702"
OIL_RES = {"KN1": ("< 10", "< 5"), "KN2": ("< 10", "< 5"), "KN3": ("< 10", "< 5"), "KN4": ("< 20", "< 5")}   # µg/mẫu
KCCT = ("Không có chỉ thị", "No indication")
MICRO_RES = {"KN1": (KCCT, KCCT, KCCT), "KN2": (KCCT, KCCT, ("2", "2")), "KN3": (KCCT, KCCT, KCCT),
             "KN4": (KCCT, KCCT, KCCT)}
MICRO = [("Tổng số vi sinh vật hiếu khí", "Total aerobic microorganisms"),
         ("Tổng số nấm men", "Total yeasts"),
         ("Tổng số nấm mốc", "Total molds")]


# ---------------------------------------------------------------------------
# Phiếu tạm (chỉ để code đọc số liệu + xếp loại ISO 8573-1; phiếu chính thức là phiếu người dùng /1, /2)
# ---------------------------------------------------------------------------
def build_workbooks() -> list:
    tmp = tempfile.mkdtemp(prefix="kn136257_")
    out = []
    for p in POINTS:
        path = os.path.join(tmp, f"{CODE} - {p['sym']} - TinhToanKhiNen.xlsx")
        build_compressed_air_workbook({
            "code": CODE, "point_label": p["sym"], "cert_date": CERT_DATE,
            "location_name": p["name_vn"], "location_symbol": p["sym"],
            "dewpoint": dict(p["dew"]),
            "dust": {"device": "Lasair III 110", "raw_channels": p["dust"], "mode": "diff", "dilution_factor": 1.0},
            "oil": {"flow_aerosol": 35, "flow_vapor": 1, "time_aerosol": 240, "time_vapor": 240,   # 1 L/phút: ghi chép "01 l/phút" (người dùng 02/12/2026; trước ghi nhầm 0,1)
                    "kqtn_aerosol": OIL_RES[p["sym"]][0], "kqtn_vapor": OIL_RES[p["sym"]][1],
                    "kqtn_no_aerosol": OIL_HAT, "kqtn_no_vapor": f"{OIL_HOI}.0{POINTS.index(p) + 1}"},
        }, path)
        out.append(path)
        _check_workbook(path, p)
    return out


def _check_workbook(path, p):
    """Số hạt / điểm sương 7 bar code tính so với phiếu người dùng (AGENTS mục 11)."""
    import openpyxl
    wb = openpyxl.load_workbook(path)
    ws = wb["Tinh_Toan_Khi_Co_Ap_V6"]
    wb.save(path)
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        x = xl.Workbooks.Open(os.path.abspath(path))
        xl.CalculateFull()
        s = x.Worksheets("Tinh_Toan_Khi_Co_Ap_V6")
        got = [s.Range(a).Value for a in ("D4", "D5", "D6", "D7")]
        t2 = s.Range("G87").Value
        x.Save()
        x.Close()
    finally:
        xl.Quit()
    print(f"[build_136257] {p['sym']}: bụi code {[round(v) for v in got]} / phiếu {p['expect']}; "
          f"điểm sương 7 bar code {t2:.2f} / phiếu {p['t2_user']}")
    if [round(v) for v in got] != p["expect"] or abs(t2 - p["t2_user"]) > 0.05:
        print(f"[WARNING] [Data Mismatch] {p['sym']}: số code khác phiếu người dùng")


# ---------------------------------------------------------------------------
# Dossier
# ---------------------------------------------------------------------------
def make_dossier(xlsx: list):
    equip = [eq("oil_kit"), eq("lasair_iii_110_hpd2"), eq("cs_dp510"), eq("sas_pinocchio")]
    d = create_dossier_from_compressed_air_workbooks(
        xlsx, code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE,
        sample_time_vn=f"Ngày {SAMPLE_DATE} từ {START} đến {END}", sample_time_en=f"From {SAMPLE_DATE}",
        sub_no=1, client=CLIENT, personnel=PersonnelInfo(executor=EXECUTOR), equipments=equip,
        scope_vn=SCOPE_VN, scope_en=SCOPE_EN,
        standards_vn="ISO 8573-1:2010", standards_en="ISO 8573-1:2010",
        basis_vn="ISO 8573-1:2010", basis_en="ISO 8573-1:2010",
    )
    d.reg_date = REG_DATE
    d.procedure_vn = d.procedure_en = "QUATEST 3 3030:2025, N2.TC.KN.01"      # BBLM mục 8
    d.location_desc_vn, d.location_desc_en = LOCATION_VN, LOCATION_EN
    for loc, p in zip(d.locations, POINTS):
        loc.name_vn, loc.name_en = p["name_vn"], p["name_en"]
    d.photos = [{"path": _jpg(p["photo"], PHOTO_OPT), "caption_vn": "", "caption_en": ""} for p in POINTS]
    rd = d.results_data
    # người dùng 01/12/2026: "đang hoạt động và đang vận hành" (hệ thống khí nén / nhà xưởng)
    rd["system_status_vn"], rd["factory_status_vn"] = "Đang hoạt động", "Đang vận hành"
    rd["system_status_en"] = rd["factory_status_en"] = "In operation"
    print(f"[build_136257] tổng dầu {rd['oil']['rows']}")
    vs = KQTN["vi_sinh"]
    rd["kqtn_by_location"] = {p["sym"]: f"- Dầu hơi: xem tại phiếu {OIL_HOI}.0{i + 1}\n"
                                        f"- Dầu hạt: xem tại phiếu {OIL_HAT} (mẫu M{i + 1})" for i, p in enumerate(POINTS)}
    # ngày yêu cầu cấp = ngày KQTN (người dùng 27/11/2026, 136244); ngày gửi mẫu = ngày BBLM
    rd["kqtn"] = [{"so": so, "ngay": OIL_KQTN_DATE, "ngay_gui": SAMPLE_DATE, "ngay_nhan": OIL_KQTN_DATE,
                   "ngay_yc": OIL_KQTN_DATE,
                   "tre_han": tre_han_text(OIL_KQTN_DATE, SAMPLE_DATE, OIL_KQTN_DATE, PLACEHOLDER)}
                  for so in (OIL_HOI, OIL_HAT)]
    rd["kqtn"].append({"so": MICRO_KQTN[0], "ngay": MICRO_KQTN[1], "ngay_gui": SAMPLE_DATE, "ngay_nhan": MICRO_KQTN[1],
                       "ngay_yc": vs[1], "tre_han": tre_han_text(MICRO_KQTN[1], SAMPLE_DATE, vs[1], PLACEHOLDER)})
    rd["system_chain_vn"], rd["system_chain_en"] = SYSTEM_VN, SYSTEM_EN      # ghi chép tr. 5 (chưa chắc)
    rd["bckq_label"] = "khi nen"
    fmt = lambda v: f"{v:,}".replace(",", " ")
    for r, p in zip(rd["particles"]["rows"], POINTS):   # số hạt theo phiếu người dùng /2 (lệch code: xem docstring)
        r["values"][0], r["values"][1], r["values"][2] = (fmt(v) for v in p["expect"][:3])
        r["d_gt_50"] = p["expect"][3]
        print(f"[build_136257] hạt {r.get('values')} >5µm {r.get('d_gt_50')}")
    for r, p in zip(rd["dewpoint"]["rows"], POINTS):      # điểm sương 7 bar theo phiếu người dùng /1 (phần mềm CS)
        r["values"][3] = f"{p['t2_user']:.1f}".replace(".", ",")
        print(f"[build_136257] điểm sương {r.get('values')}")
    d.input_dir, d.output_dir, d.network_dir = INPUT_DIR, "", ""
    d.thuchien_dir = os.path.join(INPUT_DIR, "ThucHien")
    d.tbkq_dir = os.path.join(INPUT_DIR, "TBKQ")
    d.edoc_dir = os.path.join(d.tbkq_dir, "Edoc")
    d.pdf_dir = os.path.join(INPUT_DIR, "pdf")
    return d


# ---------------------------------------------------------------------------
# TBKQ — thêm mục vi sinh (nhiều vị trí) và khí vô cơ
# ---------------------------------------------------------------------------
def _clone_section(doc, is_en, title, header, rows, notes, widths):
    """Chép tiêu đề + bảng + Ghi chú của mục tổng dầu ra cuối phụ lục; bảng: header (list ô) + rows (list list ô,
    ô đầu None = gộp dọc với dòng trên)."""
    body = doc.element.body
    tbls = list(body.iterchildren(qn("w:tbl")))
    oil = next(t for t in tbls if ("Total oil content, mg/m" if is_en else "Hàm lượng tổng dầu, mg/m") in _ptext(t))
    oil_head = _prev_text_p(oil)
    gap, nxt = [], oil.getnext()
    while nxt is not None and not _is_note_table(nxt):
        gap.append(nxt)
        nxt = nxt.getnext()
    oil_note = nxt
    last_note = [t for t in body.iterchildren(qn("w:tbl")) if _is_note_table(t)][-1]
    anchor = last_note

    def put(el):
        nonlocal anchor
        anchor.addnext(el)
        anchor = el
        return el
    head = put(copy.deepcopy(oil_head))
    import re
    m = re.match(r"^(9\.2\.)(\d)\s", _ptext(oil_head).strip())
    if m:
        heads = [re.match(r"^9\.2\.(\d)\s", _ptext(p).strip()) for p in body.iterchildren(qn("w:p"))]
        title = f"9.2.{max(int(h.group(1)) for h in heads if h) + 1} {title}"
    _set_text(head, title)
    _keep(head)
    tbl = put(copy.deepcopy(oil))
    trs = tbl.findall(qn("w:tr"))
    proto_h, proto_d = trs[0], trs[1]
    for r in trs:
        tbl.remove(r)
    grid = tbl.find(qn("w:tblGrid"))
    total = sum(int(g.get(qn("w:w"))) for g in grid.findall(qn("w:gridCol")))
    for g in grid.findall(qn("w:gridCol")):
        grid.remove(g)
    ws = [round(total * w) for w in widths]
    for w in ws:
        g = grid.makeelement(qn("w:gridCol"), {qn("w:w"): str(w)})
        grid.append(g)

    def make_row(proto, cells):
        tr = copy.deepcopy(proto)
        tcs = tr.findall(qn("w:tc"))
        while len(tcs) < len(cells):
            tcs[-1].addnext(copy.deepcopy(tcs[-1]))
            tcs = tr.findall(qn("w:tc"))
        for tc in tcs[len(cells):]:
            tr.remove(tc)
        for tc, txt, w in zip(tr.findall(qn("w:tc")), cells, ws):
            tcPr = tc.get_or_add_tcPr()
            for gs in tcPr.findall(qn("w:gridSpan")):
                tcPr.remove(gs)
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is not None:
                tcW.set(qn("w:w"), str(w))
                tcW.set(qn("w:type"), "dxa")
            if isinstance(txt, tuple):
                _set_cell(tc, txt[0], txt[1])
            else:
                _set_cell(tc, "" if txt is None else txt)
        tbl.append(tr)
        return tr
    make_row(proto_h, header)
    prev = None
    for cells in rows:
        tr = make_row(proto_d, cells)
        tc0 = tr.findall(qn("w:tc"))[0]
        if cells[0] is None:
            _vmerge(tc0, False)
            if prev is not None:
                _vmerge(prev, True)
        else:
            prev = tc0
    _keep_rows(tbl.findall(qn("w:tr")))
    add_tbl_header_el(tbl)
    for g in gap:
        put(copy.deepcopy(g))
    note = put(note_rows(oil_note, notes))
    _keep_rows(note.findall(qn("w:tr"))[:-1])
    return head


def add_tbl_header_el(tbl):
    from docx.table import _Row
    add_tbl_header(_Row(tbl.findall(qn("w:tr"))[0], None))


def _accred(is_en):
    return "The performance field is accredited to ISO 17020 - VIAS 004." if is_en else \
        "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004."


def _add_micro(doc, is_en):
    body = doc.element.body
    last_param = "Concentration of particle sizes (0.1-5.0) µm." if is_en else "Nồng độ hạt bụi có kích thước (0,1-5,0) µm."
    for p in list(body.iter(qn("w:p"))):
        if _ptext(p).strip() == last_param:
            _set_text(p, last_param[:-1] + ";")
            extra = copy.deepcopy(p)
            p.addnext(extra)
            _set_text(extra, "Microbial contamination." if is_en else "Độ nhiễm bẩn vi sinh vật.")
    rows = []
    for p in POINTS:
        for i, (vn, en) in enumerate(MICRO):
            rows.append([p["sym"] if i == 0 else None, en if is_en else vn, MICRO_RES[p["sym"]][i][1 if is_en else 0]])
    header = ["Location" if is_en else "Vị trí thực hiện", "Parameter" if is_en else "Chỉ tiêu",
              ("Colony-forming units in compressed air, CFU/m³ " if is_en else "Số khuẩn lạc trong khí nén, CFU/m³ ", "(1)")]
    notes = [("●", _accred(is_en)),
             ("(1) …", "Result converted to reference conditions of absolute pressure of 1 bar and temperature of 20 °C "
                       "according to ISO 8573-7:2003." if is_en else
                       "Kết quả quy về điều kiện áp suất tuyệt đối 1 bar, nhiệt độ 20 °C theo ISO 8573-7:2003."),
             ("●", "The result is expressed as “No indication” when no target organism is detected in the sampled "
                   "compressed air." if is_en else
                   "Kết quả được biểu thị “Không có chỉ thị” khi không phát hiện vi sinh vật mục tiêu trong khí nén được lấy mẫu.")]
    _clone_section(doc, is_en, "Microbial contamination" if is_en else "Nhiễm bẩn vi sinh vật",
                   header, rows, notes, (0.18, 0.34, 0.48))


def _add_gas(doc, is_en):
    dec = (lambda s: s.replace(",", ".")) if is_en else (lambda s: s)
    rows = [[p["sym"]] + [dec(v) for v in p["gas"]] for p in POINTS]
    header = ["Location" if is_en else "Vị trí thực hiện", "CO, ppmv", "NOx (NO/NO2), ppmv", "SO2, ppmv", "CO2, ppmv"]
    notes = [("●", _accred(is_en)),
             ("●", "Measured on site with Kitagawa detector tubes." if is_en else
                   "Đo tại hiện trường bằng ống thử nhanh Kitagawa.")]
    head = _clone_section(doc, is_en, "Content of inorganic gases" if is_en else "Hàm lượng các khí vô cơ",
                          header, rows, notes, (0.2, 0.2, 0.2, 0.2, 0.2))
    # cả mục khí vô cơ tô vàng: BBLM không ghi chỉ tiêu / thiết bị (chờ người dùng chốt)
    el = head
    while el is not None:
        for r in el.iter(qn("w:r")):
            if r.findall(qn("w:t")):
                rpr = r.find(qn("w:rPr"))
                if rpr is None:
                    rpr = r.makeelement(qn("w:rPr"), {})
                    r.insert(0, rpr)
                if rpr.find(qn("w:highlight")) is None:
                    rpr.append(rpr.makeelement(qn("w:highlight"), {qn("w:val"): "yellow"}))
        el = el.getnext()
        if el is not None and el.tag == qn("w:sectPr"):
            break


def _keep_short_tables(doc):
    """AGENTS mục 3, 15: bảng kết quả ngắn (≤ 10 hàng) giữ trọn trang cùng tiêu đề và bảng Ghi chú; tiêu đề '9.2 Kết quả
    giám định' đi liền mục con đầu (không rớt lẻ cuối trang)."""
    body = doc.element.body
    for p in body.iterchildren(qn("w:p")):
        if _ptext(p).strip() in ("Kết quả giám định", "Inspection result", "Inspection results") or                 _ptext(p).strip().startswith(("9.2 Kết quả", "9.2. Kết quả", "9.2 Inspection", "9.2. Inspection")):
            _keep(p)
    for tbl in body.iterchildren(qn("w:tbl")):
        if tbl is body.find(qn("w:tbl")) or _is_note_table(tbl):
            continue
        rows = tbl.findall(qn("w:tr"))
        for r0, r1 in zip(rows, rows[1:]):       # dòng số hạt đi liền dòng "d > 5,0 µm" của cùng vị trí
            if "5,0 µm:" in _ptext(r1) or "5.0 µm:" in _ptext(r1):
                _keep_rows([r0])
        if len(rows) > 8 or tbl.find(".//" + qn("w:drawing")) is not None:
            continue
        _keep_rows(rows)                                  # cả bảng + kéo theo bảng Ghi chú ngay sau
        nxt = tbl.getnext()
        while nxt is not None and nxt.tag == qn("w:p") and not _ptext(nxt).strip():
            _keep(nxt)
            nxt = nxt.getnext()
        if _is_note_table(nxt):
            _keep_rows(nxt.findall(qn("w:tr"))[:-1])


def build_tbkq(d, is_en: bool) -> str:
    src = CompressedAirHandler(d).build_tbkq(is_en=is_en)
    doc = Document(src)
    _add_micro(doc, is_en)
    _renumber_note3(doc)
    _fix_cover_lists(doc)
    shrink_cover_break(doc, compact=True)
    _keep_headings_with_tables(doc)
    _keep_short_tables(doc)
    _superscript_note_marks(doc)
    _highlight_placeholders(doc)
    _highlight_text(doc, UNSURE)
    style_note_tables(doc)
    dst = os.path.join(os.path.dirname(src), f"TBKQ - {'en' if is_en else 'viet'} - khi nen - {CODE}.docx")
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)
    print(f"[build_136257] TBKQ {'EN' if is_en else 'VN'} -> {dst}")
    return dst


# ---------------------------------------------------------------------------
# BCKQ
# ---------------------------------------------------------------------------
def build_bckq(d) -> str:
    out = BCKQBuilder(d).build(out_name=f"BCKQ - 1 - khi nen - {CODE}.docx")
    doc = Document(out)
    body = doc.element.body
    _replace_in_paragraphs(body, {
        f"phiếu Tính toán kết quả nồng độ hạt bụi số {CODE} ngày {CERT_DATE}":
            f"phiếu Tính toán kết quả nồng độ hạt bụi số {PHIEU_DUST}",
        f"phiếu Tính toán kết quả nhiệt độ điểm sương số {CODE} ngày {CERT_DATE}":
            f"phiếu Tính toán kết quả nhiệt độ điểm sương số {PHIEU_DEW}",
        "nhà máy đang hoạt động sản xuất": "nhà máy đang vận hành",          # người dùng 01/12/2026
        **{f"Xem tại phiếu Kết quả tính toán số {CODE} - {p['sym']} ngày {CERT_DATE}": f"Xem tại phiếu {PHIEU_OIL}"
           for p in POINTS},
        "Nồng độ hạt bụi có kích thước (0,1-5,0) µm.":
            "Nồng độ hạt bụi có kích thước (0,1-5,0) µm; Độ nhiễm bẩn vi sinh vật.",
    })
    kids = list(body.iterchildren(qn("w:p")))
    dp_head = next(p for p in kids if _ptext(p).strip() == "Nhiệt độ điểm sương")
    dp_ref = dp_head.getnext()
    vs = KQTN["vi_sinh"][0]
    blocks = [
        ("Vi sinh trong khí nén", [
            f"Xem tại phiếu KQTN số {vs}.01 đến .04 ngày {MICRO_KQTN[1]} (mẫu VSKN1 – VSKN4 = KN1 – KN4; thể tích lấy mẫu "
            "500 lít): tổng số vi sinh vật hiếu khí, tổng số nấm men < 1 CFU/đĩa ở cả 4 vị trí; tổng số nấm mốc < 1 CFU/đĩa "
            "(KN1, KN3, KN4), 1 CFU/đĩa (KN2 → hiệu chỉnh Feller 218 lỗ: 2 CFU/m³).",
            "- KQ được biểu thị < 1 CFU/đĩa → không phát hiện vi sinh vật mục tiêu trong thể tích khí nén được lấy mẫu "
            "~ Không có chỉ thị.",
            f"- KQTN của mẫu Blank (phiếu {vs}.05): < 1 CFU/đĩa (tổng số vi sinh vật hiếu khí, tổng số nấm men, tổng số "
            "nấm mốc) → môi trường lấy mẫu đảm bảo kết quả."]),
        ("Hàm lượng tổng dầu (KQTN)", [
            f"Dầu hơi: phiếu KQTN số {OIL_HOI}.01 đến .04 ngày {OIL_KQTN_DATE} (dầu hơi 1 – 4 = KN1 – KN4): KPH (giới hạn "
            "phát hiện 5 µg/ống than).",
            f"Dầu hạt: phiếu KQTN số {OIL_HAT} ngày {OIL_KQTN_DATE} (M1 – M4 = KN1 – KN4): M1 – M3 KPH (giới hạn phát hiện "
            "0,01 mg), M4 < 0,02 mg (dưới giới hạn định lượng) → tổng dầu < 0,01 mg/m³ (Class 1) ở cả 4 vị trí.",
            f"- KQTN của mẫu Blank dầu hơi (phiếu {OIL_HOI}.05): KPH (giới hạn phát hiện 5 µg/ống than) → môi trường lấy "
            "mẫu đảm bảo kết quả."]),
    ]
    anchor = dp_ref
    for title, lines in blocks:
        head = copy.deepcopy(dp_head)
        anchor.addnext(head)
        _set_text(head, title)
        _keep(head)
        anchor = head
        for i, line in enumerate(lines):
            p = copy.deepcopy(dp_ref)
            anchor.addnext(p)
            _set_text(p, line)
            if i < len(lines) - 1:
                _keep(p)
            anchor = p
    _keep_headings_with_tables(doc)
    for t in doc.tables[1:]:
        if len(t.rows) > 1 and t.rows[0].cells[0].text.strip().startswith("Vị trí"):
            add_tbl_header(t.rows[0])
    for p in doc.paragraphs:
        if p.text.strip().startswith(("Báo cáo của GĐV", "Gửi mẫu thử nghiệm", "- Hình ảnh", "- Sơ đồ",
                                      "Kết quả đo đạc", "Hàm lượng tổng dầu", "Nồng độ hạt bụi")):
            p.paragraph_format.keep_with_next = True
    _highlight_placeholders(doc)
    _highlight_text(doc, UNSURE)
    doc.save(out)
    print(f"[build_136257] BCKQ -> {out}")
    return out


def split_edoc() -> list:
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edoc = os.path.join(INPUT_DIR, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    out = []
    for src, name in ((SCAN_BBLM, "BBLM"), (SCAN_GC, "Ghi Chep")):
        pdf = fitz.open()
        pdf.insert_pdf(fitz.open(src))
        fn = f"{CODE6} - {name}.pdf"
        finish_edoc(pdf, INPUT_DIR, fn)          # bỏ trang trắng (ghi chép tr. 4)
        pdf.save(os.path.join(edoc, fn))
        out.append(os.path.join(edoc, fn))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    xlsx = build_workbooks()
    d = make_dossier(xlsx)
    assign_cert_numbers([d])
    d.ensure_output_directories()
    split_edoc()
    from tongdau_phieu import build_tongdau_phieu
    oil_xlsx, oil_res = build_tongdau_phieu(CODE, 3, OIL_KQTN_DATE, [
        {"sym": p["sym"], "temp": round((p["dew"]["temp_start"] + p["dew"]["temp_end"]) / 2, 2),
         "flow_hat": 35, "flow_hoi": 1, "time_hat": 240, "time_hoi": 240,
         "kq_hat": OIL_RES[p["sym"]][0], "kq_hoi": OIL_RES[p["sym"]][1]} for p in POINTS], d.thuchien_dir)
    for r in d.results_data["oil"]["rows"]:
        if str(oil_res.get(r["loc"])) != str(r["val"]):
            print(f"[WARNING] [Data Mismatch] tổng dầu {r['loc']}: phiếu /3 {oil_res.get(r['loc'])} / TBKQ {r['val']}")
    docs = [build_bckq(d), build_tbkq(d, False), build_tbkq(d, True)]
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(d).export_files(docs)
        PDFExporter(d).export_excel_files([oil_xlsx])
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
