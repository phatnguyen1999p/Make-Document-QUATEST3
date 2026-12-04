# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D141070 - Công ty TNHH Rohto-Mentholatum (Việt Nam) (18/11/2026) — khí nén, 2 vị trí KN1, KN2, 1 chứng thư
(VN + EN): nồng độ hạt (AeroTrak 9350 + HPD III), điểm sương (DP510 + CS16), tổng dầu (lấy mẫu), vi sinh khí nén
(Pinocchio Super II), khí vô cơ đo nhanh (ống Kitagawa — ghi chép).

Nguồn (Input/141070 — chép từ thư mục hồ sơ trên Z 23/11/2026, chỉ đọc):
  0. Q326D141070 - BBLM.pdf — BM3030.02 2 trang: ngày 18/11/2026; PYC Q326D141070 ngày 04/11/2026; Công Ty TNHH
      Rohto-Mentholatum (Việt Nam); địa chỉ = địa điểm "Số 16 VSIP đường số 5, Khu công nghiệp Việt Nam - Singapore,
      Phường Thuận Giao, Thành phố Hồ Chí Minh"; "Lấy mẫu, phân tích hàm lượng tổng dầu trong khí nén"; 9h00 – 15h00;
      thiết bị giấy lọc Pall + ORBO, Aero Trak 9350 + HPD III, DP 510 + CS16, Pinocchio Super II; QUATEST3 3030:2025;
      N2.TC.KN.01; vị trí 1 "Chuyền vô chai thuốc nhỏ mắt 3 - Điểm chiết rót", vị trí 2 "Chuyền vô chai thuốc nhỏ mắt 2
      - Điểm chiết rót" (viết tay) — bụi, điểm sương (đo), tổng dầu, vi sinh TPC/men/mốc (lấy mẫu). Người thực hiện
      ký "NK Toàn".
  0. Q326D141070 - ghi chep.pdf — BM3030.01 3 trang (+1 trang trắng): vị trí 1: AeroTrak zero 1346 / đo 1347, 50 L/ph,
      20 phút, 3,8 bar; điểm sương 10h01 – 10h27, 5,0 °C tại 3,8 bar, khí 25,0 °C; dầu 35 / 0,1 L/ph, 10h00 – 14h00,
      MTTN/HDTN -1; vi sinh 100 L/ph, 5 phút, đĩa 1, blank 3; "Đo khí: CO < 5 ppm, NH4(?) < 0,5 ppm, SO2 < 0,5 ppm,
      CO2 350 ppm". Vị trí 2: zero 1344 / đo 1345, 53 L/ph; điểm sương 11h19 – 11h39, 6,8 °C tại 3,8 bar, khí 25,6 °C;
      dầu 10h15 – 14h15, -2; vi sinh đĩa 2; "CO < 5, NOx < 0,5, SO2 < 0,5, CO2 350 ppm".
  0. Q326D141070 - tinh toan diem suong.pdf (phiếu Q326D141070/1 ngày 22/11/2026, người dùng) và
      1. Q326D141070 - tinh toan diem suong KN1/KN2.xlsx — KN1: T1 4,16 / 5,82 °C, khí 25,83 / 24,24 °C, 3,74 / 3,75 bar,
      10h06 / 10h27, quy đổi 7 bar 12,7 °C; KN2: 6,60 / 7,03 °C, 25,68 / 25,56 °C, 3,79 / 3,78 bar, 11h19 / 11h39, 14,51 °C.
  0. Q326D141070 - tinh toan bui.pdf (phiếu Q326D141070/2 ngày 22/11/2026, người dùng) — AeroTrak 9350-02 Δ, #/m³:
      KN1 #1347: 83, 39, 13, 17, 0, 2 -> quy đổi (×1,017): 84, 40, 31, 2; KN2 #1345: 1082, 165, 51, 85, 13, 1 -> (×1,019)
      1103, 168, 152, 1.
  Q326D141070 - thu nghiem/PYC-…N2.2/.3/.4.pdf — PYC thử nghiệm: HDTN26014803 (dầu hạt 1, 2), MTTN26021831 (dầu hơi 1, 2,
      Blank) dự kiến trả 27/11/2026; VSTN26029763 (VSKN 1, 2, Blank: nấm men, nấm mốc, TSVSV hiếu khí) dự kiến 30/11/2026.
  0. KN1.jpg, 0. KN2.jpg — ảnh vị trí (người dùng đặt ở gốc).
  2 - TBKQ - …docx, 2. BCKQTĐ.docx — form hồ sơ khác (Mekophar, Trust Farma): chỉ tham khảo trình bày (bảng khí vô cơ).
  KQTN: vi sinh VSTN26029763 (26/11), dầu HDTN26014803 (30/11), MTTN26021831 (01/12).

Quyết định của người dùng (23/11/2026):
  - Khí vô cơ: "có ghi, NOx" -> giữ mục khí vô cơ + ống Kitagawa (bỏ tô vàng); KN1 "NH4" là NOx.
  - Tên tiếng Anh khách hàng AI dịch: "oke, tô vàng lên" -> tô vàng tên EN trong TBKQ EN.
  - (27/11/2026) "có KQTN rồi" -> điền vi sinh VSTN26029763 (26/11/2026, tất cả < 1 CFU/đĩa); KQTN dầu HDTN26014803,
    MTTN26021831 chưa có trên Z -> tổng dầu vẫn trống, ngày ban hành = ngày dựng.
  - (01/12/2026) "có KQTN rồi" -> điền tổng dầu HDTN26014803 (30/11) + MTTN26021831 (01/12): KN1, KN2 < 0,01 mg/m³
    Class 1; phiếu tổng dầu /3 (tongdau_phieu.py); ngày ban hành = ngày dựng (AGENTS mục 2, 01/12/2026).
  - (01/12/2026) trạng thái "Ghi như 136257" -> hệ thống khí nén "Đang hoạt động", nhà xưởng "Đang vận hành".

Suy luận của AI (cần người dùng xác nhận — tô vàng / ……… trong file):
  - 1 chứng thư cho cả 2 vị trí; TBKQ VN + EN (không có PYC giám định mục 15).
  - KN1 = vị trí 1 (chuyền 3), KN2 = vị trí 2 (chuyền 2) — theo giờ đo trên phiếu người dùng.
  - Nội dung yêu cầu ghi "Lấy mẫu/ phân tích chất lượng khí nén" (BBLM chỉ ghi "… hàm lượng tổng dầu …").
  - Khí vô cơ (CO, NOx, SO2, CO2) đưa vào TBKQ như form Trust Farma; KN1 chữ viết tay "NH4" đọc là NOx; thiết bị ống
    Kitagawa (BBLM không ghi) — cả mục tô vàng.
  - Trạng thái hệ thống khí nén / nhà xưởng: ghi chép, BBLM không đánh dấu -> ………
  - (đã xong) Tên tiếng Anh: người dùng 02/12/2026 cho MST 3700239769 -> tra MST: tên VN + địa chỉ khớp 100 % (EXACT_MATCH),
    NNT đang hoạt động; tên quốc tế "ROHTO-MENTHOLATUM (VIETNAM) CO., LTD" -> "Rohto-Mentholatum (Vietnam) Co., Ltd".

Chạy:  python build_141070.py [--pdf]
Không đồng bộ ổ mạng Z: trong code (network_dir để trống) — chép lên Z theo AGENTS mục 0.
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

CODE, CODE6 = "Q326D141070", "141070"
REG_DATE = "04/11/2026"            # BBLM mục 1
SAMPLE_DATE = "18/11/2026"         # BBLM, ghi chép
START, END = "09:00", "15:00"      # BBLM mục 6
CERT_DATE = date.today().strftime("%d/%m/%Y")   # chưa có KQTN -> ngày dựng (AGENTS mục 2)
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
SCAN_BBLM = os.path.join(INPUT_DIR, "0. Q326D141070 - BBLM.pdf")
SCAN_GC = os.path.join(INPUT_DIR, "0. Q326D141070 - ghi chep.pdf")
PHOTO_OPT = os.path.join(INPUT_DIR, "photo", "_optimized")
PHIEU_DEW = f"{CODE}/1 ngày 22/11/2026"      # phiếu người dùng
PHIEU_DUST = f"{CODE}/2 ngày 22/11/2026"
KQTN = {"dau_hat": ("HDTN26014803", "27/11/2026"), "dau_hoi": ("MTTN26021831", "27/11/2026"),
        "vi_sinh": ("VSTN26029763", "30/11/2026")}          # (mã ROD, ngày dự kiến trả) — PYC thử nghiệm

CLIENT = ClientInfo(
    name_vn="Công ty TNHH Rohto-Mentholatum (Việt Nam)",                                   # BBLM
    name_en="Rohto-Mentholatum (Vietnam) Co., Ltd",          # tên quốc tế theo MST 3700239769 (người dùng 02/12/2026)
    address_vn="Số 16 VSIP đường số 5, Khu công nghiệp Việt Nam - Singapore, phường Thuận Giao, Thành phố Hồ Chí Minh",
    address_en="No. 16 VSIP, Street No. 5, Vietnam - Singapore Industrial Park, Thuan Giao ward, Ho Chi Minh City",
)
LOCATION_VN = f"Nhà máy của {CLIENT.name_vn} - {CLIENT.address_vn}"     # BBLM mục 5 = địa chỉ
LOCATION_EN = f"Factory of {CLIENT.name_en} - {CLIENT.address_en}"
EXECUTOR = "Toàn"                  # BBLM: ký "NK Toàn"

POINTS = [
    {"sym": "KN1", "name_vn": "Chuyền vô chai thuốc nhỏ mắt 3 - Điểm chiết rót",
     "name_en": "Eye drop bottle filling line 3 - Filling point",
     "dust": [83, 39, 13, 17, 0, 2], "expect": [84, 40, 31, 2],          # phiếu /2: Δ #/m³ -> quy đổi
     "dew": {"dewp_start": 4.16, "dewp_end": 5.82, "temp_start": 25.83, "temp_end": 24.24,
             "pres_start": 3.74, "pres_end": 3.75, "time_start": "Lúc 10h06", "time_end": "Lúc 10h27"},
     "t2_user": 12.7, "photo": os.path.join(INPUT_DIR, "0. KN1.jpg"),
     "gas": ("< 5", "< 0,5", "< 0,5", "350")},                            # CO, NOx, SO2, CO2 (ppm) — ghi chép
    {"sym": "KN2", "name_vn": "Chuyền vô chai thuốc nhỏ mắt 2 - Điểm chiết rót",
     "name_en": "Eye drop bottle filling line 2 - Filling point",
     "dust": [1082, 165, 51, 85, 13, 1], "expect": [1103, 168, 152, 1],
     "dew": {"dewp_start": 6.60, "dewp_end": 7.03, "temp_start": 25.68, "temp_end": 25.56,
             "pres_start": 3.79, "pres_end": 3.78, "time_start": "Lúc 11h19", "time_end": "Lúc 11h39"},
     "t2_user": 14.51, "photo": os.path.join(INPUT_DIR, "0. KN2.jpg"),
     "gas": ("< 5", "< 0,5", "< 0,5", "350")},
]
# Vi sinh khí nén — KQTN VSTN26029763 (26/11/2026, nhận mẫu 18/11): .01 VSKN 1 = KN1, .02 VSKN 2 = KN2, .03 Blank — tất cả
# < 1 CFU/đĩa (100 L/phút x 5 phút = 500 L, ghi chép) -> "Không có chỉ thị".
MICRO_KQTN = ("VSTN26029763", "26/11/2026")
# Tổng dầu — dầu hạt HDTN26014803 (30/11/2026) M1, M2 KPH (LOD 0,01 mg); dầu hơi MTTN26021831 (01/12/2026) .01 "DẦU HƠI 1",
# .02 "DẦU HƠI 2" KPH (LOD 5 µg/ống), .03 Blank KPH. M1/M2, dầu hơi 1/2 = KN1/KN2 theo thứ tự (như VSKN 1/2) — suy luận.
# Phiếu KQTN ghi ngày nhận mẫu 11/11/2026 (trước ngày lấy mẫu 18/11) -> ngày gửi mẫu theo BBLM 18/11 (như 136257).
OIL_HAT, OIL_HOI = ("HDTN26014803", "30/11/2026"), ("MTTN26021831", "01/12/2026")
OIL_RES = {"KN1": ("< 10", "< 5"), "KN2": ("< 10", "< 5")}     # µg/mẫu
# phiếu tổng dầu /3 (form 110632, tongdau_phieu.py — như 136257, người dùng 01/12/2026)
PHIEU_OIL = f"Kết quả tính toán hàm lượng tổng dầu số {CODE}/3 ngày {OIL_HOI[1]}"
MICRO = [("Tổng số vi sinh vật hiếu khí", "Total aerobic microorganisms"),
         ("Tổng số nấm men", "Total yeasts"),
         ("Tổng số nấm mốc", "Total molds")]
KITAGAWA_VN = "Ống thử nhanh Kitagawa (No. 600SP, 601SP, 175U, 103SE)"      # form Trust Farma (BBLM không ghi)
KITAGAWA_EN = "Kitagawa detector tube (600SP, 601SP, 175U, 103SE)"


# ---------------------------------------------------------------------------
# Phiếu tạm (chỉ để code đọc số liệu + xếp loại ISO 8573-1; phiếu chính thức là phiếu người dùng /1, /2)
# ---------------------------------------------------------------------------
def build_workbooks() -> list:
    tmp = tempfile.mkdtemp(prefix="kn141070_")
    out = []
    for p in POINTS:
        path = os.path.join(tmp, f"{CODE} - {p['sym']} - TinhToanKhiNen.xlsx")
        build_compressed_air_workbook({
            "code": CODE, "point_label": p["sym"], "cert_date": CERT_DATE,
            "location_name": p["name_vn"], "location_symbol": p["sym"],
            "dewpoint": dict(p["dew"]),
            "dust": {"device": "AeroTrak 9350", "raw_channels": p["dust"], "mode": "diff", "dilution_factor": 1.0},
            "oil": {"flow_aerosol": 35, "flow_vapor": 1, "time_aerosol": 240, "time_vapor": 240,   # 1 L/phút: ghi chép "01 l/phút" (người dùng 02/12/2026; trước ghi nhầm 0,1)
                    "kqtn_aerosol": OIL_RES[p["sym"]][0], "kqtn_vapor": OIL_RES[p["sym"]][1],
                    "kqtn_no_aerosol": OIL_HAT[0], "kqtn_no_vapor": f"{OIL_HOI[0]}.0{POINTS.index(p) + 1}"},
        }, path)
        out.append(path)
        _check_workbook(path, p)
    return out


def _check_workbook(path, p):
    """Số hạt / điểm sương 7 bar code tính so với phiếu người dùng (AGENTS mục 11)."""
    import openpyxl
    wb = openpyxl.load_workbook(path)
    ws = wb["Tinh_Toan_Khi_Co_Ap_V6"]
    for cell, ref in (("D4", "C68"), ("D5", "D68"), ("D6", "E68"), ("D7", "F68")):
        ws[cell].value = f"={ref}"
    ws["C4"].value = "- Kích thước 0,3 - 0,5 µm"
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
    print(f"[build_141070] {p['sym']}: bụi code {[round(v) for v in got]} / phiếu {p['expect']}; "
          f"điểm sương 7 bar code {t2:.2f} / phiếu {p['t2_user']}")
    if [round(v) for v in got] != p["expect"] or abs(t2 - p["t2_user"]) > 0.05:
        print(f"[WARNING] [Data Mismatch] {p['sym']}: số code khác phiếu người dùng")


# ---------------------------------------------------------------------------
# Dossier
# ---------------------------------------------------------------------------
def make_dossier(xlsx: list):
    equip = [eq("oil_kit"), eq("aerotrak_9350_hpd3"), eq("cs_dp510"), eq("sas_pinocchio"),
             Equipment(name_vn=KITAGAWA_VN, name_en=KITAGAWA_EN)]
    d = create_dossier_from_compressed_air_workbooks(
        xlsx, code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE,
        sample_time_vn=f"Ngày {SAMPLE_DATE} từ {START} đến {END}", sample_time_en=f"From {SAMPLE_DATE}",
        sub_no=1, client=CLIENT, personnel=PersonnelInfo(executor=EXECUTOR), equipments=equip,
        scope_vn="Lấy mẫu/ phân tích chất lượng khí nén", scope_en="Sampling/ analyzing compressed air quality",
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
    # người dùng 01/12/2026 "Ghi như 136257": hệ thống khí nén "Đang hoạt động", nhà xưởng "Đang vận hành"
    rd["system_status_vn"], rd["factory_status_vn"] = "Đang hoạt động", "Đang vận hành"
    rd["system_status_en"] = rd["factory_status_en"] = "In operation"
    print(f"[build_141070] tổng dầu {rd['oil']['rows']}")
    vs = KQTN["vi_sinh"]
    rd["kqtn_by_location"] = {p["sym"]: f"- Dầu hơi: xem tại phiếu {OIL_HOI[0]}.0{i + 1}\n"
                                        f"- Dầu hạt: xem tại phiếu {OIL_HAT[0]} (mẫu M{i + 1})" for i, p in enumerate(POINTS)}
    # ngày gửi mẫu = BBLM, ngày yêu cầu cấp = ngày KQTN của phiếu (người dùng 27/11, 01/12/2026)
    rd["kqtn"] = [{"so": so, "ngay": ng, "ngay_gui": SAMPLE_DATE, "ngay_nhan": ng, "ngay_yc": ng,
                   "tre_han": tre_han_text(ng, SAMPLE_DATE, ng, PLACEHOLDER)} for so, ng in (OIL_HOI, OIL_HAT)]
    rd["kqtn"].append({"so": MICRO_KQTN[0], "ngay": MICRO_KQTN[1], "ngay_gui": SAMPLE_DATE, "ngay_nhan": MICRO_KQTN[1],
                       "ngay_yc": vs[1], "tre_han": tre_han_text(MICRO_KQTN[1], SAMPLE_DATE, vs[1], PLACEHOLDER)})
    rd["bckq_label"] = "khi nen"
    for r in rd["particles"]["rows"]:
        print(f"[build_141070] hạt {r.get('values')} >5µm {r.get('d_gt_50')} {r.get('class')}")
    for r, p in zip(rd["dewpoint"]["rows"], POINTS):      # điểm sương 7 bar theo phiếu người dùng /1 (phần mềm CS)
        r["values"][3] = f"{p['t2_user']:.1f}".replace(".", ",")
        print(f"[build_141070] điểm sương {r.get('values')}")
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
    last_param = "Concentration of particle sizes (0.3-5.0) µm." if is_en else "Nồng độ hạt bụi có kích thước (0,3-5,0) µm."
    for p in list(body.iter(qn("w:p"))):
        if _ptext(p).strip() == last_param:
            _set_text(p, last_param[:-1] + ";")
            extra = copy.deepcopy(p)
            p.addnext(extra)
            _set_text(extra, "Microbial contamination;" if is_en else "Độ nhiễm bẩn vi sinh vật;")
            gas = copy.deepcopy(p)
            extra.addnext(gas)
            _set_text(gas, "Content of inorganic gases." if is_en else "Hàm lượng các khí vô cơ.")
    rows = []
    for p in POINTS:
        for i, (vn, en) in enumerate(MICRO):
            rows.append([p["sym"] if i == 0 else None, en if is_en else vn, "No indication" if is_en else "Không có chỉ thị"])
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
    return head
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
        if len(rows) > 10 or tbl.find(".//" + qn("w:drawing")) is not None:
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
    _drop_system_and_photo(doc, is_en)
    print(f"[build_141070] tiêu đề cột 0,3 µm: {_aerotrak_band_headers(doc)} chỗ")
    _add_micro(doc, is_en)
    _add_gas(doc, is_en)
    _renumber_note3(doc)
    _fix_cover_lists(doc)
    shrink_cover_break(doc, compact=True)
    _keep_headings_with_tables(doc)
    _keep_short_tables(doc)
    _superscript_note_marks(doc)
    _highlight_placeholders(doc)
    if is_en:
        pass                                         # tên EN đã đối chiếu MST 3700239769 (02/12/2026) -> bỏ tô vàng
    style_note_tables(doc)
    dst = os.path.join(os.path.dirname(src), f"TBKQ - {'en' if is_en else 'viet'} - khi nen - {CODE}.docx")
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)
    print(f"[build_141070] TBKQ {'EN' if is_en else 'VN'} -> {dst}")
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
        "(0,1-5,0) µm": "(0,3-5,0) µm",
        "nhà máy đang hoạt động sản xuất": "nhà máy đang vận hành",          # người dùng 01/12/2026
        **{f"Xem tại phiếu Kết quả tính toán số {CODE} - {p['sym']} ngày {CERT_DATE}": f"Xem tại phiếu {PHIEU_OIL}"
           for p in POINTS},
        "Nồng độ hạt bụi có kích thước (0,3-5,0) µm.":
            "Nồng độ hạt bụi có kích thước (0,3-5,0) µm; Độ nhiễm bẩn vi sinh vật; Hàm lượng các khí vô cơ.",
    })
    kids = list(body.iterchildren(qn("w:p")))
    dp_head = next(p for p in kids if _ptext(p).strip() == "Nhiệt độ điểm sương")
    dp_ref = dp_head.getnext()
    vs = KQTN["vi_sinh"][0]
    blocks = [
        ("Vi sinh trong khí nén", [
            f"Xem tại phiếu KQTN số {vs}.01, .02 ngày {MICRO_KQTN[1]} (mẫu VSKN 1 = KN1, VSKN 2 = KN2; thể tích lấy mẫu "
            "500 lít): tổng số vi sinh vật hiếu khí, tổng số nấm men, tổng số nấm mốc đều < 1 CFU/đĩa.",
            "- KQ được biểu thị < 1 CFU/đĩa → không phát hiện vi sinh vật mục tiêu trong thể tích khí nén được lấy mẫu "
            "~ Không có chỉ thị.",
            f"- KQTN của mẫu Blank (phiếu {vs}.03): < 1 CFU/đĩa (tổng số vi sinh vật hiếu khí, tổng số nấm men, tổng số "
            "nấm mốc) → môi trường lấy mẫu đảm bảo kết quả."]),
        ("Hàm lượng tổng dầu (KQTN)", [
            f"Dầu hơi: phiếu KQTN số {OIL_HOI[0]}.01, .02 ngày {OIL_HOI[1]} (dầu hơi 1, 2 = KN1, KN2): KPH (giới hạn phát "
            "hiện 5 µg/ống than).",
            f"Dầu hạt: phiếu KQTN số {OIL_HAT[0]} ngày {OIL_HAT[1]} (M1, M2 = KN1, KN2): KPH (giới hạn phát hiện 0,01 mg) "
            "→ tổng dầu < 0,01 mg/m³ (Class 1) ở cả 2 vị trí.",
            f"- KQTN của mẫu Blank dầu hơi (phiếu {OIL_HOI[0]}.03): KPH (giới hạn phát hiện 5 µg/ống than) → môi trường "
            "lấy mẫu đảm bảo kết quả."]),
        ("Hàm lượng các khí vô cơ", [
            f"Đo tại hiện trường bằng ống thử nhanh Kitagawa (xem tại phiếu Ghi chép giám định tại hiện trường số {CODE} "
            f"ngày {SAMPLE_DATE}): " + "; ".join(
                f"{p['sym']}: CO {p['gas'][0]}, NOx {p['gas'][1]}, SO2 {p['gas'][2]}, CO2 {p['gas'][3]} ppm" for p in POINTS)
            + "."]),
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
    doc.save(out)
    print(f"[build_141070] BCKQ -> {out}")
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
    oil_xlsx, oil_res = build_tongdau_phieu(CODE, 3, OIL_HOI[1], [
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
