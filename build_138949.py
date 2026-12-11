# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D138949 - Chi nhánh Công ty TNHH Olam Việt Nam tại Phú Yên (12/11/2026) — 2 chứng thư (như 2026 đợt trước,
hồ sơ 110632): /1 khí nén (KN), /2 khí nitơ (N). TBKQ VN + EN.

Nguồn (Input/138949 — chép từ thư mục hồ sơ trên Z 23/11/2026, chỉ đọc):
  0. Q326D138949 - BBLM.pdf — 4 trang: tr. 1–2 ghi chép (BM3030.01 tr. 1–2), tr. 3–4 BBLM (BM3030.02): ngày 12/11/2026;
      PYC Q326D138949 ngày 30/10/2026; Chi Nhánh Công Ty Trách Nhiệm Hữu Hạn Olam Việt Nam Tại Phú Yên; địa chỉ = địa điểm
      "Lô E1, E2, E3, E4 Khu Công nghiệp Hòa Hiệp, Phường Hòa Hiệp, Tỉnh Đắk Lắk"; "Lấy mẫu, đo nồng độ hạt bụi, nhiệt độ
      điểm sương, hàm lượng tổng dầu và độ nhiễm bẩn vi sinh trong khí nén và khí Nitơ"; 8h15 – 15h00; Pall + ORBO,
      Lasair III 110 + HPD II, DP 510 + CS16, Pinocchio Super II; N2.TC.KN.01. Vị trí 1 "Khí nén khu vực đóng gói PST":
      bụi 0,1 – 5,0 µm, điểm sương (đo), tổng dầu (dầu hạt, dầu hơi), vi sinh 1. Vị trí 2 "Khí nitơ đầu ra máy tạo nitơ
      PSA": N2, O2, tạp chất (lấy mẫu), độ ẩm, NOx, CO (đo), vi sinh 2. Người thực hiện ký "NK Toàn".
  0. Q326D138949 - ghi chep.pdf — ghi chép tr. 3 (vi sinh N: đĩa 2, blank 3) + trang trắng.
      Ghi chép tr. 2: khí nitơ CO < 5 ppm, NO/NO2 < 0,5 ppm, bình DKTN26006360; điểm sương N 11h26 – 11h45, −43,3 °C tại 6,0 bar.
  0. Q326D138949 - tinh toan diem suong.pdf (phiếu Q326D138949/1 ngày 18/11/2026, người dùng) + 1. … khi nen / khi nito.xlsx:
      KN: T1 −2,64 / −2,31 °C, khí 22,62 / 21,99 °C, 5,43 / 5,68 bar, 10h22 / 10h42, quy đổi 7 bar −0,09 °C;
      N: T1 −41,91 / −44,66 °C, khí 27,03 / 28,45 °C, 6,33 / 5,60 bar, 11h26 / 11h45, hàm lượng nước 12,6 ppm.
  0. Q326D138949 - tinh toan bui.pdf (phiếu Q326D138949/2 ngày 18/11/2026, người dùng) — Lasair III Δ N/m³, file đo
      14:16 – 14:51: 190 323, 139 379, 65 170, 127 939, 278 226, 222 917, 44 037, 0 -> quy đổi 807 352, 224 674, 44 384, 0.
  Q326D138949 - TBKQ/Q326D138949 - edoc/KQ-…-VSTN26028994.01/.02/.03.pdf — KQTN vi sinh ngày 20/11/2026 (nhận mẫu
      13/11/2026): VSKN 1 (KN), VSKN 2 (N), Blank — Enterobacteriaceae, nấm men, nấm mốc, TSVSV hiếu khí < 1 CFU/đĩa.
  Q326D138949 - thu nghiem/PYC-…N2.1–N2.4 — VSTN26028994 (dự kiến 16/11/2026), DKTN26006360 (khí nitơ: N2, tạp chất,
      hydrocacbon; dự kiến 13/11/2026), HDTN26014393 (dầu hạt), MTTN26021111 (dầu hơi + Blank) — dự kiến 16/11/2026.
  photo/kn.jpg, photo/N.jpg — ảnh vị trí.
  2. TBKQ - 1/2 - vn/en - Q326D110632.docx, 2. BCKQTĐ - 1/2 - Q326D110632.docx — chứng thư đợt trước cùng khách:
      /2 khí nitơ dùng làm form (điền số liệu đợt này); /1 khí nén dựng bằng Core như các hồ sơ khí nén.
  KQTN tổng dầu: MTTN26021111 (dầu hơi, 30/11/2026) KPH, HDTN26014393 (dầu hạt, 30/11/2026) KPH -> tổng dầu < 0,01
      mg/m³ Class 1. Chưa có KQTN khí nitơ (DKTN26006360).

Quyết định của người dùng: 05/12/2026 khí nitơ /2: giữ dòng "Hàm lượng tạp chất khác" (KQTN DKTN26006360), "bỏ tô vàng".
  30/11/2026 điền dầu hơi; 01/12/2026 "có KQTN rồi" -> điền dầu hạt HDTN26014393.
  01/12/2026: phiếu tổng dầu /3 từ file Excel tính tổng dầu (form 110632, `tongdau_phieu.py`); trạng thái hệ thống khí
  nén "Đang hoạt động", nhà xưởng "Đang vận hành" (/2 "Đang hoạt động" bỏ tô vàng); "tạm thời để trống sơ đồ hệ thống
  khí nén".

Suy luận của AI (cần người dùng xác nhận — tô vàng / ……… trong file):
  - Ký hiệu KN, N (theo phiếu tính toán người dùng; đợt trước ghi N1).
  - Địa chỉ theo BBLM "Lô E1, E2, E3, E4 …" (TBKQ đợt trước ghi "Lô A19, A20 …").
  - Ngày ban hành = ngày KQTN vi sinh 20/11/2026 (tổng dầu, khí nitơ chưa có KQTN).
  - Ngày gửi mẫu vi sinh = ngày nhận mẫu trên KQTN 13/11/2026 (không có biên bản gửi mẫu).
  - Trạng thái hệ thống / nhà xưởng không đánh dấu trên ghi chép -> ……… (/1); /2 giữ "Đang hoạt động" của form, tô vàng.
  - Tên tiếng Anh khách hàng theo TBKQ đợt trước "Branch of Olam Viet Nam Company Limited in Phu Yen" (người dùng
    01/12/2026: "Bỏ tô vàng").

Chạy:  python build_138949.py [--pdf]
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

CODE, CODE6 = "Q326D138949", "138949"
REG_DATE = "30/10/2026"            # BBLM mục 1
SAMPLE_DATE = "12/11/2026"         # BBLM, ghi chép
START, END = "08:15", "15:00"      # BBLM mục 6
from Core.Models.dossier import issue_date
CERT_DATE = issue_date()           # ngày ban hành = ngày dựng (AGENTS mục 2, 01/12/2026)
HOI = {"so": "MTTN26021111", "phieu": "MTTN26021111.01", "ngay": "30/11/2026"}   # .01 KN KPH (< 5 µg), .02 Blank KPH
HAT = {"so": "HDTN26014393", "ngay": "30/11/2026"}   # dầu hạt KPH (LOD 0,01 mg) — KQTN 30/11/2026 (người dùng 01/12/2026)
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
SCAN_BBLM = os.path.join(INPUT_DIR, "0. Q326D138949 - BBLM.pdf")
SCAN_GC = os.path.join(INPUT_DIR, "0. Q326D138949 - ghi chep.pdf")
PHOTO_OPT = os.path.join(INPUT_DIR, "photo", "_optimized")
PHIEU_DEW = f"{CODE}/1 ngày 18/11/2026"      # phiếu người dùng
PHIEU_DUST = f"{CODE}/2 ngày 18/11/2026"
# phiếu tổng dầu /3: form người dùng (tongdau_phieu.py), người dùng 01/12/2026 "đổi tên thành file số /3 … rồi điền vào"
PHIEU_OIL = f"Kết quả tính toán hàm lượng tổng dầu số {CODE}/3 ngày 30/11/2026"
# phiếu vi sinh /4 (KN + N, Feller) từ sheet "110632- 4" của form — người dùng 01/12/2026 "Dựng phiếu /4"; ngày = KQTN VS
PHIEU_VS = f"Kết quả tính toán số {CODE}/4 ngày 20/11/2026"
KQTN = {"dau_hat": ("HDTN26014393", "16/11/2026"), "dau_hoi": ("MTTN26021111", "16/11/2026"),
        "vi_sinh": ("VSTN26028994", "16/11/2026"), "nito": ("DKTN26006360", "13/11/2026")}
VS = {"so": "VSTN26028994", "ngay": "20/11/2026", "nhan_mau": "13/11/2026"}
# KQTN khí nitơ DKTN26006360 ngày 19/11/2026 (lên Z 04/12/2026; nhận mẫu 05/11 = ngày PYC, trước ngày lấy mẫu 12/11):
# N2 98,45 %, O2 1,55 %, hydrocacbon dễ bay hơi < 50 ppmv (LOQ), tạp chất khác KPH (LOD 0,005 % v/v)
NITO = {"so": "DKTN26006360", "ngay": "19/11/2026", "n2": ("98,45", "98.45"), "o2": ("1,55", "1.55"),
        "hc": "< 50", "tap": ("< 0,005", "< 0.005"), "thuc_te": "98,45"}   # thực tế = 98,45 x (1 - 12,6e-6) = 98,4488

CLIENT = ClientInfo(
    name_vn="Chi nhánh Công ty TNHH Olam Việt Nam tại Phú Yên",                            # BBLM (giữ TNHH)
    name_en="Branch of Olam Viet Nam Company Limited in Phu Yen",                        # TBKQ đợt trước (110632)
    address_vn="Lô E1, E2, E3, E4 Khu công nghiệp Hòa Hiệp, phường Hòa Hiệp, tỉnh Đắk Lắk",
    address_en="Lots E1, E2, E3, E4, Hoa Hiep Industrial Park, Hoa Hiep ward, Dak Lak province",
)
LOCATION_VN = f"Nhà máy của {CLIENT.name_vn} - {CLIENT.address_vn}"     # BBLM mục 5 = địa chỉ
LOCATION_EN = f"Factory of {CLIENT.name_en} - {CLIENT.address_en}"
EXECUTOR = "Toàn"                  # BBLM: ký "NK Toàn"
SCOPE_VN, SCOPE_EN = "Giám định chất lượng khí nén", "Compressed air quality inspection"     # như đợt trước
UNSURE = []

POINTS = [
    {"sym": "KN", "name_vn": "Khí nén khu vực đóng gói PST", "name_en": "Compressed air at PST packing area",
     "dust": [190323, 139379, 65170, 127939, 278226, 222917, 44037, 0], "expect": [807352, 224674, 44384, 0],
     "dew": {"dewp_start": -2.64, "dewp_end": -2.31, "temp_start": 22.62, "temp_end": 21.99,
             "pres_start": 5.43, "pres_end": 5.68, "time_start": "Lúc 10h22", "time_end": "Lúc 10h42"},
     "t2_user": -0.09, "photo": os.path.join(INPUT_DIR, "photo", "kn.jpg")},
]
MICRO = [("Tổng số vi sinh vật hiếu khí", "Total aerobic microorganisms"),
         ("Tổng số nấm men", "Total yeasts"),
         ("Tổng số nấm mốc", "Total molds"),
         ("Enterobacteriaceae", "Enterobacteriaceae")]
MICRO_VAL = ("Không có chỉ thị", "No indication")      # KQTN < 1 CFU/đĩa


# ---------------------------------------------------------------------------
# Phiếu tạm (chỉ để code đọc số liệu + xếp loại ISO 8573-1; phiếu chính thức là phiếu người dùng /1, /2)
# ---------------------------------------------------------------------------
def build_workbooks() -> list:
    tmp = tempfile.mkdtemp(prefix="kn138949_")
    out = []
    for p in POINTS:
        path = os.path.join(tmp, f"{CODE} - {p['sym']} - TinhToanKhiNen.xlsx")
        build_compressed_air_workbook({
            "code": CODE, "point_label": p["sym"], "cert_date": CERT_DATE,
            "location_name": p["name_vn"], "location_symbol": p["sym"],
            "dewpoint": dict(p["dew"]),
            "dust": {"device": "Lasair III 110", "raw_channels": p["dust"], "mode": "diff", "dilution_factor": 1.0},
            "oil": {"flow_aerosol": 35, "flow_vapor": 1, "time_aerosol": 240, "time_vapor": 240,   # 1 L/phút: ghi chép "01 l/phút" (người dùng 02/12/2026; trước ghi nhầm 0,1)
                    "kqtn_aerosol": "< 10", "kqtn_vapor": "< 5",
                    "kqtn_no_aerosol": HAT["so"], "kqtn_no_vapor": HOI["phieu"]},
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
    print(f"[build_138949] {p['sym']}: bụi code {[round(v) for v in got]} / phiếu {p['expect']}; "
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
    print(f"[build_138949] tổng dầu {rd['oil']['rows']}")
    vs = KQTN["vi_sinh"]
    rd["kqtn_by_location"] = {p["sym"]: f"- Dầu hơi: xem tại phiếu {HOI['phieu']}\n"
                                        f"- Dầu hạt: xem tại phiếu {HAT['so']}" for p in POINTS}
    # ngày gửi mẫu theo BBLM, ngày yêu cầu cấp = ngày KQTN (người dùng 25/11, 27/11/2026)
    rd["kqtn"] = [{"so": k["so"], "ngay": k["ngay"], "ngay_gui": SAMPLE_DATE, "ngay_nhan": k["ngay"],
                   "ngay_yc": k["ngay"], "tre_han": tre_han_text(k["ngay"], SAMPLE_DATE, k["ngay"], PLACEHOLDER)}
                  for k in (HOI, HAT)]
    rd["kqtn"].append({"so": f"{VS['so']}.01", "ngay": VS["ngay"], "ngay_gui": VS["nhan_mau"], "ngay_nhan": VS["ngay"],
                       "ngay_yc": vs[1], "tre_han": tre_han_text(VS["ngay"], VS["nhan_mau"], vs[1], PLACEHOLDER)})
    rd["bckq_label"] = "khi nen"
    fmt = lambda v: f"{v:,}".replace(",", " ")
    for r, p in zip(rd["particles"]["rows"], POINTS):   # số hạt theo phiếu người dùng /2 (lệch code: xem docstring)
        r["values"][0], r["values"][1], r["values"][2] = (fmt(v) for v in p["expect"][:3])
        r["d_gt_50"] = p["expect"][3]
        print(f"[build_138949] hạt {r.get('values')} >5µm {r.get('d_gt_50')}")
    for r, p in zip(rd["dewpoint"]["rows"], POINTS):      # điểm sương 7 bar theo phiếu người dùng /1 (phần mềm CS)
        r["values"][3] = f"{p['t2_user']:.1f}".replace(".", ",")
        print(f"[build_138949] điểm sương {r.get('values')}")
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
            rows.append([p["sym"] if i == 0 else None, en if is_en else vn, MICRO_VAL[1] if is_en else MICRO_VAL[0]])
    header = ["Location" if is_en else "Vị trí thực hiện", "Parameter" if is_en else "Chỉ tiêu",
              ("Colony-forming units, CFU/m³ " if is_en else "Số khuẩn lạc trong khí nén, CFU/m³ ", "(1)")]
    notes = [("●", _accred(is_en)),
             ("(1) …", "Result converted to 1 bar absolute and 20 °C according to ISO 8573-7:2003." if is_en else
                       "Kết quả quy về điều kiện áp suất tuyệt đối 1 bar, nhiệt độ 20 °C theo ISO 8573-7:2003."),
             ("●", "The result is expressed as “No indication” when no target organism is detected in the sampled "
                   "compressed air." if is_en else
                   "Kết quả được biểu thị “Không có chỉ thị” khi không phát hiện vi sinh vật mục tiêu trong khí nén được lấy mẫu.")]
    _clone_section(doc, is_en, "Microbial contamination" if is_en else "Nhiễm bẩn vi sinh vật",
                   header, rows, notes, (0.14, 0.40, 0.46) if is_en else (0.18, 0.34, 0.48))
    # EN: tiêu đề cột / ghi chú rút gọn + cột chỉ tiêu rộng hơn để cùng số dòng với VN, VN = EN số trang (AGENTS mục 9)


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
    _drop_system_and_photo(doc, is_en)          # ghi chép không mô tả hệ thống khí nén
    _add_micro(doc, is_en)
    _renumber_note3(doc)
    _fix_cover_lists(doc)
    shrink_cover_break(doc, compact=True)
    _keep_headings_with_tables(doc)
    _keep_short_tables(doc)
    _superscript_note_marks(doc)
    from docx.shared import Cm
    for shp in doc.inline_shapes:     # ảnh vị trí lấy mẫu thu gọn 7,5 cm (người dùng 05/12/2026; AGENTS mục 3 tối đa 8 cm)
        if shp.width > Cm(8):
            shp.height, shp.width = int(shp.height * Cm(7.5) / shp.width), Cm(7.5)
    _highlight_placeholders(doc)
    _highlight_text(doc, UNSURE)
    style_note_tables(doc)
    dst = os.path.join(os.path.dirname(src), f"TBKQ - {'en' if is_en else 'viet'} - 1 - khi nen - {CODE}.docx")
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)
    print(f"[build_138949] TBKQ {'EN' if is_en else 'VN'} -> {dst}")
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
        f"Xem tại phiếu Kết quả tính toán số {CODE} - KN ngày {CERT_DATE}": f"Xem tại phiếu {PHIEU_OIL}",
        "Nồng độ hạt bụi có kích thước (0,1-5,0) µm.":
            "Nồng độ hạt bụi có kích thước (0,1-5,0) µm; Độ nhiễm bẩn vi sinh vật.",
    })
    # KQTN mẫu Blank dầu hơi (AGENTS mục 13): dòng ngay sau bảng tổng dầu
    h2 = next(el for el in body.iterchildren(qn("w:p"))
              if _ptext(el).strip().startswith("4.6.2") or _ptext(el).strip() == "Nồng độ hạt bụi")
    blank = copy.deepcopy(h2)
    h2.addprevious(blank)
    _set_text(blank, f"- KQTN của mẫu Blank (dầu hơi, phiếu {HOI['so']}.02): KPH (giới hạn phát hiện 5 µg/ống than) "
                     "→ môi trường lấy mẫu đảm bảo kết quả.")
    pPr = blank.find(qn("w:pPr"))
    if pPr is not None:
        for tag in ("w:numPr", "w:outlineLvl", "w:pStyle"):
            for x in pPr.findall(qn(tag)):
                pPr.remove(x)
    for rp in blank.iter(qn("w:rPr")):
        for tag in ("w:b", "w:bCs"):
            for x in rp.findall(qn(tag)):
                rp.remove(x)
    kids = list(body.iterchildren(qn("w:p")))
    dp_head = next(p for p in kids if _ptext(p).strip() == "Nhiệt độ điểm sương")
    dp_ref = dp_head.getnext()
    vs = KQTN["vi_sinh"][0]
    blocks = [
        ("Vi sinh trong khí nén", [
            f"Xem tại phiếu KQTN số {VS['so']}.01 ngày {VS['ngay']} (mẫu VSKN 1 = KN): Enterobacteriaceae, tổng số nấm "
            f"men, tổng số nấm mốc, tổng số vi sinh vật hiếu khí < 1 CFU/đĩa.",
            "- KQ được biểu thị < 1 CFU/đĩa → không phát hiện vi sinh vật mục tiêu trong thể tích khí nén được lấy mẫu "
            "~ Không có chỉ thị.",
            f"- KQTN của mẫu Blank (phiếu {VS['so']}.03): < 1 CFU/đĩa → môi trường lấy mẫu đảm bảo kết quả."]),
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
    from docx.shared import Cm
    for shp in doc.inline_shapes:                  # ảnh hiện trường tối đa 8 cm (AGENTS mục 3, 01/12/2026)
        if shp.width > Cm(8):
            shp.height, shp.width = int(shp.height * Cm(7.5) / shp.width), Cm(7.5)
    _highlight_placeholders(doc)
    _highlight_text(doc, UNSURE)
    doc.save(out)
    print(f"[build_138949] BCKQ -> {out}")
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
    d.sub_no, d.is_multi_cert = 1, True          # hồ sơ 2 chứng thư: /1 khí nén, /2 khí nitơ (form)
    d.ensure_output_directories()
    split_edoc()
    from tongdau_phieu import build_tongdau_phieu, build_visinh_phieu
    p = POINTS[0]
    # ghi chép tr. 2–3: vi sinh 100 L/phút x 5 phút = 500 L; nhiệt độ khí lấy mẫu KN 22,3 °C, N 27,7 °C; KQTN < 1 CFU/đĩa
    vs_r = ["< 1", "< 1", "< 1", "-", "< 1"]          # Tổng số, Men, Mốc, Coliform (không làm), Enterobacteriaceae
    vs_xlsx, vs_res = build_visinh_phieu(CODE, 4, VS["ngay"], [
        {"sym": p["sym"], "temp": 22.3, "r": vs_r}, {"sym": N2_SYM, "temp": 27.7, "r": vs_r}],
        d.thuchien_dir, holes=218, volume_l=500, kqtn_no=VS["so"])
    oil_xlsx, oil_res = build_tongdau_phieu(CODE, 3, HAT["ngay"], [
        {"sym": p["sym"], "temp": 22.3,                 # ghi chép tr. 2: nhiệt độ khí lấy mẫu tổng dầu 22,3 °C
         "flow_hat": 35, "flow_hoi": 1, "time_hat": 240, "time_hoi": 240, "kq_hat": "< 10", "kq_hoi": "< 5"}],
        d.thuchien_dir)
    for r in d.results_data["oil"]["rows"]:
        if str(oil_res.get(r["loc"])) != str(r["val"]):
            print(f"[WARNING] [Data Mismatch] tổng dầu {r['loc']}: phiếu /3 {oil_res.get(r['loc'])} / TBKQ {r['val']}")
    docs = [build_bckq(d), build_tbkq(d, False), build_tbkq(d, True)] + build_n2()
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(d).export_files(docs)
        PDFExporter(d).export_excel_files([oil_xlsx, vs_xlsx])
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


# ---------------------------------------------------------------------------
# Chứng thư /2 — khí nitơ: điền form đợt trước (110632/2) bằng số liệu đợt này
# ---------------------------------------------------------------------------
N2_SYM = "N"
N2_NAME = ("Khí nitơ đầu ra máy tạo nitơ PSA", "Nitrogen gas at the outlet of the PSA nitrogen generator")   # BBLM
N2_WATER = ("12,6", "12.6")          # ppm — phiếu /1 người dùng (sheet N, ô I4)
N2_PHOTO = os.path.join(INPUT_DIR, "photo", "N.jpg")
FORM_DIR = INPUT_DIR
TODAY = date.today().strftime("%d/%m/%Y")


def _n2_paths():
    from fill_141200 import replace_in       # thay chuỗi qua nhiều run (dùng chung)
    return replace_in


def _apply_all(doc, pairs):
    replace_in = _n2_paths()
    roots = [doc.element.body]
    for sec in doc.sections:
        roots += [sec.header._element, sec.first_page_header._element]
    for item in pairs:
        old, new = item[0], item[1]
        n = sum(replace_in(r, old, new, len(item) > 2 and item[2]) for r in roots)
        if n == 0:
            raise SystemExit(f"[build_138949] không thấy chuỗi trong form: {old!r}")


def _replace_once(doc, old, new):
    replace_in = _n2_paths()
    for p in doc.element.body.iter(qn("w:p")):
        if old in _ptext(p):
            replace_in(p, old, new)
            return
    raise SystemExit(f"[build_138949] không thấy chuỗi trong form: {old!r}")


def _set_cells(doc, mapping):
    """Ô có đúng chữ `k` -> `v` (ký hiệu vị trí, kết quả số)."""
    for p in doc.element.body.iter(qn("w:p")):
        t = _ptext(p).strip()
        if t in mapping:
            ts = list(p.iter(qn("w:t")))
            ts[0].text = mapping[t]
            for x in ts[1:]:
                x.text = ""


def _n2_add_tap(doc, is_en):
    """KQTN có 'Hàm lượng tạp chất khác' (7.2.3) mà form 110632 không có -> thêm dòng sau Hàm lượng oxy
    (người dùng 05/12/2026: "Giữ, bỏ tô vàng")."""
    for t in doc.tables:
        for r in t.rows:
            if r.cells[0].text.strip() in ("Hàm lượng oxy", "Oxygen content"):
                new = copy.deepcopy(r._tr)
                r._tr.addnext(new)
                from docx.table import _Row
                nr = _Row(new, t)
                vals = ["Other impurities content" if is_en else "Hàm lượng tạp chất khác", None, None,
                        NITO["tap"][1 if is_en else 0]]
                seen = []
                for c in nr.cells:
                    if c._tc in seen:
                        continue
                    seen.append(c._tc)
                    v = vals[len(seen) - 1] if len(seen) <= len(vals) else None
                    if v is None:
                        continue
                    ts = list(c._tc.iter(qn("w:t")))
                    ts[0].text = v
                    for x in ts[1:]:
                        x.text = ""
                return
    print("[WARNING] form /2 không có dòng Hàm lượng oxy — chưa thêm tạp chất khác")


def _n2_loq_note(doc, is_en):
    """'< 50(2)' -> ⁽²⁾ chỉ số trên; thêm ghi chú ⁽²⁾ giới hạn định lượng sau dòng (1) của bảng Ghi chú."""
    from docx.text.run import Run
    for p_el in doc.element.body.iter(qn("w:p")):
        if _ptext(p_el).strip() == f"{NITO['hc']}(2)":
            r_el = next(r for r in p_el.iter(qn("w:r")) if r.find(qn("w:t")) is not None and r.find(qn("w:t")).text)
            sup = copy.deepcopy(r_el)
            r_el.addnext(sup)
            Run(r_el, None).text = NITO["hc"] + " "
            Run(sup, None).text = "(2)"
            Run(sup, None).font.superscript = True
    for t in doc.tables:
        rows = [r for r in t.rows if r.cells[0].text.strip().startswith("(1)")]
        if not rows:
            continue
        new = copy.deepcopy(rows[0]._tr)
        rows[0]._tr.addnext(new)
        from docx.table import _Row
        nr = _Row(new, t)
        cs = list(dict.fromkeys(c._tc for c in nr.cells))
        for tc, v in zip(cs, ["(2)", "Limit of quantitation of the test method." if is_en
                              else "Giới hạn định lượng của phương pháp thử."]):
            ts = list(tc.iter(qn("w:t")))
            ts[0].text = v
            for x in ts[1:]:
                x.text = ""
        return
    print("[WARNING] form /2 không thấy dòng ghi chú (1) — chưa thêm ghi chú LOQ")


def _n2_sign_gap(doc):
    """Form 110632 chỉ chừa 1 dòng trống trước tên người ký -> khoảng ký 3 cm (AGENTS mục 3; người dùng 05/12/2026
    "chừa khoảng trắng rộng lên"): bỏ dòng trống ngay trước tên, tên space_before = 3 cm, chiều cao hàng atLeast."""
    from docx.shared import Cm
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    for r in doc.tables[0].rows:
        if not any(k in r.cells[0].text for k in ("GIÁM ĐỊNH VIÊN", "INSPECTOR")):
            continue
        if r.height is not None:
            r.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for tc in dict.fromkeys(c._tc for c in r.cells):
            from docx.table import _Cell
            ps = _Cell(tc, None).paragraphs
            filled = [i for i, q in enumerate(ps) if q.text.strip()]
            if len(filled) < 2:
                continue
            name = ps[filled[-1]]
            i = filled[-1] - 1
            while i >= 0 and not ps[i].text.strip():
                ps[i]._p.getparent().remove(ps[i]._p)
                i -= 1
            name.paragraph_format.space_before = Cm(3)


def _swap_photo(doc):
    """Ảnh vị trí của form (hồ sơ cũ) -> ảnh N.jpg đợt này, giữ khung ảnh của form."""
    blips = list(doc.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
    if not blips:
        print("[build_138949] form /2 không có ảnh vị trí")
        return
    new = open(_jpg(N2_PHOTO, PHOTO_OPT), "rb").read()
    for b in blips:
        rid = b.get(qn("r:embed"))
        doc.part.related_parts[rid]._blob = new


def _n2_tbkq(is_en):
    import shutil
    src = os.path.join(FORM_DIR, f"2. TBKQ - 2 - {'en' if is_en else 'vn'} - Q326D110632.docx")
    dst = os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - {'en' if is_en else 'viet'} - 2 - khi nito - {CODE}.docx")
    shutil.copy2(src, dst)
    doc = Document(dst)
    pv, pdw = eq("sas_pinocchio"), eq("cs_dp510")
    common = [("110632/2", "138949/2"), ("Q326D110632", CODE), ("09/10/2026", CERT_DATE), ("08/09/2026", REG_DATE),
              ("QUATEST3 3030:2025", "QUATEST 3 3030:2025")]
    if is_en:
        pairs = common + [
            ("Lots A19, A20, Hoa Hiep industrial park, Hoa Hiep ward, Dak Lak province", CLIENT.address_en),
            ("From 22/09/2026", f"From {SAMPLE_DATE}"),
            ("Olam Phu Yen factory, lots A19, A20, Hoa Hiep industrial park, Hoa Hiep ward, Dak Lak province", LOCATION_EN),
            ("Microbial sampler Pinocchio Super II Petri, Italy", pv.name_en),
            ("Dewpoint meter CS Instrument GmbH DP510 and pressure meter CS16, Germany", pdw.name_en),
            ("ISO 8573 - 1:2010 Compressed air - Part 1: Contaminants and purity classes", "-"),
            ("Nitrogen gas pipeline at the Multivac vacuum machine area", N2_NAME[1]),
            ("In operation", "In operation", False),
        ]
    else:
        pairs = common + [
            ("Lô A19, A20, khu công nghiệp Hòa Hiệp, phường Hòa Hiệp, tỉnh Đắk Lắk", CLIENT.address_vn),
            ("Từ 22/09/2026", f"Từ ngày {SAMPLE_DATE}"),
            ("Nhà máy Olam Phú Yên, lô A19, A20, khu công nghiệp Hòa Hiệp, phường Hòa Hiệp, tỉnh Đắk Lắk", LOCATION_VN),
            ("Bộ lấy mẫu vi sinh Pinocchio Super II Petri, Italy", pv.name_vn),
            ("Máy đo nhiệt độ điểm sương CS Instrument DP510 và đầu đo áp suất CS 16, Germany", pdw.name_vn),
            ("Đường ống khí nitơ tại khu vực máy hút chân không Multivac", N2_NAME[0]),
            ("Đang hoạt động", "Đang hoạt động", False),      # người dùng 01/12/2026: đang hoạt động
        ]
    _apply_all(doc, pairs)
    k = 1 if is_en else 0
    _set_cells(doc, {"N1": N2_SYM, "99,84": NITO["n2"][k], "0,15": NITO["o2"][k], "0.15": NITO["o2"][k],
                     "< 10": f"{NITO['hc']}(2)", "64": N2_WATER[1] if is_en else N2_WATER[0]})
    _n2_add_tap(doc, is_en)
    _n2_loq_note(doc, is_en)
    for p_el in doc.element.body.iter(qn("w:p")):         # form EN tô vàng sẵn ô kết quả cũ -> bỏ
        if _ptext(p_el).strip() in (NITO["n2"][k], NITO["o2"][k], f"{NITO['hc']} (2)", NITO["tap"][k],
                                    "Hàm lượng tạp chất khác", "Other impurities content"):
            for hl in list(p_el.iter(qn("w:highlight"))):
                hl.getparent().remove(hl)
    _swap_photo(doc)
    from fill_141200 import _fix_format          # 13pt, lặp tiêu đề, Ghi chú sát bảng, đường kết thúc chuẩn
    for sz in list(doc.element.body.iter(qn("w:sz"))) + list(doc.element.body.iter(qn("w:szCs"))):
        if sz.get(qn("w:val")) == "24":
            sz.set(qn("w:val"), "26")
    _fix_format(doc)
    _fix_cover_lists(doc)
    _highlight_placeholders(doc)
    from Core.Styling.elements import new_form_headers
    new_form_headers(doc)      # form BM201.06: header chỉ "Số" (AGENTS mục 2)
    _n2_sign_gap(doc)
    style_note_tables(doc)     # tên EN khách hàng: người dùng 01/12/2026 "Bỏ tô vàng"
    doc.save(dst)
    print(f"[build_138949] TBKQ /2 {'EN' if is_en else 'VN'} -> {dst}")
    return dst


def _n2_bckq():
    import shutil
    src = os.path.join(FORM_DIR, "2. BCKQTĐ - 2 - Q326D110632.docx")
    dst = os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - 2 - khi nito - {CODE}.docx")
    shutil.copy2(src, dst)
    doc = Document(dst)
    pv, pdw = eq("sas_pinocchio"), eq("cs_dp510")
    dk = KQTN["nito"][0]
    _apply_all(doc, [
        ("Xem tại phiếu Kết quả hàm lượng nước số Q326D110632/1 ngày 29/09/2026", f"Xem tại phiếu Tính toán kết quả "
         f"nhiệt độ điểm sương số {PHIEU_DEW}"),
        ("Xem tại phiếu Kết quả tính toán số Q326D110632/4 ngày 07/10/2026", f"Xem tại phiếu {PHIEU_VS}"),
        ("Q326D110632", f"{CODE}/2"),
        ("Ngày 22/09/2026", f"Ngày {SAMPLE_DATE} từ {START} đến {END}"),
        ("Bộ lấy mẫu vi sinh Pinocchio Super II Petri, Italy", pv.name_vn),
        ("Máy đo nhiệt độ điểm sương CS Instrument DP510 và đầu đo áp suất CS 16, Germany", pdw.name_vn),
        ("Đường ống khí nitơ tại khu vực máy hút chân không Multivac", N2_NAME[0]),
        ("Xem tại phiếu KQTN số DKTN26005291 ngày 28/09/2026", f"Xem tại phiếu KQTN số {dk} ngày {NITO['ngay']}"),
        ("theo phiếu DKTN26005291", f"theo phiếu {dk}"),
        ("0,0064 (64 ppm)", f"0,00126 ({N2_WATER[0]} ppm)"),
        ("Xem tại phiếu VSTN26023510", f"Xem tại phiếu {VS['so']}"),
        ("a. Phiếu KQTN số DKTN26005291 ngày 28/09/2026", f"a. Phiếu KQTN số {dk} ngày {NITO['ngay']}"),
        ("b. Phiếu KQTN số VSTN26023510 ngày 01/10/2026", f"b. Phiếu KQTN số {VS['so']} ngày {VS['ngay']}"),
        ("thực tế: 06/10/2026", f"thực tế: {TODAY}"),
    ])
    _set_cells(doc, {"N1": N2_SYM, "99,85": NITO["n2"][0], "~ 99,84": f"~ {NITO['thuc_te']}"})
    form_addr = "Lô E1, E2, E3, E4, khu công nghiệp Hòa Hiệp, phường Hòa Hiệp, tỉnh Đắk Lắk"
    _replace_once(doc, form_addr, CLIENT.address_vn)       # mục 2 Địa chỉ
    _replace_once(doc, form_addr, LOCATION_VN)             # mục 4.1 Địa điểm (BBLM mục 5, ghi đủ đơn vị)
    for sz in list(doc.element.body.iter(qn("w:sz"))) + list(doc.element.body.iter(qn("w:szCs"))):
        if sz.get(qn("w:val")) in ("24", "25"):
            sz.set(qn("w:val"), "26")                      # BCKQ mọi chữ 13pt (AGENTS mục 7)
    for t in doc.tables[1:]:
        if t.rows and t.rows[0].cells[0].text.strip().startswith("Vị trí"):
            add_tbl_header(t.rows[0])
    # mục a (khí nitơ, chưa có KQTN) rồi mục b (vi sinh): mỗi chuỗi ngày thay lần lượt
    # ngày gửi mẫu theo BBLM (như dầu /1 — nhận mẫu trên KQTN 05/11 là ngày PYC, trước ngày lấy mẫu); ngày yêu cầu cấp
    # = ngày KQTN (người dùng 26–27/11/2026)
    _replace_once(doc, ": 16/09/2026", f": {SAMPLE_DATE}")
    _replace_once(doc, ": 30/09/2026", f": {NITO['ngay']}")
    _replace_once(doc, ": 30/09/2026", f": {NITO['ngay']}")
    _replace_once(doc, ": 24/09/2026", f": {VS['nhan_mau']}")
    _replace_once(doc, ": 02/10/2026", f": {KQTN['vi_sinh'][1]}")
    _replace_once(doc, ": 02/10/2026", f": {VS['ngay']}")
    import unicodedata
    for p in doc.paragraphs:
        if "Ngày báo cáo" in unicodedata.normalize("NFC", p.text):
            _n2_paths()(p._p, "06/10/2026", TODAY)
    _swap_photo(doc)
    _highlight_placeholders(doc)
    doc.save(dst)
    print(f"[build_138949] BCKQ /2 -> {dst}")
    return dst


def build_n2() -> list:
    return [_n2_bckq(), _n2_tbkq(False), _n2_tbkq(True)]


if __name__ == "__main__":
    main()
