# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D143386 - Công ty Cổ phần Dược phẩm Boston Việt Nam - BD (10/11/2026) — khí nén, 2 vị trí KN1, KN2,
1 chứng thư (VN + EN): nồng độ hạt 0,3 – 5,0 µm (AeroTrak 9350), điểm sương (DP510 + CS16), tổng dầu (lấy mẫu).

Nguồn (Input/143386 — chép từ thư mục hồ sơ trên Z 25/11/2026, chỉ đọc):
  Q326D143386 - TBKQ/Q326D143386 - edoc/Q326D143386 - BBLM.pdf — BM3030.02 2 trang: ngày 10/11/2026; PYC Q326D143386
      ngày 09/11/2026; "Công Ty Cổ Phần Dược Phẩm Boston Việt Nam -BD"; địa chỉ = địa điểm "41 VSIP, đường số 8, KCN Việt
      Nam – Singapore, Phường An Phú, TP.Hồ Chí Minh"; "Lấy mẫu, đo đạc tổng dầu và điểm sương khí nén"; 9h00 – 15h15;
      thiết bị Pall + ORBO, DP 510 + CS16, "TSI 9350 và phụ kiện HPD II"; QUATEST3 3030:2025; N2.TC.KN.01.
      Vị trí 1 (viết tay) "Nhà máy 1 - Phòng cân 1 (WCA17)": điểm sương, tổng dầu (kí hiệu 1), bụi 0,3 – 5,0 µm;
      vị trí 2 "Nhà máy 1 - Đầu ra hệ thống khí nén tầng kỹ thuật SCA01": điểm sương, tổng dầu (kí hiệu 2), bụi.
      Vị trí 3 gạch bỏ. Người thực hiện ký "NK Toàn". Không có scan phiếu ghi chép (BM3030.01) trong hồ sơ.
  Q326D143386 - 1 - tinh toan diem suong.pdf (phiếu Q326D143386/1 ngày 11/11/2026, người dùng; + thuc hien/kq diem suong
      KN1/KN2.xlsx) — Máy 3 (DP 510): KN1 T1 −29,53 / −31,41 °C, khí 20,83 / 20,87 °C, 7,1 / 7,14 bar, 10h04 / 10h26,
      quy đổi 7 bar −30,61 °C; KN2 −78,5 / −79,14 °C, 26,32 / 26,09 °C, 7,82 / 7,82 bar, 11h25 / 11h38, −79,42 °C.
  Q326D143386 - 2 - tinh toan bui.pdf (phiếu Q326D143386/2 ngày 11/11/2026, người dùng) — AeroTrak 9350-02 Δ, #/m³:
      KN1 #1311: 102 758, 15 015, 2 454, 784, 22, 4 -> quy đổi (×1,003) 103 056, 15 059, 3 269, 4;
      KN2 #1314: 69 356, 32 280, 6 847, 2 330, 3, 1 -> (×1,021) 70 826, 32 964, 9 375, 1.
  KQTN (edoc): HDTN26014735.01.1 (dầu hạt 1, KPH, LOD 0,01 mg), .01.2 (định tính dầu chuẩn), .02 (dầu hạt 2, KPH) —
      ngày 18/11/2026; MTTN26021658.01 (dầu hơi 1), .02 (dầu hơi 2), .03 (Blank) — KPH, LOD 5 µg/ống — ngày 20/11/2026.
      Nhận mẫu 11/11/2026. PYC thử nghiệm N2.1/N2.2: dự kiến trả 20/11/2026.
  photo/kn1.jpg, photo/KN2.jpg — ảnh vị trí.
  Hồ sơ trước cùng khách: Q326D136759 (người dùng làm tay) — chỉ tham khảo tên EN, trạng thái.
  MST: không có trong hồ sơ -> chưa đối chiếu MST.

Quyết định của người dùng (25/11/2026):
  - Vị trí 1 "Nhà máy 1 Phòng cân 1 (NCA17)" (không phải WCA17); vị trí 2 "đúng rồi"; tên EN khách hàng "có" (giữ).
  - Trạng thái hệ thống / nhà xưởng: "để trống tô vàng".
  - Tổng dầu: "nếu có KQTN tổng dầu rồi thì lấy một file tính toán tổng dầu của một hồ sơ khác sử dụng vào" ->
    phiếu Q326D143386/3 dựng từ phiếu tổng dầu 136759 (tongdau_143386.py).
  - MST: "để sau". Ngày gửi mẫu: "ghi theo BBLM" -> 10/11/2026.

Suy luận của AI (cần người dùng xác nhận):
  - KN1 = vị trí 1 (dầu kí hiệu 1), KN2 = vị trí 2 (kí hiệu 2) — theo BBLM và phiếu người dùng.
  - Lưu lượng / thời gian lấy mẫu dầu (không có phiếu ghi chép): 35 / 1 L/phút, 4 giờ như phiếu tổng dầu 136759 —
    kết quả KPH nên tổng dầu theo giới hạn phát hiện.
  - BBLM ghi "HPD II" cho TSI 9350 -> tên danh mục `aerotrak_9350_hpd3` (HPD III).

Chạy:  python build_143386.py [--pdf]
Không đồng bộ ổ mạng Z: trong code (network_dir để trống) — chép lên Z theo AGENTS mục 0.
"""

import os
import sys
import argparse
import tempfile

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_ton_tai_Z"))

import copy
from docx import Document
from docx.oxml.ns import qn

from Core.Models import ClientInfo, PersonnelInfo, assign_cert_numbers
from Core.Builders.bckq_builder import BCKQBuilder
from Core.Builders.handlers.compressed_air import CompressedAirHandler
from Core.Builders.tag_context import PLACEHOLDER, style_note_tables, shrink_cover_break
from Core.Styling.tables import add_tbl_header
from Core.Tools.khinen_calc import build_compressed_air_workbook, create_dossier_from_compressed_air_workbooks
from Core.Tools.kqtn_late import tre_han_text
from Core.Tools.qa_check import check_single_docx
from Core.Tools.equipment_names import eq
from build_128967 import (_jpg, _ptext, _set_text,_replace_in_paragraphs, _highlight_placeholders, _fix_cover_lists,
                          _keep_headings_with_tables, _superscript_note_marks, _aerotrak_band_headers,
                          _renumber_note3, _drop_system_and_photo)
from build_140349 import _highlight_text
from build_141070 import _keep_short_tables

CODE, CODE6 = "Q326D143386", "143386"
REG_DATE = "09/11/2026"            # BBLM mục 1
SAMPLE_DATE = "10/11/2026"         # BBLM
START, END = "09:00", "15:15"      # BBLM mục 6
CERT_DATE = "20/11/2026"           # KQTN muộn nhất (MTTN26021658)
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
EDOC_SRC = os.path.join(INPUT_DIR, f"{CODE} - TBKQ", f"{CODE} - edoc")
SCAN_BBLM = os.path.join(EDOC_SRC, f"{CODE} - BBLM.pdf")
PHOTO_OPT = os.path.join(INPUT_DIR, "photo", "_optimized")
PHIEU_DEW = f"{CODE}/1 ngày 11/11/2026"      # phiếu người dùng
PHIEU_DUST = f"{CODE}/2 ngày 11/11/2026"
PHIEU_OIL = f"{CODE}/3 ngày 20/11/2026"       # tongdau_143386.py (form phiếu tổng dầu 136759), ngày KQTN
OIL_XLSX = os.path.join(INPUT_DIR, "ThucHien", f"{CODE} - TinhToanTongDau.xlsx")
SEND_DATE = "10/11/2026"                     # người dùng 25/11/2026: ngày gửi mẫu theo BBLM
NGAY_YC = "20/11/2026"                       # PYC thử nghiệm: ngày dự kiến trả
HAT = {"so": "HDTN26014735", "ngay": "18/11/2026"}
HOI = {"so": "MTTN26021658", "ngay": "20/11/2026"}

CLIENT = ClientInfo(
    name_vn="Công ty Cổ phần Dược phẩm Boston Việt Nam - BD",                                # BBLM
    name_en="Boston Vietnam - BD Pharmaceutical Joint Stock Company",                      # TBKQ 136759
    address_vn="41 VSIP, đường số 8, Khu công nghiệp Việt Nam - Singapore, phường An Phú, Thành phố Hồ Chí Minh",
    address_en="No. 41 VSIP, street No. 8, Vietnam - Singapore Industrial Park, An Phu ward, Ho Chi Minh City",
)
LOCATION_VN = f"Nhà máy của {CLIENT.name_vn} - {CLIENT.address_vn}"     # BBLM mục 5 = địa chỉ
LOCATION_EN = f"Factory of {CLIENT.name_en} - {CLIENT.address_en}"
EXECUTOR = "Toàn"                  # BBLM: ký "NK Toàn"
STATUS = (PLACEHOLDER, PLACEHOLDER)     # người dùng 25/11/2026: "để trống tô vàng"

POINTS = [
    {"sym": "KN1", "name_vn": "Nhà máy 1 - Phòng cân 1 (NCA17)", "name_en": "Factory 1 - Weighing room 1 (NCA17)",
     "dust": [102758, 15015, 2454, 784, 22, 4], "expect": [103056, 15059, 3269, 4],
     "dew": {"dewp_start": -29.53, "dewp_end": -31.41, "temp_start": 20.83, "temp_end": 20.87,
             "pres_start": 7.1, "pres_end": 7.14, "time_start": "Lúc 10h04", "time_end": "Lúc 10h26"},
     "t2_user": -30.61, "photo": os.path.join(INPUT_DIR, "photo", "kn1.jpg"), "hoi": ".01", "hat": ".01"},
    {"sym": "KN2", "name_vn": "Nhà máy 1 - Đầu ra hệ thống khí nén tầng kỹ thuật (SCA01)",
     "name_en": "Factory 1 - Compressed air system outlet on technical floor (SCA01)",
     "dust": [69356, 32280, 6847, 2330, 3, 1], "expect": [70826, 32964, 9375, 1],
     "dew": {"dewp_start": -78.5, "dewp_end": -79.14, "temp_start": 26.32, "temp_end": 26.09,
             "pres_start": 7.82, "pres_end": 7.82, "time_start": "Lúc 11h25", "time_end": "Lúc 11h38"},
     "t2_user": -79.42, "photo": os.path.join(INPUT_DIR, "photo", "KN2.jpg"), "hoi": ".02", "hat": ".02"},
]
UNSURE_VN, UNSURE_EN = [], []          # người dùng 25/11/2026 đã xác nhận tên vị trí, tên EN khách hàng


def build_workbooks() -> list:
    """Phiếu tạm (chỉ để code đọc số liệu + xếp loại ISO 8573-1; phiếu chính thức là phiếu người dùng /1, /2)."""
    import build_141070 as ref
    tmp = tempfile.mkdtemp(prefix="kn143386_")
    out = []
    for p in POINTS:
        path = os.path.join(tmp, f"{CODE} - {p['sym']} - TinhToanKhiNen.xlsx")
        build_compressed_air_workbook({
            "code": CODE, "point_label": p["sym"], "cert_date": CERT_DATE,
            "location_name": p["name_vn"], "location_symbol": p["sym"],
            "dewpoint": dict(p["dew"]),
            "dust": {"device": "AeroTrak 9350", "raw_channels": p["dust"], "mode": "diff", "dilution_factor": 1.0},
            "oil": {"flow_aerosol": 35, "flow_vapor": 1, "time_aerosol": 240, "time_vapor": 240,
                    "kqtn_aerosol": "< 10", "kqtn_vapor": "< 5",       # KPH: LOD 0,01 mg = 10 µg; 5 µg/ống
                    "kqtn_no_vapor": HOI["so"] + p["hoi"], "kqtn_no_aerosol": HAT["so"] + p["hat"]},
        }, path)
        out.append(path)
        ref._check_workbook(path, p)
    return out


def make_dossier(xlsx: list):
    equip = [eq("oil_kit"), eq("cs_dp510"), eq("aerotrak_9350_hpd3")]
    d = create_dossier_from_compressed_air_workbooks(
        xlsx, code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE,
        sample_time_vn=f"Ngày {SAMPLE_DATE} từ {START} đến {END}", sample_time_en=f"From {SAMPLE_DATE}",
        sub_no=1, client=CLIENT, personnel=PersonnelInfo(executor=EXECUTOR), equipments=equip,
        scope_vn="Giám định chất lượng khí nén", scope_en="Compressed air quality inspection",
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
    rd["system_status_vn"] = rd["factory_status_vn"] = STATUS[0]
    rd["system_status_en"] = rd["factory_status_en"] = STATUS[1]
    rd["kqtn_by_location"] = {p["sym"]: f"- Dầu hơi: xem tại phiếu {HOI['so']}{p['hoi']}\n"
                                        f"- Dầu hạt: xem tại phiếu {HAT['so']}{p['hat']}" for p in POINTS}
    rd["kqtn"] = [{"so": k["so"], "ngay": k["ngay"], "ngay_gui": SEND_DATE, "ngay_nhan": k["ngay"], "ngay_yc": NGAY_YC,
                   "tre_han": tre_han_text(k["ngay"], SEND_DATE, NGAY_YC)} for k in (HOI, HAT)]
    rd["bckq_label"] = "khi nen"
    for r in rd["oil"]["rows"]:
        print(f"[build_143386] tổng dầu {r}")
    for r, p in zip(rd["particles"]["rows"], POINTS):   # số hạt theo phiếu người dùng /2 (code lệch 1 đơn vị do làm tròn)
        sep = next((ch for ch in r["values"][0] if not ch.isdigit()), " ")
        for i in range(3):
            r["values"][i] = f"{p['expect'][i]:,}".replace(",", sep)
        r["d_gt_50"] = p["expect"][3]
        print(f"[build_143386] hạt {r.get('values')} >5µm {r.get('d_gt_50')} {r.get('class')}")
    for r, p in zip(rd["dewpoint"]["rows"], POINTS):      # điểm sương 7 bar theo phiếu người dùng /1 (phần mềm CS)
        r["values"][3] = f"{p['t2_user']:.1f}".replace(".", ",")
        print(f"[build_143386] điểm sương {r.get('values')} {r.get('class')}")
    d.input_dir, d.output_dir, d.network_dir = INPUT_DIR, "", ""
    d.thuchien_dir = os.path.join(INPUT_DIR, "ThucHien")
    d.tbkq_dir = os.path.join(INPUT_DIR, "TBKQ")
    d.edoc_dir = os.path.join(d.tbkq_dir, "Edoc")
    d.pdf_dir = os.path.join(INPUT_DIR, "pdf")
    return d


def build_tbkq(d, is_en: bool) -> str:
    src = CompressedAirHandler(d).build_tbkq(is_en=is_en)
    doc = Document(src)
    _drop_system_and_photo(doc, is_en)
    print(f"[build_143386] tiêu đề cột 0,3 µm: {_aerotrak_band_headers(doc)} chỗ")
    _renumber_note3(doc)
    _fix_cover_lists(doc)
    shrink_cover_break(doc, compact=True)
    _keep_headings_with_tables(doc)
    _keep_short_tables(doc)
    _superscript_note_marks(doc)
    _highlight_placeholders(doc)
    _highlight_text(doc, UNSURE_EN if is_en else UNSURE_VN)
    style_note_tables(doc)
    dst = os.path.join(os.path.dirname(src), f"TBKQ - {'en' if is_en else 'viet'} - khi nen - {CODE}.docx")
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)
    print(f"[build_143386] TBKQ {'EN' if is_en else 'VN'} -> {dst}")
    return dst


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
        # phiếu tổng dầu /3 dựng từ form 136759 (tongdau_143386.py)
        **{f"Xem tại phiếu Kết quả tính toán số {CODE} - {p['sym']} ngày {CERT_DATE}":
           f"Xem tại phiếu Kết quả tính toán số {PHIEU_OIL}" for p in POINTS},
        "nhà máy đang hoạt động sản xuất": f"nhà máy {PLACEHOLDER}",          # người dùng: trạng thái để trống
    })
    kids = list(body.iterchildren())
    # sơ đồ hệ thống khí nén: BBLM không mô tả -> "-" (như TBKQ 136759)
    for a, b in zip(kids, kids[1:]):
        if a.tag == qn("w:p") and _ptext(a).strip().startswith("- Sơ đồ hệ thống khí nén") and _ptext(b).strip() == PLACEHOLDER:
            _set_text(b, "-")
    # KQTN mẫu Blank (AGENTS mục 13): dòng ngay sau bảng tổng dầu
    h2 = next(el for el in kids if el.tag == qn("w:p") and (_ptext(el).strip().startswith("4.6.2") or _ptext(el).strip() == "Nồng độ hạt bụi"))
    blank = copy.deepcopy(h2)
    h2.addprevious(blank)
    _set_text(blank, f"- KQTN của mẫu Blank (dầu hơi, phiếu {HOI['so']}.03): KPH (giới hạn phát hiện 5 µg/ống than).")
    pPr = blank.find(qn("w:pPr"))
    if pPr is not None:
        for tag in ("w:numPr", "w:outlineLvl", "w:pStyle"):
            for x in pPr.findall(qn(tag)):
                pPr.remove(x)
    for r in blank.iter(qn("w:rPr")):
        for tag in ("w:b", "w:bCs"):
            for x in r.findall(qn(tag)):
                r.remove(x)
    _keep_headings_with_tables(doc)
    for t in doc.tables[1:]:
        if len(t.rows) > 1 and t.rows[0].cells[0].text.strip().startswith("Vị trí"):
            add_tbl_header(t.rows[0])
    for p in doc.paragraphs:
        if p.text.strip().startswith(("Báo cáo của GĐV", "Gửi mẫu thử nghiệm", "- Hình ảnh", "- Sơ đồ",
                                      "Kết quả đo đạc", "Hàm lượng tổng dầu", "Nồng độ hạt bụi")):
            p.paragraph_format.keep_with_next = True
    _highlight_placeholders(doc)
    _highlight_text(doc, UNSURE_VN)
    doc.save(out)
    print(f"[build_143386] BCKQ -> {out}")
    return out


def split_edoc() -> list:
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edoc = os.path.join(INPUT_DIR, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    pdf = fitz.open()
    pdf.insert_pdf(fitz.open(SCAN_BBLM))
    fn = f"{CODE6} - BBLM.pdf"
    finish_edoc(pdf, INPUT_DIR, fn)
    pdf.save(os.path.join(edoc, fn))
    return [os.path.join(edoc, fn)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    xlsx = build_workbooks()
    d = make_dossier(xlsx)
    assign_cert_numbers([d])
    d.ensure_output_directories()
    split_edoc()
    docs = [build_bckq(d), build_tbkq(d, False), build_tbkq(d, True)]
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(d).export_files(docs)
        PDFExporter(d).export_excel_files([OIL_XLSX])
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
