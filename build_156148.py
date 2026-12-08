# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D156148 - Công ty Cổ phần Đầu tư và Kinh doanh Bất động sản Phương Nam 3A-1 (Tòa nhà The Nexus) —
quan trắc nhiệt độ, độ ẩm và chỉ số PMV không khí văn phòng, 6 vị trí, 1 chứng thư (VN + EN), đo 04/12/2026.

Nguồn (Input/156148 — chép từ thư mục hồ sơ trên Z 05/12/2026, chỉ đọc):
  Scan/20261205121743978.pdf (14 trang):
    tr. 1–2  BBLM BM3030.02: số Q326D156148 ngày 04/12/2026; PYC Q326D156148 ngày 04/12/2026; đơn vị "Công ty Cổ phần
             Đầu tư và Kinh doanh Bất động sản Phương Nam 3A-1"; địa chỉ "3A – 3B Tôn Đức Thắng, phường Sài Gòn, Thành
             phố Hồ Chí Minh"; "Quan trắc nhiệt độ, độ ẩm và chỉ số PMV không khí văn phòng."; địa điểm "Tòa nhà The
             Nexus, 3A – 3B Tôn Đức Thắng, phường Sài Gòn, Thành phố Hồ Chí Minh"; 07h50 – 08h30 ngày 04/12/2026;
             thiết bị skSATO SK-170GT + Kanomax Climomaster 6501; QUATEST 3 3030:2025; N2.TC.01; báo giá QONV26006705;
             "Khu vực tầng 1, 1M, 10, 16, 31, 35" — nhiệt độ, độ ẩm / tốc độ gió / nhiệt độ cầu đen, mỗi chỉ tiêu 06;
             "khu vực toà nhà vận hành bình thường và có người đang hoạt động"; người thực hiện Nguyễn Tiến Phát.
    tr. 3–4  Ghi chép BM3030.01 (Ta °C | RH % | Tg °C | v m/s; cột gánh nặng công việc, loại quần áo bỏ trống):
             L1 Office Lobby 24,1 | 58,6 (sửa từ 24,6) | 24,6 (sửa từ 58,6) | 0,32
             L1M BM Office 24,1 | 59,8 | 24,6 | 0,12
             10F Office Elv Lobby 21,9 | 57,2 | 22,7 | 0,19
             16F Office Elv Lobby 23,2 | 54,5 | 23,2 | 0,31   (cả 3 số sửa đè — đọc chưa chắc, xem Suy luận)
             31F Office Elv Lobby 23,8 | 60,5 | 24,0 | 0,15
             35F Office Elv Lobby 24,4 | 65,3 | 24,4 | 0,13 (TG 07h55)
    tr. 5    Phiếu kiểm soát công việc (DG Q326D156148 – Savills VN, phân công Phát 04/12/2026); tr. 6 trắng;
    tr. 7–10 PYC + điều kiện chung (2 bản, để trống, không MST); tr. 11–13 báo giá QONV26006705 (Savills — có
             "Chi phí cấp chứng thư Tiếng Anh"); tr. 14 trắng.
  Photos-1-001 (10)/Use/ — 2 ảnh người dùng chọn.
  Form: hồ sơ đầu năm Q326D039562 (The Nexus, 14/04/2026) trên Z — TBKQ VN/EN (`039562 - TBKQ/39562 - TBKQ - viet|en
  .docx`), BCKQ (`ThucHien/BM3030.03- BCKQ - 039562.docx`), phiếu PMV có macro (`ThucHien/TinhToan/Q326D039562_
  NhietAm_PMV.xlsm`, hàm VBA CalculateTr / CalculatePMV / CalculatePPD) — chỉ đọc.

Quyết định của người dùng (05/12/2026):
  - "Chạy hồ sơ the nexus 156 gì đó, tham khảo theo hồ sơ đầu năm" -> dựng theo form 039562 (chỉ phần nhiệt độ,
    độ ẩm, PMV), bìa + header theo form chứng thư hiện hành (BM201.06).
  - 16F: "22,2 54,5 24,2" -> Ta 22,2 °C, RH 54,5 %, Tg 24,2 °C.
  - Trang phục / vận động "lấy theo hồ sơ cũ" -> như TBKQ 039562: Clo 0,57 "Quần tây, áo sơ mi" (EN "Trouser,
    shirt"; tra phiếu "Quần tây, áo sơ mi ngắn tay"); L1, L1M "Ngồi làm việc nhẹ", sảnh "Đứng" (Met 1,2).
  - "bật hiệu chỉnh theo giấy cho hồ sơ" -> hiệu chỉnh riêng hồ sơ này (AP_HIEU_CHINH chung vẫn tắt): SATO MT53
    giấy Q326C087309 (27/07/2026) cho nhiệt độ, độ ẩm; Kanomax "máy 1" = MT01-1 giấy KT3-02665AHL5 (17/12/2025,
    hiệu lực tới 17/12/2026) cho tốc độ gió. Phiếu: a) số đọc, b) sau hiệu chỉnh (công thức, sheet ẩn HieuChuan).
  - Tên máy SATO SK-170GT theo danh mục: đồng ý. ("Phụ lục khổ ngang cả phần" đồng ý lúc đầu, thay bằng dòng dưới.)
  - "trang 2 chỉnh lại trang đứng" (05/12/2026) -> phụ lục như form 039562: trang 2 (9.1 + ảnh) khổ dọc, 9.2 bảng
    PMV khổ ngang; số trang phụ lục liên tục, tổng {= {NUMPAGES} - 1}.

Suy luận của AI (cần người dùng xác nhận):
  - Nhiệt độ cầu đen Tg không hiệu chỉnh: giấy SATO chỉ có bảng nhiệt độ không khí và độ ẩm.
  - Tốc độ gió 0,12 – 0,32 m/s dưới điểm hiệu chuẩn thấp nhất (0,48) -> trừ sai số điểm biên (−0,08 -> +0,08 m/s),
    không ngoại suy (AGENTS 15).
  - Tên EN khách hàng theo TBKQ 039562 "Phuong Nam 3A-1 Real Estate Business and Investment Joint Stock Company";
    PYC không có MST -> chưa đối chiếu MST.
  - TBKQ VN + EN (PYC mục 15 trống; báo giá có phí chứng thư tiếng Anh, 039562 cũng VN + EN).
  - Căn cứ "-", không đánh giá (như 039562: "Khách hàng tự đánh giá theo yêu cầu nội bộ").

Chạy:  python build_156148.py [--pdf]
Không đồng bộ ổ mạng Z (chép theo AGENTS mục 0).
"""
from __future__ import annotations

import copy
import os
import re
import shutil
import sys
from datetime import date
from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.table import Table, _Row
from docx.text.paragraph import Paragraph

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__NON_EXISTENT_Z_SYNC__"

from Core.Models.dossier import gdv_signer, bckq_reporter, issue_date  # noqa: E402
from Core.Tools.equipment_names import name as eqn  # noqa: E402
from Core.Tools.pmv_calc import PmvPoint, PiecewiseCal, corrected, build_pmv_workbook  # noqa: E402
from build_tamanh_mtld_2026 import (cover_2026, header_footer_2026, ensure_ending_line, set_cell, set_par,  # noqa: E402
                                    ucells, W)

CODE = "156148"
FULL = f"Q326D{CODE}"
REG_DATE = "04/12/2026"
SAMPLE_DATE = "04/12/2026"
TIME_VN = "từ 07:50 đến 08:30"
CERT_DATE = issue_date()
EXECUTOR = "Phát"
EQUIP = ["sato_sk170gt", "kanomax_6501"]

IN = ROOT / "Input" / CODE
Z_FORM = Path(r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026\Q326D039562 - The Nexus - khong khi")
FORM_TBKQ = {"vn": Z_FORM / "039562 - TBKQ" / "39562 - TBKQ - viet.docx",
             "en": Z_FORM / "039562 - TBKQ" / "39562 - TBKQ - en.docx"}
FORM_BCKQ = Z_FORM / "ThucHien" / "BM3030.03- BCKQ - 039562.docx"
PHOTO_CM = 8.0  # trang 2 khổ dọc: ảnh tối đa 8 cm để lấp trang (AGENTS 3)
PHOTOS = sorted((IN / "Photos-1-001 (10)" / "Use").glob("*.jpg"))

CLIENT_VN = "Công ty Cổ phần Đầu tư và Kinh doanh Bất động sản Phương Nam 3A-1"
CLIENT_EN = "Phuong Nam 3A-1 Real Estate Business and Investment Joint Stock Company"
ADDR_VN = "3A – 3B Tôn Đức Thắng, phường Sài Gòn, Thành phố Hồ Chí Minh"
ADDR_EN = "3A – 3B Ton Duc Thang street, Saigon ward, Ho Chi Minh City"
LOC_VN = "Tòa nhà The Nexus, " + ADDR_VN
LOC_EN = "The Nexus building, " + ADDR_EN
REQ_VN = "Quan trắc nhiệt độ, độ ẩm và chỉ số PMV không khí văn phòng"
REQ_EN = "Monitoring of temperature, humidity and PMV index of office air"
PROC = "QUATEST 3 3030:2025, N2.TC.01"

ACT_SIT = ("Ngồi làm việc nhẹ (văn phòng, trường học, phòng lab)", "Ngồi làm việc nhẹ", "Seated, light work")
ACT_STD = ("Đứng thư giãn", "Đứng", "Standing")
CLOTH = ("Quần tây, áo sơ mi ngắn tay", "Quần tây, áo sơ mi", "Trouser, shirt")  # Clo 0,57 như TBKQ 039562 (người dùng 05/12/2026)

# tầng VN, tầng EN, vị trí VN, vị trí EN, Ta, RH, Tg, v, hoạt động
POINTS = [
    ("Tầng 1", "Level 1", "Khu vực tiếp tân", "Reception area", 24.1, 58.6, 24.6, 0.32, ACT_SIT),
    ("Tầng 1M", "Level 1M", "Văn phòng BM", "BM Office", 24.1, 59.8, 24.6, 0.12, ACT_SIT),
    ("Tầng 10", "Level 10", "Sảnh thang máy", "Elevator lobby", 21.9, 57.2, 22.7, 0.19, ACT_STD),
    ("Tầng 16", "Level 16", "Sảnh thang máy", "Elevator lobby", 22.2, 54.5, 24.2, 0.31, ACT_STD),
    ("Tầng 31", "Level 31", "Sảnh thang máy", "Elevator lobby", 23.8, 60.5, 24.0, 0.15, ACT_STD),
    ("Tầng 35", "Level 35", "Sảnh thang máy", "Elevator lobby", 24.4, 65.3, 24.4, 0.13, ACT_STD),
]
XLSX = IN / "ThucHien" / f"{FULL} - TinhToanPMV.xlsm"
PHIEU_NO = f"{FULL} - Nhiệt Ẩm, PMV"


def fmt(x, nd, en):
    s = f"{x:.{nd}f}"
    if s.startswith("-"):
        s = "- " + s[1:]
    return s if en else s.replace(".", ",")


# ----------------------------------------------------------------------------------------------
# Phiếu tính toán PMV (form có macro 039562 — Excel COM tính bằng hàm VBA của form)
# ----------------------------------------------------------------------------------------------
# ----------------------------------------------------------------------------------------------
# Hiệu chỉnh theo giấy hiệu chuẩn — bật riêng hồ sơ này (người dùng 05/12/2026: "bật hiệu chỉnh theo giấy
# cho hồ sơ"; AP_HIEU_CHINH chung vẫn tắt). Đúng = chỉ thị − sai số nội suy giữa 2 điểm kẹp; ngoài khoảng trừ
# sai số điểm biên (AGENTS 15). Tg: giấy SATO không có bảng nhiệt độ cầu đen -> không hiệu chỉnh.
# ----------------------------------------------------------------------------------------------
CAL = {
    "ta": PiecewiseCal("Nhiệt độ không khí, °C — SATO SK-170GT (MT53), giấy Q326C087309 (HLDL26003225.01) ngày "
                       "27/07/2026", [(10.1, 10.00, 0.1), (20.0, 20.00, 0.0), (24.9, 25.00, -0.1),
                                      (29.8, 30.00, -0.2), (34.8, 35.00, -0.2), (39.7, 40.00, -0.3)], 1),
    "rh": PiecewiseCal("Độ ẩm, %RH — SATO SK-170GT (MT53), giấy Q326C087309 (HLDL26003225.01) ngày 27/07/2026",
                       [(34.4, 30.0, 4.4), (52.8, 50.0, 2.8), (71.8, 70.0, 1.8), (89.8, 90.0, -0.2)], 1),
    "v": PiecewiseCal("Tốc độ gió, m/s — Kanomax 6501 (MT01-1), giấy KT3-02665AHL5 ngày 17/12/2025",
                      [(0.48, 0.56, -0.08), (0.86, 0.98, -0.12), (4.33, 5.05, -0.72)], 2),
}
CAL_NOTE = "Q326C087309 (SATO MT53), KT3-02665AHL5 (Kanomax MT01-1)"


def pmv_point(p) -> PmvPoint:
    return PmvPoint(f"{p[2]} – {p[0]}", ta=p[4], tg=p[6], rh=p[5], v=p[7], activity=p[8][0], clothing=CLOTH[0])


RAW_POINTS = POINTS
POINTS = []
for _p in RAW_POINTS:
    _c = corrected(pmv_point(_p), CAL)
    POINTS.append(_p[:4] + (_c.ta, _c.rh, _c.tg, _c.v, _p[8]))


def build_excel():
    """Phiếu PMV dùng chung (Core/Tools/pmv_calc.py): a) số đọc, b) sau hiệu chỉnh, macro form 039562."""
    return build_pmv_workbook([pmv_point(p) for p in RAW_POINTS], XLSX, PHIEU_NO, SAMPLE_DATE,
                              cals=CAL, cal_note=CAL_NOTE)


# ----------------------------------------------------------------------------------------------
# Chung
# ----------------------------------------------------------------------------------------------
def ptext(el):
    return "".join(t.text or "" for t in el.iter(W + "t"))


def prep_photo(path: Path) -> str:
    """Xoay theo EXIF, ảnh dọc xoay 90° nằm ngang, thu nhỏ — không crop (AGENTS 3); lưu `_optimized`."""
    from PIL import Image, ImageOps
    im = ImageOps.exif_transpose(Image.open(path))
    if im.height > im.width:
        im = im.rotate(90, expand=True)
    if im.width > 1600:
        im = im.resize((1600, int(im.height * 1600 / im.width)), Image.Resampling.LANCZOS)
    out = path.parent / "_optimized" / f"opt_{path.stem}.jpg"
    out.parent.mkdir(exist_ok=True)
    im.convert("RGB").save(out, "JPEG", quality=88)
    return str(out)


def fill_photos(tbl: Table):
    """Bảng ảnh form (2 hàng × 2 ô) -> 1 hàng 2 ảnh rộng 7,5 cm (AGENTS 3)."""
    trs = tbl._tbl.findall(W + "tr")
    for tr in trs[1:]:
        tbl._tbl.remove(tr)
    row = _Row(trs[0], tbl)
    for cell, ph in zip(row.cells, PHOTOS):
        p0 = cell.paragraphs[0]
        for p in cell.paragraphs[1:]:
            p._p.getparent().remove(p._p)
        for ch in [c for c in p0._p if c.tag != qn("w:pPr")]:
            p0._p.remove(ch)
        p0.add_run().add_picture(prep_photo(ph), width=Cm(PHOTO_CM))
        for sr in p0._p.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect"):
            sr.attrib.clear()
    from Core.Styling.tables import add_cant_split
    add_cant_split(row)


def rebuild_rows(tbl: Table, first: int, values: list):
    """Giữ hàng tiêu đề, nhân hàng `first` của form làm khuôn cho từng dòng `values`."""
    trs = tbl._tbl.findall(W + "tr")
    proto = copy.deepcopy(trs[first])
    for tr in trs[first:]:
        tbl._tbl.remove(tr)
    for vals in values:
        tr = copy.deepcopy(proto)
        tbl._tbl.append(tr)
        for c, v in zip(ucells(_Row(tr, tbl)), vals):
            set_cell(c, v)


def polish_table(tbl: Table, n_head: int = 1):
    """Bảng 13pt (AGENTS 3), lặp dòng tiêu đề khi sang trang."""
    for r in tbl._tbl.iter(W + "r"):
        rPr = r.find(W + "rPr")
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        for tag in ("w:sz", "w:szCs"):
            e = rPr.find(qn(tag))
            if e is None:
                e = OxmlElement(tag)
                rPr.append(e)
            e.set(qn("w:val"), "26")
    for tr in tbl._tbl.findall(W + "tr")[:n_head]:
        trPr = tr.find(W + "trPr")
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0 if tr.find(W + "tblPrEx") is None else 1, trPr)
        if trPr.find(W + "tblHeader") is None:
            trPr.append(OxmlElement("w:tblHeader"))


def compact_rows(tbl: Table, twips: int = 440):
    """Hàng 1 dòng ~0,78 cm (AGENTS 3, 9): chiều cao atLeast 440, đoạn trong ô không giãn; ô chỉ tiêu 1 mục bỏ gạch
    đầu dòng tự động của form."""
    for tr in tbl._tbl.findall(W + "tr"):
        trPr = tr.find(W + "trPr")
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0 if tr.find(W + "tblPrEx") is None else 1, trPr)
        h = trPr.find(W + "trHeight")
        if h is None:
            h = OxmlElement("w:trHeight")
            trPr.append(h)
        h.set(qn("w:val"), str(twips))
        h.set(qn("w:hRule"), "atLeast")
        for p in tr.iter(W + "p"):
            para = Paragraph(p, None)
            para.paragraph_format.space_before = 0
            para.paragraph_format.space_after = 0
            pPr = p.find(W + "pPr")
            if pPr is not None and pPr.find(W + "numPr") is not None:
                pPr.remove(pPr.find(W + "numPr"))
                ind = pPr.find(W + "ind")
                if ind is not None:
                    pPr.remove(ind)


# độ rộng cột bảng PMV (%) — VN và EN như nhau để ngắt dòng / trang trùng nhau (AGENTS 9)
PMV_COLS = (4.5, 17, 6, 6, 6, 6.5, 11, 6, 18.5, 6, 6, 6.5)


def set_widths(tbl: Table, pcts):
    grid = tbl._tbl.find(W + "tblGrid").findall(W + "gridCol")
    total = sum(int(g.get(qn("w:w"))) for g in grid)
    ws = [round(total * x / sum(pcts)) for x in pcts]
    for g, w in zip(grid, ws):
        g.set(qn("w:w"), str(w))
    tblPr = tbl._tbl.find(W + "tblPr")
    lay = tblPr.find(W + "tblLayout")
    if lay is None:
        lay = OxmlElement("w:tblLayout")
        tblPr.append(lay)
    lay.set(qn("w:type"), "fixed")
    for tr in tbl._tbl.findall(W + "tr"):
        k = 0
        for tc in tr.findall(W + "tc"):
            tcPr = tc.find(W + "tcPr")
            gs = tcPr.find(W + "gridSpan") if tcPr is not None else None
            n = int(gs.get(qn("w:val"))) if gs is not None else 1
            tw = tcPr.find(W + "tcW") if tcPr is not None else None
            if tw is not None:
                tw.set(qn("w:type"), "dxa")
                tw.set(qn("w:w"), str(sum(ws[k:k + n])))
            k += n


def fix_old_code(doc):
    """Mọi header / footer (kể cả trang đầu / trang chẵn không dùng) không còn mã hồ sơ form 039562; header / footer
    của section form đã bỏ (không sectPr nào trỏ tới) -> gỡ khỏi gói."""
    R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    even_on = doc.settings.element.find(W + "evenAndOddHeaders") is not None
    for sec in doc.sections:  # header trang đầu / trang chẵn của form không dùng nữa -> bỏ tham chiếu
        for ref in list(sec._sectPr.findall(W + "headerReference") + sec._sectPr.findall(W + "footerReference")):
            typ = ref.get(qn("w:type"))
            if (typ == "first" and not sec.different_first_page_header_footer) or (typ == "even" and not even_on):
                sec._sectPr.remove(ref)
    used = {ref.get(R) for ref in doc.element.body.iter(W + "headerReference", W + "footerReference")}
    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype.endswith(("/header", "/footer")) and rid not in used:
            doc.part.drop_rel(rid) if hasattr(doc.part, "drop_rel") else None
            doc.part.rels.pop(rid, None)
    for rel in list(doc.part.rels.values()):
        if rel.reltype.endswith(("/header", "/footer")):
            el = rel.target_part.element
            for t in el.iter(W + "t"):
                if t.text and "039562" in t.text:
                    t.text = t.text.replace("Q326D039562", FULL).replace("039562", CODE)


def unnumber(p_el, text):
    """Đề mục đánh số tự động của form -> chữ (số mục cố định, bìa đổi form)."""
    pPr = p_el.find(W + "pPr")
    if pPr is not None and pPr.find(W + "numPr") is not None:
        pPr.remove(pPr.find(W + "numPr"))
        ind = pPr.find(W + "ind")
        if ind is not None:
            pPr.remove(ind)
    set_par(Paragraph(p_el, None), text)


def loc_name(p, en):
    return f"{p[3]} – {p[1]}" if en else f"{p[2]} – {p[0]}"


# ----------------------------------------------------------------------------------------------
# TBKQ
# ----------------------------------------------------------------------------------------------
def build_tbkq(lang: str, res: list) -> Path:
    en = lang == "en"
    doc = docx.Document(str(FORM_TBKQ[lang]))
    body = doc.element.body
    els = list(body)
    brks = [e for e in els if e.tag == W + "p" and e.find(".//" + W + "sectPr") is not None]
    # bỏ TVOC, O3, CO, bụi (từ đề mục "Kết quả đo nồng độ…" tới hết ngắt section phụ lục 1) -> phụ lục 1 section
    start = next(e for e in els if e.tag == W + "p" and ptext(e).strip().startswith(
        ("Measurement result of TVOC", "Kết quả đo nồng độ các chất")))
    i0, i1 = els.index(start), els.index(brks[1])
    for e in els[i0:i1]:
        body.remove(e)
    # giữ ngắt section phụ lục 1 (khổ dọc) -> 9.1 + ảnh trang dọc, 9.2 bảng PMV khổ ngang (người dùng 05/12/2026)
    for k in list(brks[1]):
        if k.tag != W + "pPr":
            brks[1].remove(k)

    # 9.1 Nội dung thực hiện
    for p in doc.paragraphs:
        tx = p.text.strip()
        if tx.startswith(("Nội dung thực hiện", "Performance content")):
            unnumber(p._p, "9.1. Performance content" if en else "9.1 Nội dung thực hiện")
        elif tx.startswith(("- Các khu vực đo", "- The measurement areas")):
            set_par(p, f"- The measurement areas and parameters were indicated by {CLIENT_EN}, detailed as follows:"
                    if en else f"- Các khu vực đo và chỉ tiêu thực hiện theo sự chỉ định của {CLIENT_VN}, cụ thể "
                               "như sau:")
        elif tx.startswith(("Kết quả đo nhiệt độ", "Measurement result of air temperature")):
            unnumber(p._p, "9.2. Measurement result of air temperature, humidity and PMV index calculation" if en
                     else "9.2 Kết quả đo nhiệt độ, độ ẩm và tính toán chỉ số PMV")
    par = "Temperature, humidity and PMV index." if en else "Nhiệt độ, độ ẩm và chỉ số PMV."
    t_loc = next(t for t in doc.tables if ucells(t.rows[0])[-1].text.strip() in ("Chỉ tiêu thực hiện", "Parameter"))
    rebuild_rows(t_loc, 1, [[str(i + 1), p[1] if en else p[0], p[3] if en else p[2], par]
                            for i, p in enumerate(POINTS)])
    set_cell(ucells(t_loc.rows[0])[2], "Location" if en else "Vị trí thực hiện")  # không "vị trí đo"/"point" (AGENTS 6)
    polish_table(t_loc)
    compact_rows(t_loc)
    set_widths(t_loc, (1.3, 3.5, 3.9, 7.8))  # trang dọc: cột chỉ tiêu đủ 1 dòng
    t_ph = next(t for t in doc.tables if "graphic" in t._tbl.xml and len(t.rows) == 2)
    fill_photos(t_ph)
    Paragraph(t_ph._tbl.getprevious(), None).paragraph_format.keep_with_next = True  # đoạn dẫn đi liền ảnh

    # 9.2 bảng PMV
    t_pmv = next(t for t in doc.tables if ucells(t.rows[0])[-1].text.strip() == "PMV")
    act = 2 if en else 1
    rebuild_rows(t_pmv, 1, [[str(i + 1), loc_name(p, en), fmt(p[4], 1, en), fmt(p[6], 1, en), fmt(p[5], 1, en),
                             fmt(p[7], 2, en), p[8][act], fmt(r["met"], 1, en), CLOTH[act], fmt(r["clo"], 2, en),
                             fmt(r["tr"], 1, en), fmt(r["pmv"], 2, en)]
                            for i, (p, r) in enumerate(zip(POINTS, res))])
    polish_table(t_pmv)
    compact_rows(t_pmv)
    set_widths(t_pmv, PMV_COLS)
    # Ghi chú: câu công nhận lên dòng đầu (AGENTS 3)
    t_note = next(t for t in doc.tables if ucells(t.rows[0])[0].text.strip().startswith(("Ghi chú", "Note"))
                  and "PMV" in t._tbl.xml)
    cell = ucells(t_note.rows[0])[-1]
    acc = next(p for p in cell.paragraphs if "17020" in p.text)
    cell.paragraphs[0]._p.addprevious(acc._p)

    # phụ lục đánh số trang lại từ 1 (AGENTS 4)
    for s in doc.sections[1:2]:
        pg = s._sectPr.find(qn("w:pgNumType"))
        if pg is None:
            pg = OxmlElement("w:pgNumType")
            s._sectPr.append(pg)
        pg.set(qn("w:start"), "1")
    for s in doc.sections[2:]:  # phần khổ ngang đánh số tiếp (form để start=4)
        pg = s._sectPr.find(qn("w:pgNumType"))
        if pg is not None and pg.get(qn("w:start")) is not None:
            del pg.attrib[qn("w:start")]
    from Core.Builders.tag_context import style_note_tables
    style_note_tables(doc)
    ensure_ending_line(doc)
    names = [eqn(e, lang) for e in EQUIP]
    eq_lines = [f"- {n};" for n in names]
    eq_lines[-1] = eq_lines[-1][:-1] + "."
    cover_2026(doc, FULL, en, {
        "kh_ten": CLIENT_EN if en else CLIENT_VN, "kh_dia_chi": ADDR_EN if en else ADDR_VN,
        "ngay_dk": REG_DATE, "noi_dung_yc": REQ_EN if en else REQ_VN, "ngay_gd": SAMPLE_DATE,
        "dia_diem": LOC_EN if en else LOC_VN, "quy_trinh": PROC,
        "thiet_bi": "\n".join(eq_lines), "can_cu": "-",
        "ket_qua_gd": "See the attached Appendix" if en else "Xem Phụ lục đính kèm", "is_en": en,
        "gdv_chuc_danh": "INSPECTOR" if en else "GIÁM ĐỊNH VIÊN",
        "gdv_ten": gdv_signer(EXECUTOR)[1 if en else 0],
        "ld_chuc_danh_1": "FOR DIRECTOR" if en else "KT. GIÁM ĐỐC",
        "ld_chuc_danh_2": "VICE DIRECTOR" if en else "PHÓ GIÁM ĐỐC",
        "ld_ten": "Le Dang Huyen" if en else "Lê Đăng Huyền"})
    # giữ lề trang khổ ngang của form cho phụ lục (template 2026 là khổ dọc)
    pm_land = copy.deepcopy(doc.sections[-1]._sectPr.find(qn("w:pgMar")))
    header_footer_2026(doc, FULL, en)
    s = doc.sections[-1]
    if s.page_width > s.page_height and pm_land is not None:
        pm = s._sectPr.find(qn("w:pgMar"))
        tpl_m = {k: pm.get(qn("w:" + k)) for k in ("top", "bottom", "header", "footer")}
        pm.getparent().replace(pm, pm_land)
        for k, v in tpl_m.items():  # header / footer phụ lục theo form 2026, trái / phải theo khổ ngang
            if v is not None:
                pm_land.set(qn("w:" + k), v)
    from Core.Builders.tag_context import appendix_total_field
    appendix_total_field(doc)  # phụ lục 2 section -> tổng trang {= {NUMPAGES} - 1} (AGENTS 4)
    fix_old_code(doc)
    for p in doc.paragraphs:  # tiêu đề mục đi liền bảng
        if re.match(r"\s*9\.\d", p.text):
            p.paragraph_format.keep_with_next = True
    out = IN / "TBKQ" / f"TBKQ - {'en' if en else 'viet'} - PMV - {FULL}.docx"
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return out


# ----------------------------------------------------------------------------------------------
# BCKQ
# ----------------------------------------------------------------------------------------------
def page_fields(doc):
    """Header "Trang 1/3" tĩnh của form -> PAGE / NUMPAGES (1 trường NUMPAGES — AGENTS 4)."""
    for s in doc.sections:
        for part in (s.header, s.first_page_header):
            if part.is_linked_to_previous:
                continue
            for p in part._element.iter(W + "p"):
                if not re.fullmatch(r"\s*Trang\s*\d+\s*/\s*\d+\s*", ptext(p) or ""):
                    continue
                runs = p.findall(W + "r")
                for r in runs[1:]:
                    p.remove(r)
                r0 = runs[0]
                for el in list(r0):
                    if el.tag != qn("w:rPr"):
                        r0.remove(el)
                t = OxmlElement("w:t")
                t.set(qn("xml:space"), "preserve")
                t.text = "Trang "
                r0.append(t)
                prev = r0
                for instr, txt in ((" PAGE ", "1"), (None, "/"), (" NUMPAGES ", "2")):
                    rr = copy.deepcopy(r0)
                    rr.find(W + "t").text = txt
                    if instr:
                        fld = OxmlElement("w:fldSimple")
                        fld.set(qn("w:instr"), instr)
                        fld.append(rr)
                        prev.addnext(fld)
                        prev = fld
                    else:
                        prev.addnext(rr)
                        prev = rr


def build_bckq(res: list) -> Path:
    from Core.Builders import assessment_table as at
    doc = docx.Document(str(FORM_BCKQ))
    t0 = doc.tables[0]
    rows = list(t0.rows)
    set_cell(next(c for c in ucells(rows[0]) if "039562" in c.text), FULL)
    vals = {"Đơn vị yêu cầu": CLIENT_VN, "Địa chỉ": ADDR_VN, "Nội dung yêu cầu": REQ_VN, "Địa điểm thực hiện": LOC_VN,
            "Thời gian thực hiện": f"Ngày {SAMPLE_DATE} {TIME_VN}", "Người thực hiện": EXECUTOR}
    for i, r in enumerate(rows):
        cs = ucells(r)
        lab = cs[0].text.strip()
        if lab in vals:
            set_cell(cs[-1], vals[lab])
        elif lab.startswith("Thiết bị"):
            names = [eqn(e, "vn") for e in EQUIP]
            nxt = ucells(rows[i + 1])[0]
            first = nxt.paragraphs[0]
            for p in nxt.paragraphs[1:]:
                p._p.getparent().remove(p._p)
            set_par(first, f"- {names[0]};")
            for n in names[1:]:
                np_ = copy.deepcopy(first._p)
                nxt._tc.append(np_)
                set_par(Paragraph(np_, nxt), f"- {n}.")
    page_fields(doc)
    rt = 7 if len(bckq_reporter(EXECUTOR)) <= 18 else 6
    import unicodedata
    for p in list(doc.paragraphs):
        tx = unicodedata.normalize("NFC", p.text).strip()  # form có chữ Unicode tổ hợp (NFD)
        if tx.startswith("Các khu vực đo"):
            set_par(p, f"Các khu vực đo và chỉ tiêu thực hiện theo sự chỉ định của {CLIENT_VN}, cụ thể như sau:")
        elif tx.startswith(("- Kết quả đo nồng độ bụi", "- Kết quả đo nồng độ TVOC")):
            p._p.getparent().remove(p._p)
        elif tx.startswith("- Kết quả đo nhiệt độ"):
            set_par(p, "- Kết quả đo nhiệt độ, độ ẩm và tính toán chỉ số PMV: xem tại phiếu Kết quả tính toán nhiệt "
                       f"độ, độ ẩm và chỉ số PMV số {PHIEU_NO} ngày {SAMPLE_DATE}.")
        elif tx.startswith("- Nhận xét"):
            set_par(p, "- Đánh giá: Khách hàng tự đánh giá theo yêu cầu nội bộ.")
            sum_rows = []
            for i, (pt, r) in enumerate(zip(POINTS, res)):
                sum_rows.append({"stt": str(i + 1), "ten": loc_name(pt, False), "cha": True})
                for nm, v in (("Nhiệt độ", f"{fmt(pt[4], 1, False)} °C"), ("Độ ẩm", f"{fmt(pt[5], 1, False)} %"),
                              ("Tốc độ gió", f"{fmt(pt[7], 2, False)} m/s"), ("Chỉ số PMV", fmt(r["pmv"], 2, False))):
                    sum_rows.append({"stt": "", "ten": nm, "kq": v, "muc": "-", "dg": "-"})
            tbl = at.summary_table(doc, sum_rows, has_assessment=True)
            p._p.addnext(tbl)
            tbl.addnext(at.legend_paragraph(p._p, at.legend(no_limit=True)))
        elif tx.startswith("Ngày kết thúc hồ sơ thực tế"):
            set_par(p, f"Ngày kết thúc hồ sơ thực tế: {CERT_DATE}")
        elif tx.startswith("Ngày báo cáo"):
            set_par(p, "\t" * rt + f"Ngày báo cáo: {CERT_DATE}")
            p.paragraph_format.right_indent = Cm(0)
        elif tx.startswith("Người báo cáo"):
            set_par(p, "\t" * rt + f"Người báo cáo: {bckq_reporter(EXECUTOR)}", bold=False)
            p.paragraph_format.right_indent = Cm(0)
    t_loc = next(t for t in doc.tables if ucells(t.rows[0])[-1].text.strip() == "Nội dung thực hiện")
    rebuild_rows(t_loc, 1, [[str(i + 1), p[0], p[2], "Nhiệt độ, độ ẩm và tính toán chỉ số PMV"]
                            for i, p in enumerate(POINTS)])
    polish_table(t_loc)
    compact_rows(t_loc)
    for tr in t_loc._tbl.findall(W + "tr")[1:]:  # ô nội dung căn trái (căn đều + ngắt dòng làm giãn chữ)
        Paragraph(tr.findall(W + "tc")[-1].find(W + "p"), None).alignment = 0
    t_ph = next(t for t in doc.tables if "graphic" in t._tbl.xml and len(t.rows) == 2)
    fill_photos(t_ph)
    Paragraph(t_ph._tbl.getprevious(), None).paragraph_format.keep_with_next = True
    from Core.Builders.tag_context import justify_body_text
    justify_body_text(doc)
    out = IN / "ThucHien" / f"BCKQ - 1 - pmv - {FULL}.docx"
    doc.save(str(out))
    return out


def export_pdf(paths, final=False):
    from build_tamanh_mtld_2026 import export_pdf as _exp
    return _exp(paths, final=final)


if __name__ == "__main__":
    res = build_excel()
    for p, r in zip(POINTS, res):
        print(f"  {p[0]:8} Ta {p[4]} Tg {p[6]} RH {p[5]} v {p[7]} -> {r}")
    print("[OK]", XLSX)
    outs = [build_tbkq(lang, res) for lang in ("vn", "en")]
    for o in outs:
        print("[OK]", o)
    b = build_bckq(res)
    print("[OK]", b)
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import convert_xlsx_to_pdf
        print(export_pdf(outs, final=True))
        print(export_pdf([b]))
        print("[OK]", convert_xlsx_to_pdf(str(XLSX), str(IN / "pdf" / (XLSX.stem + ".pdf"))))
