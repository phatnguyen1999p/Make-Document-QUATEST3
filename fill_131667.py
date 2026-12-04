# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D131667 - Chi nhánh Công ty TNHH Thực phẩm Pepsico Việt Nam tại Ninh Bình (06/11/2026) — khí nitơ, 1 vị trí,
1 chứng thư (VN + EN). Điền vào FORM hồ sơ 75114 (khí nitơ Olam) người dùng để trong thư mục hồ sơ (AGENTS mục 13).

Nguồn (Input/131667 — chép từ Z 30/11/2026, chỉ đọc):
  0. Q326D131667 - BBLM.pdf — BM3030.02 2 trang: ngày 06/11/2026; PYC Q326D131667 ngày 16/10/2026; Chi Nhánh Công Ty TNHH
      Thực Phẩm Pepsico Việt Nam Tại Ninh Bình; địa chỉ = địa điểm "Lô CN02, khu công nghiệp Đồng Văn I mở rộng, Phường
      Đồng Văn, Tỉnh Ninh Bình"; "Lấy mẫu, phân tích hàm lượng tổng dầu, hàm lượng nước và độ tinh khiết, tạp chất trong
      khí Nitơ"; bắt đầu 13h00; Pall + ORBO, DP 510 + CS16; N2.TC.KN.01; vị trí 1 (viết tay) "Khí Nitơ tại bình chứa khí
      Nitơ Pepsico 012025-08": N2, O2 (lấy mẫu), CO (đo), hàm lượng nước (đo), tổng dầu (dầu hạt, dầu hơi). Ký "NK Toàn".
  Q326D131667 - TBKQ/Q326D131667 - edoc/Q326D131667 - ghi chep.pdf (người dùng scan 30/11/2026) — BM3030.01 2 trang:
      06/11/2026 13h00 – 17h30; "Bình chứa khí Nitơ Pepsico 012025-08"; trạng thái không đánh dấu; tổng dầu ~0,5 bar,
      35 / 01 L/phút, 13h30 – 17h30, 30,3 °C, MTTN26021496, HDTN26014639; điểm sương CS-3, 5,1 bar, 15h25 – 15h46,
      Ctp −78,9 °C, 30,3 °C; bình khí DKTN26006459; CO đo tại hiện trường < 5 ppm; NOx < 0,5 ppm.
  0. Q326D131667 - 1 - tinh toan do am.pdf + 1. Q326D131667 - N.xlsx (phiếu Q326D131667/1 ngày 11/11/2026, người dùng):
      Máy 3 (DP 510): T1 −79,18 / −78,58 °C, khí 30,48 / 30,13 °C, 5,2 / 4,9 bar, 15h26 / 15h46; quy đổi 7 bar −77,16 °C;
      hàm lượng nước 0,11 ppm.
  KQTN: DKTN26006459 (16/11/2026; N2 98,43 %, O2 1,57 %, tạp chất khác KPH – LOD 0,005 % v/v; ASTM D1946-24);
      HDTN26014639 (16/11/2026; dầu hạt KPH, LOD 0,01 mg); MTTN26021496 .01 dầu hơi KPH (LOD 5 µg/ống), .02 Blank KPH
      (20/11/2026). Nhận mẫu 09/11/2026. PYC thử nghiệm: dự kiến trả 17/11 (DKTN, HDTN), 14/11 (MTTN).
  2. 75114 - TBKQ - 2 - vn/en - N2.docx, 2. 75114 - BCKQTĐ - 2 - khi nito.docx, 2. tinh toan tong dau.xlsx — FORM.
  MST 3702139167-008 (người dùng 30/11/2026): tên VN, địa chỉ khớp 100 % (EXACT_MATCH, đang hoạt động); tên quốc tế
      "NINH BINH BRANCH OF PEPSICO FOODS VIETNAM COMPANY".

Quyết định của người dùng (30/11/2026):
  - MST 3702139167-008; "Đã scan xong" (ghi chép); "Dùng mức yêu cầu theo form đi" -> giữ cột Mức yêu cầu của form 75114
    (N2 > 99, O2 < 1, NOx < 10, CO < 10, nước < 500 ppm, tổng dầu < 0,01 mg/m³).

Quyết định của người dùng (30/11/2026, lần 2): "1. oke đúng rồi" (tên vị trí); "2. Đang hoạt động; Đang vận hành" (hệ thống
  tạo khí nitơ; nhà xưởng); "3. oke" (ống Kitagawa 106SC, 175U); "4. oke lấy theo form" (câu mức yêu cầu) -> bỏ tô vàng.

Suy luận của AI (đã được người dùng xác nhận 30/11/2026 — giữ để tra cứu):
  - Tên vị trí "Khí nitơ tại bình chứa khí nitơ Pepsico 012025-08" (chữ viết tay, số bình đọc chưa chắc).
  - Ký hiệu N1 (phiếu người dùng ghi "N" — AGENTS mục 6: vị trí đầu ghi N1).
  - Mức yêu cầu theo form ghi "cung cấp bởi đại diện <Pepsico>" (Căn cứ, ghi chú (1)) — form gốc là mức Olam.
  - Mã ống Kitagawa (106SC, 175U) theo form; CO đọc < 5 ppm (form 106SC đọc < 1,0).
  - Trạng thái hệ thống / nhà xưởng: ghi chép không đánh dấu -> ………
  - Nitơ 98,43 % < 99 % và oxy 1,57 % > 1 % -> không đạt, in đậm (form không có đoạn Đánh giá — giữ như form).
  - Ngày gửi mẫu = ngày BBLM 06/11/2026; ngày yêu cầu cấp KQTN = ngày KQTN (người dùng 27/11/2026).
  - Lưu lượng / thời gian lấy mẫu dầu: 35 / 1 L/phút, 240 phút (ghi chép); nhiệt độ khí 30,3 °C (ghi chép).

Chạy:  python fill_131667.py [--pdf]
"""
import argparse
import copy
import os
import shutil
import sys
from datetime import date

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_ton_tai_Z"))

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm

from Core.Models import Dossier, ClientInfo, PersonnelInfo
from Core.Builders.tag_context import PLACEHOLDER, style_note_tables
from Core.Tools.equipment_names import eq
from Core.Tools.qa_check import check_single_docx
from build_128967 import _ptext, _set_text, _set_cell, _highlight_placeholders
from build_140349 import _highlight_text
from fill_141200 import replace_in

CODE, CODE6 = "Q326D131667", "131667"
INP = os.path.join(WORKSPACE, "Input", CODE6)
REG_DATE, SAMPLE_DATE, START, END = "16/10/2026", "06/11/2026", "13:00", "17:30"
CERT_DATE = "20/11/2026"                        # KQTN muộn nhất (MTTN26021496)
TODAY = date.today().strftime("%d/%m/%Y")
SEND_DATE = SAMPLE_DATE                         # ngày gửi mẫu theo BBLM
KQ = {"dk": ("DKTN26006459", "16/11/2026"), "hoi": ("MTTN26021496", "20/11/2026"), "hat": ("HDTN26014639", "16/11/2026")}
PHIEU_DEW = f"{CODE}/1 ngày 11/11/2026"
PHIEU_OIL = f"{CODE}/2 ngày {CERT_DATE}"

CLIENT_VN = "Chi nhánh Công ty TNHH Thực phẩm Pepsico Việt Nam tại Ninh Bình"
CLIENT_EN = "Ninh Binh Branch of PepsiCo Foods Vietnam Company"           # tên quốc tế theo MST
ADDR_VN = "Lô CN02, khu công nghiệp Đồng Văn I mở rộng, phường Đồng Văn, tỉnh Ninh Bình"
ADDR_EN = "Lot CN02, Dong Van I Extended Industrial Park, Dong Van ward, Ninh Binh province"
LOC_VN, LOC_EN = f"Nhà máy của {CLIENT_VN} - {ADDR_VN}", f"Factory of {CLIENT_EN} - {ADDR_EN}"
SCOPE_VN = "Lấy mẫu, phân tích hàm lượng tổng dầu, hàm lượng nước và độ tinh khiết, tạp chất trong khí nitơ"
SCOPE_EN = "Sampling and analysis of total oil content, water content, purity and impurities in nitrogen gas"
SYM = "N1"
NAME_VN = "Khí nitơ tại bình chứa khí nitơ Pepsico 012025-08"
NAME_EN = "Nitrogen gas at the Pepsico nitrogen receiver tank 012025-08"
OLAM_VN = "Chi nhánh Công ty TNHH Olam Việt Nam tại khu công nghiệp Biên Hòa II"
OLAM_EN = "Branch of Olam Vietnam Limited in Bien Hoa II industrial zone"
KITA_VN, KITA_EN = "Ống chỉ thị Kitagawa (106SC, 175U)", "Test tube Kitagawa (106SC, 175U)"
PHOTO = os.path.join(INP, "photo", "N.jpg")
# kết quả: N2, tạp chất, O2, NOx, CO, nước, tổng dầu (VN dấu phẩy)
RES = {"n2": "98,43", "imp": "< 0,005", "o2": "1,57", "nox": "< 0,5", "co": "< 5", "h2o": "0,11", "oil": "< 0,01"}
FAIL = {"n2", "o2"}                              # theo mức form: N2 > 99, O2 < 1


def eq_lines(is_en):
    oil, dp = eq("oil_kit"), eq("cs_dp510")
    if is_en:
        return ["Gas cylinder;", KITA_EN + ";", oil.name_en + ";", dp.name_en + "."]
    return ["Bình khí lấy mẫu;", KITA_VN + ";", oil.name_vn + ";", dp.name_vn + "."]


def ps(el):
    return el.findall(qn("w:p"))


def set_cell_lines(tc, lines):
    """Ô có nhiều đoạn: giữ số đoạn = số dòng (chép đoạn đầu / bỏ đoạn thừa)."""
    pars = ps(tc)
    while len(pars) < len(lines):
        pars[-1].addnext(copy.deepcopy(pars[-1]))
        pars = ps(tc)
    for p in pars[len(lines):]:
        tc.remove(p)
    for p, t in zip(ps(tc), lines):
        _set_text(p, t)


def bold_cell(tc, on=True):
    for r in tc.iter(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            rpr = r.makeelement(qn("w:rPr"), {})
            r.insert(0, rpr)
        for tag in ("w:b", "w:bCs"):
            for x in rpr.findall(qn(tag)):
                rpr.remove(x)
            if on:
                rpr.insert(0, rpr.makeelement(qn(tag), {}))


def tcs(tr):
    return tr.findall(qn("w:tc"))


def drop_grid_col(tbl, col):
    """Xóa cột lưới `col` (0-based) của bảng: bỏ ô đúng cột đó, ô gộp ngang qua cột thì giảm gridSpan."""
    grid = tbl.find(qn("w:tblGrid"))
    gcs = grid.findall(qn("w:gridCol"))
    gone = int(gcs[col].get(qn("w:w")))
    grid.remove(gcs[col])
    keep = gcs[col - 1]
    keep.set(qn("w:w"), str(int(keep.get(qn("w:w"))) + gone))
    for tr in tbl.findall(qn("w:tr")):
        pos = 0
        for tc in tcs(tr):
            pr = tc.find(qn("w:tcPr"))
            gs = pr.find(qn("w:gridSpan")) if pr is not None else None
            span = int(gs.get(qn("w:val"))) if gs is not None else 1
            if pos <= col < pos + span:
                if span > 1:
                    gs.set(qn("w:val"), str(span - 1))
                else:
                    prev = tc.getprevious()
                    tr.remove(tc)
                    if prev is not None and prev.tag == qn("w:tc"):     # ô bên trái nhận phần rộng
                        w = prev.find(f"{qn('w:tcPr')}/{qn('w:tcW')}")
                        if w is not None and w.get(qn("w:type")) == "dxa":
                            w.set(qn("w:w"), str(int(w.get(qn("w:w"))) + gone))
                break
            pos += span


def swap_photo(doc, tbl):
    """Bảng ảnh của form (2 ảnh hồ sơ cũ) -> 1 ảnh N.jpg căn giữa (AGENTS mục 3: 1 ảnh căn giữa trang)."""
    from build_128967 import _jpg
    blips = list(tbl.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
    new = open(_jpg(PHOTO, os.path.join(INP, "photo", "_optimized")), "rb").read()
    rid = blips[0].get(qn("r:embed"))
    doc.part.related_parts[rid]._blob = new
    for tr in tbl.findall(qn("w:tr")):
        for tc in tcs(tr)[1:]:
            tr.remove(tc)
    grid = tbl.find(qn("w:tblGrid"))
    gcs = grid.findall(qn("w:gridCol"))
    tot = sum(int(g.get(qn("w:w"))) for g in gcs)
    for g in gcs[1:]:
        grid.remove(g)
    gcs[0].set(qn("w:w"), str(tot))
    from PIL import Image
    im = Image.open(PHOTO)
    w, h = (im.size if im.width >= im.height else (im.height, im.width))
    cx = int(Cm(8.0))
    cy = int(cx * h / w)
    for ext in tbl.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"):
        ext.set("cx", str(cx)); ext.set("cy", str(cy))
    for ext in tbl.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}ext"):
        if ext.get("cx"):
            ext.set("cx", str(cx)); ext.set("cy", str(cy))
    from docx.table import Table
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    Table(tbl, doc).alignment = WD_TABLE_ALIGNMENT.CENTER
    for p in tbl.iter(qn("w:p")):
        from docx.text.paragraph import Paragraph
        Paragraph(p, None).alignment = WD_ALIGN_PARAGRAPH.CENTER
    for tc in tbl.iter(qn("w:tc")):
        w_ = tc.find(f"{qn('w:tcPr')}/{qn('w:tcW')}")
        if w_ is not None:
            w_.set(qn("w:w"), "5000"); w_.set(qn("w:type"), "pct")


def fix_location_table(tbl, is_en):
    rows = tbl.findall(qn("w:tr"))
    for r in rows[2:]:
        tbl.remove(r)
    c = tcs(rows[1])
    _set_cell(c[0], NAME_EN if is_en else NAME_VN)
    _set_cell(c[1], SYM)
    lines = (["- Contents of nitrogen, oxygen, other impurities, carbon monoxide and nitrogen oxides;",
              "- Water content;", "- Total oil content."] if is_en else
             ["- Hàm lượng nitơ, oxy, các tạp chất khác, cacbon monoxit và các nitơ oxit;",
              "- Hàm lượng nước;", "- Hàm lượng tổng dầu."])
    set_cell_lines(c[2], lines)


def fill_tbkq(is_en):
    src = os.path.join(INP, f"2. 75114 - TBKQ - 2 - {'en' if is_en else 'vn'} - N2.docx")
    dst = os.path.join(INP, "TBKQ", f"TBKQ - {'en' if is_en else 'viet'} - khi nito - {CODE}.docx")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(src, dst)
    doc = Document(dst)
    body = doc.element.body
    for s in doc.sections:
        for h in (s.header._element, s.first_page_header._element):
            replace_in(h, "Q326D075114/2/E" if is_en else "Q326D075114/2", f"{CODE}/E" if is_en else CODE)
            replace_in(h, "03/08/2026", CERT_DATE)
    replace_in(body, OLAM_EN if is_en else OLAM_VN, CLIENT_EN if is_en else CLIENT_VN)
    replace_in(body, "02 locations" if is_en else "02 vị trí", "01 location" if is_en else "01 vị trí")
    t0, t1, t3, t4, t5 = (doc.tables[i]._tbl for i in (0, 1, 3, 4, 5))
    r = t0.findall(qn("w:tr"))
    val = lambda i: tcs(r[i])[-1]
    _set_cell(val(2), ADDR_EN if is_en else ADDR_VN)
    _set_cell(val(3), (f"Inspection application no. {CODE} dated on {REG_DATE}" if is_en else
                       f"Giấy yêu cầu và nhận giám định số {CODE} ngày {REG_DATE}"))
    _set_cell(val(4), SCOPE_EN if is_en else SCOPE_VN)
    _set_cell(val(5), f"From {SAMPLE_DATE}" if is_en else f"Từ ngày {SAMPLE_DATE}")
    _set_cell(val(6), LOC_EN if is_en else LOC_VN)
    _set_cell(val(7), "QUATEST 3 3030:2025, N2.TC.KN.01")
    set_cell_lines(tcs(r[9])[0], eq_lines(is_en))
    # người dùng 30/11/2026: hệ thống "Đang hoạt động"; nhà xưởng "Đang vận hành" (form ghi sẵn "Đang hoạt động")
    if not is_en:
        for p in body.iterchildren(qn("w:p")):
            if _ptext(p).strip().startswith("Trạng thái nhà xưởng"):
                replace_in(p, "Đang hoạt động", "Đang vận hành")
    fix_location_table(t1, is_en)
    swap_photo(doc, t3)
    # bảng kết quả: bỏ cột N2, bỏ THC + vi sinh; dòng tạp chất khác thành dòng số liệu
    drop_grid_col(t4, 5)
    rows = t4.findall(qn("w:tr"))
    _set_cell(tcs(rows[1])[-1], SYM)
    dec = (lambda s: s.replace(",", ".")) if is_en else (lambda s: s)
    imp = copy.deepcopy(rows[4])
    rows[3].addprevious(imp)
    t4.remove(rows[3])
    ci = tcs(imp)
    _set_cell(ci[0], "Other impurities" if is_en else "Các tạp chất khác")
    _set_cell(ci[3], "-")
    data = {2: "n2", 4: "o2", 6: "nox", 7: "co", 8: "h2o", 9: "oil"}
    for i, k in data.items():
        c = tcs(rows[i])[-1]
        _set_cell(c, dec(RES[k]))
        bold_cell(c, k in FAIL)
    _set_cell(ci[-1], dec(RES["imp"]))
    bold_cell(ci[-1], False)
    for i in (5, 10, 11, 12):
        t4.remove(rows[i])
    nrows = t5.findall(qn("w:tr"))
    t5.remove(nrows[3])                         # ghi chú "Không có chỉ thị" (không đo vi sinh)
    from fill_141200 import _fix_format
    strip_highlights(doc)
    drop_form_ending_lines(doc)
    _fix_format(doc)                            # 12,5 -> 13pt, lặp tiêu đề, Ghi chú sát bảng, đường kết thúc chuẩn
    from Core.Styling.tables import add_tbl_header
    add_tbl_header(doc.tables[1].rows[0])       # bảng vị trí (bản EN tiêu đề "Performance location")
    for sr in body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect"):
        sr.attrib.clear()
    _highlight_placeholders(doc)
    # người dùng 30/11/2026 đã xác nhận tên vị trí, ống Kitagawa, câu mức yêu cầu -> không tô vàng
    style_note_tables(doc)
    doc.save(dst)
    print(f"[131667] TBKQ {'EN' if is_en else 'VN'} -> {dst}")
    return dst


def strip_highlights(doc):
    """Bỏ tô vàng sót của form hồ sơ cũ (ô kết quả, dòng KQTN) trước khi tô lại chỗ cần người dùng soát."""
    for el in [doc.element.body] + [s.header._element for s in doc.sections]:
        for h in list(el.iter(qn("w:highlight"))):
            h.getparent().remove(h)


def drop_form_ending_lines(doc):
    """Đường kết thúc của form (hình nổi thinThick neo ở đoạn giữa văn bản) -> bỏ, rồi đặt đường chuẩn (AGENTS mục 5)."""
    body = doc.element.body
    for r in list(body.iter(qn("w:r"))):
        x = r.xml if hasattr(r, "xml") else ""
        if ("thinThick" in x or "thickThin" in x) and not "".join(t.text or "" for t in r.iter(qn("w:t"))).strip():
            r.getparent().remove(r)


def fix_bckq_format(doc):
    from Core.Styling.tables import add_tbl_header
    from Core.Tools.build_tag_templates import normalize_table_font_sizes
    body = doc.element.body
    for tag in ("w:sz", "w:szCs"):
        for sz in body.iter(qn(tag)):
            if sz.get(qn("w:val")) == "25":
                sz.set(qn("w:val"), "26")
    normalize_table_font_sizes(doc)
    for t in doc.tables[1:]:
        if t.rows and t.rows[0].cells[0].text.strip().startswith("Vị trí"):
            add_tbl_header(t.rows[0])
    for tc in doc.tables[0]._tbl.iter(qn("w:tc")):
        for v in tc.iter(qn("w:vAlign")):
            v.set(qn("w:val"), "top")
    for sr in body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect"):
        sr.attrib.clear()


def set_checkboxes(p, late: bool):
    """Hai ô FORMCHECKBOX trong đoạn: [có, không]."""
    boxes = [cb for cb in p.iter(qn("w:checkBox"))]
    for cb, on in zip(boxes, (late, not late)):
        d = cb.find(qn("w:default"))
        if d is None:
            d = cb.makeelement(qn("w:default"), {})
            cb.append(d)
        d.set(qn("w:val"), "1" if on else "0")
        for c in cb.findall(qn("w:checked")):
            cb.remove(c)


def fill_bckq():
    src = os.path.join(INP, "2. 75114 - BCKQTĐ - 2 - khi nito.docx")
    dst = os.path.join(INP, "ThucHien", f"BCKQ - 1 - khi nito - {CODE}.docx")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(src, dst)
    doc = Document(dst)
    body = doc.element.body
    replace_in(body, OLAM_VN, CLIENT_VN)
    t = [x._tbl for x in doc.tables]
    r = t[0].findall(qn("w:tr"))
    _set_cell(tcs(r[0])[-2], CODE)
    _set_cell(tcs(r[2])[-1], ADDR_VN)
    _set_cell(tcs(r[3])[-1], SCOPE_VN)
    _set_cell(tcs(r[5])[-1], ADDR_VN)
    _set_cell(tcs(r[6])[-1], f"Ngày {SAMPLE_DATE} từ {START} đến {END}")
    set_cell_lines(tcs(r[8])[0], eq_lines(False))
    _set_cell(tcs(r[9])[-1], "Toàn")
    fix_location_table(t[1], False)
    swap_photo(doc, t[2])
    # độ tinh khiết thực tế
    rows = t[3].findall(qn("w:tr"))
    t[3].remove(rows[2])
    c = tcs(rows[1])
    for tc, v in zip(c, (SYM, RES["n2"], "0,000011 (0,11 ppm)", "~ 98,43")):
        _set_cell(tc, v)
    # CO, NOx
    rows = t[4].findall(qn("w:tr"))
    for rr in rows[4:]:
        t[4].remove(rr)
    _set_cell(tcs(rows[1])[0], SYM); _set_cell(tcs(rows[1])[-1], RES["co"])       # ô vị trí gộp dọc 3 dòng
    _set_cell(tcs(rows[3])[-1], RES["nox"])
    for tr in rows[1:4]:                        # ảnh ống Kitagawa của hồ sơ 75114 -> bỏ (hồ sơ này không có ảnh kết quả đo)
        c2 = tcs(tr)[2] if len(tcs(tr)) > 3 else None
        if c2 is not None:
            for r_ in list(c2.iter(qn("w:r"))):
                if r_.find(".//" + qn("w:drawing")) is not None or r_.find(".//" + qn("w:pict")) is not None:
                    r_.getparent().remove(r_)
    # tổng dầu
    rows = t[5].findall(qn("w:tr"))
    t[5].remove(rows[2])
    c = tcs(rows[1])
    _set_cell(c[0], SYM); _set_cell(c[1], SYM)
    set_cell_lines(c[2], [f"- Dầu hơi: xem tại phiếu {KQ['hoi'][0]}.01", f"- Dầu hạt: xem tại phiếu {KQ['hat'][0]}"])
    bold_cell(c[2], False)
    _set_cell(c[3], f"Xem tại phiếu Kết quả tính toán số {PHIEU_OIL}")
    P = doc.paragraphs
    find = lambda s: next(p for p in doc.paragraphs if _ptext(p._p).strip().startswith(s))
    _set_text(find("Hàm lượng nitơ, oxy")._p, "Hàm lượng nitơ, oxy, các tạp chất khác : ")
    _set_text(find("Xem tại phiếu KQTN số DKTN")._p, f"Xem tại phiếu KQTN số {KQ['dk'][0]} ngày {KQ['dk'][1]}")
    replace_in(find("Kết quả thử nghiệm độ tinh khiết")._p, "DKTN26003729", KQ["dk"][0])
    _set_text(find("Xem tại phiếu Kết quả đo nhiệt độ điểm sương")._p,
              f"Xem tại phiếu Tính toán kết quả nhiệt độ điểm sương số {PHIEU_DEW}")
    # vi sinh: bỏ mục; dòng Blank dầu hơi đặt ngay sau bảng tổng dầu (dùng kiểu đoạn "- KQTN của mẫu Blank")
    vs_head = find("Độ nhiễm bẩn vi sinh vật")._p
    kq_line = find("- KQ được biểu thị")._p
    blank = find("- KQTN của mẫu Blank")._p
    t[5].addnext(blank)
    _set_text(blank, f"- KQTN của mẫu Blank (dầu hơi, phiếu {KQ['hoi'][0]}.02): KPH (giới hạn phát hiện 5 µg/ống than) "
                     "→ môi trường lấy mẫu đảm bảo kết quả.")
    for el in (vs_head, t[6], kq_line):
        el.getparent().remove(el)
    # gửi mẫu thử nghiệm: a DKTN, b MTTN, c HDTN; bỏ d (vi sinh)
    gui = [p for p in doc.paragraphs]
    i0 = next(i for i, p in enumerate(gui) if _ptext(p._p).strip().startswith("a. Phiếu KQTN"))
    for k, key in enumerate(("dk", "hoi", "hat")):
        so, ngay = KQ[key]
        blk = gui[i0 + 5 * k: i0 + 5 * k + 5]
        _set_text(blk[0]._p, f"{'abc'[k]}. Phiếu KQTN số {so} ngày {ngay}")
        replace_in(blk[1]._p, _ptext(blk[1]._p).split(":")[-1].strip(), SEND_DATE)
        replace_in(blk[2]._p, _ptext(blk[2]._p).split(":")[-1].strip(), ngay)       # ngày yêu cầu cấp = ngày KQTN
        replace_in(blk[3]._p, _ptext(blk[3]._p).split(":")[-1].strip(), ngay)
        set_checkboxes(blk[4]._p, False)
    for p in gui[i0 + 15: i0 + 20]:
        p._p.getparent().remove(p._p)
    replace_in(find("Ngày kết thúc hồ sơ thực tế")._p, "31/07/2026", TODAY)
    set_checkboxes(find("Trễ")._p, False)
    _set_text(find("Thời gian trễ hạn")._p, "Thời gian trễ hạn: Không")
    nn = find("Nguyên nhân trễ hạn")._p
    _set_text(nn, "Nguyên nhân trễ hạn: Không")
    nxt = nn.getnext()
    if nxt is not None and "Olam" in _ptext(nxt) or (nxt is not None and "email" in _ptext(nxt)):
        nxt.getparent().remove(nxt)
    set_checkboxes(find("Các bất thường")._p, False)
    for p in doc.paragraphs:
        if "Ngày báo cáo" in _ptext(p._p):
            replace_in(p._p, "31/07/2026", TODAY)
    _set_cell(tcs(r[5])[-1], LOC_VN)           # Địa điểm thực hiện ghi đủ tên đơn vị (AGENTS mục 15)
    strip_highlights(doc)
    fix_bckq_format(doc)
    _highlight_placeholders(doc)
    doc.save(dst)
    print(f"[131667] BCKQ -> {dst}")
    return dst


def build_oil_xlsx():
    """Phiếu tổng dầu Q326D131667/2 — sheet '75121 - 3' của form '2. tinh toan tong dau.xlsx' (khối vị trí đầu)."""
    import win32com.client
    src = os.path.join(INP, "2. tinh toan tong dau.xlsx")
    out = os.path.join(INP, "ThucHien", f"{CODE} - TinhToanTongDau.xlsx")
    shutil.copy2(src, out)
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(out)
        for n in [s.Name for s in wb.Worksheets]:
            if n != "75121 - 3":
                wb.Worksheets(n).Delete()
        ws = wb.Worksheets("75121 - 3")
        ws.Name = "TongDau"
        ws.Range("C2").Value = ws.Range("C25").Value = f"Vị trí {SYM}"
        ws.Range("C3").Value = 30.3
        ws.Range("C27").Value, ws.Range("D27").Value = 35, 1
        ws.Range("C28").Formula = ws.Range("D28").Formula = "=60*4"
        ws.Range("C30").NumberFormat = ws.Range("D30").NumberFormat = "@"
        ws.Range("C30").Value, ws.Range("D30").Value = "< 10", "< 5"      # KPH: 0,01 mg = 10 µg; 5 µg/ống
        last = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        ws.Range(f"A34:K{last}").EntireRow.Delete()
        ws.Range("A6:K21").EntireRow.Delete()
        ws.Range("E:J").EntireColumn.Delete()
        ws.Rows(1).Insert()
        ws.Rows(1).RowHeight = 20
        ws.Range("A1").Value = f"Số: {CODE}/2"
        ws.Range("D1").NumberFormat = "@"
        ws.Range("D1").Value = f"Ngày {CERT_DATE}"
        for a, al in (("A1", -4131), ("D1", -4152)):
            ws.Range(a).Font.Name, ws.Range(a).Font.Size, ws.Range(a).Font.Bold = "Times New Roman", 11, True
            ws.Range(a).HorizontalAlignment = al
        ps_ = ws.PageSetup
        ps_.LeftHeader = ps_.CenterHeader = ps_.RightHeader = ""
        last = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        ps_.PrintArea = f"$A$1:$E${last}"
        ps_.Zoom = False
        ps_.FitToPagesWide, ps_.FitToPagesTall = 1, 1
        xl.CalculateFull()
        res = [ws.Cells(r, 3).Text for r in range(1, last + 1) if "đkc" in str(ws.Cells(r, 1).Value)]
        wb.Save()
        wb.Close()
    finally:
        xl.Quit()
    print(f"[131667] phiếu tổng dầu -> {out}; tổng dầu đkc = {res}")
    return out


def split_edoc():
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edoc = os.path.join(INP, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    src_dir = os.path.join(INP, f"{CODE} - TBKQ", f"{CODE} - edoc")
    for name, src in ((f"{CODE6} - BBLM.pdf", os.path.join(INP, f"0. {CODE} - BBLM.pdf")),
                      (f"{CODE6} - Ghi Chep.pdf", os.path.join(src_dir, f"{CODE} - ghi chep.pdf"))):
        d = fitz.open()
        d.insert_pdf(fitz.open(src))
        finish_edoc(d, INP, name)
        d.save(os.path.join(edoc, name))


def dossier():
    d = Dossier(code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE, reg_date=REG_DATE, dossier_type="compressed_air",
                client=ClientInfo(name_vn=CLIENT_VN, name_en=CLIENT_EN, address_vn=ADDR_VN, address_en=ADDR_EN),
                personnel=PersonnelInfo(executor="Toàn"), input_dir=INP, output_dir="", network_dir="")
    d.thuchien_dir = os.path.join(INP, "ThucHien")
    d.tbkq_dir = os.path.join(INP, "TBKQ")
    d.pdf_dir = os.path.join(INP, "pdf")
    return d


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    split_edoc()
    docs = [fill_bckq(), fill_tbkq(False), fill_tbkq(True)]
    xlsx = build_oil_xlsx()
    if a.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        d = dossier()
        d.ensure_output_directories()
        PDFExporter(d).export_files(docs)
        PDFExporter(d).export_excel_files([xlsx])
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
