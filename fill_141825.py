# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D141825 - Công ty TNHH Procter & Gamble Đông Dương (16/11/2026) — đo lưu lượng gió cấp qua 2 lọc HEPA và
tính số lần trao đổi gió của phòng ID (ID room - BSL-2, phòng thí nghiệm vi sinh), 1 chứng thư, TBKQ tiếng Việt.

Nguồn (Input/141825 — chép từ thư mục hồ sơ trên Z 23/11/2026, chỉ đọc):
  0. Q326D141825 - BBLM.pdf — BM3030.02 2 trang: ngày 16/11/2026; PYC Q326D141825 ngày 06/11/2026; "Công Ty TNHH
      Procter & Gamble Đông Dương", "Khu công nghiệp Đồng An, Phường Bình Hòa, TP Hồ Chí Minh" (cả địa chỉ lẫn địa điểm);
      "Đo lưu lượng gió và tính toán số lần trao đổi gió trong phòng"; thời gian viết "Ngày 16/11/2025" (năm in sẵn),
      14h00 – 15h00 (viết tay); thiết bị "Thiết bị đo lưu lượng khí TSI 8375, USA"; quy trình QUATEST 3 3030:2025;
      N2.TC.PS.01; dòng 1 "ID Room 33,6 m³ (2,8 × 3 × 4 m)", lưu lượng gió, đo, số lượng 02; người thực hiện ký "Toàn";
      đại diện KH Trần Gia Khánh.
  0. Q326D141825 - ghi chep.pdf — BM3030.01: nội dung "Đo lưu lượng gió và độ ồn" (in sẵn); 16/11/2026 14h00 – 15h00;
      TSI 8375; HEPA1 61 / 60 / 62, HEPA2 325 / 322 / 328 m³/h; sơ đồ tay 2 HEPA, "33,6 m²".
  0. Q326D141825 - data goc.xls — file xuất máy TSI 8380 serial T83802018011: Test 005 (15:06 – 15:12, 8 mẫu 59, 61,
      60, 62, 229, 230, 230, 226), Test 006 (16:06 – 16:09, 5 mẫu 323, 325, 322, 328, 63); Test 004 ngày 02/11/2026 không
      thuộc hồ sơ. Phiếu dùng 61/60/62 (15:07 – 15:08) và 325/322/328 (16:06 – 16:08), khớp ghi chép.
  0. Q326D141825 - tinh toan.xlsx / tinh toan trao doi gio.pdf — phiếu người dùng lập 22/11/2026: trung bình HEPA 1 = 61,
      HEPA 2 = 325 m³/h, thể tích 33,6 m³, số lần trao đổi gió = (61 + 325) / 33,6 = 11,49 (in 11) lần/h.
  0. MAT BANG.jpg — mặt bằng phòng ID (HEPA 1, HEPA 2, BSC, Autoclave, Eye wash); ảnh 1794…jpg — layout Micro Lab.
      Không có ảnh quá trình đo.
  2. TBKQ.docx, 2. BCKQGD.docx — chứng thư / BCKQ hồ sơ Q326D110180 (Kolowa, đo lưu lượng gió) người dùng để làm form.
  MST: chưa có (không có PYC / GCN trong thư mục) — chưa đối chiếu.

Quyết định của người dùng (23/11/2026, trả lời 7 điểm):
  1. MST: "Để sau" — chưa đối chiếu MST.
  2. Thiết bị TSI 8380 (theo file máy): "oke".
  3. Thời gian theo BBLM 14:00 – 15:00, năm 2026: "đúng rồi, giữ nguyên vậy".
  4. Nội dung theo BBLM, bỏ độ ồn: "đúng rồi".
  5. Số lần trao đổi gió: "11".
  6. Địa điểm thêm tên đơn vị trước địa chỉ BBLM: "oke"; chỉ TBKQ tiếng Việt: "không cần tiếng anh".
  7. Ảnh quá trình: "sẽ bổ sung sau" — tạm dùng sơ đồ MAT BANG.jpg.

Suy luận của AI (cần người dùng xác nhận):
  - Tên vị trí "Miệng cấp gió qua lọc HEPA 1 / 2 - Phòng ID (ID room - BSL-2)", ký hiệu HEPA 1, HEPA 2.

Chạy:  python fill_141825.py [--pdf]
"""

import argparse
import copy
import os
import shutil
import sys
from datetime import date

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm

WORKSPACE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WORKSPACE)

from Core.Tools.equipment_names import eq  # noqa: E402

CODE, CODE6 = "Q326D141825", "141825"
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
SRC_TBKQ = os.path.join(INPUT_DIR, "2. TBKQ.docx")
SRC_BCKQ = os.path.join(INPUT_DIR, "2. BCKQGD.docx")
SRC_XLSX = os.path.join(INPUT_DIR, "0. Q326D141825 - tinh toan.xlsx")
LAYOUT = os.path.join(INPUT_DIR, "0. MAT BANG.jpg")
OUT_TBKQ = os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - viet - luu luong gio - {CODE}.docx")
OUT_BCKQ = os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - 1 - luu luong gio - {CODE}.docx")
OUT_XLSX = os.path.join(INPUT_DIR, "ThucHien", f"{CODE} - TinhToanLuuLuong.xlsx")

REG_DATE = "06/11/2026"                 # BBLM / ghi chép mục 1
SAMPLE_DATE = "16/11/2026"
START, END = "14:00", "15:00"            # BBLM mục 6 (viết tay)
CALC_DATE = "22/11/2026"                 # ngày phiếu tính toán người dùng
TODAY = date.today().strftime("%d/%m/%Y")
CERT_DATE = TODAY                        # không KQTN -> ngày dựng (AGENTS mục 2)

CLIENT = "Công ty TNHH Procter & Gamble Đông Dương"
ADDRESS = "Khu công nghiệp Đồng An, phường Bình Hòa, Thành phố Hồ Chí Minh"
LOCATION = f"{CLIENT} - {ADDRESS}"
SCOPE = "Đo lưu lượng gió và tính toán số lần trao đổi gió trong phòng"
PROCEDURE = "QUATEST 3 3030:2025, N2.TC.PS.01"
EQUIP = eq("tsi_8380")["name_vn"] if isinstance(eq("tsi_8380"), dict) else eq("tsi_8380").name_vn
ROOM = "Phòng ID (ID room - BSL-2)"
HEPA = [("HEPA 1", [61, 60, 62]), ("HEPA 2", [325, 322, 328])]
VOLUME = 33.6
AVG = [round(sum(v) / len(v)) for _, v in HEPA]
TOTAL = sum(AVG)
ACH = int(TOTAL / VOLUME)                # phiếu người dùng in 11 (11,49)


def vn(x):
    return str(x).replace(".", ",")


def set_cell(cell, text):
    """Ghi chữ vào ô, giữ định dạng run đầu; nhiều dòng -> nhiều đoạn (chép đoạn đầu)."""
    lines = text.split("\n")
    ps = cell.paragraphs
    for p in ps[1:]:
        p._p.getparent().remove(p._p)
    p0 = ps[0]
    runs = p0._p.findall(qn("w:r"))
    proto = copy.deepcopy(runs[0]) if runs else None
    for r in runs:
        p0._p.remove(r)
    tmpl = copy.deepcopy(p0._p)
    for i, line in enumerate(lines):
        p = p0._p if i == 0 else copy.deepcopy(tmpl)
        if i:
            cell._tc.append(p)
        r = copy.deepcopy(proto) if proto is not None else p.makeelement(qn("w:r"), {})
        for ch in list(r):
            if ch.tag != qn("w:rPr"):
                r.remove(ch)
        t = r.makeelement(qn("w:t"), {})
        t.text = line
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r.append(t)
        p.append(r)


def unique_cells(row):
    seen, out = set(), []
    for c in row.cells:
        if id(c._tc) not in seen:
            seen.add(id(c._tc))
            out.append(c)
    return out


def table0_value(doc, label, text):
    for row in doc.tables[0].rows:
        cs = unique_cells(row)
        if cs and cs[0].text.strip().startswith(label):
            set_cell(cs[-1], text)
            return row
    raise SystemExit(f"[fill_141825] không thấy dòng {label!r}")


def replace_all(doc, old, new):
    from fill_141200 import replace_in
    roots = [doc.element.body]
    for s in doc.sections:
        roots += [s.header._element, s.first_page_header._element, s.footer._element, s.first_page_footer._element]
    return sum(replace_in(r, old, new) for r in roots)


def fill_location_table(t):
    rows = [(f"Miệng cấp gió qua lọc {h} - {ROOM}", h, "Lưu lượng gió") for h, _ in HEPA]
    rows.append((f"{ROOM}, thể tích {vn(VOLUME)} m³ (2,8 × 3 × 4 m)", "-", "Số lần trao đổi gió"))
    set_cell(unique_cells(t.rows[0])[0], "Vị trí")     # "Tên vị trí đo" bị QA coi là bảng kết quả
    from Core.Styling.tables import add_tbl_header
    add_tbl_header(t.rows[0])
    for i, vals in enumerate(rows, start=1):
        for c, v in zip(unique_cells(t.rows[i]), vals):
            set_cell(c, v)


def fill_result_table(t):
    head = ["Vị trí đo", "Lưu lượng gió cấp,\nm³/h", "Thể tích phòng,\nm³", "Số lần trao đổi gió,\nlần/h"]
    for c, v in zip(unique_cells(t.rows[0]), head):
        set_cell(c, v)
    data = [(h, str(a)) for (h, _), a in zip(HEPA, AVG)] + [("Tổng lưu lượng", str(TOTAL))]
    for i, (a, b) in enumerate(data, start=1):
        cs = unique_cells(t.rows[i])
        set_cell(cs[0], a)
        set_cell(cs[1], b)
        set_cell(cs[2], vn(VOLUME) if i == 1 else "")
        set_cell(cs[3], str(ACH) if i == 1 else "")
    for row in t.rows[1:]:                           # số liệu đạt / không mức -> không in đậm (AGENTS mục 3)
        for b in list(row._tr.iter(qn("w:b"), qn("w:bCs"))):
            b.getparent().remove(b)
    for col in (2, 3):
        t.cell(1, col).merge(t.cell(3, col))
        cell = t.cell(1, col)
        for p in cell.paragraphs[1:]:
            if not p.text.strip():
                p._p.getparent().remove(p._p)
        cell.vertical_alignment = 1


def layout_table(doc, t, intro_text_old, intro_text_new):
    """Bảng 4 ảnh quá trình của form -> 1 ô sơ đồ mặt bằng người dùng vẽ (không chú thích, mục 8C)."""
    from Core.Styling.tables import add_cant_split, set_table_autofit_window
    replace_all(doc, intro_text_old, intro_text_new)
    for tr in t._tbl.findall(qn("w:tr"))[1:]:
        t._tbl.remove(tr)
    tcs = t.rows[0]._tr.findall(qn("w:tc"))
    for tc in tcs[1:]:
        t.rows[0]._tr.remove(tc)
    tc = tcs[0]
    tcpr = tc.get_or_add_tcPr()
    span = tcpr.find(qn("w:gridSpan"))
    if span is None:
        span = tcpr.makeelement(qn("w:gridSpan"), {})
        tcpr.append(span)
    span.set(qn("w:val"), "2")
    cell = t.rows[0].cells[0]
    for p in cell.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    p = cell.paragraphs[0]
    for r in p._p.findall(qn("w:r")):
        p._p.remove(r)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(LAYOUT, width=Cm(8.0))
    for sr in p._p.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect"):
        sr.attrib.clear()
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_autofit_window(t)
    add_cant_split(t.rows[0])


def fill_tbkq():
    os.makedirs(os.path.dirname(OUT_TBKQ), exist_ok=True)
    shutil.copy2(SRC_TBKQ, OUT_TBKQ)
    doc = Document(OUT_TBKQ)
    replace_all(doc, "Q326D110180 - Ngày 21/09/2026", f"{CODE} - Ngày {CERT_DATE}")
    table0_value(doc, "Đơn vị yêu cầu", CLIENT)
    table0_value(doc, "Địa chỉ", ADDRESS)
    row = next(r for r in doc.tables[0].rows if "Giấy yêu cầu" in r.cells[0].text)
    cs = unique_cells(row)
    set_cell(cs[1], f"{CODE} ngày {REG_DATE}")
    for c in cs[2:]:
        set_cell(c, "")
    if len(cs) > 2:                                   # mã + ngày liền 1 ô (AGENTS mục 2)
        first = cs[1]._tc
        for c in cs[2:]:
            first.getparent().remove(c._tc)
        tcpr = first.get_or_add_tcPr()
        sp = tcpr.find(qn("w:gridSpan"))
        total = sum(int((c._tc.tcPr.find(qn("w:gridSpan")).get(qn("w:val")) if c._tc.tcPr is not None and
                         c._tc.tcPr.find(qn("w:gridSpan")) is not None else 1)) for c in cs[1:])
        if sp is None:
            sp = tcpr.makeelement(qn("w:gridSpan"), {})
            tcpr.insert(0, sp)
        sp.set(qn("w:val"), str(total))
    table0_value(doc, "Nội dung yêu cầu", SCOPE)
    table0_value(doc, "Thời gian giám định", f"Từ ngày {SAMPLE_DATE}")
    table0_value(doc, "Địa điểm giám định", LOCATION)
    table0_value(doc, "Quy trình thực hiện", PROCEDURE)
    eqrow = next(r for r in doc.tables[0].rows if "TSI 8375" in r.cells[-1].text)
    cell = unique_cells(eqrow)[-1]
    set_cell(cell, f"- {EQUIP}.")
    replace_all(doc, "Vị trí đo theo sự chỉ định của đại diện Công ty TNHH Kolowa",
                f"Vị trí đo theo sự chỉ định của đại diện {CLIENT}")
    fill_location_table(doc.tables[1])
    layout_table(doc, doc.tables[2], "Hình ảnh quá trình thực hiện:", "Sơ đồ các vị trí đo:")
    fill_result_table(doc.tables[3])
    replace_all(doc, "ISO 17020 – VIAS 004", "ISO 17020 - VIAS 004")
    _fix_format(doc)
    doc.save(OUT_TBKQ)
    print(f"[fill_141825] TBKQ -> {OUT_TBKQ}")
    return OUT_TBKQ


def _fix_dashes(doc):
    """Dòng '-\\t…' của Table 0 (form gõ tay gạch + tab, thụt treo) -> '- …', thụt lề 0 (AGENTS mục 14)."""
    for p in doc.tables[0]._tbl.iter(qn("w:p")):
        ts = list(p.iter(qn("w:t")))
        full = "".join(t.text or "" for t in p.iter(qn("w:t")))
        tabs = p.findall(".//" + qn("w:tab"))
        if not full.startswith("-"):
            continue
        for tab in tabs:
            r = tab.getparent()
            if r.tag == qn("w:r"):
                t = r.makeelement(qn("w:t"), {})
                t.text = " "
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                r.replace(tab, t)
        if ts and ts[0].text.startswith("-") and not ts[0].text.startswith("- ") and not tabs:
            ts[0].text = "- " + ts[0].text[1:]
        ppr = p.find(qn("w:pPr"))
        if ppr is not None:
            for tag in ("w:ind", "w:numPr"):
                for el in ppr.findall(qn(tag)):
                    ppr.remove(el)
            for el in ppr.findall(qn("w:tabs")):
                ppr.remove(el)
            ind = ppr.makeelement(qn("w:ind"), {qn("w:left"): "0", qn("w:right"): "0", qn("w:firstLine"): "0"})
            jc = ppr.find(qn("w:jc"))
            (jc.addprevious(ind) if jc is not None else ppr.append(ind))


def _fix_format(doc):
    from Core.Builders.tag_context import style_note_tables
    from Core.Styling.elements import add_document_ending_line
    from Core.Tools.build_tag_templates import tighten_note_gaps, normalize_table_font_sizes
    normalize_table_font_sizes(doc)
    _fix_dashes(doc)
    from Core.Builders.tag_context import align_table0_values
    align_table0_values(doc.tables[0])
    tighten_note_gaps(doc)
    style_note_tables(doc)
    body = doc.element.body
    for p in list(body.iterchildren(qn("w:p")))[-3:]:
        if not "".join(t.text or "" for t in p.iter(qn("w:t"))).strip() and p.find(".//" + qn("w:drawing")) is not None:
            body.remove(p)
    add_document_ending_line(doc)


def _header_page_fields(doc):
    """Form BCKQ ghi cứng 'Trang 1/3' -> 'Trang {PAGE}/{NUMPAGES}' (một trường NUMPAGES, AGENTS mục 4)."""
    for s in doc.sections:
        for p in s.header._element.iter(qn("w:p")):
            runs = p.findall(qn("w:r"))
            txt = "".join(t.text or "" for t in p.iter(qn("w:t")))
            if not txt.startswith("Trang ") or "PAGE" in "".join(p.itertext()):
                continue
            proto = runs[0].find(qn("w:rPr"))
            for r in runs:
                p.remove(r)

            def run(text=None, fld=None, instr=None):
                r = p.makeelement(qn("w:r"), {})
                if proto is not None:
                    r.append(copy.deepcopy(proto))
                if text is not None:
                    t = r.makeelement(qn("w:t"), {})
                    t.text = text
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    r.append(t)
                if fld:
                    r.append(r.makeelement(qn("w:fldChar"), {qn("w:fldCharType"): fld}))
                if instr:
                    it = r.makeelement(qn("w:instrText"), {})
                    it.text = instr
                    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    r.append(it)
                p.append(r)

            run("Trang ")
            for name, val in (("PAGE", "1"), ("NUMPAGES", "2")):
                run(fld="begin"); run(instr=f" {name} "); run(fld="separate"); run(val); run(fld="end")
                if name == "PAGE":
                    run("/")


def fill_bckq():
    os.makedirs(os.path.dirname(OUT_BCKQ), exist_ok=True)
    shutil.copy2(SRC_BCKQ, OUT_BCKQ)
    doc = Document(OUT_BCKQ)
    replace_all(doc, "Q326D110180", CODE)
    table0_value(doc, "Đơn vị yêu cầu", CLIENT)
    table0_value(doc, "Địa chỉ", ADDRESS)
    table0_value(doc, "Nội dung yêu cầu", SCOPE)
    table0_value(doc, "Địa điểm thực hiện", LOCATION)
    table0_value(doc, "Thời gian thực hiện", f"Ngày {SAMPLE_DATE} từ {START} đến {END}")
    eqrow = next(r for r in doc.tables[0].rows if "TSI 8375" in r.cells[-1].text)
    set_cell(unique_cells(eqrow)[-1], f"{EQUIP}.")
    replace_all(doc, "Vị trí đo theo sự chỉ định của đại diện Công ty TNHH Kolowa",
                f"Vị trí đo theo sự chỉ định của đại diện {CLIENT}")
    fill_location_table(doc.tables[1])
    layout_table(doc, doc.tables[2], "Hình ảnh quá trình đo:", "Sơ đồ các vị trí đo:")
    for p in doc.paragraphs:
        if p.text.startswith("Kết quả lưu lượng gió:"):
            from fill_141200 import replace_in
            full = p.text
            replace_in(p._p, full, "Kết quả lưu lượng gió và số lần trao đổi gió: Xem tại phiếu Tính toán lưu lượng "
                                   f"gió số {CODE} ngày {CALC_DATE}.")
        elif p.text.startswith("Kết quả đo ồn"):
            p._p.getparent().remove(p._p)
    replace_all(doc, "thực tế: 18/09/2026", f"thực tế: {TODAY}")
    if not replace_all(doc, "18/09/2026", TODAY):         # ngày báo cáo = ngày dựng (AGENTS mục 7)
        raise SystemExit("[fill_141825] không thấy ngày báo cáo")
    _header_page_fields(doc)
    from Core.Tools.build_tag_templates import normalize_table_font_sizes
    normalize_table_font_sizes(doc)
    doc.save(OUT_BCKQ)
    print(f"[fill_141825] BCKQ -> {OUT_BCKQ}")
    return OUT_BCKQ


def build_excel():
    """Phiếu người dùng -> ThucHien (giữ công thức, viền mảnh, header số phiếu)."""
    import openpyxl
    from Core.Tools.excel_borders import thin_outside_borders
    os.makedirs(os.path.dirname(OUT_XLSX), exist_ok=True)
    wb = openpyxl.load_workbook(SRC_XLSX)
    ws = wb.worksheets[0]
    ws.title = "Lưu lượng"
    ws["A1"] = f"Số: {CODE}"
    thin_outside_borders(wb)
    wb.save(OUT_XLSX)
    print(f"[fill_141825] Excel -> {OUT_XLSX}")
    return OUT_XLSX


def split_edoc():
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edoc = os.path.join(INPUT_DIR, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    for src, name in ((f"0. {CODE} - BBLM.pdf", "BBLM"), (f"0. {CODE} - ghi chep.pdf", "Ghi Chep")):
        pdf = fitz.open()
        pdf.insert_pdf(fitz.open(os.path.join(INPUT_DIR, src)))
        fn = f"{CODE6} - {name}.pdf"
        finish_edoc(pdf, INPUT_DIR, fn)
        pdf.save(os.path.join(edoc, fn))


def export_pdf(docs, xlsx):
    from Core.Exporters.pdf_exporter import avoid_label_printer
    import win32com.client as w
    avoid_label_printer()
    pdf_dir = os.path.join(INPUT_DIR, "pdf")
    os.makedirs(pdf_dir, exist_ok=True)
    wd = w.DispatchEx("Word.Application")
    wd.Visible = False
    try:
        for p in docs:
            d = wd.Documents.Open(p, ReadOnly=False)
            d.Fields.Update()
            d.Save()
            d.ExportAsFixedFormat(os.path.join(pdf_dir, os.path.splitext(os.path.basename(p))[0] + ".pdf"), 17)
            d.Close(False)
    finally:
        wd.Quit()
    xl = w.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(xlsx)
        xl.CalculateFull()
        wb.Save()
        wb.ExportAsFixedFormat(0, os.path.join(pdf_dir, os.path.splitext(os.path.basename(xlsx))[0] + ".pdf"))
        wb.Close(False)
    finally:
        xl.Quit()
    print("[fill_141825] PDF xong")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    split_edoc()
    xlsx = build_excel()
    docs = [fill_bckq(), fill_tbkq()]
    if args.pdf:
        export_pdf(docs, xlsx)


if __name__ == "__main__":
    main()
