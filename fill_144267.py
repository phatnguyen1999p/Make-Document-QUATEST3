# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D144267 - Công ty TNHH Kinh doanh Nông sản Việt Nam — vi sinh bề mặt (swab), 1 chứng thư (mã trần), VN.
Điền vào form người dùng (chứng thư Q326D115104 cùng khách, 15/10/2026): "3. TBKQ -   .docx", "2. BCKQTĐ -  .docx".

Nguồn (chỉ đọc):
  - "0.  BBLM + GHI CHEP  .pdf" (2 trang, Z 30/11/2026):
    tr. 1 BBLM ngày 27/11/2026 08h45 - 10h00, PYC Q326D144267 ngày 11/11/2026; "CÔNG TY TNHH KINH DOANH NÔNG SẢN VIỆT
    NAM", "Khu công nghiệp Phú Mỹ I, Phường Phú Mỹ, Thành phố Hồ Chí Minh"; nội dung "Lấy mẫu và thử nghiệm chỉ tiêu vi sinh
    trong mẫu bề mặt"; thiết bị "Tăm bông tiệt trùng, dung dịch đệm pepton (BPW)"; "QUATEST 3 3030:2025, N2.TC.09";
    chỉ tiêu theo báo giá QONV26017515; bảng: "Mẫu bề mặt máy móc, thiết bị sản xuất", vi sinh bề mặt, 03 mẫu, ký hiệu
    1 đến 3; ghi tay "Theo quy định Công ty, không được phép dùng điện thoại chụp ảnh trong nhà máy"; Phạm Quốc Nghĩa.
    tr. 2 Ghi chép: diện tích quét 100 cm², 10 mL BPW; 1. "(Mặt trong) Gầu xúc xe 72LA.1410 xúc lật";
    2. "(Mặt trong) Gầu xúc xe cuốc 72XA.0648"; 3. "Khu vực Quạt DC Line II"; 4. blank.
  - "D144267 -  THUC HIEN\\144267 - BM.VS.CL.0007.03.pdf": biên bản giao nhận dụng cụ 26/11/2026, 30 ống BPW 10 mL.
  - Chưa có KQTN, chưa có báo giá QONV26017515 (bộ chỉ tiêu tạm theo form 115104).

Quyết định của người dùng (30/11/2026): "1. Gầu xe xúc / Gầu xe cuốc 2. Coliform, Escheriachia Coli, Samonella spp,
  Vibrio cholerae, Tổng nấm men, nấm mốc, tổng số vi sinh vật hiếu khí (TPC), Listeria spp, Enterobacteriaceae
  3. 3500889304 4. cập nhật xong rồi thì chép cho tôi"
  - Vị trí BM1 "Gầu xe xúc 72LA-1410", BM2 "Gầu xe cuốc 72XA-0648" (biển số theo phiếu ghi chép), BM3 "Khu vực quạt DC Line II".
  - Chỉ tiêu: 8 chỉ tiêu như form (nấm men, nấm mốc tách cột — AGENTS 8C), "Salmonella spp.".
  - MST 3500889304: "CÔNG TY TNHH KINH DOANH NÔNG SẢN VIỆT NAM", tên quốc tế "VIETNAM AGRIBUSINESS LIMITED", địa chỉ
    trùng BBLM, đang hoạt động -> EXACT_MATCH. Chép bản khung lên Z.
Suy luận của AI (cần người dùng xác nhận):
  - Chỉ mẫu bề mặt (không lấy mẫu không khí đợt này) -> bỏ mục 9.2.1 không khí, mục bề mặt ghi tên in đậm không đánh số.
  - Ký hiệu TBKQ BM1 - BM3 (BBLM 1 - 3), blank 4.
  - Không có ảnh (khách không cho chụp) -> TBKQ không có mục ảnh; BCKQ giữ dòng "theo quy định của công ty …".

Quyết định / việc 07/12/2026: KQTN VSTN26030984.01 ~ .04 ngày 04/12/2026 (blank .04 đều < 10 / KPH). Người dùng đã tự điền
  KQTN trên Z 05/12/2026 ("3.  TBKQ - viet - vsbm", "2.  BCKQ - vsbm" = "D144267 -  THUC HIEN\BCKQ - 1 - vsbm"): nấm men,
  nấm mốc tách cột đều "< 10" (phiếu gộp "Tổng số nấm men, nấm mốc < 10"), KPH ghi "Không phát hiện", vị trí "Mặt trong
  gầu …", thêm cột Enterobacteriaceae, Listeria spp., Vibrio cholerae; ngày gửi mẫu 27/11, ngày báo cáo 05/12/2026.
  -> `--tu-ban-z`: lấy nguyên bản người dùng, chỉ đổi header TBKQ sang form BM201.06 (bỏ ngày — AGENTS mục 2), xuất PDF.
  Dò KQTN (doi_chieu_kqtn.py): 27 ô khớp.

Chạy:  python fill_144267.py [--pdf]          (dựng khung từ form 115104)
       python fill_144267.py --tu-ban-z --pdf (bản cuối = bản người dùng sửa trên Z, chép về Inputd267\_Z_07-12)
KQTN về: điền KQTN_SO, KQTN_NGAY, NGAY_GUI_MAU, NGAY_NHAN_KQTN, BLANK, RESULTS rồi chạy lại.
"""
import argparse
import copy
import os
import sys
import unicodedata
from datetime import date

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_dong_bo_Z"))

import docx
from docx.oxml.ns import qn

from fill_138845 import txt, replace_in_paragraph, replace_all, set_cell, highlight_ph, keep_next, tr_prop, page_fields, PH
from fill_142880 import set_vmerge

CODE, CODE6 = "Q326D144267", "144267"
REG_DATE = "11/11/2026"
SAMPLE_DATE = "27/11/2026"
START, END = "08:45", "10:00"
TODAY = date.today().strftime("%d/%m/%Y")

# --- KQTN: điền khi có rồi chạy lại ---
KQTN_SO = ""
KQTN_NGAY = ""
NGAY_GUI_MAU = ""
NGAY_NHAN_KQTN = ""
BLANK = ""              # vd "< 10 CFU/ que và KPH"
RESULTS = {}            # {"BM1": (9 giá trị theo cột bảng), …}
NGAY_YC_KQTN = KQTN_NGAY  # ngày yêu cầu cấp = ngày KQTN (người dùng 26/11/2026)
CERT_DATE = KQTN_NGAY or TODAY

NAME_VN = "Công ty TNHH Kinh doanh Nông sản Việt Nam"
SITE_VN = f"Nhà máy của {NAME_VN}, khu công nghiệp Phú Mỹ I, phường Phú Mỹ, Thành phố Hồ Chí Minh"   # như TBKQ form
CONTENT = ("Lấy mẫu và xác định tổng số vi sinh vật hiếu khí, tổng số nấm men - nấm mốc, Escherichia coli, Coliforms, "
           "Salmonella spp., Vibrio cholerae, Listeria spp., Enterobacteriaceae trên bề mặt thiết bị")
LOCS = [("BM1", "Gầu xe xúc 72LA-1410"),             # người dùng 30/11/2026: "Gầu xe xúc", "Gầu xe cuốc"
        ("BM2", "Gầu xe cuốc 72XA-0648"),
        ("BM3", "Khu vực quạt DC Line II")]

INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
FORM_TBKQ = os.path.join(INPUT_DIR, "3. TBKQ -   .docx")
FORM_BCKQ = os.path.join(INPUT_DIR, "2. BCKQTĐ -  .docx")
SCAN = os.path.join(INPUT_DIR, "0.  BBLM + GHI CHEP  .pdf")


def nfc(s):
    return unicodedata.normalize("NFC", s)


def fill_location_table(tbl):
    trs = tbl.findall(qn("w:tr"))
    tmpl = next(tr for tr in trs[1:] if "BM1" in txt(tr))
    for tr in trs[1:]:
        tbl.remove(tr)
    for k, (code, name) in enumerate(LOCS):
        tr = copy.deepcopy(tmpl)
        tcs = tr.findall(qn("w:tc"))
        set_cell(tcs[0], name, False)
        set_cell(tcs[1], code, False)
        if k == 0:
            set_cell(tcs[2], CONTENT, False)
            set_vmerge(tcs[2], "restart")
        else:
            set_cell(tcs[2], "", False)
            set_vmerge(tcs[2], "continue")
        tbl.append(tr)


def remove_between(start_p, stop_text):
    """Xóa từ đoạn start_p tới trước đoạn có chữ bắt đầu bằng stop_text (gồm bảng, đoạn trống)."""
    el = start_p
    while el is not None and not (el.tag == qn("w:p") and nfc(txt(el)).strip().startswith(stop_text)):
        nxt = el.getnext()
        if el.find(".//" + qn("w:sectPr")) is not None:     # giữ ngắt section (phụ lục dọc -> trang ngang bảng bề mặt)
            for ch in list(el):
                if ch.tag != qn("w:pPr"):
                    el.remove(ch)
        else:
            el.getparent().remove(el)
        el = nxt
    return el


def tidy_result(doc, tbl):
    """Bảng kết quả form 12,5pt -> 13pt (AGENTS mục 3); đoạn ngăn bảng kết quả / Ghi chú thu 1pt exact (mục 15)."""
    for sz in list(tbl.iter(qn("w:sz"))) + list(tbl.iter(qn("w:szCs"))):
        if sz.get(qn("w:val")) == "25":
            sz.set(qn("w:val"), "26")
    gap = tbl.getnext()
    if gap is not None and gap.tag == qn("w:p") and not txt(gap).strip():
        from docx.oxml import OxmlElement
        ppr = gap.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr"); gap.insert(0, ppr)
        for s in ppr.findall(qn("w:spacing")):
            ppr.remove(s)
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:before"), "0"); sp.set(qn("w:after"), "0"); sp.set(qn("w:line"), "20"); sp.set(qn("w:lineRule"), "exact")
        ppr.append(sp)


def t0_rows(doc):
    for row in doc.tables[0].rows:
        yield list(dict.fromkeys(c._tc for c in row.cells))


def fill_tbkq(dst):
    doc = docx.Document(FORM_TBKQ)
    log = []
    replace_all(doc, {
        "Q326D115104": CODE,
        "15/10/2026": CERT_DATE,
        "16/09/2026": REG_DATE,
        "Từ 28/09/2026": f"Từ ngày {SAMPLE_DATE}",
        "QUATEST3 3030:2025; N2.TC.09": "QUATEST 3 3030:2025, N2.TC.09",
    }, log)
    for cells in t0_rows(doc):
        s = nfc(txt(cells[-1]))
        if "trong không khí;" in s:
            set_cell(cells[-1], "Lấy mẫu và xác định mức nhiễm bẩn vi sinh vật trên bề mặt.", False)
            for p in cells[-1].iter(qn("w:pPr")):           # 1 nội dung -> không gạch đầu dòng (AGENTS mục 8C)
                for n in p.findall(qn("w:numPr")):
                    p.remove(n)
        elif "Buck" in s:
            set_cell(cells[-1], "Tăm bông tiệt trùng và dung dịch đệm pepton (BPW).", False)
    for sec in doc.sections[1:]:
        log.append(f"footer phụ lục: {page_fields(sec.footer._element, True)} trường số trang")
    fill_location_table(doc.tables[1]._tbl)
    # bỏ mục không khí 9.2.1 (đến trước 9.2.2)
    p_air = next(p for p in doc.paragraphs if nfc(p.text).strip().startswith("9.2.1"))
    p_srf = remove_between(p_air._p, "9.2.2")
    replace_in_paragraph(p_srf, nfc(txt(p_srf)), "Độ nhiễm bẩn vi sinh trên bề mặt")
    keep_next(p_srf)
    # bảng kết quả bề mặt
    tbl = doc.tables[2]._tbl
    trs = tbl.findall(qn("w:tr"))
    for tr in trs[:2]:
        tr_prop(tr, "w:tblHeader")
        keep_next(tr)
    tmpl = trs[2]
    for tr in trs[2:]:
        tbl.remove(tr)
    for code, _ in LOCS:
        tr = copy.deepcopy(tmpl)
        tcs = tr.findall(qn("w:tc"))
        set_cell(tcs[0], code, False)
        vals = RESULTS.get(code)
        for k, tc in enumerate(tcs[1:]):
            set_cell(tc, vals[k] if vals else PH, False)
        tr_prop(tr, "w:cantSplit")
        keep_next(tr)
        tbl.append(tr)
    for p in trs[1].iter(qn("w:p")):                     # tiêu đề cột theo người dùng: "Salmonella spp."
        if nfc(txt(p)).strip() == "Salmonella":
            replace_in_paragraph(p, "Salmonella", "Salmonella spp.")
    tidy_result(doc, tbl)
    # "9.2. Kết quả giám định" sang trang ngang cùng bảng (không đứng một mình cuối trang dọc)
    p92 = next(p for p in doc.paragraphs if nfc(p.text).strip() == "Kết quả giám định")
    p_srf.addprevious(p92._p)
    keep_next(p92._p)
    # trang ngang đánh số tiếp phụ lục: trang 2/2 (form để PAGE chạy theo cả văn bản -> "3/2")
    from docx.oxml import OxmlElement
    sp2 = doc.sections[2]._sectPr
    for pg in sp2.findall(qn("w:pgNumType")):
        sp2.remove(pg)
    pg = OxmlElement("w:pgNumType"); pg.set(qn("w:start"), "2")
    sp2.append(pg)
    # đường kết thúc: bỏ đường neo sẵn của form, dựng lại bằng Core (AGENTS mục 5)
    from docx.text.paragraph import Paragraph
    for el in list(doc.element.body.iter(qn("w:r"))):
        x = el.xml if hasattr(el, "xml") else ""
        if "thinThick" in x or ("<w:pict" in x and "line" in x):
            el.getparent().remove(el)
    from Core.Styling.elements import add_document_ending_line
    add_document_ending_line(doc)
    highlight_ph(doc)
    doc.save(dst)
    print(f"[fill_144267] {os.path.basename(dst)}\n  " + "\n  ".join(log))
    return dst


def fill_bckq(dst):
    doc = docx.Document(FORM_BCKQ)
    log = []
    replace_all(doc, {"Q326D115104": CODE,
                      "Bắt đầu từ 09:00 đến 13:30 ngày 28/09/2026": f"Ngày {SAMPLE_DATE} từ {START} đến {END}"}, log)
    for cells in t0_rows(doc):
        s = nfc(txt(cells[-1]))
        if "trong không khí;" in s:
            set_cell(cells[-1], "Lấy mẫu/ xác định độ nhiễm bẩn vi sinh vật trên bề mặt.", False)
        elif "Buck" in s:
            set_cell(cells[-1], "Tăm bông tiệt trùng và dung dịch đệm pepton (BPW).", False)
        elif nfc(txt(cells[0])).strip().startswith("Địa điểm thực hiện"):
            set_cell(cells[-1], SITE_VN, False)
    for va in doc.tables[0]._tbl.iter(qn("w:vAlign")):      # Table 0 BCKQ: Align Top (AGENTS mục 7)
        va.set(qn("w:val"), "top")
    fill_location_table(doc.tables[1]._tbl)
    # bỏ 4.6.1 không khí, đánh lại số mục bề mặt
    p_air = next(p for p in doc.paragraphs if nfc(p.text).strip().startswith("4.6.1"))
    p_srf = remove_between(p_air._p, "4.6.2")
    replace_in_paragraph(p_srf, "4.6.2", "4.6.1")
    t = doc.tables[1 + 1]._tbl         # bảng KQTN bề mặt (sau khi xóa bảng không khí)
    trs = t.findall(qn("w:tr"))
    r1, rb = trs[1].findall(qn("w:tc")), trs[-1].findall(qn("w:tc"))
    set_cell(r1[0], "BM1 → BM3", False)
    set_cell(r1[1], "1 → 3", False)
    set_cell(rb[1], "4", False)
    kq = f"Xem tại phiếu KQTN số {KQTN_SO or PH} ngày {KQTN_NGAY or PH}"
    set_cell(r1[2], kq, False)
    set_cell(rb[2], kq, False)
    paras = list(doc.paragraphs)
    for i, p in enumerate(paras):
        s = nfc(p.text).strip()
        if s.startswith("a. Phiếu KQTN số"):
            el = p._p                    # bỏ khối a. (phiếu không khí) tới trước "b."
            while el is not None and not nfc(txt(el)).strip().startswith("b. Phiếu"):
                nxt = el.getnext(); el.getparent().remove(el); el = nxt
    for p in list(doc.element.body.iter(qn("w:p"))):
        s = nfc(txt(p)).strip()
        if s.startswith("b. Phiếu KQTN số"):
            replace_in_paragraph(p, s, f"Phiếu KQTN số {KQTN_SO or PH} ngày {KQTN_NGAY or PH}")
        elif s.startswith("- KQTN của mẫu Blank"):
            replace_in_paragraph(p, "< 10 CFU/ que và KPH", BLANK or PH)
        elif s.startswith("Ngày gửi mẫu"):
            replace_in_paragraph(p, "28/09/2026", NGAY_GUI_MAU or PH)
        elif s.startswith("Ngày yêu cầu cấp KQTN"):
            replace_in_paragraph(p, "17/10/2026", NGAY_YC_KQTN or PH)
        elif s.startswith("Ngày nhận KQTN"):
            replace_in_paragraph(p, "15/10/2026", NGAY_NHAN_KQTN or PH)
        elif s.startswith("Ngày kết thúc hồ sơ thực tế"):
            replace_in_paragraph(p, "15/10/2026", TODAY)
        elif "Ngày báo cáo" in s:
            replace_in_paragraph(p, "15/10/2026", TODAY)
        if "Người báo cáo" in s:
            for r in p.iter(qn("w:r")):
                rpr = r.find(qn("w:rPr"))
                if rpr is not None:
                    for b in rpr.findall(qn("w:b")) + rpr.findall(qn("w:bCs")):
                        rpr.remove(b)
    highlight_ph(doc)
    doc.save(dst)
    print(f"[fill_144267] {os.path.basename(dst)}\n  " + "\n  ".join(log))
    return dst


def split_edoc():
    from Core.Tools.scan_splitter import write_edoc
    write_edoc(INPUT_DIR, CODE6, {"BBLM": [(os.path.basename(SCAN), [1])],
                                  "Ghi Chep": [(os.path.basename(SCAN), [2])]})


def make_dossier():
    from Core.Models import Dossier, ClientInfo, PersonnelInfo
    return Dossier(code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE, reg_date=REG_DATE, dossier_type="cleanroom",
                   client=ClientInfo(name_vn=NAME_VN, name_en="Vietnam Agribusiness Limited",
                                     address_vn="Khu công nghiệp Phú Mỹ I, phường Phú Mỹ, Thành phố Hồ Chí Minh"),
                   personnel=PersonnelInfo(executor="Nghĩa"), input_dir=INPUT_DIR, output_dir="", network_dir="")


def from_user(z_dir):
    """Bản người dùng sửa trên Z -> tên file AI; TBKQ chỉ đổi header sang form mới."""
    import shutil
    from Core.Styling.elements import new_form_headers
    tbkq = os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - viet - vsbm - {CODE}.docx")
    bckq = os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - 1 - vsbm - {CODE}.docx")
    doc = docx.Document(os.path.join(z_dir, f"3.  TBKQ - viet - vsbm - {CODE}.docx"))
    print("  header bỏ ngày:", new_form_headers(doc))
    for sz in doc.tables[2]._tbl.iter(qn("w:sz")):          # ô người dùng gõ 12.5pt -> 13pt (AGENTS mục 3)
        if sz.getparent().tag == qn("w:rPr") and sz.get(qn("w:val")) == "25":
            sz.set(qn("w:val"), "26")
    for sz in doc.tables[2]._tbl.iter(qn("w:szCs")):
        if sz.get(qn("w:val")) == "25":
            sz.set(qn("w:val"), "26")
    from Core.Styling.elements import add_document_ending_line
    add_document_ending_line(doc)                           # đường kết thúc của bản sửa tay không còn thinThick
    doc.save(tbkq)
    doc = docx.Document(os.path.join(z_dir, f"2.  BCKQ - vsbm - {CODE}.docx"))
    for p in doc.paragraphs:                                # "Người báo cáo" 8 tab -> 7 (AGENTS mục 7, một dòng)
        if "Người báo cáo" in p.text:
            tabs = [t for t in p._p.iter(qn("w:tab")) if t.getparent().tag == qn("w:r")]
            for t in tabs[7:]:
                t.getparent().remove(t)
    doc.save(bckq)
    return bckq, tbkq


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--tu-ban-z", action="store_true")
    args = ap.parse_args()
    if args.tu_ban_z:
        docs = list(from_user(os.path.join(INPUT_DIR, "_Z_07-12")))
        if args.pdf:
            from Core.Exporters.pdf_exporter import PDFExporter
            PDFExporter(make_dossier()).export_files(docs)
        from Core.Tools.qa_check import check_single_docx
        for p in docs:
            print(f"  {check_single_docx(p, code=CODE).get('status')}	{os.path.basename(p)}")
        return
    for sub in ("ThucHien", "TBKQ", "pdf"):
        os.makedirs(os.path.join(INPUT_DIR, sub), exist_ok=True)
    split_edoc()
    vn = fill_tbkq(os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - viet - vsbm - {CODE}.docx"))
    bckq = fill_bckq(os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - 1 - vsbm - {CODE}.docx"))
    docs = [bckq, vn]
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier()).export_files(docs)
    from Core.Tools.qa_check import check_single_docx
    for p in docs:
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
