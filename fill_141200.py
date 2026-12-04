# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D141200 - Công ty Cổ phần Dược phẩm Imexpharm (10/11/2026) — lấy 5 mẫu khí nitơ (bình lấy mẫu khí) tại
Chi nhánh 4 Bình Dương, gửi PTN thử thành phần khí (ASTM D1946 - 24), 1 chứng thư, chỉ TBKQ tiếng Việt.

Nguồn (Input/141200 — chép từ thư mục hồ sơ trên Z 23/11/2026, chỉ đọc):
  0. Q326D141200 - BBLM.pdf — BM3030.02 1 trang: ngày 10/11/2026; PYC Q326D141200 ngày 05/11/2026; Công Ty Cổ Phần Dược
      Phẩm Imexpharm, Số 4, Đường 30/4, Phường Cao Lãnh, Tỉnh Đồng Tháp; "Lấy mẫu, phân tích chất lượng khí Nitơ"; địa
      điểm "Chi nhánh 4 – Công ty cổ phần dược phẩm Imexpharm tại Bình Dương. Số 21, đường số 4, KCN VSIP 2, Phường Bình
      Dương, Thành phố Hồ Chí Minh"; 13h30 – 15h30 (viết tay); thiết bị "Bình lấy mẫu khí."; quy trình N2.TC.KN.01;
      5 vị trí (Máy Đông khô 1 - NS1-6 (V29) … NS1-L1 (V34)), mẫu nitơ, lấy mẫu, ký hiệu viết tay 1 … 5; người thực hiện
      ký "Toàn".
  0. Q326D141200 - ghi chep.pdf — BM3030.01: ngày 10/11/2026, 13h30 – 15h30, ký hiệu DKTN26006460 – 1 … 5.
  Q326D141200 - TBKQ/Q326D141200 - edoc/KQ-Q326D141200-DKTN26006460.01 … .05.pdf — KQTN ngày 18/11/2026 (nhận mẫu
      09/11/2026), KHÍ NITƠ 1 … 5: N₂ 99,99 % (v/v); tạp chất khác KPH (giới hạn phát hiện 0,005 % (v/v)); ASTM D1946 - 24.
  Q326D141200 - Thu nghiem/PYC-Q326D141200.N2.1.pdf — PYC thử nghiệm N2NV26005602, ngày dự kiến trả kết quả 18/11/2026.
  2. 105115 - TBKQ.docx, 2. BCKQTĐ - Q326D105115.docx — chứng thư / BCKQ đợt trước cùng khách, cùng 5 vị trí (người dùng
      làm): dùng làm form, chỉ thay số liệu hồ sơ này.
  Q326D141200 - Thực hiện/KQTN/PKQ-KT3-02924ADK5-1090DG-*.pdf (08/12/2025) — của hồ sơ khác, không dùng.
  MST 1400384433 (tax_helper 23/11/2026): CÔNG TY CỔ PHẦN DƯỢC PHẨM IMEXPHARM, Số 4, đường 30/4, Phường Cao Lãnh, Đồng
      Tháp, đang hoạt động — NORMALIZED_MATCH với BBLM.

Quyết định của người dùng (23/11/2026):
  - "Ký hiệu mẫu theo BBLM, ngay chỗ vị trí lấy mẫu (V29) (V30) (V27) (V22) (V34)" -> ký hiệu V29, V30, V27, V22, V34.
  - "ghi là đang hoạt động hết đi, nhớ tô vàng" -> hệ thống khí nitơ và nhà xưởng đều "Đang hoạt động" (tô vàng);
    câu BCKQ "các vị trí lấy mẫu đang hoạt động sản xuất…" (tô vàng).
  - Ngày gửi mẫu 10/11/2026, ngày nhận KQTN 19/11/2026, chỉ TBKQ tiếng Việt: "oke".
  - "chỗ ký hiệu mẫu đã có ký hiệu rồi nên bên vị trí lấy mẫu không cần để ký hiệu mẫu nữa" -> bỏ " (V29)" … khỏi tên
    vị trí (TBKQ + BCKQ).

Suy luận của AI: không còn (đã chốt ở trên).

Chạy:  python fill_141200.py [--pdf]
"""

import argparse
import os
import shutil
import sys
from datetime import date

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn

WORKSPACE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WORKSPACE)

CODE, CODE6 = "Q326D141200", "141200"
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
SRC_TBKQ = os.path.join(INPUT_DIR, "2. 105115 - TBKQ.docx")
SRC_BCKQ = os.path.join(INPUT_DIR, "2. BCKQTĐ - Q326D105115.docx")
EDOC_SRC = os.path.join(INPUT_DIR, "Q326D141200 - TBKQ", "Q326D141200 - edoc")
OUT_TBKQ = os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - viet - khi nito - {CODE}.docx")
OUT_BCKQ = os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - 1 - khi nito - {CODE}.docx")

REG_DATE = "05/11/2026"            # BBLM mục 1
SAMPLE_DATE = "10/11/2026"         # BBLM, ghi chép
START, END = "13:30", "15:30"      # BBLM mục 6 (viết tay)
KQTN_SO, KQTN_NGAY = "DKTN26006460", "18/11/2026"
CERT_DATE = KQTN_NGAY              # có KQTN -> ngày KQTN (AGENTS mục 2)
SEND_DATE = SAMPLE_DATE            # người dùng "oke" 23/11/2026
REQ_DATE = "18/11/2026"            # PYC thử nghiệm: ngày dự kiến trả kết quả
RECV_DATE = "19/11/2026"           # giờ file KQTN trên Z — người dùng "oke" 23/11/2026
SYMBOLS = {"N1": "V29", "N2": "V30", "N3": "V27", "N4": "V22", "N5": "V34"}   # người dùng 23/11/2026 (mã trong BBLM)
TODAY = date.today().strftime("%d/%m/%Y")
LOCATION = ("Chi nhánh 4 - Công ty Cổ phần Dược phẩm Imexpharm tại Bình Dương - Số 21, đường số 4, Khu công nghiệp "
            "Việt Nam - Singapore II, phường Bình Dương, Thành phố Hồ Chí Minh")   # BBLM mục 5, ghi đủ


def _ptexts(p):
    return [t for t in p.iter(qn("w:t"))]


def replace_in(root, old, new, highlight=False):
    """Thay chuỗi trong từng đoạn (kể cả khi chuỗi nằm qua nhiều run); trả số lần thay."""
    n = 0
    for p in root.iter(qn("w:p")):
        ts = _ptexts(p)
        full = "".join(t.text or "" for t in ts)
        start = full.find(old)
        while start >= 0:
            end, pos, first = start + len(old), 0, None
            for t in ts:
                s, e = pos, pos + len(t.text or "")
                pos = e
                if e <= start or s >= end:
                    continue
                txt = t.text or ""
                a, b = max(start, s) - s, min(end, e) - s
                if first is None:
                    t.text = txt[:a] + new + txt[b:]
                    first = t
                else:
                    t.text = txt[:a] + txt[b:]
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            if highlight and first is not None:
                rpr = first.getparent().find(qn("w:rPr"))
                if rpr is None:
                    rpr = first.getparent().makeelement(qn("w:rPr"), {})
                    first.getparent().insert(0, rpr)
                hl = rpr.makeelement(qn("w:highlight"), {qn("w:val"): "yellow"})
                rpr.append(hl)
            n += 1
            full = "".join(t.text or "" for t in ts)
            start = full.find(old, start + len(new))
    return n


def drop_symbols_in_names(doc):
    """Tên vị trí bỏ đuôi ' (V29)' … vì đã có cột ký hiệu (người dùng 23/11/2026)."""
    for v in SYMBOLS.values():
        if not replace_in(doc.element.body, f" ({v})", ""):
            raise SystemExit(f"[fill_141200] không thấy ' ({v})' trong tên vị trí")


def set_symbols(doc):
    """Ô ký hiệu N1…N5 của form 105115 -> V29…V34 (chỉ đoạn có đúng chữ 'Nk', không đụng N2.TC.KN.01)."""
    n = 0
    for p in doc.element.body.iter(qn("w:p")):
        ts = _ptexts(p)
        full = "".join(t.text or "" for t in ts).strip()
        if full in SYMBOLS:
            ts[0].text = SYMBOLS[full]
            for t in ts[1:]:
                t.text = ""
            n += 1
    if n != 10 and n != 5:
        raise SystemExit(f"[fill_141200] số ô ký hiệu bất thường: {n}")


def apply(doc, pairs):
    roots = [doc.element.body]
    for s in doc.sections:
        roots += [s.header._element, s.first_page_header._element, s.footer._element, s.first_page_footer._element]
    for item in pairs:
        old, new = item[0], item[1]
        hl = len(item) > 2 and item[2]
        n = sum(replace_in(r, old, new, hl) for r in roots)
        if n == 0:
            raise SystemExit(f"[fill_141200] không thấy chuỗi: {old!r}")


def _fix_format(doc):
    """Form 105115 còn lệch quy tắc định dạng (AGENTS mục 3, 15): chữ thân phụ lục 12,5pt -> 13pt, lặp tiêu đề bảng,
    bảng Ghi chú sát bảng kết quả. Không đổi chữ / bố cục."""
    from Core.Styling.tables import add_tbl_header
    from Core.Tools.build_tag_templates import tighten_note_gaps, normalize_table_font_sizes
    from Core.Builders.tag_context import style_note_tables
    body = doc.element.body
    for sz in body.iter(qn("w:sz")):
        if sz.get(qn("w:val")) == "25":
            sz.set(qn("w:val"), "26")
    for sz in body.iter(qn("w:szCs")):
        if sz.get(qn("w:val")) == "25":
            sz.set(qn("w:val"), "26")
    normalize_table_font_sizes(doc)
    for t in doc.tables[1:]:
        first = t.rows[0].cells[0].text.strip()
        if first.startswith("Tên gọi vị trí"):
            add_tbl_header(t.rows[0])
        elif first.startswith("Tên chỉ tiêu"):
            add_tbl_header(t.rows[0])
            add_tbl_header(t.rows[1])
    tighten_note_gaps(doc)
    style_note_tables(doc)
    # đường kết thúc của form là hình vẽ nổi neo trong đoạn trống cuối, không đúng chuẩn -> thay bằng đường chuẩn (mục 5)
    from Core.Styling.elements import add_document_ending_line
    for p in list(body.iterchildren(qn("w:p")))[-3:]:
        if not "".join(t.text or "" for t in p.iter(qn("w:t"))).strip() and p.find(".//" + qn("w:drawing")) is not None:
            body.remove(p)
    add_document_ending_line(doc)


def fill_tbkq():
    os.makedirs(os.path.dirname(OUT_TBKQ), exist_ok=True)
    shutil.copy2(SRC_TBKQ, OUT_TBKQ)
    doc = Document(OUT_TBKQ)
    apply(doc, [
        ("Q326D105115", CODE),
        ("14/09/2026", CERT_DATE),
        ("24/08/2026", REG_DATE),
        ("từ 03/09/2026", f"Từ ngày {SAMPLE_DATE}"),
        ("Nhà máy Công nghệ cao Bình Dương, số 21, đường số 4, khu công nghiệp Việt Nam - Singapore 2, phường Bình Dương, "
         "Thành phố Hồ Chí Minh", LOCATION),
        ("QUATEST3 3030:2025", "QUATEST 3 3030:2025"),
        ("Bình khí lấy mẫu", "Bình lấy mẫu khí"),
        ("Nguyễn Xuân Nam", "Nguyễn Khánh Toàn"),            # người thực hiện Toàn (AGENTS mục 13)
        ("Chi nhánh Công ty Cổ phần Dược phẩm Imexpharm – Nhà máy Công nghệ cao Bình Dương",
         "Chi nhánh 4 - Công ty Cổ phần Dược phẩm Imexpharm tại Bình Dương"),
        ("Đang hoạt động", "Đang hoạt động", True),
        ("Không hoạt động", "Đang hoạt động", True),        # người dùng 23/11/2026
    ])
    set_symbols(doc)
    drop_symbols_in_names(doc)
    _fix_format(doc)
    doc.save(OUT_TBKQ)
    print(f"[fill_141200] TBKQ -> {OUT_TBKQ}")
    return OUT_TBKQ


def _split_report_line(doc):
    """'Ngày báo cáo' và 'Người báo cáo' mỗi dòng 7 tab (AGENTS mục 7): form gốc để chung 1 đoạn, 10 tab ở giữa."""
    import unicodedata
    for p in doc.paragraphs:
        if "Người báo cáo" not in unicodedata.normalize("NFC", p.text):
            continue
        if not replace_in(p._p, "11/09/2026", TODAY):        # ngày báo cáo = ngày dựng (AGENTS mục 7)
            raise SystemExit("[fill_141200] không thấy ngày báo cáo")
        runs = list(p._p.iter(qn("w:r")))
        i_name = next(i for i, r in enumerate(runs)
                      if "Người báo cáo" in unicodedata.normalize("NFC", "".join(t.text or "" for t in r.iter(qn("w:t")))))
        tabs = []
        for r in reversed(runs[:i_name]):
            if r.find(qn("w:tab")) is None or r.find(qn("w:t")) is not None:
                break
            tabs.append(r)
        tabs.reverse()
        for r in tabs[:-7] if len(tabs) > 7 else []:
            r.getparent().remove(r)
        first = tabs[-7] if len(tabs) >= 7 else tabs[0]
        br = first.makeelement(qn("w:r"), {})
        if first.find(qn("w:rPr")) is not None:
            import copy
            br.append(copy.deepcopy(first.find(qn("w:rPr"))))
        br.append(br.makeelement(qn("w:br"), {}))
        first.addprevious(br)
        p.paragraph_format.right_indent = 0
        return


def fill_bckq():
    os.makedirs(os.path.dirname(OUT_BCKQ), exist_ok=True)
    shutil.copy2(SRC_BCKQ, OUT_BCKQ)
    doc = Document(OUT_BCKQ)
    _split_report_line(doc)
    apply(doc, [
        ("Q326D105115", CODE),
        ("Số 21, đường số 4, khu công nghiệp Việt Nam - Singapore 2, phường Bình Dương, Thành phố Hồ Chí Minh", LOCATION),
        ("Bắt đầu từ 09:00 đến 10:30 ngày 03/09/2026", f"Ngày {SAMPLE_DATE} từ {START} đến {END}"),
        ("các vị trí lấy mẫu không hoạt động sản xuất và đại diện công ty Imexpharm vận hành hệ thống tạo khí Nitơ",
         "các vị trí lấy mẫu đang hoạt động sản xuất và đại diện công ty Imexpharm vận hành hệ thống tạo khí Nitơ", True),
        ("DKTN26005007 ngày 10/09/2026", f"{KQTN_SO} ngày {KQTN_NGAY}"),
        ("DKTN26005007", KQTN_SO),
        ("thực tế: 11/09/2026", f"thực tế: {TODAY}"),
        (": 03/09/2026", f": {SEND_DATE}"),
        (": 08/09/2026", f": {REQ_DATE}"),
        (": 11/09/2026", f": {RECV_DATE}"),
        ("Tuấn + Minh + Nam", "Toàn + Minh"),               # AGENTS mục 7
    ])
    set_symbols(doc)
    drop_symbols_in_names(doc)
    doc.save(OUT_BCKQ)
    print(f"[fill_141200] BCKQ -> {OUT_BCKQ}")
    return OUT_BCKQ


def split_edoc():
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edoc = os.path.join(INPUT_DIR, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    out = []
    for src, name in (("0. Q326D141200 - BBLM.pdf", "BBLM"), ("0. Q326D141200 - ghi chep.pdf", "Ghi Chep")):
        pdf = fitz.open()
        pdf.insert_pdf(fitz.open(os.path.join(INPUT_DIR, src)))
        fn = f"{CODE6} - {name}.pdf"
        finish_edoc(pdf, INPUT_DIR, fn)
        pdf.save(os.path.join(edoc, fn))
        out.append(os.path.join(edoc, fn))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    split_edoc()
    docs = [fill_bckq(), fill_tbkq()]
    if args.pdf:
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
        print("[fill_141200] PDF xong")


if __name__ == "__main__":
    main()
