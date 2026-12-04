# -*- coding: utf-8 -*-
"""
Q326D142880 — Công ty TNHH Sản xuất Thương mại Dịch vụ Tân Tường Khang — vi sinh bề mặt (swab) 3 vị trí BM1 – BM3,
1 chứng thư (mã trần), tiếng Việt. Dựng trên form người dùng đặt trong thư mục hồ sơ:
  - `3. TBKQ -  .docx` = chứng thư Q326D127656/1 (LDC Logistics, 03/11/2026) — khung K Pack, bố cục giấy tiêu đề hiện tại;
  - `2.  BCKQ  - .docx` = BCKQ của chính khách này đợt 04/2026 (Q326D041657, 8 vị trí).

Nguồn (chép từ Z `2026\\Q326D142880 - TAN TUONG KHANG - swab` 23/11/2026 — chỉ đọc):
  - `0.  BBLM  .pdf` (1 trang) ngày 21/11/2026: PYC Q326D142880 ngày 09/11/2026; CÔNG TY TNHH SẢN XUẤT THƯƠNG MẠI DỊCH VỤ
      TÂN TƯỜNG KHANG, Lô F1 & F2, đường D2 và N5, KCN Nam Tân Uyên, Phường Tân Hiệp, TP Hồ Chí Minh; địa điểm tại địa chỉ
      mục 3; 21/11/2026 8h50 – 9h30; tăm bông tiệt trùng + BPW; QUATEST 3 3030:2025, N2.TC.09; nhà máy hoạt động sản
      xuất; báo giá QONV26017458; "Bề mặt tay nhân viên, máy móc sản xuất" 03 vị trí "từ BM1 đến BM3"; Phạm Quốc Nghĩa.
  - `0.  PHOTO - USE\\BM1 – BM3 .jpg`: BM1 nữ (mũ vàng) lấy mẫu tay; BM2 máy có bảng "MÁY CẮT SỐ: 05"; BM3 nam (mũ xanh) lấy
      mẫu tay.
  - `THUC HIEN\\142280 -VS21-03 …`: biên bản giao dụng cụ PTN 20/11/2026 (100 ống BPW 10 mL) — không đưa vào Edoc.
  - `Form cu 041657\\` (chép từ Z hồ sơ 04/2026 của khách): cách ghi chỉ tiêu "Staphylococcus aureus", đơn vị CFU/ 100 cm².
  - MST 3700854179 (người dùng cung cấp): CÔNG TY TNHH SẢN XUẤT THƯƠNG MẠI DỊCH VỤ TÂN TƯỜNG KHANG, Lô F1 & F2, đường D2 và
      N5, KCN Nam Tân Uyên, Phường Tân Hiệp, TP Hồ Chí Minh, đang hoạt động — khớp (EXACT_MATCH).

Quyết định của người dùng (23/11/2026):
  - Vị trí: "BM1: Nguyễn Hữu Lộc - Tay công nhân Xưởng ống hút; BM2: Bùi Thị Mỹ Linh - Tay công nhân Xưởng định hình;
    BM3: Bề mặt máy CD5 - Máy móc thiết bị Xưởng định hình."
  - Chỉ tiêu (theo phiếu YCTN): tay công nhân — Coliforms, Escherichia coli, Staphylococci có phản ứng dương tính coagulase
    (Staphylococcus aureus và các loài khác), tổng số vi sinh vật hiếu khí; máy móc — Coliforms, Escherichia coli, tổng
    số nấm men nấm mốc, tổng số vi sinh vật hiếu khí. "dựa vào các biên bản trước để ghi cho đúng chỉ tiêu … tên ngắn gọn".
  - Diện tích quét "1000" (cm²). MST "3700854179".

Suy luận của AI (cần người dùng xác nhận):
  (1) Tên ngắn "Staphylococcus aureus" như chứng thư 04/2026 (Q326D041657); thứ tự chỉ tiêu như chứng thư đó
      (TSVSVHK, Escherichia coli, Coliforms, …); nấm men – nấm mốc 1 cột "Tổng số nấm men - nấm mốc" như phiếu YCTN.
  (2) [người dùng chốt 23/11/2026: "file ảnh bị điền sai đấy, BM2 là công nhân nữ (Bùi Thị Mỹ Linh), BM1 là công nhân
      nam (Nguyễn Hữu Lộc), BM3 là máy"] -> BM1 = ảnh `BM3.jpg`, BM2 = ảnh `BM1.jpg`, BM3 = ảnh `BM2.jpg`, nhãn
      "Vị trí lấy mẫu BMx" dưới từng ảnh. Các điểm (1), (3), (4), (5): người dùng "oke" 23/11/2026.
  (3) Chỉ dựng TBKQ tiếng Việt (không có PYC để xem mục 15; hồ sơ 04/2026 chỉ có bản VN).
  (4) Đơn vị kết quả CFU/ 100 cm² như 04/2026; ngưỡng "< … CFU/ 100 cm²" để trống tới khi có KQTN.
  (5) Ký hiệu ống 1, 2, 3, blank 4; ngày yêu cầu cấp KQTN tạm = ngày lấy mẫu + 8 (AGENTS mục 13).

Chưa có KQTN: kết quả, số / ngày KQTN, ngày gửi / nhận để "………" tô vàng; ngày ban hành = ngày dựng (AGENTS mục 2).

Chạy:  python fill_142880.py [--pdf]
Chép Z: python Core/Tools/ai_files.py chep 142880 --ghi
"""
import argparse
import copy
import os
import sys
import unicodedata
from datetime import date, datetime, timedelta

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_dong_bo_Z"))

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm

from fill_138845 import (txt, replace_in_paragraph, replace_all, set_cell, highlight_ph, keep_next, tr_prop,
                         page_fields, PH)

CODE, CODE6 = "Q326D142880", "142880"
REG_DATE = "09/11/2026"
SAMPLE_DATE = "21/11/2026"
START, END = "08:50", "09:30"
TODAY = date.today().strftime("%d/%m/%Y")

# --- KQTN: điền khi có rồi chạy lại ---
# KQTN VSTN26030545.01–.04 ngày 30/11/2026 (nhận mẫu 21/11): .01 = BM1, .02 = BM2, .03 = BM3, .04 = blank.
# Số liệu khớp bản người dùng điền tay trên Z 30/11/2026 (đưa vào script theo AGENTS mục 0).
KQTN_SO = "VSTN26030545.01~.04"
KQTN_NGAY = "30/11/2026"
NGAY_GUI_MAU = "21/11/2026"
NGAY_NHAN_KQTN = "30/11/2026"
BLANK = "< 10 CFU/ que"
LOD = "10"
L = "< 10"
RESULTS = {            # thứ tự cột: TSVSVHK, E. coli, Coliforms, S. aureus | nấm men - nấm mốc
    "BM1": ("2,0 x 10^1", L, L, L),
    "BM2": ("2,3 x 10^3", L, L, L),
    "BM3": (L, L, L, L),
}
NGAY_YC_KQTN = KQTN_NGAY       # = ngày KQTN (người dùng 26/11/2026; bản Z 30/11 ghi 30/11/2026)
CERT_DATE = "01/12/2026"       # người dùng ghi tay trên Z; chốt 01/12/2026 "Giữ 01/12" (khác ngày KQTN 30/11)

NAME_VN = "Công ty TNHH Sản xuất Thương mại Dịch vụ Tân Tường Khang"
ADDR_VN = "Lô F1 & F2, đường D2 và N5, khu công nghiệp Nam Tân Uyên, phường Tân Hiệp, Thành phố Hồ Chí Minh"
SITE_VN = (f"Nhà máy của {NAME_VN} tại lô F1 & F2, đường D2 và N5, khu công nghiệp Nam Tân Uyên, phường Tân Hiệp, "
           "Thành phố Hồ Chí Minh")
AREA = "~ 100 cm²"             # người dùng sửa trên Z 30/11/2026 (trước đó "1000")

INDS_HAND = ["Tổng số vi sinh vật hiếu khí", "Escherichia coli", "Coliforms", "Staphylococcus aureus"]
INDS_SURF = ["Tổng số vi sinh vật hiếu khí", "Escherichia coli", "Coliforms", "Tổng số nấm men - nấm mốc"]
GROUPS = [   # (tiêu đề mục 9.2.n, nội dung bảng vị trí, chỉ tiêu, [(ký hiệu, tên vị trí)])
    ("Độ nhiễm bẩn vi sinh trên tay công nhân",
     "Lấy mẫu và xác định tổng số vi sinh vật hiếu khí, Escherichia coli, Coliforms, Staphylococcus aureus "
     "trên tay công nhân", INDS_HAND,
     [("BM1", "Tay công nhân – Nguyễn Hữu Lộc – Xưởng ống hút"),
      ("BM2", "Tay công nhân – Bùi Thị Mỹ Linh – Xưởng định hình")]),
    ("Độ nhiễm bẩn vi sinh trên bề mặt thiết bị",
     "Lấy mẫu và xác định tổng số vi sinh vật hiếu khí, Escherichia coli, Coliforms, tổng số nấm men - nấm mốc "
     "trên bề mặt máy móc, thiết bị", INDS_SURF,
     [("BM3", "Bề mặt máy CD5 – Xưởng định hình")]),
]
PHOTOS = ["BM3  .jpg", "BM1  .jpg", "BM2  .jpg"]     # theo BM1, BM2, BM3 — tên file người dùng đặt sai (23/11/2026)
PHOTO_LABELS = ["Vị trí lấy mẫu BM1", "Vị trí lấy mẫu BM2", "Vị trí lấy mẫu BM3"]
PHOTO_W_CM = 4.8

INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
FORM_TBKQ = os.path.join(INPUT_DIR, "3. TBKQ -  .docx")
FORM_BCKQ = os.path.join(INPUT_DIR, "2.  BCKQ  - .docx")
PHOTO_DIR = os.path.join(INPUT_DIR, "0.  PHOTO - USE")
BBLM_PDF = os.path.join(INPUT_DIR, "0.  BBLM  .pdf")


def nfc(s):
    return unicodedata.normalize("NFC", s)


def photo_paths():
    from Core.Builders.tag_context import _process_photo
    return [_process_photo(os.path.join(PHOTO_DIR, f)) for f in PHOTOS]


def set_vmerge(tc, val):
    pr = tc.find(qn("w:tcPr"))
    if pr is None:
        pr = OxmlElement("w:tcPr")
        tc.insert(0, pr)
    for v in pr.findall(qn("w:vMerge")):
        pr.remove(v)
    if val:
        v = OxmlElement("w:vMerge")
        if val == "restart":
            v.set(qn("w:val"), "restart")
        pr.append(v)


def fill_location_table(tbl):
    """Vị trí | Ký hiệu | Nội dung (gộp dọc theo nhóm chỉ tiêu)."""
    trs = tbl.findall(qn("w:tr"))
    tmpl = trs[1]
    for tr in trs[1:]:
        tbl.remove(tr)
    for g in GROUPS:
        for k, (code, name) in enumerate(g[3]):
            tr = copy.deepcopy(tmpl)
            tcs = tr.findall(qn("w:tc"))
            set_cell(tcs[0], name, False)
            set_cell(tcs[1], code, False)
            if k == 0:
                set_cell(tcs[2], g[1], False)
                set_vmerge(tcs[2], "restart" if len(g[3]) > 1 else None)
            else:
                set_cell(tcs[2], "", False)
                set_vmerge(tcs[2], "continue")
            tbl.append(tr)


def replace_photos(doc, tbl, paths):
    """Thay ảnh trong bảng ảnh của form (giữ bố cục 1 hàng 3 ô), rộng PHOTO_W_CM, giữ tỉ lệ, không crop."""
    from PIL import Image
    drawings = list(tbl.iter(qn("w:drawing")))
    assert len(drawings) == len(paths), (len(drawings), len(paths))
    cx = int(Cm(PHOTO_W_CM))
    for dr, path in zip(drawings, paths):
        blip = dr.find(".//" + qn("a:blip"))
        part = doc.part.related_parts[blip.get(qn("r:embed"))]
        with open(path, "rb") as f:
            part._blob = f.read()
        w, h = Image.open(path).size
        cy = int(cx * h / w)
        for ext in [dr.find(".//" + qn("wp:extent"))] + list(dr.iter(qn("a:ext"))):
            if ext is not None and ext.get("cx"):
                ext.set("cx", str(cx))
                ext.set("cy", str(cy))
        for sr in dr.iter(qn("a:srcRect")):
            sr.attrib.clear()


def add_photo_labels(tbl):
    """Nhãn ký hiệu mẫu dưới từng ảnh (AGENTS mục 3, 8C: ảnh theo từng mẫu giữ nhãn 'Vị trí lấy mẫu BMx')."""
    from docx.text.paragraph import Paragraph
    tcs = tbl.findall(qn("w:tr"))[0].findall(qn("w:tc"))
    for tc, label in zip(tcs, PHOTO_LABELS):
        for p in tc.findall(qn("w:p")):
            if not list(p.iter(qn("w:drawing"))) and not txt(p).strip():
                tc.remove(p)
        p_img = next(p for p in tc.findall(qn("w:p")) if list(p.iter(qn("w:drawing"))))
        lp = OxmlElement("w:p")
        p_img.addnext(lp)
        par = Paragraph(lp, None)
        par.alignment = 1
        par.paragraph_format.space_before = Cm(0.1)
        r = par.add_run(label)
        r.font.name = "Times New Roman"
        r.font.size = Cm(0.4586)          # 13pt
        r.italic = True


def build_result_tables(doc):
    """Bảng kết quả + Ghi chú của form nhân thành 2 nhóm (tay công nhân, bề mặt thiết bị), mỗi nhóm có tiêu đề 9.2.n."""
    t_res, t_note = doc.tables[3]._tbl, doc.tables[4]._tbl
    head = t_res.getprevious()
    while head is not None and not txt(head).strip():
        head = head.getprevious()
    gap = [el for el in [t_res.getnext()] if el is not None and el.tag == qn("w:p") and not txt(el).strip()]
    block = [t_res] + gap + [t_note]
    anchor = t_note
    blocks = [block]
    for _ in GROUPS[1:]:
        newb = [copy.deepcopy(el) for el in block]
        sp = OxmlElement("w:p")
        anchor.addnext(sp)
        prev = sp
        for el in newb:
            prev.addnext(el)
            prev = el
        anchor = prev
        blocks.append(newb)
    for k, (g, b) in enumerate(zip(GROUPS, blocks), 1):
        # tiêu đề con: chép đoạn tiêu đề mục, bỏ đánh số tự động, chữ "9.2.n …"
        h = copy.deepcopy(head)
        ppr = h.find(qn("w:pPr"))
        if ppr is not None:
            for x in ppr.findall(qn("w:numPr")):
                ppr.remove(x)
            ind = ppr.find(qn("w:ind"))
            if ind is not None:
                ppr.remove(ind)
        b[0].addprevious(h)
        replace_in_paragraph(h, txt(h), f"9.2.{k}. {g[0]}")
        keep_next(h)
        fill_result_table(b[0], g)
        for p in b[-1].iter(qn("w:p")):
            if "CFU/ cm" in txt(p) or "CFU/ 100 cm" in txt(p):
                replace_in_paragraph(p, "< 10 CFU/ cm", f"< {LOD or PH} CFU/ 100 cm")   # giữ run "2" chỉ số trên


def fill_result_table(tbl, g):
    trs = tbl.findall(qn("w:tr"))
    for tr in trs[:2]:
        tr_prop(tr, "w:tblHeader")
        keep_next(tr)
    hdr = trs[1].findall(qn("w:tc"))
    for tc, name in zip(hdr[1:], g[2]):
        set_cell(tc, name, False)
    tmpl = trs[2]
    for tr in trs[2:]:
        tbl.remove(tr)
    for code, _ in g[3]:
        tr = copy.deepcopy(tmpl)
        tcs = tr.findall(qn("w:tc"))
        set_cell(tcs[0], code, False)
        vals = RESULTS.get(code)
        for k, tc in enumerate(tcs[1:]):
            if vals and "^" in vals[k]:                     # "2,0 x 10^1" -> 10 + chỉ số trên
                from fill_148883 import set_value
                set_value(tc, vals[k])
            else:
                set_cell(tc, vals[k] if vals else PH, False)
        tr_prop(tr, "w:cantSplit")
        keep_next(tr)
        tbl.append(tr)


def tidy_qa(doc, tbkq):
    """Chuẩn QA mới (sau bản dựng 23/11): chữ bảng 12,5 -> 13pt (mục 3, 7); TBKQ: đoạn ngăn bảng kết quả /
    Ghi chú 1pt exact (mục 15), dựng lại đường kết thúc bằng Core (mục 5)."""
    for tbl in doc.element.body.iter(qn("w:tbl")):
        for sz in list(tbl.iter(qn("w:sz"))) + list(tbl.iter(qn("w:szCs"))):
            if sz.getparent().tag == qn("w:rPr") and sz.get(qn("w:val")) == "25":
                sz.set(qn("w:val"), "26")
    if not tbkq:
        return
    for tbl in list(doc.element.body.iter(qn("w:tbl"))):
        nxt = tbl.getnext()
        after = nxt.getnext() if nxt is not None else None
        if (nxt is not None and nxt.tag == qn("w:p") and not txt(nxt).strip() and after is not None
                and after.tag == qn("w:tbl") and txt(after).strip().startswith("Ghi chú")):
            ppr = nxt.find(qn("w:pPr"))
            if ppr is None:
                ppr = OxmlElement("w:pPr"); nxt.insert(0, ppr)
            for s in ppr.findall(qn("w:spacing")):
                ppr.remove(s)
            sp = OxmlElement("w:spacing")
            for k, v in (("w:before", "0"), ("w:after", "0"), ("w:line", "20"), ("w:lineRule", "exact")):
                sp.set(qn(k), v)
            ppr.append(sp)
    for r in list(doc.element.body.iter(qn("w:r"))):
        if "thinThick" in r.xml or ("<w:pict" in r.xml and "line" in r.xml):
            r.getparent().remove(r)
    from Core.Styling.elements import add_document_ending_line
    add_document_ending_line(doc)


def fill_tbkq(dst):
    doc = docx.Document(FORM_TBKQ)
    log = []
    replace_all(doc, {
        "Q326D127656/1": CODE,
        "Q326D127656": CODE,
        "03/11/2026": CERT_DATE,
        "09/10/2026": REG_DATE,
        "Từ 19/10/2026": f"Từ ngày {SAMPLE_DATE}",
        "Công ty TNHH LDC Logistics Việt Nam": NAME_VN,
        "QUATEST3 3030:2025; N2.TC.09": "QUATEST 3 3030:2025, N2.TC.09",
        "Tăm bông, gạc tiệt trùng và dung dịch đệm pepton (BPW)": "Tăm bông tiệt trùng và dung dịch đệm pepton (BPW)",
        "Trạng thái nhà xưởng: Đang sản xuất": "Trạng thái nhà xưởng: hoạt động sản xuất.",
    }, log)
    t0 = doc.tables[0]
    for row in t0.rows:
        cells = list(dict.fromkeys(c._tc for c in row.cells))
        label = nfc(txt(cells[0])).strip()
        if label.startswith("Địa chỉ"):
            set_cell(cells[-1], ADDR_VN, False)
        elif label.startswith("Địa điểm giám định"):
            set_cell(cells[-1], SITE_VN, False)
    for p in doc.element.body.iter(qn("w:p")):
        s = nfc(txt(p)).strip()
        if s.startswith("Khu vực lấy mẫu theo chỉ định") and not s.endswith("."):
            replace_in_paragraph(p, s, s + ".")
    for sec in doc.sections[1:]:
        log.append(f"footer phụ lục: {page_fields(sec.footer._element, True)} trường số trang")
    fill_location_table(doc.tables[1]._tbl)
    replace_photos(doc, doc.tables[2]._tbl, photo_paths())
    add_photo_labels(doc.tables[2]._tbl)
    build_result_tables(doc)
    highlight_ph(doc)
    tidy_qa(doc, tbkq=True)
    doc.save(dst)
    print(f"[fill_142880] {os.path.basename(dst)}\n  " + "\n  ".join(log))
    return dst


def add_photo_table(doc, after_p, paths, width_cm=PHOTO_W_CM):
    from Core.Styling.tables import set_table_autofit_window, add_cant_split
    t = doc.add_table(rows=1, cols=len(paths))
    for cell, path in zip(t.rows[0].cells, paths):
        par = cell.paragraphs[0]
        par.alignment = 1
        par.add_run().add_picture(path, width=Cm(width_cm))
    t.alignment = 1
    set_table_autofit_window(t)
    add_cant_split(t.rows[0])
    after_p.addnext(t._tbl)
    add_photo_labels(t._tbl)
    nxt = t._tbl.getnext()            # form để 2 đoạn trống chờ ảnh -> giữ 1 (BCKQ gọn 2 trang)
    blanks = []
    while nxt is not None and nxt.tag == qn("w:p") and not txt(nxt).strip() and not list(nxt.iter(qn("w:drawing"))):
        blanks.append(nxt)
        nxt = nxt.getnext()
    for b in blanks[1:]:
        b.getparent().remove(b)
    ppr = after_p.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        after_p.insert(0, ppr)
    if ppr.find(qn("w:keepNext")) is None:
        ppr.insert(0, OxmlElement("w:keepNext"))


def fill_bckq(dst):
    doc = docx.Document(FORM_BCKQ)
    log = []
    replace_all(doc, {
        "Bắt đầu từ 09:00 đến 10:00 ngày 28/04/2026": f"Ngày {SAMPLE_DATE} từ {START} đến {END}",
    }, log)
    t0 = doc.tables[0]
    for row in t0.rows:
        cells = list(dict.fromkeys(c._tc for c in row.cells))
        label = nfc(txt(cells[0])).strip()
        if label.startswith("Địa chỉ"):
            set_cell(cells[-1], ADDR_VN, False)
        elif label.startswith("Địa điểm thực hiện"):
            set_cell(cells[-1], SITE_VN, False)
    fill_location_table(doc.tables[1]._tbl)
    # bảng KQTN: BM1 – BM3 + Blank
    t2 = doc.tables[2]._tbl
    trs = t2.findall(qn("w:tr"))
    first, blank = trs[1], trs[-1]
    keep = []
    codes = [c for g in GROUPS for c, _ in g[3]]
    for k, code in enumerate(codes):
        tr = trs[1 + k]
        tcs = tr.findall(qn("w:tc"))
        set_cell(tcs[0], code, False)
        set_cell(tcs[1], str(k + 1), False)
        keep.append(tr)
    for tr in trs[1:-1]:
        if tr not in keep:
            t2.remove(tr)
    set_cell(blank.findall(qn("w:tc"))[1], str(len(codes) + 1), False)
    ftc = first.findall(qn("w:tc"))
    set_cell(ftc[2], f"Xem tại phiếu KQTN số {KQTN_SO or PH} ngày {KQTN_NGAY or PH}", False)
    set_cell(ftc[3], AREA, False)
    for p in list(doc.element.body.iter(qn("w:p"))):
        s = nfc(txt(p)).strip()
        if s.startswith("- KQ được biểu thị"):
            while LOD != "10" and replace_in_paragraph(p, "< 10 CFU", f"< {LOD or PH} CFU"):
                pass
        elif s.startswith("- KQTN của mẫu Blank"):
            replace_in_paragraph(p, "< 10 CFU/ que", BLANK or f"< {PH} CFU/ que")
        elif s.startswith("- Hình ảnh quá trình lấy mẫu"):
            add_photo_table(doc, p, photo_paths())    # trang 1 chỉ còn ~2 cm -> khối ảnh sang trang 2 (đã đo PDF)
        elif s.startswith("Phiếu KQTN số"):
            replace_in_paragraph(p, "VSTN26009754", KQTN_SO or PH)
            replace_in_paragraph(p, "08/05/2026", KQTN_NGAY or PH)
        elif s.startswith("Ngày gửi mẫu"):
            replace_in_paragraph(p, "28/04/2026", NGAY_GUI_MAU or PH)
        elif s.startswith("Ngày yêu cầu cấp KQTN"):
            replace_in_paragraph(p, "10/05/2026", NGAY_YC_KQTN)
        elif s.startswith("Ngày nhận KQTN"):
            replace_in_paragraph(p, "09/05/2026", NGAY_NHAN_KQTN or PH)
        elif s.startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            replace_in_paragraph(p, "11/05/2026", TODAY)
        if s.startswith(("Ngày báo cáo", "Người báo cáo")):      # đúng 7 tab (AGENTS mục 7)
            tabs = [r for r in p.findall(qn("w:r")) for _ in r.findall(qn("w:tab"))]
            for r in p.findall(qn("w:r")):
                while len(list(p.iter(qn("w:tab")))) > 7 and r.find(qn("w:tab")) is not None:
                    r.remove(r.find(qn("w:tab")))
        if s.startswith("Người báo cáo"):
            for r in p.iter(qn("w:r")):
                rpr = r.find(qn("w:rPr"))
                if rpr is not None:
                    for b in rpr.findall(qn("w:b")) + rpr.findall(qn("w:bCs")):
                        rpr.remove(b)
    highlight_ph(doc)
    tidy_qa(doc, tbkq=False)
    doc.save(dst)
    print(f"[fill_142880] {os.path.basename(dst)}\n  " + "\n  ".join(log))
    return dst


def split_edoc():
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edoc = os.path.join(INPUT_DIR, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    name = f"{CODE6} - BBLM.pdf"
    d = fitz.open()
    d.insert_pdf(fitz.open(BBLM_PDF))
    finish_edoc(d, INPUT_DIR, name)
    d.save(os.path.join(edoc, name))


def make_dossier():
    from Core.Models import Dossier, ClientInfo, PersonnelInfo
    return Dossier(
        code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE, reg_date=REG_DATE, dossier_type="cleanroom",
        client=ClientInfo(name_vn=NAME_VN, name_en="Tan Tuong Khang Manufacturing Trading Services Co., Ltd",
                          address_vn=ADDR_VN),
        personnel=PersonnelInfo(executor="Nghĩa"),
        input_dir=INPUT_DIR, output_dir="", network_dir="")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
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
