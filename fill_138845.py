# -*- coding: utf-8 -*-
"""
Q326D138845 — Công ty TNHH Kimberly – Clark Việt Nam — vi sinh bề mặt (swab) 42 vị trí, 1 chứng thư (mã trần),
Việt – Anh. Dựng từ chứng thư cũ cùng khách: KHUNG Q326D116614 (10/2026, đúng bố cục giấy tiêu đề hiện tại) + bảng
42 vị trí như Q326D050459 (05/2026 — form người dùng đặt trong thư mục hồ sơ; trang bìa form này theo giấy tiêu đề cũ,
chữ "Số … Ngày" đè lên tiêu đề nên không dùng làm khung).

Nguồn (chép từ Z `2026\\Q326D138845 - KIMBERLY - swab` 23/11/2026 về Input/138845 — chỉ đọc):
  - `0.  BBLM  .pdf` (1 trang, BM3030.02) ngày 20/11/2026: PYC Q326D138845 ngày 30/10/2026; Công ty TNHH Kimberly – Clark
      Việt Nam, Số 32 Đại lộ Hữu Nghị, khu công nghiệp Việt Nam – Singapore, phường Bình Hòa, thành phố Hồ Chí Minh;
      "Lấy mẫu và thử nghiệm chỉ tiêu vi sinh trong mẫu bề mặt"; địa điểm tại địa chỉ mục 3; 20/11/2026 9h00 – 11h30;
      tăm bông tiệt trùng + BPW; QUATEST 3 3030:2025, N2.TC.09; nhà máy hoạt động sản xuất; chỉ tiêu theo báo giá
      QONV26016945 (không có trong hồ sơ); "Bề mặt con lăn, băng tải của hệ thống sản xuất" 42 vị trí "từ 1 đến 42";
      không được chụp hình trong nhà máy; người thực hiện Phạm Quốc Nghĩa.
  - `THUC HIEN\\BM3030.01- ghi chep … .docx`: bảng tên 42 vị trí (01 – 42), diện tích quét ~ 20 cm² ~ 3 in².
  - `THUC HIEN\\138845 -VS21-03 … Moi truong VS - dia …`: biên bản giao nhận dụng cụ 19/11/2026 (90 ống BPW 5 mL) —
      giấy nội bộ PTN, không đưa vào Edoc.
  - `3.  TBKQ - VN .docx`, `3.  TBKQ - EN .docx`, `2.  BM3030.03- BCKQ .docx`: chứng thư / BCKQ cũ Q326D050459 (20/05/2026)
      cùng khách — lấy tên vị trí tiếng Anh theo ký hiệu.
  - `Form cu 116614\\` (chép từ Z `Q326D116614 - KIMBERLY CLARK VN`): TBKQ VN / EN, BCKQ 13/10/2026 — khung.
  - Chưa có KQTN, chưa có PYC (không tra được MST).

Quyết định của người dùng (23/11/2026): đồng ý cả 5 điểm dưới ("oke", "đúng rồi"); MST "0100114522" — tra MST: CÔNG TY
TNHH KIMBERLY-CLARK VIỆT NAM, 32 Đại Lộ Hữu Nghị, KCN Việt Nam - Singapore, phường Bình Hòa, TP Hồ Chí Minh, đang hoạt
động — khớp (chỉ khác cách viết "Kimberly – Clark"; giữ cách viết của các chứng thư trước).

Suy luận của AI (người dùng đã đồng ý 23/11/2026):
  (1) Khung chứng thư Q326D116614 (bố cục mới) thay cho form Q326D050459 người dùng đặt (bìa đè giấy tiêu đề).
  (2) Chỉ tiêu như hồ sơ cũ: tổng số vi sinh vật hiếu khí, tổng số nấm men, nấm mốc (báo giá QONV26016945 không có).
  (3) Tên 42 vị trí theo phiếu ghi chép (trùng hồ sơ cũ), ký hiệu 01 – 42 (BBLM "từ 1 đến 42"); ký hiệu ống 01 – 42,
      blank 43 như hồ sơ 116614.
  (4) Ngày yêu cầu cấp KQTN tạm = ngày lấy mẫu + 8 (không có PYC) — AGENTS mục 13.
  (5) Ngưỡng "< … CFU/ 3 inch²" của Ghi chú để trống tới khi có KQTN (05/2026 ghi < 5, 10/2026 ghi < 10).

Chưa có KQTN: kết quả, số / ngày KQTN, ngày gửi mẫu, ngày nhận KQTN để "………" tô vàng; ngày ban hành = ngày dựng
(AGENTS mục 2). Có KQTN thì điền RESULTS / KQTN_* rồi chạy lại.

Chạy:  python fill_138845.py [--pdf]
Chép Z: python Core/Tools/ai_files.py chep 138845 --ghi
"""
import argparse
import copy
import os
import sys
from datetime import date, datetime, timedelta

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_dong_bo_Z"))

import docx
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

CODE, CODE6 = "Q326D138845", "138845"
OLD_CODE = "Q326D116614"
N_LOC = 42
REG_DATE = "30/10/2026"
SAMPLE_DATE = "20/11/2026"
START, END = "09:00", "11:30"
TODAY = date.today().strftime("%d/%m/%Y")
PH = "………"

# --- KQTN: điền khi có rồi chạy lại ---
# KQTN VSTN26030446.01–.43 (01/12/2026, file `KQ-Q326D138845-VSTN26030446.pdf` trên Z TBKQ\Edoc): mẫu "D138845 - n"
# = ký hiệu n (1–42), .43 = BLANK; THỨ TỰ CỘT THEO FORM: TSVSVHK | nấm men | nấm mốc
# (KQTN xếp nấm men, nấm mốc, TSVSVHK — bản 01/12/2026 chép nhầm theo thứ tự KQTN, sửa 02/12/2026).
KQTN_SO = "VSTN26030446.01~.43"
KQTN_NGAY = "01/12/2026"
NGAY_GUI_MAU = "20/11/2026"   # người dùng 02/12/2026: "chốt ngày 20/11"
NGAY_NHAN_KQTN = "01/12/2026"
BLANK = "< 5"          # form đã có sẵn "CFU/ que" phía sau
LOD = "5"
_L = "< 5"
RESULTS = {n: (_L, _L, _L) for n in range(1, 43)}
RESULTS.update({1: (_L, _L, "7,9 x 10²"), 2: ("4,5 x 10¹", _L, _L), 3: ("1,5 x 10¹", _L, _L),
                7: ("1,0 x 10¹", _L, _L), 35: ("2,3 x 10¹", _L, _L)})
COLS = (("hiếu khí", "plate count"), ("men", "yeast"), ("mốc", "mold"))      # thứ tự của RESULTS
NGAY_YC_KQTN = KQTN_NGAY      # ngày yêu cầu cấp = ngày KQTN (người dùng chốt 26–27/11/2026)
# Ngày ban hành: người dùng sửa tay trên Z 02/12/2026 thành 03/12/2026 (trước: 05/12/2026) -> giữ (keep_cert_date).
CERT_DATE = "03/12/2026"

# Tên vị trí theo GHI CHÉP VIẾT TAY `138845 - ghi chep.pdf` (người dùng đặt trên Z 03/12/2026, "Sửa 138845"): thứ tự
# khác phiếu đánh máy BM3030.01 DOCX ở 23 ký hiệu. 5: số 4 viết đè; 39: số 3 viết đè số 2 (trùng danh sách đánh máy). Người dùng xác nhận 28, 37, 39, 42 (03/12/2026).
VIET_TAY = {5: "BD09 CON 4-1A", 6: "BD09 CON 4-1B", 13: "BD07 CON 5-1", 15: "BD07 CON 3-2", 16: "BD08 CON 5-1",
            17: "BD08 CON 6-2", 18: "BD08 CON 6-1", 22: "BD22 Băng tải C3", 23: "BD22 CON 2-2",
            24: "BD22 Insert Tranfer Drum FUN 4-1", 25: "BD24 C3", 26: "BD24 CON C2-2", 27: "BD24 DRL 3-4",
            28: "BD25 BCT WB", 31: "BD11 BV11", 32: "BD11 BV12", 33: "BD11 BV13", 37: "BD06 CON 4-1",
            38: "BD06 CON 3-4", 39: "BD06 CON 3-3", 40: "BD23 DRL 3-4", 41: "BD23 CON C3",
            42: "BD23 CON Insert Tranfer Drum FUN 4-1"}


def viet_tay(is_en):
    return {n: "“" + (v.replace("Băng tải", "Conveyor") if is_en else v) + "”" for n, v in VIET_TAY.items()}

INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
FRAME_DIR = os.path.join(INPUT_DIR, "Form cu 116614")
FORM_VN = os.path.join(FRAME_DIR, "3. TBKQ - vn - Q326D116614.docx")
FORM_EN = os.path.join(FRAME_DIR, "3. TBKQ - en - Q326D116614.docx")
FORM_BCKQ = os.path.join(FRAME_DIR, "2. BCKQ - Q326D116614.docx")
OLD_EN = os.path.join(INPUT_DIR, "3.  TBKQ - EN .docx")       # tên vị trí tiếng Anh (Q326D050459)
GHI_CHEP = os.path.join(INPUT_DIR, "THUC HIEN", "BM3030.01- ghi chep - 1124 - vs +swab .docx")
BBLM_PDF = os.path.join(INPUT_DIR, "0.  BBLM  .pdf")


# ---------------------------------------------------------------------------
def txt(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def replace_in_paragraph(p_el, old, new):
    ts = list(p_el.iter(qn("w:t")))
    full = "".join(t.text or "" for t in ts)
    i = full.find(old)
    if i < 0:
        return False
    j, pos, done = i + len(old), 0, False
    for t in ts:
        s, e = pos, pos + len(t.text or "")
        pos = e
        if e <= i or s >= j:
            continue
        a, b = max(i, s) - s, min(j, e) - s
        t.text = (t.text or "")[:a] + ("" if done else new) + (t.text or "")[b:]
        t.set(qn("xml:space"), "preserve")
        done = True
    return True


def all_roots(doc):
    roots = [doc.element.body]
    for s in doc.sections:
        for hf in (s.first_page_header, s.header, s.footer, s.first_page_footer):
            roots.append(hf._element)
    return roots


def replace_all(doc, mapping, log):
    for old, new in mapping.items():
        n = 0
        for root in all_roots(doc):
            for p in root.iter(qn("w:p")):
                while old != new and replace_in_paragraph(p, old, new):
                    n += 1
        log.append(f"'{old}' -> '{new}': {n}")


def set_hl(r_el, on=True):
    rpr = r_el.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r_el.insert(0, rpr)
    for h in rpr.findall(qn("w:highlight")):
        rpr.remove(h)
    if on:
        h = OxmlElement("w:highlight")
        h.set(qn("w:val"), "yellow")
        rpr.append(h)


def set_cell(tc, value, hl):
    """Ghi value vào run đầu của đoạn đầu trong ô; xóa chữ còn lại; tô vàng nếu hl."""
    ps = tc.findall(qn("w:p"))
    for p in ps:                       # bỏ run chỉ có ký hiệu (mũi tên Wingdings) của form
        for r in p.findall(qn("w:r")):
            if r.find(qn("w:sym")) is not None and r.find(qn("w:t")) is None:
                p.remove(r)
    runs = [r for p in ps for r in p.findall(qn("w:r")) if r.find(qn("w:t")) is not None]
    if not runs:
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        r.append(t)
        ps[0].append(r)
        runs = [r]
    for k, r in enumerate(runs):
        for t in r.findall(qn("w:t")):
            t.text = ""
        if k == 0:
            t = r.find(qn("w:t"))
            t.text = value
            t.set(qn("xml:space"), "preserve")
            set_hl(r, hl)
    for p in ps[1:]:
        if not txt(p).strip():
            tc.remove(p)


def set_para(p_el, value, hl_part=None):
    """Đặt lại chữ đoạn (giữ định dạng run đầu); hl_part: chuỗi con được tô vàng."""
    runs = [r for r in p_el.findall(qn("w:r")) if r.find(qn("w:t")) is not None]
    if not runs:
        return
    tmpl = runs[0]
    for r in runs:
        p_el.remove(r)
    pieces = [(value, False)]
    if hl_part and hl_part in value:
        pieces = []
        for k, part in enumerate(value.split(hl_part)):
            if k:
                pieces.append((hl_part, True))
            if part:
                pieces.append((part, False))
    for s, hl in pieces:
        r = copy.deepcopy(tmpl)
        for t in r.findall(qn("w:t"))[1:]:
            r.remove(t)
        t = r.find(qn("w:t"))
        t.text = s
        t.set(qn("xml:space"), "preserve")
        set_hl(r, hl)
        rpr = r.find(qn("w:rPr"))
        if rpr is not None:
            for b in rpr.findall(qn("w:b")) + rpr.findall(qn("w:bCs")):
                rpr.remove(b)
        p_el.append(r)


def highlight_ph(doc):
    """Bỏ tô vàng sót của form cũ; tô vàng riêng phần '………' (tách run nếu run có thêm chữ khác)."""
    for root in all_roots(doc):
        for r in list(root.iter(qn("w:r"))):
            t = r.find(qn("w:t"))
            s = t.text if t is not None and t.text else ""
            if PH not in s or s == PH:
                set_hl(r, s == PH)
                continue
            pieces = []
            for k, part in enumerate(s.split(PH)):
                if k:
                    pieces.append((PH, True))
                if part:
                    pieces.append((part, False))
            prev = r
            for txt_, hl in pieces:
                nr = copy.deepcopy(r)
                for x in nr.findall(qn("w:t"))[1:]:
                    nr.remove(x)
                nt = nr.find(qn("w:t"))
                nt.text = txt_
                nt.set(qn("xml:space"), "preserve")
                set_hl(nr, hl)
                prev.addnext(nr)
                prev = nr
            r.getparent().remove(r)


# ---------------------------------------------------------------------------
def ghi_chep_names():
    d = docx.Document(GHI_CHEP)
    tbl = d.tables[-1]
    names = {}
    for row in tbl.rows[1:]:
        cells = list(dict.fromkeys(c._tc for c in row.cells))
        vals = [txt(tc).strip() for tc in cells]
        for k in range(0, len(vals) - 1, 2):
            if vals[k + 1].isdigit():
                names[int(vals[k + 1])] = vals[k]
    return names


def old_en_names():
    """Tên vị trí tiếng Anh theo ký hiệu, từ chứng thư EN Q326D050459."""
    d = docx.Document(OLD_EN)
    names = {}
    for t in d.tables:
        for row in t.rows[1:]:
            cells = list(dict.fromkeys(c._tc for c in row.cells))
            vals = [txt(tc).strip() for tc in cells]
            for k in range(0, len(vals) - 1, 2):
                if vals[k + 1].isdigit() and vals[k]:
                    v = vals[k]
                    if v.endswith("”") and not v.startswith("“"):
                        v = "“" + v                       # form cũ thiếu ngoặc mở (vị trí 33)
                    names.setdefault(int(vals[k + 1]), v)
    return names


def code_of(n):
    return str(n)   # người dùng sửa trên Z 30/11/2026: 01 -> 1 (ký hiệu theo BBLM "từ 1 đến 42")


def grow_rows(tbl, tmpl_idx, count):
    """Nhân hàng mẫu tmpl_idx thành `count` hàng (xóa các hàng dữ liệu cũ sau nó); trả danh sách tr."""
    trs = tbl.findall(qn("w:tr"))
    tmpl = trs[tmpl_idx]
    for tr in trs[tmpl_idx + 1:]:
        tbl.remove(tr)
    out, prev = [tmpl], tmpl
    for _ in range(count - 1):
        nr = copy.deepcopy(tmpl)
        prev.addnext(nr)
        out.append(nr)
        prev = nr
    return out


def fill_location_table(tbl, names, log):
    """Bảng tên vị trí 3 nhóm (tên | ký hiệu) × 3: 42 vị trí -> 14 hàng, cột đi dọc 1–14, 15–28, 29–42."""
    rows_n = -(-N_LOC // 3)
    trs = grow_rows(tbl, 1, rows_n)
    for i, tr in enumerate(trs):
        tcs = tr.findall(qn("w:tc"))
        for g in range(3):
            n = g * rows_n + i + 1
            name = names.get(n, PH) if n <= N_LOC else ""
            set_cell(tcs[2 * g], name, name == PH)
            set_cell(tcs[2 * g + 1], code_of(n) if n <= N_LOC else "", False)
    log.append(f"bảng vị trí: {rows_n} hàng, {sum(1 for n in range(1, N_LOC + 1) if n in names)}/{N_LOC} tên")


def keep_next(tr):
    for p in tr.iter(qn("w:p")):
        ppr = p.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            p.insert(0, ppr)
        if ppr.find(qn("w:keepNext")) is None:
            ppr.insert(0, OxmlElement("w:keepNext"))


def tr_prop(tr, tag):
    trpr = tr.find(qn("w:trPr"))
    if trpr is None:
        trpr = OxmlElement("w:trPr")
        tr.insert(0 if tr.find(qn("w:tblPrEx")) is None else 1, trpr)
    if trpr.find(qn(tag)) is None:
        trpr.append(OxmlElement(tag))


def fill_result_table(tbl, log, is_en=False):
    """42 hàng; 2 hàng tiêu đề lặp khi sang trang; tiêu đề mục + tiêu đề bảng + 3 hàng đầu đi liền (AGENTS mục 3)."""
    for tr in tbl.findall(qn("w:tr"))[:2]:
        tr_prop(tr, "w:tblHeader")
        keep_next(tr)
    prev = tbl.getprevious()
    if prev is not None and prev.tag == qn("w:p"):
        keep_next(prev)
    hdr = [txt(tc).lower() for tc in tbl.findall(qn("w:tr"))[1].findall(qn("w:tc"))][1:]
    assert len(hdr) == len(COLS) and all(any(k in h for k in ks) for h, ks in zip(hdr, COLS)), f"cột form khác RESULTS: {hdr}"
    trs = grow_rows(tbl, 2, N_LOC)
    for n, tr in enumerate(trs, 1):
        tcs = tr.findall(qn("w:tc"))
        set_cell(tcs[0], code_of(n), False)
        tr_prop(tr, "w:cantSplit")
        if n <= 3:
            keep_next(tr)
        vals = RESULTS.get(n)
        for k, tc in enumerate(tcs[1:]):
            v = vals[k] if vals else PH
            if is_en and vals:
                v = v.replace(",", ".")
            set_cell(tc, v, not vals)
    log.append(f"dòng kết quả: {len(trs)}")


def fill_lod(doc):
    """Ghi chú: “< 10 CFU/ 3 inch2” -> ngưỡng theo KQTN (chưa có thì ………)."""
    for p in doc.element.body.iter(qn("w:p")):
        s = txt(p)
        if "CFU/ 3 inch" in s and "< 10" in s:
            replace_in_paragraph(p, "< 10", f"< {LOD or PH}")


def page_fields(root, appendix):
    """Đoạn 'Trang …/…' / 'Page …/…' của header/footer: dựng lại 'Trang {PAGE}/{tổng}' — tổng = {= {NUMPAGES} - 1}
    ở phụ lục TBKQ (trang bìa không tính), {NUMPAGES} ở BCKQ (khung cũ để trường trống / số tĩnh)."""
    n = 0
    for p in root.iter(qn("w:p")):
        s = txt(p).strip()
        label = next((w for w in ("Trang", "Page") if s.startswith(w)), None)
        if not label:
            continue
        runs = p.findall(qn("w:r"))
        rpr = next((r.find(qn("w:rPr")) for r in runs if r.find(qn("w:rPr")) is not None), None)
        for r in runs:
            p.remove(r)

        def run(child=None, text=None):
            r = OxmlElement("w:r")
            if rpr is not None:
                r.append(copy.deepcopy(rpr))
            if text is not None:
                child = OxmlElement("w:t")
                child.text = text
                child.set(qn("xml:space"), "preserve")
            r.append(child)
            p.append(r)

        def fld(kind):
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
            run(el)

        def instr(t):
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = t
            run(el)

        run(text=f"{label} ")
        fld("begin"), instr(" PAGE "), fld("separate"), run(text="1"), fld("end")
        run(text="/")
        fld("begin")
        if appendix:
            instr(" = "), fld("begin"), instr(" NUMPAGES "), fld("separate"), run(text="4"), fld("end")
            instr(" - 1 ")
        else:
            instr(" NUMPAGES ")
        fld("separate"), run(text="3" if appendix else "2"), fld("end")
        n += 1
    return n


def fill_tbkq(src, dst, is_en):
    doc = docx.Document(src)
    log = []
    replace_all(doc, {
        OLD_CODE: CODE,
        "13/10/2026": CERT_DATE,
        "18/09/2026": REG_DATE,
        ("From 29/09/2026" if is_en else "Từ 29/09/2026"): ("From " if is_en else "Từ ngày ") + SAMPLE_DATE,
        "QUATEST3 3030:2025; N2.TC.09": "QUATEST 3 3030:2025, N2.TC.09",
        "QUATEST3 3030:2025, N2.TC.09": "QUATEST 3 3030:2025, N2.TC.09",
    }, log)
    for sec in doc.sections[1:]:
        log.append(f"footer phụ lục: {page_fields(sec.footer._element, True)} trường số trang")
    names = {**(old_en_names() if is_en else ghi_chep_names()), **viet_tay(is_en)}
    fill_location_table(doc.tables[1]._tbl, names, log)
    fill_result_table(doc.tables[2]._tbl, log, is_en)
    fill_lod(doc)
    highlight_ph(doc)
    from fill_142880 import tidy_qa
    tidy_qa(doc, True)
    tidy_local(doc, True)
    from Core.Builders.tag_context import style_note_tables
    style_note_tables(doc)
    doc.save(dst)
    print(f"[fill_138845] {os.path.basename(dst)}\n  " + "\n  ".join(log))
    return dst


def fill_bckq(dst):
    doc = docx.Document(FORM_BCKQ)
    log = []
    replace_all(doc, {
        OLD_CODE: CODE,
        "Ngày 29/09/2026 từ 13:00 đến 13:20": f"Ngày {SAMPLE_DATE} từ {START} đến {END}",
    }, log)
    for sec in doc.sections:
        log.append(f"header: {page_fields(sec.header._element, False)} trường số trang")
    fill_location_table(doc.tables[1]._tbl, {**ghi_chep_names(), **viet_tay(False)}, log)
    so, ngay = KQTN_SO or PH, KQTN_NGAY or PH
    t2 = doc.tables[2]._tbl.findall(qn("w:tr"))
    c1 = t2[1].findall(qn("w:tc"))
    set_cell(c1[0], f"{code_of(1)} → {code_of(N_LOC)}", False)
    set_cell(c1[1], f"{code_of(1)} → {code_of(N_LOC)}", False)
    set_cell(c1[2], f"Xem tại phiếu KQTN số {so} ngày {ngay}", False)
    set_cell(t2[2].findall(qn("w:tc"))[1], str(N_LOC + 1), False)
    # chỉ thay giá trị trong đoạn (giữ tab, ký hiệu, đánh số của form)
    import unicodedata
    for p in doc.element.body.iter(qn("w:p")):
        s = unicodedata.normalize("NFC", txt(p)).strip()
        if s.startswith("- KQTN biểu thị"):
            replace_in_paragraph(p, "< 10", f"< {LOD or PH}")
        elif s.startswith("- KQTN của mẫu Blank"):
            replace_in_paragraph(p, "< 10", BLANK or f"< {PH}")
        elif s.startswith("Phiếu KQTN số"):
            replace_in_paragraph(p, "VSTN26024094", so)
            replace_in_paragraph(p, "08/10/2026", ngay)
        elif s.startswith("Ngày gửi mẫu"):
            replace_in_paragraph(p, "29/09/2026", NGAY_GUI_MAU or PH)
        elif s.startswith("Ngày yêu cầu cấp KQTN"):
            replace_in_paragraph(p, "09/10/2026", NGAY_YC_KQTN)
        elif s.startswith("Ngày nhận KQTN"):
            replace_in_paragraph(p, "09/10/2026", NGAY_NHAN_KQTN or PH)
        elif s.startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            replace_in_paragraph(p, "12/10/2026", TODAY)
        elif s.startswith("Người báo cáo"):
            for r in p.iter(qn("w:r")):
                rpr = r.find(qn("w:rPr"))
                if rpr is not None:
                    for b in rpr.findall(qn("w:b")) + rpr.findall(qn("w:bCs")):
                        rpr.remove(b)
    highlight_ph(doc)
    from fill_142880 import tidy_qa
    tidy_qa(doc, False)
    tidy_local(doc, False)
    doc.save(dst)
    print(f"[fill_138845] {os.path.basename(dst)}\n  " + "\n  ".join(log))
    return dst


def tidy_local(doc, tbkq):
    """QA khung cũ (01/12/2026): bảng 12pt -> 13pt; bảng vị trí lặp tiêu đề; EN: đoạn ngăn trước 'Note' 1pt exact;
    BCKQ: Table 0 Align Top, Địa điểm thực hiện ghi đủ tên đơn vị (như Địa điểm giám định TBKQ), dòng Người báo cáo 7 tab."""
    for tbl in doc.element.body.iter(qn("w:tbl")):
        for sz in list(tbl.iter(qn("w:sz"))) + list(tbl.iter(qn("w:szCs"))):
            if sz.getparent().tag == qn("w:rPr") and sz.get(qn("w:val")) in ("24", "25"):
                sz.set(qn("w:val"), "26")
    tr_prop(doc.tables[1]._tbl.findall(qn("w:tr"))[0], "w:tblHeader")
    for r in doc.tables[1]._tbl.iter(qn("w:r")):          # run không ghi sz -> lấy 12pt của style
        if r.find(qn("w:t")) is None:
            continue
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr"); r.insert(0, rpr)
        for tag in ("w:sz", "w:szCs"):
            if rpr.find(qn(tag)) is None:
                e = OxmlElement(tag); e.set(qn("w:val"), "26"); rpr.append(e)
    if tbkq:
        for tbl in list(doc.element.body.iter(qn("w:tbl"))):
            nxt = tbl.getnext()
            after = nxt.getnext() if nxt is not None else None
            if (nxt is not None and nxt.tag == qn("w:p") and not txt(nxt).strip() and after is not None
                    and after.tag == qn("w:tbl") and txt(after).strip().startswith(("Ghi chú", "Note"))):
                ppr = nxt.find(qn("w:pPr"))
                if ppr is None:
                    ppr = OxmlElement("w:pPr"); nxt.insert(0, ppr)
                for s in ppr.findall(qn("w:spacing")):
                    ppr.remove(s)
                sp = OxmlElement("w:spacing")
                for k, v in (("w:before", "0"), ("w:after", "0"), ("w:line", "20"), ("w:lineRule", "exact")):
                    sp.set(qn(k), v)
                ppr.append(sp)
        return
    t0 = doc.tables[0]._tbl
    for tc in t0.iter(qn("w:tc")):
        tcpr = tc.find(qn("w:tcPr"))
        if tcpr is None:
            tcpr = OxmlElement("w:tcPr"); tc.insert(0, tcpr)
        for v in tcpr.findall(qn("w:vAlign")):
            tcpr.remove(v)
        va = OxmlElement("w:vAlign"); va.set(qn("w:val"), "top"); tcpr.append(va)
    for row in doc.tables[0].rows:
        if "Địa điểm thực hiện" in row.cells[0].text:
            set_cell(row.cells[-1]._tc, SITE_VN, False)
    for p in doc.paragraphs:
        if p.text.strip().startswith("Người báo cáo") and p.text.startswith("\t" * 8):
            for t in p._p.iter(qn("w:tab")):
                if t.getparent().tag == qn("w:r"):
                    t.getparent().remove(t)
                    break


SITE_VN = ("Nhà máy của Công ty TNHH Kimberly - Clark Việt Nam, số 32, đại lộ Hữu Nghị, khu công nghiệp "
           "Việt Nam - Singapore, phường Bình Hòa, Thành phố Hồ Chí Minh")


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
    return os.path.join(edoc, name)


def make_dossier():
    from Core.Models import Dossier, ClientInfo, PersonnelInfo
    return Dossier(
        code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE, reg_date=REG_DATE, dossier_type="cleanroom",
        client=ClientInfo(name_vn="Công ty TNHH Kimberly – Clark Việt Nam",
                          name_en="Kimberly - Clark Vietnam Company Limited",
                          address_vn="Số 32 Đại lộ Hữu Nghị, khu công nghiệp Việt Nam – Singapore, phường Bình Hòa, "
                                     "Thành phố Hồ Chí Minh"),
        personnel=PersonnelInfo(executor="Nghĩa"), keep_cert_date=True,
        input_dir=INPUT_DIR, output_dir="", network_dir="")


def sua_vi_tri(src_dir):
    """Chỉ thay tên vị trí (VIET_TAY) trên bản người dùng sửa tay ở Z (chép về src_dir) -> ghi vào Input."""
    out = []
    for sub, name in (("ThucHien", f"BCKQ - 1 - vsbm - {CODE}.docx"), ("TBKQ", f"TBKQ - viet - vsbm - {CODE}.docx"),
                      ("TBKQ", f"TBKQ - en - vsbm - {CODE}.docx")):
        doc = docx.Document(os.path.join(src_dir, name))
        new, n = viet_tay(" - en - " in name), 0
        for tr in doc.tables[1]._tbl.findall(qn("w:tr"))[1:]:
            tcs = tr.findall(qn("w:tc"))
            for g in range(0, len(tcs), 2):
                k = txt(tcs[g + 1]).strip()
                if k.isdigit() and int(k) in new:
                    set_cell(tcs[g], new[int(k)], False)
                    n += 1
        assert n == len(VIET_TAY), (name, n)
        if " - en - " in name:                 # hàng cao bất thường đẩy hàng 14 | 28 | 42 sang trang 2 (VN nằm trọn trang)
            for h in doc.tables[1]._tbl.iter(qn("w:trHeight")):
                h.set(qn("w:val"), "620")
                h.set(qn("w:hRule"), "atLeast")
            doc.tables[2].rows[1].height = Pt(38)      # tiêu đề cột VN 2 dòng -> EN ngắt trang cùng hàng 24
            for t in doc.tables[1]._tbl.iter(qn("w:t")):
                if "CON Insert" in (t.text or ""):
                    t.text = t.text.replace("4-1", "4‑1")   # không tách "4- / 1"
        out.append(os.path.join(INPUT_DIR, sub, name))
        doc.save(out[-1])
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--sua-vi-tri", metavar="THU_MUC", help="chỉ thay tên vị trí trên DOCX trong thư mục này, rồi xuất PDF")
    args = ap.parse_args()
    if args.sua_vi_tri:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier()).export_files(sua_vi_tri(args.sua_vi_tri))
        return
    for sub in ("ThucHien", "TBKQ", "pdf"):
        os.makedirs(os.path.join(INPUT_DIR, sub), exist_ok=True)
    split_edoc()
    vn = fill_tbkq(FORM_VN, os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - viet - vsbm - {CODE}.docx"), False)
    en = fill_tbkq(FORM_EN, os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - en - vsbm - {CODE}.docx"), True)
    bckq = fill_bckq(os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - 1 - vsbm - {CODE}.docx"))
    docs = [bckq, vn, en]
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier()).export_files(docs)
    from Core.Tools.qa_check import check_single_docx
    for p in docs:
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
