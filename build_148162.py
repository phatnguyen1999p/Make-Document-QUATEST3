# -*- coding: utf-8 -*-
r"""
Q326D148162 — Công ty TNHH Jabil Việt Nam — 22 mẫu nước (NU1 – NU20 máy nước uống, QCVN 06-1:2010/BYT vi sinh; NU21,
NU22 vòi nước căn tin, QCVN 01-1:2024/BYT nhóm A vi sinh), 22 chứng thư /1 – /22 theo form 1 trang của hồ sơ trước cùng
khách (Q326D137821) + BCKQ gộp. CHƯA CÓ KQTN (VSTN26031458, dự kiến trả 07/12/2026) -> bản khung, kết quả + phương pháp
"………" tô vàng.

Nguồn (chép từ Z `Q326D148162 - Jabil - nuoc uong - 1.12.2026` về Input\148162, chỉ đọc):
  - `0. BBLM - 148162.pdf` (2 trang scan): ngày 01/12/2026, PYC Q326D148162 ngày 18/11/2026; Công ty TNHH Jabil Việt Nam,
    "Lô I8-1, Khu Công nghệ cao, phường Long Bình, TPHCM"; địa điểm: Xưởng B1/B2: Lô I8-1, Khu Công nghệ cao, phường Long
    Bình; Xưởng B3: Lô I-3b-1, đường N6, Khu công nghệ cao, phường Tăng Nhơn Phú; 09:30 – 13:30; thiết bị "-"; QUATEST 3 –
    3030:2025, N2.TC.N.07; chỉ tiêu theo PO C-10003858256; 22 mẫu "Máy nước uống: <số>" (viết tay) NU1 20, NU2 27, NU3 26,
    NU4 32, NU5 34, NU6 24, NU7 22, NU8 38, NU9 7, NU10 4, NU11 6, NU12 14, NU13 8, NU14 10, NU15 2 (chưa chắc), NU16 19,
    NU17 42, NU18 12, NU19 B3-01, NU20 17 (chỉ Pseudomonas); NU21 "Vòi nước cantin B1/B2", NU22 "Vòi nước cantin B3"
    (nước sinh hoạt, E. coli + Coliform); NU1 – NU19 "05 chỉ tiêu vi sinh của QCVN 06-1:2010/BYT". Đại diện đơn vị ký
    (tên viết tay chưa chắc); người thực hiện: Hồ Nguyễn Huy.
  - `PYC-Q326D148162.N2.1.pdf` (VSTN26031458, nhận 28/11/2026, dự kiến trả 07/12/2026): .01 – .22 (tên mẫu .12 ghi "NU11"
    — trùng .11, BBLM là NU12).
  - Form: `3. 137821 - TBKQ - 1.docx` và thư mục `Q326D137821 - TBKQ\137821 - TBKQ - 1…12.docx` (chứng thư 1 trang, kết quả
    trong mục 9) — form 1 (5 chỉ tiêu vi sinh nước uống), form 12 (căn tin B1/B2) và 11 (căn tin B3, QCVN 01-1:2024/BYT).
    KQTN trong thư mục đó là của 137821 — không dùng. `2. Q326D137821 - BCKQTĐ.docx` chỉ tham khảo.
  - MST: không có trong giấy tờ -> chưa đối chiếu MST (AGENTS mục 15).

Quyết định của người dùng (02/12/2026): "148162 dựng hồ sơ giúp tôi".
  10/12/2026: KQTN VSTN26031458 .01 – .22 (bản ký 09/12/2026) về -> điền Kết quả + Phương pháp vào bảng mục 9 của form
  (ghép theo tên chỉ tiêu), ngày yêu cầu cấp = ngày KQTN (AGENTS mục 13, 09/12/2026); phiếu .12 tên "NU11" -> NU12.

Suy luận của AI (cần người dùng xác nhận) — tô vàng:
  1. Địa chỉ trụ sở / Xưởng B1/B2: BBLM ghi "phường Long Bình", chứng thư 137821 ghi "phường Tăng Nhơn Phú" -> tạm theo
     chứng thư cũ, tô vàng.
  2. Tên vị trí "Máy nước uống - mã số: <số>" theo BBLM (form cũ ghi "Máy lọc nước Rewa - mã số"); NU19 (B3-01) và NU22
     ở Xưởng B3, còn lại Xưởng B1/B2.
  3. NU20 chỉ Pseudomonas aeruginosa (BBLM, PYC "giá đơn lẻ"): form 1 giữ 1 dòng.
  4. Ngày gửi mẫu = ngày BBLM 01/12/2026; ngày yêu cầu cấp = dự kiến trả 07/12/2026.

Chạy:  python build_148162.py [--pdf]
"""
import argparse
import copy
import glob
import os
import re
import shutil

import docx
from docx.oxml.ns import qn

from nuoc_common import run, WORKSPACE, PLACEHOLDER as P
from form_144954 import hl

IN = os.path.join(WORKSPACE, "Input", "148162")
CODE = "Q326D148162"
FORMS = os.path.join(IN, "Q326D137821 - TBKQ")
HCM = "Thành phố Hồ Chí Minh"
ADDR = f"Lô I8-1, Khu công nghệ cao, phường Tăng Nhơn Phú, {HCM}"          # suy luận 1 (BBLM: phường Long Bình)
B12 = f"Xưởng B1/B2, lô I8-1, Khu công nghệ cao, phường Tăng Nhơn Phú, {HCM}"
B3 = f"Xưởng B3, lô I-3b-1 (nhà xưởng 1), đường N6, Khu công nghệ cao, phường Tăng Nhơn Phú, {HCM}"
QC06, QC01 = "QCVN 06-1:2010/BYT", "QCVN 01-1:2024/BYT"
NU = [(1, "20", "09:55"), (2, "27", "10:10"), (3, "26", "10:12"), (4, "32", "10:20"), (5, "34", "10:25"),
      (6, "24", "10:30"), (7, "22", "10:35"), (8, "38", "10:40"), (9, "7", "11:00"), (10, "4", "11:02"),
      (11, "6", "11:15"), (12, "14", "11:20"), (13, "8", "11:20"), (14, "10", "11:25"), (15, "2", "11:35"),
      (16, "19", "11:40"), (17, "42", "11:45"), (18, "12", "11:48"), (19, "B3-01", "13:10"), (20, "17", "11:30")]
VS5 = [("Escherichia coli", "CFU/ 250 mL", P), ("Coliform tổng", "CFU/ 250 mL", P),
       ("Streptococci faecal", "CFU/ 250 mL", P), ("Pseudomonas aeruginosa", "CFU/ 250 mL", P),
       ("Bào tử vi khuẩn kị khí khử sulfit", "CFU/ 50 mL", P)]
KPH = "Không phát hiện"
NU_LIM = {n: KPH for n, _u, _m in VS5}
RENAME_NU = [("coliforms", "Coliform tổng"), ("enterococci", "Streptococci faecal"),     # tên KQTN -> tên form (BCKQ
             ("bào tử", "Bào tử vi khuẩn kị khí khử sulfit")]                       # lấy mức theo form, 10/12/2026)
NSH = [("Coliform tổng số", "CFU/ 100 mL", P), ("Escherichia coli", "CFU/ 100 mL", P)]


def site_of(n):
    return B3 if n in (19, 22) else B12


def nu(n, ma, time):
    return dict(kind="nu", cert_no=n, ky_hieu=f"NU{n}", kqtn_key=f"NU{n}", time=time, field={}, equip=[],
                vi_tri=f"Máy nước uống - mã số: {ma}", site_vn=site_of(n),
                params=[VS5[3]] if n == 20 else VS5, limits=NU_LIM, chi_tieu=None, rename=RENAME_NU,
                procedure="QUATEST 3 3030:2025, N2.TC.N.07",
                standard_vn=f"{QC06} - Quy chuẩn kỹ thuật quốc gia đối với nước khoáng thiên nhiên và nước uống đóng chai",
                limit_head="Giới hạn tối đa ^(1)", word="chỉ tiêu", eval_words=("Chỉ tiêu", "không đạt", "đạt"),
                limit_note=f"Mức giới hạn tối đa cho phép quy định tại phụ lục III, {QC06}.",
                intro=f"So sánh kết quả thử nghiệm các chỉ tiêu của mẫu nước uống nêu trên so với mức quy định tương ứng "
                      f"tại {QC06}, phụ lục III:")


def nsh(n, vi_tri, time):
    return dict(kind="nsh", cert_no=n, ky_hieu=f"NU{n}", kqtn_key=f"NU{n}", time=time, field={}, equip=[],
                vi_tri=vi_tri, site_vn=site_of(n), params=NSH, rename=[("coliforms", "Coliform tổng số")], limits={"Coliform tổng số": "< 1", "Escherichia coli": "< 1"},
                chi_tieu=None, procedure="QUATEST 3 3030:2025, N2.TC.N.01",
                scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt",
                standard_vn=f"{QC01} - Quy chuẩn kỹ thuật quốc gia về chất lượng nước sạch sử dụng cho mục đích sinh hoạt",
                limit_head="Ngưỡng giới hạn cho phép ^(1)",
                limit_note=f"Ngưỡng giới hạn tối đa cho phép quy định tại {QC01}.",
                intro=f"So sánh kết quả thử nghiệm các thông số của mẫu nước nêu trên so với mức quy định tương ứng tại {QC01}:")


CONFIG = dict(
    code6="148162", loai="nuoc uong", kind="nu",
    client_vn="Công ty TNHH Jabil Việt Nam", address_vn=ADDR,
    reg_date="18/11/2026", dates=["01/12/2026"], time_bckq="Ngày 01/12/2026 từ 09:30 đến 13:30",
    site_vn=f"{B12}; {B3}", scope_vn="Lấy mẫu và giám định chất lượng nước uống",
    scope_bckq="Lấy mẫu và giám định chất lượng nước uống, nước sinh hoạt",
    procedure="QUATEST 3 3030:2025, N2.TC.N.07", procedure_bckq="QUATEST 3 3030:2025, N2.TC.N.01, N2.TC.N.07",
    equip=[], executor="Huy", witness_vn="đại diện Công ty TNHH Jabil Việt Nam",
    req_date="kqtn", send_date="01/12/2026",
    kqtn_map={"VSTN26031458.12": "NU12"},                   # phiếu .12 ghi tên "148162 - NU11" (PYC), BBLM là NU12
    highlight_bckq=["phường Tăng Nhơn Phú"],
    samples=[nu(n, ma, t) for n, ma, t in NU] + [nsh(21, "Vòi nước căn tin B1/B2", "11:35"),
                                                  nsh(22, "Vòi nước căn tin B3", "13:20")],
)


# ---------------------------------------------------------------------------------------------------------------------
# TBKQ theo form 1 trang 137821 (kết quả trong mục 9 của trang bìa)
def _t(el):
    return "".join(x.text or "" for x in el.iter(qn("w:t")))


def _set(tc, text, highlight=False):
    """Ghi `text` vào ô (giữ định dạng run đầu), xóa phần còn lại."""
    ps = tc.findall(qn("w:p"))
    p0 = ps[0]
    for p in ps[1:]:
        tc.remove(p)
    rs = p0.findall(qn("w:r"))
    if not rs:
        r = copy.deepcopy(next(tc.iter(qn("w:r")), None)) if next(tc.iter(qn("w:r")), None) is not None else None
        if r is None:
            from docx.oxml import OxmlElement
            r = OxmlElement("w:r"); r.append(OxmlElement("w:t"))
        p0.append(r); rs = [r]
    for r in rs[1:]:
        p0.remove(r)
    ts = rs[0].findall(qn("w:t"))
    for t in ts[1:]:
        rs[0].remove(t)
    if not ts:
        from docx.oxml import OxmlElement
        t0 = OxmlElement("w:t"); rs[0].append(t0); ts = [t0]
    ts[0].text = text
    ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for b in rs[0].findall(qn("w:br")):
        rs[0].remove(b)
    if highlight:
        hl(rs[0])


def _replace_all(root, pairs, date=None):
    """Thay chữ theo cả đoạn (mã hồ sơ form bị tách nhiều run); đoạn đổi thì gom chữ về run đầu."""
    for p in root.iter(qn("w:p")):
        ts = [t for t in p.iter(qn("w:t"))]
        full = "".join(t.text or "" for t in ts)
        new = full
        for a, b in pairs:
            new = new.replace(a, b)
        if date and re.search(r"Ngày:?\s*\d\d/\d\d/\d{4}", new) and CODE in new:
            new = re.sub(r"Ngày:?\s*\d\d/\d\d/\d{4}", f"Ngày: {date}", new)
        if new != full and ts:
            ts[0].text = new
            ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            for t in ts[1:]:
                t.text = ""


def fill_form(s, out, cert_date, kq=None):
    n = s["cert_no"]
    form = os.path.join(FORMS, "137821 - TBKQ - 1.docx" if n <= 20 else
                        "137821 - TBKQ - 12.docx" if n == 21 else "137821 - TBKQ - 11.docx")
    shutil.copyfile(form, out)
    d = docx.Document(out)
    old_no = re.search(r"Q326D137821/\d+", " ".join(_t(sec.header._element) for sec in d.sections)
                       + _t(d.element.body)).group(0)
    pairs = [(old_no, f"{CODE}/{n}"), ("Q326D137821", CODE), ("29/10/2026", "18/11/2026"), ("QUATEST3 ", "QUATEST 3 "),
             ("QCVN 06-1: 2010", "QCVN 06-1:2010"), ("feacal", "faecal")]
    for sec in d.sections:
        for part in (sec.header, sec.first_page_header, sec.footer, sec.first_page_footer):
            _replace_all(part._element, pairs, cert_date)
    _replace_all(d.element.body, pairs, cert_date)
    tb = d.tables[0]._tbl
    for tr in tb.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        lab = _t(tcs[0]) if tcs else ""
        if lab.strip().startswith("Địa chỉ"):
            _set(tcs[-1], ADDR, highlight=True)
        elif "Thời gian giám định" in lab:
            _set(tcs[-1], "Từ ngày 01/12/2026")
        elif "Địa điểm giám định" in lab:
            _set(tcs[-1], s["site_vn"], highlight=True)
    nested = next(x for x in tb.iter(qn("w:tbl")) if x is not tb)
    rows = nested.findall(qn("w:tr"))
    data = rows[1:]
    if n == 20:                                                     # chỉ Pseudomonas aeruginosa (dòng 4 của form)
        keep = next(tr for tr in data if "Pseudomonas" in _t(tr))
        loc_first = data[0].findall(qn("w:tc"))[0]
        for tr in data:
            if tr is not keep:
                nested.remove(tr)
        tcs = keep.findall(qn("w:tc"))
        new_loc = copy.deepcopy(loc_first)
        keep.replace(tcs[0], new_loc)
        pr = new_loc.find(qn("w:tcPr"))
        for e in (pr.findall(qn("w:vMerge")) if pr is not None else []):
            pr.remove(e)
        data = [keep]
        _set(keep.findall(qn("w:tc"))[1], "1. Pseudomonas aeruginosa")
    for i, tr in enumerate(data):
        tcs = tr.findall(qn("w:tc"))
        if i == 0:
            _set(tcs[0], s["vi_tri"])
        hit = _kq_row(kq, _t(tcs[1])) if kq else None
        if _t(tcs[3]).strip() or i == 0:                            # ô phương pháp có chữ của form (ô gộp dọc: dòng đầu)
            if hit:
                _set(tcs[3], hit.method)                            # phương pháp theo KQTN, giữ khung ô của form
            else:
                _set(tcs[3], P, highlight=True)                     # chưa KQTN: phương pháp để trống (AGENTS mục 13)
        if hit:
            _set(tcs[4], _kq_value(hit))
        else:
            _set(tcs[4], P, highlight=True)
    from Core.Styling.elements import new_form_headers
    new_form_headers(d)                                             # header chỉ "Số: <số>" (BM201.06, AGENTS mục 2)
    last = d.element.body.findall(qn("w:p"))[-1]                    # đoạn trống cuối (sau bảng) thu 1pt: /19 (địa chỉ
    if not _t(last).strip():                                        # Xưởng B3 2 dòng) từng tràn sang trang 2 chỉ vì đoạn này
        pf = d.paragraphs[-1].paragraph_format
        from docx.shared import Pt
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing = Pt(1)
        for r in d.paragraphs[-1].runs:
            r.font.size = Pt(1)
        rpr = last.find(qn("w:pPr"))
        if rpr is not None and rpr.find(qn("w:rPr")) is not None:
            for sz in rpr.find(qn("w:rPr")).findall(qn("w:sz")):
                sz.set(qn("w:val"), "2")
    d.save(out)


KQ_KEY = [("escherichia", "escherichia"), ("coliform", "coliform"), ("streptococci", "enterococci"),
          ("pseudomonas", "pseudomonas"), ("bào tử", "bào tử")]


def _kq_row(kq, form_name):
    """Dòng KQTN ứng với tên chỉ tiêu của form (ghép theo tên, không theo thứ tự — form và phiếu khác thứ tự)."""
    low = form_name.lower()
    for f_key, k_key in KQ_KEY:
        if f_key in low:
            return next((r for r in kq["rows"] if k_key in r.name.lower()), None)
    return None


def _kq_value(r):
    v, loq, kph = r.ket_qua()
    v = re.sub(r"[⁽][^⁾]*[⁾]", "", v).replace("＜", "<").strip()
    return re.sub(r"^<\s*", "< ", v)


def build(pdf=False):
    run(CONFIG, pdf=False)
    from Core.Models import issue_date
    from nuoc_common import find_kqtn
    cert_date = issue_date()
    by = find_kqtn(CONFIG)[0]
    outs = []
    for s in CONFIG["samples"]:
        hits = glob.glob(os.path.join(IN, "TBKQ", f"TBKQ - viet - {s['cert_no']} - *{CODE}.docx"))
        for h in hits:
            fill_form(s, h, cert_date, by.get(s["kqtn_key"]))
            outs.append(h)
            print(f"[form] {os.path.basename(h)}")
    if pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        bckq = glob.glob(os.path.join(IN, "ThucHien", f"BCKQ - *{CODE}.docx"))
        PDFExporter(make_dossier(dict(CONFIG, cert_date=cert_date), None, None, False)).export_files(outs + bckq)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    build(pdf=a.pdf)
