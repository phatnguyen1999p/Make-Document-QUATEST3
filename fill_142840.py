# -*- coding: utf-8 -*-
r"""
Q326D142840 — Chi nhánh Công ty Cổ phần Sữa Quốc tế LOF – Nhà máy Sữa LOF Bình Dương — nước thải đầu ra HTXL, 1 chứng thư
(mã trần), không có mức (Căn cứ "-"). KQTN MTTN26022370 .01 "142840 - NT", .02 "142840 - QC" (TSS) ngày 29/11/2026.

Nguồn (Z `0.VIMCERTS078\Q326D142840 - Sữa QT Lof - Nước thải` -> Input\142840, chỉ đọc):
  - Form người dùng 19/11/2026: `Q326D142840 - TBKQ\142840 - TBKQ.docx`, `Q326D142840 - thuc hien\142840 - BCKQ.docx`
    (làm từ hồ sơ cũ cùng khách Q326D064797 — kết quả cũ còn trong form).
  - BBLM `Q326D142840 - TBKQ\4. edoc\142840 - BBLM.pdf`: 18/11/2026 09h50 – 10h20, "Đầu ra của HTXL nước thải", 142840-NT,
    không niêm phong; thiết bị in sẵn "Máy đo pH Hanna Instruments HI-98190"; pH 7,70 / 7,71 / 7,72; nhiệt độ 35,5 / 35,9 /
    36,3 °C; người thực hiện Hoàng Minh, đại diện KH Nguyễn Thị Kim Linh.

Cách làm (AGENTS 13 — có form thì làm theo form, chỉ điền KQ + phương pháp theo KQTN): kết quả, phương pháp, ký hiệu ⁽²⁾ theo
KQTN; ngày ban hành = ngày KQTN 29/11/2026; ngày yêu cầu cấp = ngày KQTN (người dùng 26–27/11); quy trình viết
"QUATEST 3 3030:2025" (8C điểm 1), thời gian "Từ ngày …" (8C điểm 6). Tên chỉ tiêu, thứ tự, ô chỉ tiêu, pH giữ theo form.

Suy luận của AI (cần người dùng xác nhận):
  1. Thiết bị: BBLM in sẵn Hanna HI-98190, form TBKQ/BCKQ ghi Mettler Seven2Go S2 -> ghi theo BBLM, tô vàng.
  2. Mẫu QC (.02, TSS < 2) chỉ ghi ở BCKQ (dòng KQTN mẫu QC), không vào TBKQ.

Chạy:  python fill_142840.py [--pdf]
"""
import argparse
import datetime
import glob
import os
import re
import sys
import unicodedata

import docx
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                                                       # noqa: E402
from form_144954 import para_set, cell_set, set_result, fix_header, replace_span, unhl  # noqa: E402
from Core.Tools.equipment_names import eq                                         # noqa: E402
from Core.Tools.kqtn_reader import read_kqtn_all                                  # noqa: E402

IN = os.path.join(WS, "Input", "142840")
CODE, KQ_DATE, SEND = "Q326D142840", "29/11/2026", "18/11/2026"
TODAY = datetime.date.today().strftime("%d/%m/%Y")
EQUIP = eq("hanna_hi98190").name_vn                       # BBLM (form ghi Mettler) — người dùng "oke" 30/11
FORM_TB = os.path.join(IN, "Q326D142840 - TBKQ", "142840 - TBKQ.docx")
FORM_BC = os.path.join(IN, "Q326D142840 - thuc hien", "142840 - BCKQ.docx")
OUT_TB = os.path.join(IN, "TBKQ", f"TBKQ - viet - nuoc thai - {CODE}.docx")
OUT_BC = os.path.join(IN, "ThucHien", f"BCKQ - nuoc thai - {CODE}.docx")
# chữ trong tên chỉ tiêu của form -> chữ trong tên KQTN
KEY = [("độ màu", "độ màu"), ("bod", "sinh hóa"), ("cod", "oxy hóa học"), ("tss", "lơ lửng"),
       ("dầu mỡ khoáng", "dầu mỡ khoáng"), ("amoni", "amoni"), ("tổng nitơ", "nitơ tổng"), ("phốt pho", "phospho"),
       ("coliform", "coliform")]
nf = lambda s: unicodedata.normalize("NFC", s or "")      # noqa: E731


def kqtn():
    out = {}
    for f in glob.glob(os.path.join(IN, "**", "KQ-*MTTN26022370*.pdf"), recursive=True):
        for k in read_kqtn_all(f):
            out[k["ten_mau"].split("-")[-1].strip()] = k
    return out


def value(r):
    v, loq, _kph = r.ket_qua()
    v = re.sub(r"⁽[^⁾]*⁾", "", v).strip()
    return re.sub(r"^<\s*", "< ", v), loq


def tbkq(nt):
    d = docx.Document(FORM_TB)
    fix_header(d, CODE, KQ_DATE)
    for tr in d.tables[0]._tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        lab = nf(txt(tcs[0])).strip()
        if lab.startswith("Thời gian giám định"):
            cell_set(tcs[-1], "Từ ngày 18/11/2026")
        elif lab.startswith("Quy trình thực hiện"):
            cell_set(tcs[-1], "QUATEST 3 3030:2025, N2.TC.N.06")
        elif lab.startswith("Thiết bị sử dụng"):
            cell_set(tcs[-1], EQUIP)
    res = next(t for t in d.tables if t.rows[0].cells[0].text.strip().lower() == "stt")
    rows = {r.name.lower(): r for r in nt["rows"]}
    used = set()
    for tr in res._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        name = nf(txt(tcs[1])).lower()
        if name.strip() == "ph":
            unhl(tr)                                          # form tô vàng "Đo tại hiện trường" — đúng theo BBLM
            continue
        key = next(v for k, v in KEY if k in name)
        hit = [n for n in rows if key in n]
        if len(hit) != 1:
            raise SystemExit(f"[DỪNG] '{name}' ghép {len(hit)} dòng KQTN")
        used.add(hit[0])
        r = rows[hit[0]]
        v, loq = value(r)
        set_result(tcs[4], v, loq=loq)
        cell_set(tcs[3], r.method)
    for t in d.tables:                                    # ký hiệu ghi chú form "(2) ..." -> "(2)"
        if t.rows[0].cells[0].text.strip().startswith("Ghi chú"):
            for p in t._tbl.iter(qn("w:p")):
                if "..." in txt(p):
                    replace_span(p, r"\s*\.\.\.", "")
    miss = set(rows) - used
    if miss:
        raise SystemExit(f"[DỪNG] KQTN có mà form không có: {miss}")
    os.makedirs(os.path.dirname(OUT_TB), exist_ok=True)
    d.save(OUT_TB)
    print("[OK] TBKQ", OUT_TB)


def bckq():
    d = docx.Document(FORM_BC)
    for tr in d.tables[0]._tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if nf(txt(tcs[0])).strip().startswith("Thiết bị sử dụng"):
            cell_set(tcs[-1], EQUIP)
    for t in d.tables:
        for tr in t._tbl.findall(qn("w:tr")):
            tcs = tr.findall(qn("w:tc"))
            if len(tcs) == 2 and nf(txt(tcs[0])).strip() == "Thiết bị sử dụng":
                cell_set(tcs[1], "Hanna HI 98190")
    for p in list(d.element.body.iter(qn("w:p"))):
        t = nf(txt(p)).strip()
        if t.startswith("- KQTN mẫu NT"):
            para_set(p, "- KQTN mẫu NT: xem tại phiếu KQTN số MTTN26022370.01")
            import copy
            q = copy.deepcopy(p); para_set(q, "- KQTN mẫu QC: xem tại phiếu KQTN số MTTN26022370.02"); p.addnext(q)
        elif t.startswith("Phiếu KQTN số"):
            para_set(p, f"Phiếu KQTN số MTTN26022370 (.01, .02) ngày {KQ_DATE}")
        elif t.startswith("Ngày yêu cầu cấp KQTN"):
            para_set(p, f"Ngày yêu cầu cấp KQTN: {KQ_DATE}")
        elif t.startswith("Ngày nhận KQTN"):
            para_set(p, f"Ngày nhận KQTN: {KQ_DATE}")
        elif t.startswith("Ngày kết thúc hồ sơ thực tế"):
            para_set(p, f"Ngày kết thúc hồ sơ thực tế: {TODAY}")
        elif t.startswith("Ngày báo cáo"):
            replace_span(p, r"\d{2}/\d{2}/\d{4}", TODAY)
            unhl(p)
    os.makedirs(os.path.dirname(OUT_BC), exist_ok=True)
    d.save(OUT_BC)
    print("[OK] BCKQ", OUT_BC)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    k = kqtn()
    tbkq(k["NT"])
    bckq()
    if a.pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        cfg = dict(code6="142840", client_vn="Chi nhánh Công ty Cổ phần Sữa Quốc tế LOF – Nhà máy Sữa LOF Bình Dương",
                   address_vn="Lô C-13A-CN, đường N16, khu công nghiệp Bàu Bàng mở rộng, xã Long Hòa, Thành phố Hồ Chí Minh",
                   reg_date="09/11/2026", dates=["18/11/2026"], time_bckq="Ngày 18/11/2026 từ 09:50 đến 10:20",
                   site_vn="Nhà máy Sữa LOF Bình Dương", scope_vn="Lấy mẫu, giám định chất lượng nước thải",
                   procedure="QUATEST 3 3030:2025, N2.TC.N.06", equip=[], executor="Minh", cert_date=KQ_DATE)
        PDFExporter(make_dossier(cfg, None, None, False)).export_files([OUT_TB, OUT_BC])
    from Core.Tools.qa_check import check_single_docx
    for p in (OUT_TB, OUT_BC):
        r = check_single_docx(p, code=CODE)
        print(r.get("status"), os.path.basename(p), [i for i in r.get("issues", [])][:8])
