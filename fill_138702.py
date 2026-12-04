# -*- coding: utf-8 -*-
r"""
Q326D138702 — Công ty Cổ phần Acecook Việt Nam — nước thải sau xử lý (/1, 138702-NT) + nước sinh hoạt (/2, 138702-NSH).
KQTN MTTN26021839.01 (NSH), .02 (NT), .03 (QC) ngày 25/11/2026 (lấy / nhận mẫu 13/11/2026).

Nguồn (Z `0.VIMCERTS078\Q326D138702 - ACECOOK VIET NAM - NT + NC` -> Input\138702, chỉ đọc):
  - BBLM nước thải `THUC HIEN\0.  BBLM - NUOC THAI .pdf` (Q326D138702/1, 13/11/2026, 09:55 – 10:05, chỉ định ông Đặng Tấn
    Nghĩa, N2.TC.N.02; N2.TC.N.06, Mettler Seven2Go S2), BBLM NSH `0.  BBLM - NSH .pdf`; PYC thử nghiệm MTTN26021839 (nhận
    11/11/2026, dự kiến trả 21/11/2026) — không ghi quy chuẩn / cột mức nước thải.
  - Form người dùng 18/11/2026 trong `THUC HIEN\`: `3. TBKQ - 1 - nuoc thai`, `3. TBKQ - 2 - nuoc cap`, `2. BCKQ`.

Cách làm: TBKQ điền bằng `python fill_form_nhieu.py 138702` (chỉ điền KQ + phương pháp, AGENTS mục 13); script này điền
BCKQ (form người dùng): ngày KQTN, ngày nhận KQTN, ngày kết thúc hồ sơ = ngày dựng, Đánh giá theo TBKQ.

Suy luận của AI (cần người dùng xác nhận):
  1. Nước thải /1: người dùng 26/11/2026 "cột B, đánh giá luôn giúp tôi" -> mức C cột B QCVN 40:2011/BTNMT (Kq = Kf = 1,
     Cmax = C — AI giả định, KH không cho Kq / Kf): pH 5,5 – 9, TSS 100, BOD₅ 50, COD 150, amoni 10, tổng nitơ 40, tổng
     phốt pho 6 mg/L, coliform 5 000 MPN/100 mL; dầu mỡ động thực vật QCVN 40 không quy định -> "-". Không đạt: pH, amoni.
  2. NSH /2: quy trình N2.TC.N.01 (AGENTS 8C); clo dư tự do < 0,1 ngoài khoảng 0,2 – 1,0 -> không đạt; P. aeruginosa
     8,0 × 10⁰ CFU/100 mL -> không đạt.

Chạy:  python fill_form_nhieu.py 138702 && python fill_138702.py [--pdf]
"""
import argparse
import datetime
import os
import re
import sys

import docx
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                              # noqa: E402
from form_144954 import replace_span, para_set, unhl      # noqa: E402

IN = os.path.join(WS, "Input", "138702")
CODE = "Q326D138702"
KQ_DATE = "25/11/2026"
TODAY = datetime.date.today().strftime("%d/%m/%Y")
DOT = r"…+/…+/2026"

CONFIG = dict(                                           # cho PDFExporter (make_dossier) của fill_form_nhieu --pdf
    code6="138702", client_vn="Công ty Cổ phần Acecook Việt Nam",
    address_vn="Lô số II-3, đường số 11, nhóm CN II, Khu công nghiệp Tân Bình, phường Tây Thạnh, Thành phố Hồ Chí Minh",
    reg_date="29/10/2026", dates=["13/11/2026"], time_bckq="Ngày 13/11/2026 từ 09:00 đến 10:05",
    site_vn="Công ty Cổ phần Acecook Việt Nam", scope_vn="Lấy mẫu và giám định chất lượng nước thải và nước sinh hoạt",
    procedure="QUATEST 3 3030:2025, N2.TC.N.01, N2.TC.N.06", equip=["mettler_s2"], executor="Nghĩa",
)


NOTE_NT = ("[GHI CHÚ SOÁT — XÓA ĐOẠN NÀY TRƯỚC KHI BAN HÀNH] Cột mức và Đánh giá nước thải đang để trống chờ người dùng "
           "chốt: KQTN MTTN26021839.02 không ghi cột A/B, Kq, Kf. Tham khảo QCVN 40:2011/BTNMT (Kq = Kf = 1): "
           "cột B — pH 9,41, amoni 13,2 mg/L không đạt; cột A — thêm tổng nitơ 32,6 mg/L, tổng phốt pho 4,33 mg/L, "
           "coliform 4,9 × 10³ MPN/100 mL không đạt. Đoạn này độc lập, xóa không ảnh hưởng form.")


LIM_B = [("ph", "5,5 – 9"), ("lơ lửng", "100"), ("sinh hoá", "50"), ("sinh hóa", "50"), ("oxy hóa học", "150"),
         ("amoni", "10"), ("tổng nitơ", "40"), ("dầu mỡ động", "-"), ("phốt pho", "6"), ("coliform", "5 000")]
STD_B = "QCVN 40:2011/BTNMT, cột B"


def nt_limits():
    """/1 nước thải: điền cột mức C cột B QCVN 40:2011/BTNMT + Đánh giá; bỏ đoạn [GHI CHÚ SOÁT] (người dùng 26/11/2026)."""
    from docx.oxml import OxmlElement
    from form_144954 import cell_set
    from fill_form_nuoc import lim_ok
    path = os.path.join(IN, "TBKQ", f"TBKQ - viet - 1 - nuoc thai - {CODE}.docx")
    d = docx.Document(path)
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("STT", "Stt"))
    fails = []
    for tr in rt._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        name = txt(tcs[1]).strip()
        lim = next(v for k, v in LIM_B if (name.lower() == k if k == "ph" else k in name.lower()))
        cell_set(tcs[5], lim)
        val = txt(tcs[4]).strip()
        if lim != "-" and not lim_ok(val, lim):
            fails.append(name)
            for r in tcs[4].iter(qn("w:r")):                 # giá trị không đạt in đậm (AGENTS mục 3)
                rp = r.find(qn("w:rPr"))
                if rp is None:
                    rp = OxmlElement("w:rPr"); r.insert(0, rp)
                if rp.find(qn("w:b")) is None:
                    rp.insert(0, OxmlElement("w:b"))
    short = {"pH": "pH", "Amoni(tính theo Nitơ)": "amoni"}
    fl = ", ".join(short.get(f, f) for f in fails) or "-"
    for p in d.element.body.iter(qn("w:p")):
        t = txt(p).strip()
        if t.startswith("[GHI CHÚ SOÁT"):
            p.getparent().remove(p)
        elif "………" in t and t.startswith("(1)") or t.startswith("Giá trị giới hạn cho phép theo"):
            replace_span(p, "………", STD_B + "."); unhl(p)
        elif t.startswith("So sánh kết quả") and "………" in t:
            replace_span(p, "………", STD_B); unhl(p)
        elif t.startswith("+ Thông số không đạt"):
            para_set(p, f"+ Thông số không đạt: {fl}")
        elif t.startswith("+ Thông số đạt"):
            para_set(p, "+ Thông số đạt: " + ("các thông số còn lại" if fails else "tất cả các thông số"))
    for tbl in d.tables:                                     # ô ghi chú (1) nằm trong bảng Ghi chú
        for tc in tbl._tbl.iter(qn("w:tc")):
            if txt(tc).strip().startswith("Giá trị giới hạn cho phép theo") and "………" in txt(tc):
                for p in tc.findall(qn("w:p")):
                    replace_span(p, "………", STD_B + "."); unhl(p)
    d.save(path)
    print("[OK] /1 mức cột B; không đạt:", fl)
    return fl


def note_nt():
    """Người dùng 25/11/2026: "tạm thời để trống đi, tô vàng và mention 1 đoạn nhỏ ở dưới … có thể xóa được" -> thêm
    một đoạn riêng (tô vàng) cuối /1, dưới đường kết thúc; không đổi đoạn nào khác của form."""
    from docx.oxml import OxmlElement
    from form_144954 import hl
    path = os.path.join(IN, "TBKQ", f"TBKQ - viet - 1 - nuoc thai - {CODE}.docx")
    d = docx.Document(path)
    if any(NOTE_NT[:20] in p.text for p in d.paragraphs):
        return path
    anchor = d.element.body.findall(qn("w:p"))[-1]           # sau đoạn chứa đường kết thúc: nằm dưới đường kẻ
    p = OxmlElement("w:p"); ppr = OxmlElement("w:pPr"); jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "both")
    sp = OxmlElement("w:spacing"); sp.set(qn("w:before"), "60"); sp.set(qn("w:after"), "0")
    ppr.append(sp); ppr.append(jc); p.append(ppr)
    r = OxmlElement("w:r"); rp = OxmlElement("w:rPr"); i_ = OxmlElement("w:i"); rp.append(i_)
    for tag in ("w:sz", "w:szCs"):
        e = OxmlElement(tag); e.set(qn("w:val"), "22"); rp.append(e)
    r.append(rp); t = OxmlElement("w:t"); t.text = NOTE_NT
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); r.append(t); p.append(r)
    hl(r)
    anchor.addnext(p)
    d.save(path)
    print("[OK] ghi chú soát /1")
    return path


def bckq():
    d = docx.Document(os.path.join(IN, "THUC HIEN", f"2. BCKQ - {CODE}.docx"))
    for p in d.element.body.iter(qn("w:p")):
        t = __import__("unicodedata").normalize("NFC", txt(p)).strip()      # form có chữ tổ hợp (NFD)
        if t.startswith("Phiếu KQTN số"):
            replace_span(p, DOT, KQ_DATE); unhl(p)
        elif t.startswith("Ngày nhận KQTN"):
            replace_span(p, DOT, KQ_DATE); unhl(p)
        elif t.startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            replace_span(p, DOT, TODAY); unhl(p)
        elif t.startswith(("- KQTN mẫu", "Ngày gửi mẫu")):      # đã khớp KQTN -> gỡ tô vàng của form
            unhl(p)
        elif t.startswith("Đánh giá"):
            para_set(p, "Đánh giá: Mẫu 138702-NSH so với QCVN 01-1:2024/BYT: thông số không đạt: clo dư tự do, "
                        "Pseudomonas aeruginosa; các thông số còn lại đạt. Mẫu 138702-NT so với QCVN 40:2011/BTNMT, "
                        f"cột B: thông số không đạt: {FL}; các thông số còn lại đạt (dầu mỡ động thực vật không có mức).")
    from nuoc_common import chi_tieu_text
    rows = {1: None, 2: None}
    for n, loai in ((1, "nuoc thai"), (2, "nuoc cap")):
        t = docx.Document(os.path.join(IN, "TBKQ", f"TBKQ - viet - {n} - {loai} - {CODE}.docx"))
        rows[n] = txt(t.tables[1]._tbl.findall(qn("w:tr"))[1].findall(qn("w:tc"))[2]).strip()
    for tr in d.tables[1]._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        ky = txt(tcs[1]).strip()
        n = 1 if ky.endswith("NT") else 2 if ky.endswith("NSH") else None
        if n:
            from form_144954 import cell_set
            cell_set(tcs[2], rows[n])
    os.makedirs(os.path.join(IN, "ThucHien"), exist_ok=True)
    out = os.path.join(IN, "ThucHien", f"BCKQ - nuoc - {CODE}.docx")
    d.save(out)
    print("[OK] BCKQ", out)
    return out


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    FL = nt_limits()
    out = bckq()
    if a.pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        tb = [os.path.join(IN, "TBKQ", f) for f in sorted(os.listdir(os.path.join(IN, "TBKQ"))) if f.endswith(".docx")]
        PDFExporter(make_dossier(dict(CONFIG, cert_date=KQ_DATE), None, None, False)).export_files(tb + [out])
    from Core.Tools.qa_check import check_single_docx
    r = check_single_docx(out, code=CODE)
    print(r.get("status"), [i for i in r.get("issues", []) if "Placeholder" not in i and "Yellow" not in i])
