# -*- coding: utf-8 -*-
"""Hồ sơ Q326D148883 — Công ty Liên doanh Bột quốc tế (Intermix) — vi sinh bề mặt (swab), 20 vị trí.

Nguồn
- Form: thư mục `Q326D139367  - TBKQ\\139367 - TBKQ - 1 - 2 - vn/en.docx` (chứng thư cùng khách, cùng bộ
  vị trí, cùng 5 chỉ tiêu) — mục 13: thư mục mang mã hồ sơ khác là form.
- BBLM scan `4. E.doc\\148883 BBLM.pdf` (1 trang): ngày 23/11/2026, PYC Q326D148883 ngày 19/11/2026,
  20 vị trí 1a,1b -> 20a,20b, giờ 07:45 - 09:00, người thực hiện Tuấn; ghi "không chụp ảnh vị trí lấy mẫu".
  Dòng 6 in sẵn "ngày 04/11/2026" (sót của BBLM 139367) — theo đầu BBLM, KQTN, BCKQ người dùng: 23/11/2026.
- BCKQ người dùng: `Q326D148883  - thuc hien\\BCKQ - 148883.docx` (đã hoàn chỉnh — giữ nguyên, không ghi đè).
- KQTN `KQ-Q326D148883-VSTN26030910.pdf` ngày 01/12/2026: .01 -> .20 = VSBM 1 -> 20, .21 = blank (< 10).
  Đơn vị CFU/mẫu (~ 100 cm² -> CFU/ 100 cm²).

Quyết định của người dùng
- 01/12/2026: "kiểm tra hồ sơ 144267, 148883 xem có KQTN hay đã dựng hồ sơ chưa, nếu chưa có thì làm giúp tôi".
- 01/12/2026: BBLM dòng 6 "04/11/2026" in nhầm, đúng là 23/11/2026; "làm bản tiếng việt thôi";
  EN "Additive sifting line 3" oke (chỉ dùng khi chạy --en).

Chạy: python fill_148883.py [--en]
"""
import copy
import os
import re
import sys

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding="utf-8")
ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)
from fill_138845 import txt, replace_all, page_fields  # noqa: E402

CODE6 = "148883"
CODE = "Q326D148883"
INPUT_DIR = os.path.join(ROOT, "Input", CODE6)
FORM_DIR = os.path.join(INPUT_DIR, "Q326D139367  - TBKQ")
CERT_DATE = "01/12/2026"   # ngày KQTN
REG_DATE = "19/11/2026"
SAMPLE_DATE = "23/11/2026"

LOCS = [
    ("Rây sàng 1 line 2", "Sifting 1 line 2"),
    ("Bồn trộn line 3", "Mixing tank line 3"),
    ("Rây phụ gia line 3", "Additive sifting line 3"),
    ("Rây phụ gia line 1", "Additive sifting line 1"),
    ("Rây đường line 1", "Sugar sifting line 1"),
    ("Rây sàng 2 line 2", "Sifting 2 line 2"),
    ("Bồn chứa máy đóng gói 1", "Tank of packing machine 1"),
    ("Bồn chứa máy đóng gói 3", "Tank of packing machine 3"),
    ("Bồn chứa máy đóng gói 4", "Tank of packing machine 4"),
    ("Máy đóng gói 4", "Packing machine 4"),
    ("Máy đóng gói 5", "Packing machine 5"),
    ("Bồn chứa máy đóng gói 5", "Tank of packing machine 5"),
    ("Máy đóng gói 6", "Packing machine 6"),
    ("Bồn chứa máy đóng gói 6", "Tank of packing machine 6"),
    ("Máy đóng gói 7", "Packing machine 7"),
    ("Bồn chứa máy đóng gói 7", "Tank of packing machine 7"),
    ("Bồn chứa máy đóng gói 8", "Tank of packing machine 8"),
    ("Máy trộn cối nhỏ 2", "Small mixing mill 2"),
    ("Đồ bảo hộ lao động nam", "Male protective clothing"),
    ("Đồ bảo hộ lao động nữ", "Female protective clothing"),
]

L = "< 10"
# Thứ tự cột form: TSVSVHK | nấm men | nấm mốc | E. coli | Coliforms — ghi như KQTN VSTN26030910
RESULTS = {
    1: (L, L, L, L, L),
    2: ("9,1 x 10^7", L, L, L, L),
    3: ("1,5 x 10^9", L, L, L, "< 10^3"),
    4: ("5,0 x 10^1", L, L, L, "3,0 x 10^1"),
    5: ("7,8 x 10^7", L, L, L, "< 10^3"),
    6: ("4,9 x 10^7", L, L, L, L),
    7: ("8,2 x 10^3", L, L, L, L),
    8: ("1,1 x 10^4", L, L, L, L),
    9: ("5,5 x 10^5", L, L, L, L),
    10: ("8,2 x 10^8", L, L, L, L),
    11: ("3,1 x 10^3", L, L, L, L),
    12: ("8,3 x 10^7", L, L, L, L),
    13: ("5,6 x 10^8", L, L, L, L),
    14: ("4,0 x 10^4", L, L, L, L),
    15: (L, L, L, L, L),
    16: ("7,6 x 10^7", L, L, L, L),
    17: ("8,2 x 10^2", L, L, L, L),
    18: ("9,6 x 10^7", "2,8 x 10^2", L, L, L),
    19: ("4,3 x 10^8", "9,0 x 10^1", L, L, L),
    20: ("7,9 x 10^7", "9,7 x 10^2", L, L, "9,1 x 10^4"),
}


def _run(rpr, text, sup=False):
    r = OxmlElement("w:r")
    rp = copy.deepcopy(rpr) if rpr is not None else OxmlElement("w:rPr")
    for v in rp.findall(qn("w:vertAlign")) + rp.findall(qn("w:highlight")):
        rp.remove(v)
    if sup:
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "superscript")
        rp.append(va)
    if len(rp):
        r.append(rp)
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    return r


def set_value(tc, value, en=False):
    """Ghi '9,1 x 10^7' -> '9,1 x 10' + chỉ số trên '7'; giữ rPr run đầu (bỏ superscript)."""
    if en:
        value = value.replace(",", ".")
    p = tc.findall(qn("w:p"))[0]
    for extra in tc.findall(qn("w:p"))[1:]:
        tc.remove(extra)
    runs = p.findall(qn("w:r"))
    rpr = next((r.find(qn("w:rPr")) for r in runs if r.find(qn("w:rPr")) is not None
                and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is None), None)
    for r in runs:
        p.remove(r)
    m = re.fullmatch(r"(.*10)\^(\d+)", value)
    if m:
        p.append(_run(rpr, m.group(1)))
        p.append(_run(rpr, m.group(2), sup=True))
    else:
        p.append(_run(rpr, value))


def fill_locations(tbl, en):
    rows = tbl.findall(qn("w:tr"))
    data = rows[1:11]
    assert len(data) == 10, len(rows)
    for i, tr in enumerate(data):
        tcs = tr.findall(qn("w:tc"))
        for k, idx in enumerate((i, i + 10)):
            name = LOCS[idx][1 if en else 0]
            set_value(tcs[2 * k], name)
            set_value(tcs[2 * k + 1], str(idx + 1))


def fill_results(tbl, en):
    rows = tbl.findall(qn("w:tr"))[2:]
    assert len(rows) == 20, len(rows)
    for n, tr in enumerate(rows, 1):
        tcs = tr.findall(qn("w:tc"))
        set_value(tcs[0], str(n))
        for c, v in enumerate(RESULTS[n], 1):
            set_value(tcs[c], v, en)


def drop_unused_notes(tbl):
    """Bỏ dòng ghi chú '< 10²' — KQTN không có kết quả này."""
    for tr in tbl.findall(qn("w:tr")):
        s = txt(tr)
        if ("< 102 " in s or "< 102" in s.replace("”", " ")) and "(10-1, 10-2)" in s:
            tbl.remove(tr)


def tidy_result(tbl):
    """Bảng kết quả 13pt (mục 3); đoạn ngăn bảng kết quả / Ghi chú 1pt exact (mục 15)."""
    for sz in list(tbl.iter(qn("w:sz"))) + list(tbl.iter(qn("w:szCs"))):
        if sz.getparent().tag == qn("w:rPr"):
            sz.set(qn("w:val"), "26")
    for r in tbl.iter(qn("w:r")):                  # run không ghi sz -> đặt 13pt
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr"); r.insert(0, rpr)
        if rpr.find(qn("w:sz")) is None:
            sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "26"); rpr.append(sz)
    gap = tbl.getnext()
    if gap is not None and gap.tag == qn("w:p") and not txt(gap).strip():
        ppr = gap.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr"); gap.insert(0, ppr)
        for s in ppr.findall(qn("w:spacing")):
            ppr.remove(s)
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:before"), "0"); sp.set(qn("w:after"), "0")
        sp.set(qn("w:line"), "20"); sp.set(qn("w:lineRule"), "exact")
        ppr.append(sp)


def fill_tbkq(en):
    lang = "en" if en else "vn"
    src = os.path.join(FORM_DIR, f"139367 - TBKQ - 1 - 2 - {lang}.docx")
    dst = os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - {'en' if en else 'viet'} - vsbm - {CODE}.docx")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    doc = docx.Document(src)
    log = []
    replace_all(doc, {
        "Q326D139367/1.2/E": CODE + "/E",
        "Q326D139367/1.2": CODE,
        "Q326D139367": CODE,
        "13/11/2026": CERT_DATE,
        "02/11/2026": REG_DATE,
        ("From 04/11/2026" if en else "Từ 04/11/2026"): ("From " if en else "Từ ngày ") + SAMPLE_DATE,
        "QUATEST3 3030:2025, N2.TC.09": "QUATEST 3 3030:2025, N2.TC.09",
    }, log)
    for sec in doc.sections[1:]:
        log.append(f"footer phụ lục: {page_fields(sec.footer._element, True)} trường số trang")
    fill_locations(doc.tables[1]._tbl, en)
    fill_results(doc.tables[2]._tbl, en)
    drop_unused_notes(doc.tables[3]._tbl)
    tidy_result(doc.tables[2]._tbl)
    for el in list(doc.element.body.iter(qn("w:r"))):     # đường kết thúc: dựng lại bằng Core (mục 5)
        if "thinThick" in el.xml or ("<w:pict" in el.xml and "line" in el.xml):
            el.getparent().remove(el)
    from Core.Styling.elements import add_document_ending_line
    add_document_ending_line(doc)
    from Core.Builders.tag_context import style_note_tables
    style_note_tables(doc)
    doc.save(dst)
    print(f"[fill_148883] {os.path.basename(dst)}\n  " + "\n  ".join(log))
    return dst


def main():
    fill_tbkq(False)          # chỉ tiếng Việt (người dùng 01/12/2026)
    if "--en" in sys.argv:
        fill_tbkq(True)


if __name__ == "__main__":
    main()
