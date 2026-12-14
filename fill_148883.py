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
- 02/12/2026: "với những kết quả không đạt thì tách ra làm một file mới, còn file nào đạt thì thành 1 file mới …
  form vẫn giữ y nguyên"; mức phân nhóm (không hồ sơ Intermix nào ghi mức): "kết quả dưới 10^4 thì xếp vào đạt",
  "phát hiện dưới 10^4 thì là đạt" (áp cho mọi chỉ tiêu); "Merge main, theo form mới" (header TBKQ bỏ ngày, nền
  BM201.06, tên PDF Odoo).
  -> /1 đạt: 1, 4, 7, 11, 15, 17; /2 không đạt: 14 vị trí còn lại. Ký hiệu vị trí giữ như cũ (cách tách của 139367
  /1.1, /1.2); TBKQ không ghi chữ đạt / không đạt, không in đậm (form giữ nguyên). "< 10^3" không phải số phát hiện.

- 02/12/2026 (chiều): "làm thêm bản tiếng anh … cũng chia ra 2 bản đạt và không đạt" (thay "bản tiếng việt thôi" 01/12).
- 03/12/2026: "cập nhật và làm lại hồ sơ 148883 lại form cũ đi" -> nền BM201.05, header "Số: … - Ngày …" (thay "theo
  form mới" 02/12). Bản người dùng lưu trên Z 03/12 16:30 (Input/148883/_Z_03-12) đổi ngày PYC và ngày giám định
  thành 03/12/2026 — lệch BBLM / BCKQ / KQTN -> hỏi, người dùng chốt: "Ghi đè, 19/11 và 23/11".
- 07/12/2026: "Dựng lại form mới" (thay "form cũ" 03/12) -> header chỉ "Số: <số>", nền BM201.06, tên PDF Odoo.

Chạy: python fill_148883.py [--en | --chi-en] [--pdf]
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
INPUT_DIR = os.environ.get("LAMKQ_INPUT_148883") or os.path.join(ROOT, "Input", CODE6)
FORM_DIR = os.path.join(INPUT_DIR, "Q326D139367  - TBKQ")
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


LIMIT = 10 ** 4               # người dùng 02/12/2026: dưới 10^4 là đạt


def cfu(value):
    """'9,1 x 10^7' -> 9,1e7; '< …' (không phát hiện) -> 0."""
    if value.startswith("<"):
        return 0.0
    m = re.fullmatch(r"([\d,]+) x 10\^(\d+)", value)
    return float(m.group(1).replace(",", ".")) * 10 ** int(m.group(2))


PASS = [n for n, v in RESULTS.items() if all(cfu(x) < LIMIT for x in v)]
FAIL = [n for n in RESULTS if n not in PASS]
GROUPS = ((1, "vsbm dat", PASS), (2, "vsbm khong dat", FAIL))


def fill_locations(tbl, en, group):
    """Cột trái rồi cột phải như form; thừa hàng thì xóa, giữ ký hiệu vị trí gốc."""
    data = tbl.findall(qn("w:tr"))[1:11]
    n_rows = -(-len(group) // 2)
    for tr in data[n_rows:]:
        tbl.remove(tr)
    for i, tr in enumerate(data[:n_rows]):
        tcs = tr.findall(qn("w:tc"))
        for k, j in enumerate((i, i + n_rows)):
            n = group[j] if j < len(group) else None
            set_value(tcs[2 * k], LOCS[n - 1][1 if en else 0] if n else "-")
            set_value(tcs[2 * k + 1], str(n) if n else "")


def fill_results(tbl, en, group):
    rows = tbl.findall(qn("w:tr"))[2:]
    assert len(rows) == 20, len(rows)
    for tr in rows[len(group):]:
        tbl.remove(tr)
    for n, tr in zip(group, rows):
        tcs = tr.findall(qn("w:tc"))
        set_value(tcs[0], str(n))
        for c, v in enumerate(RESULTS[n], 1):
            set_value(tcs[c], v, en)


def drop_unused_notes(tbl, group):
    """Bỏ ghi chú '< 10²' (không dùng) và '< 10³' khi nhóm không có kết quả này (như 139367 /1.1)."""
    has3 = any("< 10^3" in RESULTS[n] for n in group)
    for tr in tbl.findall(qn("w:tr")):
        s = txt(tr)
        if "(10-1, 10-2)" in s or ("(10-2, 10-3)" in s and not has3):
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


def keep_tail(tbl):
    """2 dòng cuối bảng kết quả + đoạn ngăn + Ghi chú cùng trang (AGENTS mục 3)."""
    ps = [p for tr in tbl.findall(qn("w:tr"))[-2:] for p in tr.iter(qn("w:p"))]
    gap = tbl.getnext()
    if gap is not None and gap.tag == qn("w:p") and not txt(gap).strip():
        ps.append(gap)
    for p in ps:
        ppr = p.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr"); p.insert(0, ppr)
        if ppr.find(qn("w:keepNext")) is None:
            ppr.insert(1 if ppr.find(qn("w:pStyle")) is not None else 0, OxmlElement("w:keepNext"))


def fill_tbkq(en, sub, label, group):
    lang = "en" if en else "vn"
    src = os.path.join(FORM_DIR, f"139367 - TBKQ - 1 - 2 - {lang}.docx")
    dst = os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - {'en' if en else 'viet'} - {sub} - {label} - {CODE}.docx")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    from Core.Models import issue_date
    doc = docx.Document(src)
    log = []
    replace_all(doc, {
        "Q326D139367/1.2/E": f"{CODE}/{sub}/E",
        "Q326D139367/1.2": f"{CODE}/{sub}",
        "Q326D139367": CODE,
        "13/11/2026": issue_date(),             # header form mới bỏ ngày ngay dưới (new_form_headers)
        "02/11/2026": REG_DATE,
        ("From 04/11/2026" if en else "Từ 04/11/2026"): ("From " if en else "Từ ngày ") + SAMPLE_DATE,
        "QUATEST3 3030:2025, N2.TC.09": "QUATEST 3 3030:2025, N2.TC.09",
        "Vinh Loc ward": "Vinh Loc commune",      # xã Vĩnh Lộc — người dùng 02/12/2026: "Sửa commune" (chỉ bản EN)
    }, log)
    from Core.Styling.elements import new_form_headers
    log.append(f"header form mới BM201.06 (07/12/2026): {new_form_headers(doc)}")
    for sec in doc.sections[1:]:
        log.append(f"footer phụ lục: {page_fields(sec.footer._element, True)} trường số trang")
    fill_locations(doc.tables[1]._tbl, en, group)
    fill_results(doc.tables[2]._tbl, en, group)
    drop_unused_notes(doc.tables[3]._tbl, group)
    tidy_result(doc.tables[2]._tbl)
    keep_tail(doc.tables[2]._tbl)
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


def export_pdf(docs):
    from Core.Exporters.pdf_exporter import PDFExporter
    from Core.Models import ClientInfo, Dossier, PersonnelInfo, issue_date
    d = Dossier(code=CODE, cert_date=issue_date(), sample_date=SAMPLE_DATE, reg_date=REG_DATE, dossier_type="cleanroom",
                client=ClientInfo(name_vn="Công ty Liên doanh Bột quốc tế", address_vn="Lô C30a/I, đường 2G"),
                personnel=PersonnelInfo(executor="Tuấn"), input_dir=INPUT_DIR, output_dir="", network_dir="")
    PDFExporter(d).export_files(docs)


def main():
    print("Đạt:", PASS, "| Không đạt:", FAIL)
    assert sorted(PASS + FAIL) == list(range(1, 21))
    langs = [True] if "--chi-en" in sys.argv else [False] + ([True] if "--en" in sys.argv else [])
    docs = [fill_tbkq(en, *g) for en in langs for g in GROUPS]
    if "--pdf" in sys.argv:
        export_pdf(docs)


if __name__ == "__main__":
    main()
