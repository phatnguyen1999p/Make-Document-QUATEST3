# -*- coding: utf-8 -*-
"""
Q326D125256 — Công ty TNHH Một thành viên Dược Sài Gòn — phòng LAF (GMP C) + phòng đặt LAF (GMP D). ĐIỀN KQTN VÀO
BẢN TRÊN Z (dựng 20/11/2026 trên máy khác, `build_125256.py` không có trên máy N2-VietNH / git) — chỉ điền ô `………`,
không sửa form (người dùng 23/11/2026, hồ sơ 137792: "chỉ cần điền KQTN vào theo mẫu … đừng sửa form").

KQTN (Z `TBKQ\\Edoc`, chép về 25/11/2026), ngày 25/11/2026, nhận mẫu 16/11/2026, thử nghiệm 16 – 23/11/2026,
tổng số vi sinh vật hiếu khí, ISO 4833-1:2013/Amd 1:2022:
  - VSTN26028504.01 – .10: mẫu "BM1" – "BM10", đĩa Rodac (đĩa tiếp xúc), CFU/Đĩa.
  - VSTN26030547.01 – .11: mẫu "Vi sinh không khí", đĩa thạch (đặt đĩa), CFU/mẫu — phiếu không ghi ký hiệu vị trí.

Quyết định của người dùng (25/11/2026): (1) "đúng", (2) "oke", (3) "ghi ngày trên BBLM" -> ngày gửi mẫu = ngày BBLM
16/11/2026 (trùng giá trị đã điền).

Suy luận của AI (người dùng đã đồng ý 25/11/2026):
  (1) BMn = vị trí n của bảng vi sinh (1 – 5 Phòng LAF, 6 – 10 Phòng đặt LAF).
  (2) Đặt đĩa: phiếu .01 – .10 = vị trí 1 – 10 theo thứ tự số phiếu; .11 = mẫu blank (form ghi 10 đĩa đặt).
  (3) Ngày gửi mẫu tạm = ngày nhận mẫu trên KQTN 16/11/2026 (không có biên bản gửi mẫu — AGENTS mục 13);
      ngày nhận KQTN = 25/11/2026 (ngày KQTN, file đưa lên Z 25/11).

Chạy:  python fill_125256.py [--pdf]   (làm trên Input/125256 = bản chép từ Z)
Chép Z: robocopy ThucHien / TBKQ / pdf rồi `python Core/Tools/ai_files.py ghi 125256`.
"""
import argparse
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_dong_bo_Z"))

import docx
from docx.oxml.ns import qn

from fill_138845 import txt, set_cell, set_hl, replace_in_paragraph, PH

CODE, CODE6 = "Q326D125256", "125256"
KQTN_NGAY = "25/11/2026"
NGAY_GUI_MAU = "16/11/2026"          # ngày BBLM (người dùng 25/11/2026)
NGAY_NHAN_KQTN = "25/11/2026"
NGAY_YC_KQTN = "24/11/2026"          # đã có trong form
SO_TX = "VSTN26028504.01 – .10"       # đĩa tiếp xúc
SO_DD = "VSTN26030547.01 – .11"       # đặt đĩa (.11 blank)
BLANK = "< 1 CFU/ mẫu"

# vị trí: (đĩa tiếp xúc CFU/ đĩa, đặt đĩa CFU/4h) — ghi như KQTN (AGENTS mục 13)
RESULTS = {
    1: ("< 1", "< 1"), 2: ("< 1", "< 1"), 3: ("< 1", "< 1"), 4: ("< 1", "< 1"), 5: ("1,3 × 10¹", "< 1"),
    6: ("9,0 × 10⁰", "< 1"), 7: ("2,0 × 10⁰", "1,0 × 10⁰"), 8: ("3,2 × 10¹", "< 1"), 9: ("1,0 × 10⁰", "< 1"),
    10: ("< 1", "< 1"),
}
LIMITS = {"LAF": (25, 50), "DAT": (50, 100)}      # GMP C / D: (đĩa tiếp xúc, đặt đĩa) theo form
ROOM_OF = {n: ("LAF" if n <= 5 else "DAT") for n in RESULTS}

INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
TBKQ = os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - viet - phong sach - {CODE}.docx")
BCKQ = os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - 1 - phong sach - {CODE}.docx")


def num(v):
    """'1,3 × 10¹' -> 13; '< 1' -> 0."""
    if v.startswith("<"):
        return 0.0
    sup = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹", "0123456789")
    a, _, e = v.partition("× 10")
    return float(a.strip().replace(",", ".")) * 10 ** int(e.translate(sup) or 0)


def room_ok(room):
    lt, ld = LIMITS[room]
    return all(num(tx) <= lt and num(dd) <= ld for n, (tx, dd) in RESULTS.items() if ROOM_OF[n] == room)


def unbold(r):
    rpr = r.find(qn("w:rPr"))
    if rpr is not None:
        for b in rpr.findall(qn("w:b")) + rpr.findall(qn("w:bCs")) + rpr.findall(qn("w:i")) + rpr.findall(qn("w:iCs")):
            rpr.remove(b)


def set_ph_runs(p, values, styles=None):
    """Thay lần lượt từng run '………' trong đoạn bằng values[i]; bỏ tô vàng; styles[i] = 'bi' -> đậm nghiêng."""
    from docx.oxml import OxmlElement
    k = 0
    for r in p.iter(qn("w:r")):
        t = r.find(qn("w:t"))
        if t is None or not t.text or PH not in t.text or k >= len(values):
            continue
        t.text = t.text.replace(PH, values[k], 1)
        t.set(qn("xml:space"), "preserve")
        rpr = r.find(qn("w:rPr"))
        if rpr is not None:
            for h in rpr.findall(qn("w:highlight")):
                rpr.remove(h)
        if styles and styles[k] == "bi":
            if rpr is None:
                rpr = OxmlElement("w:rPr")
                r.insert(0, rpr)
            # 27/11/2026: run mẫu có sẵn <w:b w:val="0"/> -> "phù hợp" vi sinh không đậm nghiêng; đặt qua python-docx
            from docx.text.run import Run
            Run(r, p).bold = True
            Run(r, p).italic = True
        k += 1
    return k


def clear_hl(doc):
    roots = [doc.element.body] + [s.header._element for s in doc.sections] + \
            [s.first_page_header._element for s in doc.sections]
    for root in roots:
        for r in root.iter(qn("w:r")):
            rpr = r.find(qn("w:rPr"))
            if rpr is not None:
                for h in rpr.findall(qn("w:highlight")):
                    rpr.remove(h)


def fill_tbkq():
    d = docx.Document(TBKQ)
    log = []
    for s in d.sections:
        for hf in (s.header, s.first_page_header):
            for p in hf._element.iter(qn("w:p")):
                if PH in txt(p):
                    set_ph_runs(p, [KQTN_NGAY])
                    log.append("header ngày")
    n = 0
    for t in d.tables:
        if "Tổng số vi sinh vật hiếu khí" not in txt(t.rows[0]._tr):
            continue
        for row in t.rows[2:]:
            cells = list(dict.fromkeys(c._tc for c in row.cells))
            codes = [txt(c).strip() for c in cells]
            pos = next((int(c) for c in codes if c.isdigit()), None)
            if pos not in RESULTS or len(cells) < 3:
                continue
            for tc, v in zip(cells[-2:], RESULTS[pos]):
                set_cell(tc, v, False)
            n += 1
    log.append(f"dòng vi sinh: {n}")
    for p in d.element.body.iter(qn("w:p")):
        s = txt(p)
        if s.startswith("Kết quả mức độ nhiễm bẩn vi sinh vật") and PH in s:
            room = "LAF" if "“Phòng LAF”" in s else "DAT"
            set_ph_runs(p, ["phù hợp" if room_ok(room) else "không phù hợp"], ["bi"])
            log.append(f"đánh giá {room}: {'phù hợp' if room_ok(room) else 'KHÔNG phù hợp'}")
    clear_hl(d)
    d.save(TBKQ)
    print("[fill_125256] TBKQ: " + "; ".join(log))


def rng(vals, unit):
    vs = sorted(vals, key=num)
    return f"{vs[0]} {unit}" if vs[0] == vs[-1] else f"{vs[0]} – {vs[-1]} {unit}"


def fill_bckq():
    from Core.Tools.kqtn_late import tre_han_text
    d = docx.Document(BCKQ)
    tre = " ".join(tre_han_text(KQTN_NGAY, NGAY_GUI_MAU, NGAY_YC_KQTN, PH).split())   # bỏ tab: '[  ] có [X] không'
    tre = tre.replace("[ ] có", "[  ] có")
    log = [f"trễ hạn: {tre}"]
    for p in d.element.body.iter(qn("w:p")):
        s = txt(p)
        if s.startswith("- Kết quả lấy mẫu vi sinh vật") and PH in s:
            set_ph_runs(p, [f"{SO_TX} (đĩa tiếp xúc) và {SO_DD} (đặt đĩa; .11 mẫu blank: {BLANK})", KQTN_NGAY])
        elif s.startswith("- Gửi mẫu thử nghiệm") and PH in s:
            set_ph_runs(p, [NGAY_GUI_MAU, NGAY_NHAN_KQTN, tre])
    for t in d.tables:
        for row in t.rows:
            cells = list(dict.fromkeys(c._tc for c in row.cells))
            label = txt(cells[0]).strip()
            room = "LAF" if label == "“Phòng LAF”" else "DAT" if label == "“Phòng đặt LAF”" else None
            if not room:
                continue
            tx = [RESULTS[n][0] for n in RESULTS if ROOM_OF[n] == room]
            dd = [RESULTS[n][1] for n in RESULTS if ROOM_OF[n] == room]
            summary = f"đặt đĩa {rng(dd, 'CFU/4h')}, đĩa tiếp xúc {rng(tx, 'CFU/ đĩa')}"
            for p in cells[1].iter(qn("w:p")):
                if PH in txt(p):
                    replace_in_paragraph(p, PH, summary)           # '………' vắt qua nhiều run
            for p in cells[2].iter(qn("w:p")):
                if PH in txt(p):
                    replace_in_paragraph(p, PH, "Không" if room_ok(room) else "Vi sinh vật")
            log.append(f"{room}: {summary}")
    clear_hl(d)
    d.save(BCKQ)
    print("[fill_125256] BCKQ: " + "; ".join(log))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    fill_tbkq()
    fill_bckq()
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        from Core.Models import Dossier, ClientInfo, PersonnelInfo
        d = Dossier(code=CODE, cert_date=KQTN_NGAY, sample_date="16/11/2026", reg_date="05/10/2026",
                    dossier_type="cleanroom", client=ClientInfo(name_vn="Công ty TNHH Một thành viên Dược Sài Gòn"),
                    personnel=PersonnelInfo(executor="Phát"), input_dir=INPUT_DIR, output_dir="", network_dir="")
        PDFExporter(d).export_files([BCKQ, TBKQ])
    from Core.Tools.qa_check import check_single_docx
    for p in (BCKQ, TBKQ):
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
