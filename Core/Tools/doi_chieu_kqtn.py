# -*- coding: utf-8 -*-
"""Dò lại KQTN vi sinh với TBKQ đã dựng — so từng ô theo TÊN cột, đọc lại từ phiếu PDF (không dùng số trong script dựng).

Người dùng yêu cầu 02/12/2026 (138845: cột bị đặt theo thứ tự phiếu, final-check vẫn CLEAN): "sau này mỗi lần chạy KQTN
hãy dò lại thêm 1 lần nữa".

Dùng:  python Core/Tools/doi_chieu_kqtn.py --kqtn <file|thư mục PDF> [<…>] --tbkq <a.docx> [<b.docx>] [--bu BM=10]
  --bu BM=10 : ký hiệu BM1 trên TBKQ ứng với phiếu .11 (mặc định BM1 / 1 -> phiếu .01).
Mã thoát: 0 khớp hết; 1 có ô lệch hoặc không so được ô nào; 2 thiếu đầu vào.

Phạm vi: bảng vi sinh "vị trí (hàng) × chỉ tiêu (cột)", số ghi như KQTN. Bảng quy đổi CFU/m³, bảng xoay ngang, bảng nước /
hóa lý KHÔNG so được -> in [KHÔNG SO] và phải dò bằng mắt với phiếu.
"""
import argparse
import glob
import os
import re
import sys
import unicodedata

from docx import Document

# thứ tự xét: tên dài / riêng trước ("Coliforms" sau "Escherichia", "men - mốc" gộp trước "men", "mốc")
INDICATORS = [
    ("E. coli", r"escherichia|e\. ?coli"), ("Coliforms", r"coliform"), ("Staphylococcus", r"staphylo"),
    ("Enterobacteriaceae", r"enterobacteriaceae"), ("Listeria", r"listeria"), ("Vibrio", r"vibrio"),
    ("Salmonella", r"salmonella"), ("Bacillus cereus", r"bacillus"), ("Pseudomonas", r"pseudomonas"),
    ("Nấm men - mốc", r"men.{0,14}mốc|yeast.{0,10}mou?ld"), ("Nấm men", r"nấm men|yeast"), ("Nấm mốc", r"nấm mốc|mou?ld"),
    ("TSVSV hiếu khí", r"hiếu khí|plate count|aerobic"),
]


def indicator(name):
    s = re.sub(r"\s+", " ", unicodedata.normalize("NFC", name or "")).lower()
    s = s.replace("sốnấm", "số nấm")
    return next((k for k, rx in INDICATORS if re.search(rx, s)), None)


def norm(v):
    """'＜ 5 ⁽ᶻ⁾' -> '<5'; '7,9 × 10²' / '7.9 x 10' + mũ 2 -> '7,9x10^2'."""
    s = re.sub(r"⁽.*?⁾", "", v or "")
    s = unicodedata.normalize("NFKC", re.sub(r"([⁰¹²³⁴⁵⁶⁷⁸⁹]+)", r"^\1", s)).replace("×", "x").replace(".", ",")
    s = re.sub(r"\s+", "", s)
    return "KPH" if s.lower() in ("khôngpháthiện", "notdetected", "nd") else s   # 144267: TBKQ ghi chữ đủ của KPH


def read_kqtn(paths):
    """{(tiền tố phiếu, số mẫu): {chỉ tiêu: kết quả}}; chỉ tiêu không nhận ra -> khóa '?<tên>'."""
    import pymupdf
    out = {}
    for f in paths:
        for page in pymupdf.open(f):
            t = unicodedata.normalize("NFC", page.get_text())
            m = re.search(r"\(([A-Z]{2,5}\d{6,})(?:\.(\d+))?\)", t)
            if not m or not re.search(r"\n\s*7\.\d+\s*\n", t):
                continue
            body = t[t.rfind("Kết quả thử nghiệm"):].split("Ghi chú")[0]
            lines = [x.strip() for x in body.split("\n") if x.strip()]
            ix = [j for j, x in enumerate(lines) if re.fullmatch(r"7\.\d+", x)] + [len(lines)]
            rec = out.setdefault((m[1], int(m[2] or 1)), {})
            for a, b in zip(ix, ix[1:]):
                unit = next((j for j in range(a + 1, b) if re.match(r"(CFU|/ ?\d|MPN)", lines[j], re.I)), a + 2)
                name = " ".join(lines[a + 1:unit])
                rec[indicator(name) or "?" + name] = norm(lines[b - 1])
    return out


def cell_value(cell):
    o = ""
    for p in cell.paragraphs:
        for r in p.runs:
            o += ("^" + r.text) if r.font.superscript and r.text.strip() else r.text
    return norm(o)


def check(docx_path, kqtn, offsets):
    """-> (số ô khớp, [lệch], số bảng không so được, {số mẫu đã so})."""
    ok, bad, skipped, seen = 0, [], 0, set()
    for ti, t in enumerate(Document(docx_path).tables):
        rows = [r.cells for r in t.rows]
        hi = next((i for i, r in enumerate(rows[:4]) if sum(bool(indicator(c.text)) for c in r[1:]) >= 1
                   and not re.search(r"lấy mẫu,? (và )?xác định", r[-1].text.lower())), None)
        head = " ".join(c.text for r in rows[:2] for c in r)
        if "CFU" not in head or unicodedata.normalize("NFC", head).strip().startswith(("Ghi chú", "Note")):
            continue
        if hi is None or re.search(r"CFU/ ?m\s*[³3]", head):
            skipped += 1
            print(f"  [KHÔNG SO] bảng #{ti}: quy đổi CFU/m³ hoặc không phải vị trí × chỉ tiêu -> dò bằng mắt với phiếu")
            continue
        cols = [indicator(c.text) for c in rows[hi]]
        for r in rows[hi + 1:]:
            m = re.fullmatch(r"([A-Za-z]*)\s*(\d+)", r[0].text.strip())
            if not m:
                continue
            no = int(m[2]) + offsets.get(m[1], 0)
            recs = [v for (_, n), v in kqtn.items() if n == no]
            if len(recs) != 1:
                bad.append((r[0].text, "-", "-", f"{len(recs)} phiếu có số .{no:02d}"))
                continue
            seen.add(no)
            for c, k in zip(r[1:], cols[1:]):
                want, got = recs[0].get(k), cell_value(c)
                if want is None and k in ("Nấm men", "Nấm mốc") and str(recs[0].get("Nấm men - mốc", "")).startswith("<"):
                    want = recs[0]["Nấm men - mốc"]     # phiếu gộp "< 10" -> từng cột men / mốc cũng "< 10"
                if want == got:
                    ok += 1
                else:
                    bad.append((r[0].text, k or "cột không nhận ra", got, want or "phiếu không có chỉ tiêu này"))
            for k in recs[0]:
                if k == "Nấm men - mốc" and "Nấm men" in cols and "Nấm mốc" in cols:
                    continue
                if k not in cols:
                    bad.append((r[0].text, k, "TBKQ không có cột", recs[0][k]))
    return ok, bad, skipped, seen


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--kqtn", nargs="+", required=True)
    ap.add_argument("--tbkq", nargs="+", required=True)
    ap.add_argument("--bu", nargs="*", default=[])
    a = ap.parse_args()
    pdfs = [f for p in a.kqtn for f in (sorted(glob.glob(os.path.join(glob.escape(p), "KQ*.pdf"))) if os.path.isdir(p) else [p])]
    kqtn = read_kqtn(pdfs)
    if not kqtn:
        print("[LỖI] không đọc được phiếu KQTN nào (phiếu scan? -> dò bằng mắt)")
        return 2
    offsets = {k: int(v) for k, v in (x.split("=") for x in a.bu)}
    print(f"KQTN: {len(kqtn)} mẫu từ {len(pdfs)} file")
    rc, all_seen, n_skip = 0, set(), 0
    for f in a.tbkq:
        print(f"== {os.path.basename(f)}")
        ok, bad, skipped, seen = check(f, kqtn, offsets)
        all_seen |= seen
        n_skip += skipped
        for vt, k, got, want in bad:
            print(f"  [LỆCH] vị trí {vt} | {k}: TBKQ '{got}' ≠ KQTN '{want}'")
        print(f"  {ok} ô khớp, {len(bad)} lệch, {skipped} bảng không so được")
        rc = rc or int(bool(bad) or not ok)
    rest = sorted({n for _, n in kqtn} - all_seen)
    if rest:
        print(f"Mẫu KQTN không có trên TBKQ (blank?): {rest} -> kiểm ở BCKQ")
    print("KẾT LUẬN:", "CÒN LỆCH / CHƯA SO ĐƯỢC — không báo xong" if rc else
          f"KHỚP phần so được, CÒN {n_skip} bảng phải dò bằng mắt" if n_skip else "KHỚP")
    return rc


if __name__ == "__main__":
    sys.exit(main())
