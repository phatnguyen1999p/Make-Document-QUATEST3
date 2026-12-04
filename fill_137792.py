# -*- coding: utf-8 -*-
"""
Q326D137792 — Crown Đồng Nai — khí nén KN1–KN3, vi sinh. LÀM TRÊN BẢN Z 23/11/2026 (form người dùng giữ nguyên).

Người dùng 23/11/2026: "bản Z buổi sáng là sửa form thôi, bạn chỉ cần điền KQTN vào theo mẫu … đừng sửa form";
"1. không cần thêm phương pháp đâu, giữ form; 2. oke cứ tô vàng đi (tên EN); 3. cứ tô vàng đi (số Pinocchio)".
Bản Z đã có đủ KQTN VSTN26028700.01–.04 (đã đối chiếu, khớp) -> script này chỉ TÔ VÀNG các chỗ phụ thuộc số lỗ / thể tích
Pinocchio (218 lỗ, 500 L) chờ người dùng báo số: TBKQ VN/EN ô KN3 tổng VSV "2"; BCKQ cụm "218 lỗ, 500 lít" và
"2 CFU/m³"; Excel C80, C81 (3 phiếu), C86 + D11 phiếu KN3. Tên EN đã tô vàng sẵn trong bản Z — giữ.

Chạy (Windows, Word/Excel COM): python fill_137792.py [--pdf]
Chép Z: robocopy ThucHien / TBKQ / pdf rồi `python Core/Tools/ai_files.py ghi 137792`.
"""
import argparse
import copy
import glob
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_dong_bo_Z"))

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

CODE, CODE6 = "Q326D137792", "137792"
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
TBKQ = [os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - {l} - khi nen - {CODE}.docx") for l in ("viet", "en")]
BCKQ = os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - 1 - khi nen - {CODE}.docx")
XLSX = sorted(glob.glob(os.path.join(INPUT_DIR, "ThucHien", f"{CODE} - KN? - TinhToanKhiNen.xlsx")))


def set_hl(r):
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r.insert(0, rpr)
    if rpr.find(qn("w:highlight")) is None:
        h = OxmlElement("w:highlight")
        h.set(qn("w:val"), "yellow")
        rpr.append(h)


def hl_text(p, needle):
    """Tô vàng đúng cụm `needle` trong đoạn (tách run nếu cần, cụm nằm gọn trong 1 run)."""
    n = 0
    for r in list(p.iter(qn("w:r"))):
        t = r.find(qn("w:t"))
        if t is None or not t.text or needle not in t.text:
            continue
        pre, post = t.text.split(needle, 1)
        prev = r
        for s, hl in ((pre, False), (needle, True), (post, False)):
            if not s:
                continue
            nr = copy.deepcopy(r)
            for x in nr.findall(qn("w:t"))[1:]:
                nr.remove(x)
            nt = nr.find(qn("w:t"))
            nt.text = s
            nt.set(qn("xml:space"), "preserve")
            if hl:
                set_hl(nr)
            prev.addnext(nr)
            prev = nr
        r.getparent().remove(r)
        n += 1
    return n


def txt(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def do_tbkq(path):
    d = docx.Document(path)
    n = 0
    for t in d.tables:
        head = txt(t.rows[0]._tr)
        if "CFU/m" not in head:
            continue
        for row in t.rows[2:]:
            cells = list(dict.fromkeys(c._tc for c in row.cells))
            if txt(cells[0]).strip().startswith(("Tổng số vi sinh vật hiếu khí", "Total aerobic")):
                kn3 = cells[-1]
                if txt(kn3).strip() == "2":
                    for r in kn3.iter(qn("w:r")):
                        if r.find(qn("w:t")) is not None:
                            set_hl(r)
                    n += 1
    d.save(path)
    print(f"[fill_137792] {os.path.basename(path)}: tô vàng ô KN3 tổng VSV = {n}")


def do_bckq(path):
    d = docx.Document(path)
    n = 0
    for p in d.element.body.iter(qn("w:p")):
        s = txt(p)
        if "218 lỗ" in s:
            n += hl_text(p, "218 lỗ") + hl_text(p, "500 lít")
        if "KN3: tổng số vi sinh vật hiếu khí" in s:
            n += hl_text(p, "2 CFU/m³")
    d.save(path)
    print(f"[fill_137792] {os.path.basename(path)}: tô vàng {n} cụm")


def do_xlsx(paths):
    """Excel COM (giữ ảnh / công thức — không dùng openpyxl, AGENTS mục 11)."""
    import win32com.client as w32
    xl = w32.DispatchEx("Excel.Application")
    xl.Visible, xl.DisplayAlerts = False, False
    try:
        for path in paths:
            wb = xl.Workbooks.Open(os.path.abspath(path))
            ws = wb.Worksheets(1)
            cells = ["C80", "C81"] + (["C86", "D11"] if " - KN3 - " in path else [])
            for a in cells:
                ws.Range(a).Interior.Color = 0x00FFFF        # vàng (BGR)
            wb.Save()
            wb.Close(False)
            print(f"[fill_137792] {os.path.basename(path)}: tô vàng {', '.join(cells)}")
    finally:
        xl.Quit()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    for p in TBKQ:
        do_tbkq(p)
    do_bckq(BCKQ)
    do_xlsx(XLSX)
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        from Core.Models import Dossier, ClientInfo, PersonnelInfo
        d = Dossier(code=CODE, cert_date="20/11/2026", sample_date="12/11/2026", reg_date="29/10/2026",
                    dossier_type="compressed_air",
                    client=ClientInfo(name_vn="Công ty TNHH Bao bì Nước giải khát Crown Đồng Nai"),
                    personnel=PersonnelInfo(executor="Nghĩa"), input_dir=INPUT_DIR, output_dir="", network_dir="")
        ex = PDFExporter(d)
        ex.export_files([BCKQ] + TBKQ)
        ex.export_excel_files(XLSX)


if __name__ == "__main__":
    main()
