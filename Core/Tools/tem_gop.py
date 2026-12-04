# -*- coding: utf-8 -*-
"""
Gom tem tủ của nhiều hồ sơ (mỗi hồ sơ một tủ hoặc đã gom sẵn) vào chung 1 file để in một lần
(người dùng yêu cầu 04/12/2026: "gộp tem tủ về 1 trang A4 để in 1 lần" — 143231, 146827, 153857).

Dùng lại `tag_context.build_tem_tu_sheet` (3 tủ / trang A4, mỗi tủ 1 cột 2 tem). Chỉ ghép tem đã dựng
(`Input\\<6 số>\\TBKQ\\<6 số> - tem tu.docx`, tủ hút `tem tu - FumeHood - <mã>.docx`) — chạy `lam.py <6 số>` trước.
File tem lẻ của từng hồ sơ giữ nguyên (vẫn lên Z như thường). File gom không thuộc mẫu tên AI -> `ai_files` không
chép lên Z; chỉ để in.

    python Core/Tools/tem_gop.py 146827 153857 143231            # DOCX
    python Core/Tools/tem_gop.py 146827 153857 143231 --pdf      # thêm PDF (Word COM, không nền chứng thư)
    python Core/Tools/tem_gop.py ... --luu 146827                 # thư mục hồ sơ chứa file gom (mặc định: mã đầu)

Kết quả: `Input\\<luu>\\TBKQ\\Tem gop - <các mã tăng dần>.docx` (PDF ở `Input\\<luu>\\pdf\\`).
"""
import argparse
import glob
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
WS = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if WS not in sys.path:
    sys.path.insert(0, WS)


def seal_files_of(code6: str) -> list:
    tdir = os.path.join(WS, "Input", code6, "TBKQ")
    found = [os.path.join(tdir, f"{code6} - tem tu.docx")]
    found += sorted(glob.glob(os.path.join(tdir, "tem tu - FumeHood - *.docx")))
    return [f for f in found if os.path.isfile(f) and not os.path.basename(f).startswith("~$")]


def main():
    ap = argparse.ArgumentParser(description="Gom tem tủ nhiều hồ sơ vào 1 file để in")
    ap.add_argument("codes", nargs="+", help="6 số các hồ sơ")
    ap.add_argument("--luu", default="", help="6 số hồ sơ chứa file gom (mặc định mã đầu)")
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    codes = [c[-6:] for c in a.codes]
    files, missing = [], []
    for c in sorted(codes):
        fs = seal_files_of(c)
        (files.extend(fs) if fs else missing.append(c))
    if missing:
        print(f"[LỖI] Chưa có tem của: {', '.join(missing)} — chạy `python lam.py <6 số>` trước")
        sys.exit(1)
    luu = (a.luu or codes[0])[-6:]
    out = os.path.join(WS, "Input", luu, "TBKQ", "Tem gop - " + " - ".join(sorted(codes)) + ".docx")
    from Core.Builders.tag_context import build_tem_tu_sheet, SEALS_PER_PAGE
    sheet = build_tem_tu_sheet(files, out)
    n_pages = -(-len(files) // SEALS_PER_PAGE)
    print(f"[Tem gộp] {len(files)} tủ -> {n_pages} trang A4: {sheet}")
    if a.pdf:
        from Core.Exporters.pdf_exporter import convert_docx_to_pdf
        pdir = os.path.join(WS, "Input", luu, "pdf")
        os.makedirs(pdir, exist_ok=True)
        pdf = convert_docx_to_pdf(sheet, os.path.join(pdir, os.path.splitext(os.path.basename(sheet))[0] + ".pdf"),
                                  add_bg=False)
        try:
            import fitz
            with fitz.open(pdf) as d:
                print(f"[Tem gộp] PDF {d.page_count} trang: {pdf}")
        except ImportError:
            print(f"[Tem gộp] PDF: {pdf}")


if __name__ == "__main__":
    main()
