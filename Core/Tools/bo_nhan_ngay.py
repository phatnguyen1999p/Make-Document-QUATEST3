"""Bỏ nhãn ngày "Ngày:" / "Date:" / "Ngày/ Date:" của giấy tiêu đề BM201.06 (người dùng chốt 07/12/2026: "sau này
phần header không cần add thêm ngày ở trên nữa, bỏ hẳn ngày ra khỏi background luôn").

Chỉ xóa CHỮ của nhãn ở góc trên phải trang 1 (cùng hàng dòng `Số:` — y < 200 pt, x > 380 pt); hoa văn nền, logo,
ảnh, mã QR, dòng `Số:` và mọi chữ "Ngày" trong thân văn bản giữ nguyên (redact chỉ chữ, không tô nền).

Dùng cho: file nền `CongCu/UpChungThu/GIAY TIEU DE*.pdf` (đã bỏ nhãn 07/12/2026) và PDF chứng thư đã xuất bằng nền cũ.
    python Core/Tools/bo_nhan_ngay.py <file.pdf | thư mục> … [--ghi]      (không --ghi = chạy thử, chỉ liệt kê)
"""
from __future__ import annotations

import argparse
import glob
import os
import re
import sys

LABEL_RE = re.compile(r"^\s*(?:Ngày\s*/\s*Date|Ngày|Date)\s*:\s*$")


def find_labels(page) -> list:
    """Vùng chữ của nhãn ngày trên nền (trang 1, góc trên phải)."""
    out = []
    for b in page.get_text("dict")["blocks"]:
        for ln in b.get("lines", []):
            t = "".join(s["text"] for s in ln["spans"]).replace("\xa0", " ")
            x0, y0, x1, y1 = ln["bbox"]
            if LABEL_RE.match(t) and y1 < 200 and x0 > 380:
                out.append((t.strip(), ln["bbox"]))
    return out


def strip_label(path: str, write: bool) -> list:
    import pymupdf
    doc = pymupdf.open(path)
    page = doc[0]
    labels = find_labels(page)
    if labels and write:
        for _t, bb in labels:
            r = pymupdf.Rect(bb)
            page.add_redact_annot(pymupdf.Rect(r.x0 - 0.5, r.y0 + 1, r.x1 + 0.5, r.y1 - 1), fill=False)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE, graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                              text=pymupdf.PDF_REDACT_TEXT_REMOVE)
        tmp = path + ".tmp"
        doc.save(tmp, garbage=3, deflate=True)
        doc.close()
        os.replace(tmp, path)
        doc = pymupdf.open(path)
        left = find_labels(doc[0])
        doc.close()
        if left:
            raise RuntimeError(f"{path}: còn nhãn sau khi xóa: {left}")
    else:
        doc.close()
    return [t for t, _ in labels]


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--ghi", action="store_true")
    a = ap.parse_args(argv)
    files = []
    for p in a.paths:
        files += sorted(glob.glob(os.path.join(p, "*.pdf"))) if os.path.isdir(p) else [p]
    for f in files:
        labels = strip_label(f, a.ghi)
        state = ("đã xóa" if a.ghi else "sẽ xóa") if labels else "không có nhãn"
        print(f"  {state}: {os.path.basename(f)} {labels if labels else ''}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
