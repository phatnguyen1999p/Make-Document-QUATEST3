# -*- coding: utf-8 -*-
"""
Lật sẵn trang ngang ở mặt sau PDF phiếu tính toán để in 2 mặt "flip on long edge"
(AGENTS mục 11 — người dùng yêu cầu 03/12/2026).

Người dùng in hàng loạt PDF phiếu tính toán (`<mã>[ - <n>] - TinhToan….pdf` trong `Input\\<6 số>\\pdf\\`)
ở chế độ 2 mặt lật cạnh dài. Trang khổ ngang phải in lật cạnh ngắn mới đúng chiều; lật cạnh ngắn
khác lật cạnh dài đúng ở chỗ mặt sau bị quay 180°. Nên ta quay sẵn 180° các trang **mặt sau**
(trang 2, 4, 6… — mỗi tờ giấy là cặp trang 1-2, 3-4…) **khổ ngang** (xét khổ hiển thị, tức đã tính
`/Rotate` có sẵn): in lật cạnh dài sẽ ra như in lật cạnh ngắn.

- Chỉ đổi `/Rotate` của trang (không render lại, nội dung giữ nguyên).
- Trang mặt sau khổ dọc giữ nguyên (khổ dọc in lật cạnh dài là đúng).
- Tờ có mặt trước dọc, mặt sau ngang: vẫn quay mặt sau 180° — đầu bảng của trang ngang luôn quay
  về cùng một phía (phía gáy / cạnh lật) như ở mặt trước của một tờ ngang, người đọc xoay tờ giấy
  cùng một chiều cho mọi trang ngang. Tờ có mặt trước ngang, mặt sau dọc: mặt sau giữ nguyên.
- Cặp trang tính theo từng file: in mỗi file là một lệnh in riêng (file mới bắt đầu ở mặt trước).
  Ghép nhiều file thành một PDF rồi mới in thì file có số trang lẻ làm lệch cặp — không dùng cách đó.
- Chống lật 2 lần: file đã lật có khóa `/LamKQLatTrang` trong từ điển Info của PDF → bỏ qua.
  File không có khóa mà mọi trang ngang mặt sau đã có `/Rotate 180` (Excel không bao giờ xuất
  `/Rotate`) cũng coi là đã lật.
- Chỉ áp cho PDF phiếu tính toán (tên có `TinhToan` / `Tinh Toan`), không áp TBKQ, BCKQ, tem tủ, Edoc.
- Tắt bước tự động khi xuất PDF: `$env:LAMKQ_LAT_TRANG = "0"` (lệnh CLI vẫn chạy được).

Dùng:
    from Core.Tools.pdf_duplex import auto_flip, flip_back_pages
    auto_flip(pdf_path)          # gọi ngay sau khi Excel xuất PDF (tự lọc theo tên + công tắc)
    python Core/Tools/pdf_duplex.py <6 số | all | file.pdf | thư mục> ... [--ghi]   # không --ghi = chạy thử
"""

import os
import re
import sys
from typing import List, Optional, Tuple

import fitz  # PyMuPDF

MARK_KEY = "LamKQLatTrang"
ENV_SWITCH = "LAMKQ_LAT_TRANG"
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
INPUT_DIR = os.path.join(ROOT, "Input")


def enabled() -> bool:
    """Bước tự động khi xuất PDF có bật không (mặc định bật; LAMKQ_LAT_TRANG=0 để tắt)."""
    return os.environ.get(ENV_SWITCH, "1").strip().lower() not in ("0", "false", "no", "off", "khong")


def is_calc_pdf(path: str) -> bool:
    """PDF phiếu tính toán (tên có TinhToan / Tinh Toan); loại TBKQ, BCKQ, tem tủ, Edoc."""
    name = os.path.basename(path).lower()
    if not name.endswith(".pdf"):
        return False
    parts = re.split(r"[\\/]", os.path.abspath(path).lower())
    if "edoc" in parts:
        return False
    if name.startswith(("tbkq", "bckq")) or "tem tu" in name:
        return False
    return "tinhtoan" in re.sub(r"[\s_\-]", "", name)


def _info_xref(doc: "fitz.Document") -> int:
    kind, val = doc.xref_get_key(-1, "Info")
    if kind == "xref":
        try:
            return int(val.split()[0])
        except (ValueError, IndexError):
            return 0
    return 0


def is_marked(doc: "fitz.Document") -> bool:
    x = _info_xref(doc)
    return bool(x) and doc.xref_get_key(x, MARK_KEY)[0] != "null"


def _landscape(page: "fitz.Page") -> bool:
    r = page.rect  # khổ hiển thị, đã tính /Rotate
    return r.width > r.height


def back_landscape_pages(doc: "fitz.Document") -> List[int]:
    """Chỉ số (0-based) các trang mặt sau (trang thứ 2, 4… của file) đang khổ ngang."""
    return [i for i in range(1, doc.page_count, 2) if _landscape(doc[i])]


def plan(doc: "fitz.Document") -> Tuple[str, List[int]]:
    """('lat' | 'da-lat' | 'khong-can', trang cần lật)."""
    if is_marked(doc):
        return "da-lat", []
    pages = back_landscape_pages(doc)
    if not pages:
        return "khong-can", []
    if all(doc[i].rotation % 360 == 180 for i in pages):
        return "da-lat", []
    return "lat", pages


def _mark(doc: "fitz.Document", pages: List[int]) -> None:
    if not _info_xref(doc):
        doc.set_metadata(dict(doc.metadata or {}))  # tạo từ điển Info nếu PDF chưa có
    x = _info_xref(doc)
    if x:
        doc.xref_set_key(x, MARK_KEY, "(long-edge v1: trang " + " ".join(str(i + 1) for i in pages) + ")")


def flip_back_pages(path: str, write: bool = True) -> Tuple[str, List[int]]:
    """Quay 180° trang ngang mặt sau của một PDF. Trả (trạng thái, số trang 1-based đã/sẽ lật)."""
    doc = fitz.open(path)
    try:
        state, pages = plan(doc)
        if state != "lat" or not write:
            return state, [i + 1 for i in pages]
        for i in pages:
            doc[i].set_rotation((doc[i].rotation + 180) % 360)
        _mark(doc, pages)
        tmp = path + ".lat.tmp"
        doc.save(tmp, garbage=0, deflate=False)
    finally:
        doc.close()
    os.replace(tmp, path)
    _record_ai_file(path)
    return "lat", [i + 1 for i in pages]


def _record_ai_file(path: str) -> None:
    """File trong Input\\<6 số>\\pdf\\ → ghi băm bản mới vào sổ ai_files (vẫn là file AI, chép Z được)."""
    try:
        rel = os.path.relpath(os.path.abspath(path), INPUT_DIR)
    except ValueError:
        return
    parts = rel.replace("\\", "/").split("/")
    if len(parts) != 3 or parts[1].lower() != "pdf" or not re.fullmatch(r"\d{6}", parts[0]):
        return
    try:
        if ROOT not in sys.path:
            sys.path.insert(0, ROOT)
        from Core.Tools import ai_files
        led = ai_files.load(parts[0])
        if ai_files.record(led, f"pdf/{parts[2]}", path):
            ai_files.save(parts[0], led)
    except Exception as e:  # sổ chỉ là phụ trợ, không chặn việc lật trang
        print(f"  [Warning] [Lật trang] không ghi được sổ ai_files: {e}")


def auto_flip(path: str) -> Optional[List[int]]:
    """Gọi sau khi xuất PDF từ Excel: lật nếu là phiếu tính toán và công tắc bật. Không bao giờ ném lỗi."""
    if not enabled() or not is_calc_pdf(path) or not os.path.isfile(path):
        return None
    try:
        state, pages = flip_back_pages(path, write=True)
        if state == "lat":
            print(f"  [Lật trang] {os.path.basename(path)}: quay 180° trang ngang mặt sau {pages} "
                  f"(in 2 mặt lật cạnh dài)")
        return pages
    except Exception as e:
        print(f"  [Warning] [Lật trang] {os.path.basename(path)}: {e}")
        return None


# ------------------------------------------------------------------ CLI

def _collect(targets: List[str]) -> List[str]:
    out: List[str] = []
    for t in targets:
        if t.lower() == "all":
            dirs = [os.path.join(INPUT_DIR, d, "pdf") for d in sorted(os.listdir(INPUT_DIR))
                    if re.fullmatch(r"\d{6}", d)]
        elif re.fullmatch(r"\d{6}", t):
            dirs = [os.path.join(INPUT_DIR, t, "pdf")]
        elif os.path.isfile(t):
            out.append(os.path.abspath(t))
            continue
        elif os.path.isdir(t):
            dirs = [t]
        else:
            print(f"[Lật trang] không thấy: {t}")
            continue
        for d in dirs:
            if not os.path.isdir(d):
                continue
            for fn in sorted(os.listdir(d)):
                p = os.path.abspath(os.path.join(d, fn))
                if os.path.isfile(p) and is_calc_pdf(p):
                    out.append(p)
    return out


def main(argv=None) -> int:
    import argparse
    ap = argparse.ArgumentParser(
        description="Quay 180° trang ngang mặt sau PDF phiếu tính toán để in 2 mặt lật cạnh dài (AGENTS mục 11)")
    ap.add_argument("targets", nargs="+", help="6 số hồ sơ, 'all' (mọi Input\\<6 số>\\pdf), file PDF hoặc thư mục")
    ap.add_argument("--ghi", action="store_true", help="sửa file (không có = chạy thử, chỉ in danh sách)")
    a = ap.parse_args(argv)
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    counts = {"lat": 0, "da-lat": 0, "khong-can": 0, "loi": 0, "bo": 0}
    for p in _collect(a.targets):
        rel = os.path.relpath(p, ROOT) if p.lower().startswith(ROOT.lower()) else p
        if not os.path.abspath(p).lower().startswith(INPUT_DIR.lower() + os.sep):
            counts["bo"] += 1
            print(f"  [bỏ qua] {rel} — chỉ sửa PDF trong workspace Input\\ (Z: chép bằng ai_files.py chep)")
            continue
        if not is_calc_pdf(p):
            counts["bo"] += 1
            print(f"  [bỏ qua] {rel} — không phải PDF phiếu tính toán")
            continue
        try:
            state, pages = flip_back_pages(p, write=a.ghi)
        except Exception as e:
            counts["loi"] += 1
            print(f"  [LỖI] {rel}: {e} (file đang mở?)")
            continue
        counts[state] += 1
        if state == "lat":
            print(f"  {'đã lật' if a.ghi else 'sẽ lật'}: {rel} — trang {pages}")
        elif state == "da-lat":
            print(f"  đã lật từ trước: {rel}")
    print(f"[Lật trang] {'đã lật' if a.ghi else 'sẽ lật'} {counts['lat']}, đã lật từ trước {counts['da-lat']}, "
          f"không cần {counts['khong-can']}, bỏ qua {counts['bo']}, lỗi {counts['loi']}"
          + ("" if a.ghi else " (chạy thử — thêm --ghi để sửa)"))
    return 1 if counts["loi"] else 0


if __name__ == "__main__":
    sys.exit(main())
