"""Kiểm tra tên PDF trình ký theo chuẩn DocHub (AGENTS mục 17; người dùng yêu cầu 07/12/2026).

DocHub lấy TOÀN BỘ tên file làm mã hồ sơ (chuẩn "Nghiệp vụ", Hướng dẫn DocHub V1.2):
    1 phiếu:      Q326D149821.pdf | Q326D149821-EN.pdf | Q326D149821-VE.pdf
    nhiều phiếu:  Q326D149821.01.pdf | Q326D149821.01-EN.pdf | …
Mỗi file ≤ 10 MB; mỗi lần up chỉ file của 1 mã hồ sơ.

Công cụ chỉ KIỂM TRA và ĐỀ XUẤT tên (đọc số chứng thư ở header trang 1). Không tự đổi tên — người dùng đồng ý
mới đổi, bằng `--doi "<tên hiện tại>"` (đổi tên trực tiếp, không tạo bản sao; dừng khi tên mới đã có).

Thư mục kiểm: thư mục con trực tiếp `TBKQ…` / `… - TBKQ` và `pdf` của hồ sơ (Input\\<6 số> và thư mục hồ sơ
trên Z), không xét thư mục con sâu hơn (Edoc là file đính kèm). File không phải chứng thư (BCKQ, phiếu
TinhToan, tem tủ) không trình ký -> chỉ liệt kê "bỏ qua".

Chạy:
    python Core/Tools/dochub_check.py <6 số> [--chi-z | --chi-input]
    python Core/Tools/dochub_check.py <6 số> --doi "pdf/TBKQ - viet - MTLD - Q326D149821.pdf" [--doi …]
Mã thoát: 0 đúng chuẩn hết; 1 có file cần hỏi người dùng / cảnh báo.
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

DOCHUB_RE = re.compile(r"^(Q3\d{2}[A-D]\d{6})(?:\.(\d{2}))?(?:-(EN|VE))?\.pdf$")
CERT_RE = re.compile(r"(?:Số|No)\s*:\s*(Q3\d{2}[A-D]\d{6})((?:/\d+)?)((?:/E)?)((?:/R\d*)?)(?![\w/])")
CODE_RE = re.compile(r"Q3\d{2}[A-D]\d{6}(?!\d)")
MAX_BYTES = 10 * 1024 * 1024
NOT_SIGNED = ("bckq", "tinhtoan", "tinh toan", "tem tu", "tem gop", "bblm", "ghi chep", "khac")


def _fold(s: str) -> str:
    s = unicodedata.normalize("NFD", s.lower())
    return "".join(c for c in s if unicodedata.category(c) != "Mn").replace("đ", "d")


def check_dirs(base: str) -> list[str]:
    """Thư mục con trực tiếp chứa PDF trình ký: TBKQ (mọi kiểu tên chứa 'tbkq') và pdf."""
    if not base or not os.path.isdir(base):
        return []
    out = []
    for n in sorted(os.listdir(base)):
        p = os.path.join(base, n)
        if os.path.isdir(p) and ("tbkq" in _fold(n) or _fold(n) == "pdf"):
            out.append(p)
    return out


def header_cert(path: str):
    try:
        from pypdf import PdfReader
        txt = PdfReader(path).pages[0].extract_text() or ""
    except Exception as e:                      # PDF hỏng / đang mở
        return None, f"không đọc được ({type(e).__name__})"
    m = CERT_RE.search(txt)
    if not m:
        return None, "không thấy số chứng thư ở header trang 1"
    return m, ""


def proposed_name(path: str) -> tuple[str | None, str]:
    m, why = header_cert(path)
    if m is None:
        return None, why
    code, sub, en, rep = m.groups()
    if rep:
        return None, f"bản thay thế {code}{sub}{en}{rep} — chuẩn DocHub chưa quy định, hỏi người dùng"
    return code + (f".{int(sub[1:]):02d}" if sub else "") + ("-EN" if en else "") + ".pdf", ""


def is_signed_doc(fname: str) -> bool:
    f = _fold(fname)
    return not any(k in f for k in NOT_SIGNED)


def scan(base: str, code6: str, label: str) -> tuple[list, list, list, set]:
    """-> (sai chuẩn [(rel, đề xuất, ghi chú)], đúng [rel], bỏ qua [rel], mã gặp)."""
    bad, ok, skip, codes = [], [], [], set()
    for d in check_dirs(base):
        names = sorted(f for f in os.listdir(d) if f.lower().endswith(".pdf") and not f.startswith("~$"))
        taken = set(names)
        for f in names:
            p = os.path.join(d, f)
            rel = os.path.relpath(p, base).replace("\\", "/")
            size_note = f" [> 10 MB: {os.path.getsize(p) / 1048576:.1f} MB]" if os.path.getsize(p) > MAX_BYTES else ""
            m = DOCHUB_RE.match(f)
            if m:
                codes.add(m.group(1))
                note = "" if m.group(1).endswith(code6) else f" [mã {m.group(1)} khác hồ sơ {code6}]"
                ok.append(rel + note + size_note)
                continue
            for c in CODE_RE.findall(f):
                codes.add(c)
            if not is_signed_doc(f):
                skip.append(rel + size_note)
                continue
            new, why = proposed_name(p)
            if new:
                codes.add(DOCHUB_RE.match(new).group(1))
                if new in taken:
                    why = f"TRÙNG: đã có '{new}' trong {os.path.basename(d)} — dừng, hỏi người dùng"
                taken.add(new)
            bad.append((rel, new, why + size_note))
    return bad, ok, skip, codes


def report(code6: str, bases: list[tuple[str, str]]) -> int:
    rc = 0
    for label, base in bases:
        if not base:
            continue
        bad, ok, skip, codes = scan(base, code6, label)
        print(f"== {label}: {base}")
        for r in ok:
            print(f"  [OK] {r}")
            rc |= "[" in r
        for r in skip:
            print(f"  [bỏ qua — không trình ký] {r}")
        for rel, new, why in bad:
            print(f"  [SAI CHUẨN] {rel}  →  {new or '?'}{('  (' + why + ')') if why else ''}")
            rc = 1
        if len(codes) > 1:
            print(f"  [CẢNH BÁO] PDF của nhiều mã hồ sơ: {', '.join(sorted(codes))}")
            rc = 1
    return rc


def rename(base: str, rels: list[str]) -> int:
    rc = 0
    for rel in rels:
        p = os.path.join(base, rel)
        if not os.path.isfile(p):
            print(f"[LỖI] không thấy {p}")
            rc = 1
            continue
        new, why = proposed_name(p)
        if not new:
            print(f"[DỪNG] {rel}: {why}")
            rc = 1
            continue
        q = os.path.join(os.path.dirname(p), new)
        if os.path.exists(q):
            print(f"[DỪNG] {rel}: đã có '{new}' — hỏi người dùng")
            rc = 1
            continue
        os.rename(p, q)
        print(f"[ĐỔI TÊN] {rel}  →  {os.path.relpath(q, base)}")
    return rc


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("code6")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--chi-z", action="store_true")
    g.add_argument("--chi-input", action="store_true")
    ap.add_argument("--doi", action="append", default=[], help="đường dẫn tương đối (với thư mục hồ sơ) của PDF cần đổi tên")
    a = ap.parse_args(argv)
    from Core.Tools.ai_files import input_dir, z_folder
    code6 = a.code6[-6:]
    inp = input_dir(code6) if not a.chi_z else None
    try:
        z = z_folder(code6) if not a.chi_input else None
    except Exception as e:
        print(f"[CẢNH BÁO] không tìm được thư mục Z: {e}")
        z = None
    if a.doi:
        base = z if a.chi_z else inp
        if not base:
            print("[LỖI] --doi cần chọn --chi-z hoặc --chi-input")
            return 2
        return rename(base, a.doi)
    return report(code6, [("Input", inp if inp and os.path.isdir(inp) else None), ("Z", z)])


if __name__ == "__main__":
    sys.exit(main())
