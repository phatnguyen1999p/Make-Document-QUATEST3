# -*- coding: utf-8 -*-
"""Thư mục hồ sơ và thư mục con trên Z — chỉ đọc, không ghi.

Tách khỏi ai_files.py (19/12/2026) để so_ban_hanh.py dùng mà không phải import ai_files
(ai_files.cmd_copy gọi so_ban_hanh.gate → vòng import ai_files ↔ so_ban_hanh). ai_files.py
nhập lại các tên này nên `ai_files.z_sub`, `ai_files.z_all_folders`… vẫn dùng được như cũ.
"""
from __future__ import annotations

import os
import re

Z_ROOT_DEFAULT = r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026"


def z_root() -> str:
    """Gốc Z năm hiện hành; đổi (thư mục thử) bằng LAMKQ_Z_ROOT — đọc lúc gọi, không lúc import."""
    return os.environ.get("LAMKQ_Z_ROOT", Z_ROOT_DEFAULT)


def z_subdirs(root: str | None = None) -> tuple[str, ...]:
    """Các nơi chứa thư mục hồ sơ dưới gốc Z. Hồ sơ MTLĐ 2026 nằm ở
    `<...>\1.Ho So Moi Truong\1.Môi trường lao động\2026` (AGENTS mục 0 (a), 16/12/2026)."""
    root = root or z_root()
    return ("", "0.VIMCERTS078", "0.1.Tân Hiệp",
            os.path.join("..", "1.Môi trường lao động", os.path.basename(root)))


def _fold(s: str) -> str:
    """Bỏ dấu, viết thường, bỏ khoảng trắng: "Thực hiện" → "thuchien"."""
    import unicodedata
    s = unicodedata.normalize("NFD", s.replace("đ", "d").replace("Đ", "D"))
    return re.sub(r"\s+", "", "".join(c for c in s if not unicodedata.combining(c))).lower()


# Thư mục con trên Z do người dùng đặt sẵn với tên khác (người dùng chốt 25/11/2026):
# tên có chữ "TBKQ" → nơi chép TBKQ; tên có "ThucHien" / "Thuc hien" / "Thực hiện" → nơi chép ThucHien.
Z_SUB_KEYS = {"ThucHien": "thuchien", "TBKQ": "tbkq", "pdf": None}
# Tên chuẩn trên Z (người dùng chốt 05/12/2026: "tên đường dẫn TBKQ sẽ nằm trong <Số hồ sơ> - TBKQ",
# "BCKQ, Tinh Toán sẽ nằm trong <So ho so> - Thuc Hien").
Z_SUB_SUFFIX = {"ThucHien": "Thuc Hien", "TBKQ": "TBKQ"}
_z_sub_cache: dict[tuple[str, str], str | None] = {}
_CODE_RE = re.compile(r"Q3\d{2}[A-D]\d{6}(?!\d)", re.I)


def z_code(z: str) -> str | None:
    """Mã hồ sơ đầy đủ (Q326D139353) lấy từ tên thư mục hồ sơ trên Z."""
    m = _CODE_RE.search(os.path.basename(os.path.normpath(z)))
    return m.group(0).upper() if m else None


def z_std_name(z: str, sub: str) -> str:
    """Tên chuẩn thư mục con trên Z: "<mã> - TBKQ", "<mã> - Thuc Hien"; pdf (hoặc không rõ mã) → `sub`."""
    code = z_code(z)
    suf = Z_SUB_SUFFIX.get(sub)
    return f"{code} - {suf}" if code and suf else sub


def z_sub(z: str, sub: str) -> str | None:
    """Tên thư mục con **đang có** trên Z dùng cho `sub` (ThucHien / TBKQ / pdf) — chỉ đọc, không đổi tên.

    Có thư mục đúng tên chuẩn ("<mã> - TBKQ", "<mã> - Thuc Hien", `pdf`) → dùng; không có thì một thư
    mục có chữ khóa (vd "Thuc hien", "TBKQ", "THUC HIEN -") → dùng thư mục đó (`fix_z_names` đổi về tên
    chuẩn khi chép); không có → tên chuẩn (tạo mới). Nhiều thư mục cùng khớp → None (hỏi người dùng)."""
    k = (z, sub)
    if k in _z_sub_cache:
        return _z_sub_cache[k]
    try:
        names = [n for n in os.listdir(z) if os.path.isdir(os.path.join(z, n))]
    except OSError:
        names = []
    std = z_std_name(z, sub)
    exact = [n for n in names if n == std] or [n for n in names if n.lower() == std.lower()]
    key = Z_SUB_KEYS.get(sub)
    # Thư mục mang mã hồ sơ khác (vd "Q326D139367  - TBKQ" trong hồ sơ 148883) là form người dùng
    # để làm mẫu (AGENTS mục 13) — không bao giờ là đích chép (người dùng chốt 01/12/2026).
    m = re.search(r"(?<!\d)(\d{6})(?!\d)", os.path.basename(os.path.normpath(z)))
    own = m.group(1) if m else None
    other = [n for n in names if own and any(c != own for c in re.findall(r"(?<!\d)(\d{6})(?!\d)", n))]
    loose = [n for n in names if key and key in _fold(n) and not re.search(r" \(\d+\)$", n)
             and n not in other]
    skipped = [n for n in names if key and key in _fold(n) and n in other]
    if skipped and not exact:
        print(f"  [Z Folder] {sub}: bỏ qua thư mục mang mã hồ sơ khác (form): {'; '.join(skipped)}")
    if exact:
        res = exact[0]
    elif len(loose) == 1:
        res = loose[0]
        print(f"  [Z Folder] {sub} → dùng thư mục có sẵn trên Z: {res}")
    elif loose:
        res = None
        print(f"[CRITICAL WARNING] [Z Folder] {sub}: nhiều thư mục khớp trên Z ({'; '.join(loose)}) "
              "— không chép phần này, hỏi người dùng.")
    else:
        res = std
    _z_sub_cache[k] = res
    return res


def z_all_folders() -> list[str]:
    """Mọi thư mục hồ sơ trên Z (tên có mã Q3yyX + 6 số) dưới Z_ROOT, 0.VIMCERTS078, 0.1.Tân Hiệp."""
    out = []
    root = z_root()
    for sub in z_subdirs(root):
        b = os.path.join(root, sub) if sub else root
        try:
            out += [os.path.join(b, n) for n in sorted(os.listdir(b))
                    if _CODE_RE.search(n) and os.path.isdir(os.path.join(b, n))]
        except OSError:
            continue
    return out
