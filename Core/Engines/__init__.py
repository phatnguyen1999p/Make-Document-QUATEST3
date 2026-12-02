# -*- coding: utf-8 -*-
"""
Bộ dựng dùng chung theo loại hồ sơ — chạy từ file dữ liệu ``HoSo/<6 số>.yaml``, không viết ``build_<6 số>.py`` nữa
(người dùng yêu cầu 02/12/2026; AGENTS mục 10).

    python lam.py <6 số> [<phần>] [--pdf] [--only 1,3]

Thêm loại hồ sơ: viết hàm ``run(cau_hinh: dict, pdf: bool, only: set | None)`` rồi ghi vào ``ENGINES``.
Đợt 1 (02/12/2026): ``nuoc`` (nước uống / sinh hoạt / thải / dưới đất / mặt — ``nuoc_common``),
``khinen_tong_dau`` (khí nén chỉ lấy mẫu tổng dầu — ``build_khinen_tong_dau``).
"""
from __future__ import annotations

import os
import sys

from .hoso_yaml import load, find, HOSO_DIR, WORKSPACE

if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", r"C:\__khong_dong_bo_Z__")   # không đồng bộ Z từ code (AGENTS 0)


def _nuoc(cfg, pdf=False, only=None):
    from nuoc_common import run
    return run(cfg, pdf=pdf, only=only)


def khinen_case(cfg):
    from build_khinen_tong_dau import Case, ClientInfo
    c = dict(cfg)
    c["client"] = ClientInfo(**c["client"])
    return Case(**c)


def _khinen_tong_dau(cfg, pdf=False, only=None):
    from build_khinen_tong_dau import run
    return run(khinen_case(cfg), pdf=pdf)


ENGINES = {
    "nuoc": _nuoc,
    "khinen_tong_dau": _khinen_tong_dau,
}


def run_file(path: str, pdf: bool = False, only=None):
    data = load(path)
    eng = data.get("bo_dung")
    if eng not in ENGINES:
        raise SystemExit(f"[LỖI] {os.path.basename(path)}: bo_dung '{eng}' chưa có (có: {', '.join(ENGINES)})")
    print(f"[lam] {os.path.relpath(path, WORKSPACE)} -> bộ dựng '{eng}'")
    return ENGINES[eng](data["cau_hinh"], pdf=pdf, only=only)
