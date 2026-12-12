# -*- coding: utf-8 -*-
"""
Bộ dựng dùng chung theo loại hồ sơ — chạy từ file dữ liệu ``HoSo/<6 số>.yaml``, không viết ``build_<6 số>.py`` nữa
(người dùng yêu cầu 02/12/2026; AGENTS mục 10).

    python lam.py <6 số> [<phần>] [--pdf] [--only 1,3]

Thêm loại hồ sơ: viết hàm ``run(cau_hinh: dict, pdf: bool, only: set | None, **tùy_chọn)`` rồi ghi vào ``ENGINES``.
Đợt 1 (02/12/2026): ``nuoc`` (nước uống / sinh hoạt / thải / dưới đất / mặt — ``nuoc_common``),
``khinen_tong_dau`` (khí nén chỉ lấy mẫu tổng dầu — ``build_khinen_tong_dau``).
Đợt 2 (02/12/2026): ``tu`` (BSC, tủ cấy / LAF, tủ hút — ``Core/Engines/tu.py``).
Đợt 3 (02/12/2026): ``khinen`` (khí nén đầy đủ: hạt, điểm sương, tổng dầu, vi sinh — ``Core/Engines/khinen.py``).
Đợt 5 (12/12/2026): ``phongsach`` (phòng sạch: bụi AeroTrak, nhiệt ẩm, ồn, chênh áp, lưu lượng / ACH —
``Core/Engines/phongsach.py``); đợt 6: GMP + vi sinh không khí, Lasair, nhiều trạng thái / ngày đo; đợt 7: GMP theo
TT 14/2012 + hiệu chỉnh Feller (131671); ``vi_sinh`` (vi sinh không khí / bề mặt khuôn K Pack — ``Core/Engines/vi_sinh.py``).
"""
from __future__ import annotations

import os
import sys

from .hoso_yaml import load, find, HOSO_DIR, WORKSPACE

if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", r"C:\__khong_dong_bo_Z__")   # không đồng bộ Z từ code (AGENTS 0)


def _form_map(form):
    """``form_ketqua`` của YAML -> {số chứng thư | '*': đường dẫn form} cho ``fill_form_ketqua.run_with_form``."""
    if isinstance(form, str):
        return {"*": form}
    return {int(k) if str(k).isdigit() else k: v for k, v in dict(form).items()}


def _nuoc(cfg, pdf=False, only=None, dung_lai=False, **_):
    """Khóa riêng của bộ dựng (không truyền vào nuoc_common):
    ``form_ketqua``: {n: form, '*': form} — có form TBKQ làm sẵn thì dựng rồi điền kết quả vào form (AGENTS mục 13,
    ``fill_form_ketqua.run_with_form``); ``--only 999`` (chỉ BCKQ) thì bỏ bước form.
    ``chot_ban_z``: lý do — bản trên Z người dùng sửa tay là bản chuẩn, không dựng đè trừ khi chạy ``--dung-lai``."""
    from nuoc_common import run
    c = dict(cfg)
    form = c.pop("form_ketqua", None)
    chot = c.pop("chot_ban_z", None)
    if chot and not dung_lai:
        print(f"[CHỐT] {c.get('code6')}: {chot}. Dựng lại từ đầu (mất chỗ sửa tay): thêm --dung-lai")
        return None
    if form and only != {999}:
        from fill_form_ketqua import run_with_form
        return run_with_form(c, _form_map(form), pdf=pdf, only=only)
    return run(c, pdf=pdf, only=only)


def khinen_case(cfg):
    from build_khinen_tong_dau import Case, ClientInfo
    c = dict(cfg)
    c["client"] = ClientInfo(**c["client"])
    return Case(**c)


def _khinen_tong_dau(cfg, pdf=False, only=None, **_):
    from build_khinen_tong_dau import run
    return run(khinen_case(cfg), pdf=pdf)


def _tu(cfg, pdf=False, only=None, **kw):
    from .tu import run
    return run(cfg, pdf=pdf, only=only, **kw)


def _khinen(cfg, pdf=False, only=None, **_):
    from .khinen import run
    return run(cfg, pdf=pdf, only=only)


def _phongsach(cfg, pdf=False, only=None, **_):
    from .phongsach import run
    return run(cfg, pdf=pdf, only=only)


def _vi_sinh(cfg, pdf=False, only=None, tao_lai_so_do=False, **_):
    from .vi_sinh import run
    return run(cfg, pdf=pdf, only=only, tao_lai_so_do=tao_lai_so_do)


ENGINES = {
    "nuoc": _nuoc,
    "khinen_tong_dau": _khinen_tong_dau,
    "tu": _tu,
    "khinen": _khinen,
    "phongsach": _phongsach,
    "vi_sinh": _vi_sinh,
}


def run_file(path: str, pdf: bool = False, only=None, **kw):
    data = load(path)
    eng = data.get("bo_dung")
    if eng not in ENGINES:
        raise SystemExit(f"[LỖI] {os.path.basename(path)}: bo_dung '{eng}' chưa có (có: {', '.join(ENGINES)})")
    print(f"[lam] {os.path.relpath(path, WORKSPACE)} -> bộ dựng '{eng}'")
    _check_user_calcs(path)
    return ENGINES[eng](data["cau_hinh"], pdf=pdf, only=only, **kw)


def _check_user_calcs(path: str) -> None:
    """Tính toán có sẵn của người dùng trong Input\\<6 số> mang số / ngày của hồ sơ khác (AGENTS mục 11, 08/12/2026):
    in một dòng mỗi file cần soát, không dừng dựng (final-check báo lỗi nếu file LOẠI đang được dùng).
    Tắt: $env:LAMKQ_TTS = "0"."""
    import re
    m = re.match(r"(\d{6})", os.path.basename(path))
    if not m or os.environ.get("LAMKQ_TTS", "1") == "0":
        return
    try:
        from Core.Tools import tinh_toan_san as tts
        res = tts.check(m.group(1), [os.path.join(WORKSPACE, "Input", m.group(1))])
        if any(r[0] != "DÙNG ĐƯỢC" for r in res["rows"]):
            bad = any(r[0] == "LOẠI" and r[4] for r in res["rows"])
            print(("[CẢNH BÁO] " if bad else "") + tts.report(m.group(1), res))
    except Exception as e:                                         # noqa: BLE001 — không chặn dựng
        print(f"[Tính toán sẵn] bỏ qua ({type(e).__name__}: {e})")
