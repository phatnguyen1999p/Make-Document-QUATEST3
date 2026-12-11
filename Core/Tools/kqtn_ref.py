"""Dòng viện dẫn phiếu KQTN trong BCKQ ("Kết quả đo đạc/ phân tích") — gộp mẫu liên tục (AGENTS mục 7).

Người dùng chốt 11/12/2026 (theo bản sửa tay BCKQ Jabil 148162):
    - KQTN mẫu NU1 đến NU22: xem tại phiếu KQTN số VSTN26031458.01 đến VSTN26031458.22 ngày 09/12/2026;
thay cho 22 dòng "- KQTN mẫu NUn: xem tại phiếu KQTN số …0n ngày …;".

Gộp các mẫu đứng liền nhau khi số phiếu cùng tiền tố (phần trước dấu chấm cuối), số đuôi liên tục
(.01, .02, .03 …) và cùng ngày. Đứt quãng / khác ngày / khác phiếu → tách thành từng nhóm liên tục.
Một mẫu → một dòng như cũ. Mẫu chưa có KQTN (không số phiếu) đứng liền nhau gộp thành một dòng
"xem tại phiếu KQTN số ………".

Dùng chung cho mọi bộ dựng BCKQ ghi dòng này (nước, khí nén, phòng sạch, MTLĐ…):
    from Core.Tools.kqtn_ref import kqtn_ref_lines
    for line in kqtn_ref_lines([(ky_hieu, so_phieu, ngay), ...]):
        b.para(line)

Thử: python -m unittest tests.test_kqtn_ref -v
"""
from __future__ import annotations

import re
from typing import Iterable, List, Optional, Sequence, Tuple

PLACEHOLDER = "………"
_SUFFIX = re.compile(r"^(.*\.)(\d+)$")        # MTTN26023042.01 -> ("MTTN26023042.", "01")
_KY = re.compile(r"^(.*?)(\d+)$")             # NU12 -> ("NU", "12")

Ref = Tuple[str, Optional[str], Optional[str]]   # (ký hiệu mẫu, số phiếu hoặc None, ngày hoặc None)


def _split(so: Optional[str]):
    m = _SUFFIX.match(so or "")
    return (m.group(1), int(m.group(2)), m.group(2)) if m else None


def _follows(prev: Ref, cur: Ref) -> bool:
    """cur nối tiếp prev trong một nhóm gộp."""
    if prev[1] is None or cur[1] is None:
        return prev[1] is None and cur[1] is None          # hai mẫu cùng chờ KQTN
    a, b = _split(prev[1]), _split(cur[1])
    return bool(a and b and a[0] == b[0] and b[1] == a[1] + 1 and (prev[2] or "") == (cur[2] or ""))


def _ky_text(kys: Sequence[str]) -> str:
    if len(kys) == 1:
        return kys[0]
    ms = [_KY.match(k) for k in kys]
    if all(ms) and len({m.group(1) for m in ms}) == 1 and all(
            int(ms[i + 1].group(2)) == int(ms[i].group(2)) + 1 for i in range(len(ms) - 1)):
        return f"{kys[0]} đến {kys[-1]}"
    return ", ".join(kys)                                   # ký hiệu không liên tục: kể đủ


def group_refs(refs: Iterable[Ref]) -> List[List[Ref]]:
    groups: List[List[Ref]] = []
    for r in refs:
        if groups and _follows(groups[-1][-1], r):
            groups[-1].append(r)
        else:
            groups.append([r])
    return groups


def kqtn_ref_lines(refs: Iterable[Ref], end: str = ";", label: str = "- KQTN mẫu ") -> List[str]:
    """Các dòng viện dẫn, mỗi dòng kết thúc bằng `end` (mặc định ";" như BCKQ cũ)."""
    out = []
    for g in group_refs(refs):
        ky = _ky_text([r[0] for r in g])
        if g[0][1] is None:
            so = PLACEHOLDER
        else:
            so = g[0][1] if len(g) == 1 else f"{g[0][1]} đến {g[-1][1]}"
            so += f" ngày {g[0][2] or PLACEHOLDER}"
        out.append(f"{label}{ky}: xem tại phiếu KQTN số {so}{end}")
    return out
