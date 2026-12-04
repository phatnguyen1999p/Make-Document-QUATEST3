# -*- coding: utf-8 -*-
"""
Dàn trang A4 cho phiếu tính toán Excel dựng bằng code (bảng số liệu tự vẽ — phòng sạch, MTLĐ, …).

Người dùng yêu cầu 30/11/2026: "format các bảng tính toán … giàn đều ra trên trang A4" — bảng hẹp
không được co về góc trái trang (vd phiếu MTLĐ 146748: bảng Ánh sáng 5 cột chỉ chiếm ~70 % chiều ngang
trang ngang) mà giãn cột cho đầy bề ngang vùng in; bảng rộng hơn trang thì thu cho vừa 1 trang ngang.

- spread_a4(ws, orientation="keep" | "auto" | "portrait" | "landscape"):
    giãn các cột đang hiện theo tỉ lệ cho tổng bề rộng = bề ngang vùng in A4 (trừ lề), đặt A4,
    vừa 1 trang ngang (fitToWidth = 1, fitToHeight = 0), căn giữa ngang. Cột ẩn giữ nguyên.
    "auto": bảng hẹp (≤ 60 % khổ ngang) in dọc, còn lại in ngang.
- spread_workbook_a4(wb, ...): áp cho mọi sheet đang hiện (bỏ sheet ẩn như `HieuChuan`).

KHÔNG áp cho form có sẵn (TinhToanBSC / Fumehood / KhiNen template): các form đó đã dàn trang theo
bố cục cố định, giãn cột làm lệch khung ảnh, ô gộp.
"""
from __future__ import annotations

from openpyxl.utils import get_column_letter

A4_W_CM, A4_H_CM = 21.0, 29.7
DEFAULT_COL_WIDTH = 8.43          # bề rộng mặc định của Excel (ký tự)
MARGIN_LR_IN = 0.5                # lề trái / phải (inch) ~ 1,27 cm
MARGIN_TB_IN = 0.75               # lề trên / dưới (chừa chỗ header "Số: … / Ngày …")
_PX_PER_CM = 96 / 2.54


def _width_to_cm(w: float) -> float:
    """Bề rộng cột Excel (ký tự, font Calibri 11 — chữ số rộng 7 px) -> cm."""
    return (7 * w + 5) / _PX_PER_CM


def _cm_to_width(cm: float) -> float:
    return max(0.5, (cm * _PX_PER_CM - 5) / 7)


def _used_columns(ws) -> int:
    last = 0
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                last = max(last, c.column)
    for m in ws.merged_cells.ranges:
        last = max(last, m.max_col)
    return last


def spread_a4(ws, orientation: str = "keep", max_scale: float = 2.5) -> dict:
    """Giãn cột cho bảng đầy bề ngang A4. Trả về {'orientation', 'scale', 'cols'} để ghi log."""
    ncol = _used_columns(ws)
    if not ncol:
        return {"orientation": None, "scale": 1.0, "cols": 0}
    cols = []
    for i in range(1, ncol + 1):
        cd = ws.column_dimensions[get_column_letter(i)]
        if cd.hidden:
            continue
        cols.append((cd, cd.width if cd.width else DEFAULT_COL_WIDTH))
    if not cols:
        return {"orientation": None, "scale": 1.0, "cols": 0}
    total_cm = sum(_width_to_cm(w) for _, w in cols)
    margin_cm = 2 * MARGIN_LR_IN * 2.54
    portrait_cm, landscape_cm = A4_W_CM - margin_cm, A4_H_CM - margin_cm

    if orientation == "auto":
        orient = "portrait" if total_cm <= 0.6 * landscape_cm else "landscape"
    elif orientation in ("portrait", "landscape"):
        orient = orientation
    else:
        orient = ws.page_setup.orientation or "portrait"
    target_cm = (portrait_cm if orient == "portrait" else landscape_cm) - 0.2   # chừa sai số làm tròn px

    scale = 1.0
    if total_cm < target_cm:                       # bảng hẹp -> giãn; rộng hơn trang thì fitToWidth thu lại
        scale = min(target_cm / total_cm, max_scale)
        for cd, w in cols:
            cd.width = round(_cm_to_width(_width_to_cm(w) * scale), 2)

    ps = ws.page_setup
    ps.paperSize = ws.PAPERSIZE_A4
    ps.orientation = orient
    ps.fitToWidth, ps.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = MARGIN_LR_IN
    ws.page_margins.top = ws.page_margins.bottom = MARGIN_TB_IN
    ws.page_margins.header = ws.page_margins.footer = 0.3
    return {"orientation": orient, "scale": round(scale, 3), "cols": len(cols)}


def spread_workbook_a4(wb, orientation: str = "keep", skip=()) -> dict:
    """Áp spread_a4 cho mọi sheet đang hiện (trừ tên trong `skip`)."""
    out = {}
    for ws in wb.worksheets:
        if ws.sheet_state != "visible" or ws.title in skip:
            continue
        out[ws.title] = spread_a4(ws, orientation)
    return out


# --- Header trang in: cỡ chữ cố định, không co theo tỉ lệ trang --------------------------------------
# Người dùng yêu cầu 03/12/2026: "định dạng các header trong tính toán chữ to hơn". Header ("Số: … / tiêu đề /
# Ngày …") mặc định co theo tỉ lệ in (scaleWithDoc) -> phiếu ép vừa 1 trang ngang thì header in ra chỉ còn
# 5,5 – 10 pt (phòng sạch 11 pt × 58 – 92 %, khí nén 13 pt × 78 %), trong khi form BSC / tủ hút in 13 pt.
HEADER_FONT = "Times New Roman"
HEADER_SIZE = 13


def fix_print_headers(wb, size: int = HEADER_SIZE, font: str = HEADER_FONT) -> int:
    """Header trang in mọi sheet: Times New Roman `size` pt (giữ đậm / nghiêng đang có), không co theo tỉ lệ
    trang (`scaleWithDoc = 0` — cả footer). Sheet không có header giữ nguyên. Trả số sheet đã chỉnh."""
    n = 0
    for ws in wb.worksheets:
        hf = ws.HeaderFooter
        parts = [p for h in (hf.oddHeader, hf.evenHeader, hf.firstHeader)
                 for p in (h.left, h.center, h.right) if p.text]
        if not parts:
            continue
        hf.scaleWithDoc = False
        for p in parts:
            style = p.font.split(",", 1)[1] if p.font and "," in p.font else "Regular"
            p.font, p.size = f"{font},{style}", size
        n += 1
    return n
