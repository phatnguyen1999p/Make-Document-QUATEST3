# -*- coding: utf-8 -*-
"""
Phiếu tính toán hàm lượng tổng dầu khí nén (số <mã>/<n>) dựng từ form người dùng — sheet "110632- 3" trong
`Input\\138949\\2 110632 - KQ tong dau + vs.xlsx` (form có 4 khối vị trí C:D, E:F, G:H, I:J).
Người dùng 01/12/2026 (136257, 138949): "có file tính toán tổng dầu trong thư mục mà, bạn lấy file excel tính tổng dầu,
bạn tính tổng dầu ra rồi đổi tên thành file số /3 chẳng hạn rồi điền vào".

Chỉ điền ô nhập liệu (nhiệt độ khí, lưu lượng, thời gian, KQTN); ô tính là công thức (AGENTS mục 8B, 11); tính lại
bằng Excel COM. Sheet vi sinh "110632- 4" và các sheet khác bị bỏ.

    from tongdau_phieu import build_tongdau_phieu
    path, results = build_tongdau_phieu(code, sub, cert_date, points, out_dir)
    points = [{"sym": "KN1", "temp": 37.8, "flow_hat": 35, "flow_hoi": 0.1, "time_hat": 240, "time_hoi": 240,
               "kq_hat": "< 10", "kq_hoi": "< 5"}, ...]   # KQTN µg/mẫu; KPH -> "< LOD" (chữ -> tính 0)
"""
import os
import copy
import openpyxl
from openpyxl.utils import get_column_letter as L

WORKSPACE = os.path.dirname(os.path.abspath(__file__))
FORM = os.path.join(WORKSPACE, "Input", "138949", "2 110632 - KQ tong dau + vs.xlsx")
FORM_SHEET = "110632- 3"
BLOCKS = [(3, 4), (5, 6), (7, 8), (9, 10)]         # C:D, E:F, G:H, I:J


def build_tongdau_phieu(code: str, sub: int, cert_date: str, points: list, out_dir: str):
    assert 1 <= len(points) <= 4, "form chỉ có 4 khối vị trí"
    wb = openpyxl.load_workbook(FORM)
    for name in list(wb.sheetnames):
        if name != FORM_SHEET:
            del wb[name]
    ws = wb[FORM_SHEET]
    ws.title = f"{code[-6:]} - {sub}"
    proto = {r: (copy.copy(ws.cell(r, 3)._style), copy.copy(ws.cell(r, 4)._style)) for r in range(2, 18)}
    for i, (ch, cv) in enumerate(BLOCKS):
        a, b = L(ch), L(cv)
        if i >= len(points):                       # khối không dùng: xóa
            for r in range(2, 18):
                for c in (ch, cv):
                    cell = ws.cell(r, c)
                    if type(cell).__name__ != "MergedCell":
                        cell.value = None
            continue
        p = points[i]
        for r in range(2, 18):                     # kẻ khung / định dạng như khối đầu
            ws.cell(r, ch)._style, ws.cell(r, cv)._style = copy.copy(proto[r][0]), copy.copy(proto[r][1])
        ws[f"{a}2"] = f"Vị trí {p['sym']}"
        ws[f"{a}3"] = p["temp"]
        ws[f"{a}4"] = 1
        ws[f"{a}5"] = f"=(1/{a}4)*((273+{a}3)/(273+20))"
        ws[f"{a}9"] = f"Vị trí {p['sym']}"
        ws[f"{a}10"], ws[f"{b}10"] = "Dầu hạt", "Dầu hơi"
        ws[f"{a}11"], ws[f"{b}11"] = p.get("flow_hat", 35), p.get("flow_hoi", 1)
        ws[f"{a}12"], ws[f"{b}12"] = p.get("time_hat", 240), p.get("time_hoi", 240)
        ws[f"{a}13"], ws[f"{b}13"] = f"={a}11*{a}12", f"={b}11*{b}12"
        ws[f"{a}14"], ws[f"{b}14"] = p["kq_hat"], p["kq_hoi"]
        ws[f"{a}15"] = f"=IF(ISNUMBER({a}14),{a}14/{a}13,0)"
        ws[f"{b}15"] = f"=IF(ISNUMBER({b}14),{b}14/{b}13,0)"
        ws[f"{a}16"] = (f'=IF(AND(ISNUMBER({a}15),ISNUMBER({b}15)),{a}15+{b}15,IF(ISNUMBER({a}15),{a}15,'
                        f'IF(ISNUMBER({b}15),{b}15,"< 0,01")))')
        ws[f"{a}17"] = f'=IF(AND(ISNUMBER({a}16),{a}16>0.01),{a}16*{a}5,"< 0,01")'
    ws.oddHeader.left.text = f"Số {code}/{sub}"
    ws.oddHeader.center.text = "Tính toán khí nén"
    ws.oddHeader.right.text = f"Ngày {cert_date}"
    last = L(BLOCKS[len(points) - 1][1])
    ws.print_area = f"A1:{last}17"
    try:
        from Core.Tools.excel_borders import thin_outside_borders
        thin_outside_borders(wb)
    except Exception:
        pass
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f"{code} - {sub} - TinhToanTongDau.xlsx")
    wb.save(path)
    wb.close()
    results = {}
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        x = xl.Workbooks.Open(os.path.abspath(path))
        xl.CalculateFull()
        s = x.Worksheets(1)
        for i, p in enumerate(points):
            a = L(BLOCKS[i][0])
            results[p["sym"]] = s.Range(f"{a}17").Value
        x.Save()
        x.Close()
    finally:
        xl.Quit()
    print(f"[tongdau_phieu] {os.path.basename(path)}: {results}")
    return path, results


VS_SHEET = "110632- 4"
VS_COLS = ("C", "D", "E", "F", "G")                 # Tổng số, Men, Mốc, Coliform, EnteroB
VS_BLOCKS = [(13, "C"), (18, "E")]                 # (dòng "Số khuẩn lạc", cột nhiệt độ / N* của vị trí)


def build_visinh_phieu(code: str, sub: int, cert_date: str, points: list, out_dir: str, holes: int = 218,
                       volume_l: float = 500, kqtn_no: str = "-"):
    """Phiếu tính toán vi sinh khí nén (Feller) từ sheet "110632- 4" của form — tối đa 2 vị trí.
    points = [{"sym": "KN", "temp": 22.3, "r": ["< 1", "< 1", "< 1", "-", "< 1"]}, ...]  (r theo VS_COLS; "-" = không làm).
    Form gốc có công thức #REF! (trỏ sheet đã xóa) -> viết lại: N lỗ = $C$9, V = $C$10."""
    assert 1 <= len(points) <= 2, "form vi sinh chỉ có 2 khối vị trí"
    wb = openpyxl.load_workbook(FORM)
    for name in list(wb.sheetnames):
        if name != VS_SHEET:
            del wb[name]
    ws = wb[VS_SHEET]
    ws.title = f"{code[-6:]} - {sub}"
    ws["C9"], ws["C10"], ws["I9"] = holes, volume_l, kqtn_no
    from openpyxl.styles import Alignment
    for ref in ("B9", "B10"):                      # nhãn dài bị cắt trong cột B của form -> thu chữ cho vừa ô
        a = ws[ref].alignment
        ws[ref].alignment = Alignment(horizontal=a.horizontal, vertical=a.vertical, shrink_to_fit=True)
    for i, (row, tcol) in enumerate(VS_BLOCKS):
        if i >= len(points):                       # khối không dùng: xóa
            for r in range(row - 1, row + 3):
                for c in range(1, 12):
                    cell = ws.cell(r, c)
                    if type(cell).__name__ != "MergedCell":
                        cell.value = None
            ws[f"{tcol}2"] = ws[f"{tcol}3"] = ws[f"{tcol}4"] = ws[f"{tcol}5"] = None
            continue
        p = points[i]
        ws[f"{tcol}2"] = f"Vị trí {p['sym']}"
        ws[f"{tcol}3"], ws[f"{tcol}4"] = p["temp"], 1
        ws[f"{tcol}5"] = f"=(1/{tcol}4)*((273+{tcol}3)/(273+20))"
        ws[f"H{row}"] = p["sym"]
        for c, v in zip(VS_COLS, p["r"]):
            ws[f"{c}{row}"] = v
            ws[f"{c}{row + 1}"] = (f'=IF(OR({c}{row}=0,{c}{row}="",{c}{row}="KPH",{c}{row}="-",{c}{row}="< 1"),0,'
                                   f'$C$9*(-LN(1-({c}{row}/$C$9))))')
            ws[f"{c}{row + 2}"] = (f'=IF({c}{row}="-","-",IF({c}{row}="< 1","Không có chỉ thị",'
                                   f'ROUND(${tcol}$5*IF({c}{row + 1}=0,0,({c}{row + 1}/($C$10/1000))),0)))')
    ws.oddHeader.left.text = f"Số {code}/{sub}"
    ws.oddHeader.center.text = "Tính toán khí nén"
    ws.oddHeader.right.text = f"Ngày {cert_date}"
    ws.print_area = f"A1:J{VS_BLOCKS[len(points) - 1][0] + 2}"
    try:
        from Core.Tools.excel_borders import thin_outside_borders
        thin_outside_borders(wb)
    except Exception:
        pass
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f"{code} - {sub} - TinhToanViSinh.xlsx")
    wb.save(path)
    wb.close()
    results = {}
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        x = xl.Workbooks.Open(os.path.abspath(path))
        xl.CalculateFull()
        s = x.Worksheets(1)
        for i, p in enumerate(points):
            row = VS_BLOCKS[i][0] + 2
            results[p["sym"]] = [s.Range(f"{c}{row}").Value for c in VS_COLS]
        x.Save()
        x.Close()
    finally:
        xl.Quit()
    print(f"[visinh_phieu] {os.path.basename(path)}: {results}")
    return path, results
