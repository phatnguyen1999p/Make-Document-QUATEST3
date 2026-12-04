# -*- coding: utf-8 -*-
"""
Phiếu tính toán tổng dầu Q326D143386/3 — dựng từ phiếu tổng dầu người dùng của hồ sơ cùng khách Q326D136759
(sheet "55436- 3" của "Q326D136759 - tinh toan tong dau.xlsx", chỉ đọc trên Z), theo quyết định người dùng 25/11/2026:
"nếu có KQTN tổng dầu rồi thì lấy một file tính toán tổng dầu của một hồ sơ khác sử dụng vào".

- Giữ nguyên form + công thức (N*, Vmẫu, KQTT, tổng dầu, quy về đkc); chỉ thay ô nhập: nhiệt độ khí nén theo phiếu điểm
  sương người dùng /1 (KN1 20,85 °C, KN2 26,21 °C), KQTN dầu hạt "< 10" µg (HDTN26014735 .01/.02 KPH, LOD 0,01 mg),
  dầu hơi "< 5" µg (MTTN26021658 .01/.02 KPH). Lưu lượng / thời gian giữ như form (35 / 1 L/phút, 4 giờ).
- Bỏ các vị trí không có (KN3–KN8): xóa khối KN5–KN8 và cột KN3, KN4.
- Số phiếu / ngày ghi ở dòng 1 của sheet (xem và sửa được trong Excel), không dùng header trang in.

Chạy: python tongdau_143386.py   -> Input/143386/ThucHien/Q326D143386 - TinhToanTongDau.xlsx
"""
import glob
import os
import shutil
import sys

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
CODE = "Q326D143386"
PHIEU_NO, PHIEU_DATE = f"{CODE}/3", "20/11/2026"          # sau phiếu /1 (điểm sương), /2 (bụi); ngày = ngày KQTN
SRC = glob.glob(r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026\*136759*\*thuc hien\Q326D136759 - tinh toan tong dau.xlsx")[0]
OUT = os.path.join(WORKSPACE, "Input", "143386", "ThucHien", f"{CODE} - TinhToanTongDau.xlsx")
POINTS = [("KN1", 20.85, "< 10", "< 5"), ("KN2", 26.21, "< 10", "< 5")]


def main():
    import win32com.client
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    shutil.copy2(SRC, OUT)
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(OUT)
        for name in [s.Name for s in wb.Worksheets]:
            if name != "55436- 3":
                wb.Worksheets(name).Delete()
        ws = wb.Worksheets("55436- 3")
        ws.Name = "TongDau"
        # nhập liệu KN1 (cột C/D), KN2 (E/F)
        for (sym, temp, hat, hoi), (c_hat, c_hoi) in zip(POINTS, (("C", "D"), ("E", "F"))):
            ws.Range(f"{c_hat}2").Value = f"Vị trí {sym}"
            ws.Range(f"{c_hat}13").Value = f"Vị trí {sym}"
            ws.Range(f"{c_hat}3").Value = temp
            ws.Range(f"{c_hat}15").Value = 35
            ws.Range(f"{c_hoi}15").Value = 1
            ws.Range(f"{c_hat}18").NumberFormat = "@"
            ws.Range(f"{c_hoi}18").NumberFormat = "@"
            ws.Range(f"{c_hat}18").Value = hat
            ws.Range(f"{c_hoi}18").Value = hoi
        # bỏ khối KN5–KN8 (dòng 22–31), dòng KN5–KN8 của bảng N* (6–9), cột KN3, KN4 (G:J)
        ws.Range("A22:K31").EntireRow.Delete()
        ws.Range("A6:K9").EntireRow.Delete()
        ws.Range("G:J").EntireColumn.Delete()
        # số phiếu / ngày -> dòng 1 của sheet, bỏ header trang in
        ws.Rows(1).Insert()
        ws.Rows(1).RowHeight = 20
        ws.Range("A1").Value = f"Số: {PHIEU_NO}"
        ws.Range("F1").NumberFormat = "@"
        ws.Range("F1").Value = f"Ngày {PHIEU_DATE}"
        for a, align in (("A1", -4131), ("F1", -4152)):
            r = ws.Range(a)
            r.Font.Name, r.Font.Size, r.Font.Bold = "Times New Roman", 11, True
            r.HorizontalAlignment = align
        ps = ws.PageSetup
        ps.LeftHeader = ps.CenterHeader = ps.RightHeader = ""
        last = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        ps.PrintArea = f"$A$1:$G${last}"
        ps.Zoom = False
        ps.FitToPagesWide, ps.FitToPagesTall = 1, 1
        xl.CalculateFull()
        print("tổng dầu đkc:", ws.Range("C21").Text if False else
              [ws.Cells(r, c).Text for r in range(1, last + 1) for c in (1,) if "đkc" in str(ws.Cells(r, c).Value)],
              [ws.Cells(r, c).Text for r in range(1, last + 1) for c in (3, 5)
               if "đkc" in str(ws.Cells(r, 1).Value)])
        wb.Save()
        wb.Close()
    finally:
        xl.Quit()
    sys.path.insert(0, WORKSPACE)
    from Core.Tools.excel_borders import thin_outside_borders
    print("->", OUT)


if __name__ == "__main__":
    main()
