# -*- coding: utf-8 -*-
"""Tính chỉ số PMV / PPD (vi khí hậu, ISO 7730) và dựng phiếu tính toán PMV — dùng chung mọi hồ sơ.

Rút từ hồ sơ 156148 (The Nexus, 05/12/2026; form hồ sơ đầu năm 039562). Người dùng 05/12/2026: "xây dựng kỹ năng
tính PMV vào dùng chung".

Hai đường tính, kiểm chéo nhau:
- **Python** (số cho TBKQ / BCKQ): ``compute(point)`` -> Met, Clo, Tr, PMV, PPD.
  - Tr (nhiệt độ bức xạ trung bình) theo ISO 7726 từ nhiệt độ cầu đen: đối lưu cưỡng bức
    ``hcg = 6,3·v^0,6 / D^0,4`` (lấy max với đối lưu tự nhiên ``1,4·(ΔT/D)^0,25``),
    ``Tr = [(Tg+273,15)^4 + hcg/(ε·σ)·(Tg − Ta)]^0,25 − 273,15``, ε = 0,95, σ = 5,67·10⁻⁸,
    D = 0,06 m — cầu đen của SATO SK-170GT. Khớp hàm VBA ``CalculateTr`` của form với sai lệch ≤ 0,02 °C trên 6 vị trí
    156148 (thử D = 0,15 / 0,075 m lệch tới 1,2 °C).
  - PMV, PPD theo ISO 7730 (Annex D, Kelvin = 273,15), PPD tính từ PMV đã làm tròn 2 số lẻ như form.
- **Excel** (phiếu in): form ``Core/Templates/TinhToanPMV_template.xlsm`` (bản gốc phiếu 039562, có macro
  ``CalculateTr`` / ``CalculatePMV`` / ``CalculatePPD`` và bảng tra Clo / Met theo ISO 7730, ASHRAE 55).
  ``build_pmv_workbook`` điền số, chạy macro (Excel COM, AutomationSecurity thấp), so với Python ->
  ``[WARNING] [PMV Mismatch]`` khi lệch.

Hiệu chỉnh theo giấy hiệu chuẩn (tùy hồ sơ — ``AP_HIEU_CHINH`` chung đang tắt, AGENTS 8B; 156148 người dùng bật riêng):
truyền ``cals={"ta": PiecewiseCal, "rh": …, "v": …, "tg": …}``. Phiếu ra 2 bảng: a) kết quả đọc, b) sau hiệu chỉnh
(công thức ``ROUND(x − FORECAST(x, 2 điểm kẹp))``, ngoài khoảng trừ sai số điểm biên — AGENTS 15), bảng sai số ở
sheet ẩn ``HieuChuan`` (AGENTS 11). Không có ``cals`` -> 1 bảng như form.

Ví dụ:
    from Core.Tools.pmv_calc import PmvPoint, PiecewiseCal, compute, corrected, build_pmv_workbook
    p = PmvPoint("Sảnh thang máy – Tầng 10", ta=21.9, tg=22.7, rh=57.2, v=0.19,
                 activity="Đứng thư giãn", clothing="Quần tây, áo sơ mi ngắn tay")
    compute(p)  # {'met': 1.2, 'clo': 0.57, 'tr': 23.95, 'pmv': -0.82, 'ppd': 19.2}
    cals = {"ta": PiecewiseCal("Nhiệt độ … giấy …", [(20.0, 20.0, 0.0), (24.9, 25.0, -0.1)], 1)}
    res = build_pmv_workbook([p], out_xlsm, "Q326D… - Nhiệt Ẩm, PMV", "04/12/2026", cals=cals, cal_note="…")

Chạy thử: ``python Core/Tools/pmv_calc.py`` (in kết quả 6 vị trí 156148 so với macro).
"""
from __future__ import annotations

import math
import shutil
from dataclasses import dataclass, replace
from pathlib import Path

TEMPLATE = Path(__file__).resolve().parents[1] / "Templates" / "TinhToanPMV_template.xlsm"
GLOBE_D = 0.06          # m — cầu đen SATO SK-170GT (khớp macro form)
GLOBE_EPS = 0.95
SIGMA = 5.67e-8
K0 = 273.15

# Bảng tra của form (sheet "BảngTraTrangPhuc + HoatDong") — tên VN là khóa tra trong phiếu; (tên EN, giá trị)
CLO = {
    "Cơ thể trần (Không mặc gì)": ("Nude", 0.0),
    "Quần đùi (short), áo sơ mi ngắn tay": ("Shorts, short-sleeve shirt", 0.36),
    "Váy ngang gối, áo sơ mi ngắn tay, quần tất, dép sandal":
        ("Knee-length skirt, short-sleeve shirt, panty hose, sandals", 0.54),
    "Quần tây, áo sơ mi ngắn tay": ("Trousers, short-sleeve shirt", 0.57),
    "Trang phục mùa hè tiêu chuẩn": ("Typical summer indoor clothing", 0.60),
    "Quần tây, áo sơ mi dài tay": ("Trousers, long-sleeve shirt", 0.61),
    "Váy ngang gối, sơ mi dài tay, váy lót toàn thân, quần tất":
        ("Knee-length skirt, long-sleeve shirt, full slip, panty hose", 0.67),
    "Đồ bảo hộ liền thân dài tay, áo thun": ("Long-sleeve coveralls, T-shirt", 0.72),
    "Quần thể thao, áo nỉ thể thao": ("Sweat pants, sweat shirt", 0.74),
    "Quần yếm, áo sơ mi dài tay, áo thun": ("Overalls, long-sleeve shirt, T-shirt", 0.89),
    "Pijama dài tay, áo choàng ngắn, dép đi trong nhà": ("Long-sleeve pajamas, short wrap robe, slippers", 0.96),
    "Váy ngang gối, sơ mi dài tay, váy lót, quần tất, áo khoác vest":
        ("Knee-length skirt, long-sleeve shirt, half slip, panty hose, suit jacket", 1.04),
    "Váy ngang gối, sơ mi dài tay, váy lót, quần tất, áo len dài tay":
        ("Knee-length skirt, long-sleeve shirt, half slip, panty hose, long-sleeve sweater", 1.10),
    "Váy dài mắt cá, áo sơ mi dài tay, quần tất, áo khoác vest":
        ("Ankle-length skirt, long-sleeve shirt, panty hose, suit jacket", 1.10),
    "Trang phục trượt tuyết": ("Ski suit", 2.0),
    "Đồ bảo hộ chuyên dụng vùng cực (Loại nhẹ)": ("Polar weather suit (light)", 3.0),
    "Đồ bảo hộ chuyên dụng vùng cực (Loại nặng)": ("Polar weather suit (heavy)", 4.0),
    "Áo lông vũ vùng địa cực": ("Polar down garment", 8.0),
}
MET = {
    "Ngủ": ("Sleeping", 0.7),
    "Nằm nghỉ": ("Reclining", 0.8),
    "Ngồi yên tĩnh": ("Seated, quiet", 1.0),
    "Đứng thư giãn": ("Standing, relaxed", 1.2),
    "Ngồi làm việc nhẹ (văn phòng, trường học, phòng lab)": ("Sedentary activity (office, school, laboratory)", 1.2),
    "Đứng làm việc nhẹ (bán hàng, công nghiệp nhẹ)": ("Standing, light activity (shopping, light industry)", 1.6),
    "Đứng làm việc trung bình (dọn dẹp nhà cửa, chăm sóc khách hàng)":
        ("Standing, medium activity (domestic work, shop assistant)", 2.0),
    "Lao động máy móc hạng nặng, công nghiệp nặng": ("Heavy machine work, heavy industry", 3.0),
    "Đi bộ rất chậm trên đường bằng (2 km/h)": ("Walking on level (2 km/h)", 1.9),
    "Đi bộ chậm (3 km/h)": ("Walking on level (3 km/h)", 2.4),
    "Đi bộ bình thường (4 km/h)": ("Walking on level (4 km/h)", 2.8),
    "Đi bộ nhanh (5 km/h)": ("Walking on level (5 km/h)", 3.4),
    "Chạy bộ thể dục (8 km/h)": ("Running (8 km/h)", 8.0),
}


@dataclass
class PmvPoint:
    """Một vị trí đo. ``activity`` / ``clothing``: đúng tên VN trong bảng tra (``MET`` / ``CLO``)."""
    name: str
    ta: float           # nhiệt độ không khí, °C
    tg: float           # nhiệt độ cầu đen, °C
    rh: float           # độ ẩm tương đối, %
    v: float            # tốc độ gió, m/s
    activity: str
    clothing: str


@dataclass
class PiecewiseCal:
    """Bảng giấy hiệu chuẩn [(chỉ thị, chuẩn, sai số), …] tăng dần theo chỉ thị; ``nd`` số lẻ sau hiệu chỉnh.
    Đúng = chỉ thị − sai số nội suy giữa 2 điểm kẹp; ngoài khoảng trừ sai số điểm biên, không ngoại suy (AGENTS 15)."""
    title: str
    table: list
    nd: int = 1

    def err(self, x):
        t = self.table
        if x <= t[0][0]:
            return t[0][2], (0, 0)
        if x >= t[-1][0]:
            return t[-1][2], (len(t) - 1, len(t) - 1)
        for i in range(len(t) - 1):
            (x0, _, e0), (x1, _, e1) = t[i], t[i + 1]
            if x0 <= x <= x1:
                return e0 + (e1 - e0) * (x - x0) / (x1 - x0), (i, i + 1)

    def fix(self, x):
        return round(x - self.err(x)[0] + 1e-9, self.nd)


def corrected(p: PmvPoint, cals: dict | None) -> PmvPoint:
    """Điểm sau hiệu chỉnh (đại lượng không có trong ``cals`` giữ số đọc)."""
    cals = cals or {}
    return replace(p, **{k: cals[k].fix(getattr(p, k)) for k in ("ta", "tg", "rh", "v") if k in cals})


def mean_radiant_temp(ta, tg, v, d=GLOBE_D, eps=GLOBE_EPS):
    """Tr (°C) từ nhiệt độ cầu đen — ISO 7726."""
    h_forced = 6.3 * max(v, 0.0) ** 0.6 / d ** 0.4
    h_natural = 1.4 * (abs(tg - ta) / d) ** 0.25
    h = max(h_forced, h_natural)
    return ((tg + K0) ** 4 + h / (eps * SIGMA) * (tg - ta)) ** 0.25 - K0


def pmv_ppd(ta, tr, v, rh, met, clo, wme=0.0):
    """PMV, PPD theo ISO 7730 Annex D (v: tốc độ gió tương đối, m/s; rh: %; met, clo: đơn vị met, clo)."""
    pa = rh * 10 * math.exp(16.6536 - 4030.183 / (ta + 235))
    icl = 0.155 * clo
    m, w = met * 58.15, wme * 58.15
    mw = m - w
    fcl = 1 + 1.29 * icl if icl <= 0.078 else 1.05 + 0.645 * icl
    hcf = 12.1 * math.sqrt(v)
    taa, tra = ta + K0, tr + K0
    tcla = taa + (35.5 - ta) / (3.5 * icl + 0.1)
    p1 = icl * fcl
    p2, p3, p4 = p1 * 3.96, p1 * 100, p1 * taa
    p5 = 308.7 - 0.028 * mw + p2 * (tra / 100) ** 4
    xn, xf = tcla / 100, tcla / 50
    hc = hcf
    for _ in range(150):
        if abs(xn - xf) <= 0.00015:
            break
        xf = (xf + xn) / 2
        hc = max(hcf, 2.38 * abs(100 * xf - taa) ** 0.25)
        xn = (p5 + p4 * hc - p2 * xf ** 4) / (100 + p3 * hc)
    else:
        raise RuntimeError("PMV không hội tụ")
    tcl = 100 * xn - K0
    hl1 = 3.05e-3 * (5733 - 6.99 * mw - pa)
    hl2 = 0.42 * (mw - 58.15) if mw > 58.15 else 0.0
    hl3 = 1.7e-5 * m * (5867 - pa)
    hl4 = 0.0014 * m * (34 - ta)
    hl5 = 3.96 * fcl * (xn ** 4 - (tra / 100) ** 4)
    hl6 = fcl * hc * (tcl - ta)
    ts = 0.303 * math.exp(-0.036 * m) + 0.028
    pmv = ts * (mw - hl1 - hl2 - hl3 - hl4 - hl5 - hl6)
    return pmv, ppd_of(pmv)


def ppd_of(pmv):
    return 100 - 95 * math.exp(-0.03353 * pmv ** 4 - 0.2179 * pmv ** 2)


def compute(p: PmvPoint, d=GLOBE_D) -> dict:
    """Met, Clo, Tr (2 số lẻ), PMV (2 số lẻ), PPD (1 số lẻ, từ PMV đã làm tròn) — như phiếu form."""
    if p.activity not in MET:
        raise KeyError(f"[PMV] mức vận động không có trong bảng tra: {p.activity!r}")
    if p.clothing not in CLO:
        raise KeyError(f"[PMV] trang phục không có trong bảng tra: {p.clothing!r}")
    met, clo = MET[p.activity][1], CLO[p.clothing][1]
    tr = mean_radiant_temp(p.ta, p.tg, p.v, d)
    pmv = round(pmv_ppd(p.ta, tr, p.v, p.rh, met, clo)[0] + 1e-12, 2)
    return dict(met=met, clo=clo, tr=round(tr, 2), pmv=pmv, ppd=round(ppd_of(pmv), 1))


# ----------------------------------------------------------------------------------------------
# Phiếu tính toán (Excel COM + macro của form)
# ----------------------------------------------------------------------------------------------
_FORM_FIRST, _FORM_LAST = 5, 10      # hàng số liệu của form gốc


def build_pmv_workbook(points, out, phieu_no, ngay, cals=None, cal_note="", template=TEMPLATE,
                       tol_pmv=0.02, tol_tr=0.05) -> list:
    """Dựng phiếu ``out`` (.xlsm) từ form, trả về [dict(met, clo, tr, pmv, ppd)] theo macro của form
    (so với ``compute`` — lệch thì in ``[WARNING] [PMV Mismatch]``).

    ``points``: danh sách ``PmvPoint`` **số đọc**; có ``cals`` thì phiếu thêm bảng a) số đọc và bảng b) sau hiệu chỉnh
    bằng công thức (Tg không hiệu chỉnh nếu ``cals`` không có khóa "tg")."""
    import pythoncom
    import win32com.client as win32

    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(template, out)
    n = len(points)
    fixed = [corrected(p, cals) for p in points]
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AutomationSecurity = 1  # msoAutomationSecurityLow: cho hàm VBA của form chạy
    res = []
    wb = ws = hc = None
    try:
        wb = xl.Workbooks.Open(str(out))
        ws = wb.Worksheets(1)
        ws.Range("A1").Value = f"Số: {phieu_no}"
        ws.Range("K1").Value = f"Ngày {ngay}"
        for a in ("O2", "P4", "P5"):  # ghi chú thao tác của form — phiếu in chỉ gồm bảng (AGENTS 11)
            ws.Range(a).ClearContents()
        # số hàng số liệu = số vị trí
        form_n = _FORM_LAST - _FORM_FIRST + 1
        if n > form_n:
            ws.Rows(f"{_FORM_LAST + 1}:{_FORM_LAST + n - form_n}").Insert()
            ws.Rows(_FORM_LAST).Copy(ws.Rows(f"{_FORM_LAST + 1}:{_FORM_LAST + n - form_n}"))
        elif n < form_n:
            ws.Rows(f"{_FORM_FIRST + n}:{_FORM_LAST}").Delete()
        first = _FORM_FIRST
        raw_first = None
        if cals:
            k = n + 3  # a) tiêu đề (3), dòng tiêu đề (4), n hàng đọc, 1 hàng trống -> b) tiêu đề ở 3 + k
            ws.Rows(f"3:{2 + k}").Insert()
            ws.Range(f"A{4 + k}:F{4 + k}").Copy(ws.Range("A4"))
            ws.Range(f"A{5 + k}:F{4 + k + n}").Copy(ws.Range("A5"))
            ws.Range("A3").Value = "a) Kết quả đọc (chưa hiệu chỉnh)"
            ws.Range(f"A{3 + k}").Value = "b) Kết quả sau hiệu chỉnh theo giấy hiệu chuẩn " + cal_note
            for a in ("A3", f"A{3 + k}"):
                ws.Range(a).Font.Bold = True
                ws.Range(a).HorizontalAlignment = -4131
            raw_first, first = 5, 5 + k
            hc = wb.Worksheets.Add(None, wb.Worksheets(wb.Worksheets.Count))  # Before=None, After=sheet cuối
            hc.Name = "HieuChuan"
            rows, r0 = {}, 1
            for key, cal in cals.items():
                hc.Cells(r0, 1).Value = cal.title
                hc.Cells(r0 + 1, 1).Value, hc.Cells(r0 + 1, 2).Value, hc.Cells(r0 + 1, 3).Value = \
                    "Chỉ thị", "Chuẩn", "Sai số"
                rows[key] = []
                for j, (xi, ref, e) in enumerate(cal.table):
                    rr = r0 + 2 + j
                    hc.Cells(rr, 1).Value, hc.Cells(rr, 2).Value, hc.Cells(rr, 3).Value = xi, ref, e
                    rows[key].append(rr)
                r0 += len(cal.table) + 3

        def fx(key, cell, x):
            if not cals or key not in cals:
                return f"={cell}"
            _e, (i, j) = cals[key].err(x)
            nd = cals[key].nd
            if i == j:
                return f"=ROUND({cell}-HieuChuan!$C${rows[key][i]},{nd})"
            a, b = rows[key][i], rows[key][j]
            return f"=ROUND({cell}-FORECAST({cell},HieuChuan!$C${a}:$C${b},HieuChuan!$A${a}:$A${b}),{nd})"

        cols = (("ta", 3), ("tg", 4), ("rh", 5), ("v", 6))
        for i, p in enumerate(points):
            q = first + i
            ws.Cells(q, 1).Value = i + 1
            ws.Cells(q, 2).Value = p.name
            if raw_first:
                r = raw_first + i
                ws.Cells(r, 1).Value = i + 1
                ws.Cells(r, 2).Value = p.name
                for key, c in cols:
                    ws.Cells(r, c).Value = getattr(p, key)
                    ws.Cells(q, c).Formula = fx(key, f"{'ABCDEF'[c - 1]}{r}", getattr(p, key))
            else:
                for key, c in cols:
                    ws.Cells(q, c).Value = getattr(p, key)
            ws.Cells(q, 7).Value = p.activity
            ws.Cells(q, 9).Value = p.clothing
        last = first + n - 1
        ws.Activate()
        ws.Range(f"B{raw_first or first}:B{last}").WrapText = True
        ws.PageSetup.PrintArea = f"$A$1:$M${last}"  # chỉ bảng số liệu (AGENTS 11)
        for sh in wb.Worksheets:  # bảng tra Clo / Met, KeyNote, HieuChuan: sheet ẩn (không in)
            if sh.Name != ws.Name and sh.Visible != 0:
                sh.Visible = 0
        xl.CalculateFull()
        for i, p in enumerate(fixed):
            q = first + i
            got = tuple(ws.Cells(q, c).Value for _k, c in cols)
            want = tuple(getattr(p, k) for k, _c in cols)
            if any(abs((g or 0) - w) > 1e-6 for g, w in zip(got, want)):
                raise RuntimeError(f"[PMV] số sau hiệu chỉnh Excel {got} khác Python {want} ({p.name})")
            res.append(dict(met=ws.Cells(q, 8).Value, clo=ws.Cells(q, 10).Value, tr=ws.Cells(q, 11).Value,
                            pmv=ws.Cells(q, 12).Value, ppd=ws.Cells(q, 13).Value))
        wb.Save()
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
        wb = ws = hc = None
        xl.Quit()
        xl = None
    for p, r in zip(fixed, res):
        if not isinstance(r["pmv"], float):
            raise RuntimeError(f"[PMV] macro không tính được (bị chặn?): {p.name} -> {r}")
        py = compute(p)
        if abs(py["pmv"] - r["pmv"]) > tol_pmv or abs(py["tr"] - r["tr"]) > tol_tr:
            print(f"[WARNING] [PMV Mismatch] {p.name}: macro {r} — Python {py}")
    return res


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8")
    S, D = "Ngồi làm việc nhẹ (văn phòng, trường học, phòng lab)", "Đứng thư giãn"
    C = "Quần tây, áo sơ mi ngắn tay"
    # 156148 sau hiệu chỉnh; macro form: Tr / PMV / PPD
    demo = [(24.2, 24.6, 56.1, .40, S, 25.4, -0.34, 7.4), (24.2, 24.6, 57.4, .20, S, 25.1, -0.06, 5.1),
            (21.9, 22.7, 54.6, .27, D, 24.0, -0.82, 19.2), (22.2, 24.2, 51.8, .39, D, 28.02, -0.51, 10.4),
            (23.9, 24.0, 58.1, .23, D, 24.14, -0.29, 6.7), (24.5, 24.4, 63.2, .21, D, 24.27, -0.09, 5.2)]
    for ta, tg, rh, v, act, tr, pmv, ppd in demo:
        r = compute(PmvPoint("", ta, tg, rh, v, act, C))
        print(r, "| macro", dict(tr=tr, pmv=pmv, ppd=ppd))
