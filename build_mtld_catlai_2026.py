# -*- coding: utf-8 -*-
"""
build_mtld_catlai_2026.py — Hồ sơ Q326D144558: QTMTLĐ 2026 QUATEST 3 – Khu thí nghiệm Cát Lái
(chưa có số hồ sơ).

Nguồn
-----
- Scan `Input/20261122082542718.pdf` (36 trang): toàn bộ là BM3030.01 Ghi chép giám định tại hiện trường.
  Trang 1–2: thông tin chung + "Bảng theo dõi khối lượng theo phòng (theo Kế hoạch QTMTLĐ 2026)" (580 điểm);
  trang 3–36: phiếu từng phòng QT, DH, RQ, PT, HTD, MT, HO, DK, VS, SQ, TP, DI, CK, XD, EC(→EE), DD, KL,
  CO, NH, DE, HL, DT (mới), IT-XT (mới), Kho. Trang 9, 11, 13, 15, 21, 22, 26 chỉ có bảng HKĐ / Ecgonomy in sẵn (trống).
  Không có BBLM, PYC, ngày đo (trừ ghi chú trang 19 "19/11/26"), người đo.
- Số liệu chép tay: `mtld_catlai_2026_data.py`.
- Form: TBKQ QTMTLĐ 2025 của chính QUATEST 3 (`MTLD/334N2.25DG - KTN Biên Hoà/334 - TBKQ/334-TBKQ (ban in).docx`
  — năm 2025 gộp Biên Hòa + VP 64 Lê Hồng Phong + Cát Lái), giữ bố cục, thay số liệu 2026.

Quyết định của người dùng (22/11/2026)
-------------------------------------
- "Làm trước kết quả này … chưa biết số hồ sơ, nên để trống số hồ sơ, làm form MTLD, khu vực thực hiện là phòng thí nghiệm."
- 23/11/2026: "bụi trong ghi chép t ghi theo thời gian hiển thị trên máy" -> ghép bụi theo giờ máy Aerocet.
- 23/11/2026: bụi báo cáo là "Bụi toàn phần" (TSP, giới hạn ≤ 8,0 mg/m³ như 2025).

Suy luận của AI (cần người dùng xác nhận)
----------------------------------------
- Ngưỡng ánh sáng ≥ 300 lux mọi vị trí (như báo cáo 2025 và form MTLĐ 2026).
- CO2 ppm → mg/m³ = ppm × 0,0409 × 44,02 (công thức sheet CO2 của TinhToan_ViKhiHau_VatLy_Bui_template).
- Ánh sáng HIỆU CHỈNH theo giấy hiệu chuẩn (người dùng yêu cầu 23/11/2026 "hiệu chỉnh độ sáng theo giấy hiệu chỉnh"):
  Testo 440 MT38-1, giấy DEDL26001061.02.2 ngày 17/04/2026 (HC lại 17/04/2027) — sai số nội suy tuyến tính,
  ngoài khoảng lấy sai số điểm biên. Phòng phiếu tích "Testo 440 – máy 2" (DH, VS, CO) = MT56 (người dùng xác nhận 23/11/2026), chỉ có giấy
  kiểm định DEDL26000671 (đạt ±6 %), không có bảng sai số -> giữ số đọc. LƯU Ý: giấy kiểm định MT38-1
  DEDL26001061.02.1 cùng ngày kết luận KHÔNG phù hợp. Các đại lượng khác không hiệu chỉnh.
- Giới hạn hơi khí độc tra từ CSDL `Core/Tools/mtld_calc.lookup_chemical_limit` (TWA).
- Ô tô vàng = còn thiếu số liệu hoặc AI đọc chữ viết tay chưa chắc.

Chạy
----
    python build_mtld_catlai_2026.py          # DOCX + XLSX số liệu
    python build_mtld_catlai_2026.py --pdf    # thêm PDF (Word COM)
"""
from __future__ import annotations

import copy
import os
import re
import sys
from collections import Counter, OrderedDict
from datetime import date
from pathlib import Path

import docx
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__NON_EXISTENT_Z_SYNC__"

from Core.Tools.mtld_form import date_line, equipment_row, fit_one_line  # noqa: E402
from mtld_catlai_2026_data import (ECG, ECG_DATE, ECG_NOTES, ECG_OWAS, ECG_POS, ECG_SIT_FAIL,  # noqa: E402
                                   ECG_STAND_FAIL, HKD, OCTAVE, P, VISINH)

SRC = ROOT / "MTLD" / "334N2.25DG - KTN Biên Hoà" / "334 - TBKQ" / "334-TBKQ (ban in).docx"
OUT_DIR = ROOT / "Input" / "144558"
TBKQ_DIR, TH_DIR, PDF_DIR = OUT_DIR / "TBKQ", OUT_DIR / "ThucHien", OUT_DIR / "pdf"
CODE = "Q326D144558"  # người dùng gửi thư mục Z 23/11/2026
TODAY = date.today()
DOTS = "………"

ROOM_NAMES = OrderedDict([
    ("QT", "QT"), ("DH", "DH"), ("RQ", "RQ"), ("PT", "PT"), ("HTD", "HTD"), ("MT", "MT"), ("HO", "HO"),
    ("DK", "DK"), ("VS", "VS"), ("SQ", "SQ"), ("TP", "TP"), ("DI", "DI"), ("CK", "CK"), ("XD", "XD"),
    ("EE", "EE"), ("DD", "DD"), ("KL", "KL"), ("CO", "CO"), ("NH", "NH"), ("DE", "DE"), ("HL", "HL"),
    ("DT", "DT"), ("IT-XT", "IT-XT"), ("Kho", "Kho"), ("?", "Khác"),
])


# ----------------------------------------------------------------------------------------------
# Định dạng số
# ----------------------------------------------------------------------------------------------
def vn(x, nd=1):
    s = f"{x:.{nd}f}".replace(".", ",")
    return s


def vn_int(x):
    n = int(round(x))
    s = f"{n:,}".replace(",", " ")
    return s


def co2_mg(ppm):
    return ppm * 0.0409 * 44.02


def label(p):
    room = p["room"] if p["room"] != "?" else ""
    return f"{room} - {p['loc']}" if room else p["loc"]


# ----------------------------------------------------------------------------------------------
# Tiện ích Word
# ----------------------------------------------------------------------------------------------
def unique_cells(row):
    seen, out = set(), []
    for c in row.cells:
        if id(c._tc) not in seen:
            seen.add(id(c._tc))
            out.append(c)
    return out


def set_text(cell_or_par, text, bold=None, hl=False):
    """Đặt chữ cho ô / đoạn, giữ định dạng run đầu."""
    pars = cell_or_par.paragraphs if hasattr(cell_or_par, "paragraphs") else [cell_or_par]
    p0 = pars[0]
    for extra in pars[1:]:
        extra._p.getparent().remove(extra._p)
    runs = p0.runs
    if runs:
        r0 = runs[0]
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        r0 = p0.add_run()
    lines = str(text).split("\n")
    r0.text = lines[0]
    for ln in lines[1:]:
        r0.add_break()
        r0._r.append(copy.deepcopy(r0._r.find(qn("w:t"))))
        r0._r[-1].text = ln
    if bold is not None:
        r0.font.bold = bold
    r0.font.highlight_color = WD_COLOR_INDEX.YELLOW if hl else None
    return r0


def remove_rows(table, start, stop):
    for r in list(table.rows)[start:stop]:
        r._tr.getparent().remove(r._tr)


def fill_rows(table, first_data, total_idx, items, writer):
    """Xóa hàng dữ liệu [first_data, total_idx) rồi nhân bản hàng mẫu cho từng item."""
    rows = list(table.rows)
    proto = copy.deepcopy(rows[first_data]._tr)
    anchor = rows[total_idx]._tr if total_idx is not None else None
    for r in rows[first_data:total_idx]:
        r._tr.getparent().remove(r._tr)
    for i, it in enumerate(items, 1):
        tr = copy.deepcopy(proto)
        if anchor is not None:
            anchor.addprevious(tr)
        else:
            table._tbl.append(tr)
        row = docx.table._Row(tr, table)
        writer(row, i, it)


def find_total(table):
    for i, r in enumerate(table.rows):
        t = r.cells[0].text.strip().lower()
        if t.startswith("tổng cộng"):
            return i
    return None


def two_col(row, i, name, value_txt, fail, hl=False):
    cs = unique_cells(row)
    set_text(cs[0], str(i))
    set_text(cs[1], name)
    if value_txt == DOTS:
        set_text(cs[2], DOTS, bold=False, hl=True)
        set_text(cs[3], DOTS, bold=False, hl=True)
    elif fail:
        set_text(cs[2], "-", bold=False)
        set_text(cs[3], value_txt, bold=True, hl=hl)
    else:
        set_text(cs[2], value_txt, bold=False, hl=hl)
        set_text(cs[3], "-", bold=False)


def set_total(table, idx, values):
    cs = unique_cells(table.rows[idx])
    for c, v in zip(cs[1:], values):
        set_text(c, v, bold=True, hl=(v == DOTS))


def set_summary_lines(table, start, lines):
    for k, ln in enumerate(lines):
        if start + k < len(table.rows):
            set_text(unique_cells(table.rows[start + k])[0], ln, hl=DOTS in ln)


def n2(n):
    return f"{n:02d}"


# ----------------------------------------------------------------------------------------------
# Số liệu máy: Rion NL-53 (ồn) và Metone Aerocet 831 (bụi)
# ----------------------------------------------------------------------------------------------
NOISE_DIR = OUT_DIR / "KQDo On"
DUST_CSV = OUT_DIR / "TD3760205014-112320261132" / "Mass" / "202611.CSV"
OCT_BANDS = [("63Hz", ["50Hz", "63Hz", "80Hz"]), ("125Hz", ["100Hz", "125Hz", "160Hz"]),
             ("250Hz", ["200Hz", "250Hz", "315Hz"]), ("500Hz", ["400Hz", "500Hz", "630Hz"]),
             ("1kHz", ["800Hz", "1kHz", "1.25kHz"]), ("2kHz", ["1.6kHz", "2kHz", "2.5kHz"]),
             ("4kHz", ["3.15kHz", "4kHz", "5kHz"]), ("8kHz", ["6.3kHz", "8kHz", "10kHz"])]
OCT_LIM = [99, 92, 86, 83, 80, 78, 76, 74]
NOISE_LIM = 80  # dBA, mức (2) QCVN 24:2016/BYT - phòng thí nghiệm
LUX_MAY2_ROOMS = {"DH", "VS", "CO"}  # "Testo 440 – máy 2" = MT56 (người dùng 23/11/2026) -> chỉ có giấy kiểm định, không có bảng HC
LUX_CERT = "DEDL26001061.02.2"
_LUX_CAL = []


def lux_cal():
    if not _LUX_CAL:
        from Core.Tools.calib_library import cal_table
        _LUX_CAL.extend(cal_table("MT38-1", "Độ rọi", "18/11/2026"))
    return _LUX_CAL


def lux_val(p):
    """Độ rọi báo cáo: sau hiệu chỉnh theo giấy MT38-1 (trừ phòng đo bằng máy 2)."""
    if p["lux"] is None or p["room"] in LUX_MAY2_ROOMS:
        return p["lux"]
    from Core.Tools.calib_library import corrected
    return corrected(p["lux"], lux_cal())
NOISE, DUST = {}, []


def load_instruments():
    import csv
    import math
    from datetime import datetime
    NOISE.clear(); DUST.clear()
    for d in sorted(NOISE_DIR.glob("Auto_*")):
        f = next((d / "Auto_Leq").glob("*.rnd"), None)
        if f is None:
            continue
        rows = list(csv.reader(open(f, encoding="latin-1")))
        info = {r[0].strip(): r[1].strip() for r in rows if len(r) > 1}
        hdr = next(r for r in rows if len(r) > 3 and r[1].strip() == "Main")
        leq = next(r for r in rows if r and r[0].strip() == "Leq")
        vals = {h.strip(): v.strip() for h, v in zip(hdr, leq)}
        mt = info.get("Measurement Time", "")
        secs = sum(float(x) * k for x, k in zip(mt.split()[-1].split(":"), (3600, 60, 1))) if mt else 0
        main = vals.get("Main", "-.-")
        if main in ("-.-", ""):  # đo dở (< 1 phút): lấy Leq của Lp cuối
            lp = next((d / "Auto_Lp_01").glob("*.rnd"))
            lr = [r for r in csv.reader(open(lp, encoding="latin-1")) if r and r[0].strip().isdigit()]
            main = lr[-1][3].strip()
        octv = []
        for _, parts in OCT_BANDS:
            e = sum(10 ** (float(vals[b]) / 10) for b in parts if vals.get(b, "-.-") not in ("-.-", ""))
            octv.append(round(10 * math.log10(e), 1) if e else None)
        NOISE[str(int(d.name.split("_")[1]))] = dict(
            start=datetime.strptime(info["Start Time"], "%Y/%m/%d %H:%M:%S"), leq=float(main), secs=secs,
            octave=octv)
    for r in list(csv.reader(open(DUST_CSV, encoding="latin-1")))[1:]:
        if len(r) < 7:
            continue
        ts = datetime.strptime(r[0].strip() + " " + r[1].strip(), "%Y-%m-%d %H:%M:%S")
        DUST.append(dict(ts=ts, pm1=float(r[2]), pm25=float(r[3]), pm4=float(r[4]), pm10=float(r[5]),
                         tsp=float(r[6]), used=None))


def _addnote(p, txt):
    p["note"] = (p["note"] + "; " if p["note"] else "") + txt


def attach_measurements():
    """Ồn theo số file Rion; bụi theo ĐÚNG giờ:phút hiển thị trên máy Aerocet ghi trên phiếu
    (người dùng chốt 23/11/2026: "bụi trong ghi chép t ghi theo thời gian hiển thị trên máy")."""
    from collections import defaultdict
    from datetime import datetime as _dt
    load_instruments()
    room_dates = defaultdict(Counter)
    for p in P:
        p["noise_val"] = p["dust_val"] = p["dust_ts"] = p["dust_pm4"] = None
        n = NOISE.get(p["noise"]) if p["noise"] else None
        if p["noise"] and not n:
            _addnote(p, f"không có file ồn {p['noise']}")
            p["uncertain"].add("noise")
        if n:
            p["noise_val"] = n["leq"]
            if n["secs"] < 59:
                _addnote(p, f"file ồn {p['noise']} chỉ đo {n['secs']:.1f} s")
                p["uncertain"].add("noise")
            p["date"] = p["date"] or n["start"].strftime("%d/%m/%Y")
            room_dates[p["room"]][n["start"].date()] += 1
    # Ghép bụi 2 lượt: (1) đúng giờ:phút cùng ngày đo; (2) gần nhất trong [-1,5; +2,5] phút cùng ngày
    # (máy lưu giờ lệch 1–2 phút so với giờ ghi phiếu); (3) đúng phút ở ngày khác — tô vàng.
    want = []
    for p in P:
        if not p["dust"]:
            continue
        m = re.match(r"(\d{1,2})h(\d{2})", p["dust"])
        if not m:
            _addnote(p, f"giờ bụi '{p['dust']}' không đọc được")
            p["uncertain"].add("dust")
            continue
        if p["date"]:
            pref = _dt.strptime(p["date"], "%d/%m/%Y").date()
        else:
            mc = room_dates[p["room"]].most_common(1)
            pref = mc[0][0] if mc else None
        want.append((p, int(m.group(1)), int(m.group(2)), pref))

    def take(p, x, how):
        x["used"] = label(p)
        p["dust_ts"] = x["ts"]
        p["dust_val"] = x["tsp"] / 1000.0
        p["dust_pm4"] = x["pm4"] / 1000.0
        p["date"] = p["date"] or x["ts"].strftime("%d/%m/%Y")
        if how:
            _addnote(p, how)
            p["uncertain"].add("dust")

    # lượt 0: theo phòng + ngày — số lần đo máy trong khoảng giờ ghi của phòng đúng bằng số vị trí
    # -> ghép theo thứ tự thời gian (máy thường lưu muộn hơn giờ ghi ~1 phút)
    from collections import defaultdict as _dd
    grp = _dd(list)
    for p, hh, mm, pref in want:
        if pref is not None:
            grp[(p["room"], pref)].append((hh * 60 + mm, p))
    for (room, day), lst in grp.items():
        lst.sort(key=lambda z: z[0])
        lo, hi = lst[0][0] - 1.5, lst[-1][0] + 2.5
        c = sorted((x for x in DUST if x["used"] is None and x["ts"].date() == day
                    and lo <= x["ts"].hour * 60 + x["ts"].minute + x["ts"].second / 60 <= hi),
                   key=lambda x: x["ts"])
        if len(c) == len(lst) and len(lst) > 1:
            for (tm, p), x in zip(lst, c):
                exact = x["ts"].hour * 60 + x["ts"].minute == tm
                take(p, x, "" if exact else f"bụi: máy lưu {x['ts']:%H:%M:%S}, phiếu ghi {p['dust']} (ghép theo thứ tự trong phòng)")
    for p, hh, mm, pref in want:  # lượt 1
        if p["dust_ts"]:
            continue
        c = [x for x in DUST if x["used"] is None and x["ts"].date() == pref
             and x["ts"].hour == hh and x["ts"].minute == mm]
        if c:
            take(p, c[0], "")
    pairs = []
    for p, hh, mm, pref in want:  # lượt 2
        if p["dust_ts"] or pref is None:
            continue
        t0 = _dt.combine(pref, _dt.min.time()).replace(hour=hh, minute=mm)
        for x in DUST:
            if x["used"] is None and x["ts"].date() == pref:
                dm = (x["ts"] - t0).total_seconds() / 60
                if -1.5 <= dm <= 2.5:
                    pairs.append((abs(dm - 0.5), dm, id(p), p, x))
    for _, dm, _, p, x in sorted(pairs, key=lambda z: z[0]):
        if p["dust_ts"] is None and x["used"] is None:
            take(p, x, f"bụi: máy lưu {x['ts']:%H:%M:%S}, phiếu ghi {p['dust']}")
    for p, hh, mm, pref in want:  # lượt 3
        if p["dust_ts"]:
            continue
        c = [x for x in DUST if x["used"] is None and x["ts"].hour == hh and x["ts"].minute == mm]
        if len(c) == 1:
            take(p, c[0], f"bụi: chỉ có lần đo {c[0]['ts']:%d/%m %H:%M} (khác ngày đo {pref:%d/%m})")
        else:
            _addnote(p, f"bụi: Aerocet không có lần đo khớp {p['dust']}")
            p["uncertain"].add("dust")
    for p in P:
        if not p["date"]:
            ds = room_dates[p["room"]]
            if len(ds) == 1:
                p["date"] = next(iter(ds)).strftime("%d/%m/%Y")


def unused_instrument_data():
    used_files = {p["noise"] for p in P if p["noise"]} | {o[2] for o in OCTAVE}
    nz = [(k, v) for k, v in sorted(NOISE.items(), key=lambda kv: int(kv[0])) if k not in used_files]
    du = [x for x in DUST if x["used"] is None and x["tsp"] > 1.0]
    return nz, du



def ecg_fails(vt):
    """Vị trí có tiêu chí Bảng 1–3 không đạt."""
    e = next(x for x in ECG_POS if x[0] == vt)
    lo, hi = (59, 83) if e[4] == "Ngồi" else (72, 99)
    return (not lo <= e[5] <= hi) or (not 25 <= e[6] <= 50) or (not e[7]) \
        or vt in ECG_SIT_FAIL or vt in ECG_STAND_FAIL


def ecg_photo(vt):
    """Ảnh VTn.jpg (Z: Hình ảnh Ecgonomy) -> bản nén, xoay theo EXIF (giữ dọc như form 2025)."""
    from PIL import Image, ImageOps
    src = OUT_DIR / "Ecgonomy" / "Photo" / f"VT{vt}.jpg"
    if not src.exists():
        return None
    dst = OUT_DIR / "Ecgonomy" / "Photo" / "_optimized" / f"VT{vt}.jpg"
    if not dst.exists() or dst.stat().st_mtime < src.stat().st_mtime:
        dst.parent.mkdir(parents=True, exist_ok=True)
        im = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
        im.thumbnail((600, 800))
        im.save(dst, quality=85)
    return dst


# ----------------------------------------------------------------------------------------------
# Dựng TBKQ
# ----------------------------------------------------------------------------------------------
def build_tbkq():
    d = docx.Document(str(SRC))
    T = list(d.tables)
    stats = {}

    # --- Header các section: số / ngày
    for s in d.sections:
        for t in s.header.tables:
            for r in t.rows:
                cs = unique_cells(r)
                for c in cs:
                    if "0334N2.25DG" in c.text:
                        set_text(c, f"{CODE}/MTLĐ")
                    elif c.text.strip() == "30/06/2025":
                        set_text(c, TODAY.strftime("%d/%m/%Y"))

    # --- Bìa (T0)
    t0 = T[0]
    cs = unique_cells(t0.rows[6])
    set_text(cs[1], f"Ngày {TODAY.day:02d}")
    set_text(cs[2], f"tháng {TODAY.month:02d}")
    set_text(cs[3], f"năm {TODAY.year}")
    set_text(unique_cells(t0.rows[10])[0],
             "TRUNG TÂM KỸ THUẬT TIÊU CHUẨN ĐO LƯỜNG CHẤT LƯỢNG 3 – KHU THÍ NGHIỆM CÁT LÁI")
    set_text(unique_cells(t0.rows[11])[1],
             "Lô C5, đường K1, Khu công nghiệp Cát Lái, phường Cát Lái, Thành phố Hồ Chí Minh")
    set_text(unique_cells(t0.rows[13])[0], f"Năm {TODAY.year}")

    # --- T1 số / ngày
    cs = unique_cells(T[1].rows[1])
    set_text(cs[0], f"Số: {CODE}/MTLĐ")
    set_text(cs[1], date_line(TODAY))   # ghi đủ, 1 dòng (Core/Tools/mtld_form.py, 05/12/2026)
    fit_one_line(cs[1])

    # --- T2 thông tin chung
    t2 = T[2]
    set_text(unique_cells(t2.rows[2])[0], "Địa chỉ: 49 Pasteur, phường Sài Gòn, Thành phố Hồ Chí Minh")
    set_text(unique_cells(t2.rows[4])[0],
             "Do Ông: Nguyễn Xuân Nam làm đại diện đã tiến hành quan trắc môi trường lao động tại:\n"
             "Trung tâm Kỹ thuật Tiêu chuẩn Đo lường Chất lượng 3 (QUATEST 3) – Khu thí nghiệm Cát Lái\n"
             "Địa chỉ: Lô C5, đường K1, Khu công nghiệp Cát Lái, phường Cát Lái, Thành phố Hồ Chí Minh")
    set_text(unique_cells(t2.rows[7])[0], f"Thời gian thực hiện : từ ngày 18/11/2026 đến ngày {DOTS}", hl=True)  # 18-19/11 theo giờ máy Rion/Aerocet; HKĐ, Ecgonomy chưa làm
    # 2026 chỉ làm Khu thí nghiệm Cát Lái -> bỏ 2 dòng "VP 64 Lê Hồng Phong", "Cát Lái" (đã ghi ở dòng trên) của form 2025
    remove_rows(t2, 5, 7)
    # thiết bị (hàng 16..23 -> danh sách 2026)
    equip = [
        ("Vi khí hậu", "Máy đo nhiệt độ, độ ẩm Testo 625 – Germany"),
        ("", "Máy đo nhiệt độ, độ ẩm skSATO – Japan"),
        ("", "Máy đo tốc độ gió Climomaster 6533 – 2G  –  Japan"),
        ("Độ sáng", "Máy đo độ sáng Testo 440 Kit Lux – Germany"),
        ("Tiếng ồn", "Máy đo độ ồn RION NL 53 (Class 1) – Japan"),
        ("Bụi", "Máy đo độ bụi khối lượng Metone Aerocet 831 – USA"),
        ("CO2", "Máy đo nồng độ CO2 Testo 440 – Germany"),
        ("Hơi khí độc", "Bơm lấy mẫu Buck Genie – USA"),
        ("", "Bơm lấy mẫu SKC PCXR8 – USA"),
        ("", "Bơm lấy mẫu Kitagawa ASP 1200 – Japan"),
        ("", "Impinger + Cassette"),
        ("Vi sinh", "Thiết bị lấy mẫu vi sinh Buck – Bio Culture B30120 – USA"),
        ("Ecgonomy", "Thước dây, thước đo góc"),
    ]
    rows = list(t2.rows)
    proto = copy.deepcopy(rows[14]._tr)
    anchor = rows[22]._tr
    for r in rows[14:22]:
        r._tr.getparent().remove(r._tr)
    for grp, name in equip:
        tr = copy.deepcopy(proto)
        anchor.addprevious(tr)
        cs = unique_cells(docx.table._Row(tr, t2))
        set_text(cs[1], grp)
        equipment_row(cs, grp)   # dòng cùng nhóm: không chấm đầu dòng
        set_text(cs[3], name, hl=("skSATO" in name))
    # danh mục yếu tố (hàng sau "Thực hiện quan trắc …")
    for r in t2.rows:
        cs = unique_cells(r)
        if len(cs) >= 4 and cs[1].text.strip() == "Hơi khí độc" and ":" in cs[2].text:
            chems = sorted({c for _, _, c in HKD}, key=lambda s: s.lower())
            set_text(cs[3], "CO2 phát sinh từ người lao động; " + ", ".join(chems)
                     + "\nVi sinh: nấm mốc trong không khí\nEcgonomy: OWAS, vị trí lao động")
        if len(cs) >= 4 and cs[1].text.strip() == "Yếu tố vật lý":
            set_text(cs[3], "Tiếng ồn, ánh sáng")

    # --- T3 vi khí hậu
    t3 = T[3]
    # ngày đo theo giờ máy Rion / Aerocet (vi khí hậu đo cùng lúc); VS, DT, Kho, RQ không có file máy
    set_text(unique_cells(t3.rows[3])[0], "Trong nhà\nNgày 18/11/2026, 19/11/2026")
    vkh = [p for p in P if p["t"] is not None or p["rh"] is not None or p["v"] is not None]
    cnt = Counter()

    def w3(row, i, p):
        cs = unique_cells(row)
        set_text(cs[0], str(i))
        set_text(cs[1], label(p), hl=("loc" in p["uncertain"]))
        for (val, lo, hi, nd, key, ci) in ((p["t"], 20, 34, 1, "t", 2), (p["rh"], 40, 80, 1, "rh", 4),
                                           (p["v"], 0.1, 1.5, 2, "v", 6)):
            if val is None:
                if key == "t" and "t" in p["uncertain"]:
                    set_text(cs[ci], DOTS, hl=True); set_text(cs[ci + 1], DOTS, hl=True)
                    cnt[key + "_n"] += 1
                else:
                    set_text(cs[ci], "-"); set_text(cs[ci + 1], "-")
                continue
            ok = lo <= val <= hi
            cnt[key + "_n"] += 1
            cnt[key + ("_ok" if ok else "_ng")] += 1
            txt = vn(val, nd)
            h = key in p["uncertain"]
            if ok:
                set_text(cs[ci], txt, bold=False, hl=h); set_text(cs[ci + 1], "-", bold=False)
            else:
                set_text(cs[ci], "-", bold=False); set_text(cs[ci + 1], txt, bold=True, hl=h)

    fill_rows(t3, 4, find_total(t3), vkh, w3)
    set_total(t3, find_total(t3), [n2(cnt["t_ok"]), n2(cnt["t_ng"]), n2(cnt["rh_ok"]), n2(cnt["rh_ng"]),
                                   n2(cnt["v_ok"]), n2(cnt["v_ng"])])
    set_summary_lines(T[4], 1, [
        f"Tổng số mẫu nhiệt độ: {n2(cnt['t_n'])} mẫu",
        f"Tổng số mẫu nhiệt độ vượt giới hạn cho phép: {n2(cnt['t_ng'])} mẫu",
        f"Tổng số mẫu độ ẩm: {n2(cnt['rh_n'])} mẫu",
        f"Tổng số mẫu độ ẩm vượt giới hạn cho phép: {n2(cnt['rh_ng'])} mẫu",
        f"Tổng số mẫu tốc độ gió: {n2(cnt['v_n'])} mẫu",
        f"Tổng số mẫu tốc độ gió vượt giới hạn cho phép: {n2(cnt['v_ng'])} mẫu",
    ])
    stats.update(t=(cnt["t_n"], cnt["t_ok"], cnt["t_ng"]), rh=(cnt["rh_n"], cnt["rh_ok"], cnt["rh_ng"]),
                 v=(cnt["v_n"], cnt["v_ok"], cnt["v_ng"]))

    # --- T5 ánh sáng (≥ 300)
    t5 = T[5]
    cs = unique_cells(t5.rows[1])
    set_text(cs[-1], "≥ 300")
    lx = [p for p in P if p["lux"] is not None]
    c5 = Counter()

    def w5(row, i, p):
        ok = round(lux_val(p)) >= 300
        c5["ok" if ok else "ng"] += 1
        two_col(row, i, label(p), vn_int(lux_val(p)), not ok, hl=("lux" in p["uncertain"]))
        if "loc" in p["uncertain"]:
            unique_cells(row)[1].paragraphs[0].runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW

    tot5 = find_total(t5)
    fill_rows(t5, 3, tot5, lx, w5)
    tot5 = find_total(t5)
    if tot5 is not None:
        set_total(t5, tot5, [n2(c5["ok"]), n2(c5["ng"])])
    n = len(t5.rows)
    set_text(unique_cells(t5.rows[n - 2])[0], f"Tổng số mẫu ánh sáng: {n2(len(lx))} mẫu")
    set_text(unique_cells(t5.rows[n - 1])[0], f"Tổng số mẫu ánh sáng vượt giới hạn cho phép: {n2(c5['ng'])} mẫu")
    stats["lux"] = (len(lx), c5["ok"], c5["ng"])

    # --- T6 ồn chung (≤ 85) — chưa có số dBA (chỉ có tên file Rion)
    t6 = T[6]
    nz = [p for p in P if p["noise"] is not None]
    c6 = Counter()

    def w6(row, i, p):
        if p["noise_val"] is not None:
            ok = p["noise_val"] <= NOISE_LIM  # phòng thí nghiệm: QCVN 24:2016 mức (2) <= 80 dBA (như 2025)
            c6["ok" if ok else "ng"] += 1
            two_col(row, i, label(p), vn(p["noise_val"], 1) + "⁽²⁾", not ok, hl=("noise" in p["uncertain"]))
            if "loc" in p["uncertain"]:
                unique_cells(row)[1].paragraphs[0].runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW
        else:
            c6["miss"] += 1
            two_col(row, i, f"{label(p)} (file {p['noise']})", DOTS, False)

    tot6 = find_total(t6)
    fill_rows(t6, 3, tot6, nz, w6)
    tot6 = find_total(t6)
    set_total(t6, tot6, [n2(c6["ok"]), n2(c6["ng"])])
    n = len(t6.rows)
    set_text(unique_cells(t6.rows[n - 2])[0], f"Tổng số mẫu độ ồn: {n2(len(nz))} mẫu")
    set_text(unique_cells(t6.rows[n - 1])[0], f"Tổng số mẫu độ ồn vượt giới hạn cho phép: {n2(c6['ng'])} mẫu")
    stats["noise"] = (len(nz), c6["ok"], c6["ng"])

    # --- T7 ồn dải tần
    t7 = T[7]

    def w7(row, i, it):
        cs = unique_cells(row)
        set_text(cs[0], str(i))
        set_text(cs[1], f"{it[0]} - {it[1]}", hl=("?" in it[1]))
        n_ = NOISE.get(it[2])
        if not n_:
            for c in cs[2:]:
                set_text(c, DOTS, hl=True)
            return
        vals = [n_["leq"]] + n_["octave"]
        bad = False
        for c, v, lm in zip(cs[2:], vals, [85] + OCT_LIM):
            over = v is not None and v > lm
            bad = bad or over
            set_text(c, vn(v, 1) if v is not None else "-", bold=over)
        c7["ng" if bad else "ok"] += 1

    c7 = Counter()
    fill_rows(t7, 3, None, OCTAVE, w7)
    set_summary_lines(T[8], 1, [f"Tổng số mẫu độ ồn theo dải tần: {n2(len(OCTAVE))} mẫu",
                                f"Tổng số mẫu độ ồn vượt giới hạn cho phép: {n2(c7['ng'])} mẫu"])
    stats["octave"] = (len(OCTAVE), c7["ok"], c7["ng"])

    # --- T9 bụi hô hấp — chưa có số (chỉ có giờ đo Aerocet)
    t9 = T[9]
    set_text(unique_cells(t9.rows[0])[-1], "Bụi toàn phần (mg/m3)")
    du = [p for p in P if p["dust"] is not None]
    c9 = Counter()

    def w9(row, i, p):
        if p["dust_val"] is None:
            c9["miss"] += 1
            two_col(row, i, f"{label(p)} ({p['dust']})", DOTS, False)
            return
        ok = p["dust_val"] <= 8.0
        c9["ok" if ok else "ng"] += 1
        two_col(row, i, label(p), vn(p["dust_val"], 3) + "⁽¹⁾", not ok, hl=("dust" in p["uncertain"]))
        if "loc" in p["uncertain"]:
            unique_cells(row)[1].paragraphs[0].runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW

    tot9 = find_total(t9)
    fill_rows(t9, 3, tot9, du, w9)
    tot9 = find_total(t9)
    if tot9 is not None:
        set_total(t9, tot9, [n2(c9["ok"]) if not c9["miss"] else DOTS, n2(c9["ng"])])
    rows = list(t9.rows)
    for r in rows:
        tx = r.cells[0].text
        if tx.startswith("Tổng số mẫu bụi") and "vượt" not in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu bụi toàn phần: {n2(len(du))} mẫu")
        elif tx.startswith("Tổng số mẫu bụi") and "vượt" in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu bụi toàn phần vượt giới hạn cho phép: {n2(c9['ng'])} mẫu")
    stats["dust"] = (len(du), c9["ok"], c9["ng"], c9["miss"])
    for p_ in d.paragraphs:
        if p_.text.strip() == "Bụi không chứa Silic":
            pass

    # --- T10 CO2 (≤ 9000 mg/m3)
    t10 = T[10]
    cc = [p for p in P if p["co2"] is not None]
    c10 = Counter()

    def w10(row, i, p):
        mg = co2_mg(p["co2"])
        ok = mg <= 9000
        c10["ok" if ok else "ng"] += 1
        two_col(row, i, f"{label(p)}", vn_int(mg), not ok, hl=("co2" in p["uncertain"]))

    tot10 = find_total(t10)
    fill_rows(t10, 3, tot10, cc, w10)
    tot10 = find_total(t10)
    if tot10 is not None:
        set_total(t10, tot10, [n2(c10["ok"]), n2(c10["ng"])])
    for r in t10.rows:
        tx = r.cells[0].text
        if tx.startswith("Tổng số mẫu CO2") and "vượt" not in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu CO2: {n2(len(cc))} mẫu")
        elif tx.startswith("Tổng số mẫu CO2") and "vượt" in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu CO2 vượt giới hạn cho phép: {n2(c10['ng'])} mẫu")
    stats["co2"] = (len(cc), c10["ok"], c10["ng"])

    # --- HKĐ + vi sinh + kim loại (T11..T31): thay bằng 1 bảng kế hoạch, kết quả để trống
    from Core.Tools.mtld_calc import lookup_chemical_limit
    body = d.element.body
    first_rm, last_rm = T[11]._tbl, T[31]._tbl
    started = False
    to_remove = []
    for el in list(body.iterchildren()):
        if el is first_rm:
            started = True
        if started:
            to_remove.append(el)
        if el is last_rm:
            break
    anchor_el = to_remove[0]
    # Bảng HKĐ dựng từ bảng CO2 (cùng kiểu 4 cột) -> 5 cột? Giữ 4 cột: Vị trí | Giới hạn | đạt | không đạt
    hk_tbl = copy.deepcopy(t10._tbl)
    anchor_el.addprevious(hk_tbl)
    hk = docx.table.Table(hk_tbl, d)
    set_text(unique_cells(hk.rows[0])[0], "Giới hạn cho phép theo QCVN 03:2019/BYT,\nQCVN 01:2025/BYT,\nQĐ 3733/2002/QĐ-BYT (a)")
    set_text(unique_cells(hk.rows[0])[-1], "Nồng độ (mg/m3)")
    set_text(unique_cells(hk.rows[1])[-1], "Theo từng chất (cột Vị trí)")
    items = []
    for room, area, chem in HKD + [(r, a, c) for r, a, c in VISINH]:
        if chem == "Nấm mốc":
            lim = "CFU/m3 – mức theo WHO 957:2010"
        elif chem.startswith("Hơi kim loại"):
            lim = "Mn ≤ 0,3; Ni ≤ 0,05; Cd ≤ 0,01; Pb ≤ 0,05; Hg ≤ 0,02"
        else:
            info = lookup_chemical_limit(chem)
            ok = info.get("found") and info.get("name", "").lower().replace("-", "") in chem.lower().replace("-", "")
            lim = f"≤ {vn(info['effective_limit'], 2).rstrip('0').rstrip(',')}" if ok else "−"
        items.append((room, area, chem, lim))

    def whk(row, i, it):
        room, area, chem, lim = it
        two_col(row, i, f"{room} - {area}: {chem} ({lim})", DOTS, False)

    tot = find_total(hk)
    fill_rows(hk, 3, tot, items, whk)
    tot = find_total(hk)
    if tot is not None:
        set_total(hk, tot, [DOTS, DOTS])
    for r in hk.rows:
        tx = r.cells[0].text
        if tx.startswith("Tổng số mẫu CO2") and "vượt" not in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu hơi khí độc (kế hoạch): {n2(len(HKD))} mẫu; vi sinh: {n2(len(VISINH))} mẫu")
        elif tx.startswith("Tổng số mẫu CO2") and "vượt" in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu vượt giới hạn cho phép: {DOTS} mẫu", hl=True)
    for el in to_remove:
        body.remove(el)

    # --- Ecgonomy: OWAS (1 bảng / vị trí, kèm ảnh VTn), Bảng 1–3 vị trí lao động; trí óc: chỗ trống
    T = list(d.tables)
    owas = [t for t in T if t.rows[0].cells[0].text.startswith("VỊ TRÍ ĐÁNH GIÁ")]
    proto_tbl = copy.deepcopy(owas[0]._tbl)
    sep = owas[0]._tbl.getnext()
    proto_sep = copy.deepcopy(sep) if sep is not None and sep.tag == qn("w:p") else None
    anchor = owas[0]._tbl
    marker = copy.deepcopy(proto_sep) if proto_sep is not None else d.add_paragraph()._p
    anchor.addprevious(marker)
    for t in owas:
        nx = t._tbl.getnext()
        while nx is not None and nx.tag == qn("w:p") and not "".join(nx.itertext()).strip() and nx.getnext() is not None \
                and nx.getnext().tag == qn("w:tbl") and any(nx.getnext() is o._tbl for o in owas):
            nn = nx.getnext(); nx.getparent().remove(nx); nx = nn
            break
        t._tbl.getparent().remove(t._tbl)
    st_ecg = Counter()
    for vt, room, area, name, pos, h, dist, ang in ECG_POS:
        lung, tay, chan, vat, grp = ECG_OWAS.get(vt, (1, 1, 1, 1, 1))
        tr_ = copy.deepcopy(proto_tbl)
        marker.addprevious(tr_)
        if proto_sep is not None:
            marker.addprevious(copy.deepcopy(proto_sep))
        tb = docx.table.Table(tr_, d._body)
        lab = f"VT{vt} – {area} – {name}"
        set_text(tb.cell(1, 0), lab)
        # ô mã đã chọn từng nhóm (cột 4) và nhóm OWAS (cột 5)
        for row_i, val in ((2, lung), (7, tay), (11, chan), (19, vat)):
            set_text(tb.cell(row_i, 4), str(val))
        set_text(tb.cell(1, 5), str(grp))
        limited = ecg_fails(vt)
        st_ecg["owas_ok" if grp == 1 else "owas_ng"] += 1
        if limited:
            nx_, kn_ = (f"Xếp loại theo OWAS nhóm {grp}, tuy nhiên vị trí lao động còn hạn chế",
                        "Vị trí lao động cần cải thiện, xem thêm tại mục 2 đánh giá vị trí lao động")
        else:
            nx_, kn_ = (f"Xếp loại theo OWAS nhóm {grp}, chưa cần cải tiến", "Chưa cần giải pháp")
        cs = unique_cells(tb.rows[23])
        set_text(cs[0], nx_)
        set_text(cs[-1], kn_)
        # ảnh
        img = ecg_photo(vt)
        c_img = tb.cell(1, 1)
        for dr in c_img._tc.xpath(".//w:drawing"):
            r_ = dr.getparent()
            r_.getparent().remove(r_)
        if img:
            par = c_img.paragraphs[0]
            par.add_run().add_picture(str(img), width=docx.shared.Cm(5.3))
            for sr in tb._tbl.xpath(".//a:srcRect"):
                sr.attrib.clear()
        else:
            set_text(c_img, DOTS, hl=True)
    marker.getparent().remove(marker)

    T = list(d.tables)
    b1 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 1")
    b2 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 2")
    b3 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 3")
    c1 = Counter()

    def wb1(row, i, e):
        vt, room, area, name, pos, h, dist, ang = e
        cs = unique_cells(row)
        set_text(cs[0], str(i)); set_text(cs[1], f"VT{vt} - {area} - {name}", hl=(vt in ECG_NOTES)); set_text(cs[2], pos)
        lo, hi = (59, 83) if pos == "Ngồi" else (72, 99)
        for (val, ok, ci, key) in ((h, lo <= h <= hi, 3, "h"), (dist, 25 <= dist <= 50, 5, "d")):
            c1[key + ("ok" if ok else "ng")] += 1
            set_text(cs[ci], str(val) if ok else "", bold=False, hl=(vt == 10 and key == "h"))
            set_text(cs[ci + 1], "" if ok else str(val), bold=not ok, hl=(vt == 10 and key == "h"))
        c1["gok" if ang else "gng"] += 1
        set_text(cs[7], "Đ" if ang else ""); set_text(cs[8], "" if ang else "KĐ")

    fill_rows(b1, 5, find_total(b1), ECG_POS, wb1)
    set_total(b1, find_total(b1), [n2(c1["hok"]), n2(c1["hng"]), n2(c1["dok"]), n2(c1["dng"]), n2(c1["gok"]), n2(c1["gng"])])
    c2 = Counter()
    sit = [e for e in ECG_POS if e[4] == "Ngồi"]

    def wb2(row, i, e):
        vt = e[0]; fl = ECG_SIT_FAIL.get(vt, {})
        cs = unique_cells(row)
        set_text(cs[0], str(i)); set_text(cs[1], f"VT{vt} - {e[2]} - {e[3]}"); set_text(cs[2], e[4])
        for key, ci, txt in (("rong", 3, "> 60"), ("san", 5, "> 65"), ("goi", 7, "> 45")):
            if key in fl:
                c2[key + "ng"] += 1; set_text(cs[ci], ""); set_text(cs[ci + 1], str(fl[key]), bold=True)
            else:
                c2[key + "ok"] += 1; set_text(cs[ci], txt); set_text(cs[ci + 1], "")

    fill_rows(b2, 5, find_total(b2), sit, wb2)
    set_total(b2, find_total(b2), [n2(c2[k]) for k in ("rongok", "rongng", "sanok", "sanng", "goiok", "going")])
    c3 = Counter()
    stand = [e for e in ECG_POS if e[4] == "Đứng"]

    def wb3(row, i, e):
        vt = e[0]; fl = ECG_STAND_FAIL.get(vt, {})
        cs = unique_cells(row)
        set_text(cs[0], str(i)); set_text(cs[1], f"VT{vt} - {e[2]} - {e[3]}"); set_text(cs[2], e[4])
        for key, ci, txt in (("sau", 3, "> 15"), ("cao", 5, "> 15"), ("lung", 7, "> 90")):
            if key in fl:
                c3[key + "ng"] += 1; set_text(cs[ci], ""); set_text(cs[ci + 1], str(fl[key]), bold=True)
            else:
                c3[key + "ok"] += 1; set_text(cs[ci], txt); set_text(cs[ci + 1], "")

    fill_rows(b3, 5, find_total(b3), stand, wb3)
    set_total(b3, find_total(b3), [n2(c3[k]) for k in ("sauok", "saung", "caook", "caong", "lungok", "lungng")])
    ok_ = st_ecg["owas_ok"] + sum(v for k, v in (c1 + c2 + c3).items() if k.endswith("ok"))
    ng_ = st_ecg["owas_ng"] + sum(v for k, v in (c1 + c2 + c3).items() if k.endswith("ng"))
    stats["ecg"] = (ok_ + ng_, ok_, ng_)

    # bỏ đoạn trống dồn trước các tiêu đề mục Ecgonomy (tránh khoảng trắng lớn đầu trang)
    from Core.Styling.elements import is_blank_paragraph
    for p_ in list(d.paragraphs):
        if p_.text.strip().startswith(("Đánh giá vị trí lao động", "Đánh giá gánh nặng lao động trí óc")):
            prev = p_._p.getprevious()
            while prev is not None and prev.tag == qn("w:p") and not prev.xpath(".//w:sectPr")                     and is_blank_paragraph(prev):
                pp = prev.getprevious(); prev.getparent().remove(prev); prev = pp

    # trí óc: bỏ bảng 2025, ghi chỗ trống
    for t in list(d.tables):
        if t.rows[0].cells[0].text.strip() == "STT" and "Tên nhân viên" in t.rows[0].cells[2].text:
            t._tbl.getparent().remove(t._tbl)
    for p_ in d.paragraphs:
        if p_.text.strip().startswith("Đánh giá gánh nặng lao động trí óc"):
            new = copy.deepcopy(p_._p)
            for np_ in new.iter(qn("w:numPr")):
                np_.getparent().remove(np_)
                break
            p_._p.addnext(new)
            set_text(docx.text.paragraph.Paragraph(new, p_._parent),
                     f"{DOTS} Kế hoạch 2026 không ghi chỉ tiêu này — xác nhận có thực hiện không.", bold=False, hl=True)

    # --- Bảng tổng hợp
    T = list(d.tables)
    sm = [t for t in T if t.rows[0].cells[0].text.startswith("TỔNG HỢP KẾT QUẢ")][0]

    def put(row, tot, ok, ng):
        cs = unique_cells(row)
        vals = [tot, ok, ng]
        for c, v in zip(cs[-3:], vals):
            set_text(c, v, hl=(v == DOTS))

    rows = list(sm.rows)
    hk_counts = Counter(c for _, _, c in HKD)
    for r in rows:
        cs = unique_cells(r)
        name = cs[1].text.strip() if len(cs) > 1 else ""
        if name == "Nhiệt độ":
            put(r, *(n2(x) for x in stats["t"]))
        elif name == "Độ ẩm":
            put(r, *(n2(x) for x in stats["rh"]))
        elif name == "Tốc độ gió":
            put(r, *(n2(x) for x in stats["v"]))
        elif name == "Ánh sáng":
            put(r, *(n2(x) for x in stats["lux"]))
        elif "Bụi hô hấp" in name:
            set_text(cs[-6] if len(cs) >= 8 else cs[2], "-")
            set_text(cs[1], " –  Bụi toàn phần")  # thống nhất với bảng bụi (TSP, như 2025)
            dd = stats["dust"]
            for c, v in zip(cs[-6:], ["-", n2(dd[0]), "-", n2(dd[1]) if not dd[3] else DOTS, "-", n2(dd[2])]):
                set_text(c, v, hl=(v == DOTS))
        elif "Ồn chung" in name:
            put(r, *(n2(x) for x in stats["noise"]))
        elif "Ồn dải tần" in name:
            put(r, *(n2(x) for x in stats["octave"]))
        elif name == "CO2":
            put(r, *(n2(x) for x in stats["co2"]))
        elif name == "Ecgonomy":
            put(r, *(n2(x) for x in stats["ecg"]))
    # hàng hơi khí độc: xóa hàng 2025, thêm theo kế hoạch 2026
    rows = list(sm.rows)
    idx_co2 = next(i for i, r in enumerate(rows) if len(unique_cells(r)) > 1 and unique_cells(r)[1].text.strip() == "CO2")
    idx_ecg = next(i for i, r in enumerate(rows) if len(unique_cells(r)) > 1 and unique_cells(r)[1].text.strip() == "Ecgonomy")
    proto = copy.deepcopy(rows[idx_co2 + 1]._tr)
    anchor = rows[idx_ecg]._tr
    for r in rows[idx_co2 + 1:idx_ecg]:
        r._tr.getparent().remove(r._tr)
    order = list(OrderedDict.fromkeys(c for _, _, c in HKD))
    for chem in order + ["Nấm mốc trong không khí"]:
        tr = copy.deepcopy(proto)
        anchor.addprevious(tr)
        row = docx.table._Row(tr, sm)
        cs = unique_cells(row)
        nm = chem if chem.startswith(("Hơi", "Nấm", "Dầu")) else f"Hơi {chem}"
        if chem == "Dầu khoáng":
            nm = "Hơi dầu khoáng"
        set_text(cs[1], nm)
        put(row, n2(hk_counts.get(chem, len(VISINH))), DOTS, DOTS)
    tot = find_total(sm)
    total_n = (stats["t"][0] + stats["rh"][0] + stats["v"][0] + stats["lux"][0] + stats["dust"][0]
               + stats["noise"][0] + stats["octave"][0] + stats["co2"][0] + len(HKD) + len(VISINH) + stats["ecg"][0])
    put(sm.rows[tot], n2(total_n), DOTS, DOTS)
    stats["total"] = total_n

    # --- Khuyến nghị: chờ kết quả cuối
    kn = [t for t in T if t.rows[0].cells[0].text.startswith("KHUYẾN NGHỊ")][0]
    for r in list(kn.rows)[1:6]:
        cs = unique_cells(r)
        head = cs[0].text.split("\n")[0]
        set_text(cs[0], f"{head}\n{DOTS} (viết sau khi có đủ kết quả ồn, bụi, HKĐ, Ecgonomy)", hl=True)
    for r in list(kn.rows)[-1:]:
        cs = unique_cells(r)
        set_text(cs[-1], cs[-1].text, hl=True)  # người ký lãnh đạo — xác nhận

    TBKQ_DIR.mkdir(parents=True, exist_ok=True)
    out = TBKQ_DIR / f"TBKQ - viet - mtld - {CODE}.docx"
    d.save(str(out))
    return out, stats


# ----------------------------------------------------------------------------------------------
# Excel số liệu chép tay
# ----------------------------------------------------------------------------------------------
def build_xlsx():
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from Core.Tools.excel_borders import thin_outside_borders

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Do truc tiep"
    hdr = ["STT", "Phòng", "Khu vực / vị trí", "Trang scan", "Ngày", "t (°C)", "RH (%)", "Gió (m/s)",
           "Ánh sáng (Lux)", "Ồn - số file Rion", "Ồn Leq (dBA)", "Bụi - giờ ghi phiếu", "Bụi - giờ trên máy",
           "PM4 (µg/m3)", "TSP (µg/m3)", "Bụi toàn phần (mg/m3)", "CO2 (ppm)", "CO2 (mg/m3)",
           "Ghi chú / đọc chưa chắc", "Máy đo ánh sáng", "Ánh sáng sau hiệu chỉnh (Lux)"]
    ws.append(hdr)
    yl = PatternFill("solid", fgColor="FFFF00")
    for i, p in enumerate(P, 1):
        r = i + 1
        ws.append([i, p["room"], p["loc"], p["page"], p["date"] or "", p["t"], p["rh"], p["v"], p["lux"],
                   p["noise"], p["noise_val"], p["dust"],
                   p["dust_ts"].strftime("%d/%m/%Y %H:%M:%S") if p.get("dust_ts") else None,
                   p["dust_pm4"] * 1000 if p.get("dust_pm4") is not None else None,
                   p["dust_val"] * 1000 if p.get("dust_val") is not None else None,
                   None, p["co2"], None, p["note"]])
        if p.get("dust_val") is not None:
            ws.cell(r, 16, f"=ROUND(O{r}/1000,3)")
        if p["co2"] is not None:
            ws.cell(r, 18, f"=ROUND(Q{r}*0.0409*44.02,0)")
        if p["lux"] is not None:
            if p["room"] in LUX_MAY2_ROOMS:
                ws.cell(r, 20, "Testo 440 - máy 2 (không có bảng HC)")
                ws.cell(r, 21, f"=I{r}")
            else:
                tb = lux_cal()
                n = len(tb)
                ws.cell(r, 20, f"Testo 440 MT38-1 ({LUX_CERT})")
                if p["lux"] <= tb[0][0]:
                    ws.cell(r, 21, f"=ROUND(I{r}-HieuChuan!$C$2,1)")
                elif p["lux"] >= tb[-1][0]:
                    ws.cell(r, 21, f"=ROUND(I{r}-HieuChuan!$C${n + 1},1)")
                else:
                    k = next(j for j in range(n - 1) if tb[j][0] <= p["lux"] <= tb[j + 1][0])
                    a, b = k + 2, k + 3
                    ws.cell(r, 21, f"=ROUND(I{r}-FORECAST(I{r},HieuChuan!$C${a}:$C${b},HieuChuan!$A${a}:$A${b}),1)")
        colmap = {"t": 6, "rh": 7, "lux": 9, "noise": 11, "dust": 13, "co2": 17, "loc": 3}
        for k in p["uncertain"]:
            if k in colmap:
                ws.cell(r, colmap[k]).fill = yl
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    hc = wb.create_sheet("HieuChuan")
    hc.append(["Chỉ thị (lx)", "Chuẩn (lx)", "Sai số (lx)", f"Testo 440 MT38-1 - giấy {LUX_CERT} ngày 17/04/2026"])
    for row_ in lux_cal():
        hc.append(list(row_))
    hc.sheet_state = "hidden"
    for col, w in zip("ABCDEFGHIJKLMNOPQRSTU", [5, 7, 42, 6, 11, 7, 7, 7, 9, 8, 8, 9, 18, 9, 9, 10, 8, 9, 70, 30, 12]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    wn = wb.create_sheet("On - file Rion")
    wn.append(["Số file", "Bắt đầu", "Thời gian đo (s)", "Leq A (dBA)", "63Hz", "125Hz", "250Hz", "500Hz",
               "1kHz", "2kHz", "4kHz", "8kHz", "Ghép với vị trí"])
    used = {p["noise"]: label(p) for p in P if p["noise"]}
    used.update({o[2]: f"{o[0]} - {o[1]} (dải tần)" for o in OCTAVE})
    for k, v in sorted(NOISE.items(), key=lambda kv: int(kv[0])):
        wn.append([int(k), v["start"].strftime("%d/%m/%Y %H:%M:%S"), v["secs"], v["leq"]] + v["octave"]
                  + [used.get(k, "CHƯA GHÉP")])
        if k not in used:
            for c in wn[wn.max_row]:
                c.fill = yl
    wd = wb.create_sheet("Bui - Aerocet")
    wd.append(["Ngày giờ trên máy", "PM1", "PM2.5", "PM4", "PM10", "TSP (µg/m3)", "Ghép với vị trí"])
    for x in DUST:
        wd.append([x["ts"].strftime("%d/%m/%Y %H:%M:%S"), x["pm1"], x["pm25"], x["pm4"], x["pm10"], x["tsp"],
                   x["used"] or ("(zero / kiểm tra máy)" if x["tsp"] <= 1.0 else "CHƯA GHÉP")])
        if not x["used"] and x["tsp"] > 1.0:
            for c in wd[wd.max_row]:
                c.fill = yl
    for w_ in (wn, wd):
        for c in w_[1]:
            c.font = Font(bold=True)
        w_.column_dimensions["B"].width = 20
        w_.column_dimensions["A"].width = 20
        w_.column_dimensions["M" if w_ is wn else "G"].width = 45

    ws2 = wb.create_sheet("HKD ke hoach")
    ws2.append(["STT", "Phòng", "Khu vực", "Chỉ tiêu", "Bơm", "Kí hiệu mẫu", "Q (L/ph)", "Giờ bắt đầu",
                "Giờ kết thúc", "Số KQTN", "Kết quả (mg/m3)"])
    for i, (r_, a, c) in enumerate(HKD + VISINH, 1):
        ws2.append([i, r_, a, c])
    ws3 = wb.create_sheet("Ecgonomy ke hoach")
    ws3.append(["STT", "Phòng", "Khu vực", "Người LĐ / công việc", "Ngồi/Đứng", "Lưng", "Tay", "Chân",
                "Vật nặng", "Cao bề mặt (cm)", "Mắt–vật (cm)", "Góc nhìn (°)", "(1) cm", "(2) cm", "(3) cm"])
    for i, (r_, a, nm) in enumerate(ECG, 1):
        ws3.append([i, r_, a, nm])
    for w in (ws2, ws3):
        for c in w[1]:
            c.font = Font(bold=True)
        w.column_dimensions["C"].width = 30
        w.column_dimensions["D"].width = 34
    wb.move_sheet("HieuChuan", offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("HieuChuan"))
    thin_outside_borders(wb)
    TH_DIR.mkdir(parents=True, exist_ok=True)
    out = TH_DIR / f"{CODE} - TinhToanMTLD.xlsx"
    wb.save(str(out))
    return out


if __name__ == "__main__":
    attach_measurements()
    x = build_xlsx()
    print("[OK]", x)
    t, st = build_tbkq()
    print("[OK]", t)
    for k, v in st.items():
        print(f"  {k}: {v}")
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import avoid_label_printer, convert_docx_to_pdf, _restore_default_printer
        PDF_DIR.mkdir(parents=True, exist_ok=True)
        avoid_label_printer()
        try:
            print("[OK]", convert_docx_to_pdf(str(t), str(PDF_DIR / (t.stem + ".pdf")), add_bg=False))
        finally:
            _restore_default_printer()
