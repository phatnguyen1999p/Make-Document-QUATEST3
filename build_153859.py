# -*- coding: utf-8 -*-
"""
build_153859.py — Hồ sơ Q326D153859: Quan trắc môi trường lao động — Chi nhánh Công ty TNHH SB Telecom Việt Nam tại
Thành phố Hồ Chí Minh (văn phòng, 2 vị trí). Dựng theo FORM MTLĐ (báo cáo kết quả QTMTLĐ 2025 của QUATEST 3,
`MTLD/334N2.25DG - KTN Biên Hoà/334 - TBKQ/334-TBKQ (ban in).docx` — chép từ
`Z:\\…\\1.Môi trường lao động\\2025\\334N2.25DG - KTN Biên Hoà\\334 - TBKQ`), cùng khuôn `build_138842.py`.

Nguồn
-----
- `Input/153859/Scan/20261205123313269.pdf` (12 trang, scan 05/12/2026): tr.1–2 Ghi chép BM3030.01 (đo 04/12/2026,
  người đo Nguyễn Tiến Phát; 2 vị trí Lộ Bảo Trâm 14h12, Lê Thị Thuý Diễm 14h14; máy đánh dấu: skSATO SK-170GT,
  Climomaster 6501, Testo 440 máy 2 (lux), Rion NL-53, Temtop PMD 371, CO2 "Khác: testo 440 máy 2"); tr.3–4 BBLM
  BM3030.02 (ngày 04/12/2026, 13h45 – 14h30, PYC Q326D153859 ngày 30/11/2026, "Thực hiện tại bàn làm việc nhân
  viên: Lộ Bảo Trâm và Lê Thị Thuý Diễm", đại diện KH Lê Thị Thuý Diễm, người thực hiện Nguyễn Lữ Nguyệt Hằng +
  Nguyễn Tiến Phát); tr.5 Đánh giá vị trí lao động Bảng 2; tr.7 Bảng 1; tr.9 OWAS (xoay ngang); tr.10 OWAS trang 2
  (trống); tr.11 bảng tra OWAS; tr.6, 8, 12 trắng.
- `Scan/Q326D153859 - SB Telecom - Scan PYC.pdf` (10 trang): PKSCV, PYC (MST 0106043204-001, chứng thư
  **Việt-Anh**, người liên hệ Nguyễn Huyền Trang), điều kiện chung, báo giá QONV26016896.
- `Ecgonomy/Ecgonomy - Gánh nặng trí óc (Câu trả lời) - Trích xuất.pdf`: test trí nhớ số 04/12/2026 —
  Lê Thị Thuý Diễm (36 tuổi, Nhân viên văn phòng) 5 -> 6 (+20 %, bình thường); Lộ Bảo Trâm (35, Helpdesk) 10 -> 9
  (−10 %, mệt mỏi nhẹ). Ảnh tư thế: `Ecgonomy/<tên>.jpg`.
- Ồn: không có file Rion trong hồ sơ -> dùng số ghi tay trên phiếu (55,1 dBA file 0269; 59,7 dBA file 0270).
- Bụi: không có file Temtop -> số ghi tay (PM4.0 3,6 / 3,8; TSP 5,5 / 5,1).
- Đối chiếu MST 0106043204-001 (tax_helper 05/12/2026): EXACT_MATCH, NNT đang hoạt động; tên EN "BRANCH OF SB
  TELECOM VIETNAM COMPANY LIMITED IN HO CHI MINH CITY"; địa chỉ trùng PYC / BBLM.

Quyết định của người dùng (05/12/2026)
-------------------------------------
- "Chạy SB Telecom, form MTLD".

Suy luận của AI (cần người dùng xác nhận)
----------------------------------------
- Bụi: số ghi tay 3,6 / 5,5 … dưới cột "mg/m³" nhưng là số Temtop µg/m³ (như 138842: ÷ 1000) -> 0,004 / 0,006 …
  mg/m³; ô bụi tô vàng tới khi người dùng xác nhận.
- Máy đo gió: phiếu ghi chép đánh dấu Climomaster 6501, BBLM in sẵn 6533-2G -> ghi theo phiếu (6501).
- Ngưỡng như 138842 (người dùng đã duyệt ở hồ sơ đó): vi khí hậu QCVN 26:2016/BYT 20 – 34 °C, 40 – 80 %,
  0,1 – 1,5 m/s; ánh sáng ≥ 500 lux (văn phòng); ồn văn phòng ≤ 65 ⁽⁴⁾; bụi hô hấp ≤ 4,0, toàn phần ≤ 8,0 mg/m³;
  CO2 ≤ 9000 mg/m³ (ppm × 0,0409 × 44,02).
- Bảng 1: Diễm khoảng cách mắt–vật ghi 60 gạch, sửa 50 -> 50 (đạt). Bảng 2: Trâm chiều sâu tại mức sàn 53 cm
  (không đạt ≥ 65), rộng 122, sâu gối 53 (đạt); Diễm rộng 122, sàn Đ, gối Đ.
- Gánh nặng trí óc: chỉ test trí nhớ số -> cột trí nhớ hình ghi "-"; mức suy giảm tăng điểm ghi "< 5%" như form.
  Ecgonomy trong bảng tổng hợp = OWAS + Bảng 1 + Bảng 2 (như 138842), không đếm trí óc.
- Khuyến nghị mục 1, 2 do AI viết theo kết quả (vị trí để chân Lộ Bảo Trâm; nghỉ giữa ca); mục 3 – 5 giữ form.
- Chứng thư PYC chọn Việt-Anh; form MTLĐ chỉ có bản tiếng Việt.

Chạy
----
    python build_153859.py          # DOCX + XLSX + Edoc
    python build_153859.py --pdf    # thêm PDF (Word / Excel COM)
"""
from __future__ import annotations

import copy
import os
import sys
from collections import Counter
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import docx
import docx.shared
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__NON_EXISTENT_Z_SYNC__"

from Core.Tools.mtld_form import (date_line, drop_empty_sections, equipment_row, fit_one_line,  # noqa: E402
                                  keep_heading, remove_between)
from build_mtld_catlai_2026 import (DOTS, co2_mg, fill_rows, find_total, n2, set_summary_lines,  # noqa: E402
                                    set_text, set_total, two_col, unique_cells, vn, vn_int)

SRC = ROOT / "MTLD" / "334N2.25DG - KTN Biên Hoà" / "334 - TBKQ" / "334-TBKQ (ban in).docx"
OUT_DIR = ROOT / "Input" / "153859"
TBKQ_DIR, TH_DIR, PDF_DIR = OUT_DIR / "TBKQ", OUT_DIR / "ThucHien", OUT_DIR / "pdf"
CODE = "Q326D153859"
SO = f"{CODE}/MTLĐ"
TODAY = date.today()
SAMPLE_DATE = "04/12/2026"
SCAN = OUT_DIR / "Scan" / "20261205123313269.pdf"
PYC = OUT_DIR / "Scan" / "Q326D153859 - SB Telecom - Scan PYC.pdf"

CLIENT_VN = "Chi nhánh Công ty TNHH SB Telecom Việt Nam tại Thành phố Hồ Chí Minh"
ADDR_VN = "Tầng 3, Lim Tower 3, 29A Nguyễn Đình Chiểu, phường Sài Gòn, Thành phố Hồ Chí Minh"
PLACE_VN = "Văn phòng Công ty TNHH SB Telecom Việt Nam tại Thành phố Hồ Chí Minh"   # BBLM mục 5

LIM_T, LIM_RH, LIM_V, LIM_LUX, LIM_CO2 = (20, 34), (40, 80), (0.1, 1.5), 500, 9000
OFFICE = (65, "⁽⁴⁾")
LIM_RESP, LIM_TSP = 4.0, 8.0
DUST_UNC = True     # đơn vị bụi suy luận (µg/m³ -> mg/m³) -> tô vàng


def r3(x):
    return float(Decimal(str(x)).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP))


# ----------------------------------------------------------------------------------------------
# Số liệu chép tay — phiếu ghi chép tr.2 (đo trực tiếp 04/12/2026)
# (khu vực, vị trí, giờ đo, t, RH, v, lux, file ồn, Leq dBA, PM4.0 µg/m³, TSP µg/m³, CO2 ppm)
# ----------------------------------------------------------------------------------------------
P = [
    ("Khu vực văn phòng", "Bàn làm việc nhân viên Lộ Bảo Trâm", "14h12", 24.4, 61.4, 0.17, 537.6, "0269", 55.1,
     3.6, 5.5, 1432),
    ("Khu vực văn phòng", "Bàn làm việc nhân viên Lê Thị Thuý Diễm", "14h14", 24.3, 58.9, 0.22, 521.8, "0270", 59.7,
     3.8, 5.1, 1495),
]
KEYS = ("room", "loc", "time", "t", "rh", "v", "lux", "noise", "noise_val", "pm4", "tsp_ug", "co2")
P = [dict(zip(KEYS, p)) for p in P]


def load_dust():
    """Bụi theo file Temtop PMD 371 (`Mass/*.CSV`, µg/m³, mẫu 1 phút — như 138842): mỗi vị trí lấy bản ghi ngày
    04/12/2026 gần giờ đo ghi trên phiếu nhất (lệch ≤ 3 phút). Chưa có file -> giữ số ghi tay, tô vàng."""
    import csv
    global DUST_UNC
    files = [f for f in OUT_DIR.rglob("*.csv") if "_checkpoint" not in f.parts] + \
            [f for f in OUT_DIR.rglob("*.CSV") if "_checkpoint" not in f.parts]
    recs = []
    for f in dict.fromkeys(files):
        with open(f, encoding="utf-8-sig", errors="replace") as fh:
            rd = csv.reader(fh)
            hdr = [h.strip().upper() for h in next(rd, [])]
            if not any("PM4" in h for h in hdr) or not any("TSP" in h for h in hdr):
                continue
            i4 = next(i for i, h in enumerate(hdr) if "PM4" in h)
            it = next(i for i, h in enumerate(hdr) if "TSP" in h)
            for r in rd:
                r = [x.strip() for x in r]
                if len(r) > max(i4, it) and r[0] in ("2026-12-04", "2026/12/04", "04/12/2026"):
                    hh, mm, ss = (int(x) for x in r[1].split(":"))
                    recs.append((hh * 60 + mm + ss / 60, r[1], float(r[i4]), float(r[it]), f.name))
    if not recs:
        print("[WARNING] [Dust] chưa có file Temtop trong Input\\153859 -> dùng số ghi tay trên phiếu (tô vàng)")
        return
    for p in P:
        h, m = (int(x) for x in p["time"].split("h"))
        best = min(recs, key=lambda rc: abs(rc[0] - (h * 60 + m)))
        if abs(best[0] - (h * 60 + m)) > 3:
            raise SystemExit(f"[Dust] không có bản ghi Temtop gần {p['time']} (gần nhất {best[1]}) — kiểm lại giờ máy")
        print(f"[Dust] {p['time']} <- {best[4]} {best[1]}: PM4.0 {best[2]} / TSP {best[3]} µg/m³ "
              f"(phiếu ghi {p['pm4']} / {p['tsp_ug']})")
        p["dust_rec"], p["pm4"], p["tsp_ug"] = best[1], best[2], best[3]
    DUST_UNC = False


load_dust()
for p in P:
    p["resp"] = r3(p["pm4"] / 1000)
    p["tsp"] = r3(p["tsp_ug"] / 1000)

# Ecgonomy (tr.5, 7, 9 — ngày 04/12/2026)
# (VT, khu vực, tên, tư thế, cao bề mặt cm, mắt–vật cm, góc nhìn đạt, OWAS (lưng, tay, chân, vật, nhóm))
ECG = [
    (1, "Khu vực văn phòng", "Lộ Bảo Trâm", "Ngồi", 74, 44, True, (1, 1, 1, 1, 1)),
    (2, "Khu vực văn phòng", "Lê Thị Thuý Diễm", "Ngồi", 73, 50, True, (1, 1, 1, 1, 1)),
]
SIT = {1: {"rong": ("122", None), "san": (None, "53"), "goi": ("53", None)},
       2: {"rong": ("122", None), "san": ("Đ", None), "goi": ("Đ", None)}}
SIT_UNC = set()
PHOTO = {1: OUT_DIR / "Ecgonomy" / "Lộ Bảo Trâm.jpg", 2: OUT_DIR / "Ecgonomy" / "Lê Thị Thuý Diễm.jpg"}

# Gánh nặng trí óc — test trí nhớ số 04/12/2026 (bộ phận, tên, đầu ca, cuối ca)
TRI_OC = [("Nhân viên văn phòng", "Lê Thị Thuý Diễm", 5, 6),
          ("Helpdesk", "Lộ Bảo Trâm", 10, 9)]


def suy_giam(a, b):
    pct = (a - b) / a * 100
    return "< 5%" if pct < 5 else f"{pct:.0f}%"


def label(p):
    return f"{p['room']} - {p['loc']}"


def para_starting(d, text):
    return next(p for p in d.paragraphs if p.text.strip().startswith(text))


def ecg_photo(vt):
    from PIL import Image, ImageOps
    src = PHOTO.get(vt)
    if src is None or not src.exists():
        return None
    dst = OUT_DIR / "Ecgonomy" / "_optimized" / f"VT{vt}.jpg"
    if not dst.exists() or dst.stat().st_mtime < src.stat().st_mtime:
        dst.parent.mkdir(parents=True, exist_ok=True)
        im = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
        im.thumbnail((800, 800))
        im.save(dst, quality=85)
    return dst


def ecg_limited(e):
    vt, _, _, pos, h, dist, ang, _ = e
    lo, hi = (59, 83) if pos == "Ngồi" else (72, 99)
    bad = not (lo <= h <= hi) or not (25 <= dist <= 50) or not ang
    for _k, (_ok, ng) in SIT.get(vt, {}).items():
        bad = bad or ng is not None
    return bad


def _blank(el):
    from Core.Styling.elements import is_blank_paragraph
    return el is not None and el.tag == qn("w:p") and not el.xpath(".//w:sectPr") and is_blank_paragraph(el)


def fix_layout(d):
    """Lấp trang (AGENTS mục 3, `[Page Blank]`) — hồ sơ chỉ 2 vị trí nên các section của form 2025 để trống trang:
    - trang thông tin chung tràn vài dòng sang trang 3 -> khoảng cách đoạn trong bảng thông tin ≤ 2pt;
    - đoạn trống sau Bảng 2 đẩy sang trang trắng -> bỏ;
    - mục trí óc là section ngang riêng (2 hàng) -> chuyển bảng về khổ dọc, gộp vào section sau (bảng tổng hợp
      chạy tiếp ngay dưới);
    - bảng khuyến nghị: tiêu đề đi liền hàng 1, hàng được ngắt trong trang, 2 hàng chữ ký đi liền nhau."""
    from docx.shared import Pt
    body = d.element.body
    T = list(d.tables)
    t2 = next(t for t in T if t.rows[0].cells[0].text.startswith("Thực hiện Nghị định"))
    for p in t2._tbl.iter(qn("w:p")):
        pf = docx.text.paragraph.Paragraph(p, d._body).paragraph_format
        if pf.space_before is not None and pf.space_before > Pt(2):
            pf.space_before = Pt(2)
        if pf.space_after is not None and pf.space_after > Pt(2):
            pf.space_after = Pt(2)
        sp = p.find(qn("w:pPr") + "/" + qn("w:spacing"))
        if sp is not None and sp.get(qn("w:line")) == "264":
            sp.set(qn("w:line"), "240")      # giãn dòng 1,1 -> đơn
    for h in t2._tbl.iter(qn("w:trHeight")):
        h.getparent().remove(h)

    b2 = next(t for t in T if t.rows[0].cells[0].text.strip() == "Bảng 2")
    nx = b2._tbl.getnext()
    while _blank(nx):
        nn = nx.getnext(); nx.getparent().remove(nx); nx = nn

    to = next(t for t in T if t.rows[0].cells[0].text.strip() == "STT" and "Tên nhân viên" in t.rows[0].cells[2].text)
    sect_p = to._tbl.getnext()
    while sect_p is not None and not sect_p.xpath("./w:pPr/w:sectPr"):
        sect_p = sect_p.getnext()
    if sect_p is not None and sect_p.xpath("./w:pPr/w:sectPr/w:pgSz[@w:orient='landscape']"):
        sect_p.getparent().remove(sect_p)
        # chỉ test trí nhớ số -> bỏ 4 cột trí nhớ hình (không thực hiện)
        grid = to._tbl.find(qn("w:tblGrid"))
        for gc in list(grid)[8:]:
            grid.remove(gc)
        for tr in to._tbl.findall(qn("w:tr")):
            for tc in tr.findall(qn("w:tc"))[8:]:
                tr.remove(tc)
        widths = [650, 1900, 1900, 1350, 1150, 900, 900, 888]   # tổng 9638 twips = vùng in A4 dọc của form
        for gc, w in zip(grid, widths):
            gc.set(qn("w:w"), str(w))
        for tr in to._tbl.findall(qn("w:tr")):
            for tc, w in zip(tr.findall(qn("w:tc")), widths):
                tcw = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
                if tcw is not None:
                    tcw.set(qn("w:w"), str(w)); tcw.set(qn("w:type"), "dxa")
        tw = to._tbl.find(qn("w:tblPr")).find(qn("w:tblW"))
        if tw is not None:
            tw.set(qn("w:w"), str(sum(widths))); tw.set(qn("w:type"), "dxa")
        # giữ đúng 1 đoạn trống ngăn với bảng tổng hợp (không có đoạn ngăn Word gộp 2 bảng)
        nx = to._tbl.getnext()
        if nx is None or nx.tag != qn("w:p"):
            sep_p = copy.deepcopy(next(iter(to._tbl.iter(qn("w:p")))))
            for r_ in sep_p.findall(qn("w:r")):
                sep_p.remove(r_)
            to._tbl.addnext(sep_p)
        else:
            nx = nx.getnext()
            while _blank(nx):
                nn = nx.getnext(); nx.getparent().remove(nx); nx = nn

    sm = next(t for t in T if t.rows[0].cells[0].text.startswith("TỔNG HỢP KẾT QUẢ"))
    kn = next(t for t in T if t.rows[0].cells[0].text.startswith("KHUYẾN NGHỊ"))
    # đoạn trống giữa tổng hợp và khuyến nghị: giữ 1
    el = sm._tbl.getnext()
    n_blank = 0
    while el is not None and el is not kn._tbl:
        nn = el.getnext()
        if _blank(el):
            n_blank += 1
            if n_blank > 1:
                el.getparent().remove(el)
        el = nn
    for k, r in enumerate(kn.rows):
        trPr = r._tr.get_or_add_trPr()
        for cs_ in trPr.findall(qn("w:cantSplit")):
            trPr.remove(cs_)
        keep = k == 0 or k >= 6
        for p in r._tr.iter(qn("w:p")):
            docx.text.paragraph.Paragraph(p, d._body).paragraph_format.keep_with_next = keep
    # Tài liệu tham khảo chạy tiếp dưới chữ ký (bỏ ngắt trang cứng của form — trang chữ ký chỉ còn nửa trang)
    el = kn._tbl.getnext()
    while el is not None and el.tag == qn("w:p"):
        for br in el.xpath('.//w:br[@w:type="page"]'):
            br.getparent().remove(br)
        el = el.getnext()
    for r in list(kn.rows)[6:]:
        from docx.oxml import OxmlElement
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


# ----------------------------------------------------------------------------------------------
# Dựng báo cáo
# ----------------------------------------------------------------------------------------------
def build_tbkq():
    d = docx.Document(str(SRC))
    T = list(d.tables)
    body = d.element.body
    stats = {}
    today = TODAY.strftime("%d/%m/%Y")

    for s in d.sections:
        for t in s.header.tables:
            for r in t.rows:
                for c in unique_cells(r):
                    if "0334N2.25DG" in c.text:
                        set_text(c, SO)
                    elif c.text.strip() == "30/06/2025":
                        set_text(c, today)

    # bìa
    t0 = T[0]
    cs = unique_cells(t0.rows[6])
    set_text(cs[1], f"Ngày {TODAY.day:02d}")
    set_text(cs[2], f"tháng {TODAY.month:02d}")
    set_text(cs[3], f"năm {TODAY.year}")
    set_text(unique_cells(t0.rows[10])[0], CLIENT_VN.upper())
    set_text(unique_cells(t0.rows[11])[1], ADDR_VN)
    set_text(unique_cells(t0.rows[13])[0], f"Năm {TODAY.year}")

    cs = unique_cells(T[1].rows[1])
    set_text(cs[0], f"Số: {SO}")
    set_text(cs[1], date_line(TODAY))
    fit_one_line(cs[1])

    # thông tin chung
    t2 = T[2]
    set_text(unique_cells(t2.rows[2])[0], "Địa chỉ: 49 Pasteur, phường Sài Gòn, Thành phố Hồ Chí Minh")
    set_text(unique_cells(t2.rows[4])[0],
             "Do Ông: Nguyễn Xuân Nam làm đại diện đã tiến hành quan trắc môi trường lao động tại:\n"
             f"{PLACE_VN}\nĐịa chỉ: {ADDR_VN}")
    set_text(unique_cells(t2.rows[7])[0], f"Thời gian thực hiện\xa0: ngày {SAMPLE_DATE}")
    for r in list(t2.rows)[5:7]:
        r._tr.getparent().remove(r._tr)
    rows = list(t2.rows)
    i_tb = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().startswith("Thiết bị đo"))
    i_yt = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().startswith("Thực hiện quan trắc"))
    equip = [
        ("Vi khí hậu", "Máy đo nhiệt độ, độ ẩm skSATO SK – 170GT – Japan"),
        ("", "Máy đo tốc độ gió Kanomax Climomaster 6501 – Japan"),
        ("Độ sáng", "Máy đo độ sáng Testo 440 Kit Lux – Germany"),
        ("Tiếng ồn", "Máy đo độ ồn RION NL 53 (Class 1) – Japan"),
        ("Bụi", "Máy đo nồng độ bụi Temtop PMD 371 – USA"),
        ("CO2", "Máy đo nồng độ CO2 Testo 440 – Germany"),
        ("Ecgonomy", "Thước dây, thước đo góc"),
    ]
    # phương pháp: N2.TC.11 và N2.TC.12 (cùng nhóm Ecgonomy) gộp 1 dòng
    i_e = next(i for i, r in enumerate(rows) if "N2.TC.11" in r._tr.xpath("string(.)"))
    if "N2.TC.12" in rows[i_e + 1]._tr.xpath("string(.)"):
        set_text(unique_cells(rows[i_e])[-1], "N2.TC.11, N2.TC.12")
        rows[i_e + 1]._tr.getparent().remove(rows[i_e + 1]._tr)
        rows = list(t2.rows)
        i_tb = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().startswith("Thiết bị đo"))
        i_yt = next(i for i, r in enumerate(rows) if r.cells[0].text.strip().startswith("Thực hiện quan trắc"))
    proto = copy.deepcopy(rows[i_tb + 1]._tr)
    anchor = rows[i_yt]._tr
    for r in rows[i_tb + 1:i_yt]:
        r._tr.getparent().remove(r._tr)
    for grp, name in equip:
        tr = copy.deepcopy(proto)
        anchor.addprevious(tr)
        cs = unique_cells(docx.table._Row(tr, t2))
        set_text(cs[1], grp)
        equipment_row(cs, grp)
        set_text(cs[3], name)
    for r in t2.rows:
        cs = unique_cells(r)
        if len(cs) < 4 or ":" not in cs[2].text:
            continue
        k = cs[1].text.strip()
        if k == "Bụi":
            set_text(cs[3], "Bụi hô hấp, bụi toàn phần")
        elif k == "Hơi khí độc":
            set_text(cs[3], "CO2 phát sinh từ người lao động\n"
                             "Ecgonomy: OWAS, vị trí lao động; gánh nặng lao động trí óc")

    # vi khí hậu
    t3 = T[3]
    set_text(unique_cells(t3.rows[3])[0], f"Trong nhà\nNgày {SAMPLE_DATE}")
    cnt = Counter()

    def w3(row, i, p):
        cs = unique_cells(row)
        set_text(cs[0], str(i))
        set_text(cs[1], label(p))
        for val, (lo, hi), nd, key, ci in ((p["t"], LIM_T, 1, "t", 2), (p["rh"], LIM_RH, 1, "rh", 4),
                                           (p["v"], LIM_V, 2, "v", 6)):
            ok = lo <= val <= hi
            cnt[key + "_n"] += 1
            cnt[key + ("_ok" if ok else "_ng")] += 1
            if ok:
                set_text(cs[ci], vn(val, nd), bold=False); set_text(cs[ci + 1], "-", bold=False)
            else:
                set_text(cs[ci], "-", bold=False); set_text(cs[ci + 1], vn(val, nd), bold=True)

    fill_rows(t3, 4, find_total(t3), P, w3)
    set_total(t3, find_total(t3), [n2(cnt[k]) for k in ("t_ok", "t_ng", "rh_ok", "rh_ng", "v_ok", "v_ng")])
    set_summary_lines(T[4], 1, [
        f"Tổng số mẫu nhiệt độ: {n2(cnt['t_n'])} mẫu",
        f"Tổng số mẫu nhiệt độ vượt giới hạn cho phép: {n2(cnt['t_ng'])} mẫu",
        f"Tổng số mẫu độ ẩm: {n2(cnt['rh_n'])} mẫu",
        f"Tổng số mẫu độ ẩm vượt giới hạn cho phép: {n2(cnt['rh_ng'])} mẫu",
        f"Tổng số mẫu tốc độ gió: {n2(cnt['v_n'])} mẫu",
        f"Tổng số mẫu tốc độ gió vượt giới hạn cho phép: {n2(cnt['v_ng'])} mẫu",
    ])
    for k in ("t", "rh", "v"):
        stats[k] = (cnt[k + "_n"], cnt[k + "_ok"], cnt[k + "_ng"])

    # ánh sáng
    t5 = T[5]
    set_text(unique_cells(t5.rows[1])[-1], f"≥ {LIM_LUX}")
    c5 = Counter()

    def w5(row, i, p):
        ok = round(p["lux"]) >= LIM_LUX
        c5["ok" if ok else "ng"] += 1
        two_col(row, i, label(p), vn_int(p["lux"]), not ok)

    fill_rows(t5, 3, find_total(t5), P, w5)
    set_total(t5, find_total(t5), [n2(c5["ok"]), n2(c5["ng"])])
    n = len(t5.rows)
    set_text(unique_cells(t5.rows[n - 2])[0], f"Tổng số mẫu ánh sáng: {n2(len(P))} mẫu")
    set_text(unique_cells(t5.rows[n - 1])[0], f"Tổng số mẫu ánh sáng vượt giới hạn cho phép: {n2(c5['ng'])} mẫu")
    stats["lux"] = (len(P), c5["ok"], c5["ng"])

    # ồn chung
    t6 = T[6]
    c6 = Counter()

    def w6(row, i, p):
        lim, mark = OFFICE
        ok = p["noise_val"] <= lim
        c6["ok" if ok else "ng"] += 1
        two_col(row, i, label(p), vn(p["noise_val"], 1) + mark, not ok)

    fill_rows(t6, 3, find_total(t6), P, w6)
    set_total(t6, find_total(t6), [n2(c6["ok"]), n2(c6["ng"])])
    n = len(t6.rows)
    set_text(unique_cells(t6.rows[n - 2])[0], f"Tổng số mẫu độ ồn: {n2(len(P))} mẫu")
    set_text(unique_cells(t6.rows[n - 1])[0], f"Tổng số mẫu độ ồn vượt giới hạn cho phép: {n2(c6['ng'])} mẫu")
    stats["noise"] = (len(P), c6["ok"], c6["ng"])

    # ồn dải tần: không đo
    remove_between(body, para_starting(d, "Tiếng ồn dải tần")._p, T[8]._tbl)

    # bụi: bảng hô hấp (chép từ bảng toàn phần) + bảng toàn phần
    t9 = T[9]
    t9h = docx.table.Table(copy.deepcopy(t9._tbl), t9._parent)
    t9._tbl.addprevious(t9h._tbl)
    gap = d.add_paragraph()._p
    t9._tbl.addprevious(gap)
    docx.text.paragraph.Paragraph(gap, d._body).paragraph_format.keep_with_next = True
    for tr in t9._tbl.findall(qn("w:tr"))[:5]:
        for pp in tr.iter(qn("w:p")):
            docx.text.paragraph.Paragraph(pp, d._body).paragraph_format.keep_with_next = True
    set_text(unique_cells(t9h.rows[0])[-1], "Bụi hô hấp (mg/m3)")
    c_lim = unique_cells(t9h.rows[1])[-1]
    tc = c_lim._tc
    first_p = next(iter(tc.iter(qn("w:p"))))
    proto_p = copy.deepcopy(first_p)
    for ch in list(tc):
        if ch.tag != qn("w:tcPr"):
            tc.remove(ch)
    tc.append(proto_p)
    set_text(c_lim, "Bụi hữu cơ và vô cơ không có quy định khác ≤ 4,0⁽¹⁾")

    def dust_fill(tb, kind, key, lim):
        cc = Counter()

        def w(row, i, p):
            ok = p[key] <= lim
            cc["ok" if ok else "ng"] += 1
            two_col(row, i, label(p), vn(p[key], 3) + "⁽¹⁾", not ok, hl=DUST_UNC)
        fill_rows(tb, 3, find_total(tb), P, w)
        set_total(tb, find_total(tb), [n2(cc["ok"]), n2(cc["ng"])])
        for r in tb.rows:
            tx = r.cells[0].text
            if tx.startswith("Tổng số mẫu bụi") and "vượt" not in tx:
                set_text(unique_cells(r)[0], f"Tổng số mẫu bụi {kind}: {n2(len(P))} mẫu")
            elif tx.startswith("Tổng số mẫu bụi") and "vượt" in tx:
                set_text(unique_cells(r)[0], f"Tổng số mẫu bụi {kind} vượt giới hạn cho phép: {n2(cc['ng'])} mẫu")
        return (len(P), cc["ok"], cc["ng"])

    stats["resp"] = dust_fill(t9h, "hô hấp", "resp", LIM_RESP)
    stats["tsp"] = dust_fill(t9, "toàn phần", "tsp", LIM_TSP)

    # CO2
    t10 = T[10]
    c10 = Counter()

    def w10(row, i, p):
        mg = co2_mg(p["co2"])
        ok = mg <= LIM_CO2
        c10["ok" if ok else "ng"] += 1
        two_col(row, i, label(p), vn_int(mg), not ok)

    fill_rows(t10, 3, find_total(t10), P, w10)
    set_total(t10, find_total(t10), [n2(c10["ok"]), n2(c10["ng"])])
    for r in t10.rows:
        tx = r.cells[0].text
        if tx.startswith("Tổng số mẫu CO2") and "vượt" not in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu CO2: {n2(len(P))} mẫu")
        elif tx.startswith("Tổng số mẫu CO2") and "vượt" in tx:
            set_text(unique_cells(r)[0], f"Tổng số mẫu CO2 vượt giới hạn cho phép: {n2(c10['ng'])} mẫu")
    stats["co2"] = (len(P), c10["ok"], c10["ng"])

    # hơi khí độc lấy mẫu / vi sinh / kim loại: không thực hiện -> bỏ T11 … T31
    remove_between(body, T[11]._tbl, T[31]._tbl)
    drop_empty_sections(body)

    # Ecgonomy: OWAS (1 bảng / người, kèm ảnh)
    T = list(d.tables)
    owas = [t for t in T if t.rows[0].cells[0].text.startswith("VỊ TRÍ ĐÁNH GIÁ")]
    proto_tbl = copy.deepcopy(owas[0]._tbl)
    sep = owas[0]._tbl.getnext()
    proto_sep = copy.deepcopy(sep) if sep is not None and sep.tag == qn("w:p") else None
    marker = d.add_paragraph()._p
    owas[0]._tbl.addprevious(marker)
    for t in owas:
        nx = t._tbl.getnext()
        if nx is not None and nx.tag == qn("w:p") and not "".join(nx.itertext()).strip() and not nx.xpath(".//w:sectPr"):
            nx.getparent().remove(nx)
        t._tbl.getparent().remove(t._tbl)
    st = Counter()
    for e in ECG:
        vt, area, name = e[0], e[1], e[2]
        lung, tay, chan, vat, grp = e[7]
        tr_ = copy.deepcopy(proto_tbl)
        marker.addprevious(tr_)
        if proto_sep is not None and e is not ECG[-1]:
            marker.addprevious(copy.deepcopy(proto_sep))
        tb = docx.table.Table(tr_, d._body)
        set_text(tb.cell(1, 0), f"VT{vt} – {area} – {name}")
        for row_i, val in ((2, lung), (7, tay), (11, chan), (19, vat)):
            set_text(tb.cell(row_i, 4), str(val))
        set_text(tb.cell(1, 5), str(grp))
        st["owas_ok" if grp == 1 else "owas_ng"] += 1
        if ecg_limited(e):
            nx_, kn_ = (f"Xếp loại theo OWAS nhóm {grp}, tuy nhiên vị trí lao động còn hạn chế",
                        "Vị trí lao động cần cải thiện, xem thêm tại mục đánh giá vị trí lao động")
        else:
            nx_, kn_ = (f"Xếp loại theo OWAS nhóm {grp}, chưa cần cải tiến", "Chưa cần giải pháp")
        cs = unique_cells(tb.rows[23])
        set_text(cs[0], nx_); set_text(cs[-1], kn_)
        c_img = tb.cell(1, 1)
        for dr in c_img._tc.xpath(".//w:drawing"):
            r_ = dr.getparent(); r_.getparent().remove(r_)
        img = ecg_photo(vt)
        if img:
            c_img.paragraphs[0].add_run().add_picture(str(img), width=docx.shared.Cm(5.3))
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

    def lab_ecg(e):
        return f"VT{e[0]} - {e[1]} - {e[2]}"

    def wb1(row, i, e):
        vt, area, name, pos, h, dist, ang, _ = e
        cs = unique_cells(row)
        set_text(cs[0], str(i)); set_text(cs[1], lab_ecg(e)); set_text(cs[2], pos)
        lo, hi = (59, 83) if pos == "Ngồi" else (72, 99)
        for val, ok, ci, key in ((h, lo <= h <= hi, 3, "h"), (dist, 25 <= dist <= 50, 5, "d")):
            c1[key + ("ok" if ok else "ng")] += 1
            set_text(cs[ci], str(val) if ok else "", bold=False)
            set_text(cs[ci + 1], "" if ok else str(val), bold=not ok)
        c1["gok" if ang else "gng"] += 1
        set_text(cs[7], "Đ" if ang else ""); set_text(cs[8], "" if ang else "KĐ")

    fill_rows(b1, 5, find_total(b1), ECG, wb1)
    set_total(b1, find_total(b1), [n2(c1[k]) for k in ("hok", "hng", "dok", "dng", "gok", "gng")])

    c2 = Counter()

    def wb2(row, i, e):
        vt = e[0]
        cs = unique_cells(row)
        set_text(cs[0], str(i)); set_text(cs[1], lab_ecg(e)); set_text(cs[2], e[3])
        txt = {"rong": "≥ 60", "san": "≥ 65", "goi": "≥ 45"}
        for key, ci in zip(("rong", "san", "goi"), (3, 5, 7)):
            ok, ng = SIT[vt][key]
            if ng is not None:
                c2[key + "ng"] += 1
                set_text(cs[ci], ""); set_text(cs[ci + 1], ng, bold=True)
            else:
                c2[key + "ok"] += 1
                set_text(cs[ci], ok if ok not in ("Đ", None) else txt[key]); set_text(cs[ci + 1], "")

    fill_rows(b2, 5, find_total(b2), [e for e in ECG if e[0] in SIT], wb2)
    set_total(b2, find_total(b2), [n2(c2[k + s]) for k in ("rong", "san", "goi") for s in ("ok", "ng")])
    # Bảng 3 (tư thế đứng): không có người đứng -> bỏ bảng
    nx = b3._tbl.getnext()
    b3._tbl.getparent().remove(b3._tbl)
    if nx is not None and nx.tag == qn("w:p") and not "".join(nx.itertext()).strip() and not nx.xpath(".//w:sectPr"):
        nx.getparent().remove(nx)
    allc = c1 + c2
    ok_ = st["owas_ok"] + sum(v for k, v in allc.items() if k.endswith("ok"))
    ng_ = st["owas_ng"] + sum(v for k, v in allc.items() if k.endswith("ng"))
    stats["ecg"] = (ok_ + ng_, ok_, ng_)

    from Core.Styling.elements import is_blank_paragraph
    for p_ in list(d.paragraphs):
        if p_.text.strip().startswith(("Đánh giá vị trí lao động", "Đánh giá gánh nặng lao động trí óc")):
            prev = p_._p.getprevious()
            while prev is not None and prev.tag == qn("w:p") and not prev.xpath(".//w:sectPr") and is_blank_paragraph(prev):
                pp = prev.getprevious(); prev.getparent().remove(prev); prev = pp

    # gánh nặng trí óc: test trí nhớ số
    to = next(t for t in d.tables if t.rows[0].cells[0].text.strip() == "STT" and "Tên nhân viên" in t.rows[0].cells[2].text)

    def wto(row, i, it):
        bp, name, a, b = it
        cs = unique_cells(row)
        for c, v in zip(cs, [str(i), bp, name, SAMPLE_DATE, "Trí nhớ số", str(a), str(b), suy_giam(a, b),
                             "-", "-", "-", "-"]):
            set_text(c, v, bold=False)

    fill_rows(to, 1, None, TRI_OC, wto)

    # tổng hợp
    T = list(d.tables)
    sm = next(t for t in T if t.rows[0].cells[0].text.startswith("TỔNG HỢP KẾT QUẢ"))

    def put(row, vals):
        cs = unique_cells(row)
        for c, v in zip(cs[-3:], vals):
            set_text(c, v, hl=(v == DOTS))

    def fmt(s):
        return [n2(x) for x in s]

    name_of = lambda r: unique_cells(r)[1].text.strip() if len(unique_cells(r)) > 1 else ""  # noqa: E731
    for r in list(sm.rows):
        nm = name_of(r)
        if nm == "Nhiệt độ":
            put(r, fmt(stats["t"]))
        elif nm == "Độ ẩm":
            put(r, fmt(stats["rh"]))
        elif nm == "Tốc độ gió":
            put(r, fmt(stats["v"]))
        elif nm == "Ánh sáng":
            put(r, fmt(stats["lux"]))
        elif "Bụi hô hấp" in nm:
            tp = copy.deepcopy(r._tr)
            r._tr.addnext(tp)
            for rr, kind, key in ((r, " –  Bụi hô hấp", "resp"), (docx.table._Row(tp, sm), " –  Bụi toàn phần", "tsp")):
                cs = unique_cells(rr)
                set_text(cs[1], kind)
                n_, o_, g_ = stats[key]
                for c, v in zip(cs[-6:], ["-", n2(n_), "-", n2(o_), n2(g_), "-"]):
                    set_text(c, v)
        elif "Ồn chung" in nm:
            put(r, fmt(stats["noise"]))
        elif "Ồn dải tần" in nm:
            r._tr.getparent().remove(r._tr)
        elif nm == "CO2":
            put(r, fmt(stats["co2"]))
        elif nm == "Ecgonomy":
            put(r, fmt(stats["ecg"]))
    rows = list(sm.rows)
    i_co2 = next(i for i, r in enumerate(rows) if name_of(r) == "CO2")
    i_ecg = next(i for i, r in enumerate(rows) if name_of(r) == "Ecgonomy")
    for r in rows[i_co2 + 1:i_ecg]:
        r._tr.getparent().remove(r._tr)
    keys = ("t", "rh", "v", "lux", "resp", "tsp", "noise", "co2", "ecg")
    tot = [sum(stats[k][j] for k in keys) for j in range(3)]
    put(sm.rows[find_total(sm)], fmt(tot))
    stats["total"] = tuple(tot)

    # khuyến nghị
    kn = next(t for t in T if t.rows[0].cells[0].text.startswith("KHUYẾN NGHỊ"))
    cs = unique_cells(kn.rows[1])
    set_text(cs[0], "Giải pháp về biện pháp kỹ thuật\n"
             "Vi khí hậu, ánh sáng, tiếng ồn, bụi, CO2: các vị trí quan trắc đạt giới hạn cho phép; duy trì hoạt động "
             "hệ thống điều hòa, thông gió và chiếu sáng; thường xuyên vệ sinh, kiểm tra và thay mới các đèn hư hỏng "
             "để ánh sáng tại khu vực làm việc luôn đạt yêu cầu theo QCVN 22:2016/BYT.\n"
             "Vị trí lao động: chiều sâu chỗ để chân tại mức sàn ở bàn làm việc của nhân viên Lộ Bảo Trâm (53 cm) "
             "chưa đạt yêu cầu (≥ 65 cm) theo Quyết định số 3733/2002/QĐ-BYT; đề nghị sắp xếp lại không gian dưới "
             "gầm bàn hoặc điều chỉnh bàn làm việc để đảm bảo chỗ để chân.")
    cs = unique_cells(kn.rows[2])
    set_text(cs[0], "Giải pháp về biện pháp tổ chức lao động\n"
             "Tiếp tục duy trì vệ sinh nơi làm việc, sắp xếp nơi làm việc;\n"
             "Tổ chức thời gian làm việc và nghỉ ngơi hợp lý, bố trí thời gian nghỉ giải lao giữa ca cho nhân viên "
             "làm việc liên tục với máy tính (đánh giá gánh nặng trí óc có 01 nhân viên mệt mỏi nhẹ).")

    for h in ("Tiếng ồn chung", "BỤI CÁC LOẠI", "Bụi không chứa Silic", "HƠI KHÍ ĐỘC", "Ánh sáng",
              "CÁC YẾU TỐ VẬT LÝ", "Đánh giá vị trí lao động", "Đánh giá nhanh tư thế", "KẾT QUẢ ĐÁNH GIÁ YẾU TỐ",
              "Đánh giá gánh nặng lao động trí óc"):
        keep_heading(d, h)

    fix_layout(d)

    # tô vàng sót ở dấu đoạn (pPr/rPr) của form 2025 -> gỡ; chỉ giữ tô vàng của run (ô chưa chắc)
    for h in body.xpath(".//w:pPr/w:rPr/w:highlight"):
        h.getparent().remove(h)

    TBKQ_DIR.mkdir(parents=True, exist_ok=True)
    out = TBKQ_DIR / f"TBKQ - viet - mtld - {CODE}.docx"
    d.save(str(out))
    return out, stats


# ----------------------------------------------------------------------------------------------
# Phiếu tính toán (số liệu chép tay + công thức)
# ----------------------------------------------------------------------------------------------
def build_xlsx():
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from Core.Tools.excel_borders import thin_outside_borders
    from Core.Tools.excel_layout import spread_workbook_a4

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Do truc tiep"
    yl = PatternFill("solid", fgColor="FFFF00")
    ws.append([f"Số: {CODE}", "", "", "KẾT QUẢ ĐO TRỰC TIẾP MÔI TRƯỜNG LAO ĐỘNG", "", "", "", "", "", "", "",
               "", "", "", f"Ngày {SAMPLE_DATE}"])
    hdr = ["STT", "Khu vực", "Vị trí", "Giờ đo", "t (°C)", "RH (%)", "Gió (m/s)", "Ánh sáng (Lux)",
           "Ồn - số file", "Ồn Leq (dBA)", "Mức ồn (dBA)", "PM4.0 (µg/m3)", "TSP (µg/m3)", "Bụi hô hấp (mg/m3)",
           "Bụi toàn phần (mg/m3)", "CO2 (ppm)", "CO2 (mg/m3)", "Đánh giá vi khí hậu", "Đánh giá ánh sáng",
           "Đánh giá ồn", "Đánh giá bụi hô hấp", "Đánh giá bụi toàn phần", "Đánh giá CO2"]
    ws.append(hdr)
    for i, p in enumerate(P, 1):
        r = i + 2
        ws.append([i, p["room"], p["loc"], p["time"], p["t"], p["rh"], p["v"], p["lux"], p["noise"],
                   p["noise_val"], OFFICE[0], p["pm4"], p["tsp_ug"], f"=ROUND(L{r}/1000,3)", f"=ROUND(M{r}/1000,3)",
                   p["co2"], f"=ROUND(P{r}*0.0409*44.02,0)",
                   f'=IF(AND(E{r}>={LIM_T[0]},E{r}<={LIM_T[1]},F{r}>={LIM_RH[0]},F{r}<={LIM_RH[1]},'
                   f'G{r}>={LIM_V[0]},G{r}<={LIM_V[1]}),"Đạt","Không đạt")',
                   f'=IF(ROUND(H{r},0)>={LIM_LUX},"Đạt","Không đạt")',
                   f'=IF(J{r}<=K{r},"Đạt","Không đạt")',
                   f'=IF(N{r}<={LIM_RESP},"Đạt","Không đạt")',
                   f'=IF(O{r}<={LIM_TSP},"Đạt","Không đạt")',
                   f'=IF(Q{r}<={LIM_CO2},"Đạt","Không đạt")'])
        if DUST_UNC:
            for col in (12, 13):
                ws.cell(r, col).fill = yl
    for c in ws[2]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for col, w in zip("ABCDEFGHIJKLMNOPQRSTUVW", [5, 16, 26, 7, 7, 7, 7, 9, 7, 8, 8, 9, 9, 10, 10, 8, 9, 11, 11,
                                                10, 10, 10, 10]):
        ws.column_dimensions[col].width = w
    ws.print_title_rows = "2:2"

    we = wb.create_sheet("Ecgonomy")
    we.append(["VT", "Khu vực", "Người lao động", "Tư thế", "Lưng", "Tay", "Chân", "Vật nặng", "Nhóm OWAS",
               "Cao bề mặt (cm)", "Mắt–vật (cm)", "Góc nhìn", "Chiều rộng để chân (cm)", "Sâu tại mức sàn (cm)",
               "Sâu tại mức gối (cm)"])
    for e in ECG:
        s = SIT.get(e[0], {})
        cells = [(s[k][1] or s[k][0]) if k in s else "" for k in ("rong", "san", "goi")]
        we.append([e[0], e[1], e[2], e[3], *e[7], e[4], e[5], "Đ" if e[6] else "KĐ", *cells])
    for c in we[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for col, w in zip("ABCDEFGHIJKLMNO", [5, 18, 20, 7, 6, 6, 6, 8, 8, 9, 9, 8, 10, 10, 10]):
        we.column_dimensions[col].width = w

    wt = wb.create_sheet("Tri oc")
    wt.append(["STT", "Bộ phận / vị trí công việc", "Tên nhân viên", "Ngày test", "Loại hình", "Đầu ca",
               "Cuối ca", "% thay đổi", "Mức độ suy giảm", "Đánh giá"])
    for i, (bp, name, a, b) in enumerate(TRI_OC, 1):
        r = i + 1
        wt.append([i, bp, name, SAMPLE_DATE, "Trí nhớ số", a, b, f"=ROUND((G{r}-F{r})/F{r},2)",
                   f'=IF((F{r}-G{r})/F{r}<0.05,"< 5%",TEXT((F{r}-G{r})/F{r},"0%"))',
                   f'=IF(H{r}>-0.1,"Bình thường",IF(H{r}>-0.2,"Mệt mỏi nhẹ",IF(H{r}>-0.3,"Mệt mỏi trung bình",'
                   f'"Mệt mỏi nặng")))'])
        wt.cell(r, 8).number_format = "0%"
    for c in wt[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for col, w in zip("ABCDEFGHIJ", [5, 22, 22, 11, 11, 8, 8, 10, 11, 18]):
        wt.column_dimensions[col].width = w

    thin = Side(style="thin")
    for sh in wb.worksheets:
        first = 2 if sh is ws else 1
        for row in sh.iter_rows(min_row=1, max_row=sh.max_row, max_col=sh.max_column):
            for c in row:
                c.font = Font(name="Times New Roman", size=11, bold=c.font.bold)
                if c.row >= first:
                    c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                    if c.alignment is None or not c.alignment.wrap_text:
                        c.alignment = Alignment(vertical="center", wrap_text=True)
        if sh is not ws:
            sh.page_setup.orientation = "landscape"
    thin_outside_borders(wb)
    spread_workbook_a4(wb)
    TH_DIR.mkdir(parents=True, exist_ok=True)
    out = TH_DIR / f"{CODE} - TinhToanMTLD.xlsx"
    wb.save(str(out))
    return out


# ----------------------------------------------------------------------------------------------
# Edoc (AGENTS 8A): BBLM tr.3–4; Ghi chép tr.1–2 + 5–11; Khác = PYC
# ----------------------------------------------------------------------------------------------
def build_edoc():
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edir = TBKQ_DIR / "Edoc"
    edir.mkdir(parents=True, exist_ok=True)
    src = fitz.open(str(SCAN))
    outs = []
    for name, pages, extra in (("BBLM", [3, 4], None),
                               ("Ghi Chep", [1, 2] + list(range(5, 13)), None),
                               ("Khac", [], PYC)):
        doc = fitz.open()
        for pg in pages:
            doc.insert_pdf(src, from_page=pg - 1, to_page=pg - 1)
        if extra:
            doc.insert_pdf(fitz.open(str(extra)))
        finish_edoc(doc, str(OUT_DIR), name)
        out = edir / f"153859 - {name}.pdf"
        doc.save(str(out), garbage=3, deflate=True)
        outs.append(out)
    return outs


if __name__ == "__main__":
    x = build_xlsx()
    print("[OK]", x)
    t, st = build_tbkq()
    print("[OK]", t)
    for k, v in st.items():
        print(f"  {k}: {v}")
    for e in build_edoc():
        print("[OK]", e)
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import (_restore_default_printer, avoid_label_printer, convert_docx_to_pdf,
                                                 convert_xlsx_to_pdf)
        PDF_DIR.mkdir(parents=True, exist_ok=True)
        avoid_label_printer()
        try:
            print("[OK]", convert_docx_to_pdf(str(t), str(PDF_DIR / (t.stem + ".pdf")), add_bg=False))
            print("[OK]", convert_xlsx_to_pdf(str(x), str(PDF_DIR / (x.stem + ".pdf"))))
        finally:
            _restore_default_printer()
