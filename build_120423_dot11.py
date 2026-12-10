# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D120423 - Công ty TNHH Kỹ thuật Nhật Khang (BV Đa khoa Tâm Anh TP.HCM) — ĐỢT 11 (08/12/2026),
chứng thư Q326D120423/11 (khuôn build_120423_dot9.py). Phòng sạch Khu nhà F – Tầng 4: Phòng ICU (dãy giường trục 2–3),
ICU Lây, Phòng VIP 11, Phòng VIP 10: bụi + vi sinh không khí, trạng thái nghỉ.

Nguồn (Input/120423/Dot11, chép từ Z "…\\Q326D120423 - Đợt 11 - 08-12-2026" 10/12/2026 — chỉ đọc):
  - "0.  BBLM - DOT 11 - 08-12-2026.pdf" (2 trang, BM3030.02) số Q326D120423/11 ngày 08/12/2026: PYC 25/09/2026; địa điểm
    (viết tay) "Khu nhà F - Tầng 4 - Bệnh viện Đa khoa Tâm Anh - Số 2B Phổ Quang, Phường Tân Sơn Hòa, Thành phố Hồ Chí
    Minh"; 09h00 – 11h00; AeroTrak 9350 + Buck BioCulture B30120; QUATEST3 3030:2025; N2.TC.PS.01, N2.TC.09; vi sinh 13
    vị trí (1 → 13), bụi 40 vị trí; tổng số vi sinh vật hiếu khí; trạng thái nghỉ; các phòng (viết tay) "Phòng ICU - Dãy
    giường trục 2-3", "ICU lây", "Phòng VIP 11", "Phòng VIP 10"; người thực hiện Phạm Quốc Nghĩa; đại diện KH Cao Hoàng Phúc.
  - KHÔNG có scan phiếu ghi chép đợt 11 (THUC HIEN\\BM3030.01 Word để trống).
  - "THUC HIEN\\0.  KQ DO BUI - 08-12.xlsx" (+ PDF in): AeroTrak 9350 Σ, # / m³, 44 mẫu 08:43 – 10:17; mẫu 1, 18, 31, 38
    toàn 0 (file zero) -> nhóm 2–17 (16), 19–30 (12), 32–37 (6), 39–44 (6) khớp số vị trí trên "SO DO BUI.png".
  - "SO DO BUI.png", "SO DO VI SINH.png": sơ đồ người dùng đánh số (bụi: Phòng ICU 1–16, ICU Lây 1–12, VIP 11 1–6, VIP 10
    1–6; vi sinh: Phòng ICU 1–5, ICU Lây 6–9, VIP 11 10–11, VIP 10 12–13) -> dùng thẳng, không dựng draw.io.
  - "THUC HIEN\\Tâm Anh … 23.10.2026.xlsx" (bảng khối lượng): ICU (dãy giường trục 2–3) 97 m² (ước tính), ICU Lây 63 m²;
    không có VIP 10, VIP 11.
  - "1. Tinh Toan VSKK - dot 11 - Q326D120423.xlsx": bản chép phiếu đợt 6 (header "Ngày 16/11/2026") -> không dùng số liệu.
  - "THUC HIEN\\PHOTO" — dùng 4 ảnh tên có "USE". Chưa có KQTN vi sinh.

Trả lời người dùng 09/12/2026 (context): bụi lấy thẳng từ máy (không số phiếu KQTN); câu ISO 8 / Grade D, tên máy vi sinh
(B30120 / B30160), ICU / VIP -> tô vàng; làm theo form các đợt trước.

Suy luận của AI (cần người dùng xác nhận — đã tô vàng):
  (1) Thứ tự đo hai phòng VIP: 32–37 = VIP 11, 39–44 = VIP 10 (cùng chiều đánh số vi sinh VIP 11 -> VIP 10).
  (2) Cấp sạch ISO 8, vi sinh GMP Grade D ≤ 200 CFU/m³ như các đợt trước.
  (3) Vi sinh 200 L (100 L/phút × 2 phút như đợt 9) -> LOD < 5 CFU/m³; không biết mẫu blank (không có phiếu ghi chép).
  (4) Diện tích VIP 10, VIP 11 chưa có -> "………".

Vi sinh CHƯA có KQTN: điền VI_SINH_CFU_DIA (1..13), VI_SINH_BLANKS, KQTN_SO, KQTN_NGAY rồi chạy lại.

Chạy:  python build_120423_dot11.py [--pdf]
Chép Z: python Core/Tools/ai_files.py chep 120423/Dot11 --z "<thư mục Đợt 11 trên Z>" --ghi
"""

import os
import re
import sys
import copy
import argparse

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_dong_bo_Z"))

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

from Core.Models import Dossier, ClientInfo, PersonnelInfo, MonitoringLocation
from Core.Builders.bckq_builder import BCKQBuilder
from Core.Builders.handlers.cleanroom import CleanroomHandler
from Core.Builders.tag_context import PLACEHOLDER, within, verdict, set_assessment_paragraph, style_note_tables
from Core.Tools.qa_check import check_single_docx
from Core.Tools.cleanroom_calc import CleanroomCalcBook, read_aerotrak, LEFT
from Core.Tools.equipment_names import eq  # tên máy chuẩn (AGENTS mục 14)

CODE = "Q326D120423"
CODE6 = "120423"
SUB_NO = 11                      # đợt 11 -> chứng thư /11
REG_DATE = "25/09/2026"          # BBLM mục 1
SAMPLE_DATE = "08/12/2026"
START, END = "09:00", "11:00"    # BBLM
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6, "Dot11")
LAYOUT_DIR = os.path.join(WORKSPACE, "Input", CODE6, "Layout")
SCAN_BBLM = os.path.join(INPUT_DIR, "0.  BBLM - DOT 11 - 08-12-2026.pdf")
SCAN_GC = os.path.join(INPUT_DIR, "0.  KQ DO BUI - 08-12.pdf")   # phiếu in máy đếm hạt -> Ghi Chep (8A)
PLAN_JPG = os.path.join(INPUT_DIR, "mat bang.jpg")
RAW_XLSX = os.path.join(INPUT_DIR, "THUC HIEN", "0.  KQ DO BUI - 08-12.xlsx")
SO_DO_BUI = os.path.join(INPUT_DIR, "SO DO BUI.png")
SO_DO_VS = os.path.join(INPUT_DIR, "SO DO VI SINH.png")
def _find_photo_dir():
    """Ảnh người dùng chép sau (17/11/2026: "ảnh t sẽ chép sau"): thư mục Photo*/photo* trong Input\\120423\\Dot8,
    có thư mục con Use / USE thì chỉ dùng Use (AGENTS mục 1). Chưa có -> None (không có mục ảnh)."""
    if not os.path.isdir(INPUT_DIR):
        return None
    for d in sorted(os.listdir(INPUT_DIR)):
        p = os.path.join(INPUT_DIR, d)
        if os.path.isdir(p) and d.lower().startswith("photo"):
            use = next((os.path.join(p, u) for u in os.listdir(p) if u.lower() in ("use", "used")
                        and os.path.isdir(os.path.join(p, u))), None)
            return use or p
    return None


PHOTO_DIR = _find_photo_dir()
PLAN_C2 = os.path.join(LAYOUT_DIR, "Mặt bằng Màng Hepa - Nội trú C2, C3.pdf")
PLAN_PM10 = os.path.join(LAYOUT_DIR, "Mặt bằng Màng Lọc Hepa - Phòng mổ số 10.pdf")
DIAGRAM_DIR = os.path.join(INPUT_DIR, "TBKQ", "_diagrams")

# --- Vi sinh: chưa có KQTN. Điền khi có kết quả rồi chạy lại ---
KQTN_SO = ""
KQTN_NGAY = ""
VI_SINH_CFU_DIA = {i: None for i in range(1, 14)}   # CFU/đĩa theo ký hiệu mẫu 1..13; 0 = "< 1"
VI_SINH_BLANKS = {}                                  # không có phiếu ghi chép đợt 11 -> chưa biết mẫu blank
VI_SINH_KQ = {}
VS_FLOW_LPM = 100                     # Buck B30120 100 L/phút
# Thể tích lấy mẫu vi sinh (L) — người dùng chốt 17/11/2026: "phòng mổ tầng trệt là 200L, còn lại lấy mẫu 100L"
VS_VOLUME_DEFAULT = 200                # phiếu ghi chép: 100 L/phút × 2 phút
VS_VOLUME_L = {}


def vs_volume(sample) -> int:
    room = next((r["vn"] for r in ROOMS for _, s, _ in r["vs"] if s == sample), None)
    return VS_VOLUME_L.get(room, VS_VOLUME_DEFAULT)
BLANK_LIST = ", ".join(str(s) for s in VI_SINH_BLANKS)
N_VS = len(VI_SINH_CFU_DIA)

from datetime import date as _date
CERT_DATE = _date.today().strftime("%d/%m/%Y")   # ngày ban hành = ngày dựng (AGENTS mục 2)

CLIENT = ClientInfo(
    name_vn="Công ty TNHH Kỹ thuật Nhật Khang",
    name_en="Nhat Khang Technical Company Limited",     # không dùng (chỉ TBKQ VN) — AI dịch
    address_vn="49/24/7A Nguyễn Hữu Cảnh, phường Thạnh Mỹ Tây, Thành phố Hồ Chí Minh",
    address_en="49/24/7A Nguyen Huu Canh Street, Thanh My Tay Ward, Ho Chi Minh City",
)
LOCATION_VN = ("Khu nhà F - Tầng 4 - Bệnh viện Đa khoa Tâm Anh - Số 2B Phổ Quang, phường Tân Sơn Hòa, "
               "Thành phố Hồ Chí Minh")
LOCATION_EN = ("Building F - 4th floor - Tam Anh General Hospital - No. 2B Pho Quang street, Tan Son Hoa ward, "
               "Ho Chi Minh City")

ISO_CLASS = 8
ISO8_LIMITS = (3520000, 832000, 29300)          # ISO 14644-1:2015 Bảng 1, d ≥ 0,5 / 1 / 5 µm, hạt/m³
GRADE = "D"
VS_LIMIT = 200                                  # GMP Grade D, CFU/m³
BASIS_VN = "WHO TRS 1044 (2022) – Phụ lục 2"
BASIS_EN = "WHO TRS 1044 (2022) – Annex 2"


def GMP(g: str) -> str:
    return f"GMP Grade {g}"


def _seq(zero, first, n):
    return [(k + 1, first + k, None) for k in range(n)]


# Phòng theo BBLM / sơ đồ người dùng. dust: [(nhãn, số mẫu AeroTrak, -)], vs: [(nhãn, ký hiệu mẫu, -)]
ROOMS = [
    {"vn": "Phòng ICU - Dãy giường trục 2-3", "en": "ICU room - Bed row axis 2-3", "area": "97", "zero": 1,
     "dust": _seq(1, 2, 16), "vs": [(k, k, None) for k in range(1, 6)]},
    {"vn": "ICU Lây", "en": "Infectious ICU", "area": "63", "zero": 18,
     "dust": _seq(18, 19, 12), "vs": [(k, k, None) for k in range(6, 10)]},
    {"vn": "Phòng VIP 11", "en": "VIP room 11", "area": PLACEHOLDER, "zero": 31,
     "dust": _seq(31, 32, 6), "vs": [(k, k, None) for k in (10, 11)]},
    {"vn": "Phòng VIP 10", "en": "VIP room 10", "area": PLACEHOLDER, "zero": 38,
     "dust": _seq(38, 39, 6), "vs": [(k, k, None) for k in (12, 13)]},
]
TRANG_SO_DO_BUI, TRANG_SO_DO_VS = "2", "3"   # trang phụ lục chứa sơ đồ 1 / sơ đồ 2 — kiểm tra lại trên PDF
# Tô vàng cho GĐV soát (người dùng 09/12/2026): tên ICU / VIP, máy vi sinh, cấp ISO 8 / Grade D; diện tích ước tính
GDV_HL = ["Phòng ICU - Dãy giường trục 2-3", "ICU Lây", "Phòng VIP 11", "Phòng VIP 10", "B30120", "ISO 8",
          "Grade D", "97"]

LABELS, RECS = read_aerotrak(RAW_XLSX)
_need = [f for r in ROOMS for f in [r["zero"]] + [x[1] for x in r["dust"]]]
if [f for f in _need if f not in RECS]:
    raise SystemExit(f"[FATAL] file máy thiếu mẫu {[f for f in _need if f not in RECS]}")
for r in ROOMS:
    if any(RECS[r["zero"]][c] for c in ("Ch1", "Ch2", "Ch3", "Ch4", "Ch5", "Ch6")):
        raise SystemExit(f"[FATAL] mẫu {r['zero']} không phải file zero")
    for _, f, _ in r["dust"]:
        _dt = RECS[f].get("Date/Time (dd/mm/yyyy)") or RECS[f].get("Date &", "")
        if _dt[:10] != SAMPLE_DATE:
            raise SystemExit(f"[FATAL] mẫu {f} không đo ngày {SAMPLE_DATE}")


def dust_vals(f):
    return [RECS[f]["Ch2"], RECS[f]["Ch3"], RECS[f]["Ch6"]]


def dust_ok():
    return all(v <= lim for r in ROOMS for _, f, _ in r["dust"] for v, lim in zip(dust_vals(f), ISO8_LIMITS))


def vs_value(sample):
    vol_m3 = vs_volume(sample) / 1000.0
    kq = VI_SINH_KQ.get(sample)
    if kq not in (None, ""):
        return kq
    cfu = VI_SINH_CFU_DIA.get(sample)
    if cfu is None:
        return PLACEHOLDER
    if cfu == 0:
        return f"< {round(1 / vol_m3)}"
    return round(cfu / vol_m3)


def vs_ok():
    vals = [vs_value(s) for r in ROOMS for _, s, _ in r["vs"]]
    if any(v == PLACEHOLDER for v in vals):
        return None
    return all(within(str(v).replace(".", ","), f"≤ {VS_LIMIT}") for v in vals)


def _optimized(path: str, max_w: int = 1200) -> str:
    from PIL import Image, ImageOps
    out_dir = os.path.join(os.path.dirname(path), "_optimized")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0] + ".jpg")
    im = ImageOps.exif_transpose(Image.open(path))
    if im.height > im.width:
        im = im.rotate(90, expand=True)
    if im.width > max_w:
        im = im.resize((max_w, round(im.height * max_w / im.width)), Image.Resampling.LANCZOS)
    im.convert("RGB").save(out, "JPEG", quality=88)
    return out


def build_layouts(overwrite: bool = False) -> list:
    """Sơ đồ người dùng vẽ sẵn (AGENTS 8C) — dùng thẳng PNG, chú thích như form các đợt trước."""
    return [{"path": SO_DO_BUI, "caption_vn": "Sơ đồ 1: Vị trí đo nồng độ hạt bụi",
             "caption_en": "Sơ đồ 1: Vị trí đo nồng độ hạt bụi"},
            {"path": SO_DO_VS, "caption_vn": "Sơ đồ 2: Vị trí lấy mẫu vi sinh vật trong không khí",
             "caption_en": "Sơ đồ 2: Vị trí lấy mẫu vi sinh vật trong không khí"}]


# ---------------------------------------------------------------------------
# Dossier
# ---------------------------------------------------------------------------
def build_dossier(layouts) -> Dossier:
    pdir = os.path.join(INPUT_DIR, "THUC HIEN", "PHOTO")
    photos = [{"path": _optimized(os.path.join(pdir, f)), "caption_vn": "", "caption_en": ""}
              for f in sorted(os.listdir(pdir)) if f.lower().endswith(".jpg") and "use" in f.lower()]
    locations = []
    for r in ROOMS:
        nd, nv = len(r["dust"]), len(r["vs"])
        locations.append(MonitoringLocation(
            name_vn=r["vn"], name_en=r["en"], area_m2=r["area"], clean_class=f"ISO {ISO_CLASS}",
            state_vn="Trạng thái nghỉ", state_en="At rest",
            points_summary_vn=[f"Nồng độ hạt bụi: {nd:02d} vị trí;", f"Vi sinh vật trong không khí: {nv:02d} vị trí."],
            points_summary_en=[f"Particle concentration: {nd:02d} points;", f"Microorganisms: {nv:02d} points."],
        ))
    bui = [{"cap": f"ISO {ISO_CLASS}", "gioi_han": list(ISO8_LIMITS), "trang_so_do": TRANG_SO_DO_BUI,
            "diem": [{"khu_vuc": r["vn"], "vi_tri": n, "gia_tri": dust_vals(f)} for r in ROOMS for n, f, _ in r["dust"]]}]
    vi_sinh = [{"cap": GRADE, "gioi_han": VS_LIMIT, "trang_so_do": TRANG_SO_DO_VS,
                "diem": [{"khu_vuc": r["vn"], "vi_tri": n, "gia_tri": vs_value(s)} for r in ROOMS for n, s, _ in r["vs"]]}]
    return Dossier(
        code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE, reg_date=REG_DATE,
        sample_time_vn=f"Ngày {SAMPLE_DATE} từ {START} đến {END}",
        sample_time_en=f"From {SAMPLE_DATE}",
        sub_no=SUB_NO, is_multi_cert=True,
        dossier_type="cleanroom",
        scope_vn="Quan trắc chất lượng phòng sạch",            # như TBKQ đợt 6
        scope_en="Cleanroom quality monitoring",
        location_desc_vn=LOCATION_VN, location_desc_en=LOCATION_EN,
        procedure_vn="QUATEST 3 3030:2025, N2.TC.PS.01, N2.TC.09",
        procedure_en="QUATEST 3 3030:2025, N2.TC.PS.01, N2.TC.09",
        standards_vn=("- ISO 14644-1:2015 - Cleanrooms and associated controlled environments — Part 1: Classification "
                      "of air cleanliness by particle concentration;\n- WHO TRS 1044 (2022) – Phụ lục 2 – WHO good "
                      "manufacturing practices for sterile pharmaceutical products."),
        standards_en=("- ISO 14644-1:2015 - Cleanrooms and associated controlled environments — Part 1: Classification "
                      "of air cleanliness by particle concentration;\n- WHO TRS 1044 (2022) – Annex 2 – WHO good "
                      "manufacturing practices for sterile pharmaceutical products."),
        client=CLIENT,
        personnel=PersonnelInfo(executor="Nghĩa"),    # BBLM: Phạm Quốc Nghĩa -> GĐV ký Phạm Quốc Nghĩa
        equipments=[eq("aerotrak_9350"), eq("buck_b30120")],
        locations=locations,
        photos=photos, layouts=layouts,
        results_data={"bui_3kenh": bui, "vi_sinh": vi_sinh, "layout_cols": 1, "layout_width_cm": 13.5,
                      "photo_cols": 3},     # phòng sạch nhiều vị trí: lưới 3 cột (AGENTS mục 3) — bỏ khoảng trống trang 2
        input_dir=INPUT_DIR, output_dir="", network_dir="",
    )


# ---------------------------------------------------------------------------
# Hậu xử lý DOCX (helper chép từ build_127215.py)
# ---------------------------------------------------------------------------
def _replace_in_paragraph(p_el, old: str, new: str) -> bool:
    ts = [t for t in p_el.iter(qn("w:t"))]
    full = "".join(t.text or "" for t in ts)
    i = full.find(old)
    if i < 0:
        return False
    j = i + len(old)
    pos = 0
    done = False
    for t in ts:
        s, e = pos, pos + len(t.text or "")
        pos = e
        if e <= i or s >= j:
            continue
        txt = t.text or ""
        a, b = max(i, s) - s, min(j, e) - s
        t.text = txt[:a] + ("" if done else new) + txt[b:]
        t.set(qn("xml:space"), "preserve")
        done = True
    return True


def _replace_in_doc(doc, old, new) -> int:
    n = 0
    if old == new or old in new:          # tránh lặp vô hạn (vd LOD < 10 -> < 10)
        return 0
    for p in doc.element.body.iter(qn("w:p")):
        while _replace_in_paragraph(p, old, new):
            n += 1
    return n


def _grid_cells(tr):
    out, col = [], 0
    trPr = tr.find(qn("w:trPr"))
    gb = trPr.find(qn("w:gridBefore")) if trPr is not None else None
    if gb is not None:
        col = int(gb.get(qn("w:val")))
    for tc in tr.findall(qn("w:tc")):
        tcPr = tc.find(qn("w:tcPr"))
        gs = tcPr.find(qn("w:gridSpan")) if tcPr is not None else None
        span = int(gs.get(qn("w:val"))) if gs is not None else 1
        out.append((tc, col, span))
        col += span
    return out


def _shift_width(tbl, src: int, dst: int, frac: float):
    """Chuyển `frac` độ rộng cột lưới `src` sang cột `dst`, cập nhật tcW các ô."""
    cols = tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
    d = int(int(cols[src].get(qn("w:w"))) * frac)
    cols[src].set(qn("w:w"), str(int(cols[src].get(qn("w:w"))) - d))
    cols[dst].set(qn("w:w"), str(int(cols[dst].get(qn("w:w"))) + d))
    widths = [int(c.get(qn("w:w"))) for c in cols]
    for tr in tbl.findall(qn("w:tr")):
        for tc, c0, span in _grid_cells(tr):
            tcPr = tc.find(qn("w:tcPr"))
            tcW = tcPr.find(qn("w:tcW")) if tcPr is not None else None
            if tcW is None:
                continue
            w = sum(widths[c0:c0 + span])
            if tcW.get(qn("w:type")) == "pct":
                tcW.set(qn("w:w"), str(round(5000 * w / sum(widths))))
            elif tcW.get(qn("w:type")) == "dxa":
                tcW.set(qn("w:w"), str(w))


def _fix_cover_lists(doc):
    """Thiết bị / Căn cứ (Table 0): bỏ numPr (tránh '- - '), thụt 0 (AGENTS mục 14)."""
    for row in doc.tables[0].rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                if not p.text.lstrip().startswith("- "):
                    continue
                pPr = p._p.get_or_add_pPr()
                for el in pPr.findall(qn("w:numPr")) + pPr.findall(qn("w:ind")):
                    pPr.remove(el)
                ind = OxmlElement("w:ind")
                ind.set(qn("w:left"), "0")
                ind.set(qn("w:hanging"), "0")
                pPr.append(ind)


def _keep_table_together(tbl):
    rows = tbl.rows
    for i, row in enumerate(rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        for tc in row._tr.tc_lst:
            for p_el in tc.iter(qn("w:p")):
                pPr = p_el.get_or_add_pPr()
                for el in pPr.findall(qn("w:keepNext")):
                    pPr.remove(el)
                if i < len(rows) - 1:
                    pPr.insert(0, OxmlElement("w:keepNext"))


def _superscript_header_marks(tbl):
    from docx.text.run import Run
    for row in tbl.rows[:2]:
        for cell in row.cells:
            for p in cell.paragraphs:
                for r in list(p.runs):
                    m = re.search(r"\(\d\)", r.text)
                    if not m:
                        continue
                    if r.text.strip() == m.group(0):
                        r.font.superscript = True
                        continue
                    if r.font.superscript:
                        continue
                    before, mark, after = r.text[:m.start()], m.group(0), r.text[m.end():]
                    r.text = before
                    nr = copy.deepcopy(r._r)
                    r._r.addnext(nr)
                    sr = Run(nr, p)
                    sr.text = mark
                    sr.font.superscript = True
                    if after.strip():
                        ar = copy.deepcopy(r._r)
                        nr.addnext(ar)
                        Run(ar, p).text = after


def _keep_headings_with_tables(doc):
    for el in doc.element.body.iterchildren(qn("w:tbl")):
        if el.find(".//" + qn("w:drawing")) is not None:
            continue          # bảng ảnh / sơ đồ: không keepNext cả khối (gây nửa trang trắng — AGENTS mục 15)
        prev = el.getprevious()
        if prev is not None and prev.tag == qn("w:p") and "".join(t.text or "" for t in prev.iter(qn("w:t"))).strip():
            pPr = prev.get_or_add_pPr()
            if pPr.find(qn("w:keepNext")) is None:
                pPr.insert(0, OxmlElement("w:keepNext"))
            rows = el.findall(qn("w:tr"))
            for tr in rows[:min(4, len(rows) - 1)]:      # 2 dòng tiêu đề + 2 dòng đầu (AGENTS mục 3)
                for p_el in tr.iter(qn("w:p")):
                    ppr = p_el.get_or_add_pPr()
                    if ppr.find(qn("w:keepNext")) is None:
                        ppr.insert(0, OxmlElement("w:keepNext"))


def _highlight_placeholders(doc):
    roots = [doc.element.body]
    for s in doc.sections:
        roots += [s.header._element, s.footer._element, s.first_page_header._element]
    for root in roots:
        for r in list(root.iter(qn("w:r"))):
            t = r.find(qn("w:t"))
            if t is None or PLACEHOLDER not in (t.text or "") or len(r.findall(qn("w:t"))) != 1:
                continue
            parts = t.text.split(PLACEHOLDER)
            pieces = []
            for i, part in enumerate(parts):
                if part:
                    pieces.append((part, False))
                if i < len(parts) - 1:
                    pieces.append((PLACEHOLDER, True))
            parent, idx = r.getparent(), r.getparent().index(r)
            extras = [c for c in r if c.tag not in (qn("w:rPr"), qn("w:t"))]
            if extras:
                lead = copy.deepcopy(r)
                for c in list(lead):
                    if c.tag == qn("w:t"):
                        lead.remove(c)
                parent.insert(idx + 1, lead)
                idx += 1
            for k, (txt, hl) in enumerate(pieces):
                nr = copy.deepcopy(r)
                for c in list(nr):
                    if c.tag not in (qn("w:rPr"), qn("w:t")):
                        nr.remove(c)
                nt = nr.find(qn("w:t"))
                nt.text = txt
                nt.set(qn("xml:space"), "preserve")
                if hl:
                    rpr = nr.find(qn("w:rPr"))
                    if rpr is None:
                        rpr = OxmlElement("w:rPr")
                        nr.insert(0, rpr)
                    h = OxmlElement("w:highlight")
                    h.set(qn("w:val"), "yellow")
                    rpr.append(h)
                parent.insert(idx + 1 + k, nr)
            parent.remove(r)


def _highlight_rest(doc):
    """Run nhiều <w:t> (có ngắt dòng) còn '………' chưa tô -> tô cả run (AGENTS mục 13)."""
    for r in doc.element.body.iter(qn("w:r")):
        if PLACEHOLDER in "".join(t.text or "" for t in r.findall(qn("w:t"))) and \
                r.find(f"{qn('w:rPr')}/{qn('w:highlight')}") is None:
            rpr = r.find(qn("w:rPr"))
            if rpr is None:
                rpr = OxmlElement("w:rPr"); r.insert(0, rpr)
            h = OxmlElement("w:highlight"); h.set(qn("w:val"), "yellow"); rpr.append(h)


def _highlight_gdv(doc):
    """Tô vàng đúng cụm chữ GĐV cần soát (GDV_HL) — tách run, chỉ tô phần khớp; bỏ qua header / bảng Ghi chú."""
    pats = sorted(GDV_HL, key=len, reverse=True)
    rx = re.compile("|".join(re.escape(p) for p in pats))
    for r in list(doc.element.body.iter(qn("w:r"))):
        ts = r.findall(qn("w:t"))
        if len(ts) != 1 or not ts[0].text or not rx.search(ts[0].text):
            continue
        if r.find(f"{qn('w:rPr')}/{qn('w:highlight')}") is not None:
            continue
        txt = ts[0].text
        if txt.strip() == "97" or "97" in txt and not re.search(r"(?<![\d,])97(?![\d,])", txt):
            pass
        parts, last = [], 0
        for m in rx.finditer(txt):
            if m.group(0) == "97" and not (txt.strip() == "97"):
                continue                                    # "97" chỉ tô ô diện tích
            if m.start() > last:
                parts.append((txt[last:m.start()], False))
            parts.append((m.group(0), True))
            last = m.end()
        if not any(h for _, h in parts):
            continue
        if last < len(txt):
            parts.append((txt[last:], False))
        parent, idx = r.getparent(), r.getparent().index(r)
        for k, (t_, h_) in enumerate(parts):
            nr = copy.deepcopy(r)
            for c in list(nr):
                if c.tag not in (qn("w:rPr"), qn("w:t")):
                    nr.remove(c)
            nt = nr.find(qn("w:t"))
            nt.text = t_
            nt.set(qn("xml:space"), "preserve")
            if h_:
                rpr = nr.find(qn("w:rPr"))
                if rpr is None:
                    rpr = OxmlElement("w:rPr"); nr.insert(0, rpr)
                h = OxmlElement("w:highlight"); h.set(qn("w:val"), "yellow"); rpr.append(h)
            parent.insert(idx + 1 + k, nr)
        parent.remove(r)


def _keep_result_blocks(doc):
    """Bảng kết quả ngắn + Ghi chú + 'Đánh giá:' + câu kết luận cùng trang; câu kết luận chỉ keepLines (AGENTS 3, 15)."""
    def kn(el, on=True):
        for p_el in ([el] if el.tag == qn("w:p") else list(el.iter(qn("w:p")))):
            ppr = p_el.get_or_add_pPr()
            for x in ppr.findall(qn("w:keepNext")):
                ppr.remove(x)
            if on:
                ppr.insert(0, OxmlElement("w:keepNext"))

    tbls = list(doc.element.body.iterchildren(qn("w:tbl")))[1:]
    for tbl in tbls:
        nxt = tbl.getnext()
        gaps = []
        while nxt is not None and nxt.tag == qn("w:p") and not "".join(t.text or "" for t in nxt.iter(qn("w:t"))).strip():
            gaps.append(nxt)
            nxt = nxt.getnext()
        if nxt is None or nxt.tag != qn("w:tbl"):
            continue
        first = "".join(t.text or "" for t in nxt.iter(qn("w:t"))).strip()
        if not first.startswith(("Ghi chú", "Note")):
            continue
        rows = tbl.findall(qn("w:tr"))
        for tr in (rows if len(rows) <= 12 else rows[-2:]):
            kn(tr)
        for g in gaps:
            kn(g)
        head = nxt.getnext()
        if head is None or head.tag != qn("w:p"):
            continue
        if "".join(t.text or "" for t in head.iter(qn("w:t"))).strip() not in ("Đánh giá:", "Assessment:"):
            kn(nxt, False)
            continue
        kn(nxt)
        kn(head)
        sent = head.getnext()
        if sent is not None and sent.tag == qn("w:p"):
            kn(sent, False)
            ppr = sent.get_or_add_pPr()
            if ppr.find(qn("w:keepLines")) is None:
                ppr.insert(0, OxmlElement("w:keepLines"))


def _keep_room_groups(doc):
    """Bảng kết quả có cột khu vực gộp dọc: các dòng của cùng một khu vực đi liền nhau (không chẻ 'Airlock' qua trang)."""
    for tbl in list(doc.element.body.iterchildren(qn("w:tbl")))[1:]:
        rows = tbl.findall(qn("w:tr"))

        def cont(tr):
            tcs = tr.findall(qn("w:tc"))
            vm = tcs[0].find(f"{qn('w:tcPr')}/{qn('w:vMerge')}") if tcs else None
            return vm is not None and vm.get(qn("w:val")) in (None, "continue")
        size, group, k = {}, {}, None                   # số dòng của nhóm chứa mỗi dòng
        for i, tr in enumerate(rows):
            k = k if cont(tr) and k is not None else i
            size[k] = size.get(k, 0) + 1
            group[i] = k
        for i, (tr, nxt) in enumerate(zip(rows[2:], rows[3:]), 2):          # bỏ 2 dòng tiêu đề
            if cont(nxt) and size[group[i]] <= 4:          # nhóm ≤ 4 dòng đi liền; dài hơn cho ngắt ([Page Blank])
                for p_el in tr.iter(qn("w:p")):
                    ppr = p_el.get_or_add_pPr()
                    if ppr.find(qn("w:keepNext")) is None:
                        ppr.insert(0, OxmlElement("w:keepNext"))


def _fix_vi_sinh(doc):
    """Bảng vi sinh: dòng giới hạn theo WHO TRS 1044 – GMP Grade D; thêm đoạn Đánh giá sau bảng Ghi chú (E44c)."""
    vs_tbls = [t for t in doc.tables if "vi sinh" in t.rows[-1].cells[0].text and "WHO TRS" in t.rows[-1].cells[0].text]
    if len(vs_tbls) != 1:
        print(f"[Warning] build_120423: thấy {len(vs_tbls)} bảng vi sinh (cần 1)")
        return
    t = vs_tbls[0]
    last = t._tbl.findall(qn("w:tr"))[-1]
    old = "".join(x.text or "" for x in last.iter(qn("w:t")))
    new = (f"Giới hạn mức độ ô nhiễm vi sinh vật đối với khu vực sạch {GMP(GRADE)} nêu tại {BASIS_VN}")
    cell_p = next(p for p in last.iter(qn("w:p")) if "".join(x.text or "" for x in p.iter(qn("w:t"))).strip())
    _replace_in_paragraph(cell_p, "".join(x.text or "" for x in cell_p.iter(qn("w:t"))), new)
    print(f"[build_120423_dot11] dòng giới hạn vi sinh: '{old}' -> '{new}'")
    _superscript_header_marks(t)       # 18 dòng: không ép cả bảng đi liền (để bảng ngắt trang, bỏ trang trống cuối)
    note_el = t._tbl.getnext()
    while note_el is not None and note_el.tag != qn("w:tbl"):
        note_el = note_el.getnext()
    paras = list(doc.paragraphs)
    head = next(p for p in paras if p.text.strip() == "Đánh giá:")
    sent = paras[paras.index(head) + 1]
    new_head, new_sent = copy.deepcopy(head._p), copy.deepcopy(sent._p)
    note_el.addnext(new_head)
    new_head.addnext(new_sent)
    rooms = "; ".join(f"“{r['vn']}”" for r in ROOMS)
    txt = (f"Kết quả phân tích tổng số vi sinh vật hiếu khí trong không khí tại {rooms} {verdict(vs_ok(), False)} "
           f"với mức quy định đối với khu vực sạch {GMP(GRADE)} theo {BASIS_VN}.")
    set_assessment_paragraph(Paragraph(new_sent, head._parent), txt, font_size=13, keep_next=False)


def _fix_misc(doc):
    """Cấp sạch bảng khu vực: 'ISO 8' + 'GMP Grade D' (vi sinh); câu WHO TRS 961 còn sót -> TRS 1044."""
    for t in doc.tables:
        hdr = " ".join(c.text for c in t.rows[0].cells)
        if "Cấp sạch" in hdr and len(t.columns) >= 3:
            if len(t._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))) == 4:
                _shift_width(t._tbl, src=3, dst=2, frac=0.06)     # 'ISO 8; GMP / Grade D' 2 dòng, cột chỉ tiêu 2 dòng
            for row in t.rows[1:]:
                for c in row.cells:
                    for p in c.paragraphs:
                        if p.text.strip() == f"ISO {ISO_CLASS}":
                            _replace_in_paragraph(p._p, f"ISO {ISO_CLASS}", f"ISO {ISO_CLASS}; {GMP(GRADE)}")
            for tr in t._tbl.findall(qn("w:tr"))[1:]:
                for h in tr.iter(qn("w:trHeight")):
                    if int(h.get(qn("w:val"), "0")) > 760:
                        h.set(qn("w:val"), "560")
    _replace_in_doc(doc, f"đối với cấp sạch {GRADE} nêu tại", f"đối với khu vực sạch {GMP(GRADE)} nêu tại")
    _replace_in_doc(doc, "WHO TRS 961 (2011) – Phụ lục 6", BASIS_VN)
    # LOD theo thể tích lấy mẫu: 100 L -> < 10, 200 L (Phòng mổ 10) -> < 5 CFU/m³
    vols = sorted({vs_volume(s) for r in ROOMS for _, s, _ in r["vs"]})
    if len(vols) == 1:
        new = f"“< {round(1000 / vols[0])} CFU/m³”"
    else:
        new = " hoặc ".join(f"“< {round(1000 / v)} CFU/m³” ({v} L)" for v in vols)
    _replace_in_doc(doc, "“< 10 CFU/m³”", "§LOD§")      # 2 bước: _replace_in_doc bỏ qua khi chuỗi cũ nằm trong mới
    _replace_in_doc(doc, "§LOD§", new)


def _drop_trailing_empty(doc):
    """Xóa đoạn trống ngay trước đường kết thúc (mục bị bỏ khỏi template) — tránh trang cuối chỉ có đường kết thúc."""
    body = doc.element.body
    paras = [el for el in body if el.tag == qn("w:p")]
    end = next((p for p in reversed(paras) if "AlternateContent" in p.xml), None)
    if end is None:
        return
    from Core.Styling.elements import is_blank_paragraph   # không xét chuỗi xml ('drawingml' trong namespace)
    prev = end.getprevious()
    while is_blank_paragraph(prev):
        nxt = prev.getprevious()
        body.remove(prev)
        prev = nxt


def finish_tbkq(src: str) -> str:
    doc = Document(src)
    _drop_trailing_empty(doc)
    _fix_cover_lists(doc)
    _fix_misc(doc)
    _fix_vi_sinh(doc)
    _keep_headings_with_tables(doc)
    _keep_result_blocks(doc)
    _keep_room_groups(doc)
    style_note_tables(doc)      # bảng Ghi chú 11pt in nghiêng (AGENTS mục 3)
    _highlight_placeholders(doc)
    _highlight_rest(doc)
    _highlight_gdv(doc)
    dst = os.path.join(os.path.dirname(src), f"TBKQ - viet - {SUB_NO} - phong sach - {CODE}.docx")
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)
    return dst


# ---------------------------------------------------------------------------
# BCKQ
# ---------------------------------------------------------------------------
SO_BUI = f"{CODE}/{SUB_NO}/Bụi"
SO_VI_SINH = f"{CODE}/{SUB_NO}/Vi sinh"


def bckq_ref_lines(kqtn, vs_date):
    mapping = "; ".join(f"{r['vn']}: mẫu {', '.join(str(s) for _, s, _ in r['vs'])}" for r in ROOMS)
    n_blank = f" và {len(VI_SINH_BLANKS):02d} mẫu blank" if VI_SINH_BLANKS else ""
    return [
        f"- Kết quả đo nồng độ hạt bụi: xem tại phiếu Tính toán kết quả nồng độ hạt bụi số {SO_BUI} ngày {SAMPLE_DATE}.",
        f"- Kết quả lấy mẫu vi sinh vật trong không khí ({N_VS} mẫu{n_blank}): xem tại phiếu Kết quả thử nghiệm "
        f"số {kqtn} ngày {vs_date} và phiếu Tính toán kết quả vi sinh vật trong không khí số {SO_VI_SINH} "
        f"ngày {vs_date}.",
        f"- Ký hiệu mẫu vi sinh (phiếu ghi chép, trùng ký hiệu vị trí trên sơ đồ): {mapping}"
        + (f"; mẫu blank: {BLANK_LIST}." if VI_SINH_BLANKS else "."),
    ]


def build_bckq(d: Dossier) -> str:
    b = BCKQBuilder(d)
    ctx = b.build_context()
    ctx["noi_dung_yc"] = "Lấy mẫu, phân tích vi sinh, và đo nồng độ bụi phòng sạch"     # BBLM mục 4
    vs_date = KQTN_NGAY or PLACEHOLDER
    ctx["tham_chieu"] = [
        *bckq_ref_lines(KQTN_SO or PLACEHOLDER, vs_date),
        *(["- KQTN của mẫu Blank: " + "; ".join(
            f"mẫu {s}: {v if v is not None else PLACEHOLDER} CFU/đĩa" for s, v in VI_SINH_BLANKS.items()) + "."]
          if VI_SINH_BLANKS else []),
    ]
    vs_name = "Vi sinh vật trong không khí (tổng số vi sinh vật hiếu khí)"
    dok, vok = dust_ok(), vs_ok()
    dat = (["Nồng độ hạt bụi"] if dok else []) + ([vs_name] if vok else [])
    khong = (["Nồng độ hạt bụi"] if dok is False else []) + ([vs_name] if vok is False else [])
    if vok is None:
        dat.append(f"{vs_name}: {PLACEHOLDER}")
    ctx["danh_gia"] = [{
        "khu_vuc": "; ".join(f"“{r['vn']}”" for r in ROOMS),
        "dat": ";\n".join(dat),
        "khong_dat": ";\n".join(khong) if khong else ("Không" if vok is not None else PLACEHOLDER),
        "can_cu": (f"ISO 14644-1:2015 (cấp sạch ISO {ISO_CLASS});\n{BASIS_VN} (khu vực sạch {GMP(GRADE)}: "
                   f"vi sinh vật ≤ {VS_LIMIT} CFU/m³)"),
    }]
    out = b.build(ctx=ctx, out_name=f"BCKQ - {SUB_NO} - phong sach - {CODE}.docx")
    doc = Document(out)
    _fix_misc(doc)
    _keep_headings_with_tables(doc)
    for p in doc.paragraphs:
        if p.text.strip().startswith(("Hình ảnh", "Sơ đồ", "Báo cáo của GĐV")):
            p.paragraph_format.keep_with_next = True
    _highlight_placeholders(doc)
    _highlight_rest(doc)
    _highlight_gdv(doc)
    doc.save(out)
    return out


# ---------------------------------------------------------------------------
# Excel phiếu tính toán (form phòng sạch chung, AGENTS mục 8C) — "Bụi 0,3" + "Vi sinh"
# ---------------------------------------------------------------------------
def build_excel() -> str:
    from openpyxl.styles import PatternFill
    yellow = PatternFill("solid", fgColor="FFFF00")
    book = CleanroomCalcBook()
    groups = [{"room": r["vn"], "cap": f"ISO {ISO_CLASS}",
               "limits": {"Ch2": ISO8_LIMITS[0], "Ch3": ISO8_LIMITS[1], "Ch6": ISO8_LIMITS[2]},
               "zero": RECS[r["zero"]], "points": [RECS[f] for _, f, _ in r["dust"]],
               "labels": [n for n, _, _ in r["dust"]]} for r in ROOMS]
    book.dust_aerotrak(groups, so=SO_BUI, date=SAMPLE_DATE, labels=LABELS)

    vs_date = KQTN_NGAY or PLACEHOLDER
    wv = book.extra_sheet("Vi sinh", so=SO_VI_SINH, date=vs_date, widths=(6, 36, 9, 11, 10, 10, 15, 13, 12, 11),
                          title="TÍNH TOÁN KẾT QUẢ VI SINH VẬT TRONG KHÔNG KHÍ")
    hdr = ("STT", "Vị trí lấy mẫu", "Ký hiệu mẫu", "Lưu lượng, L/phút", "Thời gian, phút", "Thể tích, L",
           "Số khuẩn lạc, CFU/đĩa (theo KQTN)", "Kết quả, CFU/m³", "Mức quy định, CFU/m³", "Đánh giá")
    for c, lbl in enumerate(hdr, 1):
        book.put(wv, 1, c, lbl, bold=True)
    wv.row_dimensions[1].height = 45
    items = sorted(((s, r["vn"], n) for r in ROOMS for n, s, _ in r["vs"]))
    for i, it in enumerate(items + [("blank", s) for s in VI_SINH_BLANKS]):
        r = 2 + i
        book.put(wv, r, 1, i + 1)
        if it[0] == "blank":
            bv = VI_SINH_BLANKS[it[1]]
            book.put(wv, r, 2, "Mẫu blank (TS)", align=LEFT)
            book.put(wv, r, 3, it[1])
            for c in (4, 5, 6, 8, 9, 10):
                book.put(wv, r, c, "-")
            c_ = book.put(wv, r, 7, bv)
            if bv is None:
                c_.fill = yellow
            continue
        sample, room, n = it
        book.put(wv, r, 2, f"{room} - vị trí {n}", align=LEFT)
        book.put(wv, r, 3, sample)
        book.put(wv, r, 4, VS_FLOW_LPM)
        book.put(wv, r, 5, vs_volume(sample) / VS_FLOW_LPM)
        book.put(wv, r, 6, f"=D{r}*E{r}")
        cfu = VI_SINH_CFU_DIA.get(sample)
        c_ = book.put(wv, r, 7, "< 1" if cfu == 0 else cfu)      # ghi như KQTN (AGENTS mục 13)
        if cfu is None:
            c_.fill = yellow
        kq = VI_SINH_KQ.get(sample)
        if kq not in (None, ""):
            book.put(wv, r, 8, kq)
        else:
            book.put(wv, r, 8, f'=IF(G{r}="","",IF(ISNUMBER(G{r}),ROUND(G{r}*1000/F{r},0),'
                               f'"< "&ROUND(1000/F{r},0)))', fmt="0")
        book.put(wv, r, 9, f"≤ {VS_LIMIT}")
        book.put(wv, r, 10, f'=IF(H{r}="","",IF(ISNUMBER(H{r}),IF(H{r}<={VS_LIMIT},"Đạt","Không đạt"),"Đạt"))')

    out = os.path.join(INPUT_DIR, "ThucHien", f"{CODE} - {SUB_NO} - TinhToanPhongSach.xlsx")
    book.save(out)
    for n in book.notes:
        print(f"[build_120423_dot11] {n}")
    print(f"[build_120423_dot11] Excel -> {out}")
    return out


def split_edoc() -> list:
    """BBLM = file scan BBLM 2 trang; Ghi chép = file scan ghi chép 4 trang (AGENTS mục 8A)."""
    import fitz
    from Core.Tools.scan_splitter import finish_edoc   # bỏ trang trắng + xoay đúng hướng (AGENTS 8A)
    edoc = os.path.join(INPUT_DIR, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    outs = []
    for name, srcf in ((f"{CODE6} - BBLM.pdf", SCAN_BBLM), (f"{CODE6} - Ghi Chep.pdf", SCAN_GC)):
        dst = fitz.open()
        dst.insert_pdf(fitz.open(srcf))
        p = os.path.join(edoc, name)
        finish_edoc(dst, INPUT_DIR, name)
        dst.save(p)
        outs.append(p)
        print(f"[build_120423_dot11] Edoc -> {p}")
    return outs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true", help="Xuất PDF (Word/Excel COM) + chèn giấy tiêu đề UpChungThu")
    ap.add_argument("--tao-lai-so-do", action="store_true", help="Dựng lại 2 file .drawio từ tọa độ trong code")
    ap.add_argument("--chi-so-do", action="store_true", help="Chỉ dựng/xuất sơ đồ")
    args = ap.parse_args()
    layouts = build_layouts(overwrite=args.tao_lai_so_do)
    if args.chi_so_do:
        return
    d = build_dossier(layouts)
    d.ensure_output_directories()
    split_edoc()
    vn = finish_tbkq(CleanroomHandler(d).build_tbkq(is_en=False))
    bckq = build_bckq(d)
    xlsx = build_excel()
    docs = [bckq, vn]
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        ex = PDFExporter(d)
        ex.export_files(docs)
        ex.export_excel_files([xlsx])
    print("\n===== QA =====")
    print(f"  Bụi: {'phù hợp' if dust_ok() else 'KHÔNG phù hợp'} ISO {ISO_CLASS}; vi sinh: "
          f"{ {None: 'chờ KQTN', True: 'phù hợp', False: 'KHÔNG phù hợp'}[vs_ok()] }")
    for p in docs:
        print(f"  {check_single_docx(p, code=d.code).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
