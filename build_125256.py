# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D125256 - Công ty TNHH Một thành viên Dược Sài Gòn (Sapharco) — buồng LAF và phòng LAF (16/11/2026).
1 chứng thư (mã trần), chỉ Tiếng Việt (PYC mục 15). Khuôn trình bày theo TBKQ 2025 cùng khách
(Z:\\...\\2025\\711N2.25DG -Dược SG - LAF: 711-TBKQ - 1/2 (bụi + vi sinh), 3/4 (vận tốc gió)) + build_127215.py
(GMP Grade C/D, WHO TRS 961) + build_143038.py (phụ lục tự dựng).

Nguồn (Input/125256 — chép từ Z "Q326D125256 - Dược Sài Gòn - Phòng sạch - vskk - swab" 20/11/2026, chỉ đọc):
  20261120145540011.pdf — scan hiện trường 6 trang:
      tr. 1–2 BBLM BM3030.02 ngày 16/11/2026: PYC Q326D125256 ngày 05/10/2026; "Công ty TNHH Một thành viên Dược Sài
          Gòn", 18-20 Nguyễn Trường Tộ, phường Xóm Chiếu, TP HCM; nội dung "Đo đạc và đánh giá buồng LAF và phòng LAF";
          địa điểm (viết tay) "Phòng LAF - Công ty TNHH MTV Dược Sài Gòn - <địa chỉ>"; 09:00 – 15:00 16/11/2026;
          thiết bị AeroTrak 9350, TSI 8375, Kanomax 6501; quy trình QUATEST 3 3030:2025; N2.TC.PS.01; N2.TC.09;
          STT 1 bụi "Phòng LAF và phòng đặt LAF" 06; STT 2 vận tốc gió "Phòng LAF" 08 vị trí/HEPA (viết tay);
          STT 3 chênh áp HEPA "Phòng LAF" 02; STT 4 vi sinh không khí đặt đĩa "Phòng LAF và Phòng đặt LAF" 10 (1 → 10);
          STT 5 vi sinh bề mặt đĩa tiếp xúc 10 (1 → 10); chỉ tiêu tổng số vi sinh vật hiếu khí; "Tại thời điểm thực
          hiện, khu vực nêu trên ở trạng thái nghỉ"; người thực hiện Nguyễn Tiến Phát; đại diện KH Nguyễn Quỳnh Thư.
      tr. 3–6 Ghi chép BM3030.01: bụi DPC 9350, zero 1315; Phòng LAF 1, 2 (1316, 1317) "Cấp C"; Phòng đặt LAF 3 – 6
          (1318 – 1321) "Cấp D". Tốc độ gió "Buồng LAF" Kanomax 6501, cách mặt cấp gió 15 cm, 16 vị trí (sơ đồ 4×4
          zigzag): 1 0,36; 2 0,36; 3 0,37; 4 0,37; 5 0,35; 6 0,38; 7 0,38; 8 0,39; 9 0,38; 10 0,36; 11 0,37; 12 0,38;
          13 0,38; 14 0,38; 15 0,37; 16 0,39 (chữ nhỏ, chưa chắc). HVAC cấp trên xuống, hồi tường, không sản xuất (nghỉ).
          Chênh áp "Phòng LAF" TSI 8375: màng lọc phải 101 / 102 / 101 Pa; màng lọc trái 94,4 / 93,5 / 94,6 Pa.
          Vi sinh đặt đĩa: đĩa 01 – 10, 09h30 – 13h30 (4 h). Đĩa tiếp xúc Rodac ~25 cm²: 1 – 10, 14h00.
          Không ghi tên vị trí lấy mẫu vi sinh, không có mẫu blank.
  Scan/… Scan PYC.pdf — 10 trang: PKSCV (Toàn + Minh), trang trắng, PYC (MST 0300523385, mục 15 Tiếng Việt,
      ngày dự kiến trả kết quả trống), điều kiện chung, PYC (bản 2), điều kiện chung, báo giá QONV26015312
      (29/09/2026: vi sinh không khí đặt đĩa 4 h 05 vị trí; bề mặt 05 vị trí; vận tốc gió 01 vị trí; bụi "Buồng Lab
      cấp C 2,02 m² 02 vị trí", "Phòng Lab cấp D 8,84 m² 05 vị trí"; chênh áp HEPA 01 cái), trang xác nhận báo giá.
  6ChannelFixed.xlsx/.pdf — AeroTrak 9350-02 S/N 93502239001, Σ, # / m³, file 1315 – 1321 (zone 125256 - C / D).
  Photos-1-001 (7)/Use — 4 ảnh người dùng chọn.
  Thuc hien/ — biểu mẫu BM3030.01/.02 in sẵn (file người dùng, không dùng làm nguồn số liệu).
  MST 0300523385 (tax_helper 20/11/2026): EXACT_MATCH — "Công ty TNHH Một thành viên Dược Sài Gòn",
      "SAIGON PHARMACEUTICAL COMPANY LIMITED", Số 18-20 Nguyễn Trường Tộ, phường Xóm Chiếu, TP HCM, đang hoạt động.
  CHƯA CÓ KQTN vi sinh -> kết quả vi sinh, số / ngày KQTN, ngày ban hành để '………' tô vàng (AGENTS mục 2, 13).

Quyết định của người dùng (20/11/2026):
  - "hồ sơ này chưa có KQTN".
  - Số chứng thư: "1 chứng thư gộp".
  - Vận tốc gió: "≥ 0,36, theo trung bình" -> đánh giá theo vận tốc trung bình 16 vị trí (không xét từng vị trí).
  - Vị trí vi sinh: "Như 2025" (suy luận (4), sơ đồ (7)).
  - Diện tích: "Điều chỉnh diện tích phòng", "cứ ghi diện tích 7,9m2" -> Phòng đặt LAF 7,9 m² (thay 8,84 của
    báo giá; 7,9 m² -> 4 vị trí bụi theo ISO 14644-1 Bảng A.1, khớp số đã đo). Phòng LAF giữ 2,02 m².

Suy luận của AI (cần người dùng xác nhận):
  (1) Số chứng thư: 1 chứng thư gộp bụi + vi sinh + vận tốc gió + chênh áp (2025 tách vận tốc gió thành chứng thư riêng).
  (2) Diện tích, cấp sạch theo báo giá + TBKQ 2025: Phòng LAF 2,02 m² GMP Grade C; Phòng đặt LAF 8,84 m² GMP Grade D;
      mức WHO TRS 961 (2011) – Phụ lục 6 (bụi trạng thái nghỉ; vi sinh đặt đĩa C ≤ 50 CFU/4h, D ≤ 100; đĩa tiếp xúc
      C ≤ 25 CFU/đĩa, D ≤ 50) như 2025.
  (3) Bụi: Phòng đặt LAF 04 vị trí (BBLM, ghi chép, 2025) — báo giá ghi 05.
  (4) Vi sinh: vị trí 1 – 5 = Phòng LAF, 6 – 10 = Phòng đặt LAF; mỗi vị trí cả đặt đĩa và đĩa tiếp xúc (như 2025);
      BBLM 10 + 10 mẫu, báo giá 05 + 05.
  (5) Vận tốc gió: mức "≥ 0,36 m/s cung cấp bởi khách hàng" như TBKQ 2025.
  (6) Chênh áp màng lọc HEPA: không có mức -> chỉ ghi số (trung bình 3 lần), không Đánh giá.
  (7) Sơ đồ: tự vẽ theo sơ đồ 2025 (kích thước 2,6 × 3,4 m, vị trí bụi / vi sinh) và sơ đồ 4×4 trên phiếu ghi chép.
  (8) Thiết bị vi sinh ghi theo phiếu ghi chép (đĩa tiếp xúc Rodac; khay inox, đĩa môi trường).
  (9) Ngày yêu cầu cấp KQTN = ngày lấy mẫu + 8 = 24/11/2026 (PYC trống — AGENTS mục 13).

Chạy:  python build_125256.py          (DOCX + XLSX + Edoc + sơ đồ)
       python build_125256.py --pdf    (thêm PDF qua Word/Excel COM + UpChungThu)
Khi có KQTN: điền SETTLE / CONTACT (CFU như phiếu KQTN, '< 1' khi KPH), KQTN_SO, KQTN_NGAY, KQTN_NHAN_MAU rồi chạy lại
(CERT_DATE tự = KQTN_NGAY).
Không đồng bộ Z trong code — chép bằng `python Core/Tools/ai_files.py chep 125256 --ghi` (AGENTS mục 0).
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
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_ton_tai_Z"))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, Cm
from docx.text.paragraph import Paragraph

from Core.Models import Dossier, ClientInfo, Equipment, PersonnelInfo, MonitoringLocation
from Core.Builders.bckq_builder import BCKQBuilder
from Core.Builders.handlers.cleanroom import CleanroomHandler
from Core.Builders.tag_context import PLACEHOLDER, verdict, style_note_tables, appendix_total_field
from Core.Styling import set_assessment_paragraph
from Core.Styling.elements import add_document_ending_line
from Core.Styling.styles import set_cell_shading
from Core.Styling.tables import format_table_structure, add_tbl_header
from Core.Tools.cleanroom_calc import CleanroomCalcBook, read_aerotrak, LEFT
from Core.Tools.kqtn_late import tre_han_text
from Core.Tools.qa_check import check_single_docx
from Core.Tools.equipment_names import eq  # tên máy chuẩn (AGENTS mục 14)

CODE = "Q326D125256"
CODE6 = "125256"
REG_DATE = "05/10/2026"
SAMPLE_DATE = "16/11/2026"
START, END = "09:00", "15:00"                 # BBLM mục 6
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
SCAN_FIELD = os.path.join(INPUT_DIR, "20261120145540011.pdf")      # tr. 1–2 BBLM, 3–6 ghi chép
SCAN_PYC = os.path.join(INPUT_DIR, "Scan", "Q326D125256 - Dược Sài Gòn - Scan PYC.pdf")
RAW_XLSX = os.path.join(INPUT_DIR, "6ChannelFixed.xlsx")
PHOTO_DIR = os.path.join(INPUT_DIR, "Photos-1-001 (7)", "Use")
DIAG_DIR = os.path.join(INPUT_DIR, "TBKQ", "_diagrams")
NGAY_YC_KQTN = "24/11/2026"                   # TẠM: ngày lấy mẫu + 8 (AGENTS mục 13)

# --- Vi sinh: CHƯA có KQTN. Điền khi có rồi chạy lại ---
KQTN_SO = ""            # vd "VSTN26xxxxx.01 - .20"
KQTN_NGAY = ""          # ngày phiếu KQTN -> ngày ban hành TBKQ (AGENTS mục 2)
KQTN_NHAN_MAU = ""      # "Ngày nhận mẫu" trên phiếu KQTN
# kết quả ghi như KQTN (AGENTS mục 13): số nguyên hoặc "< 1"; None = chưa có
SETTLE = {k: None for k in range(1, 11)}      # đặt đĩa 4 h, CFU/4h — đĩa 01..10
CONTACT = {k: None for k in range(1, 11)}     # đĩa tiếp xúc Rodac, CFU/đĩa — đĩa 1..10

CERT_DATE = KQTN_NGAY or PLACEHOLDER

CLIENT = ClientInfo(
    name_vn="Công ty TNHH Một thành viên Dược Sài Gòn",
    name_en="Saigon Pharmaceutical Company Limited",            # tên quốc tế theo MST (AGENTS mục 15)
    address_vn="18-20 Nguyễn Trường Tộ, phường Xóm Chiếu, Thành phố Hồ Chí Minh",
    address_en="18-20 Nguyen Truong To Street, Xom Chieu Ward, Ho Chi Minh City",
)
LOCATION_VN = f"Phòng LAF - {CLIENT.name_vn} - {CLIENT.address_vn}"      # BBLM mục 5 (mở rộng "MTV")
LOCATION_EN = f"LAF room - {CLIENT.name_en} - {CLIENT.address_en}"
EXECUTOR = "Phát"           # BBLM: Nguyễn Tiến Phát -> GĐV ký theo AGENTS mục 13 (gdv_signer); người báo cáo Phát + Nam

BASIS_VN, BASIS_EN = "WHO TRS 961 (2011) – Phụ lục 6", "WHO TRS 961 (2011) – Annex 6"
GRADE_LIMITS = {"C": (352000, 2900), "D": (3520000, 29000)}     # trạng thái nghỉ, hạt/m³: d ≥ 0,5 / 5 µm
GRADE_SETTLE = {"C": 50, "D": 100}          # CFU/4h (đĩa Ø 90 mm)
GRADE_CONTACT = {"C": 25, "D": 50}          # CFU/đĩa (Ø 55 mm)


def GMP(g: str) -> str:
    """Cấp sạch A/B/C/D theo GMP -> 'GMP Grade C' (AGENTS 8C, người dùng chốt 10/11/2026)."""
    return f"GMP Grade {g}"


ZERO_FILE = 1315
# (tên VN, tên EN, cấp, diện tích, [(vị trí bụi, file)], [vị trí vi sinh])
ROOMS = [
    ("Phòng LAF", "LAF room", "C", "2,02", [(1, 1316), (2, 1317)], [1, 2, 3, 4, 5]),
    ("Phòng đặt LAF", "LAF placement room", "D", "7,9",   # người dùng 20/11/2026: "cứ ghi diện tích 7,9m2"
     [(3, 1318), (4, 1319), (5, 1320), (6, 1321)],
     [6, 7, 8, 9, 10]),
]
GROUP_ORDER = ("C", "D")
TRANG_SO_DO = "2"            # trang phụ lục chứa sơ đồ — kiểm tra lại trên PDF

VEL_AREA = "Phòng LAF"
VEL = {1: 0.36, 2: 0.36, 3: 0.37, 4: 0.37, 5: 0.35, 6: 0.38, 7: 0.38, 8: 0.39,
       9: 0.38, 10: 0.36, 11: 0.37, 12: 0.38, 13: 0.38, 14: 0.38, 15: 0.37, 16: 0.39}
VEL_LIMIT = 0.36            # suy luận (5): mức KH như TBKQ 2025 — chờ người dùng
VEL_DIST_CM = 15
HEPA_DP = [("Màng lọc HEPA bên phải", [101, 102, 101]), ("Màng lọc HEPA bên trái", [94.4, 93.5, 94.6])]

LABELS, RECS = read_aerotrak(RAW_XLSX)
_need = [ZERO_FILE] + [f for r in ROOMS for _, f in r[4]]
if [f for f in _need if f not in RECS]:
    raise SystemExit(f"[FATAL] 6ChannelFixed.xlsx thiếu file {[f for f in _need if f not in RECS]}")


def dec(v, nd=2) -> str:
    return f"{v:.{nd}f}".replace(".", ",")


def rooms_of(grade):
    return [r for r in ROOMS if r[2] == grade]


def dust_ok(grade):
    lim05, lim5 = GRADE_LIMITS[grade]
    return all(RECS[f]["Ch2"] <= lim05 and RECS[f]["Ch6"] <= lim5 for r in rooms_of(grade) for _, f in r[4])


def _num(v):
    """'< 1' -> 0 (đạt), số -> số, None -> None."""
    if v is None:
        return None
    if isinstance(v, str):
        return 0 if v.strip().startswith("<") else float(v.replace(",", "."))
    return v


def vs_ok(grade):
    pts = [p for r in rooms_of(grade) for p in r[5]]
    vals = [(_num(SETTLE[p]), GRADE_SETTLE[grade]) for p in pts] + [(_num(CONTACT[p]), GRADE_CONTACT[grade]) for p in pts]
    if any(v is None for v, _ in vals):
        return None
    return all(v <= lim for v, lim in vals)


def vel_avg() -> float:
    """Vận tốc gió trung bình 16 vị trí, làm tròn 2 số lẻ (đánh giá theo trung bình — người dùng chốt 20/11/2026)."""
    return round(sum(VEL.values()) / len(VEL) + 1e-9, 2)


def vel_ok() -> bool:
    return vel_avg() >= VEL_LIMIT


def show(v) -> str:
    return PLACEHOLDER if v is None else str(v).replace(".", ",")


def dp_avg(reads):
    return round(sum(reads) / len(reads), 1)



# ---------------------------------------------------------------------------
# Tiện ích DOCX (từ build_143038 / build_127215)
# ---------------------------------------------------------------------------
def _ptext(el):
    import unicodedata          # template BCKQ dùng dấu tổ hợp (NFD) -> so chữ theo NFC
    return unicodedata.normalize("NFC", "".join(t.text or "" for t in el.iter(qn("w:t"))))


def _hl(run):
    rpr = run._r.get_or_add_rPr()
    if rpr.find(qn("w:highlight")) is None:
        h = OxmlElement("w:highlight")
        h.set(qn("w:val"), "yellow")
        rpr.append(h)


def add_runs(p, text, size, bold=False, italic=False):
    """Ghi chữ vào đoạn; chỉ phần '………' được tô vàng (AGENTS mục 13)."""
    for i, piece in enumerate(text.split(PLACEHOLDER)):
        if i:
            r = p.add_run(PLACEHOLDER)
            r.font.size, r.bold, r.italic = Pt(size), bold, italic
            r.font.name = "Times New Roman"
            _hl(r)
        if piece:
            r = p.add_run(piece)
            r.font.size, r.bold, r.italic = Pt(size), bold, italic
            r.font.name = "Times New Roman"


def _keep(p_el):
    pPr = p_el.get_or_add_pPr()
    if pPr.find(qn("w:keepNext")) is None:
        pPr.insert(0, OxmlElement("w:keepNext"))


def _keep_rows(rows):
    for tr in rows:
        for p_el in tr.iter(qn("w:p")):
            _keep(p_el)


def _keep_table_head(tbl_el, n=4):
    rows = tbl_el.findall(qn("w:tr"))
    _keep_rows(rows[:min(n, len(rows) - 1)])


def _is_note_table(el) -> bool:
    return el is not None and el.tag == qn("w:tbl") and _ptext(el).strip().startswith(("Ghi chú", "Note"))


def _fix_cover_lists(doc):
    """Thiết bị / Căn cứ (Table 0): bỏ numPr (tránh '- - '), thụt 0 để mọi dòng '- ' thẳng hàng (AGENTS mục 14)."""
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


def _keep_headings_with_tables(doc):
    """Tiêu đề mục đứng ngay trước bảng kết quả -> keepNext; tiêu đề cột + 3 dòng đầu đi liền (AGENTS mục 3)."""
    for el in doc.element.body.iterchildren(qn("w:tbl")):
        prev = el.getprevious()
        if prev is not None and prev.tag == qn("w:p") and _ptext(prev).strip():
            _keep(prev)
            rows = el.findall(qn("w:tr"))
            _keep_rows(rows[:min(5, len(rows) - 1)])


def _set_text(p_el, text: str, superscript_tail: str = ""):
    """Đặt lại chữ của đoạn, giữ định dạng run đầu; `superscript_tail` = phần cuối in chỉ số trên (vd '(1)')."""
    runs = p_el.findall(qn("w:r"))
    proto = copy.deepcopy(runs[0])
    for r in runs:
        p_el.remove(r)
    for ch in [c for c in p_el if c.tag != qn("w:pPr")]:
        p_el.remove(ch)

    def run(txt, sup=False):
        r = copy.deepcopy(proto)
        for c in [c for c in r if c.tag != qn("w:rPr")]:
            r.remove(c)
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            r.insert(0, rpr)
        for va in rpr.findall(qn("w:vertAlign")):
            rpr.remove(va)
        if sup:
            va = OxmlElement("w:vertAlign")
            va.set(qn("w:val"), "superscript")
            rpr.append(va)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = txt
        r.append(t)
        p_el.append(r)
    run(text)
    if superscript_tail:
        run(superscript_tail, True)


def _set_cell(tc, text: str, superscript_tail: str = ""):
    """Ô bảng (chép từ bảng mẫu): giữ đoạn đầu có run, bỏ đoạn thừa, ghi chữ mới (mỗi '\\n' một đoạn)."""
    ps = tc.findall(qn("w:p"))
    base = next((p for p in ps if p.findall(qn("w:r"))), ps[0])
    for p in ps:
        if p is not base:
            tc.remove(p)
    lines = text.split("\n")
    cur = base
    for i, line in enumerate(lines):
        if i:
            nxt = copy.deepcopy(base)
            cur.addnext(nxt)
            cur = nxt
        _set_text(cur, line, superscript_tail if i == len(lines) - 1 else "")


def note_rows(proto, lines):
    """Bảng 'Ghi chú' chép từ bảng mẫu: dòng tiêu đề + mỗi ghi chú một dòng (marker | nội dung)."""
    el = copy.deepcopy(proto)
    rows = el.findall(qn("w:tr"))
    item = rows[-1]
    for r in rows[1:]:
        el.remove(r)
    for marker, text in lines:
        tr = copy.deepcopy(item)
        el.append(tr)
        tcs = tr.findall(qn("w:tc"))
        _set_cell(tcs[0], marker)
        _set_cell(tcs[1], text)
    return el


class Body:
    """Ghi tuần tự các khối vào trước một mốc (mặc định: sectPr cuối thân văn bản)."""

    def __init__(self, doc, text_proto, size):
        self.doc, self.proto, self.size = doc, text_proto, size
        self.sect = doc.element.body.find(qn("w:sectPr"))

    def emit(self, el):
        self.sect.addprevious(el)
        return el

    def para(self, text="", bold=False, italic=False, indent_cm=None, keep_next=False, space_before=None):
        el = copy.deepcopy(self.proto)
        for ch in [c for c in el if c.tag != qn("w:pPr")]:
            el.remove(ch)
        self.emit(el)
        p = Paragraph(el, self.doc._body)
        add_runs(p, text, self.size, bold, italic)
        pf = p.paragraph_format
        if indent_cm is not None:
            pf.left_indent = Cm(indent_cm)
            pf.first_line_indent = Cm(0)
        if keep_next:
            pf.keep_with_next = True
        if space_before is not None:
            pf.space_before = Pt(space_before)
        return p

    def table(self, rows, cols, widths_pct, header_rows=1, size=13, row_height=440):
        t = self.doc.add_table(rows=rows, cols=cols)
        self.emit(t._tbl)
        format_table_structure(t, row_height=row_height)
        for mar in list(t._tbl.iter(qn("w:tcMar"))):     # E51: tcMar 40/40 làm Word cộng thêm ~4,5 pt/dòng
            mar.getparent().remove(mar)
        total = 9355
        for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths_pct):
            gc.set(qn("w:w"), str(round(total * w / 100)))
        for row in t.rows:
            for c, w in zip(row._tr.findall(qn("w:tc")), widths_pct):
                tcPr = c.get_or_add_tcPr()
                old = tcPr.find(qn("w:tcW"))
                if old is not None:
                    tcPr.remove(old)
                tcW = OxmlElement("w:tcW")
                tcW.set(qn("w:w"), str(round(50 * w)))
                tcW.set(qn("w:type"), "pct")
                tcPr.insert(0, tcW)
        for r in t.rows[:header_rows]:
            add_tbl_header(r)
            for c in r.cells:
                set_cell_shading(c, "D9D9D9")
        t._size = size
        t._gap = 1 if row_height >= 440 else 0
        return t


def cell_text(table, cell, text, bold=False, italic=False, align="center"):
    for p in list(cell.paragraphs)[1:]:
        p._p.getparent().remove(p._p)
    p0 = cell.paragraphs[0]
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    for i, line in enumerate(text.split("\n")):
        p = p0 if i == 0 else cell.add_paragraph()
        p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT}[align]
        pf = p.paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(table._gap), Pt(table._gap), 1.0
        add_runs(p, line, table._size, bold, italic)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def _replace_in_paragraph(p_el, old: str, new: str) -> bool:
    """Thay chuỗi trong một đoạn (kể cả khi trải qua nhiều run): chữ mới nằm ở run chứa ký tự đầu."""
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
    for p in doc.element.body.iter(qn("w:p")):
        while _replace_in_paragraph(p, old, new):
            n += 1
    return n


def _set_tcw(tcW, widths, c0, span):
    """tcW theo lưới mới: dxa = tổng twips; pct = phần của 5000 (bảng AutoFit to Window)."""
    w = sum(widths[c0:c0 + span])
    if tcW.get(qn("w:type")) == "pct":
        tcW.set(qn("w:w"), str(round(5000 * w / sum(widths))))
    elif tcW.get(qn("w:type")) == "dxa":
        tcW.set(qn("w:w"), str(w))


def _grid_cells(tr):
    """[(tc, cột lưới bắt đầu, số cột gộp)] của một hàng."""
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


def _drop_grid_column(tbl, gcol: int):
    """Xóa cột lưới `gcol` (bỏ ô / giảm gridSpan); độ rộng cột bỏ chia cho các cột số liệu còn lại."""
    grid = tbl.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol"))
    w_drop = int(cols[gcol].get(qn("w:w")))
    grid.remove(cols[gcol])
    cols = grid.findall(qn("w:gridCol"))
    # độ rộng cột bỏ: nửa cho cột "Khu vực" (tên phòng dài), nửa chia 2 cột số liệu (tiêu đề cột VN 1 dòng)
    cols[0].set(qn("w:w"), str(int(cols[0].get(qn("w:w"))) + w_drop // 2))
    for k in range(2, len(cols)):
        cols[k].set(qn("w:w"), str(int(cols[k].get(qn("w:w"))) + w_drop // 2 // (len(cols) - 2)))
    for tr in tbl.findall(qn("w:tr")):
        for tc, c0, span in _grid_cells(tr):
            if not (c0 <= gcol < c0 + span):
                continue
            tcPr = tc.find(qn("w:tcPr"))
            if span > 1:
                gs = tcPr.find(qn("w:gridSpan"))
                if span - 1 == 1:
                    tcPr.remove(gs)
                else:
                    gs.set(qn("w:val"), str(span - 1))
            else:
                tr.remove(tc)
            break
    # độ rộng ô theo lưới mới
    widths = [int(c.get(qn("w:w"))) for c in grid.findall(qn("w:gridCol"))]
    for tr in tbl.findall(qn("w:tr")):
        for tc, c0, span in _grid_cells(tr):
            tcPr = tc.find(qn("w:tcPr"))
            tcW = tcPr.find(qn("w:tcW")) if tcPr is not None else None
            if tcW is not None:
                _set_tcw(tcW, widths, c0, span)


def _shift_width(tbl, src: int, dst: int, frac: float):
    """Chuyển `frac` độ rộng cột lưới `src` sang cột `dst`, cập nhật tcW các ô."""
    grid = tbl.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol"))
    d = int(int(cols[src].get(qn("w:w"))) * frac)
    cols[src].set(qn("w:w"), str(int(cols[src].get(qn("w:w"))) - d))
    cols[dst].set(qn("w:w"), str(int(cols[dst].get(qn("w:w"))) + d))
    widths = [int(c.get(qn("w:w"))) for c in cols]
    for tr in tbl.findall(qn("w:tr")):
        for tc, c0, span in _grid_cells(tr):
            tcPr = tc.find(qn("w:tcPr"))
            tcW = tcPr.find(qn("w:tcW")) if tcPr is not None else None
            if tcW is not None:
                _set_tcw(tcW, widths, c0, span)


def _fix_dust_tables(doc, is_en: bool) -> int:
    """Bảng bụi: bỏ cột d ≥ 1 µm (WHO TRS 961 chỉ có giới hạn 0,5 và 5 µm), dòng giới hạn + câu Đánh giá theo cấp GMP."""
    pat = (re.compile(r"The maximum permissible limit for ISO Class (\w) cleanroom specified in ISO 14644-1:2015") if is_en
           else re.compile(r"Giới hạn tối đa cho phép đối với phòng sạch cấp ISO (\w) quy định tại ISO 14644-1:2015"))
    n = 0
    for t in doc.tables:
        last = t._tbl.findall(qn("w:tr"))[-1]
        txt = "".join(x.text or "" for x in last.iter(qn("w:t")))
        m = pat.search(txt)
        if not m:
            continue
        g = m.group(1)
        new = (f"Maximum permissible limit for {GMP(g)} cleanroom (at rest) specified in {BASIS_EN}" if is_en
               else f"Giới hạn tối đa cho phép đối với khu vực sạch {GMP(g)} (trạng thái nghỉ) theo {BASIS_VN}")
        for p in last.iter(qn("w:p")):
            _replace_in_paragraph(p, m.group(0), new)
        _drop_grid_column(t._tbl, 3)          # cột lưới: 0 khu vực, 1 vị trí, 2 d≥0,5, 3 d≥1, 4 d≥5
        for src in (2, 3):                    # dòng giới hạn VN dài ('GMP Grade C', gộp cột 0+1) -> bớt 1 dòng
            _shift_width(t._tbl, src=src, dst=0, frac=0.15)
        n += 1
    for g in GRADE_LIMITS:
        if is_en:
            _replace_in_doc(doc, f"with the specified limit for ISO Class {g} cleanroom according to ISO 14644-1:2015",
                            f"with the specified limit for {GMP(g)} cleanroom (at rest) according to {BASIS_EN}")
            # dòng giới hạn bảng vi sinh (template: "… for Grade C specified in WHO TRS 961 …")
            _replace_in_doc(doc, f"for Grade {g} specified in", f"for {GMP(g)} cleanroom specified in")
        else:
            _replace_in_doc(doc, f"với mức quy định đối với khu vực cấp sạch ISO {g} theo ISO 14644-1:2015",
                            f"với mức quy định đối với khu vực sạch {GMP(g)} (trạng thái nghỉ) theo {BASIS_VN}")
            # dòng giới hạn bảng vi sinh (template: "… đối với cấp sạch C nêu tại WHO TRS 961 …")
            _replace_in_doc(doc, f"đối với cấp sạch {g} nêu tại", f"đối với khu vực sạch {GMP(g)} nêu tại")
    return n


def _keep_table_together(tbl):
    """Bảng nhỏ: mọi dòng cantSplit + keepNext trừ dòng cuối."""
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


def _highlight_placeholders(doc):
    """Tô vàng riêng phần '………' (thân văn bản, bảng, header/footer)."""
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


def _fix_misc(doc, is_en: bool):
    """Cấp sạch GMP ở bảng khu vực (template ghi 'ISO <cấp>'); tiêu đề mục bụi bỏ '(3 kênh hạt)' (còn 2 cỡ hạt);
    ghi chú '< 10 CFU/m³' theo thể tích lấy mẫu thực tế."""
    for t in doc.tables:
        hdr = " ".join(c.text for c in t.rows[0].cells)
        if ("Cấp sạch" in hdr or "Class" in hdr) and len(t.columns) >= 3:
            # cột Diện tích / Cấp sạch hẹp ('GMP Grade C' 3 dòng ở EN) -> lấy bớt từ cột chỉ tiêu; VN = EN cùng ngắt trang
            if len(t._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))) == 4:
                _shift_width(t._tbl, src=3, dst=2, frac=0.07)
            # template ép hàng 1339 twips -> hàng 2 dòng 560 twips atLeast (AGENTS mục 9, 15 [Row Too Tall])
            for tr in t._tbl.findall(qn("w:tr"))[1:]:
                for h in tr.iter(qn("w:trHeight")):
                    if int(h.get(qn("w:val"), "0")) > 760:
                        h.set(qn("w:val"), "560")
            for row in t.rows[1:]:
                for c in row.cells:
                    for p in c.paragraphs:
                        for g in GRADE_LIMITS:
                            if p.text.strip() == f"ISO {g}":
                                _replace_in_paragraph(p._p, f"ISO {g}", GMP(g))
    _replace_in_doc(doc, " (3 particle sizes)" if is_en else " (3 kênh hạt)", "")


def _keep_result_blocks(doc):
    """Bảng kết quả ngắn (≤ 10 hàng) + đoạn trống + bảng Ghi chú + 'Đánh giá:' + câu kết luận cùng trang;
    câu kết luận chỉ keepLines, không keepNext (AGENTS mục 3, 15)."""
    def kn(el, on=True):
        for p_el in ([el] if el.tag == qn("w:p") else list(el.iter(qn("w:p")))):
            ppr = p_el.get_or_add_pPr()
            for x in ppr.findall(qn("w:keepNext")):
                ppr.remove(x)
            if on:
                ppr.insert(0, OxmlElement("w:keepNext"))

    body = doc.element.body
    tbls = list(body.iterchildren(qn("w:tbl")))[1:]          # bỏ Table 0 (bìa)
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
            kn(nxt, False)      # Ghi chú không có Đánh giá theo sau -> không keepNext (E32)
            continue
        kn(nxt)
        kn(head)
        sent = head.getnext()
        if sent is not None and sent.tag == qn("w:p"):
            kn(sent, False)
            ppr = sent.get_or_add_pPr()
            if ppr.find(qn("w:keepLines")) is None:
                ppr.insert(0, OxmlElement("w:keepLines"))


# ---------------------------------------------------------------------------
# Sơ đồ tự vẽ (Times New Roman — AGENTS 8C) — suy luận (7)
# ---------------------------------------------------------------------------
def _font(size):
    from PIL import ImageFont
    for f in ("C:/Windows/Fonts/times.ttf", "C:/Windows/Fonts/Times.ttf"):
        if os.path.exists(f):
            return ImageFont.truetype(f, size)
    return ImageFont.load_default()


def draw_layouts():
    """Sơ đồ 1: mặt bằng Phòng đặt LAF (2,6 × 3,4 m) + Phòng LAF, vị trí bụi (tròn vàng) và vi sinh (vuông đỏ)
    theo sơ đồ TBKQ 2025; Sơ đồ 2: 16 vị trí đo vận tốc gió trên mặt cấp gió (4×4, zigzag như phiếu ghi chép)."""
    from PIL import Image, ImageDraw
    os.makedirs(DIAG_DIR, exist_ok=True)
    k = 3
    W, H = 600 * k, 470 * k
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)
    f_lbl, f_txt, f_dim = _font(15 * k), _font(16 * k), _font(14 * k)
    X0, Y0, X1, Y1 = 70 * k, 40 * k, 300 * k, 340 * k          # Phòng đặt LAF
    d.rectangle([X0, Y0, X1, Y1], outline="black", width=2 * k)
    LX1, LY1 = 190 * k, 165 * k                                 # Phòng LAF (góc trên trái)
    d.rectangle([X0, Y0, LX1, LY1], outline="black", width=2 * k)
    d.text(((X0 + LX1) / 2, Y0 + 12 * k), "Phòng LAF", font=f_txt, fill="black", anchor="mt")
    d.text(((X0 + X1) / 2 + 40 * k, Y1 - 20 * k), "Phòng đặt LAF", font=f_txt, fill="black", anchor="mm")
    # kích thước
    d.line([X0, Y0 - 18 * k, X1, Y0 - 18 * k], fill="black", width=k)
    d.text(((X0 + X1) / 2, Y0 - 22 * k), "2,6 m", font=f_dim, fill="black", anchor="mb")
    d.line([X0 - 25 * k, Y0, X0 - 25 * k, Y1], fill="black", width=k)
    d.text((X0 - 30 * k, (Y0 + Y1) / 2), "3,4 m", font=f_dim, fill="black", anchor="rm")

    def dot(x, y, n):
        r = 11 * k
        d.ellipse([x * k - r, y * k - r, x * k + r, y * k + r], fill="#FFE600", outline="black", width=k)
        d.text((x * k, y * k), str(n), font=f_lbl, fill="black", anchor="mm")

    def sq(x, y, n):
        r = 11 * k
        d.rectangle([x * k - r, y * k - r, x * k + r, y * k + r], fill="#E00000", outline="black", width=k)
        d.text((x * k, y * k), str(n), font=f_lbl, fill="white", anchor="mm")

    for n, (x, y) in {1: (165, 125), 2: (90, 125), 3: (95, 300), 4: (200, 300), 5: (265, 90), 6: (265, 205)}.items():
        dot(x, y, n)
    for n, (x, y) in {1: (130, 70), 2: (100, 95), 3: (160, 95), 4: (160, 150), 5: (100, 150),
                      6: (125, 300), 7: (230, 300), 8: (265, 180), 9: (265, 115), 10: (265, 60)}.items():
        sq(x, y, n)
    # chú thích
    dot(330, 150, "x")
    d.text((350 * k, 150 * k), "Vị trí đo nồng độ hạt bụi", font=f_txt, fill="black", anchor="lm")
    sq(330, 190, "x")
    d.text((350 * k, 190 * k), "Vị trí lấy mẫu vi sinh vật", font=f_txt, fill="black", anchor="lm")
    d.text((350 * k, 212 * k), "(đặt đĩa và đĩa tiếp xúc)", font=f_txt, fill="black", anchor="lm")
    im = im.crop((0, 0, W, 360 * k))
    p1 = os.path.join(DIAG_DIR, "so_do_bui_vi_sinh.png")
    im.save(p1)

    W, H = 600 * k, 330 * k
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)
    X0, Y0, X1, Y1 = 30 * k, 20 * k, 330 * k, 300 * k
    d.rectangle([X0, Y0, X1, Y1], outline="black", width=2 * k)
    d.text(((X0 + X1) / 2, Y1 - 12 * k), "Mặt cấp gió buồng LAF", font=f_txt, fill="black", anchor="mb")
    grid = [[1, 2, 3, 4], [8, 7, 6, 5], [9, 10, 11, 12], [16, 15, 14, 13]]
    for i, row in enumerate(grid):
        for j, n in enumerate(row):
            x, y = (75 + j * 70) * k, (55 + i * 58) * k
            r = 15 * k
            d.ellipse([x - r, y - r, x + r, y + r], fill="#33CC33", outline="black", width=k)
            d.text((x, y), str(n), font=f_lbl, fill="black", anchor="mm")
    x, y = 360 * k, 140 * k
    d.ellipse([x - 15 * k, y - 15 * k, x + 15 * k, y + 15 * k], fill="#33CC33", outline="black", width=k)
    d.text((x, y), "x", font=f_lbl, fill="black", anchor="mm")
    d.text((385 * k, 132 * k), "Vị trí đo vận tốc gió", font=f_txt, fill="black", anchor="lm")
    d.text((385 * k, 152 * k), f"(cách mặt cấp gió {VEL_DIST_CM} cm)", font=f_txt, fill="black", anchor="lm")
    p2 = os.path.join(DIAG_DIR, "so_do_van_toc_gio.png")
    im.save(p2)
    return p1, p2


def _optimized(path: str, max_w: int = 1200) -> str:
    """Ảnh nén trong <thư mục ảnh>/_optimized (AGENTS mục 1, 3): xoay EXIF, ảnh dọc xoay 90°, không crop."""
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


# ---------------------------------------------------------------------------
def build_dossier() -> Dossier:
    p1, p2 = draw_layouts()
    photos = [{"path": _optimized(os.path.join(PHOTO_DIR, f)), "caption_vn": "", "caption_en": ""}
              for f in sorted(os.listdir(PHOTO_DIR)) if f.lower().endswith(".jpg")]
    layouts = [{"path": p1, "caption_vn": "Sơ đồ 1: Vị trí đo nồng độ hạt bụi và lấy mẫu vi sinh vật",
                "caption_en": "Diagram 1: Particle measurement and microbial sampling locations"},
               {"path": p2, "caption_vn": "Sơ đồ 2: Vị trí đo vận tốc gió tại mặt cấp gió buồng LAF",
                "caption_en": "Diagram 2: Air velocity measurement locations at the LAF supply face"}]
    locations = []
    for vn, en, grade, area, pts, vs in ROOMS:
        nb = ", ".join(str(p) for p, _ in pts)
        lines_vn = [f"Nồng độ hạt bụi: {len(pts):02d} vị trí ({nb});",
                    f"Vi sinh vật (đặt đĩa, đĩa tiếp xúc): {len(vs):02d} vị trí ({vs[0]} – {vs[-1]})"]
        lines_en = [f"Particle concentration: {len(pts):02d} locations ({nb});",
                    f"Microorganisms (settle plate, contact plate): {len(vs):02d} locations ({vs[0]} – {vs[-1]})"]
        if vn == VEL_AREA:
            lines_vn[-1] += ";"
            lines_en[-1] += ";"
            lines_vn += [f"Vận tốc gió tại mặt cấp gió: {len(VEL)} vị trí;", f"Chênh áp màng lọc HEPA: {len(HEPA_DP):02d} màng lọc."]
            lines_en += [f"Air velocity at supply face: {len(VEL)} locations;", f"HEPA filter differential pressure: {len(HEPA_DP):02d} filters."]
        else:
            lines_vn[-1] += "."
            lines_en[-1] += "."
        locations.append(MonitoringLocation(name_vn=vn, name_en=en, area_m2=area, clean_class=grade,
                                            state_vn="Trạng thái nghỉ", state_en="At rest",
                                            points_summary_vn=lines_vn, points_summary_en=lines_en))
    bui = []
    for grade in GROUP_ORDER:
        lim05, lim5 = GRADE_LIMITS[grade]
        diem = [{"khu_vuc": r[0], "vi_tri": p, "gia_tri": [RECS[f]["Ch2"], RECS[f]["Ch3"], RECS[f]["Ch6"]]}
                for r in rooms_of(grade) for p, f in r[4]]
        ok = dust_ok(grade)
        bui.append({"cap": grade, "gioi_han": [lim05, "", lim5], "trang_so_do": TRANG_SO_DO, "diem": diem,
                    "ket_luan_vn": verdict(ok, False), "ket_luan_en": verdict(ok, True)})
    return Dossier(
        code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE, reg_date=REG_DATE,
        sample_time_vn=f"Ngày {SAMPLE_DATE} từ {START} đến {END}", sample_time_en=f"From {SAMPLE_DATE}",
        sub_no=None, is_multi_cert=False, dossier_type="cleanroom",
        scope_vn="Đo đạc và đánh giá buồng LAF và phòng LAF",            # PYC / BBLM mục 4
        scope_en="Measuring and assessing the LAF booth and LAF room",
        location_desc_vn=LOCATION_VN, location_desc_en=LOCATION_EN,
        procedure_vn="QUATEST 3 3030:2025, N2.TC.PS.01, N2.TC.09",
        procedure_en="QUATEST 3 3030:2025, N2.TC.PS.01, N2.TC.09",
        standards_vn=(f"- {BASIS_VN};\n- Mức quy định vận tốc gió cung cấp bởi {CLIENT.name_vn}."),
        standards_en=(f"- {BASIS_EN};\n- Air velocity limit provided by {CLIENT.name_en}."),
        client=CLIENT, personnel=PersonnelInfo(executor=EXECUTOR),
        equipments=[eq("aerotrak_9350"), eq("kanomax_6501"), eq("tsi_8375"),
                    eq("dia_moi_truong"), eq("dia_rodac")],   # tên chuẩn vật tư vi sinh (người dùng 30/11/2026)
        locations=locations, photos=photos, layouts=layouts,
        results_data={"bui_3kenh": bui, "layout_cols": 1, "layout_width_cm": 9.0,
                      "photo_width_cm": 7.0},   # mỗi sơ đồ một dòng
        input_dir=INPUT_DIR, output_dir="", network_dir="",
    )


# ---------------------------------------------------------------------------
# TBKQ (chỉ VN — PYC mục 15)
# ---------------------------------------------------------------------------
def _sup(cell, mark):
    r = cell.paragraphs[0].add_run(mark)
    r.font.size, r.font.name, r.font.superscript = Pt(13), "Times New Roman", True


def build_tbkq(d: Dossier) -> str:
    src = CleanroomHandler(d).build_tbkq(is_en=False)
    doc = Document(src)
    _fix_cover_lists(doc)
    _fix_misc(doc, False)
    n = _fix_dust_tables(doc, False)
    if n != len(GROUP_ORDER):
        print(f"[Warning] build_{CODE6}: sửa {n} bảng bụi (cần {len(GROUP_ORDER)})")
    body = doc.element.body
    kids = list(body.iterchildren())
    heading = next(el for el in kids if el.tag == qn("w:p") and _ptext(el).strip() == "Kết quả đo nồng độ hạt bụi")
    note_proto = copy.deepcopy(next(el for el in kids[kids.index(heading):] if _is_note_table(el)))
    dg = next(el for el in kids[kids.index(heading):] if el.tag == qn("w:p") and _ptext(el).strip() == "Đánh giá:")
    dg_proto, sent_proto = copy.deepcopy(dg), copy.deepcopy(dg.getnext())
    text_proto = copy.deepcopy(dg.getnext())
    b = Body(doc, text_proto, 13)

    def head(text):
        el = copy.deepcopy(heading)
        for r in el.findall(qn("w:r"))[1:]:
            el.remove(r)
        el.find(qn("w:r")).find(qn("w:t")).text = text
        b.emit(el)
        _keep(el)
        return el

    def assess(text):
        h = b.emit(copy.deepcopy(dg_proto))
        _keep(h)
        s = b.emit(copy.deepcopy(sent_proto))
        set_assessment_paragraph(Paragraph(s, doc._body), text, font_size=13, keep_next=False)

    def gap():
        """Đoạn trống ngăn bảng kết quả – bảng Ghi chú (xóa thì Word gộp 2 bảng), thu về 1pt (AGENTS 15)."""
        el = OxmlElement("w:p")
        pPr = OxmlElement("w:pPr")
        sp = OxmlElement("w:spacing")
        for k_, v_ in (("w:before", "0"), ("w:after", "0"), ("w:line", "20"), ("w:lineRule", "exact")):
            sp.set(qn(k_), v_)
        pPr.append(sp)
        el.append(pPr)
        _keep(el)
        b.emit(el)

    note_pos = f"…Vị trí lấy mẫu xem sơ đồ minh họa tại trang {TRANG_SO_DO}."
    vias = "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004."

    # --- Vi sinh: đặt đĩa + đĩa tiếp xúc, mỗi cấp một bảng (khuôn TBKQ 2025) ---
    head("Kết quả xác định mức độ nhiễm bẩn vi sinh vật")
    for grade in GROUP_ORDER:
        room = rooms_of(grade)[0]
        pts = room[5]
        t = b.table(2 + len(pts) + 1, 4, [24, 18, 29, 29], header_rows=2)
        rows = t.rows
        c = rows[0].cells[0].merge(rows[1].cells[0])
        cell_text(t, c, "Khu vực lấy mẫu")
        c = rows[0].cells[1].merge(rows[1].cells[1])
        cell_text(t, c, "Vị trí lấy mẫu")
        _sup(c, "(2)")
        cell_text(t, rows[0].cells[2].merge(rows[0].cells[3]), "Tổng số vi sinh vật hiếu khí")
        cell_text(t, rows[1].cells[2], "Phương pháp đĩa tiếp xúc bề mặt, CFU/ đĩa")
        cell_text(t, rows[1].cells[3], "Phương pháp đặt đĩa, CFU/4h")
        for k, p in enumerate(pts, start=2):
            cell_text(t, rows[k].cells[1], str(p))
            vc, vs = CONTACT[p], SETTLE[p]
            cell_text(t, rows[k].cells[2], show(vc), bold=(_num(vc) or 0) > GRADE_CONTACT[grade])
            cell_text(t, rows[k].cells[3], show(vs), bold=(_num(vs) or 0) > GRADE_SETTLE[grade])
        cell_text(t, rows[2].cells[0].merge(rows[1 + len(pts)].cells[0]), f"“{room[0]}”")
        last = rows[-1]
        cell_text(t, last.cells[0].merge(last.cells[1]),
                  f"Giới hạn tối đa cho phép đối với khu vực sạch {GMP(grade)} nêu tại {BASIS_VN}", align="left")
        cell_text(t, last.cells[2], str(GRADE_CONTACT[grade]))
        cell_text(t, last.cells[3], str(GRADE_SETTLE[grade]))
        gap()
        b.emit(note_rows(note_proto, [
            ("(2)", note_pos),
            ("●", "Kết quả được biểu thị “< 1 CFU/ đĩa” hoặc “< 1 CFU/4h” khi không phát hiện vi sinh vật mục tiêu."),
            ("●", "Phương pháp thử nghiệm được công nhận ISO 17025 - VILAS 004."),
            ("●", vias)]))
        assess(f"Kết quả mức độ nhiễm bẩn vi sinh vật – phương pháp đĩa tiếp xúc bề mặt và phương pháp đặt đĩa tại "
               f"“{room[0]}” {verdict(vs_ok(grade), False)} với mức quy định đối với khu vực sạch {GMP(grade)} "
               f"theo {BASIS_VN}.")

    # --- Vận tốc gió ---
    head("Kết quả đo vận tốc gió tại mặt cấp gió buồng LAF")
    # 16 vị trí xếp 2 cặp cột (8 hàng) cho bảng gọn một trang
    half = (len(VEL) + 1) // 2
    pts = sorted(VEL)
    t = b.table(1 + half + 2, 5, [20, 16, 24, 16, 24], header_rows=1)
    rows = t.rows
    cell_text(t, rows[0].cells[0], "Khu vực đo")
    for j in (1, 3):
        cell_text(t, rows[0].cells[j], "Vị trí đo")
        _sup(rows[0].cells[j], "(2)")
        cell_text(t, rows[0].cells[j + 1], "Vận tốc gió, m/s")
    for k in range(half):
        for j, idx in ((1, k), (3, k + half)):
            if idx < len(pts):
                p = pts[idx]
                cell_text(t, rows[1 + k].cells[j], str(p))
                cell_text(t, rows[1 + k].cells[j + 1], dec(VEL[p]))
    cell_text(t, rows[1].cells[0].merge(rows[half].cells[0]), f"“{VEL_AREA}”")
    avg = rows[-2]
    cell_text(t, avg.cells[0].merge(avg.cells[2]), "Vận tốc gió trung bình", italic=True)
    cell_text(t, avg.cells[3].merge(avg.cells[4]), dec(vel_avg()), italic=True, bold=not vel_ok())
    last = rows[-1]
    cell_text(t, last.cells[0].merge(last.cells[2]), f"Mức quy định cung cấp bởi {CLIENT.name_vn}", align="left")
    cell_text(t, last.cells[3].merge(last.cells[4]), f"≥ {dec(VEL_LIMIT)}")
    gap()
    b.emit(note_rows(note_proto, [("(2)", f"…Vị trí đo xem sơ đồ minh họa tại trang {TRANG_SO_DO}."),
                                  ("●", f"Vị trí đo cách mặt cấp gió {VEL_DIST_CM} cm."),
                                  ("●", vias)]))
    txt = (f"Kết quả đo vận tốc gió trung bình tại mặt cấp gió buồng LAF “{VEL_AREA}” {verdict(vel_ok(), False)} "
           f"với mức quy định cung cấp bởi {CLIENT.name_vn}.")
    assess(txt)

    # --- Chênh áp màng lọc HEPA (không có mức -> không Đánh giá) ---
    head("Kết quả đo chênh áp màng lọc HEPA")
    t = b.table(1 + len(HEPA_DP), 3, [30, 40, 30], header_rows=1)
    rows = t.rows
    for j, h in enumerate(("Khu vực đo", "Vị trí đo", "Chênh áp, Pa")):
        cell_text(t, rows[0].cells[j], h)
    for k, (name, reads) in enumerate(HEPA_DP, start=1):
        cell_text(t, rows[k].cells[1], name)
        cell_text(t, rows[k].cells[2], dec(dp_avg(reads), 1))
    cell_text(t, rows[1].cells[0].merge(rows[len(HEPA_DP)].cells[0]), f"“{VEL_AREA}”")
    gap()
    b.emit(note_rows(note_proto, [("●", "Kết quả là giá trị trung bình của 03 lần đo."), ("●", vias)]))

    _keep_headings_with_tables(doc)
    _keep_result_blocks(doc)
    style_note_tables(doc)              # Ghi chú 11pt nghiêng, (n) chỉ số trên (AGENTS mục 3)
    add_document_ending_line(doc)
    appendix_total_field(doc)
    _highlight_placeholders(doc)
    dst = os.path.join(os.path.dirname(src), f"TBKQ - viet - phong sach - {CODE}.docx")
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)
    print(f"[build_{CODE6}] TBKQ VN -> {dst}")
    return dst


# ---------------------------------------------------------------------------
# BCKQ
# ---------------------------------------------------------------------------
SO_BUI = f"{CODE}/Bụi"
SO_VTG = f"{CODE}/Vận tốc gió"
SO_CA = f"{CODE}/Chênh áp"


def _th(n: int) -> str:
    return f"{n:,}".replace(",", " ")


def build_bckq(d: Dossier) -> str:
    b = BCKQBuilder(d)
    ctx = b.build_context()
    so, ngay = KQTN_SO or PLACEHOLDER, KQTN_NGAY or PLACEHOLDER
    tre = (PLACEHOLDER if not (KQTN_NGAY and KQTN_NHAN_MAU)
           else tre_han_text(KQTN_NGAY, KQTN_NHAN_MAU, NGAY_YC_KQTN, PLACEHOLDER))
    ctx["tham_chieu"] = [
        f"- Kết quả đo nồng độ hạt bụi: xem tại phiếu Tính toán kết quả nồng độ hạt bụi số {SO_BUI} ngày {SAMPLE_DATE}.",
        f"- Kết quả đo vận tốc gió tại mặt cấp gió buồng LAF: xem tại phiếu Tính toán kết quả vận tốc gió số {SO_VTG} "
        f"ngày {SAMPLE_DATE}.",
        f"- Kết quả đo chênh áp màng lọc HEPA: xem tại phiếu Kết quả đo chênh lệch áp suất số {SO_CA} ngày {SAMPLE_DATE}.",
        f"- Kết quả lấy mẫu vi sinh vật (10 đĩa đặt 4 h, 10 đĩa tiếp xúc Rodac ~25 cm²; tổng số vi sinh vật hiếu khí): "
        f"xem tại phiếu Kết quả thử nghiệm số {so} ngày {ngay}.",
        f"- Gửi mẫu thử nghiệm: ngày gửi mẫu {KQTN_NHAN_MAU or PLACEHOLDER}; ngày yêu cầu cấp KQTN {NGAY_YC_KQTN}; "
        f"ngày nhận KQTN {ngay}; KQTN có trễ hạn so với yêu cầu của GĐV hay không? {tre}",
    ]
    ctx["danh_gia"] = []
    for grade in GROUP_ORDER:
        room = rooms_of(grade)[0]
        dok, vok = dust_ok(grade), vs_ok(grade)
        vs_name = "Vi sinh vật (đặt đĩa, đĩa tiếp xúc)"
        dat = (["Nồng độ hạt bụi"] if dok else []) + ([vs_name] if vok else [])
        khong = (["Nồng độ hạt bụi"] if dok is False else []) + ([vs_name] if vok is False else [])
        if vok is None:
            dat.append(f"{vs_name}: {PLACEHOLDER}")
        can_cu = (f"{BASIS_VN} (khu vực sạch {GMP(grade)}: bụi trạng thái nghỉ d ≥ 0,5 µm ≤ "
                  f"{_th(GRADE_LIMITS[grade][0])} hạt/m³, d ≥ 5 µm ≤ {_th(GRADE_LIMITS[grade][1])} hạt/m³; "
                  f"đặt đĩa ≤ {GRADE_SETTLE[grade]} CFU/4h; đĩa tiếp xúc ≤ {GRADE_CONTACT[grade]} CFU/ đĩa)")
        if room[0] == VEL_AREA:
            vname = f"Vận tốc gió trung bình tại mặt cấp gió ({dec(vel_avg())} m/s)"
            (dat if vel_ok() else khong).append(vname)
            can_cu += f"; mức vận tốc gió ≥ {dec(VEL_LIMIT)} m/s cung cấp bởi {CLIENT.name_vn}"
        ctx["danh_gia"].append({"khu_vuc": f"“{room[0]}”", "dat": ";\n".join(dat),
                                "khong_dat": ";\n".join(khong) if khong else ("Không" if vok is not None else PLACEHOLDER),
                                "can_cu": can_cu})
    out = b.build(ctx=ctx, out_name=f"BCKQ - 1 - phong sach - {CODE}.docx")
    doc = Document(out)
    _fix_misc(doc, False)
    _keep_headings_with_tables(doc)
    for p in doc.paragraphs:
        if p.text.strip().startswith(("Hình ảnh", "Sơ đồ", "Báo cáo của GĐV")):
            p.paragraph_format.keep_with_next = True
    _highlight_placeholders(doc)
    doc.save(out)
    print(f"[build_{CODE6}] BCKQ -> {out}")
    return out


# ---------------------------------------------------------------------------
# Excel phiếu tính toán (form phòng sạch chung — AGENTS 8C): Bụi 0,3, Vận tốc gió, Chênh áp
# ---------------------------------------------------------------------------
def build_excel() -> str:
    book = CleanroomCalcBook()
    groups, first = [], True
    for grade in GROUP_ORDER:
        lim05, lim5 = GRADE_LIMITS[grade]
        for r in rooms_of(grade):
            groups.append({"room": r[0], "cap": GMP(grade), "basis": BASIS_VN,
                           "limits": {"Ch2": lim05, "Ch6": lim5},
                           "zero": RECS[ZERO_FILE] if first else None,
                           "points": [RECS[f] for _, f in r[4]], "labels": [p for p, _ in r[4]]})
            first = False
    book.dust_aerotrak(groups, so=SO_BUI, date=SAMPLE_DATE, labels=LABELS)

    ws = book.extra_sheet("Vận tốc gió", so=SO_VTG, date=SAMPLE_DATE, widths=(6, 22, 10, 16, 16, 12),
                          title="TÍNH TOÁN KẾT QUẢ VẬN TỐC GIÓ")
    for c, lbl in enumerate(("STT", "Khu vực", "Vị trí đo", "Vận tốc gió, m/s", "Mức quy định, m/s", "Đánh giá"), 1):
        book.put(ws, 1, c, lbl, bold=True)
    for i, (p, v) in enumerate(sorted(VEL.items())):
        r = 2 + i
        book.put(ws, r, 1, i + 1)
        book.put(ws, r, 2, VEL_AREA)
        book.put(ws, r, 3, p)
        book.put(ws, r, 4, v, fmt="0.00")
        book.put(ws, r, 5, "-")
        book.put(ws, r, 6, "-")
    r = 2 + len(VEL)
    book.merge(ws, r, 1, r, 3, "Trung bình", italic=True)
    book.put(ws, r, 4, f"=ROUND(AVERAGE(D2:D{r - 1}),2)", fmt="0.00", italic=True)
    book.put(ws, r, 5, f"≥ {dec(VEL_LIMIT)}", italic=True)
    book.put(ws, r, 6, f'=IF(D{r}>={VEL_LIMIT},"Đạt","Không đạt")', italic=True)

    ws = book.extra_sheet("Chênh áp", so=SO_CA, date=SAMPLE_DATE, widths=(6, 18, 28, 10, 10, 10, 14),
                          title="KẾT QUẢ ĐO CHÊNH LỆCH ÁP SUẤT", title_rows="1:2")
    for c, lbl in ((1, "STT"), (2, "Khu vực"), (3, "Vị trí đo"), (7, "Trung bình, Pa")):
        book.merge(ws, 1, c, 2, c, lbl, bold=True)
    book.merge(ws, 1, 4, 1, 6, "Giá trị đo, Pa", bold=True)
    for i in range(3):
        book.put(ws, 2, 4 + i, i + 1, bold=True)
    for k, (name, reads) in enumerate(HEPA_DP):
        r = 3 + k
        book.put(ws, r, 1, k + 1)
        book.put(ws, r, 2, VEL_AREA)
        book.put(ws, r, 3, name, align=LEFT)
        for i, v in enumerate(reads):
            book.put(ws, r, 4 + i, v, fmt="0.0")
        book.put(ws, r, 7, f"=ROUND(AVERAGE(D{r}:F{r}),1)", fmt="0.0", bold=True)

    out = os.path.join(INPUT_DIR, "ThucHien", f"{CODE} - TinhToanPhongSach.xlsx")
    book.save(out)
    for n_ in book.notes:
        print(f"[build_{CODE6}] {n_}")
    print(f"[build_{CODE6}] Excel -> {out}")
    return out


def split_edoc() -> list:
    """BBLM = scan hiện trường tr. 1–2; Ghi chép = tr. 3–6; Khác = scan PYC (trang trắng bỏ — finish_edoc)."""
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edoc = os.path.join(INPUT_DIR, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    outs = []
    for name, src, a, z in ((f"{CODE6} - BBLM.pdf", SCAN_FIELD, 0, 1),
                            (f"{CODE6} - Ghi Chep.pdf", SCAN_FIELD, 2, 5),
                            (f"{CODE6} - Khac.pdf", SCAN_PYC, 0, None)):
        s = fitz.open(src)
        dst = fitz.open()
        dst.insert_pdf(s, from_page=a, to_page=(s.page_count - 1 if z is None else z))
        finish_edoc(dst, INPUT_DIR, name)
        p = os.path.join(edoc, name)
        dst.save(p)
        outs.append(p)
        print(f"[build_{CODE6}] Edoc -> {p} ({dst.page_count} tr.)")
    return outs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true", help="Xuất PDF (Word/Excel COM) + chèn giấy tiêu đề UpChungThu")
    args = ap.parse_args()
    d = build_dossier()
    d.ensure_output_directories()
    split_edoc()
    docs = [build_bckq(d), build_tbkq(d)]
    xlsx = build_excel()
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        ex = PDFExporter(d)
        ex.export_files(docs)
        ex.export_excel_files([xlsx])
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
