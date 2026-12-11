# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D120423 - Công ty TNHH Kỹ thuật Nhật Khang (BV Đa khoa Tâm Anh TP.HCM) — ĐỢT 9 (23/11/2026),
chứng thư Q326D120423/9 (khuôn build_120423_dot9.py). Phòng sạch Nhà F tầng 4 – Khoa ICU: ICU Nội, P. VIP 1, 2, 3, 5
(ICU Lây): bụi + vi sinh không khí, trạng thái nghỉ.

Nguồn (Input/120423/Dot9, chép từ Z "…\\Q326D120423 - Đợt 9 - 231126" 02/12/2026 — chỉ đọc):
  - "0. Q326D120423 - BBLM.pdf" (2 trang, BM3030.02) ngày 23/11/2026: PYC 25/09/2026; địa điểm (viết tay) "Tòa F –
    Tầng 4 – ICU Nội - Bệnh viện Đa khoa Tâm Anh - Số 2B Phổ Quang, Phường Tân Sơn Hòa, Thành phố Hồ Chí Minh";
    9h00 – 10h30 ngày 23/11/2026; AeroTrak 9350 + Buck BioCulture B30120; QUATEST3 3030:2025; N2.TC.PS.01, N2.TC.09;
    "ICU Nội" vi sinh 20 mẫu (1 → 20, sửa từ 19), bụi 46 vị trí; chỉ tiêu vi sinh: tổng số vi sinh vật hiếu khí;
    trạng thái nghỉ; người thực hiện Nguyễn Khánh Toàn; đại diện KH Bùi Hồng Thức (?).
  - "0. Q326D120423 - ghi chep.pdf" (4 trang, BM3030.01): tr.1 bụi AeroTrak 01 phút: ICU Nội zero 1348, 1349 → 1370;
    ICU Lây —; P.VIP 1 zero 1372, 1373 → 1378; P.VIP 2 zero 1379, 1380 → 1385; P.VIP 3 zero 1386, 1387 → 1392;
    P.VIP 4 —; P.VIP 5 zero 1393, 1394 → 1399; P.VIP 6 —. tr.2 vi sinh APBuck 100 L/phút, 02 phút: ICU Nội 13 → 20;
    P.VIP 1: 1 → 3; P.VIP 2: 4 → 6; P.VIP 3: 7 → 9; P.VIP 5: 10 → 12; blank 21. tr.3 mặt bằng đánh số bụi 1 → 46
    (ICU Nội 1–22, VIP 1 23–28, VIP 2 29–34, VIP 3 35–40, VIP 5 41–46); tr.4 mặt bằng đánh số vi sinh.
  - "0. file do bui - 120423 - dot 9 - 23112026.xls" (AeroTrak 9350, Σ, # / m³, file 1348 – 1400; đồng hồ máy
    08:38 – 09:51) -> đổi sang "KQ Do/6ChannelFixed.xlsx" (Excel COM, chỉ để đọc). 1371, 1400 không có trên phiếu -> bỏ.
  - "mat bang.jpg" (820 × 742) = mặt bằng in trên phiếu ghi chép tr.3–4 (không chữ viết tay).
  - "Tâm Anh Hồ Chí Minh - Nhà F tầng 4-5 - 23.10.2026.xlsx" (bảng khối lượng): ICU Nội 220 m²; P.VIP 1 15; P.VIP 2 15;
    P.VIP 3 14; P.VIP 5 14 m² (cột cấp sạch trống).
  - photo/ — 9 ảnh.
  - Chưa có KQTN vi sinh.

Quyết định GĐV Nguyễn Xuân Nam (11/12/2026) — quy tắc riêng hồ sơ 120423:
  - Vi sinh: mỗi khu một bảng theo form đợt 6, có dòng Trung bình; kết luận khu theo trung bình (anh Nam chốt 11/12);
    làm tròn thông thường (.5 lên); "< LOD" tính 0; dòng từng vị trí vẫn ghi Đạt / Không đạt riêng.
  - Đợt 7, 8 bản sửa lưu tên ".R" (TBKQ, phiếu TinhToanPhongSach có bảng "Kết quả trung bình theo khu vực",
    BCKQ đợt 8); bản cũ không ".R" giữ nguyên. Khuôn vi sinh TAG chung của Core KHÔNG có dòng Trung bình —
    dựng lại đợt nào cũng phải thay bảng vi sinh theo form đợt 6 (công cụ đã dùng: vs_trungbinh.py, phieu_tb.py).

Suy luận của AI (cần người dùng xác nhận):
  (1) Cấp sạch ISO 8, vi sinh GMP Grade D ≤ 200 CFU/m³ như đợt 7, 8 (bảng khối lượng để trống; máy đặt zone
      "120423-ISO8").
  (2) Chỉ dựng TBKQ tiếng Việt như đợt 5–8.
  (3) Vi sinh 200 L (100 L/phút × 2 phút) -> LOD < 5 CFU/m³; mẫu blank 21.
  (4) Thiết bị vi sinh theo BBLM "Buck BioCulture B30120" (phiếu ghi chép in "B30160").
  (5) Địa điểm theo BBLM (chỉ ghi "ICU Nội"; các P. VIP cùng Khoa ICU tầng 4).
  (6) Số phiếu tính toán Q326D120423/9/Bụi, /9/Vi sinh; ngày ban hành = ngày dựng (AGENTS mục 2).

Vi sinh CHƯA có KQTN: điền VI_SINH_CFU_DIA (ký hiệu mẫu 1..20), VI_SINH_BLANKS[21], KQTN_SO, KQTN_NGAY rồi chạy lại.

Chạy:  python build_120423_dot9.py [--pdf] [--tao-lai-so-do] [--chi-so-do]
Chép Z: python Core/Tools/ai_files.py chep 120423/Dot9 --z "<thư mục Đợt 9 trên Z>" --ghi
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
SUB_NO = 9                       # đợt 9 -> chứng thư /9
REG_DATE = "25/09/2026"          # BBLM mục 1
SAMPLE_DATE = "23/11/2026"
START, END = "09:00", "10:30"    # BBLM
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6, "Dot9")
LAYOUT_DIR = os.path.join(WORKSPACE, "Input", CODE6, "Layout")
SCAN_BBLM = os.path.join(INPUT_DIR, "0. Q326D120423 - BBLM.pdf")
SCAN_GC = os.path.join(INPUT_DIR, "0. Q326D120423 - ghi chep.pdf")
PLAN_JPG = os.path.join(INPUT_DIR, "mat bang.jpg")
RAW_XLSX = os.path.join(INPUT_DIR, "KQ Do", "6ChannelFixed.xlsx")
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
VI_SINH_CFU_DIA = {i: None for i in range(1, 21)}   # CFU/đĩa theo ký hiệu mẫu 1..20; 0 = "< 1"
VI_SINH_BLANKS = {21: None}                          # phiếu ghi chép: blank 21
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
LOCATION_VN = ("Tòa F - Tầng 4 - ICU Nội - Bệnh viện Đa khoa Tâm Anh - Số 2B Phổ Quang, phường Tân Sơn Hòa, "
               "Thành phố Hồ Chí Minh")
LOCATION_EN = ("Building F - 4th floor - Internal ICU - Tam Anh General Hospital - No. 2B Pho Quang street, Tan Son Hoa "
               "ward, Ho Chi Minh City")

ISO_CLASS = 8
ISO8_LIMITS = (3520000, 832000, 29300)          # ISO 14644-1:2015 Bảng 1, d ≥ 0,5 / 1 / 5 µm, hạt/m³
GRADE = "D"
VS_LIMIT = 200                                  # GMP Grade D, CFU/m³
BASIS_VN = "WHO TRS 1044 (2022) – Phụ lục 2"
BASIS_EN = "WHO TRS 1044 (2022) – Annex 2"


def GMP(g: str) -> str:
    return f"GMP Grade {g}"


# ---------------------------------------------------------------------------
# Mặt bằng: "mat bang.jpg" (820 × 742) phóng × 3 (chữ / ký hiệu draw.io cỡ 40 như đợt 8). Chữ "P. VIP" in sẵn (không
# số) che trắng, thay bằng nhãn "P. VIP n" ở lớp Chú thích. Quy đổi phiếu ghi chép (scan @100 dpi) -> mặt bằng:
# mốc cột vuông trái (8, 237) và cột phải phòng VIP dưới (488, 474) trên mat bang.jpg; tr.3 cột trái ở (103, 404),
# tr.4 ở (103, 377); tỉ lệ 1,2308.
# ---------------------------------------------------------------------------
PS = 3
SCAN_ORIGIN = {3: (103, 404), 4: (103, 377)}
SCAN_K = 1.2308
PLAN_W, PLAN_H = 820 * PS, 742 * PS
VIP_TEXT = [(368, 125, 476, 160), (368, 228, 476, 262), (368, 335, 476, 370), (368, 452, 476, 486)]  # @1x


def P(x, y):
    """Tọa độ mat bang.jpg @1x -> mặt bằng × PS."""
    return x * PS, y * PS


def scan_to_plan(page: int, x: float, y: float):
    ox, oy = SCAN_ORIGIN[page]
    return P((x - ox) * SCAN_K + 8, (y - oy) * SCAN_K + 237)


def _make_plan():
    from PIL import Image, ImageDraw
    im = Image.open(PLAN_JPG).convert("RGB")
    d = ImageDraw.Draw(im)
    for box in VIP_TEXT:
        d.rectangle(box, fill="white")
    return im.resize((PLAN_W, PLAN_H), Image.Resampling.LANCZOS)


# Phòng theo bảng khối lượng. dust: [(nhãn, file AeroTrak, (trang scan, phần, x, y) số viết tay @200 dpi)]
# vs: [(nhãn, ký hiệu mẫu, (trang, phần, x, y))]. Nhãn đánh số liên tục như phiếu ghi chép / sơ đồ viết tay.
def _pts(page, items):
    return [(n, f, (page, x, y)) for n, f, (x, y) in items]


ROOMS = [
    {"vn": "ICU Nội", "en": "Internal ICU", "area": "220", "zero": 1348,
     "dust": _pts(3, [(1, 1349, (330, 322)), (2, 1350, (340, 355)), (3, 1351, (330, 398)), (4, 1352, (365, 440)),
                      (5, 1353, (318, 476)), (6, 1354, (365, 515)), (7, 1355, (315, 560)), (8, 1356, (365, 595)),
                      (9, 1357, (315, 635)), (10, 1358, (265, 438)), (11, 1359, (190, 437)), (12, 1360, (128, 440)),
                      (13, 1361, (125, 518)), (14, 1362, (183, 513)), (15, 1363, (255, 520)), (16, 1364, (240, 592)),
                      (17, 1365, (180, 590)), (18, 1366, (118, 603)), (19, 1367, (120, 660)), (20, 1368, (185, 675)),
                      (21, 1369, (240, 675)), (22, 1370, (155, 740))]),
     "vs": _pts(4, [(13, 13, (352, 298)), (14, 14, (345, 385)), (15, 15, (340, 450)), (16, 16, (183, 440)),
                    (17, 17, (178, 570)), (18, 18, (325, 568)), (19, 19, (250, 632)), (20, 20, (135, 705))])},
    {"vn": "P. VIP 1 – ICU Lây", "en": "VIP room 1 – Infectious ICU", "area": "15", "zero": 1372,
     "dust": _pts(3, [(23, 1373, (405, 302)), (24, 1374, (430, 302)), (25, 1375, (470, 302)), (26, 1376, (470, 352)),
                      (27, 1377, (440, 352)), (28, 1378, (410, 352))]),
     "vs": _pts(4, [(1, 1, (470, 268)), (2, 2, (470, 325)), (3, 3, (400, 290))])},
    {"vn": "P. VIP 2 – ICU Lây", "en": "VIP room 2 – Infectious ICU", "area": "15", "zero": 1379,
     "dust": _pts(3, [(29, 1380, (405, 392)), (30, 1381, (440, 392)), (31, 1382, (472, 392)), (32, 1383, (470, 440)),
                      (33, 1384, (440, 440)), (34, 1385, (405, 440))]),
     "vs": _pts(4, [(4, 4, (470, 355)), (5, 5, (470, 407)), (6, 6, (400, 402))])},
    {"vn": "P. VIP 3 – ICU Lây", "en": "VIP room 3 – Infectious ICU", "area": "14", "zero": 1386,
     "dust": _pts(3, [(35, 1387, (405, 476)), (36, 1388, (440, 476)), (37, 1389, (472, 476)), (38, 1390, (470, 520)),
                      (39, 1391, (440, 520)), (40, 1392, (405, 520))]),
     "vs": _pts(4, [(7, 7, (470, 440)), (8, 8, (470, 492)), (9, 9, (410, 467))])},
    {"vn": "P. VIP 5 – ICU Lây", "en": "VIP room 5 – Infectious ICU", "area": "14", "zero": 1393,
     "dust": _pts(3, [(41, 1394, (405, 566)), (42, 1395, (440, 566)), (43, 1396, (472, 566)), (44, 1397, (470, 622)),
                      (45, 1398, (440, 622)), (46, 1399, (410, 622))]),
     "vs": _pts(4, [(10, 10, (470, 537)), (11, 11, (470, 600)), (12, 12, (405, 575))])},
]
TRANG_SO_DO_BUI, TRANG_SO_DO_VS = "2", "3"   # trang phụ lục chứa sơ đồ 1 / sơ đồ 2 — kiểm tra lại trên PDF

LABELS, RECS = read_aerotrak(RAW_XLSX)
_need = [f for r in ROOMS for f in [r["zero"]] + [x[1] for x in r["dust"]]]
if [f for f in _need if f not in RECS]:
    raise SystemExit(f"[FATAL] 6ChannelFixed.xlsx thiếu file {[f for f in _need if f not in RECS]}")
for r in ROOMS:
    for _, f, _ in r["dust"]:
        _dt = RECS[f].get("Date/Time (dd/mm/yyyy)") or RECS[f].get("Date &", "")
        if _dt[:10] != SAMPLE_DATE:
            raise SystemExit(f"[FATAL] file {f} không đo ngày {SAMPLE_DATE}")


def dust_vals(f):
    return [RECS[f]["Ch2"], RECS[f]["Ch3"], RECS[f]["Ch6"]]


def dust_ok():
    return all(v <= lim for r in ROOMS for _, f, _ in r["dust"] for v, lim in zip(dust_vals(f), ISO8_LIMITS))


def vs_value(sample):
    """Kết quả CFU/m³ của một ký hiệu mẫu; chưa có -> PLACEHOLDER."""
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
    """Ảnh nén trong <thư mục ảnh>/_optimized (AGENTS mục 1, 7): xoay EXIF, ảnh dọc xoay ngang, không crop."""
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
# Vách trong từng phòng (mat bang.jpg @1x) — vị trí căn đều theo lưới (Core/Tools/even_grid.py, AGENTS 8C).
# ICU Nội hình chữ L -> 2 tứ giác: A dải dọc cạnh dãy P. VIP (bụi 1–9, vi sinh 13, 14, 15, 18), B khối giường bên
# trái (bụi 10–22, vi sinh 16, 17, 19, 20); mép dưới phải của B bị vách cong cắt -> thu tứ giác theo vách cong.
# ---------------------------------------------------------------------------
def _q(*pts):
    return tuple(P(x, y) for x, y in pts)


def _room_quads():
    return {
        "ICU Nội": [_q((264, 95), (355, 95), (355, 515), (264, 540)),
                    _q((18, 255), (258, 255), (258, 560), (18, 700))],
        "P. VIP 1 – ICU Lây": [_q((368, 95), (476, 95), (476, 188), (368, 188))],
        "P. VIP 2 – ICU Lây": [_q((368, 200), (476, 200), (476, 295), (368, 295))],
        "P. VIP 3 – ICU Lây": [_q((368, 308), (476, 308), (476, 408), (368, 408))],
        "P. VIP 5 – ICU Lây": [_q((368, 420), (476, 420), (476, 518), (368, 518))],
    }


def _orig(item):
    page, x, y = item[-1]
    return scan_to_plan(page, x, y)


def snapped_positions() -> dict:
    """{(phòng, 'dust'|'vs', nhãn): ((x, y), tứ giác)}: mỗi loại một lưới căn đều theo vách; phòng nhiều tứ giác thì
    mỗi nhãn vào tứ giác chứa chỗ đánh dấu tay (gần nhất)."""
    from Core.Tools.even_grid import snap_to_grid, _inside
    quads, pos = _room_quads(), {}
    for r in ROOMS:
        qs = quads[r["vn"]]
        for key in ("dust", "vs"):
            groups = {i: [] for i in range(len(qs))}
            for item in r[key]:
                o = _orig(item)
                k = next((i for i, q in enumerate(qs) if _inside(q, o)), None)
                if k is None:
                    k = min(range(len(qs)), key=lambda i: sum((o[0] - c[0]) ** 2 + (o[1] - c[1]) ** 2 for c in qs[i]))
                groups[k].append(item)
            for k, items in groups.items():
                if not items:
                    continue
                # vi sinh 3 vị trí / phòng VIP: 2 trên - 1 dưới (chừa hàng giữa cho nhãn "P. VIP n")
                counts = [2, 1] if key == "vs" and len(items) == 3 else None
                for item, p in zip(items, snap_to_grid([_orig(it) for it in items], qs[k], counts)):
                    pos[(r["vn"], key, item[0])] = (p, qs[k])
    return pos


# Chữ in sẵn trên mặt bằng mà ký hiệu không được đè -> nhãn dẫn mũi tên (add_callouts); tọa độ @1x
PLAN_TEXT_BOXES = [(70, 372, 185, 402)]          # "ICU NỘI"
ROOM_LABELS = [(*P(421, 142), "P. VIP 1"), (*P(421, 248), "P. VIP 2"), (*P(421, 355), "P. VIP 3"),
               (*P(421, 470), "P. VIP 5")]          # giữa 2 hàng ký hiệu của phòng
ROOM_FONT = 40


def _text_boxes() -> list:
    boxes = [(x0 * PS, y0 * PS, x1 * PS, y1 * PS) for x0, y0, x1, y1 in PLAN_TEXT_BOXES]
    for cx, cy, t in ROOM_LABELS:
        w, h = len(t) * ROOM_FONT * 0.62 + 16, ROOM_FONT * 1.25 + 6
        boxes.append((cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2))
    return boxes


GREEN = {"preset": "point", "fill": "#66D95B", "stroke": "#2E7D32", "stroke_width": 3, "color": "#000000",
         "bold": False, "font_size": 40, "w": 66, "h": 66}
# vị trí lấy mẫu vi sinh: hình thoi đều màu xanh lá cây (người dùng yêu cầu 17/11/2026)
DIAMOND = {"shape": "rect", "extra": {"shape": "rhombus"}, "fill": "#66D95B", "stroke": "#2E7D32", "stroke_width": 3,
           "color": "#000000", "bold": False, "font_size": 30, "w": 72, "h": 72}   # phòng VIP nhỏ: thoi 72


def build_layouts(overwrite: bool = False) -> list:
    from Core.Tools.drawio_layout import ensure_layout
    from Core.Tools.even_grid import add_callouts
    rooms = {lang: list(ROOM_LABELS) for lang in ("vn", "en")}
    out = []
    pos = snapped_positions()
    for sub, sym, key, cap_vn, leg_vn, leg_en in (
            ("bui", GREEN, "dust", "Sơ đồ 1: Vị trí đo nồng độ hạt bụi",
             "Vị trí đo nồng độ hạt bụi", "Particle concentration measuring point"),
            ("vi_sinh", DIAMOND, "vs", "Sơ đồ 2: Vị trí lấy mẫu vi sinh vật trong không khí",
             "Vị trí lấy mẫu vi sinh vật trong không khí", "Airborne microbial sampling point")):
        markers = []
        for r in ROOMS:
            for item in r[key]:
                (x, y), quad = pos[(r["vn"], key, item[0])]
                markers.append({**sym, "text": str(item[0]), "x": x, "y": y, "region": quad})
        led = add_callouts(markers, _text_boxes(), bounds=(10, 10, PLAN_W - 10, PLAN_H - 10),
                           radii=(110, 150, 200, 260, 330, 420))
        if led:
            print(f"[build_120423_dot9] Sơ đồ {sub}: nhãn {', '.join(led)} đè chữ -> dẫn mũi tên")
        legend = {"vn": [({**sym, "text": "1"}, leg_vn)], "en": [({**sym, "text": "1"}, leg_en)]}
        pngs = ensure_layout(os.path.join(DIAGRAM_DIR, sub), _make_plan, markers, rooms=rooms, legend=legend,
                             legend_cols={"vn": 1, "en": 1}, overwrite=overwrite)
        out.append({"path": pngs["vn"], "caption_vn": cap_vn, "caption_en": cap_vn})
    return out


# ---------------------------------------------------------------------------
# Dossier
# ---------------------------------------------------------------------------
def build_dossier(layouts) -> Dossier:
    photos = ([{"path": _optimized(os.path.join(PHOTO_DIR, f)), "caption_vn": "", "caption_en": ""}
               for f in sorted(os.listdir(PHOTO_DIR)) if f.lower().endswith(".jpg")] if PHOTO_DIR else [])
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
        personnel=PersonnelInfo(executor="Toàn"),     # BBLM: Nguyễn Khánh Toàn -> GĐV ký Nguyễn Khánh Toàn
        equipments=[eq("aerotrak_9350"), eq("buck_b30120")],
        locations=locations,
        photos=photos, layouts=layouts,
        results_data={"bui_3kenh": bui, "vi_sinh": vi_sinh, "layout_cols": 1, "layout_width_cm": 13.5,
                      "photo_cols": 3},     # 9 ảnh: lưới 3 cột (phòng sạch nhiều vị trí, AGENTS mục 3) — bỏ nửa trang trống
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
            for tr in rows[:min(5, len(rows) - 1)]:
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
            if cont(nxt) and size[group[i]] <= 8:          # cùng khu vực, nhóm ngắn -> đi liền (nhóm dài cho ngắt)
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
    print(f"[build_120423_dot9] dòng giới hạn vi sinh: '{old}' -> '{new}'")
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
        print(f"[build_120423_dot9] {n}")
    print(f"[build_120423_dot9] Excel -> {out}")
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
        print(f"[build_120423_dot9] Edoc -> {p}")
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
