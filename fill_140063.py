# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D140063 — Chi nhánh Công ty Cổ phần Công nghiệp - Dịch vụ - Thương mại Ngọc Nghĩa tại Tây Ninh
(lấy mẫu 01/12/2026): 2 chứng thư như năm 2025 (hồ sơ 01050/N2.25/DG):
  /1 Vi sinh không khí K1–K5 (Buck B30120, 100 L/phút x 1 phút: tổng số VSV hiếu khí, nấm men, nấm mốc)
     + vi sinh bề mặt BM1–BM19 (swab 100 cm², 10 mL BPW: tổng số VSV hiếu khí, nấm men, nấm mốc, E. coli);
  /2 Nước rửa tay nhân viên NSX (tổng số VSV hiếu khí, nấm men, nấm mốc, E. coli).
BCKQ gộp 1 file (như 2025).

Nguồn (Input/140063 — chép từ Z 01/12/2026, chỉ đọc):
  0.  BBLM  .pdf — BM3030.02 2 trang: PYC Q326D140063 ngày 03/11/2026; ngày 01/12/2026 08:30–10:20; địa điểm "tại địa
      chỉ nêu tại mục 3"; Buck B30120 + tăm bông/BPW; quy trình N2.TC.09, N2.TC.N.01; nhà máy hoạt động sản xuất; báo
      giá QONV26017120 ngày 02/11/2026; không khí 05 vị trí K1–K5; bề mặt 19 vị trí 1–19; nước rửa tay 01 vị trí NSX;
      "Theo yêu cầu Công ty, không thể hiện tên nhân viên tại TBKQ"; người thực hiện Phạm Quốc Nghĩa; đại diện KH
      Nguyễn Cao Tùng (?).
  0.  Ghi chep hien truong  .pdf — BM3030.01 7 trang (trang 2, 4, 6 là mặt sau trắng): APBuck 100 L/phút, 1 phút;
      K1–K5 + K6 blank (đĩa PCA, DG18); bề mặt 1–19 + 20 blank, 100 cm², 10 mL BPW, chỉ tiêu "Tổng số VSV hiếu khí;
      nấm men-nấm mốc, Ecoli"; nước rửa tay "vòi nước rửa tay" D140063/ NSX.
  THUC HIEN/D140063 - BM.VS.CL.0007.03 — biên bản giao dụng cụ PTN (30/11/2026): 8 đĩa PCA + 8 đĩa DG18, 23 ống BPW.
  THUC HIEN/140063 - PHOTO/PHOTO - USE — 11 ảnh người dùng chọn (K1–K4, băng tải, swab băng tải, swab bao, mẫu áo NV,
      mẫu tay NV, NSX) — không có ảnh K5.
  Form 2025 ở gốc thư mục (hồ sơ 01050/N2.25/DG, cùng khách): "3.  TBKQ - vn - swab + vskk .docx", "3.  TBKQ - vn -
      nuoc rua tay .docx", "2.  BCKQTĐ  .docx".
  Chưa có KQTN; chưa có PYC (không tra được MST).

Cách dựng (theo tiền lệ Tâm Anh 30/11/2026 "bảng trong trang 1 … form 2026, header và footer theo form 2026", AGENTS
  mục 1 form năm cũ): bìa + header / footer từ template TAG 2026 (`build_tamanh_mtld_2026.cover_2026`,
  `header_footer_2026`); phụ lục giữ bố cục, tên chỉ tiêu, cách ghi của form 2025; tên vị trí, ảnh, ngày của hồ sơ mới.

Suy luận của AI (cần người dùng xác nhận):
  (1) Ký hiệu bề mặt trong TBKQ ghi BM1–BM19 như form 2025 (BBLM ghi 1–19; BCKQ giữ cột "Kí hiệu ống mẫu" 1–19).
  (2) Tên vị trí đọc từ chữ viết tay phiếu ghi chép; chưa chắc: K2 "Khu vực máy DAKKO và Lazer", mẫu 6 "máy in
      Lazer 01", mẫu 7 "Băng tải máy in DAKKO 02" (phiếu ghi "Dakk 02"); "nilong" ghi "nilon".
  (3) Chỉ dựng TBKQ tiếng Việt (form 2025 chỉ có VN, không có PYC).
  (4) /2 Nội dung yêu cầu giữ chữ form 2025 "chất lượng nước sinh hoạt" (BBLM ghi "nước rửa tay nhân viên" / "Nước
      sản xuất") -> Ghi chú giữ VILAS + VIAS 004 như 2025 (gọi "nước rửa tay" thì final-check đòi VIMCERTS 078).
  (5) Địa điểm: BBLM "tại địa chỉ nêu tại mục 3" -> "Nhà máy của <tên KH> - <địa chỉ>".
  (6) Ngưỡng "< … CFU" của Ghi chú để trống tới khi có KQTN (thể tích 100 L -> thường < 10 CFU/m³).

Chưa có KQTN: kết quả, phương pháp (nước), số / ngày KQTN, ngày gửi mẫu, ngày nhận KQTN để "………" tô vàng; ngày ban
hành = ngày dựng (AGENTS mục 2). Có KQTN thì điền AIR / SWAB / WATER / KQTN_* rồi chạy lại.

Chạy:  python fill_140063.py [--pdf]
"""
import argparse
import copy
import os
import re
import sys
import unicodedata

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WORKSPACE)
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__NON_EXISTENT_Z_SYNC__"

import docx  # noqa: E402
from docx.enum.table import WD_TABLE_ALIGNMENT  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Cm  # noqa: E402
from docx.table import _Row  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402

import build_tamanh_mtld_2026 as ta  # noqa: E402
from fill_138845 import highlight_ph, page_fields, tr_prop, keep_next, PH  # noqa: E402
from Core.Tools.equipment_names import name as eqn  # noqa: E402
from Core.Models.dossier import bckq_reporter  # noqa: E402

CODE6 = "140063"
CODE = "Q326D" + CODE6
REG_DATE = "03/11/2026"
SAMPLE_DATE = "01/12/2026"
START, END = "08:30", "10:20"
CERT_DATE = ta.CERT_DATE          # ngày dựng
W = ta.W

NAME_VN = "Chi nhánh Công ty Cổ phần Công nghiệp - Dịch vụ - Thương mại Ngọc Nghĩa tại Tây Ninh"
ADDR_VN = ("Lô 123-128-129-130, đường số 6, Khu chế xuất và công nghiệp Linh Trung III, phường An Tịnh, "
           "tỉnh Tây Ninh")
SITE_VN = f"Nhà máy của {NAME_VN} - {ADDR_VN}"

AIR_LOCS = ["Phòng sản xuất phôi – Máy Husky 10",
            "Mẫu không khí trong khu vực máy Dakko và Lazer",      # người dùng 09/12/2026
            "Phòng sản xuất nắp – Máy Sacmi 7",
            "Phòng sản xuất phôi – Máy Husky 11",
            "Phòng Camera 01"]
SWAB_LOCS = ["Bàn tay kỹ thuật viên Husky 3",
             "Băng tải máy Husky 07",
             "Băng tải máy Husky 10",
             "Đồng phục công nhân máy Husky 06",
             "Đồng phục công nhân máy Husky 09",
             "Tay kĩ thuật viên tại máy InLazer 01",                # người dùng 09/12/2026
             "Băng tải máy in Dakko 2",                             # người dùng 09/12/2026
             "Bao nilon chứa sản phẩm hoàn thiện máy DAKKO 01",
             "Tay kỹ thuật viên máy Sacmi 2",
             "Băng tải máy Sacmi 5",
             "Bao nilon chứa đựng sản phẩm máy Sacmi 03",
             "Đồng phục nhân viên đóng gói Sacmi 6",
             "Bàn tay nhân viên QC khu vực Husky 02",
             "Băng tải máy Husky 01",
             "Bao nilon chứa đựng sản phẩm máy Husky 04",
             "Đồng phục nhân viên kỹ thuật Husky 05",
             "Bàn tay kỹ thuật viên máy Camera 01",
             "Băng tải máy Camera 01",
             "Bao nilon chứa sản phẩm máy Camera 01"]

# --- KQTN (bản ký 09/12/2026, về 10/12/2026): VSTN26030986 .01 NSX, .02–.06 K1–K5, .07 K6 blank;
#     VSTN26030987 .01–.19 bề mặt 1–19, .20 blank. Không khí: CFU/đĩa -> hiệu chỉnh bảng Conversion Buck B30120
#     (Feller 380 lỗ, như phiếu 2025) -> / 0,1 m³ (100 L/phút x 1 phút); "< 1" -> "< 10" CFU/m³ (AGENTS mục 13).
#     Bề mặt: CFU/mẫu (1 que swab 100 cm²) = CFU/100 cm², ghi như KQTN.
KQTN_AIR, KQTN_SWAB, KQTN_DATE = "VSTN26030986", "VSTN26030987", "09/12/2026"
AIR_RAW = {"K1": (50, 4, 22), "K2": (28, "< 1", 18), "K3": (2, "< 1", 2), "K4": (18, "< 1", 11),
           "K5": (43, "< 1", 26)}                  # (TSVSVHK, men, mốc) CFU/đĩa
AIR_BLANK = ("< 1", "< 1", "< 1")                   # K6 (blank)
AIR_VOL = 0.1
BUCK_HOLES = 380


def buck(r):
    """Hiệu chỉnh theo bảng Conversion Buck B30120 (Feller, 380 lỗ) — như build_131671 / phiếu 2025."""
    if isinstance(r, str):
        return r
    s_ = 0.0
    for i in range(1, r + 1):
        s_ = round(s_ + 1 / (BUCK_HOLES - i + 1), 6)
    return round(s_ * BUCK_HOLES)


def air_m3(r):
    c = buck(r)
    return f"< {round(1 / AIR_VOL)}" if isinstance(c, str) else str(round(c / AIR_VOL))


AIR = {k: tuple(air_m3(x) for x in v) for k, v in AIR_RAW.items()}      # {"K1": (TSVSVHK, men, mốc) CFU/m³}
_N = "< 10"
SWAB = {f"BM{i}": v for i, v in enumerate([                              # (TSVSVHK, men, mốc, E. coli) CFU/100 cm²
    ("2,3 x 10³", _N, _N, _N), (_N, _N, _N, _N), (_N, _N, _N, _N), (_N, _N, _N, _N), (_N, _N, _N, _N),
    ("1,0 x 10²", _N, _N, _N), (_N, _N, _N, _N), (_N, _N, _N, _N), ("7,0 x 10¹", "2,0 x 10¹", _N, _N),
    ("6,9 x 10²", "4,3 x 10³", _N, _N), (_N, _N, _N, _N), (_N, _N, _N, _N), (_N, _N, _N, _N), (_N, _N, _N, _N),
    (_N, _N, _N, _N), ("7,0 x 10¹", "3,0 x 10¹", _N, _N), (_N, _N, _N, _N), (_N, _N, _N, _N),
    ("2,0 x 10¹", _N, _N, _N)], 1)}
SWAB_BLANK = (_N, _N, _N, _N)                                           # ống 20
WATER = {"Tổng số vi sinh vật hiếu khí": ("SMEWW 9215B:2023", "< 1"),   # VSTN26030986.01 (NSX)
         "Tổng số nấm men": ("SMEWW 9610B:2023", "< 1"),
         "Tổng số nấm mốc": ("SMEWW 9610B:2023", "< 1"),
         "Escherichia coli": ("ISO 9308-1:2014/Amd 1:2016", "< 1")}
SEND_DATE = "01/12/2026"   # ngày nhận mẫu trên phiếu KQTN (không có biên bản gửi mẫu trong hồ sơ — AGENTS mục 13)
RECV_DATE = "10/12/2026"   # KQTN về 10/12/2026
LOD_AIR = "10"  # ngưỡng Ghi chú không khí (100 L)
LOD_SWAB = "10"

INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
FORM1 = os.path.join(INPUT_DIR, "3.  TBKQ - vn - swab + vskk .docx")
FORM2 = os.path.join(INPUT_DIR, "3.  TBKQ - vn - nuoc rua tay .docx")
FORM_BCKQ = os.path.join(INPUT_DIR, "2.  BCKQTĐ  .docx")
PHOTO_DIR = os.path.join(INPUT_DIR, "THUC HIEN", "140063 - PHOTO", "PHOTO - USE")
PHOTOS1 = ["K1  .jpg", "K2  .jpg", "K3  .jpg", "K4  .jpg", "BANG TAI  .jpg", "swab bang tai  .jpg",
           "swab bao .jpg", "mau ao NV  .jpg", "mau tay NV  .jpg"]
PHOTO_NSX = "NSX  .jpg"
BBLM_PDF = os.path.join(INPUT_DIR, "0.  BBLM  .pdf")
GC_PDF = os.path.join(INPUT_DIR, "0.  Ghi chep hien truong  .pdf")


def nfc(s):
    return unicodedata.normalize("NFC", s or "")


def ptxt(el):
    return nfc("".join(t.text or "" for t in el.iter(W + "t")))


def cells(tr_el, tbl):
    return ta.ucells(_Row(tr_el, tbl))


def set_c(cell, text, bold=False):
    ta.set_cell(cell, text, bold=bold)


# ---------------------------------------------------------------------------
def landscape(path):
    """Ảnh dọc (sau xoay EXIF) -> xoay 90° nằm ngang, giữ tỉ lệ, không crop (AGENTS mục 3); bản xoay để trong
    <thư mục ảnh>\\_optimized (ngoại lệ được phép, mục 1)."""
    from PIL import Image, ImageOps
    im = ImageOps.exif_transpose(Image.open(path))
    if im.height <= im.width:
        return path
    out_dir = os.path.join(os.path.dirname(path), "_optimized")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0].strip() + "_ngang.jpg")
    im.rotate(90, expand=True).convert("RGB").save(out, quality=90)
    return out


def fill_photos(tbl, paths, width_cm=7.5):
    """Bảng ảnh form: giữ hàng đầu làm mẫu 2 ô; 2 ảnh / hàng, lẻ 1 ảnh -> gộp ô, căn giữa (AGENTS mục 3)."""
    trs = tbl._tbl.findall(W + "tr")
    proto = copy.deepcopy(trs[0])
    for tr in trs:
        tbl._tbl.remove(tr)
    for k in range(0, len(paths), 2):
        pair = paths[k:k + 2]
        tr = copy.deepcopy(proto)
        tbl._tbl.append(tr)
        row = _Row(tr, tbl)
        tcs = tr.findall(W + "tc")
        for tc in tcs:
            for d in list(tc.iter(W + "drawing")):
                r = d.getparent()
                r.getparent().remove(r)
        if len(pair) == 1 and len(tcs) > 1:
            row.cells[0].merge(row.cells[-1])
        for c, path in zip(ta.ucells(row), pair):
            for p in c.paragraphs[1:]:
                p._p.getparent().remove(p._p)
            p = c.paragraphs[0]
            for r in list(p._p.findall(W + "r")):
                p._p.remove(r)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(landscape(path), width=Cm(width_cm))
        tr_prop(tr, "w:cantSplit")
    for k in list(tbl._tbl.iter(W + "keepNext")):   # bảng ảnh không keepNext cả khối (AGENTS mục 15)
        k.getparent().remove(k)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER


def replace_body_text(doc, old, new):
    n = 0
    for p in doc.element.body.iter(W + "p"):
        if old in ptxt(p):
            from fill_138845 import replace_in_paragraph
            if replace_in_paragraph(p, old, new):
                n += 1
    return n


def renumber_heads(doc):
    """Đề mục chữ tĩnh form 2025 '10.2Kết quả…', '10.2.1 …', '9.2.2Nhiễm…' (chữ tách nhiều run)
    -> '9.2 Kết quả…', '9.2.1 …', '9.2.2 …'."""
    for p in doc.element.body.iter(W + "p"):
        ts = [t for t in p.iter(W + "t")]
        full = "".join(t.text or "" for t in ts)
        m = re.match(r"^\s*(?:10|9)\.(\d(?:\.\d)?)\s*(?=\D)", full)
        if not m or len(full) > 80:
            continue
        left = len(m.group(0))
        for t in ts:
            if left <= 0:
                break
            n = len(t.text or "")
            t.text = (t.text or "")[left:]
            left -= n
        ts[0].text = f"9.{m.group(1)} " + (ts[0].text or "")
        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def fix_footer(doc):
    """Footer phụ lục: 'Trang {PAGE}/{= {NUMPAGES} - 1}', phụ lục đánh số lại từ 1 (AGENTS mục 4)."""
    for sec in doc.sections[1:]:
        page_fields(sec.footer._element, True)
        sp = sec._sectPr
        pg = sp.find(qn("w:pgNumType"))
        if pg is None:
            pg = OxmlElement("w:pgNumType")
            sp.append(pg)
        pg.set(qn("w:start"), "1")


def fix_notes(doc):
    """Câu công nhận form 2025 '… – Số hiệu VIAS 004' -> 'ISO 17020 - VIAS 004.' (AGENTS mục 3)."""
    for p in doc.element.body.iter(W + "p"):
        full = ptxt(p)
        if "Số hiệu" not in full and "  - V" not in full:
            continue
        new = re.sub(r"\s*[–-]\s*(Số hiệu\s*)?(VI(?:L)?AS 004)", r" - \2", full)
        ts = list(p.iter(W + "t"))
        ts[0].text = new
        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for t in ts[1:]:
            t.text = ""


def fix_numbered(doc, heads):
    """Đề mục đánh số tự động của form 2025 (10.1 …) -> chữ '9.1 …'."""
    for p in doc.element.body.iter(W + "p"):
        ppr = p.find(W + "pPr")
        tx = ptxt(p).strip()
        if ppr is None or ppr.find(W + "numPr") is None:
            continue
        for h, num in heads.items():
            if tx.startswith(h):
                ppr.remove(ppr.find(W + "numPr"))
                ind = ppr.find(W + "ind")
                if ind is None:
                    ind = OxmlElement("w:ind"); ppr.append(ind)
                for a in list(ind.attrib):
                    del ind.attrib[a]
                ind.set(qn("w:left"), "0"); ind.set(qn("w:firstLine"), "0")
                t = next(p.iter(W + "t"))
                t.text = f"{num} " + t.text.lstrip()
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def fix_keep(doc):
    """Bảng Ghi chú không có Đánh giá theo sau -> bỏ keepNext (E32, AGENTS mục 3); đề mục 9.x giữ liền bảng."""
    body = doc.element.body
    for tbl in body.iter(W + "tbl"):
        if ptxt(tbl).strip().startswith("Ghi chú"):
            for k in list(tbl.iter(W + "keepNext")):
                k.getparent().remove(k)
    for p in body.findall(W + "p"):      # đoạn trống của form (sau Ghi chú) không kéo mục sau
        if not ptxt(p).strip() and not list(p.iter(W + "drawing")):
            for k in list(p.iter(W + "keepNext")):
                k.getparent().remove(k)
    for p in body.iter(W + "p"):
        if re.match(r"^9\.\d", ptxt(p).strip()):
            ppr = p.find(W + "pPr")
            if ppr is None:
                ppr = OxmlElement("w:pPr"); p.insert(0, ppr)
            if ppr.find(W + "keepNext") is None:
                ppr.insert(0, OxmlElement("w:keepNext"))


def strip_hl(doc):
    """Form 2025 còn tô vàng ở ô tên vị trí -> bỏ hết rồi tô lại đúng ô ………."""
    for h in list(doc.element.body.iter(W + "highlight")):
        h.getparent().remove(h)


def bare_body_code(doc, full):
    """Thân văn bản ghi mã trần (AGENTS mục 2); số /n chỉ ở header."""
    for t in doc.element.body.iter(W + "t"):
        if t.text and full in t.text:
            t.text = t.text.replace(full, CODE)


def finish(doc):
    from fill_142880 import tidy_qa
    strip_hl(doc)
    highlight_ph(doc)
    tidy_qa(doc, True)
    for tbl in doc.element.body.iter(W + "tbl"):
        for sz in list(tbl.iter(qn("w:sz"))) + list(tbl.iter(qn("w:szCs"))):
            if sz.getparent().tag == qn("w:rPr") and sz.get(qn("w:val")) in ("24", "25"):
                sz.set(qn("w:val"), "26")
    from Core.Builders.tag_context import style_note_tables
    style_note_tables(doc)
    fix_keep(doc)


def cover(doc, full, noi_dung, quy_trinh, thiet_bi):
    ta.cover_2026(doc, full, False, {
        "kh_ten": NAME_VN, "kh_dia_chi": ADDR_VN, "ngay_dk": REG_DATE, "noi_dung_yc": noi_dung,
        "ngay_gd": SAMPLE_DATE, "dia_diem": SITE_VN, "quy_trinh": quy_trinh, "thiet_bi": thiet_bi,
        "can_cu": "-", "ket_qua_gd": "Xem Phụ lục đính kèm", "is_en": False,
        "gdv_chuc_danh": "GIÁM ĐỊNH VIÊN", "gdv_ten": "Phạm Quốc Nghĩa",
        "ld_chuc_danh_1": "KT. GIÁM ĐỐC", "ld_chuc_danh_2": "PHÓ GIÁM ĐỐC", "ld_ten": "Lê Đăng Huyền"})
    ta.header_footer_2026(doc, full, False)


def tbkq1(dst):
    full = f"{CODE}/1"
    doc = docx.Document(FORM1)
    tables = doc.tables
    # bảng vị trí (form 2025: K1–K5, BM1–BM19 — cùng số vị trí năm nay)
    loc = next(t for t in tables if ptxt(t._tbl).startswith("Vị trí thực hiện"))
    trs = loc._tbl.findall(W + "tr")
    for i, name in enumerate(AIR_LOCS + SWAB_LOCS, 1):
        set_c(cells(trs[i], loc)[0], name)
    tr_prop(trs[0], "w:tblHeader")
    # ảnh
    photo = next(t for t in tables if list(t._tbl.iter(W + "drawing")) and not ptxt(t._tbl).strip())
    fill_photos(photo, [os.path.join(PHOTO_DIR, f) for f in PHOTOS1])
    # kết quả không khí
    air = next(t for t in tables if "trong không khí, CFU" in ptxt(t._tbl))
    trs = air._tbl.findall(W + "tr")
    for i, tr in enumerate(trs[2:], 1):
        k = f"K{i}"
        cs = cells(tr, air)
        set_c(cs[0], k)
        for j, c in enumerate(cs[1:]):
            set_c(c, AIR[k][j] if k in AIR else PH)
    for tr in trs:
        tr_prop(tr, "w:tblHeader") if tr in trs[:2] else tr_prop(tr, "w:cantSplit")
    for tr in trs[:-1]:          # bảng 5 hàng: giữ trọn một trang
        keep_next(tr)
    # kết quả bề mặt: bỏ 2 hàng tiêu đề lặp tay giữa bảng, lặp tiêu đề bằng tblHeader
    sw = next(t for t in tables if "trên bề mặt, CFU" in ptxt(t._tbl))
    trs = sw._tbl.findall(W + "tr")
    for tr in trs[2:]:
        c0 = ptxt(tr).strip()
        if c0.startswith("Vị trí") or c0.startswith("Tổng số"):
            sw._tbl.remove(tr)
    trs = sw._tbl.findall(W + "tr")
    proto = copy.deepcopy(trs[2])
    for tr in trs[3:]:
        sw._tbl.remove(tr)
    for _ in range(len(SWAB_LOCS) - 1):
        sw._tbl.append(copy.deepcopy(proto))
    trs = sw._tbl.findall(W + "tr")
    for tr in trs[:2]:
        tr_prop(tr, "w:tblHeader")
        keep_next(tr)
    for i, tr in enumerate(trs[2:], 1):
        k = f"BM{i}"
        cs = cells(tr, sw)
        set_c(cs[0], k)
        for j, c in enumerate(cs[1:]):
            set_c(c, SWAB[k][j] if k in SWAB else PH)
        tr_prop(tr, "w:cantSplit")
        if i <= 2:
            keep_next(tr)
    # Ghi chú: ngưỡng theo KQTN; bỏ ghi chú (a) "< 10²" (chỉ dùng khi KQTN có kết quả này)
    for t in tables:
        tx = ptxt(t._tbl)
        if not tx.startswith("Ghi chú"):
            continue
        for p in t._tbl.iter(W + "p"):
            s = ptxt(p)
            if s.startswith("(a)"):
                p.getparent().remove(p)
            elif "CFU/ m3" in s and "< 1 CFU" in s:
                replace_body_text_p(p, "< 1 CFU/ m3", f"< {LOD_AIR or PH} CFU/m³”")
            elif "CFU/ 100 cm2" in s and "< 10 CFU" in s:
                replace_body_text_p(p, "< 10 CFU", f"< {LOD_SWAB or PH} CFU")
    cover(doc, full,
          "- Lấy mẫu và xác định mức nhiễm bẩn vi sinh vật trong không khí;\n"
          "- Lấy mẫu và xác định mức nhiễm bẩn vi sinh vật trên bề mặt.",
          "QUATEST 3 3030:2025, N2.TC.09",
          f"- {eqn('buck_b30120', 'vn')};\n- Tăm bông tiệt trùng và dung dịch đệm pepton (BPW).")
    bare_body_code(doc, full)
    renumber_heads(doc)
    fix_footer(doc)
    fix_notes(doc)
    ta.ensure_ending_line(doc)
    finish(doc)
    doc.save(dst)
    print(f"[fill_140063] {os.path.basename(dst)}")
    return dst


def replace_body_text_p(p, old, new):
    from fill_138845 import replace_in_paragraph
    return replace_in_paragraph(p, old, new)


def tbkq2(dst):
    full = f"{CODE}/2"
    doc = docx.Document(FORM2)
    res = next(t for t in doc.tables if ptxt(t._tbl).startswith("Stt"))
    trs = res._tbl.findall(W + "tr")
    tr_prop(trs[0], "w:tblHeader")
    for tr in trs[1:]:
        cs = cells(tr, res)
        name = cs[1].text.strip()
        m, v = WATER.get(name, (PH, PH))
        set_c(cs[3], m)
        set_c(cs[4], v)
    # ảnh vị trí lấy mẫu: thay ảnh form bằng ảnh NSX (≤ 8 cm, AGENTS mục 3)
    for p in doc.element.body.iter(W + "p"):
        dr = list(p.iter(W + "drawing"))
        if dr and not ptxt(p).strip():
            for d in dr:
                r = d.getparent()
                r.getparent().remove(r)
            par = Paragraph(p, doc)
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.add_run().add_picture(os.path.join(PHOTO_DIR, PHOTO_NSX), width=Cm(8))
            break
    cover(doc, full,
          "Lấy mẫu và thử nghiệm/ phân tích chất lượng nước sinh hoạt; Chỉ tiêu phân tích: tổng số vi sinh vật "
          "hiếu khí, nấm men - nấm mốc, Escherichia coli.",
          "QUATEST 3 3030:2025, N2.TC.N.01", "-")
    fix_numbered(doc, {"Hình ảnh vị trí lấy mẫu": "9.1"})
    bare_body_code(doc, full)
    renumber_heads(doc)
    fix_footer(doc)
    fix_notes(doc)
    ta.ensure_ending_line(doc)
    finish(doc)
    doc.save(dst)
    print(f"[fill_140063] {os.path.basename(dst)}")
    return dst


def bckq(dst):
    doc = docx.Document(FORM_BCKQ)
    t0 = doc.tables[0]
    r0 = ta.ucells(t0.rows[0])
    ci = next(i for i, c in enumerate(r0) if re.fullmatch(r"0*1050", c.text.strip().replace(" ", "")))
    cell = r0[ci]
    if ci + 1 < len(r0) and "N2.25" in r0[ci + 1].text:
        cell = cell.merge(r0[ci + 1])
    set_c(cell, CODE)
    vals = {"Địa điểm thực hiện": SITE_VN, "Thời gian thực hiện": f"Ngày {SAMPLE_DATE} từ {START} đến {END}",
            "Người thực hiện": "Nghĩa", "Đơn vị yêu cầu": NAME_VN, "Địa chỉ": ADDR_VN}
    for lab, v in vals.items():
        set_c(ta.ucells(ta.find_row(t0, lab))[-1], v)
    rows = list(t0.rows)
    k = next(i for i, rr in enumerate(rows) if ta.ucells(rr)[0].text.strip().startswith("Thiết bị"))
    ta.set_cell_lines(ta.ucells(rows[k + 1])[0],
                      [f"{eqn('buck_b30120', 'vn')};", "Tăm bông tiệt trùng và dung dịch đệm pepton (BPW)."])
    k = next(i for i, rr in enumerate(rows) if ta.ucells(rr)[0].text.strip().startswith("Nội dung yêu cầu"))
    ta.set_cell_lines(ta.ucells(rows[k + 1])[0],
                      ["Lấy mẫu/ xác định độ nhiễm bẩn vi sinh vật trong không khí",
                       "Lấy mẫu/ xác định độ nhiễm bẩn vi sinh vật trên bề mặt",
                       "Lấy mẫu/ xác định độ nhiễm bẩn vi sinh vật trong nước rửa tay"])
    for sec in doc.sections:
        page_fields(sec.header._element, False)
    # bảng vị trí
    loc = doc.tables[1]
    trs = loc._tbl.findall(W + "tr")
    for i, name in enumerate(AIR_LOCS + SWAB_LOCS, 1):
        set_c(cells(trs[i], loc)[0], name)
    cs = cells(trs[25], loc)
    set_c(cs[0], "Vòi nước rửa tay nhân viên")
    set_c(cs[1], "NSX")
    tr_prop(trs[0], "w:tblHeader")
    # ảnh
    fill_photos(doc.tables[2], [os.path.join(PHOTO_DIR, f) for f in PHOTOS1 + [PHOTO_NSX]])
    # không khí: K1–K5 + blank (đĩa 6)
    air = doc.tables[3]
    grp = None
    for tr in air._tbl.findall(W + "tr")[1:]:
        cs = cells(tr, air)
        lab = cs[0].text.strip()
        if lab.startswith("Vị trí K"):
            grp = lab.split()[-1]
            continue
        if lab.startswith("Blank"):
            grp = "BLANK"
            continue
        if len(cs) < 5:
            continue
        j = 0 if "hiếu khí" in lab else 1 if "men" in lab else 2
        if grp == "BLANK":
            set_c(cs[2], AIR_BLANK[j])
            set_c(cs[3], "-")
            set_c(cs[4], "-")
        else:
            raw = AIR_RAW[grp][j]
            set_c(cs[2], str(raw))
            set_c(cs[3], str(buck(raw)))
            set_c(cs[4], AIR[grp][j])
    for c in ta.ucells(air.rows[0]):
        if "0,12" in c.text:
            set_c(c, c.text.replace("0,12", "0,1"), bold=None)
    # bề mặt: BM1–BM19 + blank (ống 20)
    sw = doc.tables[4]
    for tr in sw._tbl.findall(W + "tr")[2:]:
        cs = cells(tr, sw)
        k = cs[0].text.strip()
        vals = SWAB_BLANK if k.startswith("Blank") else SWAB[k]
        for c, v in zip(cs[2:], vals):
            set_c(c, v)
    for tr in sw._tbl.findall(W + "tr")[:2]:
        tr_prop(tr, "w:tblHeader")
    # đoạn văn
    sec = ""
    for p_el in list(doc.element.body.iter(W + "p")):
        p = Paragraph(p_el, doc)
        s = nfc(p.text).strip()
        if s.startswith("4.6."):
            sec = s[:5]
        if s.startswith("- Lưu lượng lấy mẫu"):
            ta.set_par(p, "- Lưu lượng lấy mẫu: 100 lít/phút")
        elif s.startswith("- Thời gian lấy mẫu"):
            ta.set_par(p, "- Thời gian lấy mẫu: 1 phút")
        elif s.startswith("- Xem KQTN tại phiếu KQTN"):
            ta.set_par(p, f"- Xem KQTN tại phiếu KQTN {KQTN_AIR if '4.6.1' in sec else KQTN_SWAB};")
        elif s.startswith("- Kết quả thử nghiệm mẫu Blank – các đĩa"):
            ta.set_par(p, "- Kết quả thử nghiệm mẫu Blank – các đĩa ký hiệu số 6: < 1 CFU/ đĩa môi trường lấy mẫu đảm bảo kết quả.")
        elif s.startswith("- Kết quả thử nghiệm mẫu Blank – các ống"):
            ta.set_par(p, "- Kết quả thử nghiệm mẫu Blank – các ống ký hiệu số 20: < 10 CFU/ mẫu môi trường lấy mẫu đảm bảo kết quả.")
        elif s.startswith("- KQTN kết quả được biểu thị < 102"):
            p_el.getparent().remove(p_el)
        elif s.startswith("- KQTN kết quả được biểu thị < 10 CFU"):
            replace_body_text_p(p_el, "< 10 CFU/ ống", f"< {LOD_SWAB or PH} CFU/ ống")
        elif s.startswith("- Theo phương pháp thử nghiệm, KQTN được biểu thị < 1"):
            pass
        elif s.startswith("4.6.3"):
            ta.set_par(p, f"4.6.3 Kết quả lấy mẫu vi sinh nước rửa tay: xem tại phiếu KQTN số {KQTN_AIR}.01")
        elif re.match(r"^(b\. |c\. )?Phiếu KQTN số", s):
            pre = s.split("Phiếu")[0]
            so = {"": f"{KQTN_AIR}.01", "b. ": f"{KQTN_SWAB}.01 – .20", "c. ": f"{KQTN_AIR}.02 – .07"}[pre]
            ta.set_par(p, f"{pre}Phiếu KQTN số {so} ngày {KQTN_DATE}")
        elif s.startswith("Ngày gửi mẫu"):
            ta.set_par(p, f"Ngày gửi mẫu: {SEND_DATE}")
        elif s.startswith(("Ngày yêu cầu cấp KQTN", "Ngày nhận KQTN")):
            lab = s.split(":")[0]
            ta.set_par(p, f"{lab}: {KQTN_DATE if lab.startswith('Ngày yêu cầu') else RECV_DATE}")
        elif s.startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            lead = p.text[:len(p.text) - len(p.text.lstrip())]
            lab = s.split(":")[0]
            ta.set_par(p, f"{lead}{lab}: {CERT_DATE}")
        elif s.startswith("Người báo cáo"):
            lead = p.text[:len(p.text) - len(p.text.lstrip())]
            ta.set_par(p, f"{lead}Người báo cáo: {bckq_reporter('Nghĩa')}", bold=False)
    for tbl in doc.element.body.iter(W + "tbl"):
        for sz in list(tbl.iter(qn("w:sz"))) + list(tbl.iter(qn("w:szCs"))):
            if sz.getparent().tag == qn("w:rPr") and sz.get(qn("w:val")) in ("20", "22", "24", "25"):
                sz.set(qn("w:val"), "26")
    strip_hl(doc)
    highlight_ph(doc)
    doc.save(dst)
    print(f"[fill_140063] {os.path.basename(dst)}")
    return dst


def split_edoc():
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    edoc = os.path.join(INPUT_DIR, "TBKQ", "Edoc")
    os.makedirs(edoc, exist_ok=True)
    out = []
    for src, nm in ((BBLM_PDF, f"{CODE6} - BBLM.pdf"), (GC_PDF, f"{CODE6} - Ghi Chep.pdf")):
        d = fitz.open()
        d.insert_pdf(fitz.open(src))
        finish_edoc(d, INPUT_DIR, nm)
        d.save(os.path.join(edoc, nm))
        out.append(os.path.join(edoc, nm))
    return out


def make_dossier():
    from Core.Models import Dossier, ClientInfo, PersonnelInfo
    return Dossier(code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE, reg_date=REG_DATE, dossier_type="cleanroom",
                   client=ClientInfo(name_vn=NAME_VN, address_vn=ADDR_VN),
                   personnel=PersonnelInfo(executor="Nghĩa"), input_dir=INPUT_DIR, output_dir="", network_dir="")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    for sub in ("ThucHien", "TBKQ", "pdf"):
        os.makedirs(os.path.join(INPUT_DIR, sub), exist_ok=True)
    split_edoc()
    t1 = tbkq1(os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - viet - 1 - vi sinh - {CODE}.docx"))
    t2 = tbkq2(os.path.join(INPUT_DIR, "TBKQ", f"TBKQ - viet - 2 - nuoc rua tay - {CODE}.docx"))
    b = bckq(os.path.join(INPUT_DIR, "ThucHien", f"BCKQ - vi sinh - {CODE}.docx"))
    docs = [b, t1, t2]
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier()).export_files(docs)
    from Core.Tools.qa_check import check_single_docx
    for p in docs:
        print(f"  {check_single_docx(p, code=CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
