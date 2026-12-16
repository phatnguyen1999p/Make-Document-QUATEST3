# -*- coding: utf-8 -*-
"""
Bộ dựng ``khinen`` — hồ sơ khí nén đầy đủ (nồng độ hạt, điểm sương, tổng dầu, vi sinh khí nén; chỉ một phần cũng
được) từ ``HoSo/<6 số>.yaml`` (AGENTS mục 10, đợt 3 — 02/12/2026). Gộp cách làm của build_128967, build_096547,
build_136248, build_140349. Khí nén CHỈ lấy mẫu tổng dầu theo form ngắn: bộ dựng ``khinen_tong_dau``.

Mỗi vị trí KN một chứng thư (``chung_thu``; từ 2 chứng thư tự đánh ``/1``, ``/2`` — AGENTS mục 2).

cau_hinh:
  code, reg_date, sample_date, start, end      # BBLM
  ngay_yc_kqtn: dd/mm/yyyy                     # PYC "Ngày dự kiến trả kết quả" (không có: ngày lấy mẫu + 8)
  ngay_hien_truong: [d1, d2]                   # nhiều ngày hiện trường (TBKQ "Từ ngày d1 và d2")
  thoi_gian_vn: "Ngày d1 từ … đến …; ngày d2 …" # dòng thời gian BCKQ (mặc định từ sample_date, start, end)
  client: {name_vn, name_en, address_vn, address_en}
  location_vn, location_en, executor
  scope_vn, scope_en                           # mặc định "Lấy mẫu/ phân tích chất lượng khí nén"
  procedure                                    # mặc định "QUATEST 3 3030:2025, N2.TC.KN.01"
  edoc: !in "0. BBLM.pdf"                      # scan BBLM -> TBKQ/Edoc/<6 số> - BBLM.pdf (chưa có scan: bỏ khóa)
  edoc_ghi_chep: !in "0. ghi chep.pdf"         # scan ghi chép riêng -> TBKQ/Edoc/<6 số> - Ghi Chep.pdf
  anh_toi_uu: !in "<thư mục ảnh>/_optimized"   # nơi lưu ảnh vị trí đã nén (ảnh dọc xoay ngang)
  diem_suong_toi_uu: !in "<…>/_optimized"      # nơi lưu ảnh màn hình DP510 đã đổi JPEG (mặc định cạnh ảnh gốc)
  he_thong_tbkq: true                          # false: BBLM không cho thể hiện sơ đồ hệ thống / ảnh tại TBKQ
  bckq_anh_cm: 7.0                             # cỡ ảnh vị trí BCKQ (7 – 8 cm; mặc định 8)
  bckq_khong_so_do: "(…)"                      # câu nghiêng ngay dưới sơ đồ hệ thống trong BCKQ
  bckq_khong_anh: "- Hình ảnh vị trí lấy mẫu: …"
  vi_sinh:                                     # khi có vị trí lấy mẫu vi sinh khí nén
    lo: 218, lit: 500, blank: VSTN….03
    chi_tieu: [[VN, EN, KQTN, kết quả VN, kết quả EN], …]
    blank_bckq: "- KQTN của mẫu Blank (phiếu {blank}…): … < 1 CFU/đĩa → …"
  tbkq:                                        # hậu xử lý TBKQ (tùy chọn)
    hat_03: true                               # AeroTrak đo từ 0,3 µm: đổi tiêu đề cột 0,1 -> 0,3
    ghi_chu_3_thanh_2: true                    # ghi chú "Không phân loại" (3) -> (2) khi bảng không có (2)
    bia_gon: true                              # shrink_cover_break(compact=True)
    ghi_chu_phuong_phap: true                  # thêm "Phương pháp thực hiện theo ISO 8573-2 và ISO 8573-5" tô vàng
    to_vang: [chuỗi, …]                        # tô vàng cả đoạn chứa chuỗi (VN + EN)
    to_vang_ten_en: true                       # tô vàng tên EN khách hàng ở TBKQ EN
    anh_cm: 7.0                                # cỡ ảnh vị trí TBKQ (7 – 8 cm; mặc định 8)
  tach_chi_tieu:                               # 1 vị trí, mỗi chỉ tiêu một chứng thư (138947, 08/12/2026):
    - {chi_tieu: particles, thiet_bi: [lasair_iii_110_hpd2]}   # theo thứ tự /1, /2…; chi_tieu: particles | dewpoint |
    - {chi_tieu: vi_sinh, thiet_bi: [sas_pinocchio]}           # oil | vi_sinh. Phiếu Excel + BCKQ: 1 bản đủ chỉ tiêu
  chi_vn: true                                 # chỉ dựng TBKQ tiếng Việt (PYC mục 15)
  chung_thu:
    - sym: KN1
      name_vn, name_en
      cert_date: dd/mm/yyyy                    # chỉ ghi vào header phiếu Excel (ngày ban hành TBKQ = ngày dựng)
      anh: !in "…jpg"                          # không có: TBKQ / BCKQ không ảnh
      thiet_bi: [aerotrak_9350_hpd3, cs_dp510, oil_kit, sas_pinocchio]
      phieu: {dewpoint: {...}, dust: {...}, oil: {...}}   # point_data của build_compressed_air_workbook
      anh_diem_suong: [!in a.bmp, !in b.bmp]   # màn hình DP510 -> JPEG (<thư mục>/_optimized), photo_start/end
      excel:                                   # chỉnh phiếu (giữ công thức — AGENTS mục 11)
        thoi_diem: truoc | sau                 # trước / sau khi đọc phiếu vào dossier (mặc định sau)
        bo_anh_duoi: 84                        # bỏ ảnh neo từ dòng này (ảnh DP510 / CS HumCalc khi không đo)
        o: {C4: "…", D4: "=C68", C46: "………"}  # ghi ô (trước khi gạch chéo — không ghi vào vùng gạch chéo;
                                               # null = xóa ô)
        gach_cheo: [C54:J59, …]                # strike_box (khung không đo)
        gach_ngang: [{cot: DFH, tu: 4, den: 8}] # ô đang có giá trị -> "-"
        cho_dau: true                          # chờ KQTN dầu: C47, D47, C48, C49, F9 -> IF(C46/D46 = ………, ………, …)
        h2_xuong_dong: true                    # ô tên vị trí H2 thu chữ (+ xuống dòng)
        anh_vi_tri_200: true                   # ảnh vị trí (neo B17) cao 200pt, không tràn trang
      kiem: {bui: [4 số D4:D7], dung: false, t2: 1.42}   # đối chiếu sau khi Excel tính lại
      he_thong_vn: [...], he_thong_en: [...]   # chuỗi sơ đồ hệ thống
      dau_cho: true                            # chưa có KQTN tổng dầu: kết quả / phân loại ………
      bui_cho: true                            # chưa có số bụi: giữ chỉ tiêu, kết quả / phân loại ………
      bui_ghi_de: [105622, 14383, 5117, 8]     # số bụi theo phiếu người dùng (TBKQ / BCKQ), như t2_ghi_de
      bo_chi_tieu: {particles: thay | rong, dewpoint: …, oil: …}   # chỉ tiêu không đo
      hl_nuoc_nguyen: true                     # hàm lượng nước ghi số nguyên
      t2_ghi_de: -60.42                        # điểm sương quy đổi 7 bar theo phiếu người dùng
      kqtn_vi_tri: "- Dầu hơi: …\\n- Dầu hạt: …"
      kqtn: [{so, ngay, ngay_nhan_mau, ngay_yc}, {cho: MTTN}, …]   # ngay_yc: riêng phiếu (mặc định ngay_yc_kqtn)
      vi_sinh: VSTN….01                        # số phiếu KQTN vi sinh của vị trí (không có: không lấy mẫu)
"""
from __future__ import annotations

import copy
import os
import re
import unicodedata

from Core.Builders.tag_context import PLACEHOLDER

ACCRED_VN = "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004."
ACCRED_EN = "The performance field is accredited to ISO 17020 - VIAS 004."
SHEET = "Tinh_Toan_Khi_Co_Ap_V6"


# ---------------------------------------------------------------------------
# Ảnh
# ---------------------------------------------------------------------------
def jpg(src: str, out_dir: str, max_w: int = 1200) -> str:
    """Ảnh -> JPEG trong thư mục _optimized (ngoại lệ được phép, AGENTS mục 1); ảnh dọc xoay ngang (mục 3)."""
    from PIL import Image, ImageOps
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, re.sub(r"\s+", "_", os.path.splitext(os.path.basename(src))[0].strip()) + ".jpg")
    im = ImageOps.exif_transpose(Image.open(src))
    if im.height > im.width:
        im = im.rotate(90, expand=True)
    if im.width > max_w:
        im = im.resize((max_w, round(im.height * max_w / im.width)), Image.Resampling.LANCZOS)
    im.convert("RGB").save(out, "JPEG", quality=90)
    return out


# ---------------------------------------------------------------------------
# Tiện ích DOCX (chung cho các hồ sơ khí nén — trước đây chép trong từng build_<6 số>.py)
# ---------------------------------------------------------------------------
def _qn(t):
    from docx.oxml.ns import qn
    return qn(t)


def _el(t):
    from docx.oxml import OxmlElement
    return OxmlElement(t)


def ptext(el):
    return unicodedata.normalize("NFC", "".join(t.text or "" for t in el.iter(_qn("w:t"))))


def keep(p_el):
    pPr = p_el.get_or_add_pPr()
    if pPr.find(_qn("w:keepNext")) is None:
        pPr.insert(0, _el("w:keepNext"))


def keep_rows(rows):
    for tr in rows:
        for p_el in tr.iter(_qn("w:p")):
            keep(p_el)


def is_note_table(el) -> bool:
    return el is not None and el.tag == _qn("w:tbl") and ptext(el).strip().startswith(("Ghi chú", "Note"))


def set_text(p_el, text: str, superscript_tail: str = ""):
    """Đặt lại chữ của đoạn, giữ định dạng run đầu; `superscript_tail` in chỉ số trên (vd '(1)')."""
    runs = p_el.findall(_qn("w:r"))
    proto = copy.deepcopy(runs[0])
    for r in runs:
        p_el.remove(r)
    for ch in [c for c in p_el if c.tag != _qn("w:pPr")]:
        p_el.remove(ch)

    def run(txt, sup=False):
        r = copy.deepcopy(proto)
        for c in [c for c in r if c.tag != _qn("w:rPr")]:
            r.remove(c)
        rpr = r.find(_qn("w:rPr"))
        if rpr is None:
            rpr = _el("w:rPr")
            r.insert(0, rpr)
        for va in rpr.findall(_qn("w:vertAlign")):
            rpr.remove(va)
        if sup:
            va = _el("w:vertAlign")
            va.set(_qn("w:val"), "superscript")
            rpr.append(va)
        t = _el("w:t")
        t.set(_qn("xml:space"), "preserve")
        t.text = txt
        r.append(t)
        p_el.append(r)
    run(text)
    if superscript_tail:
        run(superscript_tail, True)


def set_cell(tc, text: str, superscript_tail: str = ""):
    ps = tc.findall(_qn("w:p"))
    base = next((p for p in ps if p.findall(_qn("w:r"))), ps[0])
    for p in ps:
        if p is not base:
            tc.remove(p)
    set_text(base, text, superscript_tail)


def vmerge(tc, restart: bool):
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(_qn("w:vMerge")):
        tcPr.remove(old)
    vm = _el("w:vMerge")
    if restart:
        vm.set(_qn("w:val"), "restart")
    tcPr.append(vm)


def note_rows(proto, lines):
    """Bảng 'Ghi chú' chép từ bảng mẫu: dòng tiêu đề + mỗi ghi chú một dòng (marker | nội dung)."""
    el = copy.deepcopy(proto)
    rows = el.findall(_qn("w:tr"))
    item = rows[-1]
    for r in rows[1:]:
        el.remove(r)
    for marker, text in lines:
        tr = copy.deepcopy(item)
        el.append(tr)
        tcs = tr.findall(_qn("w:tc"))
        set_cell(tcs[0], marker)
        set_cell(tcs[1], text)
    return el


def prev_text_p(el):
    prev = el.getprevious()
    while prev is not None and not (prev.tag == _qn("w:p") and ptext(prev).strip()):
        prev = prev.getprevious()
    return prev


def replace_in_paragraphs(root, mapping: dict) -> int:
    """Thay chuỗi trong từng đoạn (kể cả khi chuỗi vắt qua nhiều run)."""
    n = 0
    for p in root.iter(_qn("w:p")):
        ts = list(p.iter(_qn("w:t")))
        txt = "".join(t.text or "" for t in ts)
        if not any(a in txt for a in mapping):
            continue
        for a, b in mapping.items():
            while a in txt:
                start = txt.index(a)
                pos, first = 0, None
                for t in ts:
                    L_ = len(t.text or "")
                    if pos + L_ > start:
                        first = t
                        break
                    pos += L_
                new = txt.replace(a, b, 1)
                before = sum(len(t.text or "") for t in ts[:ts.index(first)])
                first.text = new[before:]
                first.set(_qn("xml:space"), "preserve")
                for t in ts[ts.index(first) + 1:]:
                    t.text = ""
                txt = new
                n += 1
    return n


def _yellow(r):
    rpr = r.find(_qn("w:rPr"))
    if rpr is None:
        rpr = _el("w:rPr")
        r.insert(0, rpr)
    if rpr.find(_qn("w:highlight")) is None:
        h = _el("w:highlight")
        h.set(_qn("w:val"), "yellow")
        rpr.append(h)


def highlight_placeholders(doc):
    for r in list(doc.element.body.iter(_qn("w:r"))):
        if any(PLACEHOLDER in (t.text or "") for t in r.findall(_qn("w:t"))):
            _yellow(r)


def highlight_text(doc, needles) -> int:
    """Tô vàng cả đoạn chứa một trong các chuỗi `needles` (thân văn bản + bảng) — điểm người dùng muốn xem lại."""
    n = 0
    for p in doc.element.body.iter(_qn("w:p")):
        if not any(x in ptext(p) for x in needles):
            continue
        for r in p.iter(_qn("w:r")):
            if r.findall(_qn("w:t")):
                _yellow(r)
        n += 1
    return n


def untab_location_count(doc):
    """Câu 'Số lượng vị trí … theo chỉ định của <KH>	: 01 vị trí': tên khách dài xuống dòng thì tab đẩy ': 01 …'
    ra xa (căn đều) -> bỏ tab, ghi liền '<KH>: 01 vị trí' (151502 EN, 08/12/2026)."""
    for p in doc.paragraphs:
        t = p.text
        if t.startswith(("Số lượng vị trí thực hiện", "The number of performance locations")) and "	:" in t:
            for tab in list(p._p.iter(_qn("w:tab"))):
                if tab.getparent().tag == _qn("w:r"):
                    tab.getparent().remove(tab)


def fix_cover_lists(doc):
    """Thiết bị / Căn cứ (Table 0): bỏ numPr (tránh '- - '), thụt 0 (AGENTS mục 14)."""
    for row in doc.tables[0].rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                if not p.text.lstrip().startswith("- "):
                    continue
                pPr = p._p.get_or_add_pPr()
                for el in pPr.findall(_qn("w:numPr")) + pPr.findall(_qn("w:ind")):
                    pPr.remove(el)
                ind = _el("w:ind")
                ind.set(_qn("w:left"), "0")
                ind.set(_qn("w:hanging"), "0")
                pPr.append(ind)


def keep_headings_with_tables(doc):
    for el in list(doc.element.body.iterchildren(_qn("w:tbl"))):
        prev = el.getprevious()
        if prev is not None and prev.tag == _qn("w:p") and ptext(prev).strip():
            keep(prev)
            rows = el.findall(_qn("w:tr"))
            keep_rows(rows[:min(5, len(rows) - 1)])
            # tiêu đề cấp trên ngay trước ("9.2. Kết quả giám định" + đoạn trống + "9.2.1 …") đi liền bảng — không rớt
            # lẻ cuối trang (146038, 07/12/2026); dừng ở đoạn có ảnh / đoạn dài (thân văn bản)
            p = prev.getprevious()
            for _ in range(3):
                if p is None or p.tag != _qn("w:p") or p.find(".//" + _qn("w:drawing")) is not None \
                        or len(ptext(p).strip()) > 60:
                    break
                keep(p)
                p = p.getprevious()


def superscript_note_marks(doc):
    from docx.text.run import Run
    for tbl in doc.element.body.iterchildren(_qn("w:tbl")):
        if not is_note_table(tbl):
            continue
        for r_el in list(tbl.iter(_qn("w:r"))):
            ts = r_el.findall(_qn("w:t"))
            m = re.match(r"^\s*(\(\d\))(.*)$", ts[0].text or "") if len(ts) == 1 else None
            if not m:
                continue
            run = Run(r_el, None)
            if run.font.superscript:
                continue
            if m.group(2):
                rest = copy.deepcopy(r_el)
                r_el.addnext(rest)
                Run(rest, None).text = m.group(2)
            run.text = m.group(1)
            run.font.superscript = True


def italic_para(p_el):
    for r in p_el.findall(_qn("w:r")):
        rpr = r.find(_qn("w:rPr"))
        if rpr is None:
            rpr = _el("w:rPr")
            r.insert(0, rpr)
        rpr.append(_el("w:i"))


# ---------------------------------------------------------------------------
# Phiếu tính toán (ThucHien) — template TinhToanKhiNen, giữ công thức (AGENTS mục 11)
# ---------------------------------------------------------------------------
def build_workbook(cfg: dict, t: dict, input_dir: str) -> str:
    from Core.Tools.khinen_calc import build_compressed_air_workbook
    from datetime import date
    pd = copy.deepcopy(t.get("phieu") or {})
    if "dewpoint" in pd and t.get("anh_diem_suong"):
        a, b = t["anh_diem_suong"]
        out = cfg.get("diem_suong_toi_uu") or os.path.join(os.path.dirname(a), "_optimized")
        pd["dewpoint"]["photo_start"] = jpg(a, out)
        pd["dewpoint"]["photo_end"] = jpg(b, out)
    point_data = {"code": cfg["code"], "point_label": t["sym"],
                  "cert_date": t.get("cert_date") or date.today().strftime("%d/%m/%Y"),
                  "location_name": t["name_vn"], "location_symbol": t["sym"]}
    if t.get("anh"):
        point_data["location_photo"] = jpg(t["anh"], cfg["anh_toi_uu"])
    point_data.update(pd)
    path = os.path.join(input_dir, "ThucHien", f"{cfg['code']} - {t['sym']} - TinhToanKhiNen.xlsx")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    build_compressed_air_workbook(point_data, path)
    return path


def prepare_workbook(path: str, t: dict):
    """Chỉnh phiếu theo khóa ``excel`` của vị trí, lưu, tính lại bằng Excel COM, đối chiếu số (khóa ``kiem``)."""
    import openpyxl
    from openpyxl.styles import Alignment
    from Core.Tools.excel_borders import thin_outside_borders, strike_box
    x = t.get("excel") or {}
    wb = openpyxl.load_workbook(path)
    ws = wb[SHEET]
    if x.get("bo_anh_duoi"):
        ws._images = [im for im in ws._images if im.anchor._from.row < int(x["bo_anh_duoi"])]
    for ref, v in (x.get("o") or {}).items():
        ws[ref].value = v
    for rng in x.get("gach_cheo") or []:
        strike_box(ws, rng)
    for g in x.get("gach_ngang") or []:       # ô tổng hợp đang có giá trị -> "-" (chỉ tiêu không đo)
        for r in range(int(g["tu"]), int(g["den"]) + 1):
            for c in g["cot"]:
                if ws[f"{c}{r}"].value not in (None, ""):
                    ws[f"{c}{r}"].value = "-"
    if x.get("cho_dau"):
        wait = f'OR(C46="{PLACEHOLDER}",D46="{PLACEHOLDER}")'
        for ref in ("C47", "D47", "C48", "C49", "F9"):
            f = str(ws[ref].value or "")
            if f.startswith("="):
                ws[ref].value = f'=IF({wait},"{PLACEHOLDER}",{f[1:]})'
    if "h2_xuong_dong" in x:
        a = ws["H2"].alignment
        kw = {"wrap_text": True} if x["h2_xuong_dong"] else {}
        ws["H2"].alignment = Alignment(horizontal=a.horizontal, vertical=a.vertical, shrink_to_fit=True, **kw)
    if x.get("anh_vi_tri_200"):
        from openpyxl.utils.units import pixels_to_EMU
        for im in ws._images:      # ảnh vị trí (neo B17): cao 200pt, nằm trong dòng 17–29 (không tràn 2 trang)
            if im.anchor._from.row == 16:
                h_px = round(200 * 4 / 3)
                im.width, im.height = round(im.width * h_px / im.height), h_px
                if getattr(im.anchor, "ext", None) is not None:
                    im.anchor.ext.width, im.anchor.ext.height = pixels_to_EMU(im.width), pixels_to_EMU(im.height)
    if "DiemSuong" in wb.sheetnames:
        wb["DiemSuong"].sheet_state = "hidden"
    thin_outside_borders(wb)
    wb.save(path)
    wb.close()
    k = t.get("kiem") or {}
    try:
        import win32com.client
    except ImportError as e:
        print(f"[khinen] Excel COM warning: {e}")
        return
    from Core.Exporters.pdf_exporter import avoid_label_printer
    avoid_label_printer()      # Excel lưu khổ giấy theo máy in mặc định: máy in tem HPRT -> phiếu ra khổ tem
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wbx = xl.Workbooks.Open(os.path.abspath(path))
        xl.CalculateFull()
        s = wbx.Worksheets(SHEET)
        got = [s.Range(a).Value for a in ("D4", "D5", "D6", "D7")]
        t2 = s.Range("G87").Value
        wbx.Save()
        wbx.Close()
    finally:
        xl.Quit()
    sym = t["sym"]
    if k.get("bui"):
        if [round(v) for v in got] != list(k["bui"]):
            msg = f"[Data Mismatch] bụi {sym}: phiếu {got} khác số đối chiếu {k['bui']}"
            if k.get("dung"):
                raise SystemExit(f"[FATAL] {msg}")
            print(f"[WARNING] {msg}")
        else:
            print(f"[khinen] phiếu {sym}: bụi {got} = số đối chiếu")
    if k.get("t2") is not None and t2 is not None and abs(round(t2, 2) - k["t2"]) > 0.01:
        print(f"[WARNING] [Data Mismatch] điểm sương 7 bar {sym}: code {t2:.2f}, phiếu người dùng {k['t2']}")


# ---------------------------------------------------------------------------
# Dossier
# ---------------------------------------------------------------------------
def kqtn_entry(k: dict, ngay_yc: str) -> dict:
    from Core.Tools.kqtn_late import tre_han_text
    if k.get("cho"):
        return {"so": f"{k['cho']}{PLACEHOLDER}", "ngay": PLACEHOLDER, "ngay_gui": PLACEHOLDER,
                "ngay_nhan": PLACEHOLDER, "ngay_yc": ngay_yc, "tre_han": PLACEHOLDER}
    return {"so": k["so"], "ngay": k["ngay"], "ngay_gui": k["ngay_nhan_mau"], "ngay_nhan": k["ngay"],
            "ngay_yc": ngay_yc,
            # phiếu chưa ký (ngày KQTN ………): chưa xét trễ hạn
            "tre_han": (PLACEHOLDER if PLACEHOLDER in f"{k['ngay']}{ngay_yc}"
                        else tre_han_text(k["ngay"], k["ngay_nhan_mau"], ngay_yc, PLACEHOLDER))}


def make_dossier(cfg: dict, t: dict, xlsx: str, sub_no, input_dir: str):
    from datetime import date
    from Core.Models import ClientInfo, PersonnelInfo
    from Core.Tools.khinen_calc import create_dossier_from_compressed_air_workbooks
    from Core.Tools.equipment_names import eq
    sample = cfg["sample_date"]
    kw = {"sub_no": sub_no} if sub_no else {}
    client = ClientInfo(**cfg["client"])
    d = create_dossier_from_compressed_air_workbooks(
        [xlsx], code=cfg["code"], cert_date=t.get("cert_date") or date.today().strftime("%d/%m/%Y"),
        sample_date=sample, sample_time_vn=cfg.get("thoi_gian_vn") or f"Ngày {sample} từ {cfg['start']} đến {cfg['end']}",
        sample_time_en=f"From {sample}", client=client, personnel=PersonnelInfo(executor=cfg["executor"]),
        equipments=[eq(c) for c in t.get("thiet_bi") or []],
        scope_vn=cfg.get("scope_vn", "Lấy mẫu/ phân tích chất lượng khí nén"),
        scope_en=cfg.get("scope_en", "Sampling/ analyzing compressed air quality"),
        standards_vn="ISO 8573-1:2010", standards_en="ISO 8573-1:2010",
        basis_vn="ISO 8573-1:2010", basis_en="ISO 8573-1:2010", **kw,
    )
    d.reg_date = cfg["reg_date"]
    if cfg.get("ngay_hien_truong"):          # nhiều ngày hiện trường -> "Từ ngày d1 và d2" (AGENTS mục 2)
        d.inspection_dates = list(cfg["ngay_hien_truong"])
    d.procedure_vn = d.procedure_en = cfg.get("procedure", "QUATEST 3 3030:2025, N2.TC.KN.01")   # BBLM mục 8
    d.location_desc_vn, d.location_desc_en = cfg["location_vn"], cfg["location_en"]
    loc = d.locations[0]
    loc.name_vn, loc.name_en = t["name_vn"], t["name_en"]
    d.photos = [{"path": jpg(t["anh"], cfg["anh_toi_uu"]), "caption_vn": "", "caption_en": ""}] if t.get("anh") else []
    rd = d.results_data
    if (cfg.get("tbkq") or {}).get("hat_03"):   # AeroTrak từ 0,3 µm -> nhãn dải 0,3 – 0,5 µm ở bảng Đánh giá BCKQ
        rd["hat_03"] = True
    if cfg.get("bckq_anh_cm"):        # ảnh vị trí BCKQ trong khung 7 – 8 cm — thu để bỏ [Page Blank] trang 1
        rd["photo_single_width_cm"] = float(cfg["bckq_anh_cm"])
    rd["system_status_vn"], rd["factory_status_vn"] = "Đang hoạt động", "Đang hoạt động sản xuất"   # BBLM mục 9
    rd["system_status_en"], rd["factory_status_en"] = "In operation", "In operation"
    if t.get("he_thong_vn"):
        rd["system_chain_vn"] = t["he_thong_vn"]
    if t.get("he_thong_en"):
        rd["system_chain_en"] = t["he_thong_en"]
    for key, how in (t.get("bo_chi_tieu") or {}).items():
        if how == "thay":
            rd[key] = {"rows": []}
        else:
            rd[key]["rows"] = []
    if t.get("hl_nuoc_nguyen"):
        for r in rd["dewpoint"]["rows"]:      # hàm lượng nước ghi số nguyên (như 133266)
            r["values"][4] = str(round(float(r["values"][4].replace(",", "."))))
    if t.get("t2_ghi_de") is not None:
        t2 = f"{float(t['t2_ghi_de']):.1f}".replace(".", ",")
        for r in rd["dewpoint"]["rows"]:
            if r["values"][3] != t2:
                print(f"[WARNING] [Data Mismatch] điểm sương 7 bar: code {r['values'][3]}, phiếu người dùng {t2} "
                      f"-> dùng {t2}")
                r["values"][3] = t2
    if t.get("bui_ghi_de"):                   # số bụi theo phiếu người dùng [0,1(0,3)–0,5; 0,5–1; 1–5; > 5]
        b = [int(v) for v in t["bui_ghi_de"]]
        sp = lambda v: f"{v:,}".replace(",", " ")
        for r in rd["particles"]["rows"]:
            old_v = list(r["values"][:3])
            r["values"][:3] = [sp(v) for v in b[:3]]
            r["d_gt_50"] = b[3]
            if old_v != r["values"][:3]:
                print(f"[WARNING] [Data Mismatch] bụi {t['sym']}: code {old_v}, phiếu người dùng {r['values'][:3]} "
                      f"-> dùng số phiếu")
        for pp in rd.get("parsed_points") or []:
            (pp.get("particles") or {})["d_gt_05_total"] = sum(b[1:])
    if t.get("bui_cho"):                      # chưa có số bụi: giữ chỉ tiêu, ô kết quả ……… (tô vàng)
        for r in rd["particles"]["rows"]:
            r["values"] = [PLACEHOLDER] * 4
            r["d_gt_50"], r["class_vi"], r["class_en"] = PLACEHOLDER, PLACEHOLDER, PLACEHOLDER
        for pp in rd.get("parsed_points") or []:
            (pp.get("particles") or {})["d_gt_05_total"] = PLACEHOLDER
    if t.get("dau_cho"):
        for r in rd["oil"]["rows"]:
            r["val"], r["class"] = PLACEHOLDER, PLACEHOLDER
    if t.get("kqtn_vi_tri"):
        rd["kqtn_by_location"] = {t["sym"]: t["kqtn_vi_tri"]}
    if "kqtn" in t:
        rd["kqtn"] = [kqtn_entry(k, k.get("ngay_yc") or cfg["ngay_yc_kqtn"]) for k in t["kqtn"] or []]
    rd["bckq_label"] = "khi nen"
    d.input_dir, d.output_dir, d.network_dir = input_dir, "", ""
    d.thuchien_dir = os.path.join(input_dir, "ThucHien")
    d.tbkq_dir = os.path.join(input_dir, "TBKQ")
    d.edoc_dir = os.path.join(d.tbkq_dir, "Edoc")
    d.pdf_dir = os.path.join(input_dir, "pdf")
    return d


# ---------------------------------------------------------------------------
# TBKQ
# ---------------------------------------------------------------------------
def drop_system_and_photo(doc, is_en):
    """BBLM: không thể hiện sơ đồ hệ thống khí nén, không chụp hình -> bỏ đoạn mô tả hệ thống (+ chuỗi) và mục ảnh."""
    body = doc.element.body
    keys = ("Description of compressed air system", "Diagram of compressed air system") if is_en else \
        ("Mô tả hệ thống khí nén", "Sơ đồ hệ thống khí nén")
    for p in list(body.iterchildren(_qn("w:p"))):
        if ptext(p).strip().startswith(keys):
            nxt = p.getnext()
            body.remove(p)
            if nxt is not None and nxt.tag == _qn("w:p") and PLACEHOLDER in ptext(nxt):
                body.remove(nxt)


def _micro_columns(tbl, sym, rows, is_en, total):
    """Bảng vi sinh xếp theo CỘT như bản người dùng (138947, người dùng 09/12/2026 "vi sinh 3 cột"):
    hàng 1 'Vị trí thực hiện' | 'Số khuẩn lạc trong khí nén, CFU/m³' (gộp ngang); hàng 2 tên từng chỉ tiêu; hàng 3 kết quả."""
    n = len(rows)
    trs = tbl.findall(_qn("w:tr"))
    hdr, data = trs[0], trs[1]
    name_row = copy.deepcopy(hdr)
    h_tcs, n_tcs, d_tcs = hdr.findall(_qn("w:tc")), name_row.findall(_qn("w:tc")), data.findall(_qn("w:tc"))
    widths = [round(total * 0.22)] + [round(total * 0.78 / n)] * n

    def width(tc, w, span=1):
        tcPr = tc.get_or_add_tcPr()
        tcW = tcPr.find(_qn("w:tcW"))
        if tcW is not None:
            tcW.set(_qn("w:w"), str(w))
            tcW.set(_qn("w:type"), "dxa")
        for old in tcPr.findall(_qn("w:gridSpan")):
            tcPr.remove(old)
        if span > 1:
            gs = _el("w:gridSpan")
            gs.set(_qn("w:val"), str(span))
            tcPr.insert(1 if tcW is not None else 0, gs)
    # hàng 1: Vị trí (gộp dọc 2 hàng) | tiêu đề chung gộp ngang n cột
    vmerge(h_tcs[0], restart=True)
    width(h_tcs[0], widths[0])
    h_tcs[1].getparent().remove(h_tcs[2])
    set_cell(h_tcs[1], "Colony-forming units in compressed air, CFU/m³ " if is_en else
             "Số khuẩn lạc trong khí nén, CFU/m³ ", "(1)")
    width(h_tcs[1], sum(widths[1:]), span=n)
    # hàng 2: ô gộp dọc | tên từng chỉ tiêu
    set_cell(n_tcs[0], "")
    vmerge(n_tcs[0], restart=False)
    width(n_tcs[0], widths[0])
    proto_name = n_tcs[1]
    name_row.remove(n_tcs[2])
    for i, (vn, en, *_r) in enumerate(rows):
        tc = proto_name if i == 0 else copy.deepcopy(proto_name)
        if i:
            name_row.append(tc)
        set_cell(tc, en if is_en else vn)
        width(tc, widths[1 + i])
    hdr.addnext(name_row)
    # hàng 3: ký hiệu | kết quả từng chỉ tiêu
    tcPr0 = d_tcs[0].get_or_add_tcPr()
    for old in tcPr0.findall(_qn("w:vMerge")):
        tcPr0.remove(old)
    set_cell(d_tcs[0], sym)
    width(d_tcs[0], widths[0])
    proto_val = d_tcs[2]
    data.remove(d_tcs[1])
    for i, (_vn, _en, _kq, val_vn, val_en) in enumerate(rows):
        tc = proto_val if i == 0 else copy.deepcopy(proto_val)
        if i:
            data.append(tc)
        set_cell(tc, val_en if is_en else val_vn)
        width(tc, widths[1 + i])
    for tr in trs[2:]:
        tbl.remove(tr)
    grid = tbl.find(_qn("w:tblGrid"))
    for g in grid.findall(_qn("w:gridCol")):
        grid.remove(g)
    for w in widths:
        g = _el("w:gridCol")
        g.set(_qn("w:w"), str(w))
        grid.append(g)
    keep_rows(tbl.findall(_qn("w:tr")))


def add_micro(doc, is_en, sym, rows, cot=False):
    """Mục vi sinh khí nén (template chưa có): chép tiêu đề + bảng + Ghi chú của mục tổng dầu.
    `cot=True` (cfg vi_sinh.cot): mỗi chỉ tiêu một cột như bản người dùng (138947)."""
    body = doc.element.body
    # dòng chỉ tiêu cuối ô 9.1 (bụi; không đo bụi thì điểm sương / tổng dầu — 155140 KN1, 16/12/2026)
    lasts = (["Concentration of particle sizes (0.1-5.0) µm.", "Pressure dew point.", "Total oil content."] if is_en else
             ["Nồng độ hạt bụi có kích thước (0,1-5,0) µm.", "Nhiệt độ điểm sương.", "Hàm lượng tổng dầu."])
    for p in list(body.iter(_qn("w:p"))):
        last_param = ptext(p).strip()
        if last_param in lasts:
            set_text(p, last_param[:-1] + ";")
            extra = copy.deepcopy(p)
            p.addnext(extra)
            set_text(extra, "Microbial contamination." if is_en else "Độ nhiễm bẩn vi sinh vật.")
    tbls = list(body.iterchildren(_qn("w:tbl")))
    oil = next(t for t in tbls if ("Total oil content, mg/m" if is_en else "Hàm lượng tổng dầu, mg/m") in ptext(t))
    oil_head = prev_text_p(oil)
    between, nxt = [], oil.getnext()
    while nxt is not None and not is_note_table(nxt):
        between.append(nxt)
        nxt = nxt.getnext()
    oil_note = nxt
    last_note = [t for t in tbls if is_note_table(t)][-1]
    after_note, nxt = [], oil_note.getnext()
    while nxt is not None and nxt.tag == _qn("w:p") and not ptext(nxt).strip():
        after_note.append(nxt)
        nxt = nxt.getnext()

    anchor = last_note

    def put(el):
        nonlocal anchor
        anchor.addnext(el)
        anchor = el
        return el
    for g in after_note:
        put(copy.deepcopy(g))
    head = put(copy.deepcopy(oil_head))
    head_txt = ptext(oil_head).strip()
    m = re.match(r"^(9\.2\.)(\d)\s", head_txt)
    title = "Microbial contamination" if is_en else "Nhiễm bẩn vi sinh vật"
    if m:   # EN đánh số cứng: số kế tiếp sau mục cuối
        heads = [re.match(r"^9\.2\.(\d)\s", ptext(p).strip()) for p in body.iterchildren(_qn("w:p"))]
        n = max(int(h.group(1)) for h in heads if h) + 1
        title = f"9.2.{n} {title}"
    set_text(head, title)
    keep(head)
    tbl = put(copy.deepcopy(oil))
    trs = tbl.findall(_qn("w:tr"))
    data_proto = trs[1]
    for r in trs[2:]:
        tbl.remove(r)
    tcs = trs[0].findall(_qn("w:tc"))
    set_cell(tcs[0], "Location" if is_en else "Vị trí thực hiện")
    set_cell(tcs[1], "Parameter" if is_en else "Chỉ tiêu")
    set_cell(tcs[2], "Colony-forming units in compressed air, CFU/m³ " if is_en else
             "Số khuẩn lạc trong khí nén, CFU/m³ ", "(1)")
    for i, (vn, en, _kq, val_vn, val_en) in enumerate(rows):
        tr = data_proto if i == 0 else copy.deepcopy(data_proto)
        if i:
            tbl.append(tr)
        tcs = tr.findall(_qn("w:tc"))
        set_cell(tcs[0], sym if i == 0 else "")
        vmerge(tcs[0], restart=(i == 0))
        set_cell(tcs[1], en if is_en else vn)
        set_cell(tcs[2], val_en if is_en else val_vn)
    keep_rows(tbl.findall(_qn("w:tr")))
    grid = tbl.find(_qn("w:tblGrid")).findall(_qn("w:gridCol"))
    total = sum(int(g.get(_qn("w:w"))) for g in grid)
    widths = [round(total * w) for w in (0.18, 0.34, 0.48)]
    for g, w in zip(grid, widths):
        g.set(_qn("w:w"), str(w))
    for tr in tbl.findall(_qn("w:tr")):
        for tc, w in zip(tr.findall(_qn("w:tc")), widths):
            tcW = tc.get_or_add_tcPr().find(_qn("w:tcW"))
            if tcW is not None:
                tcW.set(_qn("w:w"), str(w))
                tcW.set(_qn("w:type"), "dxa")
    if cot:
        _micro_columns(tbl, sym, rows, is_en, total)
    for g in between:
        put(copy.deepcopy(g))
    lines = [
        ("(1) …", "Result converted to reference conditions of absolute pressure of 1 bar and temperature of 20 °C "
                  "according to ISO 8573-7:2003." if is_en else
                  "Kết quả quy về điều kiện áp suất tuyệt đối 1 bar, nhiệt độ 20 °C theo ISO 8573-7:2003."),
        ("●", "The result is expressed as “No indication” when no target organism is detected in the sampled "
              "compressed air." if is_en else
              "Kết quả được biểu thị “Không có chỉ thị” khi không phát hiện vi sinh vật mục tiêu trong khí nén được lấy mẫu."),
    ]
    accred = ACCRED_EN if is_en else ACCRED_VN    # cùng vị trí như bảng Ghi chú mục tổng dầu của template
    oil_rows = [ptext(tr) for tr in oil_note.findall(_qn("w:tr"))[1:]]
    acc_first = bool(oil_rows) and "VIAS" in oil_rows[0]
    lines = ([("●", accred)] + lines) if acc_first else (lines + [("●", accred)])
    note = put(note_rows(oil_note, lines))
    keep_rows(note.findall(_qn("w:tr"))[:-1])


def drop_oil_section(doc, is_en):
    """Chứng thư chỉ vi sinh (tach_chi_tieu): add_micro chép khung từ mục tổng dầu -> xong thì bỏ mục tổng dầu
    (tiêu đề, bảng, đoạn giữa, bảng Ghi chú) và dòng 'Hàm lượng tổng dầu' ở bảng 9.1."""
    body = doc.element.body
    tbls = list(body.iterchildren(_qn("w:tbl")))
    oil = next(t for t in tbls if ("Total oil content, mg/m" if is_en else "Hàm lượng tổng dầu, mg/m") in ptext(t))
    head = prev_text_p(oil)
    rm, nxt = [head, oil], oil.getnext()
    while nxt is not None and not is_note_table(nxt):
        rm.append(nxt)
        nxt = nxt.getnext()
    rm.append(nxt)
    nxt = nxt.getnext()
    while nxt is not None and nxt.tag == _qn("w:p") and not ptext(nxt).strip():
        rm.append(nxt)
        nxt = nxt.getnext()
    el = head.getprevious()      # đoạn trống trước tiêu đề mục tổng dầu
    while el is not None and el.tag == _qn("w:p") and not ptext(el).strip():
        rm.append(el)
        el = el.getprevious()
    for el in rm:
        if el is not None and el.getparent() is not None:
            el.getparent().remove(el)
    micro = "Microbial contamination." if is_en else "Độ nhiễm bẩn vi sinh vật."
    has_micro = any(ptext(p).strip() == micro for p in body.iter(_qn("w:p")))
    for p in list(body.iter(_qn("w:p"))):
        t = ptext(p).strip()
        if t.startswith(("Total oil content", "Hàm lượng tổng dầu")) and len(t) < 40:
            if has_micro and len(p.getparent().findall(_qn("w:p"))) > 1:
                p.getparent().remove(p)
            else:                    # ô chỉ còn dòng này (ô Word phải có ít nhất 1 đoạn) -> đổi thành dòng vi sinh
                set_text(p, micro)
                has_micro = True


TACH_PP = {"particles": ("ISO 8573-4", "ISO 8573-4"), "dewpoint": ("ISO 8573-3", "ISO 8573-3"),
           "oil": ("ISO 8573-2 và ISO 8573-5", "ISO 8573-2 and ISO 8573-5"), "vi_sinh": ("ISO 8573-7", "ISO 8573-7")}


def tach_tidy(doc, is_en, part):
    """Chứng thư 1 chỉ tiêu (tach_chi_tieu, theo form người dùng 138947): ô chỉ tiêu 9.1 một dòng không gạch đầu dòng;
    mục 9.2 chỉ một tiểu mục -> bỏ số '9.2.1 '; thêm ghi chú phương pháp trước câu công nhận."""
    body = doc.element.body

    def unnumber(p):
        ppr = p.find(_qn("w:pPr"))
        num = ppr.find(_qn("w:numPr")) if ppr is not None else None
        if num is None:
            return False
        ppr.remove(num)
        ind = ppr.find(_qn("w:ind"))
        if ind is None:
            ind = _el("w:ind")
            ppr.append(ind)
        for a in list(ind.attrib):
            del ind.attrib[a]
        ind.set(_qn("w:left"), "0")
        ind.set(_qn("w:firstLine"), "0")
        return True
    for p in list(body.iter(_qn("w:p"))):       # gạch đầu dòng tự động của ô chỉ tiêu 9.1 (chỉ 1 dòng)
        t = ptext(p).strip()
        cell = p.getparent()
        if t.endswith(".") and len(t) < 70 and cell.tag == _qn("w:tc") \
                and len([q for q in cell.findall(_qn("w:p")) if ptext(q).strip()]) == 1:
            unnumber(p)
    # tiểu mục 9.2.x (đánh số tự động mức 3) chỉ có một -> bỏ số
    subs = [p for p in body.iterchildren(_qn("w:p")) if ptext(p).strip()
            and (p.find(".//" + _qn("w:numPr") + "/" + _qn("w:ilvl")) is not None
                 and p.find(".//" + _qn("w:numPr") + "/" + _qn("w:ilvl")).get(_qn("w:val")) == "2")]
    heads = [p for p in body.iterchildren(_qn("w:p")) if re.match(r"^9\.2\.\d\s", ptext(p).strip())]
    if len(subs) == 1 and not heads:
        unnumber(subs[0])
    elif len(heads) == 1 and not subs:
        set_text(heads[0], re.sub(r"^9\.2\.\d\s+", "", ptext(heads[0]).strip()))
    vn, en = TACH_PP[part]
    add_method_note(doc, is_en, f"The method is performed according to {en}." if is_en else
                    f"Phương pháp thực hiện theo {vn}.", yellow=False)


def aerotrak_band_headers(doc):
    """AeroTrak đo từ 0,3 µm -> tiêu đề cột '0,1 µm < d ≤ 0,5 µm' đổi thành 0,3 µm (như build_137035)."""
    n = 0
    for p in doc.element.body.iter(_qn("w:p")):
        runs = list(p.iter(_qn("w:t")))
        txt = "".join(t.text or "" for t in runs)
        if ("d ≤ 0,5" in txt or "d ≤ 0.5" in txt) and ("0,1" in txt or "0.1" in txt) and len(txt) < 60:
            for t in runs:
                if t.text and ("0,1" in t.text or "0.1" in t.text):
                    t.text = t.text.replace("0,1", "0,3").replace("0.1", "0.3")
                    n += 1
                    break
    n += replace_in_paragraphs(doc.element.body, {"(0,1-5,0) µm": "(0,3-5,0) µm", "(0.1-5.0) µm": "(0.3-5.0) µm"})
    return n


def renumber_note3(doc):
    """Ghi chú 'Không phân loại' của template mang số (3); bảng không có (2) -> đổi (3) thành (2)."""
    body = doc.element.body
    if any("(2)" in ptext(p) for p in body.iter(_qn("w:p"))):
        return
    replace_in_paragraphs(body, {"(3)": "(2)"})


def add_method_note(doc, is_en, text=None, yellow=True):
    """Ghi chú phương pháp (bản nháp người dùng 136248) thêm vào bảng Ghi chú tổng dầu, ngay trước câu công nhận;
    tô vàng (người dùng 16/11/2026 "highlight vàng giúp tôi"). ``text``: câu riêng (tach_chi_tieu, theo form người dùng
    138947 — không tô vàng)."""
    text = text or ("The method is performed according to ISO 8573-2 and ISO 8573-5." if is_en else
                    "Phương pháp thực hiện theo ISO 8573-2 và ISO 8573-5.")
    for tbl in doc.element.body.iterchildren(_qn("w:tbl")):
        if not is_note_table(tbl):
            continue
        rows = tbl.findall(_qn("w:tr"))
        acc = next((tr for tr in rows if "VIAS" in ptext(tr)), None)
        if acc is None:
            continue
        tr = copy.deepcopy(acc)
        acc.addprevious(tr)
        set_cell(tr.findall(_qn("w:tc"))[1], text)
        for r in (tr.findall(_qn("w:tc"))[1].iter(_qn("w:r")) if yellow else []):
            rpr = r.find(_qn("w:rPr"))
            if rpr is None:
                rpr = _el("w:rPr")
                r.insert(0, rpr)
            h = _el("w:highlight")
            h.set(_qn("w:val"), "yellow")
            rpr.append(h)
        return


def build_tbkq(cfg: dict, t: dict, d, is_en: bool, multi: bool) -> str:
    from docx import Document
    from Core.Builders.handlers.compressed_air import CompressedAirHandler
    from Core.Builders.tag_context import style_note_tables, shrink_cover_break
    op = cfg.get("tbkq") or {}
    rd = d.results_data
    show_system = cfg.get("he_thong_tbkq", True)
    chain = None if show_system else rd.pop("system_chain_vn", None)   # chỉ BCKQ có sơ đồ hệ thống
    if op.get("anh_cm"):            # ảnh vị trí trong khung 7 – 8 cm (AGENTS mục 3) — thu để bỏ [Page Blank]
        rd["photo_single_width_cm"] = float(op["anh_cm"])
    try:
        src = CompressedAirHandler(d).build_tbkq(is_en=is_en)
    finally:
        if chain:
            rd["system_chain_vn"] = chain
    doc = Document(src)
    if not show_system:
        drop_system_and_photo(doc, is_en)
    if t.get("vi_sinh"):
        add_micro(doc, is_en, t["sym"], cfg["vi_sinh"]["chi_tieu"], cot=bool(cfg["vi_sinh"].get("cot")))
        if t.get("_chi_vi_sinh"):
            drop_oil_section(doc, is_en)
    if op.get("hat_03"):
        print(f"[khinen] tiêu đề cột 0,3 µm: {aerotrak_band_headers(doc)} chỗ")
    if op.get("ghi_chu_3_thanh_2"):
        renumber_note3(doc)
    if op.get("ghi_chu_phuong_phap"):
        add_method_note(doc, is_en)
    if t.get("_tach"):
        tach_tidy(doc, is_en, t["_tach"])
    if op.get("cot_theo_form"):     # độ rộng cột bảng kết quả theo form GĐV (AGENTS 13 — 155140, 16/12/2026)
        from Core.Tools.form_goc import copy_widths, pick_form, find_forms
        fp = pick_form(src, find_forms(cfg["_input_dir"] if "_input_dir" in cfg else os.path.dirname(os.path.dirname(src))))
        if fp:
            print(f"[khinen] cột theo form {os.path.basename(fp)}: {copy_widths(doc, fp)} bảng")
    fix_cover_lists(doc)
    untab_location_count(doc)
    if op.get("bia_gon"):
        shrink_cover_break(doc, compact=True)
    keep_headings_with_tables(doc)
    superscript_note_marks(doc)
    highlight_placeholders(doc)
    needles = list(op.get("to_vang") or [])
    if is_en and op.get("to_vang_ten_en"):
        needles = [cfg["client"]["name_en"]] + needles
    if needles:
        print(f"[khinen] tô vàng {highlight_text(doc, needles)} đoạn (chờ người dùng xem lại)")
    style_note_tables(doc)          # bảng Ghi chú 11pt in nghiêng (AGENTS mục 3)
    sub = f"{d.sub_no} - " if multi else ""
    dst = os.path.join(os.path.dirname(src), f"TBKQ - {'en' if is_en else 'viet'} - {sub}khi nen - {cfg['code']}.docx")
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)              # tên handler 'TBKQ - vn - …' (file do code tạo, E41)
    print(f"[khinen] TBKQ {'EN' if is_en else 'VN'} {('/' + str(d.sub_no)) if multi else ''} -> {dst}")
    return dst


# ---------------------------------------------------------------------------
# BCKQ
# ---------------------------------------------------------------------------
def build_bckq(cfg: dict, t: dict, d) -> str:
    from docx import Document
    from Core.Builders.bckq_builder import BCKQBuilder
    from Core.Styling.tables import add_tbl_header
    code = cfg["code"]
    out = BCKQBuilder(d).build(out_name=f"BCKQ - {d.sub_no or 1} - khi nen - {code}.docx")
    doc = Document(out)
    body = doc.element.body
    if cfg.get("bckq_khong_so_do") or cfg.get("bckq_khong_anh"):
        intro = next((p for p in body.iterchildren(_qn("w:p")) if ptext(p).strip().startswith("- Sơ đồ hệ thống")),
                     None)
        if intro is not None:
            anchor = intro.getnext()
            if cfg.get("bckq_khong_so_do"):
                note_p = copy.deepcopy(intro)
                anchor.addnext(note_p)
                set_text(note_p, cfg["bckq_khong_so_do"])
                italic_para(note_p)
                anchor = note_p
            if cfg.get("bckq_khong_anh"):
                photo_p = copy.deepcopy(intro)
                anchor.addnext(photo_p)
                set_text(photo_p, cfg["bckq_khong_anh"])
    sym = t["sym"]
    bo = t.get("bo_chi_tieu") or {}
    if not ("particles" in bo and "dewpoint" in bo):     # có hạt / điểm sương: viện dẫn phiếu của vị trí
        replace_in_paragraphs(body, {
            f"phiếu Tính toán kết quả nồng độ hạt bụi số {code} ngày": f"phiếu Kết quả tính toán số {code} - {sym} ngày",
            f"phiếu Tính toán kết quả nhiệt độ điểm sương số {code} ngày": f"phiếu Kết quả tính toán số {code} - {sym} ngày",
        })
    if t.get("vi_sinh"):
        vs = cfg["vi_sinh"]
        rng = "0,1-5,0"
        if (cfg.get("tbkq") or {}).get("hat_03"):
            replace_in_paragraphs(body, {"(0,1-5,0) µm": "(0,3-5,0) µm"})
            rng = "0,3-5,0"
        replace_in_paragraphs(body, {
            f"Nồng độ hạt bụi có kích thước ({rng}) µm.": f"Nồng độ hạt bụi có kích thước ({rng}) µm; Độ nhiễm bẩn vi sinh vật.",
        })
        if "particles" in bo:       # không đo bụi: vi sinh sau điểm sương (155140 KN1, 16/12/2026)
            replace_in_paragraphs(body, {"Nhiệt độ điểm sương.": "Nhiệt độ điểm sương; Độ nhiễm bẩn vi sinh vật."})
        kids = list(body.iterchildren(_qn("w:p")))
        dp_head = next(p for p in kids if ptext(p).strip() == "Nhiệt độ điểm sương")
        dp_ref = dp_head.getnext()
        head = copy.deepcopy(dp_head)
        dp_ref.addnext(head)
        set_text(head, "Vi sinh trong khí nén")
        keep(head)
        kq = "; ".join(f"{r[0]} {r[2]}" for r in vs["chi_tieu"])
        lines = [
            f"Xem tại phiếu KQTN số {t['vi_sinh']} ngày {vs['ngay']} (mẫu {sym}, Pinocchio Super II {vs['lo']} lỗ, "
            f"{vs['lit']} lít: {kq}).",
            "- KQ được biểu thị < 1 CFU/đĩa → không phát hiện vi sinh vật mục tiêu trong thể tích khí nén được lấy mẫu "
            "~ Không có chỉ thị.",
            vs["blank_bckq"].format(blank=vs["blank"]),
        ]
        anchor = head
        for i, line in enumerate(lines):
            p = copy.deepcopy(dp_ref)
            anchor.addnext(p)
            set_text(p, line)
            if i < len(lines) - 1:
                keep(p)
            anchor = p
    keep_headings_with_tables(doc)
    for tb in doc.tables[1:]:
        if len(tb.rows) > 1 and tb.rows[0].cells[0].text.strip().startswith("Vị trí"):
            add_tbl_header(tb.rows[0])
    heads = ["Báo cáo của GĐV", "Gửi mẫu thử nghiệm", "- Hình ảnh", "- Sơ đồ", "Kết quả đo đạc", "Hàm lượng tổng dầu"]
    if "particles" not in bo:
        heads.append("Nồng độ hạt bụi")
    for p in doc.paragraphs:
        if p.text.strip().startswith(tuple(heads)):
            p.paragraph_format.keep_with_next = True
    highlight_placeholders(doc)
    doc.save(out)
    print(f"[khinen] BCKQ /{d.sub_no or 1} -> {out}")
    return out


def split_edoc(cfg: dict, input_dir: str) -> list:
    """BBLM -> TBKQ/Edoc (AGENTS 8A); bỏ trang trắng + xoay đúng hướng (finish_edoc)."""
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    code6 = cfg["code"][-6:]
    edoc = os.path.join(input_dir, "TBKQ", "Edoc")
    out = []
    # edoc: scan BBLM (chưa có scan thì bỏ — 151502); edoc_ghi_chep: scan ghi chép riêng -> "<6 số> - Ghi Chep.pdf"
    for key, label in (("edoc", "BBLM"), ("edoc_ghi_chep", "Ghi Chep")):
        if not cfg.get(key):
            continue
        os.makedirs(edoc, exist_ok=True)
        pdf = fitz.open()
        pdf.insert_pdf(fitz.open(os.path.normpath(cfg[key])))
        name = f"{code6} - {label}.pdf"
        finish_edoc(pdf, input_dir, name)
        p = os.path.join(edoc, name)
        pdf.save(p)
        print(f"[khinen] Edoc -> {p}")
        out.append(p)
    return out


# ---------------------------------------------------------------------------
def run(cfg: dict, pdf: bool = False, only=None, **_):
    from Core.Models import assign_cert_numbers
    from Core.Tools.qa_check import check_single_docx
    from .hoso_yaml import WORKSPACE
    input_dir = os.path.join(WORKSPACE, "Input", cfg["code"][-6:])
    if cfg.get("tach_chi_tieu"):
        return run_tach(cfg, input_dir, pdf=pdf, only=only)
    pts = cfg["chung_thu"]
    multi = len(pts) > 1
    xlsx = [build_workbook(cfg, t, input_dir) for t in pts]
    for t, x in zip(pts, xlsx):
        if (t.get("excel") or {}).get("thoi_diem") == "truoc":
            prepare_workbook(x, t)
    ds = [make_dossier(cfg, t, x, (i + 1) if multi else None, input_dir) for i, (t, x) in enumerate(zip(pts, xlsx))]
    assign_cert_numbers(ds)
    for d in ds:
        d.ensure_output_directories()
    for t, x in zip(pts, xlsx):
        if (t.get("excel") or {}).get("thoi_diem", "sau") == "sau":
            prepare_workbook(x, t)
    split_edoc(cfg, input_dir)
    docs = []
    for t, d in zip(pts, ds):
        if only and multi and d.sub_no not in only:
            continue
        files = [build_bckq(cfg, t, d), build_tbkq(cfg, t, d, False, multi)]
        if not cfg.get("chi_vn"):                # PYC mục 15 chỉ Tiếng Việt -> không dựng EN (AGENTS 2, 09/12/2026)
            files.append(build_tbkq(cfg, t, d, True, multi))
        docs.append((d, files))
    if pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        for d, files in docs:
            PDFExporter(d).export_files(files)
        PDFExporter(ds[0]).export_excel_files(xlsx)
    print("\n===== QA =====")
    for _d, files in docs:
        for p in files:
            print(f"  {check_single_docx(p, code=cfg['code']).get('status')}\t{os.path.basename(p)}")
    return docs


def run_tach(cfg: dict, input_dir: str, pdf: bool = False, only=None):
    """1 vị trí, mỗi chỉ tiêu một chứng thư /1, /2… (như bản người dùng làm tay 138947); phiếu Excel và BCKQ một bản
    đủ chỉ tiêu (BCKQ số = mã trần)."""
    from Core.Models import assign_cert_numbers
    from Core.Tools.qa_check import check_single_docx
    t0 = cfg["chung_thu"][0]
    x0 = build_workbook(cfg, t0, input_dir)
    if (t0.get("excel") or {}).get("thoi_diem") == "truoc":
        prepare_workbook(x0, t0)
    full = make_dossier(cfg, t0, x0, None, input_dir)
    full.sub_no, full.is_multi_cert = None, False      # BCKQ gộp: số = mã trần (create_dossier mặc định sub_no 2)
    full.ensure_output_directories()
    if (t0.get("excel") or {}).get("thoi_diem", "sau") == "sau":
        prepare_workbook(x0, t0)
    ts, ds = [], []
    for i, part in enumerate(cfg["tach_chi_tieu"]):
        k = part["chi_tieu"]
        tv = copy.deepcopy(t0)
        tv["thiet_bi"] = part.get("thiet_bi") or tv.get("thiet_bi")
        keep_oil = k in ("oil", "vi_sinh")        # vi sinh chép khung từ mục tổng dầu rồi bỏ mục đó
        tv["bo_chi_tieu"] = {c: "rong" for c in ("particles", "dewpoint", "oil")
                             if c != k and not (c == "oil" and keep_oil)}
        tv["_tach"] = k
        if k != "vi_sinh":
            tv.pop("vi_sinh", None)
        else:
            tv["_chi_vi_sinh"] = True
        ts.append(tv)
        ds.append(make_dossier(cfg, tv, x0, i + 1, input_dir))
    assign_cert_numbers(ds)
    split_edoc(cfg, input_dir)
    files = [build_bckq(cfg, t0, full)]
    docs = [(full, files[:])]
    for tv, d in zip(ts, ds):
        if only and d.sub_no not in only:
            continue
        fs = [build_tbkq(cfg, tv, d, False, True)]
        if not cfg.get("chi_vn"):
            fs.append(build_tbkq(cfg, tv, d, True, True))
        docs.append((d, fs))
    if pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        for d, fs in docs:
            PDFExporter(d).export_files(fs)
        PDFExporter(full).export_excel_files([x0])
    print("\n===== QA =====")
    for _d, fs in docs:
        for p in fs:
            print(f"  {check_single_docx(p, code=cfg['code']).get('status')}\t{os.path.basename(p)}")
    return docs
