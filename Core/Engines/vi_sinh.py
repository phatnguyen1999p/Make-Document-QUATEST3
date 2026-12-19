# -*- coding: utf-8 -*-
r"""
Bộ dựng chung hồ sơ VI SINH KHÔNG KHÍ / BỀ MẶT theo khuôn TBKQ K Pack (Q326D124796, AGENTS mục 8C) —
``bo_dung: vi_sinh`` (12/12/2026). Mẫu: ``HoSo/143038.yaml`` (Opella: không khí Buck 9 vị trí + bề mặt Rodac 6 vị trí,
mức của khách hàng, sơ đồ draw.io vẽ lại từ sơ đồ tay). Chuyển từ ``build_143038.py`` (script cũ giữ lại).
TBKQ dựng theo template TAG `Core/Templates/TBKQ - viet/en - vi sinh.docx` (19/12/2026; `tbkq_template: false` -> đường cũ).
Chưa gồm (vẫn script riêng): ảnh gom nhóm có chú thích (134179/2, 135843/2), bảng không cột khu vực / nấm men nấm
mốc tách cột (137058), khí nén kèm vi sinh.

    python lam.py <6 số> [--pdf] [--tao-lai-so-do]

``cau_hinh``:

    code, reg_date, sample_date, start, end          # BBLM
    client: {name_vn, name_en, address_vn, address_en}
    location_vn, location_en                         # mặc định "Nhà máy của <KH> - <địa chỉ>"
    executor, procedure (mặc định "QUATEST 3 3030:2025, N2.TC.09"), equipments: [mã máy]
    scope_vn, scope_en, standards_vn, standards_en   # mặc định theo loại mẫu / mức của khách hàng
    trang_thai_xuong: {vn: "không hoạt động sản xuất.", en: "Not in operation."}
    phong: {<mã phòng>: [tên VN, tên EN]}
    chi_tieu: {vn: Tổng số vi sinh vật hiếu khí, en: Total aerobic plate count}
    anh: {thu_muc, files: [...], rong_tbkq: 7.0, rong_bckq: 7.0}
    ngay_yc_kqtn: dd/mm/yyyy
    khong_khi:                                       # Buck: CFU/đĩa -> (Feller) -> CFU/m³
      luu_luong_lpm, phut, feller_lo: 380
      kqtn: {so, ngay, ngay_gui_mau}, blank: {mau, kq: "< 1 CFU/ đĩa"}
      muc: {chap_nhan: 400, don_vi: CFU/m³, don_vi_en: CFU/m³}
      noi_dung: [VN, EN]                             # ô "Nội dung thực hiện" bảng vị trí
      dong: [[ký hiệu, số mẫu BBLM, mã phòng, vị trí VN, vị trí EN, KQTN CFU/đĩa | "< 1" | null], ...]
    be_mat:                                          # Rodac / swab: kết quả ghi như KQTN
      kqtn, blank, muc, noi_dung, dong               # như trên
      don_vi_kqtn: CFU/ đĩa, don_vi_tbkq: CFU/25 cm², lod: "1", ghi_chu_bckq: "…"
    so_do:                                           # draw.io vẽ lại (Core/Tools/drawio_layout.ensure_layout)
      thu_muc: TBKQ/_diagrams/vi_tri, rong, cao, phong: {tên: [x0, y0, x1, y1]}, duong: [[[x, y], [x, y]], ...]
      khong_khi: {K1: [x, y]}, be_mat: {BM1: [[x, y], [nhãn x, nhãn y]]}, chu: {vn: [[x, y, chữ]], en: [...]}
      chu_giai: {vn: [chữ K, chữ BM], en: [...]}, chu_thich: [VN, EN], rong_tbkq_cm: 15, rong_bckq_cm: 12.5
    bckq: {mo_ta_lay_mau, trang_thai, danh_gia_dan}  # câu riêng của hồ sơ trong BCKQ
    edoc: {BBLM: [[file, [trang]]], Ghi Chep: [...], Khac: [...]}
"""
from __future__ import annotations

import copy
import os
import re

from .hoso_yaml import WORKSPACE

KINDS = ("air", "bm")
KEY = {"air": "khong_khi", "bm": "be_mat"}
_SUP = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁻", "0123456789-")
NOTES = {False: ("Phương pháp thử nghiệm được công nhận ISO 17025 - VILAS 004.",
                 "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004."),
         True: ("The test method is accredited to ISO 17025 - VILAS 004.",
                "The performance field is accredited to ISO 17020 - VIAS 004.")}
CONTENT_DEF = {"air": ("Lấy mẫu và xác định tổng số vi sinh vật hiếu khí trong không khí",
                       "Sampling and determining total aerobic plate count in workplace air"),
               "bm": ("Lấy mẫu và xác định tổng số vi sinh vật hiếu khí trên bề mặt",
                      "Sampling and determining total aerobic plate count on surface")}
SCOPE = {"air": ("Lấy mẫu và xác định mức nhiễm bẩn vi sinh vật trong không khí",
                 "Sampling and determining microbial contamination in workplace air"),
         "bm": ("Lấy mẫu và xác định mức nhiễm bẩn vi sinh vật trên bề mặt",
                "Sampling and determining microbial contamination on surface")}


def _qn(tag):
    from docx.oxml.ns import qn
    return qn(tag)


def _el(tag):
    from docx.oxml import OxmlElement
    return OxmlElement(tag)


def buck_feller(r: int, holes: int) -> int:
    """Số khuẩn lạc sau hiệu chỉnh theo bảng Conversion Buck B30120 (N lỗ)."""
    s = 0.0
    for i in range(1, r + 1):
        s = round(s + 1 / (holes - i + 1), 6)
    return round(s * holes)


def num(text: str) -> float:
    """Số để đánh giá: '< LOD' (không phát hiện) -> 0; '4,0 × 10⁰' -> 4.0; '25' -> 25."""
    t = text.strip()
    if t.startswith("<"):
        return 0.0
    m = re.match(r"^([\d.,]+)\s*×\s*10(\S+)$", t)
    if m:
        return float(m.group(1).replace(",", ".")) * 10 ** int(m.group(2).translate(_SUP))
    return float(t.replace(",", "."))


class V:
    """Số liệu + chữ của hồ sơ (thay hằng số của script cũ)."""

    def __init__(self, cfg):
        from Core.Models import ClientInfo
        self.cfg = cfg
        self.code = cfg["code"]
        self.code6 = self.code[-6:]
        self.inp = cfg["_input"]
        self.client = ClientInfo(**cfg["client"])
        self.kinds = [k for k in KINDS if cfg.get(KEY[k])]
        self.rows = {k: [tuple(r) for r in cfg[KEY[k]]["dong"]] for k in self.kinds}
        air = cfg.get("khong_khi") or {}
        self.lit = air.get("luu_luong_lpm", 100) * air.get("phut", 2) if air else None
        self.air_lod = round(1000 / self.lit) if air else None
        bm = cfg.get("be_mat") or {}
        self.unit_bm = bm.get("don_vi_kqtn", "CFU/ đĩa")
        self.unit_bm_tb = bm.get("don_vi_tbkq", self.unit_bm)
        self.bm_lod = str(bm.get("lod", "1"))
        ct = cfg.get("chi_tieu") or {}
        self.item = (ct.get("vn", "Tổng số vi sinh vật hiếu khí"), ct.get("en", "Total aerobic plate count"))

    def sec(self, kind):
        return self.cfg[KEY[kind]]

    def room(self, key, is_en):
        return self.cfg["phong"][key][1 if is_en else 0]

    def content(self, kind, is_en):
        nd = self.sec(kind).get("noi_dung") or CONTENT_DEF[kind]
        return nd[1 if is_en else 0]

    def lim(self, kind):
        return self.sec(kind).get("muc")

    def lim_unit(self, kind, is_en):
        m = self.lim(kind)
        return m.get("don_vi_en", m.get("don_vi")) if is_en else m.get("don_vi")

    def air_value(self, cfu) -> str:
        from Core.Builders.tag_context import PLACEHOLDER
        if cfu is None:
            return PLACEHOLDER
        if isinstance(cfu, str) or cfu == 0:
            return f"< {self.air_lod}"
        holes = self.sec("air").get("feller_lo")
        val = buck_feller(cfu, holes) if holes else cfu
        return str(round(val * 1000 / self.lit))

    @staticmethod
    def bm_value(v, is_en=False) -> str:
        from Core.Builders.tag_context import PLACEHOLDER
        if v is None:
            return PLACEHOLDER
        v = str(v)
        return v.replace(",", ".") if is_en else v

    def value(self, kind, raw, is_en=False):
        return self.air_value(raw) if kind == "air" else self.bm_value(raw, is_en)

    def results(self, kind):
        return [self.value(kind, r[5]) for r in self.rows[kind]]

    def all_ok(self, kind):
        from Core.Builders.tag_context import PLACEHOLDER
        vals = self.results(kind)
        if any(PLACEHOLDER in v for v in vals):
            return None
        return all(num(v) <= self.lim(kind)["chap_nhan"] for v in vals)

    def limit_text(self, kind, is_en):
        return f"≤ {self.lim(kind)['chap_nhan']} {self.lim_unit(kind, is_en)}"

    def assessment_text(self, kind, is_en):
        """Câu Đánh giá theo giới hạn chấp nhận của khách hàng — "do đại diện <tên KH> cung cấp" (AGENTS mục 3)."""
        from Core.Tools.wording import customer_source
        from Core.Builders.tag_context import verdict
        L, data = self.lim(kind), self.rows[kind]
        u = self.lim_unit(kind, is_en)
        codes = f"{data[0][0]} – {data[-1][0]}"
        ok = self.all_ok(kind)
        if is_en:
            where = "in workplace air" if kind == "air" else "on surface"
            return (f"The results of total aerobic plate count {where} at locations {codes} {verdict(ok, True)} "
                    f"with the acceptable limit (≤ {L['chap_nhan']} {u}) {customer_source(self.client.name_en, True)}.")
        where = "trong không khí" if kind == "air" else "trên bề mặt"
        return (f"Kết quả tổng số vi sinh vật hiếu khí {where} tại các vị trí {codes} {verdict(ok, False)} với "
                f"giới hạn chấp nhận (≤ {L['chap_nhan']} {u}) {customer_source(self.client.name_vn, False)}.")


# ---------------------------------------------------------------------------------------------------------------------
# Sơ đồ vị trí lấy mẫu — draw.io (AGENTS 8C)
# ---------------------------------------------------------------------------------------------------------------------
SYM_AIR = {"shape": "rect", "extra": {"shape": "rhombus"}, "fill": "#66D95B", "stroke": "#2E7D32",
           "stroke_width": 3, "color": "#000000", "bold": False, "font_size": 30, "w": 96, "h": 96}
SYM_BM = {"shape": "rect", "fill": "#FFFFFF", "stroke": "#C80000", "stroke_width": 3, "color": "#C80000",
          "bold": True, "font_size": 32}


def build_layout(v: V, overwrite=False):
    s = v.cfg.get("so_do")
    if not s:
        return None
    from Core.Tools.drawio_layout import ensure_layout
    W, H = s["rong"], s["cao"]

    def make_plan():
        from PIL import Image, ImageDraw
        im = Image.new("RGB", (W, H), "white")
        dr = ImageDraw.Draw(im)
        for x0, y0, x1, y1 in s["phong"].values():
            dr.line([(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)], fill="black", width=6, joint="curve")
        for a, z in s.get("duong") or []:
            dr.line([tuple(a), tuple(z)], fill="black", width=6)
        return im

    markers = [{**SYM_AIR, "text": k, "x": x, "y": y} for k, (x, y) in (s.get("khong_khi") or {}).items()]
    markers += [{**SYM_BM, "text": k, "x": p[0], "y": p[1], "callout": tuple(lab)}
                for k, (p, lab) in (s.get("be_mat") or {}).items()]
    sym_air = {**SYM_AIR, "text": "K", "w": 76, "h": 76, "font_size": 26}
    cg = s.get("chu_giai") or {}
    legend = {lg: [(sym_air, cg[lg][0]), ({**SYM_BM, "text": "BM"}, cg[lg][1])] for lg in ("vn", "en") if lg in cg}
    rooms = {lg: [tuple(x) for x in items] for lg, items in (s.get("chu") or {}).items()}
    return ensure_layout(os.path.join(v.inp, s.get("thu_muc", os.path.join("TBKQ", "_diagrams", "vi_tri"))),
                         make_plan, markers, rooms=rooms, legend=legend, legend_cols={"vn": 1, "en": 1},
                         overwrite=overwrite, row_h=90, legend_font_size=40)


# ---------------------------------------------------------------------------------------------------------------------
# Tiện ích DOCX (theo build_143038 / build_137058)
# ---------------------------------------------------------------------------------------------------------------------
def _optimized(v: V, path: str, max_w: int = 1200) -> str:
    """Ảnh nén trong Input/<6 số>/Photo/_optimized (AGENTS mục 1, 3): xoay EXIF, ảnh dọc xoay 90°, không crop."""
    from PIL import Image, ImageOps
    out_dir = os.path.join(v.inp, "Photo", "_optimized")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0].replace(" ", "_") + ".jpg")
    im = ImageOps.exif_transpose(Image.open(path))
    if im.height > im.width:
        im = im.rotate(90, expand=True)
    if im.width > max_w:
        im = im.resize((max_w, round(im.height * max_w / im.width)), Image.Resampling.LANCZOS)
    im.convert("RGB").save(out, "JPEG", quality=88)
    return out


def _ptext(el):
    import unicodedata          # template BCKQ dùng dấu tổ hợp (NFD) -> so chữ theo NFC
    return unicodedata.normalize("NFC", "".join(t.text or "" for t in el.iter(_qn("w:t"))))


def _hl(run):
    rpr = run._r.get_or_add_rPr()
    if rpr.find(_qn("w:highlight")) is None:
        h = _el("w:highlight")
        h.set(_qn("w:val"), "yellow")
        rpr.append(h)


def add_runs(p, text, size, bold=False, italic=False):
    """Ghi chữ vào đoạn; chỉ phần '………' được tô vàng (AGENTS mục 13)."""
    from docx.shared import Pt
    from Core.Builders.tag_context import PLACEHOLDER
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


def _highlight_runs(runs):
    from Core.Builders.tag_context import PLACEHOLDER
    for r in runs:
        if not any(PLACEHOLDER in (t.text or "") for t in r.findall(_qn("w:t"))):
            continue
        rpr = r.find(_qn("w:rPr"))
        if rpr is None:
            rpr = _el("w:rPr")
            r.insert(0, rpr)
        if rpr.find(_qn("w:highlight")) is None:
            h = _el("w:highlight")
            h.set(_qn("w:val"), "yellow")
            rpr.append(h)


def _highlight_placeholders(doc):
    _highlight_runs(list(doc.element.body.iter(_qn("w:r"))))


def _highlight_header_placeholders(doc):
    for sec in doc.sections:
        for part in (sec.header, sec.first_page_header, sec.footer):
            if part.is_linked_to_previous:
                continue
            _highlight_runs(list(part._element.iter(_qn("w:r"))))


def _keep(p_el):
    pPr = p_el.get_or_add_pPr()
    if pPr.find(_qn("w:keepNext")) is None:
        pPr.insert(0, _el("w:keepNext"))


def _keep_rows(rows):
    for tr in rows:
        for p_el in tr.iter(_qn("w:p")):
            _keep(p_el)


def _keep_table_head(tbl_el, n=4):
    rows = tbl_el.findall(_qn("w:tr"))
    _keep_rows(rows[:min(n, len(rows) - 1)])


def _is_note_table(el) -> bool:
    return el is not None and el.tag == _qn("w:tbl") and _ptext(el).strip().startswith(("Ghi chú", "Note"))


def _fix_cover_lists(doc):
    """Thiết bị / Căn cứ (Table 0): bỏ numPr (tránh '- - '), thụt 0 để mọi dòng '- ' thẳng hàng (AGENTS mục 14)."""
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


def _set_text(p_el, text: str, superscript_tail: str = ""):
    """Đặt lại chữ của đoạn, giữ định dạng run đầu; `superscript_tail` = phần cuối in chỉ số trên."""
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


def _set_cell(tc, text: str, superscript_tail: str = ""):
    ps = tc.findall(_qn("w:p"))
    base = next((p for p in ps if p.findall(_qn("w:r"))), ps[0])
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
    rows = el.findall(_qn("w:tr"))
    item = rows[-1]
    for r in rows[1:]:
        el.remove(r)
    for marker, text in lines:
        tr = copy.deepcopy(item)
        el.append(tr)
        tcs = tr.findall(_qn("w:tc"))
        _set_cell(tcs[0], marker)
        _set_cell(tcs[1], text)
    return el


class Body:
    """Ghi tuần tự các khối vào trước một mốc (mặc định: sectPr cuối thân văn bản)."""

    def __init__(self, doc, text_proto, size):
        self.doc, self.proto, self.size = doc, text_proto, size
        self.sect = doc.element.body.find(_qn("w:sectPr"))

    def emit(self, el):
        self.sect.addprevious(el)
        return el

    def para(self, text="", bold=False, italic=False, indent_cm=None, keep_next=False, space_before=None):
        from docx.shared import Pt, Cm
        from docx.text.paragraph import Paragraph
        el = copy.deepcopy(self.proto)
        for ch in [c for c in el if c.tag != _qn("w:pPr")]:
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
        from Core.Styling.styles import set_cell_shading
        from Core.Styling.tables import format_table_structure, add_tbl_header
        t = self.doc.add_table(rows=rows, cols=cols)
        self.emit(t._tbl)
        format_table_structure(t, row_height=row_height)
        for mar in list(t._tbl.iter(_qn("w:tcMar"))):     # E51: tcMar 40/40 làm Word cộng thêm ~4,5 pt/dòng
            mar.getparent().remove(mar)
        total = 9355
        for gc, w in zip(t._tbl.tblGrid.findall(_qn("w:gridCol")), widths_pct):
            gc.set(_qn("w:w"), str(round(total * w / 100)))
        for row in t.rows:
            for c, w in zip(row._tr.findall(_qn("w:tc")), widths_pct):
                tcPr = c.get_or_add_tcPr()
                old = tcPr.find(_qn("w:tcW"))
                if old is not None:
                    tcPr.remove(old)
                tcW = _el("w:tcW")
                tcW.set(_qn("w:w"), str(round(50 * w)))
                tcW.set(_qn("w:type"), "pct")
                tcPr.insert(0, tcW)
        for r in t.rows[:header_rows]:
            add_tbl_header(r)
            for c in r.cells:
                set_cell_shading(c, "D9D9D9")
        t._size = size
        t._gap = 1 if row_height >= 440 else 0
        return t


def cell_text(table, cell, text, bold=False, italic=False, align="center"):
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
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


def unshade(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    for shd in tcPr.findall(_qn("w:shd")):
        tcPr.remove(shd)


def unit_header(table, cell, text, unit):
    cell_text(table, cell, text)
    add_runs(cell.paragraphs[0], unit, table._size, italic=True)


def photo_grid2(v: V, body: Body, width_cm):
    """Ảnh hiện trường: lưới 2 cột 7–8 cm, không chú thích (AGENTS mục 3)."""
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.shared import Pt, Cm
    from Core.Styling.tables import set_table_autofit_window, insert_image_to_cell, add_cant_split
    a = v.cfg.get("anh") or {}
    folder = os.path.join(v.inp, a.get("thu_muc", "Photo"))
    files = a.get("files") or sorted(f for f in os.listdir(folder) if f.lower().endswith((".jpg", ".jpeg")))
    photos = [_optimized(v, os.path.join(folder, f)) for f in files]
    if not photos:
        return None
    t = body.doc.add_table(rows=(len(photos) + 1) // 2, cols=2)
    body.emit(t._tbl)
    set_table_autofit_window(t)
    for i, path in enumerate(photos):
        cell = t.rows[i // 2].cells[i % 2]
        insert_image_to_cell(cell, path, width=Cm(width_cm))
        for p in cell.paragraphs:
            p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(3)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    for row in t.rows:
        add_cant_split(row)
    return t


def diagram_block(v: V, b: Body, png: str, is_en: bool, width_cm=15.0):
    """'- Sơ đồ vị trí lấy mẫu:' + ảnh sơ đồ (căn giữa) + chú thích 13pt nghiêng (AGENTS mục 3)."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, Cm
    cap_txt = (v.cfg.get("so_do") or {}).get("chu_thich") or ["Sơ đồ 1: Vị trí lấy mẫu vi sinh vật",
                                                              "Diagram 1: Microbial sampling locations"]
    b.para("- Sampling location diagram:" if is_en else "- Sơ đồ vị trí lấy mẫu:", keep_next=True, space_before=6)
    p = b.para("", keep_next=True)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.left_indent = pf.first_line_indent = Cm(0)
    pf.space_before, pf.space_after = Pt(3), Pt(0)
    p.add_run().add_picture(png, width=Cm(width_cm))
    cap = b.para(cap_txt[1 if is_en else 0], italic=True)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = cap.paragraph_format
    pf.left_indent = pf.first_line_indent = Cm(0)
    pf.space_before, pf.space_after = Pt(3), Pt(6)
    return cap


def location_table(v: V, b: Body, is_en=False, bckq=False, row_height=440):
    """Bảng 'Khu vực lấy mẫu | Vị trí | Ký hiệu vị trí | Nội dung thực hiện' (khuôn K Pack, có cột khu vực);
    BCKQ thêm cột ký hiệu mẫu theo BBLM."""
    rows = [(k, *r) for k in v.kinds for r in v.rows[k]]
    if bckq:
        hdr, widths = ["Khu vực lấy mẫu", "Vị trí", "Ký hiệu vị trí", "Ký hiệu mẫu (BBLM)", "Nội dung thực hiện"], \
            [22, 18, 13, 14, 33]
    elif is_en:
        hdr, widths = ["Sampling area", "Sampling location", "Code of location", "Performance content"], [27, 22, 15, 36]
    else:
        hdr, widths = ["Khu vực lấy mẫu", "Vị trí", "Ký hiệu vị trí", "Nội dung thực hiện"], [27, 22, 15, 36]
    t = b.table(1 + len(rows), len(hdr), widths, header_rows=1, size=13, row_height=row_height)
    for j, h in enumerate(hdr):
        cell_text(t, t.rows[0].cells[j], h)
    ci = len(hdr) - 1
    for i, (kind, sym, no, room, pos_vn, pos_en, _v) in enumerate(rows, start=1):
        cell_text(t, t.rows[i].cells[1], pos_en if is_en else pos_vn, align="left")
        cell_text(t, t.rows[i].cells[2], sym)
        if bckq:
            cell_text(t, t.rows[i].cells[3], str(no))

    def merge_runs(key, col, text_of):
        start = 1
        for i in range(2, len(rows) + 2):
            if i == len(rows) + 1 or key(rows[i - 1]) != key(rows[start - 1]):
                c = t.rows[start].cells[col]
                if i - 1 > start:
                    c = c.merge(t.rows[i - 1].cells[col])
                cell_text(t, c, text_of(rows[start - 1]), align="left" if col == 0 else "center")
                start = i
    merge_runs(lambda r: (r[0], r[3]), 0, lambda r: v.room(r[3], is_en))
    merge_runs(lambda r: r[0], ci, lambda r: v.content(r[0], is_en))
    _keep_table_head(t._tbl, 4)
    return t


# ---------------------------------------------------------------------------------------------------------------------
def make_dossier(v: V):
    from Core.Models import Dossier, PersonnelInfo
    from Core.Tools.equipment_names import eq
    from Core.Tools.wording import customer_source
    cfg, cl = v.cfg, v.client
    sd = cfg["sample_date"]
    if len(v.kinds) > 1:
        scope_vn = ";\n".join(f"- {SCOPE[k][0]}" for k in v.kinds) + "."
        scope_en = ";\n".join(f"- {SCOPE[k][1]}" for k in v.kinds) + "."
    else:
        scope_vn, scope_en = SCOPE[v.kinds[0]]
    has_lim = any(v.lim(k) for k in v.kinds)
    proc = cfg.get("procedure") or "QUATEST 3 3030:2025, N2.TC.09"
    return Dossier(
        code=v.code, cert_date="", sample_date=sd, reg_date=cfg["reg_date"],
        sample_time_vn=f"Ngày {sd} từ {cfg['start']} đến {cfg['end']}", sample_time_en=f"From {sd}",
        sub_no=None, is_multi_cert=False, dossier_type="cleanroom",   # khung bìa phòng sạch, phụ lục dựng lại
        scope_vn=cfg.get("scope_vn") or scope_vn, scope_en=cfg.get("scope_en") or scope_en,
        location_desc_vn=cfg.get("location_vn") or f"Nhà máy của {cl.name_vn} - {cl.address_vn}",
        location_desc_en=cfg.get("location_en") or f"Factory of {cl.name_en} - {cl.address_en}",
        procedure_vn=proc, procedure_en=proc,
        standards_vn=cfg.get("standards_vn") or (f"Mức quy định {customer_source(cl.name_vn, False)}"
                                                 if has_lim else "-"),
        standards_en=cfg.get("standards_en") or (f"The limits {customer_source(cl.name_en, True)}"
                                                 if has_lim else "-"),
        client=cl, personnel=PersonnelInfo(executor=cfg["executor"]),
        equipments=[eq(x) for x in cfg["equipments"]],
        locations=[], photos=[], results_data={"bckq_label": "vi sinh"},
        input_dir=v.inp, output_dir="", network_dir="",
    )


def _block_spec(v: V, kind, is_en):
    if kind == "air":
        lod = v.air_lod
        return ("Microbiological contamination in workplace air" if is_en else
                "Độ nhiễm bẩn vi sinh trong không khí",
                "Colony-forming units in air, " if is_en else "Số khuẩn lạc có trong không khí, ", "CFU/m³",
                (f"The result is expressed as “< {lod} CFU/m³” when no target organism is detected in the sampled "
                 "air volume." if is_en else
                 f"Kết quả được biểu thị “< {lod} CFU/m³” khi không phát hiện vi sinh vật mục tiêu trong thể tích "
                 "không khí được lấy mẫu."))
    u = v.unit_bm_tb
    return ("Microbiological contamination on surface" if is_en else "Độ nhiễm bẩn vi sinh trên bề mặt",
            "Colony-forming units on surface, " if is_en else "Số khuẩn lạc có trên bề mặt, ", u,
            (f"The result is expressed as “< {v.bm_lod} {u}” when no target organism is detected in the "
             "sampled surface area." if is_en else
             f"Kết quả được biểu thị “< {v.bm_lod} {u}” khi không phát hiện vi sinh vật mục tiêu trên diện tích "
             "bề mặt được lấy mẫu."))


# ---------------------------------------------------------------------------------------------------------------------
# TBKQ theo template TAG `Core/Templates/TBKQ - viet/en - vi sinh.docx` (build_tag_templates --only vi_sinh,
# 19/12/2026). Đường cũ (khung phòng sạch rồi vẽ lại phụ lục bằng code) giữ khi khai `tbkq_template: false`.
# ---------------------------------------------------------------------------------------------------------------------
VS_TPL = os.path.join(WORKSPACE, "Core", "Templates", "TBKQ - {} - vi sinh.docx")
_MARK_ANH, _MARK_SO_DO = "§§ANH§§", "§§SO_DO§§"


def _use_template(v: V) -> bool:
    if not v.cfg.get("tbkq_template", True):
        return False
    return all(os.path.isfile(VS_TPL.format(x)) for x in ("viet", "en"))


def _tpl_context(v: V, d, is_en: bool, layout) -> dict:
    from Core.Builders.tag_context import cover_context
    from Core.Tools.wording import customer_source
    cl = v.client
    st = v.cfg.get("trang_thai_xuong") or {"vn": "không hoạt động sản xuất.", "en": "Not in operation."}
    cap = (v.cfg.get("so_do") or {}).get("chu_thich") or ["Sơ đồ 1: Vị trí lấy mẫu vi sinh vật",
                                                          "Diagram 1: Microbial sampling locations"]
    multi = len(v.kinds) > 1
    khoi = []
    for n, kind in enumerate(v.kinds):
        title, hdr, unit, lod_note = _block_spec(v, kind, is_en)
        lim = v.lim(kind)
        khoi.append(dict(
            tieu_de=f"9.2.{n + 1} {title}" if multi else title, cot=hdr, don_vi=unit,
            dong=[dict(ky_hieu=r[0], kq=v.value(kind, r[5], is_en)) for r in v.rows[kind]],
            muc=v.limit_text(kind, is_en) if lim else "", ghi_chu_lod=lod_note,
            ghi_chu_muc=(f"The specified limit is {customer_source(cl.name_en, True)}." if is_en else
                         f"Mức quy định {customer_source(cl.name_vn, False)}.") if lim else "",
            danh_gia=v.assessment_text(kind, is_en) if lim else ""))
    ctx = cover_context(d, is_en)
    ctx.update(
        khach=cl.name_en if is_en else cl.name_vn, trang_thai=st["en" if is_en else "vn"],
        vi_tri=[dict(khu_vuc=v.room(r[2], is_en), vi_tri=r[4] if is_en else r[3], ky_hieu=r[0],
                     noi_dung=v.content(k, is_en)) for k in v.kinds for r in v.rows[k]],
        anh=_MARK_ANH if v.cfg.get("anh") else "", so_do=_MARK_SO_DO if layout else "",
        chu_thich_so_do=cap[1 if is_en else 0], chi_tieu=v.item[1 if is_en else 0], khoi=khoi)
    return ctx


class _At:
    """Body tối giản cho photo_grid2: ghi khối vào trước một đoạn đánh dấu."""

    def __init__(self, doc, anchor):
        self.doc, self.anchor = doc, anchor

    def emit(self, el):
        self.anchor.addprevious(el)
        return el


def _build_tbkq_tpl(v: V, d, is_en: bool, layout) -> str:
    from docx.shared import Cm
    from docx.text.paragraph import Paragraph
    from Core.Builders.tag_context import (open_tag_template, render, style_note_tables, appendix_total_field,
                                           find_tagged_tables, justify_body_text)
    from Core.Styling.elements import add_document_ending_line, strip_all_highlights
    from Core.Styling.paragraphs import set_assessment_paragraph
    doc = open_tag_template(VS_TPL.format("en" if is_en else "viet"))
    render(doc, _tpl_context(v, d, is_en, layout), label=f"TBKQ vi sinh {'EN' if is_en else 'VN'}")
    strip_all_highlights(doc)
    justify_body_text(doc)          # bìa như đường cũ (save_outputs của handler phòng sạch căn đều trước khi vẽ phụ lục)
    # bảng vị trí: gộp ô khu vực (theo loại mẫu + phòng) và ô nội dung (theo loại mẫu) như location_table
    rows = [(k, *r) for k in v.kinds for r in v.rows[k]]
    for t in find_tagged_tables(doc, "vs_vi_tri"):
        t._size, t._gap = 13, 1

        def merge_runs(key, col, text_of):
            start = 1
            for i in range(2, len(rows) + 2):
                if i == len(rows) + 1 or key(rows[i - 1]) != key(rows[start - 1]):
                    c = t.rows[start].cells[col]
                    if i - 1 > start:
                        c = c.merge(t.rows[i - 1].cells[col])
                    cell_text(t, c, text_of(rows[start - 1]), align="left" if col == 0 else "center")
                    start = i
        merge_runs(lambda r: (r[0], r[3]), 0, lambda r: v.room(r[3], is_en))
        merge_runs(lambda r: r[0], 3, lambda r: v.content(r[0], is_en))
        _keep_table_head(t._tbl, 4)
    for t in find_tagged_tables(doc, "vs_ket_qua"):
        trs = t._tbl.findall(_qn("w:tr"))
        _keep_rows(trs[:4])
        _keep_rows(trs[-3:])
    for name in ("vs_vi_tri", "vs_ket_qua"):
        for t in find_tagged_tables(doc, name):
            for x in t._tbl.tblPr.findall(_qn("w:tblDescription")):
                t._tbl.tblPr.remove(x)
    body = doc.element.body
    for p_el in list(body.iter(_qn("w:p"))):
        txt = _ptext(p_el).strip()
        if txt == _MARK_ANH:
            photo_grid2(v, _At(doc, p_el), (v.cfg.get("anh") or {}).get("rong_tbkq", 7.0))
            body.remove(p_el)
        elif txt == _MARK_SO_DO:
            for r in p_el.findall(_qn("w:r")):
                p_el.remove(r)
            Paragraph(p_el, doc._body).add_run().add_picture(
                layout["en" if is_en else "vn"], width=Cm((v.cfg.get("so_do") or {}).get("rong_tbkq_cm", 15.0)))
    sect_i = next(i for i, el in enumerate(body) if el.tag == _qn("w:p")
                  and el.find(f"{_qn('w:pPr')}/{_qn('w:sectPr')}") is not None)
    for el in list(body)[sect_i + 1:]:                       # câu Đánh giá: in đậm + nghiêng cụm phù hợp (mục 3)
        prev = el.getprevious()
        if (el.tag == _qn("w:p") and prev is not None and prev.tag == _qn("w:p")
                and _ptext(prev).strip() in ("Đánh giá:", "Assessment:")):
            set_assessment_paragraph(Paragraph(el, doc._body), _ptext(el), font_size=13, keep_next=False)
    _fix_cover_lists(doc)
    add_document_ending_line(doc)
    appendix_total_field(doc)
    style_note_tables(doc)
    _highlight_placeholders(doc)
    _highlight_header_placeholders(doc)
    d.ensure_output_directories()
    dst = os.path.join(d.tbkq_dir, f"TBKQ - {'en' if is_en else 'viet'} - vi sinh - {v.code}.docx")
    doc.save(dst)
    print(f"[vi_sinh] TBKQ {'EN' if is_en else 'VN'} (template) -> {dst}")
    return dst


def build_tbkq(v: V, d, is_en: bool, layout) -> str:
    if _use_template(v):
        return _build_tbkq_tpl(v, d, is_en, layout)
    from docx import Document
    from docx.text.paragraph import Paragraph
    from Core.Builders.handlers.cleanroom import CleanroomHandler
    from Core.Builders.tag_context import style_note_tables, appendix_total_field
    from Core.Styling.elements import add_document_ending_line
    from Core.Styling.paragraphs import set_assessment_paragraph
    from Core.Tools.wording import customer_source
    src = CleanroomHandler(d).build_tbkq(is_en=is_en)
    doc = Document(src)
    body_el = doc.element.body
    kids = list(body_el.iterchildren())
    sect_i = next(i for i, el in enumerate(kids)
                  if el.tag == _qn("w:p") and el.find(f"{_qn('w:pPr')}/{_qn('w:sectPr')}") is not None)
    after = kids[sect_i + 1:]
    heading = next(el for el in after if el.tag == _qn("w:p")
                   and _ptext(el).strip() in ("Performance content", "Nội dung thực hiện"))
    text_proto = copy.deepcopy(heading.getnext())
    note_proto = copy.deepcopy(next(el for el in after if _is_note_table(el)))
    head_proto = copy.deepcopy(heading)
    ah = next((el for el in after if el.tag == _qn("w:p")
               and _ptext(el).strip() in ("Đánh giá:", "Assessment:")), None)
    assess_proto = (copy.deepcopy(ah), copy.deepcopy(ah.getnext())) if ah is not None else None
    for el in after:
        if el.tag != _qn("w:sectPr"):
            body_el.remove(el)
    b = Body(doc, text_proto, 13)
    cl = v.client

    def head(text):
        el = copy.deepcopy(head_proto)
        for r in el.findall(_qn("w:r"))[1:]:
            el.remove(r)
        el.find(_qn("w:r")).find(_qn("w:t")).text = text
        b.emit(el)
        _keep(el)
        return el

    st = v.cfg.get("trang_thai_xuong") or {"vn": "không hoạt động sản xuất.", "en": "Not in operation."}
    head("Performance content" if is_en else "Nội dung thực hiện")
    if is_en:
        b.para(f"- Sampling location was indicated by {cl.name_en}.")
        b.para(f"- Status of factory: {st['en']}")
        b.para("- Performance content and code of location:", keep_next=True)
    else:
        b.para(f"- Khu vực lấy mẫu theo chỉ định của {cl.name_vn}.")
        b.para(f"- Trạng thái nhà xưởng: {st['vn']}")
        b.para("- Nội dung thực hiện và ký hiệu vị trí:", keep_next=True)
    location_table(v, b, is_en=is_en)
    a = v.cfg.get("anh") or {}
    if a:
        b.para("- Photo of sampling process:" if is_en else "- Hình ảnh quá trình lấy mẫu:", keep_next=True,
               space_before=6)
        photo_grid2(v, b, a.get("rong_tbkq", 7.0))   # ảnh trước sơ đồ: lấp chỗ trống dưới bảng vị trí
    if layout:
        diagram_block(v, b, layout["en" if is_en else "vn"], is_en,
                      (v.cfg.get("so_do") or {}).get("rong_tbkq_cm", 15.0))

    head("Inspection result" if is_en else "Kết quả giám định")
    item = v.item[1 if is_en else 0]
    multi = len(v.kinds) > 1
    for n, kind in enumerate(v.kinds):
        title, hdr, unit, lod_note = _block_spec(v, kind, is_en)
        data = v.rows[kind]
        lim = v.lim(kind)
        if multi:
            title = f"9.2.{n + 1} {title}"
        b.para(title, bold=True, keep_next=True, space_before=6 if n else None)
        t = b.table((3 if lim else 2) + len(data), 2, [40, 60], header_rows=2, size=13)
        r0 = t.rows[0].cells
        cell_text(t, r0[0].merge(t.rows[1].cells[0]), "Sampling location" if is_en else "Vị trí lấy mẫu")
        unit_header(t, r0[1], hdr, unit)
        cell_text(t, t.rows[1].cells[1], item, italic=True)
        unshade(t.rows[1].cells[1])
        for k, row in enumerate(data, start=2):
            cell_text(t, t.rows[k].cells[0], row[0])
            cell_text(t, t.rows[k].cells[1], v.value(kind, row[5], is_en))
        if lim:      # dòng cuối: mức quy định của khách hàng (AGENTS mục 3)
            foot = t.rows[-1].cells[0].merge(t.rows[-1].cells[1])
            cell_text(t, foot, ("Specified limit" if is_en else "Mức quy định"), align="left")
            add_runs(foot.paragraphs[0], "(1)", t._size)
            foot.paragraphs[0].runs[-1].font.superscript = True
            add_runs(foot.paragraphs[0], f": {v.limit_text(kind, is_en)}", t._size)
        rows = t._tbl.findall(_qn("w:tr"))
        _keep_rows(rows[:4])                       # tiêu đề + 2 dòng đầu; 2 dòng cuối + Ghi chú + Đánh giá
        _keep_rows(rows[-3:])
        vilas, vias = NOTES[is_en]
        lines = [("●", lod_note)]
        if lim:
            lines.append(("(1)", f"The specified limit is {customer_source(cl.name_en, True)}." if is_en else
                          f"Mức quy định {customer_source(cl.name_vn, False)}."))
        nt = b.emit(note_rows(note_proto, lines + [("●", vilas), ("●", vias)]))
        _keep_rows(nt.findall(_qn("w:tr")))
        if not lim:
            continue
        if assess_proto is not None:
            ah_el, as_el = copy.deepcopy(assess_proto[0]), copy.deepcopy(assess_proto[1])
            b.emit(ah_el)
            _keep(ah_el)
            b.emit(as_el)
            set_assessment_paragraph(Paragraph(as_el, doc._body), v.assessment_text(kind, is_en),
                                     font_size=13, keep_next=False)
        else:
            b.para("Assessment:" if is_en else "Đánh giá:", bold=True, keep_next=True, space_before=6)
            set_assessment_paragraph(b.para(""), v.assessment_text(kind, is_en), font_size=13, keep_next=False)

    _fix_cover_lists(doc)
    add_document_ending_line(doc)
    appendix_total_field(doc)
    style_note_tables(doc)
    _highlight_placeholders(doc)
    _highlight_header_placeholders(doc)
    dst = os.path.join(os.path.dirname(src), f"TBKQ - {'en' if is_en else 'viet'} - vi sinh - {v.code}.docx")
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)              # tên handler phòng sạch (file do code tạo)
    print(f"[vi_sinh] TBKQ {'EN' if is_en else 'VN'} -> {dst}")
    return dst


def build_bckq(v: V, d, layout) -> str:
    from docx import Document
    from Core.Builders.bckq_builder import BCKQBuilder
    from Core.Builders.tag_context import PLACEHOLDER
    from Core.Builders.assessment_table import summary_table, unassessed, legend, legend_paragraph
    from Core.Tools.kqtn_late import tre_han_text
    cfg, cl = v.cfg, v.client
    bk = cfg.get("bckq") or {}
    out = BCKQBuilder(d).build(out_name=f"BCKQ - 1 - vi sinh - {v.code}.docx")
    doc = Document(out)
    body_el = doc.element.body
    kids = list(body_el.iterchildren())
    h1 = next(el for el in kids if el.tag == _qn("w:p") and _ptext(el).strip().startswith("Nội dung thực hiện"))
    h2 = next(el for el in kids if el.tag == _qn("w:p") and _ptext(el).strip().startswith("Kết quả đo đạc"))
    gdv = next(el for el in kids if el.tag == _qn("w:p") and _ptext(el).strip().startswith("Báo cáo của GĐV"))
    text_proto = copy.deepcopy(h1.getnext())
    i1, i2, ig = kids.index(h1), kids.index(h2), kids.index(gdv)
    for el in kids[i1 + 1:i2] + kids[i2 + 1:ig]:
        body_el.remove(el)

    b = Body(doc, text_proto, 13)
    b.sect = h2
    b.para(f"- Các vị trí lấy mẫu và chỉ tiêu phân tích được chỉ định bởi đại diện {cl.name_vn}, cụ thể như sau:",
           keep_next=True)
    location_table(v, b, bckq=True, row_height=400)
    if bk.get("mo_ta_lay_mau"):
        b.para(bk["mo_ta_lay_mau"], space_before=6)
    if bk.get("trang_thai"):
        b.para(bk["trang_thai"])
    if layout:     # sơ đồ trước ảnh (143038 05/12/2026: ảnh trước sơ đồ để trống 20 % cuối trang 2)
        diagram_block(v, b, layout["vn"], False, (cfg.get("so_do") or {}).get("rong_bckq_cm", 12.5))
    a = cfg.get("anh") or {}
    if a:
        b.para("- Hình ảnh các vị trí lấy mẫu:", keep_next=True)
        photo_grid2(v, b, a.get("rong_bckq", 7.0))

    b.sect = gdv
    sec_no = 0
    if "air" in v.kinds:
        sec_no += 1
        s = v.sec("air")
        kq, blank = s.get("kqtn") or {}, s.get("blank") or {}
        data = v.rows["air"]
        n_air = len(data)
        has_blank = bool(blank)
        b.para(f"4.6.{sec_no} Kết quả lấy mẫu vi sinh không khí", bold=True, keep_next=True)
        t = b.table(1 + n_air + (1 if has_blank else 0), 4, [34, 16, 22, 28], header_rows=1, size=13)
        for j, h in enumerate(["Vị trí lấy mẫu", "Ký hiệu mẫu", "KQTN (CFU/ đĩa)", "KQTT (CFU/ m³)"]):
            cell_text(t, t.rows[0].cells[j], h)
        for k, (sym, no, room, pos, _pe, _v) in enumerate(data, start=1):
            cell_text(t, t.rows[k].cells[0], f"{room} - {pos}", align="left")
            cell_text(t, t.rows[k].cells[1], sym)
        last = n_air + (1 if has_blank else 0)
        if has_blank:
            cell_text(t, t.rows[last].cells[0], "Mẫu Blank", align="left")
            cell_text(t, t.rows[last].cells[1], str(blank["mau"]))
        cell_text(t, t.rows[1].cells[2].merge(t.rows[last].cells[2]),
                  f"Xem tại phiếu KQTN số {kq.get('so') or PLACEHOLDER} ngày {kq.get('ngay') or PLACEHOLDER}")
        cell_text(t, t.rows[1].cells[3].merge(t.rows[n_air].cells[3]),
                  f"Xem tại phiếu Tính toán kết quả vi sinh vật trong không khí số {v.code}/Vi sinh ngày "
                  f"{cfg['sample_date']}")
        _keep_rows(t._tbl.findall(_qn("w:tr"))[:-1])
        feller = "sau hiệu chỉnh theo bảng Conversion của thiết bị Buck Bio-Culture B30120 " if s.get("feller_lo") \
            else ""
        b.para(f"- KQTT (CFU/m³) = KQTN {feller}chia thể tích không khí được lấy mẫu ({v.lit} lít).",
               space_before=6)
        b.para("- KQTN được biểu thị < 1 CFU/ đĩa → không phát hiện vi sinh vật mục tiêu trong thể tích không khí "
               f"được lấy mẫu ({v.lit} lít) ~ < {v.air_lod} CFU/ m³.")
        if has_blank:
            b.para(f"- KQTN của mẫu Blank (đĩa {blank['mau']}): {blank.get('kq') or PLACEHOLDER}")
    if "bm" in v.kinds:
        sec_no += 1
        s = v.sec("bm")
        kq, blank = s.get("kqtn") or {}, s.get("blank") or {}
        data = v.rows["bm"]
        b.para(f"4.6.{sec_no} Kết quả lấy mẫu vi sinh trên bề mặt", bold=True, keep_next=True,
               space_before=6 if sec_no > 1 else None)
        t = b.table(3 if blank else 2, 3, [34, 26, 40], header_rows=1, size=13)
        for j, h in enumerate(["Nội dung", "Ký hiệu mẫu", f"KQTN ({v.unit_bm})"]):
            cell_text(t, t.rows[0].cells[j], h)
        cell_text(t, t.rows[1].cells[0], "Vi sinh bề mặt")
        cell_text(t, t.rows[1].cells[1], f"{data[0][0]} → {data[-1][0]}")
        c = t.rows[1].cells[2]
        if blank:
            cell_text(t, t.rows[2].cells[0], "Mẫu Blank")
            cell_text(t, t.rows[2].cells[1], str(blank["mau"]))
            c = c.merge(t.rows[2].cells[2])
        cell_text(t, c, f"Xem tại phiếu KQTN số {kq.get('so') or PLACEHOLDER} ngày {kq.get('ngay') or PLACEHOLDER}")
        _keep_rows(t._tbl.findall(_qn("w:tr")))
        first = True
        if blank:
            b.para(f"- KQTN của mẫu Blank (đĩa {blank['mau']}): {blank.get('kq') or PLACEHOLDER}", space_before=6)
            first = False
        if s.get("ghi_chu_bckq"):
            b.para(s["ghi_chu_bckq"], space_before=6 if first else None)

    # Đánh giá — khớp TBKQ, ghi căn cứ (AGENTS mục 7); bảng tổng hợp đánh giá (04/12/2026)
    has_lim = any(v.lim(k) for k in v.kinds)
    dan = bk.get("danh_gia_dan") or (f"- Đánh giá: theo mức quy định do đại diện {cl.name_vn} cung cấp:"
                                      if has_lim else "- Đánh giá:")
    b.para(dan, keep_next=True, space_before=6)
    rows = []
    names = {"air": "Tổng số vi sinh vật hiếu khí trong không khí", "bm": "Tổng số vi sinh vật hiếu khí trên bề mặt"}
    for stt, kind in enumerate(v.kinds, start=1):
        lim = v.lim(kind)
        unit = lim["don_vi"] if lim else ("CFU/m³" if kind == "air" else v.unit_bm_tb)
        rows.append({"stt": str(stt), "ten": f"{names[kind]}, {unit}", "cha": True})
        for r, val in zip(v.rows[kind], v.results(kind)):
            ok = None if (not lim or PLACEHOLDER in val) else num(val) <= lim["chap_nhan"]
            rows.append({"stt": "", "ten": f"Vị trí {r[0]}", "kq": val,
                         "muc": v.limit_text(kind, False) if lim else "-", "dg": ok})
    tbl = summary_table(doc, rows, has_assessment=has_lim)
    b.emit(tbl)
    if unassessed(rows):
        b.emit(legend_paragraph(text_proto, legend(no_limit=True)))
    b.para("Gửi mẫu thử nghiệm:", bold=True, keep_next=True, space_before=6)
    yc = cfg.get("ngay_yc_kqtn") or PLACEHOLDER
    many = len(v.kinds) > 1
    for stt, kind in zip("abc", v.kinds):
        k = v.sec(kind).get("kqtn") or {}
        so_, ngay = k.get("so") or PLACEHOLDER, k.get("ngay") or PLACEHOLDER
        gui = k.get("ngay_gui_mau") or cfg["sample_date"]
        b.para(f"{stt + '. ' if many else ''}Phiếu KQTN số {so_} ngày {ngay}", keep_next=True)
        b.para(f"Ngày gửi mẫu: {gui}", keep_next=True)
        b.para(f"Ngày yêu cầu cấp KQTN: {yc}", keep_next=True)
        b.para(f"Ngày nhận KQTN: {k.get('ngay_nhan') or ngay}", keep_next=True)
        tre = (PLACEHOLDER if PLACEHOLDER in (ngay, gui)
               else tre_han_text(ngay, gui, cfg.get("ngay_yc_kqtn"), PLACEHOLDER))
        b.para(f"KQTN có trễ hạn so với yêu cầu của GĐV hay không? {tre}")

    _keep(h2)
    for p in doc.paragraphs:
        if p.text.strip().startswith(("Báo cáo của GĐV", "Gửi mẫu thử nghiệm", "- Hình ảnh")):
            p.paragraph_format.keep_with_next = True
    _highlight_placeholders(doc)
    doc.save(out)
    print(f"[vi_sinh] BCKQ -> {out}")
    return out


def build_excel(v: V):
    """Phiếu tính toán vi sinh không khí (chỉ bảng số liệu — AGENTS mục 11); bảng Conversion Buck ở sheet ẩn."""
    if "air" not in v.kinds:
        return None
    from Core.Tools.cleanroom_calc import CleanroomCalcBook, LEFT
    s = v.sec("air")
    holes = s.get("feller_lo")
    lim = v.lim("air")
    sheet = "BuckConversion"
    book = CleanroomCalcBook()
    ws = book.extra_sheet("Vi sinh", so=f"{v.code}/Vi sinh", date=v.cfg["sample_date"],
                          widths=(5, 40, 8, 8, 9, 8, 7, 12, 14, 11, 12, 10),
                          title="TÍNH TOÁN KẾT QUẢ VI SINH VẬT TRONG KHÔNG KHÍ", title_rows="1:2")
    for c, lbl in enumerate(("STT", "Vị trí lấy mẫu", "Ký hiệu mẫu", "Số đĩa (BBLM)", "Lưu lượng, L/phút",
                             "Thời gian, phút", "Thể tích, L",
                             "KQTN tổng số VSV hiếu khí, CFU/đĩa",
                             "Sau hiệu chỉnh theo bảng Conversion Buck B30120, CFU/đĩa", "Kết quả, CFU/m³",
                             "Mức quy định (KH), CFU/m³", "Đánh giá"), 1):
        book.put(ws, 1, c, lbl, bold=True)
    ws.row_dimensions[1].height = 78
    tbl = f"{sheet}!$A$2:$B${holes + 1}" if holes else None
    for i, (sym, no, room, pos, _pe, cfu) in enumerate(v.rows["air"]):
        r = 2 + i
        book.put(ws, r, 1, i + 1)
        book.put(ws, r, 2, f"{v.room(room, False)} - {pos}", align=LEFT)
        book.put(ws, r, 3, sym)
        book.put(ws, r, 4, no)
        book.put(ws, r, 5, s.get("luu_luong_lpm", 100))
        book.put(ws, r, 6, s.get("phut", 2))
        book.put(ws, r, 7, f"=E{r}*F{r}")
        book.put(ws, r, 8, cfu if cfu is not None else "")
        book.put(ws, r, 9, f'=IF(H{r}="","",IF(OR(H{r}="< 1",H{r}=0),"< 1",VLOOKUP(H{r},{tbl},2,FALSE)))' if tbl
                 else f'=IF(H{r}="","",IF(OR(H{r}="< 1",H{r}=0),"< 1",H{r}))')
        book.put(ws, r, 10, f'=IF(I{r}="","",IF(I{r}="< 1","< "&ROUND(1000/$G{r},0),ROUND(I{r}*1000/$G{r},0)))',
                 fmt="0")
        if lim:
            book.put(ws, r, 11, f"≤ {lim['chap_nhan']}")
            book.put(ws, r, 12, f'=IF(J{r}="","",IF(ISNUMBER(J{r}),IF(J{r}<={lim["chap_nhan"]},"Đạt","Không đạt"),'
                                f'"Đạt"))')
        else:
            book.put(ws, r, 11, "-")
            book.put(ws, r, 12, "-")
    if holes:
        wb_ = book.wb.create_sheet(sheet)
        wb_["A1"], wb_["B1"], wb_["C1"], wb_["D1"], wb_["E1"] = \
            "r (CFU/đĩa)", "Pr (sau hiệu chỉnh)", "Σ 1/(N-i+1)", "N (số lỗ)", holes
        for k in range(1, holes + 1):
            r = k + 1
            wb_[f"A{r}"] = k
            wb_[f"C{r}"] = "=ROUND(1/$E$1,6)" if k == 1 else f"=ROUND(C{r - 1}+1/($E$1-A{r}+1),6)"
            wb_[f"B{r}"] = f"=ROUND(C{r}*$E$1,0)"
        wb_.sheet_state = "hidden"
    out = os.path.join(v.inp, "ThucHien", f"{v.code} - TinhToanViSinh.xlsx")
    book.save(out)
    print(f"[vi_sinh] Excel -> {out}")
    return out


def run(cfg: dict, pdf: bool = False, only=None, tao_lai_so_do: bool = False, **_):
    from Core.Tools.qa_check import check_single_docx
    cfg = dict(cfg)
    cfg["_input"] = os.path.join(WORKSPACE, "Input", cfg["code"][-6:])
    v = V(cfg)
    for k in v.kinds:
        print(f"[vi_sinh] {v.code} {KEY[k]}: {v.results(k)} -> đạt {v.all_ok(k) if v.lim(k) else '-'}")
    layout = build_layout(v, overwrite=tao_lai_so_do)
    d = make_dossier(v)
    d.ensure_output_directories()
    if cfg.get("edoc"):
        from Core.Tools.scan_splitter import write_edoc
        write_edoc(v.inp, v.code6, {k: [(os.path.normpath(os.path.join(v.inp, f)), p) for f, p in val]
                                    for k, val in cfg["edoc"].items()})
    langs = cfg.get("ngon_ngu") or ["vn", "en"]
    docs = [build_bckq(v, d, layout)] + [build_tbkq(v, d, lg == "en", layout) for lg in langs]
    xlsx = build_excel(v)
    if pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(d).export_files(docs)
        if xlsx:
            PDFExporter(d).export_excel_files([xlsx])
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=v.code).get('status')}\t{os.path.basename(p)}")
    return docs + ([xlsx] if xlsx else [])
