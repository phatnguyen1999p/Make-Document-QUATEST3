# -*- coding: utf-8 -*-
"""
Ghi tuần tự các khối vào DOCX — đoạn văn theo khuôn, bảng, ảnh, bảng "Ghi chú / Note" — dùng chung cho bộ dựng
nước / bùn thải (``build_nuoc_mau``, ``nuoc_common``) và vi sinh (``Core/Engines/vi_sinh.py``).

Gộp 19/12/2026 từ hai bản gần giống nhau (``build_nuoc_mau.Body / cell_text / note_table`` và
``vi_sinh.Body / cell_text / note_rows``). Chỗ hai bản khác nhau giữ thành tùy chọn để bản dựng không đổi:

    tùy chọn               nước (mặc định)              vi sinh
    hl_placeholder         False (tô vàng làm sau)      True: '………' thành run riêng, tô vàng ngay (AGENTS mục 13)
    full_fonts             True: rFonts đủ 4 thuộc tính  False: chỉ font.name
    first_line_zero        True: đoạn thụt đầu dòng 0    False: giữ thụt của khuôn (trừ khi có indent_cm)
    cant_split             True: hàng bảng không ngắt    False
    cell_reset_indent      True: ô bảng thụt 0           False
    note: sup_marker       True: '(n)' chỉ số trên       False (style_note_tables làm sau)
    note: drop_right_indent True: bỏ thụt phải khuôn     False

Chữ ``^(n)`` trong đoạn / ô -> ``(n)`` chỉ số trên (AGENTS mục 3).
"""
import copy
import re

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm
from docx.text.paragraph import Paragraph

from .styles import set_cell_shading
from .tables import (format_table_structure, add_tbl_header, add_cant_split, set_table_autofit_window,
                     insert_image_to_cell)

FONT = "Times New Roman"
PLACEHOLDER = "………"          # = Core.Builders.tag_context.PLACEHOLDER (Styling không nhập Builders)
TABLE_TWIPS = 9355              # bề ngang vùng chữ A4 của các template (twips) — độ rộng cột tính theo %


def set_rfonts(r, full=True):
    """Font Times New Roman cho run; ``full`` thêm cả cs / eastAsia (không chỉ ascii / hAnsi)."""
    r.font.name = FONT
    if not full:
        return
    rpr = r._r.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)


def highlight_run(run):
    rpr = run._r.get_or_add_rPr()
    if rpr.find(qn("w:highlight")) is None:
        h = OxmlElement("w:highlight")
        h.set(qn("w:val"), "yellow")
        rpr.append(h)


def add_runs(p, text, size, bold=False, italic=False, *, hl_placeholder=False, full_fonts=True):
    """Ghi chữ vào đoạn: '^(n)' -> '(n)' chỉ số trên; ``hl_placeholder``: '………' thành run riêng tô vàng."""
    for i, piece in enumerate(re.split(r"\^(\(\d\))", str(text))):
        if not piece:
            continue
        subs = piece.split(PLACEHOLDER) if hl_placeholder and i % 2 == 0 else [piece]
        for k, sub in enumerate(subs):
            chunks = ([(PLACEHOLDER, True)] if k else []) + ([(sub, False)] if sub else [])
            for txt, is_ph in chunks:
                r = p.add_run(txt)
                r.font.size, r.bold, r.italic = Pt(size), bold, italic
                set_rfonts(r, full_fonts)
                if i % 2 == 1:
                    r.font.superscript = True
                if is_ph:
                    highlight_run(r)


def add_mixed(p, parts, size, **kw):
    """parts = [(text, bold, italic), …]."""
    for text, b, it in parts:
        add_runs(p, text, size, b, it, **kw)


def keep(p_el, lines=False):
    """keepNext (hoặc keepLines) cho đoạn."""
    pPr = p_el.get_or_add_pPr()
    tag = "w:keepLines" if lines else "w:keepNext"
    if pPr.find(qn(tag)) is None:
        pPr.insert(0, OxmlElement(tag))


def keep_rows(rows):
    """keepNext cho mọi đoạn trong các hàng bảng (giữ khối hàng cùng trang)."""
    for tr in rows:
        for p_el in tr.iter(qn("w:p")):
            keep(p_el)


def cell_text(cell, text, bold=False, italic=False, align="center", size=13, *, gap=1, reset_indent=True,
              hl_placeholder=False, full_fonts=True):
    """Ghi chữ vào ô (mỗi dòng '\\n' một đoạn), căn giữa dọc; ``gap`` = khoảng trước / sau đoạn (pt)."""
    for p in list(cell.paragraphs)[1:]:
        p._p.getparent().remove(p._p)
    p0 = cell.paragraphs[0]
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    for i, line in enumerate(str(text).split("\n")):
        p = p0 if i == 0 else cell.add_paragraph()
        p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT}[align]
        pf = p.paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(gap), Pt(gap), 1.0
        if reset_indent:
            pf.left_indent = pf.first_line_indent = Cm(0)
        add_runs(p, line, size, bold, italic, hl_placeholder=hl_placeholder, full_fonts=full_fonts)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def note_rows(proto, lines, *, sup_marker=True, drop_right_indent=True):
    """Bảng 'Ghi chú / Note' chép từ bảng khuôn: dòng nhãn + mỗi ghi chú một dòng (ký hiệu | nội dung). Ô giữ định
    dạng run đầu của khuôn; nội dung nhiều dòng ('\\n') thành nhiều đoạn. Chỉ dựng phần tử, chưa chèn vào văn bản."""
    el = copy.deepcopy(proto)
    rows = el.findall(qn("w:tr"))
    item = rows[-1]
    for r in rows[1:]:
        el.remove(r)
    for marker, text in lines:
        tr = copy.deepcopy(item)
        el.append(tr)
        for k, (tc, val) in enumerate(zip(tr.findall(qn("w:tc")), (marker, text))):
            _note_cell(tc, str(val), sup=sup_marker and k == 0 and bool(re.fullmatch(r"\(\d\)", str(val))),
                       drop_right_indent=drop_right_indent)
    return el


def _note_cell(tc, text, sup=False, drop_right_indent=True):
    ps = tc.findall(qn("w:p"))
    base = next((p for p in ps if p.findall(qn("w:r"))), ps[0])
    for p in ps:
        if p is not base:
            tc.remove(p)
    if drop_right_indent:          # khung mẫu thụt phải 590 twips -> ghi chú ngắt sớm, gãy "QCVN 06-/1:2010/BYT" dù ô
        ind = base.find(qn("w:pPr") + "/" + qn("w:ind"))       # còn chỗ (139329, 05/12/2026)
        if ind is not None and ind.get(qn("w:right")):
            del ind.attrib[qn("w:right")]
    runs = base.findall(qn("w:r"))
    proto_r = copy.deepcopy(runs[0]) if runs else OxmlElement("w:r")
    cur = base
    for i, line in enumerate(text.split("\n")):
        if i:
            nxt = copy.deepcopy(base)
            cur.addnext(nxt)
            cur = nxt
        for ch in [c for c in cur if c.tag != qn("w:pPr")]:
            cur.remove(ch)
        r = copy.deepcopy(proto_r)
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
        t.text = line
        r.append(t)
        cur.append(r)


class Body:
    """Ghi tuần tự các khối vào trước ``anchor`` (mặc định: sectPr cuối thân văn bản). ``sect`` là tên cũ của
    ``anchor`` (bộ dựng vi sinh)."""

    def __init__(self, doc, text_proto, size=13, *, hl_placeholder=False, full_fonts=True, first_line_zero=True,
                 cant_split=True, cell_reset_indent=True):
        self.doc, self.proto, self.size = doc, text_proto, size
        self.anchor = doc.element.body.find(qn("w:sectPr"))
        self.hl_placeholder, self.full_fonts = hl_placeholder, full_fonts
        self.first_line_zero, self.cant_split, self.cell_reset_indent = first_line_zero, cant_split, cell_reset_indent

    @property
    def sect(self):
        return self.anchor

    @sect.setter
    def sect(self, el):
        self.anchor = el

    @property
    def run_opts(self):
        return dict(hl_placeholder=self.hl_placeholder, full_fonts=self.full_fonts)

    def emit(self, el):
        self.anchor.addprevious(el)
        return el

    def para(self, text="", bold=False, italic=False, keep_next=False, space_before=None, parts=None,
             indent_cm=None, tab_cm=None, align=None):
        el = copy.deepcopy(self.proto)
        for ch in [c for c in el if c.tag != qn("w:pPr")]:
            el.remove(ch)
        self.emit(el)
        p = Paragraph(el, self.doc._body)
        if parts:
            add_mixed(p, parts, self.size, **self.run_opts)
        else:
            add_runs(p, text, self.size, bold, italic, **self.run_opts)
        pf = p.paragraph_format
        if self.first_line_zero:
            pf.first_line_indent = Cm(0)
        if indent_cm is not None:
            pf.left_indent = Cm(indent_cm)
            if not self.first_line_zero:
                pf.first_line_indent = Cm(0)
        if tab_cm:
            pf.tab_stops.add_tab_stop(Cm(tab_cm))
        if keep_next:
            pf.keep_with_next = True
        if space_before is not None:
            pf.space_before = Pt(space_before)
        if align == "center":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return p

    def table(self, rows, cols, widths_pct, header_rows=1, row_height=440, size=None):
        """Bảng theo % bề ngang; ``header_rows`` hàng đầu lặp tiêu đề + nền xám. Gắn ``t._size`` / ``t._gap`` cho
        ``cell_text`` của bộ dựng vi sinh (gap 1 pt khi hàng >= 440 twips)."""
        t = self.doc.add_table(rows=rows, cols=cols)
        self.emit(t._tbl)
        format_table_structure(t, row_height=row_height)
        for mar in list(t._tbl.iter(qn("w:tcMar"))):     # E51: tcMar 40/40 làm Word cộng thêm ~4,5 pt/dòng
            mar.getparent().remove(mar)
        for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths_pct):
            gc.set(qn("w:w"), str(round(TABLE_TWIPS * w / 100)))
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
            if self.cant_split:
                add_cant_split(row)
        for r in t.rows[:header_rows]:
            add_tbl_header(r)
            for c in r.cells:
                set_cell_shading(c, "D9D9D9")
        t._size = size or self.size
        t._gap = 1 if row_height >= 440 else 0
        return t

    def cell(self, table, cell, text, bold=False, italic=False, align="center"):
        """cell_text theo cỡ chữ / khoảng đoạn của bảng (``table._size`` / ``_gap``) và tùy chọn của Body."""
        cell_text(cell, text, bold, italic, align, getattr(table, "_size", self.size), gap=getattr(table, "_gap", 1),
                  reset_indent=self.cell_reset_indent, **self.run_opts)

    def photo(self, path, width_cm=7.0):
        """Ảnh trong bảng 1 ô (không crop — chỉ đặt chiều rộng, AGENTS mục 3)."""
        t = self.doc.add_table(rows=1, cols=1)
        self.emit(t._tbl)
        set_table_autofit_window(t)
        insert_image_to_cell(t.rows[0].cells[0], path, width=Cm(width_cm))
        add_cant_split(t.rows[0])
        return t

    def note_gap(self):
        """Đoạn ngăn 1 pt giữa bảng kết quả và bảng Ghi chú: không có thì Word gộp 2 bảng (dòng tiêu đề lặp sang
        trang sau trên bảng Ghi chú); line 20 exact, before / after 0 (AGENTS mục 15 [Note Gap])."""
        gap = copy.deepcopy(self.proto)
        for ch in [c for c in gap if c.tag != qn("w:pPr")]:
            gap.remove(ch)
        pPr = gap.get_or_add_pPr() if hasattr(gap, "get_or_add_pPr") else gap.find(qn("w:pPr"))
        for sp_el in pPr.findall(qn("w:spacing")):
            pPr.remove(sp_el)
        sp_el = OxmlElement("w:spacing")
        for a, v in (("w:before", "0"), ("w:after", "0"), ("w:line", "20"), ("w:lineRule", "exact")):
            sp_el.set(qn(a), v)
        pPr.append(sp_el)
        keep(gap)
        return self.emit(gap)


def note_table(body, proto, lines):
    """Bảng Ghi chú kiểu bộ dựng nước: đoạn ngăn 1 pt + bảng (ký hiệu '(n)' chỉ số trên, bỏ thụt phải khuôn), giữ
    mọi hàng trừ hàng cuối cùng trang với hàng sau. Style 11 pt nghiêng làm sau (style_note_tables)."""
    el = note_rows(proto, lines)
    body.note_gap()
    body.emit(el)
    keep_rows(el.findall(qn("w:tr"))[:-1])
    return el
