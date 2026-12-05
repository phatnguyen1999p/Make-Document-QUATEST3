# -*- coding: utf-8 -*-
"""
mtld_form.py — Hàm dùng chung khi dựng báo cáo QTMTLĐ theo FORM MTLĐ riêng (form 2025 của QUATEST 3,
vd `MTLD/334N2.25DG - KTN Biên Hoà/334 - TBKQ/334-TBKQ (ban in).docx`; script `build_mtld_catlai_2026.py`,
`build_138842.py`). AGENTS.md mục 8C "Môi trường lao động".

- `date_line(today)` / `fit_one_line(cell)`: dòng "Thành phố Hồ Chí Minh, ngày dd tháng mm năm yyyy" ghi đủ
  (không viết tắt "TP.HCM" như form 2025 — AGENTS mục 15) và nằm trọn 1 dòng: bỏ lề trái của ô (ô 5778 twips,
  chữ 13pt nghiêng cần ~5608 twips) — người dùng báo 05/12/2026 (138842: "2026 bị rớt xuống dòng").
- `no_bullet(cell)`: dòng thiết bị tiếp theo cùng nhóm (cột nhóm để trống) không có chấm đầu dòng — form đánh
  số tự động ở ô đầu dòng (người dùng báo 05/12/2026: "dư các .").
- `remove_between(body, first, last)`: xóa khối thân văn bản, giữ đoạn mang ngắt section.
- `drop_empty_sections(body)`: bỏ section chỉ còn đoạn trống (sau khi xóa bảng) — tránh trang trắng.
- `keep_heading(doc, text)`: tiêu đề mục đi liền vài hàng đầu của bảng ngay sau (không mồ côi cuối trang).
"""
from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

PLACE_VN = "Thành phố Hồ Chí Minh"


def date_line(today, place: str = PLACE_VN) -> str:
    return f"{place}, ngày {today.day:02d} tháng {today.month:02d} năm {today.year}"


def set_cell_margin(cell, **sides):
    """Lề ô (twips): set_cell_margin(cell, left=0, right=108)."""
    tcPr = cell._tc.get_or_add_tcPr()
    mar = tcPr.find(qn("w:tcMar"))
    if mar is None:
        mar = OxmlElement("w:tcMar")
        tcPr.append(mar)
    for side, v in sides.items():
        e = mar.find(qn(f"w:{side}"))
        if e is None:
            e = OxmlElement(f"w:{side}")
            mar.append(e)
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")


def fit_one_line(cell):
    """Ô dòng địa danh, ngày (căn phải): bỏ lề trái để chữ đủ nằm 1 dòng."""
    set_cell_margin(cell, left=0)


def no_bullet(cell):
    """Tắt đánh số / chấm đầu dòng của mọi đoạn trong ô (numId = 0, đè cả đánh số theo style)."""
    for p in cell.paragraphs:
        pPr = p._p.get_or_add_pPr()
        for np_ in pPr.findall(qn("w:numPr")):
            pPr.remove(np_)
        numPr = OxmlElement("w:numPr")
        for tag in ("w:ilvl", "w:numId"):
            e = OxmlElement(tag)
            e.set(qn("w:val"), "0")
            numPr.append(e)
        style = pPr.find(qn("w:pStyle"))
        if style is None:
            pPr.insert(0, numPr)
        else:
            style.addnext(numPr)


def equipment_row(cells, group: str):
    """Dòng danh sách thiết bị / yếu tố: cột nhóm trống -> bỏ chấm đầu dòng ở 2 ô đầu."""
    if not group.strip():
        for c in cells[:2]:
            no_bullet(c)


def remove_between(body, first, last):
    """Xóa các phần tử thân văn bản từ `first` tới `last` (cả hai), giữ đoạn mang ngắt section."""
    els, on = [], False
    for el in list(body.iterchildren()):
        if el is first:
            on = True
        if on:
            els.append(el)
        if el is last:
            break
    for el in els:
        if el.xpath(".//w:sectPr"):
            continue
        body.remove(el)


def drop_empty_sections(body):
    """Section chỉ còn đoạn trống (kể cả đoạn chỉ có ngắt trang) -> bỏ, tránh trang trắng."""
    els = list(body.iterchildren())
    sect_idx = [i for i, el in enumerate(els) if el.tag == qn("w:p") and el.xpath("./w:pPr/w:sectPr")]
    prev = -1
    for i in sect_idx:
        mid = els[prev + 1:i + 1]
        if prev >= 0 and all(el.tag == qn("w:p") and not el.xpath("string(.)").strip()
                             and not el.xpath(".//w:drawing | .//w:pict") for el in mid):
            for el in mid:
                body.remove(el)
        else:
            prev = i


def keep_heading(doc, text: str, rows: int = 3):
    """Tiêu đề mục bắt đầu bằng `text` (và các đoạn sau nó) đi liền `rows` hàng đầu của bảng ngay sau."""
    for p in doc.paragraphs:
        if not p.text.strip().startswith(text):
            continue
        p.paragraph_format.keep_with_next = True
        el = p._p.getnext()
        while el is not None and el.tag == qn("w:p"):
            Paragraph(el, p._parent).paragraph_format.keep_with_next = True
            el = el.getnext()
        if el is not None and el.tag == qn("w:tbl"):
            for tr in el.findall(qn("w:tr"))[:rows]:
                for pp in tr.iter(qn("w:p")):
                    Paragraph(pp, p._parent).paragraph_format.keep_with_next = True
