# -*- coding: utf-8 -*-
"""Bảng tổng hợp đánh giá trong BCKQ (người dùng yêu cầu 04/12/2026, mọi hồ sơ — AGENTS mục 7).

Bảng 5 cột ``STT | Chỉ tiêu | Kết quả | Mức quy định | Đánh giá`` đặt ngay dưới dòng ``- Đánh giá:``;
có bảng thì **bỏ** các dòng chữ ``+ Chỉ tiêu phù hợp / không phù hợp / không đánh giá`` (người dùng 04/12/2026:
"nếu đã có bảng đánh giá thì không cần thể hiện 3 đầu mục"), thay bằng 1 dòng ``Ghi chú:`` dưới bảng nói rõ dấu ``-``
(``legend``) khi có ô ``-``.
Cột Đánh giá: ``Phù hợp`` / ``Không phù hợp`` (in đậm, cùng kết quả) / ``-`` (không có mức, hoặc hồ sơ không
đánh giá — khi đó cột Mức quy định cũng ``-``).

Dòng truyền vào ``summary_table`` (dict):
    {"nhom": "1) Tủ … - số …"}                              dòng tiêu đề nhóm, gộp đủ 5 cột, in đậm
    {"stt": "4", "ten": "Đo độ ồn", "cha": True}            dòng chỉ tiêu cha, tên gộp 4 cột còn lại
    {"stt": "", "ten": "Độ ồn khi vận hành", "kq": "62,5 dBA", "muc": "≤ 65,0 dBA", "dg": "Đạt"}
Ô STT để trống ngay dưới một dòng có STT -> gộp dọc với dòng đó (AGENTS mục 3).
"""

import copy
import re

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

HEADERS = ("STT", "Chỉ tiêu", "Kết quả", "Mức quy định", "Đánh giá")
WIDTHS_PCT = (7, 31, 22, 24, 16)
PASS, FAIL, NONE = "Phù hợp", "Không phù hợp", "-"
_MARK_RE = re.compile(r"\s*(⁽[⁰¹²³⁴⁵⁶⁷⁸⁹]+⁾|\(\*{1,2}\)|\^\(\d\))")
_TCPR_ORDER = [qn(x) for x in ("w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders", "w:shd",
                                "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")]
_NO_LIMIT = ("", "-", "không quy định", "not specified", "n/a", "none")


def verdict(text, has_limit: bool = True) -> str:
    """'Đạt' / 'Pass' / True -> Phù hợp; 'Không đạt' / False -> Không phù hợp; còn lại '-'."""
    if text is True:
        return PASS
    if text is False:
        return FAIL
    t = str(text or "").strip().lower()
    if t in ("không đạt", "fail", "không phù hợp", "did not comply", "not pass"):
        return FAIL
    if has_limit and t in ("đạt", "pass", "phù hợp", "comply", "complied"):
        return PASS
    return NONE


def clean_limit(text) -> str:
    """Bỏ ký hiệu ghi chú ⁽¹⁾ / (*) và gạch đầu dòng thừa; mức trống / 'Không quy định' -> '-'."""
    t = _MARK_RE.sub("", str(text or ""))
    lines = [x.strip() for x in t.splitlines() if x.strip()]
    t = "\n".join(lines).strip()
    return "-" if t.lower().rstrip(".") in _NO_LIMIT else t


def unassessed(rows) -> bool:
    """Có dòng số liệu mà cột Đánh giá ra '-' (không có mức quy định)."""
    for r in rows:
        if r.get("nhom") or r.get("cha"):
            continue
        if verdict(r.get("dg"), has_limit=clean_limit(r.get("muc")) != NONE) == NONE:
            return True
    return False


def legend(no_limit: bool = False, khong_dg: str = "") -> str:
    """Dòng ghi chú ngay dưới bảng — nói rõ dấu '-' (thay 3 dòng chữ phù hợp / không phù hợp / không đánh giá,
    người dùng 04/12/2026). khong_dg: '' (không có), 'all' (cả hồ sơ), hoặc '1), 3)' (các tủ không đánh giá)."""
    parts = []
    if khong_dg:
        who = "Hồ sơ" if khong_dg == "all" else f"Tủ {khong_dg}"
        parts.append(f"{who} không thể hiện đánh giá, cột Mức quy định và Đánh giá ghi “-”")
    if no_limit:
        parts.append(("c" if parts else "C") + "hỉ tiêu không có mức quy định thì không đánh giá, cột Đánh giá ghi “-”")
    return ("Ghi chú: " + "; ".join(parts) + ".") if parts else ""


def legend_paragraph(anchor_p, text: str):
    """Đoạn ghi chú (13pt nghiêng, căn trái) cùng định dạng đoạn anchor_p (w:p)."""
    p = copy.deepcopy(anchor_p)
    for ch in [c for c in p if c.tag != qn("w:pPr")]:
        p.remove(ch)
    ppr = p.find(qn("w:pPr"))
    if ppr is not None:
        for tag in ("w:numPr", "w:ind"):
            for x in ppr.findall(qn(tag)):
                ppr.remove(x)
    para = Paragraph(p, None)
    pf = para.paragraph_format
    pf.left_indent = pf.first_line_indent = Pt(0)
    pf.space_before = Pt(3)
    pf.keep_with_next = False
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = para.add_run(text)
    r.italic = True
    r.bold = False
    return p


def _set_text(cell, text, bold=False, align="center", size=13):
    tc = cell._tc
    for p in list(tc.findall(qn("w:p")))[1:]:
        tc.remove(p)
    p = cell.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    lines = str(text if text is not None else "").split("\n")
    first = True
    for line in lines:
        if not first:
            q = copy.deepcopy(p._p)
            for ch in [c for c in q if c.tag != qn("w:pPr")]:
                q.remove(ch)
            tc.append(q)
            p = Paragraph(q, cell)
        first = False
        run = p.add_run(line)
        run.bold = bold
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        rf = run._r.get_or_add_rPr().get_or_add_rFonts()
        for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(k), "Times New Roman")
    for p in cell.paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.LEFT
        pf = p.paragraph_format
        pf.space_before = Pt(2)
        pf.space_after = Pt(2)
        pf.line_spacing = 1.0
        pf.left_indent = pf.right_indent = pf.first_line_indent = Pt(0)


def _tc_pr(tc, tag):
    pr = tc.get_or_add_tcPr()
    el = pr.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        pr.append(el)
    return el


def _span(row, start: int, n: int):
    """Gộp ngang n ô từ ô start (bỏ các w:tc thừa)."""
    tcs = row._tr.findall(qn("w:tc"))
    for tc in tcs[start + 1:start + n]:
        row._tr.remove(tc)
    gs = _tc_pr(tcs[start], "w:gridSpan")
    gs.set(qn("w:val"), str(n))
    w = tcs[start].tcPr.find(qn("w:tcW"))
    if w is not None:
        w.set(qn("w:w"), str(sum(round(50 * x) for x in WIDTHS_PCT[start:start + n])))


def _row_pr(tr, tag, **attrs):
    pr = tr.get_or_add_trPr()
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn(k), v)
    pr.append(el)


def summary_table(doc, rows, has_assessment: bool = True, keep_first: int = 2, ten_cot: str = "Chỉ tiêu"):
    """Dựng bảng tổng hợp đánh giá, trả về phần tử w:tbl đã tách khỏi body (chèn vào chỗ cần bằng addprevious)."""
    t = doc.add_table(rows=1 + len(rows), cols=len(HEADERS))
    tbl = t._tbl
    tbl.getparent().remove(tbl)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = tbl.tblPr
    for tag in ("w:tblW", "w:tblBorders", "w:tblLayout", "w:tblStyle"):
        for x in tblPr.findall(qn(tag)):
            tblPr.remove(x)
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), "5000")
    tw.set(qn("w:type"), "pct")
    tblPr.append(tw)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "000000")
        borders.append(b)
    tblPr.append(borders)
    mar = OxmlElement("w:tblCellMar")
    for side in ("left", "right"):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), "85")
        m.set(qn("w:type"), "dxa")
        mar.append(m)
    tblPr.append(mar)
    for gc, w in zip(tbl.tblGrid.findall(qn("w:gridCol")), WIDTHS_PCT):
        gc.set(qn("w:w"), str(round(9355 * w / 100)))
    for row in t.rows:
        for tc, w in zip(row._tr.findall(qn("w:tc")), WIDTHS_PCT):
            pr = tc.get_or_add_tcPr()
            old = pr.find(qn("w:tcW"))
            if old is not None:
                pr.remove(old)
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(round(50 * w)))
            tcW.set(qn("w:type"), "pct")
            pr.insert(0, tcW)
            _tc_pr(tc, "w:vAlign").set(qn("w:val"), "center")
        _row_pr(row._tr, "w:cantSplit")
        _row_pr(row._tr, "w:trHeight", **{"w:val": "440", "w:hRule": "atLeast"})

    hdr = t.rows[0]
    _row_pr(hdr._tr, "w:tblHeader")
    for c, h in zip(hdr.cells, (HEADERS[0], ten_cot) + HEADERS[2:]):
        _set_text(c, h, bold=True)

    prev_has_stt = False
    for i, spec in enumerate(rows, start=1):
        row = t.rows[i]
        cells = row.cells
        if spec.get("nhom"):
            _set_text(cells[0], spec["nhom"], bold=True, align="left")
            _span(row, 0, len(HEADERS))
            prev_has_stt = False
            continue
        stt = str(spec.get("stt") or "").strip()
        _set_text(cells[0], stt)
        tc0 = row._tr.findall(qn("w:tc"))[0]
        if stt:
            nxt = rows[i] if i < len(rows) else None
            if nxt is not None and not nxt.get("nhom") and not str(nxt.get("stt") or "").strip():
                _tc_pr(tc0, "w:vMerge").set(qn("w:val"), "restart")
            prev_has_stt = True
        elif prev_has_stt:
            _tc_pr(tc0, "w:vMerge")
        if spec.get("cha"):
            _set_text(cells[1], spec.get("ten", ""), align="left")
            _span(row, 1, len(HEADERS) - 1)
            continue
        if has_assessment:
            muc = clean_limit(spec.get("muc"))
            dg = verdict(spec.get("dg"), has_limit=muc != "-")
        else:
            muc, dg = NONE, NONE
        bad = dg == FAIL
        _set_text(cells[1], spec.get("ten", ""), align="left")
        _set_text(cells[2], spec.get("kq") or "-", bold=bad)
        _set_text(cells[3], muc)
        _set_text(cells[4], dg, bold=bad)

    for tc in tbl.iter(qn("w:tc")):                       # thứ tự con của w:tcPr theo schema (Word kén)
        pr = tc.tcPr
        kids = sorted(pr, key=lambda e: _TCPR_ORDER.index(e.tag) if e.tag in _TCPR_ORDER else 99)
        for e in kids:
            pr.append(e)
    trs = tbl.findall(qn("w:tr"))
    for tr in trs[:1 + keep_first] + trs[-2:-1]:          # tiêu đề + 2 dòng đầu, 2 dòng cuối đi liền
        for p in tr.iter(qn("w:p")):
            Paragraph(p, None).paragraph_format.keep_with_next = True
    return tbl
