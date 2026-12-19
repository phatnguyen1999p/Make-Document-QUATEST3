# -*- coding: utf-8 -*-
"""
Kiểu chung cho giá trị KHÔNG PHÙ HỢP trong bảng kết quả (AGENTS mục 3: "giá trị Không đạt in đậm") — mọi loại hồ sơ
(người dùng 19/12/2026: "Nếu có giá trị không phù hợp, thì in đậm giá trị đó, áp dụng style chung mọi hồ sơ").

    is_fail_text(text)        ô Đánh giá ghi không đạt? ('Không đạt', 'Fail', 'Không phù hợp', 'Not comply'…)
    bold_cell(cell)           in đậm mọi run của ô (python-docx _Cell hoặc phần tử w:tc)
    bold_fail_rows(doc)       bảng có cột Đánh giá cuối: dòng ghi không đạt -> in đậm ô kết quả (cột ``value_col``)
    mark_fail(text, ok)       template TAG: gắn dấu ẩn vào giá trị không phù hợp (ok is False) trong dữ liệu điền
    bold_marked(doc)          sau khi điền: xóa dấu ẩn, in đậm ô chứa giá trị đó

Bộ dựng biết kết quả từng ô (vi sinh, nước, khí nén, phòng sạch) gọi ``bold_cell`` ngay chỗ so mức; bảng có cột
Đánh giá (tủ BSC / LAF / tủ hút) dùng ``is_fail_text`` cho ô kết quả cùng dòng.
"""
from docx.oxml.ns import qn

FAIL_TEXTS = {"không đạt", "fail", "failed", "không phù hợp", "not comply", "not complied", "did not comply",
              "non-compliant"}


FAIL_MARK = "\ue0f1"           # ký tự vùng riêng (Private Use) — không in ra, bold_marked xóa đi


def mark_fail(text, ok):
    """Giá trị điền vào template: ``ok is False`` -> gắn dấu ẩn để ``bold_marked`` in đậm sau khi điền."""
    return f"{FAIL_MARK}{text}" if ok is False and str(text) else text


def bold_marked(doc) -> int:
    """Xóa dấu ẩn ``FAIL_MARK`` khỏi văn bản, in đậm ô bảng chứa nó (ngoài bảng: in đậm run). Trả số chỗ."""
    n = 0
    roots = [doc.element.body]
    for t in list(roots[0].iter(qn("w:t"))):
        if not t.text or FAIL_MARK not in t.text:
            continue
        t.text = t.text.replace(FAIL_MARK, "")
        n += 1
        node = t
        while node is not None and node.tag != qn("w:tc"):
            node = node.getparent()
        bold_cell(node if node is not None else t.getparent().getparent())
    return n


def is_fail_text(text) -> bool:
    return str(text or "").strip().rstrip(".").lower() in FAIL_TEXTS


def bold_cell(cell):
    """In đậm mọi run có chữ trong ô (giữ nguyên định dạng khác)."""
    tc = getattr(cell, "_tc", cell)
    for r in tc.iter(qn("w:r")):
        if r.find(qn("w:t")) is None:
            continue
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            from docx.oxml import OxmlElement
            rpr = OxmlElement("w:rPr")
            r.insert(0, rpr)
        for tag in ("w:b", "w:bCs"):
            el = rpr.find(qn(tag))
            if el is None:
                from docx.oxml import OxmlElement
                el = OxmlElement(tag)
                rpr.append(el)
            el.attrib.pop(qn("w:val"), None)
        _order_rpr(rpr)


_RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
              "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
              "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
              "em", "lang", "eastAsianLayout", "specVanish", "oMath"]


def _order_rpr(rpr):
    """Xếp con của rPr đúng thứ tự schema (w:b phải đứng trước w:sz…) — Word báo lỗi file nếu sai thứ tự."""
    rank = {qn("w:" + n): i for i, n in enumerate(_RPR_ORDER)}
    kids = list(rpr)
    kids.sort(key=lambda e: rank.get(e.tag, len(rank)))
    for k in kids:
        rpr.remove(k)
        rpr.append(k)


def bold_fail_rows(doc, value_col=2, min_cols=5):
    """Bảng có cột Đánh giá cuối (tủ BSC / LAF / tủ hút…): dòng ghi không đạt -> in đậm ô kết quả. Trả số ô."""
    n = 0
    for t in doc.tables:
        for r in t.rows:
            cells = r.cells
            if len(cells) >= min_cols and is_fail_text(cells[-1].text) and cells[value_col]._tc is not cells[-1]._tc:
                bold_cell(cells[value_col])
                n += 1
    return n
