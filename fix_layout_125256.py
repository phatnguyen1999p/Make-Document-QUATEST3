# -*- coding: utf-8 -*-
"""
Q326D125256 — tối ưu bố cục phụ lục TBKQ VN (người dùng 30/11/2026: "tối ưu lại trang kết quả, vì đang trống
trang >20%", AGENTS mục 3: chừa trắng mỗi trang < 20 %).

Áp thẳng lên bản TBKQ đã điền KQTN (bản AI 27/11/2026 của máy N2-VietNH, chép từ Z về Input) — build_125256.py
trên máy này chưa có KQTN nên KHÔNG dựng lại từ script đó.

Bản 27/11: Sơ đồ 1 + Sơ đồ 2 xếp dọc (9 cm mỗi sơ đồ) -> bảng bụi "Phòng đặt LAF" rớt sang trang 3, sau đó mỗi
khối (bảng + Ghi chú + Đánh giá) một trang, trang 3/6, 4/6, 5/6 trống ~40 %.
Sửa (30/11/2026): hàng dữ liệu bảng kết quả 440 -> 340 twips (0,6 cm); nới 2 cột đầu bảng bụi / vi sinh cho dòng
"Giới hạn …" bớt dòng; câu kết luận Đánh giá giãn dòng 1,0; tiêu đề 9.x khoảng sau 3 pt -> phụ lục 6 -> 5 trang
(tr. 3 bụi D + vi sinh C, tr. 4 vi sinh D + vận tốc gió, tr. 5 chênh áp). Sơ đồ giữ xếp dọc; `--side` (2 sơ đồ
cạnh nhau) đã thử, không giúp kéo bảng bụi D lên trang 2.
Chỉ chạy trên bản Z gốc 27/11 (chép về Input trước) — chạy lại trên bản đã sửa thì hàng không đổi thêm.

Chạy:  python fix_layout_125256.py          (sửa DOCX)
       python fix_layout_125256.py --pdf    (thêm PDF qua Word + UpChungThu)
"""
import os
import sys
import copy
import argparse

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_ton_tai_Z"))

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

TBKQ = os.path.join(WORKSPACE, "Input", "125256", "TBKQ", "TBKQ - viet - phong sach - Q326D125256.docx")
CERT_DATE = "25/11/2026"     # ngày KQTN (AGENTS mục 2)
DIAG_W_EMU = 8 * 360000      # 8 cm


def _diagram_table(doc):
    for t in doc.element.body.iter(qn("w:tbl")):
        txt = "".join(x.text or "" for x in t.iter(qn("w:t")))
        if "Sơ đồ 1:" in txt and "Sơ đồ 2:" in txt:
            return t
    return None


def side_by_side(doc) -> bool:
    tbl = _diagram_table(doc)
    if tbl is None:
        print("[fix] không thấy bảng sơ đồ")
        return False
    rows = tbl.findall(qn("w:tr"))
    if len(rows) != 2:
        print(f"[fix] bảng sơ đồ đã có {len(rows)} hàng -> bỏ qua (đã sửa?)")
        return False
    c2 = rows[1].find(qn("w:tc"))
    rows[0].append(c2)
    tbl.remove(rows[1])
    # lưới 2 cột 50 %
    grid = tbl.find(qn("w:tblGrid"))
    for g in list(grid):
        grid.remove(g)
    for _ in range(2):
        g = OxmlElement("w:gridCol")
        g.set(qn("w:w"), "4677")
        grid.append(g)
    for tc in rows[0].findall(qn("w:tc")):
        w = tc.find(qn("w:tcPr")).find(qn("w:tcW"))
        w.set(qn("w:w"), "2500")
        w.set(qn("w:type"), "pct")
        # ảnh 8 cm, giữ tỉ lệ
        for ext in tc.iter(qn("wp:extent")):
            cx, cy = int(ext.get("cx")), int(ext.get("cy"))
            ext.set("cx", str(DIAG_W_EMU))
            ext.set("cy", str(round(cy * DIAG_W_EMU / cx)))
        for ext in tc.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}ext"):
            if ext.get("cx"):
                cx, cy = int(ext.get("cx")), int(ext.get("cy"))
                ext.set("cx", str(DIAG_W_EMU))
                ext.set("cy", str(round(cy * DIAG_W_EMU / cx)))
        # ô cuối hàng: bỏ keepNext (bảng sơ đồ không kéo mục sau — AGENTS mục 3)
    for p in tbl.iter(qn("w:p")):
        ppr = p.find(qn("w:pPr"))
        if ppr is not None:
            for kn in ppr.findall(qn("w:keepNext")):
                ppr.remove(kn)
    # ảnh + chú thích cùng ô: giữ liền
    for tc in rows[0].findall(qn("w:tc")):
        ps = tc.findall(qn("w:p"))
        for p in ps[:-1]:
            ppr = p.find(qn("w:pPr"))
            ppr.insert(0, OxmlElement("w:keepNext"))
    print("[fix] Sơ đồ 1, 2 -> 1 hàng 2 cột, 8 cm")
    return True


ROW_TWIPS = 340    # 0,6 cm — hàng dữ liệu 1 dòng (AGENTS mục 3: tối thiểu 0,6 cm)


def _tables_with(doc, key):
    out = []
    for t in doc.element.body.findall(qn("w:tbl")):
        first = t.find(qn("w:tr"))
        if first is not None and key in "".join(x.text or "" for x in first.iter(qn("w:t"))):
            out.append(t)
    return out


def _set_cols(tbl, pcts):
    """pcts: % cột (tổng 5000) -> tcW theo gridSpan + tblGrid."""
    grid = tbl.find(qn("w:tblGrid"))
    total = sum(int(g.get(qn("w:w"))) for g in grid)
    for g, p in zip(grid, pcts):
        g.set(qn("w:w"), str(round(total * p / 5000)))
    for tr in tbl.findall(qn("w:tr")):
        c = 0
        for tc in tr.findall(qn("w:tc")):
            gs = tc.find(qn("w:tcPr")).find(qn("w:gridSpan"))
            span = int(gs.get(qn("w:val"))) if gs is not None else 1
            w = tc.find(qn("w:tcPr")).find(qn("w:tcW"))
            w.set(qn("w:w"), str(sum(pcts[c:c + span])))
            w.set(qn("w:type"), "pct")
            c += span


def _shrink_rows(tbl):
    n = 0
    for tr in tbl.findall(qn("w:tr")):
        h = tr.find(qn("w:trPr")) is not None and tr.find(qn("w:trPr")).find(qn("w:trHeight"))
        if h is not None and h is not False and h.get(qn("w:hRule")) == "atLeast" and int(h.get(qn("w:val"))) in (440, 370):
            h.set(qn("w:val"), str(ROW_TWIPS))
            n += 1
    return n


def compact_tables(doc):
    """Hàng dữ liệu 440 -> 370 twips; nới 2 cột đầu để dòng "Giới hạn …" bớt dòng."""
    for t in _tables_with(doc, "Nồng độ hạt bụi"):
        _set_cols(t, [2000, 1000, 1000, 1000])
        _shrink_rows(t)
    for t in _tables_with(doc, "Tổng số vi sinh vật"):
        _set_cols(t, [1300, 900, 1400, 1400])
        _shrink_rows(t)
    for t in _tables_with(doc, "Vận tốc gió"):
        _shrink_rows(t)
    for t in _tables_with(doc, "Chênh áp"):
        _shrink_rows(t)
    print(f"[fix] bảng kết quả: hàng {ROW_TWIPS} twips, nới cột dòng giới hạn")
    # câu kết luận sau "Đánh giá:" giãn dòng đơn (1,15 -> 1,0); tiêu đề 9.x khoảng sau 6 -> 3 pt
    body = list(doc.element.body)
    n = 0
    for i, el in enumerate(body):
        if el.tag != qn("w:p"):
            continue
        txt = "".join(x.text or "" for x in el.iter(qn("w:t"))).strip()
        sp = el.find(qn("w:pPr")).find(qn("w:spacing")) if el.find(qn("w:pPr")) is not None else None
        if sp is None:
            continue
        if txt == "Đánh giá:" and i + 1 < len(body):
            nsp = body[i + 1].find(qn("w:pPr")).find(qn("w:spacing"))
            if nsp is not None and nsp.get(qn("w:line")) == "276":
                nsp.set(qn("w:line"), "240")
                n += 1
        if txt.startswith("Kết quả") and el.find(qn("w:pPr")).find(qn("w:numPr")) is not None \
                and sp.get(qn("w:after")) == "120":
            sp.set(qn("w:after"), "60")
    print(f"[fix] {n} câu kết luận giãn dòng đơn")


BCKQ = os.path.join(WORKSPACE, "Input", "125256", "ThucHien", "BCKQ - 1 - phong sach - Q326D125256.docx")
DROP_EQUIP = ("- Khay inox", "- Đĩa tiếp xúc Rodac")   # người dùng 30/11/2026: "không thể hiện luôn"


def drop_consumables(doc) -> int:
    """Bỏ 2 dòng vật tư vi sinh khỏi danh sách thiết bị (run có <w:br/>), dòng còn lại cuối ghi dấu chấm."""
    n = 0
    for r in doc.element.body.iter(qn("w:r")):
        kids = [c for c in r if c.tag != qn("w:rPr")]
        if not any(c.tag == qn("w:t") and (c.text or "").startswith(DROP_EQUIP) for c in kids):
            continue
        for i, c in enumerate(kids):
            if c.tag == qn("w:t") and (c.text or "").startswith(DROP_EQUIP):
                r.remove(c)
                if i > 0 and kids[i - 1].tag == qn("w:br") and kids[i - 1].getparent() is r:
                    r.remove(kids[i - 1])
                n += 1
        ts = [c for c in r if c.tag == qn("w:t")]
        if ts and ts[-1].text.endswith(";"):
            ts[-1].text = ts[-1].text[:-1] + "."
    return n


def add_consumables(doc) -> int:
    """Người dùng 30/11/2026 "Thêm vào 125256": sau TSI 8375 thêm 2 dòng vật tư theo tên chuẩn (AGENTS mục 14)."""
    from Core.Tools.equipment_names import name
    lines = [name("dia_moi_truong"), name("dia_rodac")]
    for r in doc.element.body.iter(qn("w:r")):
        ts = [c for c in r if c.tag == qn("w:t")]
        if not ts or "TSI 8375" not in (ts[-1].text or ""):
            continue
        if any(lines[0] in (t.text or "") for t in ts):
            return 0
        ts[-1].text = ts[-1].text.rstrip(".;") + ";"
        for i, ln in enumerate(lines):
            r.append(OxmlElement("w:br"))
            t = OxmlElement("w:t")
            t.text = f"- {ln}" + (";" if i < len(lines) - 1 else ".")
            r.append(t)
        return len(lines)
    return 0


def export_pdf():
    from Core.Exporters.pdf_exporter import PDFExporter
    import build_125256 as b
    d = b.build_dossier()
    d.cert_date = CERT_DATE
    PDFExporter(d).export_files([TBKQ, BCKQ])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--side", action="store_true", help="Sơ đồ 1, 2 cạnh nhau (mặc định giữ xếp dọc)")
    ap.add_argument("--chi-thiet-bi", action="store_true", help="Chỉ bỏ 2 dòng vật tư vi sinh (TBKQ + BCKQ)")
    a = ap.parse_args()
    for f in (TBKQ, BCKQ):
        dd = Document(f)
        k = drop_consumables(dd)
        k2 = add_consumables(dd)
        if k or k2:
            dd.save(f)
        print(f"[fix] {os.path.basename(f)}: bỏ {k} dòng vật tư tên cũ, thêm {k2} dòng tên chuẩn")
    if a.chi_thiet_bi:
        if a.pdf:
            export_pdf()
        return
    doc = Document(TBKQ)
    if a.side:
        side_by_side(doc)
    compact_tables(doc)
    doc.save(TBKQ)
    if a.pdf:
        export_pdf()


if __name__ == "__main__":
    main()
