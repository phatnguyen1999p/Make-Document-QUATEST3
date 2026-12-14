# -*- coding: utf-8 -*-
r"""
Q326D144115 — Công ty TNHH A First Vina — nước uống 1 mẫu: TBKQ điền THẲNG vào form người dùng đặt ngoài thư mục hồ sơ
(`3. TBKQ.docx` = chứng thư Q326D124254/1).

Quyết định của người dùng (09/12/2026): "bạn đã tự ý sửa form, hãy dựa theo form đã được đặt sẵn bên ngoài mà làm theo
chỉ cần giữ nguyên chỉ tiêu, điền mỗi kết quả và ghép hình thôi, làm đúng theo như form bên ngoài là được, đừng thay
đổi gì hết" -> giữ nguyên form: thứ tự, tên chỉ tiêu, đơn vị, phương pháp, giới hạn, Ghi chú, câu Đánh giá, cách viết
(kể cả "QUATEST3", "QCVN 06-1: 2010", "Từ dd/mm/yyyy" của form). Chỉ thay:
  - thông tin của hồ sơ này (số chứng thư ở header — form mới BM201.06, header chỉ Số; đơn vị, địa chỉ, số + ngày PYC,
    ngày giám định, địa điểm theo BBLM; tên đơn vị ở câu "được chỉ định bởi"; vị trí, ký hiệu mẫu, người chứng kiến);
  - cột Kết quả theo phiếu KQTN MTTN26023159 (ghép theo tên chỉ tiêu; ký hiệu ⁽²⁾ giới hạn định lượng theo phiếu);
  - ảnh vị trí lấy mẫu (`0. vi tri\20261126_092514.jpg`, cùng cỡ ảnh của form).
Thời điểm lấy mẫu: BBLM không ghi -> giữ ô "………" của form, tô vàng (GĐV trả lời — AGENTS mục 13).

BCKQ vẫn dựng bằng build_144115.py (nuoc_common); script này chỉ ghi đè TBKQ.

Chạy:  python fill_144115.py [--pdf]
"""
import argparse
import copy
import os
import re
import sys

import docx
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from docx.shared import Emu

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from Core.Tools.kqtn_reader import read_kqtn                     # noqa: E402
from Core.Styling.elements import new_form_headers                # noqa: E402
from nuoc_common import _landscape                                # noqa: E402

IN = os.path.join(WS, "Input", "144115")
FORM = os.path.join(IN, "3. TBKQ.docx")
OUT = os.path.join(IN, "TBKQ", "TBKQ - viet - nuoc uong - Q326D144115.docx")
KQTN = os.path.join(IN, "KQTN", "KQ-Q326D144115-MTTN26023159.pdf")
PHOTO = os.path.join(IN, "0. vi tri", "20261126_092514.jpg")
CODE = "Q326D144115"
CLIENT = "Công ty TNHH A First Vina"
ADDR = "Đường số 2, khu công nghiệp Tam Phước, phường Tam Phước, Thành phố Đồng Nai"
SITE = f"{CLIENT}, {ADDR[0].lower() + ADDR[1:]}"

# Thông tin thay theo hồ sơ này: chuỗi của form -> chuỗi mới (thay trong từng run, giữ định dạng)
REPL = [
    ("Công ty TNHH Điện máy Orro Home", CLIENT),
    ("Số 44, đường số 6A, khu nhà ở Rạch Bà Tánh, xã Bình Hưng, Thành phố Hồ Chí Minh", ADDR),
    ("Q326D124254", CODE),
    ("02/10/2026", "10/11/2026"),
    ("07/10/2026", "26/11/2026"),
    ("Máy lọc nước RO", "Máy lọc nước Water Cooler 7"),
    ("Lê Thị Hồng Anh – Nhân viên", "Nguyễn Ngọc Hải"),
]
SITE_FORM = "Văn phòng Orro Home"           # ô Địa điểm giám định của form (chữ chia nhiều run) -> thay cả ô

# chỉ tiêu form -> từ khóa tìm trong tên chỉ tiêu KQTN (chữ thường)
KEY = [("stibi", "stibi"), ("arsen", "asen"), ("bari", "bari"), ("bor ", "bor"), ("bromat", "bromat"),
       ("cadmi", "cadmi"), ("clor (", "tổng clo"), ("clorat", "clorate"), ("clorit", "clorit"), ("crom", "crom"),
       ("đồng", "đồng"), ("cyanid", "cyanid"), ("fluorid", "fluorid"), ("chì", "chì"), ("mangan", "mangan"),
       ("thủy ngân", "thủy ngân"), ("molybden", "molybden"), ("nickel", "niken"), ("nitrat", "nitrat"),
       ("nitrit", "nitrit"), ("selen", "selen"), ("escherichia", "escherichia"), ("coliform", "coliforms"),
       ("streptococci", "enterococci"), ("pseudomonas", "pseudomonas"), ("bào tử", "bào tử")]


def ttext(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def replace_runs(doc_parts):
    n = 0
    for part in doc_parts:
        for r in part.iter(qn("w:r")):
            for t in r.findall(qn("w:t")):
                for a, b in REPL:
                    if t.text and a in t.text:
                        t.text = t.text.replace(a, b)
                        n += 1
    return n


def set_cell_text(tc, text, sup=None, yellow=False):
    """Ghi chữ vào ô, giữ định dạng run đầu; `sup` = ký hiệu chỉ số trên (vd '(2)')."""
    ps = tc.findall(qn("w:p"))
    p = ps[0]
    for x in ps[1:]:
        tc.remove(x)
    runs = p.findall(qn("w:r"))
    base = next((r for r in runs if not (r.find(qn("w:rPr")) is not None and
                                         r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None)), runs[0])
    proto = copy.deepcopy(base)
    for r in runs:
        p.remove(r)
    r = copy.deepcopy(proto)
    for t in r.findall(qn("w:t")):
        r.remove(t)
    t = docx.oxml.OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        rpr = docx.oxml.OxmlElement("w:rPr")
        r.insert(0, rpr)
    for h in rpr.findall(qn("w:highlight")):
        rpr.remove(h)
    if yellow:
        h = docx.oxml.OxmlElement("w:highlight")
        h.set(qn("w:val"), "yellow")
        rpr.append(h)
    p.append(r)
    if sup:
        s = copy.deepcopy(r)
        s.find(qn("w:t")).text = f" {sup}"
        va = docx.oxml.OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "superscript")
        s.find(qn("w:rPr")).append(va)
        p.append(s)


def main(pdf=False):
    d = docx.Document(FORM)
    parts = [d.element.body] + [h._element for s in d.sections for h in (s.header, s.first_page_header, s.footer)]
    print("thay chữ:", replace_runs(parts))
    new_form_headers(d)                                       # header chỉ "Số: <số>" (BM201.06)

    # Địa điểm giám định (ô chữ chia nhiều run) — theo BBLM
    t0 = d.tables[0]
    for row in t0.rows:
        tcs = row._tr.findall(qn("w:tc"))
        if any(SITE_FORM in ttext(tc) for tc in tcs):
            set_cell_text(next(tc for tc in tcs if SITE_FORM in ttext(tc)), SITE)

    # Ô chữ chia nhiều run: ngày PYC, ô vị trí lấy mẫu (2 dòng "Máy lọc nước RO / Philips AUT8990")
    for t in d.tables:
        for row in t.rows:
            for tc in row._tr.findall(qn("w:tc")):
                tx = ttext(tc).strip()
                if tx == "02/10/2026":
                    set_cell_text(tc, "10/11/2026")
                elif tx.startswith("Máy lọc nước") and "AUT8990" in tx:
                    set_cell_text(tc, "Máy lọc nước Water Cooler 7")

    # Header: "Số: Q326D124254/1 - Ngày …" -> "Số: Q326D144115" (1 chứng thư = mã trần; form mới BM201.06)
    for sec in d.sections:
        for h in (sec.header, sec.first_page_header):
            for hp in h._element.iter(qn("w:p")):
                tx = ttext(hp)
                if "Q326D" in tx and tx.strip().startswith("Số"):
                    runs = hp.findall(qn("w:r"))
                    first = next(r for r in runs if r.find(qn("w:t")) is not None)
                    for r in runs:
                        if r is not first and r.find(qn("w:t")) is not None:
                            hp.remove(r)
                    for t in first.findall(qn("w:t"))[1:]:
                        first.remove(t)
                    first.find(qn("w:t")).text = f"Số: {CODE}"

    # Ký hiệu mẫu N1 -> 144115-NU (bảng vị trí + bảng người chứng kiến); thời điểm lấy mẫu tô vàng (BBLM không ghi)
    for t in d.tables:
        for row in t.rows:
            for tc in row._tr.findall(qn("w:tc")):
                if ttext(tc).strip() == "N1":
                    set_cell_text(tc, "144115-NU")
                elif ttext(tc).strip() == "………":
                    set_cell_text(tc, "………", yellow=True)

    # Cột Kết quả theo KQTN
    k = read_kqtn(KQTN)
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("Stt", "STT"))
    used = set()
    for row in rt.rows[1:]:
        tcs = row._tr.findall(qn("w:tc"))
        name = ttext(tcs[1]).strip().lower()
        kw = next((b for a, b in KEY if name.startswith(a) or a in name), None)
        hit = [r for r in k["rows"] if kw and kw in r.name.lower()]
        if len(hit) != 1:
            raise SystemExit(f"không ghép được chỉ tiêu form '{name}' -> {[r.name for r in hit]}")
        v, loq, _kph = hit[0].ket_qua()
        v = re.sub(r"^<\s*1⁽ᶜ⁾$", "< 1", v.strip())          # vi sinh '<1⁽ᶜ⁾' -> '< 1' (như form)
        set_cell_text(tcs[4], v, sup="(2)" if loq else None)
        used.add(hit[0].name)
        print(f"  {name[:40]:40s} <- {hit[0].name[:40]:40s} {v}{' (2)' if loq else ''}")
    miss = [r.name for r in k["rows"] if r.name not in used]
    if miss:
        raise SystemExit(f"chỉ tiêu KQTN không có trong form: {miss}")

    # Ảnh vị trí lấy mẫu: thay ảnh của form, giữ bề rộng ảnh form
    pic_p = next(p for p in d.paragraphs if p._p.xpath(".//pic:pic"))
    width = d.inline_shapes[0].width
    for r in list(pic_p.runs):
        if r._r.xpath(".//pic:pic"):
            r._r.getparent().remove(r._r)
    pic_p.add_run().add_picture(_landscape(PHOTO), width=Emu(width))

    d.save(OUT)
    print("đã ghi", OUT)
    if pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        import build_144115 as B
        PDFExporter(make_dossier(dict(B.CONFIG), None, None, False)).export_files(
            [OUT, os.path.join(IN, "ThucHien", "BCKQ - nuoc uong - Q326D144115.docx")])


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    main(ap.parse_args().pdf)
