# -*- coding: utf-8 -*-
r"""
Q326D128967 — sửa 2 bản TBKQ tiếng Anh theo bản tiếng Việt người dùng đã sửa trên Z (25/11/2026).

Người dùng 26/11/2026: "oke vậy sửa theo bản VN đi". Bản VN người dùng (`<Z>\TBKQ - viet - 1/2 - khi nen - Q326D128967.docx`)
khác bản AI 16/11 ở: ngày ban hành 25/11/2026; tổng dầu KN1, KN2 "< 0,01", "Class 1" (KQTN HDTN26014240 + MTTN26020865);
bỏ cột "Hàm lượng nước" bảng điểm sương; vi sinh tách "Tổng số nấm men" / "Tổng số nấm mốc"; mô tả hệ thống khí nén thay
bằng sơ đồ Visio (chữ tiếng Việt).
Script này áp 4 điểm đầu lên `Input\128967\TBKQ\TBKQ - en - 1/2 - khi nen - Q326D128967.docx` (bản AI, giống Z), xuất PDF.
Sơ đồ Visio: KHÔNG chép (nhãn tiếng Việt) — giữ dòng mô tả hệ thống tiếng Anh của bản EN, hỏi người dùng.

Chạy:  python fix_128967_en.py [--pdf]
"""
import argparse
import copy
import os
import re
import sys

import docx
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                                 # noqa: E402
from form_144954 import replace_span, unhl                  # noqa: E402
from fill_form_nuoc import set_text                         # noqa: E402
from Core.Tools.build_tag_templates import drop_water_column, fit_dewpoint_table   # noqa: E402

IN = os.path.join(WS, "Input", "128967")
DATE = "25/11/2026"


def fix(n):
    path = os.path.join(IN, "TBKQ", f"TBKQ - en - {n} - khi nen - Q326D128967.docx")
    d = docx.Document(path)
    for s in d.sections:                                     # ngày ban hành mọi header
        for hp in (s.header, s.first_page_header):
            for p in hp.paragraphs:
                if "No" in p.text:
                    while replace_span(p._p, r"(?<!\d)(?!" + re.escape(DATE) + r")\d{1,2}/\d{1,2}/\d{4}", DATE):
                        pass
                    while replace_span(p._p, "………", DATE):
                        pass
    for tbl in d.element.body.iterchildren(qn("w:tbl")):
        t = txt(tbl)
        if "Total oil content, mg/m" in t:                   # tổng dầu
            for tr in tbl.findall(qn("w:tr")):
                tcs = tr.findall(qn("w:tc"))
                if txt(tcs[0]).strip() == f"KN{n}":
                    set_text(tcs[1], "< 0.01"); set_text(tcs[2], "Class 1")
                    unhl(tr)
        if "Total yeasts and molds" in t:                    # vi sinh: tách nấm men / nấm mốc như bản VN
            for tr in tbl.findall(qn("w:tr")):
                tcs = tr.findall(qn("w:tc"))
                if len(tcs) > 1 and txt(tcs[1]).strip() == "Total yeasts and molds":
                    new = copy.deepcopy(tr)
                    set_text(tcs[1], "Total yeasts")
                    set_text(new.findall(qn("w:tc"))[1], "Total molds")
                    tr.addnext(new)
    drop_water_column(d)
    fit_dewpoint_table(d, "en")
    for p in d.element.body.iter(qn("w:p")):                 # ngày ban hành trong thân (nếu có)
        if "………" in txt(p) and "Date" in txt(p):
            replace_span(p, "………", DATE); unhl(p)
    left = [txt(p)[:60] for p in d.element.body.iter(qn("w:p")) if "………" in txt(p)]
    d.save(path)
    print(f"[OK] EN /{n}; còn ………: {left}")
    return path


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    outs = [fix(1), fix(2)]
    if a.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        from nuoc_common import make_dossier
        cfg = dict(code6="128967", client_vn="Chi nhánh Công ty Cổ phần Công nghiệp – Dịch vụ - Thương mại Ngọc Nghĩa",
                   address_vn="-", reg_date="-", dates=["06/11/2026"], time_bckq="-", site_vn="-", scope_vn="-",
                   procedure="QUATEST 3 3030:2025, N2.TC.KN.01", equip=[], executor="Nghĩa", cert_date=DATE)
        PDFExporter(make_dossier(cfg, None, None, False)).export_files(outs)
