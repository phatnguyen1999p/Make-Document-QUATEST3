# -*- coding: utf-8 -*-
r"""
Q326D139847 — VPĐD British-American Tobacco Marketing (Singapore): ĐIỀN KQTN vào bản khung TBKQ (1 mẫu nước uống máy
RO, QCVN 06-1:2010/BYT) dựng 18/11/2026, không dựng lại bảng.

Người dùng (23/11/2026): "có KQ của hồ sơ 139847 rồi, chạy hồ sơ giúp tôi".
KQTN: `KQ-Q326D139847-MTTN26021097.pdf` (trên Z ở gốc thư mục hồ sơ và TBKQ\Edoc, giống hệt), ngày 20/11/2026, tên mẫu
"Nước uống", không số niêm (BBLM để trống) -> ghép với mẫu duy nhất NU1. Ngày lấy mẫu / nhận mẫu trên KQTN 04/11/2026
(BBLM 05/11/2026 — lệch, báo người dùng).
Theo AGENTS mục 13 (19/11/2026): chỉ điền ô "………" của Kết quả + Phương pháp theo phiếu (KPH -> "< LOD"), Đánh giá, ngày
ban hành = ngày KQTN; giữ thứ tự, tên, đơn vị, mức của khung. Kết quả dưới LOQ -> "< x" + ⁽²⁾ và ghi chú (2)
"Giới hạn định lượng của phương pháp thử." (AGENTS 8C nước uống). Ô Chỉ tiêu yêu cầu thử nghiệm ghi đủ (AGENTS 8C).
Tô vàng do người dùng chốt 18/11 (NU1, ngày 05/11, ngày PYC 09/11) giữ nguyên; tô vàng ở ô điền thì bỏ.

LƯU Ý (23/11/2026): TBKQ đã được người dùng sửa trên Z — KHÔNG chạy lại script này (sẽ đè TBKQ).
Chạy:  python fill_139847.py [--pdf]   (bản khung gốc: Input\139847\_khung_1811\)
"""
import argparse
import copy
import glob
import os
import re
import shutil
import sys
import unicodedata

import docx
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from Core.Tools.kqtn_reader import read_kqtn_all      # noqa: E402
from fill_131229 import txt                            # noqa: E402
from fill_form_nuoc import set_text, lim_ok, clean, sup_run   # noqa: E402
from nuoc_common import chi_tieu_text                  # noqa: E402

IN = os.path.join(WS, "Input", "139847")
CODE = "Q326D139847"
PH = "………"
TBKQ = os.path.join(IN, "TBKQ", f"TBKQ - viet - nuoc uong - {CODE}.docx")
KHUNG = os.path.join(IN, "_khung_1811")
ALIAS = {"Tổng hoạt độ phóng xạ α": "Hoạt độ phóng xạ alpha tổng",
         "Tổng hoạt độ phóng xạ β": "Hoạt độ phóng xạ beta tổng"}


def N(s):
    return unicodedata.normalize("NFC", s or "").strip()


def unhl(tc):
    for h in list(tc.iter(qn("w:highlight"))):
        h.getparent().remove(h)


def fill(kq, report):
    d = docx.Document(TBKQ)
    for s in d.sections:
        for hp in (s.header, s.first_page_header):
            for p in hp.paragraphs:
                if "Số:" in p.text:
                    for t in p._p.iter(qn("w:t")):
                        if t.text and re.search(r"\d{2}/\d{2}/\d{4}", t.text):
                            t.text = re.sub(r"\d{2}/\d{2}/\d{4}", kq["ngay"], t.text)
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("STT", "Stt"))
    by = {N(r.name): r for r in kq["rows"] if r.level == 0}
    used, fails, names, any_loq = set(), [], [], False
    for tr in rt._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        name = N(txt(tcs[1]))
        names.append({"name": name})
        r = by.get(ALIAS.get(name, name))
        if r is None:
            report.append(f"[THIẾU] KQTN không có: {name}")
            continue
        used.add(N(r.name))
        v, loq, _kph = r.ket_qua()
        v = clean(v)
        if N(txt(tcs[4])) == PH:
            set_text(tcs[4], v)
            if loq:
                any_loq = True
                sup_run(tcs[4], "(2)")
            unhl(tcs[4])
        if N(txt(tcs[3])) == PH:
            set_text(tcs[3], r.method)
            unhl(tcs[3])
        if unicodedata.normalize("NFC", r.unit).replace(" ", "") != N(txt(tcs[2])).replace(" ", ""):
            report.append(f"đơn vị khác: {name}: form '{N(txt(tcs[2]))}' / KQTN '{r.unit}' (giữ form)")
        if not lim_ok(v, N(txt(tcs[5]))):
            fails.append(name)
            for rr in tcs[4].iter(qn("w:r")):
                rp = rr.find(qn("w:rPr"))
                if rp is not None and rp.find(qn("w:b")) is None:
                    rp.insert(0, docx.oxml.OxmlElement("w:b"))
        report.append(f"{name} = {v}{' (LOQ)' if loq else ''} | {r.method}")
    for nm in by:
        if nm not in used:
            report.append(f"[THỪA] KQTN có, khung không có: {nm}")
    for t in d.tables:                                     # ô Chỉ tiêu thử nghiệm ghi gộp -> đủ tên (AGENTS 8C)
        for tc in t._tbl.iter(qn("w:tc")):
            if re.search(r"\d+\s*(chỉ tiêu|thông số)", N(txt(tc))) and len(tc.findall(qn("w:tbl"))) == 0:
                set_text(tc, chi_tieu_text(names))
                report.append("ô Chỉ tiêu thử nghiệm: " + chi_tieu_text(names))
    nt = next(t for t in d.tables if t.rows[0].cells[0].text.strip().startswith("Ghi chú"))
    has2 = any(txt(tr).strip().startswith("(2)") for tr in nt._tbl.findall(qn("w:tr")))
    if any_loq and not has2:
        r1 = next(tr for tr in nt._tbl.findall(qn("w:tr")) if txt(tr).strip().startswith("(1)"))
        r2 = copy.deepcopy(r1)
        tcs = r2.findall(qn("w:tc"))
        for t in tcs[0].iter(qn("w:t")):
            t.text = (t.text or "").replace("(1)", "(2)")
        set_text(tcs[1], "Giới hạn định lượng của phương pháp thử.")
        r1.addnext(r2)
        report.append("thêm ghi chú (2) Giới hạn định lượng của phương pháp thử.")
    for p in d.element.body.iter(qn("w:p")):              # người dùng 23/11: ngày giám định 05/11/2026 chốt -> bỏ tô vàng
        if "05/11/2026" in txt(p):
            unhl(p)
    for p in d.paragraphs:
        t = p.text.strip()
        if t.startswith("+ Chỉ tiêu không đạt") and PH in t:
            val = ", ".join(fails) if fails else "-"
        elif t.startswith("+ Chỉ tiêu đạt") and PH in t:
            val = "các chỉ tiêu còn lại" if fails else "tất cả các chỉ tiêu"
        else:
            continue
        for x in p._p.iter(qn("w:t")):
            if x.text and PH in x.text:
                x.text = x.text.replace(PH, val)
        unhl(p._p)
    d.save(TBKQ)
    print(f"[OK] {kq['so_phieu']} {kq['ten_mau']} ngày {kq['ngay']} — không đạt: {fails or '-'}")
    return fails


def main(pdf):
    if not os.path.isdir(KHUNG):
        os.makedirs(KHUNG)
        shutil.copy2(TBKQ, KHUNG)
    shutil.copy2(os.path.join(KHUNG, os.path.basename(TBKQ)), TBKQ)
    kqs = [k for f in sorted(set(glob.glob(os.path.join(IN, "KQTN", "KQ-*.pdf")))) for k in read_kqtn_all(f)]
    if len(kqs) != 1:
        sys.exit(f"[DỪNG] tìm thấy {len(kqs)} phiếu KQTN — hồ sơ 1 mẫu, báo người dùng")
    report = []
    fill(kqs[0], report)
    for x in report:
        print("   -", x)
    docs = [TBKQ, os.path.join(IN, "ThucHien", f"BCKQ - nuoc uong - {CODE}.docx")]
    if pdf:
        from Core.Engines.hoso_yaml import config as _hoso_config
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier(dict(_hoso_config("139847"), cert_date=kqs[0]["ngay"]), None, None, False)).export_files(docs)
    return docs


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    main(ap.parse_args().pdf)
