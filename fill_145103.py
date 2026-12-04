# -*- coding: utf-8 -*-
r"""
Q326D145103 — Kỹ nghệ Đô Thành: ĐIỀN KQTN vào bản khung TBKQ /1 (X. PET), /2 (X. Khuôn) đã dựng 17/11/2026 (người dùng
duyệt), không dựng lại bảng.

Người dùng (23/11/2026): "chạy hồ sơ 145103, có KQTN rồi, check kĩ phương pháp thử, không sửa form, chỉ điền đúng kết quả".
KQTN: `TBKQ\Edoc\KQ-Q326D145103-MTTN26021960.01.pdf` ("NSH (X. PET)"), `.02` ("NSH (X. KHUON)"), ngày 20/11/2026, nhận
mẫu 12/11/2026. Phiếu không ghi số niêm phong (mẫu khách gửi, không niêm) -> ghép theo tên mẫu.
Chỉ điền: ô kết quả "………" (KPH -> "< LOD", AGENTS mục 13), Đánh giá, ngày ban hành = ngày KQTN; ô Chỉ tiêu yêu cầu thử
nghiệm ghi đủ tên từng thông số (AGENTS 8C, 21/11/2026). Phương pháp: so với KQTN, chỉ báo — không sửa khi chỉ khác cách
viết (vd "US EPA Method 200.8" / "US EPA 200.8"). Giá trị không đạt in đậm.

LƯU Ý (23/11/2026): người dùng đã tự sửa bản trên Z (pH, clo dư ngoài khoảng -> không đạt) — KHÔNG chạy lại script này.
Chạy:  python fill_145103.py [--pdf]
"""
import argparse
import glob
import os
import re
import sys
import unicodedata

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from Core.Tools.kqtn_reader import read_kqtn_all      # noqa: E402
from fill_131229 import txt                            # noqa: E402
from fill_form_nuoc import set_text, lim_ok, clean     # noqa: E402
from nuoc_common import chi_tieu_text                  # noqa: E402

IN = os.path.join(WS, "Input", "145103")
CODE = "Q326D145103"
PH = "………"
SAMPLES = {1: "X. PET", 2: "X. KHUON"}
# người dùng 23/11/2026: "Clo tự do bé hơn mức mà sao lại không đạt, phải đạt chứ nhỉ, pH luôn chứ nhỉ, cứ để đạt đi, nhớ
# tô vàng 2 điểm đó" -> clo dư tự do (< 0,02, mức 0,2 – 1,0) và pH (X. Khuôn 5,8, mức 6,0 – 8,5) tính đạt, tô vàng ô kết quả
FORCE_PASS = {"pH", "Clo dư tự do"}


def bckq_force_pass():
    """BCKQ (nuoc_common dựng từ KQTN) xếp clo dư / pH không đạt -> đổi Đánh giá thành đạt hết (FORCE_PASS)."""
    f = os.path.join(IN, "ThucHien", f"BCKQ - nuoc sinh hoat - {CODE}.docx")
    d = docx.Document(f)
    for p in d.paragraphs:
        t = p.text.strip()
        if t.startswith("+ Thông số không đạt"):
            val = "-"
        elif t.startswith("+ Thông số đạt"):
            val = "tất cả các thông số"
        else:
            continue
        seen = False                                         # giữ nhãn + tab, chỉ thay phần sau dấu ":"
        for x in p._p.iter(qn("w:t")):
            if seen:
                x.text = ""
            elif x.text and ":" in x.text:
                x.text = x.text.split(":")[0] + ": " + val
                seen = True
    for h in list(d.element.iter(qn("w:highlight"))):     # người dùng 23/11: "Bỏ hết tô vàng"
        h.getparent().remove(h)
    d.save(f)
    return f


KEYS = [("ph", "ph"), ("clo dư", "clo dư"), ("màu", "màu"), ("đục", "đục"), ("asen", "asen"),
        ("permanganat", "permanganate"), ("amoni", "amoni"), ("mùi", "mùi"), ("coliforms", "coliforms"),
        ("escherichia", "escherichia"), ("staphylococcus", "staphylococcus"), ("pseudomonas", "pseudomonas")]


def N(s):
    return unicodedata.normalize("NFC", s or "")


def meth_key(s):
    s = N(s).lower().replace("method", "").replace("/ colorimetric", "")
    return re.sub(r"[\s.\-–/()]|so màu", "", s)


def kq_value(r):
    v, loq, kph = r.ket_qua()
    v = re.sub(r"\s*⁽[ᵃ-ᶻa-z]⁾$", "", v)
    v = re.sub(r"^<\s*(?=\d)", "< ", v)
    return clean(v), loq


def bold(tc):
    for r in tc.iter(qn("w:r")):
        rp = r.find(qn("w:rPr"))
        if rp is None:
            rp = OxmlElement("w:rPr"); r.insert(0, rp)
        if rp.find(qn("w:b")) is None:
            rp.insert(0, OxmlElement("w:b"))


def fill(n, kq, date, report):
    f = os.path.join(IN, "TBKQ", f"TBKQ - viet - {n} - nuoc sinh hoat - {CODE}.docx")
    d = docx.Document(f)
    for s in d.sections:
        for hp in (s.header, s.first_page_header):
            for p in hp.paragraphs:
                if "Số:" in p.text:
                    for t in p._p.iter(qn("w:t")):
                        if t.text and re.search(r"\d{2}/\d{2}/\d{4}", t.text):
                            t.text = re.sub(r"\d{2}/\d{2}/\d{4}", date, t.text)
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("STT", "Stt"))
    fails, names = [], []
    for tr in rt._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        name = N(txt(tcs[1])).strip()
        names.append({"name": name})
        if name == "Coliforms tổng số":                      # người dùng 23/11: mức "< 1" theo KQTN, bỏ tô vàng
            for h in list(tcs[5].iter(qn("w:highlight"))):
                h.getparent().remove(h)
        if PH not in txt(tcs[4]):
            continue
        def has(k, text):                                    # khớp nguyên từ: "ph" không khớp "Staphylococcus"
            return re.search(r"(?<![a-zà-ỹ])" + re.escape(k) + r"(?![a-zà-ỹ])", text.lower()) is not None
        key = next(k for f_, k in KEYS if has(f_, name))
        r = next((r for r in kq["rows"] if has(key, N(r.name)) and r.level == 0), None)
        if r is None:
            report.append(f"/{n} KQTN không có: {name}")
            continue
        v, loq = kq_value(r)
        set_text(tcs[4], v)
        for h in list(tcs[4].iter(qn("w:highlight"))):
            h.getparent().remove(h)
        fm = N(txt(tcs[3])).strip()
        if fm and meth_key(fm) != meth_key(r.method):
            report.append(f"/{n} PHƯƠNG PHÁP KHÁC: {name}: form '{fm}' / KQTN '{r.method}'")
        elif fm:
            report.append(f"/{n} pp khớp: {name}: '{fm}' ~ '{r.method}'")
        ok = lim_ok(v, N(txt(tcs[5])).strip())
        if not ok and name in FORCE_PASS:                    # người dùng 23/11: tính đạt, tô vàng ô kết quả
            for r_ in tcs[4].iter(qn("w:r")):
                if r_.find(qn("w:t")) is not None:
                    rp = r_.find(qn("w:rPr"))
                    if rp is None:
                        rp = OxmlElement("w:rPr"); r_.insert(0, rp)
                    h = OxmlElement("w:highlight"); h.set(qn("w:val"), "yellow"); rp.append(h)
            report.append(f"/{n} {name}: tính ĐẠT theo người dùng (tô vàng)")
        elif not ok:
            fails.append(name)
            bold(tcs[4])
        report.append(f"/{n} {name} = {v}")
    for t in d.tables[1:3]:                                  # ô Chỉ tiêu yêu cầu thử nghiệm: đủ tên (AGENTS 8C)
        for row in t.rows:
            if row.cells[0].text.strip().startswith("Chỉ tiêu yêu cầu thử nghiệm"):
                set_text(row.cells[-1]._tc, chi_tieu_text(names))
    for p in d.paragraphs:
        t = p.text
        if t.strip().startswith("+ Thông số không đạt") and PH in t:
            val = ", ".join(fails) if fails else "-"
        elif t.strip().startswith("+ Thông số đạt") and PH in t:
            val = "các thông số còn lại" if fails else "tất cả các thông số"
        else:
            continue
        ts = [x for x in p._p.iter(qn("w:t")) if x.text and PH in x.text]
        for x in ts:
            x.text = x.text.replace(PH, val)
        for h in list(p._p.iter(qn("w:highlight"))):
            h.getparent().remove(h)
    for h in list(d.element.iter(qn("w:highlight"))):     # người dùng 23/11: "Bỏ hết tô vàng"
        h.getparent().remove(h)
    d.save(f)
    print(f"[OK] /{n} {kq['so_phieu']} {kq['ten_mau']} — không đạt: {fails or '-'}")
    return f


def main(pdf):
    kqs = {}
    for f in sorted(glob.glob(os.path.join(IN, "KQTN", "KQ-*.pdf"))):
        for k in read_kqtn_all(f):
            kqs[k["ten_mau"]] = k
    date = max(k["ngay"] for k in kqs.values())
    report, docs = [], []
    for n, key in SAMPLES.items():
        ks = [k for name, k in kqs.items() if key in N(name).upper()]
        if len(ks) != 1:
            sys.exit(f"[DỪNG] /{n}: tìm thấy {len(ks)} phiếu KQTN cho '{key}' — báo người dùng")
        docs.append(fill(n, ks[0], date, report))
    for x in report:
        print("   -", x)
    docs.append(bckq_force_pass())
    if pdf:
        from Core.Engines.hoso_yaml import config as _hoso_config
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier(dict(_hoso_config("145103"), cert_date=date), None, None, False)).export_files(docs)
    return docs


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    main(ap.parse_args().pdf)
