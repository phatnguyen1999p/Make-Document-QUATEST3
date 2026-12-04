# -*- coding: utf-8 -*-
r"""
Q326D138952 — IDICO Tuy Hạ, nước dưới đất tháng 11 (32 chứng thư) — trình bày phần KẾT QUẢ theo FORM người dùng.

Người dùng 27/11/2026: "ở ngoài đã có form sẵn rồi, dựa theo form này mà sửa lại, từ form này bạn hãy điền kết quả và
phương pháp theo form thôi, áp dụng với các hồ sơ sau này luôn là nhìn xem có form làm sẵn không, làm theo form và chỉ cần
điền kết quả đúng form là được".

Form: `3. TBKQ - 1.docx` ở gốc thư mục hồ sơ (chứng thư hoàn chỉnh của Q326D100302 — 41 thông số QCVN 09:2023/BTNMT, chia
nhóm "Thông số cơ bản" / "Thông số ảnh hưởng sức khỏe con người"; tên, đơn vị, mức, thứ tự của form).
Cách làm: lấy TBKQ 138952 do `python lam.py 138952` dựng (Table 0, bảng vị trí, ảnh, ngày KQTN đúng của 138952), THAY bảng kết
quả + bảng Ghi chú + đoạn Đánh giá bằng bản sao của form; ô Kết quả điền theo KQTN của mẫu (lấy từ bảng kết quả bản dựng,
đã xử lý KPH -> "< LOD", LOQ ⁽²⁾); thuốc BVTV KQTN ghi µg/L, form ghi mg/L -> đổi ÷ 1000 (như form 100302); cột Phương
pháp: giữ khung form, sửa chữ khi KQTN khác (TDS: phòng thí nghiệm SMEWW 2540C:2023 thay "Đo tại hiện trường"); Đánh giá
theo mức của form; ô "Chỉ tiêu thử nghiệm" ghi đủ theo tên thông số form (AGENTS 8C).

Chạy:  python lam.py 138952 && python fill_138952_form.py [--pdf]
"""
import argparse
import copy
import glob
import os
import re
import sys
from decimal import Decimal

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                                  # noqa: E402
from fill_form_nuoc import set_text, lim_ok, N                # noqa: E402
from form_144954 import para_set                              # noqa: E402

IN = os.path.join(WS, "Input", "138952")
FORM = os.path.join(IN, "3. TBKQ - 1.docx")
# hàng form (theo chữ đầu tên, chữ thường) -> khóa tìm trong tên bảng kết quả bản dựng (chữ thường); "=" khớp đúng
MAP = [("ph", "=ph"), ("tổng coliform", "coliforms"), ("nitrate", "nitrat"), ("amoni", "amoni"),
       ("chỉ số permanganat", "permanganat"), ("tổng chất rắn hòa tan", "tds"), ("độ cứng", "độ cứng"),
       ("arsenic", "asen"), ("chloride", "clorua"), ("nitrite", "nitrit"), ("fluoride", "florua"),
       ("sulfate", "sulfate"), ("cadmi", "cadmi"), ("cyanide", "xyanua"), ("thuỷ ngân", "thủy ngân"),
       ("chì", "chì"), ("tổng chromi", "tổng crom"), ("đồng", "đồng"), ("kẽm", "kẽm"), ("nickel", "niken"),
       ("mangan", "mangan (mn)"), ("sắt", "sắt"), ("seleni", "selen"), ("aldrin", "aldrin"), ("lindane", "lindan"),
       ("dieldrin", "dieldrin"), ("tổng ddt", "ddt"), ("heptachlor", "heptachlor"), ("diazinon", "diazinon"),
       ("parathion", "parathion"), ("phenol", "=phenol"), ("trichloroethylene", "=hàm lượng trichloroethylene"),
       ("tetrachloroethylene", "tetrachloroethylene"), ("1,1,1", "1,1,1"), ("benzene", "=hàm lượng benzen"),
       ("toluene", "toluen"), ("ethylbenzene", "ethylbenzen"), ("xylene", "xylen"),
       ("tổng hoạt độ phóng xạ α", "alpha"), ("tổng hoạt độ phóng xạ β", "beta"), ("escherichia", "escherichia")]


def result_table(d):
    return next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("STT", "Stt"))


ORIG = {}


def parse_built(d):
    """{tên chữ thường: (đơn vị, phương pháp, [(giá trị, có ⁽²⁾)] từng dòng)} từ bảng kết quả bản dựng."""
    out, method = {}, ""
    for tr in result_table(d)._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) < 5:
            continue
        orig = txt(tcs[1].find(qn("w:p"))).strip()
        name = orig.lower()
        ORIG[name] = orig
        m = txt(tcs[3]).strip()
        method = m or method
        vals = []
        for p in tcs[4].findall(qn("w:p")):
            sup = any(r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None
                      for r in p.findall(qn("w:r")))
            v = "".join(t.text or "" for r in p.findall(qn("w:r"))
                        if not (r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None)
                        for t in r.iter(qn("w:t"))).strip()
            if v:
                vals.append((v, sup))
        out[name] = (txt(tcs[2]).strip(), method, vals)
    return out


def to_mg(v):
    """"< 0,005" (µg/L) -> "< 0,000005" (mg/L)."""
    m = re.match(r"^(<\s*)?([\d,]+)$", v)
    if not m:
        return v
    x = Decimal(m.group(2).replace(",", ".")) / 1000
    s = format(x.normalize(), "f").replace(".", ",")
    return (m.group(1) or "") + s


def sup_after(p, mark="(2)"):
    r = copy.deepcopy(p.findall(qn("w:r"))[-1])
    for ch in list(r):
        if ch.tag != qn("w:rPr"):
            r.remove(ch)
    rp = r.find(qn("w:rPr"))
    if rp is None:
        rp = OxmlElement("w:rPr"); r.insert(0, rp)
    va = OxmlElement("w:vertAlign"); va.set(qn("w:val"), "superscript"); rp.append(va)
    t = OxmlElement("w:t"); t.text = " " + mark
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); r.append(t); p.append(r)


def fix_methods_rows(cells, want_list, report):
    """Như fill_form_nuoc.fix_methods nhưng trên danh sách ô phương pháp của các dòng dữ liệu (bỏ dòng tiêu đề nhóm)."""
    def vm(tc):
        pr = tc.find(qn("w:tcPr"))
        e = pr.find(qn("w:vMerge")) if pr is not None else None
        return None if e is None else (e.get(qn("w:val")) or "continue")
    groups, cur = [], []
    for i, tc in enumerate(cells):
        if vm(tc) == "continue" and cur:
            cur.append(i)
        else:
            if cur:
                groups.append(cur)
            cur = [i]
    groups.append(cur)
    same = lambda a, b: N(a) == N(b) or N(a) in N(b) or N(b) in N(a)   # noqa: E731
    for g in groups:
        form_m = txt(cells[g[0]]).strip()
        want = [want_list[i] or form_m for i in g]
        if all(same(w, form_m) for w in want):
            continue
        runs, start = [], 0
        for j in range(1, len(g) + 1):
            if j == len(g) or not same(want[j], want[start]):
                runs.append((start, j)); start = j
        for a, b in runs:
            head = cells[g[a]]
            pr = head.find(qn("w:tcPr"))
            for e in pr.findall(qn("w:vMerge")):
                pr.remove(e)
            if b - a > 1:
                e = OxmlElement("w:vMerge"); e.set(qn("w:val"), "restart"); pr.append(e)
            if not head.findall(qn("w:p")):
                head.append(copy.deepcopy(cells[g[0]].find(qn("w:p"))))
            if not head.findall(qn("w:r")) and cells[g[0]].findall(qn("w:r")):
                head.find(qn("w:p")).append(copy.deepcopy(cells[g[0]].findall(qn("w:r"))[0]))
            set_text(head, want[a] if not same(want[a], form_m) else form_m)
            for i in range(a + 1, b):
                pr2 = cells[g[i]].find(qn("w:tcPr"))
                for e in pr2.findall(qn("w:vMerge")):
                    pr2.remove(e)
                pr2.append(OxmlElement("w:vMerge"))
            if not same(want[a], form_m):
                report.append(f"phương pháp dòng {g[a] + 1}–{g[b - 1] + 1}: '{form_m}' -> '{want[a]}'")


def _kn(el, tag="w:keepNext"):
    for p in el.iter(qn("w:p")):
        ppr = p.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr"); p.insert(0, ppr)
        if ppr.find(qn(tag)) is None:
            ppr.insert(0, OxmlElement(tag))


def _keep_layout(new):
    """Không chẻ dòng bảng qua trang (dòng nhóm DDT); 2 dòng cuối bảng + Ghi chú + Đánh giá cùng trang (AGENTS mục 3)."""
    tbl = new[0]
    trs = tbl.findall(qn("w:tr"))
    for tr in trs:
        trpr = tr.find(qn("w:trPr"))
        if trpr is None:
            trpr = OxmlElement("w:trPr"); tr.insert(0, trpr)
        if trpr.find(qn("w:cantSplit")) is None:
            trpr.append(OxmlElement("w:cantSplit"))
        if len(tr.findall(qn("w:tc"))) < 3:                  # dòng tiêu đề nhóm đi liền dòng sau
            _kn(tr)
    for tr in trs[-3:]:                                     # 3 dòng cuối (ô phương pháp gộp 39–40) + Ghi chú + Đánh giá liền nhau
        _kn(tr)
    for e in new[1:]:
        if e.tag == qn("w:p") and txt(e).strip().startswith("+ Thông số đạt"):
            _kn(e, "w:keepLines")
        else:
            _kn(e)


def apply(path, form):
    d = docx.Document(path)
    if "Thông số cơ bản" in txt(result_table(d)._tbl):        # đã áp form rồi -> phải dựng lại trước (lam.py 138952)
        raise SystemExit(f"{os.path.basename(path)} đã theo form — chạy python lam.py 138952 trước")
    built = parse_built(d)
    report = []
    # phần cần thay trong bản dựng: bảng kết quả -> ... -> hết đoạn "+ Thông số đạt"
    body = d.element.body
    rt = result_table(d)._tbl
    kids = list(body.iterchildren())
    i0 = kids.index(rt)
    i1 = next(k for k in range(i0, len(kids)) if kids[k].tag == qn("w:p") and txt(kids[k]).strip().startswith("+ Thông số đạt"))
    fkids = list(form.element.body.iterchildren())
    frt = result_table(form)._tbl
    f0 = fkids.index(frt)
    f1 = next(k for k in range(f0, len(fkids)) if fkids[k].tag == qn("w:p") and txt(fkids[k]).strip().startswith("+ Thông số đạt"))
    new = [copy.deepcopy(e) for e in fkids[f0:f1 + 1]]
    anchor = kids[i0].getprevious()
    for e in kids[i0:i1 + 1]:
        body.remove(e)
    for e in new:
        anchor.addnext(e); anchor = e
    ntbl = new[0]
    data_rows, meth_cells, want, fails, any_loq = [], [], [], [], False
    order = []
    for tr in ntbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) < 6:
            continue                                        # dòng tiêu đề nhóm
        fname = txt(tcs[1].find(qn("w:p"))).strip()
        key = next((k for f, k in MAP if (fname.lower() == f if f == "ph" else fname.lower().startswith(f))), None)
        if key is None:
            report.append(f"form không khớp: {fname}"); want.append(None); meth_cells.append(tcs[3]); continue
        b = next(((n, v) for n, v in built.items() if (n == key[1:] if key.startswith("=") else key in n)), None)
        meth_cells.append(tcs[3])
        if b is None:
            report.append(f"KQTN không có: {fname}"); want.append(None)
            for p in tcs[4].findall(qn("w:p")):
                if txt(p).strip():
                    para_set(p, "………", yellow=True)
            continue
        unit_b, meth_b, vals = b[1]
        order.append({"name": ORIG.get(b[0], b[0])})
        ugr = "µg" in unit_b and "mg" in txt(tcs[2])
        want.append(None if meth_b.startswith(("Đo tại", "Cảm quan")) and fname.lower() == "ph" else meth_b)
        ps = [p for p in tcs[4].findall(qn("w:p")) if txt(p).strip()]
        if len(ps) != len(vals):
            report.append(f"{fname}: form {len(ps)} ô / KQTN {len(vals)} giá trị")
        for p, (v, sup) in zip(ps, vals):
            for r in [r for r in p.findall(qn("w:r")) if r.find(qn("w:rPr")) is not None
                      and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None]:
                p.remove(r)
            para_set(p, to_mg(v) if ugr else v)
            if sup:
                any_loq = True
                sup_after(p)
        lim = txt(tcs[5]).strip()
        nd = lim.lower().startswith("không phát hiện") and not vals[0][0].startswith("<")   # E. coli phát hiện được
        if len(vals) == 1 and lim and (nd or not lim_ok(vals[0][0], lim)):
            fails.append(fname.split("(")[0].strip())
            for r in tcs[4].iter(qn("w:r")):
                rp = r.find(qn("w:rPr"))
                if rp is None:
                    rp = OxmlElement("w:rPr"); r.insert(0, rp)
                if rp.find(qn("w:b")) is None:
                    rp.insert(0, OxmlElement("w:b"))
    fix_methods_rows(meth_cells, want, report)
    _keep_layout(new)
    for e in new:                                            # ghi chú (2) chỉ khi có LOQ; Đánh giá
        if e.tag == qn("w:tbl") and txt(e).strip().startswith("Ghi chú") and not any_loq:
            for tr in e.findall(qn("w:tr")):
                if txt(tr).strip().startswith("(2)"):
                    e.remove(tr)
        if e.tag == qn("w:p"):
            t = txt(e).strip()
            if t.startswith("So sánh kết quả"):
                para_set(e, t.replace("nước ngầm", "nước dưới đất"))
            elif t.startswith("+ Thông số không đạt"):
                para_set(e, "+ Thông số không đạt: " + (", ".join(fails) or "-"))
            elif t.startswith("+ Thông số đạt"):
                para_set(e, "+ Thông số đạt: " + ("các thông số còn lại" if fails else "tất cả các thông số"))
    from nuoc_common import chi_tieu_text                    # ô Chỉ tiêu thử nghiệm ghi đủ, thứ tự form (AGENTS 8C)
    lt = d.tables[1]._tbl.findall(qn("w:tr"))
    col = next(i for i, tc in enumerate(lt[0].findall(qn("w:tc"))) if txt(tc).strip().startswith("Chỉ tiêu thử nghiệm"))
    # người dùng 27/11/2026: ô chỉ tiêu giữ chữ của form ("41 thông số tại QCVN 09:2023/BTNMT"), không liệt kê đủ
    fct = next((tr.findall(qn("w:tc"))[col] for t_ in form.tables[1:3] for tr in t_._tbl.findall(qn("w:tr"))[1:2]
                if len(tr.findall(qn("w:tc"))) > col), None)
    set_text(lt[1].findall(qn("w:tc"))[col], re.sub(r"\s+", " ", txt(fct)).strip() if fct is not None else chi_tieu_text(order))
    from Core.Builders.tag_context import style_note_tables
    style_note_tables(d)
    d.save(path)
    return fails, report


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    files = sorted(glob.glob(os.path.join(IN, "TBKQ", "TBKQ - viet - * - nuoc duoi dat - Q326D138952.docx")),
                   key=lambda f: int(re.search(r" - (\d+) - ", f).group(1)))
    for f in files:
        form = docx.Document(FORM)
        fails, rep = apply(f, form)
        print(f"[OK] {os.path.basename(f)}  không đạt: {', '.join(fails) or '-'}")
        for x in rep:
            print("    -", x)
    if a.pdf:
        from Core.Engines.hoso_yaml import config as _hoso_config
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier(dict(_hoso_config("138952"), cert_date="23/11/2026"), None, None, False)).export_files(files)
