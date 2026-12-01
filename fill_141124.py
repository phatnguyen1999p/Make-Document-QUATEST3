# -*- coding: utf-8 -*-
r"""
Q326D141124 — Công ty Cổ phần Kỹ thuật Môi trường Kỷ Nguyên — nước thải bể khử trùng T401 tại LEGO Manufacturing Vietnam
(1 mẫu 141124-NT, mã trần, TBKQ VN + EN). KQTN MTTN26021103.01 (NT) + .02 (QC, Fe KPH) ngày 26/11/2026.

Nguồn (Z `0.VIMCERTS078\Q326D141124 - MT Kỷ Nguyên - Nước thải tháng 11` -> Input\141124, chỉ đọc):
  - `141124 - BBLM.pdf` (BBLM 05/11/2026, PYC 04/11/2026, 14:00 – 14:45; 141124-NT "Bể khử trùng T-401" 14:30, pH 7,25,
    nhiệt độ 32,7 °C, clo dư 0,58 mg/L); `PYC-Q326D141124.N2.1.pdf` (MTTN26021103, nhận 05/11, dự kiến trả 17/11/2026).
  - Form người dùng (09/11/2026): `Q326D123151 - TBKQ\141124 - TBKQ - vn.docx`, `… - en.docx`,
    `Q326D141124 - thuc hien\Q326D141124 - BCKQ.docx` (30/11/2026: thay bằng bản người dùng sửa trên Z 26/11 — người thực hiện
    Huy, nội dung "Lấy mẫu, giám định chất lượng nước thải") — Table 0 đã cho 141124 nhưng ô KẾT QUẢ PTN còn số của hồ sơ tháng
    trước (vd clorua 84,1, tổng nitơ 9,7; KQTN 141124: 110, 16,8) -> thay toàn bộ ô kết quả PTN theo KQTN 141124, giữ
    form (thứ tự, tên, đơn vị, mức, số đo hiện trường người dùng làm tròn 7,3 / 32,7 / 0,6).

Cách làm: ô kết quả PTN của form VN đặt lại "………" (bản tạm `ThucHien\_checkpoint\form_141124_vn.docx`) rồi điền bằng
`fill_form_nhieu.py 141124` (KQ + phương pháp + Đánh giá, ô chỉ tiêu ghi đủ); bản EN chép kết quả theo từng dòng (dấu chấm
thập phân), Đánh giá EN theo VN; BCKQ form: ngày KQTN, Đánh giá, ngày nhận / trễ hạn, ngày kết thúc / báo cáo = ngày dựng.

Suy luận của AI (cần người dùng xác nhận):
  1. Kết quả PTN của form là của hồ sơ trước -> thay theo KQTN 141124 (AGENTS 13: số liệu lấy từ KQTN của chính hồ sơ).
  2. KQTN có thêm thiếc (Sn) KPH, form không có -> 26/11/2026 thêm dòng tô vàng; người dùng 01/12/2026 "hãy bỏ mục thiếc
     đi, làm giống như 2 bản pdf" (`Q326D141124 - TBKQ\141124 - MT Kỷ Nguyên - TBKQ\141124 - TBKQ - vn/en.pdf`) -> bỏ dòng thiếc.
  3. Ô "Chỉ tiêu thử nghiệm" bản EN ghi theo tên thông số của bảng kết quả EN.

Chạy:  python fill_141124.py [--pdf]
"""
import argparse
import copy
import datetime
import os
import re
import subprocess
import sys
import unicodedata

import docx
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                                         # noqa: E402
from form_144954 import replace_span, para_set, unhl, cell_set, hl   # noqa: E402
from fill_form_nuoc import set_text, sup_run                         # noqa: E402
from Core.Tools.kqtn_late import tre_han_text                        # noqa: E402

IN = os.path.join(WS, "Input", "141124")
CODE = "Q326D141124"
KQ_DATE, SEND = "26/11/2026", "05/11/2026"
CERT_DATE = "30/11/2026"   # người dùng sửa tay trên Z 30/11/2026 11:57 (header VN + EN)
REQ = KQ_DATE          # người dùng 26/11/2026: ngày yêu cầu cấp KQTN = ngày KQTN (PYC ghi dự kiến 17/11)
TODAY = datetime.date.today().strftime("%d/%m/%Y")
FORM_DIR = os.path.join(IN, "Q326D123151 - TBKQ")
TMP = os.path.join(IN, "ThucHien", "_checkpoint", "form_141124_vn.docx")
OUT_VN = os.path.join(IN, "TBKQ", f"TBKQ - viet - 1 - nuoc thai - {CODE}.docx")
OUT_EN = os.path.join(IN, "TBKQ", f"TBKQ - en - 1 - nuoc thai - {CODE}.docx")
FIELD = ("nhiệt độ", "ph", "clo dư", "temperature", "residual chlorine")
ADDR = "Số 105/3A, đường Lê Văn Thọ, phường Thông Tây Hội, Thành phố Hồ Chí Minh"
CONFIG = dict(                                   # cho PDFExporter (make_dossier)
    code6="141124", client_vn="Công ty Cổ phần Kỹ thuật Môi trường Kỷ Nguyên", address_vn=ADDR,
    reg_date="04/11/2026", dates=["05/11/2026"], time_bckq="Ngày 05/11/2026 từ 14:00 đến 14:45",
    site_vn="Nhà máy LEGO Manufacturing Vietnam", scope_vn="Lấy mẫu, giám định chất lượng nước thải",
    procedure="QUATEST 3 3030:2025, N2.TC.N.06", equip=["mettler_s2", "hach_dr900"], executor="Huy",   # BBLM: Hồ Nguyễn Huy
)


def set_after_colon(p, value):
    """Chỉ thay phần sau dấu ':' đầu tiên, giữ nhãn + tab căn thẳng của form."""
    if not replace_span(p, r":.*$", ": " + value):
        para_set(p, value)


def clear_stray_hl(d):
    """Bỏ tô vàng sót của form trong bảng kết quả (vd ô phenol "< 0,015"); giữ dòng thiếc (người dùng 26/11: tô vàng)."""
    for tr in result_table(d)._tbl.findall(qn("w:tr"))[1:]:
        if txt(tr.findall(qn("w:tc"))[1]).strip() in ("Thiếc", "Tin"):
            for tc in tr.findall(qn("w:tc"))[1:]:          # dòng thiếc: tô vàng đủ (EN ô kết quả chép lại mất tô vàng)
                for r in tc.iter(qn("w:r")):
                    if "".join(x.text or "" for x in r.iter(qn("w:t"))).strip():
                        hl(r)
            continue
        unhl(tr)


def strip_hl(path):
    d = docx.Document(path)
    for part in [d.part] + [r.target_part for r in d.part.rels.values() if "header" in r.reltype or "footer" in r.reltype]:
        for h in list(part.element.iter(qn("w:highlight"))):
            h.getparent().remove(h)
    d.save(path)


def fit_group_rows(d):
    """Hàng nhóm (PCB, thuốc BVTV) form ép cao ~10 cm -> tối thiểu 1000 twips theo nội dung (AGENTS mục 9), để VN không bị
    đẩy nhóm PCB sang trang mới, trang trống nửa (30/11/2026)."""
    for tr in result_table(d)._tbl.findall(qn("w:tr")):
        h = tr.find(qn("w:trPr") + "/" + qn("w:trHeight"))
        if h is not None and int(h.get(qn("w:val")) or 0) > 2000:
            h.set(qn("w:val"), "1000"); h.set(qn("w:hRule"), "atLeast")
        elif h is not None and h.get(qn("w:val")) == "482":     # VN form 482, EN 454 -> đồng bộ 454 (VN = EN ngắt trang)
            h.set(qn("w:val"), "454")
        pr = tr.find(qn("w:trPr"))
        if pr is not None and pr.find(qn("w:cantSplit")) is None:   # hàng nhóm không chẻ qua trang
            from docx.oxml import OxmlElement
            pr.append(OxmlElement("w:cantSplit"))


def photo_7cm(d):
    """Ảnh vị trí 8 -> 7 cm (khung 7 – 8 cm, AGENTS mục 3) để phụ lục VN = EN 4 trang, không trang trống nửa (30/11/2026)."""
    from docx.shared import Cm
    for sh in d.inline_shapes:
        if sh.width > Cm(7.05):
            f = Cm(7.0) / sh.width
            sh.width, sh.height = Cm(7.0), int(sh.height * f)


def widths_like_en():
    """Độ rộng cột bảng kết quả VN theo bản EN (form VN cột tên hẹp hơn -> chữ gãy dòng, PCB dời trang; 30/11/2026)."""
    vn, en = docx.Document(OUT_VN), docx.Document(OUT_EN)
    tv, te = result_table(vn)._tbl, result_table(en)._tbl
    ws = [g.get(qn("w:w")) for g in te.find(qn("w:tblGrid")).findall(qn("w:gridCol"))]
    gv = tv.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
    if len(gv) != len(ws):
        return
    for g, w in zip(gv, ws):
        g.set(qn("w:w"), w)
    # cỡ chữ bảng kết quả VN = form / bản EN (12,5pt); ô điền lại thành 13pt làm hàng VN cao hơn, PCB dời trang (30/11/2026)
    from docx.oxml import OxmlElement
    for r in tv.iter(qn("w:r")):
        rp = r.find(qn("w:rPr"))
        if rp is None:
            continue
        for tag in ("w:sz", "w:szCs"):
            e = rp.find(qn(tag))
            if e is not None and e.get(qn("w:val")) == "26":
                e.set(qn("w:val"), "25")
    for tr in tv.findall(qn("w:tr")):
        for tc, w in zip(tr.findall(qn("w:tc")), ws):
            tcw = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
            if tcw is not None and tc.find(qn("w:tcPr") + "/" + qn("w:gridSpan")) is None:
                tcw.set(qn("w:w"), w); tcw.set(qn("w:type"), "dxa")
    vn.save(OUT_VN)


def result_table(d):
    return next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("STT", "Stt", "No.", "No"))


def blank_form():
    d = docx.Document(os.path.join(FORM_DIR, "141124 - TBKQ - vn.docx"))
    for tr in result_table(d)._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        name = txt(tcs[1].find(qn("w:p"))).strip().lower()
        if name.startswith(FIELD):
            continue
        cell = tcs[4]
        for p in cell.findall(qn("w:p")):
            for r in [r for r in p.findall(qn("w:r")) if r.find(qn("w:vertAlign")) is not None]:
                p.remove(r)                              # ký hiệu (2) cũ
            if txt(p).strip():
                para_set(p, "………", yellow=True)
    os.makedirs(os.path.dirname(TMP), exist_ok=True)
    d.save(TMP)


def fix_header_dates(path):
    """Ngày ban hành ở mọi header = ngày KQTN (form ghi sẵn 17/11/2026, chữ chia nhiều run)."""
    d = docx.Document(path)
    for s in d.sections:
        for hp in (s.header, s.first_page_header):
            for p in hp.paragraphs:
                if re.search(r"(Số|No)", p.text):
                    while replace_span(p._p, r"(?<!\d)(?!" + re.escape(CERT_DATE) + r")\d{1,2}\s*/\s*\d{1,2}\s*/\s*\d{4}", CERT_DATE):
                        pass
    from fill_form_nhieu import footer_total_field
    footer_total_field(d)                    # form ghi tĩnh "/4", phụ lục 5 trang -> {= NUMPAGES - 1}
    d.save(path)


def _ct_append(d, head, text):
    for t in d.tables[1:3]:
        trs = t._tbl.findall(qn("w:tr"))
        col = next((i for i, tc in enumerate(trs[0].findall(qn("w:tc"))) if txt(tc).strip().startswith(head)), None)
        if col is not None and len(trs) > 1:
            cell = trs[1].findall(qn("w:tc"))[col]
            hl(set_text(cell, text))
            return


def add_tin(d, is_en):
    """Người dùng 26/11/2026: "KQTN có thì thêm vào giúp tôi, tô vàng" -> dòng thiếc (Sn) sau dòng sắt; bảng VSIP không có
    mức thiếc -> "-"; tô vàng cả dòng."""
    rt = result_table(d)
    trs = rt._tbl.findall(qn("w:tr"))[1:]
    if any(txt(tr.findall(qn("w:tc"))[1]).strip() in ("Thiếc", "Tin") for tr in trs):
        return
    ref = next(tr for tr in trs if txt(tr.findall(qn("w:tc"))[1]).strip() in ("Sắt", "Iron"))
    new = copy.deepcopy(ref)
    tcs = new.findall(qn("w:tc"))
    for tc, v in ((tcs[1], "Tin" if is_en else "Thiếc"), (tcs[4], "< 0.05" if is_en else "< 0,05"), (tcs[5], "-")):
        for r in [r for p in tc.findall(qn("w:p")) for r in p.findall(qn("w:r")) if r.find(qn("w:rPr")) is not None
                  and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None]:
            r.getparent().remove(r)
        set_text(tc, v)
    ref.addnext(new)
    for tc in tcs:
        for r in tc.iter(qn("w:r")):
            hl(r)
    for i, tr in enumerate(rt._tbl.findall(qn("w:tr"))[1:], 1):
        set_text(tr.findall(qn("w:tc"))[0], str(i))


def en_from_vn():
    fix_header_dates(OUT_VN)
    vn = docx.Document(OUT_VN)
    # người dùng 01/12/2026: "hãy bỏ mục thiếc đi, làm giống như 2 bản pdf tôi để trong thư mục 141124 - MT Kỷ Nguyên - TBKQ"
    # -> không thêm dòng thiếc (thay quyết định 26/11 "thêm vào, tô vàng")
    # người dùng 27/11/2026: ô chỉ tiêu giữ chữ form; thêm thiếc (dòng thêm theo KQTN, tô vàng)
    _ct_append(vn, "Chỉ tiêu thử nghiệm", "34 thông số của nước thải khi xả vào hệ thống thu gom nước thải của VSIP")
    clear_stray_hl(vn)
    fit_group_rows(vn)
    photo_7cm(vn)
    vn.save(OUT_VN)
    vn = docx.Document(OUT_VN)
    en = docx.Document(os.path.join(FORM_DIR, "141124 - TBKQ - en.docx"))
    vt, et = result_table(vn)._tbl.findall(qn("w:tr"))[1:], result_table(en)._tbl.findall(qn("w:tr"))[1:]
    assert len(vt) == len(et), (len(vt), len(et))
    for a, b in zip(vt, et):
        ta, tb = a.findall(qn("w:tc")), b.findall(qn("w:tc"))
        if txt(tb[1].find(qn("w:p"))).strip().lower().startswith(FIELD):
            continue
        pa, pb = ta[4].findall(qn("w:p")), tb[4].findall(qn("w:p"))
        for x, y in zip(pa, pb):
            sup = "".join(t.text or "" for r in x.findall(qn("w:r")) if r.find(qn("w:rPr")) is not None
                          and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None for t in r.iter(qn("w:t"))).strip()
            val = "".join(t.text or "" for r in x.findall(qn("w:r")) if not (r.find(qn("w:rPr")) is not None
                          and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None) for t in r.iter(qn("w:t")))
            for r in [r for r in y.findall(qn("w:r")) if r.find(qn("w:vertAlign")) is not None
                      or (r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None)]:
                y.remove(r)
            para_set(y, val.strip().replace(",", "."))
            if sup:
                r = copy.deepcopy(y.findall(qn("w:r"))[-1])
                for ch in list(r):
                    if ch.tag != qn("w:rPr"):
                        r.remove(ch)
                rp = r.find(qn("w:rPr"))
                if rp is None:
                    from docx.oxml import OxmlElement
                    rp = OxmlElement("w:rPr"); r.insert(0, rp)
                from docx.oxml import OxmlElement
                va = OxmlElement("w:vertAlign"); va.set(qn("w:val"), "superscript"); rp.append(va)
                t = OxmlElement("w:t"); t.text = " " + sup
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); r.append(t); y.append(r)
        # phương pháp: chép theo VN (fix_methods có thể đã sửa)
        ma, mb = txt(ta[3]).strip(), txt(tb[3]).strip()
        if ma and mb and ma != mb and not mb.lower().startswith("on"):
            set_text(tb[3], ma)
    # ngày header
    for s in en.sections:
        for hp in (s.header, s.first_page_header):
            for p in hp.paragraphs:
                if "No" in p.text:
                    for t_ in p._p.iter(qn("w:t")):
                        if t_.text and re.search(r"\d{1,2}/\d{1,2}/\d{4}", t_.text):
                            t_.text = re.sub(r"\d{1,2}/\d{1,2}/\d{4}", CERT_DATE, t_.text)
    # Đánh giá theo VN
    fails_vn = next((p.text.split(":", 1)[1].strip() for p in vn.paragraphs if "Thông số không đạt" in p.text), "-")
    names = {txt(a.findall(qn("w:tc"))[1].find(qn("w:p"))).strip(): txt(b.findall(qn("w:tc"))[1].find(qn("w:p"))).strip()
             for a, b in zip(vt, et)}
    fails_en = "-" if fails_vn in ("-", "") else ", ".join(names.get(x.strip(), x.strip()) for x in fails_vn.split(","))
    for p in en.paragraphs:
        if p.text.strip().startswith("+ Non-compliant"):
            set_after_colon(p._p, fails_en)
        elif p.text.strip().startswith("+ Compliant"):
            set_after_colon(p._p, "all parameters" if fails_en == "-" else "the remaining parameters")
    # chỉ tiêu thử nghiệm (EN): tên thông số bảng kết quả
    lst = []
    for b in et:
        ps = [txt(p).strip() for p in b.findall(qn("w:tc"))[1].findall(qn("w:p")) if txt(p).strip()]
        if ps:
            nm = ps[0].lstrip("+ ").strip()
            lst.append(nm if nm[:2].isupper() or nm.startswith(("pH", "BOD", "COD")) else nm[0].lower() + nm[1:])
    for t in en.tables[1:3]:
        trs = t._tbl.findall(qn("w:tr"))
        heads = [txt(tc).strip().lower() for tc in trs[0].findall(qn("w:tc"))]
        col = next((i for i, h in enumerate(heads) if h.startswith(("parameter", "test parameter"))), None)
        if col is not None and len(trs) > 1:
            hl(set_text(trs[1].findall(qn("w:tc"))[col],
                        "34 effluent parameters for discharge into the VSIP wastewater collection system"))
            break
    clear_stray_hl(en)
    fit_group_rows(en)
    photo_7cm(en)
    en.save(OUT_EN)
    fix_header_dates(OUT_EN)
    print("[OK] EN", OUT_EN, "| không đạt:", fails_en)
    return fails_vn


def bckq(fails_vn):
    d = docx.Document(os.path.join(IN, "Q326D141124 - thuc hien", f"{CODE} - BCKQ.docx"))
    tb = docx.Document(OUT_VN)
    ct = txt(tb.tables[1]._tbl.findall(qn("w:tr"))[1].findall(qn("w:tc"))[2]).strip()
    for p in d.element.body.iter(qn("w:p")):
        t = unicodedata.normalize("NFC", txt(p)).strip()
        if t.startswith("- KQTN mẫu 141124 - NT"):
            para_set(p, f"- KQTN mẫu 141124 - NT: xem tại phiếu KQTN số MTTN26021103.01 ngày {KQ_DATE};")
        elif t.startswith("- KQTN mẫu 141124 - QC"):
            para_set(p, f"- KQTN mẫu 141124 - QC: xem tại phiếu KQTN số MTTN26021103.02 ngày {KQ_DATE};")
        elif t.startswith("(Hàm lượng sắt"):
            para_set(p, "(Hàm lượng sắt < 0,01 mg/L, phù hợp với bản chất nước khử ion)")
        elif t.startswith("+ Thông số đạt"):
            set_after_colon(p, "tất cả các thông số" if fails_vn in ("-", "") else "các thông số còn lại")
        elif t.startswith("+ Thông số không đạt"):
            set_after_colon(p, fails_vn or "-")
        elif t.startswith("Phiếu KQTN số"):
            para_set(p, f"Phiếu KQTN số MTTN26021103 ngày {KQ_DATE}")
        elif t.startswith("Ngày yêu cầu cấp KQTN"):
            set_after_colon(p, REQ)
        elif t.startswith("Ngày nhận KQTN"):
            set_after_colon(p, KQ_DATE)
        elif t.startswith("KQTN có trễ hạn"):
            para_set(p, "KQTN có trễ hạn so với yêu cầu của GĐV hay không? " + tre_han_text(KQ_DATE, SEND, REQ, "………"))
        elif t.startswith("Ngày kết thúc hồ sơ thực tế"):
            para_set(p, f"Ngày kết thúc hồ sơ thực tế: {TODAY}")
        elif t.startswith("Ngày báo cáo"):
            para_set(p, f"Ngày báo cáo: {TODAY}")
    for tbl in d.tables:
        for tr in tbl._tbl.findall(qn("w:tr")):
            tcs = tr.findall(qn("w:tc"))
            if len(tcs) == 3 and "141124" in txt(tcs[1]) and "VSIP" in txt(tcs[2]):
                cell_set(tcs[2], ct)
    os.makedirs(os.path.join(IN, "ThucHien"), exist_ok=True)
    out = os.path.join(IN, "ThucHien", f"BCKQ - nuoc thai - {CODE}.docx")
    d.save(out)
    print("[OK] BCKQ", out)
    return out


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    blank_form()
    subprocess.run([sys.executable, os.path.join(WS, "fill_form_nhieu.py"), "141124"], check=True)
    fails = en_from_vn()
    widths_like_en()
    out = bckq(fails)
    for f in (OUT_VN, OUT_EN, out):        # người dùng 01/12/2026: "xóa hết tô vàng" (cả dòng thiếc, ô chỉ tiêu)
        strip_hl(f)
    if a.pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier(dict(CONFIG, cert_date=CERT_DATE), None, None, False)).export_files([OUT_VN, OUT_EN, out])
    from Core.Tools.qa_check import check_single_docx
    for f in (OUT_VN, OUT_EN, out):
        r = check_single_docx(f, code=CODE)
        print(r.get("status"), os.path.basename(f), [i for i in r.get("issues", []) if "Placeholder" not in i and "Yellow" not in i])
