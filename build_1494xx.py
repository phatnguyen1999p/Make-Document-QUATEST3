# -*- coding: utf-8 -*-
r"""
Q326D149424 (Di truyền Y học) và Q326D149426 (Gene Solutions Lab) — nước thải, BẢN KHUNG (draft) từ khung người dùng.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D14942x - … - nước thải` về Input\14942x, chỉ đọc):
  - Khung người dùng chép từ hồ sơ Q326D096779 (BV Becamex): `Q326D14942x - TBKQ\3. TBKQ - 1…7 - Q326D096779.docx`
    (2 thư mục giống hệt nhau). Dùng `3. TBKQ - 7` — nước thải QCVN 28:2010/BTNMT, 13 thông số (pH, BOD5, COD, TSS,
    sunfua, amoni, nitrat, phosphat, dầu mỡ động thực vật, tổng coliforms, Salmonella, Shigella, Vibrio cholerae);
    `/1 – /6` là nước uống / nước cấp của Becamex, không dùng.
  - `Q326D14942x - thuc hien\2. BCKQ - Q326D096779.docx` (BCKQ gộp NU + NSH + NT của Becamex) -> giữ phần nước thải.
  - `chi tieu thu nghiem trong chai.xlsx` (chai MTTN26013743 của 096779), `Vị trí lấy mẫu ngày 10082026.xlsx` (hồ sơ
    khác) — không phải dữ liệu của 2 hồ sơ này, không dùng.
  - CHƯA CÓ: BBLM, phiếu yêu cầu, PYC thử nghiệm, ảnh vị trí, KQTN (thư mục `photo`, `YCTN`, `EDOC` trống).

Quyết định của người dùng (20/11/2026, lần 2): tên khách 149424 "CÔNG TY CỔ PHẦN DI TRUYỀN Y HỌC", 149426 "CÔNG TY
  TNHH GENE SOLUTIONS LAB" (không tô vàng); mức giá trị tối đa: "khi nào có thay đổi tôi sẽ cập nhật" (giữ, tô vàng);
  ký hiệu mẫu + GĐV: "tạm thời để trống" (………).
Quyết định của người dùng (20/11/2026): "làm 2 hồ sơ 149426 và 149424, dựng bản draft … tôi có cho một khung dựng sẵn
  từ hồ sơ trước rồi, dựa vào đó mà làm bản khung cho 2 hồ sơ này".

Suy luận của AI (cần người dùng xác nhận) — đều tô vàng:
  1. Mỗi hồ sơ 1 chứng thư (mã trần), 1 mẫu nước thải ký hiệu NT, 13 thông số + mức như khung /7 (QCVN 28:2010/BTNMT,
     giá trị tối đa tính theo hệ số của Becamex — phải tính lại theo cột / hệ số K của khách mới).
  2. 149426: tên, địa chỉ theo GCN đã dùng ở hồ sơ Q326D132809 (Công ty TNHH Gene Solutions Lab, Tầng 3 Phòng 301 Tòa
     nhà WMC, 102 A-B-C Cống Quỳnh). 149424: chưa biết tên / địa chỉ đầy đủ ("Di truyền Y học" theo tên thư mục).
  3. Chưa KQTN: kết quả + phương pháp phòng thí nghiệm "………" (AGENTS mục 13); ngày ban hành = ngày dựng (mục 2).

Chạy:  python build_1494xx.py [149424|149426] [--pdf]
"""
import argparse
import copy
import datetime
import os
import re
import sys
import unicodedata

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                                       # noqa: E402
from form_144954 import para_set, cell_set, label_ph, hl, replace_span, PH   # noqa: E402

TODAY = datetime.date.today().strftime("%d/%m/%Y")
CFG = {
    "149424": dict(dir="Q326D149424 - Di truyền Y học - nước thải", client="Công ty Cổ phần Di truyền Y học",
                   client_ok=True, addr=None),                    # người dùng 20/11/2026: "CÔNG TY CỔ PHẦN DI TRUYỀN Y HỌC"
    "149426": dict(dir="Q326D149426 - Gene Solutions Lab - nước thải", client="Công ty TNHH Gene Solutions Lab",
                   client_ok=True,                                 # người dùng 20/11/2026: "CÔNG TY TNHH GENE SOLUTIONS LAB"
                   addr="Tầng 3, Phòng 301, Tòa nhà WMC, Số 102 A-B-C Cống Quỳnh, phường Bến Thành, "
                        "Thành phố Hồ Chí Minh"),
}
OLD_CLIENT = "Công ty Cổ phần Bệnh viện Đa khoa Quốc tế Becamex"


def N(s):
    return unicodedata.normalize("NFC", s)


def set_or_ph(tc, value, ok=False):
    """Ghi giá trị (tô vàng — suy luận; ok=True: người dùng đã xác nhận, không tô) hoặc '………' tô vàng."""
    cell_set(tc, value if value else PH, yellow=not (value and ok))


def yellow_all(el):
    for r in el.iter(qn("w:r")):
        if r.find(qn("w:t")) is not None:
            hl(r)


def unbold(el):
    for b in list(el.iter(qn("w:b"))) + list(el.iter(qn("w:bCs"))):
        b.getparent().remove(b)


def sub_client(doc, client, ok=False):
    for p in doc.element.body.iter(qn("w:p")):
        if OLD_CLIENT in N(txt(p)):
            t = N(txt(p))
            para_set(p, t.split(OLD_CLIENT)[0])
            r = copy.deepcopy(p.findall(qn("w:r"))[-1])
            r.find(qn("w:t")).text = client or PH
            if not (client and ok):
                hl(r)
            p.append(r)
            r2 = copy.deepcopy(p.findall(qn("w:r"))[0])
            r2.find(qn("w:t")).text = t.split(OLD_CLIENT, 1)[1]
            for h in r2.iter(qn("w:highlight")):
                h.getparent().remove(h)
            p.append(r2)


def fix_header(doc, code):
    for s in doc.sections:
        for hp in (s.header, s.first_page_header):
            for p in hp.paragraphs:
                t = txt(p._p)
                if "Số:" in t and re.search(r"Q3\d{2}[A-D]\d{6}", t):
                    t = re.sub(r"Q3\d{2}[A-D]\d{6}(/[\d.]+)?", code, t)
                    para_set(p._p, re.sub(r"\d{2}/\d{2}/\d{4}", TODAY, t))


def add_assessment(doc, after):
    """Đoạn Đánh giá (AGENTS 8C: luôn có khi có mức) — khung /7 không có, thêm, tô vàng."""
    proto = None
    for p in doc.element.body.iter(qn("w:p")):
        if N(txt(p)).startswith("- Vị trí lấy mẫu"):
            proto = p
            break
    prev = after
    for t in ("Đánh giá:", "So sánh kết quả thử nghiệm các thông số của mẫu nước thải nêu trên với mức quy định "
              "tương ứng tại QCVN 28:2010/BTNMT:", "+ Thông số không đạt: ", "+ Thông số đạt: "):
        p = copy.deepcopy(proto)
        if t.startswith("+"):
            label_ph(p, t)
        else:
            para_set(p, t)
        yellow_all(p)
        if t == "Đánh giá:":
            for r in p.findall(qn("w:r")):
                rp = r.find(qn("w:rPr"))
                if rp is None:
                    rp = OxmlElement("w:rPr"); r.insert(0, rp)
                rp.insert(0, OxmlElement("w:b"))
        prev.addnext(p)
        prev = p


def tbkq(h, c):
    code = f"Q326D{h}"
    IN = os.path.join(WS, "Input", h)
    d = docx.Document(os.path.join(IN, f"Q326D{h} - TBKQ", "3. TBKQ - 7 - Q326D096779.docx"))
    fix_header(d, code)
    for row in d.tables[0].rows:
        lab = row.cells[0].text.strip()
        val = row.cells[-1]._tc
        if lab.startswith("Đơn vị yêu cầu"):
            set_or_ph(val, c["client"], c.get("client_ok"))
        elif lab.startswith("Địa chỉ"):
            set_or_ph(val, c["addr"])
        elif "Giấy yêu cầu" in lab:
            for pp in row._tr.iter(qn("w:p")):
                if "Q326D096779" in txt(pp):
                    replace_span(pp, r"Q326D096779", code)
            set_or_ph(val, None)
        elif lab.startswith("Thời gian"):
            label_ph(val.find(qn("w:p")), "Từ ngày ")
        elif lab.startswith("Địa điểm"):
            set_or_ph(val, None)
        elif lab.startswith("Quy trình"):
            cell_set(val, "QUATEST 3 3030:2025, N2.TC.N.06")                 # AGENTS 8C: có dấu cách
        elif lab.startswith("Thiết bị"):
            set_or_ph(val, None)                                           # chưa có BBLM
        elif lab.startswith("Căn cứ"):
            yellow_all(val)                                                # QCVN 28 theo khung — xác nhận
    sig = d.tables[0].rows[-1]._tr
    for p in sig.iter(qn("w:p")):                                          # GĐV theo người thực hiện (chưa biết)
        if "Nguyễn Khánh Toàn" in txt(p):                                   # người dùng 20/11: để trống
            replace_span(p, r"Nguyễn Khánh Toàn", PH)
            yellow_all(p)
    sub_client(d, c["client"], c.get("client_ok"))
    st = d.tables[1]._tbl.findall(qn("w:tr"))[1].findall(qn("w:tc"))
    set_or_ph(st[0], None)                                                 # vị trí lấy mẫu
    set_or_ph(st[1], None)                                                 # ký hiệu mẫu: để trống (người dùng 20/11)
    # ảnh Becamex -> bỏ, để "………"
    pt = d.tables[3]._tbl
    for r in list(pt.iter(qn("w:r"))):
        if r.find(qn("w:drawing")) is not None:
            r.getparent().remove(r)
    set_or_ph(pt.find(".//" + qn("w:tc")), None)
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("STT", "Stt"))
    for tr in rt._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        unbold(tcs[4])
        if txt(tcs[3]).strip() and "hiện trường" not in txt(tcs[3]):
            cell_set(tcs[3], PH, yellow=True)                              # phương pháp: chờ KQTN
        cell_set(tcs[4], PH, yellow=True)
        yellow_all(tcs[5])                                                 # mức theo hệ số Becamex — tính lại
    nt = next(t for t in d.tables if t.rows[0].cells[0].text.strip().startswith("Ghi chú"))
    for tr in nt._tbl.findall(qn("w:tr")):
        if txt(tr).strip().startswith("(1)"):
            yellow_all(tr)
    add_assessment(d, nt._tbl)
    out = os.path.join(IN, "TBKQ", f"TBKQ - viet - nuoc thai - {code}.docx")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    d.save(out)
    print("[OK] TBKQ", out)
    return out


def bckq(h, c):
    code = f"Q326D{h}"
    IN = os.path.join(WS, "Input", h)
    d = docx.Document(os.path.join(IN, f"Q326D{h} - thuc hien", "2. BCKQ - Q326D096779.docx"))
    for row in d.tables[0].rows:
        lab = row.cells[0].text.strip()
        val = row.cells[-1]._tc
        if any("Số:" in x.text for x in row.cells):
            for pp in row._tr.iter(qn("w:p")):
                if "Q326D096779" in txt(pp):
                    replace_span(pp, r"Q326D096779", code)
        elif lab.startswith("Đơn vị yêu cầu"):
            set_or_ph(val, c["client"], c.get("client_ok"))
        elif lab.startswith("Địa chỉ"):
            set_or_ph(val, c["addr"])
        elif lab.startswith("Nội dung"):
            cell_set(val, "Lấy mẫu, thử nghiệm chất lượng nước thải")
        elif lab.startswith("Địa điểm"):
            set_or_ph(val, None)
        elif lab.startswith("Thời gian"):
            set_or_ph(val, None)
        elif lab.startswith("Người thực hiện"):
            set_or_ph(val, None)
    for i, row in enumerate(d.tables[0].rows):                             # dòng thiết bị (hàng sau nhãn)
        if row.cells[0].text.strip().startswith("Thiết bị") and i + 1 < len(d.tables[0].rows):
            set_or_ph(d.tables[0].rows[i + 1].cells[0]._tc, None)
    sub_client(d, c["client"], c.get("client_ok"))
    st = d.tables[1]._tbl
    for tr in st.findall(qn("w:tr"))[1:]:                                  # chỉ giữ dòng nước thải NT
        if not N(txt(tr)).startswith("Điểm xả nước thải"):
            st.remove(tr)
    nt_row = st.findall(qn("w:tr"))[1].findall(qn("w:tc"))
    set_or_ph(nt_row[0], None)
    set_or_ph(nt_row[1], None)
    ft = next(t for t in d.tables if t.rows[0].cells[0].text.strip() == "Kí hiệu mẫu" and len(t.rows[0].cells) == 5)
    for tr in ft._tbl.findall(qn("w:tr"))[1:]:
        if txt(tr.findall(qn("w:tc"))[0]).strip() != "NT":
            ft._tbl.remove(tr)
        else:
            cell_set(tr.findall(qn("w:tc"))[0], PH, yellow=True)
            cell_set(tr.findall(qn("w:tc"))[1], PH, yellow=True)
    et = next(t for t in d.tables if t.rows[0].cells[0].text.strip() == "Ký hiệu mẫu" and len(t.rows[0].cells) == 3)
    erow = et._tbl.findall(qn("w:tr"))[1].findall(qn("w:tc"))
    cell_set(erow[0], PH, yellow=True)
    cell_set(erow[1], PH, yellow=True)
    cell_set(erow[2], PH, yellow=True)
    body = d.element.body
    paras = list(body.iter(qn("w:p")))
    drop, block = [], None
    for p in paras:
        t = N(txt(p)).strip()
        if t.startswith("- KQTN mẫu NU") or t.startswith("- KQTN mẫu NSH"):
            drop.append(p)
        elif t.startswith("- KQTN mẫu NT"):
            label_ph(p, "- KQTN mẫu ")
            r_ = copy.deepcopy(p.findall(qn("w:r"))[0])
            r_.find(qn("w:t")).text = ": xem tại phiếu "
            for h_ in list(r_.iter(qn("w:highlight"))):
                h_.getparent().remove(h_)
            p.append(r_)
            r2_ = copy.deepcopy(p.findall(qn("w:r"))[1])
            p.append(r2_)
        elif t.startswith("So sánh kết quả thử nghiệm"):
            para_set(p, "So sánh kết quả thử nghiệm các thông số của mẫu nước thải với mức quy định tương ứng tại "
                        "QCVN 28:2010/BTNMT:", yellow=True)
        elif re.match(r"^[abc]\. Phiếu KQTN", t):
            block = t[0]
            if block == "b":
                label_ph(p, "a. Phiếu KQTN số ")
            else:
                drop.append(p)
        elif block and t.startswith(("Ngày gửi mẫu", "Ngày yêu cầu cấp", "Ngày nhận KQTN", "KQTN có trễ hạn")):
            if block != "b":
                drop.append(p)
            elif not t.startswith("KQTN có trễ hạn"):
                label_ph(p, t.split(":")[0] + ": ")
            else:
                label_ph(p, "KQTN có trễ hạn so với yêu cầu của GĐV hay không? ")
        elif t.startswith("Báo cáo của GĐV"):
            block = None
        elif t.startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            replace_span(p, r"\d{1,2}/\d{1,2}/\d{4}", TODAY)
        elif t.startswith("Người báo cáo"):
            replace_span(p, r"Toàn \+ Minh", PH)
            for r in p.iter(qn("w:r")):
                if PH in (txt(r) or ""):
                    hl(r)
    for p in drop:
        p.getparent().remove(p)
    out = os.path.join(IN, "ThucHien", f"BCKQ - nuoc thai - {code}.docx")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    d.save(out)
    print("[OK] BCKQ", out)
    return out


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("ho_so", nargs="*", default=["149424", "149426"])
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    for h in a.ho_so:
        docs = [tbkq(h, CFG[h]), bckq(h, CFG[h])]
        if a.pdf:
            from nuoc_common import make_dossier
            from Core.Exporters.pdf_exporter import PDFExporter
            cfg = dict(code6=h, loai="nuoc thai", kind="nt", cert_date=TODAY, client_vn=CFG[h]["client"] or "………",
                       address_vn=CFG[h]["addr"] or "………", reg_date=TODAY, dates=[TODAY], time_bckq="",
                       site_vn="………", scope_vn="Lấy mẫu, thử nghiệm chất lượng nước thải",
                       procedure="QUATEST 3 3030:2025, N2.TC.N.06", equip=[], executor="Nam", witness_vn="-",
                       samples=[])
            PDFExporter(make_dossier(cfg, None, None, False)).export_files(docs)
