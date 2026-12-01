# -*- coding: utf-8 -*-
r"""
Q326D124248 — Công ty TNHH ON Semiconductor Việt Nam — nước thải sau xử lý đấu nối KCN Biên Hòa 2 (1 mẫu NT, mã trần).
KQTN MTTN26020855.01 (NT, 32 thông số) + .02 (QC, TSS KPH) ngày 26/11/2026 (nhận mẫu 05/11/2026).

Nguồn (Z `0.VIMCERTS078\Q326D124248 - ON SEMICONDUCTOR - NUOC THAI` -> Input\124248, chỉ đọc):
  - `0.  BGDHT .pdf` = `4. Edoc\124248 - BBLM.pdf` (BBLM 05/11/2026, 08:45 – 09:20, Nghĩa); `THUC HIEN\Phu luc 1-Gioi han tiep
    nhan NMBH2-VN.PDF` (mức tiếp nhận KCN Biên Hòa 1 & 2); `THUC HIEN\V078 - phu luc YCTN …doc`.
  - Form người dùng: `3. TBKQ - Q326D124248.docx` (21/11/2026), `2. BCKQ - Q326D124248.docx` (18/11/2026).
  - Không có PYC thử nghiệm (ngày dự kiến trả) trong hồ sơ.

Cách làm (AGENTS mục 13, 8C điểm 0 — chỉ điền form): TBKQ bằng `python fill_form_nhieu.py 124248` (KQ + phương pháp + Đánh
giá, ô chỉ tiêu ghi đủ); script này điền BCKQ form: ngày KQTN, QC, Đánh giá, ngày yêu cầu cấp / nhận KQTN, trễ hạn,
ngày kết thúc hồ sơ / báo cáo = ngày dựng.

Suy luận của AI (cần người dùng xác nhận):
  1. (Người dùng 26/11/2026) Ngày yêu cầu cấp KQTN = ngày KQTN 26/11/2026 (không có PYC thử nghiệm) -> trễ hạn "không".
  2. Form BCKQ ghi sẵn KQTN "ngày 20/11/2026", QC "TSS < 0,2 mg/L" -> sửa theo phiếu: 26/11/2026, QC TSS KPH (< 2 mg/L).
  3. Đánh giá theo TBKQ: tổng nitơ 42,5 mg/L > 40 mg/L -> không đạt; các thông số còn lại đạt.

Chạy:  python fill_form_nhieu.py 124248 && python fill_124248.py [--pdf]
"""
import argparse
import datetime
import os
import re
import sys
import unicodedata

import docx
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                                        # noqa: E402
from form_144954 import replace_span, para_set, unhl, cell_set, hl  # noqa: E402
from Core.Tools.kqtn_late import tre_han_text                       # noqa: E402

IN = os.path.join(WS, "Input", "124248")
CODE = "Q326D124248"
KQ_DATE, SEND = "26/11/2026", "05/11/2026"
REQ = KQ_DATE                    # người dùng 26/11/2026: "lấy ngày yêu cầu cấp là ngày KQTN" (không có PYC thử nghiệm)
TODAY = datetime.date.today().strftime("%d/%m/%Y")
FAIL = "Tổng nitơ (42,5 mg/L; giới hạn 40 mg/L)"
SITE = "Số 10, đường 17A, Khu công nghiệp Biên Hòa 2, phường Trấn Biên, Thành phố Đồng Nai"

CONFIG = dict(                                  # cho PDFExporter (make_dossier)
    code6="124248", client_vn="Công ty TNHH ON Semiconductor Việt Nam", address_vn=SITE,
    reg_date="02/10/2026", dates=["05/11/2026"], time_bckq="Ngày 05/11/2026 từ 08:45 đến 09:20",
    site_vn=f"Nhà máy của Công ty TNHH ON Semiconductor Việt Nam, {SITE}",
    scope_vn="Lấy mẫu và giám định chất lượng nước thải", procedure="QUATEST 3 3030:2025, N2.TC.N.06",
    equip=["mettler_s2", "hach_dr300"], executor="Nghĩa",
)


def bckq():
    d = docx.Document(os.path.join(IN, f"2. BCKQ - {CODE}.docx"))
    tb = docx.Document(os.path.join(IN, "TBKQ", f"TBKQ - viet - 1 - nuoc thai - {CODE}.docx"))
    ct = txt(tb.tables[1]._tbl.findall(qn("w:tr"))[1].findall(qn("w:tc"))[2]).strip()
    for p in d.element.body.iter(qn("w:p")):
        t = unicodedata.normalize("NFC", txt(p)).strip()
        if t.startswith("- KQTN mẫu QC"):
            para_set(p, f"- KQTN mẫu QC: xem tại phiếu KQTN số MTTN26020855.02 ngày {KQ_DATE}; KQTN hàm lượng TSS < 2 mg/L "
                        f"(phù hợp bản chất mẫu QC);")
        elif t.startswith(("- KQTN mẫu NT", "Phiếu KQTN số")):
            replace_span(p, r"\d{1,2}/\d{1,2}/\d{4}", KQ_DATE); unhl(p)
        elif t.startswith("Ngày yêu cầu cấp KQTN"):
            para_set(p, f"Ngày yêu cầu cấp KQTN: {REQ}")
        elif t.startswith("Ngày nhận KQTN"):
            para_set(p, f"Ngày nhận KQTN: {KQ_DATE}")
        elif t.startswith("KQTN có trễ hạn"):
            para_set(p, "KQTN có trễ hạn so với yêu cầu của GĐV hay không? " + tre_han_text(KQ_DATE, SEND, REQ, "………"))
        elif t.startswith("Ngày kết thúc hồ sơ thực tế"):
            para_set(p, f"Ngày kết thúc hồ sơ thực tế: {TODAY}")
        elif t.startswith("Ngày báo cáo"):
            replace_span(p, r"\d{1,2}/\d{1,2}/\d{4}", TODAY)
    for tbl in d.tables:
        for tr in tbl._tbl.findall(qn("w:tr")):
            tcs = tr.findall(qn("w:tc"))
            if len(tcs) == 3 and txt(tcs[0]).strip() == "NT":
                if "thông số" in txt(tcs[2]) or "………" in txt(tcs[2]) and "………" not in txt(tcs[1]):
                    cell_set(tcs[2], ct)                      # ô chỉ tiêu ghi đủ (AGENTS 8C, 21/11/2026)
                elif "………" in txt(tcs[1]):                   # bảng Đánh giá: Ký hiệu | đạt | không đạt
                    cell_set(tcs[1], "Các thông số còn lại")
                    cell_set(tcs[2], FAIL)
            elif len(tcs) == 3 and txt(tcs[1]).strip() == "NT" and "thông số" in txt(tcs[2]):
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
    out = bckq()
    if a.pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        tb = os.path.join(IN, "TBKQ", f"TBKQ - viet - 1 - nuoc thai - {CODE}.docx")
        PDFExporter(make_dossier(dict(CONFIG, cert_date=KQ_DATE), None, None, False)).export_files([tb, out])
    from Core.Tools.qa_check import check_single_docx
    r = check_single_docx(out, code=CODE)
    print(r.get("status"), [i for i in r.get("issues", []) if "Placeholder" not in i and "Yellow" not in i])
