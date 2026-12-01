# -*- coding: utf-8 -*-
r"""
Q326D143553 — Công ty TNHH Quickpack Việt Nam — nước uống: NU1 (vòi đầu vào trước bộ lọc, phòng Lab) /1, NU2 (vòi đầu ra
sau bộ lọc) /2. KQTN MTTN26021721 .01 "Nước uống 1", .02 "Nước uống 2" ngày 27/11/2026 (nhận mẫu 11/11/2026).

Nguồn (Z `Q326D143553 - Quickpack VN - nuoc uong` -> Input\143553, chỉ đọc): BBLM `4. E.doc\143553 - BBLM.pdf`, PYC thử
nghiệm `0. PYC\PYC-Q326D143553.N2.1.pdf`; form người dùng 14/11/2026: `3. Thông báo kết quả\3. TBKQ - 1/2 - Q326D143553.docx`,
`2. Báo cáo kết quả\2. BCKQTĐ - Q326D143553.docx`. Thư mục `Q326D112883 - *` là hồ sơ cũ cùng khách (tham khảo).

Cách làm (AGENTS 13 — có form thì làm theo form, chỉ điền KQ + phương pháp): TBKQ bằng `python fill_form_nhieu.py 143553`
(NU1/NU2 = "Nước uống 1/2"; /1 không có đoạn Đánh giá -> thêm; ô chỉ tiêu giữ chữ form); script này điền BCKQ form.

Suy luận của AI (cần người dùng xác nhận):
  1. Bảng Đánh giá BCKQ form chỉ có dòng NU2 -> thêm dòng NU1 (đạt hết).
  2. Ngày yêu cầu cấp KQTN = ngày KQTN 27/11/2026 (người dùng 26–27/11; form ghi 17/11 theo PYC).

Bản chuẩn từ 01/12/2026 = bản người dùng sửa tay trên Z (chép về Input, bản AI 28/11 sao lưu ở scratchpad), script có chốt
`--dung-lai` (người dùng 01/12/2026 "Có, làm luôn"). Chỗ người dùng sửa so với bản AI 28/11:
  - TBKQ VN /1 (30/11 17:15): Nội dung yêu cầu "Lấy mẫu và giám định chất lượng nước" (AI: "… nước uống"); bỏ đoạn Đánh giá.
  - TBKQ EN /1, /2 (01/12 13:13): người dùng sửa trên Z (bản EN chỉ có trên Z).
  - BCKQ (30/11 17:09): "Phiếu KQTN số MTTN26021721 ngày 27/11/2026" (bỏ "(.01, .02)"), bảng Đánh giá bỏ dòng NU1, ngày yêu cầu
    cấp / ngày nhận KQTN 30/11/2026, ngày kết thúc / ngày báo cáo 30/11/2026.
Chạy:  python fill_form_nhieu.py 143553 && python fill_143553.py [--pdf]
"""
import argparse
import copy
import datetime
import os
import sys
import unicodedata

import docx
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                                        # noqa: E402
from form_144954 import replace_span, para_set, cell_set            # noqa: E402
from Core.Tools.kqtn_late import tre_han_text                       # noqa: E402

IN = os.path.join(WS, "Input", "143553")
CODE = "Q326D143553"
KQ_DATE, SEND = "27/11/2026", "11/11/2026"
REQ = KQ_DATE
TODAY = datetime.date.today().strftime("%d/%m/%Y")
CONFIG = dict(
    code6="143553", client_vn="Công ty TNHH Quickpack Việt Nam",
    address_vn="Lô F4-1, lô F4-2, đường số 13, Khu công nghiệp Thuận Đạo mở rộng, xã Long Cang, tỉnh Tây Ninh",
    reg_date="10/11/2026", dates=["11/11/2026"], time_bckq="Ngày 11/11/2026 từ 09:30 đến 10:30",
    site_vn="Nhà máy Quickpack Việt Nam", scope_vn="Lấy mẫu và giám định chất lượng nước uống",
    procedure="QUATEST 3 3030:2025, N2.TC.N.07", equip=[], executor="Tuấn",
)


def bckq():
    d = docx.Document(os.path.join(IN, "2. Báo cáo kết quả", f"2. BCKQTĐ - {CODE}.docx"))
    for p in d.element.body.iter(qn("w:p")):
        t = unicodedata.normalize("NFC", txt(p)).strip()
        if t.startswith("Phiếu KQTN số"):
            para_set(p, f"Phiếu KQTN số MTTN26021721 (.01, .02) ngày {KQ_DATE}")
        elif t.startswith("Ngày yêu cầu cấp KQTN"):
            para_set(p, f"Ngày yêu cầu cấp KQTN: {REQ}")
        elif t.startswith("Ngày nhận KQTN"):
            para_set(p, f"Ngày nhận KQTN: {KQ_DATE}")
        elif t.startswith("KQTN có trễ hạn"):
            para_set(p, "KQTN có trễ hạn so với yêu cầu của GĐV hay không? " + tre_han_text(KQ_DATE, SEND, REQ, "………"))
        elif t.startswith("Ngày kết thúc hồ sơ thực tế"):
            para_set(p, f"Ngày kết thúc hồ sơ thực tế: {TODAY}")
        elif t.startswith("Ngày báo cáo"):
            para_set(p, f"Ngày báo cáo: {TODAY}")
    for tbl in d.tables:
        trs = tbl._tbl.findall(qn("w:tr"))
        if trs and txt(trs[0]).strip().startswith("Ký hiệu mẫu") and "đạt" in txt(trs[0]):
            row = next(tr for tr in trs[1:] if txt(tr.findall(qn("w:tc"))[0]).strip() == "NU2")
            new = copy.deepcopy(row)
            row.addprevious(new)
            for tr, ky in ((new, "NU1"), (row, "NU2")):
                tcs = tr.findall(qn("w:tc"))
                cell_set(tcs[0], ky); cell_set(tcs[1], "Tất cả các chỉ tiêu"); cell_set(tcs[2], "-")
    os.makedirs(os.path.join(IN, "ThucHien"), exist_ok=True)
    out = os.path.join(IN, "ThucHien", f"BCKQ - nuoc uong - {CODE}.docx")
    d.save(out)
    print("[OK] BCKQ", out)
    return out


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--dung-lai", action="store_true", help="dựng đè bản người dùng sửa trên Z")
    a = ap.parse_args()
    if not a.dung_lai:   # người dùng 01/12/2026 "Có, làm luôn": bản trên Z (người dùng sửa tay 30/11–01/12) là bản chuẩn
        print("[CHỐT] 143553: TBKQ/BCKQ là bản người dùng sửa trên Z (đã chép về Input 01/12/2026) — không dựng đè. "
              "Dựng lại từ đầu (mất chỗ sửa tay): thêm --dung-lai")
        sys.exit(0)
    out = bckq()
    if a.pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        tb = [os.path.join(IN, "TBKQ", f"TBKQ - viet - {n} - nuoc uong - {CODE}.docx") for n in (1, 2)]
        PDFExporter(make_dossier(dict(CONFIG, cert_date=KQ_DATE), None, None, False)).export_files(tb + [out])
    from Core.Tools.qa_check import check_single_docx
    r = check_single_docx(out, code=CODE)
    print(r.get("status"), [i for i in r.get("issues", []) if "Placeholder" not in i and "Yellow" not in i])
