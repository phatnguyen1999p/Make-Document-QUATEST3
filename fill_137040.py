# -*- coding: utf-8 -*-
r"""
Q326D137040 — Công ty Cổ phần Đầu tư Nước Tân Hiệp — nước sinh hoạt 1 mẫu: TBKQ điền THẲNG vào form GĐV để ở gốc thư mục
hồ sơ (`3. TBKQ - Q326D137036.docx`, cùng khách, 10 thông số nhóm A).

Quyết định của người dùng (10/12/2026, quy tắc form gốc): "hồ sơ có form GĐV để sẵn trong thư mục thì làm ĐÚNG Y form:
giữ nguyên tên + thứ tự chỉ tiêu, giới hạn, số cột, độ rộng cột; CHỈ điền kết quả, thông tin hồ sơ, ghép hình";
"BBLM > KQTN > form". Script này chỉ thay:
  - số hồ sơ / chứng thư (header form mới BM201.06 — chỉ "Số"), ngày giám định 30/11/2026, địa điểm + vị trí lấy mẫu
    theo BBLM ("Phòng thí nghiệm của Nhà máy nước Tân Hiệp 2", "Vòi nước dịch vụ - Phòng thí nghiệm"), ký hiệu mẫu
    137040-NSH, thời điểm lấy mẫu 09:15 ngày 30/11/2026;
  - cột Kết quả theo KQTN MTTN26023498.01 (bản "đang xử lý", 10/12/2026) + số đo hiện trường BBLM (pH 7,73; clo dư 0,91;
    mùi không có mùi lạ);
  - ô Phương pháp của Asen: form "SMEWW 3114C:2023", KQTN "US EPA 200.8" (phương pháp khác hẳn — KQTN > form, AGENTS 8C
    điểm 0: sửa chữ, giữ khung ô); các phương pháp khác chỉ khác cách viết -> giữ form;
  - ảnh vị trí lấy mẫu (`Q326D137040 - photo\0. Photo\Vị trí lấy mẫu.jpg`, cùng bề rộng ảnh form).
Giữ nguyên phần còn lại của form (cách viết "QUATEST3", "Từ dd/mm/yyyy", thiết bị, Ghi chú (2), câu Đánh giá).

BCKQ vẫn dựng bằng build_137040.py (nuoc_common); script này chỉ ghi đè TBKQ.

Chạy:  python build_137040.py && python fill_137040.py --pdf
"""
import argparse
import os
import re
import sys

import docx
from docx.oxml.ns import qn
from docx.shared import Emu

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from Core.Tools.kqtn_reader import read_kqtn                     # noqa: E402
from Core.Styling.elements import new_form_headers                # noqa: E402
from nuoc_common import _landscape                                # noqa: E402
from fill_144115 import set_cell_text, ttext                      # noqa: E402

IN = os.path.join(WS, "Input", "137040")
FORM = os.path.join(IN, "3. TBKQ - Q326D137036.docx")
OUT = os.path.join(IN, "TBKQ", "TBKQ - viet - nuoc sinh hoat - Q326D137040.docx")
KQTN = os.path.join(IN, "TBKQ", "Edoc", "KQ-Q326D137040-MTTN26023498.01.pdf")
PHOTO = os.path.join(IN, "Q326D137040 - photo", "0. Photo", "Vị trí lấy mẫu.jpg")
CODE = "Q326D137040"
SITE = "Phòng thí nghiệm của Nhà máy nước Tân Hiệp 2, số 226, đường Dương Công Khi, xã Hóc Môn, Thành phố Hồ Chí Minh"
FIELD = {"ph": "7,73", "clo dư": "0,91", "mùi": "Không có mùi lạ"}
# tên thông số form -> từ khóa trong tên KQTN (chữ thường)
KEY = [("màu", "độ màu"), ("độ đục", "độ đục"), ("asen", "asen"), ("permanganat", "permanganat"), ("amoni", "amoni"),
       ("coliform", "coliforms"), ("escherichia", "escherichia")]
METHOD = {"asen": "US EPA 200.8"}


def main(pdf=False):
    d = docx.Document(FORM)
    for part in [d.element.body] + [h._element for s in d.sections for h in (s.header, s.first_page_header, s.footer)]:
        for t in part.iter(qn("w:t")):
            if t.text and "137036" in t.text:                 # mã form tách run "Q326D" | "137036"
                t.text = t.text.replace("137036", "137040")
    new_form_headers(d)                                       # header chỉ "Số: <số>" (BM201.06)

    for t in d.tables:
        for row in t.rows:
            tcs = row._tr.findall(qn("w:tc"))
            lab = ttext(tcs[0]).strip() if tcs else ""
            for tc in tcs:
                tx = ttext(tc).strip()
                if lab.startswith("Thời gian giám định") and tx.startswith("Từ"):
                    set_cell_text(tc, "Từ 30/11/2026")
                elif lab.startswith("Địa điểm giám định") and "Tân Hiệp 2" in tx:
                    set_cell_text(tc, SITE)
                elif tx == "Vòi nước dịch vụ tại phòng thí nghiệm":
                    set_cell_text(tc, "Vòi nước dịch vụ - Phòng thí nghiệm")
                elif re.fullmatch(r"\d{6}-NSH", tx):
                    set_cell_text(tc, "137040-NSH")
                elif re.fullmatch(r"\d\d:\d\d ngày \d\d/\d\d/\d{4}", tx):
                    set_cell_text(tc, "09:15 ngày 30/11/2026")

    k = read_kqtn(KQTN)
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("Stt", "STT"))
    used = set()
    for row in rt.rows[1:]:
        tcs = row._tr.findall(qn("w:tc"))
        name = ttext(tcs[1]).strip().lower()
        fk = next((f for f in FIELD if name.startswith(f)), None)
        if fk:
            set_cell_text(tcs[4], FIELD[fk])
            print(f"  {name[:40]:40s} <- BBLM {FIELD[fk]}")
            continue
        kw = next((b for a, b in KEY if a in name), None)
        hit = [r for r in k["rows"] if kw and kw in r.name.lower()]
        if len(hit) != 1:
            raise SystemExit(f"không ghép được thông số form '{name}' -> {[r.name for r in hit]}")
        v, loq, _kph = hit[0].ket_qua()
        v = re.sub(r"^<\s*1⁽ᶜ⁾$", "< 1", v.strip())
        set_cell_text(tcs[4], v, sup="(2)" if loq else None)
        for a, m in METHOD.items():
            if a in name:
                set_cell_text(tcs[3], m)
        used.add(hit[0].name)
        print(f"  {name[:40]:40s} <- {hit[0].name[:40]:40s} {v}{' (2)' if loq else ''}")
    miss = [r.name for r in k["rows"] if r.name not in used]
    if miss:
        raise SystemExit(f"thông số KQTN không có trong form: {miss}")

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
        import build_137040 as B
        PDFExporter(make_dossier(dict(B.CONFIG), None, None, False)).export_files(
            [OUT, os.path.join(IN, "ThucHien", "BCKQ - nuoc sinh hoat - Q326D137040.docx")])


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    main(ap.parse_args().pdf)
