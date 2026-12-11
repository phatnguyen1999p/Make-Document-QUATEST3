"""Q326D151669 — Tiệm bánh Kacha — nước sinh hoạt (mẫu khách gửi), 1 chứng thư (mã trần), TBKQ VN.

Nguồn: TBKQ người dùng làm tay trên Z `Q326D151669 - TBKQ\\Q326D151669 - TBKQ.docx` (08/12/2026, chép về
Input\\151669, chỉ đọc), KQTN MTTN26023211 (Edoc). Kết quả, phương pháp, mức giữ nguyên của người dùng.

Quyết định của người dùng (11/12/2026): "sửa TBKQ hồ sơ 151669 cho đúng form mới, sửa luôn cả PDF".

Sửa theo form mới (form AI dựng cho nước sinh hoạt, vd 151453; AGENTS mục 2, 8C):
  - Table 0: bỏ dòng "Cơ sở tiến hành giám định: QUATEST3 3030:2025" ở vị trí 4 -> dòng "Quy trình thực hiện:
    QUATEST 3 3030:2025, N2.TC.N.01" đặt sau "Địa điểm giám định" (nước sinh hoạt luôn N2.TC.N.01 — 8C);
  - "Từ 26/11/2026" -> "Từ ngày 26/11/2026" (mục 2);
  - header section bìa (trang 2 trở đi, không in vì bìa 1 trang) còn số/ngày form cũ "00795/N2.25/DG/3, Ngày
    08/12/2026" -> chép header trang 1 ("Số: Q326D151669");
  - đánh giá nước sinh hoạt dùng chữ "thông số" (8C NU/NSH điểm 4); ghi chú ⁽¹⁾ bỏ "..." sau ký hiệu;
  - gỡ tô vàng sót (không hiện trên PDF người dùng).
  Giữ như bản người dùng (lỗi QA do form): gạch đầu dòng Table 0 thụt treo (bỏ thì "số:" rớt dòng), đường kết thúc.

Chạy: python fix_151669.py [--pdf]
"""
import argparse
import copy
import os
import re
import sys
import unicodedata

import docx
from docx.oxml.ns import qn

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)
CODE = "Q326D151669"
IN = os.path.join(ROOT, "Input", "151669")
SRC = os.path.join(IN, "Q326D151669 - TBKQ", "Q326D151669 - TBKQ.docx")
OUT = os.path.join(IN, "TBKQ", f"TBKQ - viet - nuoc sinh hoat - {CODE}.docx")


def set_text(p, text):
    runs = [r for r in p.runs]
    runs[0].text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


def label_row(t0, label):
    for row in t0.rows:
        if row.cells[0].text.strip().startswith(label):
            return row
    raise KeyError(label)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    d = docx.Document(SRC)

    # 1. header section bìa: thay header mặc định bằng nội dung header trang 1
    s0 = d.sections[0]
    hdr, first = s0.header._element, s0.first_page_header._element
    for ch in list(hdr):
        hdr.remove(ch)
    for ch in first:
        hdr.append(copy.deepcopy(ch))

    # 2. Table 0
    t0 = d.tables[0]
    co_so = label_row(t0, "Cơ sở tiến hành giám định")
    dia_diem = label_row(t0, "Địa điểm giám định")
    set_text(co_so.cells[0].paragraphs[0], "Quy trình thực hiện")
    set_text(co_so.cells[-1].paragraphs[0], "QUATEST 3 3030:2025, N2.TC.N.01")
    dia_diem._tr.addnext(co_so._tr)
    tg = label_row(t0, "Thời gian giám định").cells[-1].paragraphs[0]
    if re.fullmatch(r"Từ \d{2}/\d{2}/\d{4}", tg.text.strip()):
        set_text(tg, tg.text.strip().replace("Từ ", "Từ ngày ", 1))
    # gạch đầu dòng Table 0 giữ như bản người dùng (bỏ thụt treo làm "số:" rớt dòng)

    # 3. Đánh giá + ghi chú
    for p in d.paragraphs:
        nfc = unicodedata.normalize("NFC", p.text)     # form gõ tay lẫn chữ tổ hợp (vd "tất")
        if "các chỉ tiêu" in nfc and ("So sánh" in nfc or "tất cả" in nfc):
            runs = p.runs
            i = next(k for k, r in enumerate(runs)
                     if any(w in unicodedata.normalize("NFC", r.text) for w in ("tất cả", "So sánh")))
            tail = unicodedata.normalize("NFC", "".join(r.text for r in runs[i:]))
            runs[i].text = tail.replace("các chỉ tiêu", "các thông số")
            for r in runs[i + 1:]:
                r._element.getparent().remove(r._element)
        if p.text.strip().startswith("+ Chỉ tiêu"):
            for r in p.runs:
                if "Chỉ tiêu" in r.text:
                    r.text = r.text.replace("Chỉ tiêu", "Thông số")
                    break
    for t in d.tables:
        for row in t.rows:
            c = row.cells[0]
            if c.text.strip().startswith("(1)") and "..." in c.text:
                for r in c.paragraphs[0].runs:
                    r.text = r.text.replace("...", "").rstrip() if "..." in r.text else r.text

    # 4. gỡ tô vàng sót
    for el in d.element.iter(qn("w:highlight")):
        el.getparent().remove(el)

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    d.save(OUT)
    print("[OK]", OUT)
    if a.pdf:
        from Core import Dossier, ClientInfo
        from Core.Exporters.pdf_exporter import PDFExporter
        dz = Dossier(code=CODE, cert_date="", sample_date="26/11/2026", dossier_type="water",
                     client=ClientInfo(name_vn="Tiệm bánh Kacha"), input_dir=IN, output_dir="", network_dir="")
        PDFExporter(dz).export_files([OUT])


if __name__ == "__main__":
    main()
