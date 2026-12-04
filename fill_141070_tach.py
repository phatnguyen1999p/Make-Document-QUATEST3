# -*- coding: utf-8 -*-
"""
Q326D141070 (Rohto) — tách TBKQ VN hiện tại (bản người dùng sửa trên Z 03/12/2026 07:26) thành 3 chứng thư.

Nguồn: Input/141070/_Z_03-12/TBKQ - viet - khi nen - Q326D141070.docx (chép từ Z 03/12/2026, chỉ đọc).
Quyết định của người dùng (03/12/2026): "tách từ TBKQ hiện tại ra thành 3 bản, 1 bản tổng dầu, 1 bản điểm sương, còn lại 1 bản,
  không cần sơ đồ hệ thống khí nén lẫn file Tiếng Anh. Chạy từ form file gốc đang có sẵn nhé, có gì thì báo tôi đừng tự ý sửa".
  -> chỉ: số chứng thư /1, /2, /3; bỏ bảng kết quả, dòng chỉ tiêu, dòng thiết bị của chỉ tiêu nằm ở bản khác. Chữ, số, ngày giữ nguyên.
  Ngày ban hành: "Đổi 03/12/2026" (gốc 02/12/2026).
Suy luận của AI: thứ tự /1 tổng dầu, /2 điểm sương, /3 hạt + tiểu phân + vi sinh + khí vô cơ (theo thứ tự người dùng kể).
Chạy: python fill_141070_tach.py [--pdf]
"""
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WS, "_khong_ton_tai_Z"))

import docx
from docx.oxml.ns import qn

CODE = "Q326D141070"
OLD_DATE, CERT_DATE = "02/12/2026", "03/12/2026"
INP = os.path.join(WS, "Input", "141070")
SRC = os.path.join(INP, "_Z_03-12", f"TBKQ - viet - khi nen - {CODE}.docx")
# số phụ: (tiêu đề 9.2.x giữ lại, đầu dòng chỉ tiêu, từ khóa thiết bị)
PARTS = {
    1: (("Hàm lượng tổng dầu",), ("Hàm lượng tổng dầu",), ("Pall life",)),
    2: (("Nhiệt độ điểm sương",), ("Nhiệt độ điểm sương",), ("DP510",)),
    3: (("Nồng độ hạt bụi", "Nhiễm bẩn vi sinh vật", "Hàm lượng các khí vô cơ"),
        ("Nồng độ hạt bụi", "Độ nhiễm bẩn", "Hàm lượng các khí"), ("AeroTrak", "Pinocchio", "Kitagawa")),
}
HEADS = [h for p in PARTS.values() for h in p[0]]


def txt(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def set_end(runs, end):
    """Đổi dấu cuối (; / .) của dòng cuối."""
    r = [x for x in runs if x.text.strip()][-1]
    r.text = r.text.rstrip(";. ") + end


def split(n):
    heads, criteria, machines = PARTS[n]
    d = docx.Document(SRC)
    for s in d.sections:                                   # số chứng thư: header trang bìa + phụ lục
        for h in (s.first_page_header, s.header):
            for p in h.paragraphs:
                if CODE in p.text:
                    r = [x for x in p.runs if CODE in x.text]
                    assert len(r) == 1, [x.text for x in p.runs]
                    r[0].text = r[0].text.replace(CODE, f"{CODE}/{n}")
                    r = [x for x in p.runs if OLD_DATE in x.text]
                    assert len(r) == 1, [x.text for x in p.runs]
                    r[0].text = r[0].text.replace(OLD_DATE, CERT_DATE)
    cur, drop = None, []                                   # khối kết quả 9.2.x
    for el in d.element.body:
        s = txt(el).strip()
        if el.tag == qn("w:p") and s in HEADS:
            cur = s
        if "thinThick" in docx.oxml.xmlchemy.serialize_for_reading(el) or el.tag == qn("w:sectPr"):
            cur = None
        if cur and cur not in heads:
            drop.append(el)
    for el in drop:
        d.element.body.remove(el)
    for row in d.tables[1].rows[1:]:                       # cột Chỉ tiêu thực hiện
        c = row.cells[2]
        for p in list(c.paragraphs):
            if not p.text.startswith(criteria):
                p._p.getparent().remove(p._p)
        assert len(c.paragraphs) == len(criteria)
        set_end(c.paragraphs[-1].runs, ".")
    for row in d.tables[0].rows:                           # Thiết bị sử dụng
        if "Pall life" in row.cells[0].text:
            p = row.cells[0].paragraphs[0]
            for r in list(p.runs):
                if not any(m in r.text for m in machines):
                    r._r.getparent().remove(r._r)
            for br in list(p.runs[0]._r.findall(qn("w:br"))):
                p.runs[0]._r.remove(br)
            r = p.runs[-1]                                 # giữ <w:br>, chỉ đổi dấu cuối
            t = r._r.findall(qn("w:t"))[-1]
            t.text = t.text.rstrip(";. ") + "."
    out = os.path.join(INP, "TBKQ", f"TBKQ - viet - {n} - khi nen - {CODE}.docx")
    d.save(out)
    return out


if __name__ == "__main__":
    outs = [split(n) for n in PARTS]
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import PDFExporter
        from Core.Models import ClientInfo, Dossier, PersonnelInfo
        PDFExporter(Dossier(code=CODE, cert_date=CERT_DATE, keep_cert_date=True, sample_date="18/11/2026",
                            dossier_type="compressed_air", client=ClientInfo(name_vn="Công ty TNHH Rohto-Mentholatum (Việt Nam)"),
                            personnel=PersonnelInfo(executor="Toàn"), input_dir=INP, output_dir="", network_dir="")
                    ).export_files(outs)
