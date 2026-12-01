# -*- coding: utf-8 -*-
r"""
Q326D146797 — Công ty TNHH MTV TM SX Lạc Long — quan trắc môi trường lao động: 1 mẫu bụi / hơi kim loại chì (Pb),
1 chứng thư (mã trần) + BCKQ. BẢN KHUNG (chưa KQTN, chưa phiếu ghi chép đã điền) — người dùng 01/12/2026: "Dựng khung ngay".

Nguồn (chép từ Z `2026\Q326D146797 - Lạc Long - MTLĐ` về Input\146797, chỉ đọc):
  - `BBLM.pdf` (scan RICOH 01/12/2026 10:34, 2 trang; trang 2 trắng): BBLM số Q326D146797 ngày 01/12/2026; PYC Q326D146797
    ngày 16/11/2026; "Công ty TNHH MTV TM SX Lạc Long"; địa chỉ = địa điểm "Lô Q4 - Q5A - Q-5, Đường số 8, khu công nghiệp
    Long Hậu Mở rộng, Xã Cần Giuộc, Tỉnh Tây Ninh"; "Quan trắc môi trường lao động"; bắt đầu 8h30, kết thúc 9h45 (viết
    tay); thiết bị "Bơm lấy mẫu khí Kitagawa ASP-1200, Japan"; "QUATEST3 3030.2025; N2.TC.K.02"; chỉ định (viết tay, chưa
    chắc): "Anh Nguyễn Kiến Giang - Nhân viên HSE"; dòng 01 (viết tay, chưa chắc) "Khu vực điện tử Ecoject" — "Bụi /Hơi kim
    loại (Pb)" — lấy mẫu — 01; ký hiệu mẫu, niêm phong gạch chéo; TTKT3: Nguyễn Minh Quân.
  - `146797 - BBLM.docx`, `146797 - Ghi chép.docx`: form in sẵn (chưa điền). Form ghi chép in sẵn thiết bị "Bơm lấy mẫu khí
    QuickTake 30 sample pump, SKC – USA", màng lọc MCE 0,8 µm, bảng thông số lấy mẫu (lưu lượng, bắt đầu, kết thúc, thể tích).
  - Chưa có: phiếu ghi chép đã điền, PYC (MST), ảnh, KQTN, form TBKQ MTLĐ của khách.

Quyết định của người dùng (01/12/2026): "Dựng khung ngay" (chưa có đủ đầu vào) — khung dùng bộ dựng chứng thư 1 mẫu
  `nuoc_common` (như 138167 đo ồn), ô thiếu để "………" tô vàng.

Suy luận của AI (cần người dùng xác nhận — đều tô vàng):
  1. Tên khách mở rộng viết tắt "MTV TM SX" -> "Một thành viên Thương mại Sản xuất" (AGENTS mục 15; chưa đối chiếu MST).
  2. Vị trí "Khu vực điện tử Ecoject" đọc từ chữ viết tay BBLM; ký hiệu mẫu chưa có (BBLM gạch chéo).
  3. Chỉ tiêu "Chì (Pb)", đơn vị mg/m³; giới hạn TWA 0,05 mg/m³ theo QCVN 03:2019/BYT (chì và hợp chất vô cơ, tính theo Pb).
  4. Thiết bị theo BBLM: Kitagawa ASP-1200 (thêm `kitagawa_asp1200` vào danh mục, tên chờ duyệt); form ghi chép in sẵn
     QuickTake 30 SKC.
  5. Chỉ dựng TBKQ tiếng Việt (chưa có PYC mục 15).

Chạy:  python build_146797.py [--pdf]
"""
import argparse
import datetime
import glob
import os

from nuoc_common import run, WORKSPACE, PLACEHOLDER as PH

IN = os.path.join(WORKSPACE, "Input", "146797")
CODE = "Q326D146797"
TODAY = datetime.date.today().strftime("%d/%m/%Y")      # chưa KQTN -> ngày dựng (AGENTS mục 2)

CLIENT = "Công ty TNHH Một thành viên Thương mại Sản xuất Lạc Long"
ADDR = "Lô Q4 - Q5A - Q-5, đường số 8, Khu công nghiệp Long Hậu Mở rộng, xã Cần Giuộc, tỉnh Tây Ninh"
STD = ("QCVN 03:2019/BYT - Quy chuẩn kỹ thuật quốc gia - Giá trị giới hạn tiếp xúc cho phép của 50 yếu tố hóa học tại "
       "nơi làm việc")
PB = "Chì (Pb)"
VI_TRI = "Khu vực điện tử Ecoject"

S1 = dict(kind="mtld", loai="mtld", ky_hieu=PH, kqtn_key="K1", word="chỉ tiêu",
          scope_vn="Quan trắc môi trường lao động", procedure="QUATEST 3 3030:2025, N2.TC.K.02",
          equip=["kitagawa_asp1200"], standard_vn=STD, vi_tri=VI_TRI, time="08:30 – 09:45", chi_tieu=PB,
          rows=[dict(name=PB, unit="mg/m³", method=PH, result=PH)],
          limits={PB: "0,05"}, hl_limits=True,
          limit_head="Giới hạn tiếp xúc ca làm việc (TWA) ^(1)",
          limit_note="Giá trị giới hạn tiếp xúc ca làm việc (TWA) quy định tại QCVN 03:2019/BYT.",
          intro="So sánh kết quả thử nghiệm chỉ tiêu của mẫu không khí khu vực làm việc nêu trên so với giá trị giới hạn "
                "tiếp xúc tương ứng tại QCVN 03:2019/BYT:",
          eval_words=("Chỉ tiêu", "không đạt", "đạt"),
          notes=[("(1)", "Giá trị giới hạn tiếp xúc ca làm việc (TWA) quy định tại QCVN 03:2019/BYT.", ""),
                 ("●", "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004.", "")],
          photo_note=PH,
          bckq_ref=f"- Kết quả chì (Pb): xem tại phiếu KQTN số {PH};")

CONFIG = dict(
    code6="146797", loai="mtld", kind="mtld", cert_date=TODAY,
    client_vn=CLIENT, address_vn=ADDR, site_vn=f"{CLIENT} - {ADDR}",
    reg_date="16/11/2026", dates=["01/12/2026"], time_bckq="Ngày 01/12/2026 từ 08:30 đến 09:45",
    scope_vn="Quan trắc môi trường lao động", procedure="QUATEST 3 3030:2025, N2.TC.K.02",
    equip=["kitagawa_asp1200"], executor="Quân",
    witness_vn="anh Nguyễn Kiến Giang – nhân viên HSE",   # chữ viết tay BBLM, chưa chắc -> tô vàng
    send_date=PH, req_date=PH,
    highlight=["Một thành viên Thương mại Sản xuất", VI_TRI, "Kitagawa ASP-1200", "QCVN 03:2019/BYT", "Nguyễn Kiến Giang"],
    samples=[S1],
)

def finish_bckq(path):
    """BCKQ khung: dòng ảnh không lặp '………' của ký hiệu mẫu; Đánh giá chờ KQTN để '………' (có giới hạn để so sánh)."""
    import docx
    from docx.oxml.ns import qn
    from nuoc_common import _highlight_ph
    d = docx.Document(path)
    for p in d.paragraphs:
        t = p.text.strip()
        new = None
        if t.startswith("- Hình ảnh vị trí lấy mẫu"):
            new = f"- Hình ảnh vị trí lấy mẫu: {PH}"
        elif t.replace(" ", "") == "Đánhgiá:-":
            new = f"Đánh giá: {PH}"
        if new:
            ts = list(p._p.iter(qn("w:t")))
            ts[0].text = new
            for x in ts[1:]:
                x.text = ""
    _highlight_ph(d)
    d.save(path)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    docs = run(CONFIG, pdf=False)
    for f in docs:
        if os.path.basename(f).startswith("BCKQ"):
            finish_bckq(f)
    if a.pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier(dict(CONFIG), None, None, False)).export_files(docs)
