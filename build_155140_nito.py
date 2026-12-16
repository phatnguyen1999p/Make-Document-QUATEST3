# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D155140 - Chi nhánh Công ty Cổ phần Sữa Việt Nam - Nhà máy Sữa bột Việt Nam (16/12/2026) — khí nitơ N2,
chứng thư /3 (KN1 /1, KN2 /2 dựng bằng `python lam.py 155140`, HoSo/155140.yaml). Dùng lại các bước dựng của
build_138304.py (khí nitơ, đo CO bằng ống chỉ thị Kitagawa 600SP) — chỉ thay hằng số hồ sơ.

Nguồn (Input/155140 — chép từ thư mục hồ sơ trên Z, chỉ đọc):
  0.  BBLM.pdf — BBLM 12/12/2026 8h30 – 15h00, PYC Q326D155140 ngày 02/12/2026, N2.TC.KN.01, nhà máy hoạt động sản
      xuất; vị trí N2 "(L.CD.127) Ống dẫn khí Nitơ tại khu vực máy tạo nitơ" (viết tay): đo CO bằng ống chỉ thị
      Kitagawa 600SP — BBLM KHÔNG ghi kết quả CO. Người thực hiện Phạm Quốc Nghĩa.
  0.  PHOTO - USE/VI TRI NITO.jpg — ảnh vị trí N2.
  3.  TBKQ - viet - khi nito.docx — form GĐV (chứng thư 138304), dùng cách trình bày, đổi hết thông tin sang 155140.

Quyết định của người dùng (16/12/2026, PROMPT 16/12): dựng bản chờ; chỉ bản VN (PYC tiếng Việt).

Suy luận của AI (cần GĐV xác nhận):
  - Kết quả CO "………" tô vàng (BBLM không ghi số) — chờ GĐV cung cấp số đọc ống chỉ thị.
  - Tên vị trí đọc chữ viết tay BBLM; ký hiệu "N2".
  - Phương pháp "Ống chỉ thị Kitagawa 600SP" theo BBLM mục 7, tô vàng như 138304.

Chạy:  python build_155140_nito.py [--pdf]
"""
import os
import sys
import argparse

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)

import build_138304 as b
from Core.Models import ClientInfo, PersonnelInfo, Equipment, assign_cert_numbers
from Core.Builders.bckq_builder import BCKQBuilder
from Core.Tools.qa_check import check_single_docx

b.CODE, b.CODE6 = "Q326D155140", "155140"
b.REG_DATE, b.SAMPLE_DATE = "02/12/2026", "12/12/2026"
b.START, b.END = "08:30", "15:00"
b.INPUT_DIR = os.path.join(WORKSPACE, "Input", b.CODE6)
b.SCAN_BBLM = os.path.join(b.INPUT_DIR, "0.  BBLM.pdf")
b.PHOTO_USE = os.path.join(b.INPUT_DIR, "0.  PHOTO - USE")
b.PHOTO_OPT = os.path.join(b.PHOTO_USE, "_optimized")
b.CLIENT = ClientInfo(
    name_vn="Chi nhánh Công ty Cổ phần Sữa Việt Nam - Nhà máy Sữa bột Việt Nam",
    name_en="Branch of Viet Nam Dairy products Joint Stock Company – Vietnam Powdered Dairy Factory",
    address_vn="Số 9, Đại lộ Tự do, Khu công nghiệp Việt Nam - Singapore 1, phường Bình Hòa, Thành phố Hồ Chí Minh",
    address_en="No. 9, Tu Do avenue, Vietnam - Singapore industrial park 1, Binh Hoa ward, Ho Chi Minh City",
)
b.LOCATION_VN = f"Nhà máy của {b.CLIENT.name_vn} - {b.CLIENT.address_vn}"
b.LOCATION_EN = f"Factory of {b.CLIENT.name_en} - {b.CLIENT.address_en}"
b.EXECUTOR = "Nghĩa"
b.SYM = "N2"
b.POINT = {"name_vn": "(L.CD.127) Ống dẫn khí Nitơ tại khu vực máy tạo nitơ",
           "name_en": "(L.CD.127) Nitrogen gas pipeline at the nitrogen generator area"}
b.CO_RESULT = "………"
PHOTO = "VI TRI NITO.jpg"


def make_dossier():
    d = b.make_dossier()
    d.photos = [{"path": b._jpg(os.path.join(b.PHOTO_USE, PHOTO), b.PHOTO_OPT), "caption_vn": "", "caption_en": ""}]
    d.results_data["kqtn_by_location"] = {
        b.SYM: "- Hàm lượng CO: ……… ppm, đo tại hiện trường bằng ống chỉ thị Kitagawa 600SP."}
    return d


def build_bckq(d):
    orig = BCKQBuilder.build

    def build(self, out_name=None, **kw):
        return orig(self, out_name=f"BCKQ - 3 - khi nito - {b.CODE}.docx", **kw)
    BCKQBuilder.build = build
    try:
        return b.build_bckq(d)
    finally:
        BCKQBuilder.build = orig


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    d = make_dossier()
    assign_cert_numbers([d])
    d.is_multi_cert, d.sub_no = True, 3          # /1, /2 là KN1, KN2 (bộ dựng khinen)
    d.ensure_output_directories()
    docs = [build_bckq(d), b.build_tbkq(d, False)]
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(d).export_files(docs)
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=b.CODE).get('status')}\t{os.path.basename(p)}")


if __name__ == "__main__":
    main()
