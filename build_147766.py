# -*- coding: utf-8 -*-
r"""
Q326D147766 — Công ty Cổ phần Thiết bị Công nghiệp Hữu Hồng – Chi nhánh Tây Ninh — mẫu nước thải KHÁCH GỬI (1 mẫu),
1 chứng thư (mã trần) + BCKQ. CÓ KQTN MTTN26022557 (30/11/2026). Bản AI dựng theo TBKQ / BCKQ người dùng làm tay trên Z.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D147766 - Hữu Hồng - nuoc thai` về Input\147766, chỉ đọc):
  - `Q326D147766 - TBKQ\2. TBKQ - 147766.docx` (người dùng làm 01/12/2026 14:58): mẫu gửi "Nước thải sau xử lý", 01 mẫu,
    nhận 17/11/2026, người gửi Phạm Đỗ Nhật Trường, mô tả "Chất lỏng trong suốt chứa trong chai nhựa 5L, trên nắp chai có
    dán niêm phong có dấu mộc của Công ty Cổ phần Thiết bị Công nghiệp Hữu Hồng"; 8 chỉ tiêu; không có mức. Bản này còn lỗi:
    header phụ lục số Q326D114119/1 (hồ sơ cũ), ảnh bị crop, ghi chú "(2) ...", chữ 12,5pt, đường kết thúc sai.
  - `Q326D147766 - THUC HIEN\1.  BCKQDG - Q326D147766.docx` (người dùng 01/12/2026 15:12): người thực hiện Minh; gửi mẫu
    17/11/2026, yêu cầu cấp 01/12/2026, nhận KQTN 01/12/2026.
  - `PYC-Q326D147766.N2.1.pdf` (MTTN26022557, nhận 18/11/2026, dự kiến trả 01/12/2026); KQTN
    `Q326D147766 - TBKQ\4. edoc 114119\KQ-Q326D147766-MTTN26022557.pdf` (30/11/2026): BOD5 < 2,5; COD < 10; TSS < 2;
    dầu mỡ động thực vật < 1,4; amoni < 0,5; tổng nitơ 28,2; tổng phospho 1,24; coliforms < 1,8.
  - Ảnh mẫu `Q326D147766 - THUC HIEN\20261118_134631.jpg`.
  - MST: không có trong giấy tờ -> chưa đối chiếu MST (AGENTS mục 15).

Quyết định của người dùng (02/12/2026): "chạy hồ sơ … 147766 có KQTN rồi".

Suy luận của AI (cần người dùng xác nhận):
  1. Thông tin mẫu, ngày nhận mẫu 17/11/2026, người thực hiện, ngày gửi mẫu theo bản người dùng làm (KQTN ghi nhận mẫu
     18/11/2026 — ngày phòng thử nghiệm nhận).
  2. Bảng kết quả theo TBKQ người dùng làm (form), kết quả + phương pháp theo KQTN; không có mức -> không Đánh giá.

Chạy:  python build_147766.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE

IN = os.path.join(WORKSPACE, "Input", "147766")
FORM = os.path.join(IN, "Q326D147766 - TBKQ", "2. TBKQ - 147766.docx")
TEN_MAU = "Nước thải sau xử lý"
MO_TA = ("Chất lỏng trong suốt chứa trong chai nhựa 5L, trên nắp chai có dán niêm phong có dấu mộc của Công ty Cổ phần "
         "Thiết bị Công nghiệp Hữu Hồng")

CONFIG = dict(
    code6="147766", loai="nuoc thai", kind="nt", gui_mau=True, word="chỉ tiêu",
    client_vn="Công ty Cổ phần Thiết bị Công nghiệp Hữu Hồng – Chi nhánh Tây Ninh",
    address_vn="Lô A22.1A, đường D7, khu công nghiệp Thành Thành Công, phường Trảng Bàng, tỉnh Tây Ninh",
    reg_date="17/11/2026", dates=["17/11/2026"], time_bckq="Ngày 17/11/2026",
    site_vn="Trung tâm Kỹ thuật Tiêu chuẩn Đo lường Chất lượng 3, 49 Pasteur, phường Sài Gòn, Thành phố Hồ Chí Minh",
    scope_vn="Giám định mẫu nước", procedure="QUATEST 3 3030:2025",
    equip=[], executor="Minh", witness_vn="-",
    ngay_nhan_mau="17/11/2026", nguoi_gui="Phạm Đỗ Nhật Trường",
    req_date="01/12/2026", send_date="17/11/2026",
    samples=[dict(kind="nt", gui_mau=True, ky_hieu="147766 - Nước thải", kqtn_key="Nước thải", ten_mau=TEN_MAU,
                  mo_ta=MO_TA, chi_tieu=None, field={}, equip=[], time="-", vi_tri=TEN_MAU, standard_vn="-",
                  photo=os.path.join(IN, "Q326D147766 - THUC HIEN", "20261118_134631.jpg"))],
)

if __name__ == "__main__":
    from fill_form_ketqua import run_with_form
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run_with_form(CONFIG, {"*": FORM, None: FORM}, pdf=a.pdf)
