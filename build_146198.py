# -*- coding: utf-8 -*-
r"""
Q326D146198 — Công ty Cổ phần Khoa học Công nghệ Việt Nam — nước thải đầu ra Nhà máy xử lý nước thải Rạch Bà (đợt tháng
11), 1 mẫu, 1 chứng thư (mã trần, không có mức như form) + BCKQ. CHƯA CÓ KQTN (MTTN26022919, dự kiến 04/12/2026) -> khung.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D146198 - KHCN Việt Nam - Nhà máy XLNT Rạch Bà - T11` về Input\146198, chỉ đọc):
  - `0. BBLM.pdf` (4 trang scan): ngày 23/11/2026, PYC Q326D146198 ngày 13/11/2026; CÔNG TY CỔ PHẦN KHOA HỌC CÔNG NGHỆ
    VIỆT NAM, Số 6 đường 3 tháng 2, Phường Tam Thắng, TP Hồ Chí Minh; "Lấy mẫu, giám định chất lượng nước thải"; địa điểm
    Nhà máy xử lý nước thải Rạch Bà, 847/8 đường 30/4, phường Phước Thắng, Thành phố Hồ Chí Minh; 13:45 – 14:15; Máy đo TDS
    Hanna HI 98192, USA (viết tay); QTGĐ 3030.2025, N2.TC.N.06; 01 mẫu NT "Đầu ra của HTXL nước thải", đo + lấy mẫu,
    không niêm phong; đo hiện trường 14:00 TDS 663 mg/L (pH, nhiệt độ gạch). Đại diện: Trương T. Hồng Nhung (chữ viết tay
    chưa chắc); người thực hiện: Hoàng Minh (ký đè tên in sẵn Nguyễn Hoàng Việt).
  - `PYC-Q326D146198.N2.1.pdf` (MTTN26022919, nhận 23/11/2026, dự kiến trả 04/12/2026): 146198 - NT (chất hoạt động bề mặt
    anion, dầu mỡ động thực vật, sunfua, BOD5, gói vi sinh QCVN 28:2010/BTNMT), QC (BOD5).
  - Form người dùng ở gốc thư mục Z: `3. TBKQ.docx` (= chứng thư Q326D134314 cùng khách, 9 chỉ tiêu, không có mức),
    `2. BCKQ.docx`. 8 chỉ tiêu PTN (vi sinh: coliform, Salmonella, Shigella, Vibrio cholerae) + TDS = đủ 9 dòng form -> làm
    theo form (AGENTS mục 13); TDS đo tại hiện trường (form cũ: PTN).
  - Ảnh `0. vi tri\NT.jpg`.
  - MST: không có trong giấy tờ của hồ sơ -> chưa đối chiếu MST (AGENTS mục 15).

Quyết định của người dùng: 01/12/2026 "chạy hồ sơ … mỗi hồ sơ đều có form sẵn, chạy hồ sơ cập nhật form cho từng hồ sơ".

Suy luận của AI (cần người dùng xác nhận):
  1. TDS 663 mg/L đo bằng Hanna HI 98192 tại hiện trường -> phương pháp "Đo tại hiện trường".
  2. Ngày gửi mẫu = ngày BBLM 23/11/2026 (chưa có biên bản gửi mẫu).

Chạy:  python build_146198.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, params_from_draft

IN = os.path.join(WORKSPACE, "Input", "146198")
FORM = os.path.join(IN, "3. TBKQ.docx")
HCM = "Thành phố Hồ Chí Minh"
PARAMS = [(n, u, "Đo tại hiện trường" if "TDS" in n else m) for n, u, m in params_from_draft(FORM)]

CONFIG = dict(
    code6="146198", loai="nuoc thai", kind="nt", chi_dinh=True,   # câu dẫn "được chỉ định bởi" như form
    client_vn="Công ty Cổ phần Khoa học Công nghệ Việt Nam",
    address_vn=f"Số 6, đường 3 tháng 2, phường Tam Thắng, {HCM}",
    reg_date="13/11/2026", dates=["23/11/2026"], time_bckq="Ngày 23/11/2026 từ 13:45 đến 14:15",
    site_vn=f"Nhà máy xử lý nước thải Rạch Bà, số 847/8 đường 30/4, phường Phước Thắng, {HCM}",
    scope_vn="Lấy mẫu và giám định chất lượng nước thải",
    procedure="QUATEST 3 3030:2025, N2.TC.N.06",
    equip=["hanna_hi98192"], executor="Minh",
    witness_vn="đại diện Công ty Cổ phần Khoa học Công nghệ Việt Nam",
    req_date="04/12/2026", send_date="23/11/2026",
    field_devices={"TDS": "Hanna HI 98192"},
    samples=[dict(kind="nt", ky_hieu="146198-NT", kqtn_key="NT", time="14:00", equip=["hanna_hi98192"],
                  vi_tri="Đầu ra của hệ thống xử lý nước thải", chi_tieu="", params=PARAMS, standard_vn="-",
                  field={"TDS": "663"}, field_tbkq=["TDS"],
                  photo=os.path.join(IN, "0. vi tri", "NT.jpg"))],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
