# -*- coding: utf-8 -*-
r"""
Q326D137040 — Công ty Cổ phần Đầu tư Nước Tân Hiệp — nước sinh hoạt 1 mẫu (QCVN 01-1:2024/BYT), 1 chứng thư (mã trần).
CHƯA CÓ KQTN (MTTN26023498, dự kiến 12/12/2026) -> bản khung, kết quả PTN "………" tô vàng.

Nguồn (chép từ Z `0.1.Tân Hiệp\Q326D137040 - Nhà máy nước Tân Hiệp- Nước sinh hoạt - 30.11.2026` về Input\137040):
  - `0. BBLM - 137040.pdf` (2 trang scan): ngày 30/11/2026, PYC Q326D137040 ngày 27/10/2026, 08:50 – 09:25; "Lấy mẫu, giám
    định chất lượng nước sinh hoạt theo QCVN 01-1:2024/BYT"; địa điểm "Phòng thí nghiệm của Nhà máy nước Tân Hiệp 2";
    Mettler Seven2Go S2 + Hach DR900; QTGĐ 3030.2025, N2.TC.N.02; chỉ định: chị Mai Thị Hậu – trưởng ban hóa nghiệm;
    137040-NSH "Vòi nước dịch vụ - Phòng thí nghiệm" 09:15, pH 7,73 / 30,3 °C, clo dư tự do 0,91 mg/L, mùi: không có mùi
    lạ; "Nước chảy liên tục, nước trong, không màu". Người thực hiện: Hồ Nguyễn Huy.
  - `0. PYC-Q326D137040.N2.1.pdf` (MTTN26023498, nhận 28/11/2026, dự kiến trả 12/12/2026): .01 137040 - NSH (permanganat,
    amoni, As, độ màu, độ đục, E. coli, Coliforms), .02 QC.
  - Form người dùng ở gốc thư mục Z: `3. TBKQ - Q326D137036.docx`, `2. BCKQTĐ - Q326D137036.docx` (cùng khách, 10 thông số
    nhóm A). YCTN 7 chỉ tiêu PTN + pH, clo dư, mùi = đủ 10 dòng form -> làm theo form (AGENTS mục 13).
  - MST 0312583043: EXACT_MATCH tên + địa chỉ (01/12/2026).
  - Ảnh `Q326D137040 - photo\0. Photo\Vị trí lấy mẫu.jpg`.

Quyết định của người dùng: 10/12/2026 KQTN MTTN26023498 .01 (NSH) + .02 (QC) về, bản "đang xử lý" chưa ký -> điền kết
quả, ô ngày KQTN / ngày yêu cầu cấp để trống tô vàng; ngày yêu cầu cấp = ngày trên KQTN. 16/11/2026 (137038) chức vụ "trưởng ban hóa nghiệm" đúng; 20/11/2026 nước sinh hoạt luôn
N2.TC.N.01 (AGENTS 8C); 01/12/2026 "Dựng khung 3 hồ sơ mới" khi chưa có KQTN.

Suy luận của AI (cần người dùng xác nhận):
  1. Ngày gửi mẫu = ngày BBLM 30/11/2026 (chưa có biên bản gửi mẫu); ngày yêu cầu cấp = dự kiến trả 12/12/2026.

Chạy:  python build_137040.py [--pdf]
"""
import argparse
import glob
import os
from datetime import date
from nuoc_common import run, WORKSPACE, nsh_base

IN = os.path.join(WORKSPACE, "Input", "137040")
FORM = os.path.join(IN, "3. TBKQ - Q326D137036.docx")
HAS_KQ = bool(glob.glob(os.path.join(IN, "**", "KQ-*.pdf"), recursive=True))

CONFIG = dict(
    code6="137040", loai="nuoc sinh hoat", kind="nsh",
    cert_date=None if HAS_KQ else date.today().strftime("%d/%m/%Y"),   # chưa KQTN -> ngày dựng (AGENTS mục 2)
    client_vn="Công ty Cổ phần Đầu tư Nước Tân Hiệp",
    address_vn="Số 226, đường Dương Công Khi, xã Hóc Môn, Thành phố Hồ Chí Minh",
    reg_date="27/10/2026", dates=["30/11/2026"], time_bckq="Ngày 30/11/2026 từ 08:50 đến 09:25",
    site_vn="Phòng thí nghiệm của Nhà máy nước Tân Hiệp 2",
    scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt",
    procedure="QUATEST 3 3030:2025, N2.TC.N.01",   # AGENTS 8C (BBLM ghi N2.TC.N.02)
    equip=["mettler_s2", "hach_dr900"], executor="Huy",
    witness_vn="chị Mai Thị Hậu – trưởng ban hóa nghiệm",
    req_date="kqtn", send_date="30/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2",
                   "Clo dư tự do": "Hach DR900", "Mùi": "-"},
    samples=[
        dict(nsh_base(FORM), ky_hieu="137040-NSH", kqtn_key="NSH", time="09:15",
             vi_tri="Vòi nước dịch vụ - Phòng thí nghiệm",
             rename=[("permanganat", "Chỉ số permanganat"), ("amoni", "Amoni (NH₃ và NH₄⁺ tính theo N)"),   # tên KQTN ->
                     ("asen", "Asen (As)"), ("độ màu", "Màu sắc"), ("coliforms", "Coliform tổng số")],   # tên form (10/12)
             order=["pH", "Clo dư tự do", "Màu sắc", "Độ đục", "Asen (As)", "Chỉ số permanganat",
                    "Amoni (NH₃ và NH₄⁺ tính theo N)", "Mùi", "Coliform tổng số", "Escherichia coli"],
             field={"pH": "7,73", "Nhiệt độ": "30,3", "Clo dư tự do": "0,91", "Mùi": "Không có mùi lạ"},
             photo=os.path.join(IN, "Q326D137040 - photo", "0. Photo", "Vị trí lấy mẫu.jpg")),
    ],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
