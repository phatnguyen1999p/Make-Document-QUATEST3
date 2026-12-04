# -*- coding: utf-8 -*-
r"""
Q326D137039 — Công ty Cổ phần Đầu tư Nước Tân Hiệp — nước sinh hoạt 1 mẫu (QCVN 01-1:2024/BYT), 1 chứng thư (mã trần)
+ BCKQ. CÓ KQTN MTTN26022660 (30/11/2026). Làm theo form 137036 của người dùng (như 137040).

Nguồn (chép từ Z `0.1.Tân Hiệp\Q326D137039 - Nhà máy nước Tân Hiệp- Nước sinh hoạt - 23.11.2026` về Input\137039):
  - `0. Q326D137039- BBLM.pdf` (2 trang scan): ngày 23/11/2026, PYC Q326D137039 ngày 27/10/2026; "Lấy mẫu, giám định chất
    lượng nước sinh hoạt theo QCVN 01-1:2024/BYT"; địa điểm "Phòng thí nghiệm của Nhà máy nước Tân Hiệp 2"; 11:05 – 11:25;
    Mettler Seven2Go S2 + Hach DR900; QTGĐ 3030.2025, N2.TC.N.02; 137039-NSH "Vòi nước dịch vụ - Phòng thí nghiệm" 11:15,
    pH 7,65 / 30,2 °C, clo dư tự do 0,99 mg/L, không có mùi lạ; không niêm phong. Đại diện: Mai Thị Hậu; người thực hiện:
    Nguyễn Khánh Toàn.
  - `0. Phiếu YCTN-Q326D137039.N2.1.pdf` (MTTN26022660, nhận 19/11/2026, dự kiến trả 01/12/2026): .01 137039 - NSH
    (permanganat, amoni, As, độ màu, độ đục, vi sinh nhóm A: E. coli, Coliforms), .02 QC (amoni).
  - KQTN `Q326D137039 - TBKQ\Edoc\KQ-Q326D137039-MTTN26022660.01.pdf` (30/11/2026, nhận mẫu 19/11/2026): permanganat
    < 1,5 (LOQ), amoni < 0,1, As < 0,0005, độ màu < 5, độ đục < 0,5, E. coli < 1, Coliforms < 1; .02 QC amoni < 0,1.
  - Form người dùng ở gốc thư mục Z: `3. TBKQ - Q326D137036.docx`, `2. BCKQTĐ - Q326D137036.docx` (10 thông số nhóm A) —
    YCTN 7 chỉ tiêu PTN + pH, clo dư, mùi = đủ 10 dòng form -> làm theo form (AGENTS mục 13): tên, thứ tự, mức theo form;
    kết quả + phương pháp theo KQTN; ô Chỉ tiêu giữ chữ form "10 thông số nhóm A nêu tại
    QCVN 01-1:2024/BYT".
  - Ảnh `Q326D137039 - photo\0. Photo\20261123_111623295.jpg`.
  - MST 0312583043: EXACT_MATCH tên + địa chỉ (01/12/2026, hồ sơ 137040 cùng khách).

Quyết định của người dùng: 16/11/2026 (137038) chức vụ "trưởng ban hóa nghiệm"; 20/11/2026 nước sinh hoạt luôn N2.TC.N.01
(AGENTS 8C); 02/12/2026 "chạy hồ sơ 137039, có KQTN rồi".

Suy luận của AI (cần người dùng xác nhận):
  1. Ngày gửi mẫu = ngày BBLM 23/11/2026 (không có biên bản gửi mẫu; "ngày nhận mẫu" 19/11/2026 trên KQTN sớm hơn ngày lấy
     mẫu); ngày yêu cầu cấp = ngày KQTN 30/11/2026 (theo cách người dùng chốt 26–27/11).
  2. Ảnh vị trí: chọn ảnh 11:16 (gần giờ lấy mẫu) trong 4 ảnh.

Chạy:  python build_137039.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, nsh_base

IN = os.path.join(WORKSPACE, "Input", "137039")
FORM = os.path.join(IN, "3. TBKQ - Q326D137036.docx")
BASE = nsh_base(FORM)
# tên KQTN -> tên form (AGENTS mục 13: làm theo form); thứ tự theo form
RENAME = [("permanganat", "Chỉ số permanganat"), ("amoni", "Amoni (NH₃ và NH₄⁺ tính theo N)"), ("asen", "Asen (As)"),
          ("độ màu", "Màu sắc"), ("ðộ màu", "Màu sắc"), ("độ đục", "Độ đục"), ("ðộ đục", "Độ đục"),
          ("coliform", "Coliform tổng số"), ("escherichia", "Escherichia coli")]

CONFIG = dict(
    code6="137039", loai="nuoc sinh hoat", kind="nsh",
    client_vn="Công ty Cổ phần Đầu tư Nước Tân Hiệp",
    address_vn="Số 226, đường Dương Công Khi, xã Hóc Môn, Thành phố Hồ Chí Minh",
    reg_date="27/10/2026", dates=["23/11/2026"], time_bckq="Ngày 23/11/2026 từ 11:05 đến 11:25",
    site_vn="Phòng thí nghiệm của Nhà máy nước Tân Hiệp 2",
    scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt",
    procedure="QUATEST 3 3030:2025, N2.TC.N.01",   # AGENTS 8C (BBLM ghi N2.TC.N.02)
    equip=["mettler_s2", "hach_dr900"], executor="Toàn",
    witness_vn="chị Mai Thị Hậu – trưởng ban hóa nghiệm",
    req_date="30/11/2026", send_date="23/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2",
                   "Clo dư tự do": "Hach DR900", "Mùi": "-"},
    samples=[
        dict(BASE, ky_hieu="137039-NSH", kqtn_key="NSH", time="11:15",
             vi_tri="Vòi nước dịch vụ - Phòng thí nghiệm", rename=RENAME, ct_form=True, order=[p[0] for p in BASE["params"]],
             field={"pH": "7,65", "Nhiệt độ": "30,2", "Clo dư tự do": "0,99", "Mùi": "Không có mùi lạ"},
             photo=os.path.join(IN, "Q326D137039 - photo", "0. Photo", "20261123_111623295.jpg")),
    ],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
