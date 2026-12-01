# -*- coding: utf-8 -*-
r"""
Q326D148336 — Công ty TNHH Menas (Ban Quản lý Tòa nhà Menas Mall) — nước sinh hoạt 2 mẫu (QCVN 01-1:2024/BYT),
2 chứng thư /1 NS1, /2 NS2 + BCKQ gộp. CHƯA CÓ KQTN (MTTN26023447, dự kiến 09/12/2026) -> bản khung, kết quả PTN "………".

Nguồn (chép từ Z `Q326D148336 - QL Tòa nhà Menas Mall - NSH` về Input\148336, chỉ đọc):
  - `0. BBLM 148336.pdf` (2 trang scan): ngày 30/11/2026, PYC Q326D148336 ngày 18/11/2026; đơn vị "BAN QUẢN LÝ TÒA NHÀ MENAS
    MALL", "60A Trường Sơn, phường Tân Sơn Hòa, Tp. Hồ Chí Minh"; địa điểm (viết tay) "Lầu 5 gian hàng PEPER LUNCH, tầng
    thượng" - 60A Trường Sơn; 10:30 – 11:10; Hach DR900 + Mettler Seven2Go S2; QTGĐ 3030.2025, N2.TC.N.02; chỉ định: anh Vũ
    Văn Thường – giám sát kỹ thuật; 148336 – NS1 "Vòi nước sinh hoạt gian hàng (tầng 5) PEPER LUNCH" 10:40 pH 7,51 / 28,8 °C,
    clo dư tự do 0,08; 148336 – NS2 "Bồn nước sinh hoạt trục A" 10:55 pH 7,61 / 30,3 °C, clo dư tự do 0,04; mùi: không có mùi
    lạ; "Nước trong, không màu; vòi nước chảy mạnh". Người thực hiện: Hồ Nguyễn Huy.
  - `0. Phiếu yêu cầu + báo giá 148336.pdf` (scan): PYC ngày 18/11/2026 — 1. cơ quan quản lý: Ban Quản lý Tòa nhà Menas Mall;
    2. tổ chức yêu cầu: Công ty TNHH Menas; 3. địa chỉ 60A Trường Sơn; 10. MST 0316333076; 15. ngôn ngữ chứng thư không đánh
    dấu -> tiếng Việt. `Payment Q326D148336.pdf`: Công ty TNHH Menas, Tầng 7, số 25Bis Nguyễn Thị Minh Khai, MST 0316333076.
  - MST 0316333076 (01/12/2026): CÔNG TY TNHH MENAS / MENAS COMPANY LIMITED, Tầng 7, số 25Bis Nguyễn Thị Minh Khai, phường
    Sài Gòn, đang hoạt động -> MISMATCH với tên BBLM "Ban Quản lý Tòa nhà Menas Mall".
  - `0. PYC-Q326D148336.N2.1.pdf` (MTTN26023447, nhận 27/11, dự kiến trả 09/12/2026): NS1, NS2 mỗi mẫu As, độ màu, độ đục,
    Coliforms, E. coli, P. aeruginosa, S. aureus; .03 QC.
  - Form người dùng ở gốc thư mục Z: `3. TBKQ - 1 - Q326D129566.docx` (12 thông số: 10 nhóm A + S. aureus, P. aeruginosa),
    `2. BCKQ - Q326D129566.docx`. Form có đủ bộ YCTN -> theo form, bỏ 2 dòng YCTN không yêu cầu (permanganat, amoni) —
    AGENTS mục 13 "chỉ ghi chỉ tiêu có trong yêu cầu".
  - Ảnh `Q326D148336 - photo\0. Photo\N1 - Vị trí lấy mẫu.jpg`, `N2 - Vị trí lấy mẫu.jpg`.

Quyết định của người dùng (01/12/2026): "Dựng khung 3 hồ sơ mới" khi chưa có KQTN; "ghi theo MST: 0316333076" -> đơn vị
yêu cầu Công ty TNHH Menas, địa chỉ trụ sở theo MST (bỏ tô vàng); tên gian hàng "PEPER" (giữ như BBLM).

Suy luận của AI (cần người dùng xác nhận):
  1. Clo dư tự do 0,08 / 0,04 mg/L (Hach DR900, dưới 0,1) -> "< 0,1" (AGENTS 8C điểm 5); thấp hơn 0,2 -> không đạt khi đánh giá.
  2. Ngày gửi mẫu = ngày BBLM 30/11/2026; ngày yêu cầu cấp = dự kiến trả 09/12/2026.

Chạy:  python build_148336.py [--pdf]
"""
import argparse
import glob
import os
from datetime import date
from nuoc_common import run, WORKSPACE, nsh_base

IN = os.path.join(WORKSPACE, "Input", "148336")
FORM = os.path.join(IN, "3. TBKQ - 1 - Q326D129566.docx")
PH = lambda n: os.path.join(IN, "Q326D148336 - photo", "0. Photo", f"N{n} - Vị trí lấy mẫu.jpg")   # noqa: E731
HAS_KQ = bool(glob.glob(os.path.join(IN, "**", "KQ-*.pdf"), recursive=True))
HCM = "Thành phố Hồ Chí Minh"
CLIENT = "Công ty TNHH Menas"
ADDR = f"Tầng 7, số 25Bis Nguyễn Thị Minh Khai, phường Sài Gòn, {HCM}"
SITE = f"Tòa nhà Menas Mall (lầu 5 gian hàng PEPER LUNCH và tầng thượng), số 60A Trường Sơn, phường Tân Sơn Hòa, {HCM}"
BASE = dict(nsh_base(FORM), drop=["permanganat", "amoni"], chi_tieu="")   # chi_tieu "" -> ghi đủ theo bảng kết quả
# form 129566 đo pH tại PTN (TCVN 6492:2011); hồ sơ này pH đo tại hiện trường (BBLM, YCTN không có pH)
BASE["params"] = [(n, u, "Đo tại hiện trường" if n == "pH" else m) for n, u, m in BASE["params"]]


CONFIG = dict(
    code6="148336", loai="nuoc sinh hoat", kind="nsh",
    cert_date=None if HAS_KQ else date.today().strftime("%d/%m/%Y"),   # chưa KQTN -> ngày dựng (AGENTS mục 2)
    client_vn=CLIENT, address_vn=ADDR,
    reg_date="18/11/2026", dates=["30/11/2026"], time_bckq="Ngày 30/11/2026 từ 10:30 đến 11:10",
    site_vn=SITE,
    scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt",
    procedure="QUATEST 3 3030:2025, N2.TC.N.01",   # AGENTS 8C (BBLM ghi N2.TC.N.02)
    equip=["mettler_s2", "hach_dr900"], executor="Huy",
    witness_vn="anh Vũ Văn Thường – giám sát kỹ thuật",
    req_date="09/12/2026", send_date="30/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2",
                   "Clo dư tự do": "Hach DR900", "Mùi": "-"},
    samples=[
        dict(BASE, ky_hieu="148336-NS1", kqtn_key="NS1", time="10:40",
             vi_tri="Vòi nước sinh hoạt gian hàng PEPER LUNCH (tầng 5)",
             field={"pH": "7,51", "Nhiệt độ": "28,8", "Clo dư tự do": "< 0,1", "Mùi": "Không có mùi lạ"}, photo=PH(1)),
        dict(BASE, ky_hieu="148336-NS2", kqtn_key="NS2", time="10:55",
             vi_tri="Bồn nước sinh hoạt trục A",
             field={"pH": "7,61", "Nhiệt độ": "30,3", "Clo dư tự do": "< 0,1", "Mùi": "Không có mùi lạ"}, photo=PH(2)),
    ],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
