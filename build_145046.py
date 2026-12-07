# -*- coding: utf-8 -*-
r"""
Q326D145046 — Công ty TNHH Hyosung Vina Industrial Machinery — 1 mẫu nước uống sau lọc xưởng Motor
(QCVN 06-1:2010/BYT), 1 chứng thư (mã trần) + BCKQ. ĐÃ CÓ KQTN MTTN26021974 ngày 24/11/2026.

Nguồn (chép từ Z `Q326D145046 - Hyosung Vina - Nước uống 1 mẫu` về Input\145046, chỉ đọc):
  - `0. BBLM - 145046.pdf` (scan, trang 2 trắng): ngày 13/11/2026, PYC Q326D145046 ngày 12/11/2026; "CÔNG TY TNHH HYOSUNG
    VINA INDUSTRIAL MACHIERY" (gõ thiếu N), "Đường N3, KCN Nhơn Trạch V, phường Nhơn Trạch, Tp. Đồng Nai"; "Lấy mẫu, giám
    định chất lượng nước uống sau lọc theo QCVN 6-1:2010/BYT"; địa điểm "Xưởng Motor - Nhà máy HYOSUNG VINA INDUSTRIAL
    MACHIERY, Đường N3, KCN Nhơn Trạch V, phường Nhơn Trạch, Tp. Đồng Nai"; 10h55 – 11h05; thiết bị "-"; QTGĐ 3030.2025,
    N2.TC.N.07; chỉ định: chị Đỗ Quỳnh Nga – nhân viên; 01 "Nước uống sau lọc xưởng Motor", nước uống, lấy mẫu, 145046 - NU;
    người thực hiện Nguyễn Hoàng Việt.
  - `0. Ghi chép - 145046.pdf` (scan): như BBLM; không niêm phong; trời nắng; "Nước không màu, nhà máy hoạt động bình
    thường"; P 2 L + BG 1,5 L, bảo quản lạnh.
  - `0. PYC20261114132959857.pdf` (scan 8 trang): PKSCV (phân công Huy + Việt), PYC giám định 12/11/2026 (tên "Công ty TNHH
    Hyosung Vina Industrial Machinery", "Đường N3, KCN Nhơn Trạch V, Phường Nhơn Trạch, TP Đồng Nai", MST 3603875818,
    chứng thư **Tiếng Việt**), điều kiện chung, báo giá QONV26016452 (21 chỉ tiêu hóa lý + 5 vi sinh QCVN 06-1).
  - `0. PYC-Q326D145046.N2.1.pdf` (MTTN26021974): nhận 12/11/2026, dự kiến trả 23/11/2026.
  - `Q326D145046 - TBKQ\90965 - edoc\KQ-Q326D145046-MTTN26021974.pdf` (24/11/2026, "145046 - NU", lấy / nhận mẫu
    13/11/2026): 21 chỉ tiêu hóa lý + 5 vi sinh; bari 0,03; nitrat 3,1; bor "< 0,02 (LOQ)", fluorid "< 0,1 (LOQ)"; còn lại KPH
    / < 1.
  - MST 3603875818 (tax_helper 25/11/2026): "CÔNG TY TNHH HYOSUNG VINA INDUSTRIAL MACHINERY", EN "HYOSUNG VINA INDUSTRIAL
    MACHINERY COMPANY LIMITED", "Đường N3, Khu công nghiệp Nhơn Trạch V, Xã Nhơn Trạch, Đồng Nai", đang hoạt động.
  - Khung `3. TBKQ - Q326D137037.docx` (nước sinh hoạt, khách khác) không hợp loại mẫu -> dựng bằng nuoc_common như 139854.
  - Ảnh `0. Q326D145046 - photo\0. NU - Vị trí lấy mẫu.jpg`.

Quyết định của người dùng (25/11/2026): "kiểm tra hồ sơ 144954 và 145046 có KQTN chưa, nếu có thì dựng hồ sơ";
"Giữ phường (PYC/BBLM)" -> địa chỉ "phường Nhơn Trạch, Thành phố Đồng Nai" (không theo MST "Xã Nhơn Trạch").

Suy luận của AI (cần người dùng xác nhận):
  1. Tên khách theo PYC + MST "Machinery" (BBLM, ghi chép gõ "Machiery" — lỗi gõ).
  2. (Đã chốt 25/11/2026) Địa chỉ theo PYC / BBLM "phường Nhơn Trạch, Thành phố Đồng Nai".
  3. Ký hiệu mẫu "145046 - NU" theo BBLM; GĐV Nguyễn Xuân Nam (người thực hiện Việt); BCKQ người thực hiện "Việt".
  4. Mức QCVN 06-1:2010/BYT phụ lục II, III như 139854 (không có α, β — KQTN không làm).

Chạy:  python build_145046.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE
from Core.Engines.hoso_yaml import sample as _mau   # build_139854 / build_145103 đã chuyển sang HoSo/*.yaml (02/12/2026)
_H = _mau("139854")                                 # mẫu nước uống /1 của 139854 (trước: build_139854)

IN = os.path.join(WORKSPACE, "Input", "145046")
CLIENT = "Công ty TNHH Hyosung Vina Industrial Machinery"
ADDR = "Đường N3, Khu công nghiệp Nhơn Trạch V, phường Nhơn Trạch, Thành phố Đồng Nai"
PARAMS = [p for p in _H["params"] if "phóng xạ" not in p[0]]
CHI_TIEU = None                                             # ô Chỉ tiêu thử nghiệm: ghi đủ theo bảng kết quả (AGENTS 8C)

sample = dict(_mau("139854"), cert_no=1, ky_hieu=f"NU{1}", kqtn_key=f"NU{1}", vi_tri="Nước uống sau lọc xưởng Motor")
sample.update(cert_no=None, ky_hieu="145046 - NU", kqtn_key="NU", params=PARAMS, chi_tieu=CHI_TIEU,
              time="11:00", photo=os.path.join(IN, "0. Q326D145046 - photo", "0. NU - Vị trí lấy mẫu.jpg"),
              photo_cm=7.5)   # ảnh 7,5 cm: hết Page Blank trang 3 (7,0 cm để trống 26 %, 07/12/2026)

CONFIG = dict(
    code6="145046", loai="nuoc uong", kind="nu", word="chỉ tiêu",
    cert_date=None,                                         # có KQTN -> ngày KQTN 24/11/2026 (AGENTS mục 2)
    client_vn=CLIENT, address_vn=ADDR,
    reg_date="12/11/2026", dates=["13/11/2026"], time_bckq="Ngày 13/11/2026 từ 10:55 đến 11:05",
    site_vn=f"Xưởng Motor - Nhà máy {CLIENT} - {ADDR}",
    scope_vn="Lấy mẫu và giám định chất lượng nước uống",
    procedure="QUATEST 3 3030:2025, N2.TC.N.07",
    equip=[], executor="Việt",
    witness_vn="chị Đỗ Quỳnh Nga – nhân viên",
    req_date="23/11/2026", send_date="13/11/2026",
    samples=[sample],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
