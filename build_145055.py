# -*- coding: utf-8 -*-
r"""
Q326D145055 — Công ty TNHH HS Hyosung Việt Nam — 1 mẫu nước uống tại ký túc xá Hyosung (QCVN 06-1:2010/BYT),
1 chứng thư (mã trần) + BCKQ. ĐÃ CÓ KQTN MTTN26021976.

Nguồn (chép từ Z `Q326D145055 - Hyosung Vina - Nước uống 1 mẫu` về Inpute055, chỉ đọc):
  - `0. BBLM - 145055.pdf` (1 trang, scan): ngày 13/11/2026 (viết tay khó đọc, khớp ngày lấy mẫu KQTN), PYC Q326D145055 ngày
    12/11/2026; "CÔNG TY TNHH HYOSUNG VIỆT NAM" (viết tay "VIỆT NAM", thiếu "HS"), "Đường N2, KCN Nhơn Trạch V, phường Nhơn
    Trạch, Tp. Đồng Nai"; "Lấy mẫu, giám định chất lượng nước uống sau lọc theo QCVN 6-1:2010/BYT"; địa điểm "Ký túc xá
    Hyosung – đường Nguyễn Văn Ký, ấp 1, xã Phước An, thành phố Đồng Nai"; 13h00 – 13h30; thiết bị "-"; QTGĐ 3030.2025,
    N2.TC.N.07; chỉ định: chị Đỗ Quỳnh Nga – nhân viên; 01 "Ký túc xá Hyosung", nước uống, lấy mẫu, 145055 - NU; người
    thực hiện Hồ Nguyễn Huy.
  - `0. Phiếu yêu cầu + báo giá.pdf`: PYC giám định 12/11/2026 "Công ty TNHH HS Hyosung Việt Nam", "Đường N2, KCN Nhơn
    Trạch 5, P. Nhơn Trạch, TP Đồng Nai", MST 3600890952, chứng thư **Tiếng Việt**; báo giá.
  - `0. Phiếu YCTN -Q326D145055.N2.1.pdf` (MTTN26021976).
  - `Q326D145055 - TBKQ\Edoc\KQ-Q326D145055-MTTN26021976.pdf` ("145055 - NU").
  - MST 3600890952 (tax_helper 25/11/2026): "CÔNG TY TRÁCH NHIỆM HỮU HẠN HS HYOSUNG VIỆT NAM", EN "HS HYOSUNG VIET NAM
    COMPANY LIMITED", "Đường N2, KCN Nhơn Trạch 5, Phường Nhơn Trạch, TP Đồng Nai", đang hoạt động.
  - `3. TBKQ.docx` (chứng thư 133022 khách khác), `2. BCKQ - Q326D145055.docx` (15/10, khung cũ) — chỉ tham khảo.
  - Ảnh `Q326D145055 - photo\Vị trí lấy mẫu.jpg`.

Quyết định của người dùng (25/11/2026): "chạy hồ sơ … 145055. có KQTN rồi"; 145046 cùng đợt: "Giữ phường (PYC/BBLM)".
  30/11/2026: người dùng sửa tay trên Z ngày ban hành thành 30/11/2026 (chỉ chỗ đó) -> keep_cert_date.
  01/12/2026: "Ký túc xá Hyosung -> ký túc xá HS Hyosung Việt Nam, vị trí lấy mẫu: nước uống sau lọc Ký túc xá HS Hyosung
  Việt Nam" (địa điểm giám định + vị trí lấy mẫu).

Suy luận của AI (cần người dùng xác nhận):
  1. Tên khách theo PYC + MST "Công ty TNHH HS Hyosung Việt Nam" (BBLM thiếu "HS").
  2. Ngày giám định = ngày lấy mẫu trên KQTN (BBLM viết tay khó đọc).
  3. Ký hiệu mẫu "145055 - NU" theo BBLM; GĐV Nguyễn Xuân Nam (người thực hiện Huy); BCKQ người thực hiện "Huy".

Chạy:  python build_145055.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE
from Core.Engines.hoso_yaml import sample as _mau   # build_139854 / build_145103 đã chuyển sang HoSo/*.yaml (02/12/2026)
_H = _mau("139854")                                 # mẫu nước uống /1 của 139854 (trước: build_139854)

IN = os.path.join(WORKSPACE, "Input", "145055")
CLIENT = "Công ty TNHH HS Hyosung Việt Nam"
ADDR = "Đường N2, Khu công nghiệp Nhơn Trạch V, phường Nhơn Trạch, Thành phố Đồng Nai"
PARAMS = [p for p in _H["params"] if "phóng xạ" not in p[0]]
CHI_TIEU = None                                             # ô Chỉ tiêu thử nghiệm: ghi đủ theo bảng kết quả (AGENTS 8C)

sample = dict(_mau("139854"), cert_no=1, ky_hieu=f"NU{1}", kqtn_key=f"NU{1}", vi_tri="Nước uống sau lọc Ký túc xá HS Hyosung Việt Nam")   # người dùng 01/12/2026
sample.update(cert_no=None, ky_hieu="145055 - NU", kqtn_key="NU", params=PARAMS, chi_tieu=CHI_TIEU,
              time="13:15", photo=os.path.join(IN, "Q326D145055 - photo", "Vị trí lấy mẫu.jpg"))

CONFIG = dict(
    code6="145055", loai="nuoc uong", kind="nu", word="chỉ tiêu",
    cert_date="30/11/2026", keep_cert_date=True,           # người dùng sửa tay trên Z 30/11/2026 (ngày ban hành)
    client_vn=CLIENT, address_vn=ADDR,
    reg_date="12/11/2026", dates=["13/11/2026"], time_bckq="Ngày 13/11/2026 từ 13:00 đến 13:30",
    site_vn="Ký túc xá HS Hyosung Việt Nam – đường Nguyễn Văn Ký, ấp 1, xã Phước An, Thành phố Đồng Nai",
    scope_vn="Lấy mẫu và giám định chất lượng nước uống",
    procedure="QUATEST 3 3030:2025, N2.TC.N.07",
    equip=[], executor="Huy",
    witness_vn="chị Đỗ Quỳnh Nga – nhân viên",
    req_date="23/11/2026", send_date="13/11/2026",
    samples=[sample],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
