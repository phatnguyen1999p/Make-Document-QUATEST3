# -*- coding: utf-8 -*-
r"""
Q326D139329 — Công ty Cổ phần Opella Healthcare Việt Nam (tên cũ Sanofi Việt Nam) — PHẦN NƯỚC UỐNG (thư mục Z riêng
"Q326D139329 - Sanofi Việt Nam - Nước uống"; phần BSC / LAF là `build_139329.py`). 4 mẫu nước uống, chỉ tiêu vi sinh,
QCVN 06-1:2010/BYT. ĐÃ CÓ KQTN VSTN26030356 .01 – .04 ngày 26/11/2026 ("Nước uống 1" … "Nước uống 4", nhận mẫu 17/11/2026).

Nguồn (chép từ Z thư mục Nước uống về Input\139329, chỉ đọc):
  - `TBKQ\edoc\KQ-Q326D139329-VSTN26030356.01 – .04.pdf`: Coliforms, E. coli, P. aeruginosa, Enterococci (CFU/250 mL),
    Clostridia (CFU/50 mL) — tất cả "< 1".
  - `Thuc hien\… BM3030.02 - BBLM ….docx/.pdf`: KHUNG BBLM CHƯA ĐIỀN (không ngày, giờ, người thực hiện, ký hiệu): "Lấy mẫu và
    phân tích chất lượng nước uống, nước cấp; đo pH, clo dư nước cấp tại hiện trường", PYC Q326D139329 ngày 02/11/2026,
    N2.TC.N.01, N2.TC.N.07, PO E900192188; 10 vị trí dự kiến: máy lọc nước Nhà ăn, Kho finish, Phòng LP59, Khu vực đóng gói
    khu lỏng, Kho receipt, Khu vực thay đồ sản xuất, Khu admin; vòi nước cấp thành phố, V61-13 tiền xử lý, bếp nấu.
  - `Photos-1-001 (7).zip` (23 ảnh 17/11/2026, không đặt tên): 4 cây / máy lọc nước uống 09:48, 09:52, 10:05, 10:18; còn lại
    phòng sạch, đo nhanh nước cấp (Hach DR300, Mettler S2), bồn lọc.
  - `Scan\20261109155059847.pdf` (phần BSC): PYC giám định 02/11/2026 (mục 11, 15 trống), PO E900192188 (dòng 1 "Giám định
    nước uống" 26 mẫu cả năm).
  - KHÔNG có BBLM đã ký, PYC thử nghiệm, KQTN nước cấp.

  - `TBKQ\edoc9329 - BBLM.pdf` (người dùng chép 27/11/2026, 2 trang, đã ký): ngày 17/11/2026, 09:00 – 13:30; địa điểm
    "Nhà máy của Công ty Cổ phần Opella Healthcare Việt Nam - Lô I-8-2, …"; nước uống lấy mẫu 01 tại: (2) Máy lọc nước tại
    Kho finish, (3) Phòng LP59, (5) Kho receipt, (7) Khu admin — (1) Nhà ăn, (4) Khu vực đóng gói khu lỏng, (6) Khu vực thay
    đồ sản xuất bị gạch; nước cấp (8) vòi nước thành phố, (9) V61-13 Tiền xử lý, (10) Bếp nấu: đo + lấy mẫu 01; ký hiệu mẫu,
    niêm phong để trống; phiếu ghi chép Q326D139329/1; đại diện KH Nguyễn Thái Duy; người thực hiện Nguyễn Tiến Phát.

Quyết định của người dùng (27/11/2026): "chạy hồ sơ 139329 có KQTN rồi, bên hồ sơ nước uống á, không phải BSC";
"tôi chép BBLM rồi bạn xem thử đi".

Người dùng 27/11/2026 xác nhận suy luận 1, 2 ("Đúng, bỏ tô vàng") -> bỏ tô vàng.

Suy luận của AI:
  1. Mỗi mẫu một chứng thư; số chứng thư tiếp sau BSC /1, /2 -> NU1 – NU4 = /3 – /6 (tô vàng số chứng thư).
  2. NU1 – NU4 = 4 vị trí lấy mẫu trên BBLM theo thứ tự (Kho finish, Phòng LP59, Kho receipt, Khu admin) — BBLM không ghi
     ký hiệu -> tô vàng tên vị trí; thời điểm lấy mẫu theo giờ ảnh cây nước 09:48 / 09:52 / 10:05 / 10:18 (cùng thứ tự,
     tô vàng); ảnh vị trí = 4 ảnh cây nước đó.
  3. Người thực hiện Phát (BBLM) -> GĐV Nguyễn Xuân Nam (AGENTS 13); người chứng kiến "anh Nguyễn Thái Duy – đại diện" (BBLM
     không ghi chức vụ).
  4. Ngày gửi mẫu = ngày nhận mẫu KQTN 17/11/2026; ngày yêu cầu cấp KQTN = ngày KQTN (không có PYC thử nghiệm — người dùng
     26/11/2026). Chỉ dựng TBKQ tiếng Việt (PYC mục 15 trống).
  5. Nước cấp 3 vòi (đo pH, clo dư + lấy mẫu): chưa có phiếu ghi chép Q326D139329/1 (số đo) và KQTN -> chưa dựng.

Chạy:  python build_139329_nuoc.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, PLACEHOLDER as P
import build_139854 as H

IN = os.path.join(WORKSPACE, "Input", "139329")
PH = lambda f: os.path.join(IN, "photo", f)                 # noqa: E731
VS = [p for p in H.PARAMS if "CFU" in p[1]]
CLIENT = "Công ty Cổ phần Opella Healthcare Việt Nam"
ADDR = "Lô I-8-2, đường D8, Khu công nghệ cao, phường Tăng Nhơn Phú, Thành phố Hồ Chí Minh"
VITRI = ["Máy lọc nước tại Kho finish", "Máy lọc nước tại Phòng LP59", "Máy lọc nước tại Kho receipt",
         "Máy lọc nước tại Khu admin"]
TIMES = [("09:48", "20261117_094850.jpg"), ("09:52", "20261117_095232.jpg"), ("10:05", "20261117_100553.jpg"),
         ("10:18", "20261117_101838.jpg")]


def nu(i):
    t, ph = TIMES[i - 1]
    s = H.mau(i + 2, P)
    s.update(ky_hieu=f"NU{i}", kqtn_key=f"NU{i}", time=t, params=VS, chi_tieu=None, vi_tri=VITRI[i - 1], hl_cert=False,
             limits={k: H.LIMITS[k] for k, _u, _m in VS}, procedure="QUATEST 3 3030:2025, N2.TC.N.07",
             scope_vn="Lấy mẫu và giám định vi sinh nước uống", photo=PH(ph),
             photo_cm=16.0)   # người dùng 27/11/2026: "tăng kích thước hình nhìn cho đỡ trống" — bảng kết quả + Ghi chú + Đánh giá không lên vừa trang 1 dù ảnh 8 cm -> ảnh rộng hết khổ
    return s


CONFIG = dict(
    code6="139329", loai="nuoc uong", kind="nu", word="chỉ tiêu",
    cert_date=None,                                         # có KQTN -> ngày KQTN 26/11/2026 (AGENTS mục 2)
    kqtn_map={f"VSTN26030356.{i:02d}": f"NU{i}" for i in range(1, 5)},
    client_vn=CLIENT, address_vn=ADDR,
    reg_date="02/11/2026", dates=["17/11/2026"], time_bckq="Ngày 17/11/2026 từ 09:00 đến 13:30",
    site_vn=f"Nhà máy của {CLIENT} - {ADDR}",
    scope_vn="Lấy mẫu và giám định vi sinh nước uống",
    procedure="QUATEST 3 3030:2025, N2.TC.N.07",
    equip=[], executor="Phát", witness_vn="anh Nguyễn Thái Duy – đại diện Công ty Cổ phần Opella Healthcare Việt Nam",
    req_date="26/11/2026", send_date="17/11/2026",
    no_highlight=True,              # người dùng 27/11/2026: "Đúng, bỏ tô vàng" (ghép NU1–NU4, số /3–/6)
    samples=[nu(i) for i in range(1, 5)],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
