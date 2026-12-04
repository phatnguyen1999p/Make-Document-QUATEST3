# -*- coding: utf-8 -*-
r"""
Q326D145051 — Công ty TNHH Hyosung Đồng Nai — 1 mẫu nước sinh hoạt N1 (QCVN 01-1:2024/BYT) + 5 mẫu nước uống sau lọc
N2 – N6 (QCVN 06-1:2010/BYT); 6 chứng thư /1 – /6 (/n = Nn) + 1 BCKQ. ĐÃ CÓ KQTN MTTN26021975 (26/11/2026).

Nguồn (chép từ Z `Q326D145051 - Hyosung Vina - NSH + NU` về Input\145051, chỉ đọc):
  - `0. BBLM - 145051.pdf` (4 trang, tr. 2 và 4 trắng): BBLM ngày 13/11/2026, PYC Q326D145051 ngày 12/11/2026; "CÔNG TY TNHH
    HYOSUNG ĐỒNG NAI", "Đường N3, KCN Nhơn Trạch V, phường Nhơn Trạch, Tp. Đồng Nai"; "Lấy mẫu, giám định chất lượng nước
    sinh hoạt theo QCVN 01-1:2024/BYT và nước uống sau lọc theo QCVN 6-1:2010/BYT"; địa điểm "Công ty TNHH Hyosung Đồng
    Nai – Đường N3, Khu công nghiệp Nhơn Trạch 5, xã Nhơn Trạch, tỉnh Đồng Nai"; 9h15 – 11h00; Mettler S2, Hach DR900;
    QTGĐ 3030.2025, N2.TC.N.07; chỉ định: chị Đỗ Quỳnh Nga – nhân viên; 06 vị trí:
      N1 "Nước ăn uống nhà ăn Tire Cord" (nước sinh hoạt, đo + lấy mẫu) pH 7,05, t° 30,8, clo dư 0,41, mùi "không có mùi
      lạ", 10h22; N2 "Nước uống sau lọc xưởng Spandex Đồng Nai" 10h20; N3 "… xưởng Spandex Việt Nam" 10h05; N4 "… nhà ăn
      Tire Cord" 9h35; N5 "… xưởng Tech Yarn Đồng Nai" 9h50; N6 "… xưởng Tire Cord Việt Nam" 9h25. GĐV Nguyễn Hoàng Việt.
  - `0. PYC 20261114132832116.pdf` (10 trang): PKSCV (Huy + Việt), PYC giám định 12/11/2026 "Công ty TNHH Hyosung Đồng
    Nai", MST viết tay 3603277021, mục 15 chỉ **Tiếng Việt**; báo giá; xác nhận.
  - `0. PYC-Q326D145051.N2.1.pdf` (MTTN26021975, nhận 12/11, dự kiến trả 23/11/2026).
  - KQTN `Q326D145051 - TBKQ\Edoc\KQ-…MTTN26021975.01 – .07.pdf` (26/11/2026; nhận mẫu 13/11/2026): .01 N1 (9 chỉ tiêu),
    .02 – .06 N2, N3, N4, N6, N5 (26 chỉ tiêu; ghép theo tên mẫu), .07 QC.
  - MST 3603277021 (tax_helper 26/11/2026): "CÔNG TY TRÁCH NHIỆM HỮU HẠN HYOSUNG ĐỒNG NAI", EN "HYOSUNG DONG NAI COMPANY
    LIMITED", "Đường N3, KCN Nhơn Trạch 5, Phường Nhơn Trạch, TP Đồng Nai", đang hoạt động — khớp PYC / BBLM.
  - `Q326D145046 - TBKQ\3. TBKQ - Q326D137037.docx`, `… thuc hien\2. BCKQTĐ - Q326D137037.docx`, `90965 - BCKQTĐ.docx` —
    khung hồ sơ khác, chỉ tham khảo. Ảnh `Q326D145051 - photo\0. Nn\0. Nn - Vị trí lấy mẫu.jpg`.

Quyết định của người dùng (26/11/2026): "hồ sơ nào có KQTN rồi thì làm".
  30/11/2026: người dùng sửa tay trên Z ngày ban hành /1 – /6 thành 30/11/2026 (chỉ chỗ đó) -> keep_cert_date.
  01/12/2026: "sửa giúp tôi tên TNHH Hyosung Đồng Nai -> công ty thành TNHH HS Hyosung Việt Nam, địa chỉ là đường N3 -> N2"
  (tên, địa chỉ Table 0 và địa điểm giám định; khác MST 3603277021 / PYC / BBLM ghi Hyosung Đồng Nai — theo lời người dùng).

Suy luận của AI (cần người dùng xác nhận):
  1. Mỗi mẫu một chứng thư /n = Nn (như 145046, 139920); N1 nước sinh hoạt theo QCVN 01-1:2024/BYT (quy trình N2.TC.N.01,
     AGENTS 8C), N2 – N6 nước uống QCVN 06-1:2010/BYT (N2.TC.N.07 theo BBLM).
  2. Mức P. aeruginosa, S. aureus của N1 theo khung QCVN 01-1:2024/BYT 145103 (< 1 CFU/100 mL).
  3. Ngày gửi mẫu = ngày nhận mẫu trên KQTN 13/11/2026 (không có biên bản gửi mẫu).
  4. Địa chỉ (Table 0) theo MST/PYC "phường Nhơn Trạch"; địa điểm giám định theo BBLM "xã Nhơn Trạch, tỉnh Đồng Nai" (giữ như
     BBLM, chỉ mở rộng viết tắt).

Chạy:  python build_145051.py [--pdf] [--only 1,3]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, nsh_base, clo
from Core.Engines.hoso_yaml import sample as _mau   # build_139854 / build_145103 đã chuyển sang HoSo/*.yaml (02/12/2026)
_H = _mau("139854")                                 # mẫu nước uống /1 của 139854 (trước: build_139854)
_D = _mau("145103")                                 # mẫu 145103 (trước: build_145103)

IN = os.path.join(WORKSPACE, "Input", "145051")
PH = lambda k: os.path.join(IN, "Q326D145051 - photo", f"0. {k}", f"0. {k} - Vị trí lấy mẫu.jpg")   # noqa: E731
CLIENT = "Công ty TNHH HS Hyosung Việt Nam"            # người dùng 01/12/2026 (trước: Hyosung Đồng Nai)
ADDR = "Đường N2, Khu công nghiệp Nhơn Trạch V, phường Nhơn Trạch, Thành phố Đồng Nai"
NU_PARAMS = [p for p in _H["params"] if "phóng xạ" not in p[0]]

n1 = dict(nsh_base(), cert_no=1, ky_hieu="145051 - N1", kqtn_key="N1", vi_tri="Nước ăn uống nhà ăn Tire Cord",
          time="10:22", procedure="QUATEST 3 3030:2025, N2.TC.N.01", equip=["mettler_s2", "hach_dr900"],
          field={"pH": "7,05", "Nhiệt độ": "30,8", "Clo dư tự do": clo("0,41"), "Clo dư": clo("0,41"),
                 "Mùi": "Không có mùi lạ"},
          limits=dict(nsh_base()["limits"], **{k: v for k, v in _D["limits"].items()
                                               if k in ("Staphylococcus aureus", "Pseudomonas aeruginosa")}),
          chi_tieu=None, photo=PH("N1"))


def nu(n, vi_tri, time):
    s = dict(_mau("139854"), cert_no=n, ky_hieu=f"NU{n}", kqtn_key=f"NU{n}", vi_tri=vi_tri)
    s.update(ky_hieu=f"145051 - N{n}", kqtn_key=f"N{n}", time=time, params=NU_PARAMS, chi_tieu=None,
             procedure="QUATEST 3 3030:2025, N2.TC.N.07", scope_vn="Lấy mẫu và giám định chất lượng nước uống",
             photo=PH(f"N{n}"))
    return s


CONFIG = dict(
    code6="145051", loai="nuoc", kind="nu", word="chỉ tiêu",
    cert_date="30/11/2026", keep_cert_date=True,           # người dùng sửa tay trên Z 30/11/2026 (ngày ban hành)
    client_vn=CLIENT, address_vn=ADDR,
    reg_date="12/11/2026", dates=["13/11/2026"], time_bckq="Ngày 13/11/2026 từ 09:15 đến 11:00",
    site_vn=f"{CLIENT} - Đường N2, Khu công nghiệp Nhơn Trạch 5, xã Nhơn Trạch, tỉnh Đồng Nai",
    scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt, nước uống",
    procedure="QUATEST 3 3030:2025, N2.TC.N.07",
    procedure_bckq="QUATEST 3 3030:2025, N2.TC.N.01, N2.TC.N.07",
    equip=["mettler_s2", "hach_dr900"], executor="Huy + Việt", executor_bckq="Huy + Việt",
    witness_vn="chị Đỗ Quỳnh Nga – nhân viên",
    req_date="23/11/2026", send_date="13/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2",
                   "Clo dư tự do": "Hach DR900", "Mùi": "-"},
    samples=[n1, nu(2, "Nước uống sau lọc xưởng Spandex Đồng Nai", "10:20"),
             nu(3, "Nước uống sau lọc xưởng Spandex Việt Nam", "10:05"),
             nu(4, "Nước uống sau lọc nhà ăn Tire Cord", "09:35"),
             nu(5, "Nước uống sau lọc xưởng Tech Yarn Đồng Nai", "09:50"),
             nu(6, "Nước uống sau lọc xưởng Tire Cord Việt Nam", "09:25")],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--only", default="")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf, only={int(x) for x in a.only.split(",") if x.strip()} or None)
