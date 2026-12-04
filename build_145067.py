# -*- coding: utf-8 -*-
r"""
Q326D145067 — Công ty TNHH HS Hyosung Việt Nam — 3 mẫu nước sinh hoạt N1 – N3 (QCVN 01-1:2024/BYT) + 6 mẫu nước uống sau lọc
N4 – N9 (QCVN 06-1:2010/BYT); 9 chứng thư /1 – /9 (/n = Nn) + 1 BCKQ. KQTN MTTN26021977 .01 – .10 ngày 27/11/2026
(Input\145067\KQTN, chép từ Z TBKQ\Edoc 04/12/2026; .10 = mẫu QC; phiếu không ghi số niêm -> ghép theo tên mẫu N1 – N9).

Nguồn (chép từ Z `Q326D145067 - Hyosung Việt Nam - NSH + NU` về Input\145067, chỉ đọc):
  - `0. BBLM - 145067.pdf` (4 trang): BBLM 13/11/2026, PYC Q326D145067 ngày 12/11/2026; "CÔNG TY TNHH HS HYOSUNG VIỆT NAM",
    "Đường N2, KCN Nhơn Trạch 5, phường Nhơn Trạch, Tp. Đồng Nai"; địa điểm viết tay "Nhà máy Hyosung" + in sẵn "Nhà máy HS
    HYOSUNG VIỆT NAM, Đường N2, KCN Nhơn Trạch 5, phường Nhơn Trạch, Tp. Đồng Nai"; 09h00 – 12h30; Mettler S2, Hach DR900;
    QTGĐ 3030.2025, N2.TC.N.02, N2.TC.N.07; chỉ định: chị Hàn Thị Bích Hằng – nhân viên; GĐV Hồ Nguyễn Huy; 09 vị trí:
      N1 "Nước ăn uống nhà ăn Spandex Việt Nam" (nước sinh hoạt) 09h15 pH 7,07, t° 30,7, clo dư 0,28, không có mùi lạ;
      N2 "Nước ăn uống nhà ăn Spandex Đồng Nai" 09h40 pH 6,80, t° 30,5, clo dư 0,39, không có mùi lạ;
      N3 "Nước uống nhà ăn Steel Cord" (nước sinh hoạt) 10h30 pH 6,88, t° 30,6, clo dư 0,41, không có mùi lạ;
      N4 – N9 nước uống sau lọc: nhà ăn Spandex Việt Nam 09h30, nhà ăn Spandex Đồng Nai 09h50, xưởng Steel Cord Đồng Nai
      09h55, xưởng Steel Cord 10h50, nhà ăn Steel Cord 11h10, xưởng Nylon 11h40.
  - `0. Phiếu yêu cầu KH  + Báo giá.pdf`: PYC 12/11/2026, MST viết tay 3600890952, 03 mẫu nước sinh hoạt + 06 nước uống, mục 15
    chỉ **Tiếng Việt**.
  - `0. Phiếu YCTN-Q326D145067.N2.1.pdf` (MTTN26021977 .01 – .09 = N1 – N9, .10 QC; nhận 12/11, dự kiến trả 23/11/2026).
  - MST 3600890952 (tax_helper 30/11/2026): "CÔNG TY TRÁCH NHIỆM HỮU HẠN HS HYOSUNG VIỆT NAM", EN "HS HYOSUNG VIET NAM COMPANY
    LIMITED", "Đường N2, KCN Nhơn Trạch 5, Phường Nhơn Trạch, TP Đồng Nai", đang hoạt động — NORMALIZED_MATCH với PYC / BBLM.
  - Form người dùng 13/11/2026 ở gốc thư mục: `3. TBKQ - 1.docx` (TBKQ 133022/1 nước uống, 5 chỉ tiêu vi sinh), `3. TBKQ -
    2.docx` (133022/7 nước sinh hoạt, 12 thông số), `2. BCKQ.docx` — AGENTS 13: bảng kết quả theo form, chỉ tiêu YCTN có mà
    form không có -> thêm dòng, tô vàng (`fill_form_ketqua.run_with_form`).
  - Ảnh `Q326D145067 - photo\0. Photo\Nn - Vị trí lấy mẫu.jpg`.

Suy luận của AI (cần người dùng xác nhận):
  1. Mỗi mẫu một chứng thư /n = Nn (như 145051); N1 – N3 nước sinh hoạt QCVN 01-1:2024/BYT, quy trình N2.TC.N.01 (AGENTS 8C —
     BBLM ghi N2.TC.N.02); N4 – N9 nước uống QCVN 06-1:2010/BYT, N2.TC.N.07.
  2. Nước uống thử 21 chỉ tiêu hóa lý + 5 vi sinh theo YCTN; form /1 (133022) chỉ có 5 vi sinh -> không áp form /1, dựng
     /4 – /9 theo khung 145051 (đủ mức QCVN 06-1 cho 26 chỉ tiêu); /1 – /3 áp form /7 nước sinh hoạt.
  3. Mức P. aeruginosa, S. aureus của N1 – N3 theo khung QCVN 01-1:2024/BYT 145103 (< 1 CFU/100 mL), như 145051.
  4. Ngày gửi mẫu = ngày BBLM 13/11/2026 (chưa có KQTN / biên bản gửi mẫu).

Chạy:  python build_145067.py [--pdf] [--only 1,3]
"""
import argparse
import glob
import os
from datetime import date
from nuoc_common import WORKSPACE, nsh_base, clo
from fill_form_ketqua import run_with_form
from Core.Engines.hoso_yaml import sample as _mau   # build_139854 / build_145103 đã chuyển sang HoSo/*.yaml (02/12/2026)
_H = _mau("139854")                                 # mẫu nước uống /1 của 139854 (trước: build_139854)
_D = _mau("145103")                                 # mẫu 145103 (trước: build_145103)

IN = os.path.join(WORKSPACE, "Input", "145067")
PH = lambda k: os.path.join(IN, "Q326D145067 - photo", "0. Photo", f"{k} - Vị trí lấy mẫu.jpg")   # noqa: E731
CLIENT = "Công ty TNHH HS Hyosung Việt Nam"
ADDR = "Đường N2, Khu công nghiệp Nhơn Trạch 5, phường Nhơn Trạch, Thành phố Đồng Nai"
NU_PARAMS = [p for p in _H["params"] if "phóng xạ" not in p[0]]
FORM_NU = os.path.join(IN, "3. TBKQ - 1.docx")
FORM_NSH = os.path.join(IN, "3. TBKQ - 2.docx")


def nsh(n, vi_tri, time, ph, t, cl):
    return dict(nsh_base(), cert_no=n, ky_hieu=f"145067 - N{n}", kqtn_key=f"N{n}", vi_tri=vi_tri, time=time,
                procedure="QUATEST 3 3030:2025, N2.TC.N.01", equip=["mettler_s2", "hach_dr900"],
                field={"pH": ph, "Nhiệt độ": t, "Clo dư tự do": clo(cl), "Clo dư": clo(cl), "Mùi": "Không có mùi lạ"},
                limits=dict(nsh_base()["limits"], **{k: v for k, v in _D["limits"].items()
                                                     if k in ("Staphylococcus aureus", "Pseudomonas aeruginosa")}),
                params=nsh_base()["params"] + [x for x in _D["params"] if x[0] in ("Staphylococcus aureus",
                                                                                   "Pseudomonas aeruginosa")],
                chi_tieu=None, photo=PH(f"N{n}"))      # YCTN N1–N3: 10 thông số nhóm A + S. aureus, P. aeruginosa


def nu(n, vi_tri, time):
    s = dict(_mau("139854"), cert_no=n, ky_hieu=f"NU{n}", kqtn_key=f"NU{n}", vi_tri=vi_tri)
    s.update(cert_no=n, ky_hieu=f"145067 - N{n}", kqtn_key=f"N{n}", time=time, params=NU_PARAMS, chi_tieu=None,
             procedure="QUATEST 3 3030:2025, N2.TC.N.07", scope_vn="Lấy mẫu và giám định chất lượng nước uống",
             equip=[], photo=PH(f"N{n}"),
             merge_limit=False)   # 04/12/2026 người dùng: /4 trang 2/3 trống nhiều -> "Không phát hiện" từng dòng, cho ngắt
    return s


CONFIG = dict(
    code6="145067", loai="nuoc", kind="nu", word="chỉ tiêu",
    # chưa KQTN -> ngày dựng (AGENTS mục 2); KQTN về (Inpute067\KQTN) -> None = ngày KQTN
    cert_date=None if glob.glob(os.path.join(IN, "**", "KQ-*.pdf"), recursive=True) else date.today().strftime("%d/%m/%Y"),
    client_vn=CLIENT, address_vn=ADDR,
    reg_date="12/11/2026", dates=["13/11/2026"], time_bckq="Ngày 13/11/2026 từ 09:00 đến 12:30",
    site_vn=f"Nhà máy HS Hyosung Việt Nam, Đường N2, Khu công nghiệp Nhơn Trạch 5, phường Nhơn Trạch, Thành phố Đồng Nai",
    scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt, nước uống",
    procedure="QUATEST 3 3030:2025, N2.TC.N.07",
    procedure_bckq="QUATEST 3 3030:2025, N2.TC.N.01, N2.TC.N.07",
    equip=["mettler_s2", "hach_dr900"], executor="Huy", executor_bckq="Huy",
    witness_vn="chị Hàn Thị Bích Hằng – nhân viên",
    req_date=None, send_date="13/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2",
                   "Clo dư tự do": "Hach DR900", "Mùi": "-"},
    samples=[nsh(1, "Nước ăn uống nhà ăn Spandex Việt Nam", "09:15", "7,07", "30,7", "0,28"),
             nsh(2, "Nước ăn uống nhà ăn Spandex Đồng Nai", "09:40", "6,80", "30,5", "0,39"),
             nsh(3, "Nước uống nhà ăn Steel Cord", "10:30", "6,88", "30,6", "0,41"),
             nu(4, "Nước uống sau lọc nhà ăn Spandex Việt Nam", "09:30"),
             nu(5, "Nước uống sau lọc nhà ăn Spandex Đồng Nai", "09:50"),
             nu(6, "Nước uống sau lọc xưởng Steel Cord Đồng Nai", "09:55"),
             nu(7, "Nước uống sau lọc xưởng Steel Cord", "10:50"),
             nu(8, "Nước uống sau lọc nhà ăn Steel Cord", "11:10"),
             nu(9, "Nước uống sau lọc xưởng Nylon", "11:40")],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--only", default="")
    a = ap.parse_args()
    # /4–/9 nước uống: form /1 (133022, 5 vi sinh) lệch hẳn bộ 26 chỉ tiêu YCTN -> dựng theo khung 145051 (đủ mức QCVN 06-1)
    run_with_form(CONFIG, lambda n: FORM_NSH if n <= 3 else None, pdf=a.pdf,
                  only={int(x) for x in a.only.split(",") if x.strip()} or None)
