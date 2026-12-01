# -*- coding: utf-8 -*-
r"""
Q326D150737 — Công ty Cổ phần Kiểm định Hiệu chuẩn Đo lường Khu vực 2 (INTEST, MST 4300899191) — nước thải đầu ra tại trạm
quan trắc Công ty TNHH MTV Thực phẩm Đông lạnh Việt-Imei (Cà Mau); 6 mẫu CM1 – CM6 (14:15 – 15:05), 01 chứng thư gộp (mỗi
mẫu một cột kết quả, form người dùng `3. TBKQ - 6 - 2 - ngay 30.10 - Q326D132335.docx`, khung như 138139) + BCKQ.
BẢN KHUNG — CHƯA CÓ KQTN (MTTN26023025, dự kiến trả 07/12/2026).

Nguồn (chép từ Z `0.VIMCERTS078\Q326D150737 - Intest - nước thải  - Cà Mau` về Input\150737, chỉ đọc):
  - `0. BBLM 150737.pdf` (2 trang): BBLM 25/11/2026, PYC Q326D150737 ngày 23/11/2026; "Số 91 An Dương Vương, phường Nghĩa Lộ,
    tỉnh Quảng Ngãi"; "Lấy mẫu, giám định chất lượng nước thải"; địa điểm viết tay "Trạm quan trắc nước thải đầu ra của"
    + in sẵn "CÔNG TY TNHH MTV THỰC PHẨM ĐÔNG LẠNH VIỆT-IMEI"; 14h00 – 15h30; Hanna HI-98190; QTGĐ 3030.2025; N2.TC.N.06;
    "Nước thải đầu ra Việt - Imei", 06 mẫu 150737 – CM1 đến 6; đo nhanh:
      CM1 14h15 pH 7,94 31,2 °C; CM2 14h25 7,97 31,2; CM3 14h35 7,98 31,1; CM4 14h45 7,99 31,1; CM5 14h55 8,01 30,9;
      CM6 15h05 8,00 30,9; kiểm tra pH 4 / 7 đạt; đại diện đơn vị: Vũ Văn Đính; GĐV Hồ Nguyễn Huy.
  - `Q326D150737 - thuc hien\Q326D150737 - Ghi chép giám định tại hiện trường.docx`: địa điểm "Số 281, Quốc Lộ 1A, Ấp Nhàn
    Dân B, Xã Phong Thạnh, Tỉnh Cà Mau".
  - `0. Phiếu yêu cầu & Nhận thẩm định.pdf`: PYC 23/11/2026, MST 4300899191, "1 trạm (6 mẫu/chỉ tiêu)", chỉ tiêu amoni, pH,
    COD, TSS, nhiệt độ; mục 15 chỉ **Tiếng Việt**.  `0. PYC-Q326D150737.N2.1.pdf`: YCTN MTTN26023025 (nhận 23/11, trả 07/12).
  - MST 4300899191 (tax_helper 30/11/2026): EXACT_MATCH, đang hoạt động.

Suy luận của AI (cần người dùng xác nhận):
  1. Một chứng thư gộp 6 mẫu (form 132335, như 138139), không có mức -> Căn cứ "-", không đánh giá.
  2. Địa điểm giám định = BBLM + địa chỉ theo phiếu ghi chép (BBLM không ghi địa chỉ).
  3. Phiếu YCTN .01 – .06 ↔ CM1 – CM6 theo thứ tự (kiểm khi KQTN về).

Chạy:  python build_150737.py [--pdf]
"""
import argparse
import glob
import os
from datetime import date
from nuoc_common import run, WORKSPACE, PLACEHOLDER as P

IN = os.path.join(WORKSPACE, "Input", "150737")
PHOTO = os.path.join(IN, "Q326D150737 - photo", "0. Photo", "Vị trí lấy mẫu.jpg")
VT = "Nước thải đầu ra tại trạm quan trắc"
FIELD = [("CM1", "14:15", "7,94", "31,2"), ("CM2", "14:25", "7,97", "31,2"), ("CM3", "14:35", "7,98", "31,1"),
         ("CM4", "14:45", "7,99", "31,1"), ("CM5", "14:55", "8,01", "30,9"), ("CM6", "15:05", "8,00", "30,9")]
MEMBERS = [dict(ky_hieu=k, kqtn_key=k, time=t, vi_tri=VT, field={"pH": ph, "Nhiệt độ": tt},
                field_tbkq=["pH", "Nhiệt độ"], photo=PHOTO if k == "CM1" else None) for k, t, ph, tt in FIELD]
HAS_KQ = bool(glob.glob(os.path.join(IN, "**", "KQ-*.pdf"), recursive=True))

CONFIG = dict(
    code6="150737", loai="nuoc thai", kind="nt",
    cert_date=None if HAS_KQ else date.today().strftime("%d/%m/%Y"),   # chưa KQTN -> ngày dựng (AGENTS mục 2)
    client_vn="Công ty Cổ phần Kiểm định Hiệu chuẩn Đo lường Khu vực 2",
    address_vn="Số 91 An Dương Vương, phường Nghĩa Lộ, tỉnh Quảng Ngãi",
    reg_date="23/11/2026", dates=["25/11/2026"], time_bckq="Ngày 25/11/2026 từ 14:00 đến 15:30",
    site_vn="Trạm quan trắc nước thải đầu ra của Công ty TNHH MTV Thực phẩm Đông lạnh Việt-Imei, số 281, Quốc lộ 1A, "
            "ấp Nhàn Dân B, xã Phong Thạnh, tỉnh Cà Mau",
    scope_vn="Lấy mẫu và giám định chất lượng nước thải",
    procedure="QUATEST 3 3030:2025, N2.TC.N.06",
    equip=["hanna_hi98190"], executor="Huy",
    witness_vn="Vũ Văn Đính – đại diện đơn vị",
    req_date=None, send_date="25/11/2026",
    kqtn_map={f"MTTN26023025.0{i}": f"CM{i}" for i in range(1, 7)},
    field_devices={"pH": "Hanna HI 98190", "Nhiệt độ": "Hanna HI 98190"},
    samples=[dict(kind="nt", ky_hieu="CM1 – CM6", kqtn_key="CM", members=MEMBERS, member_times=True, member_widths=[7, 27, 9, 17] + [40 / 6] * 6,   # cột tên rộng hơn (chữ không gãy)
                  photo_cm=7.5, field_tbkq=["pH", "Nhiệt độ"],
                  params=[("pH", "-", "Đo tại hiện trường"), ("Nhiệt độ", "°C", "Đo tại hiện trường"),
                          ("Nhu cầu oxy hóa học (COD) quy về O₂", "mg/L", P), ("Chất rắn lơ lửng (TSS)", "mg/L", P),
                          ("Amoni (tính theo Nitơ)", "mg/L", P)],
                  vi_tri=VT, time="14:15 – 15:05", chi_tieu="pH, nhiệt độ, COD, TSS, amoni", equip=["hanna_hi98190"])],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)

