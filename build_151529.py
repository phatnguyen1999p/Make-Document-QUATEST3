# -*- coding: utf-8 -*-
r"""
Q326D151529 — Công ty Cổ phần Kiểm định Hiệu chuẩn Đo lường Khu vực 2 (INTEST, MST 4300899191) — nước thải sau xử lý tại
trạm quan trắc tự động, Nhà máy xử lý nước thải tập trung Khu Công nghệ cao; 6 mẫu CNC-1 – CNC-6 (15:55 – 16:45), chỉ tiêu
COD; 01 chứng thư gộp (mỗi mẫu một cột, form người dùng `3. TBKQ - Q326D132335.docx`, khung như 138139) + BCKQ.
BẢN KHUNG — CHƯA CÓ KQTN (MTTN26023237, dự kiến trả 07/12/2026).

Nguồn (chép từ Z `0.VIMCERTS078\Q326D151529 - Intest - nước thải  - Khu CNC Q9` về Input\151529, chỉ đọc):
  - `0. BBLM 151529.pdf` (1 trang): BBLM 26/11/2026, PYC Q326D151529 ngày 25/11/2026; địa điểm viết tay "Trạm quan trắc tự
    động" + in sẵn "Nhà máy xử lý nước thải tập chung Khu Công Nghệ Cao, Tp.Hồ Chí Minh"; 15h50 – 17h00; thiết bị "-";
    QTGĐ 3030.2025; N2.TC.N.06; "Nước thải sau xử lý" (chỉ lấy mẫu), 06 mẫu 151529 – CNC-1 đến 6; ghi chú "Mẫu CNC1 được
    lấy lúc 15h55, mỗi mẫu cách nhau 10 phút, nước thải có cặn lơ lửng"; đại diện đơn vị: Cao Huy Toàn; GĐV Hồ Nguyễn Huy.
  - `0. Phiếu YCKH.pdf`: PYC 25/11/2026, MST 4300899191, "1 trạm (6 mẫu/chỉ tiêu)", chỉ tiêu COD; mục 15 chỉ **Tiếng Việt**.
    `0. PYC-Q326D151529.N2.1.pdf`: YCTN MTTN26023237 (nhận 26/11, trả 07/12).
  - Ảnh `Q326D150737 - photo\0. Photo\Vị trí lấy mẫu.jpg` (thư mục trong hồ sơ 151529 đặt tên theo 150737, ảnh khác ảnh 150737).

Suy luận của AI (cần người dùng xác nhận):
  1. Giờ lấy mẫu CNC-2 – CNC-6 = 16:05, 16:15, 16:25, 16:35, 16:45 (theo ghi chú BBLM "cách nhau 10 phút").
  2. Không đo hiện trường -> bảng chỉ có COD, Table 0 thiết bị "-"; không có mức -> Căn cứ "-", không đánh giá.
  3. "tập chung" (BBLM) viết đúng "tập trung"; ảnh trong thư mục tên "Q326D150737 - photo" là ảnh của hồ sơ này.

Chạy:  python build_151529.py [--pdf]
"""
import argparse
import glob
import os
from datetime import date
from nuoc_common import run, WORKSPACE, PLACEHOLDER as P

IN = os.path.join(WORKSPACE, "Input", "151529")
PHOTO = os.path.join(IN, "Q326D150737 - photo", "0. Photo", "Vị trí lấy mẫu.jpg")
VT = "Nước thải sau xử lý tại trạm quan trắc tự động"
TIMES = ["15:55", "16:05", "16:15", "16:25", "16:35", "16:45"]
MEMBERS = [dict(ky_hieu=f"CNC-{i}", kqtn_key=f"CNC-{i}", time=t, vi_tri=VT, field={}, field_tbkq=[],
                photo=PHOTO if i == 1 else None) for i, t in enumerate(TIMES, 1)]
HAS_KQ = bool(glob.glob(os.path.join(IN, "**", "KQ-*.pdf"), recursive=True))

CONFIG = dict(
    code6="151529", loai="nuoc thai", kind="nt",
    cert_date=None if HAS_KQ else date.today().strftime("%d/%m/%Y"),   # chưa KQTN -> ngày dựng (AGENTS mục 2)
    client_vn="Công ty Cổ phần Kiểm định Hiệu chuẩn Đo lường Khu vực 2",
    address_vn="Số 91 An Dương Vương, phường Nghĩa Lộ, tỉnh Quảng Ngãi",
    reg_date="25/11/2026", dates=["26/11/2026"], time_bckq="Ngày 26/11/2026 từ 15:50 đến 17:00",
    site_vn="Trạm quan trắc tự động - Nhà máy xử lý nước thải tập trung Khu Công nghệ cao, Thành phố Hồ Chí Minh",
    scope_vn="Lấy mẫu và giám định chất lượng nước thải",
    procedure="QUATEST 3 3030:2025, N2.TC.N.06",
    equip=[], executor="Huy",
    witness_vn="Cao Huy Toàn – đại diện đơn vị",
    req_date=None, send_date="26/11/2026",
    kqtn_map={f"MTTN26023237.0{i}": f"CNC-{i}" for i in range(1, 7)},
    field_devices={},
    bckq_notes=["- Ghi chú BBLM: mẫu CNC-1 được lấy lúc 15h55, mỗi mẫu cách nhau 10 phút; nước thải có cặn lơ lửng."],
    samples=[dict(kind="nt", ky_hieu="CNC-1 – CNC-6", kqtn_key="CNC", members=MEMBERS, member_times=True, member_widths=[6, 12, 7.5, 16] + [9.75] * 6,   # vừa "STT", "5220D:2023", "CNC-1" ở 13pt để "CNC-1" không gãy (07/12/2026)
                  photo_cm=7.5, field_tbkq=[],
                  params=[("Nhu cầu oxy hóa học (COD) quy về O₂", "mg/L", P)],
                  vi_tri=VT, time="15:55 – 16:45", chi_tieu="COD", equip=[])],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)

