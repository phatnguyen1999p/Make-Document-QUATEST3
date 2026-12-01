# -*- coding: utf-8 -*-
r"""
Q326D152054 — Công ty Cổ phần Đầu tư Xây dựng & Thương mại Phú Điền — nước thải đầu ra Nhà máy xử lý nước thải Bình Hưng
(1 mẫu, mã trần, TBKQ VN). CHƯA CÓ KQTN (MTTN26023323, dự kiến 15/12/2026) -> bản khung, kết quả PTN "………" tô vàng.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D152054 - Phú Điền - Nước thải - 1 mẫu Bình Hưng` về Input\152054, chỉ đọc):
  - `0. BBLM - 152054.pdf` (2 trang scan): BBLM ngày 30/11/2026, PYC Q326D152054 ngày 26/11/2026; "Lấy mẫu, giám định chất
    lượng nước thải theo hợp đồng số 12/KT3-DL26"; địa điểm Nhà máy xử lý nước thải Bình Hưng, ấp 37, xã Bình Hưng;
    13:25 – 14:10; Máy đo Clo dư DR900 + Mettler Seven2Go S2; QTGĐ 3030.2025, N2.TC.N.06, N2.TC.B.01; chỉ định: anh Võ Trung
    Trực – nhân viên vận hành; 01 mẫu "Nước thải đầu ra Nhà máy Bình Hưng" 152054 – BH lúc 13:50, pH 6,87 / 31,5 °C, clo dư
    0,55 mg/L; "Trời nắng, nước trong, không màu, ít cặn lơ lửng". Người thực hiện: Hồ Nguyễn Huy.
  - `0. PYC-Q326D152054.N2.1.pdf` (PYC thử nghiệm MTTN26023323, nhận 26/11/2026, dự kiến trả 15/12/2026): mẫu .01 tên
    "122373 - N1" (30 chỉ tiêu PTN), .02 "152054 - QC" (COD).
  - Form người dùng ở gốc thư mục Z: `3. TBKQ - 152054.docx` (= chứng thư 122373/1 tháng 10, 33 chất ô nhiễm theo GPMT 3336)
    và `2. BCKQ - 152054.docx`. YCTN 30 chỉ tiêu + 3 đo hiện trường = đủ 33 dòng form -> làm theo form (AGENTS mục 13).
  - MST 0302801990: EXACT_MATCH tên + địa chỉ (01/12/2026).
  - Ảnh `Q326D152054 - Photo\0. vi tri\Vị trí lấy mẫu.jpg`.

Quyết định của người dùng: 01/12/2026 "Dựng khung 3 hồ sơ mới" (137040, 148336, 152054) khi chưa có KQTN.
  01/12/2026: PYC thử nghiệm tên mẫu "122373 - N1" = mẫu 152054-BH ("oke").

Suy luận của AI (cần người dùng xác nhận):
  1. Khung bảng kết quả, mức theo form (giống 139584/1 đã duyệt); mức thêm như 139584 (chất hoạt động bề mặt 10, độ màu
     121,5, phóng xạ alpha 0,1, beta 1,0 — form có nhưng ô mức đọc không ra).
  3. Ngày gửi mẫu = ngày BBLM 30/11/2026 (chưa có biên bản gửi mẫu); ngày yêu cầu cấp = dự kiến trả 15/12/2026.
  4. Quy trình chỉ N2.TC.N.06 (không lấy bùn thải dù BBLM ghi thêm N2.TC.B.01).

Chạy:  python build_152054.py [--pdf]
"""
import argparse
import glob
import os
from datetime import date
from nuoc_common import run, WORKSPACE, params_from_draft, limits_from_draft

IN = os.path.join(WORKSPACE, "Input", "152054")
FORM = os.path.join(IN, "3. TBKQ - 152054.docx")
HCM = "Thành phố Hồ Chí Minh"
BH = f"Nhà máy xử lý nước thải Bình Hưng, ấp 37, xã Bình Hưng, {HCM}"
GPMT = "phụ lục kèm theo Giấy phép môi trường (Cấp điều chỉnh lần 1) số 3336/GPMT-SNNMT-CCBVMT ngày 15/05/2026"
HAS_KQ = bool(glob.glob(os.path.join(IN, "**", "KQ-*.pdf"), recursive=True))
LIM_EXTRA = {"Hàm lượng chất hoạt động bề mặt anion": "10", "Độ màu": "121,5",
             "Hoạt độ phóng xạ alpha tổng": "0,1", "Hoạt độ phóng xạ beta tổng": "1,0"}   # như build_139584 (122373/1)

CONFIG = dict(
    code6="152054", loai="nuoc thai", kind="nt",
    client_vn="Công ty Cổ phần Đầu tư Xây dựng & Thương mại Phú Điền",
    address_vn=f"Số 31 Tân Canh, phường Tân Sơn Hòa, {HCM}",
    cert_date=None if HAS_KQ else date.today().strftime("%d/%m/%Y"),   # chưa KQTN -> ngày dựng (AGENTS mục 2)
    reg_date="26/11/2026", dates=["30/11/2026"], time_bckq="Ngày 30/11/2026 từ 13:25 đến 14:10",
    site_vn=BH, scope_vn="Lấy mẫu và giám định chất lượng nước thải",
    procedure="QUATEST 3 3030:2025, N2.TC.N.06",
    equip=["mettler_s2", "hach_dr900"], executor="Huy",
    witness_vn="anh Võ Trung Trực – nhân viên vận hành Nhà máy xử lý nước thải Bình Hưng",
    req_date="15/12/2026", send_date="30/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2", "Clo dư": "Hach DR900"},
    samples=[
        dict(ky_hieu="152054-BH", kqtn_key="N1", time="13:50", site_vn=BH, equip=["mettler_s2", "hach_dr900"],
             vi_tri="Điểm nước thải đầu ra tại nhà máy Bình Hưng",
             chi_tieu="",          # ghi đủ từng chất theo bảng kết quả (AGENTS 8C)
             params=params_from_draft(FORM), limits=dict(limits_from_draft(FORM), **LIM_EXTRA), hl_limits=False,
             standard_vn=GPMT[0].upper() + GPMT[1:],
             limit_head="Giới hạn cho phép ^(1)",
             limit_note=f"Giá trị giới hạn tối đa cho phép của các chất ô nhiễm quy định tại {GPMT}.",
             intro=f"So sánh kết quả thử nghiệm các chất ô nhiễm của mẫu nước thải nêu trên với mức quy định tương ứng "
                   f"tại {GPMT}:", eval_words=("Chất ô nhiễm", "không đạt", "đạt"),
             field={"pH": "6,87", "Nhiệt độ": "31,5", "Clo dư": "0,55"},
             photo=os.path.join(IN, "Q326D152054 - Photo", "0. vi tri", "Vị trí lấy mẫu.jpg")),
    ],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
