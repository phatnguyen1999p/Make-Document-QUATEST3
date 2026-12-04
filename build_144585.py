# -*- coding: utf-8 -*-
r"""
Q326D144585 — "CA KCN Tan Thanh" (tên thư mục Z; CHƯA CÓ PYC giám định) — 1 mẫu nước thải khách gửi đến Trung tâm (mẫu
gửi, không lấy mẫu hiện trường). Có KQTN MTTN26021834 ngày 25/11/2026.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D144585 - CA KCN Tan Thanh - nuoc thai` về Input\144585, chỉ đọc):
  - `PYC-Q326D144585.N2.1.pdf` (PYC thử nghiệm MTTN26021834, nhận 11/11/2026, dự kiến trả 20/11/2026): nơi gửi mẫu Phòng
    Nghiệp vụ 2, người liên hệ Nguyễn Khánh Toàn; tên mẫu "nước thải", 1 mẫu, 17 chỉ tiêu.
  - `Q326D144585 - TBKQ\Edoc\KQ-Q326D144585-MTTN26021834.pdf` (25/11/2026): "nước thải", lỏng, bình nhựa 2 L x 02, nhận
    mẫu 11/11/2026, thử nghiệm 11/11 – 25/11/2026; Fe 8,86; TSS 12,7; tổng Cr 0,02; COD < 10 (LOQ); pH 7,1; Coliforms
    < 1,8; còn lại KPH.
  - `photo\*.jpg` (11/11/2026 17:29 – 17:30): 2 bình nhựa mẫu màu vàng nhạt, nắp niêm phong giấy có chữ ký + dấu đỏ.
  - `2. TBKQ - 146177.docx`, `2.  BCKQDG - Q326D146177.docx`: khung của hồ sơ KHÁC (Q326D146177 — Quang Tiến Phát),
    chỉ tham khảo khuôn mẫu gửi, không lấy dữ liệu.
  - KHÔNG có PYC giám định, BBLM, phiếu kiểm soát công việc -> không có tên / địa chỉ / MST khách, ngày PYC, người gửi mẫu,
    người thực hiện, quy chuẩn. Chưa đối chiếu MST.

Quyết định của người dùng (26/11/2026): "tạm thời không có file PYC, cứ làm hồ sơ trước, phần nào thiếu thì để trống tô
vàng, sẽ update sau".

Người dùng 27/11/2026: "địa chỉ: đường số 14, KCN Phú Mỹ 1, phường Phú Mỹ, TP. Hồ Chí Minh. QCVN40, tên: Đồn Công an KCN
Tân Thành"; chọn "Cột B, Kq = Kf = 1" -> mức C cột B QCVN 40:2011/BTNMT (dầu mỡ động thực vật, tổng crom: QCVN 40 không
quy định -> "-"). Tên / địa chỉ mở rộng viết tắt (AGENTS 15).

Suy luận của AI (cần người dùng xác nhận):
  1. Tên mẫu theo khai báo "Nước thải" (theo KQTN / PYC thử nghiệm); nội dung yêu cầu "Giám định mẫu nước thải" (theo tên
     thư mục Z) — tô vàng.
  2. Mô tả tình trạng mẫu theo ảnh + KQTN — tô vàng.
  3. Ngày nhận mẫu = ngày gửi mẫu = thời gian giám định = 11/11/2026 (ngày nhận mẫu trên KQTN, ảnh chụp cùng ngày);
     ngày yêu cầu cấp KQTN = 20/11/2026 (ngày dự kiến trả trên PYC thử nghiệm).
  4. Không có quy chuẩn -> Căn cứ "-", không đánh giá; quy trình chỉ `QUATEST 3 3030:2025` (mẫu gửi); thiết bị "-".
  5. Người thực hiện chưa biết -> GĐV ký mặc định Nguyễn Xuân Nam (AGENTS 13); BCKQ người thực hiện "………".

Chạy:  python build_144585.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, PLACEHOLDER as P

IN = os.path.join(WORKSPACE, "Input", "144585")
TEN_MAU = "Nước thải"
MO_TA = ("Chất lỏng màu vàng nhạt, hơi đục, được chứa trong 02 bình nhựa 2 lít; nắp bình được niêm phong bằng giấy có chữ "
         "ký và đóng dấu.")
SCOPE = "Giám định mẫu nước thải"

LIM_B = {  # QCVN 40:2011/BTNMT bảng 1 cột B, Kq = Kf = 1 (người dùng 27/11/2026) — theo tên chỉ tiêu trên KQTN
    "Độ pH": "5,5 – 9", "Coliforms": "5 000", "Hàm lượng cadmi (Cd)": "0,1", "Hàm lượng chì (Pb)": "0,5",
    "Hàm lượng dầu mỡ khoáng (hydrocacbon)": "10", "Hàm lượng dầu mỡ động thực vật": "-", "Hàm lượng kẽm (Zn)": "3",
    "Hàm lượng niken (Ni)": "0,5", "Hàm lượng sunfua (S²⁻)": "0,5", "Hàm lượng sắt (Fe)": "5",
    "Hàm lượng tổng chất rắn lơ lửng (TSS)": "100", "Hàm lượng tổng crom (Cr)": "-", "Hàm lượng xyanua tổng (CN⁻)": "0,1",
    "Hàm lượng đồng (Cu)": "2", "Nhu cầu oxy hóa học (COD)": "150", "Nhu cầu oxy sinh hóa sau 5 ngày (BOD₅)": "50",
    "Độ màu": "150"}

CONFIG = dict(
    code6="144585", loai="nuoc thai", kind="nt", gui_mau=True, word="thông số",
    client_vn="Đồn Công an Khu công nghiệp Tân Thành",          # người dùng 27/11/2026
    address_vn="Đường số 14, Khu công nghiệp Phú Mỹ 1, phường Phú Mỹ, Thành phố Hồ Chí Minh",
    cert_date=None,                                  # có KQTN -> ngày KQTN 25/11/2026 (AGENTS mục 2)
    reg_date=P, dates=["11/11/2026"], time_bckq="Ngày 11/11/2026",
    site_vn="Trung tâm Kỹ thuật Tiêu chuẩn Đo lường Chất lượng 3, 49 Pasteur, phường Sài Gòn, Thành phố Hồ Chí Minh",
    scope_vn=SCOPE, procedure="QUATEST 3 3030:2025",
    equip=[], executor=P, witness_vn="-",
    ngay_nhan_mau="11/11/2026", nguoi_gui=P,
    req_date="20/11/2026", send_date="11/11/2026",
    highlight=[P, MO_TA, SCOPE],                    # "Nước thải" không tô chung (trúng dòng KQTN BCKQ)
    samples=[dict(kind="nt", gui_mau=True, cert_no=1, ky_hieu=TEN_MAU, kqtn_key="nước thải", ten_mau=TEN_MAU,
                  mo_ta=MO_TA, chi_tieu=None, field={}, equip=[], time="-", vi_tri=TEN_MAU,
                  photo=os.path.join(IN, "photo", "20261111_172919240.jpg"),
                  standard_vn="QCVN 40:2011/BTNMT - Quy chuẩn kỹ thuật quốc gia về nước thải công nghiệp",
                  limits=LIM_B, limit_head="QCVN 40:2011/BTNMT cột B ^(1)",
                  limit_note="Giá trị tối đa cho phép theo QCVN 40:2011/BTNMT, cột B (Kq = 1; Kf = 1).",
                  intro="So sánh kết quả thử nghiệm các thông số của mẫu nước thải nêu trên với giá trị tối đa cho phép "
                        "tương ứng tại QCVN 40:2011/BTNMT, cột B:")],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
