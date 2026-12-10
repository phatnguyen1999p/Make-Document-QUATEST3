# -*- coding: utf-8 -*-
r"""
Q326D144115 — Công ty TNHH A First Vina — nước uống 1 mẫu (máy lọc nước, QCVN 06-1:2010/BYT), 1 chứng thư (mã trần,
tiếng Việt theo form) + BCKQ. CHƯA CÓ KQTN (MTTN26023159, dự kiến 14/12/2026) -> bản khung, kết quả PTN "………".

Nguồn (chép từ Z `Q326D144115 - First Vina - Nuoc uong` về Input\144115, chỉ đọc):
  - `0. BBLM.pdf` (1 trang scan): ngày 26/11/2026, PYC Q326D144115 ngày 10/11/2026; đơn vị Công ty TNHH A First Vina;
    địa chỉ = địa điểm "Đường số 2, khu công nghiệp Tam Phước, phường Tam Phước, Thành phố Đồng Nai"; "Lấy mẫu, giám định
    chất lượng nước uống"; 09:30 – 10:00; thiết bị "-"; QTGĐ 3030.2025, N2.TC.N.07; "Chỉ tiêu thực hiện: 21 chỉ tiêu hóa lý
    + 05 chỉ tiêu vi sinh (báo giá QONV26017299)"; 01 mẫu 144115-NU "Máy lọc nước Water Cooler 7", không ghi giờ lấy mẫu,
    không niêm phong. Đại diện đơn vị: Nguyễn Ngọc Hải; người thực hiện: Hoàng Minh.
  - `PYC-Q326D144115.N2.1.pdf` (MTTN26023159, nhận 25/11/2026, dự kiến trả 14/12/2026): 144115 - NU, 21 chỉ tiêu hóa lý +
    gói vi sinh QCVN 6-1:2010/BYT = đủ 26 dòng form.
  - Form người dùng ở gốc thư mục Z: `3. TBKQ.docx` (= chứng thư Q326D124254/1 Orro Home, 26 chỉ tiêu), `2. BCKQTD.docx`.
    Form có đủ bộ chỉ tiêu PYC -> làm theo form (AGENTS mục 13); form chỉ có bản tiếng Việt.
  - Ảnh `0. vi tri\20261126_092514.jpg`.
  - MST: không có trong giấy tờ của hồ sơ -> chưa đối chiếu MST (AGENTS mục 15).

Quyết định của người dùng: 01/12/2026 "chạy hồ sơ … mỗi hồ sơ đều có form sẵn, chạy hồ sơ cập nhật form cho từng hồ sơ".

Suy luận của AI (cần người dùng xác nhận):
  1. Chỉ dựng TBKQ tiếng Việt (form chỉ có bản VN; chưa thấy PYC giám định mục 15).
  2. Ngày gửi mẫu = ngày BBLM 26/11/2026 (chưa có biên bản gửi mẫu).
  3. Tên chỉ tiêu theo form, sửa lỗi gõ "Streptococci feacal" -> "faecal"; KQTN về thì ghi theo KQTN.

KQTN 08/12/2026: MTTN26023159 (26 chỉ tiêu, đủ bộ form; phiếu không ghi ngày -> tạm ngày kết thúc thử nghiệm 07/12/2026),
  chép từ Z `TBKQ\Edoc` về Inputd115\KQTN. Người dùng 08/12/2026: "chạy hồ sơ … 144115".

09/12/2026 người dùng: "bạn đã tự ý sửa form … chỉ cần giữ nguyên chỉ tiêu, điền mỗi kết quả và ghép hình thôi, làm đúng
  theo như form bên ngoài" -> TBKQ điền thẳng vào form bằng fill_144115.py (chạy SAU script này); script này chỉ còn dùng
  cho BCKQ (đổi tên chỉ tiêu KQTN về tên form — RENAME — để giới hạn / Đánh giá đúng form; trước đó 17 chỉ tiêu mất giới hạn).

Chạy:  python build_144115.py && python fill_144115.py --pdf
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, params_from_draft, limits_from_draft

IN = os.path.join(WORKSPACE, "Input", "144115")
FORM = os.path.join(IN, "3. TBKQ.docx")
QC06 = "QCVN 06-1:2010/BYT"
FIX = (("feacal", "faecal"), ("BrO3-", "BrO₃⁻"), ("ClO3-", "ClO₃⁻"), ("ClO₂-", "ClO₂⁻"), ("ClO2-", "ClO₂⁻"),
       ("NO3-", "NO₃⁻"), ("NO₂-", "NO₂⁻"), ("(Cl2)", "(Cl₂)"))


def fx(s):
    for a, b in FIX:
        s = s.replace(a, b)
    return s


PARAMS = [(fx(n), u, m) for n, u, m in params_from_draft(FORM)]
LIMITS = {fx(k): v for k, v in limits_from_draft(FORM).items()}
# Tên chỉ tiêu KQTN -> tên form (giới hạn, Đánh giá BCKQ theo form — người dùng 09/12/2026: "làm đúng theo như form")
from fill_144115 import KEY as _KEY   # noqa: E402
RENAME = [(kq, next(n for n, _u, _m in PARAMS if n.lower().startswith(fm) or fm in n.lower())) for fm, kq in _KEY]
SITE = "Đường số 2, khu công nghiệp Tam Phước, phường Tam Phước, Thành phố Đồng Nai"

CONFIG = dict(
    code6="144115", loai="nuoc uong", kind="nu", word="chỉ tiêu", chi_dinh=True,   # câu dẫn "được chỉ định bởi" như form
    client_vn="Công ty TNHH A First Vina", address_vn=SITE,
    reg_date="10/11/2026", dates=["26/11/2026"], time_bckq="Ngày 26/11/2026 từ 09:30 đến 10:00",
    site_vn=f"Công ty TNHH A First Vina, {SITE[0].lower() + SITE[1:]}",   # địa điểm nêu tên đơn vị (AGENTS mục 15)
    scope_vn="Lấy mẫu và giám định chất lượng nước uống",
    procedure="QUATEST 3 3030:2025, N2.TC.N.07",
    equip=[], executor="Minh",
    witness_vn="Nguyễn Ngọc Hải",
    req_date=None, send_date="26/11/2026",   # 08/12/2026: KQTN đủ -> ngày yêu cầu cấp = ngày KQTN (người dùng 26/11/2026)
    samples=[dict(kind="nu", ky_hieu="144115-NU", kqtn_key="NU", vi_tri="Máy lọc nước Water Cooler 7",
                  time="-", field={}, field_tbkq=[], equip=[], params=PARAMS, limits=LIMITS,
                  order=[p[0] for p in PARAMS], ct_form=True, rename=RENAME,
                  col_widths=[6, 35, 12, 22, 13, 12],   # nới cột tên chỉ tiêu (1 dòng) — [Page Blank] trang 3 (08/12/2026)
                  photo=os.path.join(IN, "0. vi tri", "20261126_092514.jpg"), photo_cm=7, split_merge_rows=[6],   # [Page Blank]: tách nhóm US EPA 200.8 hàng 3–8 (08/12/2026)
                  chi_tieu=f"21 chỉ tiêu hóa lý và 05 chỉ tiêu vi sinh nêu tại {QC06}, phụ lục II và phụ lục III",
                  standard_vn=f"{QC06} - Quy chuẩn kỹ thuật quốc gia đối với nước khoáng thiên nhiên và nước uống đóng chai",
                  limit_head="Giới hạn tối đa ^(1)",
                  limit_note=f"Mức giới hạn tối đa cho phép quy định tại phụ lục II và phụ lục III của {QC06}.",
                  eval_words=("Chỉ tiêu", "không đạt", "đạt"),
                  intro=f"So sánh kết quả thử nghiệm các chỉ tiêu của mẫu nước uống nêu trên so với mức quy định tương "
                        f"ứng tại {QC06}, phụ lục II và phụ lục III:")],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
