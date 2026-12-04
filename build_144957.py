# -*- coding: utf-8 -*-
r"""
Q326D144957 — Công ty TNHH Kỹ thuật Dịch vụ và Phát triển Môi trường Trung Thành — nước thải 1 mẫu tại Nhà máy Jungwoo
Vina (KCN Dệt May Nhơn Trạch), 1 chứng thư (mã trần) Việt - Anh theo form + BCKQ. CHƯA CÓ KQTN (MTTN26023502, dự kiến
14/12/2026) -> bản khung, kết quả PTN "………".

Nguồn (chép từ Z `0.VIMCERTS078\Q326D144957 - Trung Thanh- nuoc thai` về Input\144957, chỉ đọc):
  - `0. BBLM.pdf` (4 trang scan): ngày 30/11/2026, PYC Q326D144957 ngày 29/11/2026; đơn vị Công ty TNHH Kỹ thuật Dịch vụ
    và Phát triển Môi trường Trung Thành, M2-12 tòa nhà Golden King, số 15 Nguyễn Lương Bằng, phường Tân Mỹ, Thành phố Hồ
    Chí Minh; "Lấy mẫu, giám định chất lượng nước thải"; địa điểm Nhà máy Jungwoo Vina, khu công nghiệp Dệt May Nhơn
    Trạch, phường Nhơn Trạch, Thành phố Đồng Nai; 11:30 – 12:00; Máy đo Clo HACH DR300, Seven2Go S2 Mettler Toledo;
    QUATEST3 3030:2025, N2.TC.N.06; theo yêu cầu tại QONV26017477; 01 mẫu 144957-NT "Điểm đấu nối nước thải Công ty TNHH
    Jungwoo Vina", không niêm phong. Đo hiện trường 11:50: pH 7,86 / 7,88 / 7,88; nhiệt độ 35,3 / 35,3 / 35,2 °C; clo dư
    0,25 / 0,26 / 0,24 mg/L. Đại diện: (chữ ký) Huỳnh … và "đại diện cơ sở" Nguyễn Huy Hoàng; người thực hiện: Hoàng Minh.
    Phụ lục I: 30 chỉ tiêu PTN (BOD5, COD, TSS, amoni, T-N, T-P, coliform, độ màu, As, Hg, Pb, Cd, Cr6+, Cr3+, Cu, Zn, Ni,
    Mn, Fe, CN-, dầu mỡ khoáng, S2-, F-, Cl-, BVTV clo, BVTV phospho, PCB, α, β, tổng phenol).
  - `PYC-Q326D144957.N2.1.pdf` (MTTN26023502, nhận 29/11/2026, dự kiến trả 14/12/2026): 144957 - NT.
  - `144957 - Biên bản hiện trường.xlsx`: bản BBLM đánh máy để trống, không dùng.
  - Form người dùng ở gốc thư mục Z: `3. TBKQ - viet.docx`, `3. TBKQ - en.docx` (= chứng thư Q326D141124 Kỷ Nguyên / LEGO,
    33 thông số, mức cột B QCVN 40:2011/BTNMT), `2. BCKQ.docx`. 30 chỉ tiêu PTN + pH, nhiệt độ, clo dư = đủ 33 dòng form
    -> làm theo form (AGENTS mục 13).
  - Ảnh `0. vi tri\NT.jpg`.
  - MST: không có trong giấy tờ của hồ sơ -> chưa đối chiếu MST (AGENTS mục 15).

Quyết định của người dùng: 01/12/2026 "chạy hồ sơ … mỗi hồ sơ đều có form sẵn, chạy hồ sơ cập nhật form cho từng hồ sơ";
  01/12/2026 mức theo form cột B QCVN 40:2011/BTNMT: "Giữ cột B" (bỏ tô vàng mức, căn cứ).

Suy luận của AI (cần người dùng xác nhận):
  1. (Đã chốt 01/12/2026) Mức cột B QCVN 40:2011/BTNMT theo form.
  2. Đo hiện trường lấy trung bình 3 lần: pH 7,87; nhiệt độ 35,3 °C; clo dư 0,25 mg/L.
  3. Chứng thư Việt - Anh theo form; tên EN khách do AI dịch.
  4. Ngày gửi mẫu = ngày BBLM 30/11/2026 (chưa có biên bản gửi mẫu).

Chạy:  python build_144957.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, params_from_draft, limits_from_draft
from form_names_en import names_en_from_forms

IN = os.path.join(WORKSPACE, "Input", "144957")
FORM = os.path.join(IN, "3. TBKQ - viet.docx")
FORM_EN = os.path.join(IN, "3. TBKQ - en.docx")
QC40 = "QCVN 40:2011/BTNMT"
FIX_EN = (("Sulfur", "Sulfide"), ("Residual chloride", "Residual chlorine"), ("CN‾", "CN⁻"))


def fx_en(s):
    for a, b in FIX_EN:
        s = s.replace(a, b)
    return s.strip()


NAMES_EN = {k: fx_en(v) for k, v in names_en_from_forms(FORM, FORM_EN).items()}
SITE = "Nhà máy Jungwoo Vina, khu công nghiệp Dệt May Nhơn Trạch, phường Nhơn Trạch, Thành phố Đồng Nai"
SITE_EN = "Jungwoo Vina factory, Nhon Trach Textile and Garment industrial park, Nhon Trach ward, Dong Nai City"

CONFIG = dict(
    code6="144957", loai="nuoc thai", kind="nt",
    en=True, names_en=NAMES_EN,
    client_vn="Công ty TNHH Kỹ thuật Dịch vụ và Phát triển Môi trường Trung Thành",
    client_en="Trung Thanh Environmental Development and Technical Service Company Limited",
    address_vn="M2-12 tòa nhà Golden King, số 15 Nguyễn Lương Bằng, phường Tân Mỹ, Thành phố Hồ Chí Minh",
    address_en="M2-12 Golden King building, No. 15 Nguyen Luong Bang street, Tan My ward, Ho Chi Minh City",
    reg_date="29/11/2026", dates=["30/11/2026"], time_bckq="Ngày 30/11/2026 từ 11:30 đến 12:00",
    site_vn=SITE, site_en=SITE_EN,
    scope_vn="Lấy mẫu và giám định chất lượng nước thải", scope_en="Sampling and quality inspection of wastewater",
    procedure="QUATEST 3 3030:2025, N2.TC.N.06",
    equip=["mettler_s2", "hach_dr300"], executor="Minh",
    witness_vn="Nguyễn Huy Hoàng – đại diện cơ sở",
    req_date="14/12/2026", send_date="30/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2", "Clo dư": "Hach DR300"},
    samples=[dict(kind="nt", ky_hieu="144957-NT", kqtn_key="NT", time="11:50", equip=["mettler_s2", "hach_dr300"],
                  vi_tri="Điểm đấu nối nước thải Công ty TNHH Jungwoo Vina",
                  vi_tri_en="Wastewater connection point of Jungwoo Vina Company Limited",
                  chi_tieu="",                       # form ghi đủ từng thông số -> danh sách theo bảng kết quả
                  params=params_from_draft(FORM), limits=limits_from_draft(FORM), hl_limits=False,   # người dùng 01/12/2026 "Giữ cột B"
                  standard_vn=f"{QC40} - Quy chuẩn kỹ thuật quốc gia về nước thải công nghiệp",
                  standard_en=f"{QC40} - National technical regulation on industrial wastewater",
                  limit_head="Giá trị tối đa cho phép ^(1)", limit_head_en="Maximum limit ^(1)",
                  limit_note=f"Giá trị tối đa tham chiếu tại cột B, {QC40}.",
                  limit_note_en=f"Maximum value referenced in column B, {QC40}.",
                  intro=f"So sánh kết quả thử nghiệm các thông số của mẫu nước thải nêu trên với giá trị tối đa tham chiếu "
                        f"tại cột B, {QC40}:",
                  intro_en=f"Comparing the test result of parameters of wastewater sample mentioned above with the "
                           f"maximum value referenced in column B, {QC40}:",
                  field={"pH": "7,87", "Nhiệt độ": "35,3", "Clo dư": "0,25"},
                  photo=os.path.join(IN, "0. vi tri", "NT.jpg"))],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
