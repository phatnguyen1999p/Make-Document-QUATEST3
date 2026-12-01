# -*- coding: utf-8 -*-
r"""
Q326D138944 — Công ty TNHH Bosch Việt Nam — nước thải sau HTXL tại hố ga đấu nối KCN (NT1), 1 chứng thư (mã trần) +
BCKQ. CHƯA CÓ KQTN -> bản khung "………" tô vàng.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D138944 - Bosch - NT` về Input\138944, chỉ đọc):
  - `BBLLM.pdf` (2 trang, scan): BBLM ngày 11/11/2026, PYC Q326D138944 ngày 30/10/2026; địa chỉ = địa điểm "Khu công nghiệp
    Long Thành, xã An Phước, Thành phố Đồng Nai"; "Lấy mẫu và phân tích chất lượng nước thải"; 9h20 – 10h00; Hanna HI-98190
    (pH), HACH DR300 (clo), Hanna HI98192 (EC/TDS); QUATEST3 3030.2025; N2.TC.N.02; N2.TC.N.06; chỉ định: anh Lương Hiếu
    Trúc (người dùng xác nhận 18/11/2026) – FCM; NT1 "Nước thải sau HTXL tại hố ga đấu nối KCN"; đo nhanh 9h44: pH 7,622/7,610/7,617,
    clo dư 0,09×3 mg/L, TDS 426/430/429 mg/L, nhiệt độ 30,5/30,4/30,5 °C; GĐV Nguyễn Minh Quân.
  - `138944 - Biên bản hiện trường.xlsx` sheet "Phụ lục I": 30 chỉ tiêu (Cr³⁺, α, β, độ màu, Cr⁶⁺, F⁻, Cl⁻, BVTV P, PCB,
    COD, T-N, T-P, amoni, S²⁻, CN⁻, Coliform, dầu mỡ ĐTV, dầu mỡ khoáng, phenol, As, Pb, Hg, Cd, Cu, Zn, Ni, Mn, Fe,
    TSS, BOD5). Ảnh `Photo\image_01 … 12.jpg`.

Quyết định của người dùng (18/11/2026): người chỉ định "Lương Hiếu Trúc"; quy chuẩn chưa có -> Căn cứ "-", tô vàng.

Suy luận của AI (đã được người dùng xem 18/11/2026):
  1. (bỏ — người dùng xác nhận tên Lương Hiếu Trúc)
  2. Không có quy chuẩn / mức -> Căn cứ "-", không đánh giá. Clo dư 0,09 -> "< 0,1" (AGENTS 8C).
  3. pH, nhiệt độ, TDS = trung bình 3 lần (số từng lần ghi ở BCKQ). Ảnh vị trí hố ga: `image_10.jpg` (image_10 – 12 cùng cảnh).

Chạy:  python build_138944.py [--pdf]
"""
import argparse
import datetime
import os
from nuoc_common import run, WORKSPACE, PLACEHOLDER as P
from nt_params import params

IN = os.path.join(WORKSPACE, "Input", "138944")
NAMES = ["Crôm III (Cr³⁺)", "Tổng hoạt độ phóng xạ α", "Tổng hoạt độ phóng xạ β", "Độ màu", "Crôm VI (Cr⁶⁺)",
         "Florua (F⁻)", "Clorua (Cl⁻)", "Hóa chất BVTV phospho hữu cơ", "Polyclo biphenyl (PCB)", "COD", "Tổng nitơ",
         "Tổng phốt pho", "Amoni (NH₄⁺ tính theo N)", "Sulfua (S²⁻)", "Xyanua (CN⁻)", "Tổng Coliform",
         "Dầu mỡ động thực vật", "Tổng dầu mỡ khoáng", "Tổng phenol", "Asen (As)", "Chì (Pb)", "Thủy ngân (Hg)",
         "Cadimi (Cd)", "Đồng (Cu)", "Kẽm (Zn)", "Niken (Ni)", "Mangan (Mn)", "Sắt (Fe)",
         "Tổng chất rắn lơ lửng (TSS)", "BOD₅"]
F = "Đo tại hiện trường"
FIELD = [("pH", "-", F), ("Nhiệt độ", "°C", F), ("TDS", "mg/L", F), ("Clo dư", "mg/L", F)]
SITE = "Khu công nghiệp Long Thành, xã An Phước, Thành phố Đồng Nai"
# ---- người dùng 30/11/2026: "thêm cột so sánh theo như form tôi mới bổ sung … form là 68976" (Z gốc `68976 - TBKQ - vn.docx`):
# tên + thứ tự thông số, cột "Giới hạn tối đa (1)" (mức nước thải tại hố xả ra Sonadezi do Bosch cung cấp), ghi chú, Đánh giá ----
BOD = "Nhu cầu oxy sinh hoá (BOD₅) quy về O₂"
COD = "Nhu cầu oxy hóa học (COD) quy về O₂"
PCB = "Poly chlorinated biphenyls (PCBs)"
BVTV = "Hóa chất bảo vệ thực vật phospho hữu cơ"
RENAME = [("sinh hóa", BOD), ("oxy hóa học", COD), ("lơ lửng", "Chất rắn lơ lửng (TSS)"), ("tds", "Chất rắn hòa tan (TDS)"),
          ("độ màu", "Độ màu"), ("asen", "Asen"), ("thủy ngân", "Thủy ngân"), ("chì", "Chì"), ("cadmi", "Cadimi"),
          ("crom vi", "Crom (VI)"), ("crom iii", "Crom (III)"), ("đồng (cu)", "Đồng"), ("kẽm", "Kẽm"), ("niken", "Niken"),
          ("mangan", "Mangan"), ("sắt", "Sắt"), ("xyanua", "Xyanua"), ("phenol", "Phenol"),
          ("dầu mỡ khoáng", "Dầu mỡ khoáng"), ("dầu mỡ động", "Dầu mỡ động thực vật"), ("polychlorinated", PCB),
          ("phospho hữu cơ", BVTV), ("sunfua", "Sunfua"), ("florua", "Florua"), ("clorua", "Clorua"),
          ("amoni", "Amoni (tính theo Nitơ)"), ("nitơ tổng", "Tổng nitơ"), ("tổng phospho", "Tổng photpho"),
          ("coliform", "Coliform"), ("alpha", "Tổng hoạt độ phóng xạ α"), ("beta", "Tổng hoạt độ phóng xạ β")]
FORM = [("pH", "5,0 – 10"), ("Nhiệt độ", "-"), ("Độ màu", "100"), (BOD, "100"), (COD, "300"),
        ("Chất rắn lơ lửng (TSS)", "100"), ("Chất rắn hòa tan (TDS)", "-"), ("Asen", "0,041"), ("Thủy ngân", "0,004"),
        ("Chì", "0,081"), ("Cadimi", "0,041"), ("Crom (VI)", "0,041"), ("Crom (III)", "0,162"), ("Đồng", "1,62"),
        ("Kẽm", "1"), ("Niken", "0,162"), ("Mangan", "0,405"), ("Sắt", "0,81"), ("Xyanua", "0,057"), ("Phenol", "0,081"),
        ("Dầu mỡ khoáng", "20"), ("Dầu mỡ động thực vật", "-"), ("Clo dư", "0,81"), (PCB, "0,00243"), (BVTV, "0,243"),
        ("Sunfua", "2"), ("Florua", "4,05"), ("Clorua", "405"), ("Amoni (tính theo Nitơ)", "20"), ("Tổng nitơ", "40"),
        ("Tổng photpho", "10"), ("Coliform", "-"), ("Tổng hoạt độ phóng xạ α", "0,1"), ("Tổng hoạt độ phóng xạ β", "1")]
STD = ("Mức giới hạn đối với nước thải lấy tại hố xả ra Sonadezi cung cấp bởi đại diện Công ty TNHH Bosch Việt Nam")
WITNESS = "anh Lương Hiếu Trúc – FCM"

CONFIG = dict(
    code6="138944", loai="nuoc thai", kind="nt",
    cert_date="30/11/2026",   # người dùng sửa tay trên Z 30/11/2026 14:50 (KQTN MTTN26021650 ngày 26/11/2026)
    # 26/11/2026: KQTN ghi tên mẫu "Q326D106222 - NT" (mã hồ sơ Bosch cũ) cho cả .01 và .02; header phiếu đúng Q326D138944
    # -> .01 = NT1 (60 chỉ tiêu), .02 = mẫu QC (1 chỉ tiêu, 1 L) — suy luận, hỏi người dùng
    kqtn_map={"MTTN26021650.01": "NT1", "MTTN26021650.02": "QC"},
    client_vn="Công ty TNHH Bosch Việt Nam", address_vn=SITE,
    reg_date="30/10/2026", dates=["11/11/2026"], time_bckq="Ngày 11/11/2026 từ 09:20 đến 10:00",
    site_vn=f"Công ty TNHH Bosch Việt Nam - {SITE}",
    scope_vn="Lấy mẫu và giám định chất lượng nước thải",
    procedure="QUATEST 3 3030:2025, N2.TC.N.02, N2.TC.N.06",
    equip=["hanna_hi98190", "hach_dr300", "hanna_hi98192"], executor="Quân",
    witness_vn=WITNESS,
    no_highlight=True,              # người dùng bỏ tô vàng trên Z (26/11/2026 17:32) -> đưa vào script
    req_date="26/11/2026",          # người dùng 26/11/2026: "lấy ngày yêu cầu cấp là ngày KQTN" (không có PYC thử nghiệm)
    field_devices={"pH": "Hanna HI 98190", "Nhiệt độ": "Hanna HI 98190", "TDS": "Hanna HI 98192", "Clo dư": "Hach DR300"},
    bckq_notes=["- Số đo hiện trường ghi là trung bình 3 lần đo trên BBLM: pH 7,622/7,610/7,617; nhiệt độ 30,5/30,4/30,5 °C; "
                "TDS 426/430/429 mg/L; clo dư 0,09/0,09/0,09 mg/L (dưới 0,1 mg/L -> \"< 0,1\")."],
    samples=[dict(kind="nt", ky_hieu="NT1", kqtn_key="NT1", time="09:44",
                  vi_tri="Nước thải sau hệ thống xử lý nước thải tại hố ga đấu nối khu công nghiệp",
                  field={"pH": "7,62", "Nhiệt độ": "30,5", "TDS": "428", "Clo dư": "< 0,1"},
                  field_tbkq=["pH", "Nhiệt độ", "TDS", "Clo dư"],
                  equip=["hanna_hi98190", "hach_dr300", "hanna_hi98192"], params=FIELD + params(NAMES),
                  chi_tieu=None,                       # có KQTN -> ghi đủ từng thông số (AGENTS 8C)
                  rename=RENAME, order=[n for n, _l in FORM], limits=dict(FORM), standard_vn=STD,
                  limit_head="Giới hạn tối đa ^(1)", no_eval_line=False, all_ok_text=True,
                  col_widths=[6, 30, 9, 20, 19, 16],   # cột kết quả đủ "< 0,00005" 1 dòng (PCB) — bỏ trang trống
                  limit_note="Mức giới hạn đối với nước thải lấy tại hố xả ra Sonadezi được cung cấp bởi đại diện Công ty TNHH "
                             "Bosch Việt Nam.",
                  notes=[("●", "Các thông số được chứng nhận VIMCERTS 078.", "Parameters are accredited to VIMCERTS 078."),
                         ("(1)", "Mức giới hạn đối với nước thải lấy tại hố xả ra Sonadezi được cung cấp bởi đại diện Công ty "
                                 "TNHH Bosch Việt Nam.", ""),
                         ("(-)", "Không quy định.", ""),
                         ("(2)", "Giới hạn định lượng của phương pháp thử.", "")],
                  intro="So sánh kết quả thử nghiệm các thông số của mẫu nước thải nêu trên với mức giới hạn tương ứng do "
                        "Công ty TNHH Bosch Việt Nam cung cấp:",
                  photo=os.path.join(IN, "Photo", "image_10.jpg"))],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
