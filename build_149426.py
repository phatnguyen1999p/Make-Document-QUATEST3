# -*- coding: utf-8 -*-
r"""
Q326D149426 — Công ty TNHH Gene Solutions Lab — nước thải y tế 1 mẫu (QCVN 28:2010/BTNMT cột B, K = 1,2), 1 chứng thư
(mã trần) + BCKQ. CHƯA CÓ KQTN (MTTN26023040, dự kiến 12/12/2026) -> bản khung, kết quả + phương pháp PTN "………".
Thay bản draft 20/11/2026 (`build_1494xx.py`, khung 096779 Becamex) — nay đã có BBLM, PYC, ảnh và form mới.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D149426 - Gene Solutions Lab - nước thải` về Input\149426, chỉ đọc):
  - `0. BBLM.pdf` (4 trang scan): ngày 25/11/2026, PYC Q326D149426 ngày 20/11/2026; Công ty TNHH Gene Solutions Lab,
    Tầng 3, phòng 301, tòa nhà WMC, số 102 A-B-C Cống Quỳnh, phường Bến Thành, Thành phố Hồ Chí Minh; "Lấy mẫu và giám định
    chất lượng nước thải"; địa điểm "Cơ sở xét nghiệm, 110 Nguyễn Chí Thanh, phường Vườn Lài, Thành phố Hồ Chí Minh";
    09:15 – 09:30; thiết bị "-"; QUATEST3 3030:2025, N2.TC.N.06; theo hợp đồng QONV26017001; 01 mẫu 149426-NT "Vòi nước
    thải đầu ra của HTXL", không ghi giờ, không niêm phong, không đo hiện trường. Đại diện: Nguyễn Thành Luân; người thực
    hiện: Hoàng Minh.
  - `PYC-Q326D149426.N2.1.pdf` (MTTN26023040, nhận 23/11/2026, dự kiến trả 12/12/2026): 149426 - NT (pH, BOD5, COD, TSS,
    sunfua, amoni, nitrat, phosphat, dầu mỡ động thực vật, gói vi sinh QCVN 28:2010/BTNMT), QC (TSS).
  - Form người dùng ở gốc thư mục Z: `3. TBKQ.docx` (13 thông số, mức QCVN 28:2010/BTNMT cột B, K = 1,2 "Thông tin được cung
    cấp bởi đại diện Công ty TNHH Gene Solutions Lab"), `2. BCKQ.docx`. Đủ bộ chỉ tiêu PYC -> làm theo form (AGENTS mục 13).
  - Ảnh `0. vi tri\NT.jpg`. `chi tieu thu nghiem trong chai.xlsx` (của hồ sơ 096779) không dùng.
  - MST 0315977568 (người dùng 09/12/2026): tax_helper EXACT_MATCH — CÔNG TY TNHH GENE SOLUTIONS LAB, Tầng 3, phòng 301,
    Tòa nhà WMC, số 102 A-B-C Cống Quỳnh, Phường Bến Thành, TP Hồ Chí Minh; NNT đang hoạt động.
  - KQTN `TBKQ\Edoc\KQ-Q326D149426-MTTN26023040.01.pdf` (NT), `.02` (QC) — chép từ Z 09/12/2026.

Quyết định của người dùng: 20/11/2026 tên khách "CÔNG TY TNHH GENE SOLUTIONS LAB"; 01/12/2026 "chạy hồ sơ … mỗi hồ sơ đều có
form sẵn, chạy hồ sơ cập nhật form cho từng hồ sơ"; 09/12/2026: MST 0315977568; "thêm 'của Công ty…' nếu BBLM có" —
BBLM mục 5 ghi "Cơ sở xét nghiệm, 110 Nguyễn Chí Thanh, …" (không có) -> địa điểm theo nguyên văn BBLM; ngày yêu cầu cấp
KQTN = ngày trả kết quả trên KQTN (AGENTS mục 13); form BM201.06, PDF tên DocHub.

Suy luận của AI (cần người dùng xác nhận):
  2. pH đo tại PTN (PYC có "Độ pH", BBLM không đo hiện trường).
  3. Ngày gửi mẫu = ngày BBLM 25/11/2026 (chưa có biên bản gửi mẫu).

Chạy:  python build_149426.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, params_from_draft, limits_from_draft

HCM = "Thành phố Hồ Chí Minh"
QC28 = "QCVN 28:2010/BTNMT"


# Tên / thứ tự theo form `3. TBKQ.docx` (AGENTS mục 13 — giữ tên form, chỉ điền Kết quả + Phương pháp theo KQTN);
# khóa = chuỗi con (chữ thường) của tên trên phiếu KQTN MTTN26023040.
RENAME = [("pH", "pH"), ("bod", "Nhu cầu oxy sinh hoá (BOD₅) quy về O₂"), ("cod", "Nhu cầu oxy hóa học (COD) quy về O₂"),
          ("tss", "Tổng chất rắn lơ lửng (TSS)"), ("sunfua", "Sunfua (tính theo H2S)"), ("amoni", "Amoni (tính theo N)"),
          ("nitrat", "Nitrat (tính theo N)"), ("phosphat", "Phosphat (tính theo P)"),
          ("dầu mỡ động thực vật", "Dầu mỡ động thực vật"), ("coliform", "Tổng coliforms"),
          ("salmonella", "Salmonella"), ("shigella", "Shigella"), ("vibrio", "Vibrio cholerae")]
RENAME = [(("độ ph" if k == "pH" else k), n) for k, n in RENAME]


def config(code6, client, address, site, reg_date, date_, t0, t1, req_date, witness, hl_note=False):
    inp = os.path.join(WORKSPACE, "Input", code6)
    form = os.path.join(inp, "3. TBKQ.docx")
    note = (f"Giới hạn tối đa tham chiếu được tính toán theo {QC28}; cột B; hệ số K = 1,2. (Thông tin được cung cấp bởi "
            f"đại diện {client})")
    return dict(
        code6=code6, loai="nuoc thai", kind="nt", chi_dinh=True,   # câu dẫn "được chỉ định bởi" như form
        client_vn=client, address_vn=address,
        reg_date=reg_date, dates=[date_], time_bckq=f"Ngày {date_} từ {t0} đến {t1}",
        site_vn=site, scope_vn="Lấy mẫu và giám định chất lượng nước thải",
        procedure="QUATEST 3 3030:2025, N2.TC.N.06",
        equip=[], executor="Minh", witness_vn=witness,
        req_date=req_date, send_date=date_,
        highlight=[note] if hl_note else [],
        samples=[dict(kind="nt", ky_hieu=f"{code6}-NT", kqtn_key="NT", time="-", equip=[], field={}, field_tbkq=[],
                      vi_tri="Vòi nước thải đầu ra của hệ thống xử lý nước thải", chi_tieu="",
                      params=params_from_draft(form), limits=limits_from_draft(form),
                      rename=RENAME, order=[n for _, n in RENAME], kph_text="Không phát hiện",
                      standard_vn=f"{QC28} - Quy chuẩn kỹ thuật quốc gia về nước thải y tế",
                      limit_head="Giá trị tối đa ^(1)", limit_note=note,
                      intro=f"So sánh kết quả thử nghiệm các thông số của mẫu nước thải nêu trên với giá trị tối đa tham "
                            f"chiếu được tính toán theo {QC28}, cột B, hệ số K = 1,2:",
                      photo=os.path.join(inp, "0. vi tri", "NT.jpg"))],
    )


CONFIG = config("149426", "Công ty TNHH Gene Solutions Lab",
                f"Tầng 3, phòng 301, tòa nhà WMC, số 102 A-B-C Cống Quỳnh, phường Bến Thành, {HCM}",
                f"Cơ sở xét nghiệm, 110 Nguyễn Chí Thanh, phường Vườn Lài, {HCM}",
                "20/11/2026", "25/11/2026", "09:15", "09:30", "kqtn", "Nguyễn Thành Luân")

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
