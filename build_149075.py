# -*- coding: utf-8 -*-
r"""
Q326D149075 — Công ty TNHH Topband Smart Đồng Nai (Việt Nam) — nước thải 2 mẫu NT1, NT2 trong 1 chứng thư (mã trần,
bảng kết quả 2 cột NT1 | NT2 như form, không có mức) + BCKQ. CHƯA CÓ KQTN (MTTN26023503, dự kiến 14/12/2026) -> khung.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D149075 - Topband Smart- nuoc thai` về Input\149075, chỉ đọc):
  - `0. BBLM.pdf` (4 trang scan): ngày 30/11/2026, PYC Q326D149075 ngày 19/11/2026; đơn vị = địa điểm: Lô D, khu công
    nghiệp Lộc An - Bình Sơn, phường Long Thành, Thành phố Đồng Nai; "Lấy mẫu, giám định chất lượng nước thải"; 09:00 –
    10:00; Seven2Go S2 Mettler Toledo; QUATEST3 3030:2025, N2.TC.N.06; theo QONV26017775; NT1 "Bể thu nước thải đầu ra 1 -
    không châm Javen", NT2 "Bể thu nước thải đầu ra 1 - có châm Javen" (viết tay), không niêm phong. pH NT1 09:55 6,29 /
    6,23 / 6,24; NT2 10:20 5,28 / 5,22 / 5,23. Đại diện: Ngô (?) Thị Chi Diễm (chữ viết tay chưa chắc); người thực hiện:
    Hoàng Minh. Phụ lục I: 17 chỉ tiêu (BOD5, COD, TSS, độ màu, Pb, Cr6+, Cu, Zn, Ni, Fe, CN-, dầu mỡ khoáng, F-, amoni,
    T-N, T-P, PCB).
  - `PYC-Q326D149075.N2.1.pdf` (MTTN26023503, nhận 29/11/2026, dự kiến trả 14/12/2026): NT1, NT2 (17 chỉ tiêu), QC (TSS).
  - Form người dùng ở gốc thư mục Z: `3. TBKQ.docx` (= chứng thư Q326D134314 KHCN Việt Nam, 2 mẫu NT1 | NT2, 18 thông số,
    không có mức), `2. BCKQ.docx`. 17 chỉ tiêu PTN + pH = đủ 18 dòng form -> làm theo form (AGENTS mục 13).
  - Ảnh `0. vi tri\NT1.jpg`, `NT2.jpg`.
  - MST 3603699009 (người dùng 09/12/2026): tax_helper EXACT_MATCH — CÔNG TY TNHH TOPBAND SMART ĐỒNG NAI (VIỆT NAM),
    Lô D, KCN Lộc An - Bình Sơn, Phường Long Thành, TP Đồng Nai; đang hoạt động.

Quyết định của người dùng: 01/12/2026 "chạy hồ sơ … mỗi hồ sơ đều có form sẵn, chạy hồ sơ cập nhật form cho từng hồ sơ"; 09/12/2026: ghi "không châm Javen" / "có châm Javen" theo BBLM; MST
3603699009; ngày yêu cầu cấp KQTN = ngày trả kết quả trên KQTN (chưa có -> trống); form BM201.06, PDF tên DocHub.

Suy luận của AI (cần người dùng xác nhận):
  1. (đã chốt 09/12/2026) Tên vị trí theo BBLM: NT1 "… - không châm Javen", NT2 "… - có châm Javen".
  2. pH = trung bình 3 lần: NT1 6,25; NT2 5,24.
  3. Không có mức (như form) -> bảng 5 cột, Căn cứ "-", không Đánh giá.
  4. Ngày gửi mẫu = ngày BBLM 30/11/2026 (chưa có biên bản gửi mẫu).

Chạy:  python build_149075.py [--pdf]
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, params_from_draft

IN = os.path.join(WORKSPACE, "Input", "149075")
FORM = os.path.join(IN, "3. TBKQ.docx")
SITE = "Lô D, khu công nghiệp Lộc An - Bình Sơn, phường Long Thành, Thành phố Đồng Nai"
MEMBERS = [dict(ky_hieu="149075-NT1", kqtn_key="NT1", time="09:55", field={"pH": "6,25"}, field_tbkq=["pH"],
                vi_tri="Bể thu nước thải đầu ra 1 - không châm Javen", photo=os.path.join(IN, "0. vi tri", "NT1.jpg")),
           dict(ky_hieu="149075-NT2", kqtn_key="NT2", time="10:20", field={"pH": "5,24"}, field_tbkq=["pH"],
                vi_tri="Bể thu nước thải đầu ra 1 - có châm Javen", photo=os.path.join(IN, "0. vi tri", "NT2.jpg"))]

CONFIG = dict(
    code6="149075", loai="nuoc thai", kind="nt", chi_dinh=True,   # câu dẫn "được chỉ định bởi" như form
    client_vn="Công ty TNHH Topband Smart Đồng Nai (Việt Nam)", address_vn=SITE,
    reg_date="19/11/2026", dates=["30/11/2026"], time_bckq="Ngày 30/11/2026 từ 09:00 đến 10:00",
    site_vn=f"Công ty TNHH Topband Smart Đồng Nai (Việt Nam), {SITE[0].lower() + SITE[1:]}",   # nêu tên đơn vị (AGENTS 15)
    scope_vn="Lấy mẫu và giám định chất lượng nước thải",
    procedure="QUATEST 3 3030:2025, N2.TC.N.06",
    equip=["mettler_s2"], executor="Minh",
    witness_vn="đại diện Công ty TNHH Topband Smart Đồng Nai (Việt Nam)",
    req_date="kqtn", send_date="30/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2"},
    samples=[dict(kind="nt", ky_hieu="149075-NT1, NT2", kqtn_key="NT", members=MEMBERS, field_tbkq=["pH"],
                  vi_tri="Bể thu nước thải đầu ra 1", time="09:55 – 10:20", equip=["mettler_s2"],
                  params=params_from_draft(FORM), chi_tieu="", standard_vn="-", photo_cm=7.5)],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
