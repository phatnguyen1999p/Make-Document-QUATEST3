# -*- coding: utf-8 -*-
r"""
Q326D139911 — Công ty TNHH MTV Dịch vụ Khu công nghiệp IDICO — KCN Phú Mỹ 2, tháng 11: nước sinh hoạt N1 – N5, nước thải
N6 – N12 (12 mẫu, 12 chứng thư /1 – /12) + BCKQ. KQTN MTTN26021102.01 – .11 (N1 – N11), .13 – .14 (QC1, QC2) ngày
25/11/2026; N12 (.12) CHƯA VỀ -> /12 bản khung.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D139911 - IDICO Phú Mỹ 2 - Nước thải tháng 11` về Input\139911, chỉ đọc):
  - `0. BBLM - Nhóm Huy.pdf` (2 trang, Hồ Nguyễn Huy): ngày 11/11/2026, PYC Q326D139911 ngày 03/11/2026; "Lấy mẫu, giám định
    chất lượng nước sinh hoạt theo QCVN 01-1:2024/BYT và nước thải theo QCVN 40:2011/BTNMT"; địa điểm (viết tay) "Khu công
    nghiệp Phú Mỹ II, phường Tân Phước, TP. Hồ Chí Minh"; 09h30 – 12h30; Hach DR900 + Mettler Seven2Go S2; QTGĐ
    3030.2025, N2.TC.N.02, N2.TC.N.06; chỉ định anh Trần Huỳnh Chiêu – chuyên viên; ký hiệu in sẵn "135229 – N1 … N5"
    (số hồ sơ tháng 10), "139911 – N8":
      N1 10h40 pH 6,73 / 31,0 °C, clo dư 0,55; N2 10h20 6,72 / 30,8, 0,50; N3 09h55 6,77 / 30,1, 0,46; N4 10h50 6,73 /
      31,0, 0,51; N5 11h10 6,79 / 30,8, 0,32 (mùi: không có mùi lạ); N8 nước thải "CN Cty TNHH Hyosung Đồng Nai – BIO
      Bà Rịa – Vũng Tàu" 11h40 pH 6,45 / 31,8, clo dư 0,22.
  - `0. BBLM - Nhóm Việt.pdf` (4 trang, tr. 4 trắng, Nguyễn Hoàng Việt): ngày 11/11/2026, PYC Q326D139911 ngày 23/10/2026
    (khác nhóm Huy); "Lấy mẫu, giám định chất lượng nước thải theo QCVN 40:2011/BTNMT"; 09h30 – 11h45; Mettler; chỉ định
    anh Cao Bá Vinh – chuyên viên; N6 đầu vào XLNT TT 11h30 pH 8,09 / 32,0 (clo dư "/"); N7 đầu ra (in "135229 – N7")
    09h55 pH 8,21 / 30,7, clo dư 0,33, clo dư tự do 0,23; N9 "Công ty TNHH Sản xuất Thương mại Hong Ming Vũng Tàu" 10h10
    7,48 / 31,2; N10 "Công ty TNHH YSSC Steel Center" 10h30 7,85 / 31,4; N11 "Công ty Kính nổi Siêu Trắng Phú Mỹ" 10h50
    7,14 / 31,7; N12 "Công ty TNHH Sản xuất Bao bì Hiệp Thành" (viết tay, đọc được là "Hiệp Thành" nhưng chưa chắc)
    11h10 7,43 / 31,4. Tr. 3: "Chỉ tiêu cho chỉ tiêu đo thực hiện theo yêu cầu của khách hàng".
  - `0. Phiếu yêu cầu KH.pdf`: PYC giám định — NSH "99 thông số theo QCVN 01-1:2024/BYT", N6, N7 "Theo QCVN 40:2011/BTNMT
    (Cột A, Kq = 0,9; Kf = 1)", N12 – N16 "Công ty A/B/C" (bản cũ); `0. Phiếu YCTN -Q326D139911.N2.1.pdf` (MTTN26021102,
    nhận 04/11/2026, dự kiến trả 25/11/2026).
  - KQTN `Q326D139911 - TBKQ\Edoc\KQ-…-MTTN26021102.nn.pdf` ("139911 - N1" … "N11", "QC1", "QC2"; nhận mẫu 04/11/2026).
  - Ảnh `Q326D139911 - Photo\N1 – N12\N<n> - Vị trí lấy mẫu.jpg` (N1 – N5 ở gốc thư mục ảnh).
  - Khung `Q326D135225 - TBKQ\3. TBKQ - 124975.docx`, `2. BCKQ - 124975.docx` (hồ sơ cũ) — chỉ tham khảo.

Quyết định của người dùng (07/12/2026): "chạy hồ sơ" + "Dựng lại hết, đưa chỉnh sửa vào script" — đưa bản Z người dùng sửa
(/10 sửa 05/12: "Công ty TNHH VSSC Steel Center", pH 7,65 — BBLM đọc "YSSC", 7,85; /11 thêm "TNHH"; "Hố ga nước thải –").
Quyết định của người dùng (25/11/2026): "chạy hồ sơ … 139911 … có KQTN rồi"; sau lần dựng đầu: "PYC … làm gì có nước
sinh hoạt, chỉ có nước cấp thôi, N6, N7 trong form có thì so, không có thì thôi" -> N1 – N5 gọi "nước cấp"; form tháng 10
(135229 /6, /7) không có cột mức -> N6, N7 không so; "ngày đúng là 04/11 nhưng không sửa được vì đó là scan" -> ngày PYC
04/11/2026; "N12 đúng là Bao bì Hiệp Thành"; ngày gửi mẫu "lấy theo BBLM" (11/11/2026).
Cùng khách / cùng việc tháng 10 (135229, người dùng 21/11/2026): "thể hiện full các thông số chỉ tiêu … xóa cột giá trị
tối đa và ghi chú (1) … trong nước thải và cột ngưỡng giới hạn cho phép trong nước cấp", "Bỏ Đánh giá + Căn cứ".

Quyết định 03/12/2026: "cập nhật lại form của hồ sơ 139911, lấy form mới TBKQ - 1, -6, -7, -8, -9" -> `3. TBKQ - n.docx`
(số liệu tháng 10, 135229): form 1 cho N1 – N5 (99 thông số), 6, 7, 8 cho N6, N7, N8, form 9 cho N9 – N12 (13 thông số). KQTN
N12 (.12) về Z 03/12. Bản người dùng sửa trên Z 02 – 03/12: ngày ban hành 27/11/2026 cho cả 12 chứng thư, N1 "Trụ nước cấp …".

Suy luận của AI (cần người dùng xác nhận):
  0. Giữ ngày ban hành 27/11/2026 theo bản Z; tên vị trí N2 – N12 theo cách gọi của form ("Trụ nước cấp - …", "Bể / Mương
     nước thải …", "Hố ga nước thải - …"), tên công ty vẫn theo BBLM; nhiệt độ không có trong form -> chỉ ghi ở BCKQ; "Clo dư
     tự do" của form 1 lấy số "clo dư" BBLM như tháng 10; người báo cáo theo `2. BCKQ.docx`.
  1. Bố cục theo 135229 đã duyệt: không cột mức, không Đánh giá, Căn cứ "-" (PYC KH ghi QCVN 01-1 / QCVN 40 cột A — hỏi
     có so mức không).
  2. Ký hiệu "139911-N<n>" (BBLM in nhầm "135229 – N1…N5, N7"); KQTN ghép theo tên mẫu "139911 - N<n>".
  3. Ngày PYC 03/11/2026 (BBLM nhóm Huy; nhóm Việt ghi 23/10/2026 — chép từ tháng 10?). Ngày gửi mẫu = ngày lấy mẫu
     11/11/2026 (KQTN ghi nhận mẫu 04/11 — trước ngày lấy mẫu).
  4. Tên N12 "Bao Bì Hiệp Thành" chưa chắc (tô vàng); /12 chờ KQTN (.12).

Chạy:  python build_139911.py [--pdf] [--only 1,3]
"""
import argparse
import glob
import os
from nuoc_common import run, WORKSPACE, NSH_STD, clo

IN = os.path.join(WORKSPACE, "Input", "139911")
PHD = os.path.join(IN, "Q326D139911 - Photo")
KCN = "KCN Phú Mỹ II"


def photo(n):
    f = glob.glob(os.path.join(PHD, "**", f"N{n} - Vị trí lấy mẫu.jpg"), recursive=True)
    return f[0] if f else None


CT99 = "99 thông số tại QCVN 01-1:2024/BYT"
_B13 = "amoni, Cl⁻, dầu mỡ khoáng, F⁻, tổng nitơ, S²⁻, TSS, CN⁻, COD, BOD₅, tổng phốt pho, độ màu"
_KL = ("Coliform, amoni, As, Cd, Pb, Cl⁻, Cr³⁺, Cr⁶⁺, dầu mỡ khoáng, F⁻, Zn, Mn, Ni, tổng nitơ, S²⁻, Fe, Hg, TSS, CN⁻, Cu, "
       "COD, BOD₅, tổng phenol, tổng phốt pho, độ màu")
CT = {6: f"pH, {_KL} (26 thông số)", 7: f"pH, clo dư, clo dư tự do, {_KL} (28 thông số)",
      8: f"pH, clo dư, {_B13} (14 thông số)"}                # chữ `2. BCKQ.docx`; TBKQ lấy chữ form TBKQ


def form_of(n):
    return os.path.join(IN, f"3. TBKQ - {1 if n <= 5 else min(n, 9)}.docx")


NOLIM = dict(limits={}, standard_vn="-", ct_form=True)       # 135229: bỏ cột mức, Đánh giá, Căn cứ


def nsh(n, vi_tri, time, ph, t, c):
    return dict(NOLIM, kind="nsh", chi_tieu=CT99, site_cols=[46, 18, 36], scope_vn="Lấy mẫu và giám định chất lượng nước cấp",
                procedure="QUATEST 3 3030:2025, N2.TC.N.01", ky_hieu=f"139911-N{n}", kqtn_key=f"N{n}", time=time,
                vi_tri=vi_tri, photo=photo(n), equip=["mettler_s2", "hach_dr900"],
                field={"pH": ph, "Nhiệt độ": t, "Clo dư": clo(c), "Mùi": "Không có mùi lạ"},
                field_tbkq=["pH", "Clo dư", "Mùi"])


def nt(n, time, vi_tri, ph, t, equip=("mettler_s2",), **extra):
    f = {"pH": ph, "Nhiệt độ": t}
    f.update(extra)
    return dict(NOLIM, kind="nt", ky_hieu=f"139911-N{n}", kqtn_key=f"N{n}", time=time, vi_tri=vi_tri, photo=photo(n),
                chi_tieu=CT.get(n, f"pH, {_B13} (13 thông số)"),
                field=f, field_tbkq=[k for k in f if k != "Nhiệt độ"], equip=list(equip))


SAMPLES = [
    nsh(1, "Trụ nước cấp (mẫu chung 2 khu công nghiệp Phú Mỹ II và Phú Mỹ II mở rộng)", "10:40", "6,73", "31,0", "0,55"),
    nsh(2, "Trụ nước cấp - Giữa KCN PMII: Ngã 4 đường D3 x N6 (Gần Công ty TNHH Trần Tiến Thịnh)", "10:20", "6,72", "30,8", "0,50"),
    nsh(3, "Trụ nước cấp - Cuối KCN PMII: Ngã 3 đường N6 x N2 (Gần Công ty TNHH Kho Vận Cảng Bàn Thạch)", "09:55", "6,77", "30,1", "0,46"),
    nsh(4, "Trụ nước cấp - Giữa KCN PMII MR: Ngã 3 đường D3 x D9 (Gần Công ty TNHH Kính Nổi Siêu Trắng Phú Mỹ II)", "10:50", "6,73",
        "31,0", "0,51"),
    nsh(5, "Trụ nước cấp - Cuối KCN PMII MR: Cuối đường D9 (Gần Công ty Cổ phần Sản xuất Container Hòa Phát)", "11:10", "6,79", "30,8",
        "0,32"),
    nt(6, "11:30", f"Bể nước thải đầu vào tại Nhà máy XLNT tập trung {KCN}", "8,09", "32,0"),
    nt(7, "09:55", f"Mương nước thải đầu ra tại Nhà máy XLNT tập trung {KCN}", "8,21", "30,7", ("mettler_s2", "hach_dr900"),
       **{"Clo dư": clo("0,33"), "Clo dư tự do": clo("0,23")}),
    nt(8, "11:40", "Hố ga nước thải - Chi nhánh Công ty TNHH Hyosung Đồng Nai - BIO Bà Rịa - Vũng Tàu", "6,45", "31,8",
       ("mettler_s2", "hach_dr900"), **{"Clo dư": clo("0,22")}),
    nt(9, "10:10", "Hố ga nước thải - Công ty TNHH Sản xuất Thương mại Hong Ming Vũng Tàu", "7,48", "31,2"),
    nt(10, "10:30", "Hố ga nước thải – Công ty TNHH VSSC Steel Center", "7,65", "31,4"),   # người dùng sửa trên Z 05/12/2026 (BBLM đọc "YSSC", 7,85)
    nt(11, "10:50", "Hố ga nước thải – Công ty TNHH Kính nổi Siêu Trắng Phú Mỹ", "7,14", "31,7"),   # "TNHH", "–" theo bản Z người dùng
    nt(12, "11:10", "Hố ga nước thải – Công ty TNHH Sản xuất Bao bì Hiệp Thành", "7,43", "31,4"),                # tên "Bao bì Hiệp Thành" người dùng xác nhận 25/11
]

CONFIG = dict(
    code6="139911", loai="nuoc", kind="nt", word="thông số",
    cert_date="27/11/2026", keep_cert_date=True,     # ngày người dùng ghi trên 12 TBKQ và 5 form (02 – 03/12/2026)
    form_alias={"clo dư tự do": "clo dư",
                "bo (b) (tính chung cho cả borat và axit boric)": "Hàm lượng bor tính chung cho cả borat và axit boric (B)"}, reporter="Huy + Minh + Nam", bckq_site_merge=[5, 8], bckq_rotate=True, bckq_photo_cm=4.5, bckq_photo_cols=3,   # [Page Blank] BCKQ trang 2 (07/12/2026)
   
    client_vn="Công ty TNHH MTV Dịch vụ Khu công nghiệp IDICO",
    address_vn="Số 48, khu phố 1, phường Long Hưng, Thành phố Đồng Nai",
    reg_date="04/11/2026",                          # người dùng 25/11: ngày PYC đúng 04/11 (BBLM scan ghi sai)
    dates=["11/11/2026"], time_bckq="Ngày 11/11/2026 từ 09:30 đến 12:30",
    site_vn="Khu công nghiệp Phú Mỹ II, phường Tân Phước, Thành phố Hồ Chí Minh",
    scope_vn="Lấy mẫu và giám định chất lượng nước thải",
    scope_bckq="Lấy mẫu và giám định chất lượng nước sinh hoạt, nước thải",   # như BCKQ người dùng trên Z 03/12/2026
    chi_dinh_bckq="đại diện Công ty TNHH MTV Dịch vụ Khu công nghiệp IDICO",   # như BCKQ người dùng trên Z 03/12/2026
    procedure="QUATEST 3 3030:2025, N2.TC.N.06",
    procedure_bckq="QUATEST 3 3030:2025, N2.TC.N.01, N2.TC.N.06",
    equip=["mettler_s2", "hach_dr900"], executor="Huy + Việt",
    witness_vn="anh Trần Huỳnh Chiêu – chuyên viên; anh Cao Bá Vinh – chuyên viên",
    req_date="25/11/2026", send_date="11/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2", "Clo dư": "Hach DR900",
                   "Clo dư tự do": "Hach DR900", "Mùi": "-"},
    bckq_notes=["- Clo dư tự do của mẫu N7 đo theo yêu cầu của khách hàng (theo BBLM)."],
    samples=SAMPLES,
)
for _s in SAMPLES:
    if _s["kind"] == "nt":
        _s["procedure"] = "QUATEST 3 3030:2025, N2.TC.N.06"

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--only", default="")
    a = ap.parse_args()
    from fill_form_ketqua import run_with_form
    run_with_form(CONFIG, form_of, pdf=a.pdf, only={int(x) for x in a.only.split(",") if x.strip()} or None)
