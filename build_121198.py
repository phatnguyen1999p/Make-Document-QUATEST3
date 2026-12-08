# -*- coding: utf-8 -*-
r"""
Q326D121198 — Bệnh viện Nhi đồng Thành phố: 5 chứng thư /1 – /5 (mỗi loại mẫu một TBKQ, các vị trí cùng loại gộp một
bảng, mỗi vị trí một cột kết quả) + 1 BCKQ gộp. CHƯA CÓ KQTN -> bản khung, kết quả / phương pháp PTN "………" tô vàng.

Người dùng (23/11/2026): "ở BCKQ, hãy gộp cả 5 mẫu (nước sinh hoạt, vi sinh nước rửa tay phòng mổ ghế nha khoa, nước uống
RO trung tâm phòng máy đóng chai, nước uống trực tiếp tại cây, nước RO từ máy xét nghiệm khoa Hóa Sinh) thành 1 bản BCKQ
thôi, với phần kết quả thì ghi là xem tại: số hồ sơ ví dụ như ở nước sinh hoạt thì đọc tại Q326D121198/1. Thì chia cả 5
mẫu thành 5 TBKQ nhé. Form các mẫu đã có trong thư mục, dựa vào đó mà làm, form chỉ có 3 mẫu nhưng đủ tất cả chỉ tiêu
cho 5 mẫu".

Nguồn (chép từ Z `Q326D121198 - BENH VIEN NHI DONG TPHCM - NC + RO` về Input\121198, chỉ đọc):
  - `0.  BBLM  .pdf` (4 trang: 3 trang BBLM + 1 trắng): BBLM ngày 19/11/2026, PYC Q326D121198 ngày 28/09/2026; "Bệnh viện
    Nhi đồng Thành phố", "Số 15, Đường Võ Trần Chí, Xã Tân Nhựt, Thành phố Hồ Chí Minh"; "Giám định chất lượng nước sinh
    hoạt, nước RO, nước y tế, nước uống"; địa điểm "tại địa chỉ nêu tại mục 3"; 8h30 – 11h45; thiết bị Hach DR300,
    Mettler Toledo S2, túi Whirl Pak, AMI Inspector Conductivity; QUATEST3 3030:2025, N2.TC.N.01, N2.TC.N.02, N2.TC.N.07,
    N2.TC.N.03; báo giá QOVN26011922; người thực hiện Phạm Quốc Nghĩa + Hoàng Minh; đại diện Võ Xuân Hải.
    Viết tay: NSH1 "Vòi nước trước khi vào máy rửa - phòng nội soi", NSH2 "Vòi nước rửa máy nội soi", NSH3 "Vòi nước rửa
    bình sữa - khoa dinh dưỡng", NSH4 "Vòi nước sinh hoạt tầng hầm"; pH/nhiệt độ/clo dư tự do: NSH1 7,21/26,3/0,00;
    NSH2 7,63/28,7/0,05; NSH3 7,60/30,2/0,21; NSH4 7,63/28,6/0,17. Nước rửa tay phòng mổ / ghế nha khoa (vi sinh) 06 vị
    trí VS1 – VS6 (không ghi tên từng vị trí); nước uống trực tiếp tại cây (vi sinh) NU1, NU2; nước uống (hóa lý + vi
    sinh) RO1 "nước uống tầng mái", RO2 "nước uống tầng hầm đóng chai"; độ dẫn điện: "Máy RO AU680 (3) (mã TB: HS-056)"
    L1 – L3 0,200 µS/cm, "Máy RO AU680 (2) (mã TB: HS-057)" L1 – L3 0,057 µS/cm.
  - `THUC HIEN -\2581-KH-BVNDTP ke hoach kiem nghiem nuoc sach.pdf` + `Kế hoạch … - Nghia.docx`: kế hoạch quý 4/2026 —
    nước rửa tay phòng mổ 05 mẫu (Khoa phẫu thuật gây mê hồi sức; Đơn vị mổ trong ngày), ghế nha 01 mẫu (Khoa Răng hàm
    mặt), nước RO trung tâm 02 mẫu theo tiêu chuẩn nước uống, nước uống tại cây 02 mẫu (vi sinh theo tiêu chuẩn nước
    uống), nước máy RO xét nghiệm Khoa Hóa sinh 02 mẫu (đo độ dẫn điện).
  - Form người dùng: `3. TBKQ - NUOC SINH HOAT - VN .docx` (QCVN 01-1:2024/BYT, 18 thông số), `3. TBKQ -  VN  .docx`
    (nước uống QCVN 06-1:2010/BYT, 28 chỉ tiêu), `3. TBKQ - DO DO DAN .docx` (độ dẫn điện, N2.TC.N.02, không căn cứ),
    `2. BCKQ - 3 -   .docx`. Ảnh `THUC HIEN -\121198 - PHOTO\PHOTO USE\`.
  - Không có PYC giám định / GCN / mã số thuế trong hồ sơ -> chưa đối chiếu MST.

Quyết định của người dùng (25/11/2026):
  - Tên vị trí: VS1 "Nước rửa tay phòng mổ số 3 VF1", VS2 "… số 15 VF2", VS3 "… số 11 VF3", VS4 "… số 5 VF4",
    VS5 "Nước rửa tay phòng mổ Safari", VS6 "Nước rửa tay phòng mổ ghế nha số 2".
  - /2: 4 chỉ tiêu vi sinh, QCVN 01-1:2024/BYT — đúng; quy trình N2.TC.N.03 — "oke"; ký hiệu HS-056 / HS-057 — đúng.
  - Clo dư tự do ở /1: "oke, tô vàng nhé"; tên máy AMI Inspector Conductivity: "oke, tô vàng nhé"; MST: "để trống, sẽ thêm
    vào sau".

Quyết định của người dùng (08/12/2026, KQTN đủ): "Bỏ hết tô vàng" (clo dư /1, đơn vị /2, tên máy AMI); /5 "Giữ VIAS 004";
  "Cho ghi đè" /2 trên Z (bản 02/12 chỉ khác header ngày); thư mục Thực hiện trùng trên Z -> "Tạm bỏ qua BCKQ" (chưa chép).

Người dùng (25/11/2026, lần 2): "trong thư mục pdf có file PYC, bạn dựa vào chỉ tiêu đó mà làm lại 5 TBKQ, còn BCKQ
không cần ghi kết quả đo, mà ghi số hồ sơ của KQ đó … ghi xem tại hồ sơ Q326D121198/1 là đủ, không cần ghi dài dòng".
  PYC `pdf\121198 - PYC.pdf` (scan, 28/09/2026, MST 0310845896): NSH 4 mẫu — pH, độ đục, độ cứng, độ kiềm, clo dư, As,
  TDS, Cu, Fe, Mn, Coliforms, E. coli; vi sinh nước rửa tay / ghế nha 6 mẫu — Coliforms, E. coli, Streptococci feacal,
  P. aeruginosa, bào tử vi khuẩn kị khí khử sulfite; nước uống RO 2 mẫu — 28 chỉ tiêu (khớp form nước uống); nước uống
  tại cây 2 mẫu — 5 chỉ tiêu vi sinh; nước RO máy xét nghiệm 1 dòng (BBLM 2 máy) — độ dẫn điện. Mục 15 chứng thư để trống.
  -> độ kiềm, Enterococci, Clostridia không có mức trong QCVN 01-1:2024/BYT -> mức "-". Người dùng (25/11/2026): "nếu PYC
  có ghi thì cứ để, để dấu - thôi không cần có dòng chỉ tiêu không đánh giá" -> no_eval_line=False, không tô vàng.

Suy luận của AI (đã được người dùng xem 25/11/2026):
  1. (thay bằng PYC, 25/11 lần 2) Chỉ tiêu /1 NSH: 12 thông số theo PYC (clo dư = clo dư tự do đo hiện trường).
  2. /2 vi sinh nước rửa tay / ghế nha: 5 chỉ tiêu vi sinh theo PYC, mức QCVN 01-1:2024/BYT; quy trình N2.TC.N.03 (mã còn lại trên BBLM); tên vị trí VS1 – VS6 "………" (BBLM không ghi).
  3. /3 RO1, RO2: 28 chỉ tiêu theo form nước uống (tên theo KQTN các hồ sơ trước — build_144954); /4 NU1, NU2: 5 chỉ tiêu
     vi sinh của form nước uống; QCVN 06-1:2010/BYT; quy trình N2.TC.N.07.
  4. /5 độ dẫn điện: kết quả = trung bình L1 – L3; ký hiệu theo mã thiết bị HS-056 / HS-057 (BBLM để trống ký hiệu,
     "HS-056" viết đè, đọc được như vậy nhưng chưa chắc); quy trình N2.TC.N.02 (theo form); không căn cứ, không Đánh giá.
  5. Clo dư tự do NSH1 0,00 và NSH2 0,05 (dưới 0,1, Hach DR300) -> "< 0,1" (AGENTS 8C).

Chạy:  python build_121198.py [--pdf]
"""
import argparse
import datetime
import glob
import os
import sys

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from nuoc_common import run, WORKSPACE, PLACEHOLDER as P, FIELD as F, clo   # noqa: E402
from Core.Engines.hoso_yaml import sample as _mau   # noqa: E402  build_144954 đã chuyển HoSo/144954.yaml
NU_PARAMS, NU_LIMITS = (_mau("144954")[k] for k in ("params", "limits"))   # mẫu nước uống /1 của 144954

IN = os.path.join(WORKSPACE, "Input", "121198")
PH_DIR = os.path.join(IN, "THUC HIEN -", "121198 - PHOTO", "PHOTO USE")
QC01, QC06 = "QCVN 01-1:2024/BYT", "QCVN 06-1:2010/BYT"
CODE = "Q326D121198"


def photo(prefix):
    fs = sorted(f for f in glob.glob(os.path.join(PH_DIR, "*.jpg"))
                if os.path.basename(f).replace(" ", "").upper().startswith(prefix.replace(" ", "").upper()))
    return fs[0] if fs else None


ISO9308 = "ISO 9308-1:2014/Amd 1:2016"
NSH_VS2 = [("Coliforms", "CFU/ 100 mL", ISO9308), ("Escherichia coli", "CFU/ 100 mL", ISO9308)]
NSH_VS = NSH_VS2 + [                                # /2 theo PYC (người dùng 25/11/2026): 5 chỉ tiêu vi sinh
    ("Enterococci (Streptococci faecal)", "CFU/ 100 mL", "ISO 7899-2:2000"),
    ("Pseudomonas aeruginosa", "CFU/ 100 mL", "ISO 16266:2006"),
    ("Bào tử vi khuẩn kỵ khí khử sulfit (Clostridia)", "CFU/ 100 mL", "ISO 6461-2:1986")]
NSH_PARAMS = [                                      # /1 theo PYC (người dùng 25/11/2026): 12 thông số
    ("pH", "-", F), ("Clo dư tự do", "mg/L", F),
    ("Độ đục", "NTU", "SMEWW 2130B:2023"), ("Độ cứng (tính theo CaCO₃)", "mg/L", "SMEWW 2340C:2023"),
    ("Độ kiềm (tính theo CaCO₃)", "mg/L", "SMEWW 2320B:2023"), ("Asen (As)", "mg/L", "US EPA 200.8"),
    ("Tổng chất rắn hòa tan (TDS)", "mg/L", "SMEWW 2540C:2023"), ("Đồng (Cu)", "mg/L", "US EPA 200.8"),
    ("Sắt (Fe)", "mg/L", "US EPA 200.8"), ("Mangan (Mn)", "mg/L", "US EPA 200.8"),
] + NSH_VS2
NSH_LIMITS = {
    "pH": "Trong khoảng\n(6,0 – 8,5)", "Clo dư tự do": "Trong khoảng\n(0,2 – 1,0)",
    "Độ đục": "2", "Tổng chất rắn hòa tan (TDS)": "1 000", "Độ cứng (tính theo CaCO₃)": "300",
    "Độ kiềm (tính theo CaCO₃)": "-", "Asen (As)": "0,01", "Đồng (Cu)": "1",
    "Sắt (Fe)": "0,3", "Mangan (Mn)": "0,1", "Coliforms": "< 1", "Escherichia coli": "< 1",
    "Enterococci (Streptococci faecal)": "-", "Pseudomonas aeruginosa": "< 1",
    "Bào tử vi khuẩn kỵ khí khử sulfit (Clostridia)": "-",
}
NU_PARAMS_28 = [p for p in NU_PARAMS if p[2] != F and "TDS" not in p[0]]
NU_PARAMS_28 += [("Tổng hoạt độ phóng xạ α", "Bq/L", P), ("Tổng hoạt độ phóng xạ β", "Bq/L", P)]
NU_LIMITS_28 = dict(NU_LIMITS, **{"Tổng hoạt độ phóng xạ α": "0,5", "Tổng hoạt độ phóng xạ β": "1"})
NU_VS = [p for p in NU_PARAMS_28 if "CFU" in p[1]]

NSH_STD = dict(standard_vn=f"{QC01} - Quy chuẩn kỹ thuật quốc gia về chất lượng nước sạch sử dụng cho mục đích sinh hoạt",
               limit_head="Ngưỡng giới hạn tối đa ^(1)", limit_note=f"Ngưỡng giới hạn tối đa tham chiếu tại {QC01}.",
               member_limit=True)
NU_STD = dict(standard_vn=f"{QC06} - Quy chuẩn kỹ thuật quốc gia đối với nước khoáng thiên nhiên và nước uống đóng chai",
              limit_head="Giới hạn tối đa ^(1)",
              limit_note=f"Mức giới hạn tối đa cho phép quy định tại phụ lục II và phụ lục III, {QC06}.",
              eval_words=("Chỉ tiêu", "không đạt", "đạt"), member_limit=True)


def m(ky, vi_tri, pre=None, **kw):
    return dict(ky_hieu=ky, kqtn_key=ky, vi_tri=vi_tri, time="-", photo=photo(pre or ky), **kw)


NSH_FIELD = [("NSH1", "Vòi nước trước khi vào máy rửa - phòng nội soi", "7,21", "26,3", "0,00"),
             ("NSH2", "Vòi nước rửa máy nội soi", "7,63", "28,7", "0,05"),
             ("NSH3", "Vòi nước rửa bình sữa - khoa dinh dưỡng", "7,60", "30,2", "0,21"),
             ("NSH4", "Vòi nước sinh hoạt tầng hầm", "7,63", "28,6", "0,17")]

CT_NSH = "pH, clo dư tự do, độ đục, độ cứng, độ kiềm, As, TDS, Cu, Fe, Mn, Coliforms, Escherichia coli"
CT_NSH_VS = ("Coliforms, Escherichia coli, Enterococci (Streptococci faecal), Pseudomonas aeruginosa, bào tử vi khuẩn kỵ "
             "khí khử sulfit (Clostridia)")
CT_NU = ("As, Ba, B, Cd, Pb, Cr, CN⁻, F⁻, Mn, Mo, Ni, nitrat, nitrit, Se, Sb, Hg, tổng clo, Cu, bromat, clorat, clorit, "
         "tổng hoạt độ phóng xạ α, tổng hoạt độ phóng xạ β, Coliforms, Escherichia coli, Pseudomonas aeruginosa, "
         "Enterococci (Streptococci faecal), bào tử vi khuẩn kỵ khí khử sulfit (Clostridia)")
CT_NU_VS = ("Coliforms, Escherichia coli, Pseudomonas aeruginosa, Enterococci (Streptococci faecal), bào tử vi khuẩn kỵ "
            "khí khử sulfit (Clostridia)")

VS_NAMES = ["Nước rửa tay phòng mổ số 3 VF1", "Nước rửa tay phòng mổ số 15 VF2", "Nước rửa tay phòng mổ số 11 VF3",
            "Nước rửa tay phòng mổ số 5 VF4", "Nước rửa tay phòng mổ Safari", "Nước rửa tay phòng mổ ghế nha số 2"]

S1 = dict(NSH_STD, photo_cm=4.5, photo_cols=3, member_widths=[6, 16, 8, 16] + [9.5] * 4 + [16], kind="nsh", loai="nuoc sinh hoat", word="thông số", cert_no=1, ky_hieu="NSH1 ÷ NSH4",
          ten_bckq="Nước sinh hoạt", vi_tri="Nước sinh hoạt", kqtn_key="NSH",
          members=[m(k, v, field={"pH": ph, "Nhiệt độ": t, "Clo dư tự do": clo(c)}) for k, v, ph, t, c in NSH_FIELD],
          # 07/12/2026: KQTN về — tên, thứ tự thông số giữ như khung TBKQ /1 trên Z (form người dùng)
          rename=[("độ cứng", "Độ cứng (tính theo CaCO₃)"), ("độ kiềm", "Độ kiềm (tính theo CaCO₃)"), ("asen", "Asen (As)"),
                  ("đồng (cu)", "Đồng (Cu)"), ("sắt (fe)", "Sắt (Fe)"), ("mangan", "Mangan (Mn)")],
          order=["pH", "Clo dư tự do", "Độ đục", "Độ cứng (tính theo CaCO₃)", "Độ kiềm (tính theo CaCO₃)", "Asen (As)",
                 "Tổng chất rắn hòa tan (TDS)", "Đồng (Cu)", "Sắt (Fe)", "Mangan (Mn)", "Coliforms", "Escherichia coli"],
          field_tbkq=["pH", "Clo dư tự do"], no_eval_line=False, params=NSH_PARAMS, chi_tieu=CT_NSH, limits=NSH_LIMITS, equip=["mettler_s2", "hach_dr300"],
          scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt", procedure="QUATEST 3 3030:2025, N2.TC.N.01",
          intro=f"So sánh kết quả thử nghiệm các thông số của các mẫu nước sinh hoạt nêu trên so với ngưỡng giới hạn "
                f"tương ứng tại {QC01}:")
# /2: lưới ảnh 3 cột 4,8 cm (30/11/2026, bỏ nửa trang trắng trước bảng kết quả — vi sinh nhiều vị trí, AGENTS mục 3)
S2 = dict(NSH_STD, member_widths=[6, 16, 10, 18] + [6.5] * 6 + [11], photo_cm=4.8, photo_cols=3, kind="nsh", loai="vi sinh nuoc y te", word="chỉ tiêu", cert_no=2, ky_hieu="VS1 ÷ VS6",
          ten_bckq="Vi sinh nước rửa tay phòng mổ, nước ghế nha khoa", vi_tri="Nước rửa tay phòng mổ / ghế nha khoa",
          kqtn_key="VS", members=[m(f"VS{i}", v) for i, v in enumerate(VS_NAMES, start=1)], params=NSH_VS,
          # 08/12/2026: bỏ tô vàng đơn vị CFU/ 250 mL, CFU/ 50 mL (người dùng "Bỏ hết tô vàng")
          no_eval_line=False, chi_tieu=CT_NSH_VS,
          limits={k: NSH_LIMITS[k] for k, _u, _m in NSH_VS}, equip=[], eval_words=("Chỉ tiêu", "không đạt", "đạt"),
          scope_vn="Lấy mẫu và giám định vi sinh nước rửa tay phòng mổ, nước sử dụng cho ghế nha khoa",
          procedure="QUATEST 3 3030:2025, N2.TC.N.03",
          standard_vn="-",                              # người dùng sửa TBKQ /2 trên Z 02/12/2026: Căn cứ "-"
          intro=f"So sánh kết quả thử nghiệm các chỉ tiêu vi sinh của các mẫu nước nêu trên so với ngưỡng giới hạn "
                f"tương ứng tại {QC01}:")
S3 = dict(NU_STD, photo_cm=7.0, member_widths=[6, 30, 9, 18, 12, 12, 13], kind="nu", loai="nuoc uong RO", word="chỉ tiêu", cert_no=3, ky_hieu="RO1, RO2",
          ten_bckq="Nước uống RO trung tâm, phòng máy đóng chai", vi_tri="Nước uống RO", kqtn_key="RO",
          members=[m("RO1", "Nước uống RO trung tâm - tầng mái", "RO1 - NUOC UONG"),
                   m("RO2", "Nước uống RO phòng máy đóng chai - tầng hầm", "RO2 - NUOC UONG")],
          params=NU_PARAMS_28, limits=NU_LIMITS_28, equip=[], chi_tieu=CT_NU,
          # 07/12/2026: KQTN về — tên, thứ tự chỉ tiêu giữ như khung TBKQ /3 trên Z
          rename=[("phóng xạ alpha", "Tổng hoạt độ phóng xạ α"), ("phóng xạ beta", "Tổng hoạt độ phóng xạ β")],
          order=[n for n, _u, _m in NU_PARAMS_28],
          scope_vn="Lấy mẫu và giám định chất lượng nước uống", procedure="QUATEST 3 3030:2025, N2.TC.N.07",
          intro=f"So sánh kết quả thử nghiệm các chỉ tiêu của các mẫu nước uống nêu trên so với mức quy định tương "
                f"ứng tại {QC06}, phụ lục II và phụ lục III:")
S4 = dict(NU_STD, kind="nu", loai="vi sinh nuoc uong", word="chỉ tiêu", cert_no=4, ky_hieu="NU1, NU2",
          ten_bckq="Nước uống trực tiếp tại cây", vi_tri="Nước uống trực tiếp tại cây", kqtn_key="NU",
          members=[m("NU1", "Nước uống trực tiếp tại cây"), m("NU2", "Nước uống trực tiếp tại cây")],
          params=NU_VS, chi_tieu=CT_NU_VS, limits={k: NU_LIMITS_28[k] for k, _u, _m in NU_VS}, equip=[],
          scope_vn="Lấy mẫu và giám định vi sinh nước uống trực tiếp tại cây", procedure="QUATEST 3 3030:2025, N2.TC.N.07",
          intro=f"So sánh kết quả thử nghiệm các chỉ tiêu vi sinh của các mẫu nước uống nêu trên so với mức quy định "
                f"tương ứng tại {QC06}, phụ lục III:")
S5 = dict(kind="ec", loai="do dan dien", word="chỉ tiêu", cert_no=5, ky_hieu="HS-056, HS-057",
          ten_bckq="Nước RO máy xét nghiệm Khoa Hóa sinh", vi_tri="Nước RO máy xét nghiệm", kqtn_key="EC",
          members=[m("HS-056", "Máy RO AU680 (3) - Khoa Hóa sinh", "RO 1 -", field={"Độ dẫn điện": "0,200"}),
                   m("HS-057", "Máy RO AU680 (2) - Khoa Hóa sinh", "RO 2 -", field={"Độ dẫn điện": "0,057"})],
          field_tbkq=["Độ dẫn điện"], params=[("Độ dẫn điện", "µS/cm", F)], limits={}, equip=["ami_inspector_cond"],
          scope_vn="Đo độ dẫn điện của nước RO máy xét nghiệm", procedure="QUATEST 3 3030:2025, N2.TC.N.02",
          # người dùng 08/12/2026: "Giữ VIAS 004" (QA báo [Missing/Wrong Accreditation Note] — ngoại lệ đã chốt)
          notes=[("●", "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004.",
                  "The performance field is accredited to ISO 17020 - VIAS 004.")])

CLIENT = "Bệnh viện Nhi đồng Thành phố"
ADDR = "Số 15, đường Võ Trần Chí, xã Tân Nhựt, Thành phố Hồ Chí Minh"
CONFIG = dict(
    code6="121198", loai="nuoc", kind="nsh", word="thông số",
    cert_date=datetime.date.today().strftime("%d/%m/%Y"),   # chưa KQTN -> ngày dựng (AGENTS mục 2)
    client_vn=CLIENT, address_vn=ADDR,
    reg_date="28/09/2026", dates=["19/11/2026"], time_bckq="Ngày 19/11/2026 từ 08:30 đến 11:45",
    site_vn=f"{CLIENT} - {ADDR}",
    scope_vn="Lấy mẫu và giám định chất lượng nước",
    scope_bckq="Giám định chất lượng nước sinh hoạt, nước RO, nước y tế, nước uống",
    procedure="QUATEST 3 3030:2025, N2.TC.N.01, N2.TC.N.02, N2.TC.N.03, N2.TC.N.07",
    equip=["mettler_s2", "hach_dr300", "ami_inspector_cond"], executor="Nghĩa", executor_bckq="Nghĩa + Minh",
    witness_vn="ông Võ Xuân Hải – đại diện Bệnh viện Nhi đồng Thành phố",
    # 26/11/2026: KQTN vi sinh VSTN26030085 (26/11/2026) về — tên mẫu "D121198 - VS 1" … "VS 6", "NU 1", "NU 2" (có dấu
    # cách) -> ghép .01 – .06 = VS1 – VS6 (/2), .07 – .08 = NU1 – NU2 (/4); /1 NSH, /3 RO, /5 độ dẫn điện vẫn chờ KQTN
    kqtn_map=dict({f"VSTN26030085.{i:02d}": f"VS{i}" for i in range(1, 7)},
                  **{"VSTN26030085.07": "NU1", "VSTN26030085.08": "NU2"},
                  # 07/12/2026: KQTN MTTN26022166 (04/12/2026) về — "D121198 - NSH 1" … "NSH 4" (/1), "RO 1", "RO 2" (/3)
                  **{f"MTTN26022166.{i:02d}": f"NSH{i}" for i in range(1, 5)},
                  **{"MTTN26022166.05": "RO1", "MTTN26022166.06": "RO2"}),
    req_date=None, bckq_ref_cert=True,   # đủ KQTN (07/12/2026) -> ngày yêu cầu cấp = ngày KQTN
    field_devices={"pH": "Mettler Toledo S2", "Nhiệt độ": "Mettler Toledo S2", "Clo dư tự do": "Hach DR300",
                   "Độ dẫn điện": "AMI Inspector"},
    # 08/12/2026: KQTN đủ — người dùng "Bỏ hết tô vàng" (clo dư /1, tên máy AMI, cột clo BCKQ)
    samples=[S1, S2, S3, S4, S5],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
