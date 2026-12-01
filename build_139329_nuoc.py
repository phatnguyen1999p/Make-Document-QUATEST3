# -*- coding: utf-8 -*-
r"""
Q326D139329 — Công ty Cổ phần Opella Healthcare Việt Nam (tên cũ Sanofi Việt Nam) — phần NƯỚC (thư mục Z
`Q326D139329 - Sanofi Việt Nam - Nước uống`; phần tủ BSC / LAF /1, /2 dựng bằng `build_139329.py`).
Nước uống NU1 – NU4 (/3 – /6, QCVN 06-1:2010/BYT, vi sinh) và nước cấp NC1 – NC3 (/7 – /9, QCVN 01-1:2024/BYT).

Nguồn (chép từ Z về Input\139329\NuocUong, chỉ đọc):
  - BBLM `TBKQ\edoc\139329 - BBLM.pdf` (2 trang): ngày 17/11/2026, 09:00 – 13:30, PYC Q326D139329 ngày 02/11/2026; "Lấy mẫu và
    phân tích chất lượng nước uống, nước cấp; đo pH, clo dư nước cấp tại hiện trường"; địa điểm "Nhà máy của Công ty Cổ phần
    Opella Healthcare Việt Nam - Lô I-8-2, …"; thiết bị: dụng cụ lấy mẫu, Mettler Seven2Go S2, Hach DR300; quy trình
    QUATEST 3 3030:2025; N2.TC.N.01; N2.TC.N.07; nước uống (chỉ lấy mẫu): 2 Kho finish, 3 Phòng LP59, 5 Kho receipt, 7 Khu
    admin (1, 4, 6 gạch bỏ); nước cấp (lấy mẫu + đo pH, clo dư): 8 Vòi nước cấp tại Khu vực vòi nước thành phố, 9 Vòi nước
    V61-13 tại Khu vực Tiền xử lý, 10 Vòi nước cấp tại Khu vực Bếp nấu; ký hiệu mẫu, niêm phong trống; phiếu ghi chép
    Q326D139329/1; đại diện Nguyễn Thái Duy; người thực hiện Nguyễn Tiến Phát.
  - KQTN VSTN26030356.01 – .04 ("Nước uống 1 – 4", 26/11/2026, nhận mẫu 17/11/2026): 5 chỉ tiêu vi sinh "< 1".
  - KQTN MTTN26022430.01 – .03 ("Nước cấp 1 – 3", 30/11/2026, nhận mẫu 17/11/2026): permanganate, Coliforms, E. coli, As, Mn,
    nitrat, nitrit, sulfate, Fe, độ màu, độ đục, độ cứng — KPH hoặc dưới mức.
  - Ảnh `Photos\` (23 ảnh 17/11): NU1 – NU4 = 09:48, 09:52, 10:05, 10:18; vòi nước thành phố 13:34; V61-13 (bồn lọc SF61)
    13:37; máy đo pH (7,42 / 30,9 °C) và Hach DR300 (0,00; ~0,44) 13:16 – 13:32 — không ghi được số đo thuộc vòi nào.
  - Phiếu ghi chép /1 đã điền: CHƯA CÓ trên Z (chỉ có mẫu trống 17/11).
  - Bản TBKQ /3 – /6 + BCKQ nước uống trên Z (27/11/2026) dựng trên máy khác bằng script không có trong git; script này dựng
    lại theo đúng nội dung bản Z (giờ NU, ảnh, vị trí).

Quyết định của người dùng:
  - 26–27/11/2026: NU1 – NU4 ghép theo BBLM (Kho finish, LP59, Kho receipt, Khu admin), số /3 – /6, bỏ tô vàng; chỉ bản VN.
  - 27/11/2026: ảnh TBKQ nước uống rộng 16 cm.

Suy luận của AI (cần người dùng xác nhận):
  1. Nước cấp 1 / 2 / 3 (KQTN) = vòi BBLM 8 / 9 / 10 theo thứ tự BBLM; ký hiệu NC1 – NC3; số chứng thư /7 – /9 (tô vàng).
  2. Căn cứ QCVN 01-1:2024/BYT, quy trình N2.TC.N.01 (AGENTS 8C). Mức nhóm A theo khung NSH đã dùng (134486, 141523);
     mức Mn 0,1; nitrat 2; nitrit 0,05; sulfate 250; Fe 0,3; độ cứng 300 mg/L là AI tra QCVN — tô vàng.
  3. pH, clo dư, nhiệt độ, giờ lấy mẫu nước cấp: chờ phiếu ghi chép /1 -> "………" tô vàng.
  4. Ảnh: NC1 = 20261117_133415, NC2 = 20261117_133713; NC3 (Bếp nấu) không tìm được ảnh.
  5. KPH -> giới hạn phát hiện, không "<" (AGENTS mục 13, 19/11/2026); "Ngày yêu cầu cấp KQTN" giữ 26/11/2026 như BCKQ 27/11.

Chạy:  python build_139329_nuoc.py [--pdf] [--only 7,8,9]   (mặc định chỉ dựng TBKQ nước cấp /7 – /9 + BCKQ gộp; NU /3 – /6
       đã ban hành 26/11 — dựng lại bằng --only 3,4,5,6 sẽ đổi ngày ban hành sang ngày KQTN muộn nhất)
"""
import argparse
import os
from nuoc_common import run, WORKSPACE, PLACEHOLDER as P
from build_131229 import LIMITS as NU_LIMITS                 # QCVN 06-1:2010/BYT phụ lục II, III

IN = os.path.join(WORKSPACE, "Input", "139329", "NuocUong")
PH = lambda t: os.path.join(IN, "Photos", f"20261117_{t}.jpg")   # noqa: E731
CLIENT = "Công ty Cổ phần Opella Healthcare Việt Nam"
ADDR = "Lô I-8-2, đường D8, Khu công nghệ cao, phường Tăng Nhơn Phú, Thành phố Hồ Chí Minh"
QC06, QC01 = "QCVN 06-1:2010/BYT", "QCVN 01-1:2024/BYT"

NU = dict(kind="nu", scope_vn="Lấy mẫu và giám định vi sinh nước uống", procedure="QUATEST 3 3030:2025, N2.TC.N.07",
          standard_vn=f"{QC06} - Quy chuẩn kỹ thuật quốc gia đối với nước khoáng thiên nhiên và nước uống đóng chai",
          limits=NU_LIMITS, limit_head="Giới hạn tối đa ^(1)", word="chỉ tiêu",
          limit_note=f"Mức giới hạn tối đa cho phép quy định tại phụ lục II và phụ lục III, {QC06}.",
          eval_words=("Chỉ tiêu", "không đạt", "đạt"),
          intro=f"So sánh kết quả thử nghiệm các chỉ tiêu của mẫu nước uống nêu trên so với mức quy định tương ứng tại "
                f"{QC06}, phụ lục II và phụ lục III:",
          field={}, equip=[], photo_cm=16)

NC_LIMITS = {
    "pH": "Trong khoảng\n(6,0 – 8,5)", "Clo dư": "Trong khoảng\n(0,2 – 1,0)",
    "Chỉ số permanganate": "2", "Coliforms": "< 1", "Escherichia coli": "< 1", "Hàm lượng asen (As)": "0,01",
    "Độ màu": "15", "Độ đục": "2",
    # AI tra QCVN 01-1:2024/BYT (chưa có khung người dùng) -> tô vàng
    "Hàm lượng mangan (Mn)": "0,1", "Hàm lượng nitrat (NO₃⁻ tính theo N)": "2",
    "Hàm lượng nitrit (NO₂⁻ tính theo N)": "0,05", "Hàm lượng sulfate (SO₄²⁻)": "250", "Hàm lượng sắt (Fe)": "0,3",
    "Độ cứng tổng số (tính theo CaCO₃)": "300",
}
NC_HL_LIMITS = ["Hàm lượng mangan (Mn)", "Hàm lượng nitrat (NO₃⁻ tính theo N)", "Hàm lượng nitrit (NO₂⁻ tính theo N)",
                "Hàm lượng sulfate (SO₄²⁻)", "Hàm lượng sắt (Fe)", "Độ cứng tổng số (tính theo CaCO₃)"]
NC = dict(kind="nsh", loai="nuoc cap", scope_vn="Lấy mẫu và giám định chất lượng nước cấp", procedure="QUATEST 3 3030:2025, N2.TC.N.01",
          standard_vn=f"{QC01} - Quy chuẩn kỹ thuật quốc gia về chất lượng nước sạch sử dụng cho mục đích sinh hoạt",
          limits=NC_LIMITS, hl_limits=NC_HL_LIMITS, limit_head="Ngưỡng giới hạn cho phép ^(1)",
          limit_note=f"Ngưỡng giới hạn tối đa cho phép quy định tại {QC01}.",
          intro=f"So sánh kết quả thử nghiệm các thông số của mẫu nước nêu trên so với mức quy định tương ứng tại {QC01}:",
          chi_tieu="pH, clo dư (đo tại hiện trường); chỉ số permanganate, Coliform, Escherichia coli, As, Mn, nitrat, "
                   "nitrit, sulfate, Fe, độ màu, độ đục, độ cứng tổng số",
          field_tbkq=["pH", "Clo dư"], equip=["mettler_s2", "hach_dr300"], hl_cert=True)


def nu(n, vi_tri, time, photo):
    return dict(NU, ky_hieu=f"NU{n}", kqtn_key=f"Nước uống {n}", cert_no=2 + n, time=time, vi_tri=vi_tri,
                photo=PH(photo))


def nc(n, vi_tri, photo=None):
    d = dict(NC, ky_hieu=f"NC{n}", kqtn_key=f"Nước cấp {n}", cert_no=6 + n, time=P, vi_tri=vi_tri,
             field={"pH": P, "Nhiệt độ": P, "Clo dư": P})
    if photo:
        d["photo"] = PH(photo)
    else:
        d["photo_note"] = P
    return d


CONFIG = dict(
    code6="139329", loai="nuoc uong", kind="nu", kph_lod=True,
    client_vn=CLIENT, address_vn=ADDR,
    reg_date="02/11/2026", dates=["17/11/2026"], time_bckq="Ngày 17/11/2026 từ 09:00 đến 13:30",
    site_vn=f"Nhà máy của {CLIENT} - {ADDR}",
    scope_vn=NU["scope_vn"],
    scope_bckq="Lấy mẫu và giám định vi sinh nước uống, chất lượng nước cấp",
    procedure=NU["procedure"],
    procedure_bckq="QUATEST 3 3030:2025, N2.TC.N.01, N2.TC.N.07",
    equip=["mettler_s2", "hach_dr300"], executor="Phát",
    witness_vn=f"anh Nguyễn Thái Duy – đại diện {CLIENT}",
    req_date="26/11/2026",
    field_devices={"pH": "Mettler Toledo Seven2Go S2", "Nhiệt độ": "Mettler Toledo Seven2Go S2", "Clo dư": "Hach DR300"},
    samples=[
        nu(1, "Máy lọc nước tại Kho finish", "09:48", "094850"),
        nu(2, "Máy lọc nước tại Phòng LP59", "09:52", "095232"),
        nu(3, "Máy lọc nước tại Kho receipt", "10:05", "100553"),
        nu(4, "Máy lọc nước tại Khu admin", "10:18", "101838"),
        nc(1, "Vòi nước cấp tại Khu vực vòi nước thành phố", "133415"),
        nc(2, "Vòi nước V61-13 tại Khu vực Tiền xử lý", "133713"),
        nc(3, "Vòi nước cấp tại Khu vực Bếp nấu"),
    ],
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--only", default="7,8,9")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf, only={int(x) for x in a.only.split(",") if x.strip()} or None)
