# -*- coding: utf-8 -*-
r"""
Q326D138167 — Công ty TNHH Jones Lang Lasalle — tại Công ty TNHH Intel Products Việt Nam: 3 chứng thư Việt + Anh + BCKQ
(người dùng 30/11/2026 chiều: "tách lại … nước thải ra thành đầu ra và đầu vào riêng" -> /1 NT1, /2 NT2, /3 đo ồn;
 trước đó
(người dùng 30/11/2026 làm lại theo form 014 — "gom lại nước thải đầu vào và đầu ra lại thành 1 thôi"):
  /1 nước thải NT1 (đầu vào HTXL) + NT2 (đầu ra tại hố ga đấu nối Khu Công nghệ cao), mỗi mẫu một cột kết quả, cột "Mức quy
     định (*)" theo Tiêu chuẩn nước thải đầu vào nhà máy XLNT tập trung Khu Công nghệ cao (QĐ 257/QĐ-KCNC), KHÔNG Đánh giá
     (form 014 nước thải không có Đánh giá — người dùng: "form ghi đánh giá nào thì chỉ đánh giá đó thôi");
  /2 đo tiếng ồn 4 vị trí VT1 – VT4 (form 014 đo ồn: QCVN 26:2010/BTNMT < 70 dBA, có Đánh giá).
KQTN MTTN26021355 (26/11/2026): .01 NT1, .02 QC, .03 NT2.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D138167 - JLL - NT` về Input\138167, chỉ đọc):
  - `0\BBLM.pdf` (2 trang, scan): BBLM ngày 09/11/2026, PYC Q326D138167 ngày 30/10/2026; "Công ty TNHH Jones Lang Lasalle",
    "37 Tôn Đức Thắng, Phường Bến Nghé, Quận 1, TP. Hồ Chí Minh"; địa điểm "CÔNG TY TNHH INTEL PRODUCTS VIỆT NAM - Địa điểm:
    Lô I2, đường D1, Khu Công nghệ cao TP.HCM, Phường Tăng Nhơn Phú, TP.HCM"; 10h30 – 15h00; Hanna HI-98190 (pH), Hanna
    HI98192 (EC/TDS); QUATEST3 3030.2025; N2.TC.N.02; N2.TC.N.06; chỉ định: Trần Thị Liễu Quyên – nhân viên EHS;
    NT1 "Nước thải đầu vào HTXL" 10:55 pH 7,046/7,047/7,048, t° 31,4, TDS 0,414/0,415/0,414 g/L; NT2 "Nước thải đầu ra tại
    hố ga đấu nối KCN" 14:45 pH 7,477/7,475/7,475, t° 33,8, TDS 0,329/0,330/0,329 g/L; 03 "Đo ồn ngoài trời" 4 lần.
  - `0\KQ On\1_1 octave.xlsx` + Rion NL (Auto_0190 – 0193): LAeq 30 phút 56,7 / 54,2 / 56,4 / 61,4 dBA lúc 11:16 /
    11:58 / 12:51 / 13:31 ngày 09/11/2026.
  - Ảnh `0\Photo\NT1.jpg`, `NT2.jpeg`, `1.jpeg` – `4.jpeg` (vị trí đo ồn, người dùng 28/11/2026).
  - Form người dùng 30/11/2026 ở gốc thư mục Z (chứng thư JLL 00014/N2.25/DG.V078, 2025): `014 - TBKQ - NT - viet/eng - 1.docx`
    (nước thải, tên chỉ tiêu, mức KCNC, ghi chú (*), (**), (A), (B)), `014 - 2 - tbkq - viet/eng - do on.docx` (đo ồn).

Quyết định của người dùng:
  - 18/11/2026: địa chỉ theo TBKQ JLL 126159; tên khách theo BBLM.  26/11/2026: .01 = NT1, .03 = NT2; ngày yêu cầu cấp = ngày
    KQTN; bỏ hết tô vàng.  28/11/2026: thêm 4 ảnh vị trí đo ồn.  30/11/2026: tên 4 vị trí đo ồn theo form cũ (nam, tây, bắc,
    đông nhà máy); ngày ban hành 30/11/2026 (sửa tay trên Z 13:54 — cùng lúc Căn cứ /2 bị thay nhầm ngày QĐ 257 thành
    30/11/2026, AI giữ 24/12/2020 như form); "gom lại nước thải đầu vào và đầu ra lại thành 1"; "làm theo form tôi đưa … nếu
    form có thì đánh giá cả 2, còn form ghi đánh giá nào thì chỉ đánh giá đó thôi"; Việt + Anh.

Suy luận của AI (cần người dùng xác nhận):
  1. Cột mức KCNC giữ cho cả NT1, NT2 như form; không đánh giá (form nước thải không có Đánh giá).
  2. PCB ghi 1 dòng "Hàm lượng tổng PCBs (B)" như form, kết quả = cấu tử (đều KPH, µg/L -> mg/L); ghi chú (B) liệt kê cấu tử.
  3. Bản EN đo ồn: form EN ghi VT2 "eastern", VT4 "western" (ngược bản VN) -> dịch theo bản VN (nam, tây, bắc, đông).
  4. Quy trình N2.TC.N.06 / N2.TC.02 hiện hành (form 2025 ghi "HD N2 NT-01-2021", "HD N2 Đ-01:2024"); thiết bị theo BBLM.

Chạy:  python build_138167.py [--pdf]
"""
import argparse
import copy
import glob
import os
import re

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from nuoc_common import run, WORKSPACE
from nt_params import params

IN = os.path.join(WORKSPACE, "Input", "138167")
PHOTO = lambda f: os.path.join(IN, "0", "Photo", f)   # noqa: E731
CODE = "Q326D138167"
NAMES = ["Tổng chất rắn lơ lửng (TSS)", "BOD₅", "COD", "Florua (F⁻)", "Amoni (NH₄⁺ tính theo N)", "Tổng nitơ",
         "Tổng phốt pho", "Xyanua (CN⁻)", "Thủy ngân (Hg)", "Đồng (Cu)", "Sắt (Fe)", "Kẽm (Zn)", "Chì (Pb)",
         "Asen (As)", "Niken (Ni)", "Tổng crôm (Cr)", "Chất hoạt động bề mặt anion", "Polyclo biphenyl (PCB)",
         "Tổng phenol", "Tổng Coliform", "Độ màu", "Cadimi (Cd)", "Mangan (Mn)", "Crôm VI (Cr⁶⁺)",
         "Dầu mỡ động thực vật"]
FIELD = [("pH", "-", "Đo tại hiện trường"), ("Nhiệt độ", "°C", "Đo tại hiện trường"),
         ("TDS", "mg/L", "Đo tại hiện trường")]
CLIENT = "Công ty TNHH Jones Lang Lasalle"
ADDR = "Số 37, đường Tôn Đức Thắng, phường Sài Gòn, Thành phố Hồ Chí Minh"   # theo TBKQ JLL 126159
SITE = ("Công ty TNHH Intel Products Việt Nam - Lô I2, đường D1, Khu Công nghệ cao Thành phố Hồ Chí Minh, phường "
        "Tăng Nhơn Phú, Thành phố Hồ Chí Minh")

# ---- form 014 nước thải: (chữ trong tên KQTN | None = giữ tên, tên VN, tên EN, mức KCNC) theo thứ tự form ----
F14 = [(None, "Nhiệt độ", "Temperature", "< 60"),
       (None, "pH", "pH", "5 – 9"),                                   # VN in "Độ pH" (đổi sau khi dựng)
       ("độ màu", "Độ màu", "Color", "≤ 150"),
       ("tds", "Hàm lượng chất rắn hòa tan", "Total dissolved solids (TDS)", "≤ 1000"),
       ("lơ lửng", "Hàm lượng chất rắn lơ lửng", "Suspended solids (SS)", "≤ 300"),
       ("sinh hóa", "Nhu cầu oxy sinh hoá (BOD₅) quy về O₂", "Biological oxygen demand (BOD₅) as Oxygen", "≤ 250"),
       ("oxy hóa học", "Nhu cầu oxy hóa học (COD) quy về O₂", "Chemical oxygen demand (COD) as Oxygen", "≤ 600"),
       ("florua", "Hàm lượng florua (F⁻)", "Fluoride content (F⁻)", "≤ 2"),
       ("amoni", "Hàm lượng amoni (NH₄⁺) (tính theo N)", "Ammonium content (as Nitrogen)", "≤ 29"),
       ("phospho", "Hàm lượng tổng phốt pho (tính theo P)", "Total Phosphorus content (as Phosphorus)", "≤ 14"),
       ("nitơ tổng", "Hàm lượng tổng nitơ", "Total Nitrogen content", "≤ 60"),
       ("xyanua", "Hàm lượng xyanua (CN⁻)", "Cyanide content (CN⁻)", "≤ 0,1"),
       ("đồng (cu)", "Hàm lượng đồng (Cu)", "Copper content (Cu)", "≤ 1"),
       ("sắt", "Hàm lượng sắt (Fe)", "Iron content (Fe)", "≤ 10"),
       ("mangan", "Hàm lượng mangan (Mn)", "Manganese content (Mn)", "≤ 1"),
       ("chì", "Hàm lượng chì (Pb)", "Lead content (Pb)", "≤ 0,5"),
       ("kẽm", "Hàm lượng kẽm (Zn)", "Zinc content (Zn)", "≤ 2"),
       ("thủy ngân", "Hàm lượng thủy ngân (Hg)", "Mercury content (Hg)", "≤ 0,005"),
       ("cadmi", "Hàm lượng cadimi (Cd)", "Cadmium content (Cd)", "≤ 0,02"),
       ("asen", "Hàm lượng arsen (As)", "Arsenic content (As)", "≤ 0,1"),
       ("niken", "Hàm lượng niken (Ni)", "Nickel content (Ni)", "≤ 1"),
       ("crom vi", "Hàm lượng crôm VI (Cr⁶⁺)", "Chromium VI content (Cr⁶⁺)", "≤ 0,1"),
       ("crom iii", "Hàm lượng crôm III (Cr³⁺)", "Chromium III content (Cr³⁺)", "≤ 2"),
       ("hoạt động bề mặt", "Hàm lượng tổng các chất hoạt động bề mặt anion", "Total anionic surfactants content", "≤ 15"),
       ("polychlorinated", "Hàm lượng tổng PCBs", "Total PCBs content", "≤ 0,003"),
       ("dầu mỡ", "Hàm lượng tổng dầu mỡ động thực vật", "Total oil and grease content", "Không quy định"),
       ("phenol", "Hàm lượng tổng phenol", "Total Phenols content", "≤ 0,05"),
       ("coliform", "Tổng Coliforms", "Total Coliforms", "≤ 37 × 10⁷")]
RENAME = [(k, vn) for k, vn, _en, _l in F14 if k]
ORDER = [vn for _k, vn, _en, _l in F14]
NAMES_EN = {vn: en for _k, vn, en, _l in F14}
LIMITS = {vn: lim for _k, vn, _en, lim in F14}
STD_VN = ("Tiêu chuẩn chất lượng nước thải đầu vào nhà máy xử lý nước thải tập trung Khu Công nghệ cao Thành phố Hồ Chí Minh "
          "(ban hành theo Quyết định số 257/QĐ-KCNC ngày 24/12/2020 của Ban Quản lý Khu Công nghệ cao Thành phố Hồ Chí Minh)")
STD_EN = ("Standard for inlet waste water quality of Saigon Hi-Tech Park’s waste water treatment plant (Issued by Decision "
          "No. 257/QD-KCNC dated Dec 24th, 2020 of Management Board of Saigon Hi-Tech Park)")
PCB_LIST = "PCB 18, PCB 28, PCB 31, PCB 44, PCB 52, PCB 101, PCB 118, PCB 138, PCB 149, PCB 153, PCB 170, PCB 180, PCB 194, PCB 209"
CT_VN = ("Nhiệt độ, pH, độ màu, chất rắn hòa tan (TDS), chất rắn lơ lửng (SS), BOD₅, COD, florua, amoni tính theo nitơ, "
         "tổng phốt pho, tổng nitơ, xyanua, đồng, sắt, mangan, chì, kẽm, thủy ngân, cadimi, arsen, niken, crôm VI, crôm III, "
         "tổng các chất hoạt động bề mặt anion, tổng PCBs, tổng dầu mỡ động thực vật, tổng phenol, tổng Coliforms")
CT_EN = ("Temperature, pH, color, total dissolved solids (TDS), suspended solids (SS), BOD₅, COD, fluoride, ammonium (as "
         "nitrogen), total phosphorus, total nitrogen, cyanide, copper, iron, manganese, lead, zinc, mercury, cadmium, "
         "arsenic, nickel, chromium VI, chromium III, total anionic surfactants, total PCBs, total oil and grease, total "
         "phenols, total Coliforms")

# ---- form 014 đo ồn ----
NOISE = [("VT1", "11:16", "11:46", "56,7"), ("VT2", "11:58", "12:28", "54,2"), ("VT3", "12:51", "13:21", "56,4"),
         ("VT4", "13:31", "14:01", "61,4")]
NOISE_POS = ["Khu vực phía nam nhà máy", "Khu vực phía tây nhà máy", "Khu vực phía bắc nhà máy",
             "Khu vực phía đông nhà máy"]
NOISE_POS_EN = ["The southern area of company", "The western area of company", "The northern area of company",
                "The eastern area of company"]
gio = lambda t: f"{t[:2]} giờ {t[3:]} phút"           # noqa: E731
TIME_VN = [f"Từ {gio(a)} đến {gio(b)}" for _k, a, b, _v in NOISE]
TIME_EN = [f"From {a} to {b}" for _k, a, b, _v in NOISE]

S1 = dict(kind="nt", cert_no=1, loai="nuoc thai", ky_hieu="NT1, NT2", kqtn_key="NT", word="chỉ tiêu",
          scope_vn="Lấy mẫu và giám định chất lượng nước thải", scope_en="Sampling and inspecting wastewater quality",
          procedure="QUATEST 3 3030:2025, N2.TC.N.06", equip=["hanna_hi98190", "hanna_hi98192"],
          standard_vn=STD_VN, standard_en=STD_EN, vi_tri="-", time="-", chi_tieu=CT_VN, chi_tieu_en=CT_EN,
          field_tbkq=["pH", "Nhiệt độ", "TDS"], params=FIELD + params(NAMES),
          rename=RENAME, order=ORDER, names_en=NAMES_EN, limits=LIMITS, member_limit=True, no_assessment=True,
          # ký hiệu (1) đổi thành (*) sau khi dựng (_star_header)
          limit_head="Mức quy định ^(1)", limit_head_en="Threshold ^(1)", member_times=True, limit_note="-",
          member_widths=[6, 27, 7, 20, 14, 14, 12],   # cột kết quả đủ "< 0,000002" (PCB mg/L)
          notes=[("(A)", "Các chỉ tiêu được chứng nhận VIMCERTS 078.", "Parameters are accredited by VIMCERTS 078."),
                 # (A) VIMCERTS đưa lên dòng đầu (AGENTS mục 3), giữ ký hiệu (A) như form 014
                 ("(*)", "Mức quy định tại tài liệu “Tiêu chuẩn chất lượng nước thải đầu vào nhà máy xử lý nước thải tập "
                         "trung Khu Công nghệ cao Thành phố Hồ Chí Minh” (ban hành theo Quyết định số 257/QĐ-KCNC ngày "
                         "24/12/2020 của Ban Quản lý Khu Công nghệ cao Thành phố Hồ Chí Minh).",
                  "Thresholds specified in “Standard for inlet waste water quality of Saigon Hi-Tech Park’s waste water "
                  "treatment plant” (Issued by Decision No. 257/QD-KCNC dated Dec 24th, 2020 of Management Board of Saigon "
                  "Hi-Tech Park)."),
                 ("(**)", "Giới hạn định lượng của phương pháp thử.", "Limit of quantification of method."),
                 ("(B)", f"Tổng Polychlorinated biphenyls được xác định dựa trên các chất có kí hiệu như sau: {PCB_LIST}.",
                  f"Total Polychlorinated biphenyls was determined based on the following compounds: {PCB_LIST}.")],
          members=[])
# Người dùng 30/11/2026 (chiều): "tách lại giúp tôi nước thải ra thành đầu ra và đầu vào riêng" -> /1 NT1 đầu vào,
# /2 NT2 đầu ra (mỗi chứng thư một cột kết quả, giữ khung form 014), /3 đo ồn.
NT1 = dict(ky_hieu="NT1", kqtn_key="NT1", time="10:55", vi_tri="Nước thải đầu vào hệ thống xử lý nước thải",
           vi_tri_en="Influent of the wastewater treatment system",
           field={"pH": "7,05", "Nhiệt độ": "31,4", "TDS": "414"}, photo=PHOTO("NT1.jpg"))
NT2 = dict(ky_hieu="NT2", kqtn_key="NT2", time="14:45", vi_tri="Nước thải đầu ra tại hố ga đấu nối Khu Công nghệ cao",
           vi_tri_en="Effluent at the connecting manhole to Saigon Hi-Tech Park sewer system",
           field={"pH": "7,48", "Nhiệt độ": "33,8", "TDS": "329"}, photo=PHOTO("NT2.jpeg"))
S1a = dict(S1, cert_no=1, loai="nuoc thai dau vao", ky_hieu="NT1", members=[NT1],
           vi_tri=NT1["vi_tri"], vi_tri_en=NT1["vi_tri_en"],   # người dùng 30/11: ô vị trí đang "-"
           member_widths=[6, 32, 8, 22, 16, 16])
S1b = dict(S1, cert_no=2, loai="nuoc thai dau ra", ky_hieu="NT2", members=[NT2],
           vi_tri=NT2["vi_tri"], vi_tri_en=NT2["vi_tri_en"],
           member_widths=[6, 32, 8, 22, 16, 16])
S2 = dict(kind="nt", cert_no=3, loai="tieng on", ky_hieu="VT1 – VT4", kqtn_key="ON", word="thông số",
          scope_vn="Đo tiếng ồn (mức áp suất âm tương đương theo trọng số A) tại các vị trí xung quanh nhà máy",
          scope_en="Measure noise (A-weighted equivalent sound pressure level) at specified locations surrounding the factory",
          procedure="QUATEST 3 3030:2025, N2.TC.02", equip=["rion_nl53"],
          standard_vn="QCVN 26:2010/BTNMT - Quy chuẩn kỹ thuật quốc gia về tiếng ồn",
          standard_en="QCVN 26:2010/BTNMT - National Technical Regulation on Noise",
          vi_tri="Khu vực xung quanh nhà máy", time="11:16 – 14:01", chi_tieu="Tiếng ồn", chi_tieu_en="Noise",
          members=[dict(ky_hieu=k, kqtn_key=k, time=TIME_VN[i], vi_tri=NOISE_POS[i], vi_tri_en=NOISE_POS_EN[i],
                        field={}, field_tbkq=[],
                        bckq_ref="- Kết quả đo tiếng ồn (VT1 – VT4): xem tại phiếu kết quả đo của máy Rion NL-53 (file "
                                 "Auto_0190 – 0193) in kèm hồ sơ;",
                        photo=PHOTO(f"{i + 1}.jpeg")) for i, (k, _a, _b, _v) in enumerate(NOISE)],
          member_times=True, photo_cm=7.5,
          rows=[dict(name=k, result=v) for k, _a, _b, v in NOISE],
          limits={k: "< 70 dBA" for k, _a, _b, _v in NOISE},
          cols=["name", "result", "limit"],
          headers=["Stt", "Vị trí đo", "Mức áp suất âm tương đương theo trọng số A, dBA",
                   "Mức quy định tại QCVN 26:2010/BTNMT ^(1)"],
          headers_en=["No.", "Code of location", "A weighted equivalent sound pressure level, dBA",
                      "Threshold specified by QCVN 26:2010/BTNMT ^(1)"],
          widths=[9, 21, 34, 36], limit_note="-",
          notes=[("(*)", "Mức quy định áp dụng cho khu vực thông thường trong khoảng thời gian từ 6 giờ đến 21 giờ.",
                  "Noise threshold applies to “normal areas” measured from 6 am to 9 pm."),
                 # form 014 (2025) ghi VIMCERTS 078; form 096118/2 (08/2026) + AGENTS mục 3: đo ồn -> VIAS 004
                 ("●", "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004.",
                  "The performance field is accredited to ISO 17020 - VIAS 004.")],
          intro="Kết quả đo độ ồn tại các khu vực nêu trên phù hợp với mức quy định tương ứng tại QCVN 26:2010/BTNMT.",
          intro_en="The noise measuring result of locations mentioned above complied with the respective threshold "
                   "specified in QCVN 26:2010/BTNMT.")

CONFIG = dict(
    code6="138167", loai="nuoc thai", kind="nt", en=True,
    cert_date="30/11/2026",                          # người dùng sửa tay trên Z 30/11/2026 13:54 (KQTN 26/11)
    client_vn=CLIENT, client_en="Jones Lang LaSalle Vietnam Company Limited",
    address_vn=ADDR, address_en="No. 37, Ton Duc Thang street, Sai Gon ward, Ho Chi Minh City",
    reg_date="30/10/2026", dates=["09/11/2026"], time_bckq="Ngày 09/11/2026 từ 10:30 đến 15:00",
    site_vn=SITE, site_en="Intel Products Vietnam Company Limited - Lot I2, D1 street, Saigon Hi-Tech Park, Tang Nhon Phu "
                          "ward, Ho Chi Minh City",
    scope_vn="Lấy mẫu và giám định chất lượng nước thải; đo tiếng ồn tại các vị trí xung quanh nhà máy",
    scope_bckq="Lấy mẫu và giám định chất lượng nước thải; đo tiếng ồn tại các vị trí xung quanh nhà máy",
    procedure="QUATEST 3 3030:2025, N2.TC.N.02, N2.TC.N.06",
    procedure_bckq="QUATEST 3 3030:2025, N2.TC.N.06, N2.TC.02",
    equip=["hanna_hi98190", "hanna_hi98192", "rion_nl53"], executor="Quân",
    witness_vn="chị Trần Thị Liễu Quyên – nhân viên EHS", witness_en="Ms. Tran Thi Lieu Quyen – EHS staff",
    kqtn_map={"MTTN26021355.01": "NT1", "MTTN26021355.03": "NT2"},
    req_date="26/11/2026",          # người dùng 26/11/2026: "lấy ngày yêu cầu cấp là ngày KQTN"
    no_highlight=True,              # người dùng 26/11/2026: "hồ sơ 138167 xóa tô vàng giúp tôi"
    field_devices={"pH": "Hanna HI 98190", "Nhiệt độ": "Hanna HI 98190", "TDS": "Hanna HI 98192"},
    bckq_notes=["- Số đo hiện trường ghi là trung bình 3 lần đo trên BBLM: NT1 pH 7,046/7,047/7,048, nhiệt độ 31,4 °C, "
                "TDS 0,414/0,415/0,414 g/L; NT2 pH 7,477/7,475/7,475, nhiệt độ 33,8 °C, TDS 0,329/0,330/0,329 g/L.",
                "- Đo ồn ngoài trời (BBLM dòng 03, 4 lần đo 30 phút, máy Rion NL-53, file Auto_0190 – 0193): LAeq "
                "56,7 / 54,2 / 56,4 / 61,4 dBA lúc 11:16 / 11:58 / 12:51 / 13:31 — xem chứng thư Q326D138167/3."],
    samples=[S1a, S1b, S2],
)


# ---------------- hậu xử lý theo form 014 ----------------
def _txt(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def _set(p, text):
    ts = list(p.iter(qn("w:t")))
    if ts:
        ts[0].text = text
        for t in ts[1:]:
            t.text = ""


def _sup(p, mark):
    """Thêm ký hiệu chỉ số trên cuối đoạn p (giữ định dạng run cuối)."""
    runs = p.findall(qn("w:r"))
    r = copy.deepcopy(runs[-1]) if runs else OxmlElement("w:r")
    for ch in list(r):
        if ch.tag != qn("w:rPr"):
            r.remove(ch)
    rp = r.find(qn("w:rPr"))
    if rp is None:
        rp = OxmlElement("w:rPr"); r.insert(0, rp)
    va = OxmlElement("w:vertAlign"); va.set(qn("w:val"), "superscript"); rp.append(va)
    t = OxmlElement("w:t"); t.text = f" {mark}"
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t); p.append(r)


def _mg(v):
    from decimal import Decimal
    m = re.match(r"^\s*(<\s*)?([\d,.]+)\s*$", v)
    if not m:
        return v
    sep = "." if "." in m.group(2) else ","
    x = format((Decimal(m.group(2).replace(",", ".")) / 1000).normalize(), "f").replace(".", sep)
    return ("< " if m.group(1) else "") + x


def _star_header(t):
    """Ký hiệu cột mức: nuoc_common chỉ đổi '^(1)' thành chỉ số trên -> đổi (1) thành (*) như form 014."""
    for tc in t._tbl.findall(qn("w:tr"))[0].findall(qn("w:tc")):
        for tt in tc.iter(qn("w:t")):
            if tt.text and "(1)" in tt.text:
                tt.text = tt.text.replace("(1)", "(*)")


def _result_table(d):
    return next(t for t in d.tables if t.rows and t.rows[0].cells[0].text.strip() in ("STT", "Stt", "No.", "No"))


def finish_nt(path, is_en):
    """/1: 'Độ pH'; tiêu đề cột chỉ tiêu (A); PCB một dòng tổng (B), µg/L -> mg/L; ký hiệu LOQ (2) -> (**)."""
    d = docx.Document(path)
    t = _result_table(d)
    trs = t._tbl.findall(qn("w:tr"))
    head = trs[0].findall(qn("w:tc"))[1]
    hp = head.findall(qn("w:p"))[0]
    if "(A)" not in _txt(head):
        _sup(hp, "(A)")
    for tr in trs[1:]:
        tcs = tr.findall(qn("w:tc"))
        name = _txt(tcs[1]).strip()
        if name == "pH" and not is_en:
            _set(tcs[1].findall(qn("w:p"))[0], "Độ pH")
        if name.startswith(("Hàm lượng tổng PCBs", "Total PCBs content")):
            ps = tcs[1].findall(qn("w:p"))
            for p in ps[1:]:
                tcs[1].remove(p)
            if is_en:
                _set(ps[0], "Total PCBs content")
            _sup(ps[0], "(B)")
            if "µg" in _txt(tcs[2]):
                _set(tcs[2].findall(qn("w:p"))[0], "mg/L")
            for tc in tcs[4:-1]:                       # cột kết quả từng mẫu: 1 giá trị (cấu tử đều KPH)
                ps = [p for p in tc.findall(qn("w:p")) if _txt(p).strip()]   # bỏ đoạn trống đầu nhóm
                if not ps:
                    continue
                v = _mg(_txt(ps[0]).strip())
                for p in tc.findall(qn("w:p")):
                    if p is not ps[0]:
                        tc.remove(p)
                _set(ps[0], v)
    _star_header(t)
    if is_en:   # EN: chỉ giữ tiêu đề + 2 dòng đầu liền nhau để bảng bắt đầu ở trang 2 như VN (tránh trang 2 trống ~20 %)
        for tr in trs[3:5]:
            for kn in list(tr.iter(qn("w:keepNext"))):
                kn.getparent().remove(kn)
    for r in t._tbl.iter(qn("w:r")):                  # ký hiệu giới hạn định lượng theo form: (**)
        rp = r.find(qn("w:rPr"))
        if rp is not None and rp.find(qn("w:vertAlign")) is not None:
            for tt in r.iter(qn("w:t")):
                if tt.text and tt.text.strip() == "(2)":
                    tt.text = tt.text.replace("(2)", "(**)")
    d.save(path)


def finish_noise(path, is_en):
    """/2 theo form 014 đo ồn: chữ 'lấy mẫu' -> 'đo', bảng vị trí 3 cột, giờ đo, chú thích ảnh VT1 – VT4, Đánh giá 1 câu."""
    d = docx.Document(path)
    body = d.element.body
    for p in list(body.iter(qn("w:p"))):
        t = _txt(p).strip()
        if t.startswith(("- Vị trí lấy mẫu và chỉ tiêu thử nghiệm", "- Sampling location and parameters")):
            _set(p, "- Noise measuring locations were specified by the representative of Jones Lang LaSalle Vietnam "
                    "Company Limited, detailed as follows:" if is_en else
                 f"- Vị trí thực hiện đo tiếng ồn do đại diện {CLIENT} chỉ định, cụ thể như sau:")
        elif t.startswith(("- Thông tin về quá trình lấy mẫu", "- Information on the sampling process")):
            p.getparent().remove(p)
        elif t.startswith(("- Hình ảnh vị trí lấy mẫu", "- Photo of sampling location")):
            _set(p, "- Photo of measuring locations:" if is_en else "- Hình ảnh các vị trí thực hiện:")
        elif t.startswith("+ ") and ("đạt" in t or "ompliant" in t):
            p.getparent().remove(p)
    loc = d.tables[1]._tbl
    for tr in loc.findall(qn("w:tr")):                 # bỏ cột "Chỉ tiêu thử nghiệm"
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) >= 4:
            tr.remove(tcs[3])
    grid = loc.find(qn("w:tblGrid"))
    gcs = grid.findall(qn("w:gridCol"))
    if len(gcs) >= 4:
        w = int(gcs[3].get(qn("w:w")))
        grid.remove(gcs[3])
        for gc in gcs[:3]:
            gc.set(qn("w:w"), str(int(gc.get(qn("w:w"))) + w // 3))
        for tr in loc.findall(qn("w:tr")):
            for tc, gc in zip(tr.findall(qn("w:tc")), grid.findall(qn("w:gridCol"))):
                tcw = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
                if tcw is not None:
                    tcw.set(qn("w:w"), gc.get(qn("w:w"))); tcw.set(qn("w:type"), "dxa")
    trs = loc.findall(qn("w:tr"))
    heads = (["Location of performance", "Code of location", "Measuring time"] if is_en
             else ["Vị trí thực hiện", "Kí hiệu vị trí", "Thời gian đo"])
    for tc, h in zip(trs[0].findall(qn("w:tc")), heads):
        _set(tc.findall(qn("w:p"))[0], h)
    if is_en:
        for tr, tm in zip(trs[1:], TIME_EN):
            _set(tr.findall(qn("w:tc"))[2].findall(qn("w:p"))[0], tm)
    _star_header(_result_table(d))
    k = 0                                              # chú thích ảnh VT1 – VT4 như form
    for t in d.tables:
        for tc in t._tbl.iter(qn("w:tc")):
            if next(tc.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"), None) is None:
                continue
            if k >= len(NOISE):
                break
            p0 = tc.findall(qn("w:p"))[-1]
            p = copy.deepcopy(p0)
            for r in list(p.findall(qn("w:r"))):
                p.remove(r)
            r = OxmlElement("w:r"); rp = OxmlElement("w:rPr")
            for tag in ("w:sz", "w:szCs"):                 # 13pt như thân văn bản (style ô ảnh 12pt)
                e = OxmlElement(tag); e.set(qn("w:val"), "26"); rp.append(e)
            r.append(rp)
            tt = OxmlElement("w:t"); tt.text = NOISE[k][0]; r.append(tt); p.append(r)
            p0.addnext(p)
            k += 1
    d.save(path)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=False)
    tb = sorted(glob.glob(os.path.join(IN, "TBKQ", f"TBKQ - * - [123] - * - {CODE}.docx")))
    tb = [f for f in tb if re.search(r" - (1 - nuoc thai dau vao|2 - nuoc thai dau ra|3 - tieng on) - ", f)]
    for f in tb:
        is_en = os.path.basename(f).startswith("TBKQ - en")
        (finish_noise if " - tieng on - " in f else finish_nt)(f, is_en)
    if a.pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        bckq = glob.glob(os.path.join(IN, "ThucHien", f"BCKQ - *{CODE}.docx"))
        PDFExporter(make_dossier(dict(CONFIG), None, None, False)).export_files(tb + bckq)
    from Core.Tools.qa_check import check_single_docx
    for f in tb:
        r = check_single_docx(f, code=CODE)
        print(r.get("status"), os.path.basename(f), [i for i in r.get("issues", []) if "Font Size" not in i][:5])
