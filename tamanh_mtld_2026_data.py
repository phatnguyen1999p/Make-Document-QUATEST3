# -*- coding: utf-8 -*-
"""Số liệu chép tay từ phiếu ghi chép BM3030.01 (scan) — hồ sơ 146748, 149821 (QTMTLĐ Tâm Anh 2026).

Mỗi khu vực: t (°C), rh (%), v (m/s) đọc trên phiếu; ``noise`` = số file Rion NL-53 (Auto_xxxx);
``dust`` = giờ:phút hiển thị trên Temptop PMD 371 ghi trên phiếu; ``lux`` = (ký hiệu, Lux) 4 vị trí.
``unsure`` = ô chữ viết tay AI đọc chưa chắc (đưa vào danh sách hỏi người dùng).
"""

ROOMS_EN = {
    "Phòng Sinh hóa - Miễn dịch": "Biochemistry - Immunology room",
    "Phòng Huyết học - Truyền máu": "Hematology - Blood transfusion room",
    "Phòng Vi sinh - Ký sinh trùng": "Microbiology - Parasitology room",
    "Phòng Sinh học phân tử": "Molecular biology room",
    "Khu vực nhận mẫu bệnh phẩm": "Specimen reception area",
    "Phòng hành chính": "Administration room",
}

# ---------------------------------------------------------------------------------------------
# 146748 — BVĐK Tâm Anh TP.HCM, đo 21/11/2026 09:30–11:00 (scan 20261123133430584.pdf, trang 3–9)
# Ký hiệu KV theo sơ đồ 2025 (KV1–KV8) + KV9 mới (phòng hành chính).
# ---------------------------------------------------------------------------------------------
AREAS_146748 = [
    dict(room="Phòng Sinh hóa - Miễn dịch", kv="KV1", t=23.6, rh=53.6, v=0.24, noise="0194", dust="10h44",
         lux=[("SH1", 1063.6), ("SH2", 878.6), ("SH3", 713.2), ("SH4", 859.2)],
         unsure={"rh": "RH viết đè, đọc 53,6 (có thể 50,6)", "SH3": "SH3 chữ số đầu viết đè, đọc 713,2 (có thể 763,2)"}),
    dict(room="Phòng Sinh hóa - Miễn dịch", kv="KV2", t=23.4, rh=49.3, v=0.13, noise="0195", dust="10h45",
         lux=[("SH5", 1205.6), ("SH6", 969.8), ("SH7", 1008.5), ("SH8", 884.7)], unsure={}),
    dict(room="Phòng Sinh hóa - Miễn dịch", kv="KV3", t=23.4, rh=48.6, v=0.30, noise="0196", dust="10h46",
         lux=[("SH9", 800.0), ("SH10", 1119.7), ("SH11", 812.8), ("SH12", 813.9)], unsure={}),
    dict(room="Khu vực nhận mẫu bệnh phẩm", kv="KV4", t=25.1, rh=52.4, v=0.29, noise="0193", dust="10h43",
         lux=[("NM1", 1010.1), ("NM2", 1259.8), ("NM3", 1172.3), ("NM4", 1006.2)],
         unsure={"NM3": "NM3 số cũ gạch bỏ, ghi lại 1172,3 bên dưới (dấu *)",
                 "label": "phiếu không ghi ký hiệu vị trí phòng nhận mẫu -> AI đặt NM1–NM4 theo 2025"}),
    dict(room="Phòng Huyết học - Truyền máu", kv="KV5", t=23.5, rh=53.8, v=0.23, noise="0197", dust="10h49",
         lux=[("HH1", 1555.4), ("HH2", 609.7), ("HH3", 1105.0), ("HH4", 993.4)],
         unsure={"HH2": "HH2 đọc 609,7 (có thể 809,7)"}),
    dict(room="Phòng Sinh học phân tử", kv="KV6", t=23.0, rh=60.4, v=0.25, noise="0200", dust="10h50",
         lux=[("PCR1", 1331.5), ("PCR2", 1083.9), ("PCR3", 1005.6), ("PCR4", 862.8)], unsure={}),
    dict(room="Phòng Sinh học phân tử", kv="KV7", t=22.8, rh=52.7, v=0.16, noise="0201", dust="10h51",
         lux=[("TC1", 1196.2), ("TC2", 823.2), ("TC3", 1065.5), ("TC4", 1049.9)], unsure={}),
    dict(room="Phòng Vi sinh - Ký sinh trùng", kv="KV8", t=22.9, rh=48.9, v=0.14, noise="0202", dust="10h54",
         lux=[("VS1", 794.9), ("VS2", 1037.7), ("VS3", 1473.7), ("VS4", 759.3)], unsure={}),
    dict(room="Phòng hành chính", kv="KV9", t=23.6, rh=48.1, v=0.27, noise="0198", dust="10h55",
         lux=[("HC1", 749.3), ("HC2", 773.3), ("HC3", 1059.7), ("HC4", 935.7)], unsure={}),
]

# ---------------------------------------------------------------------------------------------
# 149821 — PKĐK Tâm Anh Quận 7, đo 21/11/2026 14:00–15:30 (scan 20261123133443060.pdf, trang 3–7)
# Phiếu không ghi ký hiệu vị trí -> VT1–VT5 theo 2025; độ sáng AI đặt NM1–4, SH1–8, HH1–4, VS1–4.
# ---------------------------------------------------------------------------------------------
AREAS_149821 = [
    dict(room="Khu vực nhận mẫu bệnh phẩm", kv="VT1", t=21.5, rh=58.7, v=0.21, noise="0203", dust="14h52",
         lux=[("NM1", 762.1), ("NM2", 895.8), ("NM3", 764.4), ("NM4", 756.8)],
         unsure={"noise": "file ồn ghi '2003' -> AI hiểu là 0203 (giờ máy 14:53, khớp giờ bụi 14h52)"}),
    dict(room="Phòng Sinh hóa - Miễn dịch", kv="VT2", t=21.6, rh=57.6, v=0.15, noise="0204", dust="14h56",
         lux=[("SH1", 845.2), ("SH2", 879.2), ("SH3", 639.2), ("SH4", 836.7)], unsure={}),
    dict(room="Phòng Sinh hóa - Miễn dịch", kv="VT3", t=21.7, rh=57.2, v=0.25, noise="0205", dust="14h58",
         lux=[("SH5", 729.3), ("SH6", 776.3), ("SH7", 791.1), ("SH8", 812.9)], unsure={}),
    dict(room="Phòng Huyết học - Truyền máu", kv="VT4", t=22.6, rh=51.8, v=0.18, noise="0206", dust="15h03",
         lux=[("HH1", 807.5), ("HH2", 790.7), ("HH3", 1421.4), ("HH4", 854.5)], unsure={}),
    dict(room="Phòng Vi sinh - Ký sinh trùng", kv="VT5", t=22.5, rh=59.8, v=0.16, noise="0207", dust="15h06",
         lux=[("VS1", 693.3), ("VS2", 806.4), ("VS3", 670.0), ("VS4", 991.4)],
         unsure={"VS2": "VS2 có nét gạch trước số, đọc 806,4", "VS3": "VS3 chữ số viết đè, đọc 670,0 (có thể 680,0)"}),
]
