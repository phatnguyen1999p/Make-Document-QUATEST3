# -*- coding: utf-8 -*-
"""
Số liệu chép tay từ scan `Input/20261122082542718.pdf` (36 trang BM3030.01 — Ghi chép giám định
tại hiện trường, QTMTLĐ 2026 QUATEST 3 – Khu thí nghiệm Cát Lái). AI đọc chữ viết tay 22/11/2026.

Mỗi vị trí: (phòng, khu vực / vị trí, trang, t °C, RH %, gió m/s, lux, file ồn, giờ bụi, CO2 ppm, ghi chú)
- None  = ô xám / không đo.
- "?"   trong ghi chú = AI đọc chưa chắc -> tô vàng trên TBKQ, cần người dùng xác nhận.
- Ồn: phiếu chỉ ghi TÊN FILE máy Rion -> chưa có số dBA (trừ C103 ghi "50,1/180").
- Bụi: phiếu chỉ ghi GIỜ đo máy Aerocet -> chưa có số mg/m³.
"""

P = []  # danh sách vị trí đo trực tiếp


def add(room, loc, page, t=None, rh=None, v=None, lux=None, noise=None, dust=None, co2=None,
        note="", uncertain=(), noise_val=None, date=None):
    P.append(dict(room=room, loc=loc, page=page, t=t, rh=rh, v=v, lux=lux, noise=noise,
                  dust=dust, co2=co2, note=note, uncertain=set(uncertain),
                  noise_val=noise_val, date=date))


# ---- QT (trang 3) ----
add("QT", "P304", 3, 26.7, 51.6, None, 339.7, "111", "10h07", 1061, note="phiếu ghi thêm B304 cạnh P304")
add("QT", "P304", 3, 26.6, 51.5, None, 331.8, None, "10h08", None,
    note="phiếu ghi bụi 10h48 - lúc đó máy đang ở SQ (10:44-10:49); máy có lần đo 10:08:31 giữa P304 (10:07) và P303 (10:10) -> 10h08?", uncertain=("dust",))
add("QT", "P303", 3, 26.3, 48.9, None, 489.7, "112", "10h10", 1042)
add("QT", "B201 (kho hóa chất)", 3, None, None, None, 329.1, "118", "10h57", 781)
add("QT", "Kho lưu mẫu", 3, None, None, None, 245.8)
add("QT", "C103 - khu vực bảo trì", 3, None, None, None, 541, "180", None, None,
    note="ô ồn ghi '50,1/180' -> 50,1 dBA, file 180?", uncertain=("noise",), noise_val=50.1)
add("QT", "C103 - khu vực bảo trì", 3, None, None, None, 516)
# ---- DH (trang 5) - nhiệt ẩm máy SK SATO, ánh sáng Testo 440 máy 2 ----
add("DH", "A301 - khu nhận mẫu", 5, 28.2, 61.3, None, 273.9, "160", "10h16", 515,
    note="lux ghi '2739' -> 273,9?", uncertain=("lux",))
add("DH", "A302", 5, 26.9, 48.7, None, 412.8)
add("DH", "A301", 5, None, None, None, 396)
add("DH", "A301", 5, None, None, None, 359)
add("DH", "A301", 5, None, None, None, 334)
# ---- RQ (trang 6) ----
add("RQ", "B206", 6, None, None, None, 340.3, note="lux đọc 340,3?", uncertain=("lux",))
# ---- PT (trang 7) ----
add("PT", "B210 - khu vực làm việc máy tính", 7, 28.6, 54.7, None, 340, "119", "11h03", 966)
add("PT", "B210 - khu vực làm việc máy tính", 7, None, None, None, 450)
add("PT", "B210 - khu vực làm việc máy tính", 7, None, None, None, 314.5)
add("PT", "B209 - bàn thao tác mẫu", 7, None, None, None, 403.5, note="'Kho' gạch, sửa B209")
add("PT", "(chưa ghi tên vị trí)", 7, 27.1, 50.3, None, 204.1, "120", None, None,
    note="dòng ghi chú cuối phiếu PT '27.1|50.3|204.1|120|1 ... 310'; file 120 = 18/11 11:09", uncertain=("loc",))
# ---- HTD (trang 8) ----
add("HTD", "A106 - bàn làm việc", 8, 28.1, 50.9, None, 515.7, "125", "14h03", 538)
add("HTD", "A106 - bàn làm việc", 8, 27.9, 51.7, None, 361.1, None, "14h06", 593, note="giờ bụi sửa đè, ghép 14:06", uncertain=("dust",))
add("HTD", "A106 - hệ thống hoàn lưu", 8, None, None, None, 109.4, None, "14h10", 616)
add("HTD", "A106 - vị trí thử nghiệm", 8, None, None, None, 315.9, None, "14h11", 571,
    note="số cũ gạch, ghi lại 315,9 lấn sang cột ồn", uncertain=("lux",))
add("HTD", "A106 - vị trí thử nghiệm", 8, None, None, None, 171.1, None, "14h13", 556, note="giờ bụi sửa đè, ghép 14:13", uncertain=("dust",))
add("HTD", "Phòng còn lại", 8, noise="126")
add("HTD", "Phòng còn lại", 8, noise="131")
add("HTD", "Kho 3B", 8, 28.2, 55.3, None, 645.0, "191", "15h30", 483, note="ghi ngoài bảng 'Kho 3B - HTD'; phiếu ghi file 151 (= KL 16:02 ngày 18/11), theo giờ 15h30 là file 191 (19/11 15:30)", uncertain=("noise",))
# ---- MT (trang 10) ----
add("MT", "A201 - anh Linh", 10, 27.8, 50.8, None, 443.4, None, None, 909)
add("MT", "A201 - chị Trang", 10, None, None, None, 404.1, None, None, 916)
add("MT", "A201 - chị Vân", 10, None, None, None, 369.9)
add("MT", "A201 - anh Chính", 10, None, None, None, 420.6)
add("MT", "A201 - bàn làm việc", 10, None, None, None, 460.7, note="lux 460,7 hoặc 400,7?", uncertain=("lux",))
add("MT", "A202 - anh Hào", 10, None, None, None, 589.5, None, "13h46", 849)
add("MT", "A202 - bàn máy tính", 10, None, None, None, 425.6)
add("MT", "A202 - bàn máy tính", 10, None, None, None, 382.4)
add("MT", "A203 - máy pH", 10, None, None, None, 356.1, None, None, 478)
add("MT", "A203 - máy vi tính", 10, None, None, None, 573.1)
add("MT", "A204 - khu làm việc hóa chất", 10, None, None, None, 427.7, "124", None, 531)
add("MT", "A203 - khu vực phá mẫu", 10, dust="13h42")
# ---- HO (trang 12) ----
add("HO", "A206", 12, 29.7, 55.4, None, 197.2)
add("HO", "A206", 12, None, None, None, 164.8)
add("HO", "A209 - thao tác cân mẫu", 12, 26.5, 40.8, None, 106.4, None, "13h15", 762,
    note="lux cũ gạch, ghi '1064' phía trên -> 106,4?", uncertain=("lux",))
add("HO", "A210 - đánh máy vi tính", 12, 25.3, 55.0, None, 407.7, None, None, 1193)
add("HO", "A210 - đánh máy vi tính", 12, None, None, None, 326.6, None, None, 1198)
add("HO", "A210 - đánh máy vi tính", 12, None, None, None, 395.3)
add("HO", "A207 - khu nung", 12, 29.4, 59.8, None, None, "121", note="file ồn 120 gạch, sửa 121")
add("HO", "A207 - thao tác mẫu", 12, None, None, None, 1235.1)
add("HO", "A206 - tủ hút", 12, noise="122")
# ---- DK (trang 14) ----
add("DK", "A102 - khu vực thao tác mẫu", 14, 28.1, 41.3, None, 870, "127", None, 539)
add("DK", "A102 - khu vực thao tác mẫu", 14, 28.5, 48.0, None, 825, "128", None, 565.2)
add("DK", "A102 - khu vực thao tác mẫu", 14, 28.2, 49.2, None, 1008, "129", None, 580)
add("DK", "A102 - khu vực thao tác mẫu", 14, 27.6, 49.7, None, 1146, "130", None, 552)
add("DK", "A102", 14, co2=524)
add("DK", "A102", 14, co2=516)
add("DK", "A102 - khu phá mẫu", 14, dust="14h37")
# ---- VS (trang 16-17) - ánh sáng Testo 440 máy 2 ----
for loc, lx, unc in [
    ("C104 → C109 - chị Nguyệt", 710.5, ""), ("C104 → C109 - chị Thủy", 765.1, ""),
    ("C104 → C109 - chị Mẫn", 653.3, ""), ("C104 → C109 - anh Thanh", 565.0, ""),
    ("C104 → C109 - chị Thư", 549.1, ""), ("C104 → C109 - anh Khánh", 711.2, ""),
    ("C104 → C109 - chị Hương Anh", 748.5, ""), ("C104 → C109 - chị Huyền Quyên", 744.6, ""),
    ("C104 → C109 - chị Trâm", 908.7, ""),
    ("Phòng tách chiết DNA - tách chiết", 1565.6, ""), ("Phòng tách chiết DNA - đo DNA", 1071.1, ""),
    ("Phòng PRE-PCR - tủ pha mix", 1440.2, "lux 1440,2?"),
    ("Phòng khuếch đại PCR", 1007.5, ""), ("Phòng khuếch đại PCR (VS0248?)", 905.7, "mã thiết bị đọc chưa chắc"),
    ("Phân tích sau PCR (VS0060)", 865.7, ""),
    ("Chuẩn bị hóa chất, môi trường - máy tính", 744.4, ""),
    ("Chuẩn bị hóa chất, môi trường - pha môi trường", 1091.6, ""),
    ("Chuẩn bị hóa chất, môi trường - chăm môi trường?", 1527.5, "chữ 'chăm/chia' môi trường chưa chắc"),
    ("Phòng rửa dụng cụ", 939.9, ""),
    ("Phòng phân tích 1 - bàn cân thực phẩm", 597.0, ""),
    ("Phòng phân tích 1 - bàn hút mẫu", 912.5, ""),
    ("Phòng phân tích 1 - bàn cân mỹ phẩm", 610.5, "ghi ngoài bảng"),
    ("Phòng phân tích 2 - bàn lọc nước", 1111.9, "ghi ngoài bảng"),
    ("Phòng phân tích - bàn hút mẫu", 834.2, ""),
    ("Phòng phân tích KQ - bàn đọc KQ", 821.4, "ghi chú trang 17"),
    ("Phòng phân tích KQ - máy Maldi TOF", 669.3, "ghi chú trang 17"),
    ("Phòng phân tích KQ - nhập KQ VS1.1", 557.1, "ghi chú trang 17"),
    ("Phòng phân tích KQ - nhập KQ VS2-PB", 521.9, "ghi chú trang 17"),
    ("Phòng phân tích KQ - nhập KQ VS1.2", 501.2, "ghi chú trang 17"),
    ("Phòng phân tích KQ - nhập KQ VS2-Nước", 585.5, "ghi chú trang 17"),
]:
    add("VS", loc, 16, lux=lx, note=unc, uncertain=(("lux",) if "?" in unc and "lux" in unc else ()))
# ---- SQ (trang 18) - khu vực in sẵn B204, ghi tay sửa C204 ----
add("SQ", "C204 - bàn máy tính", 18, 27.3, 62.3, None, 458.3, "114", "10h43", 577, note="in sẵn B204, sửa tay C204")
add("SQ", "C204 - bàn máy tính", 18, None, None, None, 329.1, "115", "10h44", 659)
add("SQ", "C204 - khu máy", 18, 26.4, 61.0, None, 629, "116", "10h47", 543)
add("SQ", "C204 - khu máy", 18, 27.3, 61.5, None, 614, "117", "10h48", None)
# ---- SQ (trang 19, ghi chú ngày 19/11/2026) - B204 ----
D19 = "19/11/2026"
add("SQ", "B204 - khu làm việc", 19, 26.2, 60.5, None, 369.6, "175", "13h18", 644, date=D19)
add("SQ", "B204 - thao tác mẫu", 19, 25.7, 65.3, None, 601.2, "176", "13h20", 650, date=D19)
add("SQ", "B204 - thao tác máy sắc ký LC/MS", 19, 25.5, 50.4, None, 340, "177", "13h22", 673, date=D19)
add("SQ", "B204 - máy sắc ký GC/MS", 19, 26.4, 51.7, None, 315.5, "178", "13h25", 576, date=D19)
add("SQ", "B204 - máy AAS", 19, 26.4, 54.3, None, 742.8, "179", "13h28", 844, date=D19,
    note="RH sửa đè, đọc 54,3", uncertain=("rh",))
# ---- TP (trang 20) ----
add("TP", "C204", 20, 27.4, 53.1, None, 481.7, None, "10h36", 1061, note="CO2 cũ gạch, ghi 1061")
add("TP", "C204 - khu vực cân TP-28", 20, 26.5, 54.7, None, 853.8)
add("TP", "Khu nung - bàn thao tác mẫu", 20, 28.8, 56.4, None, 485.1)
add("TP", "Khu nung - khu tủ hút khí độc", 20, 28.3, 58.7)
add("TP", "Khu nung - khu tủ hút khí độc", 20, 28.4, 56.6)
add("TP", "Khu nung - khu tủ hút khí độc", 20, 28.7, 55.8)
add("TP", "C208 - bàn để KQ", 20, None, None, None, 685.4, None, "10h35", 1163)
add("TP", "C204 - tủ lạnh", 20, noise="113")
# ---- DI (trang 23) - "Thử nghiệm điện - 2 phòng B002 - B003 bị ồn" ----
add("DI", "B005", 23, 26.0, 54.1, None, 784.4, "154", "09h44", 1040, note="CO2 cũ gạch, ghi 1040")
add("DI", "B004", 23, 26.3, 57.6, None, 477.5, "155", "09h50", 724)
add("DI", "B003", 23, 27.2, 54.3, None, 610.3, "157", "09h54", 1472)
add("DI", "B002", 23, 26.6, 49.7, None, 433.2, "158", "09h58", 1468)
# ---- CK (trang 24) - Thử nghiệm cơ ----
add("CK", "A008 - bàn nhận mẫu", 24, 26.8, 50.2, None, 746.5, "164", "10h39", 626,
    note="khu vực in sẵn A102, sửa tay '008' -> A008?", uncertain=("loc",))
add("CK", "A009", 24, 26.5, 59.7, None, 350.1, "162", "10h35", 675, note="sửa tay '009' -> A009?", uncertain=("loc",))
add("CK", "A008 - khu máy đo độ cứng", 24, 26.6, 50.7, None, 469.5, "166", "10h41", 648, uncertain=("loc",))
add("CK", "A009", 24, 26.9, 60.0, None, 343.4, "163", "10h37", 674, uncertain=("loc",))
add("CK", "A010 - phòng TP, khu làm việc", 24, 26.0, 57.2, None, 449.6, "167", "10h46", 824)
add("CK", "A010 - phòng TP", 24, None, None, None, 506.7)
add("CK", "A010 - phòng TP", 24, None, None, None, 444.2)
add("CK", "A010 - phòng TP", 24, None, None, None, 358.3)
add("CK", "Phòng TP - khu T.Phòng?", 24, None, None, None, 387.3, note="tên khu vực đọc chưa chắc", uncertain=("loc",))
add("CK", "Nhóm Cơ lý - P. Cơ lý", 24, 31.0, 47.7, None, 569.5, "189", "15h20", 507,  # phiếu ghi bụi 15h10; người dùng chốt 23/11/2026 lấy 15h20
    note="phiếu ghi file 169 (= XD 19/11 10:57) -> theo thứ tự file, có thể là 189 (19/11 15:20)", uncertain=("noise",))
# ---- XD (trang 25) ----
add("XD", "Khu thu mẫu", 25, 29.1, 62.1, None, 566.1, "168", "10h53", 480)
add("XD", "Khu làm việc", 25, 26.6, 55.7, None, 337.2, "169", "10h57", 596,
    note="lux 337,2?", uncertain=("lux",))
add("XD", "A003 - khu đo xi măng?", 25, 26.2, 64.4, None, 823, "170", "10h58", 823,
    note="ồn dải tần file 173; tên khu vực đọc chưa chắc", uncertain=("loc",))
add("XD", "A003 - khu làm việc", 25, 26.1, 63.1, None, 1071.7, "171", "10h59", 808,
    note="ồn dải tần file 172; lux 1071,7?", uncertain=("lux",))
add("XD", "Kho 3P - P. Xây dựng", 25, 27.4, 53.7, None, 585.2, "190", "15h24", 983, note="ghi ngoài bảng")
# ---- EC -> EE (trang 27) "Đổi thành EE -> EC đang dời" ----
add("EE", "Thử tủ lạnh", 27, 29.6, 49.6, None, 266, "182", "14h09", 561)
add("EE", "Thử máy lạnh", 27, 26.8, 51.2, None, 476, "183", "14h15", 608, note="CO2 cũ gạch, ghi 608")
add("EE", "C007", 27, 26.1, 47.9, None, 587.1, "184", "14h20", 719)
add("EE", "Phòng thử Tivi/LED", 27, 25.6, 56.8, None, 655.8, "185", "14h21", 711)
add("EE", "Phòng thử LED", 27, 25.6, 54.7, None, 481.5, "186", "14h23", 770, note="ghi ngoài bảng; CO2 770?", uncertain=("co2",))
add("EE", "(chưa ghi tên vị trí)", 27, 24.9, 56.2, None, 379.7, "187", "14h26", 692,
    note="dòng ghi ngoài bảng, không có tên vị trí", uncertain=("loc",))
# ---- DD (trang 28) - 04 phòng + 02 phòng ----
add("DD", "Khu vực chung", 28, 25.5, 63.1, None, 682.9, "142", "15h29", 1156)
add("DD", "Lầu 1 (*)", 28, 22.1, 55.3, None, 701.6, "143", "15h31", 1002)
add("DD", "Hiệu chuẩn cân mẫu", 28, 23.9, 38.9, None, 2990, "147", "15h45", 891,
    note="lux ghi '2990' (không dấu thập phân) - 2 990 hay 299,0?", uncertain=("lux",))
add("DD", "Phòng máy giao thoa laser", 28, 23.3, 40.5, None, 2291.4, "148", "15h49", 1192,
    note="lux ghi '22914' - 2 291,4 hay 229,14?", uncertain=("lux",))
add("DD", "Máy SIP", 28, 22.6, 41.0, None, 2222, "149", "15h52", 974,
    note="lux ghi '2222' - 2 222 hay 222,2?", uncertain=("lux",))
add("DD", "Máy CBMM", 28, 21.7, 42.2, None, 2109, "150", "15h56", 619,
    note="lux ghi '2109' - 2 109 hay 210,9?", uncertain=("lux",))
# ---- KL (trang 29) - có đo tốc độ gió ----
add("KL", "B110 - P. Làm việc chung", 29, 23.7, 58.2, 0.3, 673, "144", "15h34", 709)
add("KL", "B110 - P. Hiệu chuẩn KL", 29, 23.8, 64.7, 0.1, 641.6, "145", "15h39", 844)
add("KL", "B110 - P. Chuẩn dung tích", 29, None, 51.9, 0.05, 2043, "151", "16h02", 848,
    note="nhiệt độ sửa đè '20.?' không đọc được; lux '2043' - 2 043 hay 204,3?",
    uncertain=("t", "lux"))
add("KL", "B110 - P. Khối lượng", 29, 21.3, 53.9, 0.15, 1356, "152", "16h05", 985,
    note="lux sửa đè '1356/1358' - 1 356 hay 135,6?", uncertain=("lux",))
add("KL", "Kho 3B - P. Khối lượng", 29, 25.5, 50.1, None, 318, "188", "15h16", 740, note="ghi chú cuối trang")
# ---- CO (trang 30) - nhiệt ẩm SK SATO, ánh sáng Testo 440 máy 2, bụi 'P.MD 371'? ----
add("CO", "P306", 30, 25.9, 47.0, None, 682.2, "107", "9h33", 916)
add("CO", "P306", 30, 25.7, 47.7, None, 579, "108", "9h35", 1045)
add("CO", "P306", 30, 24.9, 48.1, None, 180, "109", "9h36", 916, note="lux 346 gạch, ghi 180?", uncertain=("lux",))
add("CO", "P306", 30, 24.8, 47.2, None, 475, "110", "9h37", None, note="lux 410 gạch, ghi 475")
# ---- NH (trang 31) - Rion MT59 ----
add("NH", "P301 (B301)", 31, 28.6, 41.8, None, 347.9, None, None, 730)
add("NH", "P301 (B301)", 31, None, None, None, 510.1)
add("NH", "P301 (B301)", 31, None, None, None, 363.2)
add("NH", "P301 (B301)", 31, None, None, None, 400.8)
add("NH", "P302 (B302)", 31, 26.7, 43.0, None, None, None, None, 743)
add("NH", "P302 - phòng máy", 31, noise="106")
for h in ("9h23", "9h25", "9h29", "9h30"):
    add("NH", "P301, P302", 31, dust=h, note="phiếu chỉ đánh dấu ✓ cột bụi; không ghi rõ P301 hay P302")
# ---- DE (trang 32) - 4 khu vực ----
add("DE", "Khu làm việc chung", 32, 23.9, 52.3, None, 705.9, "133", "14h59", 1368, note="t, RH số cũ gạch, ghi lại")
add("DE", "Hiệu chuẩn máy đo", 32, 24.9, 41.1, None, 745, "134", "15h01", 688)
add("DE", "Khu AH điện?", 32, 24.1, 53.9, None, 410.9, "135", "15h03", 1459, note="tên 'KA AH Điện' đọc chưa chắc", uncertain=("loc",))
add("DE", "Thử cao thế", 32, 24.4, 52.3, None, 242.5, "136", "15h06", 1327, note="lux 242,5 hay 248,5?", uncertain=("lux",))
# ---- HL (trang 33) ----
add("HL", "B106 - phòng làm việc", 33, 22.6, 57.2, None, 898, "137", "15h12", 793)
add("HL", "B106 - hiệu chuẩn gió", 33, 23.9, 54.5, None, 623.4, "138", "15h14", 748)
add("HL", "B106 - hiệu chuẩn cân sấy ẩm", 33, 23.4, 63.7, None, 571, "139", "15h21", 652)
add("HL", "B106 - hiệu chuẩn tỉ trọng kế", 33, 23.6, 71.8, None, 465.9, "140", "15h22", 762)
add("HL", "B106 - hiệu chuẩn nhóm nước", 33, 23.7, 63.8, None, 774, "141", "15h23", 789)
# ---- DT (trang 34) ----
add("DT", "DT", 34, 25.8, 50.1, None, 345)
add("DT", "DT", 34, 25.8, 51.2, None, 394.1)
add("DT", "DT", 34, 25.8, 51.4, None, 405.8)
# ---- IT-XT (trang 35) ----
add("IT-XT", "IT-XT", 35, None, None, None, 282, "132", None, 873)
add("IT-XT", "IT-XT", 35, None, None, None, 203)
add("IT-XT", "IT-XT", 35, None, None, None, 188.1)
# ---- Kho (trang 36) ----
add("Kho", "Kho", 36, 26.3, 49.0, None, 150)
# ---- Trang 2: ghi tay ngoài bảng kế hoạch ----
add("?", "Khu vực giữa xưởng B3", 2, 30.9, 60.2, None, 221.5, "192", "15h37", 475,
    note="ghi tay trang 2, không thuộc phòng nào; phiếu ghi file 152 (= KL), theo giờ 15h37 là file 192 (19/11)", uncertain=("loc", "noise"))

# Ngày đo theo phòng khi không có file ồn (None = chưa biết)
ROOM_DATE = {}

# Đo ồn theo dải tần
OCTAVE = [("DH", "A301 - khu nhận mẫu", "160"), ("XD", "A003 - khu đo xi măng?", "173"),
          ("XD", "A003 - khu làm việc", "172")]

# Kế hoạch lấy mẫu hơi khí độc (phiếu in sẵn, chưa ghi bơm / lưu lượng / giờ -> chưa lấy mẫu)
HKD = []
for room, area, chems in [
    ("QT", "B201 (kho hóa chất)", ["HCl", "HNO3", "H2SO4", "Butyl acetate", "Ethanol"]),
    ("HTD", "A106", ["HCl", "HNO3", "H2SO4", "Dietyl ether", "n-Hexan"]),
    ("HTD", "Phòng chuẩn bị mẫu", ["Heptan"]),
    ("HTD", "A106", ["Toluen", "Xylen", "Iso-Octan", "Acetone", "Etyl acetate"]),
    ("MT", "A204", ["HCl", "HNO3", "n-Hexan", "Dichloromethane", "Acetone", "Acetonitrile",
                     "Terbutyl methyl ether", "Chloroform", "n-Pentane"]),
    ("MT", "A204 - tủ hút", ["Hơi kim loại (Mn, Ni, Cd, Pb, Hg)"] * 2),
    ("HO", "A208", ["HCl"]), ("HO", "A207", ["HCl"]), ("HO", "A208", ["HNO3"]), ("HO", "A207", ["HNO3"]),
    ("HO", "A208", ["H2SO4"]), ("HO", "A207", ["H2SO4"]), ("HO", "A208", ["HF"]), ("HO", "A207", ["HF"]),
    ("DK", "A102", ["HCl"] * 3 + ["HNO3"] * 3 + ["HF"] + ["Toluen"] * 4),
    ("DK", "A102 - khu đo TBN", ["Chlorobenzen"]),
    ("DK", "A102", ["n-Pentane"]),
    ("SQ", "B204", ["HCl"] * 2 + ["HNO3"] * 2 + ["Methanol"] * 2 + ["Hơi kim loại (Mn, Ni, Cd, Pb, Hg)"] * 2),
    ("TP", "C207", ["HCl"] * 4 + ["HNO3"] * 3 + ["H2SO4"] * 2 + ["Dietyl ether"] * 4 + ["n-Hexan"] * 2
     + ["Toluen"] * 2 + ["Butyl acetate"] + ["Acetonitrile"] * 2 + ["Methanol"] * 2 + ["Etyl acetate"] * 2),
    ("TP", "C210", ["Hơi kim loại (Mn, Ni, Cd, Pb, Hg)"] * 2),
    ("XD", "Phòng XD", ["HCl"] * 2 + ["HNO3"] * 2 + ["H2SO4"] * 2),
    ("DI", "Khu vực cấp điện", ["Dầu khoáng"] * 2),
    ("CO", "P306", ["Dầu khoáng"] * 2),
    ("HL", "B106", ["Toluen"] * 2),
    ("Kho", "B101", ["Dầu khoáng"]),
]:
    for c in chems:
        HKD.append((room, area, c))

# Kế hoạch Ecgonomy (OWAS & vị trí lao động) - phiếu in sẵn, chưa ghi số đo
ECG = [("QT", "B201", "Võ Thanh Vũ")] + [("HTD", "A106", "")] * 4 + [("HO", "A208", "")] * 2 \
    + [("DK", "A102", "")] * 2 + [("VS", "C104 → C109", "")] * 6 + [("SQ", "B204", "")] * 2 \
    + [("TP", "C208", "")] * 3 + [("XD", "Phòng XD", "")] * 2 + [("DD", "DD", "")] * 2 \
    + [("KL", "B110", "")] * 2 + [("NH", "P302", "")] * 2 + [("HL", "B106", "")] + [("DT", "DT", "")] * 2

VISINH = [("RQ", "F107 → phòng mới RQ (B206?)", "Nấm mốc")]

# ----------------------------------------------------------------------------------------------
# Ecgonomy — chép tay từ `Hình ảnh Ecgonomy/20261123131957523.pdf` trên Z (ngày 19/11/2026), AI đọc 23/11/2026.
# Trang 1, 3: Bảng 1 (chiều cao bề mặt, khoảng cách mắt–vật, góc nhìn); trang 5, 7: Bảng 2 (ngồi);
# trang 9: Bảng 3 (đứng); trang 11, 13: OWAS; trang 15: bảng tra OWAS; trang chẵn trắng.
# ECG_POS: (VT, phòng, vị trí, người LĐ, tư thế, cao bề mặt cm, mắt–vật cm, góc nhìn đạt)
ECG_DATE = "19/11/2026"
ECG_POS = [
    (1, "NH", "C302", "Nguyễn Thị Mai Thảo", "Ngồi", 73, 70, True),
    (2, "NH", "C302", "Võ Ngọc Minh Luân", "Đứng", 91, 30, True),
    (3, "QT", "C304", "Nguyễn Thị Thanh Thảo", "Ngồi", 73, 40, True),
    (4, "TP", "C208", "Lê Thị Ái Trinh", "Ngồi", 73, 60, True),
    (5, "TP", "C209", "Lê Cao Trọng Tín", "Ngồi", 77, 40, True),
    (6, "TP", "C209", "Hoàng Anh Quốc", "Đứng", 77, 40, True),
    (7, "SQ", "B204", "Lê Phạm Thanh Hà", "Ngồi", 73, 45, True),
    (8, "SQ", "B204", "Nguyễn Văn Kiên", "Đứng", 78, 50, True),
    (9, "HO", "A208", "Võ Thùy An Phương", "Ngồi", 73, 55, True),
    (10, "HO", "A210", "Ngô Lưu Vinh", "Ngồi", 85, 60, True),
    (11, "HTD", "A106", "Nguyễn Văn Đoàn", "Ngồi", 81, 35, True),
    (12, "HTD", "A106", "Lâm Thị Hồng Mẫn", "Ngồi", 79, 40, True),
    (13, "HTD", "A106", "Huỳnh Thế Thiện", "Đứng", 89, 70, True),
    (14, "HTD", "A106", "Nguyễn Hữu Nghĩa", "Ngồi", 75, 45, True),
    (15, "DK", "A102", "Phùng Minh Trí", "Ngồi", 75, 50, True),
    (16, "DK", "A103", "Bùi Lê Nghiêm", "Đứng", 80, 40, True),
    (17, "HL", "B106", "Nguyễn Hoàng Ngọc", "Đứng", 80, 27, True),
    (18, "DD", "B108", "Lương Thị Phương Trà", "Ngồi", 73, 67, True),
    (19, "DD", "B108", "Trần Xuân Quang", "Ngồi", 81, 60, True),
    (20, "KL", "B110", "Lê Thị Hiền Lương", "Ngồi", 73, 70, True),
    (21, "KL", "B110", "Nguyễn Phương Thảo", "Ngồi", 73, 54, True),
    (22, "VS", "C104", "Chu Nguyễn Thanh", "Ngồi", 74, 75, True),
    (23, "VS", "C104", "Lê Văn Khánh", "Ngồi", 74, 55, True),
    (24, "VS", "C104", "Nguyễn Thị Lệ Quyên", "Ngồi", 76, 40, True),
    (25, "VS", "C104", "Nguyễn Hoàng Kim", "Ngồi", 81, 30, True),
    (26, "VS", "C104", "Trần Quốc Cường", "Đứng", 80, 50, True),
    (27, "VS", "C104", "Phùng Đức Duy", "Đứng", 80, 30, True),
    (28, "XD", "A006", "Hồ Thị Minh Vân", "Ngồi", 75, 60, True),
    (29, "XD", "A006", "Lê Hồng Hải", "Ngồi", 76, 30, True),
    (30, "DT", "B305", "Nguyễn Hồng Sơn", "Ngồi", 75, 50, True),
]
# Bảng 2 (ngồi): giá trị không đạt (cm) — vắng = đạt (rộng ≥ 60, sâu sàn ≥ 65, sâu gối ≥ 45)
ECG_SIT_FAIL = {10: {"san": 8, "goi": 8}, 11: {"san": 10, "goi": 10}, 12: {"goi": 8}, 25: {"goi": 9}}
# Bảng 3 (đứng): giá trị không đạt (cm) — vắng = đạt (sâu bàn chân ≥ 15, cao bàn chân ≥ 15, khoảng trống sau ≥ 90)
ECG_STAND_FAIL = {2: {"cao": 6}, 6: {"cao": 13}, 16: {"sau": 13}, 17: {"sau": 13}}
# OWAS: (lưng, tay, chân, vật nặng, nhóm) — mặc định (1, 1, 1, 1, 1)
ECG_OWAS = {2: (1, 1, 7, 1, 1), 6: (1, 1, 2, 1, 1), 8: (1, 1, 7, 1, 1), 13: (1, 1, 2, 1, 1),
            16: (1, 1, 2, 1, 1), 17: (1, 1, 2, 1, 1), 26: (1, 1, 2, 1, 1), 27: (1, 1, 2, 1, 1)}
ECG_NOTES = {
    8: "OWAS chân viết '7' đè số khác (2?) - đọc 7 (đi lại)",
    9: "Bảng 1: ô 'mắt-vật đạt' ghi '-' rồi ghi 55 ở cột không đạt",
    10: "Bảng 1: chiều cao 85 cm (ngồi 59-83) nhưng ghi ở cột ĐẠT -> tính KHÔNG ĐẠT theo số đo",
    17: "Bảng 1: tư thế 'Ngồi' gạch, sửa 'Đứng'",
}
