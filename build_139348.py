# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D139348 - Công ty Cổ phần Công nghiệp PSI Việt Nam (12/11/2026) — khí nén, 1 chứng thư, chỉ lấy mẫu tổng
dầu tại KN3 (nhà máy Phenikaa Hòa Lạc). Bộ dựng chung: build_khinen_tong_dau.py.

Nguồn (Input/139348 — chép từ Z 16/11/2026, chỉ đọc):
  20261116172223146.pdf — tr. 1–2 BBLM BM3030.02: PYC Q326D139348 ngày 02/11/2026; địa chỉ "Ô 1A, lô 3, Cụm công nghiệp
      Lai Xá, xã Hoài Đức, Thành phố Hà Nội"; "Giám định chất lượng khí nén"; địa điểm (viết tay) "Nhà máy Nghiên cứu và
      Sản xuất Dược phẩm Phenikaa - Lô đất CN2-10, …, xã Hòa Lạc, Thành phố Hà Nội"; 10h30 – 15h30 ngày 12/11/2026; bộ
      lấy mẫu tổng dầu (Pall, ORBO); N2.TC.KN.01; báo giá QONV26016988; vị trí 1 "Phòng máy sấy hấp thụ - Sau bộ lọc
      cuối" lấy mẫu tổng dầu, 01, KN3; tr. 2 "Mã phòng: P1148", "Mã điểm: CA-P1216-02-I"; người thực hiện Nguyễn Tiến Phát.
      tr. 3 Ghi chép: hệ thống chạy, nhà xưởng không sản xuất (trạng thái nghỉ), "Máy Beko"; 7 bar / 0 bar; 35 / 1
      L/phút; 11h00 – 15h00; nhiệt độ khí 24,16 °C; Charcoal / Cassette KN3. tr. 4 trắng.
  Scan/Q326D139348 - PSI Việt Nam - scan.pdf — PKSCV, PYC (MST 0106088879; báo giá QONV26016988 ngày 30/10/2026; "Khí nén
      sạch – 01 điểm – Đo tổng hàm lượng dầu khí nén – Iso 8573"; chứng thư Việt-Anh; ngày dự kiến trả KQ trống), điều
      kiện chung, báo giá.
  KN3/BM00010–20.bmp — màn hình DP510 12/11/2026 (nhiệt độ khí 24,04 – 24,32 °C; phiếu ghi 24,16 °C).
  KN3.png — ảnh vị trí người dùng đánh dấu KN3.

Quyết định của người dùng (16/11/2026, trả lời hỏi gộp):
  - 01/12/2026 (người dùng sửa tay BCKQ trên Z, đưa vào script): ngày gửi mẫu 12/11/2026; ngày yêu cầu cấp KQTN =
    ngày từng phiếu KQTN.
  - 01/12/2026 (người dùng sửa tay TBKQ trên Z): ngày ban hành 01/12/2026; Ghi chú thêm "Phương pháp thực hiện theo
    ISO 8573 - 2 và ISO 8573 - 5.".
  - 01/12/2026 (khách góp ý bản nháp): mô tả EN "Desiccant Air Dryer Room - After the final filter - Room code: P1216,
    point code: CA-P1216-02-I" -> mã phòng P1216 (BBLM viết tay P1148), áp cả bản VN cho VN = EN.
  - Mô tả hệ thống khí nén: "Bỏ mục mô tả" (TBKQ bỏ đoạn; BCKQ ghi "Không có thông tin.").
  - Ảnh DP510: "Giữ chỉ tổng dầu" (chỉ lấy nhiệt độ khí cho N*, không mục điểm sương, thiết bị chỉ bộ lấy mẫu dầu).
  - Tên vị trí: "Giữ có mã" (mã phòng / mã điểm như BBLM tr. 2).
  - Chép Z: "Chờ KQTN".
  - 28/11/2026: "Điền dầu hơi trước" -> điền MTTN26022214 (dầu hơi KPH), dầu hạt + tổng dầu ………, ngày ban hành = ngày dựng;
    ngày gửi mẫu theo BBLM 12/11/2026; chép Z.

Suy luận của AI (cần người dùng xác nhận):
  - Chỉ tiêu tổng dầu; thiết bị chỉ bộ lấy mẫu tổng dầu; DP510 chỉ để lấy nhiệt độ khí cho N*.
  - Tên vị trí ghép mã phòng / mã điểm (BBLM tr. 2): mã phòng P1148 nhưng mã điểm ghi "CA-P1216-02-I" (khác số phòng)
    — giữ nguyên như chữ viết tay.
  - Tên EN theo MST ("PSI VIET NAM INDUSTRY JOINT STOCK COMPANY").
  - Chưa có KQTN -> ………; ngày yêu cầu cấp KQTN = 20/11/2026.
  - KQTN (01/12/2026): MTTN26022214.01 dầu hơi KN3 KPH (LOD 5 µg) ngày 27/11; .02 Blank KPH; HDTN26015034.01 dầu hạt KN3
    0,02 mg ngày 30/11 -> tổng dầu 0,0024 mg/m³ -> "< 0,01" Class 1; ban hành 30/11/2026; ngày gửi mẫu = ngày nhận mẫu
    KQTN 16/11 (chưa có biên bản gửi mẫu).

Chạy:  python build_139348.py [--pdf]
Chép Z: python Core/Tools/ai_files.py chep 139348 --ghi
"""
import os
import argparse
from build_khinen_tong_dau import Case, run, ClientInfo, WORKSPACE

INP = os.path.join(WORKSPACE, "Input", "139348")
FACTORY_VN = ("Nhà máy Nghiên cứu và Sản xuất Dược phẩm Phenikaa - Lô đất CN2-10, Khu công nghiệp Công nghệ cao 2, "
              "Khu công nghệ cao Hòa Lạc, xã Hòa Lạc, Thành phố Hà Nội")
FACTORY_EN = ("Phenikaa Pharmaceutical Research and Manufacturing Factory - Land lot CN2-10, Hi-Tech Industrial Park 2, "
              "Hoa Lac Hi-Tech Park, Hoa Lac commune, Ha Noi City")

CASE = Case(
    code6="139348",
    client=ClientInfo(
        name_vn="Công ty Cổ phần Công nghiệp PSI Việt Nam",
        name_en="PSI Viet Nam Industry Joint Stock Company",
        address_vn="Ô 1A, lô 3, Cụm công nghiệp Lai Xá, xã Hoài Đức, Thành phố Hà Nội",
        address_en="Plot 1A, lot 3, Lai Xa Industrial Cluster, Hoai Duc commune, Ha Noi City",
    ),
    location_vn=FACTORY_VN, location_en=FACTORY_EN,
    sym="KN3",
    name_vn="Phòng máy sấy hấp thụ - Sau bộ lọc cuối - Mã phòng: P1216, mã điểm: CA-P1216-02-I",
    name_en="Desiccant Air Dryer Room - After the final filter - Room code: P1216, point code: CA-P1216-02-I",
    cert_date="01/12/2026", method_note=True,     # người dùng sửa tay trên Z 01/12/2026
    reg_date="02/11/2026", sample_date="12/11/2026", start="10:30", end="15:30",
    oil_from="11:00", oil_to="15:00", gas_temp=24.16,
    photo=os.path.join(INP, "KN3.png"),
    scan_new=os.path.join(INP, "20261116172223146.pdf"),
    scan_khac=os.path.join(INP, "Scan", "Q326D139348 - PSI Việt Nam - scan.pdf"),
    kqtn={"aerosol": 20, "vapor": "< 5",            # HDTN26015034.01 KN3 0,02 mg (phát hiện); MTTN26022214.01 KPH (LOD 5 µg)
          "so_hat": "HDTN26015034.01", "so_hoi": "MTTN26022214.01",
          "ngay": "30/11/2026", "ngay_hat": "30/11/2026", "ngay_hoi": "27/11/2026",
          "ngay_nhan_mau": "16/11/2026",
          "ngay_gui": "12/11/2026", "yc_theo_kqtn": True},     # chưa có biên bản gửi mẫu -> ngày nhận mẫu trên KQTN (AGENTS 13)
)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    run(CASE, pdf=ap.parse_args().pdf)
