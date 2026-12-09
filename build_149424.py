# -*- coding: utf-8 -*-
r"""
Q326D149424 — Công ty Cổ phần Di truyền Y học — nước thải y tế 1 mẫu (QCVN 28:2010/BTNMT cột B, K = 1,2 theo form),
1 chứng thư (mã trần) + BCKQ. CHƯA CÓ KQTN (MTTN26023042, dự kiến 12/12/2026) -> bản khung, kết quả + phương pháp PTN
"………". Thay bản draft 20/11/2026 (`build_1494xx.py`) — nay đã có BBLM, PYC, ảnh và form mới. Cấu hình chung: build_149426.

Nguồn (chép từ Z `0.VIMCERTS078\Q326D149424 - Di truyền Y học - nước thải` về Input\149424, chỉ đọc):
  - `0. BBLM.pdf` (4 trang scan): ngày 25/11/2026, PYC Q326D149424 ngày 20/11/2026; đơn vị (in sẵn) "Công ty Cổ phần Di
    truyền học", 186-188 Nguyễn Duy Dương, phường Vườn Lài, Thành phố Hồ Chí Minh; "Lấy mẫu và giám định chất lượng nước
    thải"; địa điểm "Phòng xét nghiệm, tại địa chỉ nêu ở mục 3"; 09:35 – 09:50; thiết bị gạch; QUATEST3 3030:2025,
    N2.TC.N.06; theo hợp đồng QONV26017014; 01 mẫu 149424-NT "Vòi nước thải đầu ra của HTXL", không niêm phong, không đo
    hiện trường. Đại diện: Nguyễn Thành Luân; người thực hiện: Hoàng Minh.
  - `PYC-Q326D149424.N2.1.pdf` (MTTN26023042, nhận 23/11/2026, dự kiến trả 12/12/2026): 149424-NT (như 149426).
  - Form người dùng ở gốc thư mục Z: `3. TBKQ.docx` (giống form 149426, ghi chú mức "… cung cấp bởi đại diện Công ty TNHH
    Gene Solutions Lab"), `2. BCKQ.docx`.
  - Ảnh `0. vi tri\NT.jpg`.
  - MST 0314715087 (người dùng 09/12/2026): tax_helper — CÔNG TY CỔ PHẦN DI TRUYỀN Y HỌC (MEDIGENE), 186-188 Nguyễn Duy
    Dương, Phường Vườn Lài, TP Hồ Chí Minh, đang hoạt động — tên MST "Di truyền Y học" khác BBLM "Di truyền học".

Quyết định của người dùng: 20/11/2026 tên khách "CÔNG TY CỔ PHẦN DI TRUYỀN Y HỌC"; 01/12/2026 "chạy hồ sơ … mỗi hồ sơ đều
có form sẵn, chạy hồ sơ cập nhật form cho từng hồ sơ"; 09/12/2026: "tên theo BBLM, tô vàng, giữ K=1,2; MST 0314715087"
-> tên khách "Công ty Cổ phần Di truyền học" theo BBLM, tô vàng (MST ghi "Di truyền Y học"); mức K = 1,2 giữ; ngày yêu
cầu cấp KQTN = ngày trả kết quả trên KQTN (chưa có -> trống); form BM201.06, PDF tên DocHub.

Suy luận của AI (cần người dùng xác nhận) — tô vàng:
  1. (đã chốt 09/12/2026) Tên khách theo BBLM "Công ty Cổ phần Di truyền học", tô vàng.
  2. Mức QCVN 28:2010/BTNMT cột B, K = 1,2 theo form; ghi chú nguồn mức đổi sang đại diện Công ty Cổ phần Di truyền Y học
     (form chép từ 149426) — tô vàng.
  3. Địa điểm "Phòng xét nghiệm, tại địa chỉ nêu ở mục 3" -> ghi đủ "Phòng xét nghiệm của Công ty Cổ phần Di truyền Y học,
     số 186-188 Nguyễn Duy Dương, phường Vườn Lài, Thành phố Hồ Chí Minh".
  4. Ngày gửi mẫu = ngày BBLM 25/11/2026 (chưa có biên bản gửi mẫu).

Chạy:  python build_149424.py [--pdf]
"""
import argparse
from nuoc_common import run
from build_149426 import config, HCM

CLIENT = "Công ty Cổ phần Di truyền học"    # theo BBLM (người dùng 09/12/2026), tô vàng; MST ghi "Di truyền Y học"
ADDR = f"Số 186-188 Nguyễn Duy Dương, phường Vườn Lài, {HCM}"
CONFIG = config("149424", CLIENT, ADDR, f"Phòng xét nghiệm của {CLIENT}, {ADDR[0].lower() + ADDR[1:]}",
                "20/11/2026", "25/11/2026", "09:35", "09:50", "kqtn", "Nguyễn Thành Luân", hl_note=True)
CONFIG["highlight"] = CONFIG["highlight"] + [CLIENT]
CONFIG["highlight"] = CONFIG["highlight"] + [CLIENT]

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    run(CONFIG, pdf=a.pdf)
