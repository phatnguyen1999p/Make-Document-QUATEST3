---
name: lam-ho-so
description: Quy trình làm một hồ sơ giám định "Làm KQ" (QUATEST 3) — BCKQ, TBKQ VN/EN, phiếu tính toán Excel, tem tủ, PDF; gồm cả hồ sơ nước uống, nước sinh hoạt, nước thải, nước dưới đất, bùn thải / chất thải. Dùng khi người dùng giao một hồ sơ theo 6 số (vd "làm hồ sơ 139329", "dựng lại 137058", "KQTN về rồi"), hoặc hỏi tiến độ một hồ sơ.
---

# Làm một hồ sơ "Làm KQ"

Nguồn quy tắc duy nhất là `AGENTS.md` ở gốc dự án (ưu tiên cao nhất). Skill này chỉ là thứ tự các bước, **không** thay thế AGENTS.md — gặp chỗ khác nhau thì theo AGENTS.md.

## Thứ tự

1. **Đầu phiên** — hook của plugin đã chạy `python Core/Tools/context.py dau-phien` và in **nhãn phiên** (`<máy>-<HHMM>-<4 ký tự>`). Không thấy bản tóm tắt trong ngữ cảnh thì tự chạy lệnh đó. Không đọc file lưu trữ, **trừ** sổ lỗi: mục "Sổ lỗi đã gặp" trong `2026\Claude - Work\LuuTru\LoiDaSua.md` trên Z (đầu AGENTS). Context, khóa nằm trên Z (AGENTS mục 16) — hook báo `[LỖI] Không truy cập được Z` thì dừng, báo người dùng.
2. **Khóa hồ sơ** (AGENTS mục 0, 16): `python Core/Tools/context.py khoa <6 số> --ai <nhãn>`.
   - `[KHÓA BẬN]` → dừng, báo người dùng; không dựng, không chép Z.
   - Hồ sơ mới: `moi <6 số> --khach "…" --doi-tuong "…" --ai <nhãn>`. Hồ sơ đã lưu trữ: `mo <6 số> --ai <nhãn>` rồi đọc file lưu trữ nó trỏ tới.
   - Đọc **chỉ** file context của hồ sơ: `<thư mục hồ sơ trên Z>\Claude - Work\<6 số>.md` (`context.py duong-dan <6 số>` in đường dẫn). Khóa nằm trên Z nên máy khác đang làm cũng báo `[KHÓA BẬN]`.
3. **Lấy đầu vào** — hồ sơ trên Z: tìm thư mục bằng wildcard 6 số (AGENTS mục 0), chép scan / ảnh / `Data Do` / KQTN về `Input\<6 số>\` (chỉ đọc). Không thấy hoặc trùng nhiều thư mục → hỏi.
4. **Đọc hồ sơ** (mục 13): BBLM trước, rồi PYC, phiếu ghi chép, nhãn tủ trong ảnh, KQTN. Lệch thông tin khách hàng giữa các nguồn → **không tự sửa**, ghi vào `Cần người dùng quyết`, không áp tiền lệ hồ sơ khác.
   - **Tính toán có sẵn của người dùng** (mục 11): trước khi dùng bất kỳ Excel / phiếu tính toán nào người dùng để trong hồ sơ, chạy `python Core/Tools/tinh_toan_san.py <6 số> [--z]` (`lam.py` cũng tự in). LOẠI → không dùng số liệu, tính lại từ scan (OCR) hoặc hỏi; KIỂM TRA → soát 2 – 3 số mốc với scan, không chép mã / ngày / tên cũ sang kết quả. Người dùng chốt dùng → khóa `tinh_toan_san:` trong `HoSo/<6 số>.yaml`.
   - **Đối chiếu khách hàng với mã số thuế** (mục 15, bắt buộc trước khi dựng): lấy MST trên PYC / GCN / PO / báo giá, chạy `python Core/Tools/tax_helper.py --mst <MST> --name "<tên trên PYC/BBLM>" --addr "<địa chỉ trên PYC/BBLM>"`. Chỉ khác cách viết → chuẩn hóa; lệch số nhà / tên đường / tên công ty / MST ngừng hoạt động → đưa vào câu hỏi gộp. Địa chỉ MST là trụ sở (mục 1 Table 0), Địa điểm giám định vẫn theo BBLM. Không có MST → hỏi người dùng. Ghi MST + kết quả vào khối Nguồn của `mo_ta` trong `HoSo/<6 số>.yaml` (hoặc docstring script hồ sơ).
5. **Dựng** (mục 10):
   - **Loại đã có bộ dựng chung** (02/12/2026: nước — `bo_dung: nuoc`; khí nén chỉ lấy tổng dầu — `bo_dung: khinen_tong_dau`; tủ BSC / LAF / tủ cấy / tủ hút — `bo_dung: tu`; khí nén đầy đủ (hạt, điểm sương, tổng dầu, vi sinh) — `bo_dung: khinen`; phòng sạch thông thường (bụi AeroTrak, nhiệt ẩm, ồn, chênh áp, lưu lượng / ACH; 12/12/2026) — `bo_dung: phongsach`, mẫu `HoSo/146815.yaml` (chỉ bụi), `HoSo/138143.yaml` (đủ chỉ tiêu, draw.io); khuôn `cau_hinh` ở docstring `Core/Engines/<bộ dựng>.py`): **không** viết `build_<6 số>.py`. Hồ sơ **nước**: sinh khung `python lam.py <6 số> --moi --tu <6 số mẫu cùng khách / loại> --ghi` (khung giữ chỉ tiêu / mức / form, ô riêng thành `………`) rồi chỉ điền ô `………` — không viết YAML từ đầu (người dùng 11/12/2026: hạn chế token). Loại khác: tạo `HoSo/<6 số>.yaml` (chép từ hồ sơ gần nhất cùng loại trong `HoSo/`, thay hết số liệu: `mo_ta` 4 khối Nguồn → Quyết định → Suy luận → Chạy, `cau_hinh` dữ liệu), chạy `python lam.py <6 số> [--pdf]`. Điểm riêng của hồ sơ → tùy chọn của bộ dựng, không code riêng.
   - Loại khác: `Dossier` + `DossierRunner`, hoặc `build_<6 số>.py` theo mẫu gần nhất (docstring 4 khối). Luôn `network_dir=""`.
   - **Data hồ sơ trên Z** (AGENTS mục 17): YAML / script / OCR của hồ sơ có bản gốc ở `<thư mục hồ sơ Z>\Claude - Work\data\`; `lam.py` tự kéo / đẩy. `lam.py` **DỪNG** khi bản máy này khác bản Z (`Z MỚI HƠN`, `LỆCH`) → báo người dùng chọn `zdata.py keo <6 số> --ghi` (lấy bản Z) hay `zdata.py day <6 số> --ghi --de` (lấy bản máy này), không tự chọn. Script chạy thẳng: `zdata.py kiem <6 số>` trước, `zdata.py day <6 số> --ghi` sau khi sửa.
   - **Tiền lệ ưu tiên** (AGENTS mục 13): cách ghi / sửa số liệu đã có tiền lệ (context, YAML hồ sơ cùng khách, AGENTS) thì theo tiền lệ; câu trả lời mới khác tiền lệ → nêu tiền lệ (hồ sơ, ngày, ai quyết), hỏi giữ hay đổi. Thông tin khách hàng lệch nguồn thì **không** áp tiền lệ (mục 0).
   - **Edoc** (mục 8A): hồ sơ nước — bộ dựng tự tách scan ở gốc `Input\<6 số>\` (BBLM, PYC, YCTN, báo giá…; bỏ phiếu KQTN) ra `TBKQ\Edoc\<6 số> - BBLM / Ghi Chep / Khac.pdf`; chạy riêng `python Core/Tools/scan_splitter.py "Input\<6 số>" --goc`. Bộ tủ / khí nén: khóa `edoc` trong YAML.
6. **Gom câu hỏi một lần** (mục 15): sau lần dựng đầu, liệt kê mọi điểm cần người dùng quyết, bỏ điểm đã có quy tắc mặc định (ngày ban hành mục 2, tên máy mục 14), hỏi gộp.
7. **QA** (mục 4): đóng mọi file của hồ sơ trước khi chạy; `python Core\Tools\qa_check.py final-check <path> --code <mã>` (thư mục hồ sơ: chỉ kiểm DOCX kết quả trong `TBKQ\`, `ThucHien\`; đầu ra gọn — `--day-du` khi cần đủ) phải `[CLEAN]` (còn chờ KQTN / số liệu: `[CHO_SO_LIEU]` — mọi ô `………` tô vàng — vẫn chép Z, AGENTS mục 0); điền / cập nhật KQTN xong thì **dò lại** từng ô theo tên chỉ tiêu + ký hiệu mẫu trên DOCX đã dựng (`python Core/Tools/doi_chieu_kqtn.py …`, AGENTS mục 13); xuất PDF lại sau mỗi lần dựng; soát PDF bằng mắt (bìa 1 trang, VN = EN số trang và chỗ ngắt). `final-check` gồm cả **QA chéo** (`Core/Tools/qa_cheo.py`, AGENTS mục 4): VN ↔ EN, TBKQ ↔ BCKQ ↔ Excel, ngưỡng tủ / phòng sạch / khí nén (`Core/Data/nguong_tieu_chuan.yaml`), hiệu chuẩn còn hạn ở ngày đo, thứ tự ngày + "KQTN có trễ hạn", chỉ tiêu 9.1 = bảng kết quả, Edoc, tem tủ — lỗi phải sửa (hoặc hỏi người dùng nếu là số liệu / quyết định), cảnh báo thì soát.
8. **Chép lên Z** → dùng skill `chep-z`. Mọi lần chép (kể cả hồ sơ cũ chạy lại khi KQTN về) áp tên thư mục `<mã> - TBKQ`, `<mã> - Thuc Hien` (tự đổi tên) rồi `python Core\Tools\qa_check.py z-folder <6 số>` phải `[CLEAN]`; `[Z Folder Duplicate]` → hỏi người dùng gộp (AGENTS mục 0, 05/12/2026).
9. **Ghi lại và trả khóa** (mục 16): sửa 3 dòng đầu `Trạng thái` / `Bước tiếp` / `Cần người dùng quyết` + dòng trên cùng bảng Nhật ký của file context hồ sơ trên Z; rồi `context.py tra <6 số> --ai <nhãn>`.
10. **Báo cáo cuối — 3 phần** (AGENTS mục 0, 08/12/2026), mỗi ý một dòng, nêu file / ô / số cụ thể:
    - **Tìm thấy** (what found): lệch thông tin khách hàng giữa nguồn, số liệu / chữ viết tay nghi vấn, tính toán có sẵn mang số hồ sơ khác, lỗi QA đã gặp và nguyên nhân, file cũ còn sót.
    - **Đã làm được** (what worked): file đã tạo / sửa, đã lên Z chưa, kết quả `final-check` / `check-pdf` / `z-folder`, quyết định người dùng đã áp.
    - **Còn thiếu / Tiếp theo** (what missed / what next): ô `………` còn vàng, lỗi / cảnh báo chưa xử lý, câu hỏi cần người dùng quyết, việc chưa làm — chép vào `Bước tiếp` / `Cần người dùng quyết` của file context hồ sơ.

## Ghi nhớ đi theo plugin

Các ý dưới đây trước chỉ nằm trong bộ nhớ Claude của máy N2-PHAT; đưa vào đây để máy khác cũng biết. Đã có trong AGENTS.md thì theo AGENTS.md.

- Ngày ban hành = ngày hiện tại cho mọi hồ sơ, kể cả có KQTN (`Dossier` tự đặt `issue_date()`), tự cập nhật cả khi dựng lại, không hỏi lại (mục 2, 01/12/2026).
- **Form BM201.06 (02/12/2026, mục 2):** header TBKQ (bìa + phụ lục) chỉ `Số: <số chứng thư>`, **không ghi ngày**; nền `GIAY TIEU DE*.pdf` (cả `Source Code\UpChungThu\UpChungThu` lẫn `CongCu/UpChungThu`) **không còn nhãn `Ngày:` / `Date:`** (người dùng 08/12/2026 "Bỏ nhãn Ngày") — vùng ngày / QR để trống cho Odoo đóng. PDF còn nhãn (dựng 02–07/12) → `lam.py <6 số> --pdf` lại rồi chép Z. Báo cáo QTMTLĐ form riêng (Cát Lái) giữ ngày + nền cũ BM201.05; chứng thư MTLĐ dựng theo form chứng thư (Tâm Anh 146748, 149821) theo form mới như mọi TBKQ. Dự phòng form cũ: `$env:LAMKQ_HEADER_NGAY = "1"` hoặc `header_ngay=True`. UpChungThu bỏ QA ngày, bỏ chọn "Cập nhật Ngày".
- **Tên PDF TBKQ theo Odoo (02/12/2026, mục 1):** `<mã>[.xx][-EN|-VE].pdf` — `/1` → `Q326D108001.01.pdf`, `/1/E` → `Q326D108001.01-EN.pdf`, mã trần → `Q326D108001.pdf`; `PDFExporter` tự đổi tên theo số chứng thư ở header. DOCX giữ tên cũ; MTLĐ, bản `/R` giữ tên cũ. Hai chứng thư cùng số → `[Tên Odoo trùng]`, báo người dùng (hồ sơ nhiều nhóm cùng mã đánh số nối tiếp, vd 139329 tủ /1–/2, nước /3–/9).
- Hỏi gộp một lần mọi điểm cần người dùng quyết (mục 15).
- KQTN vi sinh ghi `< 1` → mọi nơi ghi `< 1`, không ghi `0`, cả cột CFU/đĩa của phiếu tính toán (mục 13).
- Khách hàng quen: xem `references/khach-quen.md`.
- Hồ sơ nước / nước thải / nước dưới đất / bùn thải / chất thải (bộ dựng chung `nuoc` — `HoSo/<6 số>.yaml` + `python lam.py <6 số>`): đọc `references/ho-so-nuoc.md` trước khi dựng.
