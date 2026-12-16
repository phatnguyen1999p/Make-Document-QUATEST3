# Bảng đối chiếu gọn AGENTS (16/12/2026): mục cũ → vị trí mới

Quy tắc gọn: **chuyển nguyên văn, không viết lại**. Lõi `AGENTS.md` giữ số mục 0–18; mục dài chỉ còn tóm tắt + đường dẫn. Đã kiểm bằng script: mọi dòng không trống của `AGENTS.md` cũ (789 dòng, 273 KB) xuất hiện nguyên văn trong `AGENTS.md` mới hoặc `QuyTac/*.md` (chỉ thiếu dòng "Phiên bản 16/12/2026 10:30" — đã chuyển lên đầu `LuuTru\AGENTS-LichSuPhienBan.md` trên Z theo mục 12).

| Mục cũ | Vị trí mới |
|---|---|
| Đầu file (blockquote) | `AGENTS.md` (dòng phiên bản mới; dòng cũ → Z `LuuTru\AGENTS-LichSuPhienBan.md`) |
| 0 — bullet "Ổ mạng Z:" (8,4 KB) | `QuyTac/0-chep-Z.md` (nguyên văn + bổ sung MTLĐ); lõi: tóm tắt 5 dòng |
| 0 — các bullet còn lại | `AGENTS.md` mục 0 (nguyên văn) + 8 quy tắc nền mới (a–h) |
| 1, 2, 5, 6, 9, 13, 18 | `AGENTS.md` (nguyên văn) |
| 3 | `QuyTac/3-dinh-dang.md` |
| 4 | `QuyTac/4-QA.md` |
| 7 | `QuyTac/7-BCKQ.md` |
| 8A | `QuyTac/8A-edoc.md` |
| 8B | `QuyTac/8B-tu-bsc-hepa.md` |
| 8C — bảng đối tượng | `QuyTac/8C-bang-doi-tuong.md` |
| 8C — nước (NU/NSH, nước thải, bùn thải, ô Chỉ tiêu thử nghiệm) | `QuyTac/8C-nuoc.md` |
| 8C — vi sinh K Pack | `QuyTac/8C-vi-sinh.md` |
| 8C — MTLĐ, vi khí hậu PMV | `QuyTac/8C-mtld.md` |
| 8C — máy đếm hạt, khí nén hiệu chỉnh | `QuyTac/8C-khi-nen.md` |
| 8C — tủ (mục 3 nội dung yêu cầu … tem tủ) | `QuyTac/8C-tu.md` |
| 8C — phòng sạch, hình vẽ, draw.io | `QuyTac/8C-phong-sach.md` |
| 10 | `QuyTac/10-kien-truc.md` |
| 11 | `QuyTac/11-excel-tinh-toan.md` |
| 12 — bullet "Kiểm tra phiên bản …" | `QuyTac/12-cap-nhat-phien-ban.md`; còn lại `AGENTS.md` (+ dòng `QuyTac\*.md` trong bản đồ tài liệu) |
| 14 | `QuyTac/14-thiet-bi-dia-chi.md` (bảng thiết bị) |
| 15 | `QuyTac/15-nguyen-tac-QA.md` |
| 16, 17 | `QuyTac/16-17-context-data.md` |

## 3 câu hỏi của đề xuất (`_DeXuat-gon-AGENTS-1412.md`) — phương án đã chọn (anh Phát duyệt 16/12/2026)
1. **Chia nhiều file** (không chỉ rút gọn trong 1 file): AI đọc lõi mỗi phiên + file `QuyTac/` theo loại hồ sơ / việc.
2. **Lịch sử quy tắc để trong git** (nguyên văn trong `QuyTac/`), không tạo file lịch sử riêng trên Z — các câu "thay quy tắc …", "quy tắc cũ chỉ để tra" giữ nguyên chỗ cũ; riêng dòng phiên bản cũ vẫn theo mục 12 (Z `LuuTru\AGENTS-LichSuPhienBan.md`). Lần gọn này **chưa** lược phần lịch sử trong câu chữ (để không rủi ro đổi nghĩa) — có thể lược dần sau.
3. **Duyệt trước khi gộp `main`:** anh Phát đã duyệt cả 4 việc trong prompt 16/12; bảng đối chiếu này + kiểm tự động "không mất dòng nào" là bằng chứng để soát lại.

## Loại hồ sơ → file `QuyTac/` cần đọc (bảng này do `context.py dau-phien` đọc và in ra đầu phiên — giữ đúng 2 cột)
| Loại hồ sơ | File cần đọc |
|---|---|
| chung (mọi hồ sơ) | 0-chep-Z.md, 3-dinh-dang.md, 4-QA.md, 7-BCKQ.md, 14-thiet-bi-dia-chi.md, 15-nguyen-tac-QA.md, 16-17-context-data.md |
| nước | 8C-nuoc.md, 8A-edoc.md |
| khí nén | 8C-khi-nen.md, 8C-bang-doi-tuong.md, 11-excel-tinh-toan.md |
| phòng sạch | 8C-phong-sach.md, 8C-khi-nen.md, 8C-vi-sinh.md, 8C-bang-doi-tuong.md, 11-excel-tinh-toan.md |
| tủ (BSC / LAF / tủ hút) | 8C-tu.md, 8B-tu-bsc-hepa.md, 8C-bang-doi-tuong.md, 11-excel-tinh-toan.md |
| vi sinh | 8C-vi-sinh.md |
| MTLĐ | 8C-mtld.md |
