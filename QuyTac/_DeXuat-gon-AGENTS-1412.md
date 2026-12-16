# Đề xuất gọn AGENTS.md (14/12/2026, Claude Code máy VietNH) — CHỈ ĐỀ XUẤT, chưa sửa AGENTS, KHÔNG gộp vào main

## Vì sao
- `AGENTS.md` hiện 271 KB (~70 000 token): mỗi phiên đọc hết tốn token, quy tắc chồng lớp (quy tắc cũ + "thay quy tắc …" + ngoại lệ), dễ đọc sót.
- Mục lớn nhất: 8C theo loại đối tượng 54 KB, 4 QA 24 KB, 13 KQTN / người ký 22 KB, 3 định dạng 21 KB, 10 kiến trúc 20 KB.

## Cách chia (giữ số mục 0–18 — code và tài liệu đang viện dẫn theo số)
| File | Nội dung | Ước tính |
|---|---|---|
| `AGENTS.md` (lõi, đọc mỗi phiên) | Mục 0 rút gọn (Z, khóa, xóa file, dữ liệu gốc, báo cáo 3 phần), 1 bảng tên file, 2, 3 (chỉ quy tắc, bỏ lịch sử), 5, 6, 9, 12 rút gọn, 13 phần "QUY TẮC FORM GỐC" + thứ tự nguồn + KQTN + người ký, 14 bảng thiết bị, 18. Mỗi mục còn lại giữ **1 – 3 dòng tóm tắt + đường dẫn** tới file chi tiết | ~70 – 80 KB |
| `QuyTac/8C-<loai>.md` | Mỗi loại đối tượng 1 file: `tu.md` (BSC, LAF, tủ hút, tem), `phong-sach.md`, `khi-nen.md`, `nuoc.md` (uống, NSH, thải, bùn thải), `vi-sinh.md`, `mtld.md` (kèm PMV) — chỉ đọc khi làm loại đó | 6 file, 5 – 15 KB |
| `QuyTac/4-QA.md` | Chi tiết từng nhãn lỗi `[…]` và cách sửa; AGENTS giữ danh sách lệnh QA bắt buộc trước khi chép Z | ~20 KB |
| `QuyTac/10-kien-truc.md` | Kiến trúc Core, bộ dựng YAML, danh sách hồ sơ đã chuyển (đợt 1 – 7) | ~20 KB |
| `QuyTac/16-17-context-data.md` | Context / khóa / lưu trữ / zdata / runlog | ~15 KB |
| `LuuTru/AGENTS-LichSuQuyTac.md` (trên Z) | Câu "thay quy tắc ngày …", "quy tắc cũ chỉ để tra", số liệu rà soát ("Rà 08/12/2026 trên 491 PDF…"), danh sách hồ sơ ví dụ dài | — |

## Nguyên tắc khi gọn
1. **Không đổi nghĩa quy tắc nào** — chỉ dời chỗ, bỏ phần lịch sử / ví dụ trùng. Mỗi quy tắc giữ ngày + lời người dùng chốt (1 câu).
2. Quy tắc đã bị thay → chỉ giữ bản mới trong AGENTS, bản cũ sang lịch sử (vd KPH 19/11 → 20/11; ngày yêu cầu cấp KQTN; header ngày BM201.05 → BM201.06; Edoc 2 file → 3 file).
3. `context.py dau-phien` in thêm 1 dòng: loại hồ sơ đang khóa → file `QuyTac/8C-<loai>.md` cần đọc.
4. Kiểm: script so danh sách câu "người dùng chốt dd/mm" trước / sau khi chia — không được mất câu nào.

## Các điểm cần Minh quyết trước khi làm
- Chấp nhận chia thành nhiều file (AI phải đọc thêm file theo loại hồ sơ) hay chỉ rút gọn trong 1 file?
- Lịch sử quy tắc để trên Z (`LuuTru`) hay trong git?
- Ai duyệt bản chia (so từng mục) trước khi gộp vào `main`?
