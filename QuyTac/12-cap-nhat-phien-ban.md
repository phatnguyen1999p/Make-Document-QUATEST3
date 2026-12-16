# Mục 12 — Kiểm tra phiên bản / tải bản mới đầu phiên (chi tiết)

<!-- Chuyển NGUYÊN VĂN từ AGENTS.md ngày 16/12/2026 (gọn AGENTS — không đổi nghĩa quy tắc nào). Lõi AGENTS.md giữ tóm tắt + đường dẫn; số mục giữ nguyên để code / tài liệu viện dẫn. -->

## 12. (trích)

- **Kiểm tra phiên bản và tải bản mới nhất đầu phiên** (người dùng yêu cầu 20/11/2026 — nhiều máy cùng dùng repo, máy nào cũng phải chạy code / quy tắc mới nhất trước khi làm hồ sơ): bước đầu của `dau-phien` (`Core/Tools/cap_nhat.py`; chạy riêng `context.py cap-nhat`) `git fetch origin`, rồi:
  - nhánh đang sau upstream, không có commit chưa đẩy, không có file đã theo dõi đang sửa → **tự tải** (`git merge --ff-only`), phần còn lại của `dau-phien` chạy bằng code mới;
  - không tải được (có commit / file đang sửa, mất mạng) → `[CẢNH BÁO] [Phiên bản]` kèm lý do → **báo người dùng trước khi làm hồ sơ**, không tự `stash`, `reset`, `checkout`;
  - nhánh khác `main` thiếu commit của `origin/main` → cảnh báo, hỏi người dùng có chuyển về / merge `main` không (không tự chuyển nhánh);
  - dòng phiên bản AGENTS.md trên máy cũ hơn `origin/main` → cảnh báo, đọc quy tắc mới trước khi làm.
  - **Kiểm tra lại mỗi giờ trong phiên** (người dùng yêu cầu 20/11/2026: "đầu mỗi ngày hoặc mỗi giờ kiểm tra lại cập nhật" — phiên để mở qua ngày / mở lại phiên cũ cũng phải nhận bản mới): hook UserPromptSubmit của plugin `lamkq` (từ 0.6.0) gọi `python Core/Tools/cap_nhat.py --neu-qua 60` mỗi lần người dùng nhắn; chỉ chạy khi lần kiểm tra trước (giờ ghi ở `.git/lamkq_cap_nhat.txt`, riêng từng máy; `dau-phien` cũng ghi) đã quá **60 phút** (`LAMKQ_CAP_NHAT_PHUT` để đổi), chưa tới hạn thì im lặng. Kết quả như bước đầu phiên; tải về mà AGENTS.md đổi → `[CẢNH BÁO] [Phiên bản] AGENTS.md vừa đổi` kèm lệnh `git diff` → **AI đọc lại phần khác nhau trước khi làm tiếp**. Đang dở thay đổi trên file đã theo dõi thì không tải (cảnh báo mỗi giờ tới khi commit / đẩy).
  - Hook plugin `lamkq` (từ 0.5.0) so phiên bản plugin đang cài với `CongCu/lamkq-marketplace/lamkq` trong repo → `[CẢNH BÁO] [Plugin]` thì nhắc người dùng chạy `/plugin marketplace update lamkq-marketplace`, cập nhật plugin, mở lại phiên. Sửa plugin → tăng `version` ở `plugin.json` và cả hai `marketplace.json`.
