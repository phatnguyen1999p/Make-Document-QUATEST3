---
name: setup-may-moi
description: Cài đặt và kiểm tra môi trường "Làm KQ" trên một PC mới (Python, Word/Excel COM, draw.io, Windows OCR, ổ Z, công cụ trong CongCu). Dùng khi người dùng nói "setup máy mới", "cài Làm KQ cho máy này", "kiểm tra môi trường".
---

# Setup PC mới cho "Làm KQ"

Trong lúc setup: **không** sửa code trong `Core/`, không xóa file, không ghi gì lên Z, không chạy `build_<6 số>.py` thật (chỉ chạy thử trong `%TEMP%`). Hướng dẫn đầy đủ hơn: `SETUP-MOI-TRUONG-MOI.md` ở gốc dự án.

## 1. Vị trí và đọc trước

- Dự án nên ở `C:\Users\<user>\Desktop\Source\Làm KQ`. Đọc `AGENTS.md`, `README.md`; chạy `python Core/Tools/context.py xem` (chỉ in).

## 2. Python

- Python ≥ 3.9: `pip install -e .` ở gốc dự án (theo `pyproject.toml`).
- Thử import: `docx, openpyxl, fitz, lxml, win32com.client, PIL, matplotlib, xlrd, PyPDF2`. pywin32 lỗi → chạy postinstall của pywin32.
- `pip install -r CongCu\AutoAddImage\requirements.txt` nếu thiếu gói.
- Python không nằm trên PATH → đặt biến `LAMKQ_PYTHON` trỏ vào `python.exe` (hook của plugin và các `chay_*.ps1` cần `python`).

## 3. Công cụ — dùng bản trong `CongCu\` (người dùng chốt 16/11/2026)

Mọi máy dùng bản UpChungThu và AutoAddImage chép kèm trong `CongCu\`, không dùng bản `Desktop\Source\Source Code\…` riêng của từng máy.

- Hook đầu phiên của plugin tự đặt `UPCHUNGTHU_PATH` và `DRAWIO_TOOL_DIR` trỏ vào `CongCu\` cho các lệnh Claude chạy trong phiên.
- Để `chay_*.bat` / chạy tay ngoài Claude cũng dùng `CongCu\`, **hỏi người dùng rồi mới** đặt biến môi trường cố định cho user (đổi cấu hình máy):
  ```
  setx UPCHUNGTHU_PATH "<gốc dự án>\CongCu\UpChungThu"
  setx DRAWIO_TOOL_DIR "<gốc dự án>\CongCu\AutoAddImage"
  ```
- Kiểm tra thư mục đang dùng:
  ```
  python -c "from Core.Services import upchungthu_bridge as u; print(u.get_upchungthu_dir()); u._init_upchungthu()"
  python -c "from Core.Tools import drawio_layout as d; print(d.TOOL_DIR); d._tool()"
  ```
- `CongCu\UpChungThu` phải có `GIAY TIEU DE.pdf`, `GIAY TIEU DE - E.pdf`, `GIAY TIEU DE - VI-EN.pdf` (nền BM201.06), `GIAY TIEU DE - BM201.05.pdf`, `GIAY TIEU DE - E - BM201.05.pdf` (nền cũ cho MTLĐ), `core\`, `app_settings.json`.

## 4. Phần mềm ngoài — báo có / thiếu từng thứ

- Microsoft Word + Excel (mở thử qua `win32com` rồi đóng).
- Máy in "Microsoft Print to PDF" (code tránh máy in tem HPL/HPRT/ZPL).
- draw.io desktop (CLI xuất sơ đồ).
- Windows OCR có gói ngôn ngữ tiếng Việt / tiếng Anh (`pdf_orient.py`, `scan_splitter`).

## 5. Ổ mạng Z (chỉ đọc)

`Test-Path "Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026"`.

## 6. Chạy thử (không đụng `Input\` thật, không đụng Z)

- `python Core/run.py --status "Input\<một hồ sơ có sẵn>"`
- `chay_thu.bat` (chạy trong `%TEMP%\lamkq_chay_thu`) rồi đọc log
- `python Core\Tools\qa_check.py final-check` trên một TBKQ có sẵn
- `python Core/Tools/context.py kiem-tra`
- `python Core/Tools/equipment_names.py`

## 7. Lưu ý khi nhiều máy cùng làm

Từ 20/11/2026 context + khóa hồ sơ nằm trên Z (thư mục ẩn `Claude - Work` trong thư mục hồ sơ và ở `Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026\Claude - Work`, AGENTS mục 16) → nhiều máy chạy song song được, khóa thấy nhau. Kiểm tra: `python Core/Tools/context.py xem` in dòng `Context dùng chung trên Z: …` (lỗi mã 3 = chưa map ổ Z). Không cần đặt biến môi trường.

**Máy còn `Context/`, `ContextLuuTru/` từ git cũ** (trước khi pull bản bỏ 2 thư mục này khỏi git): chép 2 thư mục ra ngoài (`robocopy Context ..\Context-cu\Context /E`, tương tự `ContextLuuTru`), `git stash --include-untracked` nếu có thay đổi, `git pull`, rồi `python Core/Tools/context.py nhap-z --tu ..\Context-cu` (chạy thử) → thêm `--ghi`. Xung đột vào `…\Claude - Work\_xung_dot\<máy>\` → gộp tay với bản trên Z.

Data hồ sơ (YAML / script / OCR) có bản gốc trên Z (`Claude - Work\data\`, AGENTS mục 17): máy mới không cần chép `HoSo/` hay OCR của máy khác — `lam.py` tự kéo về; hồ sơ đang làm dở trên máy cũ: `python Core/Tools/zdata.py kiem <6 số>`, `CHỈ REPO` thì `zdata.py day <6 số> --ghi`. Log chạy chung: `python Core/Tools/runlog.py xem`.

Còn lại: sổ `ai_files.json` vẫn nằm trong `Input\<6 số>\ThucHien\_checkpoint\` của máy đã dựng → máy khác mở lại hồ sơ thấy file trên Z là `[Z EDITED]` (an toàn: không ghi đè, hỏi người dùng).

## 8. Báo cáo cuối

Bảng hạng mục Đạt / Thiếu / Cần người dùng làm (cài draw.io, map ổ Z, cài gói OCR, `setx`…), kèm lệnh đã chạy và lỗi nếu có.
