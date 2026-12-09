# -*- coding: utf-8 -*-
"""
Dựng một hồ sơ từ file dữ liệu ``HoSo/<6 số>.yaml`` bằng bộ dựng dùng chung của loại hồ sơ (Core/Engines) —
thay cho việc viết ``build_<6 số>.py`` riêng (người dùng yêu cầu 02/12/2026; AGENTS mục 10).

    python lam.py 137038                 # DOCX + XLSX
    python lam.py 137038 --pdf           # thêm PDF + UpChungThu (Windows)
    python lam.py 139329 nuoc --pdf      # hồ sơ có nhiều file (HoSo/139329 - nuoc.yaml)
    python lam.py 141523 --only 1,3      # chỉ dựng chứng thư /1, /3 (bộ dựng nước)
    python lam.py 132488 --bckq-rieng    # hồ sơ nhiều tủ: BCKQ từng tủ (bộ dựng tủ)
    python lam.py 139329 tu --khac-phuc  # thêm chứng thư thay thế /n/R (bộ dựng tủ, khóa khac_phuc)
    python lam.py --ds                   # liệt kê các file HoSo và bộ dựng

Không đồng bộ Z (chép lên Z theo AGENTS mục 0: ``python Core/Tools/ai_files.py chep <6 số> --ghi``).
"""
import argparse
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)

from Core.Engines import run_file, find, HOSO_DIR, ENGINES  # noqa: E402


def die(msg):
    print(msg)
    sys.exit(1)


def bo_dung_of(path):
    """Đọc dòng ``bo_dung:`` (không giải thẻ — liệt kê được cả khi máy chưa có Input của hồ sơ)."""
    with open(path, encoding="utf-8") as f:
        for line in f:
            if line.startswith("bo_dung:"):
                return line.split(":", 1)[1].strip()
    return "?"


def main():
    ap = argparse.ArgumentParser(description="Dựng hồ sơ từ HoSo/<6 số>.yaml")
    ap.add_argument("code6", nargs="?", help="6 số cuối mã hồ sơ")
    ap.add_argument("phan", nargs="?", help="phần (khi có nhiều file HoSo/<6 số> - <phần>.yaml)")
    ap.add_argument("--pdf", action="store_true", help="xuất PDF + UpChungThu")
    ap.add_argument("--only", default="", help="chỉ dựng + xuất PDF các chứng thư /n (vd 1,3); không đụng BCKQ, thêm 999 để dựng cả BCKQ")
    ap.add_argument("--ds", action="store_true", help="liệt kê file HoSo")
    ap.add_argument("--bckq-rieng", action="store_true", help="hồ sơ nhiều tủ: BCKQ từng tủ (mặc định gộp)")
    ap.add_argument("--khac-phuc", action="store_true", help="dựng thêm chứng thư thay thế /n/R (khóa khac_phuc)")
    ap.add_argument("--bckq", action="store_true", help="chỉ dựng BCKQ (= --only 999), không đụng TBKQ")
    ap.add_argument("--dung-lai", action="store_true", help="dựng đè cả hồ sơ có khóa chot_ban_z (bản Z người dùng sửa)")
    a = ap.parse_args()

    if a.ds or not a.code6:
        for f in sorted(os.listdir(HOSO_DIR)):
            if f.endswith(".yaml"):
                print(f"  {f:<32} {bo_dung_of(os.path.join(HOSO_DIR, f))}")
        print(f"Bộ dựng: {', '.join(ENGINES)}")
        return
    code6 = a.code6[-6:]
    files = find(code6, a.phan)
    if not files:
        die(f"[LỖI] Không có HoSo/{code6}{' - ' + a.phan if a.phan else ''}.yaml")
    if len(files) > 1:
        names = ", ".join(os.path.basename(f) for f in files)
        die(f"[LỖI] {code6} có nhiều file ({names}) — ghi thêm <phần>, vd: python lam.py {code6} nuoc")
    only = {999} if a.bckq else ({int(x) for x in a.only.split(",") if x.strip()} or None)
    run_file(files[0], pdf=a.pdf, only=only, bckq_rieng=a.bckq_rieng, khac_phuc=a.khac_phuc, dung_lai=a.dung_lai)


if __name__ == "__main__":
    main()
