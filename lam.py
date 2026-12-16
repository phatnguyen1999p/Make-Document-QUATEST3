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
    python lam.py 152100 --moi --tu 152054 [--ghi]   # khung HoSo mới từ hồ sơ cùng loại (Core/Engines/hoso_moi.py)

Không chép chứng thư lên Z (chép theo AGENTS mục 0: ``python Core/Tools/ai_files.py chep <6 số> --ghi``).
Data hồ sơ (YAML, script) lấy bản gốc trên Z và ghi bản mới về Z; mỗi lần chạy ghi một dòng log chung
(AGENTS mục 17 — ``Core/Tools/zdata.py``, ``Core/Tools/runlog.py``; chạy không Z: ``$env:LAMKQ_ZDATA = "0"``).
"""
import argparse
import os
import sys
import time

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)

from Core.Engines import run_file, find, HOSO_DIR, ENGINES  # noqa: E402
from Core.Tools import zdata, runlog  # noqa: E402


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
    ap.add_argument("--tao-lai-so-do", action="store_true",
                    help="bộ dựng vi_sinh: dựng lại sơ đồ .drawio từ tọa độ YAML (bỏ chỉnh tay)")
    ap.add_argument("--dung-lai", action="store_true", help="dựng đè cả hồ sơ có khóa chot_ban_z (bản Z người dùng sửa)")
    ap.add_argument("--moi", action="store_true", help="sinh khung HoSo/<6 số>.yaml từ hồ sơ mẫu cùng loại (--tu)")
    ap.add_argument("--tu", help="6 số hồ sơ mẫu cho --moi")
    ap.add_argument("--tu-phan", help="phần của hồ sơ mẫu (HoSo/<mẫu> - <phần>.yaml)")
    ap.add_argument("--ghi", action="store_true", help="--moi: ghi file (không có thì chỉ in khung)")
    a = ap.parse_args()

    if a.ds or not a.code6:
        for f in sorted(os.listdir(HOSO_DIR)):
            if f.endswith(".yaml"):
                print(f"  {f:<32} {bo_dung_of(os.path.join(HOSO_DIR, f))}")
        print(f"Bộ dựng: {', '.join(ENGINES)}")
        return
    code6 = a.code6[-6:]
    if a.moi:
        if not a.tu:
            die("[LỖI] --moi cần --tu <6 số hồ sơ mẫu cùng loại> (xem python lam.py --ds)")
        if zdata.enabled():                    # hồ sơ có thể đã được máy khác tạo trên Z (AGENTS mục 17)
            try:
                zdata.pull(code6, write=True, all_states=False)
            except zdata.ZUnavailable as e:
                die(f"[LỖI] {e} — không kiểm được data trên Z, không sinh khung (chạy không Z: $env:LAMKQ_ZDATA = \"0\")")
        from Core.Engines import hoso_moi
        hoso_moi.run(code6, a.tu[-6:], a.tu_phan, a.phan, ghi=a.ghi)
        if a.ghi:
            runlog.ghi(code6, f"lam.py --moi --tu {a.tu}", "sinh khung HoSo (chưa dựng)", chep_z=False)
        return
    viec = "lam.py dựng" + (" + PDF" if a.pdf else "") + (f" ({a.phan})" if a.phan else "")
    # Data hồ sơ: bản gốc trên Z (AGENTS mục 17) — kéo file máy này chưa có; bản máy này ≠ bản Z thì DỪNG
    if zdata.enabled():
        try:
            ok = zdata.prepare(code6)
        except zdata.ZUnavailable as e:
            die(f"[LỖI] {e} — data hồ sơ lấy bản gốc trên Z nên không dựng (AGENTS mục 16, 17). "
                f"Chạy không Z (thử nghiệm): $env:LAMKQ_ZDATA = \"0\"")
        if not ok:
            runlog.ghi(code6, viec, "DỪNG: data máy này khác bản Z — chờ người dùng chọn (zdata keo / day --de)",
                       chep_z=False)
            die(f"[LỖI] {code6}: dừng dựng — xem khác biệt ở trên.")
    files = find(code6, a.phan)
    if not files:
        die(f"[LỖI] Không có HoSo/{code6}{' - ' + a.phan if a.phan else ''}.yaml (máy này lẫn trên Z)")
    if len(files) > 1:
        names = ", ".join(os.path.basename(f) for f in files)
        die(f"[LỖI] {code6} có nhiều file ({names}) — ghi thêm <phần>, vd: python lam.py {code6} nuoc")
    only = {999} if a.bckq else ({int(x) for x in a.only.split(",") if x.strip()} or None)
    t0 = time.time()
    try:
        run_file(files[0], pdf=a.pdf, only=only, bckq_rieng=a.bckq_rieng, khac_phuc=a.khac_phuc,
                 dung_lai=a.dung_lai, **({"tao_lai_so_do": True} if a.tao_lai_so_do else {}))
    except BaseException as e:
        runlog.ghi(code6, viec, f"LỖI {type(e).__name__}: {e}"[:300], files=runlog.files_since(code6, t0),
                   chep_z=False)
        raise
    try:                                   # DOCX chứng thư cùng gốc tên PDF DocHub (16/12/2026) — chỉ file vừa dựng
        from Core.Tools import docx_ten
        tb = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Input", code6, "TBKQ")
        if os.path.isdir(tb):
            docx_ten.rename_files([os.path.join(tb, n) for n in os.listdir(tb)
                                   if os.path.getmtime(os.path.join(tb, n)) >= t0 - 1])
    except Exception as e:  # noqa: BLE001
        print(f"[CẢNH BÁO] [DOCX Name] {e}")
    kq = "dựng xong"
    if zdata.enabled():
        try:
            blocked = zdata.push(code6, write=True)
            kq += "; data đã lên Z" if not blocked else f"; data: {blocked} file chưa lên Z (lệch bản Z)"
        except (zdata.ZUnavailable, zdata.LockBusy) as e:
            print(f"[zdata] {code6}: {e}")
            kq += f"; data chưa lên Z ({e})"
    runlog.ghi(code6, viec, kq, files=runlog.files_since(code6, t0), chep_z=False)


if __name__ == "__main__":
    main()
