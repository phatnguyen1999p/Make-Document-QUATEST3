"""Sổ file do AI tạo của từng hồ sơ + chép lên Z an toàn (AGENTS mục 0).

Người dùng chốt 09/11/2026: "các file được ghi là do Claude tạo thì được phép ghi đè",
kể cả khi quay lại bằng một phiên khác. Sổ ghi băm SHA-256 mọi bản AI đã tạo, nên phiên
sau biết bản trên Z còn là bản AI (ghi đè được) hay đã có người sửa sau đó (không ghi đè).

Sổ: Input\\<6 số>\\ThucHien\\_checkpoint\\ai_files.json  (thư mục ngoại lệ, không lên Z)
    {"code": "137035", "files": {"ThucHien/BCKQ - ….docx": [{"sha256", "size", "mtime", "ghi"}, …]}}

File AI (theo AGENTS mục 1): ThucHien/BCKQ - *.docx, ThucHien/*TinhToan*.xlsx,
TBKQ/TBKQ - *.docx, TBKQ/*tem tu*.docx, TBKQ/layout*.png, TBKQ/_diagrams/*,
TBKQ/Edoc/<6 số> - BBLM|Ghi Chep|Khac.pdf, pdf/*.pdf. File khác trong 3 thư mục
(vd BBLM đợt sau người dùng tự đặt, PDF người dùng tự xuất) không bao giờ bị chép/ghi đè.

Quy tắc khi chép lên Z (lệnh `chep`):
  - Z chưa có file                     → chép.
  - Z giống hệt Input                  → bỏ qua.
  - Băm bản Z có trong sổ (bản AI)     → ghi đè (phiên nào tạo cũng được).
  - Băm bản Z không có trong sổ        → có người sửa sau AI → KHÔNG ghi đè, in [Z EDITED]
                                         (chép bản Z về Input / hỏi người dùng — mục 0).
  Sau khi chép, băm bản mới được ghi vào sổ.
  Thư mục đích trên Z: thư mục con có sẵn có chữ "TBKQ" / "ThucHien", "Thuc hien", "Thực hiện"
  (không phân biệt hoa thường, dấu, khoảng trắng — vd "Q326D145046 - TBKQ", "THUC HIEN -") được
  dùng thay cho TBKQ / ThucHien; không có thì tạo tên chuẩn (`z_sub`, người dùng chốt 25/11/2026).
  Có cả thư mục tên chuẩn (AI tạo trước đó) lẫn đúng một thư mục người dùng đặt → dùng thư mục người
  dùng và lệnh `chep --ghi` tự GỘP: chuyển file AI (băm có trong sổ) từ thư mục tên chuẩn sang, xóa
  thư mục tên chuẩn khi đã trống (`merge_dup_subs`, người dùng chốt 05/12/2026, hồ sơ 138949: "Bổ sung
  nguyên tắc chung, tự gộp thư mục"). File không phải bản AI thì để nguyên, không xóa thư mục.

Lệnh:
  python Core/Tools/ai_files.py liet-ke <6 số>…          # file AI trong Input + tình trạng trên Z
  python Core/Tools/ai_files.py ghi <6 số>… [--kem-z]    # ghi bản Input (và bản Z nếu --kem-z) vào sổ
  python Core/Tools/ai_files.py chep <6 số>… [--ghi] [--z <thư mục hồ sơ trên Z>]
Không `--ghi` = chạy thử. `--kem-z` chỉ dùng khi người dùng xác nhận bản đang trên Z là bản AI.
"""
from __future__ import annotations

import argparse
import datetime as dt
import fnmatch
import hashlib
import json
import os
import re
import shutil
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
Z_ROOT = os.environ.get("LAMKQ_Z_ROOT", r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026")
Z_SUBDIRS = ("", "0.VIMCERTS078", "0.1.Tân Hiệp")
SUBS = ("ThucHien", "TBKQ", "pdf")
SKIP_DIRS = {"_checkpoint", "_optimized"}
AI_PATTERNS = (
    "thuchien/bckq - *.docx",
    "thuchien/*tinhtoan*.xlsx",
    "tbkq/tbkq - *.docx",
    "tbkq/*tem tu*.docx",
    "tbkq/layout*.png",
    "tbkq/_diagrams/*",
    "pdf/*.pdf",
)


def is_ai_file(rel: str, code: str) -> bool:
    r = rel.replace("\\", "/").lower()
    if os.path.basename(r).startswith("~$"):
        return False
    if re.fullmatch(rf"tbkq/edoc/{code} - (bblm|ghi chep|khac)\.pdf", r):
        return True
    return any(fnmatch.fnmatchcase(r, p) for p in AI_PATTERNS)


def sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def input_dir(code: str) -> str:
    return os.path.join(ROOT, "Input", code)


def ledger_path(code: str) -> str:
    return os.path.join(input_dir(code), "ThucHien", "_checkpoint", "ai_files.json")


def load(code: str) -> dict:
    try:
        with open(ledger_path(code), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {"code": code, "files": {}}


def save(code: str, led: dict) -> None:
    p = ledger_path(code)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(led, f, ensure_ascii=False, indent=1)


def known(led: dict, rel: str, digest: str) -> bool:
    return any(e["sha256"] == digest for e in led["files"].get(rel, []))


def record(led: dict, rel: str, path: str, digest: str | None = None) -> bool:
    digest = digest or sha256(path)
    if known(led, rel, digest):
        return False
    st = os.stat(path)
    led["files"].setdefault(rel, []).append({
        "sha256": digest, "size": st.st_size,
        "mtime": dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
        "ghi": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    })
    return True


def ai_files(code: str) -> list[str]:
    """Đường dẫn tương đối (dấu /) của file AI trong Input\\<6 số>\\{ThucHien,TBKQ,pdf}."""
    base = input_dir(code)
    out = []
    for sub in SUBS:
        for dp, dns, fns in os.walk(os.path.join(base, sub)):
            dns[:] = [d for d in dns if d not in SKIP_DIRS]
            for fn in fns:
                rel = os.path.relpath(os.path.join(dp, fn), base).replace("\\", "/")
                if is_ai_file(rel, code):
                    out.append(rel)
    return sorted(out)


def z_folder(code: str, override: str | None = None) -> str | None:
    if override:
        return override
    found = []
    for sub in Z_SUBDIRS:
        b = os.path.join(Z_ROOT, sub) if sub else Z_ROOT
        try:
            found += [os.path.join(b, n) for n in os.listdir(b)
                      if code in n and os.path.isdir(os.path.join(b, n))]
        except OSError:
            continue
    # Bản sao kiểu "… (1)" là thư mục trùng, không phải thư mục hồ sơ.
    main = [p for p in found if not re.search(r" \(\d+\)$", p)]
    dup = [p for p in found if p not in main]
    if dup:
        print(f"[WARNING] [Z Duplicate] {code}: có thư mục trùng trên Z (không dùng): "
              + "; ".join(os.path.basename(p) for p in dup))
    if len(main) != 1:
        print(f"[CRITICAL WARNING] {code}: tìm thấy {len(main)} thư mục hồ sơ trên Z — "
              "dùng --z hoặc hỏi người dùng (AGENTS mục 0).")
        return None
    return main[0]


def _fold(s: str) -> str:
    """Bỏ dấu, viết thường, bỏ khoảng trắng: "Thực hiện" → "thuchien"."""
    import unicodedata
    s = unicodedata.normalize("NFD", s.replace("đ", "d").replace("Đ", "D"))
    return re.sub(r"\s+", "", "".join(c for c in s if not unicodedata.combining(c))).lower()


# Thư mục con trên Z do người dùng đặt sẵn với tên khác (người dùng chốt 25/11/2026):
# tên có chữ "TBKQ" → nơi chép TBKQ; tên có "ThucHien" / "Thuc hien" / "Thực hiện" → nơi chép ThucHien.
Z_SUB_KEYS = {"ThucHien": "thuchien", "TBKQ": "tbkq", "pdf": None}
_z_sub_cache: dict[tuple[str, str], str | None] = {}


def z_sub(z: str, sub: str) -> str | None:
    """Tên thư mục con trên Z dùng cho `sub` (ThucHien / TBKQ / pdf).

    Một thư mục người dùng đặt có chữ khóa (vd "Thuc hien", "Q326D145046 - TBKQ", "THUC HIEN -") →
    dùng thư mục đó, kể cả khi đã có thư mục tên chuẩn (AI tạo trước — `merge_dup_subs` gộp sang,
    05/12/2026); không có thì tên chuẩn (có sẵn hoặc tạo mới). Nhiều thư mục người dùng cùng khớp
    → None (không chép, hỏi người dùng)."""
    k = (z, sub)
    if k in _z_sub_cache:
        return _z_sub_cache[k]
    try:
        names = [n for n in os.listdir(z) if os.path.isdir(os.path.join(z, n))]
    except OSError:
        names = []
    exact = [n for n in names if n.lower() == sub.lower()]
    key = Z_SUB_KEYS.get(sub)
    # Thư mục mang mã hồ sơ khác (vd "Q326D139367  - TBKQ" trong hồ sơ 148883) là form người dùng
    # để làm mẫu (AGENTS mục 13) — không bao giờ là đích chép (người dùng chốt 01/12/2026).
    m = re.search(r"(?<!\d)(\d{6})(?!\d)", os.path.basename(os.path.normpath(z)))
    own = m.group(1) if m else None
    other = [n for n in names if own and any(c != own for c in re.findall(r"(?<!\d)(\d{6})(?!\d)", n))]
    loose = [n for n in names if key and key in _fold(n) and not re.search(r" \(\d+\)$", n)
             and n not in other]
    skipped = [n for n in names if key and key in _fold(n) and n in other]
    if skipped and not exact:
        print(f"  [Z Folder] {sub}: bỏ qua thư mục mang mã hồ sơ khác (form): {'; '.join(skipped)}")
    user = [n for n in loose if n not in exact]
    if len(user) == 1:
        res = user[0]
        print(f"  [Z Folder] {sub} → dùng thư mục có sẵn trên Z: {res}"
              + (f" (gộp thư mục '{exact[0]}' vào khi chép)" if exact else ""))
    elif exact:          # không có / nhiều thư mục người dùng → giữ tên chuẩn như trước
        res = exact[0]
    elif user:
        loose = user
        res = None
        print(f"[CRITICAL WARNING] [Z Folder] {sub}: nhiều thư mục khớp trên Z ({'; '.join(loose)}) "
              "— không chép phần này, hỏi người dùng.")
    else:
        res = sub
    _z_sub_cache[k] = res
    return res


def merge_dup_subs(z: str, led: dict, write: bool) -> int:
    """Thư mục tên chuẩn TBKQ / ThucHien (AI tạo) trùng vai trò với thư mục người dùng đặt → chuyển file
    AI (băm có trong sổ) sang thư mục người dùng, xóa Thumbs.db và thư mục rỗng. File không có trong sổ
    → để nguyên, in [Z Folder]. Trả số file còn kẹt."""
    stuck = 0
    for sub in ("TBKQ", "ThucHien"):
        target = z_sub(z, sub)
        try:
            exact = [n for n in os.listdir(z) if n.lower() == sub.lower() and os.path.isdir(os.path.join(z, n))]
        except OSError:
            exact = []
        if not target or not exact or exact[0] == target:
            continue
        src_root, dst_root = os.path.join(z, exact[0]), os.path.join(z, target)
        for dp, dns, fns in os.walk(src_root):
            for fn in fns:
                src = os.path.join(dp, fn)
                inner = os.path.relpath(src, src_root).replace("\\", "/")
                rel = f"{sub}/{inner}"
                if fn.lower() == "thumbs.db":
                    if write:
                        try:
                            os.remove(src)
                        except OSError:
                            pass
                    continue
                ds = sha256(src)
                if not known(led, rel, ds):
                    stuck += 1
                    print(f"  [Z Folder] {exact[0]}/{inner}: không phải bản AI trong sổ — để nguyên")
                    continue
                dst = os.path.join(dst_root, *inner.split("/"))
                if os.path.exists(dst) and sha256(dst) != ds and not known(led, rel, sha256(dst)):
                    stuck += 1
                    print(f"  [Z Folder] {target}/{inner}: đã có bản người dùng sửa — để nguyên {exact[0]}/{inner}")
                    continue
                print(f"  {'gộp' if write else 'sẽ gộp'}: {exact[0]}/{inner} → {target}/{inner}")
                if write:
                    os.makedirs(os.path.dirname(dst), exist_ok=True)
                    try:
                        if os.path.exists(dst):
                            os.remove(dst)
                        shutil.move(src, dst)
                    except OSError as e:
                        stuck += 1
                        print(f"  [ERROR] gộp {rel}: {e}")
        if write:
            for dp, dns, fns in sorted(os.walk(src_root, topdown=False), key=lambda t: -len(t[0])):
                try:
                    os.rmdir(dp)
                except OSError:
                    pass
            if not os.path.exists(src_root):
                print(f"  [Z Folder] đã gộp và xóa thư mục trống '{exact[0]}' → dùng '{target}'")
    return stuck


def z_path(z: str, rel: str) -> str | None:
    """Đường dẫn trên Z của file `rel` (dạng ThucHien/…, TBKQ/…, pdf/…) theo thư mục con có sẵn."""
    sub, _, rest = rel.replace("\\", "/").partition("/")
    real = z_sub(z, sub)
    return os.path.join(z, real, *rest.split("/")) if real else None


def status(code: str, led: dict, rel: str, z: str | None) -> str:
    src = os.path.join(input_dir(code), rel)
    if not z:
        return "?"
    dst = z_path(z, rel)
    if not dst:
        return "nhiều thư mục khớp trên Z → hỏi người dùng"
    if not os.path.exists(dst):
        return "Z chưa có"
    dz = sha256(dst)
    if dz == sha256(src):
        return "giống Z"
    if known(led, rel, dz):
        return "Z là bản AI cũ → ghi đè được"
    return "Z ĐÃ SỬA SAU AI → không ghi đè"


def cmd_list(code: str, z_override: str | None) -> None:
    led = load(code)
    z = z_folder(code, z_override)
    files = ai_files(code)
    print(f"== {code}: {len(files)} file AI — Z: {z or '-'}")
    for rel in files:
        n = len(led["files"].get(rel, []))
        print(f"  {rel:<70} sổ {n} bản | {status(code, led, rel, z)}")


def cmd_record(code: str, with_z: bool, z_override: str | None, write: bool) -> None:
    led = load(code)
    z = z_folder(code, z_override) if with_z else None
    added = 0
    for rel in ai_files(code):
        added += record(led, rel, os.path.join(input_dir(code), rel))
        zp = z_path(z, rel) if z else None
        if zp and os.path.exists(zp):
            added += record(led, rel, zp)
    print(f"{code}: thêm {added} bản vào sổ" + ("" if write else " (chạy thử)"))
    if write:
        save(code, led)


def cmd_copy(code: str, z_override: str | None, write: bool) -> int:
    led = load(code)
    z = z_folder(code, z_override)
    if not z:
        return 2
    blocked = copied = 0
    for rel in ai_files(code):
        record(led, rel, os.path.join(input_dir(code), rel))
    merge_dup_subs(z, led, write)
    for rel in ai_files(code):
        src = os.path.join(input_dir(code), rel)
        dst = z_path(z, rel)
        ds = sha256(src)
        record(led, rel, src, ds)
        if not dst:
            blocked += 1
            continue
        if os.path.exists(dst):
            dz = sha256(dst)
            if dz == ds:
                continue
            if not known(led, rel, dz):
                blocked += 1
                print(f"  [Z EDITED] {rel} — bản Z không phải bản AI nào trong sổ, không ghi đè")
                continue
        shown = os.path.relpath(dst, z).replace("\\", "/")
        print(f"  {'chép' if write else 'sẽ chép'}: {rel}" + ("" if shown == rel else f" → {shown}"))
        if write:
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            try:
                shutil.copy2(src, dst)
                copied += 1
            except OSError as e:  # file đang mở trên Z (ERROR 32)…
                blocked += 1
                print(f"  [ERROR] {rel}: {e}")
    if write:
        save(code, led)
    print(f"{code}: {'đã chép' if write else 'chạy thử'} {copied}, chặn {blocked} — Z: {z}")
    return 1 if blocked else 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("lenh", choices=["liet-ke", "ghi", "chep"])
    ap.add_argument("codes", nargs="+", help="6 số hồ sơ")
    ap.add_argument("--ghi", action="store_true", help="ghi thật (mặc định chạy thử) — cho lệnh chep")
    ap.add_argument("--kem-z", action="store_true", help="lệnh ghi: ghi cả bản đang trên Z vào sổ")
    ap.add_argument("--z", help="thư mục hồ sơ trên Z (khi tìm thấy nhiều)")
    a = ap.parse_args(argv)
    rc = 0
    for code in a.codes:
        if a.lenh == "liet-ke":
            cmd_list(code, a.z)
        elif a.lenh == "ghi":
            cmd_record(code, a.kem_z, a.z, True)
        else:
            rc = max(rc, cmd_copy(code, a.z, a.ghi))
    return rc


if __name__ == "__main__":
    sys.exit(main())
