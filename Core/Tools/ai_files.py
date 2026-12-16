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
  Thư mục đích trên Z — tên chuẩn `<mã hồ sơ> - TBKQ`, `<mã hồ sơ> - Thuc Hien` (vd "Q326D139353 - TBKQ",
  người dùng chốt 05/12/2026); `pdf` giữ tên `pdf`. Thư mục con có sẵn có chữ "TBKQ" / "ThucHien",
  "Thuc hien", "Thực hiện" (không phân biệt hoa thường, dấu, khoảng trắng) mà sai tên chuẩn → `chep --ghi`
  tự đổi tên về tên chuẩn rồi chép vào (`fix_z_names`); không có thì tạo tên chuẩn. Thư mục mang mã hồ
  sơ khác (form) không bao giờ là đích; nhiều thư mục cùng khớp → không chép phần đó, hỏi người dùng.
  Kiểm tên: `python Core/Tools/ai_files.py kiem-z <6 số>…` (cũng là `qa_check.py z-folder`).

Lệnh:
  python Core/Tools/ai_files.py liet-ke <6 số>…          # file AI trong Input + tình trạng trên Z
  python Core/Tools/ai_files.py ghi <6 số>… [--kem-z]    # ghi bản Input (và bản Z nếu --kem-z) vào sổ
  python Core/Tools/ai_files.py chep <6 số>… [--ghi] [--z <thư mục hồ sơ trên Z>]
  python Core/Tools/ai_files.py kiem-z <6 số>|all [--z …]  # QA thư mục TBKQ / Thuc Hien trên Z: trùng, sai tên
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
# Hồ sơ MTLĐ 2026 nằm ở `<...>\1.Ho So Moi Truong\1.Môi trường lao động\2026` (AGENTS mục 0 (a), 16/12/2026)
Z_SUBDIRS = ("", "0.VIMCERTS078", "0.1.Tân Hiệp",
             os.path.join("..", "1.Môi trường lao động", os.path.basename(Z_ROOT)))
SUBS = ("ThucHien", "TBKQ", "pdf")
SKIP_DIRS = {"_checkpoint", "_optimized"}
AI_PATTERNS = (
    "thuchien/bckq - *.docx",
    "thuchien/*tinhtoan*.xlsx",
    "tbkq/tbkq - *.docx",
    "tbkq/q3[0-9][0-9][a-d][0-9][0-9][0-9][0-9][0-9][0-9]*.docx",   # tên DocHub (16/12/2026)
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
# Tên chuẩn trên Z (người dùng chốt 05/12/2026: "tên đường dẫn TBKQ sẽ nằm trong <Số hồ sơ> - TBKQ",
# "BCKQ, Tinh Toán sẽ nằm trong <So ho so> - Thuc Hien").
Z_SUB_SUFFIX = {"ThucHien": "Thuc Hien", "TBKQ": "TBKQ"}
_z_sub_cache: dict[tuple[str, str], str | None] = {}
_CODE_RE = re.compile(r"Q3\d{2}[A-D]\d{6}(?!\d)", re.I)


def z_code(z: str) -> str | None:
    """Mã hồ sơ đầy đủ (Q326D139353) lấy từ tên thư mục hồ sơ trên Z."""
    m = _CODE_RE.search(os.path.basename(os.path.normpath(z)))
    return m.group(0).upper() if m else None


def z_std_name(z: str, sub: str) -> str:
    """Tên chuẩn thư mục con trên Z: "<mã> - TBKQ", "<mã> - Thuc Hien"; pdf (hoặc không rõ mã) → `sub`."""
    code = z_code(z)
    suf = Z_SUB_SUFFIX.get(sub)
    return f"{code} - {suf}" if code and suf else sub


def z_sub(z: str, sub: str) -> str | None:
    """Tên thư mục con **đang có** trên Z dùng cho `sub` (ThucHien / TBKQ / pdf) — chỉ đọc, không đổi tên.

    Có thư mục đúng tên chuẩn ("<mã> - TBKQ", "<mã> - Thuc Hien", `pdf`) → dùng; không có thì một thư
    mục có chữ khóa (vd "Thuc hien", "TBKQ", "THUC HIEN -") → dùng thư mục đó (`fix_z_names` đổi về tên
    chuẩn khi chép); không có → tên chuẩn (tạo mới). Nhiều thư mục cùng khớp → None (hỏi người dùng)."""
    k = (z, sub)
    if k in _z_sub_cache:
        return _z_sub_cache[k]
    try:
        names = [n for n in os.listdir(z) if os.path.isdir(os.path.join(z, n))]
    except OSError:
        names = []
    std = z_std_name(z, sub)
    exact = [n for n in names if n == std] or [n for n in names if n.lower() == std.lower()]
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
    if exact:
        res = exact[0]
    elif len(loose) == 1:
        res = loose[0]
        print(f"  [Z Folder] {sub} → dùng thư mục có sẵn trên Z: {res}")
    elif loose:
        res = None
        print(f"[CRITICAL WARNING] [Z Folder] {sub}: nhiều thư mục khớp trên Z ({'; '.join(loose)}) "
              "— không chép phần này, hỏi người dùng.")
    else:
        res = std
    _z_sub_cache[k] = res
    return res


def z_name_issues(z: str) -> list[tuple[str, str | None, str]]:
    """(sub, tên đang có, tên chuẩn) của thư mục TBKQ / ThucHien trên Z sai tên chuẩn.
    Tên đang có = None khi nhiều thư mục cùng khớp (phải hỏi người dùng)."""
    out = []
    for sub in Z_SUB_SUFFIX:
        std = z_std_name(z, sub)
        cur = z_sub(z, sub)
        if cur is None or (cur != std and os.path.isdir(os.path.join(z, cur))):
            out.append((sub, cur, std))
    return out


def fix_z_names(z: str, write: bool) -> int:
    """Đổi tên thư mục TBKQ / ThucHien trên Z về tên chuẩn. Trả số chỗ còn chặn (nhiều khớp, lỗi đổi tên)."""
    blocked = 0
    dups = set()
    for sub, (own, _other) in z_dup_issues(z).items():
        if len(own) > 1:
            dups.add(sub)
            std = z_std_name(z, sub)
            if std in own:            # đã có thư mục tên chuẩn → chép vào đó, không đổi tên gì
                print(f"[CRITICAL WARNING] [Z Folder Duplicate] {len(own)} thư mục {Z_SUB_SUFFIX[sub]} trên Z: "
                      + "; ".join(f"'{n}'" for n in own) + f" — chỉ chép vào '{std}', báo người dùng gộp.")
                _z_sub_cache[(z, sub)] = std
            else:                     # không rõ thư mục nào là chính → không chép phần này
                blocked += 1
                print(f"[CRITICAL WARNING] [Z Folder Duplicate] {len(own)} thư mục {Z_SUB_SUFFIX[sub]} trên Z: "
                      + "; ".join(f"'{n}'" for n in own) + " — không đổi tên, không chép phần này; hỏi người dùng.")
                _z_sub_cache[(z, sub)] = None
    if not z_code(z):
        print(f"[WARNING] [Z Folder Name] không đọc được mã hồ sơ từ tên thư mục Z: {z}")
        return 0
    for sub, cur, std in z_name_issues(z):
        if sub in dups:
            continue
        if cur is None:
            blocked += 1
            continue
        if os.path.exists(os.path.join(z, std)):      # chỉ khác hoa thường (Windows coi là cùng tên)
            if cur.lower() != std.lower():
                blocked += 1
                print(f"[CRITICAL WARNING] [Z Folder Name] {sub}: đã có cả '{cur}' và '{std}' — hỏi người dùng.")
                continue
        print(f"  {'đổi tên' if write else 'sẽ đổi tên'} thư mục Z: '{cur}' → '{std}'")
        if write:
            try:
                os.rename(os.path.join(z, cur), os.path.join(z, std))
            except OSError as e:          # file trong thư mục đang mở…
                blocked += 1
                print(f"  [ERROR] [Z Folder Name] không đổi tên được '{cur}': {e} — đóng file trên Z rồi chạy lại.")
                continue
            _z_sub_cache.pop((z, sub), None)
    return blocked


def z_dup_issues(z: str) -> dict[str, tuple[list[str], list[str]]]:
    """Thư mục con trực tiếp của thư mục hồ sơ `z` có chữ khóa TBKQ / Thuc hien (không phân biệt hoa thường,
    dấu, khoảng trắng; kể cả bản trùng "… (1)"), chia (của hồ sơ này, mang mã hồ sơ khác — form).
    Cấu trúc đúng (người dùng chốt 05/12/2026): <thư mục hồ sơ>/<mã> - TBKQ, <mã> - Thuc Hien — mỗi loại 1 thư mục."""
    try:
        names = sorted(n for n in os.listdir(z) if os.path.isdir(os.path.join(z, n)))
    except OSError:
        names = []
    m = re.search(r"(?<!\d)(\d{6})(?!\d)", os.path.basename(os.path.normpath(z)))
    own_code = m.group(1) if m else None
    out = {}
    for sub, key in Z_SUB_KEYS.items():
        if not key:
            continue
        hit = [n for n in names if key in _fold(n)]
        other = [n for n in hit if own_code and any(c != own_code for c in re.findall(r"(?<!\d)(\d{6})(?!\d)", n))]
        out[sub] = ([n for n in hit if n not in other], other)
    return out


def check_z_dir(z: str, label: str = "") -> int:
    """QA thư mục hồ sơ trên Z: (1) không có 2 thư mục TBKQ / 2 thư mục Thuc hien trở lên; (2) đúng tên chuẩn
    <mã> - TBKQ, <mã> - Thuc Hien. Trả số lỗi."""
    label = label or os.path.basename(os.path.normpath(z))
    errors = 0
    for sub, (own, other) in z_dup_issues(z).items():
        if len(own) > 1:
            errors += 1
            print(f"  [ERROR] [Z Folder Duplicate] {label}: {len(own)} thư mục {Z_SUB_SUFFIX[sub]} — "
                  + "; ".join(f"'{n}'" for n in own) + f" → chỉ giữ '{z_std_name(z, sub)}' (gộp tay, hỏi người dùng).")
        if other:
            print(f"  [WARN]  [Z Folder Form] {label}: thư mục {Z_SUB_SUFFIX[sub]} mang mã hồ sơ khác (form, không phải "
                  "đích chép — AGENTS mục 13): " + "; ".join(f"'{n}'" for n in other))
    if not z_code(z):
        print(f"  [WARN]  [Z Folder Name] {label}: không đọc được mã hồ sơ từ tên thư mục.")
        return errors
    for sub, cur, std in z_name_issues(z):
        if cur is None:
            continue                       # đã báo [Z Folder Duplicate]
        errors += 1
        print(f"  [ERROR] [Z Folder Name] {label} {sub}: '{cur}' phải là '{std}' — chạy "
              f"`python Core/Tools/ai_files.py chep {(z_code(z) or '<6 số>')[-6:]} --ghi` để tự đổi tên.")
    if not errors:
        have = [n for n in (z_sub(z, s) for s in Z_SUB_SUFFIX) if n and os.path.isdir(os.path.join(z, n))]
        print(f"  [CLEAN] [Z Folder] {label}: " + ("; ".join(have) or "chưa có thư mục TBKQ / Thuc Hien")
              + " (thư mục chưa có sẽ tạo đúng tên khi chép)")
    return errors


def z_all_folders() -> list[str]:
    """Mọi thư mục hồ sơ trên Z (tên có mã Q3yyX + 6 số) dưới Z_ROOT, 0.VIMCERTS078, 0.1.Tân Hiệp."""
    out = []
    for sub in Z_SUBDIRS:
        b = os.path.join(Z_ROOT, sub) if sub else Z_ROOT
        try:
            out += [os.path.join(b, n) for n in sorted(os.listdir(b))
                    if _CODE_RE.search(n) and os.path.isdir(os.path.join(b, n))]
        except OSError:
            continue
    return out


def cmd_check_z(code: str, z_override: str | None) -> int:
    """QA thư mục TBKQ / Thuc Hien trên Z của một hồ sơ (`all` = mọi hồ sơ trên Z)."""
    if code.lower() in ("all", "tat-ca"):
        bad = 0
        folders = z_all_folders()
        for z in folders:
            _z_sub_cache.clear()
            bad += bool(check_z_dir(z))
        print(f"== {len(folders)} thư mục hồ sơ trên Z, {bad} thư mục có lỗi")
        return 1 if bad else 0
    z = z_folder(code, z_override)
    if not z:
        return 2
    return 1 if check_z_dir(z, code) else 0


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


def form_blocked(code: str) -> set:
    """Số chứng thư (None = mã trần) có TBKQ lệch form gốc ([Form Mismatch] / [Form Limit Lost] — AGENTS mục 13)."""
    import re as _re
    bad = set()
    try:
        from Core.Tools import form_goc as fg
    except ImportError:
        return bad
    root = input_dir(code)
    forms = fg.find_forms(root, code)
    if not forms:
        return bad
    for rel in ai_files(code):
        b = os.path.basename(rel)
        if not (rel.replace("\\", "/").startswith("TBKQ/") and b.lower().endswith(".docx") and fg.AI_NAME.match(b)):
            continue
        e, _w, fm = fg.check_docx(os.path.join(root, rel))     # form bộ dựng đã dùng (checkpoint) hoặc tự chọn
        if not fm:
            continue
        if e:
            m = _re.search(r" - (\d+) - ", b)
            bad.add((int(m.group(1)) if m else None, fg._is_en(b)))
            bad.add(("docx", rel))
    return bad


def _form_bad(rel: str, bad: set) -> bool:
    import re as _re
    if not bad:
        return False
    if ("docx", rel) in bad:
        return True
    b = os.path.basename(rel)
    m = _re.match(r"^Q3\d{2}[A-D]\d{6}(?:\.(\d{2}))?(-EN|-VE)?\.pdf$", b, _re.I)
    if m:
        return (int(m.group(1)) if m.group(1) else None, bool(m.group(2))) in bad
    m = _re.match(r"^TBKQ - (viet|vn|en) - (?:(\d+) - )?.*\.pdf$", b, _re.I)
    if m:
        return (int(m.group(2)) if m.group(2) else None, m.group(1).lower() == "en") in bad
    return False


def cmd_copy(code: str, z_override: str | None, write: bool) -> int:
    led = load(code)
    z = z_folder(code, z_override)
    if not z:
        return 2
    try:                                   # so với bản đã ban hành: còn LỖI không lý do -> không chép (AGENTS mục 4)
        try:
            from . import so_ban_hanh as _sbh
        except ImportError:
            from Core.Tools import so_ban_hanh as _sbh
        stop, msgs = _sbh.gate(code)
    except Exception as e:  # noqa: BLE001
        stop, msgs = False, [f"[so-ban-hanh] bỏ qua — {type(e).__name__}: {e}"]
    for m in msgs:
        print(m)
    if stop:
        print(f"{code}: {'KHÔNG chép' if write else 'sẽ KHÔNG chép'} — khác bản đã ban hành không có lý do (liệt kê ở trên)")
        if write:
            _after_copy(code, 0, 1, [])
        return 1
    blocked = fix_z_names(z, write)
    copied = 0
    done: list[str] = []
    bad_form = form_blocked(code)
    for rel in ai_files(code):
        src = os.path.join(input_dir(code), rel)
        if _form_bad(rel, bad_form):
            blocked += 1
            print(f"  [Form Mismatch] {rel} — chứng thư lệch form gốc GĐV, không chép Z (AGENTS 13; "
                  f"python Core/Tools/form_goc.py {code})")
            continue
        if rel.lower().endswith(".docx"):          # DOCX chứng thư cùng gốc tên PDF DocHub (16/12/2026)
            try:
                try:
                    from . import docx_ten as _dt
                except ImportError:
                    from Core.Tools import docx_ten as _dt
                _bad = _dt.check(src)
            except Exception:  # noqa: BLE001
                _bad = []
            if _bad:
                blocked += 1
                print(f"  {_bad[0]} — không chép Z")
                continue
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
                done.append(dst)
            except OSError as e:  # file đang mở trên Z (ERROR 32)…
                blocked += 1
                print(f"  [ERROR] {rel}: {e}")
    if write:
        save(code, led)
    print(f"{code}: {'đã chép' if write else 'chạy thử'} {copied}, chặn {blocked} — Z: {z}")
    if write:
        _after_copy(code, copied, blocked, done)
    return 1 if blocked else 0


def _after_copy(code: str, copied: int, blocked: int, files: list[str]) -> None:
    """Sau khi chép chứng thư: đẩy data hồ sơ (YAML / script) lên Z và ghi log chung (AGENTS mục 17).
    Lỗi ở bước này chỉ in cảnh báo — chứng thư đã chép xong."""
    note = ""
    try:
        try:
            from . import zdata
        except ImportError:
            from Core.Tools import zdata
        if zdata.enabled() and zdata.repo_files(code):
            b = zdata.push(code, write=True)
            note = "; data đã lên Z" if not b else f"; data: {b} file lệch bản Z, chưa ghi"
    except Exception as e:  # noqa: BLE001
        print(f"[zdata] {code}: {type(e).__name__}: {e}")
        note = f"; data chưa lên Z ({e})"
    try:
        try:
            from . import runlog
        except ImportError:
            from Core.Tools import runlog
        runlog.ghi(code, "chép Z (ai_files chep)", f"đã chép {copied}, chặn {blocked}{note}", files=files,
                   chep_z=blocked == 0,
                   con_thieu=[f"{blocked} file chưa chép lên Z (Z EDITED / file đang mở)"] if blocked else None)
    except Exception as e:  # noqa: BLE001
        print(f"[log] bỏ qua ({type(e).__name__}: {e})")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("lenh", choices=["liet-ke", "ghi", "chep", "kiem-z"])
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
        elif a.lenh == "kiem-z":
            rc = max(rc, cmd_check_z(code, a.z))
        else:
            rc = max(rc, cmd_copy(code, a.z, a.ghi))
    return rc


if __name__ == "__main__":
    sys.exit(main())
