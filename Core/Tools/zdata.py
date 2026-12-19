# -*- coding: utf-8 -*-
"""Data hồ sơ trên Z — bản gốc dùng chung mọi máy (người dùng yêu cầu 09/12/2026, AGENTS mục 17).

Mỗi hồ sơ có ``<thư mục hồ sơ Z>\\Claude - Work\\data\\`` (cạnh file context ``<6 số>.md``) giữ:

    data\\HoSo\\<6 số>.yaml, data\\HoSo\\<6 số> - <phần>.yaml      file dữ liệu cho ``lam.py``
    data\\build_<6 số>*.py, fill_<6 số>*.py, khac_phuc_<6 số>*.py   script riêng (bảng đổi tên chỉ tiêu nằm trong đó)
    data\\chay_<6 số>.ps1 / .bat
    data\\_checkpoint\\ocr.json, ocr.xlsx, header_ocr.json, metadata.json, page_orient.json   (dữ liệu trích xuất)

Hồ sơ chưa có (hoặc có nhiều) thư mục trên Z → ``<Z 2026>\\Claude - Work\\HoSo\\<6 số> - data\\``.

**Nguồn** (YAML, script) — so 3 phía: bản repo / máy này, bản Z, bản Z lúc máy này đồng bộ lần trước (sổ riêng
từng máy ``.git\\lamkq_zdata.json``). So nội dung, bỏ khác biệt CRLF / LF.

    GIỐNG        repo = Z
    CHỈ REPO     Z chưa có (hồ sơ chưa chuyển) -> ``day`` chép lên
    CHỈ Z        máy này chưa có (máy khác dựng) -> ``lam.py`` / ``keo`` chép về: Z là bản gốc
    MÁY NÀY SỬA  Z vẫn là bản đồng bộ lần trước, repo đã sửa ở máy này -> ``day`` chép lên sau khi dựng
    Z MỚI HƠN    repo vẫn là bản đồng bộ lần trước, Z đã đổi (máy khác sửa)  -> DỪNG
    LỆCH         cả hai đổi, hoặc chưa từng đồng bộ mà khác nhau          -> DỪNG
Dừng thì in chỗ khác (diff) — người dùng chọn: ``keo <6 số> --ghi`` (lấy bản Z) hoặc ``day <6 số> --ghi --de``
(lấy bản máy này). Không bao giờ tự chọn.

**Trích xuất** (_checkpoint) — bộ nhớ đệm OCR, không dừng: máy thiếu thì kéo về, bản máy mới hơn thì đẩy lên.

Ghi lên Z theo khóa hồ sơ của ``context.py``: khóa do máy khác giữ (kể cả khóa cũ) -> không ghi; không ai giữ ->
tự giữ khóa tạm ``zdata-<máy>`` trong lúc ghi rồi trả.

    python Core/Tools/zdata.py kiem 149070            # so repo / Z, in khác biệt (không ghi)
    python Core/Tools/zdata.py day 149070 [--ghi]     # repo -> Z (chạy thử khi không --ghi)
    python Core/Tools/zdata.py keo 149070 [--ghi]     # Z -> repo
    python Core/Tools/zdata.py chuyen 149070 [--ghi]  # chỉ chép khi Z chưa có data (chuyển dần)

Tắt cả bước (vd máy không có Z, chạy thử): ``$env:LAMKQ_ZDATA = "0"``.
"""
from __future__ import annotations

import argparse
import contextlib
import datetime as dt
import difflib
import fnmatch
import hashlib
import json
import os
import re
import shutil
import socket
import sys

try:
    from . import context as ctx
except ImportError:
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
    from Core.Tools import context as ctx

REPO = os.environ.get("LAMKQ_ZDATA_REPO") or ctx.ROOT
DATA = "data"
SRC_GLOBS = ("HoSo/{c}.yaml", "HoSo/{c} - *.yaml", "build_{c}*.py", "fill_{c}*.py", "khac_phuc_{c}*.py",
             "chay_{c}.ps1", "chay_{c}.bat")
EXTRACT = ("ocr.json", "ocr.xlsx", "header_ocr.json", "metadata.json", "page_orient.json")
CK = "_checkpoint"
STOP = ("Z MỚI HƠN", "LỆCH")


class ZUnavailable(RuntimeError):
    pass


class LockBusy(RuntimeError):
    pass


def enabled() -> bool:
    return os.environ.get("LAMKQ_ZDATA", "1") != "0"


def host() -> str:
    return os.environ.get("LAMKQ_HOST") or socket.gethostname()


def z_ok() -> bool:
    return bool(os.environ.get("LAMKQ_CONTEXT_DIR")) or os.path.isdir(ctx.Z_ROOT)


# ---------------------------------------------------------------- đường dẫn
def data_dir(code: str) -> str:
    if not z_ok():
        raise ZUnavailable(f"không truy cập được Z ({ctx.Z_ROOT})")
    zf = ctx.z_dossier_folder(code)
    common = os.path.join(ctx.HOSO, f"{code} - {DATA}")
    if not zf:
        return common
    own = os.path.join(zf, ctx.WORK, DATA)
    # data đã nằm ở thư mục chung (trước khi hồ sơ có thư mục riêng trên Z) → dùng tiếp, không tách đôi
    return common if os.path.isdir(common) and not os.path.isdir(own) else own


def _code_ok(name: str, code: str) -> bool:
    return re.search(rf"(?<!\d){code}(?!\d)", name) is not None


def repo_files(code: str) -> dict[str, str]:
    """{đường dẫn tương đối kiểu 'HoSo/x.yaml': đường dẫn tuyệt đối} — nguồn của hồ sơ trong repo."""
    out = {}
    for pat in SRC_GLOBS:
        pat = pat.format(c=code)
        folder, mask = os.path.split(pat)
        base = os.path.join(REPO, folder)
        if not os.path.isdir(base):
            continue
        for n in os.listdir(base):
            p = os.path.join(base, n)
            if os.path.isfile(p) and fnmatch.fnmatch(n, mask) and _code_ok(n, code):
                out[f"{folder}/{n}" if folder else n] = p
    return out


def z_files(code: str, ddir: str | None = None) -> dict[str, str]:
    ddir = ddir or data_dir(code)
    out = {}
    if not os.path.isdir(ddir):
        return out
    for root, dirs, files in os.walk(ddir):
        dirs[:] = [d for d in dirs if d != CK]
        for n in files:
            if n.endswith(".tmp"):
                continue
            p = os.path.join(root, n)
            out[os.path.relpath(p, ddir).replace("\\", "/")] = p
    return out


def ck_local(code: str) -> str:
    return os.path.join(REPO, "Input", code, "ThucHien", CK)


# ---------------------------------------------------------------- sổ đồng bộ (riêng từng máy)
def state_path() -> str:
    if os.environ.get("LAMKQ_ZDATA_STATE"):
        return os.environ["LAMKQ_ZDATA_STATE"]
    g = os.path.join(REPO, ".git")
    return os.path.join(g, "lamkq_zdata.json") if os.path.isdir(g) else os.path.join(REPO, ".lamkq_zdata.json")


def load_state() -> dict:
    try:
        with open(state_path(), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_state(st: dict) -> None:
    p = state_path()
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=1)
    os.replace(tmp, p)


def digest(path: str) -> str:
    """SHA-256 nội dung, bỏ khác biệt CRLF / LF (git autocrlf mỗi máy một kiểu)."""
    with open(path, "rb") as f:
        return hashlib.sha256(f.read().replace(b"\r\n", b"\n")).hexdigest()


# ---------------------------------------------------------------- so sánh
def compare(code: str) -> list[dict]:
    """Mỗi file nguồn một dòng {rel, trang_thai, repo, z}."""
    st = load_state().get(code, {})
    rp, zp = repo_files(code), z_files(code)
    rows = []
    for rel in sorted(set(rp) | set(zp)):
        r, z = rp.get(rel), zp.get(rel)
        hr, hz = (digest(r) if r else None), (digest(z) if z else None)
        base = st.get(rel)
        if hr and hz and hr == hz:
            s = "GIỐNG"
        elif hr and not hz:
            s = "CHỈ REPO"
        elif hz and not hr:
            s = "CHỈ Z"
        elif base and base == hz:
            s = "MÁY NÀY SỬA"
        elif base and base == hr:
            s = "Z MỚI HƠN"
        else:
            s = "LỆCH"
        rows.append({"rel": rel, "trang_thai": s, "repo": r, "z": z, "hr": hr, "hz": hz})
    return rows


def diff_text(a: str, b: str, rel: str, n: int = 40) -> str:
    def lines(p):
        try:
            with open(p, encoding="utf-8") as f:
                return f.read().replace("\r\n", "\n").splitlines()
        except (OSError, UnicodeDecodeError):
            return ["<không đọc được dạng chữ>"]
    d = list(difflib.unified_diff(lines(a), lines(b), f"máy này/{rel}", f"Z/{rel}", n=1, lineterm=""))
    more = f"\n      … còn {len(d) - n} dòng khác" if len(d) > n else ""
    return "\n".join("      " + x for x in d[:n]) + more


def report(code: str, rows: list[dict], show_diff: bool = True) -> int:
    """In bảng so sánh. Trả 1 khi có dòng phải dừng."""
    if not rows:
        print(f"[zdata] {code}: chưa có file data nào ở repo lẫn trên Z")
        return 0
    stop = 0
    for r in rows:
        print(f"  [{r['trang_thai']}] {r['rel']}")
        if r["trang_thai"] in STOP:
            stop = 1
            if show_diff:
                print(diff_text(r["repo"], r["z"], r["rel"]))
    if stop:
        print(f"[zdata] {code}: DỪNG — bản máy này và bản Z khác nhau, không tự chọn. Người dùng chọn: "
              f"`python Core/Tools/zdata.py keo {code} --ghi` (lấy bản Z) hoặc "
              f"`python Core/Tools/zdata.py day {code} --ghi --de` (lấy bản máy này).")
    return stop


# ---------------------------------------------------------------- khóa
@contextlib.contextmanager
def lock_guard(code: str):
    """Ghi lên Z khi khóa hồ sơ trống hoặc do máy này giữ (AGENTS mục 16)."""
    lock = ctx.read_lock(code)
    if lock and lock.get("may") != host():
        raise LockBusy(f"{code} đang do {ctx.lock_text(lock)} giữ — không ghi data lên Z")
    temp = None
    if not lock:
        path = ctx.lock_path(code)
        now = dt.datetime.now().isoformat(timespec="seconds")
        data = {"ten": code, "ai": f"zdata-{host()}", "may": host(), "bat_dau": now, "gia_han": now,
                "ghi_chu": "khóa tạm khi ghi data lên Z"}
        try:
            ctx.create_new(path, json.dumps(data, ensure_ascii=False, indent=1))
            temp = path
        except FileExistsError:
            lock = ctx.read_lock(code) or {}
            if lock.get("may") != host():
                raise LockBusy(f"{code} vừa bị {ctx.lock_text(lock)} giữ — không ghi data lên Z")
    try:
        yield
    finally:
        if temp:
            cur = ctx._read_lock_file(temp) or {}
            if cur.get("ai") == f"zdata-{host()}":
                os.remove(temp)


def _copy(src: str, dst: str) -> None:
    ctx.make_dirs(os.path.dirname(dst))
    tmp = f"{dst}.{os.getpid()}.tmp"
    shutil.copy2(src, tmp)
    os.replace(tmp, dst)


# ---------------------------------------------------------------- lệnh
def push(code: str, write: bool = False, force: bool = False, only_missing: bool = False) -> int:
    """repo -> Z. ``force``: ghi cả dòng Z MỚI HƠN / LỆCH (người dùng đã chọn bản máy này).
    ``only_missing``: chỉ chép khi Z chưa có file nguồn nào (chuyển dần). Trả số file bị chặn."""
    ddir = data_dir(code)
    rows = compare(code)
    if only_missing and (not any(r["repo"] for r in rows) or any(r["z"] for r in rows)):
        return 0                       # máy này không có nguồn, hoặc Z đã có data -> không chuyển
    todo, blocked = [], 0
    for r in rows:
        s = r["trang_thai"]
        if s in ("CHỈ REPO", "MÁY NÀY SỬA") or (force and s in STOP):
            todo.append(r)
        elif s in STOP:
            blocked += 1
            print(f"  [{s}] {r['rel']} — không ghi đè bản Z (người dùng chọn: keo / day --de)")
    ck = []
    lc = ck_local(code)
    for n in EXTRACT:
        src, dst = os.path.join(lc, n), os.path.join(ddir, CK, n)
        if os.path.isfile(src) and (not os.path.isfile(dst) or
                                    (digest(src) != digest(dst) and os.path.getmtime(src) > os.path.getmtime(dst))):
            ck.append((src, dst))
    if not todo and not ck:
        if not only_missing:
            print(f"[zdata] {code}: Z đã có bản mới nhất" + (f", chặn {blocked}" if blocked else ""))
        _remember(code, rows)
        return blocked
    for r in todo:
        print(f"  {'chép lên Z' if write else 'sẽ chép lên Z'}: {r['rel']} ({r['trang_thai']})")
    for src, _ in ck:
        print(f"  {'chép lên Z' if write else 'sẽ chép lên Z'}: {CK}/{os.path.basename(src)}")
    if write:
        with lock_guard(code):
            for r in todo:
                _copy(r["repo"], os.path.join(ddir, *r["rel"].split("/")))
            for src, dst in ck:
                _copy(src, dst)
        _remember(code, compare(code))
    print(f"[zdata] {code}: {'đã chép' if write else 'chạy thử'} {len(todo) + len(ck)} file lên {ddir}"
          + (f", chặn {blocked}" if blocked else ""))
    return blocked


def pull(code: str, write: bool = False, all_states: bool = True) -> int:
    """Z -> repo. ``all_states=False``: chỉ file máy này chưa có (CHỈ Z) — bước tự động của lam.py."""
    ddir = data_dir(code)
    rows = compare(code)
    want = ("CHỈ Z",) + (("Z MỚI HƠN", "LỆCH") if all_states else ())
    todo = [r for r in rows if r["trang_thai"] in want]
    lc = ck_local(code)
    ck = [(os.path.join(ddir, CK, n), os.path.join(lc, n)) for n in EXTRACT
          if os.path.isfile(os.path.join(ddir, CK, n)) and not os.path.isfile(os.path.join(lc, n))]
    for r in todo:
        warn = " — GHI ĐÈ bản máy này" if r["repo"] else ""
        print(f"  {'chép về' if write else 'sẽ chép về'}: {r['rel']} ({r['trang_thai']}){warn}")
    for src, _ in ck:
        print(f"  {'chép về' if write else 'sẽ chép về'}: Input/{code}/ThucHien/{CK}/{os.path.basename(src)}")
    if write:
        for r in todo:
            _copy(r["z"], os.path.join(REPO, *r["rel"].split("/")))
        for src, dst in ck:
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
        _remember(code, compare(code))
    if todo or ck:
        print(f"[zdata] {code}: {'đã chép' if write else 'chạy thử'} {len(todo) + len(ck)} file từ Z về máy này")
    return len(todo) + len(ck)


def _remember(code: str, rows: list[dict]) -> None:
    """Ghi vào sổ máy này bản Z hiện tại của các file đã giống nhau."""
    st = load_state()
    cur = st.setdefault(code, {})
    changed = False
    for r in rows:
        if r["trang_thai"] == "GIỐNG" and cur.get(r["rel"]) != r["hz"]:
            cur[r["rel"]] = r["hz"]
            changed = True
    if changed:
        save_state(st)


def prepare(code: str) -> bool:
    """Bước đầu của ``lam.py``: kéo file máy này chưa có, dừng khi bản máy này và bản Z khác nhau.
    Trả False = phải dừng dựng."""
    rows = compare(code)
    stop = [r for r in rows if r["trang_thai"] in STOP]
    if stop:
        report(code, stop)
        return False
    mine = [r["rel"] for r in rows if r["trang_thai"] in ("MÁY NÀY SỬA", "CHỈ REPO")]
    if mine:
        print(f"[zdata] {code}: máy này có bản mới hơn Z ({', '.join(mine)}) — chép lên Z sau khi dựng")
    pull(code, write=True, all_states=False)
    _remember(code, rows)
    return True


def migrate(code: str) -> None:
    """Chuyển dần: hồ sơ được mở mà Z chưa có data -> chép data của máy này lên. Không chặn việc đang làm."""
    if not enabled() or not re.fullmatch(r"\d{6}", code or ""):
        return
    try:
        if repo_files(code):
            push(code, write=True, only_missing=True)
    except Exception as e:  # noqa: BLE001
        print(f"[zdata] {code}: chưa chép được data lên Z ({type(e).__name__}: {e})")


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    # migrate: context.py gọi sau khi khóa / mở hồ sơ (tiến trình con, tránh vòng import context ↔ zdata)
    ap.add_argument("lenh", choices=["kiem", "day", "keo", "chuyen", "migrate"])
    ap.add_argument("codes", nargs="+")
    ap.add_argument("--ghi", action="store_true", help="ghi thật (mặc định chạy thử)")
    ap.add_argument("--de", action="store_true", help="day: ghi đè cả file Z MỚI HƠN / LỆCH (người dùng đã chọn)")
    a = ap.parse_args(argv)
    rc = 0
    for c in a.codes:
        code = ctx.norm_code(c)
        if a.lenh == "migrate":
            migrate(code)  # tự bắt lỗi, không đổi mã thoát
            continue
        try:
            if a.lenh == "kiem":
                print(f"[zdata] {code}: {data_dir(code)}")
                rc = max(rc, report(code, compare(code)))
            elif a.lenh == "day":
                rc = max(rc, 1 if push(code, a.ghi, force=a.de) else 0)
            elif a.lenh == "chuyen":
                push(code, a.ghi, only_missing=True)
            else:
                pull(code, a.ghi)
        except (ZUnavailable, LockBusy) as e:
            print(f"[zdata] {code}: {e}")
            rc = max(rc, 2)
    return rc


if __name__ == "__main__":
    sys.exit(main())
