# -*- coding: utf-8 -*-
"""Log chạy hồ sơ dùng chung mọi máy (người dùng yêu cầu 09/12/2026, AGENTS mục 17).

``<Z 2026>\\Claude - Work\\Log\\log_<tên máy>.jsonl`` — **mỗi máy một file** (không hai máy ghi chung một file),
mỗi lần chạy một dòng JSON: thời gian, máy, tài khoản Windows, hồ sơ, lệnh, việc, kết quả (QA, chép Z),
còn thiếu (ô chờ số liệu, câu chờ người dùng / GĐV lấy từ dòng `Cần người dùng quyết` của context), file đã ghi.
Mỗi dòng ghi bằng một lần ``write`` ở chế độ nối (an toàn khi hai tiến trình cùng máy ghi). Không vào được Z
→ ghi tạm ``.git\\lamkq_log_cho.jsonl``, lần ghi sau đẩy lên.

Ghi tự động trong ``lam.py`` (dựng), ``PDFExporter.export_files`` (xuất PDF), ``ai_files.py chep --ghi`` (chép Z),
``qa_check.py final-check`` — không cần ai nhớ ghi. Ghi log lỗi thì chỉ in cảnh báo, không bao giờ chặn việc chính.

    python Core/Tools/runlog.py xem                          # 30 dòng mới nhất mọi máy
    python Core/Tools/runlog.py xem --theo ho-so --ho-so 150039
    python Core/Tools/runlog.py xem --theo may --tu 01/12/2026 --den 09/12/2026
    python Core/Tools/runlog.py xem --theo ngay --n 0         # tất cả
    python Core/Tools/runlog.py ghi 150039 "sửa tay" --ket-qua "..." --con-thieu "..."   # ghi tay một dòng

Tắt: ``$env:LAMKQ_LOG = "0"``.
"""
from __future__ import annotations

import argparse
import datetime as dt
import getpass
import glob
import json
import os
import re
import socket
import sys
import time

try:
    from . import context as ctx
except ImportError:
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
    from Core.Tools import context as ctx

LOG = "Log"


def host() -> str:
    return os.environ.get("LAMKQ_HOST") or socket.gethostname()


def user() -> str:
    try:
        return os.environ.get("LAMKQ_USER") or getpass.getuser()
    except Exception:  # noqa: BLE001
        return "?"


def log_dir() -> str:
    return os.path.join(ctx.CTX, LOG)


def log_path(h: str | None = None) -> str:
    safe = re.sub(r"[^\w.\-]", "_", h or host())
    return os.path.join(log_dir(), f"log_{safe}.jsonl")


def pending_path() -> str:
    if os.environ.get("LAMKQ_LOG_CHO"):
        return os.environ["LAMKQ_LOG_CHO"]
    g = os.path.join(ctx.ROOT, ".git")
    return os.path.join(g, "lamkq_log_cho.jsonl") if os.path.isdir(g) else os.path.join(ctx.ROOT, ".lamkq_log_cho.jsonl")


def code_of(*texts) -> str:
    for t in texts:
        m = re.search(r"(?<!\d)(?:Q3\d{2}[A-D])?(\d{6})(?!\d)", str(t or ""))
        if m:
            return m.group(1)
    return ""


def can_quyet(code: str) -> str:
    """Dòng `Cần người dùng quyết` trong context hồ sơ (câu chờ người dùng / GĐV)."""
    try:
        p = ctx.dossier_path(code)
        v = ctx.fields_of(ctx.read_text(p)).get("Cần người dùng quyết", "")
        return "" if ctx.blank(v) or v.strip().lower().startswith("không") else ctx.short(v, 400)
    except Exception:  # noqa: BLE001
        return ""


def _short_path(f: str) -> str:
    """Đường dẫn trong workspace ghi tương đối; ngoài workspace (Z, ổ khác) giữ nguyên."""
    try:
        r = os.path.relpath(f, ctx.ROOT)
        return f if r.startswith("..") else r.replace("\\", "/")
    except ValueError:
        return f


def _append(path: str, line: str) -> None:
    """Nối một khối dòng. Windows không nối nguyên tử (CRT tự seek cuối file rồi mới ghi) → hai tiến trình cùng
    máy (lam.py + qa_check) có thể đè nhau: khóa byte 0 của file (LockFile, chạy cả trên ổ mạng) trong lúc ghi."""
    if os.path.dirname(path):
        ctx.make_dirs(os.path.dirname(path))
    data = line.encode("utf-8")
    for i in range(10):
        try:
            with open(path, "ab") as f:
                if os.name == "nt":
                    import msvcrt
                    f.seek(0)
                    msvcrt.locking(f.fileno(), msvcrt.LK_LOCK, 1)   # tự thử lại ~10 s
                    try:
                        f.seek(0, 2)
                        f.write(data)
                        f.flush()
                    finally:
                        f.seek(0)
                        msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
                else:
                    import fcntl
                    fcntl.flock(f, fcntl.LOCK_EX)
                    f.write(data)
                    f.flush()
            return
        except OSError:                           # file đang bị giữ — thử lại
            if i == 9:
                raise
            time.sleep(0.1 * (i + 1))


def ghi(code: str, viec: str, ket_qua: str = "", con_thieu=None, files=None, lenh: str | None = None,
        chep_z: bool | None = None, quiet: bool = True) -> dict | None:
    """Ghi một dòng log. Không bao giờ ném lỗi ra ngoài."""
    if os.environ.get("LAMKQ_LOG", "1") == "0":
        return None
    try:
        thieu = [x for x in (con_thieu or []) if x]
        cq = can_quyet(code) if code else ""
        if cq:
            thieu.append(f"Cần người dùng quyết: {cq}")
        e = {
            "thoi_gian": dt.datetime.now().isoformat(timespec="seconds"),
            "may": host(),
            "tai_khoan": user(),
            "ho_so": code or "",
            "lenh": lenh if lenh is not None else " ".join([os.path.basename(sys.argv[0])] + sys.argv[1:]),
            "viec": viec,
            "ket_qua": ket_qua,
            "chep_z": chep_z,
            "con_thieu": thieu,
            "file": [_short_path(f) for f in (files or [])][:200],
        }
        line = json.dumps(e, ensure_ascii=False) + "\n"
        try:
            if not (os.environ.get("LAMKQ_CONTEXT_DIR") or os.path.isdir(ctx.Z_ROOT)):
                raise OSError("không vào được Z")
            _flush_pending()
            _append(log_path(), line)
        except OSError as err:
            _append(pending_path(), line)
            if not quiet:
                print(f"[log] chưa ghi được lên Z ({err}) — giữ tạm {pending_path()}")
        return e
    except Exception as err:  # noqa: BLE001 — log không bao giờ chặn việc chính
        print(f"[log] bỏ qua ({type(err).__name__}: {err})")
        return None


def _flush_pending() -> None:
    p = pending_path()
    if not os.path.isfile(p):
        return
    with open(p, encoding="utf-8") as f:
        data = f.read()
    if data.strip():
        _append(log_path(), data if data.endswith("\n") else data + "\n")
    os.remove(p)


def files_since(code: str, t0: float) -> list[str]:
    """File trong Input\\<6 số> (trừ _checkpoint, _optimized) sửa từ thời điểm t0 — file một lần chạy đã ghi."""
    base = os.path.join(ctx.ROOT, "Input", code)
    out = []
    for root, dirs, files in os.walk(base):
        dirs[:] = [d for d in dirs if d not in ("_checkpoint", "_optimized")]
        for n in files:
            p = os.path.join(root, n)
            try:
                if os.path.getmtime(p) >= t0 - 1 and not n.startswith("~$"):
                    out.append(p)
            except OSError:
                pass
    return sorted(out)


# ---------------------------------------------------------------- đọc / tổng hợp
def read_all() -> list[dict]:
    rows = []
    for p in sorted(glob.glob(os.path.join(log_dir(), "log_*.jsonl"))):
        with open(p, encoding="utf-8") as f:
            for i, line in enumerate(f, 1):
                line = line.strip()
                if not line:
                    continue
                try:
                    rows.append(json.loads(line))
                except ValueError:
                    rows.append({"thoi_gian": "", "may": os.path.basename(p), "viec": f"[dòng hỏng {i}]"})
    rows.sort(key=lambda r: r.get("thoi_gian", ""))
    return rows


def _d(s: str) -> dt.date:
    return dt.datetime.strptime(s, "%d/%m/%Y").date()


def filt(rows, ho_so=None, may=None, tu=None, den=None):
    out = []
    for r in rows:
        try:
            d = dt.datetime.fromisoformat(r.get("thoi_gian", "")).date()
        except ValueError:
            d = None
        if ho_so and r.get("ho_so") != ho_so[-6:]:
            continue
        if may and may.lower() not in r.get("may", "").lower():
            continue
        if tu and (d is None or d < _d(tu)):
            continue
        if den and (d is None or d > _d(den)):
            continue
        out.append(r)
    return out


def _cell(s, n):
    s = str(s if s is not None else "").replace("\n", " ")
    return s if len(s) <= n else s[: n - 1] + "…"


def line_of(r: dict) -> str:
    try:
        t = dt.datetime.fromisoformat(r["thoi_gian"]).strftime("%d/%m %H:%M")
    except (KeyError, ValueError):
        t = "?"
    z = {True: "Z✔", False: "Z✘"}.get(r.get("chep_z"), "")
    thieu = "; ".join(r.get("con_thieu") or [])
    return (f"{t:<11} {_cell(r.get('may'), 14):<14} {_cell(r.get('ho_so'), 6):<6} {_cell(r.get('viec'), 26):<26} "
            f"{_cell(r.get('ket_qua'), 42):<42} {z:<3} {_cell(thieu, 60)}")


HEAD = f"{'Thời gian':<11} {'Máy':<14} {'Hồ sơ':<6} {'Việc':<26} {'Kết quả':<42} {'Z':<3} Còn thiếu"


def show(rows, theo: str = "", n: int = 30) -> None:
    if n:
        rows = rows[-n:]
    if not rows:
        print("(không có dòng log nào)")
        return
    if not theo:
        print(HEAD)
        for r in rows:
            print(line_of(r))
        return
    key = {"ngay": lambda r: r.get("thoi_gian", "")[:10],
           "ho-so": lambda r: r.get("ho_so") or "(không hồ sơ)",
           "may": lambda r: r.get("may", "?")}[theo]
    groups: dict[str, list] = {}
    for r in rows:
        groups.setdefault(key(r), []).append(r)
    for k in sorted(groups):
        g = groups[k]
        last = g[-1]
        print(f"\n== {k} — {len(g)} lần chạy; máy: {', '.join(sorted({x.get('may', '?') for x in g}))}; "
              f"hồ sơ: {', '.join(sorted({x.get('ho_so') for x in g if x.get('ho_so')})) or '-'}")
        if theo == "ho-so" and last.get("con_thieu"):
            print(f"   Còn thiếu (lần cuối): {'; '.join(last['con_thieu'])}")
        print("   " + HEAD)
        for r in g:
            print("   " + line_of(r))


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    x = sub.add_parser("xem")
    x.add_argument("--theo", choices=["ngay", "ho-so", "may"], default="")
    x.add_argument("--ho-so")
    x.add_argument("--may")
    x.add_argument("--tu", help="dd/mm/yyyy")
    x.add_argument("--den", help="dd/mm/yyyy")
    x.add_argument("--n", type=int, default=30, help="số dòng mới nhất (0 = tất cả)")
    x.add_argument("--json", action="store_true", help="in JSON (để máy đọc)")
    g = sub.add_parser("ghi")
    g.add_argument("ho_so")
    g.add_argument("viec")
    g.add_argument("--ket-qua", default="")
    g.add_argument("--con-thieu", action="append", default=[])
    g.add_argument("--file", action="append", default=[])
    a = ap.parse_args(argv)
    if a.cmd == "ghi":
        e = ghi(ctx.norm_code(a.ho_so), a.viec, a.ket_qua, a.con_thieu, a.file, quiet=False)
        print(json.dumps(e, ensure_ascii=False) if e else "(không ghi)")
        return 0
    rows = filt(read_all(), a.ho_so, a.may, a.tu, a.den)
    if a.json:
        print(json.dumps(rows[-a.n:] if a.n else rows, ensure_ascii=False, indent=1))
    else:
        show(rows, a.theo, a.n)
    return 0


if __name__ == "__main__":
    sys.exit(main())
