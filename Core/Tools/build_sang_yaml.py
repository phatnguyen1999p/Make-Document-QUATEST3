# -*- coding: utf-8 -*-
"""
Chuyển script hồ sơ cũ ``build_<6 số>.py`` (CONFIG của ``nuoc_common`` / CASE của ``build_khinen_tong_dau``) sang
file dữ liệu ``HoSo/<6 số>.yaml`` chạy bằng ``python lam.py <6 số>`` (AGENTS mục 10, 02/12/2026).

Cách làm: nạp script với các hàm đọc file (khung TBKQ, PYC, glob ảnh) thay bằng "dấu" -> ghi YAML (dấu thành thẻ
``!draft_params``, ``$pyc_sample``, ``!glob1``…, đường dẫn thành ``!in``/``!ws``) -> nạp lại YAML với cùng các dấu và
SO SÁNH với cấu hình gốc. Khớp = YAML dựng ra đúng cấu hình build cũ (không cần file đầu vào trên máy).

    python Core/Tools/build_sang_yaml.py build_137038.py [build_…] [--ghi] [--ten "139329 - nuoc"]

Không ``--ghi``: chỉ chuyển + so, không ghi file. Script có hàm Python trong cấu hình (vd ``after_results``) -> báo,
phải chuyển tay sang dữ liệu (vd ``noise_table``).
"""
from __future__ import annotations

import argparse
import dataclasses
import datetime
import glob as glob_mod
import importlib.util
import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__khong_dong_bo_Z__"

from Core.Engines import hoso_yaml as HY  # noqa: E402


# ---------------------------------------------------------------------------
# Dấu thay cho hàm đọc file
# ---------------------------------------------------------------------------
class DraftP:
    def __init__(self, path, with_limit=False, opts=None):
        self.path, self.with_limit, self.opts = path, bool(with_limit), dict(opts or {})


class DraftL:
    def __init__(self, path, opts=None):
        self.path, self.opts = path, dict(opts or {})


class PycIdx:
    def __init__(self, path):
        self.path = path


class GlobHit:
    def __init__(self, pattern):
        self.pattern = pattern

    def __lt__(self, other):              # sorted(glob(...)) trong script
        return self.pattern < other.pattern


class DraftN:
    def __init__(self, path, opts=None):
        self.path, self.opts = path, dict(opts or {})


class NamesEn:
    def __init__(self, args):
        self.args = dict(args)


SAMPLE_KEY = "__sample__"


class _Lamkq:
    """Hàm dùng trong mã nguồn đã ``--sua`` (``_LAMKQ.draft_names(FORM, ten_sua=FIX)``…) — tên các thẻ YAML mới."""

    @staticmethod
    def draft_names(path, **opts):
        return DraftN(path, opts)

    @staticmethod
    def names_en(vn, en, **opts):
        return NamesEn(dict(vn=vn, en=en, **opts))

    @staticmethod
    def sample(ho_so, i=0, **opts):
        return {SAMPLE_KEY: dict(ho_so=ho_so, i=i, **opts)}


NSH_KEY, PYC_KEY = "__nsh_base__", "__pyc_sample__"


def _stub_pyc_sample(code6, key, pyc, time, vi_tri, field=None, tbkq=("pH",), equip=("mettler_s2",), photo=None, **kw):
    return {PYC_KEY: dict(dict(code6=code6, key=key, pyc=pyc.path, time=time, vi_tri=vi_tri, field=field, tbkq=tbkq,
                               equip=equip, photo=photo), **kw)}


class StubResolver:
    """Giải thẻ YAML thành cùng các dấu -> so được với cấu hình gốc nạp bằng dấu."""

    def draft_params(self, path, with_limit=False, opts=None):
        return DraftP(path, with_limit, opts)

    def draft_limits(self, path, opts=None):
        return DraftL(path, opts)

    def draft_methods(self, path, opts=None):
        return ("$dm", path, dict(opts or {}))

    def draft_names(self, path, opts=None):
        return DraftN(path, opts)

    def names_en(self, args):
        return NamesEn(args)

    def sample(self, args):
        return {SAMPLE_KEY: dict(args)}

    def nsh_base(self, draft):
        return {NSH_KEY: draft}

    def pyc_sample(self, args):
        return {PYC_KEY: dict(args)}

    def glob1(self, pattern):
        return GlobHit(pattern)


def install_stubs():
    import nuoc_common as N
    N.params_from_draft = lambda path, with_limit=False, **opts: DraftP(path, with_limit, opts)
    N.limits_from_draft = lambda path, **opts: DraftL(path, opts)
    N.nsh_base = lambda draft=None: {NSH_KEY: draft}
    N.pyc_index = lambda path: (PycIdx(path), None)
    N.pyc_sample = _stub_pyc_sample
    glob_mod.glob = lambda pattern, *a, **k: [GlobHit(pattern)]


def import_build(path, sua=None):
    """Nạp script build. ``sua``: [(chuỗi cũ, chuỗi mới)] sửa mã nguồn trước khi nạp (chỉ ở bước ghi YAML — để phép
    biến đổi dữ liệu đọc từ file thành tùy chọn của thẻ, vd ``method_sub``, ``bo``); bước ``--kiem`` nạp bản gốc."""
    name = os.path.splitext(os.path.basename(path))[0]
    if name in sys.modules and not sua:
        return sys.modules[name]
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    if sua:
        with open(path, encoding="utf-8") as f:
            src = f.read()
        for a, b in sua:
            if a not in src:
                raise Problem(f"--sua: không thấy {a[:60]!r}")
            src = src.replace(a, b)
        mod.__file__ = path
        mod.__dict__["_LAMKQ"] = _Lamkq
        exec(compile(src, path, "exec"), mod.__dict__)  # noqa: S102 — script hồ sơ trong repo
    else:
        spec.loader.exec_module(mod)
    return mod


def default_name(path, code6):
    """build_139329_nuoc.py -> '139329 - nuoc'; build_137038.py -> '137038'."""
    stem = os.path.splitext(os.path.basename(path))[0]
    m = re.match(r"build_\d{6}_(\w+)$", stem)
    return f"{code6} - {m.group(1)}" if m else code6


# ---------------------------------------------------------------------------
# Kiểm bằng dữ liệu giả: chạy script gốc và YAML trên CÙNG đầu vào giả (khung TBKQ, PYC, ảnh) rồi so cấu hình
# ---------------------------------------------------------------------------
class FakePyc(dict):
    def __missing__(self, k):
        v = [(f"Coliforms {k}", f"PP-{k}-1"), (f"Amoni {k}", f"PP-{k}-2"), ("Hoạt độ phóng xạ", f"PP-{k}-3")]
        self[k] = v
        return v


def _fake_params(path, with_limit=False):
    t = os.path.basename(path)
    rows = [("pH", "-", "Đo tại hiện trường"), ("Nhiệt độ", "°C", "Đo tại hiện trường"),
            (f"TDS {t}", "mg/L", f"PP1 {t}"), (f"Coliforms tổng số {t}", "CFU/100 mL", f"PP2 {t}"),
            ("Clo dư tự do", "mg/L", "Đo tại hiện trường"), (f"Mùi {t}", "-", "Cảm quan"),
            (f"Streptococci feacal (NO3-) {t}", "CFU/250 mL", f"PP3 {t}"),   # lỗi gõ của form -> thử ten_sua
            (f"Hoạt độ phóng xạ alpha {t}", "Bq/L", f"PP4 {t}")]
    if with_limit:
        rows = [r + (f"Trong khoảng (6 - 8,5) {t}",) for r in rows]
    return rows


def install_fakes():
    import nuoc_common as N
    import form_names_en as FE
    N.params_from_draft = _fake_params
    FE.params_from_draft = _fake_params
    FE.names_en_from_forms = lambda vn, en: {r[0]: f"EN {r[0]} {os.path.basename(en)} " for r in _fake_params(vn)}
    N.pyc_index = lambda path: (FakePyc(), {"path": path})
    glob_mod.glob = lambda pattern, *a, **k: [pattern.replace("*", "§")]


def verify(path, ten=None):
    mod = import_build(path)
    if hasattr(mod, "CONFIG"):
        orig = dict(mod.CONFIG)
        code6 = orig["code6"]
        if not orig.get("keep_cert_date"):
            orig.pop("cert_date", None)
    else:
        orig, code6 = mod.CASE, mod.CASE.code6
    yp = os.path.join(HY.HOSO_DIR, f"{ten or default_name(path, code6)}.yaml")
    back = HY.load(yp, resolver=HY.RealResolver())["cau_hinh"]
    if not hasattr(mod, "CONFIG"):
        from Core.Engines import khinen_case
        back = khinen_case(back)
    return yp, _diff(norm(orig), norm(back))


# ---------------------------------------------------------------------------
# Chuyển giá trị -> cây YAML
# ---------------------------------------------------------------------------
class Problem(Exception):
    pass


def _path_tag(p, code6):
    if not isinstance(p, str) or not os.path.isabs(p):
        return p
    inp = os.path.normcase(os.path.join(WORKSPACE, "Input", code6)) + os.sep
    ws = os.path.normcase(WORKSPACE) + os.sep
    q = os.path.normcase(os.path.normpath(p))
    if q.startswith(inp):
        return HY.Tagged("!in", os.path.normpath(p)[len(inp):].replace("\\", "/"))
    if q.startswith(ws):
        return HY.Tagged("!ws", os.path.normpath(p)[len(ws):].replace("\\", "/"))
    return p


def to_yaml_tree(x, code6, where="cau_hinh"):
    if isinstance(x, DraftP):
        m = {"path": _path_tag(x.path, code6)}
        if x.with_limit:
            m["with_limit"] = True
        m.update(to_yaml_tree(x.opts, code6, f"{where}.opts"))
        return HY.Tagged("!draft_params", m, flow=not x.opts)
    if isinstance(x, DraftL):
        m = {"path": _path_tag(x.path, code6)}
        m.update(to_yaml_tree(x.opts, code6, f"{where}.opts"))
        return HY.Tagged("!draft_limits", m, flow=not x.opts)
    if isinstance(x, DraftN):
        m = {"path": _path_tag(x.path, code6)}
        m.update(to_yaml_tree(x.opts, code6, f"{where}.opts"))
        return HY.Tagged("!draft_names", m, flow=not x.opts)
    if isinstance(x, NamesEn):
        m = {k: _path_tag(v, code6) if k in ("vn", "en") else to_yaml_tree(v, code6, f"{where}.{k}")
             for k, v in x.args.items()}
        return HY.Tagged("!names_en", m)
    if isinstance(x, GlobHit):
        t = _path_tag(x.pattern, code6)
        if not (isinstance(t, HY.Tagged) and t.tag == "!in"):
            raise Problem(f"{where}: glob ngoài Input\\{code6}: {x.pattern}")
        return HY.Tagged("!glob1", t.value)
    if isinstance(x, PycIdx):
        return _path_tag(x.path, code6)
    if isinstance(x, dict):
        out = {}
        if NSH_KEY in x:
            out["$nsh_base"] = to_yaml_tree(x[NSH_KEY], code6, f"{where}.$nsh_base")
        if PYC_KEY in x:
            out["$pyc_sample"] = to_yaml_tree(x[PYC_KEY], code6, f"{where}.$pyc_sample")
        if SAMPLE_KEY in x:
            out["$sample"] = to_yaml_tree(x[SAMPLE_KEY], code6, f"{where}.$sample")
        for k, v in x.items():
            if k in (NSH_KEY, PYC_KEY, SAMPLE_KEY):
                continue
            if not isinstance(k, str):
                raise Problem(f"{where}: khóa không phải chữ: {k!r}")
            out[k] = to_yaml_tree(v, code6, f"{where}.{k}")
        return out
    if isinstance(x, (list, tuple)):
        return [to_yaml_tree(v, code6, f"{where}[{i}]") for i, v in enumerate(x)]
    if callable(x):
        raise Problem(f"{where}: là hàm Python ({getattr(x, '__name__', x)}) — chuyển tay sang dữ liệu")
    if isinstance(x, (datetime.date, datetime.datetime)):
        raise Problem(f"{where}: ngày kiểu date — ghi chuỗi dd/mm/yyyy")
    if isinstance(x, str):
        return _path_tag(x, code6)
    if x is None or isinstance(x, (bool, int, float)):
        return x
    raise Problem(f"{where}: kiểu {type(x).__name__} chưa hỗ trợ")


def norm(x):
    """Dạng so sánh: tuple -> list, đường dẫn chuẩn hóa, dấu -> tuple."""
    if isinstance(x, DraftP):
        return ("$dp", os.path.normcase(os.path.normpath(x.path)), x.with_limit, norm(x.opts))
    if isinstance(x, DraftL):
        return ("$dl", os.path.normcase(os.path.normpath(x.path)), norm(x.opts))
    if isinstance(x, GlobHit):
        return ("$glob", os.path.normcase(os.path.normpath(x.pattern)))
    if isinstance(x, DraftN):
        return ("$dn", os.path.normcase(os.path.normpath(x.path)), norm(x.opts))
    if isinstance(x, NamesEn):
        return ("$en", norm(x.args))
    if isinstance(x, PycIdx):
        return norm(x.path)
    if isinstance(x, dict):
        return {k: norm(v) for k, v in x.items()}
    if isinstance(x, (list, tuple)):
        return [norm(v) for v in x]
    if isinstance(x, str) and os.path.isabs(x):
        return os.path.normcase(os.path.normpath(x))
    if dataclasses.is_dataclass(x) and not isinstance(x, type):
        return {f.name: norm(getattr(x, f.name)) for f in dataclasses.fields(x)}
    return x


def _diff(a, b, where="cau_hinh", out=None):
    out = [] if out is None else out
    if isinstance(a, dict) and isinstance(b, dict):
        for k in sorted(set(a) | set(b), key=str):
            if k not in a or k not in b:
                out.append(f"{where}.{k}: chỉ có ở {'gốc' if k in a else 'YAML'}")
            else:
                _diff(a[k], b[k], f"{where}.{k}", out)
    elif isinstance(a, list) and isinstance(b, list) and len(a) == len(b):
        for i, (u, v) in enumerate(zip(a, b)):
            _diff(u, v, f"{where}[{i}]", out)
    elif a != b:
        out.append(f"{where}: gốc {a!r} ≠ YAML {b!r}")
    return out


def _dataclass_dict(obj):
    """Trường khác mặc định của dataclass (đủ để dựng lại), trường lồng dataclass -> dict."""
    out = {}
    for f in dataclasses.fields(obj):
        v = getattr(obj, f.name)
        has_def = f.default is not dataclasses.MISSING or f.default_factory is not dataclasses.MISSING  # noqa: E501
        dv = f.default if f.default is not dataclasses.MISSING else (
            f.default_factory() if f.default_factory is not dataclasses.MISSING else None)
        if has_def and v == dv:
            continue
        out[f.name] = _dataclass_dict(v) if dataclasses.is_dataclass(v) else v
    return out


def _mo_ta(doc, code6, phan):
    doc = (doc or "").strip("\n")
    run = f"python lam.py {code6}{' ' + phan if phan else ''}"
    doc = re.sub(r"python build_[\w]+\.py", run, doc)
    return HY.Literal(doc + "\n")


def convert(path, ten=None, ghi=False, sua=None):
    mod = import_build(path, sua)
    if hasattr(mod, "CONFIG"):
        eng, cfg = "nuoc", dict(mod.CONFIG)
        code6 = cfg["code6"]
        if not cfg.get("keep_cert_date"):
            cfg.pop("cert_date", None)          # ngày ban hành = ngày dựng (run tự đặt, AGENTS mục 2)
        orig = cfg
    elif hasattr(mod, "CASE"):
        eng = "khinen_tong_dau"
        orig = mod.CASE
        cfg = _dataclass_dict(mod.CASE)
        code6 = mod.CASE.code6
    else:
        raise Problem("không có CONFIG / CASE")
    name = ten or default_name(path, code6)
    phan = name.split(" - ", 1)[1] if " - " in name else None
    tree = {"bo_dung": eng, "mo_ta": _mo_ta(mod.__doc__, code6, phan),
            "cau_hinh": to_yaml_tree(cfg, code6)}
    text = HY.dump(tree)
    out = os.path.join(HY.HOSO_DIR, f"{name}.yaml")
    tmp = out if ghi else os.path.join(os.environ.get("TEMP", WORKSPACE), f"_kiem_{name}.yaml")
    os.makedirs(os.path.dirname(tmp), exist_ok=True)
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
    back = HY.load(tmp, resolver=StubResolver())["cau_hinh"]
    if eng == "khinen_tong_dau":
        from Core.Engines import khinen_case
        back = khinen_case(back)
    d = _diff(norm(orig), norm(back))
    if not ghi:
        os.remove(tmp)
    return out, d


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="+")
    ap.add_argument("--ghi", action="store_true")
    ap.add_argument("--ten", help="tên file HoSo (không đuôi), vd '139329 - nuoc' — chỉ khi chuyển 1 file")
    ap.add_argument("--sua", help="file JSON [[chuỗi cũ, chuỗi mới], …] sửa mã nguồn trước khi chuyển (chỉ 1 file): "
                                   "biến phép biến đổi dữ liệu đọc từ khung thành tùy chọn thẻ (ten_sua, bo_ten, "
                                   "_LAMKQ.draft_names / names_en / sample)")
    ap.add_argument("--kiem", action="store_true",
                    help="so script gốc với HoSo/*.yaml đã ghi, trên cùng dữ liệu giả (khung TBKQ, PYC, ảnh)")
    a = ap.parse_args()
    if a.kiem:
        install_fakes()
    else:
        install_stubs()
    bad = 0
    for f in a.files:
        try:
            if a.kiem:
                out, d = verify(f, a.ten if len(a.files) == 1 else None)
            else:
                sua = None
                if a.sua and len(a.files) == 1:
                    import json
                    with open(a.sua, encoding="utf-8") as fh:
                        sua = [tuple(x) for x in json.load(fh)]
                out, d = convert(f, a.ten if len(a.files) == 1 else None, a.ghi, sua)
        except Problem as e:
            print(f"[KHÔNG CHUYỂN] {f}: {e}")
            bad += 1
            continue
        except Exception as e:  # noqa: BLE001
            print(f"[LỖI] {f}: {type(e).__name__}: {e}")
            bad += 1
            continue
        if d:
            bad += 1
            print(f"[LỆCH] {f} -> {os.path.relpath(out, WORKSPACE)}")
            for x in d[:15]:
                print(f"      - {x}")
        else:
            tail = " (dữ liệu giả)" if a.kiem else ("" if a.ghi else " (chạy thử, chưa ghi)")
            print(f"[KHỚP] {f} -> {os.path.relpath(out, WORKSPACE)}{tail}")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
