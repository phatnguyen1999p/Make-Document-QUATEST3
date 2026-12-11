# -*- coding: utf-8 -*-
r"""
Đọc / ghi file dữ liệu hồ sơ ``HoSo/<6 số>.yaml`` (thay cho ``build_<6 số>.py`` — người dùng yêu cầu 02/12/2026:
"dựng file build dùng chung cho từng loại hồ sơ mà không cần sinh thêm file build.py nữa").

Khuôn file::

    bo_dung: nuoc                 # bộ dựng (Core/Engines/__init__.py: ENGINES)
    mo_ta: |                      # 4 khối như docstring build cũ: Nguồn / Quyết định của người dùng /
      ...                         #   Suy luận của AI (cần người dùng xác nhận) / Chạy
    cau_hinh:                     # dữ liệu truyền cho bộ dựng (CONFIG của nuoc_common, Case của khí nén tổng dầu)
      code6: "137038"
      ...

Thẻ YAML (đường dẫn viết tương đối, chạy được trên mọi máy):

    !in  <đường dẫn>        -> Input\<6 số>\<đường dẫn>
    !ws  <đường dẫn>        -> <workspace>\<đường dẫn>
    !glob1 <mẫu>            -> file đầu tiên (theo tên) khớp mẫu trong Input\<6 số>\, không có -> null
    !draft_params <file>    -> nuoc_common.params_from_draft(file); chuỗi trần tương đối Input\<6 số>, hoặc mapping
                               {path: !in|!ws …, with_limit: true}
    !draft_limits <file>    -> nuoc_common.limits_from_draft(file) (cùng cách ghi đường dẫn)
    !draft_methods <file>   -> {tên chỉ tiêu: phương pháp} theo khung (vd áp phương pháp của chứng thư tháng trước —
                               139584); tùy chọn ``chuan_amp: true`` viết " & " quanh dấu &
    !draft_names <file>     -> [tên chỉ tiêu] theo thứ tự khung (khóa ``order`` — thứ tự chung mọi chứng thư)
    !names_en {vn: <file>, en: <file>}
                            -> {tên VN: tên EN} ghép theo dòng khung VN / EN (``form_names_en``)
    tùy chọn trong mapping: !draft_params {…, method_sub: {chuỗi con tên: phương pháp}};
                            !draft_limits {…, replace: [[cũ, mới]], ghi_de: {tên: mức}}
                            !draft_params / !draft_limits / !draft_names {…, ten_sua: [[cũ, mới]]} — sửa chữ trong tên
                              chỉ tiêu (lỗi gõ của form, vd feacal -> faecal; NO3- -> NO₃⁻); làm trước method_sub
                            !draft_params / !draft_names {…, bo_ten: [chuỗi con]} — bỏ chỉ tiêu có tên chứa chuỗi đó
                            !names_en {…, ten_sua: [[cũ, mới]] (cả tên VN lẫn EN), en_sua: [[cũ, mới]] (chỉ EN, bỏ
                              khoảng trắng hai đầu)}

Khóa ``$…`` trong một mapping = sinh dữ liệu gốc rồi các khóa còn lại ghi đè lên (như ``dict(gốc, **còn_lại)``):

    $nsh_base: null | <file khung> | {path: <file>, method_sub: {chuỗi con tên: phương pháp}}
                                       -> nuoc_common.nsh_base(file)
    $sample: {ho_so: <6 số>, i: 0, phan: null, bo_ten: [chuỗi con]}
                                       -> bản sao mẫu thứ i của hồ sơ khác đã có HoSo (dùng lại khung chỉ tiêu / mức,
                                          vd 145046 lấy mẫu nước uống của 139854); bo_ten bỏ chỉ tiêu khỏi params
    $pyc_sample: {code6, key, pyc: <file PYC>, time, vi_tri, field, tbkq, equip, photo, …}
                                       -> nuoc_common.pyc_sample(code6, key, pyc_index(pyc)[0], …);
                                          bo: [tiền tố tên] bỏ chỉ tiêu PYC của mẫu đó (vd [coliform])
"""
from __future__ import annotations

import glob as _glob
import os
import re

import yaml

WORKSPACE = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
HOSO_DIR = os.path.join(WORKSPACE, "HoSo")


# ---------------------------------------------------------------------------
# Bộ giải thẻ — thật (gọi nuoc_common) và giả (để so cấu hình khi chuyển build cũ, không cần file đầu vào)
# ---------------------------------------------------------------------------
class RealResolver:
    def draft_params(self, path, with_limit=False, opts=None):
        """``method_sub: {chuỗi con tên: phương pháp}`` — đổi phương pháp của chỉ tiêu có tên chứa chuỗi con."""
        import nuoc_common
        rows = nuoc_common.params_from_draft(path, with_limit=with_limit)
        rows = _rows_opts(rows, opts)
        sub = (opts or {}).get("method_sub") or {}
        if sub:
            rows = [r[:2] + (next((v for k, v in sub.items() if k in r[0]), r[2]),) + tuple(r[3:]) for r in rows]
        return rows

    def draft_limits(self, path, opts=None):
        """``replace: [[cũ, mới], …]`` thay chữ trong mức; ``ghi_de: {tên: mức}`` thêm / ghi đè mức."""
        import nuoc_common
        lim = {_fix(n, (opts or {}).get("ten_sua")): v for n, v in nuoc_common.limits_from_draft(path).items()}
        for a, b in (opts or {}).get("replace") or []:
            lim = {n: v.replace(a, b) for n, v in lim.items()}
        return dict(lim, **((opts or {}).get("ghi_de") or {}))

    def draft_methods(self, path, opts=None):
        from nuoc_common import params_from_draft
        amp = (opts or {}).get("chuan_amp")
        return {r[0]: (re.sub(r"\s*&\s*", " & ", r[2]) if amp else r[2]) for r in params_from_draft(path)}

    def draft_names(self, path, opts=None):
        import nuoc_common
        return [r[0] for r in _rows_opts(nuoc_common.params_from_draft(path), opts)]

    def names_en(self, args):
        import form_names_en
        a = dict(args)
        ten, en = a.get("ten_sua"), a.get("en_sua")
        out = {}
        for k, v in form_names_en.names_en_from_forms(a["vn"], a["en"]).items():
            v = _fix(v, ten)
            out[_fix(k, ten)] = _fix(v, en).strip() if en else v
        return out

    def nsh_base(self, draft):
        import nuoc_common
        sub = {}
        if isinstance(draft, dict):
            draft, sub = draft.get("path"), draft.get("method_sub") or {}
        base = nuoc_common.nsh_base(draft)
        if sub:
            base["params"] = [r[:2] + (next((v for k, v in sub.items() if k in r[0]), r[2]),) + tuple(r[3:])
                              for r in base["params"]]
        return base

    def sample(self, args):
        a = dict(args)
        s = sample(str(a["ho_so"]), int(a.get("i") or 0), a.get("phan"))
        bo = a.get("bo_ten") or []
        if bo:
            s["params"] = [p for p in s["params"] if not any(b in p[0] for b in bo)]
        return s

    def pyc_sample(self, args):
        from nuoc_common import pyc_sample, pyc_index
        a = dict(args)
        pyc = pyc_index(a.pop("pyc"))[0]
        bo = [x.lower() for x in a.pop("bo", None) or []]      # bỏ chỉ tiêu PYC (tên bắt đầu bằng …) của mẫu này
        if bo:
            pyc[a["key"]] = [p for p in pyc[a["key"]] if not p[0].lower().startswith(tuple(bo))]
        return pyc_sample(a.pop("code6"), a.pop("key"), pyc, a.pop("time"), a.pop("vi_tri"), **a)

    def glob1(self, pattern):
        f = sorted(_glob.glob(pattern, recursive=True))   # "**" = mọi thư mục con (138952 ảnh theo giếng)
        return f[0] if f else None


def _fix(name, pairs):
    for a, b in pairs or []:
        name = name.replace(a, b)
    return name


def _rows_opts(rows, opts):
    """``ten_sua`` (sửa chữ trong tên) rồi ``bo_ten`` (bỏ dòng có tên chứa chuỗi con)."""
    opts = opts or {}
    ten, bo = opts.get("ten_sua"), opts.get("bo_ten") or []
    if ten:
        rows = [(_fix(r[0], ten),) + tuple(r[1:]) for r in rows]
    if bo:
        rows = [r for r in rows if not any(b in r[0] for b in bo)]
    return rows


class _Loader(yaml.SafeLoader):
    pass


def _str(loader, node):
    return loader.construct_scalar(node) if isinstance(node, yaml.ScalarNode) else None


def _make_loader(code6: str, resolver):
    inp = os.path.join(WORKSPACE, "Input", code6)

    class L(_Loader):
        pass

    def c_in(loader, node):
        return os.path.join(inp, *_str(loader, node).replace("\\", "/").split("/"))

    def c_ws(loader, node):
        return os.path.join(WORKSPACE, *_str(loader, node).replace("\\", "/").split("/"))

    def c_glob1(loader, node):
        return resolver.glob1(os.path.join(inp, *_str(loader, node).replace("\\", "/").split("/")))

    def _path(loader, node):
        """-> (đường dẫn, with_limit, tùy chọn khác)."""
        if isinstance(node, yaml.MappingNode):
            m = loader.construct_mapping(node, deep=True)
            p = m.pop("path")
            wl = bool(m.pop("with_limit", False))
        else:
            p, wl, m = _str(loader, node), False, {}
        if not os.path.isabs(p):                     # chuỗi trần: tương đối Input\<6 số>
            p = os.path.join(inp, *p.replace("\\", "/").split("/"))
        return p, wl, m

    def c_draft_params(loader, node):
        p, wl, opts = _path(loader, node)
        return resolver.draft_params(p, wl, opts)

    def c_draft_limits(loader, node):
        p, _wl, opts = _path(loader, node)
        return resolver.draft_limits(p, opts)

    def c_draft_methods(loader, node):
        p, _wl, opts = _path(loader, node)
        return resolver.draft_methods(p, opts)

    def c_draft_names(loader, node):
        p, _wl, opts = _path(loader, node)
        return resolver.draft_names(p, opts)

    def c_names_en(loader, node):
        m = loader.construct_mapping(node, deep=True)
        for k in ("vn", "en"):
            if not os.path.isabs(m[k]):
                m[k] = os.path.join(inp, *m[k].replace("\\", "/").split("/"))
        return resolver.names_en(m)

    L.add_constructor("!draft_names", c_draft_names)
    L.add_constructor("!names_en", c_names_en)
    L.add_constructor("!in", c_in)
    L.add_constructor("!ws", c_ws)
    L.add_constructor("!glob1", c_glob1)
    L.add_constructor("!draft_params", c_draft_params)
    L.add_constructor("!draft_limits", c_draft_limits)
    L.add_constructor("!draft_methods", c_draft_methods)
    return L


def _expand(obj, resolver):
    """Giải các khóa ``$…`` (sau khi đã dựng hết cây)."""
    if isinstance(obj, list):
        return [_expand(x, resolver) for x in obj]
    if not isinstance(obj, dict):
        return obj
    obj = {k: _expand(v, resolver) for k, v in obj.items()}
    if "$nsh_base" in obj:
        base = resolver.nsh_base(obj.pop("$nsh_base"))
        return dict(base, **obj)
    if "$sample" in obj:
        base = resolver.sample(obj.pop("$sample"))
        return dict(base, **obj)
    if "$pyc_sample" in obj:
        base = resolver.pyc_sample(obj.pop("$pyc_sample"))
        return dict(base, **obj)
    return obj


def _code6_from_text(text: str, path: str = "") -> str:
    """6 số của hồ sơ (để giải thẻ ``!in``): khóa ``code6:``, hoặc ``code: Q326D……``, hoặc tên file."""
    for line in text.splitlines():
        s = line.strip()
        if s.startswith("code6:"):
            return s.split(":", 1)[1].strip().strip("'\"")
    for line in text.splitlines():
        m = re.match(r"\s*code:\s*['\"]?Q3\d{2}[A-D](\d{6})", line)
        if m:
            return m.group(1)
    m = re.match(r"(\d{6})", os.path.basename(path))
    if m:
        return m.group(1)
    raise ValueError("Thiếu khóa cau_hinh.code6 / code")


def load(path: str, resolver=None) -> dict:
    """-> {"bo_dung", "mo_ta", "cau_hinh", "path"} với cau_hinh đã giải thẻ / khóa ``$…``."""
    resolver = resolver or RealResolver()
    with open(path, encoding="utf-8") as f:
        text = f.read()
    code6 = _code6_from_text(text, path)
    data = yaml.load(text, Loader=_make_loader(code6, resolver))   # noqa: S506 — Loader con của SafeLoader
    data["cau_hinh"] = _expand(data["cau_hinh"], resolver)
    data["path"] = path
    return data


def config(code6: str, phan: str | None = None) -> dict:
    """``cau_hinh`` của hồ sơ (vd script điền form cần CONFIG để xuất PDF)."""
    fs = find(code6, phan)
    if len(fs) != 1:
        raise FileNotFoundError(f"HoSo/{code6}{' - ' + phan if phan else ''}.yaml: tìm thấy {len(fs)} file")
    return load(fs[0])["cau_hinh"]


def sample(code6: str, i: int = 0, phan: str | None = None) -> dict:
    """Bản sao mẫu thứ ``i`` trong ``samples`` của hồ sơ — script hồ sơ khác dùng lại khung chỉ tiêu / mức (trước đây
    ``import build_<6 số>``, vd 145046 lấy mẫu nước uống của 139854)."""
    import copy
    return copy.deepcopy(config(code6, phan)["samples"][i])


def find(code6: str, phan: str | None = None) -> list:
    """File HoSo của một hồ sơ: ``<6 số>.yaml`` hoặc ``<6 số> - <phần>.yaml`` (hồ sơ nhiều loại, vd 139329)."""
    names = os.listdir(HOSO_DIR) if os.path.isdir(HOSO_DIR) else []   # không dùng glob (công cụ kiểm thay glob giả)
    fs = sorted(os.path.join(HOSO_DIR, n) for n in names
                if n == f"{code6}.yaml" or (n.startswith(f"{code6} - ") and n.endswith(".yaml")))
    if phan:
        fs = [f for f in fs if os.path.basename(f)[:-5].split(" - ", 1)[-1].lower() == phan.lower()]
    return fs


# ---------------------------------------------------------------------------
# Ghi (công cụ chuyển build cũ -> YAML)
# ---------------------------------------------------------------------------
class Tagged:
    def __init__(self, tag, value, flow=False):
        self.tag, self.value, self.flow = tag, value, flow


class Literal(str):
    pass


class _Dumper(yaml.SafeDumper):
    def ignore_aliases(self, data):
        return True


def _rep_tagged(dumper, t: Tagged):
    if isinstance(t.value, dict):
        return dumper.represent_mapping(t.tag, t.value, flow_style=t.flow)
    return dumper.represent_scalar(t.tag, t.value)


def _rep_str(dumper, s):
    if "\n" in s:
        return dumper.represent_scalar("tag:yaml.org,2002:str", s, style="|")
    return dumper.represent_scalar("tag:yaml.org,2002:str", s)


def _rep_list(dumper, lst):
    flow = all(not isinstance(x, (list, dict, Tagged)) and not (isinstance(x, str) and "\n" in x) for x in lst) \
        and len(lst) <= 8
    return dumper.represent_sequence("tag:yaml.org,2002:seq", lst, flow_style=flow)


_Dumper.add_representer(Tagged, _rep_tagged)
_Dumper.add_representer(Literal, _rep_str)
_Dumper.add_representer(str, _rep_str)
_Dumper.add_representer(list, _rep_list)


def dump(data: dict) -> str:
    return yaml.dump(data, Dumper=_Dumper, allow_unicode=True, sort_keys=False, width=120, default_flow_style=False)
