r"""Thư viện ngưỡng đánh giá theo quy chuẩn (QCVN…) + QA ngưỡng / sai lệch kết quả trên TBKQ.

Người dùng yêu cầu 08/12/2026 (sau 139329: nước cấp ghi nitrat 2 / nitrit 0,05 — mức QCVN 01-1:2018 — trong khi căn cứ
QCVN 01-1:2024/BYT): "xây dựng thư viện các ngưỡng đánh giá đặc biệt là các QCVN, QA thêm bước kiểm tra ngưỡng đánh
giá, và kiểm tra sai lệch kết quả".

- Dữ liệu: ``Core/Data/nguong_qcvn.yaml`` — mỗi quy chuẩn một khóa (mã chuẩn hóa, vd ``QCVN 01-1:2024/BYT``), mỗi
  thông số: ``ten`` (tên hiển thị), ``khop`` (regex nhận tên trên chứng thư / KQTN, không dấu, chữ thường), ``don_vi``,
  ``muc`` (ghi như ô mức trên chứng thư), ``nguon`` (văn bản / hồ sơ đã đối chiếu), ``xac_nhan`` (true: đã đối chiếu
  văn bản quy chuẩn hoặc người dùng chốt; false: lấy theo tiền lệ hồ sơ đã ban hành, chờ người dùng xác nhận).
- ``lookup(std, ten, don_vi)`` -> mục thư viện; ``same_limit(a, b)`` so 2 ô mức (bỏ khác biệt cách viết).
- ``check_docx(path)`` (gọi trong ``qa_check.final-check``): đọc Căn cứ ở Table 0 + bảng kết quả, với mỗi dòng có mức:
  * ``[Limit Mismatch]`` (lỗi) — mức trên chứng thư khác mục "chắc" (xac_nhan, hoặc ≥ 5 hồ sơ và ≥ 90 % cùng mức)
    khi chứng thư không ghi mức do khách hàng cung cấp;
  * ``[Limit Check]`` (cảnh báo) — khác mục chưa chắc / có mức KH, hoặc QCVN / thông số chưa có trong thư viện;
  * ``[Assessment Mismatch]`` (lỗi) — đánh giá tính lại từ Kết quả + Mức khác đoạn "Đánh giá" (thông số đạt / không đạt),
    hoặc kết quả không đạt mà không in đậm / đạt mà in đậm.
- ``check_kqtn(docx, kqtn_dir)`` — so cột Kết quả với phiếu KQTN (``kqtn_reader``) theo tên thông số -> ``[Result
  Mismatch]``. Lệnh: ``python Core/Tools/nguong.py kqtn <docx…> --kqtn <thư mục / file PDF>``. ``final-check`` tự
  chạy (``kqtn_qa``) khi hồ sơ có ``KQ-*.pdf`` trong ``Input\<6 số>\``.
- ``cap-nhat`` — tự cập nhật (người dùng 08/12/2026: "thêm cơ chế tự động cập nhật ngưỡng khi phát hiện các QCVN
  mới"): quét TBKQ trên Z (chỉ file mới / đổi), học lại mức theo đa số, ghi ``<Z>\Claude - Work\Nguong\
  nguong_tu_dong.yaml`` (không vào git); ``library()`` gộp bản này vào bản git (``merge_lib``). ``context.py dau-phien``
  in phần mới (QCVN / thông số mới, mức đa số đổi) và chạy nền khi lần trước đã quá 24 giờ (``cap_nhat_nen``).
- ``khai-thac``: quét TBKQ đã ban hành (Z, Input, thư mục ``Nước``) -> bảng (quy chuẩn, thông số, đơn vị, mức, số hồ sơ)
  để dựng / soát thư viện và tìm hồ sơ ghi mức lệch: ``python Core/Tools/nguong.py khai-thac [--ra <file.json>]``.
- ``xem [<quy chuẩn>]``: in thư viện.
"""
from __future__ import annotations

import argparse
import glob
import json
import os
import re
import sys
import time
import unicodedata
from collections import defaultdict

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

DATA = os.path.join(ROOT, "Core", "Data", "nguong_qcvn.yaml")
Z_ROOT = os.environ.get("LAMKQ_Z_ROOT", r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026")
# Tự cập nhật (người dùng 08/12/2026: "thêm cơ chế tự động cập nhật ngưỡng khi phát hiện các QCVN mới"): dùng chung
# mọi máy trên Z, không nằm trong git (máy nào cập nhật cũng không sinh thay đổi git / xung đột).
WORK = os.environ.get("LAMKQ_NGUONG_DIR", os.path.join(Z_ROOT, "Claude - Work", "Nguong"))
AUTO = os.path.join(WORK, "nguong_tu_dong.yaml")       # thư viện học từ TBKQ trên Z (gộp vào bản git khi đọc)
CACHE = os.path.join(WORK, "nguong_cache.json")        # bản ghi mức theo từng file TBKQ (quét lại chỉ file mới / đổi)
REPORT = os.path.join(WORK, "nguong_bao_cao.json")     # kết quả lần cập nhật gần nhất (dau-phien in phần mới)
LOCK = os.path.join(WORK, "nguong.lock")
UPDATE_HOURS = float(os.environ.get("LAMKQ_NGUONG_GIO", "24"))

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


# ---------------------------------------------------------------------------
# Chuẩn hóa chữ
# ---------------------------------------------------------------------------
def nfc(s):
    return unicodedata.normalize("NFC", s or "")


def fold(s):
    """Chữ thường, bỏ dấu, chỉ số trên/dưới -> số thường, gộp khoảng trắng (để khớp tên thông số)."""
    s = nfc(s).lower().replace("đ", "d").replace("ð", "d")    # Ð (Eth) gõ nhầm cho Đ (137037, 073635)
    s = s.translate(str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻₀₁₂₃₄₅₆₇₈₉₊₋", "0123456789+-0123456789+-"))
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    s = re.sub(r"\^?\(\d\)", " ", s)
    return re.sub(r"\s+", " ", s).strip()


STD_RE = re.compile(r"QCVN\s*(\d+)\s*(-\s*\d+)?\s*:\s*(\d{4})\s*/\s*([A-ZĐ]+)", re.I)


def norm_std(text):
    """'QCVN 01 - 1: 2024/ BYT' -> 'QCVN 01-1:2024/BYT'; danh sách mọi quy chuẩn trong chữ (giữ thứ tự)."""
    out = []
    for m in STD_RE.finditer(nfc(text)):
        num = m.group(1).zfill(2) + (("-" + re.sub(r"\D", "", m.group(2))) if m.group(2) else "")
        s = f"QCVN {num}:{m.group(3)}/{m.group(4).upper()}"
        if s not in out:
            out.append(s)
    return out


def norm_limit(s):
    """Ô mức -> dạng so sánh: bỏ chỉ số ghi chú, 'Trong khoảng', khoảng trắng; ',' -> '.'; '–' -> '-'."""
    s = fold(s)
    s = re.sub(r"\(\d\)", "", s)
    s = re.sub(r"trong khoang|nam trong khoang|khong lon hon|toi da", "", s)
    s = re.sub(r"(\d)\.(\d{3})(?!\d)", r"\1\2", s)   # '3.000' (dấu chấm ngăn nghìn) == '3 000'
    s = s.replace("–", "-").replace("—", "-").replace("≤", "").replace(",", ".")
    s = re.sub(r"[()\s]", "", s)
    s = re.sub(r"(\d)\.0+(?=\D|$)", r"\1", s)        # 2,0 == 2
    s = re.sub(r"(\.\d*?)0+(?=\D|$)", r"\1", s)
    return s


def same_limit(a, b):
    return norm_limit(a) == norm_limit(b)


# Tên thông số -> khóa chung (các cách viết của cùng thông số trên các hồ sơ đã ban hành, khai thác 08/12/2026)
ALIASES = [
    (r"^(do )?ph\b", "ph"), (r"^(mau sac|do mau)\b", "do mau"), (r"^do duc\b", "do duc"),
    (r"^do cung\b", "do cung"), (r"permanganat", "chi so permanganat"), (r"^clo du\b", "clo du tu do"),
    (r"^nitrat\b", "nitrat"), (r"^nitrit\b", "nitrit"), (r"^(sulfat|sulfate|sunphat|sunfat)\b", "sulfat"),
    (r"^(bo|bor)\b", "bo"), (r"^(crom|chromi) \(cr\)", "crom"), (r"^benzene?$", "benzen"),
    (r"^monoclo(ra|ra)mine?$|^monochloramine$", "monocloramin"), (r"^monochlorobenzene$|^monoclorobenzen$", "monoclorobenzen"),
    (r"^coliform", "coliform"), (r"streptococc|enterococc", "enterococci"),
    (r"bao tu vi khuan k[iy] khi khu sul?fi?t|clostridia", "bao tu vi khuan ky khi khu sulfit"), (r"escherichia coli|^e\.? ?coli", "escherichia coli"),
    (r"^(bromoform|tribromometan)", "bromoform"), (r"^(chloroform|triclorometan)", "chloroform"),
    (r"^tong hoat do phong xa (α|a|alpha)\b", "tong hoat do phong xa α"),
    (r"^tong hoat do phong xa (β|ꞵ|b|beta)\b", "tong hoat do phong xa β"),
]


def canon(name):
    """Khóa chung của tên thông số (bỏ số thứ tự '2. ', bỏ dòng cấu tử '+ …' của nhóm chất, gọn tên, gộp các cách viết
    — `ALIASES`)."""
    head = re.split(r"\n\s*\+|\s\+\s", nfc(name))[0].replace("\n", " ")
    head = re.sub(r"^\s*\d+\.\s+", "", head)
    fh = fold(head)
    # short_name gom mọi tên có "phenol" / "mangan"… -> giữ nguyên tên các hợp chất riêng (pentachlorophenol…)
    k = fh if re.search(r"chlorophenol|clophenol|pentachloro|dan xuat", fh) else fold(_short(head))
    k = re.sub(r"^ham luong ", "", k)
    for rx, v in ALIASES:
        if re.search(rx, k):
            return v
    return k


# ---------------------------------------------------------------------------
# Thư viện
# ---------------------------------------------------------------------------
_LIB = None


def library(path=DATA):
    """Thư viện hiệu lực = bản git ``Core/Data/nguong_qcvn.yaml`` + bản tự cập nhật trên Z (``AUTO``, do
    ``cap-nhat`` ghi): quy chuẩn / thông số mới lấy từ bản Z; mục bản git có ``xac_nhan: true`` giữ nguyên."""
    global _LIB
    if _LIB is None or path != DATA:
        import yaml
        with open(path, encoding="utf-8") as f:
            lib = yaml.safe_load(f) or {}
        if path == DATA and os.environ.get("LAMKQ_NGUONG_TU_DONG", "1") != "0" and os.path.isfile(AUTO):
            try:
                with open(AUTO, encoding="utf-8") as f:
                    lib = merge_lib(lib, yaml.safe_load(f) or {})
            except Exception as e:                       # bản Z hỏng / đang ghi: dùng bản git
                print(f"[CẢNH BÁO] [Ngưỡng] không đọc được {AUTO}: {e}", file=sys.stderr)
        for std, d in lib.items():
            for p in d.get("thong_so", []):
                p["_re"] = re.compile(p["khop"]) if p.get("khop") else None
        if path != DATA:
            return lib
        _LIB = lib
    return _LIB


_KEEP = ("khop", "nguon", "ghi_chu", "xac_nhan")     # trường người dùng / AI ghi tay ở bản git: không bị bản Z ghi đè


def merge_lib(base, auto):
    """Gộp bản tự cập nhật vào bản git. Quy chuẩn / thông số mới -> thêm (``tu_dong: true``); thông số đã có, chưa
    xác nhận -> lấy mức / tiền lệ mới (dữ liệu nhiều hơn), giữ ``_KEEP``; đã xác nhận -> giữ bản git."""
    import copy
    out = copy.deepcopy(base)
    for std, d in (auto or {}).items():
        if std not in out:
            nd = copy.deepcopy(d)
            nd["tu_dong"] = True
            for e in nd.get("thong_so", []):
                e["tu_dong"] = True
            out[std] = nd
            continue
        bd = out[std]
        if not bd.get("ten") and d.get("ten"):
            bd["ten"] = d["ten"]
        idx = {e.get("khoa"): e for e in bd.get("thong_so", [])}
        for e in d.get("thong_so", []):
            be = idx.get(e.get("khoa"))
            if be is None:
                ne = copy.deepcopy(e)
                ne["tu_dong"] = True
                bd.setdefault("thong_so", []).append(ne)
            elif not be.get("xac_nhan"):
                for k in ("muc", "muc_khac", "lech", "tien_le", "ho_so", "don_vi"):
                    if k in e:
                        be[k] = e[k]
                    elif k in ("muc_khac", "lech"):
                        be.pop(k, None)
    return out


def lookup(std, name, unit=None):
    """Mục thư viện của thông số ``name`` theo quy chuẩn ``std`` (mã đã chuẩn hóa); None nếu chưa có."""
    d = library().get(std)
    if not d:
        return None
    ck = canon(name)
    for p in d.get("thong_so", []):
        if p.get("khoa") == ck or (p.get("khop") and p["_re"].search(fold(name))):
            if unit and p.get("don_vi") and fold(unit).replace(" ", "") != fold(p["don_vi"]).replace(" ", "") \
                    and p.get("don_vi_bat_buoc"):
                continue
            return p
    return None


# ---------------------------------------------------------------------------
# Đọc DOCX: lưới ô (gộp ngang / dọc được trải ra)
# ---------------------------------------------------------------------------
def _cell_text(tc):
    paras = ["".join(t.text or "" for t in p.iter(W + "t")) for p in tc.iter(W + "p")]
    return nfc("\n".join(x for x in paras)).strip()


def _bold_of(tc):
    """True nếu mọi run có chữ trong ô in đậm."""
    runs = [r for r in tc.iter(W + "r") if "".join(t.text or "" for t in r.iter(W + "t")).strip()]
    if not runs:
        return False
    for r in runs:
        b = r.find(W + "rPr/" + W + "b")
        if b is None or b.get(W + "val") in ("0", "false"):
            return False
    return True


def table_grid(tbl):
    """[[(text, bold, tc)…]…] theo cột lưới; ô gộp ngang lặp lại, ô gộp dọc (continue) lấy chữ ô trên."""
    rows, prev = [], {}
    for tr in tbl.findall(W + "tr"):
        row, g = {}, 0
        for tc in tr.findall(W + "tc"):
            pr = tc.find(W + "tcPr")
            span = 1
            vm = None
            if pr is not None:
                sp = pr.find(W + "gridSpan")
                span = int(sp.get(W + "val")) if sp is not None else 1
                vm = pr.find(W + "vMerge")
            if vm is not None and vm.get(W + "val") in (None, "continue") and g in prev:
                val = prev[g]
            else:
                val = (_cell_text(tc), _bold_of(tc), tc)
            for k in range(span):
                row[g + k] = val
            g += span
        prev = row
        rows.append([row[k] for k in sorted(row)])
    return rows


def _tables(doc_root):
    body = doc_root.find(W + "body")
    return [t for t in body.iter(W + "tbl")]


def table0_basis(doc_root):
    """Chữ ô 'Căn cứ' của Table 0 (bảng đầu tiên có nhãn Căn cứ / Basis)."""
    for tbl in _tables(doc_root)[:3]:
        for row in table_grid(tbl):
            texts = [c[0] for c in row]
            for i, t in enumerate(texts):
                if re.match(r"(căn cứ|basis|standard)", fold(t).replace("can cu", "căn cứ")) or fold(t).startswith("can cu"):
                    rest = [x for x in texts[i + 1:] if x and x.strip() not in (":",)]
                    return rest[-1] if rest else ""
    return ""


HEAD_RES = re.compile(r"^ket qua|^result")
HEAD_LIM = re.compile(r"nguong|gioi han|muc quy dinh|muc gioi han|^muc|qcvn|^cot|column|limit|quy dinh|threshold")
HEAD_NAME = re.compile(r"thong so|chi tieu|^ten|parameter|^chi so")
HEAD_UNIT = re.compile(r"don vi|unit")


def result_tables(doc_root):
    """Bảng kết quả: [{name, unit, result, limits: [(tiêu đề cột, mức)], bold}] cho mỗi dòng dữ liệu."""
    out = []
    for tbl in _tables(doc_root):
        grid = table_grid(tbl)
        if len(grid) < 2:
            continue
        hi = None
        for i, row in enumerate(grid[:3]):
            heads = [fold(c[0]) for c in row]
            if any(HEAD_RES.search(h) for h in heads) and any(HEAD_NAME.search(h) for h in heads):
                hi = i
                break
        if hi is None:
            continue
        heads = [fold(c[0]) for c in grid[hi]]
        start = hi + 1
        # dòng tiêu đề phụ (cột A / B của QCVN 40, 2 dòng tiêu đề): ô STT không phải số
        if start < len(grid) and not re.match(r"^\d+$", grid[start][0][0].strip()) and \
                any(HEAD_LIM.search(fold(c[0])) for c in grid[start]):
            heads = [(h + " " + fold(c[0])) if c[2] is not grid[hi][k][2] else h
                     for k, (h, c) in enumerate(zip(heads, grid[start]))]
            start += 1
        ci = lambda rx: next((k for k, h in enumerate(heads) if rx.search(h)), None)
        c_name, c_unit, c_res = ci(HEAD_NAME), ci(HEAD_UNIT), ci(HEAD_RES)
        if c_name is None or c_res is None:
            continue
        c_lims = [k for k, h in enumerate(heads) if k > c_res and HEAD_LIM.search(h)]
        seen_tc = set()
        rows = []
        for row in grid[start:]:
            if len(row) <= c_res:
                continue
            name = row[c_name][0]
            if not name or fold(name).startswith(("gioi han", "muc quy dinh", "ghi chu", "note")):
                continue
            res_tc = row[c_res][2]
            if id(res_tc) in seen_tc:            # ô kết quả gộp dọc với dòng trên: không phải dòng mới
                continue
            seen_tc.add(id(res_tc))
            lims = []
            for k in c_lims:
                if k < len(row) and row[k][2] is not row[c_res][2]:
                    lims.append((grid[hi][k][0], row[k][0]))
            rows.append(dict(name=name, unit=row[c_unit][0] if c_unit is not None else "",
                             result=row[c_res][0], bold=row[c_res][1], limits=lims))
        if rows:
            out.append(dict(heads=[grid[hi][k][0] for k in range(len(heads))], rows=rows, tbl=tbl))
    return out


def assessment_lists(doc_root):
    """Đoạn Đánh giá: {'fail': [tên…], 'ok': [...] | 'all' | 'rest', 'no_eval': [...]} (theo các dòng '+ … đạt : …')."""
    body = doc_root.find(W + "body")
    paras = [nfc("".join(t.text or "" for t in p.iter(W + "t"))).strip() for p in body.iter(W + "p")]
    res = []
    cur = None
    for t in paras:
        f = fold(t)
        if f.startswith(("danh gia", "assessment")):
            cur = dict(fail=None, ok=None, no_eval=None)
            res.append(cur)
            continue
        if cur is None:
            continue
        m = re.match(r"^\+?\s*(thong so|chi tieu|parameter[s]?|non-compliant parameter|compliant parameter|"
                     r"non-evaluated parameter)\s*(khong danh gia|khong dat|dat)?\s*[:\t ]+(.*)$", f)
        if m:
            kind = m.group(2) or ("khong danh gia" if "non-evaluated" in m.group(1) else
                                  "khong dat" if "non-compliant" in m.group(1) else "dat")
            val = m.group(3).strip(" :\t.;")
            key = {"khong dat": "fail", "dat": "ok", "khong danh gia": "no_eval"}[kind]
            cur[key] = val
        elif f and not f.startswith(("so sanh", "compar", "+")) and any(v is not None for v in cur.values()):
            cur = None
    return [r for r in res if any(v is not None for v in r.values())]


# ---------------------------------------------------------------------------
# QA trên DOCX
# ---------------------------------------------------------------------------
_SUP = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁻", "0123456789-")


def parse_value(s):
    """Ô kết quả / mức -> (dấu '<' '>' '≤' '≥' hoặc '', số) — '1,1 × 10⁴' = 11000, '3.000' / '1 000' = 1000.
    Không phải số -> (dấu, None)."""
    t = fold(s).translate(_SUP)
    t = re.sub(r"\((?:\d|loq|lod)\)", "", t).strip()
    op = ""
    m = re.match(r"^(<=|>=|≤|≥|<|>)\s*", t)
    if m:
        op = {"<=": "≤", ">=": "≥"}.get(m.group(1), m.group(1))
        t = t[m.end():]
    t = re.sub(r"(\d)[ .](\d{3})(?!\d)", r"\1\2", t)
    t = re.sub(r"(\d)[ .](\d{3})(?!\d)", r"\1\2", t)
    m = re.match(r"^(-?\d+(?:,\d+)?)\s*(?:[x×*]\s*10\^?\s*(-?\d+))?", t)
    if not m:
        return op, None
    v = float(m.group(1).replace(",", "."))
    if m.group(2):
        v *= 10 ** int(m.group(2))
    return op, v


_ND = ("khong phat hien", "kph", "nd", "not detected")


def evaluate(result, limit):
    """Kết quả so mức (TBKQ nước / khí): True đạt, False không đạt, None không đánh giá được (mức '-',
    chữ lạ, '< LOD' mà LOD trên mức…). Dùng chung cho QA; không đọc mức từ thư viện."""
    lim = fold(limit)
    lim = re.sub(r"\(\d\)", "", lim).strip(" .")
    res = fold(result).strip(" .")
    if lim in ("", "-", "khong quy dinh", "n/a") or not res or res in ("-", "………"):
        return None
    lop, lv = parse_value(lim)
    rop, rv = parse_value(res)
    # mức "Không phát hiện" / "< 1" (vi sinh)
    if lim in _ND or lim.startswith("khong phat hien") or (lop == "<" and lv is not None and lv <= 1 and "khoang" not in lim):
        if res.startswith(_ND) or rop in ("<", "≤"):
            return True
        if rv is not None:
            return rv == 0 if lop != "<" else rv < lv
        return None
    # mức chữ (Không có mùi lạ, Không có vị lạ…)
    if lv is None and not re.search(r"\d", lim):
        if res == lim or res.startswith(lim) or lim.startswith(res):
            return True
        return None
    rng = re.search(r"(-?\d+(?:,\d+)?)\s*(?:–|-|—|den|đến)\s*(-?\d+(?:,\d+)?)", lim)
    if rv is None:
        return None
    if rng:
        lo, hi = (float(x.replace(",", ".")) for x in rng.groups())
        if rop in ("<", "≤"):
            return False if rv <= lo else None
        if rop in (">", "≥"):
            return False if rv >= hi else None
        return lo <= rv <= hi
    if lv is None:
        return None
    if lop in ("≥", ">"):
        if rop in ("<", "≤"):
            return False if rv <= lv else None
        return rv >= lv if lop == "≥" else rv > lv
    # ≤ / < / số trần = mức tối đa
    if rop in ("<", "≤"):
        return True if rv <= lv else None
    if rop in (">", "≥"):
        return False if rv >= lv else None
    return rv < lv if lop == "<" else rv <= lv


def _evaluate(result, limit):
    return evaluate(result, limit)


def _short(name):
    try:
        from nuoc_common import short_name
        return short_name(name)
    except Exception:
        return name


def check_docx(path):
    """(issues, warnings) cho một TBKQ tiếng Việt có bảng kết quả + căn cứ QCVN. Không phải TBKQ có QCVN -> ([], [])."""
    import zipfile
    from lxml import etree
    base = os.path.basename(path).lower()
    if "tbkq" not in base or re.search(r"(^|[ -])en([ -]|$)", base.replace("tbkq - en", " en ")):
        return [], []
    with zipfile.ZipFile(path) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    stds = norm_std(table0_basis(root))
    issues, warns = [], []
    if not stds:
        return issues, warns
    tables = result_tables(root)
    lib = library()
    customer = customer_limits(root)
    known = [s for s in stds if s in lib]
    for s in stds:
        if s not in lib and s not in SKIP_STD:
            warns.append(f"[Limit Check] {s}: QCVN mới, chưa có trong thư viện ngưỡng — không kiểm được mức. "
                         "Chép hồ sơ lên Z thì lần cập nhật sau tự học mức (nguong.py cap-nhat); hồ sơ đầu tiên "
                         "dùng quy chuẩn này: đối chiếu văn bản quy chuẩn bằng tay.")
    all_rows = []
    for t in tables:
        for r in t["rows"]:
            all_rows.append(r)
            if not r["limits"] or not known:
                continue
            for head, lim in r["limits"]:
                if not lim.strip() or lim.strip() in ("-", "………") or "……" in lim:
                    continue
                std = _std_of_col(head, known)
                if std is None:
                    continue
                p = lookup(std, r["name"], r["unit"])
                if p is None:
                    if norm_limit(lim) in ("khongquydinh", "kqd", "-", ""):
                        continue                      # quy chuẩn không quy định thông số này: không có gì để đối chiếu
                    warns.append(f"[Limit Check] {std}: '{_one(r['name'])}' chưa có trong thư viện — mức chứng thư "
                                 f"'{_one(lim)}' chưa đối chiếu.")
                    continue
                if p.get("muc") is None or same_limit(lim, str(p["muc"])) or \
                        any(same_limit(lim, str(x)) for x in p.get("muc_khac", [])):
                    continue
                msg = (f"{std}: '{_one(r['name'])}' ghi mức '{_one(lim)}', thư viện '{p['muc']}'"
                       f" ({_source(p)})")
                if strong(p) and not customer:
                    issues.append("[Limit Mismatch] " + msg + " — sửa mức hoặc hỏi người dùng (mức KH / cột khác?).")
                else:
                    why = "chứng thư ghi mức do khách hàng cung cấp" if customer else "mục thư viện chưa đủ chắc"
                    warns.append("[Limit Check] " + msg + f" — {why}, soát lại.")
    if known and len(known) == len(stds):     # đánh giá tính lại chỉ khi mọi quy chuẩn của chứng thư đã có thư viện
        issues += _check_assessment(root, tables)
    return issues, warns


def strong(p):
    """Mục đủ chắc để báo LỖI khi lệch: người dùng / văn bản đã xác nhận, hoặc ≥ 5 hồ sơ và ≥ 90 % hồ sơ cùng mức."""
    if p.get("xac_nhan"):
        return True
    m = re.match(r"(\d+)/(\d+)", str(p.get("tien_le", "")))
    return bool(m) and int(m.group(1)) >= 5 and int(m.group(1)) / int(m.group(2)) >= 0.9


def _source(p):
    if p.get("nguon"):
        return p["nguon"]
    return f"tiền lệ {p.get('tien_le', '?')} hồ sơ" + (", đã xác nhận" if p.get("xac_nhan") else "")


CUSTOMER_RE = re.compile(r"(do|bởi) (đại diện )?.{0,120}cung cấp|provided by|mức (khách hàng|kh)\b|theo yêu cầu (của )?khách")


def customer_limits(root):
    """Chứng thư ghi mức do khách hàng cung cấp (ghi chú ⁽¹⁾ / Căn cứ) -> mức có thể khác QCVN: chỉ cảnh báo."""
    body = root.find(W + "body")
    for p in body.iter(W + "p"):
        t = nfc("".join(x.text or "" for x in p.iter(W + "t"))).lower()
        if ("mức" in t or "giới hạn" in t or "ngưỡng" in t) and CUSTOMER_RE.search(t):
            return True
    return False


def _std_of_col(head, known):
    """Quy chuẩn của cột mức: tiêu đề cột ghi mã thì theo mã; một quy chuẩn thì là nó; nhiều -> None (không đoán)."""
    s = norm_std(head)
    if s:
        return s[0] if s[0] in known else None
    return known[0] if len(known) == 1 else None


def _one(s):
    return re.sub(r"\s+", " ", s or "").strip()


def _check_assessment(root, tables):
    """Đánh giá tính lại (kết quả so mức) khớp đoạn Đánh giá và in đậm ô không đạt."""
    issues = []
    evals = assessment_lists(root)
    rows = [r for t in tables for r in t["rows"] if r["limits"]]
    if not rows:
        return issues
    fail, ok, no_eval = [], [], []
    for r in rows:
        lim = r["limits"][0][1]
        if "………" in r["result"] or "………" in lim:
            return issues                     # còn chờ số liệu: không kiểm
        v = _evaluate(r["result"], lim)
        (no_eval if v is None else ok if v else fail).append(r)
        if v is False and not r["bold"]:
            issues.append(f"[Assessment Mismatch] '{_one(r['name'])}' = '{_one(r['result'])}' không đạt mức "
                          f"'{_one(lim)}' nhưng chưa in đậm (AGENTS mục 3).")
        if v is True and r["bold"]:
            issues.append(f"[Assessment Mismatch] '{_one(r['name'])}' = '{_one(r['result'])}' đạt mức "
                          f"'{_one(lim)}' nhưng đang in đậm.")
    if not evals:
        return issues
    ev = evals[-1] if len(evals) == 1 else None
    if ev is None:                             # nhiều đoạn Đánh giá (nhiều bảng / nhiều mẫu): chỉ kiểm in đậm
        return issues
    listed_fail = [] if (ev["fail"] or "").strip(" .") in ("", "-", "khong", "khong co", "none") else \
        [x.strip(" .") for x in re.split(r",|;| va ", ev["fail"]) if x.strip(" .")]
    def names_of(r):
        n = r["name"].split("\n")[0]
        out = {fold(n), fold(_short(n)), canon(n)}
        m = re.search(r"\(([^()]+)\)\s*$", n)            # 'Sắt (Fe)' -> cũng nhận 'fe', 'sat'
        if m:
            out |= {fold(m.group(1)), fold(n[:m.start()])}
        return {x for x in out if x}

    def hit(item, r):
        it = fold(item)
        return any(it == x or canon(item) == x or (len(it) > 3 and (x.startswith(it) or it.startswith(x)))
                   for x in names_of(r))
    got = set()
    unknown = []
    for it in listed_fail:
        rs = [i for i, r in enumerate(rows) if hit(it, r)]
        if rs:
            got.add(rs[0])
        else:
            unknown.append(it)
    fail_ids = {id(r) for r in fail}
    want = {i for i, r in enumerate(rows) if id(r) in fail_ids}
    if (got - want) or len(want - got) > len(unknown):     # tên lạ trong đoạn Đánh giá: coi như đã nêu
        issues.append(f"[Assessment Mismatch] Đánh giá ghi không đạt: {ev['fail'] or '-'}; tính lại từ kết quả + mức: "
                      f"{', '.join(_short(r['name']) for r in fail) or '-'}.")
    if not fail and ev["ok"] is not None and ev["ok"].startswith("cac") and not no_eval:
        issues.append("[Assessment Mismatch] mọi thông số đạt nhưng Đánh giá ghi 'các … còn lại'.")
    return issues


# ---------------------------------------------------------------------------
# Sai lệch kết quả so phiếu KQTN
# ---------------------------------------------------------------------------
def _res_key(s):
    """Kết quả -> dạng so sánh ('< 0,01' == '<0.01'; '1,1 × 10⁴' == '1,1x10^4'); KPH ghi '< LOD' (AGENTS mục 13)."""
    s = re.sub(r"⁽[^⁾]*⁾|\^\(\w+\)", "", nfc(s))               # ký hiệu chú thích của phiếu: '<1⁽ᶜ⁾'
    s = fold(s).replace(",", ".").replace("×", "x")
    s = re.sub(r"\((?:\d|[a-z]|loq|lod)\)", "", s)
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"(\d)\.0+(?=\D|$)", r"\1", s)
    if s in ("khongphathien", "notdetected"):
        s = "kph"                                  # vi sinh định tính KPH (không LOD) ghi "Không phát hiện" (146198, 149426)
    return s


_KQ_CACHE = {}


def read_kqtn_all(path):
    """``kqtn_reader.read_kqtn_all`` có nhớ đệm theo (đường dẫn, giờ sửa) — final-check đọc một phiếu cho nhiều chứng thư."""
    from Core.Tools.kqtn_reader import read_kqtn_all as _read
    key = (os.path.abspath(path), os.path.getmtime(path))
    if key not in _KQ_CACHE:
        _KQ_CACHE[key] = _read(path)
    return _KQ_CACHE[key]


def find_kqtn(docx_path):
    """Phiếu KQTN (``KQ-*.pdf``) của hồ sơ chứa ``docx_path``: tìm trong ``Input\\<6 số>\\`` (mọi thư mục con, trừ
    ``pdf``, ``_checkpoint``, ``_optimized``). Không thấy -> []."""
    d = os.path.dirname(os.path.abspath(docx_path))
    top = None
    while d and os.path.dirname(d) != d:
        if re.fullmatch(r"\d{6}", os.path.basename(d)) and os.path.basename(os.path.dirname(d)).lower() == "input":
            top = d
            break
        d = os.path.dirname(d)
    if top is None:
        return []
    out = []
    for dirpath, dirs, files in os.walk(top):
        dirs[:] = [x for x in dirs if x.lower() not in ("pdf", "_checkpoint", "_optimized")]
        out += [os.path.join(dirpath, f) for f in files if f.upper().startswith("KQ-") and f.lower().endswith(".pdf")]
    seen, uniq = set(), []                   # cùng tên phiếu ở nhiều thư mục (bản chép Z) -> đọc một lần
    for f in sorted(set(out), key=lambda x: (len(x), x)):
        if os.path.basename(f).lower() not in seen:
            seen.add(os.path.basename(f).lower())
            uniq.append(f)
    return uniq


def kqtn_qa(docx_path):
    """Bước QA của final-check: TBKQ VN có bảng kết quả và hồ sơ có phiếu KQTN -> so từng ô. Trả (issues, warns).
    Không ghép được phiếu nào (chứng thư tủ / khí trong hồ sơ có phiếu nước…) -> im lặng."""
    kq = find_kqtn(docx_path)
    if not kq:
        return [], []
    issues, info = check_kqtn(docx_path, kq)
    if issues and issues[0].startswith("[Result Check]") and "không ghép được" in issues[0]:
        return [], []
    errs = [x for x in issues if x.startswith("[Result Mismatch]")]
    warns = [x for x in issues if not x.startswith("[Result Mismatch]")]
    return errs, warns


def check_kqtn(docx_path, kqtn_paths, mau=None):
    """So cột Kết quả TBKQ với phiếu KQTN. ``kqtn_paths``: file PDF / thư mục. ``mau``: tên mẫu trên phiếu cần ghép
    (mặc định: phiếu có nhiều ô kết quả trùng nhất, rồi nhiều thông số trùng tên nhất — các mẫu cùng bộ chỉ tiêu
    phân biệt bằng giá trị). Trả (issues, info)."""
    import zipfile
    from lxml import etree
    files = []
    if isinstance(kqtn_paths, str):
        kqtn_paths = [kqtn_paths]
    for p in kqtn_paths:
        files += sorted(glob.glob(os.path.join(p, "*.pdf"))) if os.path.isdir(p) else [p]
    with zipfile.ZipFile(docx_path) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    rows = [r for t in result_tables(root) for r in t["rows"]]
    # số trong ký hiệu mẫu của TBKQ (NC2, NU3, KN1…) — đối chiếu tên mẫu trên phiếu ('Nước cấp 2')
    text = " ".join("".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p"))   # ô / đoạn cách nhau
    nums = {int(n) for n in re.findall(r"\b(?:N[A-Z]{0,3}|KN|M|B)(\d{1,2})\b(?![.\-:/])", text)}

    def num_ok(kq):
        m = re.search(r"(\d+)\s*$", kq.get("ten_mau", "") or "")
        return int(bool(m and int(m.group(1)) in nums))
    best = None
    for f in files:
        try:
            phieus = read_kqtn_all(f)
        except Exception:
            continue
        for kq in phieus:
            if not kq.get("rows"):
                continue
            if mau and fold(mau) not in fold(kq.get("ten_mau", "")):
                continue
            ks = [(_kq_row(kq, r["name"]), r) for r in rows]
            hit = sum(k is not None for k, _ in ks)
            same = sum(k is not None and _res_key(r["result"]) == _res_key(k.ket_qua()[0]) for k, r in ks)
            if best is None or (same, hit, num_ok(kq)) > best[0]:
                best = ((same, hit, num_ok(kq)), kq)
    if best is None or best[0][1] == 0:
        return [f"[Result Check] {os.path.basename(docx_path)}: không ghép được phiếu KQTN nào."], []
    _, kq = best
    issues, info = [], [f"phiếu {kq.get('so_phieu', '')} {kq.get('ten_mau', '')}"]
    m = re.search(r"(\d+)\s*$", kq.get("ten_mau", "") or "")
    if not mau and len(nums) == 1 and m and int(m.group(1)) not in nums:
        # ghép theo giá trị có thể che lỗi đặt nhầm mẫu (138845)
        issues.append(f"[Result Check] ký hiệu mẫu trên TBKQ số {next(iter(nums))} nhưng kết quả khớp phiếu "
                      f"'{kq.get('ten_mau')}' — kiểm ghép mẫu (chạy lại với --mau).")
    n_ok = 0
    for r in rows:
        comps = _group_comps(r)
        if comps is not None:                  # dòng nhóm (PCB, BVTV…): so từng cấu tử '+ …' với dòng con của phiếu —
            for nm, got in comps:              # dòng nhóm trên phiếu ghi '-' (145330, 19/12/2026: báo lệch nhầm)
                k = _kq_comp(kq, nm)
                if k is None or "……" in got:
                    continue
                want = k.ket_qua()[0]
                if _res_key(got) == _res_key(want):
                    n_ok += 1
                else:
                    issues.append(f"[Result Mismatch] '{_one(r['name'].split(chr(10))[0])} / {nm}': TBKQ '{got}' ≠ "
                                  f"KQTN '{want}' ({kq.get('so_phieu', '')})")
            continue
        k = _kq_row(kq, r["name"])
        if k is None:
            continue
        want = k.ket_qua()[0]
        if "……" in r["result"]:
            continue                           # ô còn chờ số liệu: final-check báo [CHO_SO_LIEU] riêng
        if _res_key(r["result"]) == _res_key(want):
            n_ok += 1
        else:
            hint = ""
            if _res_key(want).startswith("<") and _res_key(want)[1:] == _res_key(r["result"]):
                hint = " — KPH ghi '< LOD' (AGENTS mục 13, 20/11/2026), không ghi bằng giới hạn"
            issues.append(f"[Result Mismatch] '{_one(r['name'])}': TBKQ '{_one(r['result'])}' ≠ KQTN '{want}' "
                          f"({kq.get('so_phieu', '')}){hint}")
    info.append(f"{n_ok} ô khớp, {len(issues)} ô lệch")
    return issues, info


def _group_comps(r):
    """Dòng nhóm của bảng kết quả ('Dư lượng PCBs\n+ PCB 101\n…' / '\n< 0,00005\n…') -> [(tên cấu tử, kết quả)];
    dòng thường -> None."""
    names = [x.strip() for x in (r.get("name") or "").split("\n")]
    res = [x.strip() for x in (r.get("result") or "").split("\n")]
    comp = [n for n in names[1:] if n]
    if len(comp) < 1 or not all(n.startswith("+") for n in comp):
        return None
    vals = [v for v in res if v]
    if len(vals) != len(comp):
        return None
    return [(n.lstrip("+ ").strip(), v) for n, v in zip(comp, vals)]


def _comp_key(name):
    name = re.sub(r"^\d(?=[^\d\s,.’'])", "", (name or "").strip())   # STT dính tên trên phiếu ('0PCB 209')
    return re.sub(r"^ham luong\s+", "", fold(name)).strip()


def _kq_comp(kq, name):
    """Dòng cấu tử (level ≥ 1) của phiếu theo tên (bỏ 'Hàm lượng', STT dính tên)."""
    key = _comp_key(name)
    for k in kq["rows"]:
        if k.level >= 1 and _comp_key(k.name) == key:
            return k
    return None


def _kq_row(kq, name):
    key, key2 = fold(_short(name)), canon(name)
    for k in kq["rows"]:
        if k.level == 0 and (fold(_short(k.name)) == key or canon(k.name) == key2):
            return k
    return None


# ---------------------------------------------------------------------------
# Khai thác mức trên các TBKQ đã ban hành
# ---------------------------------------------------------------------------
def _scan_roots():
    roots = [Z_ROOT, os.path.join(Z_ROOT, "0.VIMCERTS078"), os.path.join(Z_ROOT, "0.1.Tân Hiệp"),
             os.path.join(ROOT, "Input"), os.path.join(ROOT, "Nước")]
    return [r for r in roots if os.path.isdir(r)]


def _tbkq_files(roots):
    seen = set()
    for r in roots:
        for dirpath, dirs, files in os.walk(r):
            dirs[:] = [d for d in dirs if not d.startswith(("_", ".")) and d not in ("Claude - Work", "pdf")]
            for fn in files:
                low = fn.lower()
                if not low.endswith(".docx") or low.startswith("~$") or "tbkq" not in low:
                    continue
                if re.search(r"(^|[\s-])(en|e)([\s-]|\.docx)", low.replace("tbkq", "")) or " - en - " in low:
                    continue
                p = os.path.join(dirpath, fn)
                if p not in seen:
                    seen.add(p)
                    yield p


def _mine_one(p):
    import zipfile
    from lxml import etree
    try:
        with zipfile.ZipFile(p) as zf:
            data = zf.read("word/document.xml")
    except Exception:
        return []
    if b"QCVN" not in data:                      # không có quy chuẩn: bỏ qua sớm (tủ, phòng sạch…)
        return []
    root = etree.fromstring(data)
    basis = table0_basis(root)
    stds = norm_std(basis)
    if not stds:
        return []
    titles = std_titles(basis)
    code = (re.search(r"Q3\d{2}[A-D]\d{6}", p) or re.search(r"\d{6}", p))
    out = []
    for t in result_tables(root):
        for r in t["rows"]:
            for head, lim in r["limits"]:
                if not lim.strip() or "………" in lim:
                    continue
                s = _std_of_col(head, stds)
                out.append(dict(file=p, code=code.group(0) if code else "", std=s or " + ".join(stds),
                                std_ten=titles.get(s or "", ""),
                                head=_one(head), name=_one(r["name"]), unit=_one(r["unit"]), limit=_one(lim)))
    return out


def std_titles(text):
    """'QCVN 01-1:2024/BYT - Quy chuẩn kỹ thuật … sinh hoạt;' -> {mã chuẩn: tên} (tên quy chuẩn mới cho thư viện)."""
    out = {}
    for m in STD_RE.finditer(nfc(text)):
        code = norm_std(m.group(0))[0]
        t = re.split(r"[;\n]|\s-\s*QCVN|\.\s", nfc(text)[m.end():], maxsplit=1)[0]
        t = re.sub(r"^\s*[-–:]\s*", "", t).strip(" .;")
        if t and not t.startswith("QCVN") and len(t) > 15:
            out.setdefault(code, t[:200])
    return out


def mine(roots=None, progress=True, workers=16):
    """Quét song song (đọc file trên Z chậm ~2 s / file)."""
    from concurrent.futures import ThreadPoolExecutor
    files = list(_tbkq_files(roots or _scan_roots()))
    recs = []
    with ThreadPoolExecutor(workers) as ex:
        for i, out in enumerate(ex.map(_mine_one, files)):
            if progress and i % 200 == 0:
                print(f"  … {i}/{len(files)}", file=sys.stderr, flush=True)
            recs += out
    return recs


STD_TITLE = {
    "QCVN 01-1:2024/BYT": "Quy chuẩn kỹ thuật quốc gia về chất lượng nước sạch sử dụng cho mục đích sinh hoạt",
    "QCVN 06-1:2010/BYT": "Quy chuẩn kỹ thuật quốc gia đối với nước khoáng thiên nhiên và nước uống đóng chai",
    "QCVN 10:2011/BYT": "Quy chuẩn kỹ thuật quốc gia đối với nước đá dùng liền",
    "QCVN 08:2023/BTNMT": "Quy chuẩn kỹ thuật quốc gia về chất lượng nước mặt",
    "QCVN 09:2023/BTNMT": "Quy chuẩn kỹ thuật quốc gia về chất lượng nước dưới đất",
    "QCVN 14:2008/BTNMT": "Quy chuẩn kỹ thuật quốc gia về nước thải sinh hoạt (thay bởi QCVN 14:2025/BTNMT)",
    "QCVN 14:2025/BTNMT": "Quy chuẩn kỹ thuật quốc gia về nước thải sinh hoạt và nước thải đô thị, khu dân cư tập trung",
    "QCVN 40:2011/BTNMT": "Quy chuẩn kỹ thuật quốc gia về nước thải công nghiệp (thay bởi QCVN 40:2025/BTNMT)",
    "QCVN 40:2025/BTNMT": "Quy chuẩn kỹ thuật quốc gia về nước thải công nghiệp",
    "QCVN 50:2013/BTNMT": "Quy chuẩn kỹ thuật quốc gia về ngưỡng nguy hại đối với bùn thải từ quá trình xử lý nước",
}


# Không đưa vào thư viện, không báo "QCVN mới": QCVN 50:2013 (ngưỡng hàm lượng tuyệt đối quy đổi theo độ ẩm từng
# mẫu), QCVN môi trường lao động (form riêng, chưa khai thác đủ)
SKIP_STD = {"QCVN 50:2013/BTNMT", "QCVN 03:2019/BYT"}


def build_library(recs, min_hs=1):
    """Bản ghi khai thác -> dict thư viện (mức = mức đa số theo số hồ sơ; mức thiểu số ghi ở `lech` để soát)."""
    agg = defaultdict(lambda: defaultdict(set))
    raw = defaultdict(lambda: defaultdict(lambda: defaultdict(int)))
    for r in recs:
        if not r["std"].startswith("QCVN") or " + " in r["std"] or r["std"] in SKIP_STD:
            continue
        lim = r["limit"].strip()
        if lim in ("-", "Không quy định") or "………" in lim:
            continue
        key = (r["std"], canon(r["name"]))
        agg[key][norm_limit(lim)].add(r["code"] or r["file"])
        raw[key]["name"][_one(r["name"].split("\n+")[0])] += 1
        raw[key]["unit"][_one(r["unit"])] += 1
        raw[key]["lim:" + norm_limit(lim)][_one(lim)] += 1
    tcount = defaultdict(lambda: defaultdict(int))
    for r in recs:
        if r.get("std_ten"):
            tcount[r["std"]][r["std_ten"]] += 1
    titles = {std: max(c.items(), key=lambda kv: kv[1])[0] for std, c in tcount.items()}
    lib = {}
    for (std, k), vals in sorted(agg.items()):
        ranked = sorted(vals.items(), key=lambda kv: -len(kv[1]))
        total = len(set().union(*vals.values()))
        if total < min_hs:
            continue
        top_norm, top_codes = ranked[0]
        top = max(raw[(std, k)]["lim:" + top_norm].items(), key=lambda kv: kv[1])[0]
        e = dict(ten=max(raw[(std, k)]["name"].items(), key=lambda kv: kv[1])[0], khoa=k,
                 don_vi=max(raw[(std, k)]["unit"].items(), key=lambda kv: kv[1])[0], muc=top,
                 tien_le=f"{len(top_codes)}/{total}", ho_so=sorted(c for c in top_codes if c)[:5], xac_nhan=False)
        if len(ranked) > 1 and (len(top_codes) / total < 0.9 or std.endswith("/BTNMT")):
            # mức thay đổi theo cột / loại (QCVN 08 A–D, QCVN 40 cột A/B × Kq × Kf): các mức đã dùng đều nhận
            e["muc_khac"] = [max(raw[(std, k)]["lim:" + n].items(), key=lambda kv: kv[1])[0] for n, _ in ranked[1:]]
        elif len(ranked) > 1:
            e["lech"] = [dict(muc=max(raw[(std, k)]["lim:" + n].items(), key=lambda kv: kv[1])[0],
                              ho_so=sorted(c for c in cs if c)[:8]) for n, cs in ranked[1:]]
        d = lib.setdefault(std, dict(ten=STD_TITLE.get(std, "") or titles.get(std, ""), thong_so=[]))
        d["thong_so"].append(e)
    for d in lib.values():
        d["thong_so"].sort(key=lambda e: -int(e["tien_le"].split("/")[1]))
    return lib


# ---------------------------------------------------------------------------
# Tự cập nhật từ TBKQ trên Z
# ---------------------------------------------------------------------------
def _z_roots():
    roots = [Z_ROOT, os.path.join(Z_ROOT, "0.VIMCERTS078"), os.path.join(Z_ROOT, "0.1.Tân Hiệp")]
    return [r for r in roots if os.path.isdir(r)]


def _atomic_write(path, text):
    tmp = path + f".{os.getpid()}.tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    os.replace(tmp, path)


def _take_lock(max_age_h=3):
    os.makedirs(WORK, exist_ok=True)
    try:
        if os.path.exists(LOCK) and (time.time() - os.path.getmtime(LOCK)) > max_age_h * 3600:
            os.remove(LOCK)                                  # khóa cũ (máy tắt giữa chừng)
        fd = os.open(LOCK, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, f"{os.environ.get('COMPUTERNAME', '?')} {time.strftime('%d/%m/%Y %H:%M')}".encode())
        os.close(fd)
        return True
    except OSError:
        return False


def _flat(lib):
    return {(std, e["khoa"]): e for std, d in lib.items() for e in d.get("thong_so", [])}


def cap_nhat(force=False, ghi=True, progress=False, workers=16):
    """Quét TBKQ trên Z (chỉ file mới / đổi so lần trước — ``CACHE``), dựng lại thư viện tự động ``AUTO`` và báo
    phần mới: quy chuẩn chưa có, thông số chưa có, mức đa số đổi. Không quá 1 lần / ``UPDATE_HOURS`` giờ trừ ``force``.
    Trả dict báo cáo (None nếu chưa tới hạn / máy khác đang chạy / không có Z)."""
    import yaml
    from concurrent.futures import ThreadPoolExecutor
    roots = _z_roots()
    if not roots:
        return None
    os.makedirs(WORK, exist_ok=True)
    cache = {}
    if os.path.isfile(CACHE):
        try:
            with open(CACHE, encoding="utf-8") as f:
                cache = json.load(f)
        except Exception:
            cache = {}
    last = cache.get("ran_at", 0)
    if not force and time.time() - last < UPDATE_HOURS * 3600:
        return None
    if not _take_lock():
        return None
    try:
        old_eff = _flat(merge_lib(_load_yaml(DATA), _load_yaml(AUTO)))
        files = cache.get("files", {})
        todo, now = [], {}
        for fp in _tbkq_files(roots):
            try:
                mt = os.path.getmtime(fp)
            except OSError:
                continue
            c = files.get(fp)
            if c and abs(c.get("mtime", 0) - mt) < 1:
                now[fp] = c
            else:
                todo.append((fp, mt))
        with ThreadPoolExecutor(workers) as ex:
            for i, ((fp, mt), recs) in enumerate(zip(todo, ex.map(lambda t: _mine_one(t[0]), todo))):
                now[fp] = dict(mtime=mt, recs=recs)
                if progress and i % 100 == 0:
                    print(f"  … {i}/{len(todo)}", file=sys.stderr, flush=True)
        recs = [r for c in now.values() for r in c["recs"]]
        auto = build_library(recs)
        new_eff = _flat(merge_lib(_load_yaml(DATA), auto))
        moi_qc = sorted({std for std, _ in new_eff} - {std for std, _ in old_eff})
        moi_ts = sorted(f"{std}: {e['ten']} = {e['muc']}" for (std, k), e in new_eff.items()
                        if (std, k) not in old_eff and std not in moi_qc)
        doi = sorted(f"{std}: {e['ten']} {old_eff[(std, k)].get('muc')} -> {e['muc']} ({e['tien_le']})"
                     for (std, k), e in new_eff.items()
                     if (std, k) in old_eff and not same_limit(str(old_eff[(std, k)].get("muc")), str(e.get("muc"))))
        rep = dict(luc=time.strftime("%d/%m/%Y %H:%M"), may=os.environ.get("COMPUTERNAME", ""),
                   file_quet=len(now), file_moi=len(todo), quy_chuan_moi=moi_qc,
                   ten_quy_chuan={q: auto.get(q, {}).get("ten", "") for q in moi_qc},
                   thong_so_moi=moi_ts[:200], muc_doi=doi[:200])
        if ghi:
            _atomic_write(AUTO, "# Tự sinh bởi Core/Tools/nguong.py cap-nhat — KHÔNG sửa tay (sửa / xác nhận ở "
                                "Core/Data/nguong_qcvn.yaml trong git)\n"
                          + yaml.safe_dump(auto, allow_unicode=True, sort_keys=False, width=130))
            _atomic_write(CACHE, json.dumps(dict(ran_at=time.time(), files=now), ensure_ascii=False))
            _atomic_write(REPORT, json.dumps(rep, ensure_ascii=False, indent=1))
            global _LIB
            _LIB = None
        return rep
    finally:
        try:
            os.remove(LOCK)
        except OSError:
            pass


def _load_yaml(path):
    import yaml
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    except Exception:
        return {}


def cap_nhat_nen():
    """Đầu phiên (``context.py dau-phien``): in phần mới của lần cập nhật trước, rồi chạy ``cap-nhat`` ở tiến trình
    nền khi đã quá ``UPDATE_HOURS`` giờ (quét Z vài phút — không chặn phiên)."""
    if not os.path.isdir(WORK) and not _z_roots():
        return
    if os.path.isfile(REPORT):
        try:
            with open(REPORT, encoding="utf-8") as f:
                rep = json.load(f)
            seen = os.path.join(WORK, f"da_xem_{os.environ.get('COMPUTERNAME', 'may')}.txt")
            if not os.path.isfile(seen) or open(seen, encoding="utf-8").read().strip() != rep.get("luc"):
                if rep.get("quy_chuan_moi") or rep.get("thong_so_moi") or rep.get("muc_doi"):
                    bao_cao(rep, prefix="[Ngưỡng] ")      # không có gì mới: im lặng
                with open(seen, "w", encoding="utf-8") as f:
                    f.write(rep.get("luc", ""))
        except Exception:
            pass
    try:
        last = json.load(open(CACHE, encoding="utf-8")).get("ran_at", 0) if os.path.isfile(CACHE) else 0
    except Exception:
        last = 0
    if time.time() - last >= UPDATE_HOURS * 3600 and not os.path.exists(LOCK):
        import subprocess
        log = open(os.path.join(WORK, "nguong_cap_nhat.log"), "a", encoding="utf-8")
        flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.Popen([sys.executable, os.path.abspath(__file__), "cap-nhat"], cwd=ROOT, stdout=log,
                         stderr=subprocess.STDOUT, creationflags=flags)
        print("[Ngưỡng] đang cập nhật thư viện ngưỡng từ TBKQ trên Z ở nền (kết quả in ở đầu phiên sau).")


def bao_cao(rep, prefix=""):
    if not rep:
        return
    print(f"{prefix}Cập nhật thư viện ngưỡng {rep.get('luc')} ({rep.get('may')}): quét {rep.get('file_quet')} TBKQ, "
          f"{rep.get('file_moi')} file mới / đổi.")
    for q in rep.get("quy_chuan_moi", []):
        print(f"{prefix}  [QCVN MỚI] {q} — {rep.get('ten_quy_chuan', {}).get(q, '')}: đã học mức từ TBKQ đã ban hành;"
              f" đối chiếu văn bản quy chuẩn rồi xác nhận (nguong.py xem \"{q}\").")
    for x in rep.get("thong_so_moi", [])[:20]:
        print(f"{prefix}  [Thông số mới] {x}")
    for x in rep.get("muc_doi", [])[:20]:
        print(f"{prefix}  [Mức đa số đổi] {x} — soát lại.")


def summarize(recs):
    agg = defaultdict(lambda: defaultdict(set))
    for r in recs:
        agg[(r["std"], canon(r["name"]), fold(r["unit"]))][norm_limit(r["limit"])].add((r["code"], r["limit"],
                                                                                              r["name"]))
    return agg


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("xem", help="in thư viện")
    p.add_argument("std", nargs="?")
    p = sub.add_parser("kiem", help="QA ngưỡng + đánh giá trên TBKQ")
    p.add_argument("docx", nargs="+")
    p = sub.add_parser("kqtn", help="so Kết quả TBKQ với phiếu KQTN")
    p.add_argument("docx", nargs="+")
    p.add_argument("--kqtn", nargs="+", required=True)
    p.add_argument("--mau")
    p = sub.add_parser("tao-thu-vien", help="dựng bản nháp thư viện từ JSON khai thác (khai-thac --ra)")
    p.add_argument("json")
    p.add_argument("--ra", required=True)
    p = sub.add_parser("cap-nhat", help="học mức từ TBKQ mới trên Z, báo QCVN / thông số mới (tự chạy đầu phiên)")
    p.add_argument("--chay-thu", action="store_true", help="không ghi bản tự cập nhật")
    p.add_argument("--neu-qua", action="store_true", help=f"chỉ chạy khi lần trước đã quá {UPDATE_HOURS:g} giờ")
    p = sub.add_parser("khai-thac", help="quét TBKQ đã ban hành, tổng hợp mức theo quy chuẩn")
    p.add_argument("--ra", help="ghi bản ghi thô ra JSON")
    p.add_argument("--goc", nargs="*", help="thư mục quét (mặc định Z + Input + Nước)")
    p.add_argument("--std", help="chỉ in quy chuẩn này")
    a = ap.parse_args(argv)

    if a.cmd == "xem":
        for std, d in library().items():
            if a.std and norm_std(a.std)[:1] != [std]:
                continue
            print(f"\n{std} — {d.get('ten', '')}")
            for p in d.get("thong_so", []):
                flag = "" if p.get("xac_nhan") else "  (chưa xác nhận)"
                print(f"  {p['ten']:<45} {p.get('don_vi', ''):<12} {p.get('muc')}{flag}")
        return 0
    if a.cmd == "kiem":
        bad = 0
        for f in a.docx:
            iss, war = check_docx(f)
            print(f"\n== {os.path.basename(f)}: {'CLEAN' if not iss else 'LỖI'}")
            for x in iss:
                print("  [ERROR]", x)
            for x in war:
                print("  [WARN] ", x)
            bad += bool(iss)
        return 1 if bad else 0
    if a.cmd == "kqtn":
        bad = 0
        for f in a.docx:
            iss, info = check_kqtn(f, a.kqtn, a.mau)
            print(f"\n== {os.path.basename(f)}: {'KHỚP' if not iss else 'LỆCH'} — {'; '.join(info)}")
            for x in iss:
                print("  [ERROR]", x)
            bad += bool(iss)
        return 1 if bad else 0
    if a.cmd == "tao-thu-vien":
        import yaml
        with open(a.json, encoding="utf-8") as f:
            lib = build_library(json.load(f))
        with open(a.ra, "w", encoding="utf-8") as f:
            yaml.safe_dump(lib, f, allow_unicode=True, sort_keys=False, width=130)
        print(f"{sum(len(d['thong_so']) for d in lib.values())} thông số, {len(lib)} quy chuẩn -> {a.ra}")
        return 0
    if a.cmd == "cap-nhat":
        rep = cap_nhat(force=not a.neu_qua, ghi=not a.chay_thu, progress=True)
        if rep is None:
            print("[Ngưỡng] không cập nhật: chưa tới hạn, máy khác đang cập nhật, hoặc không vào được Z.")
            return 0
        bao_cao(rep)
        return 0
    if a.cmd == "khai-thac":
        recs = mine(a.goc or None)
        if a.ra:
            with open(a.ra, "w", encoding="utf-8") as f:
                json.dump(recs, f, ensure_ascii=False, indent=1)
        agg = summarize(recs)
        for key in sorted(agg):
            std, name, unit = key
            if a.std and norm_std(a.std)[:1] != [std]:
                continue
            vals = agg[key]
            mark = "  <-- LỆCH" if len(vals) > 1 else ""
            print(f"{std} | {name} | {unit}{mark}")
            for lim, ex in sorted(vals.items(), key=lambda kv: -len(kv[1])):
                codes = sorted({c for c, _, _ in ex})
                print(f"      {sorted(ex)[0][1]!r:<28} x{len(codes):<3} {', '.join(codes[:8])}{' …' if len(codes) > 8 else ''}")
        print(f"\n{len(recs)} dòng mức, {len(agg)} (quy chuẩn, thông số, đơn vị)", file=sys.stderr)
        return 0


if __name__ == "__main__":
    sys.exit(main())
