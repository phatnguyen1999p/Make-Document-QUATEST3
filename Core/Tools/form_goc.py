# -*- coding: utf-8 -*-
r"""
QUY TẮC FORM GỐC (AGENTS mục 13, người dùng chốt 10/12/2026) — tìm form GĐV để sẵn trong thư mục hồ sơ và so bảng kết
quả của chứng thư với form.

Form gốc của một hồ sơ (``find_forms``):
  - file ``*TBKQ*.docx`` ở gốc thư mục hồ sơ (``Input\<6 số>\`` hoặc thư mục hồ sơ trên Z), vd ``3. TBKQ.docx``,
    ``3.  TBKQ - viet - 2 - NSH  .docx`` — trừ file AI dựng (``TBKQ - viet - … - Q326D<mã>.docx``);
  - file ``*TBKQ*.docx`` trong thư mục con trực tiếp mang **mã hồ sơ khác** (vd ``Q326D145046 - TBKQ`` trong 145067 —
    AGENTS mục 13: thư mục mang mã khác là form).
Ghép form ↔ chứng thư (``pick_form``): theo số ``- n -`` trong tên (``TBKQ - viet - 2 - …`` ↔ form ``… - 2 - …``); form
không đánh số dùng cho mọi chứng thư; chỉ một form thì dùng cho mọi chứng thư. Chứng thư tiếng Anh chỉ so form tiếng Anh.

So bảng (``compare``): bảng kết quả = bảng (trừ Table 0, bảng Ghi chú, bảng ảnh) có tiêu đề chứa "Chỉ tiêu" / "Thông số" /
"Kết quả" / "CFU" / "STT"; ghép lần lượt bảng thứ i của chứng thư với bảng thứ i của form. Lệch (``[Form Mismatch]``,
LỖI): số bảng, số cột lưới, độ rộng cột (tỉ lệ trên tổng, lệch > 2 %), chữ hàng tiêu đề, số dòng, tên + thứ tự chỉ tiêu
(cột "Chỉ tiêu" / "Thông số" / "Vị trí"), đơn vị, giới hạn, ô gộp (gridSpan / vMerge từng dòng). Form có mức mà chứng thư
ghi ``-`` / trống -> ``[Form Limit Lost]`` (LỖI). Không so: Kết quả, Phương pháp (ô điền theo KQTN), Đánh giá.

Chạy:  python Core/Tools/form_goc.py <6 số | thư mục hồ sơ | file TBKQ.docx> [--z]
"""
from __future__ import annotations

import glob
import os
import re
import sys
import unicodedata

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WS = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
AI_NAME = re.compile(r"^TBKQ - (viet|vn|en) - .*Q3\d{2}[A-D]\d{6}\.docx$", re.I)
CODE_RE = re.compile(r"Q3\d{2}[A-D](\d{6})")
WIDTH_TOL = 0.02
SKIP_DIRS = ("claude - work", "_checkpoint", "_optimized", "pdf", "edoc", "4. edoc", "kqtn")


def _nfc(s):
    return unicodedata.normalize("NFC", s or "")


def _code6(path):
    m = re.search(r"(\d{6})", os.path.basename(os.path.normpath(path)))
    return m.group(1) if m else None


def find_forms(dossier_dir, code6=None):
    """Danh sách form gốc (đường dẫn) trong thư mục hồ sơ."""
    code6 = code6 or _code6(dossier_dir)
    out = []
    if not os.path.isdir(dossier_dir):
        return out
    for f in sorted(os.listdir(dossier_dir)):
        p = os.path.join(dossier_dir, f)
        if os.path.isfile(p) and f.lower().endswith(".docx") and not f.startswith("~$") \
                and "tbkq" in f.lower() and (not AI_NAME.match(f.strip()) or (code6 and code6 not in f)):
            out.append(p)
    for d in sorted(os.listdir(dossier_dir)):
        p = os.path.join(dossier_dir, d)
        if not os.path.isdir(p) or d.lower() in SKIP_DIRS:
            continue
        codes = set(CODE_RE.findall(d))
        other = bool(codes and code6 and code6 not in codes)   # thư mục mang mã hồ sơ khác = form
        for x in sorted(glob.glob(os.path.join(p, "*.docx"))):
            bx = os.path.basename(x)
            if "tbkq" not in bx.lower() or bx.startswith("~$"):
                continue
            if other or not AI_NAME.match(bx.strip()) or (code6 and code6 not in bx):   # chứng thư hồ sơ khác = form       # thư mục của chính hồ sơ: form GĐV đặt trong TBKQ /
                out.append(x)                                 # Thuc hien (140839 "Q326D140839 - TBKQ.docx", 146198 "3. TBKQ.docx")
    return out


def _num(name):
    b = " " + _nfc(os.path.basename(name)) + " "
    m = re.search(r"\s-\s*(\d{1,2})\s*-\s", b) or re.search(r"\s-\s*(\d{1,2})\s*\.docx", b, re.I)
    return int(m.group(1)) if m else None


def _is_en(name):
    b = os.path.basename(name).lower()
    return bool(re.search(r"(^|[\s\-_])(en|eng)([\s\-_.]|$)", b)) or "tieng anh" in b


def pick_form(tbkq_path, forms):
    """Form gốc ứng với chứng thư (None = không có). Chỉ một form -> form đó; form ở gốc thư mục hồ sơ cùng số ``- n -``
    -> form đó; còn lại chọn form có tiêu đề + tên chỉ tiêu bảng kết quả giống nhất (148162: form NU ở gốc, NSH trong
    thư mục 137821; 140063: 2 form không đánh số)."""
    en = _is_en(tbkq_path)
    cand = [f for f in forms if _is_en(f) == en]
    if not cand:
        return None
    if len(cand) == 1:
        return cand[0]
    n = _num(tbkq_path)
    roots = {os.path.dirname(os.path.abspath(f)) for f in cand}
    top = min(roots, key=len)
    same = [f for f in cand if os.path.dirname(os.path.abspath(f)) == top and _num(f) is not None and _num(f) == n]
    if len(same) == 1 and _shares_rows(tbkq_path, same[0]):
        return same[0]
    # nhiều form cùng số (143325: 5 form GĐV '3. TBKQ - 1 - 1|9|12|15|16' đều đọc ra số 1) -> số không phân biệt được,
    # chọn theo tên chỉ tiêu trong toàn bộ form (14/12/2026: cả 16 chứng thư từng lấy form '- 1 - 1' của VT7)
    return _best_by_structure(tbkq_path, cand)


def copy_widths(doc, form_path):
    """Đặt độ rộng cột bảng kết quả của ``doc`` (python-docx Document) theo bảng cùng tiêu đề + cùng số cột của form
    (QUY TẮC FORM GỐC, AGENTS 13: không nới / thu cột). Bảng template khác độ rộng form (155140 khí nén: bảng điểm
    sương template 1869/1271… ≠ form GĐV 1905/1632…). -> số bảng đã chỉnh."""
    def head(tbl):
        return [loose(h) for h in table_info(tbl)["head"]]
    try:
        forms = [(head(t), t) for t in result_tables(form_path)]
    except Exception:
        return 0
    n = 0
    for tbl in [t._tbl for t in doc.tables]:
        if not _is_result(tbl, 0):
            continue
        h = head(tbl)
        f = next((ft for fh, ft in forms if fh == h), None)
        if f is None:
            continue
        gw = [int(c.get(W + "w") or 0) for c in f.find(W + "tblGrid").findall(W + "gridCol")]
        grid = tbl.find(W + "tblGrid").findall(W + "gridCol")
        if len(gw) != len(grid):
            continue
        tot_o = sum(int(c.get(W + "w") or 0) for c in grid) or 1
        tot_f = sum(gw) or 1
        ws = [round(w * tot_o / tot_f) for w in gw]
        for c, w in zip(grid, ws):
            c.set(W + "w", str(w))
        for tr in tbl.findall(W + "tr"):
            col = 0
            for tc, span, _vm in _cells(tr):
                pr = tc.find(W + "tcPr")
                tw = pr.find(W + "tcW") if pr is not None else None
                if tw is not None:
                    tw.set(W + "w", str(sum(ws[col:col + span])))
                    tw.set(W + "type", "dxa")
                col += span
        n += 1
    return n


def _shares_rows(docx_path, form):
    """Form cùng số ``- n -`` mà không chung tên chỉ tiêu nào với chứng thư thì không phải form của nó (144275: chứng
    thư nước /2 trùng số với form vi sinh ``3. TBKQ - 2 - vskk + swab``). Không đọc được bảng -> coi là khớp."""
    def sig(p):
        infos = [table_info(t) for t in result_tables(p)]
        return ({loose(r["name"]) for x in infos for r in x["rows"] if r["name"]},
                {loose(h) for x in infos for h in x["head"] if loose(h)})
    try:
        (a, ha), (b, hb) = sig(docx_path), sig(form)
    except Exception:
        return True
    if a and b:
        return bool(a & b)
    return not ha or not hb or bool(ha & hb)   # bảng không có cột tên chỉ tiêu (vi sinh): so tiêu đề cột


def _hits(form_names, built_names):
    """Số chỉ tiêu form ghép được với chứng thư — ghép mềm như khi điền form (fill_form_ketqua.find_built: "Amoni" ↔
    "Hàm lượng amoni", "Coliforms" ↔ "Tổng Coliform"); không nạp được thì so ``loose``."""
    try:
        from fill_form_ketqua import find_built, _nfc as _n
    except Exception:
        return len({loose(x) for x in form_names} & {loose(x) for x in built_names})
    built = [{"name": b, "low": _n(b).lower().strip()} for b in built_names]
    used = set()
    for f in form_names:
        i = find_built(f, built, used)
        if i is not None:
            used.add(i)
    return len(used)


def _best_by_structure(docx_path, forms):
    def sig(p):
        infos = [table_info(t) for t in result_tables(p)]
        return ([loose(h) for x in infos for h in x["head"]],
                list(dict.fromkeys(r["name"] for x in infos for r in x["rows"] if r["name"])))
    try:
        heads, names = sig(docx_path)
    except Exception:
        return forms[0]
    best, bf = None, forms[0]
    for f in forms:
        try:
            fh, fn = sig(f)
        except Exception:
            continue
        hit = _hits(fn, names)
        # tên chỉ tiêu quyết định (ghép mềm — 143325 14/12/2026: tên KQTN "Hàm lượng amoni…" ≠ form "Amoni…" làm mọi form
        # hòa điểm, chọn nhầm form đứng đầu); hòa điểm -> form ít dòng thừa nhất (VT5 11 chỉ tiêu: form 12 dòng, không 28)
        sc = hit * 10 - (len(names) - hit) * 10 + sum(1 for h in heads if h in fh) - (len(fn) - hit) * 0.1
        if best is None or sc > best:
            best, bf = sc, f
    return bf


def forms_for_docx(docx_path):
    """Form gốc của một TBKQ trong Input\\<6 số>\\TBKQ\\ (hoặc thư mục TBKQ trên Z): xét thư mục hồ sơ cha."""
    d = os.path.dirname(os.path.abspath(docx_path))
    root = os.path.dirname(d)
    c6 = None
    m = CODE_RE.search(os.path.basename(docx_path))
    if m:
        c6 = m.group(1)
    return find_forms(root, c6)


# ---------------------------------------------------------------- đọc bảng
def _t(el):
    return _nfc("".join(x.text or "" for x in el.iter(W + "t")))


def _clean(s):
    s = _nfc(s).replace(" ", " ")
    s = re.sub(r"[⁽(]\s*[\d*a-z]\s*[⁾)]", "", s)              # ký hiệu ghi chú (1), ⁽²⁾, (a)
    s = re.sub(r"[⁰¹²³⁴⁵⁶⁷⁸⁹ᵃ-ᶻ]+$", "", s)
    s = s.replace("–", "-").replace("—", "-")
    return re.sub(r"\s+", " ", s).strip()


def _doc_tables(path):
    import zipfile
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    body = root.find(W + "body")
    return list(body.iter(W + "tbl"))                          # cả bảng lồng trong ô (form 137821: bảng kết quả trong khung)


HDR_KEYS = ("chỉ tiêu", "thông số", "kết quả", "cfu", "stt")
RES_KEYS = ("kết quả", "stt", "cfu", "đơn vị", "phương pháp", "result")   # bảng vị trí (tên vị trí theo BBLM) không có


def _is_result(tbl, idx):
    trs = tbl.findall(W + "tr")
    if not trs:
        return False
    head = _t(trs[0]).lower()
    if head.strip().startswith(("ghi chú", "note")):
        return False
    if not head.strip() and list(tbl.iter(W + "drawing")):
        return False
    return any(k in head for k in HDR_KEYS) and any(k in head for k in RES_KEYS) and not tbl.findall(".//" + W + "tbl")


def result_tables(path):
    return [t for i, t in enumerate(_doc_tables(path)) if _is_result(t, i)]


def _cells(tr):
    out = []
    for tc in tr.findall(W + "tc"):
        pr = tc.find(W + "tcPr")
        span = 1
        vm = None
        if pr is not None:
            gs = pr.find(W + "gridSpan")
            if gs is not None:
                span = int(gs.get(W + "val") or 1)
            v = pr.find(W + "vMerge")
            if v is not None:
                vm = v.get(W + "val") or "continue"
        out.append((tc, span, vm))
    return out


def _grid(tbl):
    g = tbl.find(W + "tblGrid")
    ws = [int(c.get(W + "w") or 0) for c in g.findall(W + "gridCol")] if g is not None else []
    tot = sum(ws) or 1
    return [w / tot for w in ws]


def _header_rows(tbl):
    trs = tbl.findall(W + "tr")
    hs = [tr for tr in trs if tr.find(W + "trPr") is not None and tr.find(W + "trPr").find(W + "tblHeader") is not None]
    if hs:
        n = len(hs)
        # form GĐV đôi khi đánh dấu lặp tiêu đề cả hàng dữ liệu đầu (vi sinh 156048: hàng KK1) → ô kết quả bị so như
        # tiêu đề; hàng có ô đầu là ký hiệu mẫu / vị trí (KK1, NU2, VT5-2) không phải tiêu đề
        while n > 1 and re.fullmatch(r"[A-Za-zĐđ]{1,5}\s?-?\d+(-\d+)?", _clean(_t(_cells(trs[n - 1])[0][0]))):
            n -= 1
        return n
    # không đánh dấu: hàng 1, thêm hàng 2 khi hàng 1 có ô gộp ngang / gộp dọc mở
    c1 = _cells(trs[0])
    return 2 if len(trs) > 1 and any(s > 1 or vm == "restart" for _, s, vm in c1) else 1


def _col_index(tbl, nh, keys):
    """Cột lưới (0-based) có tiêu đề chứa một trong keys."""
    for tr in tbl.findall(W + "tr")[:nh]:
        col = 0
        for tc, span, _vm in _cells(tr):
            h = _t(tc).lower()
            if any(k in h for k in keys):
                return col
            col += span
    return None


def _cell_at(tr, col):
    c = 0
    for tc, span, vm in _cells(tr):
        if c <= col < c + span:
            return tc, vm
        c += span
    return None, None


def _first_line(tc):
    if tc is None:
        return ""
    for p in tc.findall(W + "p"):
        s = _clean(_t(p))
        if s:
            return s
    return ""


def _all_text(tc):
    return "" if tc is None else _clean(" ".join(_t(p) for p in tc.findall(W + "p")))


def table_info(tbl):
    trs = tbl.findall(W + "tr")
    nh = _header_rows(tbl)
    name_c = _col_index(tbl, nh, ("chỉ tiêu", "thông số", "parameter"))
    loc = name_c is None
    if loc:                                                  # cột đầu là vị trí / ký hiệu mẫu (vi sinh): tên theo BBLM,
        name_c = _col_index(tbl, nh, ("vị trí", "ký hiệu", "kí hiệu"))   # không so tên, chỉ so số dòng
    if name_c is None:
        name_c = 1 if _col_index(tbl, nh, ("stt",)) == 0 else 0
    unit_c = _col_index(tbl, nh, ("đơn vị", "unit"))
    if unit_c is not None and unit_c == _col_index(tbl, nh, ("colony", "khuẩn lạc", "cfu")):
        unit_c = None                                        # "Colony-forming units in air" là cột kết quả, không phải đơn vị
    stt_c = _col_index(tbl, nh, ("stt",))
    lim_c = _col_index(tbl, nh, ("mức", "giới hạn", "qcvn", "quy định", "tccp", "limit", "tiêu chuẩn"))
    rows = []
    for tr in trs[nh:]:
        tcn, vmn = _cell_at(tr, name_c)
        tcu, _ = _cell_at(tr, unit_c) if unit_c is not None else (None, None)
        tcl, vml = _cell_at(tr, lim_c) if lim_c is not None else (None, None)
        stt_tc = _cell_at(tr, 0)[0] if stt_c == 0 else None
        rows.append(dict(stt=None if stt_tc is None else _all_text(stt_tc),
                         name="" if vmn == "continue" or loc else _first_line(tcn),
                         unit=_all_text(tcu).replace("mg/l", "mg/L"),
                         lim=None if lim_c is None or vml == "continue" else _all_text(tcl),
                         sig=tuple((s, vm) for _, s, vm in _cells(tr))))
    return dict(grid=_grid(tbl), head=[_clean(_t(tr)) for tr in trs[:nh]], rows=rows,
                lim_c=lim_c, name_c=name_c)


_SUBS = str.maketrans("₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻", "01234567890123456789+-")


def loose(s):
    """So nới: bỏ khác biệt cách viết (chỉ số dưới / trên, hoa thường, khoảng trắng, đánh số đầu dòng '3. ')."""
    s = _nfc(s or "").translate(_SUBS).casefold()
    s = re.sub(r"^\d+\.\s*", "", s)
    return re.sub(r"[\s,.;:]", "", s)


def _is_dash(v):
    return v is not None and re.sub(r"[\s\-–—]", "", v) == ""


def compare(docx_path, form_path, donors=None):
    """-> (errors, warnings) — lệch form của các bảng kết quả. ``donors``: form bổ sung (CONFIG ``form_bo_sung``) — hàng
    lấy từ đó được phép (AGENTS mục 13: form thiếu 1 – 2 chỉ tiêu -> thêm hàng từ form khác, người dùng chốt 11/12/2026)."""
    errs, warns = [], []
    dset = set()
    for dp in donors or []:
        try:
            for t_ in result_tables(dp):
                dset |= {loose(r["name"]) for r in table_info(t_)["rows"] if r["name"]}
        except Exception:
            pass
    fb = os.path.basename(form_path)
    try:
        ot, ft = result_tables(docx_path), result_tables(form_path)
    except Exception as e:                                   # form .docx hỏng / không mở được
        return [], [f"[Form Check Skipped] {fb}: {type(e).__name__}: {e}"]
    if not ft:
        return [], [f"[Form Check Skipped] {fb}: form không có bảng kết quả nhận được"]
    pairs_t = list(zip(ot, ft))
    if len(ot) != len(ft):
        # chứng thư bỏ cả chỉ tiêu (bảng) của form — YCTN quyết định bộ chỉ tiêu (AGENTS 13): mọi bảng ghép được với
        # bảng form cùng tiêu đề, đúng thứ tự form -> tập con hợp lệ (155140/2: KN2 chỉ đo bụi, form đủ 4 chỉ tiêu)
        fh = [[loose(h) for h in table_info(f)["head"]] for f in ft]
        idx, pos = [], -1
        for o in ot:
            h = [loose(x) for x in table_info(o)["head"]]
            k_ = next((k for k in range(pos + 1, len(ft)) if fh[k] == h), None)
            if k_ is None:
                idx = None
                break
            idx.append(k_)
            pos = k_
        if idx is None:
            errs.append(f"[Form Mismatch] số bảng kết quả {len(ot)} ≠ form {len(ft)} ({fb})")
        else:
            warns.append(f"[Form Subset] chứng thư có {len(ot)}/{len(ft)} bảng kết quả của form (bỏ chỉ tiêu không "
                         f"thực hiện) ({fb})")
            pairs_t = [(o, ft[k]) for o, k in zip(ot, idx)]
    for k, (o, f) in enumerate(pairs_t, 1):
        a, b = table_info(o), table_info(f)
        tag = f"bảng kết quả {k}"
        if len(a["grid"]) != len(b["grid"]):
            errs.append(f"[Form Mismatch] {tag}: {len(a['grid'])} cột ≠ form {len(b['grid'])} cột ({fb})")
        else:
            bad = [i + 1 for i, (x, y) in enumerate(zip(a["grid"], b["grid"])) if y and abs(x - y) / y > WIDTH_TOL]
            if bad:
                errs.append(f"[Form Mismatch] {tag}: độ rộng cột {bad} lệch form > 2 % "
                            f"({', '.join(f'{a['grid'][i-1]*100:.1f}%/{b['grid'][i-1]*100:.1f}%' for i in bad[:4])}) ({fb})")
        hd = [i for i, (x, y) in enumerate(zip(a["head"], b["head"])) if x != y]
        if (a["head"] != b["head"] and len(a["head"]) == len(b["head"]) and hd and all(i > 0 for i in hd)
                and b["head"] and "Kết quả" in b["head"][0]):
            # tiêu đề tầng 2 dưới "Kết quả" là ký hiệu mẫu (N1 | N2 ↔ "Trạm 14 - M1" của form) — theo BBLM hồ sơ, không
            # phải chữ cố định của form (AGENTS 13; 160955, 15/12/2026)
            warns.append(f"[Form Sample Code] {tag}: ký hiệu mẫu ở tiêu đề theo BBLM — "
                         f"'{a['head'][hd[0]][:60]}' (form '{b['head'][hd[0]][:60]}')")
        elif a["head"] != b["head"]:
            diff = next(((x, y) for x, y in zip(a["head"], b["head"]) if x != y), (a["head"], b["head"]))
            kind = "khác cách viết" if [loose(x) for x in a["head"]] == [loose(x) for x in b["head"]] else "khác form"
            errs.append(f"[Form Mismatch] {tag}: tiêu đề cột {kind} — '{diff[0][:80]}' ≠ form '{diff[1][:80]}' ({fb})")
        ra, rb = a["rows"], b["rows"]
        # QUY TẮC FORM GỐC (sửa 10/12/2026): YCTN quyết định bộ chỉ tiêu -> bộ dòng là TẬP CON của form, đúng thứ tự form,
        # STT đánh lại liên tục = đúng; lệch khi đổi tên / thứ tự, có dòng không có trong form
        na = [r["name"] for r in ra if r["name"]]
        nb = [r["name"] for r in rb if r["name"]]
        la, lb = [loose(x) for x in na], [loose(x) for x in nb]
        extra = [x for x, lx in zip(na, la) if lx not in lb and lx not in dset]
        la = [lx for lx in la if lx in lb]                     # hàng từ form bổ sung: không xét thứ tự / tên theo form
        na = [x for x in na if loose(x) in lb]
        if extra:
            errs.append(f"[Form Mismatch] {tag}: chỉ tiêu không có trong form (hoặc bị đổi tên): {extra[:5]}"
                        f"{' …' if len(extra) > 5 else ''} ({fb})")
        else:
            pos, ok_order = -1, True
            for lx in la:                                    # tập con đúng thứ tự form
                k_ = next((k for k in range(pos + 1, len(lb)) if lb[k] == lx), None)
                if k_ is None:
                    ok_order = False
                    break
                pos = k_
            if not ok_order:
                errs.append(f"[Form Mismatch] {tag}: thứ tự chỉ tiêu khác form ({fb})")
            bset = {loose(y): y for y in nb}
            pairs = [f"'{x}' ≠ form '{bset[loose(x)]}'" for x in na if bset.get(loose(x)) not in (None, x)]
            if pairs:
                errs.append(f"[Form Mismatch] {tag}: tên chỉ tiêu khác cách viết (chỉ số, hoa thường): "
                            f"{'; '.join(pairs[:3])}{' …' if len(pairs) > 3 else ''} ({fb})")
        if not na and len(ra) != len(rb):                     # bảng không có cột tên (vi sinh theo vị trí): so số dòng
            errs.append(f"[Form Mismatch] {tag}: {len(ra)} dòng ≠ form {len(rb)} dòng ({fb})")
        stt = [r["stt"] for r in ra if r["name"] and r.get("stt") is not None]
        if stt and any(re.fullmatch(r"\d+\.?", x) for x in stt):
            # hàng nhóm của form ('Thông số cơ bản' gộp ngang cả hàng — 143325 form '3. TBKQ - 1 - 1') không phải STT
            nums = [int(re.sub(r"\D", "", x)) for x in stt if re.fullmatch(r"\d+\.?", x)]
            if nums != list(range(1, len(nums) + 1)):
                errs.append(f"[Form Mismatch] {tag}: STT không liên tục từ 1 ({[x for x in stt][:8]}) ({fb})")
        lost, diff_lim, diff_unit, diff_sig = [], [], [], 0
        bmap = {}
        for r in rb:
            if r["name"]:
                bmap.setdefault(loose(r["name"]), r)
        for i, r in enumerate(ra):
            f_ = bmap.get(loose(r["name"])) if r["name"] else (rb[i] if i < len(rb) else None)
            if f_ is None:
                continue
            if f_["lim"] is not None and r["lim"] is not None and f_["lim"] != r["lim"]:
                if f_["lim"] and not _is_dash(f_["lim"]) and (_is_dash(r["lim"]) or not r["lim"]):
                    lost.append(r["name"] or f"dòng {i + 1}")
                elif "………" not in r["lim"] and loose(r["lim"]) != loose(f_["lim"]):
                    diff_lim.append(f"{r['name'] or i + 1}: '{r['lim'][:30]}' ≠ form '{f_['lim'][:30]}'")
            if f_["unit"] and r["unit"] and f_["unit"] != r["unit"]:
                kind = " (cách viết)" if loose(f_["unit"]) == loose(r["unit"]) else ""
                diff_unit.append(f"{r['name']}: '{r['unit']}' ≠ form '{f_['unit']}'{kind}")
        def _gids(rows):                                   # nhóm ô gộp dọc theo từng cột
            cur, out = {}, []
            for k, r in enumerate(rows):
                g = []
                for c, (sp, vm) in enumerate(r["sig"]):
                    if vm == "continue" and c in cur:
                        g.append(cur[c])
                    else:
                        cur[c] = (k, c); g.append((k, c))
                out.append(g)
            return out
        if na:                                             # ô gộp xét trên các dòng form được giữ lại (xóa dòng -> nhóm nhỏ lại)
            from collections import Counter
            ga, gb = _gids(ra), _gids(rb)
            pairs = []
            for k, r in enumerate(ra):
                j = next((j for j, f_ in enumerate(rb) if f_["name"] and loose(f_["name"]) == loose(r["name"])), None) \
                    if r["name"] else None
                if j is not None:
                    pairs.append((k, j))
            ca = Counter(g for k, _ in pairs for g in ga[k])
            cb = Counter(g for _, j in pairs for g in gb[j])
            for k, j in pairs:
                sa = tuple((sp, ca[g] > 1) for (sp, _), g in zip(ra[k]["sig"], ga[k]))
                sb = tuple((sp, cb[g] > 1) for (sp, _), g in zip(rb[j]["sig"], gb[j]))
                if sa != sb:
                    diff_sig += 1
        else:
            shape = lambda sig: tuple((sp, vm is not None) for sp, vm in sig)
            for r, f_ in zip(ra, rb):
                if shape(r["sig"]) != shape(f_["sig"]):
                    diff_sig += 1
        if lost:
            errs.append(f"[Form Limit Lost] {tag}: form có giới hạn, chứng thư ghi '-' / trống: {lost[:6]} ({fb})")
        if diff_lim:
            errs.append(f"[Form Mismatch] {tag}: giới hạn khác form — {'; '.join(diff_lim[:3])} ({fb})")
        if diff_unit:
            errs.append(f"[Form Mismatch] {tag}: đơn vị khác form — {'; '.join(diff_unit[:3])} ({fb})")
        if diff_sig:
            errs.append(f"[Form Mismatch] {tag}: ô gộp khác form ở {diff_sig} dòng ({fb})")
    return errs, warns


def _form_limits(forms):
    """{tên chỉ tiêu: giới hạn} có mức (không '-') trong các form."""
    out = {}
    for f in forms:
        try:
            for t in result_tables(f):
                for r in table_info(t)["rows"]:
                    if r["name"] and r["lim"] and not _is_dash(r["lim"]):
                        out.setdefault(r["name"], r["lim"])
        except Exception:
            continue
    return out


def check_bckq(docx_path, forms=None):
    """BCKQ: chỉ tiêu xếp "không đánh giá" mà form gốc có giới hạn -> [Form Limit Lost] (140839, 10/12/2026)."""
    import docx as _docx
    forms = forms if forms is not None else forms_for_docx(docx_path)
    if not forms:
        return []
    lims = _form_limits(forms)
    if not lims:
        return []
    keys = {loose(re.sub(r"\(.*?\)", "", n)): n for n in lims}
    keys.update({loose(m): n for n in lims for m in re.findall(r"\(([^()]{1,12})\)", n)})
    lost = []
    for p in _docx.Document(docx_path).paragraphs:
        t = _nfc(p.text).strip()
        if not re.search(r"(chỉ tiêu|thông số) không đánh giá", t, re.I) or ":" not in t:
            continue
        for item in re.split(r"[,;]", t.split(":", 1)[1]):
            it = item.strip().rstrip(".")
            cands = [loose(it), loose(re.sub(r"\(.*?\)", "", it))] + [loose(m) for m in re.findall(r"\(([^()]+)\)", it)]
            hit = next((keys[c] for c in cands if c and c in keys), None)
            if hit and hit not in lost:
                lost.append(f"{it} (form: {hit} ≤ {lims[hit]})")
    return [f"[Form Limit Lost] BCKQ xếp 'không đánh giá' nhưng form gốc có giới hạn: {lost[:6]}"
            f"{' …' if len(lost) > 6 else ''}"] if lost else []


def check_docx(docx_path):
    """final-check: TBKQ có form gốc -> so form; BCKQ -> giới hạn bị mất. -> (errors, warnings, form_path | None)."""
    b = os.path.basename(docx_path).lower()
    if "bckq" in b:
        try:
            return check_bckq(docx_path), [], None
        except Exception as e:
            return [], [f"[Form Check Skipped] BCKQ: {type(e).__name__}: {e}"], None
    if "tbkq" not in b or "tem" in b:
        return [], [], None
    form, donors = None, []
    try:                                                       # form bộ dựng đã dùng (fill_form_ketqua.apply_forms)
        import json
        ck = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(docx_path))), "ThucHien", "_checkpoint",
                          "form_goc.json")
        if os.path.exists(ck):
            m_ = json.load(open(ck, encoding="utf-8"))
            form = m_.get(os.path.basename(docx_path))
            form = form if form and os.path.exists(form) else None
            donors = [x for x in m_.get(os.path.basename(docx_path) + "|bo_sung") or [] if os.path.exists(x)]
    except Exception:
        form = None
    form = form or pick_form(docx_path, forms_for_docx(docx_path))
    if not form:
        return [], [], None
    e, w = compare(docx_path, form, donors)
    return e, w, form


def form_texts(form_path):
    """Mọi chữ (đoạn, ô) của form — để QA khác không đè lên chữ của form."""
    import zipfile
    out = set()
    with zipfile.ZipFile(form_path) as z:
        for n in z.namelist():
            if n.startswith("word/") and n.endswith(".xml") and ("document" in n or "header" in n or "footer" in n):
                root = etree.fromstring(z.read(n))
                for p in root.iter(W + "p"):
                    s = _clean(_t(p))
                    if s:
                        out.add(s)
    return out


# chỉ hạ lỗi trình bày / câu chữ cố định; lỗi mã hồ sơ, số liệu, giới hạn, đánh giá, ô chờ luôn giữ là LỖI
FORMAT_TAGS = {"[Font Size]", "[Note Style]", "[Row Too Tall]", "[Note Gap]", "[Table0 Align]", "[Note Label]",
               "[Missing Ending Line]", "[Invalid Ending Line]", "[Ending Gap]", "[Table0 Dash]", "[Abbreviation]", "[Location Short]",
               "[Point Term]", "[Chi Tieu Gop]", "[Missing Accreditation Note]", "[Wrong Accreditation Note]",
               "[Accreditation Order]", "[Decimal Separator]", "[Superscript]", "[Bold]"}
NEVER_SOFT = ("Code", "Header", "Placeholder", "Highlight", "Limit", "Assessment", "Result", "Pending", "Date",
              "Page", "Calibration", "Scope", "Form", "BCKQ", "Excel", "Seal", "KQTN")
def raw_texts(form_path):
    """Chữ từng đoạn của form, chỉ gộp khoảng trắng (giữ ký hiệu (1), dấu …)."""
    import zipfile
    with zipfile.ZipFile(form_path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    return {re.sub(r"\s+", " ", _t(p)).strip() for p in root.iter(W + "p")}


QUOTE_RE = re.compile(r"['\"“‘]([^'\"”’]{4,})['\"”’]")


def _ct_text(path):
    """Chữ ô 'Chỉ tiêu thử nghiệm' (bảng vị trí 9.1) — None nếu không có."""
    try:
        from docx import Document
        for t in Document(path).tables[1:4]:
            hdr = [c.text.strip() for c in t.rows[0].cells]
            for k, h in enumerate(hdr):
                if h.startswith("Chỉ tiêu thử nghiệm") and len(t.rows) > 1:
                    x = re.sub(r"\s+", " ", t.rows[1].cells[k].text).strip()
                    return re.sub(r"\s*\(\s*\d+\s*(thông số|chỉ tiêu)\s*\)\s*$", "", x)   # đuôi "(24 thông số)"
    except Exception:
        return None
    return None


def soften(issues, form_path, form_issue_tags=None, docx_path=None):
    """Lỗi QA khác mà chữ trích dẫn nằm nguyên trong form, hoặc cùng loại lỗi có sẵn ở chính form -> cảnh báo [Form Text]."""
    if not form_path:
        return issues, []
    texts = form_texts(form_path)
    blob = "\n".join(texts)
    keep, soft = [], []
    ct_same = bool(docx_path) and _ct_text(docx_path) is not None and _ct_text(docx_path) == _ct_text(form_path)
    for i in issues:
        if i.startswith("[Scope Mismatch]") and ct_same:          # ô Chỉ tiêu thử nghiệm giữ nguyên chữ của form
            soft.append("[Form Text] " + i)
            continue
        if i.startswith(("[Form Mismatch]", "[Form Limit Lost]", "[Yellow Highlight]")):
            keep.append(i)
            continue
        if i.startswith("[Placeholder Found]"):            # "(1) ..." in sẵn trong Ghi chú của form (137040) — không phải ô chờ
            q = [re.sub(r"\s+", " ", _nfc(x)).strip() for x in re.findall(r"'([^']*)'", i)]
            if q and re.search(r"[0-9A-Za-zÀ-ỹ]", q[-1]) and q[-1] in raw_texts(form_path):
                soft.append(f"[Form Text] (có sẵn trong form, giữ theo form — AGENTS 13) {i}")
            else:
                keep.append(i)
            continue
        tag = re.match(r"^\[[^\]]+\]", i)
        t0 = tag.group(0) if tag else ""
        if not t0 or any(k in t0 for k in NEVER_SOFT):
            keep.append(i)
            continue
        quotes = [_clean(q) for q in QUOTE_RE.findall(i)]
        in_form = any(q and q in blob for q in quotes)
        same_tag = t0 in FORMAT_TAGS and bool(form_issue_tags and t0 in form_issue_tags)
        if in_form or same_tag:
            soft.append(f"[Form Text] (có sẵn trong form, giữ theo form — AGENTS 13) {i}")
        else:
            keep.append(i)
    return keep, soft


def main(argv):
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("target")
    ap.add_argument("--z", action="store_true", help="xét thư mục hồ sơ trên Z")
    a = ap.parse_args(argv)
    tgt = a.target
    files = []
    if tgt.lower().endswith(".docx"):
        files = [tgt]
        root = os.path.dirname(os.path.dirname(os.path.abspath(tgt)))
    else:
        if re.fullmatch(r"\d{6}", tgt):
            if a.z:
                sys.path.insert(0, WS)
                from Core.Tools.ai_files import z_folder
                root = z_folder(tgt)
            else:
                root = os.path.join(WS, "Input", tgt)
        else:
            root = tgt
        for d in os.listdir(root):
            p = os.path.join(root, d)
            if os.path.isdir(p) and "tbkq" in d.lower() and not (set(CODE_RE.findall(d)) - {_code6(root)}):
                files += sorted(x for x in glob.glob(os.path.join(p, "*.docx"))
                                if AI_NAME.match(os.path.basename(x)) and not os.path.basename(x).startswith("~$"))
    forms = find_forms(root, _code6(root))
    print(f"== {root}\n   form gốc: {[os.path.basename(f) for f in forms] or 'không có'}")
    bad = 0
    for f in files:
        fm = pick_form(f, forms)
        if not fm:
            print(f"  [–] {os.path.basename(f)}: không có form tương ứng")
            continue
        e, w = compare(f, fm)
        print(f"  [{'LỆCH' if e else 'OK'}] {os.path.basename(f)}  <->  {os.path.basename(fm)}")
        for x in e + w:
            print(f"      {x}")
        bad += bool(e)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv[1:]))
