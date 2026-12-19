"""So chứng thư AI dựng với "bản chuẩn" đã ban hành — chỉ so TRÌNH BÀY (người dùng yêu cầu 11/12/2026).

Bản chuẩn (tự tìm, theo thứ tự ưu tiên):
  1. chứng thư đã ban hành của đợt / tháng trước cùng hồ sơ — TBKQ khác trong cây thư mục hồ sơ trên Z, hoặc thư mục
     hồ sơ trên Z cùng tên sau khi bỏ "tháng n", "đợt n", ngày (vd 139925 tháng 11 ↔ 151452 tháng 12);
  2. chứng thư đã ban hành gần nhất cùng khách, cùng loại (thư mục Z cùng khách — phần tên ngay sau mã —, cùng loại);
  3. form GĐV: `3. TBKQ*.docx`, thư mục mang mã hồ sơ khác trong thư mục hồ sơ (AGENTS mục 13), `Input\\<6 số>\\_form`.
  Trong từng mức chọn bản có bộ chỉ tiêu / tiêu đề bảng giống nhất (≥ 50 %). Chỉ định tay: dòng
  `[so-ban-hanh] bản chuẩn: <đường dẫn docx>` trong context hồ sơ.

So (không xét chuyên môn): số cột, ô gộp, độ rộng cột; hàng cố định (tiêu đề lặp, Trung bình / Tổng, Giới hạn, cột
Kết luận); chữ cố định nguyên văn (tiêu đề cột, tên chỉ tiêu, đơn vị, ghi chú); mất giới hạn; thứ tự chỉ tiêu; STT liên
tục; cách ghi dưới giới hạn ("< 5", KPH); số chứng thư (sót mã bản chuẩn); tên hành chính ("tỉnh Đồng Nai" sau
30/4/2026); BCKQ: dòng KQTN phải gộp "…01 đến …n" (người dùng 11/12/2026).

Kết quả mỗi khác biệt:
  LỖI      — không có lý do → final-check báo lỗi, `ai_files chep` CHẶN chép Z hồ sơ đó;
  HỢP LỆ   — có lý do: YCTN (bỏ dòng, đánh lại STT), quy tắc / tiền lệ (AGENTS 8C mg/l → mg/L, AGENTS 13 KPH →
             "< LOD", thêm hàng tô vàng / theo form khác), hoặc người dùng chấp nhận trong context:
             `[so-ban-hanh] chấp nhận: <chuỗi có trong dòng khác biệt>`;
  CẢNH BÁO — chỉ ghi báo cáo (ô gộp, độ rộng cột, ghi chú thiếu, mức khác — chuyên môn).

Chạy:
  python Core/Tools/so_ban_hanh.py <6 số> [<6 số> …]      # DOCX trong Input\\<6 số>\\TBKQ, ThucHien
  python Core/Tools/so_ban_hanh.py <6 số> --z             # DOCX AI trên Z (khi máy này không có Input)
  python Core/Tools/so_ban_hanh.py <file.docx> [--ban-chuan <docx>]
Tắt khóa chép Z (khẩn cấp, ghi lý do vào context): $env:LAMKQ_SO_BAN_HANH = "0".
"""
from __future__ import annotations

import argparse
import difflib
import json
import os
import re
import sys
import unicodedata

WS = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if WS not in sys.path:
    sys.path.insert(0, WS)

CODE_RE = re.compile(r"Q3\d{2}[A-D](\d{6})(?!\d)")
CACHE = os.path.join(WS, ".git", "lamkq_so_ban_hanh_cache.json")
FEAT_VER = 6
LOI, HOP_LE, CANH_BAO = "LỖI", "HỢP LỆ", "CẢNH BÁO"
SKIP_DIRS = {"_checkpoint", "_optimized", "pdf", "edoc", "photo", "photos", "0.photo", "kqtn", "claude - work",
             "layout", "_diagrams", "data"}
# Chữ "lỗi gõ" của form. Sửa chính tả so với form (feacal → faecal…) CHỈ CẢNH BÁO, không chặn chép Z: hai tiền lệ
# ngược nhau — AGENTS 8C điểm 3 (16/11/2026: sửa theo KQTN) ↔ người dùng 10/12/2026, 148162 (giữ chữ form) — chờ Minh
# chốt (E55, người dùng 11/12/2026: "chưa viết test, chờ Minh chốt"). Riêng mg/l → mg/L là quy tắc (AGENTS 8C nước
# thải điểm 2) → hợp lệ.
TYPOS = [("feacal", "faecal"), ("auresus", "aureus"), ("SWEWW", "SMEWW"), ("QCVN 6-1:2010", "QCVN 06-1:2010"),
         ("8231 B", "8321 B"), ("mg/l", "mg/L")]
RULE_FIXES = [("mg/l", "mg/L")]


def rule_equal(a: str, b: str) -> bool:
    x, y = clean(a), clean(b)
    for bad, good in RULE_FIXES:
        x, y = x.replace(bad, good), y.replace(bad, good)
    return x == y


def enabled() -> bool:
    return os.environ.get("LAMKQ_SO_BAN_HANH", "1") != "0"


# ------------------------------------------------------------------ chuẩn hóa chữ
def nfc(s: str) -> str:
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", s or "")).strip()


def fold(s: str) -> str:
    s = unicodedata.normalize("NFKD", nfc(s).replace("đ", "d").replace("Đ", "D"))
    return re.sub(r"\s+", " ", "".join(c for c in s if not unicodedata.combining(c))).lower().strip()


_MARK = re.compile(r"\s*(\(\s*\d\s*\)|[⁽][⁰¹²³⁴⁵⁶⁷⁸⁹]+[⁾]|\(\*+\)|\*+)\s*")


def clean(s: str) -> str:
    """Chữ cố định để so nguyên văn: NFC, gộp khoảng trắng, bỏ ký hiệu ghi chú (1) ⁽¹⁾ (*)."""
    return nfc(_MARK.sub(" ", nfc(s)))


_GREEK = {"α": "alpha", "β": "beta", "ꞵ": "beta", "γ": "gamma", "Α": "alpha", "Β": "beta"}


def loose(s: str) -> str:
    """So "cùng chữ": bỏ dấu câu, chỉ số trên / dưới, hoa thường; giữ α / β (phóng xạ α ≠ β)."""
    s = clean(s)
    for g, w in _GREEK.items():
        s = s.replace(g, f" {w} ")
    return re.sub(r"[^0-9a-z]+", "", fold(unicodedata.normalize("NFKC", s)))


_TONE = [("uỷ", "ủy"), ("oà", "òa"), ("oá", "óa"), ("oả", "ỏa"), ("oã", "õa"), ("oạ", "ọa"), ("uý", "úy"), ("uỳ", "ùy"),
         ("uỵ", "ụy"), ("uỹ", "ũy"), ("hoá", "hóa")]


def style_equal(a: str, b: str) -> bool:
    """Chỉ khác cách viết: chỉ số dưới / trên (BrO₃⁻ ↔ BrO3-), vị trí dấu thanh (thuỷ ↔ thủy), hoa thường."""
    def n(x):
        x = unicodedata.normalize("NFKC", clean(x)).replace("−", "-").lower()
        for u, v in _TONE:
            x = x.replace(u, v)
        return re.sub(r"\s+", "", x)
    return n(a) == n(b)


def typo_equal(a: str, b: str) -> bool:
    x, y = clean(a), clean(b)
    for bad, good in TYPOS:
        x, y = x.replace(bad, good), y.replace(bad, good)
    return x == y


# ------------------------------------------------------------------ đọc DOCX
def _qn(tag):
    from docx.oxml.ns import qn
    return qn(tag)


_SYM = {"F06D": "µ", "F0B3": "≥", "F0A3": "≤", "F0B1": "±", "F0B0": "°", "F061": "α", "F062": "β"}


def _text(el) -> str:
    """Chữ của phần tử, gồm ký tự w:sym (µ, ≥… của font Symbol — thiếu thì 'µm' thành 'm')."""
    out = []
    for x in el.iter(_qn("w:t"), _qn("w:sym")):
        if x.tag == _qn("w:sym"):
            out.append(_SYM.get((x.get(_qn("w:char")) or "").upper(), ""))
        else:
            out.append(x.text or "")
    return "".join(out)


def _cell_text(tc) -> str:
    return "\n".join(_text(p) for p in tc.findall(_qn("w:p")))


def _row_info(tr):
    tcs = tr.findall(_qn("w:tc"))
    cells, spans, vm = [], [], []
    for tc in tcs:
        pr = tc.find(_qn("w:tcPr"))
        gs = pr.find(_qn("w:gridSpan")) if pr is not None else None
        v = pr.find(_qn("w:vMerge")) if pr is not None else None
        cells.append(_cell_text(tc))
        spans.append(int(gs.get(_qn("w:val"))) if gs is not None else 1)
        vm.append(None if v is None else (v.get(_qn("w:val")) or "continue"))
    trpr = tr.find(_qn("w:trPr"))
    hdr = trpr is not None and trpr.find(_qn("w:tblHeader")) is not None
    hl = tr.find(".//" + _qn("w:highlight")) is not None
    return {"cells": cells, "spans": spans, "vm": vm, "hdr": hdr, "hl": hl}


def _sig(cells) -> str:
    out = []
    for c in cells:
        c = fold(c)
        if c and (not out or out[-1] != c):
            out.append(c)
    return " | ".join(out)


_SPECIAL = [("trung bình", ("trung binh", "average", "gia tri trung binh")), ("tổng", ("tong cong", "total", "tong:")),
            ("giới hạn", ("gioi han", "limit", "muc quy dinh", "muc gioi han", "tieu chuan"))]


def _special(cells) -> str | None:
    first = next((fold(c) for c in cells if fold(c)), "")
    for name, keys in _SPECIAL:
        if any(first.startswith(k) for k in keys):
            return name
    return None


def _table_feat(tbl) -> dict | None:
    rows = [_row_info(tr) for tr in tbl.findall(_qn("w:tr"))]
    rows = [r for r in rows if r["cells"]]
    if len(rows) < 2:
        return None
    if tbl.find(".//" + _qn("w:drawing")) is not None and sum(len(fold(c)) for r in rows for c in r["cells"]) < 200:
        return None                                       # bảng ảnh / sơ đồ
    first = fold(rows[0]["cells"][0]) if rows[0]["cells"] else ""
    if first.startswith(("- ", "ghi chu", "note")):
        return None
    alltext = fold(" ".join(c for r in rows for c in r["cells"]))
    if "don vi yeu cau" in alltext or "giay yeu cau" in alltext or "applicant" in alltext:
        return None                                       # Table 0 (bìa)
    grid = [int(g.get(_qn("w:w")) or 0) for g in tbl.iter(_qn("w:gridCol"))]
    nlead = 0
    while nlead < len(rows) and rows[nlead]["hdr"]:
        nlead += 1
    nlead = nlead or 1
    if nlead == 1 and len(rows) > 2 and any(v == "restart" for v in rows[0]["vm"]) and not _special(rows[1]["cells"]) \
            and not re.fullmatch(r"\d+", nfc(rows[1]["cells"][0])):
        nlead = 2                                         # tiêu đề 2 hàng (ô gộp dọc)
    head = rows[:nlead]
    hsig = {_sig(r["cells"]) for r in head}
    repeat = sum(1 for r in rows[nlead:] if r["hdr"] or _sig(r["cells"]) in hsig)
    hcells = [clean(c) for r in head for c in r["cells"]]
    hfold = [fold(c) for c in hcells]
    stt = bool(hfold) and hfold[0] in ("stt", "tt", "no.", "no")
    lim_col = next((i for i, h in enumerate(fold(c) for c in head[-1]["cells"])
                    if re.search(r"gioi han|muc quy dinh|quy chuan|qcvn|limit|tieu chuan|muc|nguong", h)), None)
    if lim_col is None:
        lim_col = next((i for i, h in enumerate(fold(c) for c in head[0]["cells"])
                        if re.search(r"gioi han|muc quy dinh|quy chuan|qcvn|limit|nguong", h)), None)
    res_col = next((i for i, h in enumerate(fold(c) for c in head[0]["cells"]) if "ket qua" in h or "result" in h), None)
    h0 = [fold(c) for c in head[0]["cells"]]
    # bảng không có cột STT mà có cột tên chỉ tiêu (vd form nước uống Jabil: Vị trí | Tên chỉ tiêu | Đơn vị …)
    name_col = 1 if stt else next((i for i, h in enumerate(h0) if re.search(r"chi tieu|thong so|parameter", h)), None)
    unit_col = next((i for i, h in enumerate(h0) if h.startswith(("don vi", "unit"))), None)
    if stt and unit_col != 2:
        unit_col = None                                   # bảng tủ: STT | Chỉ tiêu | Kết quả đo (không có cột đơn vị)
    named = stt or (name_col is not None and unit_col is not None)
    specials, data, results = [], [], []
    prev_lim = None
    for r in rows[nlead:]:
        if r["hdr"] or _sig(r["cells"]) in hsig:
            continue
        sp = _special(r["cells"])
        if sp:
            specials.append(sp)
            continue
        cells = r["cells"]
        lim = None
        if lim_col is not None and lim_col < len(cells):
            lim = clean(cells[lim_col])
            if not lim and r["vm"][lim_col] == "continue":
                lim = prev_lim                            # ô mức gộp dọc: lấy chữ của ô đầu nhóm
            prev_lim = lim
        if stt and len(cells) >= 3 and re.fullmatch(r"\d+", nfc(cells[0])):
            data.append({"stt": int(nfc(cells[0])), "name": clean(cells[1].split("\n")[0]) if cells[1] else "",
                         "unit": clean(cells[2]) if unit_col == 2 else "",
                         "limit": lim if lim_col is not None and lim_col >= 3 else None,
                         "hl": r["hl"]})
        elif not stt and named and len(cells) == len(h0) and max(name_col, unit_col) < len(cells) \
                and nfc(cells[name_col]):
            data.append({"stt": None, "name": clean(cells[name_col].split("\n")[0]), "unit": clean(cells[unit_col]),
                         "limit": lim if lim_col is not None and lim_col > unit_col else None,
                         "hl": r["hl"]})
        if res_col is not None and res_col < len(cells):
            results.append(nfc(cells[res_col]))
        elif not stt:
            results += [nfc(c) for c in cells[1:]]
    return {"ncols": len(grid) or max(sum(r["spans"]) for r in rows),
            "widths": [round(w / sum(grid), 3) for w in grid] if grid and sum(grid) else [],
            "header": [c for c in hcells if c], "nlead": nlead, "repeat": repeat, "stt": stt, "named": named,
            "specials": sorted(set(specials)), "ketluan": any("ket luan" in h or "danh gia" in h for h in hfold),
            "vmerge": sum(1 for r in rows for v in r["vm"] if v == "restart"),
            "gspan": sum(1 for r in rows for s in r["spans"] if s > 1),
            "data": data, "results": results, "nrows": len(rows)}


def _note_lines(doc) -> list[str]:
    out = []
    for tbl in doc.element.body.iter(_qn("w:tbl")):
        trs = tbl.findall(_qn("w:tr"))
        if not trs:
            continue
        if not fold(_text(trs[0])).startswith(("ghi chu", "note")):
            continue
        for tr in trs:
            s = clean(" ".join(_cell_text(tc) for tc in tr.findall(_qn("w:tc"))))
            s = re.sub(r"^(Ghi chú|Note)\s*:?\s*", "", s)
            s = re.sub(r"^[●•\-]\s*", "", s)
            if len(s) > 8:
                out.append(s)
    return out


def _header_codes(doc) -> list[str]:
    out = []
    for s in doc.sections:
        for part in (s.header, s.first_page_header):
            try:
                el = part._element
            except Exception:  # noqa: BLE001
                continue
            out += [m.group(0) for m in re.finditer(r"Q3\d{2}[A-D]\d{6}(?:/[0-9A-Z]+)*", _text(el))]
    return out


def doc_features(path: str) -> dict:
    from docx import Document
    doc = Document(path)
    body = doc.element.body
    tables = [f for f in (_table_feat(t) for t in body.iter(_qn("w:tbl"))) if f]   # gồm bảng lồng trong ô
    text = nfc(_text(body))
    return {"v": FEAT_VER, "tables": tables, "notes": _note_lines(doc), "header_codes": sorted(set(_header_codes(doc))),
            "codes": sorted(set(m.group(1) for m in CODE_RE.finditer(text))),
            "dong_nai": [m.group(0) for m in re.finditer(r"[Tt]ỉnh Đồng Nai|Dong Nai [Pp]rovince", text)],
            "names": sorted({loose(d["name"]) for t in tables for d in t["data"] if d["name"]})}


_cache: dict | None = None


def features(path: str) -> dict:
    global _cache
    if _cache is None:
        try:
            with open(CACHE, encoding="utf-8") as fh:
                _cache = json.load(fh)
        except (OSError, ValueError):
            _cache = {}
    st = os.stat(path)
    key = os.path.abspath(path)
    hit = _cache.get(key)
    if hit and hit.get("size") == st.st_size and hit.get("mtime") == int(st.st_mtime) and hit["f"].get("v") == FEAT_VER:
        return hit["f"]
    f = doc_features(path)
    _cache[key] = {"size": st.st_size, "mtime": int(st.st_mtime), "f": f}
    try:
        tmp = CACHE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(_cache, fh, ensure_ascii=False)
        os.replace(tmp, CACHE)
    except OSError:
        pass
    return f


# ------------------------------------------------------------------ tìm bản chuẩn
def is_vn_tbkq(path: str) -> bool:
    n = fold(os.path.basename(path))
    if not n.endswith(".docx") or n.startswith("~$"):
        return False
    if re.search(r"tbkq\s*-\s*en\b|\ben\s*-\s*|-\s*e\.docx$|/e\b|english|tieng anh", n):
        return False
    return "tbkq" in n or "ket qua" in n or "chung thu" in n


def _walk_docx(root: str, depth: int = 3):
    root = os.path.abspath(root)
    base = root.count(os.sep)
    for dp, dns, fns in os.walk(root):
        dns[:] = [d for d in dns if fold(d) not in SKIP_DIRS and not d.startswith(".")]
        if dp.count(os.sep) - base >= depth:
            dns[:] = []
        for fn in fns:
            p = os.path.join(dp, fn)
            if is_vn_tbkq(p):
                yield p


def _z():
    """Hàm thư mục Z (z_all_folders, z_sub) — lấy từ z_folders, không import ai_files
    (ai_files.cmd_copy gọi gate() của file này → tránh vòng import ai_files ↔ so_ban_hanh, 19/12/2026)."""
    try:
        from Core.Tools import z_folders as zf
    except ImportError:
        import z_folders as zf  # type: ignore
    return zf


def z_folder(code: str) -> str | None:
    af = _z()
    hits = [p for p in af.z_all_folders() if code in os.path.basename(p) and not re.search(r" \(\d+\)$", p)]
    return hits[0] if len(hits) == 1 else None


def _series_key(name: str) -> str:
    n = fold(CODE_RE.sub("", name))
    n = re.sub(r"\b(thang|dot|quy|t)\s*\d+\b|\d{1,2}[./-]\d{1,2}([./-]\d{2,4})?|\b20\d\d\b|full.*$", " ", n)
    return re.sub(r"[^0-9a-z]+", " ", n).strip()


def _customer_key(name: str) -> str:
    parts = [p for p in re.split(r"\s+-\s+|\s*-\s*(?=[A-ZĐ])", CODE_RE.sub("", name).strip(" -")) if p.strip()]
    return re.sub(r"[^0-9a-z]+", " ", fold(parts[0] if parts else name)).strip()


def _type_words(name: str) -> set[str]:
    words = set(re.sub(r"[^0-9a-z]+", " ", fold(name)).split())
    keys = {"nuoc", "thai", "uong", "sinh", "hoat", "ngam", "duoi", "mat", "khi", "nen", "swab", "vskk", "bsc", "tu",
            "phong", "sach", "nito", "nsh", "nu", "nt", "edi", "ro", "laf", "hut", "pmv", "bui"}
    return words & keys


def own_outputs(code: str) -> set[str]:
    inp = os.path.join(WS, "Input", code)
    out = set()
    for sub in ("TBKQ", "ThucHien"):
        for dp, _, fns in os.walk(os.path.join(inp, sub)):
            out |= {fold(f).replace(".r.docx", ".docx") for f in fns if f.lower().endswith(".docx")}
    return out


def context_directives(code: str) -> tuple[list[str], str | None]:
    """Dòng `[so-ban-hanh] chấp nhận: …` / `[so-ban-hanh] bản chuẩn: …` trong context hồ sơ (Z)."""
    acc, base = [], None
    try:
        from Core.Tools import context as ctx
        path = None
        for cand in (getattr(ctx, "dossier_path", None),):
            if callable(cand):
                try:
                    path = cand(code)
                    break
                except Exception:  # noqa: BLE001
                    pass
        if not path:
            z = z_folder(code)
            path = os.path.join(z, "Claude - Work", f"{code}.md") if z else None
        if path and os.path.exists(path):
            for line in open(path, encoding="utf-8", errors="ignore"):
                m = re.search(r"\[so-ban-hanh\]\s*(chấp nhận|bản chuẩn)\s*:\s*(.+?)\s*\|?\s*$", line)
                if m and m.group(1) == "chấp nhận":
                    acc.append(m.group(2).strip())
                elif m:
                    base = m.group(2).strip().strip("`")
    except Exception:  # noqa: BLE001
        pass
    return acc, base


def candidates(code: str, exclude: set[str]) -> list[tuple[int, str, str]]:
    """[(mức ưu tiên 1|2|3, đường dẫn, mô tả)]."""
    out: list[tuple[int, str, str]] = []
    seen = set()

    def add(prio, p, why):
        k = os.path.abspath(p).lower()
        if k in seen or fold(os.path.basename(p)).replace(".r.docx", ".docx") in exclude:
            return
        seen.add(k)
        out.append((prio, p, why))

    z = z_folder(code)
    inp = os.path.join(WS, "Input", code)
    if z:
        for p in _walk_docx(z, 3):
            rel = os.path.relpath(p, z)
            other = [m.group(1) for m in CODE_RE.finditer(rel) if m.group(1) != code]
            if os.path.basename(p).startswith("3.") or other or "form" in fold(rel):
                add(3, p, "form GĐV trong thư mục hồ sơ")
            else:
                add(1, p, "đợt trước cùng hồ sơ")
        name = os.path.basename(z)
        sk, ck, tw = _series_key(name), _customer_key(name), _type_words(name)
        same_series, same_cust = [], []
        for f in _z().z_all_folders():
            n = os.path.basename(f)
            m = CODE_RE.search(n)
            if not m or m.group(1) == code or int(m.group(1)) > int(code) or re.search(r" \(\d+\)$", n):
                continue
            if _series_key(n) == sk:
                same_series.append((int(m.group(1)), f))
            elif ck and _customer_key(n) == ck and (not tw or _type_words(n) & tw):
                same_cust.append((int(m.group(1)), f))
        for _, f in sorted(same_series, reverse=True)[:2]:
            for p in _walk_docx(f, 3):
                add(1, p, f"tháng / đợt trước: {os.path.basename(f)}")
        for _, f in sorted(same_cust, reverse=True)[:2]:
            for p in _walk_docx(f, 3):
                add(2, p, f"cùng khách, cùng loại: {os.path.basename(f)}")
    for sub in ("_form", ""):
        d = os.path.join(inp, sub) if sub else inp
        if not os.path.isdir(d):
            continue
        for p in (_walk_docx(d, 3) if sub else (os.path.join(d, f) for f in os.listdir(d))):
            if is_vn_tbkq(p) and (sub or os.path.basename(p).startswith("3.")):
                add(3, p, "form GĐV (Input)")
    return out


_KINDS = ["tu cay", "bsc", "fumehood", "laf", "nuoc uong", "nuoc thai", "sinh hoat", "nuoc mat", "duoi dat", "khi nen",
          "phong sach", "vi sinh"]


def _file_kind(path: str) -> str | None:
    n = fold(os.path.basename(path))
    return next((k for k in _KINDS if k in n), None)


def similarity(a: dict, b: dict) -> float:
    na, nb = set(a["names"]), set(b["names"])
    if na or nb:
        return len(na & nb) / max(1, len(na | nb))
    ha = {loose(" ".join(t["header"])) for t in a["tables"]}
    hb = {loose(" ".join(t["header"])) for t in b["tables"]}
    return len(ha & hb) / max(1, len(ha | hb))


def pick_base(path: str, code: str, cands, forced: str | None = None):
    fa = features(path)
    if forced and os.path.exists(forced):
        return (0, forced, "chỉ định trong context", similarity(fa, features(forced)))
    for prio in (1, 2, 3):
        best = None
        for p_, p, why in cands:
            if p_ != prio or os.path.abspath(p) == os.path.abspath(path):
                continue
            ka, kb = _file_kind(path), _file_kind(p)
            if ka and kb and ka != kb:
                continue                                  # khác loại đối tượng (BSC ↔ tủ cấy, nước uống ↔ nước thải)
            try:
                s = similarity(fa, features(p))
            except Exception:  # noqa: BLE001
                continue
            if s >= 0.5 and (best is None or s > best[3]):
                best = (prio, p, why, s)
        if best:
            return best
    return None


# ------------------------------------------------------------------ so sánh
def _pair(ta: list[dict], tb: list[dict]):
    used, pairs = set(), []
    for a in ta:
        best, bs = None, 0.0
        for j, b in enumerate(tb):
            if j in used:
                continue
            s = difflib.SequenceMatcher(None, loose(" ".join(a["header"])), loose(" ".join(b["header"]))).ratio()
            if a.get("named") and b.get("named"):
                na, nb = {loose(d["name"]) for d in a["data"]}, {loose(d["name"]) for d in b["data"]}
                s = max(s, len(na & nb) / max(1, len(na | nb)))
            if s > bs:
                best, bs = j, s
        if best is not None and bs >= 0.6:
            used.add(best)
            pairs.append((a, tb[best]))
    # lượt 2: bảng dựng theo khuôn khác bản chuẩn (vd 120423 đợt 7 dùng khuôn vi sinh chung) — ghép theo từ khóa tiêu đề
    paired = {id(x) for x, _ in pairs}
    for a in ta:
        if id(a) in paired:
            continue
        wa = set(re.findall(r"[a-z]{3,}", fold(" ".join(a["header"]))))
        best, bs = None, 0.0
        for j, b in enumerate(tb):
            if j in used:
                continue
            wb = set(re.findall(r"[a-z]{3,}", fold(" ".join(b["header"]))))
            s = len(wa & wb) / max(1, len(wa | wb))
            if s > bs:
                best, bs = j, s
        if best is not None and bs >= 0.25:
            used.add(best)
            pairs.append((a, tb[best]))
    return pairs


def _lcs_ok(seq_a: list[str], seq_b: list[str]) -> bool:
    common_a = [x for x in seq_a if x in seq_b]
    common_b = [x for x in seq_b if x in seq_a]
    return common_a == common_b


def _sample_code_cols(ha: list[str], hb: list[str]) -> bool:
    """Chỉ khác ở các ô ký hiệu mẫu (sau cột 'Phương pháp' của bảng kết quả nhiều mẫu — N1 | N2 ↔ 'Trạm 14 - M1' của
    form, 160955): ký hiệu mẫu theo BBLM từng hồ sơ, không phải chữ cố định của form."""
    if len(ha) != len(hb) or not any("Kết quả" in clean(y) for y in hb):
        return False
    pm = [i for i, y in enumerate(hb) if clean(y).startswith("Phương pháp")]
    if not pm:
        return False
    diff = [i for i, (x, y) in enumerate(zip(ha, hb)) if x != y]
    return bool(diff) and all(i > pm[-1] and len(clean(ha[i])) <= 30 and re.search(r"\d", ha[i]) for i in diff)


def compare(fa: dict, fb: dict, code: str, base_code: str | None = None, pool: set | None = None) -> list[tuple[str, str]]:
    out: list[tuple[str, str]] = []
    for ti, (a, b) in enumerate(_pair(fa["tables"], fb["tables"]), 1):
        lab = f"bảng '{' | '.join(b['header'][:3])[:60]}'"
        if a["ncols"] != b["ncols"]:
            out.append((LOI, f"{lab}: số cột {a['ncols']} ≠ bản chuẩn {b['ncols']}"))
        elif a["widths"] and b["widths"] and max(abs(x - y) for x, y in zip(a["widths"], b["widths"])) > 0.10:
            out.append((CANH_BAO, f"{lab}: độ rộng cột khác bản chuẩn (lệch > 10 % bề ngang)"))
        if a["header"] != b["header"]:
            if [clean(x) for x in a["header"]] and all(rule_equal(x, y) for x, y in zip(a["header"], b["header"])) \
                    and len(a["header"]) == len(b["header"]):
                out.append((HOP_LE, f"{lab}: tiêu đề cột đổi mg/l → mg/L (AGENTS 8C nước thải điểm 2)"))
            elif _sample_code_cols(a["header"], b["header"]):
                out.append((HOP_LE, f"{lab}: tiêu đề cột ký hiệu mẫu theo BBLM của hồ sơ này, không giữ ký hiệu "
                                    "mẫu của form (AGENTS 13)"))
            elif all(typo_equal(x, y) for x, y in zip(a["header"], b["header"])) and len(a["header"]) == len(b["header"]):
                out.append((CANH_BAO, f"{lab}: tiêu đề cột sửa chính tả của form — chờ Minh chốt giữ chữ form hay "
                                      "sửa (E55)"))
            else:
                diff = [f"'{x}' ≠ '{y}'" for x, y in zip(a["header"], b["header"]) if x != y][:3]
                if len(a["header"]) != len(b["header"]):
                    diff.append(f"{len(a['header'])} ô ≠ {len(b['header'])} ô")
                out.append((LOI, f"{lab}: tiêu đề cột khác nguyên văn: {'; '.join(diff)}"))
        if a["repeat"] < b["repeat"]:
            out.append((LOI, f"{lab}: thiếu hàng tiêu đề lặp ({a['repeat']} / bản chuẩn {b['repeat']})"))
        for sp in b["specials"]:
            if sp not in a["specials"]:
                out.append((LOI, f"{lab}: thiếu dòng '{sp}' (bản chuẩn có)"))
        if b["ketluan"] and not a["ketluan"]:
            out.append((LOI, f"{lab}: thiếu cột Kết luận / Đánh giá"))
        if a["vmerge"] != b["vmerge"] or a["gspan"] != b["gspan"]:
            out.append((CANH_BAO, f"{lab}: số ô gộp khác (dọc {a['vmerge']}/{b['vmerge']}, ngang {a['gspan']}/{b['gspan']})"))
        if a.get("named") and b.get("named"):
            out += _compare_rows(lab, a, b, pool or set())
        out += _notation(lab, a, b)
    # ghi chú
    for line in fb["notes"]:
        best = max((difflib.SequenceMatcher(None, loose(line), loose(x)).ratio() for x in fa["notes"]), default=0)
        if best < 0.6:
            out.append((CANH_BAO, f"ghi chú bản chuẩn không có trong bản dựng: '{line[:80]}'"))
        elif best < 0.97 and not any(typo_equal(line, x) for x in fa["notes"]):
            out.append((CANH_BAO, f"ghi chú khác chữ bản chuẩn: '{line[:80]}'"))
    out += doc_rules(fa, code, base_code)
    return out


def _compare_rows(lab, a, b, pool: set) -> list[tuple[str, str]]:
    out = []
    stts = [d["stt"] for d in a["data"] if d["stt"] is not None]
    if stts and stts != list(range(stts[0], stts[0] + len(stts))):
        out.append((LOI, f"{lab}: STT không liên tục ({', '.join(map(str, stts[:12]))}…)"))
    bmap = {loose(d["name"]): d for d in b["data"]}
    bnames = [loose(d["name"]) for d in b["data"]]
    anames = []
    for d in a["data"]:
        k = loose(d["name"])
        bd = bmap.get(k)
        if bd is None:
            tk = next((x for x in bmap if typo_equal(d["name"], bmap[x]["name"])
                       or loose(d["name"].replace("faecal", "feacal")) == x), None)
            if tk:
                out.append((CANH_BAO, f"{lab}: tên chỉ tiêu sửa chính tả của form '{bmap[tk]['name']}' → "
                                      f"'{d['name']}' — chờ Minh chốt giữ chữ form hay sửa (E55)"))
                bd, k = bmap[tk], tk
                anames.append(k)
                continue
        if bd is None:
            if d["hl"]:
                out.append((HOP_LE, f"{lab}: thêm hàng '{d['name']}' tô vàng chờ duyệt (AGENTS 13)"))
            elif k in pool:
                out.append((HOP_LE, f"{lab}: thêm hàng '{d['name']}' lấy từ form / chứng thư khác cùng khách "
                                    "(AGENTS 13, form thiếu chỉ tiêu — 11/12/2026)"))
            else:
                out.append((LOI, f"{lab}: tên chỉ tiêu '{d['name']}' không có trong bản chuẩn (đổi tên / thêm hàng không lý do)"))
            continue
        anames.append(k)
        if d["name"] != bd["name"] and style_equal(d["name"], bd["name"]):
            out.append((CANH_BAO, f"{lab}: tên chỉ tiêu khác cách viết ký hiệu: '{d['name']}' / '{bd['name']}'"))
        elif d["name"] != bd["name"] and not typo_equal(d["name"], bd["name"]):
            out.append((LOI, f"{lab}: tên chỉ tiêu khác nguyên văn: '{d['name']}' ≠ '{bd['name']}'"))
        if loose(d["unit"]) != loose(bd["unit"]):
            out.append((LOI, f"{lab}: '{bd['name']}' đơn vị '{d['unit']}' ≠ bản chuẩn '{bd['unit']}'"))
        elif d["unit"] != bd["unit"] and not typo_equal(d["unit"], bd["unit"]):
            out.append((CANH_BAO, f"{lab}: '{bd['name']}' đơn vị khác cách viết '{d['unit']}' / '{bd['unit']}'"))
        bl, al = (bd["limit"] or "").strip(), (d["limit"] or "").strip()
        if bl and bl not in ("-", "–") and (not al or al in ("-", "–")):
            out.append((LOI, f"{lab}: '{bd['name']}' mất giới hạn (bản chuẩn '{bl}', bản dựng '{al or 'trống'}')"))
        elif bl and al and loose(bl) != loose(al):
            out.append((CANH_BAO, f"{lab}: '{bd['name']}' giới hạn '{al}' ≠ bản chuẩn '{bl}' (chuyên môn — soát)"))
    if not _lcs_ok(anames, bnames):
        out.append((LOI, f"{lab}: thứ tự chỉ tiêu khác bản chuẩn"))
    missing = [d["name"] for d in b["data"] if loose(d["name"]) not in anames]
    if missing and _lcs_ok(anames, bnames) and not any(m[0] == LOI and "STT" in m[1] for m in out):
        out.append((HOP_LE, f"{lab}: bỏ {len(missing)} dòng không yêu cầu, STT đánh lại (YCTN — AGENTS 13): "
                            + ", ".join(missing[:6]) + ("…" if len(missing) > 6 else "")))
    return out


def _notation(lab, a, b) -> list[tuple[str, str]]:
    out = []
    kph_a = [x for x in a["results"] if re.search(r"\bKPH\b", x)]
    kph_b = [x for x in b["results"] if re.search(r"\bKPH\b", x)]
    nosp = [x for x in a["results"] if re.match(r"^<\d", x)]
    if kph_a:
        out.append((LOI, f"{lab}: kết quả ghi 'KPH' — phải ghi '< giới hạn phát hiện' (AGENTS 13)"))
    elif kph_b and any(x.startswith("<") for x in a["results"]):
        out.append((HOP_LE, f"{lab}: bản chuẩn ghi KPH, bản dựng ghi '< LOD' (AGENTS 13, 20/11/2026)"))
    if nosp:
        out.append((LOI, f"{lab}: dưới giới hạn viết liền '{nosp[0]}' — viết '< n' có dấu cách như bản chuẩn"))
    return out


def doc_rules(fa: dict, code: str, base_code: str | None = None) -> list[tuple[str, str]]:
    """Quy tắc không cần bản chuẩn: tên hành chính, số chứng thư."""
    out = []
    if fa["dong_nai"]:
        out.append((LOI, f"tên hành chính cũ '{fa['dong_nai'][0]}' — từ 30/4/2026 ghi 'Thành phố Đồng Nai' / 'Dong Nai City'"))
    hc = [c for c in fa["header_codes"] if CODE_RE.search(c)]
    bad = [c for c in hc if CODE_RE.search(c).group(1) != code]
    if bad:
        out.append((LOI, f"số chứng thư ở header '{bad[0]}' không phải mã hồ sơ {code}"))
    if base_code and base_code != code and base_code in fa["codes"]:
        out.append((LOI, f"còn sót mã hồ sơ của bản chuẩn {base_code} trong chứng thư"))
    return out


# ------------------------------------------------------------------ BCKQ: dòng KQTN gộp
_KQ_LINE = re.compile(r"xem tại phiếu KQTN số\s+(.+?)(?:\s+ngày|[;.]?\s*$)")


def bckq_kqtn_issues(lines: list[str]) -> list[tuple[str, str]]:
    """Dòng KQTN mỗi mẫu một phiếu liền số mà không gộp "…01 đến …n" (người dùng 11/12/2026)."""
    seq = []
    for ln in lines:
        if not re.search(r"KQTN", ln) or re.search(r"kiểm soát chất lượng|\bQC\b|[Bb]lank", ln):
            seq.append(None)
            continue
        m = _KQ_LINE.search(ln)
        if not m or re.search(r"đến|,|–", m.group(1)):
            seq.append(None)
            continue
        m2 = re.fullmatch(r"([A-Z]+\d+)\.(\d+)", m.group(1).strip())
        # Phiếu khác ngày thì phải tách dòng (AGENTS mục 7) — ngày là một phần của khóa so.
        nd = re.search(r"ngày\s+(\d{1,2}/\d{1,2}/\d{4}|…+)", ln[m.end(1):])
        seq.append((m2.group(1), int(m2.group(2)), nd.group(1) if nd else None) if m2 else None)
    run = 1
    for x, y in zip(seq, seq[1:]):
        if x and y and x[0] == y[0] and y[1] == x[1] + 1 and x[2] == y[2]:
            run += 1
            if run >= 2:
                return [(LOI, f"BCKQ: dòng KQTN chưa gộp — {x[0]}.{x[1]:02d} và {y[0]}.{y[1]:02d} mỗi mẫu một dòng; "
                              f"ghi gộp '…{x[1]:02d} đến …n' (kqtn_ref, người dùng 11/12/2026)")]
        else:
            run = 1
    return []


def check_bckq_file(path: str, code: str) -> list[tuple[str, str]]:
    from docx import Document
    doc = Document(path)
    lines = [nfc(p.text) for p in doc.paragraphs]
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                lines += [nfc(p.text) for p in c.paragraphs]
    out = bckq_kqtn_issues(lines)
    text = " ".join(lines)
    if re.search(r"[Tt]ỉnh Đồng Nai", text):
        out.append((LOI, "BCKQ: tên hành chính cũ 'tỉnh Đồng Nai' — từ 30/4/2026 ghi 'Thành phố Đồng Nai'"))
    return out


# ------------------------------------------------------------------ chạy cho một hồ sơ / một file
def code_of(path: str) -> str | None:
    for part in reversed(os.path.abspath(path).split(os.sep)):
        m = re.fullmatch(r"(\d{6})", part) or CODE_RE.search(part)
        if m:
            return m.group(1)
    return None


def apply_accept(findings, accept: list[str]):
    out = []
    for lvl, msg in findings:
        if lvl == LOI and any(a and a in msg for a in accept):
            out.append((HOP_LE, msg + " — người dùng chấp nhận (context)"))
        else:
            out.append((lvl, msg))
    return out


def check_file(path: str, code: str | None = None, cands=None, accept=None, forced=None) -> dict:
    code = code or code_of(path) or ""
    if accept is None:
        accept, forced2 = context_directives(code) if code else ([], None)
        forced = forced or forced2
    name = fold(os.path.basename(path))
    if "bckq" in name:
        return {"file": path, "base": None, "findings": apply_accept(check_bckq_file(path, code), accept)}
    fa = features(path)
    if cands is None:
        cands = candidates(code, own_outputs(code) | {fold(os.path.basename(path)).replace(".r.docx", ".docx")}) if code else []
    base = pick_base(path, code, cands, forced)
    if not base:
        return {"file": path, "base": None, "findings": apply_accept(doc_rules(fa, code), accept)}
    fb = features(base[1])
    bcodes = [c for c in fb["codes"] if c != code]
    pool = set()
    for _, p, _ in cands or []:
        try:
            pool |= set(features(p)["names"])
        except Exception:  # noqa: BLE001
            pass
    findings = compare(fa, fb, code, bcodes[0] if len(bcodes) == 1 else None, pool)
    return {"file": path, "base": base, "findings": apply_accept(findings, accept)}


def dossier_files(code: str, on_z: bool = False) -> list[str]:
    if on_z:
        z = z_folder(code)
        if not z:
            return []
        af = _z()
        out = []
        for sub in ("TBKQ", "ThucHien"):
            d = af.z_sub(z, sub)
            if d and not os.path.isabs(d):
                d = os.path.join(z, d)                    # z_sub trả tên thư mục con
            if d and os.path.isdir(d):
                out += [os.path.join(d, f) for f in sorted(os.listdir(d))
                        if (is_vn_tbkq(os.path.join(d, f)) or "bckq" in fold(f)) and f.lower().endswith(".docx")
                        and not f.startswith("~$") and code in f]
        if not out:                                       # hồ sơ chia đợt (120423 "Đợt n") / thư mục tên lạ
            out = [p for p in _walk_docx(z, 3)
                   if code in os.path.basename(p) and (is_vn_tbkq(p) or "bckq" in fold(os.path.basename(p)))]
        return out
    inp = os.path.join(WS, "Input", code)
    out = []
    for sub in ("TBKQ", "ThucHien"):
        d = os.path.join(inp, sub)
        if os.path.isdir(d):
            out += [os.path.join(d, f) for f in sorted(os.listdir(d))
                    if f.lower().endswith(".docx") and not f.startswith("~$")
                    and (is_vn_tbkq(os.path.join(d, f)) or "bckq" in fold(f))]
    return out


def check_dossier(code: str, on_z: bool = False, forced: str | None = None) -> list[dict]:
    files = dossier_files(code, on_z)
    accept, forced2 = context_directives(code)
    forced = forced or forced2
    own = own_outputs(code) | {fold(os.path.basename(f)).replace(".r.docx", ".docx") for f in files}
    cands = candidates(code, own) if any("bckq" not in fold(os.path.basename(f)) for f in files) else []
    return [check_file(f, code, cands, accept, forced) for f in files]


def gate(code: str) -> tuple[bool, list[str]]:
    """Cho ai_files chep: (chặn?, dòng báo). Chặn khi còn LỖI không có lý do."""
    if not enabled():
        return False, ["[so-ban-hanh] tắt (LAMKQ_SO_BAN_HANH=0)"]
    try:
        res = check_dossier(code)
    except Exception as e:  # noqa: BLE001
        return False, [f"[so-ban-hanh] bỏ qua — {type(e).__name__}: {e}"]
    lines, block = [], False
    for r in res:
        errs = [m for lvl, m in r["findings"] if lvl == LOI]
        ok = [m for lvl, m in r["findings"] if lvl == HOP_LE]
        b = f"bản chuẩn: {os.path.basename(r['base'][1])} ({r['base'][2]})" if r["base"] else "không có bản chuẩn"
        if errs:
            block = True
            lines.append(f"  [SO BẢN BAN HÀNH — CHẶN] {os.path.basename(r['file'])} — {b}")
            lines += [f"      - {m}" for m in errs]
        if ok:
            lines.append(f"  [so-ban-hanh] {os.path.basename(r['file'])}: {len(ok)} khác biệt hợp lệ — {ok[0][:100]}")
    if block:
        lines.append("  → sửa cho khớp bản chuẩn, hoặc người dùng chấp nhận: thêm dòng "
                     "`[so-ban-hanh] chấp nhận: <chuỗi>` vào context hồ sơ (AGENTS mục 4).")
    return block, lines


def qa_issues(docx_path: str) -> tuple[list[str], list[str]]:
    """Cho qa_check final-check: (lỗi, cảnh báo)."""
    if not enabled():
        return [], []
    n = fold(os.path.basename(docx_path))
    if not (is_vn_tbkq(docx_path) or "bckq" in n) or "tem tu" in n:
        return [], []
    r = check_file(docx_path)
    iss = [f"[So Ban Hanh] {m}" for lvl, m in r["findings"] if lvl == LOI]
    warn = [f"[So Ban Hanh Check] {m}" for lvl, m in r["findings"] if lvl == CANH_BAO]
    if r["base"] is None and "bckq" not in fold(os.path.basename(docx_path)):
        warn.append("[So Ban Hanh Check] không tìm được bản chuẩn (đợt trước / cùng khách / form) — soát tay")
    return iss, warn


def _print(res: list[dict], full: bool) -> int:
    nerr = 0
    for r in res:
        b = r["base"]
        bt = f"{b[1]} — mức {b[0]} ({b[2]}, giống {b[3]:.0%})" if b else "(không có bản chuẩn)"
        print(f"=== {os.path.basename(r['file'])}\n    bản chuẩn: {bt}")
        for lvl, m in r["findings"]:
            if lvl == CANH_BAO and not full:
                continue
            print(f"    [{lvl}] {m}")
            nerr += lvl == LOI
    return nerr


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("targets", nargs="+", help="6 số hồ sơ hoặc file .docx")
    ap.add_argument("--z", action="store_true", help="so DOCX AI trên Z (thay vì Input)")
    ap.add_argument("--ban-chuan", help="chỉ định bản chuẩn")
    ap.add_argument("--day-du", action="store_true", help="in cả CẢNH BÁO")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)
    allres = []
    for t in a.targets:
        if t.lower().endswith(".docx"):
            allres.append(check_file(t, forced=a.ban_chuan))
        else:
            allres += check_dossier(t.strip()[-6:], a.z, a.ban_chuan)
    if a.json:
        print(json.dumps([{"file": r["file"], "base": r["base"], "findings": r["findings"]} for r in allres],
                         ensure_ascii=False, indent=1))
        return 0
    return 1 if _print(allres, a.day_du) else 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
