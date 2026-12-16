# -*- coding: utf-8 -*-
r"""
Điền bảng KẾT QUẢ theo FORM người dùng vào TBKQ do `build_<6 số>.py` (nuoc_common) dựng — dùng chung.

Quy tắc (AGENTS mục 13, người dùng chốt 27/11/2026): có form `3. TBKQ - *.docx` ở gốc thư mục hồ sơ thì làm theo form:
bảng kết quả theo form (nhóm, tên, đơn vị, mức, thứ tự), Table 0 / bảng vị trí / ảnh / Đánh giá của bản dựng; chỉ điền Kết quả
+ Phương pháp theo KQTN (lấy từ bảng kết quả bản dựng — đã xử lý KPH "< LOD", LOQ). Chỉ tiêu form có mà KQTN không có -> bỏ
dòng (AGENTS 13); KQTN có mà form không có -> thêm dòng cuối, tô vàng (người dùng 26/11/2026). Đơn vị form mg/L mà KQTN µg/L
-> đổi ÷ 1000. Phương pháp: giữ khung ô gộp của form, sửa chữ khi KQTN khác.

Dùng:  from fill_form_ketqua import apply_form;  apply_form(tbkq_path, form_path)
"""
import copy
import os
import re
import sys
import unicodedata
from decimal import Decimal

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                                   # noqa: E402
from fill_form_nuoc import set_text, N                         # noqa: E402
from form_144954 import para_set, hl                           # noqa: E402

# (chữ trong tên form, chữ trong tên bản dựng) — xét theo thứ tự; "=" ở cột 1: tên form khớp đúng; "^": tên form bắt đầu
KEYMAP = [("=ph", "=ph"), ("clor (cl", "tổng clo"), ("nhiệt độ", "nhiệt độ"), ("clo dư tự do", "clo dư tự do"), ("clo dư", "clo dư"),
          ("oxy hòa tan", "oxy hòa tan"), ("màu", "màu"), ("độ đục", "đục"), ("mùi", "mùi"),
          ("photpho hữu cơ", "phospho hữu cơ"), ("phốt pho hữu cơ", "phospho hữu cơ"), ("lân hữu cơ", "phospho hữu cơ"),
          ("clo hữu cơ", "chlor hữu cơ"), ("poly chlorinated", "biphenyl"), ("pcb", "biphenyl"),
          ("asen", "asen"), ("arsenic", "asen"), ("permanganat", "permanganat"), ("amoni", "amoni"),
          ("coliform", "coliform"), ("escherichia", "escherichia"), ("sinh hoá", "bod"), ("sinh hóa", "bod"),
          ("oxy hóa học", "cod"), ("cacbon hữu cơ", "carbon hữu cơ"), ("lơ lửng", "lơ lửng"), ("thủy ngân", "thủy ngân"),
          ("^chì", "chì"), ("cadimi", "cadmi"), ("cadmi", "cadmi"), ("xyanua", "xyanua"), ("cyanide", "xyanua"),
          ("crom (vi)", "crom vi"), ("crom vi", "crom vi"), ("crom iii", "crom iii"), ("xianua", "xyanua"), ("chromi (6+)", "crom vi"), ("crom (iii)", "crom iii"), ("tổng chromi", "tổng crom"),
          ("^đồng", "đồng"), ("^kẽm", "kẽm"), ("niken", "niken"), ("nickel", "niken"), ("^mangan", "mangan ("),
          ("^sắt", "sắt"), ("phenol", "phenol"), ("dầu mỡ khoáng", "dầu mỡ khoáng"), ("dầu mỡ động", "dầu mỡ động"),
          ("sunfua", "sunfua"), ("florua", "florua"), ("fluoride", "florua"), ("clorua", "clorua"),
          ("chloride", "clorua"), ("tổng nitơ", "nitơ tổng"), ("photpho", "phospho"), ("phosphor", "phospho"),
          ("phốt pho", "phospho"), ("staphylococcus", "staphylococcus"), ("pseudomonas", "pseudomonas"),
          ("streptococci", "streptococci"), ("enterococci", "streptococci"), ("bào tử", "bào tử"),   # vi sinh (145067)
          ("cyanide", "cyanua"), ("lindane", "lindan"), ("tổng ddt", "ddt"), ("bis (2", "phthalate")]   # nước mặt (132930)


def _nfc(s):
    return unicodedata.normalize("NFC", s or "")


def result_table(d):
    return next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("STT", "Stt"))


def _is_sup(r):
    rp = r.find(qn("w:rPr"))
    return rp is not None and rp.find(qn("w:vertAlign")) is not None


def _vals(tc):
    out = []
    for p in tc.findall(qn("w:p")):
        sup = any(_is_sup(r) for r in p.findall(qn("w:r")))
        v = "".join(t.text or "" for r in p.findall(qn("w:r")) if not _is_sup(r) for t in r.iter(qn("w:t"))).strip()
        if v:
            out.append((v, sup))
    return out


def parse_built(d):
    """[{name, low, unit, method, comps:[(tên cấu tử, giá trị, sup)], vals:[(giá trị, sup)]}] theo bảng kết quả bản dựng."""
    rows, method = [], ""
    for tr in result_table(d)._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) < 5:
            continue
        ps = [_nfc(txt(p)).strip() for p in tcs[1].findall(qn("w:p")) if txt(p).strip()]
        if not ps:                                  # hàng 2 của tiêu đề 2 tầng (ô gộp dọc trống, 149075)
            continue
        m = txt(tcs[3]).strip()
        method = m or method
        vals = _vals(tcs[4])
        comps = [x.lstrip("+ ").strip() for x in ps[1:] if x.startswith("+")]
        rows.append(dict(name=ps[0], low=ps[0].lower(), unit=txt(tcs[2]).strip(), method=method, vals=vals,
                         cols=[_vals(tc) for tc in tcs[4:]],   # mọi cột sau Phương pháp (bảng nhiều mẫu NT1 | NT2)
                         comps=list(zip(comps, [v for v, _ in vals], [s for _, s in vals])) if comps else []))
    return rows


def norm(s):
    s = _nfc(s).lower().replace("hàm lượng", "").replace("’", "'").replace("heptachlorepoxide", "heptaclo epoxit")
    s = s.replace("heptachlor epoxide", "heptaclo epoxit").replace("-", "")
    s = re.sub(r"[^0-9a-zà-ỹα-ω]", "", s)
    return {"hexaclorobenzen": "hexaclobenzen", "lindanγhch": "γhchlindan", "endosulfansulfate": "endosulfansulfat",
            "methoxychlor": "metoxyclo", "parathionethyl": "parathionethylparathion"}.get(s, s)


SUBS = str.maketrans("₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻", "01234567890123456789+-")


def core(s):
    """Tên lõi để ghép: bỏ phần trong ngoặc, 'hàm lượng', 'tổng', dấu, đổi chỉ số dưới/trên về số (141523, 02/12/2026)."""
    s = _nfc(s).translate(SUBS).lower()
    s = s.replace("alpha", "α").replace("beta", "β").replace("ꞵ", "β")
    s = re.sub(r"\(.*?\)", "", s).replace("hàm lượng", "").replace("tổng", "")
    s = re.sub(r"ethane\b", "etan", s).replace("ethene", "ethen").replace("benzene", "benzen").replace("toluene", "toluen")
    return norm(s)


def find_built(fname, built, used):
    f = _nfc(fname).lower().strip()
    cf = core(fname)
    nf_ = norm(fname)
    for i, b in enumerate(built):                           # 0) cả tên trùng (bỏ "hàm lượng") — kể cả tên ngắn (2,4-D, Bo)
        if i not in used and norm(b["name"]) == nf_:
            return i
    if len(cf) >= 4:                                        # 1) tên lõi trùng khớp (thông số hữu cơ nhóm B — 141523)
        for i, b in enumerate(built):
            if i not in used and core(b["name"]) == cf:
                return i
    any_hit = False                                         # nhiều cặp cùng khớp tên form (cyanide -> xyanua / cyanua, 132930)
    for fk, bk in KEYMAP:
        hit = (f == fk[1:]) if fk.startswith("=") else f.startswith(fk[1:]) if fk.startswith("^") else fk in f
        if not hit:
            continue
        any_hit = True
        for i, b in enumerate(built):
            if i in used:
                continue
            ok = (b["low"] == bk[1:]) if bk.startswith("=") else bk in b["low"]
            if bk == "=ph" and b["low"] in ("độ ph", "giá trị ph"):   # KQTN "Độ pH", form "pH" (140793, 08/12/2026)
                ok = True
            if ok and not (bk == "clo dư" and "tự do" in b["low"] and "tự do" not in f):
                return i
    if any_hit:
        return None
    if len(cf) >= 5:                                        # 3) gần đúng theo tên lõi (≥ 0,85) hoặc chứa nhau (141523)
        import difflib
        best, bi = 0.0, None
        for i, b in enumerate(built):
            if i in used:
                continue
            cb = core(b["name"])
            r = difflib.SequenceMatcher(None, cf, cb).ratio()
            if len(cb) >= 5 and (cf in cb or cb in cf):
                r = max(r, 0.9)
            if r > best:
                best, bi = r, i
        if best >= 0.85:
            return bi
    return None


def to_mg(v):
    m = re.match(r"^(<\s*)?([\d,]+)$", v)
    if not m:
        return v
    s = format((Decimal(m.group(2).replace(",", ".")) / 1000).normalize(), "f").replace(".", ",")
    return (m.group(1) or "") + s


def _set_val(p, v, sup, mark):
    for r in [r for r in p.findall(qn("w:r")) if _is_sup(r)]:
        p.remove(r)
    para_set(p, v)
    for r in p.findall(qn("w:r")):          # gỡ đậm sót của form (mục 3: chỉ ô không đạt in đậm — đánh giá in đậm lại sau)
        rp = r.find(qn("w:rPr"))
        for b in ([] if rp is None else rp.findall(qn("w:b")) + rp.findall(qn("w:bCs"))):
            rp.remove(b)
    if sup:
        r = copy.deepcopy(p.findall(qn("w:r"))[-1])
        for ch in list(r):
            if ch.tag != qn("w:rPr"):
                r.remove(ch)
        rp = r.find(qn("w:rPr"))
        if rp is None:
            rp = OxmlElement("w:rPr"); r.insert(0, rp)
        va = OxmlElement("w:vertAlign"); va.set(qn("w:val"), "superscript"); rp.append(va)
        t = OxmlElement("w:t"); t.text = " " + mark
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); r.append(t); p.append(r)


def _vm(tc):
    pr = tc.find(qn("w:tcPr"))
    e = pr.find(qn("w:vMerge")) if pr is not None else None
    return None if e is None else (e.get(qn("w:val")) or "continue")


def _fix_methods(cells, want, report):
    groups, cur = [], []
    for i, tc in enumerate(cells):
        if _vm(tc) == "continue" and cur:
            cur.append(i)
        else:
            if cur:
                groups.append(cur)
            cur = [i]
    if cur:
        groups.append(cur)
    same = lambda a, b: N(a) == N(b) or N(a) in N(b) or N(b) in N(a)   # noqa: E731
    for g in groups:
        form_m = txt(cells[g[0]]).strip()
        w = [want[i] or form_m for i in g]
        if all(same(x, form_m) for x in w):
            continue
        runs, start = [], 0
        for j in range(1, len(g) + 1):
            if j == len(g) or not same(w[j], w[start]):
                runs.append((start, j)); start = j
        for a, b in runs:
            head = cells[g[a]]
            pr = head.find(qn("w:tcPr"))
            for e in pr.findall(qn("w:vMerge")):
                pr.remove(e)
            if b - a > 1:
                e = OxmlElement("w:vMerge"); e.set(qn("w:val"), "restart"); pr.append(e)
            if not head.findall(qn("w:p")):
                head.append(copy.deepcopy(cells[g[0]].find(qn("w:p"))))
            if not head.findall(qn("w:r")) and cells[g[0]].findall(qn("w:r")):
                head.find(qn("w:p")).append(copy.deepcopy(cells[g[0]].findall(qn("w:r"))[0]))
            set_text(head, w[a] if not same(w[a], form_m) else form_m)
            for i in range(a + 1, b):
                pr2 = cells[g[i]].find(qn("w:tcPr"))
                for e in pr2.findall(qn("w:vMerge")):
                    pr2.remove(e)
                pr2.append(OxmlElement("w:vMerge"))
            if not same(w[a], form_m):
                report.append(f"phương pháp '{form_m}' -> '{w[a]}'")


def _kn(el, tag="w:keepNext"):
    for p in el.iter(qn("w:p")):
        ppr = p.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr"); p.insert(0, ppr)
        if ppr.find(qn(tag)) is None:
            ppr.insert(0, OxmlElement(tag))


def _num(v):
    sup = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁻", "0123456789-")
    v = v.strip()
    e = re.match(r"^([\d,]+)\s*[×x]\s*10([⁰¹²³⁴⁵⁶⁷⁸⁹⁻]+)$", v)
    if e:
        return float(e.group(1).replace(",", ".")) * 10 ** int(e.group(2).translate(sup))
    v = v.replace(" ", "").replace(" ", "")
    return float(v.replace(",", ".")) if re.match(r"^-?[\d]+(,\d+)?$", v) else None


def fails_limit(val, lim):
    """True = không đạt mức `lim` (≤ a, ≥ a, a – b, Trong khoảng (a – b), < a, Không phát hiện, a = tối đa)."""
    lim = _nfc(lim).strip()
    val = _nfc(val).strip()
    if not lim or lim in ("-", "………"):
        return False
    lt = val.startswith("<")
    x = _num(val.lstrip("<").strip())
    if lim.lower().startswith("không phát hiện"):
        return not lt and x is not None and x > 0
    nums = [float(n.replace(" ", "").replace(" ", "").replace(",", ".")) for n in re.findall(r"\d[\d  ]*(?:,\d+)?", lim)]
    if x is None or not nums:
        return False
    if "≥" in lim:
        return x < nums[0] or (lt and x <= nums[0])
    if len(nums) >= 2 and ("–" in lim or "-" in lim):
        return (x < nums[0]) or (not lt and x > nums[1]) or (lt and x <= nums[0])
    if lim.startswith("<"):
        return not lt and x >= nums[0]
    return not lt and x > nums[0]


def _tc_w(tc, add):
    pr = tc.find(qn("w:tcPr"))
    w = pr.find(qn("w:tcW")) if pr is not None else None
    if w is not None and w.get(qn("w:type"), "dxa") == "dxa":
        w.set(qn("w:w"), str(int(w.get(qn("w:w"))) + add))


def _gioi_han(ntbl, nn, gh):
    """Thay cột giới hạn của form (cột 6 trở đi) theo `gh` (CONFIG form_gioi_han — 141523, 08/12/2026: khách gửi bảng
    giới hạn riêng, 1 cột; mẫu hồ thu gom bỏ giới hạn).
    gh = "bo": bỏ mọi cột giới hạn + ghi chú ⁽¹⁾ ⁽²⁾ của form (giới hạn định lượng đánh lại thành (1)) -> không Đánh giá.
    gh = {tieu_de, gia_tri: {tên thông số trên form: [giá trị, số ghi chú]}, ghi_chu: [[ký hiệu, nội dung], …]}:
    giữ 1 cột giới hạn, ghi giá trị + ký hiệu theo bảng, thay nội dung ghi chú theo ký hiệu."""
    rep = []
    trs = ntbl.findall(qn("w:tr"))
    grid = ntbl.find(qn("w:tblGrid"))
    gcols = grid.findall(qn("w:gridCol"))
    keep = 0 if gh == "bo" else 1                              # số cột giới hạn giữ lại
    drop_n = len(gcols) - 5 - keep
    if drop_n < 0:
        return [f"form_gioi_han: form chỉ có {len(gcols) - 5} cột giới hạn"]
    freed = sum(int(g.get(qn("w:w"))) for g in gcols[5 + keep:])
    for g in gcols[5 + keep:]:
        grid.remove(g)
    gcols[1].set(qn("w:w"), str(int(gcols[1].get(qn("w:w"))) + freed))   # dồn bề rộng vào cột Thông số
    for j, tr in enumerate(trs):
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) < 5:
            continue
        if j == 0:                                             # tiêu đề: ô "Giá trị tối đa" gộp ngang 2 cột
            for tc in tcs[5:]:
                if keep:
                    pr = tc.find(qn("w:tcPr"))
                    for gs in (pr.findall(qn("w:gridSpan")) if pr is not None else []):
                        pr.remove(gs)
                    w = pr.find(qn("w:tcW")) if pr is not None else None
                    if w is not None:
                        w.set(qn("w:w"), gcols[5].get(qn("w:w")))
                    set_text(tc, gh.get("tieu_de", txt(tc)))
                    keep_tc = tc
                    break
                tr.remove(tc)
            _tc_w(tcs[1], freed)
            continue
        for tc in tcs[5 + keep:]:
            tr.remove(tc)
        _tc_w(tcs[1], freed)
        if not keep:
            continue
        name = _nfc(txt(tcs[1].find(qn("w:p")))).strip()
        spec = (gh.get("gia_tri") or {})
        v = spec.get(name) or next((x for k, x in spec.items() if norm(k) == norm(name)), None)
        if v is None:
            set_text(tcs[5], "-")
            rep.append(f"form_gioi_han: không có giá trị cho '{name}' -> '-'")
            continue
        val, mk = (v + [None])[:2] if isinstance(v, list) else (v, None)
        runs = [r for r in tcs[5].iter(qn("w:r")) if r.find(qn("w:t")) is not None]
        sup_r = next((r for r in runs if r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None), None)
        num_r = next((r for r in runs if r is not sup_r), runs[0] if runs else None)
        for r in runs:
            if r is not num_r and r is not sup_r:
                r.find(qn("w:t")).text = ""
        if num_r is None:
            set_text(tcs[5], str(val)); continue
        t_ = num_r.find(qn("w:t"))
        t_.text = f"{val} " if mk else str(val)
        t_.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if mk:
            if sup_r is None:
                sup_r = copy.deepcopy(num_r)
                rp = sup_r.find(qn("w:rPr"))
                if rp is None:
                    rp = OxmlElement("w:rPr"); sup_r.insert(0, rp)
                va = OxmlElement("w:vertAlign"); va.set(qn("w:val"), "superscript"); rp.append(va)
                num_r.addnext(sup_r)
            sup_r.find(qn("w:t")).text = f"({mk})"
        elif sup_r is not None:
            sup_r.find(qn("w:t")).text = ""
    if nn is not None:
        nrows = nn.findall(qn("w:tr"))
        if not keep:
            for tr in nrows:
                t0 = txt(tr).strip()
                if re.match(r"^\((1|2)\)", t0) and "định lượng" not in _nfc(t0).lower():
                    nn.remove(tr)
            for tr in nn.findall(qn("w:tr")):                  # "(3) Giới hạn định lượng" -> "(1)" (ký hiệu có thể
                tc0 = tr.findall(qn("w:tc"))[0]                # chia nhiều run "(", "3", ")")
                if re.match(r"^\s*\(\d\)", txt(tc0)):
                    set_text(tc0, "(1)")
        else:
            for mk_, text_ in gh.get("ghi_chu") or []:
                row = next((tr for tr in nn.findall(qn("w:tr")) if txt(tr).strip().startswith(mk_)), None)
                if row is None:
                    rep.append(f"form_gioi_han: không thấy ghi chú {mk_}")
                    continue
                set_text(row.findall(qn("w:tc"))[-1], text_)
    rep.append("form_gioi_han: " + ("bỏ cột giới hạn" if not keep else "1 cột giới hạn theo bảng khách hàng"))
    return rep


LAST_MAP = []          # [(tên bản dựng | None, tên form, giới hạn form)] của lần apply_form gần nhất — BCKQ theo form


def _drop_row(tr):
    """Xóa một dòng bảng, giữ ô gộp dọc của form cho các dòng còn lại: ô "restart" của dòng bị xóa chuyển sang dòng
    kế tiếp (chữ + định dạng ô) — QUY TẮC FORM GỐC 10/12/2026."""
    nxt = tr.getnext()
    while nxt is not None and nxt.tag != qn("w:tr"):
        nxt = nxt.getnext()
    if nxt is not None:
        def cols(row):
            out, c = [], 0
            for tc in row.findall(qn("w:tc")):
                pr = tc.find(qn("w:tcPr"))
                gs = pr.find(qn("w:gridSpan")) if pr is not None else None
                out.append((c, tc))
                c += int(gs.get(qn("w:val"))) if gs is not None else 1
            return out
        nmap = dict(cols(nxt))
        for c, tc in cols(tr):
            pr = tc.find(qn("w:tcPr"))
            vm = pr.find(qn("w:vMerge")) if pr is not None else None
            if vm is None or (vm.get(qn("w:val")) or "continue") != "restart":
                continue
            tc2 = nmap.get(c)
            if tc2 is None:
                continue
            pr2 = tc2.find(qn("w:tcPr"))
            vm2 = pr2.find(qn("w:vMerge")) if pr2 is not None else None
            if vm2 is None or (vm2.get(qn("w:val")) or "continue") == "restart":
                continue
            for p in tc2.findall(qn("w:p")):                   # dòng kế tiếp nhận chữ của ô gộp
                tc2.remove(p)
            for p in tc.findall(qn("w:p")):
                tc2.append(copy.deepcopy(p))
            vm2.set(qn("w:val"), "restart")
    tr.getparent().remove(tr)


def _donor_row(b, donors, data, ncol, keep_method=False):
    """Hàng của chỉ tiêu ``b`` lấy từ form bổ sung (cùng số cột) + hàng đích để chèn sau (theo thứ tự form bổ sung).
    AGENTS mục 13 (người dùng chốt 11/12/2026, 151452): form thiếu 1 – 2 chỉ tiêu -> giữ form gốc, thêm hàng lấy chữ, đơn
    vị, phương pháp, giới hạn từ form khác cùng hồ sơ / khách. Chuyển từ nhánh máy N2-PHAT (55267e0)."""
    for dp in donors:
        try:
            dt = result_table(docx.Document(dp))._tbl
        except Exception:
            continue
        drows = [tr for tr in dt.findall(qn("w:tr"))[1:] if len(tr.findall(qn("w:tc"))) == ncol]
        names = [_nfc(txt(tr.findall(qn("w:tc"))[1])).strip().split("\n")[0] for tr in drows]
        hit = next((k for k, nm in enumerate(names) if find_built(nm, [b], set()) == 0), None)
        if hit is None:
            continue
        new = copy.deepcopy(drows[hit])
        tcs = new.findall(qn("w:tc"))
        for tc in tcs:
            pr = tc.find(qn("w:tcPr"))
            for e in (pr.findall(qn("w:vMerge")) if pr is not None else []):
                pr.remove(e)
        vals = [(c[1], c[2]) for c in b["comps"]] if b["comps"] else b["vals"]
        set_text(tcs[4], "\n".join(v for v, _ in vals) if len(vals) > 1 else (vals[0][0] if vals else "………"))
        if b["method"] and not (keep_method and b["method"].strip().startswith("……")):   # chưa KQTN -> "………" tô vàng
            set_text(tcs[3], b["method"])
        here = [_nfc(txt(tr.findall(qn("w:tc"))[1])).strip().split("\n")[0] for tr in data]
        after = None
        for prev in reversed(names[:hit]):                    # hàng đứng trước nó trong form bổ sung mà form đích có
            j = next((k for k, nm in enumerate(here) if core(nm) == core(prev) or norm(nm) == norm(prev)), None)
            if j is not None:
                after = data[j]
                while after.getnext() is not None and after.getnext().tag == qn("w:tr") and \
                        _vm(after.getnext().findall(qn("w:tc"))[0]) == "continue":
                    after = after.getnext()                    # hàng con gộp dọc của nhóm
                break
        return new, after, names[hit]
    return None


def apply_form(path, form_path, alias=None, kph=None, ct_full=False, gh=None, add_rows=False, yctn=None, donors=None,
               keep_method=False):
    """Thay bảng kết quả + bảng Ghi chú của TBKQ `path` bằng bản của form, điền theo bản dựng. Trả (report).
    QUY TẮC FORM GỐC (AGENTS 13, 10/12/2026): form = cách trình bày, YCTN = bộ chỉ tiêu. Dòng form hồ sơ không yêu cầu
    -> xóa (giữ ô gộp), STT đánh lại từ 1; chỉ tiêu YCTN (``yctn`` — tên) chưa có KQTN -> giữ dòng, ô Kết quả tô vàng;
    bản dựng có chỉ tiêu form không có -> KHÔNG lưu (dừng), report có dòng "[Form Thiếu Chỉ Tiêu]".
    keep_method (CONFIG form_method_cho_kqtn): chưa có KQTN thì giữ phương pháp của form (N2-PHAT 11/12/2026)."""
    LAST_MAP.clear()
    d = docx.Document(path)
    rt = result_table(d)._tbl
    if any("………" in txt(tc) for tc in rt.iter(qn("w:tc"))):
        pass                                                   # bản dựng còn chờ KQTN: vẫn điền khung theo form
    built = parse_built(d)
    _h0 = rt.findall(qn("w:tr"))[0].findall(qn("w:tc"))         # ký hiệu mẫu của bản dựng (N1 | N2…) cho tiêu đề tầng 2
    built_codes = [_nfc(txt(tc)).strip() for tc in _h0[4:]]
    form = docx.Document(form_path)
    frt = result_table(form)._tbl
    fnote = frt.getnext()
    while fnote is not None and not (fnote.tag == qn("w:tbl") and txt(fnote).strip().startswith("Ghi chú")):
        fnote = fnote.getnext()
    bnote = rt.getnext()
    while bnote is not None and not (bnote.tag == qn("w:tbl") and txt(bnote).strip().startswith("Ghi chú")):
        bnote = bnote.getnext()
    ntbl = copy.deepcopy(frt)
    rt.addprevious(ntbl)
    rt.getparent().remove(rt)
    if fnote is not None and bnote is not None:
        nn = copy.deepcopy(fnote)
        bnote.addprevious(nn)
        bnote.getparent().remove(bnote)
    else:
        nn = bnote
    report, used = [], set()
    if gh is not None:
        report += _gioi_han(ntbl, nn, gh)
    mark = "(2)"
    if nn is not None:
        mrow = next((tr for tr in nn.findall(qn("w:tr")) if "định lượng" in _nfc(txt(tr)).lower()
                     and re.match(r"^\((\*|\d)\)", txt(tr).strip())), None)   # 141523: (3) LOQ, (2) là QCVN 12
        if mrow is None:
            mrow = next((tr for tr in nn.findall(qn("w:tr")) if re.match(r"^\((\*|2)\)", txt(tr).strip())), None)
        mark = re.match(r"^\((\*|\d)\)", txt(mrow).strip()).group(0) if mrow is not None else "(2)"
    any_loq, meth_cells, want, order = False, [], [], []
    hdr2, n_res = None, 1                                      # tiêu đề 2 tầng ("Kết quả" / NT1 | NT2 — 149075, 14/12/2026):
    _r = ntbl.findall(qn("w:tr"))                              # tách hàng 2 ra trong lúc điền, gắn lại sau
    if len(_r) > 1 and _vm(_r[1].findall(qn("w:tc"))[0]) == "continue":
        hdr2 = _r[1]
        n_res = sum(1 for tc in hdr2.findall(qn("w:tc")) if _vm(tc) != "continue")
        ntbl.remove(hdr2)
    trs = ntbl.findall(qn("w:tr"))
    ncols = max(len(tr.findall(qn("w:tc"))) for tr in trs)
    for tr in trs[1:]:
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) < 5:
            continue                                           # dòng tiêu đề nhóm
        fps = [p for p in tcs[1].findall(qn("w:p")) if txt(p).strip()]
        fname = _nfc(txt(fps[0])).strip() if fps else ""
        i = find_built(fname, built, used)
        if i is None and fname.lower() in (alias or {}):       # tên form khác tên bản dựng (139911: "Clo dư tự do" <- "Clo dư")
            i = find_built(alias[fname.lower()], built, used)
        if i is None:
            yi = None
            bnames = {_nfc(b["name"]).lower() for b in built}
            yb = [dict(name=y, low=_nfc(y).lower()) for y in (yctn or []) if _nfc(y).lower() not in bnames]
            if yb:                                             # chỉ chỉ tiêu YCTN chưa có dòng trong bản dựng (151462: "mangan"
                                                               # từng khớp chuỗi con "permanganate")
                yi = find_built(fname, yb, set())
                if yi is None and fname.lower() in (alias or {}):
                    yi = find_built(alias[fname.lower()], yb, set())
            if yi is None:                                     # hồ sơ không yêu cầu -> xóa dòng, giữ ô gộp (10/12/2026)
                report.append(f"BỎ dòng form (hồ sơ không yêu cầu): {fname}")
                _drop_row(tr)
                continue
            report.append(f"THIẾU KQTN (YCTN có — giữ dòng form, ô Kết quả tô vàng): {fname}")
            for p in [p for p in tcs[4].findall(qn("w:p")) if txt(p).strip()][:1] or tcs[4].findall(qn("w:p"))[:1]:
                _set_val(p, "………", False, mark)
                for r in p.findall(qn("w:r")):
                    hl(r)
            LAST_MAP.append((None, fname, txt(tcs[5]).strip() if len(tcs) > 5 else None))
            continue
        used.add(i)
        b = built[i]
        LAST_MAP.append((b["name"], fname, txt(tcs[5]).strip() if len(tcs) > 5 and n_res == 1 else None))
        for k in range(1, n_res):                              # cột kết quả mẫu thứ 2… (bảng nhiều mẫu)
            v_ = (b.get("cols") or [])[k] if k < len(b.get("cols") or []) else []
            all_ = tcs[4 + k].findall(qn("w:p"))
            ps_ = [p_ for p_ in all_ if txt(p_).strip()] or all_[:1]   # giữ số dòng con như form (Tổng PCB + PCB-18…)
            if len(v_) == len(ps_) or (v_ and all(x[0].startswith("……") for x in v_)):
                for j_, p_ in enumerate(ps_):
                    x_ = v_[min(j_, len(v_) - 1)]
                    _set_val(p_, x_[0], x_[1], mark)
                    any_loq |= bool(x_[1])
            else:
                _set_val(ps_[0], v_[0][0] if v_ else "………", v_[0][1] if v_ else False, mark)
                any_loq |= bool(v_ and v_[0][1])
                for p_ in ps_[1:]:
                    tcs[4 + k].remove(p_)
            for h in list(tcs[4 + k].iter(qn("w:highlight"))):
                h.getparent().remove(h)
        order.append({"name": b["name"]})
        meth_cells.append(tcs[3])
        pend = keep_method and b["method"].strip().startswith("……")   # chưa KQTN: giữ phương pháp của form (146910, 11/12/2026)
        want.append(None if pend or b["method"].startswith(("Đo tại", "Cảm quan")) and txt(tcs[3]).strip().startswith(("Đo tại", "Cảm quan")) else b["method"])
        ugr = "µg" in b["unit"] and "mg" in txt(tcs[2]).lower()
        # đơn vị giữ đúng chữ của form (QUY TẮC FORM GỐC 10/12/2026 — không đổi "mg/l" -> "mg/L")
        cell_ps = [p for p in tcs[4].findall(qn("w:p")) if txt(p).strip() or len(tcs[4].findall(qn("w:p"))) == 1]
        fcomps = []
        for p in fps[1:]:                                      # tên cấu tử xuống dòng ("Atrazine-desethyl-" / "desisopropyl") -> nối
            t_ = _nfc(txt(p)).strip()                          # lại, nếu không lấy nhầm số của "Atrazine-desethyl" (139911, 03/12/2026)
            if t_.startswith("+"):
                fcomps.append(t_.lstrip("+ ").strip())
            elif fcomps:
                fcomps[-1] += " " + t_
        if fcomps and b["comps"]:
            vps = [p for p in tcs[4].findall(qn("w:p"))]
            vps = [p for p in vps if txt(p).strip()] or vps
            for k, comp in enumerate(fcomps):
                x = next((c for c in b["comps"] if norm(c[0]) == norm(comp)), None) or \
                    next((c for c in b["comps"] if norm(comp) in norm(c[0]) or norm(c[0]) in norm(comp)), None)
                if k >= len(vps):
                    break
                if x is None:
                    report.append(f"  {fname}: cấu tử không có trên KQTN: {comp}")
                    _set_val(vps[k], "………", False, mark); hl(vps[k].findall(qn("w:r"))[-1])
                    continue
                _set_val(vps[k], to_mg(x[1]) if ugr else x[1], x[2], mark)
                any_loq |= x[2]
        else:
            vals = b["vals"]
            if len(cell_ps) != len(vals):
                report.append(f"{fname}: form {len(cell_ps)} ô / bản dựng {len(vals)} giá trị")
            for p, (v, sup) in zip(cell_ps, vals):
                if kph and v.strip() == "KPH":               # vi sinh định tính: form ghi "Không phát hiện" (146198, 07/12/2026)
                    v = kph
                _set_val(p, to_mg(v) if ugr else v, sup, mark)
                any_loq |= sup
            if len(vals) == 1 and len(cell_ps) > 1:          # ô form nhiều dòng (vd "Không có / mùi lạ") -> 1 giá trị
                for p in cell_ps[1:]:
                    p.getparent().remove(p)
        for h in list(tcs[4].iter(qn("w:highlight"))):
            h.getparent().remove(h)
    # KQTN có, form không có -> lấy hàng từ form khác cùng hồ sơ / khách có chỉ tiêu đó (``form_bo_sung``), đặt theo thứ tự
    # form đó, đánh lại STT, không tô vàng (AGENTS mục 13, người dùng chốt 11/12/2026); không form nào có -> KHÔNG thêm
    # dòng (QUY TẮC FORM GỐC 10/12/2026), chỉ báo [Form Thiếu Chỉ Tiêu]; thêm cuối, tô vàng như cũ khi add_rows=True
    data = [tr for tr in ntbl.findall(qn("w:tr"))[1:] if len(tr.findall(qn("w:tc"))) >= 5]
    added_from_donor = False
    for i, b in enumerate(built):
        if i in used or not data:
            continue
        got = _donor_row(b, donors or [], data, len(data[0].findall(qn("w:tc"))), keep_method)
        if got is not None:                                    # hàng lấy từ form bổ sung, không tô vàng
            new, after, dname = got
            (after if after is not None else data[-1]).addnext(new)
            data = [tr for tr in ntbl.findall(qn("w:tr"))[1:] if len(tr.findall(qn("w:tc"))) >= 5]
            used.add(i)
            order.append({"name": b["name"]})
            added_from_donor = True
            LAST_MAP.append((b["name"], dname, txt(new.findall(qn("w:tc"))[5]).strip() if len(new.findall(qn("w:tc"))) > 5 else None))
            report.append(f"THÊM hàng theo form bổ sung (không tô vàng): {b['name']}")
            continue
        if not add_rows:
            report.append(f"[Form Thiếu Chỉ Tiêu] hồ sơ có, form không có: {b['name']}")
            continue
        new = copy.deepcopy(data[-1])
        tcs = new.findall(qn("w:tc"))
        for tc in tcs:
            pr = tc.find(qn("w:tcPr"))
            for e in (pr.findall(qn("w:vMerge")) if pr is not None else []):
                pr.remove(e)
            if not tc.findall(qn("w:r")) and data[-1].findall(qn("w:tc"))[0].findall(qn("w:r")):
                tc.find(qn("w:p")).append(copy.deepcopy(data[-1].findall(qn("w:tc"))[0].findall(qn("w:r"))[0]))
        vals = [(c[1], c[2]) for c in b["comps"]] if b["comps"] else b["vals"]
        set_text(tcs[1], b["name"]); set_text(tcs[2], b["unit"]); set_text(tcs[3], b["method"])
        set_text(tcs[4], "\n".join(v for v, _ in vals) if len(vals) > 1 else (vals[0][0] if vals else "………"))
        if len(tcs) > 5:
            set_text(tcs[5], "-")
        for r in new.iter(qn("w:r")):
            hl(r)
        new.set("_added", "1")
        data[-1].addnext(new)
        data.append(new)
        order.append({"name": b["name"]})
        report.append(f"THÊM dòng (KQTN có, form không có, tô vàng): {b['name']}")
    _fix_methods(meth_cells, want, report)
    if added_from_donor:                                       # đánh lại STT (ô STT là số)
        k = 0
        for tr in ntbl.findall(qn("w:tr"))[1:]:
            tcs = tr.findall(qn("w:tc"))
            if len(tcs) >= 5 and re.fullmatch(r"\d+", txt(tcs[0]).strip()):
                k += 1
                set_text(tcs[0], str(k))
    # Đánh giá theo mức của form (cột cuối) — chỉ khi bảng có cột mức
    fails = []
    hdr = [txt(tc).strip().lower() for tc in ntbl.findall(qn("w:tr"))[0].findall(qn("w:tc"))]
    pending = any("………" in txt(tc) for tr in ntbl.findall(qn("w:tr"))[1:] for tc in tr.findall(qn("w:tc"))[4:5])
    nlim = max(len(tr.findall(qn("w:tc"))) for tr in ntbl.findall(qn("w:tr"))) - 5   # số cột mức (QCVN 40 + 12 -> 2)
    if len(hdr) >= 6 and not pending:                          # còn chờ KQTN -> giữ Đánh giá "………" của bản dựng
        per_col = []
        for ci in range(5, 5 + max(nlim, 1)):
            fl = []
            for tr in ntbl.findall(qn("w:tr"))[1:]:
                tcs = tr.findall(qn("w:tc"))
                if len(tcs) <= ci:
                    continue
                vals = _vals(tcs[4])
                if len(vals) == 1 and fails_limit(vals[0][0], txt(tcs[ci])):
                    nm = _nfc(txt(tcs[1].find(qn("w:p")))).strip()
                    fl.append(nm)
                    for r in tcs[4].iter(qn("w:r")):
                        rp = r.find(qn("w:rPr"))
                        if rp is None:
                            rp = OxmlElement("w:rPr"); r.insert(0, rp)
                        if rp.find(qn("w:b")) is None:
                            rp.insert(0, OxmlElement("w:b"))
            per_col.append(fl)
        fails = sorted({x for fl in per_col for x in fl}, key=lambda x: [f for fl in per_col for f in fl].index(x))
        k_bad = k_ok = 0
        for p in d.element.body.iter(qn("w:p")):
            t = _nfc(txt(p)).strip()
            m = re.match(r"^\+\s*(Thông số|Chỉ tiêu)\s+không đạt", t)
            if m:
                fl = per_col[min(k_bad, len(per_col) - 1)]; k_bad += 1
                para_set(p, f"+ {m.group(1)} không đạt: " + (", ".join(fl) or "-"))
            m2 = re.match(r"^\+\s*(Thông số|Chỉ tiêu)\s+đạt", t)
            if m2:
                fl = per_col[min(k_ok, len(per_col) - 1)]; k_ok += 1
                w = m2.group(1)
                para_set(p, f"+ {w} đạt: " + (f"các {w.lower()} còn lại" if fl else f"tất cả các {w.lower()}"))
        noev = []
        for tr in ntbl.findall(qn("w:tr"))[1:]:
            tcs = tr.findall(qn("w:tc"))
            if len(tcs) >= 6 and _vals(tcs[4]):
                lim_ = _nfc(txt(tcs[5])).strip()
                pr_ = tcs[5].find(qn("w:tcPr")); vm_ = pr_.find(qn("w:vMerge")) if pr_ is not None else None
                if lim_ in ("-", "Không quy định") or (not lim_ and vm_ is None):
                    noev.append(_nfc(txt(tcs[1].find(qn("w:p")))).strip())
        for p in list(d.element.body.iter(qn("w:p"))):
            m3 = re.match(r"^\+\s*(Thông số|Chỉ tiêu)\s+không đánh giá", _nfc(txt(p)).strip())
            if m3:
                if noev:
                    para_set(p, f"+ {m3.group(1)} không đánh giá: " + ", ".join(noev))
                else:
                    p.getparent().remove(p)
        report.append(f"Đánh giá theo form: không đạt = {', '.join(fails) or '-'}; không đánh giá = {', '.join(noev) or '-'}")
    # đánh lại STT, bỏ tiêu đề nhóm rỗng
    k = 0
    allr = ntbl.findall(qn("w:tr"))
    for j, tr in enumerate(allr[1:], 1):
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) < 5:
            nxt = allr[j + 1] if j + 1 < len(allr) else None
            sub = lambda t_: bool(re.match(r"^[a-zđ]\.\s", _nfc(txt(t_)).strip()))   # "a. Thông số vi sinh vật"
            # tiêu đề cha ("Các thông số nhóm A") đứng ngay trên tiêu đề con "a. …" thì giữ (141523, 02/12/2026)
            parent_ok = nxt is not None and len(nxt.findall(qn("w:tc"))) < 5 and sub(nxt) and not sub(tr)
            if (nxt is None or len(nxt.findall(qn("w:tc"))) < 5) and not parent_ok:
                ntbl.remove(tr)
            continue
        k += 1
        set_text(tcs[0], str(k))
    if nn is not None and not any_loq:
        for tr in nn.findall(qn("w:tr")):
            if txt(tr).strip().startswith(mark):
                nn.remove(tr)
    if hdr2 is not None:
        # ký hiệu mẫu ở tiêu đề tầng 2 lấy theo bản dựng, không giữ ký hiệu hồ sơ cũ của form ("Trạm 14 - M1" — 160955)
        rc = [tc for tc in hdr2.findall(qn("w:tc"))[4:] if _vm(tc) != "continue"]
        if built_codes and len(rc) == len(built_codes) and all(built_codes):
            for tc, c in zip(rc, built_codes):
                if _nfc(txt(tc)).strip() != c:
                    report.append(f"ký hiệu mẫu tiêu đề '{_nfc(txt(tc)).strip()}' -> '{c}'")
                    set_text(tc, c)
        elif built_codes and len(rc) != len(built_codes):
            report.append(f"[CẢNH BÁO] tiêu đề mẫu form {len(rc)} cột ≠ bản dựng {len(built_codes)} — soát ký hiệu mẫu")
        ntbl.findall(qn("w:tr"))[0].addnext(hdr2)
    for tr in ntbl.findall(qn("w:tr")):                        # bố cục: không chẻ dòng; đuôi bảng liền Ghi chú
        trpr = tr.find(qn("w:trPr"))
        if trpr is None:
            trpr = OxmlElement("w:trPr"); tr.insert(0, trpr)
        tall = max((len(tc.findall(qn("w:p"))) for tc in tr.findall(qn("w:tc"))), default=1) >= 8
        cs = trpr.find(qn("w:cantSplit"))
        if tall:                    # dòng danh sách dài (PCBs, BVTV…): cho ngắt trang, tránh trống ≥ 20 % (AGENTS mục 3)
            if cs is not None:
                trpr.remove(cs)
        elif cs is None:
            trpr.append(OxmlElement("w:cantSplit"))
    for tr in ntbl.findall(qn("w:tr"))[-3:]:
        _kn(tr)
    if nn is not None and nn.getprevious() is not None and nn.getprevious().tag == qn("w:p"):
        _kn(nn.getprevious())
    # ô Chỉ tiêu thử nghiệm: GIỮ CHỮ CỦA FORM (người dùng 27/11/2026, 139920: "sửa giúp tôi phần chỉ tiêu thử nghiệm theo
    # form đi, đừng liệt kê ra hết nó dài và bị xấu"); form không có ô này -> ghi đủ theo thứ tự form (AGENTS 8C)
    from nuoc_common import chi_tieu_text
    def _ct_cell(doc_):
        for t_ in doc_.tables[1:3]:
            rr = t_._tbl.findall(qn("w:tr"))
            cc = next((i for i, tc in enumerate(rr[0].findall(qn("w:tc"))) if txt(tc).strip().startswith("Chỉ tiêu thử nghiệm")), None)
            if cc is not None and len(rr) > 1:
                return rr[1].findall(qn("w:tc"))[cc]
        return None
    mine, theirs = _ct_cell(d), _ct_cell(form)
    if mine is not None:
        ft = (re.sub(r"\s+", " ", _nfc(" ".join(txt(p_) for p_ in theirs.findall(qn("w:p"))))).strip()   # nối đoạn bằng dấu cách
              if theirs is not None else "")                     # (139911/8: "clo dư" / "(14 thông số )" từng ra "clo dư(14")
        ft = re.sub(r"tại(QCVN)", lambda m_: "tại " + m_.group(1), ft).replace(" ;", ";").replace(" )", ")")
        if "," in ft:                                          # đã liệt kê đủ tên -> bỏ đuôi "(28 thông số)" (QA [Chi Tieu Gop]; 141523, 08/12/2026)
            ft = re.sub(r"\s*\(\s*\d+\s*(thông số|chỉ tiêu)\s*\)\s*$", "", ft)
        dropped = any(x.startswith(("BỎ dòng", "THÊM dòng")) for x in report)   # bộ chỉ tiêu khác form (vd 140604) -> ghi đủ
        full = bool(ct_full)                                   # CONFIG ct_day_du: ghi đủ từng thông số (AGENTS 8C; 132930, 08/12/2026)
        kept = [{"name": fn_} for bn_, fn_, _l in LAST_MAP]     # bỏ dòng -> liệt kê theo tên các dòng form còn lại
        set_text(mine, ft if ft and ft != "………" and not dropped and not full else chi_tieu_text(kept or order))
    # QUY TẮC FORM GỐC (10/12/2026): không sửa chữ của form — bỏ sửa lỗi gõ (feacal, auresus…), đảo dòng VIMCERTS,
    # bỏ "..." trong Ghi chú; QA hạ các lỗi đó thành [Form Text]
    for tr in ntbl.findall(qn("w:tr"))[1:]:                    # tô vàng sẵn của form trên dòng đã điền -> bỏ
        if tr.get("_added") == "1":
            del tr.attrib["_added"]                            # dòng THÊM giữ tô vàng; không để thuộc tính lạ vào DOCX
            continue
        if any(_nfc(txt(tc)).strip() == "………" for tc in tr.findall(qn("w:tc"))):
            continue
        for h in list(tr.iter(qn("w:highlight"))):
            h.getparent().remove(h)
    for t_el in ntbl.iter(qn("w:t")):                          # ô còn chờ KQTN "………" -> tô vàng (AGENTS mục 13)
        if t_el.text and "………" in t_el.text:
            hl(t_el.getparent())
    if any(x.startswith("[Form Thiếu Chỉ Tiêu]") for x in report):   # DỪNG: form thiếu chỉ tiêu hồ sơ yêu cầu
        return report                                          # -> không lưu, chứng thư giữ bản dựng (chep chặn)
    d.save(path)                                               # không style_note_tables: Ghi chú giữ định dạng form
    return report


FORM_TYPOS = [("feacal", "faecal"), ("auresus", "aureus"), ("SWEWW", "SMEWW"), ("QCVN 6-1:2010", "QCVN 06-1:2010"),
              ("8231 B", "8321 B")]


def add_notes(path, lines):
    """Chèn dòng vào bảng Ghi chú dưới bảng kết quả (CONFIG form_ghi_chu_them: {n: [[ký hiệu, nội dung], …]}),
    ngay sau dòng VIMCERTS (dòng đầu luôn là VIMCERTS — AGENTS mục 3); chép định dạng dòng có sẵn. 141523/39, 09/12/2026."""
    d = docx.Document(path)
    el = result_table(d)._tbl.getnext()
    while el is not None and not (el.tag == qn("w:tbl") and txt(el).strip().startswith("Ghi chú")):
        el = el.getnext()
    if el is None:
        return ["form_ghi_chu_them: không thấy bảng Ghi chú"]
    rows = el.findall(qn("w:tr"))
    anchor = next((tr for tr in rows if "VIMCERTS" in txt(tr)), rows[0])
    proto = rows[1] if len(rows) > 1 else rows[0]
    for mk_, text_ in lines:
        tr = copy.deepcopy(proto)
        tcs = tr.findall(qn("w:tc"))
        set_text(tcs[0], mk_)
        set_text(tcs[-1], text_)
        anchor.addnext(tr)
        anchor = tr
    d.save(path)
    return [f"form_ghi_chu_them: thêm {len(lines)} dòng Ghi chú"]


def _donors(cfg, n):
    """CONFIG ``form_bo_sung``: [form, …] hoặc {n | '*': [form, …]} — form khác có chỉ tiêu form gốc thiếu."""
    d_ = cfg.get("form_bo_sung") or []
    if isinstance(d_, dict):
        d_ = d_.get(n, d_.get(str(n), d_.get("*"))) or []
    return [d_] if isinstance(d_, str) else list(d_)


def bold_failures(path):
    """In đậm ô Kết quả không đạt mức (AGENTS mục 3) trong bảng kết quả đã điền theo form. Cột Kết quả / mức nhận theo
    tiêu đề (2 hàng đầu). Ô '………' không xét. Trả danh sách ghi chú cho report."""
    from Core.Tools import nguong
    d = docx.Document(path)
    try:
        t = result_table(d)
    except StopIteration:
        return []
    rows = t.rows
    if len(rows) < 2:
        return []
    ncol = len(rows[0].cells)
    heads = [" ".join(rows[i].cells[j].text for i in range(min(2, len(rows)))).lower() for j in range(ncol)]
    res_cols = [j for j, h in enumerate(heads) if "kết quả" in h or "result" in h]
    lim_cols = [j for j, h in enumerate(heads) if any(k in h for k in ("mức", "giới hạn", "tối đa", "limit", "qcvn"))]
    if not res_cols or not lim_cols:
        return []
    lc, out, n_ = lim_cols[-1], [], 0
    for r in rows[1:]:
        cs = r.cells
        if len(cs) != ncol:
            continue
        lim = cs[lc].text.strip()
        for j in res_cols:
            v = cs[j].text.strip()
            if not v or "……" in v or not lim or lim == "-":
                continue
            v_ = re.sub(r"\s*\(\d\)\s*$", "", v)
            try:
                ok = nguong.evaluate(v_, lim)
            except Exception:
                ok = None
            if ok is False:
                for p in cs[j].paragraphs:
                    for run in p.runs:
                        run.bold = True
                n_ += 1
                out.append(f"in đậm không đạt: {cs[1].text.strip()} = {v} (mức {lim})")
    if n_:
        d.save(path)
    return out


def apply_forms(cfg, docs, forms, yctn_of=None):
    """Điền bảng kết quả từng TBKQ (VN) trong ``docs`` vào form gốc. forms: {n | None | '*': form} hoặc hàm n -> form,
    hoặc list form (tự chọn bằng ``form_goc.pick_form``). yctn_of: {n: [tên chỉ tiêu YCTN]}. Trả {n: LAST_MAP};
    chứng thư form thiếu chỉ tiêu -> không áp form, in [Form Thiếu Chỉ Tiêu] (DỪNG — báo người dùng nhờ GĐV cập nhật form)."""
    from Core.Tools import form_goc as fg
    maps = {}
    for f in docs:
        b = os.path.basename(f)
        if not b.startswith("TBKQ - viet - "):
            continue
        m = re.search(r"TBKQ - viet - (\d+) - ", b)
        n = int(m.group(1)) if m else None
        if isinstance(forms, (list, tuple)):
            fp = fg.pick_form(f, list(forms))
        else:
            fp = forms(n) if callable(forms) else forms.get(n, forms.get(str(n), forms.get("*")))
        if not fp:
            continue
        try:
            result_table(docx.Document(fp))
        except StopIteration:
            print(f"[form] {b}: form {os.path.basename(fp)} không có bảng STT — điền tay theo form (vd fill_144115.py)")
            continue
        ghs = cfg.get("form_gioi_han") or {}
        rep = apply_form(f, fp, cfg.get("form_alias"), cfg.get("form_kph"), cfg.get("ct_day_du"),
                         ghs.get(n, ghs.get(str(n), ghs.get("*"))), add_rows=bool(cfg.get("form_them_dong")),
                         yctn=(yctn_of or {}).get(n), donors=_donors(cfg, n),
                         keep_method=cfg.get("form_method_cho_kqtn", False))
        miss = [x for x in rep if x.startswith("[Form Thiếu Chỉ Tiêu]")]
        if miss:
            print(f"[CẢNH BÁO] [Form Thiếu Chỉ Tiêu] {b}: form {os.path.basename(fp)} thiếu {len(miss)} chỉ tiêu hồ sơ yêu "
                  f"cầu -> DỪNG chứng thư này (không áp form, không chép Z) — báo người dùng nhờ GĐV cập nhật form:")
            for x in miss:
                print("    -", x.split(": ", 1)[1])
            continue
        maps[n] = list(LAST_MAP)
        try:                                                   # form đã dùng -> QA [Form Mismatch] so đúng form này
            import json as _j
            ck = os.path.join(os.path.dirname(os.path.dirname(f)), "ThucHien", "_checkpoint", "form_goc.json")
            os.makedirs(os.path.dirname(ck), exist_ok=True)
            m_ = _j.load(open(ck, encoding="utf-8")) if os.path.exists(ck) else {}
            m_[os.path.basename(f)] = os.path.abspath(fp)
            m_[os.path.basename(f) + "|bo_sung"] = [os.path.abspath(x) for x in _donors(cfg, n)]
            _j.dump(m_, open(ck, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        except Exception:
            pass
        rep += bold_failures(f)                      # _set_val gỡ đậm của form -> in đậm lại ô không đạt (148336, 15/12/2026)
        ghts = cfg.get("form_ghi_chu_them") or {}
        them = ghts.get(n, ghts.get(str(n)))
        if them:
            rep += add_notes(f, them)
        if cfg.get("highlight"):                    # form bỏ tô vàng dòng đã điền -> tô lại chỗ chờ người dùng soát (N2-PHAT 11/12)
            from docx import Document as _D
            from nuoc_common import highlight_text
            d_ = _D(f)
            highlight_text(d_, list(cfg["highlight"]))
            d_.save(f)
        print(f"[form] {b} <- {os.path.basename(fp)}")
        for x in rep:
            print("    -", x)
    return maps


def run_with_form(cfg, forms, pdf=False, only=None):
    """Dựng (nuoc_common.run) với form chỉ định: điền TBKQ vào form, BCKQ theo tên + giới hạn của form, xuất PDF.
    forms: {số chứng thư (None = mã trần) | '*': đường dẫn form} hoặc hàm n -> đường dẫn."""
    from nuoc_common import run
    return run(dict(cfg, form_goc=forms), pdf=pdf, only=only)
