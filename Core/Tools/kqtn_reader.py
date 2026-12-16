# -*- coding: utf-8 -*-
"""Đọc phiếu Kết quả thử nghiệm (BM105.02, PDF ký điện tử có lớp chữ) -> danh sách chỉ tiêu.

    from Core.Tools.kqtn_reader import read_kqtn
    kq = read_kqtn(path)   # dict: so_phieu, ngay, ten_mau, ngay_nhan_mau, rows=[KqRow…]
    kqs = read_kqtn_all(path)   # file gộp nhiều phiếu (.01, .02 …) -> list dict, mỗi phiếu một dict

Bảng (STT | Tên chỉ tiêu | Đơn vị | Phương pháp | Kết quả | Giới hạn phát hiện) lấy khung ô bằng
``page.find_tables()``, chữ từng ô bằng ``page.get_textbox`` (giữ đúng dấu phẩy, khoảng trắng); hàng có STT ``7.n`` /
``7.n.m`` (cấu tử của nhóm chất). Ký hiệu ``⁽¹⁾`` (VIMCERTS) bị bỏ khỏi tên, giữ ở ``marks``.
Xem nhanh: ``python Core/Tools/kqtn_reader.py <file.pdf>``.
"""
import re
import sys
import unicodedata
from dataclasses import dataclass, field

import pymupdf

HEAD_KEYS = ("STT", "Tên", "Đơn", "Phương", "Kết", "Giới")


@dataclass
class KqRow:
    stt: str
    name: str
    unit: str
    method: str
    result: str
    lod: str
    level: int = 0                       # 0 = chỉ tiêu, 1 = cấu tử (7.26.1), 2 = cấu tử con (7.27.3.1)
    marks: list = field(default_factory=list)

    @property
    def kph(self):
        return self.result.upper().startswith("KPH")

    def ket_qua(self):
        """Trả (chuỗi, loq, kph). Người dùng 20/11/2026 bỏ quy tắc 19/11 (ghi đúng giới hạn): KPH -> "< LOD"
        như trước ('KPH', LOD 0,5 -> '< 0,5'); '< 0,6 (LOQ)' -> '< 0,6' kèm loq=True. Đánh giá xét cờ kph
        (KPH luôn coi là dưới mức)."""
        v, loq = self.value()
        return v, loq, self.kph

    def value(self):
        """Kết quả ghi lên chứng thư: KPH -> '< LOD'; '＜ 0,01 (LOQ)' -> ('< 0,01', loq=True)."""
        r = self.result.replace("＜", "<").strip()
        if self.kph:
            return (f"< {self.lod}", False) if self.lod not in ("", "-") else ("KPH", False)
        m = re.match(r"^<\s*([\d.,]+)\s*\(LOQ\)", r)
        if m:
            return f"< {m.group(1)}", True
        return r, False


def _norm(s):
    s = unicodedata.normalize("NFC", s or "").replace("Ð", "Đ").replace("ð", "đ")   # Ð (Eth) -> Đ (137037)
    return re.sub(r"\s+", " ", s).strip()


_CACHE_VER = 2                                  # 2: chua_ky, ngày ký cuối trang 1 (10/12/2026)


def read_kqtn_all(path):
    """Như ``_read_kqtn_all`` nhưng có cache theo SHA-256 file (``find_tables`` ~60 s / phiếu, 138952 có 36 phiếu):
    ``%LOCALAPPDATA%\\lamkq\\kqtn_cache\\<sha>.pkl`` — riêng từng máy, file đổi thì tự đọc lại. Tắt: ``LAMKQ_KQTN_CACHE=0``."""
    import hashlib
    import os
    import pickle
    if os.environ.get("LAMKQ_KQTN_CACHE") == "0":
        return _read_kqtn_all(path)
    with open(path, "rb") as f:
        sha = hashlib.sha256(f.read()).hexdigest()
    cdir = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "lamkq", "kqtn_cache")
    cf = os.path.join(cdir, f"{sha}_{_CACHE_VER}.pkl")
    try:
        with open(cf, "rb") as f:
            out = pickle.load(f)
        for k in out:
            k["path"] = path
        if all(k.get("rows") for k in out):          # cache không có dòng nào -> đọc lại (dự phòng theo chữ, 10/12/2026)
            return _fix_ngay(out, path)
    except Exception:
        pass
    out = _read_kqtn_all(path)
    try:
        os.makedirs(cdir, exist_ok=True)
        with open(cf + ".tmp", "wb") as f:
            pickle.dump(out, f)
        os.replace(cf + ".tmp", cf)
    except Exception:
        pass
    return out


def _read_kqtn_all(path):
    """Một file có thể gộp nhiều phiếu (134486: `KQ-…-MTTN26020478 (M4-M12).pdf` chứa .04 – .12) -> tách theo số phiếu
    đuôi `.nn` in trên từng trang, đọc từng phiếu; file một phiếu -> [read_kqtn(path)]."""
    doc = pymupdf.open(path)
    groups = {}
    for i, page in enumerate(doc):
        m = re.search(r"[A-Z]{2,5}TN\d+\.(\d+)", page.get_text())
        key = m.group(1) if m else (list(groups)[-1] if groups else "")
        groups.setdefault(key, []).append(i)
    if len(groups) <= 1:
        return [_parse(doc, path)]
    out = []
    for pages in groups.values():
        sub = pymupdf.open()
        for i in pages:
            sub.insert_pdf(doc, from_page=i, to_page=i)
        out.append(_parse(sub, path))
    return out


def read_kqtn(path):
    return _parse(pymupdf.open(path), path)


def _ngay(first):
    """Ngày phiếu KQTN trên trang 1."""
    # khoảng trắng / dòng trống chen giữa tùy bản in ("T E S T  R E P O R T" 2 dấu cách — 128967 VSTN; "(HDTN…)" rồi
    # 3 dòng trống — 122266; rà 09/12/2026: 90 / 145 phiếu trong Input không đọc được ngày với mẫu cũ)
    m = re.search(r"T E S T\s+R E P O R T\s*?\n\s*(\d{2}/\d{2}/\d{4})", first) or \
        re.search(r"\([A-Z]{2,5}TN[\d.]+\)\s*?\n(?:\s*\([^)\n]*\)[ \t]*\n)?\s*(\d{2}/\d{2}/\d{4})", first) or \
        re.search(r"PHÓ GIÁM ĐỐC[ \t]*\n(?:[^\n\d]*\n){0,3}?[ \t]*(\d{2}/\d{2}/\d{4})[ \t]*(?:\n|$)", first)
    # mẫu 12/2026 (149070): ngày ký in dưới tên người ký "… PHÓ GIÁM ĐỐC / <tên> / <tên> / 08/12/2026"
    return m.group(1) if m else ""


def _fix_ngay(out, path):
    """Bản cache đọc trước khi có mẫu ngày mới (ngày rỗng) -> đọc lại riêng ngày từ chữ trang 1 (không đọc lại bảng)."""
    if all(k.get("ngay") for k in out):
        return out
    doc = pymupdf.open(path)
    for k in out:
        if k.get("ngay"):
            continue
        for page in doc:
            t = page.get_text()
            if not k.get("so_phieu") or f"({k['so_phieu']})" in t:
                k["ngay"] = _ngay(t)
                break
    return out


def _parse(doc, path):
    first = doc[0].get_text()
    info = {"path": path}
    m = re.search(r"\((MTTN\d+(?:\.\d+)?|HDTN\d+(?:\.\d+)?|[A-Z]{2,5}TN\d+(?:\.\d+)?)\)", first)   # phiếu 1 mẫu: không đuôi .01 (137037)
    info["so_phieu"] = m.group(1) if m else ""
    # mẫu BM105.02.VIL (phiếu vi sinh, 142705): ngày nằm sau số phiếu, nhãn "1." / "Tên mẫu" / ":" tách dòng
    info["ngay"] = _ngay(first)
    # số niêm phong (131873: "- Niêm phong: niêm nhựa số KT3 72818" -> "KT372818"); đối chiếu BBLM khi ghép mẫu
    m = re.search(r"Niêm phong:[^\n]*?số[ \t]*([A-Z]{1,3}[ \t]*\d[\d \t]*\d)", first)
    info["niem"] = re.sub(r"\s+", "", m.group(1)) if m else ""
    m = re.search(r"1\. Tên mẫu\s*\n\s*:\s*(.+)", first) or re.search(r"Tên mẫu\s*\n\s*:\s*\n\s*(.+)", first)
    info["ten_mau"] = _norm(m.group(1)) if m else ""
    m = re.search(r"Thời gian lấy mẫu:\s*(\d{2}/\d{2}/\d{4})", first)
    info["ngay_lay_mau"] = m.group(1) if m else ""
    m = re.search(r"4\. Ngày nhận mẫu\s*\n\s*:\s*(\d{2}/\d{2}/\d{4})", first) or \
        re.search(r"Ngày nhận mẫu\s*\n\s*:\s*\n\s*(\d{2}/\d{2}/\d{4})", first)
    info["ngay_nhan_mau"] = m.group(1) if m else ""
    m = re.search(r"5\. Thời gian thử nghiệm\s*\n\s*:\s*([\d/]+)\s*-\s*([\d/]+)", first) or \
        re.search(r"Thời gian thử nghiệm\s*\n\s*:\s*\n\s*([\d/]+)\s*-\s*([\d/]+)", first)
    info["thu_nghiem"] = (m.group(1), m.group(2)) if m else ("", "")
    if not info["ngay"]:                             # bản ký điện tử: ngày ký là dòng cuối trang 1, sau tên người ký (148162)
        m = re.search(r"\n[ \t]*(\d{2}/\d{2}/\d{4})[ \t\n]*$", first)
        if m:
            info["ngay"] = m.group(1)
    info["chua_ky"] = not info["ngay"]               # bản "đang xử lý" chưa ký, chưa ngày (137040, 10/12/2026)
    if not info["ngay"] and info["thu_nghiem"][1]:   # phiếu chưa đóng ngày (150737, 07/12/2026) -> tạm ngày kết thúc thử nghiệm
        info["ngay"] = info["thu_nghiem"][1]
        info["ngay_suy"] = True
        print(f"[WARNING] [KQTN Date] {info.get('so_phieu')}: phiếu không ghi ngày, tạm lấy ngày kết thúc thử nghiệm {info['ngay']}")
    rows = []
    for page in doc:
        for tab in page.find_tables().tables:
            # dòng tiêu đề STT thường là hàng đầu; phiếu nhiều trang có khi bị gộp trong khung cả trang (134486 N4:
            # bảng 9 cột, hàng đầu là tiêu đề trang) -> dò hàng / cột của từng tiêu đề
            idx, start = None, 0
            for h, tr in enumerate(tab.rows):
                texts = [page.get_textbox(c).strip() if c else "" for c in tr.cells]
                pos = [next((i for i, t in enumerate(texts) if t.startswith(k)), None) for k in HEAD_KEYS]
                if pos[0] is not None and all(x is not None for x in pos[:5]):   # VIL: không có cột giới hạn
                    idx, start = pos, h + 1
                    break
            if idx is None:
                continue
            for tr in tab.rows[start:]:
                cells = [_norm(page.get_textbox(c)) if c else "" for c in tr.cells]
                vals = [cells[i] if i is not None and i < len(cells) else "" for i in idx]
                if not re.match(r"^7\.", vals[0].replace(" ", "")):
                    continue
                rows.append({"stt": vals[0], "cols": vals[1:6]})
    if not rows or any(not _norm(r["cols"][3]) for r in rows):   # bảng không khung (148162 .20 – .22) / ô kết quả đọc
        alt = _rows_from_text(doc)                   # rỗng (140063 VSTN26030986.02) -> đọc theo chữ giữa tiêu đề và "Ghi chú"
        if alt and (not rows or len(alt) == len(rows)):
            rows = alt
    out = []
    for r in rows:
        stt = re.sub(r"\s+", "", r["stt"]).rstrip(".")
        name, unit, meth, res, lod = (_norm(c) for c in r["cols"])
        marks = re.findall(r"⁽([\d¹²³⁴⁵⁶⁷⁸⁹])⁾", name)
        name = _norm(re.sub(r"⁽[\d¹²³⁴⁵⁶⁷⁸⁹]⁾", "", name))
        meth = re.sub(r"(\d)\s*-\s*(\d)", r"\1-\2", meth)          # "6001- 1:2021"
        meth = meth.replace("3500 Cr B", "3500-Cr B").replace("4500 S²⁻B", "4500-S²⁻ B")
        unit = unit.replace("MPN/100m L", "MPN/100mL").replace(" ", "") if "MPN" in unit else unit
        out.append(KqRow(stt=stt, name=name, unit=unit, method=meth, result=res.replace("＜", "<"), lod=lod,
                         level=stt.count(".") - 1, marks=marks))
    info["rows"] = out
    return info


_UNIT = re.compile(r"^(CFU|MPN|mg|µg|ug|NTU|TCU|Pt|mS|µS|%|pH|-)\b.*|.*/\s*\d*\s*m?L$", re.I)


def _rows_from_text(doc):
    """Dự phòng: hàng 7.n đọc theo dòng chữ (tên | đơn vị | phương pháp | kết quả, không cột giới hạn)."""
    rows = []
    for page in doc:
        t = page.get_text()
        i = t.find("Kết quả thử nghiệm", t.find("Phương pháp thử"))
        if i < 0:
            continue
        body = t[i + len("Kết quả thử nghiệm"):]
        body = body[:body.find("Ghi chú")] if "Ghi chú" in body else body
        groups, cur = [], None
        for ln in (x.strip() for x in body.splitlines()):
            if not ln:
                continue
            if re.match(r"^7\.\d+(\.\d+)*$", ln):
                cur = [ln, []]
                groups.append(cur)
            elif cur is not None:
                cur[1].append(ln)
        for stt, ls in groups:
            if len(ls) < 3:
                continue
            u = next((k for k, x in enumerate(ls[:-1]) if k > 0 and _UNIT.match(x)), None)
            if u is None:
                continue
            meth = ""
            for x in ls[u + 1:-1]:
                meth += x if (not meth or meth.endswith("-")) else " " + x
            rows.append({"stt": stt, "cols": [" ".join(ls[:u]), ls[u], meth, ls[-1], ""]})
    return rows


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    for p in sys.argv[1:]:
        for k in read_kqtn_all(p):
            print(k["so_phieu"], k["ngay"], k["ten_mau"], "nhận", k["ngay_nhan_mau"], "lấy", k["ngay_lay_mau"])
            for r in k["rows"]:
                print(f"  {'  ' * r.level}{r.stt:10} {r.name:50} | {r.unit:10} | {r.method:35} | {r.result:15} | {r.lod}")
