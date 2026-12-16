# -*- coding: utf-8 -*-
r"""QA chéo giữa các tài liệu của một hồ sơ (người dùng yêu cầu 08/12/2026: "làm 1 2 3 4 5 … 7 9 10" — các mục đề
xuất thêm vào QA sau thư viện ngưỡng QCVN). Gọi từ ``qa_check.py final-check``; mỗi hàm trả ``(lỗi, cảnh báo)``.

  1. VN ↔ EN (``vn_en``): cùng số bảng / hàng, cùng số liệu từng hàng (đọc theo dấu thập phân của từng bản), cùng ô in
     đậm, cùng kết luận Đạt / Pass, cùng số câu "không phù hợp" / "did not comply"; dấu thập phân VN phẩy, EN chấm;
     PDF cùng số trang, tiêu đề mục đánh số (9.2, 9.3…) nằm cùng trang.                       -> [VN EN Mismatch]
  2. TBKQ ↔ BCKQ ↔ phiếu tính toán (``tbkq_bckq``, ``bckq_refs``): thiết bị, ngày giám định, kết quả / đánh giá ở
     bảng tổng hợp BCKQ, số phiếu KQTN / phiếu tính toán viện dẫn trong BCKQ, số liệu kết quả có trong phiếu Excel
     (giá trị đã tính); phiếu tính toán tủ: ngày BCKQ viện dẫn = ngày header phiếu = ngày dựng (người dùng chốt
     08/12/2026).                                                           -> [BCKQ Mismatch], [Excel Mismatch]
  3. Ngưỡng tiêu chuẩn (``limits``): thư viện ``Core/Data/nguong_tieu_chuan.yaml`` (EN 12469, SEFA 1, ISO 14644-1,
     GMP, ISO 8573-1) -> mức ghi chú theo tiêu chuẩn, dòng giới hạn theo cấp sạch, phân loại ISO 8573-1 tính lại;
     cỡ hạt cấp ISO không quy định (tủ BSC d ≥ 5 µm ở ISO 5) phải ghi '-' (người dùng chốt 08/12/2026);
     cột Đánh giá / in đậm / câu Đánh giá tính lại từ kết quả + mức.  -> [Limit Mismatch], [Class Mismatch],
     [Assessment Mismatch]
  4. Giấy hiệu chuẩn còn hiệu lực ngày đo (``calibration``, thư viện ``HieuChuan``).     -> [Calibration Expired]
  5. Thứ tự ngày (PYC ≤ giám định ≤ gửi mẫu ≤ KQTN ≤ báo cáo) và ô "KQTN có trễ hạn" tính lại (``bckq_dates``,
     ``kqtn_late``).                                                      -> [Date Order], [KQTN Late Mismatch]
  7. Chỉ tiêu ở 9.1 / Nội dung thực hiện = các dòng bảng kết quả (``scope_rows``).          -> [Scope Mismatch]
  9. Edoc (``edoc``): không trang trắng (lỗi với file AI tách); có scan BBLM / scan chưa rõ loại ở gốc hồ sơ mà Edoc
     chưa có BBLM là lỗi (bộ dựng nước tự tách từ 08/12/2026), không có scan thì cảnh báo; cảnh báo thiếu Ghi Chép,
     trang mang mã hồ sơ khác, trang chưa xác định hướng. -> [Edoc Blank Page], [Edoc Missing], [Edoc Foreign Page] …
 10. Tem tủ (``seal``): số tem = số chứng thư; ngày kiểm tra = ngày giám định; ngày kiểm tra tiếp theo = +1 năm
     (hoặc '-' khi hồ sơ đã chốt); Nội dung kiểm tra = chỉ tiêu đã làm.                     -> [Seal Mismatch]

Chỉ QA file kết quả trong ``TBKQ\`` / ``ThucHien\`` ngay dưới thư mục hồ sơ (``is_output``) — form / hồ sơ cũ người dùng
để trong thư mục hồ sơ (``KQ Cu 2025``, ``_Z``, ``_nguon``, ``THUC HIEN -``) không kiểm.
Chạy riêng:  python Core/Tools/qa_cheo.py <docx | thư mục hồ sơ>
Tắt OCR trang Edoc (mã hồ sơ khác): $env:LAMKQ_QA_EDOC_OCR = "0".
"""
import datetime as dt
import json
import os
import re
import sys
import zipfile
from collections import Counter
from decimal import ROUND_HALF_UP, Decimal

from lxml import etree

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from Core.Tools import nguong as N  # noqa: E402

W = N.W
fold, nfc = N.fold, N.nfc
LIB_PATH = os.path.join(ROOT, "Core", "Data", "nguong_tieu_chuan.yaml")
DATE_RE = re.compile(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b")
CODE_RE = re.compile(r"Q3\d{2}[A-D]\d{6}")
CERT_RE = re.compile(r"(?:Số|No)\s*\.?\s*:?\s*(Q3\d{2}[A-D]\d{6}(?:/\d+)?(?:/E)?(?:/R\d*)?)(?![\w/])")
SUPMARK = re.compile(r"⁽[^⁾]*⁾")
# Ngoại lệ đã chốt riêng hồ sơ (AGENTS mục 13): 133266 giữ "KQTN có trễ hạn: có" (người dùng "Giữ nguyên", 12/11/2026)
TRE_HAN_GIU = {"133266": True}


# ---------------------------------------------------------------------------------------------------------------
# Đọc DOCX
# ---------------------------------------------------------------------------------------------------------------
def _ptext(p):
    return nfc("".join(t.text or "" for t in p.iter(W + "t")))


_VI_CHARS = set("ăâđêôơưáàảãạắằẳẵặấầẩẫậéèẻẽẹếềểễệíìỉĩịóòỏõọốồổỗộớờởỡợúùủũụứừửữựýỳỷỹỵ")


def _vi_ratio(text):
    """Tỉ lệ chữ có dấu tiếng Việt trong các chữ cái — văn bản VN ~ 15 – 25 %, EN gần 0."""
    letters = [c for c in text.lower() if c.isalpha()]
    if len(letters) < 200:
        return 1.0
    return sum(c in _VI_CHARS for c in letters) / len(letters)


def is_output(path):
    """File kết quả của hồ sơ: nằm trong TBKQ\\ hoặc ThucHien\\ của thư mục hồ sơ (AGENTS mục 1). Form / hồ sơ cũ
    người dùng để trong thư mục hồ sơ (vd 'KQ Cu 2025', '_Z', 'THUC HIEN -') không phải kết quả — không QA chéo."""
    parts = [p.lower() for p in os.path.normpath(os.path.abspath(path)).split(os.sep)]
    return len(parts) >= 3 and parts[-2] in ("tbkq", "thuchien") and bool(re.search(r"\d{6}", parts[-3]))


class Doc:
    """Một DOCX đã đọc: bảng cấp thân (lưới ô), đoạn cấp thân, số chứng thư ở header, ngôn ngữ."""
    _cache = {}

    def __new__(cls, path):
        key = (os.path.abspath(path), os.path.getmtime(path))
        if key not in cls._cache:
            obj = super().__new__(cls)
            obj._load(path)
            cls._cache[key] = obj
        return cls._cache[key]

    def _load(self, path):
        self.path = path
        self.name = os.path.basename(path)
        with zipfile.ZipFile(path) as z:
            self.root = etree.fromstring(z.read("word/document.xml"))
            hdr = []
            for n in sorted(x for x in z.namelist() if re.match(r"word/header\d*\.xml$", x)):
                r = etree.fromstring(z.read(n))
                hdr.append("\n".join(_ptext(p) for p in r.iter(W + "p")))
        self.header = "\n".join(hdr)
        self.body = self.root.find(W + "body")
        self.seq = [el for el in self.body if el.tag in (W + "tbl", W + "p")]
        self.tables = [el for el in self.seq if el.tag == W + "tbl"]
        self.grids = [N.table_grid(t) for t in self.tables]
        self.paras = [_ptext(el).strip() for el in self.seq if el.tag == W + "p"]
        self.all_paras = [_ptext(p).strip() for p in self.body.iter(W + "p")]
        low = self.name.lower()
        self.is_bckq = "bckq" in low
        self.is_tem = "tem" in low and not self.is_bckq
        m = CERT_RE.search(self.header)
        self.cert = m.group(1) if m else None
        self.en = not self.is_bckq and (bool(re.search(r"(^|[ ._-])(en|eng|e)([ ._-]|$)", low))
                                        or bool(self.cert and self.cert.upper().endswith("/E"))
                                        or _vi_ratio(" ".join(self.all_paras)) < 0.03)
        m = CODE_RE.search(self.name) or CODE_RE.search(self.header)
        self.code = m.group(0) if m else None

    @property
    def code6(self):
        return self.code[-6:] if self.code else None

    def is_note(self, ti):
        g = self.grids[ti]
        return bool(g) and fold(g[0][0][0]).startswith(("ghi chu", "note"))


def uniq(row):
    """Ô thật của một hàng (bỏ ô gộp ngang lặp lại)."""
    out, seen = [], set()
    for c in row:
        if id(c[2]) not in seen:
            seen.add(id(c[2]))
            out.append(c)
    return out


def dates_in(s):
    out = []
    for d, m, y in DATE_RE.findall(s or ""):
        try:
            out.append(dt.date(int(y), int(m), int(d)))
        except ValueError:
            pass
    return out


def fmt(d):
    return d.strftime("%d/%m/%Y") if d else "-"


def _one(s, n=60):
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= n else s[:n - 1] + "…"


def table0(doc):
    """Các trường Table 0: pyc (ngày PYC), dates (ngày giám định / thực hiện), equip (dòng thiết bị), scope, basis,
    so (số BCKQ)."""
    out = dict(pyc=None, dates=[], equip=[], scope="", basis="", so="", time_text="")
    if not doc.grids:
        return out
    cur = None
    for row in doc.grids[0]:
        cells = uniq(row)
        texts = [c[0] for c in cells]
        if not any(t.strip() for t in texts):
            continue
        first = texts[0].strip()
        if first.startswith(("-", "–", "•")) and cur == "equip":
            out["equip"] += [x for x in first.split("\n") if x.strip()]
            continue
        lab = fold(first)
        rest = [t for t in texts[1:] if t.strip() and t.strip() != ":"]
        val = rest[-1] if rest else ""
        if re.match(r"(giay yeu cau|phieu yeu cau|inspection application|application no)", lab):
            d = dates_in(val or first)
            out["pyc"] = d[0] if d else None
            cur = None
        elif re.match(r"(thoi gian (giam dinh|thuc hien)|inspection time|time of inspection)", lab):
            out["dates"] = dates_in(val)
            out["time_text"] = val
            cur = None
        elif re.match(r"(thiet bi su dung|equipment)", lab):
            out["equip"] += [x for x in val.split("\n") if x.strip()]
            cur = "equip"
        elif re.match(r"(noi dung yeu cau|inspection request content)", lab):
            out["scope"] = val
            cur = None
        elif re.match(r"(can cu|applicable standard|basis)", lab):
            out["basis"] = val
            cur = "basis"
        elif re.match(r"so\s*:?$", lab):
            out["so"] = val
            cur = None
        else:
            cur = None if not first.startswith("-") else cur
    out["equip"] = [y for x in out["equip"] for y in re.split(r";\s*(?=[-–•])", x)]
    out["equip"] = [re.sub(r"^[-–•]\s*", "", x).strip().rstrip(";.").strip() for x in out["equip"]]
    out["equip"] = [x for x in out["equip"] if x]
    return out


def _eq_key(line):
    try:
        from Core.Tools.equipment_names import match_key
        k = match_key(line)
    except Exception:
        k = None
    return k or re.sub(r"[^a-z0-9]", "", fold(line))


def _in_catalog(line):
    try:
        from Core.Tools.equipment_names import match_key
        return bool(match_key(line))
    except Exception:
        return False


# ---------------------------------------------------------------------------------------------------------------
# Số liệu theo ngôn ngữ
# ---------------------------------------------------------------------------------------------------------------
_SP = "[   ]"
NUM_VN = re.compile(rf"(?<![\d,.])\d{{1,3}}(?:{_SP}\d{{3}})+(?:,\d+)?(?![\d,])|\d+(?:,\d+)?")
NUM_EN = re.compile(rf"(?<![\d,.])\d{{1,3}}(?:[,   ]\d{{3}})+(?:\.\d+)?(?![\d.])|\d+(?:\.\d+)?")


def nums(text, en):
    """Số trong ô -> giá trị (đọc theo dấu thập phân của ngôn ngữ): '10 200' / '10,200' (EN) -> 10200, '0,56' -> 0.56."""
    out = []
    for m in (NUM_EN if en else NUM_VN).finditer(SUPMARK.sub("", nfc(text))):
        s = re.sub(_SP, "", m.group())
        s = s.replace(",", "") if en else s.replace(",", ".")
        try:
            out.append(round(float(s), 6))
        except ValueError:
            pass
    return out


def digit_runs(text, en):
    """Dãy chữ số của ô sau khi gộp nhóm nghìn ('10 200', EN '10,200' -> 10200): '0,56' (VN) và '0.56' (EN) cùng ra
    [0, 56]; mã chuẩn 'CC002.4', 'EPA 200.8' giống nhau ở hai bản -> so VN / EN không phụ thuộc dấu thập phân."""
    t = SUPMARK.sub("", nfc(text))
    grp = lambda m: m.group(1) + re.sub(r"[ ,\u00a0\u202f]", "", m.group(2))
    t = re.sub(rf"(?<![\d,.])(\d{{1,3}})((?:{_SP}\d{{3}})+)(?![\d])", grp, t)
    if en:
        t = re.sub(r"(?<![\d,.])(\d{1,3})((?:,\d{3})+)(?![\d])", grp, t)
    return [int(x) for x in re.findall(r"\d+", t)]


def en2vn(s):
    """Chữ số EN -> cách viết VN (để dùng chung hàm đánh giá): '10,200' -> '10 200', '0.56' -> '0,56'."""
    s = re.sub(r"(\d),(\d{3})(?!\d)", r"\1 \2", s)
    s = re.sub(r"(\d),(\d{3})(?!\d)", r"\1 \2", s)
    return re.sub(r"(\d)\.(\d)", r"\1,\2", s)


VERDICT = {"dat": True, "pass": True, "passed": True, "phu hop": True, "comply": True, "complied": True,
           "complies": True, "khong dat": False, "fail": False, "failed": False, "khong phu hop": False,
           "not comply": False, "did not comply": False, "not complied": False, "non-compliant": False}


def verdict(text):
    t = fold(text).strip(" .;")
    if t in ("-", "", "- - - -"):
        return None
    return VERDICT.get(t, "?")


VALUE_CELL_SKIP = re.compile(r"epa|method|smeww|tcvn|iso|astm|aoac|qcvn|niosh|osha|sop|\bhd\b|en \d|tieu chuan")


def _value_cell(text):
    t = fold(text)
    return bool(re.search(r"\d", t)) and len(t) <= 30 and not VALUE_CELL_SKIP.search(t)


# ---------------------------------------------------------------------------------------------------------------
# 1. VN ↔ EN
# ---------------------------------------------------------------------------------------------------------------
def en_pair(vn_path):
    d, b = os.path.split(vn_path)
    m = re.match(r"^(Q3\d{2}[A-D]\d{6}(?:\.\d{2})?)\.docx$", b, re.I)      # tên DocHub (16/12/2026)
    if m and os.path.isfile(os.path.join(d, m.group(1) + "-EN.docx")):
        return os.path.join(d, m.group(1) + "-EN.docx")
    for rx in (r"(^|[ ._-])viet([ ._-])", r"(^|[ ._-])vn([ ._-])", r"(^|[ ._-])vi([ ._-])"):
        cand = re.sub(rx, r"\1en\2", b, count=1, flags=re.I)
        if cand != b and os.path.isfile(os.path.join(d, cand)):
            return os.path.join(d, cand)
    return None


ROMAN = {"i": "1", "ii": "2", "iii": "3", "iv": "4"}


def _roman(t):
    """'class II' / 'cấp II' -> 'class 2' (tủ ATSH cấp 2 = Biosafety cabinet class II)."""
    return re.sub(r"\b(class|cap|cấp|grade|type)\s+(I{1,3}|IV)\b", lambda m: f"{m.group(1)} {ROMAN[m.group(2).lower()]}",
                  t, flags=re.I)


UNIT_RE = re.compile(r"[a-zà-ỹđµμ°%]+\s*/\s*[a-zà-ỹđ0-9³²]+|\b(lux|dba|db|µm|μm|um|cfu|ppm|ppb|mg|ml|m2|m3|m²|m³|m|"
                     r"pa|bar|rh|ntu|tcu|class|grade|gmp|iso|ph|°c|oc|"
                     r"mau|samples?|vi tri|locations?|diem|points?|lan|times|hat|particles?)\b", re.I)   # danh từ đếm: '00 mẫu' ↔ '00'


def _numeric_cell(t):
    """Ô số liệu (số + đơn vị), không phải ô chữ có lẫn số ('Phòng đóng gói cấp 1' ↔ 'Primary packaging room',
    địa chỉ, tên vị trí) — chữ trong ô chữ dịch khác nhau nên không so số."""
    s = UNIT_RE.sub(" ", fold(SUPMARK.sub("", nfc(t))))
    letters = sum(c.isalpha() for c in s)
    digits = sum(c.isdigit() for c in s)
    return digits > 0 and letters <= max(2, digits)


def _table_sig(doc, ti):
    """[(Counter số liệu, [đậm…], [kết luận…])] mỗi hàng của bảng ti (số chỉ lấy ở ô số liệu — _numeric_cell)."""
    rows = []
    for row in doc.grids[ti]:
        cells = uniq(row)
        ns, bold, verd = [], [], []
        for t, b, _tc in cells:
            t = _roman(t)
            # '- Số Serial: 524227' ↔ '- Serial: 524227': bỏ nhãn (không chứa số) trước dấu ':', so phần giá trị
            t = re.sub(r"^\s*[-–•]?\s*[^\d:\n]*[^\W\d][^\d:\n]*:\s*", "", t)
            v = digit_runs(t, doc.en) if _numeric_cell(t) else []
            ns += v
            if v and ti:
                bold.append(b)
            vd = verdict(t)
            if vd in (True, False):
                verd.append(vd)
        rows.append((Counter(ns), bold, verd))
    return rows


def _fmt_counter(c):
    return ", ".join(f"{k:g}" + (f"×{n}" if n > 1 else "") for k, n in sorted(c.items()))


def _para_verdicts(doc):
    t = " ".join(fold(p) for p in doc.paras)
    if doc.en:
        neg = len(re.findall(r"\b(did not|does not|do not|not) compl(y|ied|ies)\b|non-complian", t))
    else:
        # nước: '+ Thông số / Chỉ tiêu không đạt: …' ↔ '+ Non-compliant parameter: …'
        neg = len(re.findall(r"\bkhong phu hop\b|\b(?:thong so|chi tieu) khong dat\b", t))
    return neg


def decimal_style(doc):
    """Dấu thập phân sai ngôn ngữ trong ô số liệu (bảng sau Table 0)."""
    bad = []
    for ti, g in enumerate(doc.grids):
        if ti == 0:
            continue
        for row in g:
            for t, _b, _tc in uniq(row):
                if not _value_cell(t) or not _numeric_cell(t):     # bỏ ô chữ ('Model: SafeMate ECO+ 1.5')
                    continue
                s = SUPMARK.sub("", nfc(t))
                if doc.en:
                    hit = re.search(r"(?<![\w.,])\d+,(\d{1,2}|\d{4,})(?![\d])", s)
                else:
                    hit = re.search(r"(?<![A-Za-z\d.,])\d+\.\d+(?![\d])", s)
                if hit:
                    bad.append(_one(t, 30))
    if bad:
        want = "dấu chấm (EN)" if doc.en else "dấu phẩy (VN)"
        return [f"[Decimal Separator] {doc.name}: ô số liệu sai dấu thập phân — phải {want} (AGENTS mục 6): "
                + "; ".join(sorted(set(bad))[:6])]
    return []


def vn_en(vn_path):
    issues, warns = [], []
    en_path = en_pair(vn_path)
    if not en_path:
        return issues, warns
    a, b = Doc(vn_path), Doc(en_path)
    if len(a.grids) != len(b.grids):
        issues.append(f"[VN EN Mismatch] số bảng VN {len(a.grids)} ≠ EN {len(b.grids)} ({b.name}) — bản EN thiếu / thừa "
                      "bảng (AGENTS mục 6, 9).")
    for ti in range(min(len(a.grids), len(b.grids))):
        sa, sb = _table_sig(a, ti), _table_sig(b, ti)
        where = "Table 0" if ti == 0 else f"bảng {ti}"
        ca = sum((r[0] for r in sa), Counter())
        cb = sum((r[0] for r in sb), Counter())
        if ca != cb:
            only_a, only_b = ca - cb, cb - ca
            issues.append(f"[VN EN Mismatch] {where}: số liệu VN ≠ EN — chỉ VN có: {_fmt_counter(only_a) or '-'}; chỉ EN có: "
                          f"{_fmt_counter(only_b) or '-'} (AGENTS mục 6).")
            continue
        if len(sa) != len(sb):
            issues.append(f"[VN EN Mismatch] {where}: VN {len(sa)} hàng ≠ EN {len(sb)} hàng (AGENTS mục 9).")
            continue
        diff = [i for i, (x, y) in enumerate(zip(sa, sb)) if x[0] != y[0]]
        if diff and ti:
            issues.append(f"[VN EN Mismatch] {where}: số liệu lệch hàng (cùng tổng, khác hàng) ở hàng "
                          f"{', '.join(str(i + 1) for i in diff[:6])} — kiểm thứ tự dòng EN.")
        bdiff = [i for i, (x, y) in enumerate(zip(sa, sb)) if ti and x[1] != y[1] and x[0] == y[0]]
        if bdiff:
            issues.append(f"[VN EN Mismatch] {where}: in đậm khác nhau ở hàng {', '.join(str(i + 1) for i in bdiff[:6])} "
                          "(giá trị không đạt in đậm ở cả hai bản — AGENTS mục 3).")
        vdiff = [i for i, (x, y) in enumerate(zip(sa, sb)) if x[2] != y[2]]
        if vdiff:
            issues.append(f"[VN EN Mismatch] {where}: kết luận Đạt / Pass khác nhau ở hàng "
                          f"{', '.join(str(i + 1) for i in vdiff[:6])}.")
    na, nb = _para_verdicts(a), _para_verdicts(b)
    if na != nb:
        issues.append(f"[VN EN Mismatch] câu Đánh giá: VN có {na} lần 'không phù hợp', EN có {nb} lần 'did not comply'.")
    issues += decimal_style(b)
    # PDF: số trang, vị trí tiêu đề mục
    pa, pb = tbkq_pdf(vn_path), tbkq_pdf(en_path)
    if pa and pb and _fresh(pa, vn_path) and _fresh(pb, en_path):
        try:
            la, lb = _pdf_outline(pa), _pdf_outline(pb)
            if la[0] != lb[0]:
                issues.append(f"[VN EN Mismatch] PDF VN {la[0]} trang ≠ EN {lb[0]} trang ({os.path.basename(pa)}, "
                              f"{os.path.basename(pb)}) — chỉnh cho VN = EN (AGENTS mục 9).")
            else:
                moved = [f"{h} (VN tr.{la[1][h]}, EN tr.{lb[1][h]})" for h in la[1] if h in lb[1] and la[1][h] != lb[1][h]]
                if moved:
                    warns.append("[VN EN Page Break] mục bắt đầu ở trang khác nhau: " + "; ".join(moved[:5])
                                 + " — VN và EN phải ngắt trang cùng chỗ (AGENTS mục 9).")
        except Exception as e:
            warns.append(f"[VN EN Page Skipped] {type(e).__name__}: {e}")
    return issues, warns


def _fresh(pdf, docx):
    return os.path.getmtime(pdf) + 1 >= os.path.getmtime(docx)


def _pdf_outline(pdf):
    """(số trang, {tiêu đề mục đánh số: trang}) — bỏ trang bìa."""
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    heads = {}
    with pymupdf.open(pdf) as d:
        n = d.page_count
        for i, page in enumerate(d):
            if i == 0:
                continue
            for line in page.get_text().splitlines():
                m = re.match(r"^\s*([1-9]\d?(?:\.[1-9]\d?){1,3})\.?\s+([A-ZĐÀ-Ỹ][^\s]{2,})", nfc(line))
                if m and m.group(1) not in heads:
                    heads[m.group(1)] = i + 1
    return n, heads


def odoo_name(cert):
    m = re.match(r"(Q3\d{2}[A-D]\d{6})(?:/(\d+))?(/E)?", cert or "")
    if not m:
        return None
    return m.group(1) + (f".{int(m.group(2)):02d}" if m.group(2) else "") + ("-EN" if m.group(3) else "") + ".pdf"


def _squash(s):
    return re.sub(r"[^a-z0-9]", "", fold(s))


def tbkq_pdf(docx):
    """PDF xuất từ DOCX trong `pdf\\`: cùng tên, hoặc tên Odoo theo số chứng thư ở header (AGENTS mục 1). Hai chứng thư
    cùng số (139329 tủ /1, nước /1) -> chọn PDF có dòng "Nội dung yêu cầu" của chính DOCX này."""
    d = os.path.dirname(os.path.abspath(docx))
    stem = os.path.splitext(os.path.basename(docx))[0] + ".pdf"
    for base in (d, os.path.dirname(d)):
        if os.path.isfile(os.path.join(base, "pdf", stem)):
            return os.path.join(base, "pdf", stem)
    try:
        doc = Doc(docx)
    except Exception:
        return None
    name = odoo_name(doc.cert)
    if not name:
        return None
    sig = _squash(table0(doc)["scope"])[:40]
    for base in (d, os.path.dirname(d)):
        cand = os.path.join(base, "pdf", name)
        if os.path.isfile(cand):
            if sig:
                try:
                    try:
                        import pymupdf
                    except ImportError:
                        import fitz as pymupdf
                    with pymupdf.open(cand) as p:
                        if sig not in _squash(p[0].get_text()):
                            return None
                except Exception:
                    pass
            return cand
    return None


# ---------------------------------------------------------------------------------------------------------------
# 3. Ngưỡng tiêu chuẩn, đánh giá
# ---------------------------------------------------------------------------------------------------------------
_STD = None


def std_library():
    global _STD
    if _STD is None:
        import yaml
        with open(LIB_PATH, encoding="utf-8") as fh:
            _STD = yaml.safe_load(fh)
    return _STD


def _clean(s, en=False):
    s = SUPMARK.sub("", nfc(s or "")).replace(" ", " ").replace(" ", " ")
    s = re.sub(r"\s*\(\d\)\s*$", "", s)
    return en2vn(s) if en else s


def evaluate(result, limit, en=False):
    """True / False / None (không đánh giá được). Thêm 'Class n' (ISO 8573-1) vào nguong.evaluate."""
    r, l = _clean(result, en), _clean(limit, en)
    ml = re.search(r"\bclass\s*(\d)\b", fold(l))
    if ml:
        mr = re.search(r"\bclass\s*(\d)\b", fold(r))
        return int(mr.group(1)) <= int(ml.group(1)) if mr else None
    try:
        return N.evaluate(r, l)
    except Exception:
        return None


def _notes_after(doc, ti):
    """{số ghi chú: chữ} của bảng Ghi chú ngay sau bảng ti (ghi chú ⁽ⁿ⁾ / (n) …)."""
    out = {}
    for tj in range(ti + 1, min(ti + 3, len(doc.grids))):
        if not doc.is_note(tj):
            continue
        text = "\n".join(c[0] for row in doc.grids[tj] for c in uniq(row))
        text = nfc(text).translate(str.maketrans("⁽⁾¹²³⁴⁵⁶⁷⁸⁹", "()123456789"))
        parts = re.split(r"\((\d)\)", text)
        for k in range(1, len(parts) - 1, 2):
            out[parts[k]] = (out.get(parts[k], "") + " " + parts[k + 1]).strip()
        break
    return out


def _marker(s):
    m = re.search(r"⁽([¹²³⁴⁵⁶⁷⁸⁹])⁾|\((\d)\)\s*$", nfc(s or ""))
    if not m:
        return None
    return m.group(1).translate(str.maketrans("¹²³⁴⁵⁶⁷⁸⁹", "123456789")) if m.group(1) else m.group(2)


def _lim_key(s, en=False):
    """'≥ 0,40 m/s ⁽¹⁾' -> ('≥', 0.4); '(0,25-0,50) m/s' -> ('-', 0.25, 0.5)."""
    t = fold(_clean(s, en)).replace("–", "-").replace("—", "-")
    t = re.sub(r"(\d) (\d{3})(?!\d)", r"\1\2", t)
    m = re.search(r"(\d+(?:,\d+)?)\s*-\s*(\d+(?:,\d+)?)", t)
    if m:
        return ("-", float(m.group(1).replace(",", ".")), float(m.group(2).replace(",", ".")))
    m = re.search(r"(<=|>=|≤|≥|<|>)?\s*(\d+(?:,\d+)?)", t)
    if not m:
        return None
    op = {"<=": "≤", ">=": "≥", "<": "≤", ">": "≥"}.get(m.group(1) or "", m.group(1) or "≤")
    return (op, float(m.group(2).replace(",", ".")))


def assess_tables(doc):
    """Bảng có cột Kết quả + Mức + Đánh giá: [(ti, [dict(name, result, limit, verdict_text, bold, ri)])]."""
    out = []
    for ti, g in enumerate(doc.grids):
        if ti == 0 or len(g) < 2:
            continue
        hi = None
        for i, row in enumerate(g[:2]):
            heads = [fold(c[0]) for c in row]
            if any(h.startswith(("ket qua", "result")) for h in heads) and \
                    any(h.startswith(("danh gia", "assessment", "evaluation")) for h in heads):
                hi = i
                break
        if hi is None:
            continue
        heads = [fold(c[0]) for c in g[hi]]
        c_res = next(k for k, h in enumerate(heads) if h.startswith(("ket qua", "result")))
        c_ev = max(k for k, h in enumerate(heads) if h.startswith(("danh gia", "assessment", "evaluation")))
        c_lim = next((k for k in range(c_res + 1, c_ev) if N.HEAD_LIM.search(heads[k]) or "muc" in heads[k]), None)
        c_name = next((k for k, h in enumerate(heads[:c_res]) if re.search(r"chi tieu|thong so|parameter|noi dung", h)),
                      max(0, c_res - 1))
        if c_lim is None:
            continue
        rows, seen = [], set()
        for ri, row in enumerate(g[hi + 1:], hi + 1):
            if len(row) <= c_ev:
                continue
            res = row[c_res]
            if res[2] is row[c_name][2] or res[2] is row[c_ev][2] or id(res[2]) in seen:
                continue
            seen.add(id(res[2]))
            rows.append(dict(name=row[c_name][0], result=res[0], bold=res[1], limit=row[c_lim][0],
                             verdict_text=row[c_ev][0], ri=ri))
        if rows:
            out.append((ti, rows))
    return out


def _std_rows(doc):
    """Dòng chỉ tiêu tủ có ghi chú nguồn mức là tiêu chuẩn trong thư viện -> [(std, chỉ tiêu thư viện, row)]."""
    lib = std_library().get("tu", {})
    out = []
    for ti, rows in assess_tables(doc):
        notes = _notes_after(doc, ti)
        for r in rows:
            mk = _marker(r["limit"])
            note = notes.get(mk, "") if mk else ""
            if not note or re.search(r"nha san xuat|manufacturer|cung cap|provided|khach hang|customer", fold(note)):
                continue
            for std, d in lib.items():
                if fold(std.split(":")[0]) not in fold(note).replace(" ", " "):
                    continue
                for p in d.get("chi_tieu", []):
                    if re.search(p["khop"], fold(r["name"])):
                        out.append((std, p, r, ti, notes))
                        break
    return out


def iso_class_of(note):
    m = re.search(r"iso\s*(?:class\s*)?(\d)\b", fold(note))
    return int(m.group(1)) if m else None


def _size_of(text):
    m = re.search(r"d\s*(?:≥|>=|>)\s*(\d+(?:[.,]\d+)?)", fold(text))
    return float(m.group(1).replace(",", ".")) if m else None


def _num(text, en=False):
    op, v = N.parse_value(_clean(text, en))
    return v


def limits(path):
    """Mức tủ theo EN 12469 / SEFA, hạt theo ISO 14644-1 / GMP, phân loại ISO 8573-1, cột Đánh giá + in đậm, dòng
    giới hạn của bảng phòng sạch / khí nén + câu Đánh giá."""
    doc = Doc(path)
    issues, warns = [], []
    lib = std_library()
    # --- 3a. mức tủ theo tiêu chuẩn (ghi chú ⁽ⁿ⁾ của ô mức nêu tiêu chuẩn)
    for std, p, r, ti, notes in _std_rows(doc):
        got = _lim_key(r["limit"], doc.en)
        wants = [p["muc"]] + list(p.get("muc_khac", []))
        if got and not any(_lim_key(w) == got for w in wants):
            issues.append(f"[Limit Mismatch] '{_one(r['name'])}' ghi mức '{_one(_clean(r['limit']))}', {std} quy định "
                          f"'{p['muc']}' ({p.get('khoa')}) — sửa mức, hoặc ghi chú đúng nguồn (NSX / khách hàng) "
                          "(AGENTS mục 8C).")
    # --- 3b. hạt bụi trong bảng đánh giá tủ: mức theo cấp ISO ở ghi chú
    iso = lib.get("iso_14644_1", {})
    for ti, rows in assess_tables(doc):
        notes = _notes_after(doc, ti)
        for r in rows:
            size = _size_of(r["name"])
            if size is None or _clean(r["limit"]).strip() in ("", "-"):
                continue
            mk = _marker(r["limit"])
            cls = iso_class_of(notes.get(mk, "")) if mk else None
            if cls is None or "iso 14644" not in fold(notes.get(mk, "")):
                continue
            want = iso.get(cls, {}).get(size)
            got = _num(r["limit"], doc.en)
            if want is None:
                # vd tủ BSC d ≥ 5 µm '≤ 29' với ghi chú ISO 5 — người dùng chốt 08/12/2026: ô mức và Đánh giá ghi "-"
                issues.append(f"[Limit Mismatch] '{_one(r['name'])}': ISO {cls} (ISO 14644-1:2015) không quy định cỡ "
                              f"{size:g} µm nhưng chứng thư ghi mức '{_one(_clean(r['limit']))}' — ghi '-' ở ô mức và "
                              "Đánh giá (dựng lại).")
            elif got is not None and abs(got - want) > 0.5:
                issues.append(f"[Limit Mismatch] '{_one(r['name'])}' ghi '{_one(_clean(r['limit']))}', ISO 14644-1:2015 "
                              f"cấp ISO {cls} là ≤ {want:,.0f}".replace(",", " ") + " hạt/m³.")
    # --- 3c. cột Đánh giá + in đậm
    for ti, rows in assess_tables(doc):
        for r in rows:
            v = evaluate(r["result"], r["limit"], doc.en)
            said = verdict(r["verdict_text"])
            if v is None or said == "?":
                continue
            if said is None:
                warns.append(f"[Assessment Check] '{_one(r['name'])}' = '{_one(r['result'], 30)}', mức "
                             f"'{_one(_clean(r['limit']), 30)}' tính ra {'đạt' if v else 'không đạt'} nhưng cột Đánh giá "
                             "ghi '-'.")
                continue
            if v != said:
                issues.append(f"[Assessment Mismatch] '{_one(r['name'])}' = '{_one(r['result'], 30)}' so mức "
                              f"'{_one(_clean(r['limit']), 30)}' -> {'đạt' if v else 'không đạt'}, cột Đánh giá ghi "
                              f"'{_one(r['verdict_text'], 20)}'.")
            if v is False and not r["bold"]:
                issues.append(f"[Assessment Mismatch] '{_one(r['name'])}' = '{_one(r['result'], 30)}' không đạt nhưng chưa "
                              "in đậm (AGENTS mục 3).")
            if v is True and r["bold"]:
                issues.append(f"[Assessment Mismatch] '{_one(r['name'])}' = '{_one(r['result'], 30)}' đạt nhưng đang in đậm.")
    # --- 3d. bảng có dòng giới hạn / mức yêu cầu (phòng sạch, khí nén)
    i2, w2 = _limit_row_tables(doc, lib)
    issues += i2
    warns += w2
    # --- 3e. phân loại ISO 8573-1 (khí nén)
    issues += _iso8573(doc, lib.get("iso_8573_1", {}))
    return issues, warns


LIMROW = re.compile(r"^(gioi han|muc quy dinh|muc yeu cau|muc cho phep|muc khuyen nghi|limit|threshold|required|"
                    r"specified|permissible|maximum)")


def _state_before(doc, ti):
    """Trạng thái phòng (nghỉ / hoạt động) theo tiêu đề / đoạn gần nhất trước bảng ti."""
    idx = doc.seq.index(doc.tables[ti])
    for el in reversed(doc.seq[:idx]):
        if el.tag != W + "p":
            continue
        t = fold(_ptext(el))
        if re.search(r"trang thai nghi|at rest|\bnghi\b", t):
            return "nghi"
        if re.search(r"trang thai hoat dong|in operation|dang hoat dong", t):
            return "hoat_dong"
    return None


def _assessment_after(doc, ti):
    """Câu Đánh giá ngay sau bảng ti (bỏ bảng Ghi chú): chữ sau 'Đánh giá:' tới bảng / tiêu đề kế tiếp."""
    idx = doc.seq.index(doc.tables[ti])
    got, out = False, []
    for el in doc.seq[idx + 1:]:
        if el.tag == W + "tbl":
            if got:
                break
            g = N.table_grid(el)
            if g and fold(g[0][0][0]).startswith(("ghi chu", "note")):
                continue
            break
        t = _ptext(el).strip()
        if not t:
            continue
        f = fold(t)
        if f.startswith(("danh gia", "assessment")):
            got = True
            rest = re.sub(r"^(danh gia|assessment)\s*:?", "", f).strip()
            if rest:
                out.append(rest)
            continue
        if got:
            if re.match(r"^\d+(\.\d+)*\.?\s", f) or (len(f) < 80 and not f.endswith(".")) and out:
                break
            out.append(f)
    return " ".join(out) if got else None


def _limit_row_tables(doc, lib):
    issues, warns = [], []
    iso, gmp = lib.get("iso_14644_1", {}), lib.get("gmp", {})
    for ti, g in enumerate(doc.grids):
        if ti == 0 or doc.is_note(ti) or len(g) < 2:
            continue
        heads = [fold(c[0]) for c in g[0]]
        if any(h.startswith(("danh gia", "assessment")) for h in heads):
            continue
        any_fail, any_eval, start = False, False, 1
        for li, row in enumerate(g):
            lab = fold(row[0][0])
            if not LIMROW.match(lab) or li == 0:
                continue
            block = g[start:li]
            start = li + 1
            label_tc = row[0][2]
            # dòng trung bình ("Trung bình", "Tốc độ trung bình", "Average …") — mức áp cho trung bình, không cho từng vị trí
            avg = [r for r in block if any(re.search(r"\btrung binh\b|\baverage\b", fold(c[0])) and not re.search(r"\d", c[0])
                                           for c in r[:2])]
            data = avg or block
            for k, cell in enumerate(row):
                if cell[2] is label_tc or (k and cell[2] is row[k - 1][2]):
                    continue
                lim = cell[0]
                if not re.search(r"\d|class", fold(lim)) or _clean(lim).strip() == "-":
                    continue
                # dòng giới hạn hạt theo cấp ISO / GMP
                size = None
                for hr in g[:3]:
                    if k < len(hr):
                        size = _size_of(hr[k][0]) or size
                m_iso = re.search(r"\biso\s*(?:class\s*)?(\d)\b", lab)
                m_gmp = re.search(r"\bgmp\b.*?\b(?:grade|cap)\s*([a-d])\b|\bcap\s*([a-d])\b", lab)
                if size is not None and (m_iso or m_gmp):
                    got = _num(lim, doc.en)
                    if m_iso:
                        want = [iso.get(int(m_iso.group(1)), {}).get(size)]
                        src = f"ISO {m_iso.group(1)} (ISO 14644-1:2015)"
                    else:
                        gr = (m_gmp.group(1) or m_gmp.group(2)).upper()
                        st = _state_before(doc, ti)
                        sts = [st] if st else ["nghi", "hoat_dong"]
                        want = [gmp.get(s, {}).get(gr, {}).get(size) for s in sts]
                        want += [gmp.get("muc_khac", {}).get(s, {}).get(gr, {}).get(size, "x") for s in sts]
                        want = [w for w in want if w != "x"]
                        src = f"GMP cấp {gr}" + (f" trạng thái {'nghỉ' if st == 'nghi' else 'hoạt động'}" if st else "")
                    if got is not None and want and not any(w is not None and abs(got - w) <= 0.5 for w in want):
                        exp = " / ".join(f"{w:,.0f}".replace(",", " ") for w in want if w is not None) or "không quy định"
                        issues.append(f"[Limit Mismatch] bảng {ti}: giới hạn d ≥ {size:g} µm ghi '{_one(lim, 20)}', "
                                      f"{src} là {exp} hạt/m³ (AGENTS mục 8C).")
                for r in data:
                    if k >= len(r) or r[k][2] is label_tc:
                        continue
                    val = r[k][0]
                    if not re.search(r"\d|class", fold(val)) or "……" in val:
                        continue
                    v = evaluate(val, lim, doc.en)
                    if v is None:
                        continue
                    any_eval = True
                    if v is False:
                        any_fail = True
                        if not r[k][1]:
                            issues.append(f"[Assessment Mismatch] bảng {ti} '{_one(r[0][0], 30)}': '{_one(val, 20)}' vượt "
                                          f"mức '{_one(_clean(lim), 20)}' nhưng chưa in đậm (AGENTS mục 3).")
                    elif r[k][1] and not avg:
                        issues.append(f"[Assessment Mismatch] bảng {ti} '{_one(r[0][0], 30)}': '{_one(val, 20)}' đạt mức "
                                      f"'{_one(_clean(lim), 20)}' nhưng đang in đậm.")
        if not any_eval:
            continue
        said = _assessment_after(doc, ti)
        if said is None:
            continue
        neg = bool(re.search(r"khong phu hop|not compl|non-complian", said))
        if any_fail and not neg:
            issues.append(f"[Assessment Mismatch] bảng {ti}: có giá trị vượt mức nhưng câu Đánh giá không nêu 'không phù "
                          f"hợp': '{_one(said, 90)}'.")
        if not any_fail and neg:
            issues.append(f"[Assessment Mismatch] bảng {ti}: mọi giá trị đạt mức nhưng câu Đánh giá ghi 'không phù hợp': "
                          f"'{_one(said, 90)}'.")
    return issues, warns


def _class_of(value, table, lower_better=True):
    for c in sorted(table):
        if value <= table[c] + 1e-9:
            return int(c)
    return None


def _iso8573(doc, lib):
    issues = []
    for ti, g in enumerate(doc.grids):
        if ti == 0 or doc.is_note(ti) or len(g) < 2:
            continue
        hdr = [" ".join(fold(g[i][k][0]) for i in range(min(2, len(g)))) for k in range(len(g[0]))]
        c_cls = next((k for k, h in enumerate(hdr) if "phan loai" in h or "class" in h and "quality" in h), None)
        if c_cls is None:
            continue
        kind, cols = None, {}
        if any("tong dau" in h or "total oil" in h for h in hdr):
            kind = "dau"
            cols = {k: None for k, h in enumerate(hdr) if ("tong dau" in h or "total oil" in h) and k != c_cls}
        elif any(re.search(r"diem suong t1|dew point t1|pressure dew", h) for h in hdr):
            kind = "suong"
            cols = {k: None for k, h in enumerate(hdr) if re.search(r"diem suong t1|dew point t1|pressure dew", h)}
            # có cột T2 (quy về 7 bar, 20 °C — ISO 8573-3): phân loại theo T2 như bộ dựng / phiếu tính toán
            t2 = {k: None for k, h in enumerate(hdr) if re.search(r"diem suong t2|dew point t2", h)}
            cols = t2 or cols
        else:
            for k, h in enumerate(hdr):
                ns = re.findall(r"(\d+(?:[.,]\d+)?)\s*(?:µm|um|μm)", h)
                if len(ns) >= 2 and k != c_cls:
                    a, b = (float(x.replace(",", ".")) for x in ns[:2])
                    cols[k] = f"{a:g}-{b:g}"
            kind = "hat" if cols else None
        if not kind:
            continue
        for row in g[1:]:
            if len(row) <= c_cls or LIMROW.match(fold(row[0][0])):
                continue
            stated = re.search(r"\bclass\s*(\d)\b", fold(row[c_cls][0]))
            if not stated or row[c_cls][2] is row[0][2]:
                continue
            vals = {}
            for k in cols:
                if k < len(row) and row[k][2] is not row[c_cls][2]:
                    t = _clean(row[k][0], doc.en)
                    op, v = N.parse_value(t)
                    if v is not None:
                        vals[k] = v
            if not vals:
                continue
            if kind == "dau":
                calc = _class_of(min(vals.values()), {int(c): v for c, v in lib.get("tong_dau", {}).items()})
            elif kind == "suong":
                v = list(vals.values())[0]
                calc = _class_of(v, {int(c): x for c, x in lib.get("diem_suong", {}).items()})
            else:
                calc = None
                for c in sorted(lib.get("hat", {}), key=int):
                    lim = lib["hat"][c]
                    if all(cols[k] not in lim or vals[k] <= lim[cols[k]] for k in vals):
                        calc = int(c)
                        break
            if calc is not None and calc != int(stated.group(1)):
                issues.append(f"[Class Mismatch] bảng {ti} '{_one(row[0][0], 25)}': ghi Class {stated.group(1)}, tính lại "
                              f"theo ISO 8573-1:2010 là Class {calc}.")
    return issues


# ---------------------------------------------------------------------------------------------------------------
# 4. Giấy hiệu chuẩn
# ---------------------------------------------------------------------------------------------------------------
CAL_QUERY = {   # mã máy (equipment_names) -> chữ tìm trong model / tên của giấy (bỏ dấu, bỏ cách, gạch)
    "kanomax_6501": "6501", "kanomax_6533": "6533", "temptop_pmd371": "pmd371", "sato_sk170gt": "sk170gt",
    "tsi_8380": "8380", "tsi_8375": "8375", "ati_6d_2i": "photometer2i|^2i$", "testo_440": "440",
    "rion_nl53": "nl53", "extech_sdl470": "sdl470", "aerotrak_9350": "9350", "aerotrak_9350_hpd3": "9350",
    "lasair_iii_110": "lasair", "lasair_iii_110_hpd2": "lasair", "testo_625": "625", "testo_420": "420",
    "buck_b30120": "b30120", "cs_dp510": "dp510", "cs_ds400": "ds400", "sas_pinocchio": "pinocchio",
    "mettler_s2": "seven2go", "hach_dr900": "dr900", "hach_dr300": "dr300", "hanna_hi98192": "hi98192",
    "hanna_hi98190": "hi98190", "hanna_hi9142": "hi9142", "hanna_hi93703": "hi93703", "ami_inspector_cond": "^ami",
    "kitagawa_asp1200": "asp1200",
}


def _calib_certs():
    from Core.Tools import calib_library as C
    path = C.LIB_PATH
    if not os.path.isfile(path):      # worktree: thư viện (gitignore) ở repo chính
        p = ROOT
        for _ in range(5):
            p = os.path.dirname(p)
            cand = os.path.join(p, "HieuChuan", "thu_vien_hieu_chuan.json")
            if os.path.isfile(cand):
                path = cand
                break
    if not os.path.isfile(path):
        return None
    return C.load(path)["certificates"]


def _d(s):
    try:
        return dt.datetime.strptime(str(s).strip(), "%d/%m/%Y").date()
    except ValueError:
        return None


def calibration(path):
    doc = Doc(path)
    issues, warns = [], []
    t0 = table0(doc)
    if not t0["dates"] or not t0["equip"]:
        return issues, warns
    certs = _calib_certs()
    if certs is None:
        return issues, [f"[Calibration Check Skipped] chưa có thư viện HieuChuan\\thu_vien_hieu_chuan.json."]
    from Core.Tools.equipment_names import match_key
    for line in t0["equip"]:
        key = match_key(line)
        q = CAL_QUERY.get(key)
        if not q:
            continue
        mine = [c for c in certs if re.search(q, re.sub(r"[^a-z0-9]", "", fold(c.get("model") or "")))
                or re.search(q, re.sub(r"[^a-z0-9]", "", fold(c.get("object") or "")))]
        if not mine:
            warns.append(f"[Calibration Check] chưa có giấy hiệu chuẩn của '{_one(line, 50)}' trong thư viện HieuChuan "
                         "— kiểm tay (AGENTS mục 8C, giấy hiệu chuẩn).")
            continue
        for d in sorted(set(t0["dates"])):
            ok = [c for c in mine if _d(c.get("cal_date")) and _d(c["cal_date"]) <= d
                  and (not _d(c.get("recal_date")) or _d(c["recal_date"]) >= d) and c.get("status") != "không đạt"]
            if not ok:
                last = max((c for c in mine if _d(c.get("cal_date")) and _d(c["cal_date"]) <= d),
                           key=lambda c: _d(c["cal_date"]), default=None)
                info = (f"giấy gần nhất {last['mt_code']} số {last.get('cert_no')} hạn {last.get('recal_date') or '?'}"
                        f"{' (không đạt)' if last.get('status') == 'không đạt' else ''}") if last else "không có giấy trước ngày đo"
                issues.append(f"[Calibration Expired] '{_one(line, 50)}': không có giấy hiệu chuẩn / kiểm định còn hiệu lực "
                              f"ngày đo {fmt(d)} — {info}. Báo người dùng (AGENTS mục 8C).")
    return issues, warns


# ---------------------------------------------------------------------------------------------------------------
# 2. TBKQ ↔ BCKQ ↔ Excel
# ---------------------------------------------------------------------------------------------------------------
def dossier_dir(path):
    p = os.path.dirname(os.path.abspath(path))
    for _ in range(3):
        if os.path.isdir(os.path.join(p, "ThucHien")) or os.path.isdir(os.path.join(p, "TBKQ")):
            return p
        p = os.path.dirname(p)
    return None


def _bckq_files(path):
    d = dossier_dir(path)
    if not d:
        return []
    out = []
    for sub in ("ThucHien",):
        p = os.path.join(d, sub)
        if os.path.isdir(p):
            out += [os.path.join(p, f) for f in sorted(os.listdir(p))
                    if f.lower().startswith("bckq") and f.lower().endswith(".docx") and not f.startswith("~$")]
    return out


def _tbkq_vn_files(path):
    d = dossier_dir(path)
    p = os.path.join(d, "TBKQ") if d else None
    if not p or not os.path.isdir(p):
        return []
    out = []
    for f in sorted(os.listdir(p)):
        if f.lower().endswith(".docx") and not f.startswith("~$") and "tbkq" in f.lower() and \
                not re.search(r"(^|[ ._-])en([ ._-]|$)", f.lower()):
            out.append(os.path.join(p, f))
    return out


def _res_key(s):
    s = SUPMARK.sub("", nfc(s or "")).replace(" ", " ").replace(" ", " ")
    return re.sub(r"\s+", "", fold(s)).rstrip(".;")


def _summary_rows(doc):
    """Bảng tổng hợp đánh giá BCKQ (STT | Chỉ tiêu | Kết quả | Mức | Đánh giá)."""
    out = []
    for ti, rows in assess_tables(doc):
        out += rows
    return out


def _pick_bckq(tb, bckqs):
    t0 = table0(tb)
    eq = {_eq_key(x) for x in t0["equip"]}
    best, score = None, -1
    for p in bckqs:
        try:
            b = Doc(p)
        except Exception:
            continue
        b0 = table0(b)
        num = b0["so"].strip()
        if tb.cert and num and num == tb.cert.replace("/E", ""):
            return b
        if tb.cert and num and "/" in num and num != tb.cert:
            continue
        s = len(eq & {_eq_key(x) for x in b0["equip"]}) + (0.5 if set(t0["dates"]) <= set(b0["dates"]) else 0)
        if s > score:
            best, score = b, s
    return best


def tbkq_bckq(path):
    tb = Doc(path)
    issues, warns = [], []
    bckqs = _bckq_files(path)
    if not bckqs:
        return issues, warns
    b = _pick_bckq(tb, bckqs)
    if b is None:
        return issues, warns
    t0, b0 = table0(tb), table0(b)
    # thiết bị: TBKQ ⊆ BCKQ (BCKQ gộp = hợp các chứng thư)
    beq = {_eq_key(x) for x in b0["equip"]}
    miss = [x for x in t0["equip"] if _eq_key(x) not in beq]
    if tb.en:   # TBKQ chỉ có bản EN: vật tư ngoài danh mục (tăm bông + BPW) không so được chữ EN với BCKQ tiếng Việt
        soft = [x for x in miss if not _in_catalog(x)]
        miss = [x for x in miss if _in_catalog(x)]
        if b0["equip"] and soft:
            warns.append(f"[BCKQ Mismatch] vật tư ngoài danh mục ở TBKQ EN, kiểm tay với {b.name}: "
                         + "; ".join(_one(x, 50) for x in soft[:4]))
    if b0["equip"] and miss:
        issues.append(f"[BCKQ Mismatch] thiết bị TBKQ không có trong {b.name}: " + "; ".join(_one(x, 50) for x in miss[:4])
                      + " (AGENTS mục 7: thiết bị BCKQ = TBKQ).")
    if len(_bckq_files(path)) == 1 and len(_tbkq_vn_files(path)) == 1 and b0["equip"]:
        teq = {_eq_key(x) for x in t0["equip"]}
        extra = [x for x in b0["equip"] if _eq_key(x) not in teq]
        if extra:
            warns.append(f"[BCKQ Mismatch] {b.name} có thiết bị TBKQ không ghi: " + "; ".join(_one(x, 50) for x in extra[:4]))
    # ngày giám định ⊆ ngày thực hiện BCKQ
    if t0["dates"] and b0["dates"]:
        miss = [d for d in t0["dates"] if d not in b0["dates"]]
        if miss:
            issues.append(f"[BCKQ Mismatch] ngày giám định TBKQ {', '.join(fmt(d) for d in miss)} không có ở 'Thời gian "
                          f"thực hiện' của {b.name} ('{_one(b0['time_text'], 60)}').")
    # bảng tổng hợp đánh giá
    srows = _summary_rows(b)
    if srows:
        bset = Counter((_res_key(r["name"]), _res_key(r["result"])) for r in srows)
        bver = {(_res_key(r["name"]), _res_key(r["result"])): verdict(r["verdict_text"]) for r in srows}
        miss = []
        for ti, rows in assess_tables(tb):
            for r in rows:
                k = (_res_key(r["name"]), _res_key(r["result"]))
                if not k[1] or k[1] in ("-",) or "……" in r["result"]:
                    continue
                if bset[k] <= 0:
                    # BCKQ có thể bỏ ký hiệu / gộp tên nhiều dòng: thử khớp chỉ kết quả
                    alt = [kk for kk in bset if kk[1] == k[1] and (kk[0].startswith(k[0][:12]) or k[0].startswith(kk[0][:12]))]
                    if alt:
                        bset[alt[0]] -= 1
                        k = alt[0]
                    else:
                        miss.append(f"{_one(r['name'], 35)} = {_one(r['result'], 20)}")
                        continue
                else:
                    bset[k] -= 1
                tv, bv = verdict(r["verdict_text"]), bver.get(k)
                if tv in (True, False) and bv in (True, False) and tv != bv:
                    issues.append(f"[BCKQ Mismatch] '{_one(r['name'], 40)}': TBKQ ghi '{r['verdict_text']}', bảng tổng hợp "
                                  f"{b.name} ngược lại.")
        if miss:
            issues.append(f"[BCKQ Mismatch] kết quả TBKQ không có trong bảng tổng hợp {b.name}: " + "; ".join(miss[:5]))
    # Excel
    i2, w2 = excel_values(tb)
    issues += i2
    warns += w2
    return issues, warns


def _excel_files(tb):
    d = dossier_dir(tb.path)
    th = os.path.join(d, "ThucHien") if d else None
    if not th or not os.path.isdir(th):
        return []
    xs = [os.path.join(th, f) for f in sorted(os.listdir(th))
          if f.lower().endswith((".xlsx", ".xlsm")) and "tinhtoan" in f.lower().replace(" ", "") and not f.startswith("~$")]
    sub = re.search(r"/(\d+)", tb.cert or "")
    if sub:
        own = [x for x in xs if re.search(rf"\s-\s{sub.group(1)}\s-\s", os.path.basename(x))]
        if own:
            return own
        # phiếu của chứng thư khác ('<mã> - 1 - TinhToanPhongSach') không thuộc chứng thư này; KN1, KN2… giữ lại
        xs = [x for x in xs if not re.search(r"\s-\s\d+\s-\s", os.path.basename(x))]
    return xs


def _excel_numbers(path):
    """(số trong các sheet hiện, tỉ lệ ô công thức chưa có giá trị đã tính)."""
    import openpyxl
    wf = openpyxl.load_workbook(path, read_only=True)
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    vals, nf, empty = [], 0, 0
    try:
        for ws, wsf in zip(wb.worksheets, wf.worksheets):
            if ws.sheet_state != "visible":
                continue
            for row, rowf in zip(ws.iter_rows(values_only=True), wsf.iter_rows(values_only=True)):
                for c, cf in zip(row, rowf):
                    if isinstance(cf, str) and cf.startswith("="):
                        nf += 1
                        empty += c is None
                    if isinstance(c, (int, float)) and not isinstance(c, bool):
                        vals.append(abs(float(c)))
                    elif isinstance(c, str):
                        vals += [abs(x) for x in nums(c, False)]
    finally:
        wb.close()
        wf.close()
    return vals, (empty / nf if nf else 0.0)


def _round_half_up(x, nd):
    q = Decimal(1).scaleb(-nd)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP))


def excel_values(tb):
    issues, warns = [], []
    xs = _excel_files(tb)
    if not xs:
        return issues, warns
    vals, stale = [], []
    for x in xs:
        try:
            v, ratio = _excel_numbers(x)
            vals += v
            if ratio > 0.3:
                stale.append(os.path.basename(x))
        except Exception as e:
            warns.append(f"[Excel Check Skipped] {os.path.basename(x)}: {type(e).__name__}: {e}")
    if stale:
        return issues, [f"[Excel Check Skipped] phiếu chưa lưu giá trị đã tính của công thức (openpyxl lưu, chưa mở / tính "
                        f"lại bằng Excel — AGENTS mục 11): {', '.join(stale)} — chưa so được số liệu TBKQ với phiếu."]
    if not vals:
        return issues, warns
    miss = []
    cells = []
    for ti, rows in assess_tables(tb):
        cells += [r["result"] for r in rows]
    for ti, g in enumerate(tb.grids):           # bảng có dòng giới hạn (phòng sạch, khí nén): ô số liệu
        if ti == 0 or tb.is_note(ti) or any(fold(c[0]).startswith(("danh gia", "assessment")) for c in g[0]):
            continue
        if not any(LIMROW.match(fold(r[0][0])) for r in g[1:]):
            continue
        for r in g[1:]:
            if LIMROW.match(fold(r[0][0])):
                continue
            cells += [c[0] for c in uniq(r)[1:] if _value_cell(c[0]) and re.match(r"^\s*-?\d", _clean(c[0]))]
    for t in cells:
        t = _clean(t, tb.en)
        if re.match(r"^\s*[<>≤≥]", t) or "……" in t or re.search(r"[x×]\s*10", t):
            continue
        for m in NUM_VN.finditer(t):
            s = re.sub(_SP, "", m.group())
            if not re.search(r"[1-9]", s):
                continue
            nd = len(s.split(",")[1]) if "," in s else 0
            v = float(s.replace(",", "."))
            if v < 10 and nd == 0:
                continue                         # số nhỏ không lẻ (STT, số lần) không đủ để so
            tol = 0.5 * 10 ** -nd + 1e-9
            if not any(abs(x - v) <= tol for x in vals):
                miss.append(s)
            break
    if miss:
        warns.append(f"[Excel Mismatch] số liệu TBKQ không thấy trong phiếu tính toán "
                     f"({', '.join(os.path.basename(x) for x in xs)}): {', '.join(sorted(set(miss))[:8])} — đối chiếu phiếu "
                     "(AGENTS mục 11).")
    return issues, warns


# ---------------------------------------------------------------------------------------------------------------
# 5. Ngày trong BCKQ, KQTN trễ hạn, viện dẫn phiếu
# ---------------------------------------------------------------------------------------------------------------
def _labeled_dates(paras, rx):
    out = []
    for t in paras:
        f = fold(t)
        for m in re.finditer(rx + r"\s*:?\s*((?:\d{1,2}/\d{1,2}/\d{4}[\s,;và-]*)+)", f):
            out += dates_in(m.group(1))
    return out


def bckq_dates(path):
    b = Doc(path)
    issues, warns = [], []
    paras = b.all_paras
    b0 = table0(b)
    insp = b0["dates"]
    gui = _labeled_dates(paras, r"ngay gui mau")
    yc = _labeled_dates(paras, r"ngay yeu cau cap kqtn")
    nhan = _labeled_dates(paras, r"ngay nhan kqtn")
    kq = []
    for t in paras:
        for m in re.finditer(r"kqtn\s*(?:so)?\s*:?\s*[a-z]{2,}\s*\d[\w.]*\s*ngay\s*(\d{1,2}/\d{1,2}/\d{4})", fold(t)):
            kq += dates_in(m.group(1))
    end = _labeled_dates(paras, r"ngay ket thuc ho so thuc te")
    bc = _labeled_dates(paras, r"ngay bao cao")
    pyc = None
    for p in _tbkq_vn_files(path):
        try:
            pyc = table0(Doc(p))["pyc"]
        except Exception:
            pyc = None
        if pyc:
            break
    if pyc and insp and pyc > min(insp):
        warns.append(f"[Date Order] ngày PYC {fmt(pyc)} sau ngày thực hiện {fmt(min(insp))} — kiểm PYC (PYC bổ sung?).")
    if gui and insp and min(gui) < min(insp):
        issues.append(f"[Date Order] ngày gửi mẫu {fmt(min(gui))} trước ngày thực hiện / lấy mẫu {fmt(min(insp))}.")
    if yc and gui and min(yc) < min(gui):
        warns.append(f"[Date Order] ngày yêu cầu cấp KQTN {fmt(min(yc))} trước ngày gửi mẫu {fmt(min(gui))}.")
    latest = max(insp + kq + nhan, default=None)
    for lab, ds in (("Ngày báo cáo", bc), ("Ngày kết thúc hồ sơ thực tế", end)):
        if ds and latest and max(ds) < latest:
            issues.append(f"[Date Order] {lab} {fmt(max(ds))} trước ngày thực hiện / KQTN muộn nhất {fmt(latest)}.")
    # Từng phiếu KQTN ('a. Phiếu KQTN số … ngày …' + gửi mẫu / yêu cầu cấp / nhận / trễ hạn riêng) — không lấy chéo
    blocks, cur = [], None
    for t in paras:
        f = fold(t)
        if re.match(r"^[a-z]\s*[.)]\s*phieu kqtn so", f):
            cur = [t]
            blocks.append(cur)
        elif cur is not None:
            if re.match(r"^(bao cao cua gdv|tre han\b|thoi gian tre han)", f):
                cur = None
            else:
                cur.append(t)
    if not blocks:
        blocks = [paras]
    from Core.Tools.kqtn_late import kqtn_late, working_days
    for blk in blocks:
        g = _labeled_dates(blk, r"ngay gui mau")
        y = _labeled_dates(blk, r"ngay yeu cau cap kqtn")
        n = _labeled_dates(blk, r"ngay nhan kqtn")
        k = []
        for t in blk:
            for m in re.finditer(r"kqtn\s*(?:so)?\s*:?\s*[a-z]{2,}\s*\d[\w.]*\s*ngay\s*(\d{1,2}/\d{1,2}/\d{4})", fold(t)):
                k += dates_in(m.group(1))
        name = _one(blk[0], 45) if blk is not paras else "BCKQ"
        if g and k and min(k) < min(g):
            issues.append(f"[Date Order] {name}: phiếu KQTN ngày {fmt(min(k))} trước ngày gửi mẫu {fmt(min(g))}.")
        # KQTN có trễ hạn (AGENTS mục 13 — 10 ngày làm việc)
        tick = None
        for t in blk:
            f = fold(t)
            if "kqtn co tre han" in f:
                if re.search(r"\[\s*x\s*\]\s*co\b", f):
                    tick = True
                elif re.search(r"\[\s*x\s*\]\s*khong\b", f):
                    tick = False
                break
        ngay_kq = max(n) if n else (max(k) if k else None)
        if tick is None or len(set(g)) != 1 or not ngay_kq:
            continue
        late = kqtn_late(ngay_kq, g[0], min(y) if y else None)
        if late != tick and TRE_HAN_GIU.get(b.code6) != tick:
            issues.append(f"[KQTN Late Mismatch] {name}: ô 'KQTN có trễ hạn' đánh '{'có' if tick else 'không'}', tính lại "
                          f"'{'có' if late else 'không'}' (gửi mẫu {fmt(g[0])}, KQTN {fmt(ngay_kq)}, "
                          f"{working_days(g[0], ngay_kq)} ngày làm việc, yêu cầu cấp {fmt(min(y)) if y else '-'}) — "
                          "kqtn_late (AGENTS mục 13).")
    return issues, warns


def xlsx_odd_headers(path):
    """Header trang lẻ (``<oddHeader>``) từng sheet, đã bỏ mã định dạng (&L, &C, &R, &"font", &13…) — đọc XML trong
    zip thay cho openpyxl đầy đủ (139329: 13 s -> < 0,5 s, 08/12/2026)."""
    import html
    from Core.Tools.tinh_toan_san import _read_part
    out = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not (n.startswith("xl/worksheets/") and n.endswith(".xml")):
                continue
            m = re.search(r"<oddHeader>(.*?)</oddHeader>", _read_part(z, n)[1], re.S)
            if m:
                t = html.unescape(m.group(1))
                t = re.sub(r'&"[^"]*"|&K[0-9A-Fa-f]{6}|&\d+|&[LCRBIUSXYEZGPNDTFA]', " ", t).replace("&&", "&")
                out.append(re.sub(r"[ \t]+", " ", t).strip())
    return out


def bckq_refs(path):
    """Số phiếu KQTN và số phiếu tính toán viện dẫn trong BCKQ khớp phiếu thật (số, ngày)."""
    b = Doc(path)
    issues, warns = [], []
    text = "\n".join(b.all_paras)
    # phiếu KQTN
    try:
        kq_paths = N.find_kqtn(path)
    except Exception:
        kq_paths = []
    if kq_paths:
        sheets = {}
        for p in kq_paths:
            # số phiếu trong tên file (KQ-Q326D134179-HDTN26013748.01.1.pdf) — phiếu scan không đọc được chữ vẫn nhận
            for fm in re.finditer(r"[A-Z]{2,4}TN\d{6,}(?:\.\d+)*", os.path.basename(p).upper()):
                sheets.setdefault(fm.group(0).rstrip("."), "")
            try:
                for s in N.read_kqtn_all(p):
                    if s.get("so_phieu"):
                        sheets[re.sub(r"\s", "", s["so_phieu"]).upper()] = s.get("ngay")
            except Exception:
                pass
        for m in re.finditer(r"KQTN\s*số\s*:?\s*([A-Z]{2,}\s*\d[\w.]*\d)\s*ngày\s*(\d{1,2}/\d{1,2}/\d{4})", text):
            num, d = re.sub(r"\s", "", m.group(1)).upper(), m.group(2)
            hit = [k for k in sheets if k == num or k.startswith(num + ".") or num.startswith(k + ".")]
            if not hit:
                if sheets:
                    warns.append(f"[BCKQ Ref] phiếu KQTN số {num} không có trong các phiếu KQ-*.pdf của hồ sơ.")
                continue
            want = next((sheets[k] for k in hit if sheets[k]), "")
            if want and dates_in(want) and dates_in(d) and dates_in(want)[0] != dates_in(d)[0]:
                issues.append(f"[BCKQ Mismatch] phiếu KQTN số {num}: BCKQ ghi ngày {d}, phiếu ghi {want}.")
    # phiếu tính toán (header trang in Excel: 'Số: …', 'Ngày …')
    d = dossier_dir(path)
    th = os.path.join(d, "ThucHien") if d else None
    heads = {}
    if th and os.path.isdir(th):
        for f in sorted(os.listdir(th)):
            if not f.lower().endswith((".xlsx", ".xlsm")) or f.startswith("~$"):
                continue
            try:
                hdrs = xlsx_odd_headers(os.path.join(th, f))
            except Exception:
                continue
            for t in hdrs:
                t = re.sub(r"&[A-Z\"\w\-,]*?(?=\s|$)|&\d+", " ", nfc(t or ""))
                m = re.search(r"Số\s*:?\s*(Q3\d{2}[A-D]\d{6}[^\n&]*?)\s*(?:\n|$|Ngày|Tiêu)", t)
                ds = dates_in(t)
                if m:
                    heads.setdefault(_squash(m.group(1)), set()).add((ds[0] if ds else None, f))
    if heads:
        for m in re.finditer(r"phiếu ([^\n;]{0,80}?) số\s+(Q3\d{2}[A-D]\d{6}[^\n]*?)\s+ngày\s+(\d{1,2}/\d{1,2}/\d{4})", text):
            kind = fold(m.group(1))
            if "kqtn" in kind or "ghi chep" in kind or "do do on" in kind:
                continue
            # 'số Q326D096547/KN1, KN2' -> Q326D096547/KN1 và Q326D096547/KN2
            parts = re.split(r",\s*(?=[A-Z]{1,3}\d)", m.group(2).strip())
            base = re.match(r"(.*(?:/|\s-\s))", parts[0])
            refs = [parts[0]] + [x if re.match(r"Q3\d{2}[A-D]\d{6}", x) else (base.group(1) if base else "") + x
                                 for x in parts[1:]]
            sub = re.search(r"/(\d+)$", table0(b)["so"].strip())
            for ref in refs:
                key = _squash(ref)
                cand = {(hd, f) for hd, f in heads.get(key, set())
                        if not sub or not re.search(r"\s-\s(\d+)\s-\s", f) or re.search(rf"\s-\s{sub.group(1)}\s-\s", f)}
                if not cand:
                    if key not in heads and not any(k.startswith(key) for k in heads):
                        warns.append(f"[BCKQ Ref] BCKQ viện dẫn phiếu số {_one(ref, 40)} không có phiếu Excel nào mang "
                                     "số này ở header.")
                    continue
                if len({hd for hd, _f in cand}) != 1:
                    continue
                hd, f = sorted(cand)[0]
                got = dates_in(m.group(3))
                if hd and got and hd != got[0]:
                    # Phiếu tính toán tủ (BSC, tủ cấy / LAF, tủ hút): header phiếu và BCKQ cùng ghi ngày dựng (người dùng
                    # chốt 08/12/2026: "ghi theo ngày dựng") -> lỗi; phiếu loại khác (header ghi ngày đo) -> cảnh báo
                    tu = re.search(r"tinh ?toan ?(?:bsc|tu ?cay|laf|fume|tu ?hut)", fold(f))
                    (issues if tu else warns).append(
                        f"[BCKQ Mismatch] phiếu số {_one(ref, 40)}: BCKQ ghi ngày {m.group(3)}, header phiếu {f} ghi "
                        f"{fmt(hd)}" + (" — phiếu tủ ghi ngày dựng ở cả hai (dựng lại phiếu / BCKQ)." if tu else "."))
    return issues, warns


# ---------------------------------------------------------------------------------------------------------------
# 7. Chỉ tiêu 9.1 = bảng kết quả
# ---------------------------------------------------------------------------------------------------------------
def scope_rows(path):
    doc = Doc(path)
    issues, warns = [], []
    # nước: ô "Chỉ tiêu thử nghiệm" của bảng vị trí = tên các dòng bảng kết quả
    res = [r for t in N.result_tables(doc.root) for r in t["rows"]]
    for ti, g in enumerate(doc.grids):
        if ti == 0 or not g:
            continue
        heads = [fold(c[0]) for c in g[0]]
        col = next((k for k, h in enumerate(heads) if h.startswith(("chi tieu thu nghiem", "test parameter"))), None)
        if col is None or not res or doc.en:
            continue
        cells = [r[col][0] for r in g[1:] if col < len(r) and r[col][0].strip()]
        cells = list(dict.fromkeys(cells))
        if not cells or any(re.search(r"\b\d+\s*(thong so|chi tieu|parameters?)\b", fold(c)) for c in cells):
            continue                                # ghi gộp: [Chi Tieu Gop] / chữ form (AGENTS mục 13)
        try:
            from nuoc_common import short_name
        except Exception:
            short_name = lambda x: x
        _sn = short_name
        short_name = lambda x, _f=_sn: _f(re.sub(r"(?i)u(ỷ)", "ủy", x).replace("Ủy", "Ủy"))   # "Thuỷ" = "Thủy" (143325)
        want = {}
        for r in res:
            if r["name"] == r["unit"] == r["result"]:   # dòng tiêu đề nhóm ("Thông số cơ bản" — form 128082, 143325)
                continue
            n = r["name"].split("\n")[0]
            want[fold(short_name(n))] = short_name(n)
        got = {}
        for c in cells:
            for x in re.split(r",\s*|;\s*|\n", c):
                x = x.strip(" .;")
                if x:                               # cùng chuẩn tên với bảng kết quả ("màu sắc" = "độ màu")
                    got[fold(short_name(x))] = x
        miss = [want[k] for k in want if k not in got and not any(k.startswith(g_) or g_.startswith(k) for g_ in got)]
        extra = [got[k] for k in got if k not in want and not any(k.startswith(w) or w.startswith(k) for w in want)]
        if miss or extra:
            issues.append(f"[Scope Mismatch] bảng {ti} 'Chỉ tiêu thử nghiệm' khác bảng kết quả — thiếu: "
                          f"{', '.join(miss[:8]) or '-'}; thừa: {', '.join(extra[:8]) or '-'} (AGENTS mục 8C).")
    # tủ: số mục "Nội dung thực hiện" = số chỉ tiêu (STT) của bảng kết quả
    for ti, rows in assess_tables(doc):
        stt = {N.table_grid(doc.tables[ti])[r["ri"]][0][0].strip() for r in rows}
        stt = {s for s in stt if re.fullmatch(r"\d+", s)}
        idx = doc.seq.index(doc.tables[ti])
        items, inside = 0, False
        for el in doc.seq[:idx]:
            if el.tag != W + "p":
                continue
            f = fold(_ptext(el))
            if re.match(r"^9\.\d\.?\s*(noi dung thuc hien|performance content)", f):
                inside, items = True, 0
                continue
            if inside and re.match(r"^9\.\d", f):
                inside = False
            if inside and re.match(r"^\d+\.\s", f):
                items += 1
        if items and stt and items != len(stt):
            issues.append(f"[Scope Mismatch] 'Nội dung thực hiện' liệt kê {items} chỉ tiêu, bảng kết quả có {len(stt)} chỉ "
                          "tiêu (STT).")
        break
    # khí nén: chỉ tiêu từng vị trí KN ở bảng vị trí có bảng kết quả chứa vị trí đó
    kn_tbl = None
    for ti, g in enumerate(doc.grids):
        heads = [fold(c[0]) for c in g[0]] if g else []
        if any(h.startswith(("ky hieu vi tri", "code of location", "location code")) for h in heads) and \
                any(h.startswith(("chi tieu thuc hien", "parameter", "performed parameter")) for h in heads):
            kn_tbl = ti
            c_code = next(k for k, h in enumerate(heads) if h.startswith(("ky hieu vi tri", "code of location", "location code")))
            c_ct = next(k for k, h in enumerate(heads) if h.startswith(("chi tieu thuc hien", "parameter", "performed parameter")))
            break
    if kn_tbl is not None:
        KEYS = [("tong dau|total oil", "tong dau|total oil"), ("diem suong|dew point", "diem suong|dew point"),
                ("hat|particle", "nong do hat|particle"), ("vi sinh|microb", "vi sinh|microb")]
        # vị trí có thể ở cột đầu (mỗi hàng một vị trí) hoặc ở hàng tiêu đề (mỗi cột một vị trí — vi sinh 137792)
        tables = [(ti, " ".join(fold(c[0]) for r in g[:2] for c in r) + " " + _heading_before(doc, ti),
                   " ".join(fold(c[0]) for r in g for c in uniq(r))) for ti, g in enumerate(doc.grids) if ti > kn_tbl]
        for r in doc.grids[kn_tbl][1:]:
            code, ct = r[c_code][0].strip(), fold(r[c_ct][0])
            if not re.fullmatch(r"[A-Z]{1,3}\d{1,2}", code):
                continue
            for k_ct, k_tbl in KEYS:
                if not re.search(k_ct, ct):
                    continue
                hit = [ti for ti, h, col0 in tables if re.search(k_tbl, h) and re.search(rf"\b{code.lower()}\b", col0)]
                if not hit:
                    issues.append(f"[Scope Mismatch] {code}: bảng vị trí ghi chỉ tiêu '{k_ct.split('|')[0]}' nhưng không bảng "
                                  "kết quả nào có vị trí này.")
    return issues, warns


def _heading_before(doc, ti):
    idx = doc.seq.index(doc.tables[ti])
    for el in reversed(doc.seq[:idx]):
        if el.tag == W + "p" and _ptext(el).strip():
            return fold(_ptext(el))
    return ""


# ---------------------------------------------------------------------------------------------------------------
# 10. Tem tủ
# ---------------------------------------------------------------------------------------------------------------
SEAL_ITEMS = [("Inflow", r"qua cua lam viec|inflow"), ("Face velocity", r"van toc mat|face velocity|qua cua lam viec"),
              ("Downflow", r"cap qua loc hepa|downflow velocity|dong khi cap qua"), ("HEPA filter leak", r"ro ri"),
              ("Lighting level", r"cuong do sang|do roi|illuminance"), ("Noise level", r"do on"),
              ("Airflow pattern", r"hinh thai dong khi"), ("UVC intensity", r"\buv"),
              ("Particle count", r"hat bui|kich thuoc hat")]


def _seal_blocks(doc):
    blocks, cur = [], None
    paras = [p for p in doc.all_paras if p]
    for i, t in enumerate(paras):
        f = fold(t)
        m = re.match(r"so\s*/\s*no\s*:?\s*(\S+)", f)
        if m:
            cur = dict(no=t.split(":", 1)[1].strip() if ":" in t else m.group(1), items=[], date=None, next=None)
            blocks.append(cur)
            continue
        if cur is None:
            continue
        if f.startswith("-") and not cur["date"]:
            cur["items"] += [x.strip() for x in re.split(r"\s*-\s*|\t", t) if x.strip()]
        elif f.startswith("ngay kiem tra:") or f.startswith("ngay kiem tra :"):
            ds = dates_in(t)
            cur["date"] = ds[0] if ds else None
        elif f.startswith("next validation date"):
            nxt = paras[i + 1].strip() if i + 1 < len(paras) else ""
            ds = dates_in(nxt)
            cur["next"] = ds[0] if ds else (nxt if nxt in ("-", "………") else None)
    uniq_b = {}
    for b in blocks:
        uniq_b.setdefault(b["no"], b)
    return list(uniq_b.values())


def _tbkq_by_cert(input_root, cert):
    code = cert.split("/")[0]
    d = os.path.join(input_root, code[-6:], "TBKQ")
    if not os.path.isdir(d):
        return None
    vn = en = None
    for f in sorted(os.listdir(d)):
        if not f.lower().endswith(".docx") or f.startswith("~$") or "tbkq" not in f.lower():
            continue
        try:
            doc = Doc(os.path.join(d, f))
        except Exception:
            continue
        if doc.cert and doc.cert.replace("/E", "") == cert:
            if doc.en:
                en = en or doc
            else:
                vn = vn or doc
    return vn or en


def seal(path):
    doc = Doc(path)
    issues, warns = [], []
    dd = dossier_dir(path)
    if not dd:
        return issues, warns
    input_root = os.path.dirname(dd)
    for b in _seal_blocks(doc):
        if not CODE_RE.match(b["no"] or ""):
            continue
        tb = _tbkq_by_cert(input_root, b["no"])
        if tb is None:
            issues.append(f"[Seal Mismatch] tem số {b['no']}: không có TBKQ nào mang số chứng thư này (số tem = số chứng thư "
                          "— AGENTS mục 8C).")
            continue
        t0 = table0(tb)
        if b["date"] and t0["dates"] and b["date"] not in t0["dates"]:
            issues.append(f"[Seal Mismatch] tem {b['no']}: ngày kiểm tra {fmt(b['date'])} ≠ ngày giám định "
                          f"{', '.join(fmt(d) for d in t0['dates'])} ({tb.name}).")
        if isinstance(b["next"], dt.date) and b["date"]:
            try:
                want = b["date"].replace(year=b["date"].year + 1)
            except ValueError:
                want = b["date"] + dt.timedelta(days=365)
            if b["next"] != want:
                issues.append(f"[Seal Mismatch] tem {b['no']}: ngày kiểm tra tiếp theo {fmt(b['next'])} ≠ ngày kiểm tra + 1 năm "
                              f"({fmt(want)}).")
        names = []
        for ti, rows in assess_tables(tb):
            names += [fold(r["name"]) for r in rows]
            names += [fold(row[1][0]) for row in tb.grids[ti] if len(row) > 1]
        fume = bool(re.search(r"tu hut|fume", fold(t0["scope"])))
        want = set()
        for item, rx in SEAL_ITEMS:
            if (item == "Inflow" and fume) or (item == "Face velocity" and not fume):
                continue
            if any(re.search(rx, n) for n in names):
                want.add(item)
        got = {x for x in b["items"] if x}
        got_f = {fold(x) for x in got}
        miss = sorted(x for x in want if fold(x) not in got_f)
        extra = sorted(x for x in got if fold(x) not in {fold(w) for w in want})
        if want and (miss or extra):
            issues.append(f"[Seal Mismatch] tem {b['no']}: Nội dung kiểm tra khác chỉ tiêu đã làm ({tb.name}) — thiếu: "
                          f"{', '.join(miss) or '-'}; thừa: {', '.join(extra) or '-'} (AGENTS mục 8C).")
    return issues, warns


# ---------------------------------------------------------------------------------------------------------------
# 9. Edoc
# ---------------------------------------------------------------------------------------------------------------
EDOC_CACHE = "edoc_qa.json"


def edoc(dossier):
    issues, warns = [], []
    code6 = re.sub(r"\D", "", os.path.basename(os.path.normpath(dossier)))[-6:]
    ed = os.path.join(dossier, "TBKQ", "Edoc")
    # Có scan BBLM / scan chưa rõ loại ở gốc hồ sơ (scan_splitter.root_scan_pdfs — bỏ KQTN, kết quả, PYC / báo giá…)
    # hoặc PDF trong thư mục báo cáo <n>\ mà Edoc chưa có BBLM -> lỗi: chưa tách (bộ dựng nước tự tách từ 08/12/2026 —
    # người dùng: "Thêm bước tách Edoc cho nước"). Chỉ có giấy tờ khác (BBLM để ở Edoc trên Z) / không có scan -> cảnh báo.
    from Core.Tools.scan_splitter import root_scan_pdfs
    scans = [os.path.basename(p) for p, h in root_scan_pdfs(dossier) if h != "KHAC"]
    for sub in os.listdir(dossier):
        if re.fullmatch(r"\d{1,2}", sub) and os.path.isdir(os.path.join(dossier, sub)):
            scans += [f for f in os.listdir(os.path.join(dossier, sub)) if f.lower().endswith(".pdf")]
    hint = (f" — có scan '{scans[0]}' mà chưa tách: dựng lại (lam.py tự tách) hoặc "
            f"python Core/Tools/scan_splitter.py \"Input\\{code6}\" --goc."
            if scans else " — không thấy scan BBLM ở gốc hồ sơ (BBLM chỉ có trong Edoc trên Z?).")
    if not os.path.isdir(ed):
        msg = f"[Edoc Missing] chưa có thư mục TBKQ\\Edoc (AGENTS mục 8A){hint}"
        return ([msg], []) if scans else ([], [msg])
    files = sorted(f for f in os.listdir(ed) if f.lower().endswith(".pdf") and not f.startswith("~$"))
    if not any(re.search(r"\bbblm\b", f.lower()) for f in files):
        (issues if scans else warns).append(f"[Edoc Missing] TBKQ\\Edoc không có '{code6} - BBLM.pdf' (AGENTS mục 8A){hint}")
    if not any("ghi chep" in f.lower() for f in files):
        warns.append(f"[Edoc Missing] TBKQ\\Edoc không có '{code6} - Ghi Chep.pdf' — hồ sơ không có phiếu ghi chép?")
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    from Core.Tools.pdf_orient import page_key
    from Core.Tools.scan_splitter import is_blank_page
    ck = os.path.join(dossier, "ThucHien", "_checkpoint")
    orient = {}
    if os.path.isfile(os.path.join(ck, "page_orient.json")):
        with open(os.path.join(ck, "page_orient.json"), encoding="utf-8") as fh:
            orient = json.load(fh) or {}
    cache_p = os.path.join(ck, EDOC_CACHE)
    cache = {}
    if os.path.isfile(cache_p):
        try:
            with open(cache_p, encoding="utf-8") as fh:
                cache = json.load(fh)
        except Exception:
            cache = {}
    todo = []
    pages = []
    for f in files:
        ai = bool(re.fullmatch(rf"{code6} - (bblm|ghi chep|khac)\.pdf", f.lower()))
        with fitz.open(os.path.join(ed, f)) as d:
            for i, pg in enumerate(d):
                k = page_key(pg)
                if k not in cache:
                    cache[k] = {"blank": bool(is_blank_page(pg))}
                pages.append((f, i + 1, k, ai))
                if "codes" not in cache[k] and not cache[k]["blank"]:
                    todo.append((f, i, k))
    if todo and os.environ.get("LAMKQ_QA_EDOC_OCR", "1") != "0":
        try:
            _ocr_codes(ed, todo, cache)
        except Exception as e:
            warns.append(f"[Edoc OCR Skipped] {type(e).__name__}: {e}")
    if os.path.isdir(ck):
        try:
            with open(cache_p, "w", encoding="utf-8") as fh:
                json.dump(cache, fh, ensure_ascii=False)
        except OSError:
            pass
    for f, no, k, ai in pages:
        c = cache.get(k, {})
        if c.get("blank"):
            (issues if ai else warns).append(f"[Edoc Blank Page] {f} trang {no} là trang trắng — bỏ (AGENTS mục 8A).")
            continue
        other = sorted({x for x in c.get("codes", []) if x[-6:] != code6})
        if other:
            warns.append(f"[Edoc Foreign Page] {f} trang {no} mang mã hồ sơ khác {', '.join(other)} — trang của hồ sơ khác? "
                         "(Edoc chỉ chứa file của chính hồ sơ — AGENTS mục 8A).")
        if orient and k not in orient:
            warns.append(f"[Edoc Orient] {f} trang {no}: pdf_orient chưa chắc hướng trang — soát bằng mắt (AGENTS mục 8A).")
    return issues, warns


def _ocr_codes(ed, todo, cache):
    import tempfile
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    from Core.Tools.scan_splitter import ocr_images_batch
    tmp = tempfile.mkdtemp(prefix="edoc_qa_")
    imgs = {}
    try:
        docs = {}
        for f, i, k in todo:
            d = docs.get(f) or fitz.open(os.path.join(ed, f))
            docs[f] = d
            p = os.path.join(tmp, f"{k}.png")
            d[i].get_pixmap(dpi=150).save(p)
            imgs[p] = k
        for d in docs.values():
            d.close()
        out = ocr_images_batch(list(imgs))
        for p, k in imgs.items():
            text = out.get(os.path.abspath(p)) or out.get(p) or ""
            t = re.sub(r"\s", "", str(text)).upper().replace("O", "0")
            codes = sorted(set(re.findall(r"Q3\d{2}[A-D]\d{6}", t.replace("Q3", "Q3"))))
            cache[k]["codes"] = codes
    finally:
        for p in imgs:
            try:
                os.remove(p)
            except OSError:
                pass
        try:
            os.rmdir(tmp)
        except OSError:
            pass


# ---------------------------------------------------------------------------------------------------------------
# Lối vào
# ---------------------------------------------------------------------------------------------------------------
def _run(fn, *a):
    try:
        return fn(*a)
    except Exception as e:
        return [], [f"[{fn.__name__} Skipped] {type(e).__name__}: {e}"]


def check_tbkq(path):
    """TBKQ (VN, hoặc EN khi hồ sơ chỉ có EN)."""
    if not is_output(path):
        return [], []
    doc = Doc(path)
    issues, warns = [], []
    steps = [limits, calibration, scope_rows]
    if not doc.en:
        steps = [vn_en] + steps + [tbkq_bckq]
    elif not _vn_of_en(path):
        steps += [tbkq_bckq]
    else:
        steps = []                                 # bản EN: đã so qua bản VN
    dd = dossier_dir(path)
    folder6 = re.sub(r"\D", "", os.path.basename(dd or ""))[-6:]
    if doc.code6 and folder6 and doc.code6 != folder6:
        steps = [f for f in steps if f is not tbkq_bckq]     # form của hồ sơ khác (AGENTS mục 13)
    if not doc.en:
        issues += decimal_style(doc)
    for fn in steps:
        i, w = _run(fn, path)
        issues += i
        warns += w
    return issues, warns


def _vn_of_en(en_path):
    d, b = os.path.split(en_path)
    m = re.match(r"^(Q3\d{2}[A-D]\d{6}(?:\.\d{2})?)-EN\.docx$", b, re.I)   # tên DocHub (16/12/2026)
    if m:
        c = os.path.join(d, m.group(1) + ".docx")
        return c if os.path.isfile(c) else None
    for rep in ("viet", "vn", "vi"):
        cand = re.sub(r"(^|[ ._-])en([ ._-])", rf"\1{rep}\2", b, count=1, flags=re.I)
        if cand != b and os.path.isfile(os.path.join(d, cand)):
            return os.path.join(d, cand)
    return None


def check_bckq(path):
    issues, warns = [], []
    if not is_output(path):
        return issues, warns
    for fn in (bckq_dates, bckq_refs):
        i, w = _run(fn, path)
        issues += i
        warns += w
    return issues, warns


def check_seal(path):
    if not is_output(path):
        return [], []
    return _run(seal, path)


def user_calcs(dossier):
    """11. Tính toán có sẵn của người dùng mang số / ngày của hồ sơ khác (Core/Tools/tinh_toan_san.py, AGENTS mục 11)."""
    from Core.Tools import tinh_toan_san
    return tinh_toan_san.qa(dossier)


def check_dossier(dossier):
    """Edoc + tính toán có sẵn (mức thư mục hồ sơ)."""
    issues, warns = _run(edoc, dossier)
    i, w = _run(user_calcs, dossier)
    return issues + i, warns + w


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description="QA chéo hồ sơ (VN↔EN, TBKQ↔BCKQ↔Excel, ngưỡng, hiệu chuẩn, ngày, Edoc, tem)")
    ap.add_argument("target")
    a = ap.parse_args(argv)
    sys.stdout.reconfigure(encoding="utf-8")
    targets = []
    if os.path.isdir(a.target):
        for root, _, fs in os.walk(a.target):
            if "_checkpoint" in root or os.sep + "pdf" in root:
                continue
            targets += [os.path.join(root, f) for f in sorted(fs) if f.lower().endswith(".docx") and not f.startswith("~$")]
    else:
        targets = [a.target]
    bad = False
    for t in targets:
        low = os.path.basename(t).lower()
        fn = check_bckq if "bckq" in low else check_seal if "tem" in low else check_tbkq if "tbkq" in low else None
        if fn is None:
            continue
        i, w = fn(t)
        print(f"\n=== {os.path.basename(t)} [{'ISSUES' if i else 'OK'}] ===")
        for x in i:
            print("  [ERROR]", x)
        for x in w:
            print("  [WARN] ", x)
        bad = bad or bool(i)
    if os.path.isdir(a.target) and (os.path.isdir(os.path.join(a.target, "TBKQ"))):
        i, w = check_dossier(a.target)
        print(f"\n=== Edoc [{'ISSUES' if i else 'OK'}] ===")
        for x in i:
            print("  [ERROR]", x)
        for x in w:
            print("  [WARN] ", x)
        bad = bad or bool(i)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
