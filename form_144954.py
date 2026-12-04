# -*- coding: utf-8 -*-
r"""
Q326D144954 — Orro Home: DỰNG TBKQ /1–/5 + BCKQ TỪ KHUÔN CỦA NGƯỜI DÙNG (thay bản dựng bằng nuoc_common 17/11/2026).

Người dùng (19/11/2026): "hồ sơ 144954 đã có form sẵn trong thư mục, dựa vào form đó dựng hồ sơ 144954 cho tôi".
Khuôn (chỉ đọc, gốc thư mục hồ sơ trên Z = Input\144954):
  - `3. TBKQ - 1.docx` (TBKQ /1 của 124254, cùng khách, nước uống QCVN 06-1) -> /1, /2, /3 (N1 – N3).
  - `3. TBKQ - 4.docx` (TBKQ /3.1 của 096118, nước sinh hoạt QCVN 01-1:2024) -> /4, /5 (N4, N5).
  - `2. BCKQTD.docx` (BCKQ 124254, người dùng đã thêm dòng N4, N5) -> BCKQ.
Giữ nguyên bố cục, thứ tự / tên / đơn vị chỉ tiêu, mức, ghi chú của khuôn; chỉ thay thông tin hồ sơ 144954 (số chứng thư,
ngày, khách, địa chỉ, ngày PYC, nội dung, thời gian, địa điểm, thiết bị, GĐV, vị trí, ký hiệu, người chứng kiến, ảnh, số đo
hiện trường) theo BBLM 16/11/2026 và các quyết định người dùng 17/11/2026 (`mo_ta` của `HoSo/144954.yaml`).
CHƯA CÓ KQTN: kết quả + phương pháp phòng thí nghiệm, Đánh giá "………" tô vàng (AGENTS mục 13); ngày ban hành = ngày dựng.
KQTN về: ghép theo tên mẫu + số niêm, chỉ điền KQ + phương pháp (AGENTS mục 13, mẫu `fill_131873.py`).
25/11/2026 (người dùng: "kiểm tra hồ sơ 144954 … có KQTN chưa, nếu có thì dựng"): về MTTN26022134.01-.02 ngày
24/11/2026 = "144954 - N4", "144954 - N5" (phiếu không ghi niêm, form ghi số niêm "-" -> ghép theo tên mẫu) ->
`Input\144954\KQTN\`; /4, /5 điền KQ + phương pháp + Đánh giá, ngày ban hành 24/11/2026; N4 clo dư tự do "< 0,1" ngoài
khoảng 0,2 – 1,0 -> không đạt (145103). MTTN26022136 (N1–N3) chưa về -> /1–/3 vẫn "………". Ô Chỉ tiêu thử nghiệm ghi đủ
từng thông số theo bảng kết quả (AGENTS 8C, 21/11) -> /1–/3 nới cột, ảnh 7 cm; footer phụ lục ghi cứng "/2" -> trường.

Chạy:  python form_144954.py [--pdf]
"""
import argparse
import copy
import datetime
import io
import os
import re
import sys

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image, ImageOps

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from fill_131229 import txt                             # noqa: E402

IN = os.path.join(WS, "Input", "144954")
CODE = "Q326D144954"
PH = "………"
TODAY = datetime.date.today().strftime("%d/%m/%Y")
CLIENT = "Công ty TNHH Điện máy Orro Home"
ADDR = "Số 27, đường số 4C, khu nhà ở Rạch Bà Tánh, xã Bình Hưng, Thành phố Hồ Chí Minh"      # theo BBLM (17/11)
SITE = ("Văn phòng Orro Home, số 21-23 Phạm Hùng (nối dài), khu dân cư Đại Phúc Green Villas, xã Bình Hưng, "
        "Thành phố Hồ Chí Minh")
WITNESS = "Lê Thị Hồng Anh – Nhân viên"
DATE = "16/11/2026"
SAMPLES = {  # n: (vị trí theo BBLM, số đo hiện trường)
    1: ("Máy lọc và cung cấp nước nóng Philips AUT9124/90", {"ph": "8,73", "tds": "9"}),
    2: ("Máy lọc và cung cấp nước nóng, lạnh Philips ADD6996WH/90", {"ph": "7,37", "tds": "6"}),
    3: ("Máy lọc và cung cấp nước nóng Philips AUT7005/9", {"ph": "6,67", "tds": "3"}),
    4: ("Bộ lọc nước tại vòi – Philips AWP3704/97", {"ph": "7,25", "clo": "< 0,1", "mùi": "Không có mùi lạ"}),
    5: ("Bộ lọc nước đầu nguồn – Philips AWP1830", {"ph": "7,27", "clo": "0,67", "mùi": "Không có mùi lạ"}),
}


def hl(r):
    rp = r.find(qn("w:rPr"))
    if rp is None:
        rp = OxmlElement("w:rPr"); r.insert(0, rp)
    if rp.find(qn("w:highlight")) is None:
        h = OxmlElement("w:highlight"); h.set(qn("w:val"), "yellow"); rp.append(h)


def unhl(el):
    for h in list(el.iter(qn("w:highlight"))):
        h.getparent().remove(h)


def para_set(p, text, yellow=False):
    """Ghi lại cả chữ của đoạn p (giữ định dạng run đầu có chữ)."""
    runs = [r for r in p.findall(qn("w:r")) if r.find(qn("w:t")) is not None]
    if not runs:
        runs = p.findall(qn("w:r"))
    base = runs[0] if runs else None
    for r in p.findall(qn("w:r")):
        if r.find(qn("w:drawing")) is None and not r.findall(qn("w:fldChar")):
            p.remove(r)
    r = copy.deepcopy(base) if base is not None else OxmlElement("w:r")
    for ch in list(r):
        if ch.tag != qn("w:rPr"):
            r.remove(ch)
    rp = r.find(qn("w:rPr"))
    if rp is not None:
        for e in rp.findall(qn("w:highlight")) + rp.findall(qn("w:vertAlign")):
            rp.remove(e)
    t = OxmlElement("w:t"); t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    p.append(r)
    unhl(p)
    if yellow:
        hl(r)


def replace_span(p, pattern, new):
    """Thay đoạn khớp pattern trong chữ của p dù bị chia nhiều run; giữ nguyên các run / tab khác."""
    ts = [t for t in p.iter(qn("w:t")) if t.text]
    joined = "".join(t.text for t in ts)
    m = re.search(pattern, joined)
    if not m:
        return False
    pos = 0
    for t in ts:
        a, b = pos, pos + len(t.text)
        pos = b
        lo, hi = max(a, m.start()), min(b, m.end())
        if lo >= hi:
            continue
        rep = new if a <= m.start() < b else ""
        t.text = t.text[:lo - a] + rep + t.text[hi - a:]
    return True


def label_ph(p, label):
    """Đoạn = nhãn (thường) + "………" tô vàng."""
    para_set(p, label)
    r = copy.deepcopy(p.findall(qn("w:r"))[-1])
    r.find(qn("w:t")).text = PH
    hl(r)
    p.append(r)


def cell_set(tc, text, yellow=False):
    ps = tc.findall(qn("w:p"))
    for p in ps[1:]:
        tc.remove(p)
    lines = text.split("\n")
    para_set(ps[0], lines[0], yellow)
    prev = ps[0]
    for ln in lines[1:]:
        p = copy.deepcopy(ps[0]); para_set(p, ln, yellow); prev.addnext(p); prev = p


def sub_para(p, old, new):
    import unicodedata
    t = unicodedata.normalize("NFC", txt(p))                 # form có chữ tổ hợp (NFD)
    old = unicodedata.normalize("NFC", old)
    if old in t:
        para_set(p, t.replace(old, new))
        return True
    return False


def photo_bytes(path, width_px=1200):
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    if im.height > im.width:                               # ảnh dọc -> xoay ngang (AGENTS mục 3)
        im = im.rotate(90, expand=True)
    im.thumbnail((width_px, width_px))
    b = io.BytesIO(); im.save(b, "JPEG", quality=85)
    return b.getvalue(), im.width, im.height


def replace_images(d, paths):
    """Thay ảnh theo thứ tự xuất hiện; giữ chiều rộng, chiều cao theo tỉ lệ ảnh mới, bỏ crop."""
    blips = list(d.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
    for blip, path in zip(blips, paths):
        rid = blip.get(qn("r:embed"))
        data, w, h = photo_bytes(path)
        part = d.part.related_parts[rid]
        part._blob = data
        inline = blip
        while inline is not None and inline.tag.split("}")[1] not in ("inline", "anchor"):
            inline = inline.getparent()
        ext = inline.find("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
        cx = int(ext.get("cx")); cy = int(cx * h / w)
        ext.set("cy", str(cy))
        for x in inline.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}ext"):
            if x.get("cx"):
                x.set("cx", str(cx)); x.set("cy", str(cy))
        for sr in inline.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect"):
            sr.attrib.clear()


def fix_header(d, n_label, date=None):
    for s in d.sections:
        for hp in (s.header, s.first_page_header):
            for p in hp.paragraphs:
                t = txt(p._p)
                if "Số:" in t and re.search(r"Q3\d{2}[A-D]\d{6}", t):
                    t2 = re.sub(r"Q3\d{2}[A-D]\d{6}(/[\d.]+)?", n_label, t)
                    t2 = re.sub(r"\d{2}/\d{2}/\d{4}", date or TODAY, t2)
                    para_set(p._p, t2)


# ---- KQTN (25/11/2026: về MTTN26022134.01-.02 = N4, N5; MTTN26022136 N1–N3 chưa về) ----
KQ_DIR = os.path.join(IN, "KQTN")
# tên chỉ tiêu của khuôn -> từ khóa tên trên phiếu KQTN (chữ thường)
KQ_KEY = {"màu sắc": "độ màu", "độ đục": "độ đục", "asen": "asen", "permanganat": "permanganate",
          "amoni": "amoni", "coliform": "coliforms", "escherichia": "escherichia",
          "staphylococcus": "staphylococcus", "pseudomonas": "pseudomonas",
          # N1–N3 nước uống (KQTN MTTN26022136, 29/11/2026) — tên khuôn 124254 -> tên KQTN
          "stibi": "stibi", "arsen": "asen", "bari": "bari", "bor (b)": "bor (b)", "bromat": "bromat", "cadmi": "cadmi",
          "clorat": "clorate", "clorit": "clorit", "clor (cl2)": "tổng clo", "crom (cr)": "crom (cr)", "đồng": "đồng",
          "cyanid": "cyanid", "fluorid": "fluorid", "chì": "chì", "mangan": "mangan", "thủy ngân": "thủy ngân",
          "molybden": "molybden", "nickel": "niken", "nitrat": "nitrat", "nitrit": "nitrit", "selen": "selen",
          "streptococci": "enterococci", "bào tử": "bào tử"}


def load_kqtn():
    """{N4: (số phiếu, ngày, {tên KQTN thường: KqRow})} — ghép theo tên mẫu "144954 - N<n>" (form ghi số niêm "-")."""
    import glob
    from Core.Tools.kqtn_reader import read_kqtn_all
    out = {}
    for f in sorted(glob.glob(os.path.join(KQ_DIR, "KQ-*.pdf"))):
        for k in read_kqtn_all(f):
            m = re.search(r"144954\s*-\s*(N\d+)$", k["ten_mau"])
            if m:
                out[m.group(1)] = (k["so_phieu"], k["ngay"], {r.name.lower(): r for r in k["rows"]})
    return out


KQTN = load_kqtn() if os.path.isdir(KQ_DIR) else {}
RESULTS = {}                                                # n -> (đạt, không đạt), cho bảng Đánh giá BCKQ
CT = {}                                                     # n -> danh sách chỉ tiêu thử nghiệm (ô bảng vị trí)


def kq_row(rows, form_name):
    fn = form_name.lower()
    key = next((v for k, v in KQ_KEY.items() if k in fn), None)
    if key is None:
        return None
    hit = [r for n, r in rows.items() if key in n]
    if len(hit) != 1:
        raise SystemExit(f"[DỪNG] không ghép được '{form_name}' với KQTN ({len(hit)} dòng)")
    return hit[0]


def lc_list(names):
    """Danh sách giữa câu: chữ thường tên tiếng Việt ("Màu sắc" -> "màu sắc"), giữ tên vi sinh / ký hiệu."""
    out = []
    for s in names:
        if s[:1].isupper() and s[1:2].islower() and not re.match(r"(Coliform|Escherichia|Staph|Pseudo|Strepto)", s):
            s = s[:1].lower() + s[1:]
        out.append(s)
    return ", ".join(out)


def kq_value(r):
    """KPH -> '< LOD'; '< 1,5 (LOQ)' -> '< 1,5' + loq; '<1⁽ᶜ⁾' -> '< 1' (AGENTS mục 13)."""
    v, loq, kph = r.ket_qua()
    v = re.sub(r"⁽[^⁾]*⁾", "", v).strip()
    v = re.sub(r"^<\s*", "< ", v)
    return v, loq


def _num(s):
    m = re.search(r"\d+(?:,\d+)?", s or "")
    return float(m.group(0).replace(",", ".")) if m else None


def passes(value, limit):
    """Đạt / không đạt theo mức của khuôn; '< x' coi là dưới x (ngoài khoảng là không đạt — 145103)."""
    lim = re.sub(r"\s+", " ", limit).strip()
    if lim.lower() == "không phát hiện":                   # vi sinh QCVN 06-1: "< 1" (KPH) là đạt
        return value.strip().startswith("<") or value.strip() in ("0", "KPH")
    lt = value.strip().startswith("<")
    v = _num(value)
    if "khoảng" in lim:
        a, b = [float(x.replace(",", ".")) for x in re.findall(r"\d+(?:,\d+)?", lim)[:2]]
        return (not lt) and v is not None and a <= v <= b
    if not re.search(r"\d", lim):
        return value.strip().lower() == lim.lower()
    L = _num(lim)
    if lim.startswith("<"):
        return lt and v is not None and v <= L
    return v is not None and (v <= L if not lt else v <= L)


def set_result(tc, value, loq=False, bold=False):
    cell_set(tc, value)
    p = tc.findall(qn("w:p"))[0]
    r = p.findall(qn("w:r"))[-1]
    if bold:
        rp = r.find(qn("w:rPr"))
        if rp is None:
            rp = OxmlElement("w:rPr"); r.insert(0, rp)
        rp.append(OxmlElement("w:b"))
    if loq:
        r2 = copy.deepcopy(r)
        r2.find(qn("w:t")).text = "(2)"
        rp = r2.find(qn("w:rPr"))
        va = OxmlElement("w:vertAlign"); va.set(qn("w:val"), "superscript"); rp.append(va)
        r.addnext(r2)


def add_tds_row(rt):
    """Thêm hàng TDS phòng thí nghiệm (SMEWW 2540C theo PYC thử nghiệm) sau Selen, đánh lại STT; hàng mới tô vàng."""
    trs = rt._tbl.findall(qn("w:tr"))
    sel = next(tr for tr in trs if txt(tr.findall(qn("w:tc"))[1]).strip().startswith("Selen"))
    new = copy.deepcopy(sel)
    for vm in list(new.iter(qn("w:vMerge"))):
        vm.getparent().remove(vm)
    tcs = new.findall(qn("w:tc"))
    for tc, v in zip(tcs, ("", "Tổng chất rắn hòa tan (TDS)", "mg/L", PH, PH, "Không quy định")):
        cell_set(tc, v, yellow=True)
    sel.addnext(new)
    for i, tr in enumerate(rt._tbl.findall(qn("w:tr"))[1:], 1):
        tc0 = tr.findall(qn("w:tc"))[0]
        cell_set(tc0, str(i), yellow=(tr is new))


def add_assessment(d):
    """/4–/5: khuôn 096118 không có Đánh giá -> thêm (người dùng 20/11: "thêm đánh giá trước đi, tô vàng lên"),
    chép khối Đánh giá của khuôn /1 rồi viết lại cho QCVN 01-1:2024/BYT, tô vàng."""
    src = docx.Document(os.path.join(IN, "3. TBKQ - 1.docx")).element.body
    ps = list(src.iter(qn("w:p")))
    i = next(k for k, p in enumerate(ps) if txt(p).strip().startswith("Đánh giá"))
    block = [copy.deepcopy(p) for p in ps[i:i + 4]]
    texts = ["Đánh giá:", "So sánh kết quả thử nghiệm các thông số của mẫu nước cấp nêu trên với ngưỡng giới hạn "
             "cho phép tại QCVN 01-1:2024/BYT:", "+ Thông số không đạt: ", "+ Thông số đạt: "]
    note = [t for t in d.tables if t.rows[0].cells[0].text.strip().startswith("Ghi")][-1]._tbl
    prev = note
    for p, t in zip(block, texts):
        para_set(p, t, yellow=True)
        if t.startswith("+"):
            label_ph(p, t)
            for r in p.findall(qn("w:r")):
                hl(r)
        prev.addnext(p); prev = p


def total_field(d):
    """Footer phụ lục khuôn ghi cứng 'Trang {PAGE}/2' -> tổng trang là trường {= {NUMPAGES} - 1} (AGENTS mục 4)."""
    from Core.Builders.tag_context import appendix_total_field
    for s in d.sections[1:]:
        f = s.footer
        if f.is_linked_to_previous:
            continue
        ts = [t for t in f._element.iter(qn("w:t"))]
        for a, b in zip(ts, ts[1:]):
            if a.text == "/" and re.fullmatch(r"\d+", b.text or ""):
                r = b.getparent()
                rp = r.find(qn("w:rPr"))
                runs = []
                for kind, val in (("begin", None), ("instr", " SECTIONPAGES "), ("separate", None),
                                  ("text", b.text), ("end", None)):
                    nr = OxmlElement("w:r")
                    if rp is not None:
                        nr.append(copy.deepcopy(rp))
                    if kind == "instr":
                        e = OxmlElement("w:instrText"); e.text = val
                        e.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    elif kind == "text":
                        e = OxmlElement("w:t"); e.text = val
                    else:
                        e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind)
                    nr.append(e); runs.append(nr)
                for nr in reversed(runs):
                    r.addnext(nr)
                r.getparent().remove(r)
                break
    appendix_total_field(d)


def tbkq(n):
    form = "3. TBKQ - 1.docx" if n <= 3 else "3. TBKQ - 4.docx"
    nu = n <= 3
    d = docx.Document(os.path.join(IN, form))
    vi_tri, field = SAMPLES[n]
    kq = KQTN.get(f"N{n}")
    fix_header(d, f"{CODE}/{n}", kq[1] if kq else None)    # có KQTN -> ngày ban hành = ngày KQTN (AGENTS mục 2)
    ok, bad = [], []
    for row in d.tables[0].rows:
        lab = row.cells[0].text.strip()
        val = row.cells[-1]._tc
        v = txt(val).strip()
        if lab.startswith("Đơn vị yêu cầu"):
            cell_set(val, CLIENT)
        elif lab.startswith("Địa chỉ"):
            cell_set(val, ADDR)
        elif "Giấy yêu cầu" in lab:
            cell_set(val, "12/11/2026")
            for pp in row._tr.iter(qn("w:p")):                 # mã PYC ở ô giữa
                for old_code in re.findall(r"Q3\d{2}[A-D]\d{6}", txt(pp)):
                    sub_para(pp, old_code, CODE)
        elif lab.startswith("Nội dung"):
            cell_set(val, "Lấy mẫu và giám định chất lượng " + ("nước uống" if nu else "nước cấp"))
        elif lab.startswith("Thời gian"):
            cell_set(val, f"Từ {DATE}")
        elif lab.startswith("Địa điểm"):
            cell_set(val, SITE)
        if "DR900" in txt(row._tr):                       # máy đo clo theo BBLM: Hach DR300 (người dùng 17/11)
            for p in row._tr.iter(qn("w:p")):
                sub_para(p, "DR900", "DR300")
        if "Nguyễn Khánh Toàn" in txt(row._tr):           # người thực hiện Minh -> GĐV Nguyễn Xuân Nam
            for p in row._tr.iter(qn("w:p")):
                sub_para(p, "Nguyễn Khánh Toàn", "Nguyễn Xuân Nam")
    for p in list(d.element.body.iter(qn("w:p"))):
        sub_para(p, "Công ty TNHH Jones Lang LaSalle (Việt Nam)", CLIENT)
    st = d.tables[1]._tbl.findall(qn("w:tr"))[1].findall(qn("w:tc"))
    cell_set(st[0], vi_tri)
    cell_set(st[1], f"N{n}")
    if nu:                                                  # người dùng 20/11: TDS PTN (PYC thử nghiệm) -> 22 chỉ tiêu
        for p in st[2].iter(qn("w:p")):
            sub_para(p, "21 chỉ tiêu hóa lý", "22 chỉ tiêu hóa lý")
    wt = next(t for t in d.tables if t.rows[0].cells[0].text.strip().startswith("Người chứng kiến"))
    wtc = wt._tbl.findall(qn("w:tr"))[1].findall(qn("w:tc"))
    for tc, v in zip(wtc, (WITNESS, f"N{n}", DATE, "-")):
        cell_set(tc, v)
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("Stt", "STT"))
    group = ""
    for tr in rt._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        name = txt(tcs[1]).strip().lower()
        m = txt(tcs[3]).strip()
        if m:
            group = m
        label = txt(tcs[1]).strip()
        limit = txt(tcs[5]).strip() if len(tcs) > 5 else ""
        if "hiện trường" in group:                         # số đo / cảm quan hiện trường theo BBLM
            key = "ph" if name == "ph" else ("tds" if "tds" in name else ("clo" if "clo" in name else
                                                                           ("mùi" if "mùi" in name else None)))
            if key in field:
                ev = bool(kq and limit and limit.lower() != "không quy định")   # pH, TDS nước uống: không đánh giá
                good = passes(field[key], limit) if ev else True
                set_result(tcs[4], field[key], bold=not good)
                if ev:
                    (ok if good else bad).append(label)
            continue
        r = kq_row(kq[2], label) if kq else None
        if r is not None:                                   # KQTN: chỉ điền KQ + phương pháp (AGENTS mục 13)
            v, loq = kq_value(r)
            good = passes(v, limit)
            if m:
                cell_set(tcs[3], r.method)
            set_result(tcs[4], v, loq, bold=not good)
            (ok if good else bad).append(label)
            continue
        if m:
            cell_set(tcs[3], PH, yellow=True)              # phương pháp phòng thí nghiệm: chờ KQTN
        cell_set(tcs[4], PH, yellow=True)
    if nu and kq:                                           # người dùng 30/11: "thêm dòng TDS đi" — TDS PTN theo KQTN, tô vàng
        tr_ = [r_ for n_, r_ in kq[2].items() if "chất rắn hòa tan" in n_]
        if len(tr_) == 1:
            add_tds_row(rt)
            new = next(x for x in rt._tbl.findall(qn("w:tr"))
                       if txt(x.findall(qn("w:tc"))[1]).strip().startswith("Tổng chất rắn hòa tan"))
            tcs_ = new.findall(qn("w:tc"))
            v_, loq_ = kq_value(tr_[0])
            cell_set(tcs_[3], tr_[0].method, yellow=True)
            set_result(tcs_[4], v_, loq_)
            hl(tcs_[4].findall(qn("w:p"))[0].findall(qn("w:r"))[0])
    # ô "Chỉ tiêu thử nghiệm" ghi đủ từng thông số theo bảng kết quả (người dùng chốt 21/11/2026, AGENTS mục 8C)
    from nuoc_common import chi_tieu_text
    CT[n] = chi_tieu_text([{"name": txt(tr.findall(qn("w:tc"))[1]).strip()}
                           for tr in rt._tbl.findall(qn("w:tr"))[1:]])
    cell_set(st[2], CT[n])
    if nu:                                                  # danh sách dài -> nới cột Chỉ tiêu (vị trí / ký hiệu hẹp lại)
        tbl = d.tables[1]._tbl
        widths = [2440, 1250, 5380]                         # twips: 4,3 / 2,2 / 9,5 cm
        for gc, w in zip(tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(w))
        for tr in tbl.findall(qn("w:tr")):
            for tc, w in zip(tr.findall(qn("w:tc")), widths):
                tcw = tc.find(qn("w:tcPr")).find(qn("w:tcW"))
                if tcw is not None:
                    tcw.set(qn("w:w"), str(w)); tcw.set(qn("w:type"), "dxa")
    if not nu:                                              # người dùng 20/11: "xóa dòng TDS đi" -> không thêm hàng TDS
        add_assessment(d)
        if kq:                                              # KQTN về -> viết Đánh giá theo số liệu, gỡ tô vàng
            for p in d.element.body.iter(qn("w:p")):
                t = txt(p).strip()
                if t.startswith("+ Thông số không đạt"):
                    para_set(p, "+ Thông số không đạt: " + (lc_list(bad) + "." if bad else "Không."))
                elif t.startswith("+ Thông số đạt"):
                    para_set(p, "+ Thông số đạt: " + lc_list(ok) + ".")
                elif t.startswith(("Đánh giá", "So sánh kết quả thử nghiệm")):
                    unhl(p)
            print(f"    N{n} KQTN {kq[0]} {kq[1]}: không đạt {bad or '-'}")
            RESULTS[n] = (ok, bad)
    for p in d.paragraphs:
        t = p.text
        if nu and (t.strip().startswith("+ Chỉ tiêu") or t.strip().startswith("+ Thông số")):
            if not kq:
                label_ph(p._p, t.split(":")[0] + ": ")
            elif "không đạt" in t.split(":")[0]:            # KQTN về (29/11): giữ nhãn + tab của khuôn, chỉ thay phần sau ":"
                replace_span(p._p, r":.*$", ": " + (lc_list(bad) if bad else "-"))
            else:
                replace_span(p._p, r":.*$", ": " + ("tất cả các chỉ tiêu" if not bad else "các chỉ tiêu còn lại"))
    if nu and kq:                                           # khối Đánh giá đi liền nhau (thêm dòng TDS 30/11 làm "Đánh giá:" rớt cuối trang)
        for p in d.paragraphs:
            t = p.text.strip()
            if t.startswith(("Đánh giá", "So sánh kết quả thử nghiệm", "+ Chỉ tiêu không đạt")):
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.keep_together = True
        print(f"    N{n} KQTN {kq[0]} {kq[1]}: không đạt {bad or '-'}")
        RESULTS[n] = (ok, bad)
    replace_images(d, [os.path.join(IN, "0. vi tri", f"N{n}.jpg")])
    if nu:                                                  # 25/11: ô chỉ tiêu ghi đủ 28 thông số -> ảnh 8 -> 7 cm
        from docx.shared import Cm                          # (khung 7–8 cm) để phụ lục còn 2 trang
        for sh in d.inline_shapes:
            f = Cm(7.0) / sh.width
            sh.width, sh.height = Cm(7.0), int(sh.height * f)
        nxt = d.tables[1]._tbl.getnext()                    # đoạn trống dưới bảng vị trí: bỏ để phụ lục còn 2 trang
        if nxt is not None and nxt.tag == qn("w:p") and not txt(nxt).strip():
            nxt.getparent().remove(nxt)
    for t in d.tables:                                      # ký hiệu ghi chú khuôn "(1) ..." -> "(1)"
        if t.rows and t.rows[0].cells[0].text.strip().startswith("Ghi chú"):
            for gp in t._tbl.iter(qn("w:p")):
                if "..." in txt(gp):
                    replace_span(gp, r"\s*\.\.\.", "")
    total_field(d)
    out = os.path.join(IN, "TBKQ", f"TBKQ - viet - {n} - {'nuoc uong' if nu else 'nuoc cap'} - {CODE}.docx")
    d.save(out)
    print(f"[OK] /{n} N{n} <- {form}")
    return out


def bckq():
    d = docx.Document(os.path.join(IN, "2. BCKQTD.docx"))
    for row in d.tables[0].rows:
        lab = row.cells[0].text.strip()
        val = row.cells[-1]._tc
        if any("Số:" in c.text for c in row.cells):
            for pp in row._tr.iter(qn("w:p")):
                for old_code in re.findall(r"Q3\d{2}[A-D]\d{6}", txt(pp)):
                    sub_para(pp, old_code, CODE)
        elif lab.startswith("Địa chỉ"):
            cell_set(val, ADDR)
        elif lab.startswith("Nội dung"):
            cell_set(val, "Lấy mẫu, giám định chất lượng nước uống, nước cấp")
        elif lab.startswith("Thời gian"):
            cell_set(val, "Ngày 16/11/2026 từ 14:15 đến 15:30")
        elif lab.startswith("Người thực hiện"):
            cell_set(val, "Minh")
        if "DR900" in txt(row._tr):
            for p in row._tr.iter(qn("w:p")):
                sub_para(p, "DR900", "DR300")
    trs = d.tables[1]._tbl.findall(qn("w:tr"))
    for n, tr in zip(range(1, 6), trs[1:6]):
        tc = tr.findall(qn("w:tc"))[0]
        cell_set(tc, SAMPLES[n][0])
        for b in list(tc.iter(qn("w:b"))) + list(tc.iter(qn("w:bCs"))):   # dòng N4, N5 người dùng thêm: chữ đậm
            b.getparent().remove(b)
        tcs = tr.findall(qn("w:tc"))
        if n in CT and txt(tcs[-1]).strip():                 # ô gộp dọc (N5 nối N4) để trống -> bỏ qua
            cell_set(tcs[-1], CT[n])
    replace_images(d, [os.path.join(IN, "0. vi tri", f"N{n}.jpg") for n in range(1, 6)])
    from docx.shared import Cm
    for sh in d.inline_shapes:                               # 4,3 cm (khung 3 cột 4–5 cm) để BCKQ còn 2 trang
        f = Cm(4.3) / sh.width
        sh.width, sh.height = Cm(4.3), int(sh.height * f)
    a_b = [("MTTN26022136", "30/11/2026"), ("MTTN26022134", "24/11/2026")]   # a: N1–N3, b: N4–N5 (PYC thử nghiệm)
    got = {so.split(".")[0]: ngay for so, ngay, _ in KQTN.values()}          # phiếu KQTN đã về -> ngày KQTN
    k = -1
    import unicodedata
    for p in d.element.body.iter(qn("w:p")):
        t = unicodedata.normalize("NFC", txt(p))             # form có chữ tổ hợp (NFD)
        if "21 chỉ tiêu hóa lý" in t:
            sub_para(p, "21 chỉ tiêu hóa lý", "22 chỉ tiêu hóa lý")
        if t.strip().startswith("So sánh kết quả thử nghiệm"):    # người dùng 20/11: nhắc cả QCVN 01-1, tô vàng
            para_set(p, "So sánh kết quả thử nghiệm các chỉ tiêu của mẫu nước uống N1, N2, N3 (trừ pH, TDS) với mức "
                        "quy định tương ứng tại QCVN 06-1:2010/BYT, phụ lục II và III; mẫu nước cấp N4, N5 với ngưỡng "
                        "giới hạn cho phép tại QCVN 01-1:2024/BYT:", yellow=True)
        if "Kết quả phân tích mẫu N1, N2, N3" in t:
            para_set(p, "- Kết quả phân tích mẫu N1, N2, N3: xem tại phiếu KQTN số MTTN26022136.01-03; mẫu N4, N5: "
                        "xem tại phiếu KQTN số MTTN26022134.01-02")
        elif re.match(r"^\s*[ab]\. Phiếu KQTN số", t):
            k += 1
            if a_b[k][0] in got:
                para_set(p, t.split("Phiếu")[0] + f"Phiếu KQTN số {a_b[k][0]} ngày {got[a_b[k][0]]}")
            else:
                label_ph(p, t.split("Phiếu")[0] + f"Phiếu KQTN số {a_b[k][0]} ngày ")
        elif t.strip().startswith("Ngày gửi mẫu"):
            para_set(p, f"Ngày gửi mẫu: {DATE}")                # người dùng 20/11: theo ngày trên BBLM
        elif t.strip().startswith("Ngày yêu cầu cấp KQTN") and k >= 0:
            para_set(p, f"Ngày yêu cầu cấp KQTN: {got.get(a_b[k][0], a_b[k][1])}")   # = ngày KQTN (người dùng 26/11)
        elif t.strip().startswith("Ngày nhận KQTN"):
            if k >= 0 and a_b[k][0] in got:
                para_set(p, f"Ngày nhận KQTN: {got[a_b[k][0]]}")
            else:
                label_ph(p, "Ngày nhận KQTN: ")
        elif t.strip().startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            replace_span(p, r"\d{1,2}/\d{1,2}/\d{4}", TODAY)   # chỉ thay ngày (chữ chia nhiều run), giữ tab
    et = next(t for t in d.tables if t.rows[0].cells[0].text.strip() == "Ký hiệu mẫu" and len(t.rows[0].cells) == 3)
    trs = et._tbl.findall(qn("w:tr"))[1:]
    for tr in trs:
        for tc in tr.findall(qn("w:tc")):
            cell_set(tc, PH, yellow=True)
    done = [n for n in range(1, 6) if n in RESULTS]       # mỗi mẫu đã có KQTN một hàng (29/11: đủ N1–N5)
    tmpl = trs[-1]
    if len(done) == 5:
        for tr in trs:
            if tr is not tmpl:
                tr.getparent().remove(tr)
        trs = [tmpl]
        prev = None
        for i, n in enumerate(done):
            tr = tmpl if i == 0 else copy.deepcopy(tmpl)
            if prev is not None:
                prev.addnext(tr)
            prev = tr
            ok, bad = RESULTS[n]
            for tc, v in zip(tr.findall(qn("w:tc")), (f"N{n}", "Tất cả các chỉ tiêu" if not bad else lc_list(ok),
                                                      lc_list(bad) or "Không")):
                cell_set(tc, v)
        done = []
    prev = trs[-1]
    for i, n in enumerate(done):
        tr = trs[1] if i == 0 else copy.deepcopy(trs[1])
        if i:
            prev.addnext(tr)
        prev = tr
        ok, bad = RESULTS[n]
        for tc, v in zip(tr.findall(qn("w:tc")), (f"N{n}", lc_list(ok), lc_list(bad) or "Không")):
            cell_set(tc, v)
    out = os.path.join(IN, "ThucHien", f"BCKQ - nuoc - {CODE}.docx")
    d.save(out)
    print("[OK] BCKQ <- 2. BCKQTD.docx")
    return out


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--dung-lai", action="store_true", help="dựng đè bản người dùng sửa trên Z")
    a = ap.parse_args()
    if not a.dung_lai:   # người dùng 01/12/2026 "Có, làm luôn": bản trên Z (người dùng sửa tay 30/11–01/12) là bản chuẩn
        print("[CHỐT] 144954: TBKQ/BCKQ là bản người dùng sửa trên Z (đã chép về Input 01/12/2026) — không dựng đè. "
              "Dựng lại từ đầu (mất chỗ sửa tay): thêm --dung-lai")
        sys.exit(0)
    docs = [tbkq(n) for n in range(1, 6)] + [bckq()]
    # /4, /5: bản trên Z người dùng đã sửa (bỏ Đánh giá — "Cố ý, giữ nguyên" 26/11) -> không xuất lại PDF /4, /5
    docs = [p for p in docs if not re.search(r" - [45] - nuoc cap - ", p)]
    if a.pdf:
        from Core.Engines.hoso_yaml import config
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier(dict(config("144954"), cert_date="29/11/2026"), None, None, False)).export_files(docs)
    from Core.Tools.qa_check import check_single_docx
    for p in docs:
        r = check_single_docx(p, code=CODE)
        print(r.get("status"), os.path.basename(p))
        for i in r.get("issues", []):
            if "Placeholder" not in i and "Yellow" not in i:
                print("    -", i)
