# -*- coding: utf-8 -*-
"""
build_tamanh_mtld_2026.py — QTMTLĐ 2026 hệ thống Tâm Anh, dựng theo FORM CHỨNG THƯ 2025 của chính khách hàng.

  146748: Công ty Cổ phần Bệnh viện Đa khoa Tâm Anh Thành phố Hồ Chí Minh (form 2025: 1074N2.25DG)
  149821: Phòng khám Đa khoa Tâm Anh Quận 7 (form 2025: 967N2.25DG)

Nguồn
-----
- 146748: `Input/146748/20261123133430584.pdf` (10 trang): tr.1–2 BBLM BM3030.02 (21/11/2026 09:30–11:00,
  người thực hiện Nguyễn Tiến Phát, đại diện KH Nguyễn Thanh Tài); tr.3–9 Ghi chép BM3030.01 (bảng khối lượng +
  6 phòng); tr.10 trắng. `Scan/… Scan PYC.pdf` (12 trang): PKSCV, điều kiện chung, đề nghị thanh toán, PYC
  (MST 0303920493, ngày 16/11/2026, chứng thư Việt - Anh), báo giá QONV26017680, tờ trình của KH.
- 149821: `Input/149821/20261123133443060.pdf` (8 trang): tr.1–2 BBLM (PYC ngày 20/11/2026; 21/11/2026 14:00–15:30;
  người thực hiện Nguyễn Tiến Phát; đại diện KH Phạm Thị Nhiên, Đỗ Nguyễn Duy Thuận); tr.3–7 Ghi chép; tr.8 trắng.
  `Scan/… Scan BG.pdf`: chỉ báo giá QONV26018141 (không có PYC, không MST).
- Ồn: file Rion NL-53 `KQ DO On/Auto_xxxx` (Leq Main); bụi: Temptop PMD 371 `TD3760205014-…/Mass/202611.CSV`
  (cột TSP µg/m³ ÷ 1000), ghép theo giờ ghi trên phiếu. Số liệu tay: `tamanh_mtld_2026_data.py`.
- Form: TBKQ VN/EN 2025 trong thư mục 2025 người dùng để trong hồ sơ (`1074 - TBKQ - vn/eng.docx`,
  `967 - TBKQ - vn/eng.docx`), BCKQ `1074 - BCKQDG.docx`, `967 - BCKQDG.docx`.
- Đối chiếu MST 0303920493 (tax_helper 23/11/2026): EXACT_MATCH, đang hoạt động; tên EN
  "TAM ANH TP. HO CHI MINH GENERAL HOSPITAL JOINT STOCK COMPANY"; địa chỉ 2B Phổ Quang, phường Tân Sơn Hòa.

Quyết định của người dùng (23/11/2026)
-------------------------------------
- "Chạy hồ sơ 146748, 149821, t có để hồ sơ 2025 bên trong, trả theo form mẫu năm cũ".

Suy luận của AI (cần người dùng xác nhận)
----------------------------------------
- 2026 đo thêm nhiệt độ, độ ẩm, tốc độ gió (BBLM) -> thêm 3 bảng 10.2.4–10.2.6 cùng khuôn bảng 2025, giới hạn
  QCVN 26:2016/BYT 20 – 34 °C, 40 – 80 %, 0,1 – 1,5 m/s (như form QTMTLĐ 2025 của QUATEST 3); thêm cột
  "Vi khí hậu" ở bảng khu vực; thêm QCVN 26 vào Căn cứ.
- Phòng hành chính (mới, 146748): ồn ≤ 65 dBA ⁽²⁾, sáng ≥ 500 Lux. Ký hiệu KV/VT giữ theo sơ đồ 2025, KV9 mới.
- Sơ đồ vị trí: dùng lại sơ đồ 2025 (chưa có sơ đồ 2026; 146748 chưa có KV9 / HC trên sơ đồ).
- Không hiệu chỉnh theo giấy hiệu chuẩn (AP_HIEU_CHINH tắt — AGENTS 8B).

Chạy
----
    python build_tamanh_mtld_2026.py 146748 [--pdf]
    python build_tamanh_mtld_2026.py 149821 [--pdf]
"""
from __future__ import annotations

import copy
import csv
import os
import re
import sys
from datetime import date, datetime
from pathlib import Path

import docx
import docx.shared
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table, _Row
from docx.text.paragraph import Paragraph

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__NON_EXISTENT_Z_SYNC__"

from tamanh_mtld_2026_data import AREAS_146748, AREAS_149821, ROOMS_EN  # noqa: E402
from Core.Tools.equipment_names import name as eqn  # noqa: E402
from Core.Models.dossier import gdv_signer   # GĐV ký theo AGENTS mục 13 (công tắc GDV_PHAT_KY)

TODAY = date.today()
CERT_DATE = TODAY.strftime("%d/%m/%Y")
# Header chứng thư theo form BM201.06 (người dùng 02/12/2026 "t không thấy đổi form ní"): Tâm Anh là chứng thư
# giám định (bìa form chứng thư 2026), không phải báo cáo QTMTLĐ form riêng -> header chỉ "Số", ngày để trống.
# Luồng form cũ (LAMKQ_HEADER_NGAY=1) -> header lại ghi ngày.
from Core.Models.dossier import header_date as _header_date  # noqa: E402
HDR_DATE = _header_date(CERT_DATE)
SAMPLE_DATE = "21/11/2026"

LIM_T, LIM_RH, LIM_V = (20, 34), (40, 80), (0.1, 1.5)
LIM_LUX, LIM_DUST = 500, 4.0

EQUIP = ["testo_625", "kanomax_6533", "testo_440", "rion_nl53", "temptop_pmd371"]

CFG = {
    "146748": dict(
        areas=AREAS_146748, reg_date="16/11/2026", time_vn="từ 09:30 đến 11:00", form="1074", cover_shift_pt={"vn": 104, "en": 104},
        src=ROOT / "Input" / "146748" / "1074N2.25DG - Tâm Anh - MTLD",
        tbkq_vn="1074 - TBKQ/1074 - TBKQ - vn.docx", tbkq_en="1074 - TBKQ/1074 - TBKQ - eng.docx",
        bckq="1074 - Thuc hien/1074 - BCKQDG.docx",
        client_vn="Công ty Cổ phần Bệnh viện Đa khoa Tâm Anh Thành phố Hồ Chí Minh",
        client_en="Tam Anh TP. Ho Chi Minh General Hospital Joint Stock Company",
        short_vn="Công ty Cổ phần Bệnh viện Đa khoa Tâm Anh Thành phố Hồ Chí Minh",
        short_en="Tam Anh TP. Ho Chi Minh General Hospital Joint Stock Company",
        addr_vn="2B Phổ Quang, phường Tân Sơn Hòa, Thành phố Hồ Chí Minh",
        addr_en="2B Pho Quang street, Tan Son Hoa ward, Ho Chi Minh City",
        loc_vn="Bệnh viện Đa khoa Tâm Anh Thành phố Hồ Chí Minh - 2B Phổ Quang, phường Tân Sơn Hòa, Thành phố Hồ Chí Minh",
        loc_en="Tam Anh TP. Ho Chi Minh General Hospital - 2B Pho Quang street, Tan Son Hoa ward, Ho Chi Minh City",
    ),
    "149821": dict(
        areas=AREAS_149821, reg_date="20/11/2026", time_vn="từ 14:00 đến 15:30", form="967", tight_cover=True, cover_shift_pt={"vn": 104, "en": 104},
        src=ROOT / "Input" / "149821" / "967N2.25DG - PKDK Tâm Anh - MTLD",
        tbkq_vn="967DG - TBkQ/967 - TBKQ - vn.docx", tbkq_en="967DG - TBkQ/967 - TBKQ - eng.docx",
        bckq="967DG - Thuc hien/967 - BCKQDG.docx",
        # người dùng chốt 23/11/2026: "Phần Đơn vị yêu cầu và địa chỉ đơn vị yêu cầu sử dụng tên chung của Công ty Cổ
        # phần Bệnh viện Đa khoa Tâm Anh Thành phố Hồ Chí Minh. cái của phòng khám đa khoa tâm Anh Quận 7 - Địa chỉ ...."
        client_vn="Công ty Cổ phần Bệnh viện Đa khoa Tâm Anh Thành phố Hồ Chí Minh",
        client_en="Tam Anh TP. Ho Chi Minh General Hospital Joint Stock Company",
        short_vn="Phòng khám Đa khoa Tâm Anh Quận 7",
        short_en="Tam Anh District 7 General Clinic",
        addr_vn="2B Phổ Quang, phường Tân Sơn Hòa, Thành phố Hồ Chí Minh",
        addr_en="2B Pho Quang street, Tan Son Hoa ward, Ho Chi Minh City",
        # Địa điểm theo email khách (TA5 Phòng Kỹ thuật bảo trì, người dùng chuyển 23/11/2026):
        # "Phòng Khám Đa Khoa Tâm Anh Quận 7, số 25 Nguyễn Hữu Thọ, Phường Tân Hưng, Thành phố Hồ Chí Minh"
        loc_vn="Phòng khám Đa khoa Tâm Anh Quận 7, số 25 Nguyễn Hữu Thọ, phường Tân Hưng, Thành phố Hồ Chí Minh",
        loc_en="Tam Anh District 7 General Clinic, No. 25 Nguyen Huu Tho street, Tan Hung ward, Ho Chi Minh City",
    ),
}

# ----------------------------------------------------------------------------------------------
# Số liệu máy
# ----------------------------------------------------------------------------------------------


def load_noise(code):
    out = {}
    for d in sorted((ROOT / "Input" / code / "KQ DO On").glob("Auto_*")):
        f = next((d / "Auto_Leq").glob("*.rnd"), None)
        if not f:
            continue
        rows = list(csv.reader(open(f, encoding="latin-1")))
        info = {r[0].strip(): r[1].strip() for r in rows if len(r) > 1}
        hdr = next(r for r in rows if len(r) > 3 and r[1].strip() == "Main")
        leq = next(r for r in rows if r and r[0].strip() == "Leq")
        vals = {h.strip(): v.strip() for h, v in zip(hdr, leq)}
        out[d.name.split("_")[1]] = dict(start=info["Start Time"], leq=float(vals["Main"]), row=leq, hdr=hdr,
                                         mt=info.get("Measurement Time", ""))
    return out


def load_dust(code):
    rows = []
    f = ROOT / "Input" / code / "TD3760205014-112320261132" / "Mass" / "202611.CSV"
    for r in list(csv.reader(open(f, encoding="latin-1")))[1:]:
        if len(r) < 7:
            continue
        ts = datetime.strptime(r[0].strip() + " " + r[1].strip(), "%Y-%m-%d %H:%M:%S")
        if ts.strftime("%d/%m/%Y") == SAMPLE_DATE:
            rows.append(dict(ts=ts, tsp=float(r[6]), raw=r))
    return rows


def match_dust(areas, dust):
    """Ghép bụi theo thứ tự thời gian: phiếu ghi giờ:phút máy hiển thị; số lần máy lưu có thể nhiều hơn số vị trí
    -> chọn tập con giữ thứ tự có tổng |Δt| nhỏ nhất (quy hoạch động)."""
    want = sorted(areas, key=lambda a: a["dust"])
    w = [int(a["dust"].split("h")[0]) * 60 + int(a["dust"].split("h")[1]) + 0.5 for a in want]
    s = [x["ts"].hour * 60 + x["ts"].minute + x["ts"].second / 60 for x in dust]
    n, m = len(w), len(s)
    INF = 1e9
    dp = [[INF] * (m + 1) for _ in range(n + 1)]
    for j in range(m + 1):
        dp[0][j] = 0
    for i in range(1, n + 1):
        for j in range(1, m + 1):
            dp[i][j] = min(dp[i][j - 1], dp[i - 1][j - 1] + abs(w[i - 1] - s[j - 1]))
    i, j = n, m
    pick = {}
    while i > 0:
        if dp[i][j] == dp[i][j - 1]:
            j -= 1
        else:
            pick[i - 1] = j - 1
            i -= 1
            j -= 1
    used = set()
    for k, a in enumerate(want):
        x = dust[pick[k]]
        used.add(pick[k])
        a["dust_ts"] = x["ts"].strftime("%H:%M:%S")
        a["dust_ug"] = x["tsp"]
        a["dust_val"] = round(x["tsp"] / 1000.0, 3)
    return [dust[k] for k in range(m) if k not in used]


def prepare(code):
    c = CFG[code]
    noise = load_noise(code)
    for a in c["areas"]:
        a["noise_val"] = noise[a["noise"]]["leq"]
        a["noise_start"] = noise[a["noise"]]["start"]
    unused_dust = match_dust(c["areas"], load_dust(code))
    unused_noise = [k for k in noise if k not in {a["noise"] for a in c["areas"]}]
    c["noise"] = noise
    return unused_dust, unused_noise


# ----------------------------------------------------------------------------------------------
# Định dạng số
# ----------------------------------------------------------------------------------------------
def num(x, nd, lang):
    s = f"{x:,.{nd}f}"
    ip, dp = s.split(".") if nd else (s, "")
    ip = ip.replace(",", " ")
    sep = "," if lang == "vn" else "."
    return ip + (sep + dp if nd else "")


def n2(n):
    return f"{n:02d}"


def noise_limit(a):
    return 65 if a["room"] == "Phòng hành chính" else 80


def noise_mark(a):
    return "⁽²⁾" if a["room"] == "Phòng hành chính" else "⁽¹⁾"


def rname(room, lang):
    return room if lang == "vn" else ROOMS_EN[room]


# ----------------------------------------------------------------------------------------------
# Tiện ích Word
# ----------------------------------------------------------------------------------------------
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def ucells(row):
    seen, out = set(), []
    for c in row.cells:
        if id(c._tc) not in seen:
            seen.add(id(c._tc))
            out.append(c)
    return out


def set_par(p, text, bold=None, italic=None):
    runs = p.runs
    if runs:
        r0 = runs[0]
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        # bỏ break/tab còn trong run đầu
        for el in list(r0._r):
            if el.tag in (W + "br", W + "tab", W + "t"):
                r0._r.remove(el)
    else:
        r0 = p.add_run()
    lines = str(text).split("\n")
    for k, ln in enumerate(lines):
        if k:
            r0._r.append(OxmlElement("w:br"))
        parts = ln.split("\t")
        for q, part in enumerate(parts):
            if q:
                r0._r.append(OxmlElement("w:tab"))
            t = OxmlElement("w:t")
            t.set(qn("xml:space"), "preserve")
            t.text = part
            r0._r.append(t)
    if bold is not None:
        r0.font.bold = bold
    if italic is not None:
        r0.font.italic = italic
    r0.font.highlight_color = None
    return r0


def set_cell(cell, text, bold=None, italic=None):
    pars = cell.paragraphs
    for extra in pars[1:]:
        extra._p.getparent().remove(extra._p)
    return set_par(pars[0], text, bold, italic)


def set_cell_lines(cell, lines):
    """Mỗi dòng một đoạn (giữ định dạng đoạn đầu)."""
    pars = cell.paragraphs
    proto = copy.deepcopy(pars[0]._p)
    for p in pars:
        p._p.getparent().remove(p._p)
    anchor = cell._tc
    for ln in lines:
        p = copy.deepcopy(proto)
        anchor.append(p)
        set_par(Paragraph(p, cell), ln)


def ptext(p):
    return "".join(t.text or "" for t in p._p.iter(W + "t"))


def body_items(doc):
    for el in doc.element.body.iterchildren():
        if el.tag == W + "p":
            yield Paragraph(el, doc)
        elif el.tag == W + "tbl":
            yield Table(el, doc)


def find_par(doc, pred):
    for p in doc.paragraphs:
        if pred(p.text):
            return p
    return None


def tables_with(doc, s):
    return [t for t in doc.tables if s in t._tbl.xpath("string(.)")[:300]]


def find_row(table, prefix):
    for r in table.rows:  # khớp đúng nhãn trước ("Request" khác "Request & Registration …")
        cs = ucells(r)
        if cs and cs[0].text.strip().lower() == prefix.lower():
            return r
    for r in table.rows:
        cs = ucells(r)
        if cs and cs[0].text.strip().lower().startswith(prefix.lower()):
            return r
    return None


def all_header_parts(doc):
    for s in doc.sections:
        for part in (s.header, s.first_page_header, s.even_page_header, s.footer, s.first_page_footer,
                     s.even_page_footer):
            if not part.is_linked_to_previous:
                yield part


CODE_RX = re.compile(r"^0*(1074|967)$")


def fix_code_cells(cells, code, en):
    """Ô số hồ sơ 2025 (01074 | /N2.25/ | DG [ /E]) -> Q326D…(/E)."""
    cells = list(cells)
    for k, c in enumerate(cells):
        t = c.text.strip().replace(" ", "")
        if CODE_RX.match(t):
            last, has_e = None, False
            for c2 in cells[k + 1:k + 4]:
                t2 = c2.text.strip().replace(" ", "")
                if re.fullmatch(r"/?N2\.25/?(DG)?(/E)?|DG|DG/E|/E|E", t2):
                    last = c2
                    has_e = has_e or t2.endswith("E")
                else:
                    break
            # gộp ô số 2025 (01074 | /N2.25/ | DG) thành 1 ô để mã Q326D… không xuống dòng
            span = cells[k:cells.index(last) + 1] if last is not None else [c]
            ws = [x._tc.find(qn("w:tcPr") + "/" + qn("w:tcW")) for x in span]
            tot_w = sum(int(w.get(qn("w:w"))) for w in ws if w is not None)
            typ = ws[0].get(qn("w:type")) if ws[0] is not None else None
            cell = c.merge(last) if last is not None else c
            w = cell._tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
            if w is not None and tot_w:
                w.set(qn("w:w"), str(tot_w))
                w.set(qn("w:type"), typ)
            set_cell(cell, code + ("/E " if (en and has_e) else " "))  # dấu cách: tách "Ngày" khi đọc chữ


def fix_headers(doc, code, en):
    for part in all_header_parts(doc):
        for t in part.tables:
            for r in t.rows:
                cs = ucells(r)
                for c in cs:  # ô gộp kiểu "No: 01074/N2.25/DG/E"
                    if "N2.25" in c.text and not CODE_RX.match(c.text.strip()):
                        new = re.sub(r"0*(1074|967)\s*/\s*N2\.25\s*/\s*DG\s*(/\s*E)?",
                                     lambda m: code + ("/E" if en and m.group(2) else ""), c.text)
                        if new != c.text:
                            set_cell(c, new.strip() + " ")
                fix_code_cells(cs, code, en)
                for c in cs:
                    if re.fullmatch(r"\d{1,2}\s*/\s*\d{1,2}\s*/\s*\d{4}", c.text.strip().replace(" ", "")):
                        set_cell(c, CERT_DATE)


def cover_2026(doc, full, en, ctx):
    """Trang bìa theo form 2026 (người dùng chốt 30/11/2026: "bảng trong trang 1 vẫn giữ nguyên, tham khảo bảng
    trình bày số liệu của năm 2025 … các bảng nào có số liệu thì lấy của năm 2025"): Table 0 + header bìa lấy từ
    template TAG phòng sạch 2026 (mục 1–9, "Xem Phụ lục đính kèm"), điền TAG; phụ lục giữ bảng số liệu form 2025,
    đánh số lại 10.x -> 9.x."""
    from Core.Builders.tag_context import render
    tpl = docx.Document(str(ROOT / "Core" / "Templates" /
                            f"TBKQ - {'en' if en else 'viet'} - phong sach.docx"))
    ctx = dict(ctx, so_ct=f"{full}/E" if en else full, ngay_ct=HDR_DATE, ma_hs=full)
    render(tpl, ctx)

    def sect0_break(body):
        return next(el for el in body if el.tag == W + "p" and el.find(".//" + W + "sectPr") is not None)

    tb, ob = tpl.element.body, doc.element.body
    tbrk, obrk = sect0_break(tb), sect0_break(ob)
    for el in list(ob):  # bỏ bìa form 2025
        if el is obrk:
            break
        ob.remove(el)
    for el in tb:
        if el is tbrk:
            break
        obrk.addprevious(copy.deepcopy(el))
    # bìa 1 trang (Căn cứ 4 QCVN đủ tên + 5 thiết bị): giãn dòng exact 13,5pt trong Table 0, trừ khối chữ ký
    t0 = next(el for el in ob if el.tag == W + "tbl")
    for tr in t0.findall(W + "tr")[:-2]:
        for p in tr.iter(W + "p"):
            pPr = p.find(W + "pPr")
            if pPr is None:
                pPr = OxmlElement("w:pPr")
                p.insert(0, pPr)
            sp = pPr.find(W + "spacing")
            if sp is None:
                sp = OxmlElement("w:spacing")
                pPr.insert(1 if pPr.find(W + "pStyle") is not None else 0, sp)
            sp.set(qn("w:line"), "270")
            sp.set(qn("w:lineRule"), "exact")
    # header bìa + lề trang bìa theo form 2026
    s0, ts0 = doc.sections[0], tpl.sections[0]
    s0.different_first_page_header_footer = False
    for dst in (s0.header,):
        el = dst._element
        for k in list(el):
            el.remove(k)
        for k in ts0.header._element:
            el.append(copy.deepcopy(k))
    pm, tpm = s0._sectPr.find(qn("w:pgMar")), ts0._sectPr.find(qn("w:pgMar"))
    if pm is not None and tpm is not None:
        pm.getparent().replace(pm, copy.deepcopy(tpm))
    # đề mục phụ lục: "10.1 / 10.2" đánh số tự động theo danh sách bìa 2025 -> chữ "9.1 / 9.2"
    heads = {"Nội dung thực hiện": "9.1", "Kết quả giám định": "9.2",
             "Performance content": "9.1.", "Inspection result": "9.2."}
    appendix = []
    seen = False
    for el in ob:  # chỉ phần sau ngắt section bìa (mục "9. Kết quả giám định" của bìa cũng đánh số tự động)
        if seen:
            appendix.extend(el.iter(W + "p"))
        seen = seen or el is obrk
    for p in appendix:
        pPr = p.find(W + "pPr")
        tx = "".join(t.text or "" for t in p.iter(W + "t")).strip()
        if pPr is not None and pPr.find(W + "numPr") is not None and tx in heads:
            pPr.remove(pPr.find(W + "numPr"))
            ind = pPr.find(W + "ind")
            if ind is None:
                ind = OxmlElement("w:ind")
                pPr.append(ind)
            for a in list(ind.attrib):
                del ind.attrib[a]
            ind.set(qn("w:left"), "0")
            ind.set(qn("w:firstLine"), "0")
            t = next(p.iter(W + "t"))
            t.text = f"{heads[tx]} " + t.text.lstrip()
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for t in ob.iter(W + "t"):
        if t.text and t.text.startswith("10.2."):
            t.text = "9.2." + t.text[5:]


def header_footer_2026(doc, full, en):
    """Header / footer trang giấy theo form 2026 (người dùng chốt 30/11/2026: "giữ header và footer
    trang giấy theo form 2026"; form 2025 chỉ tham khảo bảng để trình bày). Chép từ template TAG
    phòng sạch 2026: phụ lục "Phụ lục / CHỨNG THƯ GIÁM ĐỊNH / Số: … - Ngày …" (EN "Appendix /
    INSPECTION CERTIFICATE / No: …/E – Date: …"), footer "Trang PAGE/SECTIONPAGES"; footer bìa
    "Ghi chú: Kết quả giám định này chỉ có giá trị …"."""
    tpl = docx.Document(str(ROOT / "Core" / "Templates" /
                            f"TBKQ - {'en' if en else 'viet'} - phong sach.docx"))
    so = f"{full}/E" if en else full

    def fill(dst, src):
        el = dst._element
        for k in list(el):
            el.remove(k)
        for k in src._element:
            el.append(copy.deepcopy(k))
        for t in el.iter(W + "t"):
            if t.text and "{{" in t.text:
                t.text = t.text.replace("{{ so_ct }}", so).replace("{{ ngay_ct }}", HDR_DATE)

    ts0, ts1 = tpl.sections[0], tpl.sections[1]
    s0 = doc.sections[0]
    fill(s0.first_page_footer if s0.different_first_page_header_footer else s0.footer, ts0.footer)
    for s in doc.sections[1:]:
        s.different_first_page_header_footer = False
        s.header.is_linked_to_previous = False
        s.footer.is_linked_to_previous = False
        fill(s.header, ts1.header)
        fill(s.footer, ts1.footer)
        # lề trang + khoảng header/footer phụ lục như form 2026
        pm, tpm = s._sectPr.find(qn("w:pgMar")), ts1._sectPr.find(qn("w:pgMar"))
        if pm is not None and tpm is not None:
            pm.getparent().replace(pm, copy.deepcopy(tpm))
    if not HDR_DATE:  # form BM201.06: header phụ lục chỉ "Số: …" / "No: …"
        from Core.Styling.elements import apply_new_form_header
        apply_new_form_header(doc)


def footer_numpages(doc):
    """Footer 2025 ghi tổng trang tĩnh ("Trang PAGE/5") -> trường NUMPAGES."""
    def rtext(r):
        return "".join(t.text or "" for t in r.findall(W + "t"))

    for part in all_header_parts(doc):
        for p in part._element.iter(W + "p"):
            runs = [r for r in p.findall(W + "r")]
            for k, r in enumerate(runs):
                tx = rtext(r).strip()
                prev = rtext(runs[k - 1]) if k else ""
                if k and re.fullmatch(r"/?\d{1,2}", tx) and (prev.endswith("/") or tx.startswith("/")):
                    if tx.startswith("/"):  # run "/5" -> "/" + trường
                        r.find(W + "t").text = "/"
                        nr = copy.deepcopy(r)
                        r.addnext(nr)
                        r = nr
                        r.find(W + "t").text = tx[1:]
                    fld = OxmlElement("w:fldSimple")
                    fld.set(qn("w:instr"), " SECTIONPAGES ")  # phụ lục đánh số riêng (AGENTS mục 4)
                    r.addprevious(fld)
                    fld.append(r)
                    break


def ensure_ending_line(doc):
    """Bỏ mọi đường kẻ cũ của form 2025 (đường thinThick sau bảng bụi, line VML dưới bảng tổng hợp, line neo
    theo trang trong ô ghi chú) rồi đặt 1 đường kết thúc chuẩn (AGENTS mục 5)."""
    from Core.Styling.elements import add_document_ending_line
    body = doc.element.body
    WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"
    V = "{urn:schemas-microsoft-com:vml}"
    for p in list(body.iter(W + "p")):
        for r in list(p.findall(W + "r")):
            x_lines = list(r.iter(V + "line")) + [s for s in r.iter(WPS + "wsp")
                                                  if s.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}prstGeom[@prst='line']") is not None
                                                  or "thinThick" in s.xml]
            if x_lines and not list(r.iter("{http://schemas.openxmlformats.org/drawingml/2006/picture}pic")):
                r.getparent().remove(r)
    add_document_ending_line(doc)


# ----------------------------------------------------------------------------------------------
# Bảng kết quả (khuôn 2025: STT | Vị trí | Số mẫu đạt | Số mẫu không đạt; Tổng cộng; tổng hợp)
# ----------------------------------------------------------------------------------------------
def fill_result_table(table, items, lang, kind_vn, kind_en, unit_suffix=""):
    """items: (vị trí, chuỗi giá trị, đạt?) -> trả (n, n_ok, n_ng)."""
    rows = list(table.rows)
    first = next(i for i, r in enumerate(rows) if ucells(r)[0].text.strip() == "1")
    tot = next(i for i, r in enumerate(rows) if ucells(r)[0].text.strip().lower().startswith(("tổng cộng", "total")))
    proto = copy.deepcopy(rows[first]._tr)
    anchor = rows[tot]._tr
    for r in rows[first:tot]:
        r._tr.getparent().remove(r._tr)
    ok = ng = 0
    for i, (loc, txt, good) in enumerate(items, 1):
        tr = copy.deepcopy(proto)
        anchor.addprevious(tr)
        cs = ucells(_Row(tr, table))
        set_cell(cs[0], str(i))
        set_cell(cs[1], loc)
        if good:
            ok += 1
            set_cell(cs[2], txt, bold=False)
            set_cell(cs[3], "-", bold=False)
        else:
            ng += 1
            set_cell(cs[2], "-", bold=False)
            set_cell(cs[3], txt, bold=True)
    cs = ucells(_Row(anchor, table))
    set_cell(cs[1], n2(ok))
    set_cell(cs[2], n2(ng))
    tune_table(table, first)
    # dòng tổng hợp
    rows = list(table.rows)
    k = [i for i, r in enumerate(rows) if ucells(r)[0].text.strip().lower().startswith(("tổng hợp", "summary"))]
    if k:
        i0 = k[0]
        c1, c2 = ucells(rows[i0 + 1])[0], ucells(rows[i0 + 2])[0]
        if lang == "vn":
            set_cell(c1, f"\t+ Tổng số mẫu {kind_vn}: {n2(len(items))}")
            set_cell(c2, f"\t+ Tổng số mẫu {kind_vn} vượt giới hạn cho phép: {n2(ng)}{unit_suffix}")
        else:
            set_cell(c1, f"+ Total number of {kind_en} samples: {n2(len(items))}")
            set_cell(c2, f"+ Total number of {kind_en} samples exceeding the permissible limit: {n2(ng)}")
    return len(items), ok, ng


def keep_next(p_el, on=True):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)
    k = pPr.find(qn("w:keepNext"))
    if on and k is None:
        pPr.insert(0, OxmlElement("w:keepNext"))
    elif not on and k is not None:
        pPr.remove(k)


def tune_table(table, first):
    """Cột vị trí rộng hơn (tên EN dài -> VN = EN cùng số dòng); giữ tiêu đề + 3 hàng đầu liền nhau."""
    grid = table._tbl.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol"))
    FR = (0.07, 0.53, 0.20, 0.20)
    # lề ô trái/phải 0,1 cm (AGENTS mục 15, bảng cột hẹp ở 13pt): "Non-compliant" EN nằm 1 dòng,
    # tiêu đề 2 dòng như VN "Số mẫu / không đạt" -> VN = EN cùng số trang
    tblPr = table._tbl.find(qn("w:tblPr"))
    mar = tblPr.find(qn("w:tblCellMar"))
    if mar is None:
        mar = OxmlElement("w:tblCellMar")
        lk = tblPr.find(qn("w:tblLook"))
        (lk.addprevious(mar) if lk is not None else tblPr.append(mar))  # đúng thứ tự schema: tblCellMar trước tblLook
    for side in ("left", "right"):
        e = mar.find(qn("w:" + side))
        if e is None:
            e = OxmlElement("w:" + side)
            mar.append(e)
        e.set(qn("w:w"), "57")
        e.set(qn("w:type"), "dxa")
    if len(cols) in (4, 5):
        total = sum(int(c.get(qn("w:w"))) for c in cols[:4])
        for c, f in zip(cols, FR):
            c.set(qn("w:w"), str(int(total * f)))
        for tr in table._tbl.findall(qn("w:tr")):
            tcs = tr.findall(qn("w:tc"))
            if len(tcs) == 4:
                for tc, f in zip(tcs, FR):
                    w = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
                    if w is not None:
                        w.set(qn("w:type"), "pct")
                        w.set(qn("w:w"), str(int(5000 * f)))
    trs = table._tbl.findall(qn("w:tr"))
    # form VN để hàng 454 twips, form EN 425 -> đồng bộ 425 (AGENTS mục 3, 9: 400–455) để VN = EN ngắt cùng chỗ
    for tr in trs:
        h = tr.find(qn("w:trPr") + "/" + qn("w:trHeight"))
        if h is not None and 430 <= int(h.get(qn("w:val"), "0")) <= 460:
            h.set(qn("w:val"), "425")
    tot = next(i for i, tr in enumerate(trs)
               if "".join(t.text or "" for t in tr.iter(W + "t")).strip().lower().startswith(("tổng cộng", "total")))
    for i, tr in enumerate(trs):
        for p in tr.iter(W + "p"):
            # tiêu đề + 3 hàng đầu; 2 hàng cuối + Tổng cộng + dòng tổng hợp liền nhau (trừ hàng cuối bảng)
            # tiêu đề + 3 hàng dữ liệu đầu (AGENTS mục 3: 3–4 hàng) — 4 hàng làm bảng ồn 146748 VN rớt trang
            keep_next(p, i < first + 2 or (tot - 1 <= i < len(trs) - 1))


def light_items(areas, lang, suffix):
    out = []
    for a in sorted(areas, key=lambda a: LIGHT_ORDER(a)):
        for lab, val in a["lux"]:
            out.append((f"{rname(a['room'], lang)} - {lab}", num(val, 1, lang) + suffix, val >= LIM_LUX))
    return out


_LORD = ["Khu vực nhận mẫu bệnh phẩm", "Phòng Sinh hóa - Miễn dịch", "Phòng Huyết học - Truyền máu",
         "Phòng Sinh học phân tử", "Phòng Vi sinh - Ký sinh trùng", "Phòng hành chính"]


def LIGHT_ORDER(a):
    """Thứ tự bảng độ sáng như form 2025: nhận mẫu, sinh hóa, huyết học, PCR/tách chiết, vi sinh (+ hành chính)."""
    return _LORD.index(a["room"])


def noise_items(areas, lang, sep=True):
    return [(f"{rname(a['room'], lang)} - {a['kv']}", num(a["noise_val"], 1, lang) + " " + noise_mark(a),
             a["noise_val"] <= noise_limit(a)) for a in areas]


def dust_items(areas, lang):
    return [(f"{rname(a['room'], lang)} - {a['kv']}", num(a["dust_val"], 3, lang), a["dust_val"] <= LIM_DUST)
            for a in areas]


def vkh_items(areas, lang, key, nd, lim):
    return [(f"{rname(a['room'], lang)} - {a['kv']}", num(a[key], nd, lang), lim[0] <= a[key] <= lim[1])
            for a in areas]


def clone_after(anchor_el, el):
    new = copy.deepcopy(el)
    anchor_el.addnext(new)
    return new


# ----------------------------------------------------------------------------------------------
# TBKQ
# ----------------------------------------------------------------------------------------------
def build_tbkq(code, lang, pages=None):
    c = CFG[code]
    en = lang == "en"
    src = c["src"] / (c["tbkq_en"] if en else c["tbkq_vn"])
    doc = docx.Document(str(src))
    full = f"Q326D{code}"
    areas = c["areas"]

    fix_headers(doc, full, en)
    footer_numpages(doc)
    # phụ lục đánh số lại từ 1 (Trang 1/N … N/N, N = tổng trang − 1 — AGENTS mục 4, UpChungThu)
    for s in doc.sections[1:2]:
        sp = s._sectPr
        pg = sp.find(qn("w:pgNumType"))
        if pg is None:
            pg = OxmlElement("w:pgNumType")
            sp.append(pg)
        pg.set(qn("w:start"), "1")
    # bìa không ghi số trang (như form 1074); form 967 để "Trang 1/…" + 2 dòng trống ở footer bìa làm tràn chữ ký
    s0 = doc.sections[0]
    if s0.different_first_page_header_footer and not s0.first_page_footer.is_linked_to_previous:
        ftr = s0.first_page_footer._element
        alltxt = "".join(t.text or "" for t in ftr.iter(W + "t"))
        if re.search(r"Trang|Page", alltxt):
            kids = [k for k in ftr if k.tag in (W + "p", W + "tbl", W + "sdt")]
            keep = next(k for k in kids if k.tag == W + "p")
            for k in kids:
                if k is not keep:
                    ftr.remove(k)
            for el in list(keep):
                if el.tag != qn("w:pPr"):
                    keep.remove(el)

    # --- Table 0 (bìa)
    t0 = tables_with(doc, "TECHNICAL INSPECTION REPORT" if en else "CHỨNG THƯ GIÁM ĐỊNH")[0]
    for t in doc.tables:  # bảng "Số : 01074 /N2.25/ DG | Ngày" trên bìa VN
        if t is t0:
            continue
        txt = t._tbl.xpath("string(.)")
        if ("Số" in txt or "No" in txt) and len(t.rows) == 1 and re.search(r"N2\.25", txt):
            cs = ucells(t.rows[0])
            fix_code_cells(cs, full, en)
            for cc in cs:
                if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", cc.text.strip().replace(" ", "")):
                    set_cell(cc, CERT_DATE)
    r = find_row(t0, "Request & Registration" if en else "Phiếu yêu cầu")
    cs = ucells(r)
    fix_code_cells(cs, full, False)
    set_cell(cs[-1], c["reg_date"])
    labels = (["Client", "Address", "Request", "Location of performance", "Time of performance",
               "Implementation procedure", "Inspection results"] if en else
              ["Đơn vị yêu cầu", "Địa chỉ", "Nội dung yêu cầu", "Địa điểm thực hiện", "Thời gian thực hiện",
               "Quy trình thực hiện", "Kết quả giám định"])
    req_vn = ("Đo nhiệt độ, độ ẩm, tốc độ gió, độ sáng, độ ồn và tổng bụi lơ lửng (TSP) "
              "trong không khí phòng làm việc")
    req_en = ("Measuring the temperature, humidity, air velocity, light intensity, noise level and total "
              "suspended particulates (TSP) in the office air.")
    pg = pages or 0
    vals = ([c["client_en"], c["addr_en"], req_en, c["loc_en"], f"From {SAMPLE_DATE}",
             "QUATEST 3 3030:2025, N2.TC.01, N2.TC.02, N2.TC.06",
             f"See from page 1/{pg - 1} to page {pg - 1}/{pg - 1}" if pg else "See from page 2/……… to page ………"] if en else
            [c["client_vn"], c["addr_vn"], req_vn, c["loc_vn"], f"Từ ngày {SAMPLE_DATE}",
             "QUATEST 3 3030:2025, N2.TC.01, N2.TC.02, N2.TC.06",
             f"Xem từ trang 1/{pg - 1} đến trang {pg - 1}/{pg - 1}" if pg else "Xem từ trang 2/……… đến trang ………"])
    for lab, val in zip(labels, vals):
        rr = find_row(t0, lab)
        set_cell(ucells(rr)[-1], val)
    # thiết bị (hàng ngay sau "Thiết bị sử dụng")
    rows = list(t0.rows)
    k = next(i for i, rr in enumerate(rows) if ucells(rr)[0].text.strip().startswith("Equipment" if en else "Thiết bị"))
    names = [eqn(e, lang) for e in EQUIP]
    set_cell_lines(ucells(rows[k + 1])[0], [n + (";" if i < len(names) - 1 else ".") for i, n in enumerate(names)])
    # căn cứ
    k = next(i for i, rr in enumerate(rows) if ucells(rr)[0].text.strip().startswith("Applicable" if en else "Căn cứ"))
    if en:
        basis = ["QCVN 26:2016/BYT - National Technical Regulation on Microclimate - Permissible Value of "
                 "Microclimate at the Workplace;",
                 "QCVN 22:2016/BYT - National Technical Regulation on Lighting - Permissible Levels of Lighting "
                 "in the Workplace;",
                 "QCVN 24:2016/BYT - National Technical Regulation on Noise - Permissible Exposure Levels of "
                 "Noise in the Workplace;",
                 "QCVN 02:2019/BYT - National Technical Regulation on Dust - Permissible Exposure Limit Value "
                 "of Dust at the Workplace."]
    else:
        basis = ["QCVN 26:2016/BYT - Quy chuẩn kỹ thuật quốc gia về vi khí hậu - Giá trị cho phép vi khí hậu "
                 "tại nơi làm việc;",
                 "QCVN 22:2016/BYT - Quy chuẩn kỹ thuật quốc gia về chiếu sáng - Mức cho phép chiếu sáng nơi "
                 "làm việc;",
                 "QCVN 24:2016/BYT - Quy chuẩn kỹ thuật quốc gia về tiếng ồn - Mức tiếp xúc cho phép tiếng ồn "
                 "tại nơi làm việc;",
                 "QCVN 02:2019/BYT - Quy chuẩn kỹ thuật quốc gia về bụi amiăng, bụi chứa silic, bụi không chứa "
                 "silic, bụi bông và bụi than - Giá trị giới hạn tiếp xúc cho phép bụi tại nơi làm việc."]
    set_cell_lines(ucells(rows[k + 1])[0], basis)
    # giám định viên: theo gdv_signer (AGENTS mục 13; Phát ký đang tạm tắt -> Nguyễn Xuân Nam)

    # --- 10.1 Nội dung thực hiện
    for p in doc.paragraphs:
        tx = p.text
        if tx.strip().startswith("- Quá trình đo") or tx.strip().startswith("- Measurement process"):
            if en:
                set_par(p, "- Measurement process for temperature, humidity, air velocity, illuminance, noise level, "
                           f"and total suspended particulates (TSP) was carried out as instructed by the representative "
                           f"of the {c['short_en']}. The measurement locations and number of measurement "
                           "locations as follows:")
            else:
                set_par(p, "- Quá trình đo nhiệt độ, độ ẩm, tốc độ gió, độ sáng, độ ồn và tổng bụi lơ lửng (TSP) được "
                           f"thực hiện theo chỉ định của đại diện {c['short_vn']}. Các khu vực đo và số vị trí đo "
                           "cụ thể như sau:")
    rooms = []
    for a in areas:
        if a["room"] not in rooms:
            rooms.append(a["room"])
    cnt = {rm: sum(1 for a in areas if a["room"] == rm) for rm in rooms}
    loc_tabs = tables_with(doc, "Measurement location" if en else "Khu vực đo")
    loc_tabs = [t for t in loc_tabs if len(t.columns) <= 5 and "Giới hạn" not in t._tbl.xpath("string(.)")
                and "Permissible" not in t._tbl.xpath("string(.)")]
    if loc_tabs:
        t = loc_tabs[0]
        add_column(t, 1, "Microclimate" if en else "Vi khí hậu")
        rows = list(t.rows)
        proto = copy.deepcopy(rows[2]._tr)
        for rr in rows[2:]:
            rr._tr.getparent().remove(rr._tr)
        for rm in rooms:
            tr = copy.deepcopy(proto)
            t._tbl.append(tr)
            cs = ucells(_Row(tr, t))
            n = cnt[rm]
            for cc, v in zip(cs, [rname(rm, lang), n2(n), n2(n), n2(n), n2(4 * n)]):
                set_cell(cc, v)
    else:  # form 967: danh sách đoạn "Khu vực …\t: 01 vị trí"
        lst = [p for p in doc.paragraphs if re.search(r":\s*0\d\s*(vị trí|points?)", p.text)]
        proto = lst[0]
        for p in lst[1:]:
            p._p.getparent().remove(p._p)
        anchor = proto._p
        for rm in reversed(rooms):
            n = cnt[rm]
            newp = copy.deepcopy(anchor)
            anchor.addnext(newp)
            nm = rname(rm, lang)
            tabs = "\t" if len(nm) > 28 else "\t\t"
            if en:
                txt = f"{nm}{tabs}: {n2(n)} location{'s' if n > 1 else ''} ({n2(4 * n)} illuminance locations)"
            else:
                txt = f"{nm}{tabs}: {n2(n)} vị trí ({n2(4 * n)} vị trí đo độ sáng)"
            set_par(Paragraph(newp, proto._parent), txt)
        anchor.getparent().remove(anchor)

    # --- 10.2.1 Ánh sáng
    tl = tables_with(doc, "QCVN 22:2016")[0]
    proto_txt = ucells(list(tl.rows)[3])[2].text
    suffix = " ⁽¹⁾" if " ⁽¹⁾" in proto_txt or " (1)" in proto_txt else "⁽¹⁾"
    if code == "146748":
        set_cell(ucells(tl.rows[1])[1], ("Medical room, administration room: ≥ 500 ⁽¹⁾" if en
                                         else "Phòng y tế, phòng hành chính: ≥ 500 ⁽¹⁾"))
    st = {}
    st["light"] = fill_result_table(tl, light_items(areas, lang, suffix), lang, "cường độ sáng", "illuminance")

    # --- 10.2.2 Ồn
    tn = tables_with(doc, "QCVN 24:2016")[0]
    nested = ucells(tn.rows[1])[1].tables
    if nested:
        nt = nested[0]
        r0 = nt.rows[0]
        # "Phòng thí nghiệm" (= EN "Laboratories"): 1 dòng, tiêu đề bảng ồn VN không cao hơn EN (VN = EN ngắt cùng chỗ)
        set_cell(ucells(r0)[0], "Laboratories" if en else "Phòng thí nghiệm")
        set_cell(ucells(r0)[1], ": ≤ 80⁽¹⁾")
        if code == "146748":
            tr = copy.deepcopy(r0._tr)
            r0._tr.addnext(tr)
            cs = ucells(_Row(tr, nt))
            set_cell(cs[0], "Administration room" if en else "Phòng hành chính")
            set_cell(cs[1], ": ≤ 65⁽²⁾")
        # bảng lồng nhãn | mức: cột nhãn 68 %, mức 32 % (cột ngoài đã đổi tỉ lệ)
        g = nt._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
        tw = sum(int(x.get(qn("w:w"))) for x in g)
        for x, f in zip(g, (0.70, 0.30)):
            x.set(qn("w:w"), str(int(tw * f)))
        for tr in nt._tbl.findall(qn("w:tr")):
            for tc, f in zip(tr.findall(qn("w:tc")), (0.70, 0.30)):
                w = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
                if w is not None:
                    w.set(qn("w:type"), "pct")
                    w.set(qn("w:w"), str(int(5000 * f)))
    st["noise"] = fill_result_table(tn, noise_items(areas, lang), lang, "độ ồn", "noise")

    # --- 10.2.3 Bụi
    td = tables_with(doc, "QCVN 02:2019")[0]
    st["dust"] = fill_result_table(td, dust_items(areas, lang), lang, "bụi toàn phần", "TSP", " mẫu")

    # --- 10.2.4–10.2.6 Vi khí hậu (khuôn bảng bụi)
    head_dust = None
    for item in body_items(doc):
        if isinstance(item, Paragraph) and re.match(r"\s*10\.2\.3", item.text):
            head_dust = item
    anchor = td._tbl
    vk = [("10.2.4", "Nhiệt độ tại khu vực làm việc", "Temperature in workplace", "Nhiệt độ (°C)", "Temperature (°C)",
           "20 – 34", "t", 1, LIM_T, "nhiệt độ", "temperature"),
          ("10.2.5", "Độ ẩm tại khu vực làm việc", "Relative humidity in workplace", "Độ ẩm (%)",
           "Relative humidity (%)", "40 – 80", "rh", 1, LIM_RH, "độ ẩm", "relative humidity"),
          ("10.2.6", "Tốc độ gió tại khu vực làm việc", "Air velocity in workplace", "Tốc độ gió (m/s)",
           "Air velocity (m/s)", "0,1 – 1,5" if not en else "0.1 – 1.5", "v", 2, LIM_V, "tốc độ gió",
           "air velocity")]
    for (no, hvn, hen, cvn, cen, lim, key, nd, rng, kvn, ken) in vk:
        sp = OxmlElement("w:p")
        anchor.addnext(sp)
        hp = copy.deepcopy(head_dust._p)
        sp.addnext(hp)
        set_par(Paragraph(hp, head_dust._parent), f"{no} {hen if en else hvn}")
        keep_next(hp)
        nt_el = copy.deepcopy(td._tbl)
        hp.addnext(nt_el)
        nt = Table(nt_el, td._parent)
        # bỏ dòng ghi chú (a)
        for rr in list(nt.rows):
            tx = ucells(rr)[0].text.strip()
            if tx.startswith("Ghi chú") or tx.startswith("Note"):
                rr._tr.getparent().remove(rr._tr)
        set_cell(ucells(nt.rows[0])[0], ("Permissible limit specified in\nQCVN 26:2016/BYT" if en
                                         else "Giới hạn cho phép tại\nQCVN 26:2016/BYT"))
        set_cell(ucells(nt.rows[0])[1], cen if en else cvn)
        set_cell(ucells(nt.rows[1])[1], lim)
        st[key] = fill_result_table(nt, vkh_items(areas, lang, key, nd, rng), lang, kvn, ken)
        anchor = nt_el

    # --- Tổng hợp
    key = "SUMMARY OF OCCUPATIONAL" if en else "TỔNG HỢP KẾT QUẢ QUAN TRẮC"
    summ = [el for el in doc.element.body.iter(W + "tbl")
            if key in "".join(t.text or "" for t in el.iter(W + "t"))[:120]
            and not any(key in "".join(t.text or "" for t in x.iter(W + "t"))[:120]
                        for x in el.iter(W + "tbl") if x is not el)]
    if summ:
        el = summ[0]
        if el.getparent().tag == W + "tc" or el.getprevious() is not None:
            # form VN 2025: bảng tổng hợp lồng trong ô "Ghi chú" của bảng bụi -> chuyển xuống cuối
            par = el.getparent()
            par.remove(el)
            if par.tag == W + "tc" and par[-1].tag != W + "p":
                par.append(OxmlElement("w:p"))
            sp = OxmlElement("w:p")
            anchor.addnext(sp)
            sp.addnext(el)
        ts = Table(el, td._parent)
    else:  # bản VN 2025 thiếu bảng tổng hợp (PDF 2025 có) -> lấy khuôn bảng EN, dịch
        en_doc = docx.Document(str(c["src"] / c["tbkq_en"]))
        ts_en = tables_with(en_doc, "SUMMARY OF OCCUPATIONAL")[0]
        sp = OxmlElement("w:p")
        anchor.addnext(sp)
        el = copy.deepcopy(ts_en._tbl)
        sp.addnext(el)
        ts = Table(el, td._parent)
    fill_summary(ts, st, lang)
    add_vias_notes(doc, en)
    for tbl in doc.tables:
        head = unicodedata_nfc(tbl._tbl.xpath("string(.)")[:60])
        if not head.startswith(("Giới hạn cho phép", "Permissible limit")):
            continue
        for sz in tbl._tbl.iter(qn("w:sz")):  # form 2025 lẫn 12pt ở cột STT (AGENTS mục 3: 13pt)
            if sz.get(qn("w:val")) == "24":
                sz.set(qn("w:val"), "26")
        for sz in tbl._tbl.iter(qn("w:szCs")):
            if sz.get(qn("w:val")) == "24":
                sz.set(qn("w:val"), "26")
        if en:  # tiêu đề cột EN 3–4 dòng làm bảng EN dài hơn VN (AGENTS mục 9) -> rút gọn
            for r in tbl.rows[:4]:
                for cc in ucells(r):
                    tx = re.sub(r"\s+", " ", cc.text).strip()
                    if tx == "Number of compliant samples":
                        set_cell(cc, "Compliant samples")
                    elif tx == "Number of non-compliant samples":
                        set_cell(cc, "Non-compliant samples")
    for t in doc.element.body.iter(W + "t"):  # bảng khu vực (không phải bảng kết quả)
        if t.text and unicodedata_nfc(t.text).strip() == "Số lượng vị trí đo":
            t.text = "Số lượng vị trí"
    if en:  # AGENTS mục 6: EN gọi "location(s)", không "point(s)"
        for t in doc.element.body.iter(W + "t"):
            if t.text and "point" in t.text:
                t.text = (t.text.replace("Number of measurement point", "Number of measurement locations")
                          .replace("measuring point", "measuring locations"))
    from Core.Builders.tag_context import style_note_tables
    style_note_tables(doc)
    # đoạn trống thừa của form 2025 ngay trước tiêu đề 10.2.x (AGENTS mục 3 — không để khoảng trắng lớn)
    for p in list(doc.paragraphs):
        # "10.2. Kết quả giám định / Inspection result" là đề mục đánh số tự động (chữ không có "10.2")
        # -> đi liền 10.2.1, không để rớt lẻ cuối trang (người dùng báo 30/11/2026, 149821 EN)
        if p.text.strip() in ("Kết quả giám định", "Inspection result"):
            keep_next(p._p)
        if re.match(r"\s*10\.2\.\d", p.text) or p.text.strip() in ("Kết quả giám định", "Inspection result"):
            prev = p._p.getprevious()
            while prev is not None and prev.tag == W + "p" and not ptext(Paragraph(prev, p._parent)).strip() \
                    and prev.find(".//" + W + "drawing") is None and prev.find(".//" + W + "sectPr") is None:
                pp = prev.getprevious()
                prev.getparent().remove(prev)
                prev = pp
    fit_letterhead(doc, t0, full, en, c.get("cover_shift_pt", {}).get(lang, 0))
    for p in doc.paragraphs:  # tiêu đề mục đi liền bảng
        if re.match(r"\s*10\.\d", p.text):
            keep_next(p._p)
        if "Tại thời điểm đo" in p.text:  # theo chữ BBLM; tránh cụm "điểm đo" (AGENTS mục 6)
            set_par(p, p.text.replace("Tại thời điểm đo", "Tại thời điểm thực hiện"))
    # lặp tiêu đề bảng khi sang trang (AGENTS mục 3)
    for t in doc.tables:
        trs = t._tbl.findall(qn("w:tr"))
        nh = 0
        for i, tr in enumerate(trs[:4]):
            tx = "".join(x.text or "" for x in tr.iter(W + "t")).strip()
            if re.match(r"^\d+\b", tx) and i:
                break
            nh = i + 1
        if "".join(x.text or "" for x in trs[0].iter(W + "t")).strip().startswith(("Khu vực đo", "Measurement location")):
            nh = 2
        if t._tbl is t0._tbl or nh in (0, len(trs)) or len(trs) < 4:
            continue
        for tr in trs[:nh]:
            trPr = tr.find(qn("w:trPr"))
            if trPr is None:
                trPr = OxmlElement("w:trPr")
                tr.insert(0 if tr.find(qn("w:tblPrEx")) is None else 1, trPr)
            if trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))
    shrink_cover(t0, tight=c.get("tight_cover", False))
    scale_layout(doc, c.get("layout_scale", 0.85))
    ensure_ending_line(doc)
    eq_lines = [f"- {n};" for n in names]
    eq_lines[-1] = eq_lines[-1][:-1] + "."
    cover_2026(doc, full, en, {
        "kh_ten": c["client_en" if en else "client_vn"], "kh_dia_chi": c["addr_en" if en else "addr_vn"],
        "ngay_dk": c["reg_date"], "noi_dung_yc": req_en if en else req_vn, "ngay_gd": SAMPLE_DATE,
        "dia_diem": c["loc_en" if en else "loc_vn"],
        "quy_trinh": "QUATEST 3 3030:2025, N2.TC.01, N2.TC.02, N2.TC.06",
        "thiet_bi": "\n".join(eq_lines), "can_cu": "\n".join("- " + b for b in basis),
        "ket_qua_gd": "See the attached Appendix" if en else "Xem Phụ lục đính kèm", "is_en": en,
        "gdv_chuc_danh": "INSPECTOR" if en else "GIÁM ĐỊNH VIÊN",
        "gdv_ten": gdv_signer("Phát")[1 if en else 0],
        "ld_chuc_danh_1": "FOR DIRECTOR" if en else "KT. GIÁM ĐỐC",
        "ld_chuc_danh_2": "VICE DIRECTOR" if en else "PHÓ GIÁM ĐỐC",
        "ld_ten": "Le Dang Huyen" if en else "Lê Đăng Huyền"})
    header_footer_2026(doc, full, en)
    # lề ô 0,1 cm cho mọi bảng kết quả (cột "Non-compliant samples" EN 2 dòng như VN)
    for tbl in doc.element.body.iter(W + "tbl"):
        tx = "".join(x.text or "" for x in tbl.iter(W + "t"))
        if "on-compliant" not in tx and "không đạt" not in tx:
            continue
        for tcMar in tbl.iter(W + "tcMar"):
            for side in ("left", "right", "start", "end"):
                e = tcMar.find(qn("w:" + side))
                if e is not None:
                    tcMar.remove(e)
        tblPr = tbl.find(W + "tblPr")
        mar = tblPr.find(W + "tblCellMar")
        if mar is None:
            mar = OxmlElement("w:tblCellMar")
            lk = tblPr.find(qn("w:tblLook"))
            (lk.addprevious(mar) if lk is not None else tblPr.append(mar))  # đúng thứ tự schema: tblCellMar trước tblLook
        for side in ("left", "right"):
            e = mar.find(qn("w:" + side))
            if e is None:
                e = OxmlElement("w:" + side)
                mar.append(e)
            e.set(qn("w:w"), "57")
            e.set(qn("w:type"), "dxa")
        # lặp tiêu đề: chỉ các hàng tới hàng "STT / No." — hàng dữ liệu nhân từ hàng mẫu của form có thể mang
        # tblHeader làm hàng "1 …" lặp lên đầu trang sau (người dùng báo 30/11/2026, 9.2.1 và 9.2.3)
        trs = tbl.findall(W + "tr")
        hdr = next((i for i, tr in enumerate(trs)
                    if "".join(x.text or "" for x in tr.iter(W + "t")).strip().startswith(("STT", "TT", "No."))), None)
        if hdr is not None:
            for i, tr in enumerate(trs):
                trPr = tr.find(W + "trPr")
                th = trPr.find(W + "tblHeader") if trPr is not None else None
                if i <= hdr and th is None:
                    if trPr is None:
                        trPr = OxmlElement("w:trPr")
                        tr.insert(0 if tr.find(W + "tblPrEx") is None else 1, trPr)
                    trPr.append(OxmlElement("w:tblHeader"))
                elif i > hdr and th is not None:
                    trPr.remove(th)
        # tiêu đề cột "Số mẫu / không đạt", "Non-compliant / samples": xuống dòng cố định (không tràn viền ô,
        # không gãy "không / đạt")
        for p in tbl.iter(W + "p"):
            ts = [x for x in p.iter(W + "t")]
            full_t = "".join(x.text or "" for x in ts).strip()
            split = {"Số mẫu không đạt": ("Số mẫu", "không đạt"),
                     "Non-compliant samples": ("Non-compliant", "samples")}.get(full_t)
            if not split:
                continue
            for x in ts[1:]:
                x.text = ""
            ts[0].text = split[0]
            r0 = ts[0].getparent()
            r1 = copy.deepcopy(r0)
            for k in list(r1):
                if k.tag != W + "rPr":
                    r1.remove(k)
            r1.append(OxmlElement("w:br"))
            t1 = OxmlElement("w:t")
            t1.text = split[1]
            r1.append(t1)
            r0.addnext(r1)
        for r in tbl.iter(W + "r"):  # run STT không ghi cỡ -> Normal 12pt; bảng kết quả 13pt (AGENTS mục 3)
            if r.find(W + "t") is None:
                continue
            rPr = r.find(W + "rPr")
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            if rPr.find(W + "sz") is None:
                for tag in ("w:sz", "w:szCs"):
                    e = OxmlElement(tag)
                    e.set(qn("w:val"), "26")
                    rPr.append(e)
        # cột cố định theo lưới (autofit làm cột "Compliant samples" 4 cm, "Non-compliant" 2,6 cm -> 3 dòng)
        lay = tblPr.find(W + "tblLayout")
        if lay is None:
            lay = OxmlElement("w:tblLayout")
            mar.addprevious(lay)
        lay.set(qn("w:type"), "fixed")
        # độ rộng ô theo lưới (hàng "Tổng cộng" của form giữ 1220/1104 pct làm lệch 2 cột kết quả)
        grid = [int(g.get(qn("w:w"))) for g in tbl.find(W + "tblGrid")]
        gsum = sum(grid) or 1
        for tr in tbl.findall(W + "tr"):
            k = 0
            for tc in tr.findall(W + "tc"):
                tcPr = tc.find(W + "tcPr")
                gs = tcPr.find(W + "gridSpan") if tcPr is not None else None
                n = int(gs.get(qn("w:val"))) if gs is not None else 1
                w = tcPr.find(W + "tcW") if tcPr is not None else None
                if w is not None:
                    w.set(qn("w:type"), "pct")
                    w.set(qn("w:w"), str(round(5000 * sum(grid[k:k + n]) / gsum)))
                k += n
        if en:
            for p in tbl.iter(W + "p"):
                for ind in p.iter(W + "ind"):
                    if "".join(x.text or "" for x in p.iter(W + "t")).strip() == "Non-compliant samples":
                        ind.getparent().remove(ind)
    if en:  # tiêu đề cột bụi EN 2 dòng -> 1 dòng như VN "Bụi toàn phần" (VN = EN ngắt cùng chỗ, AGENTS mục 9)
        for t in doc.element.body.iter(W + "t"):
            if t.text == "Total suspended particulates":
                t.text = "Total dust"

    out_dir = ROOT / "Input" / code / "TBKQ"
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / f"TBKQ - {'en' if en else 'viet'} - MTLD - {full}.docx"
    doc.save(str(out))
    return out, st


def fit_letterhead(doc, t0, full, en, shift_pt):
    """Giấy tiêu đề 2026 (UpChungThu) đã in sẵn 'CHỨNG THƯ GIÁM ĐỊNH / INSPECTION CERTIFICATE' và ghi chú cuối
    trang -> bỏ dòng Số/tiêu đề/ghi chú của form 2025, thay bằng 1 dòng 'Số: … - Ngày …' dưới tiêu đề in sẵn
    (như chứng thư 2026, AGENTS mục 2)."""
    # bảng "Số : … Ngày" trên bìa (VN: thân văn bản; EN: header trang đầu)
    for t in list(doc.tables):
        if t._tbl is t0._tbl:
            continue
        if len(t.rows) == 1 and full in t._tbl.xpath("string(.)") and t._tbl.getnext() is not None \
                and doc.element.body.index(t._tbl) < doc.element.body.index(t0._tbl):
            t._tbl.getparent().remove(t._tbl)
    fh = doc.sections[0].first_page_header
    if not fh.is_linked_to_previous:
        for t in list(fh.tables):
            if full in t._tbl.xpath("string(.)"):
                t._tbl.getparent().remove(t._tbl)
    # đoạn trống trước bảng bìa (form VN 2025) -> bỏ
    prev = t0._tbl.getprevious()
    while prev is not None and prev.tag == W + "p" and not "".join(t.text or "" for t in prev.iter(W + "t")).strip() \
            and prev.find(".//" + W + "sectPr") is None and prev.find(".//" + W + "drawing") is None:
        pp = prev.getprevious()
        prev.getparent().remove(prev)
        prev = pp
    # hàng tiêu đề của form 2025 -> bỏ; dòng số / ngày đặt ở header trang đầu (như chứng thư 2026)
    t0._tbl.remove(t0._tbl.findall(qn("w:tr"))[0])
    txt = (f"No: {full}/E – Date: {HDR_DATE}" if en else f"Số: {full} - Ngày {HDR_DATE}")
    ps = fh.paragraphs
    p = ps[0]
    for extra in ps[1:]:
        extra._p.getparent().remove(extra._p)
    for el in list(p._p):
        if el.tag != qn("w:pPr"):
            p._p.remove(el)
    run = p.add_run(txt)
    run.font.bold = True
    run.font.size = docx.shared.Pt(13)
    run.font.name = "Times New Roman"
    p.alignment = 1
    p.paragraph_format.space_before = docx.shared.Pt(shift_pt)
    p.paragraph_format.space_after = docx.shared.Pt(0)
    p.paragraph_format.line_spacing = 1.0
    # ghi chú "Không được trích/ sao…" của form 2025 (giấy tiêu đề đã có ghi chú cuối trang)
    for tr in list(t0._tbl.findall(qn("w:tr"))):
        tx = unicodedata_nfc("".join(t.text or "" for t in tr.iter(W + "t"))).strip()
        if tx.startswith(("Ghi chú:", "Notice:")) and ("trích" in tx or "quoted" in tx):
            tr.getparent().remove(tr)


def unicodedata_nfc(s):
    import unicodedata
    return unicodedata.normalize("NFC", s)


NOTE_VIAS = {"vn": "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004.",
             "en": "The performance field is accredited to ISO 17020 - VIAS 004."}


def make_note_table(lines, en):
    """Bảng 'Ghi chú:' / 'Note:' 2 cột như template 2026 (nhãn gạch chân, nội dung 11pt nghiêng)."""
    from docx.oxml import parse_xml
    lab = "Note" if en else "Ghi chú"
    rpr = '<w:rPr><w:i/><w:iCs/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>'
    paras = "".join(
        f'<w:p><w:pPr><w:jc w:val="both"/>{rpr}</w:pPr><w:r>{rpr}<w:t xml:space="preserve">{ln}</w:t></w:r></w:p>'
        for ln in lines)
    xml = (f'<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
           f'<w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:jc w:val="center"/>'
           f'<w:tblLayout w:type="autofit"/><w:tblLook w:val="04A0"/></w:tblPr>'
           f'<w:tblGrid><w:gridCol w:w="994"/><w:gridCol w:w="8361"/></w:tblGrid>'
           f'<w:tr><w:trPr><w:cantSplit/></w:trPr>'
           f'<w:tc><w:tcPr><w:tcW w:w="531" w:type="pct"/></w:tcPr><w:p><w:pPr><w:ind w:right="-110"/>'
           f'<w:jc w:val="right"/>{rpr}</w:pPr><w:r><w:rPr><w:i/><w:iCs/><w:sz w:val="22"/><w:szCs w:val="22"/>'
           f'<w:u w:val="single"/></w:rPr><w:t>{lab}</w:t></w:r><w:r>{rpr}<w:t>:</w:t></w:r></w:p></w:tc>'
           f'<w:tc><w:tcPr><w:tcW w:w="4469" w:type="pct"/></w:tcPr>{paras}</w:tc></w:tr></w:tbl>')
    return parse_xml(xml)


def add_vias_notes(doc, en):
    """Câu công nhận ISO 17020 - VIAS 004 dưới mỗi bảng kết quả + bảng tổng hợp (người dùng chốt 23/11/2026:
    'Thêm câu VIAS 004'); ghi chú (a) của bảng bụi chuyển vào cùng bảng Ghi chú."""
    lang = "en" if en else "vn"
    targets = []
    for el in doc.element.body.findall(W + "tbl"):
        head = unicodedata_nfc("".join(t.text or "" for t in el.iter(W + "t"))[:120])
        if head.startswith(("Giới hạn cho phép", "Permissible limit", "TỔNG HỢP KẾT QUẢ", "SUMMARY OF OCCUPATIONAL")):
            targets.append(el)
    for el in targets:
        lines = [NOTE_VIAS[lang]]
        for tr in list(el.findall(W + "tr")):
            tx = unicodedata_nfc("".join(t.text or "" for t in tr.iter(W + "t"))).strip()
            if tx.startswith(("Ghi chú:", "Note:")):
                rest = re.sub(r"^(Ghi chú|Note)\s*:\s*", "", tx)
                rest = re.sub(r"\s+", " ", rest).replace("(a)", "⁽ᵃ⁾").strip()
                lines.append(rest)
                el.remove(tr)
        trs = el.findall(W + "tr")
        for p in trs[-1].iter(W + "p"):  # đuôi bảng đi liền bảng Ghi chú
            keep_next(p)
        sp = OxmlElement("w:p")
        pPr = OxmlElement("w:pPr")
        spc = OxmlElement("w:spacing")
        for k, v in (("before", "0"), ("after", "0"), ("line", "20"), ("lineRule", "exact")):
            spc.set(qn("w:" + k), v)
        pPr.append(OxmlElement("w:keepNext"))
        pPr.append(spc)
        sp.append(pPr)
        el.addnext(sp)
        sp.addnext(make_note_table(lines, en))


def shrink_cover(t0, tight=False):
    """Bìa 2025 vừa 1 trang với 3 căn cứ; 2026 thêm QCVN 26 + 5 thiết bị -> bỏ khoảng cách đoạn trong ô
    (trừ khối chữ ký), dòng trống ngăn cao 6pt (khoảng ký giữ nguyên)."""
    rows = t0._tbl.findall(qn("w:tr"))
    # dòng sót của form 2025 ("Xem tại từ trang 2/4 đến trang 4/4" tách hàng riêng)
    for tr in list(rows):
        tx = "".join(t.text or "" for t in tr.iter(W + "t")).strip()
        if re.match(r"(Xem tại từ trang|See from page)\s*2/\d\b", tx) and not tx.startswith(("Kết", "Inspection")):
            tr.getparent().remove(tr)
    rows = t0._tbl.findall(qn("w:tr"))
    # hàng trống liên tiếp: chỉ giữ 1
    prev_empty = False
    for tr in list(rows[:-1]):
        tx = "".join(t.text or "" for t in tr.iter(W + "t")).strip()
        empty = not tx and tr.find(".//" + W + "drawing") is None
        if empty and prev_empty:
            tr.getparent().remove(tr)
        prev_empty = empty
    rows = t0._tbl.findall(qn("w:tr"))
    trPr = rows[-1].find(qn("w:trPr"))  # khối chữ ký không tách trang
    if trPr is None:
        trPr = OxmlElement("w:trPr")
        rows[-1].insert(0, trPr)
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))
    for tr in rows[1:-1]:  # hàng 0 = dòng Số/Ngày (fit_letterhead đặt khoảng cách)
        txt = "".join(t.text or "" for t in tr.iter(W + "t")).strip()
        for p in tr.iter(W + "p"):
            pPr = p.find(qn("w:pPr"))
            if pPr is None:
                pPr = OxmlElement("w:pPr")
                p.insert(0, pPr)
            sp = pPr.find(qn("w:spacing"))
            if sp is None:
                sp = OxmlElement("w:spacing")
                pPr.append(sp)
            sp.set(qn("w:before"), "0")
            sp.set(qn("w:after"), "0")
            if sp.get(qn("w:lineRule")) in (None, "auto"):  # style mặc định 1,08 dòng -> đơn
                sp.set(qn("w:line"), "240")
                sp.set(qn("w:lineRule"), "auto")
                if tight and txt:  # bìa quá dài (149821): dòng cao đúng 14pt (chữ vẫn 13pt)
                    sp.set(qn("w:line"), "280")
                    sp.set(qn("w:lineRule"), "exact")
            if not txt:
                sp.set(qn("w:line"), "120")
                sp.set(qn("w:lineRule"), "exact")
    # đoạn trống giữa bìa và ngắt section: bỏ hết, đoạn chứa sectPr cao 1pt (bìa EN 2025 có 3 đoạn trống
    # làm tràn sang trang 2 trắng)
    n = t0._tbl.getnext()
    while n is not None and n.tag == W + "p":
        nxt = n.getnext()
        empty = not "".join(t.text or "" for t in n.iter(W + "t")).strip() and n.find(".//" + W + "drawing") is None
        if not empty:
            break
        if n.find(".//" + W + "sectPr") is not None:
            pPr = n.find(qn("w:pPr"))
            sp = pPr.find(qn("w:spacing"))
            if sp is None:
                sp = OxmlElement("w:spacing")
                pPr.insert(0, sp) if pPr.find(qn("w:sectPr")) is None else pPr.find(qn("w:sectPr")).addprevious(sp)
            for k, v in (("before", "0"), ("after", "0"), ("line", "20"), ("lineRule", "exact")):
                sp.set(qn("w:" + k), v)
            break
        n.getparent().remove(n)
        n = nxt


def scale_layout(doc, f):
    """Sơ đồ vị trí 2025 (ảnh lớn nhất thân văn bản) thu theo hệ số f để vừa trang 10.1 (không crop)."""
    best = None
    for ext in doc.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"):
        cx = int(ext.get("cx"))
        if best is None or cx > int(best.get("cx")):
            best = ext
    # không crop ảnh (AGENTS mục 3): bỏ srcRect của mọi ảnh
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
    for sr in list(doc.element.body.iter(A + "srcRect")):
        cr = {k: int(sr.get(k, 0)) for k in ("l", "t", "r", "b")}
        sr.attrib.clear()
        if not any(cr.values()):
            continue
        fx = 1 / max(0.05, 1 - (cr["l"] + cr["r"]) / 100000)
        fy = 1 / max(0.05, 1 - (cr["t"] + cr["b"]) / 100000)
        holder = sr
        while holder is not None and holder.tag not in (WP + "inline", WP + "anchor"):
            holder = holder.getparent()
        if holder is None:
            continue
        ext = holder.find(WP + "extent")
        cx, cy = int(ext.get("cx")) * fx, int(ext.get("cy")) * fy
        k = min(1.0, int(ext.get("cx")) / cx)  # giữ bề rộng cũ, ảnh đủ khung (không méo)
        for e in [ext] + [x for x in holder.iter(A + "ext") if x.get("cx")]:
            e.set("cx", str(int(cx * k)))
            e.set("cy", str(int(cy * k)))
    if best is None or f == 1:
        return
    inline = best.getparent()
    for e in [best] + list(inline.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}ext")):
        if e.get("cx"):
            e.set("cx", str(int(int(e.get("cx")) * f)))
            e.set("cy", str(int(int(e.get("cy")) * f)))


def add_column(t, after, header):
    """Thêm cột sau cột ``after`` (nhân bản ô), hàng 0 (gộp 'Số lượng vị trí đo') nới gridSpan."""
    grid = t._tbl.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol"))
    new = copy.deepcopy(cols[after])
    cols[after].addnext(new)
    total = sum(int(c.get(qn("w:w"))) for c in cols)
    first = int(cols[0].get(qn("w:w")))
    rest = (total - first) // (len(cols))
    for g in grid.findall(qn("w:gridCol"))[1:]:
        g.set(qn("w:w"), str(rest))
    for i, tr in enumerate(t._tbl.findall(qn("w:tr"))):
        tcs = tr.findall(qn("w:tc"))
        if i == 0:
            tcpr = tcs[1].find(qn("w:tcPr"))
            gs = tcpr.find(qn("w:gridSpan"))
            gs.set(qn("w:val"), str(int(gs.get(qn("w:val"))) + 1))
            continue
        tc = copy.deepcopy(tcs[after])
        tcs[after].addnext(tc)
        if i == 1:
            from docx.table import _Cell
            set_cell(_Cell(tc, t), header)
    for tr in t._tbl.findall(qn("w:tr")):
        for tc in tr.findall(qn("w:tc")):
            w = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
            if w is not None:
                w.set(qn("w:type"), "auto")
                w.set(qn("w:w"), "0")


def fill_summary(ts, st, lang):
    en = lang == "en"
    rows = list(ts.rows)
    # chuẩn hóa chữ (bảng VN dịch từ khuôn EN)
    tr_map = {"SUMMARY OF OCCUPATIONAL ENVIRONMENT MONITORING RESULT": "TỔNG HỢP KẾT QUẢ QUAN TRẮC MÔI TRƯỜNG LAO ĐỘNG",
              "No.": "TT", "Inspection parameter": "Yếu tố đo, kiểm tra", "Total number of samples": "Tổng số mẫu",
              "Number of compliant\nsamples": "Số mẫu đạt", "Number of\nnon-compliant samples": "Số mẫu không đạt",
              "Illuminance": "Ánh sáng", "Dust": "Bụi", "Silica": "Silic", "Others": "Khác",
              "–  TSP": "–  Bụi toàn phần", "–  Respirable dust": "–  Bụi hô hấp", "Noise level": "Ồn",
              "–  General noise": "–  Ồn chung", "Total": "Tổng cộng"}
    if not en:
        for r in rows:
            for cc in ucells(r):
                k = cc.text.strip()
                if k in tr_map:
                    set_cell(cc, tr_map[k])
    # tìm hàng
    def row_of(*keys):
        for r in ts.rows:
            cs = ucells(r)
            for cc in cs[:2]:
                if cc.text.strip() in keys:
                    return r
        return None
    put = lambda r, vals: [set_cell(cc, v) for cc, v in zip(ucells(r)[2:], vals)]
    n, o, g = st["light"]
    put(row_of("Illuminance", "Ánh sáng"), [n2(n), n2(o), n2(g)])
    n, o, g = st["dust"]
    rr = row_of("–  TSP", "–  Bụi toàn phần", "– TSP", "–  Bụi hô hấp")
    put(rr, ["–", n2(n), "–", n2(o), "–", n2(g)])
    n, o, g = st["noise"]
    rr = row_of("–  General noise", "–  Ồn chung", "– Ồn chung")
    put(rr, [n2(n), n2(o), n2(g)])
    # Vi khí hậu: nhân bản hàng "Ồn" (đầu nhóm) + 3 hàng con
    head = row_of("Noise level", "Ồn")
    sub = rr
    last = sub._tr
    h = copy.deepcopy(head._tr)
    last.addnext(h)
    hc = ucells(_Row(h, ts))
    set_cell(hc[0], "4")
    set_cell(hc[1], "Microclimate" if en else "Vi khí hậu")
    last = h
    for key, vn_, en_ in (("t", "–  Nhiệt độ", "–  Temperature"), ("rh", "–  Độ ẩm", "–  Relative humidity"),
                          ("v", "–  Tốc độ gió", "–  Air velocity")):
        s = copy.deepcopy(sub._tr)
        last.addnext(s)
        cs = ucells(_Row(s, ts))
        set_cell(cs[1], en_ if en else vn_)
        n, o, g = st[key]
        for cc, v in zip(cs[2:], [n2(n), n2(o), n2(g)]):
            set_cell(cc, v)
        last = s
    tot = sum(st[k][0] for k in st), sum(st[k][1] for k in st), sum(st[k][2] for k in st)
    rt = row_of("Total", "Tổng cộng")
    for cc, v in zip(ucells(rt)[1:], [n2(x) for x in tot]):
        set_cell(cc, v, bold=True)
    trs = ts._tbl.findall(qn("w:tr"))
    for i, tr in enumerate(trs):  # bảng tổng hợp nằm trọn 1 trang
        for p in tr.iter(W + "p"):
            keep_next(p, i < len(trs) - 1)
    prev = ts._tbl.getprevious()
    if prev is not None and prev.tag == W + "p":
        keep_next(prev)


# ----------------------------------------------------------------------------------------------
# Phiếu tính toán Excel (công thức động, AGENTS mục 11)
# ----------------------------------------------------------------------------------------------
SHEETS = [("Vi khí hậu", "Vi khi hau"), ("Ánh sáng", "Anh sang"), ("Ồn chung", "On chung"), ("Bụi", "Bui")]


def build_xlsx(code):
    import openpyxl
    from openpyxl.styles import Alignment, Font
    from Core.Tools.excel_borders import thin_outside_borders
    c = CFG[code]
    full = f"Q326D{code}"
    areas = c["areas"]
    wb = openpyxl.Workbook()
    F = Font(name="Times New Roman", size=12)
    B = Font(name="Times New Roman", size=12, bold=True)
    C = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def head(ws, title, ncol, unit_cols):
        ws["A1"] = f"Số: {full} – {title}"
        ws["A2"] = f"PHIẾU TÍNH TOÁN KẾT QUẢ {title.upper()}"
        # ngày nằm cùng dòng số phiếu, căn phải ở cột cuối (người dùng yêu cầu 30/11/2026)
        dc = ws.cell(row=1, column=ncol, value=f"Ngày {SAMPLE_DATE}")
        dc.alignment = Alignment(horizontal="right", vertical="center")
        for a in ("A1", "A2", dc.coordinate):
            ws[a].font = B
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
        ws["A2"].alignment = C
        for j, h in enumerate(unit_cols, 1):
            cc = ws.cell(row=5, column=j, value=h)
            cc.font = B
            cc.alignment = C
        ws.freeze_panes = "A6"

    from openpyxl.styles import Border, Side
    TH = Side(style="thin")

    def style(ws):
        for row in ws.iter_rows(min_row=5, max_col=ws.max_column):
            for cc in row:
                cc.border = Border(left=TH, right=TH, top=TH, bottom=TH)
                if cc.value is not None and not cc.font.bold:
                    cc.font = F
                if cc.row > 5:
                    cc.alignment = Alignment(horizontal="center" if cc.column != 2 else "left", vertical="center")
        ws.column_dimensions["A"].width = 6
        ws.column_dimensions["B"].width = 42
        for col in "CDEFGHIJK":
            ws.column_dimensions[col].width = 14

    # --- dữ liệu thô máy
    wd = wb.active
    wd.title = "DataOn"
    wd.append(["File", "Start Time", "Measurement Time", "LAeq (Main)"])
    for k, v in sorted(c["noise"].items()):
        wd.append([k, v["start"], v["mt"], v["leq"]])
    wb2 = wb.create_sheet("DataBui")
    wb2.append(["DATE", "TIME", "TSP (µg/m³)", "Khu vực"])
    for a in sorted(areas, key=lambda a: a["dust_ts"]):
        wb2.append([SAMPLE_DATE, a["dust_ts"], a["dust_ug"], f"{a['room']} - {a['kv']}"])
    nb = len(areas) + 1

    # --- Vi khí hậu
    ws = wb.create_sheet("Vi khí hậu", 0)
    head(ws, "Vi khí hậu", 11, ["STT", "Vị trí", "Nhiệt độ (°C)", "Mức min", "Mức max", "Đánh giá",
                                "Độ ẩm (%)", "Đánh giá", "Tốc độ gió (m/s)", "Mức", "Đánh giá"])
    for i, a in enumerate(areas, 1):
        r = 5 + i
        ws.append([i, f"{a['room']} - {a['kv']}", a["t"], LIM_T[0], LIM_T[1],
                   f'=IF(AND(C{r}>=D{r},C{r}<=E{r}),"Đạt","Không đạt")', a["rh"],
                   f'=IF(AND(G{r}>={LIM_RH[0]},G{r}<={LIM_RH[1]}),"Đạt","Không đạt")', a["v"], "0,1 – 1,5",
                   f'=IF(AND(I{r}>={LIM_V[0]},I{r}<={LIM_V[1]}),"Đạt","Không đạt")'])
    style(ws)
    # --- Ánh sáng
    ws = wb.create_sheet("Ánh sáng", 1)
    head(ws, "Ánh sáng", 5, ["STT", "Vị trí", "Kết quả đo (Lux)", "Mức (≥)", "Đánh giá"])
    i = 0
    for a in sorted(areas, key=LIGHT_ORDER):
        for lab, val in a["lux"]:
            i += 1
            r = 5 + i
            ws.append([i, f"{a['room']} - {lab}", val, LIM_LUX, f'=IF(C{r}>=D{r},"Đạt","Không đạt")'])
            ws.cell(row=r, column=3).number_format = "# ##0.0"
    style(ws)
    # --- Ồn
    ws = wb.create_sheet("Ồn chung", 2)
    head(ws, "Ồn chung", 6, ["STT", "Vị trí", "File đo", "LAeq (dBA)", "Mức (≤)", "Đánh giá"])
    for i, a in enumerate(areas, 1):
        r = 5 + i
        ws.append([i, f"{a['room']} - {a['kv']}", a["noise"], f"=VLOOKUP(C{r},DataOn!$A$2:$D$100,4,FALSE)",
                   noise_limit(a), f'=IF(D{r}<=E{r},"Đạt","Không đạt")'])
    style(ws)
    # --- Bụi
    ws = wb.create_sheet("Bụi", 3)
    head(ws, "Bụi", 7, ["STT", "Vị trí", "Giờ máy", "TSP (µg/m³)", "TSP (mg/m³)", "Mức (≤)", "Đánh giá"])
    for i, a in enumerate(areas, 1):
        r = 5 + i
        ws.append([i, f"{a['room']} - {a['kv']}", a["dust_ts"], f"=VLOOKUP(C{r},DataBui!$B$2:$C${nb},2,FALSE)",
                   f"=ROUND(D{r}/1000,3)", LIM_DUST, f'=IF(E{r}<=F{r},"Đạt","Không đạt")'])
        ws.cell(row=r, column=5).number_format = "0.000"
    style(ws)
    for w in (wd, wb2):
        for col in "ABCD":
            w.column_dimensions[col].width = 22
    thin_outside_borders(wb)
    # bảng giãn đều đầy bề ngang A4 ngang (người dùng yêu cầu 30/11/2026, AGENTS mục 11)
    from Core.Tools.excel_layout import spread_workbook_a4
    spread_workbook_a4(wb, orientation="landscape", skip=("DataOn", "DataBui"))
    for w in (wd, wb2):                     # dữ liệu thô máy: giữ cột như cũ, chỉ đặt trang
        w.page_setup.paperSize = w.PAPERSIZE_A4
        w.page_setup.orientation = "landscape"
        w.page_setup.fitToWidth, w.page_setup.fitToHeight = 1, 0
        w.sheet_properties.pageSetUpPr.fitToPage = True
    out = ROOT / "Input" / code / "ThucHien" / f"{full} - TinhToanMTLD.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


# ----------------------------------------------------------------------------------------------
# BCKQ (form BCKQDG 2025)
# ----------------------------------------------------------------------------------------------
def build_bckq(code, tbkq_vn_path):
    c = CFG[code]
    full = f"Q326D{code}"
    areas = c["areas"]
    doc = docx.Document(str(c["src"] / c["bckq"]))
    t0 = doc.tables[0]
    fix_code_cells(ucells(t0.rows[0]), full, False)
    vals = {"Đơn vị yêu cầu": c["client_vn"], "Địa chỉ": c["addr_vn"], "Nội dung yêu cầu": "Quan trắc môi trường lao động",
            "Địa điểm thực hiện": c["loc_vn"], "Thời gian thực hiện": f"Ngày {SAMPLE_DATE} {c['time_vn']}",
            "Người thực hiện": "Phát"}
    for lab, v in vals.items():
        set_cell(ucells(find_row(t0, lab))[-1], v)
    rows = list(t0.rows)
    k = next(i for i, rr in enumerate(rows) if ucells(rr)[0].text.strip().startswith("Thiết bị"))
    names = [eqn(e, "vn") for e in EQUIP]
    set_cell_lines(ucells(rows[k + 1])[0], [n + (";" if i < len(names) - 1 else ".") for i, n in enumerate(names)])
    # header "Trang 2/2" tĩnh của form 2025 -> trường PAGE / NUMPAGES
    for s in doc.sections:
        for part in (s.header, s.first_page_header):
            if part.is_linked_to_previous:
                continue
            for p in part._element.iter(W + "p"):
                pp = Paragraph(p, None)
                if re.fullmatch(r"\s*Trang\s*\d+\s*/\s*\d+\s*", pp.text or ""):
                    runs = p.findall(W + "r")
                    for r in runs[1:]:
                        p.remove(r)
                    r0 = runs[0]
                    for el in list(r0):
                        if el.tag != qn("w:rPr"):
                            r0.remove(el)
                    t = OxmlElement("w:t"); t.set(qn("xml:space"), "preserve"); t.text = "Trang "
                    r0.append(t)
                    prev = r0
                    for instr, txt in ((" PAGE ", "1"), (None, "/"), (" NUMPAGES ", "2")):
                        rr = copy.deepcopy(r0)
                        rr.find(W + "t").text = txt
                        if instr:
                            fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), instr); fld.append(rr)
                            prev.addnext(fld); prev = fld
                        else:
                            prev.addnext(rr); prev = rr
    import unicodedata
    for p in [Paragraph(e, doc) for e in doc.element.body.iter(W + "p")]:
        p_txt = unicodedata.normalize("NFC", p.text).strip()  # form 2025 có chữ Unicode tổ hợp (NFD)
        if p_txt.startswith("Ngày báo cáo"):
            set_par(p, p.text[:len(p.text) - len(p.text.lstrip())] + f"Ngày báo cáo: {CERT_DATE}")
            continue
        if p_txt.startswith("Người báo cáo"):
            set_par(p, p.text[:len(p.text) - len(p.text.lstrip())] + "Người báo cáo: Phát + Nam", bold=False)
            continue
        if p.text.startswith("Thực hiện quan trắc"):
            set_par(p, f"Thực hiện quan trắc môi trường lao động theo yêu cầu của đại diện {c['client_vn']}, "
                       "các chỉ tiêu và số lượng vị trí đo cụ thể như sau:")
        elif p.text.startswith("Xem tại phiếu"):
            refs = ", ".join(f"{full} – {t}" for t, _ in SHEETS)
            set_par(p, f"Xem tại phiếu Tính toán số {refs} ngày {CERT_DATE}")
        elif p.text.startswith("Ngày kết thúc hồ sơ thực tế"):
            set_par(p, f"Ngày kết thúc hồ sơ thực tế: {CERT_DATE}")
        elif p.text.startswith("Ngày báo cáo"):
            set_par(p, f"Ngày báo cáo: {CERT_DATE}")
        elif p.text.startswith("Người báo cáo"):
            set_par(p, "Người báo cáo: Phát + Nam", bold=False)
    # bảng chỉ tiêu
    t1 = doc.tables[1]
    n = len(areas)
    items = [("Nhiệt độ", n), ("Độ ẩm", n), ("Tốc độ gió", n), ("Ánh sáng", 4 * n), ("Bụi toàn phần", n),
             ("Độ ồn chung", n)]
    rows = list(t1.rows)
    proto = copy.deepcopy(rows[1]._tr)
    for rr in rows[1:]:
        rr._tr.getparent().remove(rr._tr)
    for nm, v in items:
        tr = copy.deepcopy(proto)
        t1._tbl.append(tr)
        cs = ucells(_Row(tr, t1))
        set_cell(cs[0], nm)
        set_cell(cs[1], n2(v))
    # bảng tổng hợp = bảng tổng hợp của TBKQ VN (cùng số liệu)
    tv = docx.Document(str(tbkq_vn_path))
    src = [el for el in tv.element.body.iter(W + "tbl")
           if "TỔNG HỢP KẾT QUẢ QUAN TRẮC" in "".join(t.text or "" for t in el.iter(W + "t"))[:80]][0]
    old = doc.tables[2]._tbl
    new = copy.deepcopy(src)
    old.addprevious(new)
    old.getparent().remove(old)
    for sz in new.iter(qn("w:sz")):
        sz.set(qn("w:val"), "26")
    for sz in new.iter(qn("w:szCs")):
        sz.set(qn("w:val"), "26")
    out = ROOT / "Input" / code / "ThucHien" / f"BCKQ - 1 - mtld - {full}.docx"
    doc.save(str(out))
    return out


# ----------------------------------------------------------------------------------------------
# main
# ----------------------------------------------------------------------------------------------
def export_pdf(paths, final=False):
    """final=True (lần xuất TBKQ cuối): chèn nền giấy tiêu đề + đổi tên PDF theo Odoo (người dùng 02/12/2026:
    "ủa k đặt theo tên file mới ní" — chứng thư MTLĐ form mới cũng đặt tên Q326D146748.pdf / Q326D146748-EN.pdf)."""
    from Core.Exporters.pdf_exporter import avoid_label_printer, convert_docx_to_pdf, _restore_default_printer
    from Core.Services.upchungthu_bridge import odoo_pdf_name
    out = []
    avoid_label_printer()
    try:
        for p in paths:
            pdf_dir = p.parents[1] / "pdf"
            pdf_dir.mkdir(parents=True, exist_ok=True)
            pdf = convert_docx_to_pdf(str(p), str(pdf_dir / (p.stem + ".pdf")), add_bg=final)
            new = odoo_pdf_name(pdf) if final and pdf else None
            if new:
                dst = os.path.join(os.path.dirname(pdf), new)
                os.replace(pdf, dst)
                print(f"[Tên Odoo] {os.path.basename(pdf)} -> {new}")
                pdf = dst
            out.append(pdf)
    finally:
        _restore_default_printer()
    return out


def page_count(pdf):
    import fitz
    return fitz.open(pdf).page_count


if __name__ == "__main__":
    code = sys.argv[1]
    ud, un = prepare(code)
    for a in CFG[code]["areas"]:
        print(f"  {a['kv']:4} {a['room'][:28]:28} t={a['t']} rh={a['rh']} v={a['v']} "
              f"ồn {a['noise']}={a['noise_val']} ({a['noise_start'][11:]})  bụi {a['dust']}->{a['dust_ts']} "
              f"{a['dust_ug']} µg/m³")
    print("  bụi máy không dùng:", [(x["ts"].strftime("%H:%M:%S"), x["tsp"]) for x in ud])
    print("  file ồn không dùng:", un)
    if "--bckq-only" not in sys.argv:
        outs = []
        for lang in ("vn", "en"):
            o, st = build_tbkq(code, lang)
            outs.append(o)
            print("[OK]", o, st)
        if "--pdf" in sys.argv:
            pdfs = export_pdf(outs)
            for lang, pdf in zip(("vn", "en"), pdfs):
                n = page_count(pdf)
                o, st = build_tbkq(code, lang, pages=n)
                print(f"[OK] {o} ({n} trang)")
            export_pdf(outs, final=True)
    tv = ROOT / "Input" / code / "TBKQ" / f"TBKQ - viet - MTLD - Q326D{code}.docx"
    x = build_xlsx(code)
    print("[OK]", x)
    b = build_bckq(code, tv)
    print("[OK]", b)
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import convert_xlsx_to_pdf
        export_pdf([b])
        pdf_dir = ROOT / "Input" / code / "pdf"
        print("[OK]", convert_xlsx_to_pdf(str(x), str(pdf_dir / (x.stem + ".pdf"))))
    from Core.Tools.ai_files import __file__ as _af  # noqa: F401  (sổ file AI: chạy `ai_files.py ghi` sau khi chép Z)
