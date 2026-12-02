# -*- coding: utf-8 -*-
r"""
Q326D140417 — Công ty Cổ phần Kizuna JV: 7 mẫu nước sinh hoạt N1 – N7 (QCVN 01-1:2024/BYT), 7 chứng thư /1 – /7.
ĐIỀN KQTN VÀO FORM NGƯỜI DÙNG LÀM SẴN (AGENTS mục 8C nước uống điểm 0, mục 13 — "chỉ điền KQ và phương pháp").

Nguồn (chép từ Z `Q326D140417 - Kizuna JV - NSH` về Input\140417, chỉ đọc):
  - `0. BBLM.pdf` (= `4. edoc\140417 - BBLM.pdf`; 3 trang + 1 trang trắng), Hồ Nguyễn Huy, ngày 09/11/2026, PYC Q326D140417
    ngày 03/11/2026, 13:30 – 16:30; địa điểm (viết tay) "Kizuna 1, 2, 3, 3 mở rộng, ECO2IP, xã Cần Giuộc, tỉnh Tây Ninh";
    Hach DR900 + Mettler Seven2Go S2; "QTGĐ 3030.2025, N2.TC.N.02"; chỉ định: anh Nguyễn Đăng Khoa – chuyên viên môi trường;
    7 vị trí, giờ lấy mẫu viết tay N1 16:10, N2 15:37, N3 14:40, N4 13:35, N5 14:25, N6 13:58, N7 15:05; số đo nhanh
    pH / t° / clo dư tự do / mùi khớp đúng form TBKQ + BCKQ của người dùng (N2 clo dư tự do 1,05 mg/L > 1,0).
    Trang 3: kiểm tra pH 4 / 7 / 10 -> 4,03 / 7,00 / 10,00, Đạt.
  - `PYC-Q326D140417.N2.1.pdf`: phiếu yêu cầu thử nghiệm NỘI BỘ (khách "Phòng Nghiệp vụ 2", MST INTERNAL_N2), MTTN26021351,
    ngày nhận 06/11/2026, dự kiến trả 20/11/2026. KHÔNG có PYC giám định của khách / GCN -> chưa có MST Kizuna JV.
  - KQTN `4. edoc\KQ-Q326D140417-MTTN26021351.01 … .08.pdf` (20/11/2026; .01–.07 = N1–N7, .08 = mẫu QC chỉ As;
    ngày nhận mẫu 09/11/2026); không có số niêm phong (form ghi niêm phong "-").
  - Form người dùng: `3. TBKQ - 1…7 - vn - Q326D140417.docx`, `2. BCKQ - Q326D140417.docx` (ảnh, vị trí, số đo nhanh, mức).

Đã áp theo quy tắc (không phải quyết định riêng):
  - Ngày ban hành = ngày KQTN 20/11/2026; header nước "Ngày: dd/mm/yyyy" (mục 2, 8C điểm 7).
  - Quy trình NSH: "QUATEST 3 3030:2025, N2.TC.N.01" (form ghi QUATEST3 …, N2.TC.N.02 — mục 8C, chốt 20/11/2026).
  - Thời gian giám định "Từ ngày 09/11/2026" (form "Ngày 09/11/2026" — mục 8C điểm 6).
  - Thiết bị: tên chuẩn mettler_s2, hach_dr900 (mục 14).
  - KPH -> giới hạn phát hiện, không dấu "<"; LOQ -> "< 0,001" + ⁽²⁾ (mục 13, 19/11/2026).
  - BCKQ: ngày kết thúc / ngày báo cáo = hôm nay; trễ hạn theo kqtn_late.

Suy luận của AI (cần người dùng xác nhận):
  1. STT bảng kết quả form 1,2,3,4,5,8,9,10 -> đánh lại 1 … 8 (form "8 thông số").
  2. Ngày gửi mẫu: không có biên bản gửi mẫu -> tạm ngày nhận mẫu trên KQTN 09/11/2026.
  3. Chưa đối chiếu MST (không có giấy tờ nào ghi MST Kizuna JV).

Chạy:  python fill_140417.py [--pdf] [--only 1,3]
"""
import argparse
import copy
import datetime
import glob
import os
import re
import sys
import unicodedata

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
import fill_form_nhieu as F                                  # noqa: E402
from Core.Tools.kqtn_reader import read_kqtn_all             # noqa: E402
from Core.Tools.equipment_names import eq                    # noqa: E402
from fill_131229 import fill_runs, txt                       # noqa: E402
from fill_form_nuoc import set_text                          # noqa: E402

H6 = "140417"
CODE = f"Q326D{H6}"
IN = os.path.join(WS, "Input", H6)
PH = "………"
TODAY = datetime.date.today().strftime("%d/%m/%Y")
EQUIP = [eq("mettler_s2").name_vn, eq("hach_dr900").name_vn]
F.CFG[H6] = dict(loai="nuoc", kq_dir="4. edoc", n=range(1, 8), kph_lod=True,
                 proc_fix={n: ("N2.TC.N.02", "N2.TC.N.01") for n in range(1, 8)},
                 equip={n: EQUIP for n in range(1, 8)}, std="QCVN 01-1:2024/BYT", water="nước sinh hoạt",
                 keep_tail=True)

_orig_document = docx.Document


class _DocxShim:
    """fill_form_nhieu đọc `3. TBKQ - n - <mã>.docx`; form hồ sơ này tên `3. TBKQ - n - vn - <mã>.docx`."""
    @staticmethod
    def Document(path=None):
        if path:
            path = re.sub(r"3\. TBKQ - (\d+) - (Q326D\d+)\.docx$", r"3. TBKQ - \1 - vn - \2.docx", path)
        return _orig_document(path)


F.docx = _DocxShim


def load_kqtn():
    kqs = {}
    for f in sorted(glob.glob(os.path.join(IN, "4. edoc", f"KQ-*{H6}*.pdf"))):
        for k in read_kqtn_all(f):
            key = k["ten_mau"].split("-")[-1].strip()
            kqs[key] = k
            kqs[f"{H6} - {key}"] = k
    return kqs


def replace_in(el, old, new):
    """Thay chuỗi trải trên nhiều run, giữ định dạng run đầu."""
    ts = [t for t in el.iter(qn("w:t")) if t.text]
    joined = "".join(t.text for t in ts)
    i = joined.find(old)
    if i < 0:
        return False
    pos = 0
    for t in ts:
        a, b = pos, pos + len(t.text)
        pos = b
        lo, hi = max(a, i), min(b, i + len(old))
        if lo < hi:
            t.text = t.text[:lo - a] + (new if a <= i < b else "") + t.text[hi - a:]
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return True


def post_tbkq(path, date):
    d = docx.Document(path)
    rep = []
    for s in d.sections:
        for hp in (s.header, s.first_page_header):
            for p in hp.paragraphs:
                if f"Ngày {date}" in p.text and replace_in(p._p, f"Ngày {date}", f"Ngày: {date}"):
                    rep.append("header Ngày:")
    from Core.Styling.elements import new_form_headers   # form BM201.06 khi dựng lại (người dùng 02/12/2026)
    new_form_headers(d)
    for row in d.tables[0].rows:
        lab, val = row.cells[0].text.strip(), row.cells[-1]._tc
        if lab.startswith("Quy trình") and replace_in(val, "QUATEST3 ", "QUATEST 3 "):
            rep.append("QUATEST 3")
        if lab.startswith("Thời gian") and txt(val).strip().startswith("Ngày ") and replace_in(val, "Ngày ", "Từ ngày "):
            rep.append("Từ ngày")
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("Stt", "STT"))
    for i, tr in enumerate(rt._tbl.findall(qn("w:tr"))[1:], 1):
        tc = tr.findall(qn("w:tc"))[0]
        if txt(tc).strip() != str(i):
            set_text(tc, str(i))
            rep.append(f"STT {i}")
    # Ghi chú: ký hiệu "(1) ..." của form -> "(1)" chỉ số trên (AGENTS mục 3; final-check coi "..." là chỗ trống)
    for t in d.tables:
        if t.rows[0].cells[0].text.strip().startswith("Ghi chú"):
            for tr in t._tbl.findall(qn("w:tr")):
                tc = tr.findall(qn("w:tc"))[0]
                m = re.match(r"^\((\d)\)\s*\.\.\.\s*$", txt(tc).strip())
                if m:
                    for t_ in tc.iter(qn("w:t")):
                        if t_.text:
                            t_.text = t_.text.replace("...", "").rstrip() if "..." in t_.text else t_.text
                    rep.append(f"ghi chú ({m.group(1)})")
    from Core.Builders.tag_context import superscript_note_markers
    superscript_note_markers(d)
    # bảng niêm phong "-": form 12 / 12,5pt -> 13pt (AGENTS mục 3)
    seal = next((t for t in d.tables if t.rows[0].cells[0].text.strip().startswith("Người chứng kiến")), None)
    if seal is not None:
        for r in seal._tbl.iter(qn("w:r")):
            rp = r.find(qn("w:rPr"))
            if rp is None:
                rp = OxmlElement("w:rPr"); r.insert(0, rp)
            for tag in ("w:sz", "w:szCs"):
                e = rp.find(qn(tag))
                if e is None:
                    e = OxmlElement(tag); rp.append(e)
                e.set(qn("w:val"), "26")
    # tô vàng sót của form ("8 thông số…", mức "< 3") — bản hoàn tất 0 tô vàng (AGENTS mục 4)
    for h in list(d.element.body.iter(qn("w:highlight"))):
        h.getparent().remove(h)
    # đường kết thúc: form để 8 connector chồng nhau, không căn giữa -> bỏ, vẽ lại đường chuẩn (AGENTS mục 5)
    last = d.element.body.findall(qn("w:p"))[-1]
    if not txt(last).strip() and "Straight Connector" in last.xml:
        last.getparent().remove(last)
        from Core.Styling.elements import add_document_ending_line
        add_document_ending_line(d)
        rep.append("đường kết thúc")
    d.save(path)
    print("   post:", ", ".join(dict.fromkeys(rep)))


def _check(fld_begin, on):
    cb = fld_begin.find(".//" + qn("w:checkBox"))
    for e in cb.findall(qn("w:checked")):
        cb.remove(e)
    cb.find(qn("w:default")).set(qn("w:val"), "1" if on else "0")


def set_yes_no(p, yes):
    """Đoạn có 2 ô FORMCHECKBOX (có / không)."""
    begins = [fc for fc in p.iter(qn("w:fldChar")) if fc.get(qn("w:fldCharType")) == "begin"
              and fc.find(".//" + qn("w:checkBox")) is not None]
    assert len(begins) == 2, txt(p)
    _check(begins[0], yes)
    _check(begins[1], not yes)


def new_para_after(anchor, proto, text, bold_head=None, left_twips=None):
    p = copy.deepcopy(proto)
    for r in p.findall(qn("w:r")):
        p.remove(r)
    ppr = p.find(qn("w:pPr"))
    if ppr is not None:
        for e in ppr.findall(qn("w:numPr")) + ppr.findall(qn("w:tabs")):
            ppr.remove(e)
        if left_twips is not None:
            for e in ppr.findall(qn("w:ind")):
                ppr.remove(e)
            ind = OxmlElement("w:ind"); ind.set(qn("w:left"), str(left_twips)); ppr.append(ind)
    rpr_src = proto.find(".//" + qn("w:r") + "/" + qn("w:rPr"))
    for seg, b in ((bold_head, True), (text, False)):
        if not seg:
            continue
        r = OxmlElement("w:r")
        rp = copy.deepcopy(rpr_src) if rpr_src is not None else OxmlElement("w:rPr")
        for e in rp.findall(qn("w:highlight")) + rp.findall(qn("w:b")):
            rp.remove(e)
        if b:
            rp.insert(0, OxmlElement("w:b"))
        r.append(rp)
        t = OxmlElement("w:t"); t.text = seg
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r.append(t); p.append(r)
    anchor.addnext(p)
    return p


def fill_bckq(kqs, evals, kq_date, send):
    from Core.Tools.kqtn_late import kqtn_late
    d = docx.Document(os.path.join(IN, f"2. BCKQ - {CODE}.docx"))
    # Table 0: thiết bị
    for row in d.tables[0].rows:
        if row.cells[0].text.strip().startswith("Thiết bị"):
            seen = []
            for c in row.cells:
                if c._tc in seen or PH not in c.text:
                    continue
                seen.append(c._tc)
                F.fill_equipment(row, c._tc, EQUIP)
    # bảng đo hiện trường: dòng "Thiết bị sử dụng"
    for t in d.tables:
        for row in t.rows:
            if row.cells[0].text.strip() == "Thiết bị sử dụng":
                tcs = []
                for c in row.cells[1:]:
                    if c._tc not in tcs:
                        tcs.append(c._tc)
                todo = [x for x in tcs if PH in txt(x)]       # [pH (+ nhiệt độ gộp), clo dư] hoặc [pH, nhiệt độ, clo dư]
                vals = ["Mettler Toledo Seven2Go S2"] * (len(todo) - 1) + ["Hach DR900"]
                for tc, v in zip(todo, vals):
                    set_text(tc, v)
                    for h in list(tc.iter(qn("w:highlight"))):
                        h.getparent().remove(h)
    late = kqtn_late(kq_date, send, "20/11/2026")
    # Table 0: mọi ô Align Top (AGENTS mục 7)
    for tc in d.tables[0]._tbl.iter(qn("w:tc")):
        pr = tc.find(qn("w:tcPr"))
        if pr is None:
            pr = OxmlElement("w:tcPr"); tc.insert(0, pr)
        va = pr.find(qn("w:vAlign"))
        if va is None:
            va = OxmlElement("w:vAlign"); pr.append(va)
        va.set(qn("w:val"), "top")
    regrid_photos(d)
    numpages_field(d)
    for p in d.paragraphs:
        s = unicodedata.normalize("NFC", p.text).strip()
        if s.startswith(("Ngày báo cáo", "Người báo cáo")):          # 7 tab (AGENTS mục 7) — form để 8
            tabs = [r for r in p._p.findall(qn("w:r")) if r.find(qn("w:tab")) is not None and not txt(r).strip()]
            for r in tabs[7:]:
                p._p.remove(r)
        if s.startswith("Đánh giá") and PH in s:
            for h in list(p._p.iter(qn("w:highlight"))):
                h.getparent().remove(h)
            for t in p._p.iter(qn("w:t")):
                if t.text and PH in t.text:
                    t.text = t.text.replace(PH, "").rstrip()
            anchor = p._p
            groups = {}                              # mẫu cùng kết luận gộp 1 khối (form 1 trang Đánh giá)
            for ky, fails in evals:
                groups.setdefault(tuple(fails), []).append(ky.split(" - ")[-1])
            for fails, keys in sorted(groups.items(), key=lambda kv: kv[1][0]):
                anchor = new_para_after(anchor, p._p, f"- Mẫu {H6} - {', '.join(keys)} so với QCVN 01-1:2024/BYT:",
                                        left_twips=0)
                anchor = new_para_after(anchor, p._p, f"+ Thông số không đạt: {', '.join(fails) or '-'}", left_twips=426)
                anchor = new_para_after(anchor, p._p, "+ Thông số đạt: " + ("các thông số còn lại" if fails
                                                                             else "tất cả các thông số"), left_twips=426)
        elif s.rstrip(" :") == "- Thông tin về quá trình lấy mẫu niêm phong":     # không niêm phong (như TBKQ)
            ts = [t for t in p._p.iter(qn("w:t")) if t.text]
            ts[-1].text = ts[-1].text.rstrip() + (" -" if ts[-1].text.rstrip().endswith(":") else ": -")
        elif s.startswith("Phiếu KQTN số"):
            fill_runs(p._p, kq_date)
            for h in list(p._p.iter(qn("w:highlight"))):
                h.getparent().remove(h)
        elif s.startswith("Ngày gửi mẫu"):
            fill_runs(p._p, send)
        elif s.startswith("Ngày nhận KQTN"):
            fill_runs(p._p, kq_date)
        elif s.startswith("KQTN có trễ hạn"):
            set_yes_no(p._p, late)
        elif s.startswith("Ngày kết thúc hồ sơ"):
            fill_runs(p._p, TODAY)
        elif s.startswith("Trễ hạn"):
            set_yes_no(p._p, False)
        elif s.startswith("Các bất thường"):
            set_yes_no(p._p, False)
        elif s.startswith("Ngày báo cáo"):
            fill_runs(p._p, TODAY)
    for p in d.paragraphs:                          # Đánh giá đi liền khối mẫu; bỏ tô vàng sót của form
        if unicodedata.normalize("NFC", p.text).strip().startswith(("Đánh giá", "- Mẫu ")):
            p.paragraph_format.keep_with_next = True
    for h in list(d.element.body.iter(qn("w:highlight"))):
        h.getparent().remove(h)
    os.makedirs(os.path.join(IN, "ThucHien"), exist_ok=True)
    out = os.path.join(IN, "ThucHien", f"BCKQ - nuoc - {CODE}.docx")
    d.save(out)
    print(f"[OK] BCKQ  trễ hạn KQTN: {'có' if late else 'không'}  {os.path.basename(out)}")
    return out


def numpages_field(d):
    """Header BCKQ form ghi cứng "Trang {PAGE}/3" -> một trường NUMPAGES (AGENTS mục 4)."""
    for s in d.sections:
        for hp in (s.header, s.first_page_header, s.even_page_header):
            for p in hp._element.iter(qn("w:p")):
                if "PAGE" not in "".join(i.text or "" for i in p.iter(qn("w:instrText"))) or "NUMPAGES" in p.xml:
                    continue
                rs = p.findall(qn("w:r"))
                for a, b in zip(rs, rs[1:]):
                    if txt(a) == "/" and re.fullmatch(r"\d+", txt(b)):
                        rpr = b.find(qn("w:rPr"))
                        new = []
                        for kind in ("begin", "instr", "separate", "text", "end"):
                            r = OxmlElement("w:r")
                            if rpr is not None:
                                r.append(copy.deepcopy(rpr))
                            if kind == "instr":
                                e = OxmlElement("w:instrText"); e.text = " NUMPAGES "
                                e.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                            elif kind == "text":
                                e = OxmlElement("w:t"); e.text = txt(b)
                            else:
                                e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind)
                            r.append(e); new.append(r)
                        for r in reversed(new):
                            b.addnext(r)
                        p.remove(b)
                        break


def regrid_photos(d, width_emu=2700000):
    """Bảng ảnh BCKQ form 3 cột 5,4 cm -> lưới 2 cột 7,5 cm (hồ sơ nước 1 điểm đo: tối đa 2 cột — AGENTS mục 3,
    người dùng chốt 20/11/2026); ảnh lẻ cuối gộp 2 ô, căn giữa."""
    t = next((t for t in d.tables if t._tbl.findall(".//" + qn("w:drawing"))), None)
    if t is None:
        return
    tbl = t._tbl
    cells = [tc for tc in tbl.iter(qn("w:tc")) if tc.findall(".//" + qn("w:drawing"))]
    tr_proto = copy.deepcopy(tbl.find(qn("w:tr")))
    for tc in tr_proto.findall(qn("w:tc")):
        tr_proto.remove(tc)
    for tr in tbl.findall(qn("w:tr")):
        tbl.remove(tr)
    grid = tbl.find(qn("w:tblGrid"))
    for g in grid.findall(qn("w:gridCol")):
        grid.remove(g)
    for _ in range(2):
        g = OxmlElement("w:gridCol"); g.set(qn("w:w"), "4817"); grid.append(g)
    for i in range(0, len(cells), 2):
        tr = copy.deepcopy(tr_proto)
        pair = cells[i:i + 2]
        for tc in pair:
            pr = tc.find(qn("w:tcPr"))
            w = pr.find(qn("w:tcW"))
            w.set(qn("w:w"), "2500" if len(pair) == 2 else "5000")
            if len(pair) == 1:
                gs = OxmlElement("w:gridSpan"); gs.set(qn("w:val"), "2"); pr.insert(1, gs)
            for ext in list(tc.iter(qn("wp:extent"))) + list(tc.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}ext")):
                cx, cy = int(ext.get("cx")), int(ext.get("cy"))
                ext.set("cx", str(width_emu)); ext.set("cy", str(round(cy * width_emu / cx)))
            tr.append(tc)
        tbl.append(tr)
    for kn in list(tbl.iter(qn("w:keepNext"))):      # keepNext cả bảng ảnh -> đẩy bảng sang trang mới, trống 1 trang
        kn.getparent().remove(kn)


def tbkq_fails(path):
    d = docx.Document(path)
    rt = next(t for t in d.tables if t.rows[0].cells[0].text.strip() in ("Stt", "STT"))
    out = []
    for tr in rt._tbl.findall(qn("w:tr"))[1:]:
        tcs = tr.findall(qn("w:tc"))
        if tcs[4].find(".//" + qn("w:b")) is not None:
            out.append(txt(tcs[1]).strip())
    return out


def make_edoc():
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    import shutil
    ed = os.path.join(IN, "TBKQ", "Edoc")
    os.makedirs(ed, exist_ok=True)
    src = fitz.open(os.path.join(IN, "0. BBLM.pdf"))
    doc = fitz.open()
    doc.insert_pdf(src)
    finish_edoc(doc, IN, f"{H6} - BBLM.pdf")
    doc.save(os.path.join(ed, f"{H6} - BBLM.pdf"))
    for f in glob.glob(os.path.join(IN, "4. edoc", f"KQ-{CODE}-*.pdf")):
        shutil.copy2(f, ed)
    print("[OK] Edoc:", ", ".join(sorted(os.listdir(ed))))


def main(pdf, only):
    c = F.CFG[H6]
    kqs = load_kqtn()
    date = max((k["ngay"] for t, k in kqs.items() if not t.upper().startswith("QC")),
               key=lambda s: tuple(reversed(s.split("/"))))
    docs, evals = [], []
    os.makedirs(os.path.join(IN, "TBKQ"), exist_ok=True)
    for n in c["n"]:
        out = os.path.join(IN, "TBKQ", f"TBKQ - viet - {n} - nuoc - {CODE}.docx")
        if not only or n in only:
            out = F.fill(H6, c, n, kqs, date)
            post_tbkq(out, date)
            docs.append(out)
        evals.append((f"{H6} - N{n}", tbkq_fails(out)))
    got = [k for t, k in kqs.items() if not t.startswith(H6)]
    send = min((k["ngay_nhan_mau"] for k in got), key=lambda s: tuple(reversed(s.split("/"))))
    bckq = fill_bckq(kqs, evals, date, send)
    make_edoc()
    allf = docs + [bckq]
    if pdf:
        from nuoc_common import make_dossier
        from Core.Exporters.pdf_exporter import PDFExporter
        cfg = dict(code6=H6, cert_date=date, dates=["09/11/2026"], reg_date="03/11/2026",
                   time_bckq="Ngày 09/11/2026 từ 13:30 đến 16:30",
                   site_vn="Lô K, khu công nghiệp Tân Kim, xã Cần Giuộc, tỉnh Tây Ninh",
                   scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt",
                   procedure="QUATEST 3 3030:2025, N2.TC.N.01", client_vn="Công ty Cổ phần Kizuna JV",
                   address_vn="Lô K, khu công nghiệp Tân Kim, xã Cần Giuộc, tỉnh Tây Ninh", executor="Huy",
                   equip=["mettler_s2", "hach_dr900"])
        PDFExporter(make_dossier(cfg, None, None, False)).export_files(allf)
    from Core.Tools.qa_check import check_single_docx
    for p in allf:
        r = check_single_docx(p, code=CODE)
        print(r.get("status"), os.path.basename(p))
        for i in r.get("issues", []):
            print("    -", i)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--only", default="")
    a = ap.parse_args()
    main(a.pdf, {int(x) for x in a.only.split(",") if x.strip()})
