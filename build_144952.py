"""Q326D144952 — Công ty TNHH Thuốc thú y Á Châu — kiểm tra độ rò rỉ lọc HEPA (scan lọc), 6 lọc, 1 chứng thư (mã trần).

Nguồn (Z `2026\\Q326D144952 - Á Châu - Scan lọc`, chép về Input\\144952, chỉ đọc):
  - ThucHien\\Scanloc.pdf: 6 phiếu in ATI 2i ngày 07/12/2026 13:48 – 15:31 (scan ảnh).
  - ThucHien\\Q326D144952 - TinhToanScanLoc.xlsx (phiên AI quan-scanloc 10/12/2026): vị trí + Khung / Màng theo phiếu in:
      1 Hành lang D4 - HL-D4.H13.02 (khung 10,6; màng 0,1271) · 2 Hành lang D3 - HL-D3.H13.01 (2,4333; 0,8192)
      3 Hành lang D3 - HL-D3.H13.02 (24,78; 0,0085) · 4 Phòng đóng gói cấp 1-3 - PN-25.H13.01 (33,56; 8,6116)
      5 Phòng sấy tầng sôi - PN-12.H13.01 (5,9679; 1,0907) · 6 Máy bao viên - CĐ-084.H13.01 (45,28; 0,5984)
  - ThucHien\\Bố trí miệng gió cấp - Vị trí đo_1.png (11/12/2026): sơ đồ đánh số 1 – 6.
  - ThucHien\\BM3030.02- Biên bản - Q326D144952.docx: BBLM Word soạn sẵn CHƯA điền (PYC ngày 12/11/2026, địa chỉ
    "Số 130, QL1A, Phường Cái Răng, Thành phố Cần Thơ", thiết bị ATI 2i + 6D, quy trình N2.TC.PS.01).
  - ThucHien\\Photo\\0.jpg, 1.jpg (ảnh người dùng đặt tên).
  - Khuôn: Z `Q326D079918 - A Chau - bui phong sach - scan loc\\Q326D079918 - TBKQ\\79918 - TBKQ - 2.docx`
    (cùng khách, scan lọc, Căn cứ "-", không đánh giá).

Quyết định của người dùng (14/12/2026): kết quả lấy từ Scanloc.pdf (ATI 2i, 07/12), khuôn 079918 TBKQ /2; chưa có
  PYC, phiếu ghi chép, cấp sạch -> để trống, tô vàng; kết quả không đạt thì ghi đúng như vậy.

Suy luận của AI (cần người dùng xác nhận — đều tô vàng):
  1. Scan BBLM đã ký KHÔNG có trên Z (chỉ có file Word chưa điền) -> người thực hiện / GĐV ký, giờ đo, ngày PYC tô vàng.
  2. Căn cứ "-", không đánh giá, không cột mức — theo tiền lệ 079918 /2 (cùng khách).
  3. Nội dung yêu cầu theo BBLM Word soạn sẵn; tô vàng.

Chạy: python build_144952.py [--pdf]
"""
import copy, os, re, sys, glob
import docx
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)
CODE = "Q326D144952"
INP = os.path.join(ROOT, "Input", "144952")
FORM = os.path.join(INP, "_form_079918", "79918 - TBKQ - 2.docx")
OUT = os.path.join(INP, "TBKQ", f"TBKQ - viet - scan loc - {CODE}.docx")
PHOTO = os.path.join(INP, "ThucHien", "Photo")
LAYOUT = os.path.join(INP, "ThucHien", "Bố trí miệng gió cấp - Vị trí đo_1.png")
CLIENT = "Công ty TNHH Thuốc thú y Á Châu"
LOCATION = "Nhà máy của Công ty TNHH Thuốc thú y Á Châu, số 130, QL1A, phường Cái Răng, Thành phố Cần Thơ"
HL = "Khu vực hành lang xuống bột"   # tên khu vực theo BBLM (3 vị trí: HL-D4.H13.02, HL-D3.H13.01, HL-D3.H13.02)
ROWS = [  # (khu vực theo BBLM, vị trí đo theo sơ đồ / phiếu in, màng lọc, khung lọc) — phiếu in ATI 2i 07/12/2026
    (HL, "1 (HL-D4.H13.02)", "0,1271", "10,6"),
    (HL, "2 (HL-D3.H13.01)", "0,8192", "2,4333"),
    (HL, "3 (HL-D3.H13.02)", "0,0085", "24,78"),
    ("Phòng đóng gói cấp 1-3", "4 (PN-25.H13.01)", "8,6116", "33,56"),
    ("Phòng sấy tầng sôi 1", "5 (PN-12.H13.01)", "1,0907", "5,9679"),
    ("Máy bao viên", "6 (CĐ-084.H13.01)", "0,5984", "45,28"),
]
LIMIT = 0.1          # % — lọc H13, ISO 14644-3:2019 (người dùng 14/12/2026: đánh giá theo H13 ≤ 0,1 %)
EXECUTOR = "Quân"    # BBLM: người thực hiện Nguyễn Minh Quân
CAN_CU = "ISO 14644-3:2019 - Cleanrooms and associated controlled environments — Part 3: Test methods"


def ok(v):
    return float(v.replace(",", ".")) <= LIMIT
AREAS = []
for r in ROWS:
    if r[0] not in [a[0] for a in AREAS]:
        AREAS.append((r[0], sum(1 for x in ROWS if x[0] == r[0])))
PEND = "………"
LAYOUT_CM = 8.0


def hl(run):
    rpr = run._r.get_or_add_rPr()
    h = OxmlElement("w:highlight"); h.set(qn("w:val"), "yellow"); rpr.append(h)


def set_cell(cell, text, yellow=False):
    """Giữ định dạng run đầu của đoạn đầu, xóa phần còn lại."""
    ps = cell.paragraphs
    for p in ps[1:]:
        p._p.getparent().remove(p._p)
    p = ps[0]
    runs = [r for r in p.runs]
    if not runs:
        runs = [p.add_run("")]
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    for h in runs[0]._r.iter(qn("w:highlight")):
        h.getparent().remove(h)
    if yellow:
        hl(runs[0])


def set_para(p, text, yellow_parts=()):
    runs = p.runs
    fmt = copy.deepcopy(runs[0]._r) if runs else None
    for r in runs:
        r._r.getparent().remove(r._r)
    for i, (t, y) in enumerate(text):
        r = p.add_run(t)
        if fmt is not None and fmt.find(qn("w:rPr")) is not None:
            r._r.insert(0, copy.deepcopy(fmt.find(qn("w:rPr"))))
            for h in r._r.iter(qn("w:highlight")):
                h.getparent().remove(h)
        if y:
            hl(r)


def headers(doc):
    for sec in doc.sections:
        for part in (sec.header, sec.first_page_header):
            for p in part.paragraphs + [p for t in part.tables for r in t.rows for c in r.cells for p in c.paragraphs]:
                t = p.text
                if re.search(r"Số\s*:", t):
                    rs = [r for r in p.runs if r.text]
                    rs[0].text = f"Số: {CODE}"
                    for r in rs[1:]:
                        r.text = ""
                elif "Ban hành kèm theo" in t:
                    rs = [r for r in p.runs if r.text]
                    rs[0].text = f"(Ban hành kèm theo Chứng thư giám định số {CODE} của"
                    for r in rs[1:]:
                        r.text = ""


def clean_header_cells(doc):
    """Ô header khuôn còn mã / ngày của 079918 (ô tách riêng) -> xóa; tổng trang phụ lục = trường SECTIONPAGES."""
    for sec in doc.sections:
        for part in (sec.header, sec.first_page_header):
            ps = part.paragraphs + [p for t in part.tables for r in t.rows for c in r.cells for p in c.paragraphs]
            for p in ps:
                t = p.text.strip()
                if not t or t.startswith("Số:") or "Ban hành" in t:
                    continue
                if "079918" in t or t in ("/2",) or t.startswith("Ngày") or re.fullmatch(r"\d{2}/\d{2}/\d{4}", t):
                    for r in p.runs:
                        r.text = ""
        for ftr in (sec.footer, sec.first_page_footer):
            for p in ftr.paragraphs:
                for r in p.runs:
                    if r.text.endswith("/2") or r.text == "2" and "/" in p.text:
                        r.text = r.text[:-1] if r.text.endswith("2") else r.text
                        def mk(tag, **a):
                            el = OxmlElement(tag)
                            for k, v in a.items():
                                el.set(qn(k), v)
                            return el
                        seq = []
                        for kind in ("begin", None, "separate", "res", "end"):
                            nr = copy.deepcopy(r._r)
                            for x in list(nr):
                                if x.tag != qn("w:rPr"):
                                    nr.remove(x)
                            if kind == "res":
                                tt = OxmlElement("w:t"); tt.text = "1"; nr.append(tt)
                            elif kind is None:
                                it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = " SECTIONPAGES "; nr.append(it)
                            else:
                                nr.append(mk("w:fldChar", **{"w:fldCharType": kind}))
                            seq.append(nr)
                        cur = r._r
                        for nr in seq:
                            cur.addnext(nr); cur = nr
                        break


def table0(t):
    for row in t.rows:
        lab = row.cells[0].text.strip()
        cells = []
        for c in row.cells:
            if not cells or c._tc is not cells[-1]._tc:
                cells.append(c)
        if lab.startswith("Phiếu yêu cầu"):
            set_cell(cells[2], CODE); set_cell(cells[-1], "12/11/2026")
        elif lab == "Đơn vị yêu cầu":
            set_cell(cells[-1], CLIENT)
        elif lab == "Nội dung yêu cầu":
            set_cell(cells[-1], "Đo nồng độ hạt bụi và độ rò rỉ của lọc HEPA trong phòng sạch")
        elif lab == "Thời gian thực hiện":
            set_cell(cells[-1], "Từ ngày 07/12/2026")
        elif lab == "Thiết bị sử dụng":
            from Core.Tools.equipment_names import eq
            set_cell(cells[-1], eq("ati_6d_2i").name_vn + ".")
        elif lab == "Quy trình thực hiện":
            set_cell(cells[-1], "QUATEST 3 3030:2025, N2.TC.PS.01")
        elif lab.startswith("Căn cứ"):
            set_cell(cells[-1], CAN_CU)
        if "GIÁM ĐỊNH VIÊN" in row.cells[0].text:
            c = row.cells[0]
            for p in c.paragraphs:
                if p.text.strip() == "Nguyễn Khánh Toàn":
                    from Core.Models.dossier import gdv_signer
                    set_para(p, [(gdv_signer(EXECUTOR)[0], False)])


def area_table(t):
    tpl = t.rows[1]._tr
    for r in list(t.rows)[1:]:
        r._tr.getparent().remove(r._tr)
    for name, n in AREAS:
        tr = copy.deepcopy(tpl); t._tbl.append(tr)
        row = t.rows[-1]
        set_cell(row.cells[0], name)
        set_cell(row.cells[1], f"{PEND} m2", yellow=True)
        set_cell(row.cells[2], PEND, yellow=True)
        set_cell(row.cells[3], f"Độ rò rỉ lọc HEPA: {n:02d} vị trí")


def _bold(cell, on):
    for r in cell.paragraphs[0].runs:
        r.bold = on


def _span(tc, n):
    pr = tc.get_or_add_tcPr()
    for x in pr.findall(qn("w:gridSpan")):
        pr.remove(x)
    if n > 1:
        g = OxmlElement("w:gridSpan"); g.set(qn("w:val"), str(n))
        pr.insert(0 if pr.find(qn("w:tcW")) is None else 1, g)


def result_table(t):
    """Khuôn 079918: Khu vực | Vị trí | Màng | Khung -> thêm 2 cột Đánh giá (Màng / Khung) + dòng cuối mức H13
    (người dùng 14/12/2026: đánh giá từng vị trí khung lọc và màng lọc theo H13 ≤ 0,1 %)."""
    tbl = t._tbl
    trs = tbl.findall(qn("w:tr"))
    h0, h1, tpl = trs[0], trs[1], trs[2]
    for tr in trs[2:]:
        tbl.remove(tr)
    # tiêu đề: thêm "Đánh giá" (gộp 2 cột) và Màng lọc / Khung lọc
    tc = copy.deepcopy(h0.findall(qn("w:tc"))[-1]); h0.append(tc)
    for tc in copy.deepcopy(h1.findall(qn("w:tc"))[2:]):
        h1.append(tc)
    grid = tbl.tblGrid
    for gc in grid.findall(qn("w:gridCol")):
        grid.remove(gc)
    for w in (1500, 1845, 1500, 1500, 1500, 1500):
        gc = OxmlElement("w:gridCol"); gc.set(qn("w:w"), str(w)); grid.append(gc)
    from docx.table import _Row
    set_cell(_Row(h0, t).cells[-1], "Đánh giá")
    prev = None
    for k, (area, pos, mang, khung) in enumerate(ROWS):
        tr = copy.deepcopy(tpl)
        for vm in tr.iter(qn("w:vMerge")):
            vm.getparent().remove(vm)
        for tc in copy.deepcopy(tr.findall(qn("w:tc"))[2:]):
            tr.append(tc)
        tbl.append(tr)
        row = t.rows[-1]
        c = row.cells
        set_cell(c[1], pos)
        for i, v in ((2, mang), (3, khung)):
            set_cell(c[i], v); _bold(c[i], not ok(v))
            set_cell(c[i + 2], "Đạt" if ok(v) else "Không đạt"); _bold(c[i + 2], not ok(v))
        tcpr = c[0]._tc.get_or_add_tcPr()
        if area == prev:
            set_cell(c[0], "")
            tcpr.append(OxmlElement("w:vMerge"))
        else:
            set_cell(c[0], area)
            if k + 1 < len(ROWS) and ROWS[k + 1][0] == area:
                vm = OxmlElement("w:vMerge"); vm.set(qn("w:val"), "restart"); tcpr.append(vm)
        prev = area
    # dòng cuối: mức quy định
    tr = copy.deepcopy(tpl)
    for vm in tr.iter(qn("w:vMerge")):
        vm.getparent().remove(vm)
    tcs = tr.findall(qn("w:tc"))
    for x in tcs[1:]:
        tr.remove(x)
    _span(tcs[0], 6)
    tbl.append(tr)
    c0 = t.rows[-1].cells[0]
    set_cell(c0, "Mức quy định ⁽³⁾: ≤ 0,1 % (lọc H13)")
    c0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
    _bold(c0, False)
    W = (1500, 1845, 1500, 1500, 1500, 1500)
    for tr in tbl.findall(qn("w:tr")):               # tcW theo lưới mới (Word dùng tcW khi bố cục cố định)
        col = 0
        for tc in tr.findall(qn("w:tc")):
            pr = tc.get_or_add_tcPr()
            g = pr.find(qn("w:gridSpan"))
            n = int(g.get(qn("w:val"))) if g is not None else 1
            for x in pr.findall(qn("w:tcW")):
                pr.remove(x)
            w = OxmlElement("w:tcW"); w.set(qn("w:w"), str(sum(W[col:col + n]))); w.set(qn("w:type"), "dxa")
            pr.insert(0, w)
            col += n


def result_note_and_assessment(note_t, doc):
    """Thêm ghi chú (3) nguồn mức + đoạn Đánh giá sau bảng Ghi chú."""
    trs = note_t._tbl.findall(qn("w:tr"))
    src = [tr for tr in trs if "(2)" in "".join(tr.itertext())][0]
    nr = copy.deepcopy(src); src.addnext(nr)
    from docx.table import _Row
    c = _Row(nr, note_t).cells
    set_cell(c[0], "(3) …")
    set_cell(c[-1], "Mức quy định đối với lọc H13 nêu tại ISO 14644-3:2019.")
    bad_m = [r[1].split()[0] for r in ROWS if not ok(r[2])]
    good_m = [r[1] for r in ROWS if ok(r[2])]
    bad_k = [r[1].split()[0] for r in ROWS if not ok(r[3])]
    good_k = [r[1] for r in ROWS if ok(r[3])]
    def lst(xs):
        return ", ".join(xs[:-1]) + " và " + xs[-1] if len(xs) > 1 else xs[0]
    parts = []
    tail = " với mức quy định đối với lọc H13 (≤ 0,1 %) nêu tại ISO 14644-3:2019"
    if good_m:
        parts += [("- Màng lọc tại vị trí " + lst(good_m) + ": ", False), ("phù hợp", True), (tail + ";", False)]
    if bad_m:
        parts += [("\n- Màng lọc tại vị trí " + lst(bad_m) + ": ", False), ("không phù hợp", True), (tail + ";", False)]
    if good_k:
        parts += [("\n- Khung lọc tại vị trí " + lst(good_k) + ": ", False), ("phù hợp", True), (tail + ".", False)]
    if bad_k:
        parts += [("\n- Khung lọc tại vị trí " + lst(bad_k) + ": ", False), ("không phù hợp", True), (tail + ".", False)]
    if parts and parts[0][0].startswith("\n"):
        parts[0] = (parts[0][0][1:], parts[0][1])
    anchor = [p for p in doc.paragraphs if p.text.startswith("Kết quả đo độ rò rỉ lọc HEPA")][0]
    p1 = copy.deepcopy(anchor._p); p2 = copy.deepcopy(anchor._p)
    note_t._tbl.addnext(p1); p1.addnext(p2)
    from docx.text.paragraph import Paragraph
    P1, P2 = Paragraph(p1, anchor._parent), Paragraph(p2, anchor._parent)
    for P in (P1, P2):
        for r in list(P.runs):
            r._r.getparent().remove(r._r)
        pp = P._p.get_or_add_pPr()
        for x in pp.findall(qn("w:numPr")):
            pp.remove(x)
        P.paragraph_format.left_indent = Cm(0); P.paragraph_format.first_line_indent = Cm(0)
    r = P1.add_run("Đánh giá:"); r.bold = True; r.italic = False
    P1.paragraph_format.keep_with_next = True
    P1.paragraph_format.space_before = Pt(6)
    for i, (tx, em) in enumerate(parts):
        segs = tx.split("\n")
        for j, sg in enumerate(segs):
            if j:
                P2.add_run().add_break()
            if sg:
                rr = P2.add_run(sg); rr.bold = em; rr.italic = em
    P2.paragraph_format.keep_together = True
    P2.paragraph_format.keep_with_next = False
    return [x for x, _ in parts]


def layout_table(t):
    # bảng sơ đồ 2 x 2 của khuôn (ảnh / tên xưởng) -> 1 sơ đồ
    for row in t.rows:
        tcs = row._tr.findall(qn("w:tc"))
        for tc in tcs[1:]:
            row._tr.remove(tc)
        g = tcs[0].get_or_add_tcPr()
        for x in g.findall(qn("w:gridSpan")):
            g.remove(x)
        span = OxmlElement("w:gridSpan"); span.set(qn("w:val"), str(len(t.columns))); g.append(span)
    c0 = t.rows[0].cells[0]
    for p in c0.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    p = c0.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    p.add_run().add_picture(LAYOUT, width=Cm(LAYOUT_CM))
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # sơ đồ người dùng vẽ sẵn -> không chú thích dưới ảnh (AGENTS 8C); bỏ hàng chú thích của khuôn
    t._tbl.remove(t.rows[1]._tr)


def photos(doc, anchor):
    from Core.Styling.tables import set_table_autofit_window, add_cant_split
    from docx.enum.table import WD_TABLE_ALIGNMENT
    files = [os.path.join(PHOTO, n) for n in ("0.jpg", "1.jpg") if os.path.exists(os.path.join(PHOTO, n))]
    set_para(anchor, [("Hình ảnh quá trình thực hiện:", False)])
    if not files:
        return
    tbl = doc.add_table(rows=1, cols=len(files))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    from PIL import Image, ImageOps
    os.makedirs(os.path.join(PHOTO, "_optimized"), exist_ok=True)
    for i, f in enumerate(files):
        im = ImageOps.exif_transpose(Image.open(f))
        if im.height > im.width:
            im = im.rotate(90, expand=True)
        im.thumbnail((1000, 1000))
        o = os.path.join(PHOTO, "_optimized", os.path.basename(f))
        im.convert("RGB").save(o, quality=85)
        p = tbl.rows[0].cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(o, width=Cm(7.0))
    set_table_autofit_window(tbl)
    add_cant_split(tbl.rows[0])
    anchor._p.addnext(tbl._tbl)
    anchor.paragraph_format.keep_with_next = True
    anchor.paragraph_format.space_before = Pt(6)
    nxt = tbl._tbl.getnext()
    if nxt is not None and nxt.tag == qn("w:p"):
        from docx.text.paragraph import Paragraph
        Paragraph(nxt, anchor._parent).paragraph_format.space_before = Pt(6)



BCKQ_FORM = os.path.join(INP, "_form_079918", "BM3030.03 - BCKQ - 79918 - 2 - cấp B.docx")
BCKQ_OUT = os.path.join(INP, "ThucHien", f"BCKQ - 1 - scan loc - {CODE}.docx")


def _field_runs(p, base_r, code):
    def mk(tag, **a):
        el = OxmlElement(tag)
        for k, v in a.items():
            el.set(qn(k), v)
        return el
    out = []
    for kind in ("begin", "instr", "separate", "res", "end"):
        nr = copy.deepcopy(base_r)
        for x in list(nr):
            if x.tag != qn("w:rPr"):
                nr.remove(x)
        if kind == "instr":
            it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {code} "; nr.append(it)
        elif kind == "res":
            tt = OxmlElement("w:t"); tt.text = "1"; nr.append(tt)
        else:
            nr.append(mk("w:fldChar", **{"w:fldCharType": kind}))
        out.append(nr)
    return out


def _page_fields(doc):
    """Header BCKQ khuôn ghi tĩnh 'Trang 1/3' -> Trang {PAGE}/{NUMPAGES} (một trường NUMPAGES — AGENTS 4)."""
    for sec in doc.sections:
        for part in (sec.header, sec.first_page_header):
            for t in part.tables:
                for r in t.rows:
                    for c in r.cells:
                        for p in c.paragraphs:
                            if re.fullmatch(r"Trang \d+/\d+", p.text.strip()):
                                runs = [x for x in p.runs]
                                base = copy.deepcopy(runs[0]._r)
                                for x in runs:
                                    x._r.getparent().remove(x._r)
                                p.add_run("Trang ")._r.getparent()
                                seq = _field_runs(p, base, "PAGE")
                                for e in seq:
                                    p._p.append(e)
                                slash = copy.deepcopy(base)
                                for x in list(slash):
                                    if x.tag != qn("w:rPr"):
                                        slash.remove(x)
                                tt = OxmlElement("w:t"); tt.text = "/"; slash.append(tt); p._p.append(slash)
                                for e in _field_runs(p, base, "NUMPAGES"):
                                    p._p.append(e)
                                first = p.runs[0]._r
                                if base.find(qn("w:rPr")) is not None and first.find(qn("w:rPr")) is None:
                                    first.insert(0, copy.deepcopy(base.find(qn("w:rPr"))))


def build_bckq():
    from Core.Models.dossier import bckq_reporter
    from Core.Tools.equipment_names import eq
    from Core.Builders.assessment_table import summary_table, legend_paragraph
    from datetime import date
    today = date.today().strftime("%d/%m/%Y")
    doc = docx.Document(BCKQ_FORM)
    _page_fields(doc)
    T = doc.tables
    t0 = T[0]
    def cells(row):
        out = []
        for c in row.cells:
            if not out or c._tc is not out[-1]._tc:
                out.append(c)
        return out
    for row in t0.rows:
        cs = cells(row); lab = cs[0].text.strip()
        if any("079918" in c.text for c in cs):
            for c in cs:
                if "079918" in c.text:
                    set_cell(c, CODE)
        elif lab == "Nội dung yêu cầu":
            set_cell(cs[-1], "Đo nồng độ hạt bụi và độ rò rỉ của lọc HEPA trong phòng sạch")
        elif lab == "Thời gian thực hiện":
            set_cell(cs[-1], "Ngày 07/12/2026 từ 13:30 đến 16:30")
        elif lab == "Thiết bị sử dụng":
            set_cell(cs[-1], eq("ati_6d_2i").name_vn + ".")
        elif lab == "Người thực hiện":
            set_cell(cs[-1], EXECUTOR)
        elif lab == "Địa điểm thực hiện":
            set_cell(cs[-1], LOCATION)
    photo_anchor = None
    import unicodedata
    for p in doc.paragraphs:
        tx = unicodedata.normalize("NFC", p.text)
        if tx.startswith("“Phòng pha chế"):
            set_para(p, [("; ".join(f"“{a}”" for a, _ in AREAS), False)])
        elif tx.startswith("- Trạng thái phòng sạch"):
            set_para(p, [("- Trạng thái phòng sạch: ", False), (PEND, True)])
        elif tx.startswith("- Hình ảnh quá trình thực hiện"):
            photo_anchor = p
        elif tx.startswith("Kết quả đo độ rò rỉ của lọc HEPA"):
            set_para(p, [(f"Kết quả đo độ rò rỉ của lọc HEPA: xem tại phiếu scan giấy in kết quả số {CODE} "
                          f"ngày 07/12/2026;", False)])
        elif tx.startswith("Ngày kết thúc hồ sơ thực tế"):
            set_para(p, [(f"Ngày kết thúc hồ sơ thực tế: {today}", False)])
        elif "Ngày báo cáo" in tx:                 # 7 tab, 1 dòng (AGENTS 7)
            set_para(p, [("\t" * 7 + f"Ngày báo cáo: {today}", False)])
        elif "Người báo cáo" in tx:
            set_para(p, [("\t" * 7 + f"Người báo cáo: {bckq_reporter(EXECUTOR)}", False)])
    area_table(T[1])
    # sơ đồ: khuôn 2 hàng (2 xưởng) -> 1 sơ đồ của hồ sơ
    lt = T[3]
    for tr in lt._tbl.findall(qn("w:tr"))[1:]:
        lt._tbl.remove(tr)
    c0 = lt.rows[0].cells[0]
    for p in c0.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    p0 = c0.paragraphs[0]
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    p0.add_run().add_picture(LAYOUT, width=Cm(13.0)); p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if photo_anchor is not None:
        photos(doc, photo_anchor)
        set_para(photo_anchor, [("- Hình ảnh quá trình thực hiện:", False)])
    # Đánh giá: bảng tổng hợp (AGENTS 7)
    dg = [p for p in doc.paragraphs if p.text.strip().startswith("Đánh giá")][0]
    set_para(dg, [("Đánh giá:", False)])
    rows = []
    for k, (area, pos, mang, khung) in enumerate(ROWS, start=1):
        rows.append({"stt": str(k), "ten": f"Vị trí {pos} – {area}", "cha": True})
        for nm, v in (("Màng lọc", mang), ("Khung lọc", khung)):
            rows.append({"stt": "", "ten": f"Độ rò rỉ {nm.lower()}", "kq": f"{v} %", "muc": "≤ 0,1 %",
                         "dg": "Đạt" if ok(v) else "Không đạt"})
    tbl = summary_table(doc, rows, has_assessment=True)
    dg._p.addnext(tbl)
    nxt = tbl.getnext()
    from docx.text.paragraph import Paragraph
    anchor = Paragraph(nxt, dg._parent) if nxt is not None and nxt.tag == qn("w:p") else dg
    leg = legend_paragraph(anchor._p, "Ghi chú: Mức quy định đối với lọc H13 nêu tại ISO 14644-3:2019.")
    if leg is not None and leg is not anchor._p and leg.getparent() is None:
        tbl.addnext(leg)
    from Core.Builders.tag_context import justify_body_text
    justify_body_text(doc)
    allp = list(doc.paragraphs) + [p for t in doc.tables for r in t.rows for c in r.cells for p in c.paragraphs]
    for p in allp:                                 # BCKQ 13pt (AGENTS 7)
        for r in p.runs:
            r.font.size = Pt(13)
    doc.save(BCKQ_OUT)
    print("[OK]", BCKQ_OUT)
    return BCKQ_OUT


def edoc():
    """Scan BBLM (người dùng đặt 14/12/2026 ở ThucHien\\144952 - BBLM.pdf) -> TBKQ\\Edoc\\144952 - BBLM.pdf."""
    import fitz
    from Core.Tools.scan_splitter import finish_edoc
    src = os.path.join(INP, "ThucHien", "144952 - BBLM.pdf")
    if not os.path.exists(src):
        return
    out_dir = os.path.join(INP, "TBKQ", "Edoc"); os.makedirs(out_dir, exist_ok=True)
    d = fitz.open(); d.insert_pdf(fitz.open(src))
    finish_edoc(d, INP, "144952 - BBLM.pdf")
    d.save(os.path.join(out_dir, "144952 - BBLM.pdf")); print("[OK] Edoc BBLM")

def main():
    import shutil
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    doc = docx.Document(FORM)
    headers(doc)
    clean_header_cells(doc)
    T = doc.tables
    table0(T[0])
    paras = doc.paragraphs
    for p in paras:
        tx = p.text
        if tx.startswith("Khu vực thực hiện theo sự chỉ định"):
            set_para(p, [(f"Khu vực thực hiện theo sự chỉ định của {CLIENT}:", False)])
        elif tx.startswith("“Phòng pha chế"):
            set_para(p, [("; ".join(f"“{a}”" for a, _ in AREAS), False)])
        elif tx.startswith("Trạng thái phòng sạch"):
            set_para(p, [("Trạng thái phòng sạch\t: ", False), (PEND, True)])
        elif tx.startswith("Hình ảnh quá trình thực hiện"):
            photo_anchor = p
        elif tx.startswith("Sơ đồ các vị trí"):
            p.paragraph_format.keep_with_next = True
    area_table(T[1])
    layout_table(T[3])
    nxt = T[3]._tbl.getnext()          # đoạn trống thừa của khuôn giữa sơ đồ và mục 10.2: giữ 1
    blanks = []
    while nxt is not None and nxt.tag == qn("w:p") and not "".join(nxt.itertext()).strip():
        blanks.append(nxt); nxt = nxt.getnext()
    for b in blanks[1:]:
        b.getparent().remove(b)
    result_table(T[4])
    result_note_and_assessment(T[5], doc)
    photos(doc, photo_anchor)
    from Core.Builders.tag_context import style_note_tables, justify_body_text
    from Core.Builders.tag_context import appendix_total_field
    appendix_total_field(doc)
    from Core.Styling.elements import add_document_ending_line, drop_trailing_empty_paragraphs
    drop_trailing_empty_paragraphs(doc)
    add_document_ending_line(doc)
    for p in doc.paragraphs:
        pass
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                for p in c.paragraphs:
                    if "sơ đồ minh họa tại trang 1" in p.text:
                        for rr in p.runs:
                            pass  # sơ đồ nằm ở trang 1 phụ lục (như khuôn) — giữ "trang 1"
    style_note_tables(doc)
    justify_body_text(doc)
    doc.save(OUT)
    print("[OK]", OUT)
    bckq = build_bckq()
    edoc()
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import convert_docx_to_pdf, avoid_label_printer
        from Core.Services.upchungthu_bridge import process_tbkq_pdf
        avoid_label_printer()
        pdf = os.path.join(INP, "pdf", f"{CODE}.pdf")
        os.makedirs(os.path.dirname(pdf), exist_ok=True)
        tmp = os.path.join(INP, "pdf", f"TBKQ - viet - scan loc - {CODE}.pdf")
        convert_docx_to_pdf(OUT, tmp, add_bg=False)
        process_tbkq_pdf(tmp, add_bg=True, force_bg=True)
        os.replace(tmp, pdf)
        print("[OK]", pdf)
        bp = os.path.join(INP, "pdf", os.path.basename(bckq)[:-5] + ".pdf")
        convert_docx_to_pdf(bckq, bp, add_bg=False)
        print("[OK]", bp)


if __name__ == "__main__":
    main()
