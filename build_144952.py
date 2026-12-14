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
ROWS = [  # (khu vực, vị trí đo, màng lọc, khung lọc) — theo phiếu in ATI 2i
    ("Hành lang D4", "1 (HL-D4.H13.02)", "0,1271", "10,6"),
    ("Hành lang D3", "2 (HL-D3.H13.01)", "0,8192", "2,4333"),
    ("Hành lang D3", "3 (HL-D3.H13.02)", "0,0085", "24,78"),
    ("Phòng đóng gói cấp 1-3", "4 (PN-25.H13.01)", "8,6116", "33,56"),
    ("Phòng sấy tầng sôi", "5 (PN-12.H13.01)", "1,0907", "5,9679"),
    ("Máy bao viên", "6 (CĐ-084.H13.01)", "0,5984", "45,28"),
]
AREAS = []
for r in ROWS:
    if r[0] not in [a[0] for a in AREAS]:
        AREAS.append((r[0], sum(1 for x in ROWS if x[0] == r[0])))
PEND = "………"
LAYOUT_CM = 13.0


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
            set_cell(cells[2], CODE); set_cell(cells[-1], "12/11/2026", yellow=True)
        elif lab == "Đơn vị yêu cầu":
            set_cell(cells[-1], CLIENT)
        elif lab == "Nội dung yêu cầu":
            set_cell(cells[-1], "Đo nồng độ hạt bụi và độ rò rỉ của lọc HEPA trong phòng sạch", yellow=True)
        elif lab == "Thời gian thực hiện":
            set_cell(cells[-1], "Từ ngày 07/12/2026")
        elif lab == "Thiết bị sử dụng":
            from Core.Tools.equipment_names import eq
            set_cell(cells[-1], eq("ati_6d_2i").name_vn + ".")
        elif lab == "Quy trình thực hiện":
            set_cell(cells[-1], "QUATEST 3 3030:2025, N2.TC.PS.01")
        if "GIÁM ĐỊNH VIÊN" in row.cells[0].text:
            c = row.cells[0]
            for p in c.paragraphs:
                if p.text.strip() == "Nguyễn Khánh Toàn":
                    set_para(p, [(PEND, True)])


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


def result_table(t):
    tpl = t.rows[2]._tr
    for r in list(t.rows)[2:]:
        r._tr.getparent().remove(r._tr)
    prev = None
    for k, (area, pos, mang, khung) in enumerate(ROWS):
        tr = copy.deepcopy(tpl)
        for vm in tr.iter(qn("w:vMerge")):
            vm.getparent().remove(vm)
        t._tbl.append(tr)
        row = t.rows[-1]
        set_cell(row.cells[1], pos); set_cell(row.cells[2], mang); set_cell(row.cells[3], khung)
        tcpr = row.cells[0]._tc.get_or_add_tcPr()
        if area == prev:
            set_cell(row.cells[0], "")
            vm = OxmlElement("w:vMerge"); tcpr.append(vm)
        else:
            set_cell(row.cells[0], area)
            nxt = k + 1 < len(ROWS) and ROWS[k + 1][0] == area
            if nxt:
                vm = OxmlElement("w:vMerge"); vm.set(qn("w:val"), "restart"); tcpr.append(vm)
        prev = area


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
    set_cell(t.rows[1].cells[0], "Sơ đồ 1: Vị trí đo độ rò rỉ lọc HEPA")
    t.rows[1].cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER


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
        p.add_run().add_picture(o, width=Cm(8.0))
    set_table_autofit_window(tbl)
    add_cant_split(tbl.rows[0])
    anchor._p.addnext(tbl._tbl)
    anchor.paragraph_format.keep_with_next = True
    anchor.paragraph_format.space_before = Pt(6)
    nxt = tbl._tbl.getnext()
    if nxt is not None and nxt.tag == qn("w:p"):
        from docx.text.paragraph import Paragraph
        Paragraph(nxt, anchor._parent).paragraph_format.space_before = Pt(6)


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
                            rr.text = rr.text.replace("trang 1", "trang 2")
    style_note_tables(doc)
    justify_body_text(doc)
    doc.save(OUT)
    print("[OK]", OUT)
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


if __name__ == "__main__":
    main()
