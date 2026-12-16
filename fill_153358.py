r"""Q326D153358 — Ban Quản trị Chung cư Garden Gate — nước sinh hoạt (NSH1–NSH3) + nước hồ bơi (NHB1–NHB2).

Nguồn
- Form GĐV (anh Nghĩa) ở gốc thư mục hồ sơ trên Z: `3.  TBKQ - viet - nsh.docx` và `3.  TBKQ - viet - nuoc ho boi.docx`
  (hai file giống hệt nhau: chứng thư NSH Q326D121198/1, 12 chỉ tiêu, 4 cột mẫu), `2.  BCKQ - nuoc -.docx` (BCKQ 121198).
- Tiền lệ hồ bơi trong `THUC HIEN -`: `3. TBKQ - 5 - Q326D103838.docx` (Define 09/2026: 4 chỉ tiêu vi sinh, Căn cứ "-"),
  `735 - TBKQ - nuoc ho boi  - IN.docx` (Safira 2025: 10 chỉ tiêu theo QCVN 01-1:2024/BYT).
- `0.  BBLM.pdf`: PYC Q326D153358 ngày 30/11/2026; 09/12/2026 08:20 – 10:40; Hach DR300, Mettler Seven2Go S2;
  N2.TC.N.01; người thực hiện Phạm Quốc Nghĩa; đại diện Tô Đình Trung. NSH1 Bể chứa tầng mái (pH 7,87, clo 0,4),
  NSH2 Vòi nước căn hộ GG05.12 (7,96; 0,21), NSH3 Bể chứa tầng hầm B2 (7,99; 0,30); NHB1 Hồ bơi lớn, NHB2 Hồ bơi nhỏ
  (chỉ lấy mẫu, không đo). Báo giá QOVN26015611 không có trên Z; chưa có KQTN.

Quyết định của người dùng (14/12/2026)
- "CHIA 2 BẢN": /1 nước sinh hoạt, /2 nước hồ bơi. Chưa rõ báo giá / form hồ bơi -> dựng NSH trước, hồ bơi theo tiền lệ gần
  nhất (ghi căn cứ), tô vàng chỗ chưa chắc.

Suy luận của AI (cần người dùng xác nhận)
- Bộ chỉ tiêu theo form GĐV (12 chỉ tiêu) cho cả /1 và /2 vì báo giá không có; form "nuoc ho boi" GĐV để sẵn là cùng form
  NSH và cùng QCVN 01-1:2024/BYT như tiền lệ hồ bơi Safira -> dùng form GĐV cho /2 (Define 103838 4 vi sinh + Căn cứ "-"
  là phương án khác). Ô chỉ tiêu thử nghiệm của NHB tô vàng.
- Xóa cột mẫu thừa của form (NSH4; /2 còn 2 cột NHB1, NHB2), chia đều độ rộng cho các cột mẫu còn lại.
- NHB pH, clo dư: BBLM ghi không đo -> ……… tô vàng (hỏi GĐV có đo / bỏ dòng).

Chạy: python fill_153358.py [--pdf]
"""
import copy
import os
import re
import sys

import docx
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fill_156048 as F  # noqa: E402
import fill_144275 as G  # noqa: E402

IN = os.path.join(HERE, "Input", "153358")
FORM = os.path.join(IN, "_form_gdv")
F.IN = G.IN = IN
CODE = "Q326D153358"
DOT = F.DOT
NAME = "Ban Quản trị Chung cư Garden Gate"
ADDR = "Tòa nhà Garden Gate Residence, số 8 Hoàng Minh Giám, phường Đức Nhuận, Thành phố Hồ Chí Minh"
PLACE = f"{NAME} - {ADDR}"
DAY, T0, T1 = "09/12/2026", "08:20", "10:40"
CT = "pH, clo dư tự do, độ đục, độ cứng, độ kiềm, As, TDS, Cu, Fe, Mn, Coliforms, Escherichia coli"
NSH = [("Bể chứa tầng mái", "NSH1", "7,87", "0,4"), ("Vòi nước căn hộ GG05.12", "NSH2", "7,96", "0,21"),
       ("Bể chứa tầng hầm B2", "NSH3", "7,99", "0,30")]
NHB = [("Hồ bơi lớn", "NHB1", None, None), ("Hồ bơi nhỏ", "NHB2", None, None)]
PHOTO = {"NSH1": "NSH1.jpg", "NSH2": "NSH2 -.jpg", "NSH3": "NSH3.jpg", "NHB1": "NHB1.jpg", "NHB2": "NHB2.jpg"}
nfc = G.nfc
set_cell = G.set_cell


def tcs(tr):
    return tr.findall(qn("w:tc"))


def span(tc):
    gs = tc.find(qn("w:tcPr") + "/" + qn("w:gridSpan"))
    return int(gs.get(qn("w:val"))) if gs is not None else 1


def drop_grid_col(tbl, col, share):
    """Xóa cột lưới ``col``; độ rộng chia đều cho các cột ``share`` (chỉ số sau khi xóa)."""
    grid = tbl.find(qn("w:tblGrid"))
    gcs = grid.findall(qn("w:gridCol"))
    w = int(gcs[col].get(qn("w:w")))
    grid.remove(gcs[col])
    gcs = grid.findall(qn("w:gridCol"))
    for i in share:
        gcs[i].set(qn("w:w"), str(int(gcs[i].get(qn("w:w"))) + w // len(share)))
    for tr in tbl.findall(qn("w:tr")):
        pos = 0
        for tc in tcs(tr):
            s = span(tc)
            if pos <= col < pos + s:
                if s > 1:
                    tc.find(qn("w:tcPr") + "/" + qn("w:gridSpan")).set(qn("w:val"), str(s - 1))
                else:
                    tr.remove(tc)
                break
            pos += s


def result_table(doc):
    for t in doc.tables:
        if nfc(t.rows[0].cells[0].text) == "STT" and "Thông số" in t.rows[0].cells[1].text:
            return t
    raise SystemExit("không thấy bảng kết quả")


def loc_table(doc):
    for t in doc.tables:
        if nfc(t.rows[0].cells[0].text).startswith(("Vị trí lấy mẫu", "Vị trí thực hiện")) and len(t.rows) > 2:
            return t
    raise SystemExit("không thấy bảng vị trí")


def fill_results(doc, samples):
    t = result_table(doc)
    tbl = t._tbl
    for _ in range(4 - len(samples)):                       # cột mẫu lưới 4..7
        drop_grid_col(tbl, 4 + len(samples), list(range(4, 4 + len(samples))))
    trs = tbl.findall(qn("w:tr"))
    for k, s in enumerate(samples):                         # hàng tiêu đề 2: ký hiệu mẫu
        cell = [tc for tc in tcs(trs[1])][4 + k]
        F.set_ptext(cell.find(qn("w:p")), s[1])
    for tr in trs[2:]:
        cells = tcs(tr)
        name = nfc("".join(x.text or "" for x in cells[1].iter(qn("w:t"))))
        for k, s in enumerate(samples):
            c = docx.table._Cell(cells[4 + k], t)
            if name == "pH" and s[2]:
                set_cell(c, s[2])
            elif name.startswith("Clo dư") and s[3]:
                set_cell(c, s[3])
            else:
                set_cell(c, DOT, highlight=True)


def fill_locations(doc, samples, ct_highlight):
    t = loc_table(doc)
    rows = t._tbl.findall(qn("w:tr"))
    for k, tr in enumerate(rows[1:]):
        if k >= len(samples):
            t._tbl.remove(tr)
            continue
        cells = tcs(tr)
        loc, code = samples[k][0], samples[k][1]
        set_cell(docx.table._Cell(cells[0], t), loc)
        set_cell(docx.table._Cell(cells[1], t), code)
        last = docx.table._Cell(cells[-1], t)
        if k == 0 or nfc(last.text):
            set_cell(last, CT, highlight=ct_highlight)


def photos(doc, codes):
    """Thay ảnh theo thứ tự; ảnh thừa của form: xóa hình, xóa hàng bảng ảnh không còn hình."""
    blips = list(doc.element.body.iter(qn("a:blip")))
    for b in blips[len(codes):]:
        node = b
        while node is not None and node.tag != qn("w:r"):
            node = node.getparent()
        node.getparent().remove(node)
    G.swap(doc, [PHOTO[c] for c in codes])
    for t in list(doc.tables):
        anc = {x for b in doc.element.body.iter(qn("a:blip")) for x in b.iterancestors(qn("w:tbl"))}
        if t._tbl in anc:
            for tr in t._tbl.findall(qn("w:tr")):
                if not list(tr.iter(qn("a:blip"))) and not nfc("".join(x.text or "" for x in tr.iter(qn("w:t")))):
                    t._tbl.remove(tr)


def common(doc, scope):
    for t in doc.tables:
        for row in t.rows:
            lab = nfc(row.cells[0].text)
            last = row.cells[-1]
            if lab in ("Đơn vị yêu cầu giám định", "Đơn vị yêu cầu"):
                set_cell(last, NAME)
            elif lab == "Địa chỉ":
                set_cell(last, ADDR)
            elif lab in ("Địa điểm giám định", "Địa điểm thực hiện"):
                set_cell(last, PLACE)
            elif lab in ("Nội dung yêu cầu giám định", "Nội dung yêu cầu"):
                set_cell(last, scope)
            elif lab == "Thời gian giám định":
                set_cell(last, f"Từ ngày {DAY}")
            elif lab == "Thời gian thực hiện":
                set_cell(last, f"Ngày {DAY} từ {T0} đến {T1}")
            elif lab == "Người thực hiện":
                set_cell(last, "Nghĩa")
            elif lab == "Thiết bị sử dụng":
                set_cell(last, "- Thiết bị đo pH Mettler Toledo Seven2Go S2, USA;- Thiết bị đo clo dư Hach DR300, USA.")
            elif "Giấy yêu cầu và nhận giám định số" in lab:
                set_cell(last, f"{CODE} ngày 30/11/2026")
    for p in F.para_iter(doc):
        t = nfc(F.ptext(p))
        m = re.match(r"(.*(?:theo yêu cầu của|chỉ định bởi)) (.+?)(, cụ thể như sau:)$", t)
        if m:
            who = NAME if "yêu cầu của" in m.group(1) else f"ông Tô Đình Trung – đại diện {NAME}"
            F.set_ptext(p, f"{m.group(1)} {who}{m.group(3)}")


# KQTN vi sinh hồ bơi (bản ký 15/12/2026): VSTN26031787.01 = "Q326D153358 - NHB 1", .02 = "NHB 2";
# 4 chỉ tiêu Coliforms, E. coli, Pseudomonas aeruginosa, Staphylococcus aureus, cả hai "<1" (KPH).
KQ_VS = {"NHB1": "< 1", "NHB2": "< 1"}
KQ_VS_SO = "VSTN26031787.01 đến VSTN26031787.02"
KQ_VS_NGAY = "15/12/2026"
# Form GĐV (NSH, 12 chỉ tiêu) thiếu 2 chỉ tiêu KQTN có -> thêm hàng theo form hồ bơi Define 103838/5 cùng hồ sơ
# (AGENTS 13 "Form thiếu 1 – 2 chỉ tiêu": giữ form, thêm hàng, thứ tự theo form kia); ngưỡng QCVN 01-1 chưa chắc -> vàng.
THEM_VS = [("Staphylococcus aureus", "SMEWW 9213B:2023"), ("Pseudomonas aeruginosa", "ISO 16266:2006")]


def unhl(el):
    for h in list(el.iter(qn("w:highlight"))):
        h.getparent().remove(h)


def set_mixed(p, plain, pending):
    """Đoạn = phần đã có (không tô) + phần còn chờ (tô vàng)."""
    F.set_ptext(p, plain)
    unhl(p)
    if pending:
        r0 = next(r for r in p.iter(qn("w:r")) if list(r.iter(qn("w:t"))))
        r = copy.deepcopy(r0)
        for t in r.iter(qn("w:t")):
            t.text = ""
        r.find(qn("w:t")).text = pending
        r.find(qn("w:t")).set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        F.hl(r)
        r0.addnext(r)


def kqtn_ho_boi(doc, samples):
    t = result_table(doc)
    trs = t._tbl.findall(qn("w:tr"))
    ecoli = None
    for tr in trs[2:]:
        cells = tcs(tr)
        name = nfc("".join(x.text or "" for x in cells[1].iter(qn("w:t"))))
        if name in ("Coliforms", "Escherichia coli"):
            for k, s in enumerate(samples):
                set_cell(docx.table._Cell(cells[4 + k], t), KQ_VS[s[1]])
            if name == "Escherichia coli":
                ecoli = tr
    stt = int(nfc("".join(x.text or "" for x in tcs(ecoli)[0].iter(qn("w:t")))))
    prev = ecoli
    for name, method in THEM_VS:
        stt += 1
        tr = copy.deepcopy(ecoli)
        cells = tcs(tr)
        for c in cells:                                     # ô phương pháp gộp dọc của Coliforms / E. coli -> tách
            vm = c.find(qn("w:tcPr") + "/" + qn("w:vMerge"))
            if vm is not None:
                vm.getparent().remove(vm)
        vals = [str(stt), name, None, method] + [KQ_VS[s[1]] for s in samples]
        for c, v in zip(cells, vals):
            if v is not None:
                set_cell(docx.table._Cell(c, t), v)
        set_cell(docx.table._Cell(cells[-1], t), DOT, highlight=True)   # ngưỡng: GĐV chốt
        prev.addnext(tr)
        prev = tr
    data = t._tbl.findall(qn("w:tr"))[2:]                    # chỉ giữ liền 2 hàng cuối + Ghi chú (AGENTS 3)
    for tr in data[:-2]:
        for kn in tr.findall(".//" + qn("w:keepNext")):
            kn.getparent().remove(kn)
    lt = loc_table(doc)
    for row in lt.rows[1:]:
        c = row.cells[-1]
        if nfc(c.text) == CT:
            set_cell(c, CT + ", " + ", ".join(n for n, _ in THEM_VS), highlight=True)


def header(doc, cert):
    for p in F.para_iter(doc):
        t = F.ptext(p)
        if re.search(r"Số: Q326D\d{6}", t):
            F.set_ptext(p, re.sub(r"Số: Q326D\d{6}\S*", f"Số: {cert}", t))


def tbkq(n, samples, scope, ct_hl):
    d = docx.Document(os.path.join(FORM, "3.  TBKQ - viet - nsh.docx"))
    common(d, scope)
    header(d, f"{CODE}/{n}")
    fill_locations(d, samples, ct_hl)
    fill_results(d, samples)
    photos(d, [s[1] for s in samples])
    if n == 2:
        kqtn_ho_boi(d, samples)
    if n == 2:                                            # BBLM: hồ bơi chỉ lấy mẫu, không đo -> thiết bị chờ GĐV
        for t in d.tables:
            for row in t.rows:
                if nfc(row.cells[0].text) == "Thiết bị sử dụng":
                    F.hl(row.cells[-1]._tc)
    kind = "nuoc sinh hoat" if n == 1 else "nuoc ho boi"
    out = os.path.join(IN, "TBKQ", f"TBKQ - viet - {n} - {kind} - {CODE}.docx")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    d.save(out)
    return out


def bckq():
    d = docx.Document(os.path.join(FORM, "2.  BCKQ - nuoc -.docx"))
    F.replace(d, "Q326D121198", CODE)
    common(d, "Lấy mẫu, thử nghiệm chất lượng nước sinh hoạt, nước hồ bơi")
    t = loc_table(d)
    samples = NSH + NHB
    for k, tr in enumerate(t._tbl.findall(qn("w:tr"))[1:]):
        if k >= len(samples):
            t._tbl.remove(tr)
            continue
        cells = tcs(tr)
        set_cell(docx.table._Cell(cells[0], t), samples[k][0])
        set_cell(docx.table._Cell(cells[1], t), samples[k][1])
        set_cell(docx.table._Cell(cells[2], t), "-")
        set_cell(docx.table._Cell(cells[3], t), CT, highlight=k >= len(NSH))
    photos(d, [s[1] for s in samples])
    drop = []
    for p in F.para_iter(d):
        t = nfc(F.ptext(p))
        if t.startswith("- Nước sinh hoạt: xem tại hồ sơ"):
            F.set_ptext(p, f"- Nước sinh hoạt: xem tại hồ sơ {CODE}/1;")
        elif t.startswith("- Vi sinh nước rửa tay"):
            F.set_ptext(p, f"- Nước hồ bơi: xem tại hồ sơ {CODE}/2.")
        elif t.startswith(("- Nước uống RO", "- Nước uống trực tiếp", "- Nước RO máy")):
            drop.append(p)
        elif t.startswith("Phiếu KQTN số"):
            set_mixed(p, f"Phiếu KQTN số {KQ_VS_SO} ngày {KQ_VS_NGAY} (vi sinh NHB1, NHB2); ",
                      f"phiếu KQTN số {DOT} ngày {DOT}")
        elif t.startswith("Đánh giá"):
            F.set_ptext(p, f"Đánh giá: {DOT}", highlight=True)
        elif t.startswith("Người báo cáo"):
            F.set_ptext(p, re.sub(r":.*$", ": Nghĩa", F.ptext(p)))
    for p in drop:
        p.getparent().remove(p)
    G.DAY = DAY
    G.bckq_dates(d)
    from datetime import date
    today = date.today().strftime("%d/%m/%Y")                # ngày kết thúc / ngày báo cáo = ngày dựng (AGENTS 7)
    for p in F.para_iter(d):
        t = nfc(F.ptext(p))
        if t.startswith(("Ngày yêu cầu cấp KQTN", "Ngày nhận KQTN")):
            set_mixed(p, f"{t.split(':')[0]}: {KQ_VS_NGAY} (VSTN26031787); ", DOT)
        elif t.startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            F.set_ptext(p, re.sub(r"\d\d/\d\d/\d{4}", today, F.ptext(p)))
    out = os.path.join(IN, "ThucHien", f"BCKQ - 1 - nuoc - {CODE}.docx")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    d.save(out)
    return out


if __name__ == "__main__":
    outs = [tbkq(1, NSH, "Lấy mẫu và giám định chất lượng nước sinh hoạt", False),
            tbkq(2, NHB, "Lấy mẫu và giám định chất lượng nước hồ bơi", True), bckq()]
    for f in outs:
        print("[OK]", f)
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import PDFExporter
        from Core.Models import ClientInfo, Dossier, PersonnelInfo
        dd = Dossier(code=CODE, cert_date="14/12/2026", sample_date=DAY, reg_date="30/11/2026",
                     dossier_type="cleanroom", client=ClientInfo(name_vn=NAME),
                     personnel=PersonnelInfo(executor="Nghĩa"), input_dir=IN, output_dir="", network_dir="")
        PDFExporter(dd).export_files(outs)
