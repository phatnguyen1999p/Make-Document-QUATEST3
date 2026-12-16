r"""Q326D144275 — Công ty TNHH Bao Bì Nhật Bản Đồng Nai (VN) — nước sinh hoạt 4 mẫu + vi sinh không khí 3 + bề mặt 8.

Nguồn
- Form GĐV (anh Toàn) ở gốc thư mục hồ sơ trên Z, 14/12/2026: `3. TBKQ - 1 - 1 - nước sinh hoạt.docx` (form 096118 JLL,
  1 mẫu), `3. TBKQ - 2 - vskk + swab.docx` (form 098698), `2. BCKQ - 1.docx` (form 059705, NSH1–NSH4),
  `2. BCKQ - 2.docx` (form 074420), `1. Tinh Toan VSKK.xlsx` (form phiếu Feller 380 lỗ, hồ sơ 050454).
- `0. BBLM.pdf` (2 trang): 03/12/2026; PYC ghi Q326D115373 ngày 10/11/2026 (khác số hồ sơ); NSH: Bộ phận cắt
  (clo 0,31), Bộ phận in (0,58), Bộ phận gia công (0,24), Đầu vào bồn chứa (0,87 — sửa đè); pH để trống;
  VSBM 8 mẫu (1→8), VSKK 3 mẫu (1→3); người thực hiện NK Toàn.
- `0. ghi chep.pdf` (3 trang): 9h00 – 11h00; VSBM 10 cm × 10 cm, 10 mL — 1 Trục cuốn máy cắt, 2 Khuôn định hình máy
  cắt, 3 Tay nhân viên gia công MS 26005, 4 Mặt bàn gia công, 5 Tay nhân viên kiểm tra MS 26008, 6 Mặt bàn kiểm tra,
  7 Tay nhân viên PE MS 26019, 8 Mặt bàn PE, 9 Blank; VSKK APBuck 100 L/phút × 1 phút — KK1 Khu vực máy cắt,
  KK2 Khu vực kiểm tra thành phẩm, KK3 Khu vực kiểm tra PE (chữ tay, chưa chắc), blank; NSH MTTN26023645-1..4.
- KQTN (ký 11/12/2026): VSTN26031610.01–.03 (VSKK 1–3, CFU/đĩa), .04 Blank; VSTN26031611.01–.08 (VSBM 1–8,
  CFU/mẫu = CFU/100 cm²), .09 Blank. NSH (MTTN26023645) CHƯA có.

Quyết định của người dùng (14/12/2026)
- Làm như 156048: chỉ cập nhật thông tin khách hàng, thời gian thực hiện, số hồ sơ, kết quả trên form GĐV.
- Anh Toàn KHÔNG dùng máy pH: không thêm thiết bị / số pH; chỗ form cần → tô vàng + báo.
- Mùi chưa có kết quả → để mặc định "Không có mùi lạ" (anh Toàn bổ sung BBLM + ghi chép).

Suy luận của AI (cần người dùng xác nhận)
- NSH 4 mẫu → 4 chứng thư /1–/4 từ form 1 mẫu; vi sinh 1 chứng thư /5. Giữ ký hiệu "NSH" của form.
- Tên vị trí, clo 0,58 / 0,24 / 0,87 đọc chữ tay → tô vàng. Tên KH giữ "(VN)" như BBLM (chưa đối chiếu MST) → tô vàng.
- Ngày PYC 10/11/2026 (BBLM, số PYC Q326D115373 khác) → tô vàng.
- VSKK: CFU/m³ = Feller(380 lỗ)(CFU/đĩa) / 0,1 m³ (tiền lệ engine vi_sinh); bề mặt ghi như KQTN.

Chạy: python fill_144275.py [--pdf]
"""
import os
import re
import sys
import unicodedata

import docx
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fill_156048 as F  # noqa: E402  (hàm điền form dùng chung)

IN = os.path.join(HERE, "Input", "144275")
FORM = os.path.join(IN, "_form_gdv")
CODE = "Q326D144275"
DOT = F.DOT
F.IN = IN
NAME = "Công ty TNHH Bao Bì Nhật Bản Đồng Nai (VN)"
ADDR = "Lô B1, đường D2, khu công nghiệp Long Đức, xã Bình An, Thành phố Đồng Nai"
PLACE = f"Nhà máy của {NAME}, {ADDR}"
T_START, T_END, DAY = "09:00", "11:00", "03/12/2026"
KQ_DAY = "11/12/2026"

NSH = [  # (vị trí BBLM, clo, clo chắc?)
    ("Bộ phận cắt", "0,31", True),
    ("Bộ phận in", "0,58", False),
    ("Bộ phận gia công", "0,24", False),
    ("Đầu vào bồn chứa", "0,87", False),
]
KK = [("Khu vực máy cắt", 10, 2, 9), ("Khu vực kiểm tra thành phẩm", 62, 4, 3), ("Khu vực kiểm tra PE", 4, 0, 7)]
BM_LOC = ["Trục cuốn máy cắt", "Khuôn định hình máy cắt", "Tay nhân viên gia công MS: 26005", "Mặt bàn gia công",
          "Tay nhân viên kiểm tra MS: 26008", "Mặt bàn kiểm tra", "Tay nhân viên PE MS: 26019", "Mặt bàn PE"]
# VSBM: TPC, men, mốc, E. coli, Coliforms (thứ tự cột form) — KQTN VSTN26031611.01–.08
BM_TPC = ["< 10", "< 10", "3,1 × 10²", "4,5 × 10¹", "1,5 × 10²", "4,0 × 10¹", "6,0 × 10¹", "< 10"]


def feller(n, holes=380):
    s = 0.0
    for i in range(1, n + 1):
        s = round(s + 1 / (holes - i + 1), 6)
    return round(s * holes)


def m3(n):
    return "< 10" if n == 0 else str(feller(n) * 10)


def nfc(t):
    return re.sub(r"[\s ]+", " ", unicodedata.normalize("NFC", t)).strip()


def set_cell(cell, text, highlight=False):
    p = cell.paragraphs[0]
    if list(p._p.iter(qn("w:t"))):
        F.set_ptext(p._p, text)
    else:
        p.add_run(text)
    for extra in cell.paragraphs[1:]:
        for t in extra._p.iter(qn("w:t")):
            t.text = ""
    if highlight:
        F.hl(cell._tc)
    else:
        for h in list(cell._tc.iter(qn("w:highlight"))):
            h.getparent().remove(h)


def common(d, label_place="Địa điểm giám định"):
    for t in d.tables:
        for row in t.rows:
            lab = nfc(row.cells[0].text)
            last = row.cells[-1]
            if lab in ("Đơn vị yêu cầu giám định", "Đơn vị yêu cầu"):
                set_cell(last, NAME, highlight=True)
            elif lab == "Địa chỉ":
                set_cell(last, ADDR)
            elif lab in ("Địa điểm giám định", "Địa điểm thực hiện"):
                set_cell(last, PLACE)
            elif lab == "Thời gian giám định":
                set_cell(last, f"Từ ngày {DAY}")
            elif lab == "Người thực hiện":
                set_cell(last, "Toàn")
            elif "Giấy yêu cầu và nhận giám định số" in lab:
                cs = [c for i, c in enumerate(row.cells) if i == 0 or c._tc is not row.cells[i - 1]._tc]
                set_cell(cs[1], CODE)
                set_cell(cs[-1], "10/11/2026", highlight=True)
    for p in F.para_iter(d):
        t = nfc(F.ptext(p))
        m = re.match(r"(.*(?:theo yêu cầu của|chỉ định bởi đại diện|theo chỉ định của)) (.+?)(, cụ thể như sau:|\.)$", t)
        if m:
            F.set_ptext(p, f"{m.group(1)} {NAME}{m.group(3)}")


def header(d, cert):
    for p in F.para_iter(d):
        t = F.ptext(p)
        if re.search(r"Số: Q326D\d{6}", t):
            F.set_ptext(p, re.sub(r"Số: Q326D\d{6}.*$", f"Số: {cert}", t))


def swap(d, blips_files):
    """Thay ảnh theo thứ tự blip -> file."""
    import io
    from docx.image.image import Image as DImage
    from docx.opc.packuri import PackURI
    from docx.parts.image import ImagePart
    blips = list(d.element.body.iter(qn("a:blip")))
    if len(blips) != len(blips_files):
        print(f"[CẢNH BÁO] form có {len(blips)} ảnh, cần {len(blips_files)} — không thay ảnh")
        return
    for k, (blip, ph) in enumerate(zip(blips, blips_files)):
        data, (w, h) = F.photo_bytes(os.path.join(IN, "0. vi tri", ph))
        part = ImagePart(PackURI(f"/word/media/kq144275_{k}.jpeg"), "image/jpeg", data, DImage.from_blob(data))
        blip.set(qn("r:embed"), d.part.relate_to(
            part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"))
        node = blip
        while node is not None and node.tag not in (qn("wp:inline"), qn("wp:anchor")):
            node = node.getparent()
        ext = node.find(qn("wp:extent"))
        cx = int(ext.get("cx"))
        cy = int(cx * h / w)
        ext.set("cy", str(cy))
        for x in node.iter(qn("a:ext")):
            if x.get("cx") is not None:
                x.set("cx", str(cx))
                x.set("cy", str(cy))
        for sr in node.iter(qn("a:srcRect")):
            sr.attrib.clear()


def nsh(i):
    loc, clo, sure = NSH[i - 1]
    d = docx.Document(os.path.join(FORM, "3. TBKQ - 1 - 1 - nước sinh hoạt.docx"))
    common(d)
    header(d, f"{CODE}/{i}")
    for t in d.tables:
        h = nfc(t.rows[0].cells[0].text)
        if h == "Vị trí lấy mẫu" and len(t.rows) >= 2:
            set_cell(t.rows[1].cells[0], loc, highlight=True)
        if h == "STT":
            for row in t.rows[1:]:
                name = nfc(row.cells[1].text)
                res = row.cells[4]
                if name.startswith("Clo dư"):
                    set_cell(res, clo, highlight=not sure)
                elif name.startswith("Mùi"):
                    set_cell(res, "Không có mùi lạ")
                elif re.match(r"\d", nfc(row.cells[0].text)):
                    set_cell(res, DOT, highlight=True)
    swap(d, [f"NSH {i}.JPG"])
    out = os.path.join(IN, "TBKQ", f"TBKQ - viet - {i} - nuoc sinh hoat - {CODE}.docx")
    d.save(out)
    return out


def vi_sinh():
    d = docx.Document(os.path.join(FORM, "3. TBKQ - 2 - vskk + swab.docx"))
    common(d)
    header(d, f"{CODE}/5")
    locs = {f"KK{i+1}": k[0] for i, k in enumerate(KK)} | {f"BM{i+1}": b for i, b in enumerate(BM_LOC)}
    for t in d.tables:
        h = nfc(t.rows[0].cells[0].text)
        for row in t.rows[1:]:
            code = None
            for c in row.cells:
                if re.fullmatch(r"(KK|BM)\d", nfc(c.text)):
                    code = nfc(c.text)
                    break
            if not code:
                continue
            if h == "Vị trí lấy mẫu" and nfc(row.cells[0].text) != code:
                set_cell(row.cells[0], locs[code], highlight=code.startswith("KK"))
            elif nfc(row.cells[0].text) == code:          # bảng kết quả
                cs = [c for j, c in enumerate(row.cells) if j == 0 or c._tc is not row.cells[j - 1]._tc]
                if code.startswith("KK"):
                    _, tpc, men, moc = KK[int(code[2:]) - 1]
                    vals = [m3(tpc), m3(men), m3(moc)]
                else:
                    vals = [BM_TPC[int(code[2:]) - 1], "< 10", "< 10", "< 10", "< 10"]
                if len(cs) - 1 != len(vals):
                    print(f"[CẢNH BÁO] {code}: form {len(cs) - 1} ô, KQ {len(vals)} — kiểm ô gộp")
                for c, v in zip(cs[1:], vals):
                    set_cell(c, v)
    swap(d, ["KK1.JPG", "KK2.JPG", "KK3.JPG", "BM1.JPG", "BM2.JPG", "BM4.JPG", "BM6.JPG", "BM8.JPG",
             "tay nhan vien.JPG"])
    out = os.path.join(IN, "TBKQ", f"TBKQ - viet - 5 - vi sinh - {CODE}.docx")
    d.save(out)
    return out


def bckq_dates(d, kq_no=None, kq_day=DOT):
    for p in F.para_iter(d):
        t = nfc(F.ptext(p))
        if t.startswith("Ngày gửi mẫu"):
            F.set_ptext(p, f"Ngày gửi mẫu: {DAY}")
        elif t.startswith(("Ngày yêu cầu cấp KQTN", "Ngày nhận KQTN")):
            F.set_ptext(p, f"{t.split(':')[0]}: {kq_day}", highlight=kq_day == DOT)
            if kq_day != DOT:
                for h in list(p.iter(qn("w:highlight"))):
                    h.getparent().remove(h)
        elif t.startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            F.set_ptext(p, re.sub(r"\d\d/\d\d/\d{4}", "14/12/2026", F.ptext(p)))
            for h in list(p.iter(qn("w:highlight"))):
                h.getparent().remove(h)


def bckq_nsh():
    d = docx.Document(os.path.join(FORM, "2. BCKQ - 1.docx"))
    F.replace(d, "Q326D059705", CODE)
    common(d)
    for t in d.tables:
        for row in t.rows:
            if nfc(row.cells[0].text) == "Thời gian thực hiện":
                set_cell(row.cells[-1], f"Ngày {DAY} từ {T_START} đến {T_END}")
        h = nfc(t.rows[0].cells[0].text)
        for row in t.rows[1:]:
            c0 = nfc(row.cells[0].text)
            code = next((nfc(c.text) for c in row.cells if re.fullmatch(r"NSH\d", nfc(c.text))), None)
            if h == "Vị trí thực hiện" and code:
                set_cell(row.cells[0], NSH[int(code[3:]) - 1][0], highlight=True)
            elif h == "Kí hiệu mẫu" and code == c0:      # đo hiện trường: pH | Nhiệt độ | Clo | Mùi
                cs = [c for j, c in enumerate(row.cells) if j == 0 or c._tc is not row.cells[j - 1]._tc]
                _, clo, sure = NSH[int(code[3:]) - 1]
                if len(cs) == 5:
                    set_cell(cs[1], "-")
                    set_cell(cs[2], "-")
                    set_cell(cs[3], clo, highlight=not sure)
                    set_cell(cs[4], "Không có mùi lạ")
                else:
                    print(f"[CẢNH BÁO] BCKQ NSH {code}: {len(cs)} ô")
            elif h == "Kí hiệu mẫu" and c0 == "Thiết bị sử dụng":
                set_cell(row.cells[1], "-")              # anh Toàn không dùng máy pH: bỏ Mettler (Minh 14/12/2026)
            elif h == "Ký hiệu mẫu" and code == c0:      # Đánh giá: chờ KQTN
                cs = [c for j, c in enumerate(row.cells) if j == 0 or c._tc is not row.cells[j - 1]._tc]
                for c in cs[1:]:
                    set_cell(c, DOT, highlight=True)
    for p in F.para_iter(d):
        t = nfc(F.ptext(p))
        if t.startswith("- KQTN mẫu NSH1"):
            F.set_ptext(p, f"- KQTN mẫu NSH1 đến NSH4: xem tại phiếu KQTN số MTTN26023645 {DOT};", highlight=True)
        elif t.startswith("Phiếu KQTN số"):
            F.set_ptext(p, f"Phiếu KQTN số MTTN26023645 ngày {DOT}", highlight=True)
        elif t.startswith("Người báo cáo"):
            F.set_ptext(p, re.sub(r":.*$", ": Toàn", F.ptext(p)))
    bckq_dates(d)
    swap(d, ["NSH 1.JPG", "NSH 2.JPG", "NSH 3.JPG", "NSH 4.JPG"])
    out = os.path.join(IN, "ThucHien", f"BCKQ - 1 - nuoc sinh hoat - {CODE}.docx")
    d.save(out)
    return out


def bckq_vs():
    d = docx.Document(os.path.join(FORM, "2. BCKQ - 2.docx"))
    F.replace(d, "Q326D074420", CODE)
    common(d)
    locs = {f"KK{i+1}": k[0] for i, k in enumerate(KK)} | {f"BM{i+1}": b for i, b in enumerate(BM_LOC)}
    for t in d.tables:
        for row in t.rows:
            if nfc(row.cells[0].text) == "Thời gian thực hiện":
                set_cell(row.cells[-1], f"Bắt đầu từ {T_START} đến {T_END} ngày {DAY}")
        if nfc(t.rows[0].cells[0].text) == "Vị trí lấy mẫu":
            for row in t.rows[1:]:
                code = next((nfc(c.text) for c in row.cells if re.fullmatch(r"(KK|BM)\d", nfc(c.text))), None)
                if code and nfc(row.cells[0].text) != code and "  " not in row.cells[0].text:
                    set_cell(row.cells[0], locs[code], highlight=code.startswith("KK"))
    for p in F.para_iter(d):
        t = nfc(F.ptext(p))
        if t.startswith("Xem tại phiếu KQTN số VSTN26016459"):
            F.set_ptext(p, "Xem tại phiếu KQTN số VSTN26031610.01 đến VSTN26031610.04")
        elif t.startswith("Xem tại phiếu KQTN số VSTN26016462"):
            F.set_ptext(p, "Xem tại phiếu KQTN số VSTN26031611.01 đến VSTN26031611.09")
        elif t == "ngày 12/07/2026":
            F.set_ptext(p, f"ngày {KQ_DAY}")
        elif t.startswith("Xem tại phiếu Tính toán KQ vi sinh không khí"):
            F.set_ptext(p, f"Xem tại phiếu Tính toán KQ vi sinh không khí số {CODE}/5 ngày 14/12/2026")
        elif t.startswith("a. Phiếu KQTN số"):
            F.set_ptext(p, f"a. Phiếu KQTN số VSTN26031611.01 đến VSTN26031611.09 ngày {KQ_DAY}")
        elif t.startswith("b. Phiếu KQTN số"):
            F.set_ptext(p, f"b. Phiếu KQTN số VSTN26031610.01 đến VSTN26031610.04 ngày {KQ_DAY}")
        elif t.startswith("VSBM1"):
            F.set_ptext(p, "VSBM1 đến VSBM8")
        else:
            continue
        for h in list(p.iter(qn("w:highlight"))):
            h.getparent().remove(h)
    for t in d.tables:                                   # ô "Blank" tô vàng của form
        for row in t.rows:
            for c in row.cells:
                if nfc(c.text) == "Blank":
                    for h in list(c._tc.iter(qn("w:highlight"))):
                        h.getparent().remove(h)
    bckq_dates(d, kq_day=KQ_DAY)
    for p in F.para_iter(d):
        if nfc(F.ptext(p)).startswith("Người báo cáo"):
            F.set_ptext(p, re.sub(r":.*$", ": Toàn", F.ptext(p)))
    swap(d, ["KK1.JPG", "KK2.JPG", "KK3.JPG", "BM1.JPG", "BM2.JPG", "BM4.JPG", "BM6.JPG", "BM8.JPG",
             "tay nhan vien.JPG"])
    out = os.path.join(IN, "ThucHien", f"BCKQ - 2 - vi sinh - {CODE}.docx")
    d.save(out)
    return out


def tinh_toan():
    import openpyxl
    from openpyxl.styles import PatternFill
    wb = openpyxl.load_workbook(os.path.join(FORM, "1. Tinh Toan VSKK.xlsx"))
    ws = wb.active
    ws["A1"] = f"Số: {CODE}/5"
    import datetime
    ws["Q1"] = datetime.datetime(2026, 12, 14)
    ws["D3"], ws["D4"] = 100, 1
    rows = [("KK1", 10, 2, 9), ("KK2", 62, 4, 3), ("KK3", 4, "< 1", 7)]
    for r in range(8, 17):
        for col in "ABCDEFGH":
            ws[f"{col}{r}"] = None
    for k, (code, a, b, c) in enumerate(rows):
        r = 8 + k
        ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = code, a, b, c
        for col in "EFGH":
            ws[f"{col}{r}"] = "-"
    ws["A11"] = "Blank"
    for col in "BCD":
        ws[f"{col}11"] = "< 1"
    for col in "EFGH":
        ws[f"{col}11"] = "-"
    # VSKK chỉ đo TPC, men, mốc: ẩn cột chỉ tiêu không đo (E:H, L:O, S:V) và dòng trống 12–16 của form
    for col in "EFGHLMNOSTUV":
        ws.column_dimensions[col].hidden = True
    for r in range(12, 17):
        ws.row_dimensions[r].hidden = True
    out = os.path.join(IN, "ThucHien", f"{CODE} - 5 - TinhToanViSinhKhongKhi.xlsx")
    wb.save(out)
    return out


if __name__ == "__main__":
    outs = [nsh(i) for i in range(1, 5)] + [vi_sinh(), bckq_nsh(), bckq_vs()]
    xl = tinh_toan()
    for f in outs + [xl]:
        print("[OK]", f)
    if "--pdf" in sys.argv:
        from Core.Exporters.pdf_exporter import PDFExporter
        from Core.Models import ClientInfo, Dossier, PersonnelInfo
        dd = Dossier(code=CODE, cert_date="14/12/2026", sample_date=DAY, reg_date="10/11/2026",
                     dossier_type="cleanroom", client=ClientInfo(name_vn=NAME),
                     personnel=PersonnelInfo(executor="Toàn"), input_dir=IN, output_dir="", network_dir="")
        ex = PDFExporter(dd)
        ex.export_files(outs)
        ex.export_excel_files([xl])
