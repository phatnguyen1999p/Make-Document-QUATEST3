r"""Q326D156048 — Công ty TNHH Nihon Canpack (Việt Nam) — vi sinh không khí (8 mẫu KK1–KK8).

Nguồn
- Form GĐV (anh Hoàng Minh) ở gốc thư mục hồ sơ trên Z, 14/12/2026: `3. TBKQ - vn.docx`, `3. TBKQ - en.docx`,
  `2. BCKQTĐ.docx` (form chép từ hồ sơ 098698 Iguacu / 074420 DNP — còn thông tin hồ sơ cũ).
- `0. BBLM.pdf` (scan, 1 trang): ngày 14/12/2026, 08h15 – 10h30, PYC Q326D156048 ngày 03/12/2026,
  Công ty TNHH Nihon Canpack (Việt Nam), Lô F-5-CN, khu công nghiệp Mỹ Phước 2, phường Bến Cát, TP HCM;
  8 mẫu: Phòng chia mẻ (1), Phòng trộn (2, 3), Phòng thanh trùng (4), Phòng rót (5, 6), Phòng thí nghiệm (7, 8);
  người thực hiện Hoàng Minh.
- `0. vi tri\KK1..KK8.jpg` — ảnh vị trí do GĐV đặt tên.
- YCTN `PYC-Q326D156048.N2.1.pdf` (N2NV26006151, ROD Main VSTN26033320, dự kiến trả 24/12/2026). Chưa có KQTN.
- Tên EN khách hàng, địa điểm: theo hồ sơ cùng khách Q326D019511 (swab) — chưa đối chiếu MST.

Quyết định của người dùng (14/12/2026, GĐV anh Hoàng Minh, nguyên văn)
- "Cho Claude chạy cập nhật thông tin khách hàng, thời gian thực hiện, số hồ sơ và kết quả, các form mẫu đã cập
  nhật sẵn các chỉ tiêu, thông tin thiết bị nên không để Claude làm phần này tránh làm lệch bảng biểu, format.
  Giữ nguyên kí hiệu mẫu."  → CHỈ thay 4 nhóm; không đổi chỉ tiêu, phương pháp, thiết bị, bảng, định dạng, ký hiệu.

Suy luận của AI (cần người dùng xác nhận)
- Kết quả chưa có KQTN → mọi ô kết quả `………` tô vàng (form còn `< 10` của hồ sơ cũ ở KK1, KK2).
- Cột "Vị trí lấy mẫu": form đã gộp sẵn ô đúng nhóm BBLM (KK1 / KK2-3 / KK4 / KK5-6 / KK7-8) nhưng chỉ ô đầu
  có chữ hồ sơ cũ "Khu vực bàn làm việc" → ghi tên phòng theo BBLM (EN do AI dịch), TÔ VÀNG để GĐV soát.
- Ảnh: thay 8 ảnh của hồ sơ cũ bằng KK1..KK8 theo thứ tự (giữ khung, rộng ảnh).
- GĐV ký ở form: Nguyễn Khánh Toàn (hồ sơ cũ) — người thực hiện Minh → theo AGENTS là Nguyễn Xuân Nam; KHÔNG đổi
  (ngoài 4 nhóm), hỏi GĐV.
- BCKQ: người thực hiện "Tuấn" (hồ sơ cũ) → "Minh" theo BBLM.

Chạy: python fill_156048.py   (đọc Input\\156048\\_form_gdv, ghi TBKQ\\, ThucHien\\)
"""
import copy
import io
import os
import re
import unicodedata
import sys

import docx
from docx.oxml.ns import qn
from docx.shared import Emu
from PIL import Image, ImageOps

HERE = os.path.dirname(os.path.abspath(__file__))
IN = os.path.join(HERE, "Input", "156048")
FORM = os.path.join(IN, "_form_gdv")
CODE = "Q326D156048"
DOT = "………"
LOC_VN = "Khu vực lấy mẫu theo chỉ định của Công ty TNHH Nihon Canpack (Việt Nam)."
ADDR_VN = "Lô F-5-CN, khu công nghiệp Mỹ Phước 2, phường Bến Cát, Thành phố Hồ Chí Minh"
NAME_EN = "Nihon Canpack (Vietnam) Company Limited"
ADDR_EN = "Lot F-5-CN, My Phuoc 2 industrial park, Ben Cat ward, Ho Chi Minh City"


def para_iter(doc):
    body = [doc.element.body]
    for s in doc.sections:
        for part in (s.header, s.first_page_header, s.even_page_header, s.footer):
            try:
                body.append(part._element)
            except Exception:
                pass
    out = []
    for root in body:
        for p in root.iter(qn("w:p")):
            if not any(p is q for q in out):
                out.append(p)
    yield from out


def ptext(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def set_ptext(p, new, highlight=False):
    """Ghi chữ vào run chữ đầu tiên, xóa chữ các run sau (giữ định dạng run đầu)."""
    ts = list(p.iter(qn("w:t")))
    if not ts:
        return
    ts[0].text = new
    ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for t in ts[1:]:
        t.text = ""
    if highlight:
        hl(p)


def hl(el):
    for r in el.iter(qn("w:r")):
        if not list(r.iter(qn("w:t"))):
            continue
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            rpr = r.makeelement(qn("w:rPr"), {})
            r.insert(0, rpr)
        h = rpr.find(qn("w:highlight"))
        if h is None:
            h = rpr.makeelement(qn("w:highlight"), {})
            rpr.append(h)
        h.set(qn("w:val"), "yellow")


def replace(doc, old, new, highlight=False, exact=False):
    """Thay chuỗi; ưu tiên trong một run, không thì gộp cả đoạn. Trả số chỗ đã thay."""
    n = 0
    for p in para_iter(doc):
        txt = ptext(p)
        if (txt.strip() == old) if exact else (old in txt):
            done = False
            if not exact:
                for t in p.iter(qn("w:t")):
                    if t.text and old in t.text:
                        t.text = t.text.replace(old, new)
                        done = True
            if not done:
                set_ptext(p, txt.replace(old, new) if not exact else new)
            if highlight:
                hl(p)
            n += 1
    return n


def must(n, what):
    if not n:
        print(f"[CẢNH BÁO] không thấy: {what}")


def result_table(doc, key):
    for t in doc.tables:
        if key in t.rows[0].cells[0].text + "".join(c.text for c in t.rows[0].cells):
            return t
    return None


def fill_results(doc, key):
    """Ô kết quả KK1..KK8 (3 cột) → ……… tô vàng."""
    t = result_table(doc, key)
    if t is None:
        print("[CẢNH BÁO] không thấy bảng kết quả")
        return
    for row in t.rows:
        first = row.cells[0].text.strip()
        if re.fullmatch(r"KK\d", first):
            done = set()
            for c in row.cells[1:]:
                if id(c._tc) in done:
                    continue
                done.add(id(c._tc))
                p = c.paragraphs[0]
                if not list(p._p.iter(qn("w:t"))):
                    r = p.add_run(DOT)
                    src = row.cells[0].paragraphs[0].runs
                    if src and src[0]._r.find(qn("w:rPr")) is not None:
                        r._r.insert(0, copy.deepcopy(src[0]._r.find(qn("w:rPr"))))
                        for b in r._r.iter(qn("w:b")):
                            b.getparent().remove(b)
                else:
                    set_ptext(p._p, DOT)
                hl(p._p)


ROOMS_VN = {"KK1": "Phòng chia mẻ", "KK2": "Phòng trộn", "KK4": "Phòng thanh trùng",
            "KK5": "Phòng rót", "KK7": "Phòng thí nghiệm"}
ROOMS_EN = {"KK1": "Batching room", "KK2": "Mixing room", "KK4": "Pasteurization room",
            "KK5": "Filling room", "KK7": "Laboratory room"}


def highlight_location(doc, label, rooms):
    """Cột vị trí: form đã gộp sẵn ô theo nhóm BBLM → ghi tên phòng (BBLM) vào ô đầu mỗi nhóm, tô vàng."""
    for t in doc.tables:
        if t.rows[0].cells[0].text.strip() != label or len(t.rows) < 3:
            continue
        n = 0
        for row in t.rows[1:]:
            tcs = row._tr.findall(qn("w:tc"))
            code = None
            for tc in tcs:
                txt = "".join(x.text or "" for x in tc.iter(qn("w:t"))).strip()
                if re.fullmatch(r"KK\d", txt):
                    code = txt
            tc0 = tcs[0]
            vm = tc0.find(qn("w:tcPr") + "/" + qn("w:vMerge"))
            if vm is not None and vm.get(qn("w:val")) != "restart":
                continue
            if code in rooms:
                p = tc0.find(qn("w:p"))
                ts = list(p.iter(qn("w:t")))
                if ts:
                    set_ptext(p, rooms[code])
                else:
                    from docx.text.paragraph import Paragraph
                    Paragraph(p, None).add_run(rooms[code])
                hl(tc0)
                n += 1
        if n != len(rooms):
            print(f"[CẢNH BÁO] vị trí: điền {n}/{len(rooms)} nhóm")
        return
    print("[CẢNH BÁO] không thấy bảng vị trí")


def photo_bytes(path, max_px=1200):
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    if im.height > im.width:
        im = im.rotate(90, expand=True)
    im.thumbnail((max_px, max_px))
    b = io.BytesIO()
    im.save(b, "JPEG", quality=85)
    return b.getvalue(), im.size


def swap_photos(doc):
    blips = list(doc.element.body.iter(qn("a:blip")))
    photos = [os.path.join(IN, "0. vi tri", f"KK{i}.jpg") for i in range(1, 9)]
    if len(blips) != 8:
        print(f"[CẢNH BÁO] form có {len(blips)} ảnh, không thay")
        return
    for blip, ph in zip(blips, photos):
        data, (w, h) = photo_bytes(ph)
        from docx.image.image import Image as DImage
        from docx.opc.packuri import PackURI
        from docx.parts.image import ImagePart
        img = DImage.from_blob(data)
        n = len([p for p in doc.part.package.iter_parts() if "/media/" in str(p.partname)]) + 1
        part = ImagePart(PackURI(f"/word/media/kk156048_{n}.jpeg"), "image/jpeg", data, img)
        rid = doc.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        blip.set(qn("r:embed"), rid)
        # giữ rộng khung, tính lại cao theo tỉ lệ ảnh; bỏ crop
        inline = blip
        while inline is not None and inline.tag not in (qn("wp:inline"), qn("wp:anchor")):
            inline = inline.getparent()
        if inline is None:
            continue
        ext = inline.find(qn("wp:extent"))
        cx = int(ext.get("cx"))
        cy = int(cx * h / w)
        ext.set("cy", str(cy))
        for x in inline.iter(qn("a:ext")):
            if x.get("cx") is not None:
                x.set("cx", str(cx))
                x.set("cy", str(cy))
        for sr in inline.iter(qn("a:srcRect")):
            sr.attrib.clear()


def fill_vn():
    d = docx.Document(os.path.join(FORM, "3. TBKQ - vn.docx"))
    must(replace(d, "Công Ty TNHH Iguacu Việt Nam", "Công ty TNHH Nihon Canpack (Việt Nam)", exact=True), "tên KH")
    must(replace(d, "Đường D1, lô J7, khu công nghiệp chuyên sâu Phú Mỹ 3, phường Tân Phước, Thành phố Hồ Chí Minh",
                 ADDR_VN, exact=True), "địa chỉ")
    must(replace(d, "Q326D098698", CODE), "số hồ sơ")
    must(replace(d, "11/08/2026", "03/12/2026"), "ngày PYC")
    must(replace(d, "Từ 18/08/2026", "Từ ngày 14/12/2026", exact=True), "thời gian")
    must(replace(d, "Nhà máy IGC Việt Nam, đường D1, lô J7, khu công nghiệp chuyên sâu Phú Mỹ 3, phường Tân Phước, Thành phố Hồ Chí minh",
                 "Nhà máy của Công ty TNHH Nihon Canpack (Việt Nam), " + ADDR_VN, exact=True), "địa điểm")
    n = 0
    for p in para_iter(d):
        if ptext(p).strip().startswith("Khu vực lấy mẫu theo chỉ định của"):
            set_ptext(p, LOC_VN)
            n += 1
    must(n, "câu chỉ định")
    highlight_location(d, "Vị trí lấy mẫu", ROOMS_VN)
    fill_results(d, "Số khuẩn lạc")
    swap_photos(d)
    out = os.path.join(IN, "TBKQ", f"TBKQ - viet - vi sinh khong khi - {CODE}.docx")
    d.save(out)
    return out


def fill_en():
    d = docx.Document(os.path.join(FORM, "3. TBKQ - en.docx"))
    must(replace(d, "Iguacu Vietnam Company Limited", NAME_EN, exact=True), "client")
    must(replace(d, "D1 street, lot J7, Phu My 3 specialized industrial park, Tan Phuoc ward, Ho Chi Minh city",
                 ADDR_EN, exact=True), "address")
    n = 0
    for p in para_iter(d):
        t = ptext(p)
        if "98698/E" in t:
            set_ptext(p, re.sub(r"Q326D0?98698/E.*$", f"{CODE}/E", t))
            n += 1
    must(n, "header EN")
    must(replace(d, "Q326D098698", CODE), "số hồ sơ")
    must(replace(d, "11/08/2026", "03/12/2026"), "ngày PYC")
    must(replace(d, "From 18/08/2026", "From 14/12/2026", exact=True), "thời gian")
    n = 0
    for p in para_iter(d):
        t = ptext(p).strip()
        if t.startswith("IGC Vietnam factory"):
            set_ptext(p, f"Factory of {NAME_EN}, {ADDR_EN}")
            n += 1
        elif t.startswith("Sampling location was indicated by"):
            set_ptext(p, f"Sampling location was indicated by {NAME_EN}.")
            n += 1
    must(n == 2, "địa điểm / indicated EN")
    highlight_location(d, "Sampling location", ROOMS_EN)
    fill_results(d, "Colony-forming")
    swap_photos(d)
    out = os.path.join(IN, "TBKQ", f"TBKQ - en - vi sinh khong khi - {CODE}.docx")
    d.save(out)
    return out


def fill_bckq():
    d = docx.Document(os.path.join(FORM, "2. BCKQTĐ.docx"))
    must(replace(d, "Q326D074420", CODE), "số")
    must(replace(d, "Công ty TNHH DNP Việt Nam", "Công ty TNHH Nihon Canpack (Việt Nam)"), "tên KH")
    must(replace(d, "Lô B-3A4-CN, khu công nghiệp Mỹ Phước 3, phường Thới Hòa, Thành phố Hồ Chí Minh", ADDR_VN), "địa chỉ")
    for t in d.tables:
        for row in t.rows:
            if row.cells[0].text.strip() == "Địa điểm thực hiện":
                set_ptext(row.cells[-1].paragraphs[0]._p,
                          "Nhà máy của Công ty TNHH Nihon Canpack (Việt Nam), " + ADDR_VN)
    must(replace(d, "Bắt đầu từ 09:30 đến 11:30 ngày 06/07/2026", "Bắt đầu từ 08:15 đến 10:30 ngày 14/12/2026",
                 exact=True), "thời gian")
    must(replace(d, "Tuấn", "Minh", exact=True), "người thực hiện")
    for p in para_iter(d):
        t = ptext(p)
        if t.strip().startswith("Xem tại phiếu KQTN số"):
            set_ptext(p, f"Xem tại phiếu KQTN số {DOT}", highlight=True)
        elif t.strip() == "ngày 12/07/2026":
            set_ptext(p, f"ngày {DOT}", highlight=True)
        elif t.strip().startswith("Xem tại phiếu Tính toán KQ vi sinh không khí"):
            set_ptext(p, f"Xem tại phiếu Tính toán KQ vi sinh không khí số {CODE} ngày {DOT}", highlight=True)
        elif t.strip().startswith("Phiếu KQTN số"):
            set_ptext(p, f"Phiếu KQTN số {DOT} ngày {DOT}", highlight=True)
        elif t.strip().startswith("Ngày gửi mẫu"):
            set_ptext(p, re.sub(r"\d\d/\d\d/\d{4}", "14/12/2026", t))
        elif t.strip().startswith(("Ngày yêu cầu cấp KQTN", "Ngày nhận KQTN")):
            set_ptext(p, re.sub(r"\d\d/\d\d/\d{4}", DOT, t), highlight=True)
        elif re.sub(r"[\s\u00a0]+", " ", unicodedata.normalize("NFC", t)).strip().startswith(("Ngày kết thúc hồ sơ thực tế", "Ngày báo cáo")):
            set_ptext(p, re.sub(r"\d\d/\d\d/\d{4}", "14/12/2026", t))
            for h in list(p.iter(qn("w:highlight"))):
                h.getparent().remove(h)
    highlight_location(d, "Vị trí lấy mẫu", ROOMS_VN)
    swap_photos(d)
    out = os.path.join(IN, "ThucHien", f"BCKQ - 1 - vi sinh khong khi - {CODE}.docx")
    d.save(out)
    return out


if __name__ == "__main__":
    outs = [fill_vn(), fill_en(), fill_bckq()]
    for f in outs:
        print("[OK]", f)
    if "--pdf" in sys.argv:
        sys.path.insert(0, HERE)
        from Core.Exporters.pdf_exporter import PDFExporter
        from Core.Models import ClientInfo, Dossier, PersonnelInfo
        d = Dossier(code=CODE, cert_date="14/12/2026", sample_date="14/12/2026", reg_date="03/12/2026",
                    dossier_type="cleanroom", client=ClientInfo(name_vn="Công ty TNHH Nihon Canpack (Việt Nam)"),
                    personnel=PersonnelInfo(executor="Minh"), input_dir=IN, output_dir="", network_dir="")
        PDFExporter(d).export_files(outs)
