"""Q326D150271 — Công ty TNHH Sing Industrial Gas Vietnam — giám định 3 chai khí (CH4, Mix 111, Mix 24).

Nguồn (Z: 2026\\Q326D150271 - SIG - khi tron, chép về Input\\150271):
  - PYC-Q326D150271.N2.1.pdf
  - Form GĐV: Q326D150271 - TBKQ\\150271 - TBKQ - <1|2|3> - <vn|en>.docx (08/12/2026, số kết quả trong form là số chép mẫu)
  - BCKQ GĐV: Q326D150271 - thuc hien\\150271 - BCKQTĐ.docx (đã điền sẵn ngày, số phiếu)
  - KQTN DKTN26006996 .01 (CH4), .02 (Mix 111), .03 (Mix 24) — Edoc Z 10/12/2026 13:08, chưa ký số (sigflags = -1)

Quyết định của người dùng (10/12/2026):
  1. /1 "Hàm lượng tạp chất khác": KQTN .01 chưa có -> tạm đợi PTN bổ sung: ô kết quả ……… tô vàng, ghi trong review.
  2. /3 Mix 24: H2 2,60 %, N2 0,02 % (tổng 2,62 %) -> tạm điền theo KQTN và tô vàng, ghi trong review.
  3. GĐV ký: giữ Nguyễn Khánh Toàn (theo form).
  4. Phương pháp: giữ theo form (form ghi N2, CH4 ASTM D1945; KQTN .02/.03 ghi D1946-24).
  5. EN /2 "Requested parameter": "đúng theo form là được" -> theo form VN /2 ("Hàm lượng hydro, metan, nitơ").
  6. BCKQ: giữ theo GĐV (kể cả "Phiếu KQTN số DKTN26006996 ngày 24/12/2026").

Bản ký (11/12/2026, Edoc Z "4. edoc", ký 10/12/2026, thử 01/12 – 10/12/2026):
  - .01 vẫn chỉ có metan 99,45 — chưa có "tạp chất khác" -> giữ ……… vàng.
  - .02 H2 50,43, N2 24,80, CH4 24,76; .03 H2 2,60, N2 0,02 — không đổi so với bản chưa ký -> /3 bỏ vàng.
  - Chưa chạy: GĐV đang mở form trên Z (~$ 11/12 08:48 BCKQTĐ, 08:57 TBKQ /2), form /1 sửa 08:56–08:57.

Người dùng 14/12/2026 (Minh): đổi người ký lãnh đạo "KT. GIÁM ĐỐC / PHÓ GIÁM ĐỐC / Lê Đăng Huyền" -> "GIÁM ĐỐC /
  Trần Quốc Dũng" (EN DIRECTOR / Tran Quoc Dung); đổi tên form trên Z theo quy ước "TBKQ - viet|en - <n> - khi tron -
  Q326D150271.docx", PDF "Q326D150271.0n[-EN].pdf"; xóa nhãn "Ngày:" in sẵn (nền cũ) — xuất lại bằng nền BM201.06.
Người dùng 15/12/2026 (Minh): anh Huyền ký bình thường lại -> người ký lãnh đạo trả về "KT. GIÁM ĐỐC / PHÓ GIÁM ĐỐC /
  Lê Đăng Huyền" (EN FOR DIRECTOR / VICE DIRECTOR / Le Dang Huyen); giữ tên file đã đổi 14/12, GĐV giữ nguyên.

Suy luận của AI:
  - KQTN chưa ký -> ô ngày KQTN / ngày nhận KQTN ở BCKQ tô vàng (giữ chữ GĐV).

Chạy: python fill_150271.py [--pdf]
"""
import argparse
import os
import shutil
import sys

import docx
from docx.enum.text import WD_COLOR_INDEX

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)
CODE = "Q326D150271"
IN = os.path.join(ROOT, "Input", "150271")
SRC_TB = os.path.join(IN, "Q326D150271 - TBKQ")
SRC_TH = os.path.join(IN, "Q326D150271 - thuc hien")
OUT_TB = os.path.join(IN, "TBKQ")
OUT_TH = os.path.join(IN, "ThucHien")
PENDING = "………"

# n -> {tên chỉ tiêu VN (chữ trong form, viết thường để dò): (kết quả VN, tô vàng)}
RESULTS = {
    1: {"metan": ("99,45", False), "tạp chất": (PENDING, True)},
    2: {"nitơ": ("24,80", False), "metan": ("24,76", False), "hydro": ("50,43", False)},
    3: {"nitơ": ("0,02", False), "hydro": ("2,60", False)},   # bản ký 10/12/2026 giữ số -> bỏ vàng (11/12)
}
EN_KEYS = {"metan": "methane", "tạp chất": "impurit", "nitơ": "nitrogen", "hydro": "hydrogen"}


def set_cell(cell, text, yellow):
    p = cell.paragraphs[0]
    for extra in cell.paragraphs[1:]:
        extra._element.getparent().remove(extra._element)
    runs = p.runs
    if not runs:
        r = p.add_run(text)
    else:
        r = runs[0]
        r.text = text
        for o in runs[1:]:
            o._element.getparent().remove(o._element)
    r.font.highlight_color = WD_COLOR_INDEX.YELLOW if yellow else None
    r.font.bold = False


def fill_tbkq(n, lang):
    src = os.path.join(SRC_TB, f"TBKQ - {'viet' if lang == 'vn' else 'en'} - {n} - khi tron - {CODE}.docx")
    if not os.path.isfile(src):   # tên form GĐV trước khi đổi tên 14/12/2026
        src = os.path.join(SRC_TB, f"150271 - TBKQ - {n} - {lang}.docx")
    d = docx.Document(src)
    res_tbl = None
    for t in d.tables:
        head = t.rows[0].cells[0].text.lower()
        if head.startswith("chỉ tiêu") or head.startswith("parameter"):
            res_tbl = t
    assert res_tbl is not None, src
    done = set()
    for row in res_tbl.rows[1:]:
        name = row.cells[0].text.lower()
        for key, (val, yel) in RESULTS[n].items():
            k = key if lang == "vn" else EN_KEYS[key]
            if k in name:
                v = val if lang == "vn" else val.replace(",", ".")
                set_cell(row.cells[-1], v, yel)
                done.add(key)
    missing = set(RESULTS[n]) - done
    assert not missing, f"{src}: không thấy dòng {missing}"
    if n == 2 and lang == "en":
        for t in d.tables:
            for row in t.rows:
                if row.cells[0].text.strip().startswith("Requested parameter"):
                    set_cell(row.cells[-1], "Hydrogen, methane, nitrogen contents", False)
    # Header: số chứng thư form GĐV tách nhiều run ("Q326D150271/" + "2") -> PDF đọc ra mã trần, tên Odoo sai;
    # gộp từ run chứa mã tới cuối đoạn vào một run. EN thêm /E (AGENTS mục 2; form GĐV ghi "No: Q326D150271/n").
    sub = f"{CODE}/{n}"
    for s in d.sections:
        for part in (s.header, s.first_page_header, s.even_page_header):
            paras = part.paragraphs + [p for t in part.tables for r in t.rows for c in r.cells for p in c.paragraphs]
            for p in paras:
                if sub not in p.text:
                    continue
                runs = p.runs
                k = next(i for i, r in enumerate(runs) if CODE in r.text or "Q326" in r.text)
                tail = "".join(r.text for r in runs[k:])
                if lang == "en" and sub + "/E" not in tail:
                    tail = tail.replace(sub, sub + "/E")
                runs[k].text = tail
                for r in runs[k + 1:]:
                    r._element.getparent().remove(r._element)
    # Ảnh hiện trường tối đa 8 cm (AGENTS mục 3, chặn chép Z); giữ tỉ lệ và vùng crop GĐV chọn
    from docx.shared import Cm
    for sh in d.inline_shapes:
        if sh.width > Cm(8):
            sh.height = int(sh.height * Cm(8) / sh.width)
            sh.width = Cm(8)
    out = os.path.join(OUT_TB, f"TBKQ - {'viet' if lang == 'vn' else 'en'} - {n} - khi tron - {CODE}.docx")
    d.save(out)
    # Người ký lãnh đạo: KT. GIÁM ĐỐC / PHÓ GIÁM ĐỐC / Lê Đăng Huyền như form gốc (Minh 15/12/2026: anh Huyền ký
    # bình thường lại — thay quyết định 14/12 đổi sang Trần Quốc Dũng). Form nguồn còn Dũng thì trả lại theo
    # tra_nguoi_ky_1512.py (khôi phục cả cách chia run của form).
    import tra_nguoi_ky_1512 as K
    K.edit(out)
    return out


def fill_bckq():
    src = os.path.join(SRC_TH, "150271 - BCKQTĐ.docx")
    d = docx.Document(src)
    for p in d.paragraphs:
        t = p.text
        if "Phiếu KQTN số DKTN26006996 ngày" in t or t.startswith("Ngày nhận KQTN"):
            for r in p.runs:
                if any(ch.isdigit() for ch in r.text) and "/" in r.text:
                    r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    out = os.path.join(OUT_TH, f"BCKQ - khi tron - {CODE}.docx")
    d.save(out)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()
    os.makedirs(OUT_TB, exist_ok=True)
    os.makedirs(OUT_TH, exist_ok=True)
    docs = [fill_tbkq(n, lg) for n in (1, 2, 3) for lg in ("vn", "en")] + [fill_bckq()]
    for p in docs:
        print("[OK]", os.path.relpath(p, ROOT))
    if a.pdf:
        from Core import Dossier, ClientInfo
        from Core.Exporters.pdf_exporter import PDFExporter
        dz = Dossier(code=CODE, cert_date="", sample_date="01/12/2026", dossier_type="compressed_air",
                     client=ClientInfo(name_vn="Công ty TNHH Sing Industrial Gas Vietnam"),
                     input_dir=IN, output_dir="", network_dir="")
        PDFExporter(dz).export_files(docs)


if __name__ == "__main__":
    main()
