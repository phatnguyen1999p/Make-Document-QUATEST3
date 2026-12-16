"""
QA & Final Verification Tool for QUATEST 3 (Room N2).
Replaces final-check.ps1, test-open.ps1, and rename-done.ps1.
Checks:
- Leftover old strings (-Old), foreign Q3xx codes, malformed 7-digit codes (Bẫy 5)
- NFC-normalized Vietnamese search across document.xml + all header*.xml + footer*.xml (Bẫy 3, 10, 36)
- Remaining TAG {{ }} / {% %} from tagged templates (Core/Templates/TAGS.md)
- Remaining '………' / '...' placeholders and <w:highlight> yellow highlights (Bẫy 23, 52, 56)
- Duplicate wp:docPr IDs (Bẫy 34) & missing [Content_Types].xml image extensions (Bẫy 6)
- Leftover Word comments (Bẫy 50)
- Accreditation sentence (ISO 17020 - VIAS 004) in the note table under every TBKQ result-data table
- keepNext / keepLines / cantSplit on 'Đánh giá:' / 'Assessment:' blocks (QUY-TAC Phần 5)
- Word COM test-open + page count verification (Bẫy 11, 24, 27, 36)
- Khoảng trắng mỗi trang PDF TBKQ/BCKQ < 20 % vùng in — [Page Blank] / [Page Gap] (AGENTS mục 3, 4)
"""
import json
import os
import re
import sys
import time
import zipfile
import argparse
import unicodedata
from lxml import etree

sys.stdout.reconfigure(encoding="utf-8")

WORKSPACE = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

# Cau cong nhan bat buoc trong bang 'Ghi chú:' / 'Note:' duoi moi bang ket qua TBKQ (nguoi dung chot 30/10/2026)
ACCREDIT_VN = "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004"
ACCREDIT_EN = "The performance field is accredited to ISO 17020 - VIAS 004"


# Ảnh hiện trường rộng tối đa 8 cm, kể cả khi chỉ có 1 ảnh (AGENTS mục 3, người dùng chốt 01/12/2026);
# QA báo lỗi để dựng lại (người dùng 05/12/2026: "hình ảnh size ngang >8cm thì làm lại").
PHOTO_MAX_CM = 8.0
_PHOTO_EXT = (".jpg", ".jpeg", ".jfif", ".heic", ".webp")
# sơ đồ / layout / mặt bằng (không áp giới hạn 8 cm — khung 6,5 – 16 cm)
_LAYOUT_RE = re.compile(r"layout|s[oơ]\s*[_ -]?\s*[đd][oồ]|diagram|_diagrams|sash|m[aặ]t\s*[_ -]?\s*b[aằ]ng|plan|"
                        r"inflow_duct|logo", re.IGNORECASE)
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"


def photos_too_wide(zf, root, max_cm: float = PHOTO_MAX_CM):
    """Ảnh chụp (JPEG — ảnh hiện trường) trong document.xml rộng > max_cm.

    Nhận ảnh chụp theo đuôi file ảnh trong gói (`word/media/*.jpg|jpeg…`, python-docx giữ đuôi gốc) hoặc tên
    ảnh gốc ghi ở `pic:cNvPr`; bỏ qua sơ đồ / layout / mặt bằng (PNG, hoặc tên có `layout`, `so_do`, `sơ đồ`,
    `mặt bằng`, `diagram`…). Trả về [(tên, cm)]."""
    try:
        rels_root = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
        rels = {r.get("Id"): r.get("Target", "") for r in rels_root}
    except KeyError:
        rels = {}
    out = []
    for drw in root.iter(f"{{{W_NS}}}drawing"):
        ext = drw.find(f".//{{{WP_NS}}}extent")
        blip = drw.find(f".//{{{A_NS}}}blip")
        if ext is None or blip is None:
            continue
        target = rels.get(blip.get(f"{{{_R_NS}}}embed"), "")
        cnv = drw.find(f".//{{{_PIC_NS}}}cNvPr")
        doc_pr = drw.find(f".//{{{WP_NS}}}docPr")
        names = " ".join(x for x in ((cnv.get("name", "") + " " + cnv.get("descr", "")) if cnv is not None else "",
                                     (doc_pr.get("descr", "") if doc_pr is not None else ""), target) if x)
        low = names.lower()
        is_photo = target.lower().endswith(_PHOTO_EXT) or any(e in low for e in _PHOTO_EXT)
        if not is_photo or _LAYOUT_RE.search(low):
            continue
        cm = int(ext.get("cx", 0)) / 360000.0
        if cm > max_cm + 0.01:
            nm = (cnv.get("name") if cnv is not None and cnv.get("name") else os.path.basename(target)) or target
            out.append((nm, cm))
    return out


def _note_norm(note_text: str) -> str:
    return re.sub(r"\s+", " ", note_text.lower()).replace("–", "-")   # VIAS viết gạch '–' cũng nhận


_BYT_WATER_RE = re.compile(r"nước uống|nước sinh hoạt|nước sạch|nước cấp|drinking water|domestic water|clean water")
_ENV_WATER_RE = re.compile(r"nước|water|bùn|sludge|chất thải|waste")


def is_vimcerts(table0_text: str) -> bool:
    """Câu công nhận theo QUY CHUẨN (người dùng chốt 16/11/2026, AGENTS mục 3, 8C): mẫu nước dùng QCVN …/BYT
    (nước uống, nước sinh hoạt, nước sạch, nước cấp) -> VIAS 004; các mẫu nước / bùn / chất thải còn lại
    (QCVN …/BTNMT, …/BNNMT, mức KH) -> VIMCERTS 078; mọi loại hồ sơ khác (tủ, phòng sạch, khí nén…) -> VIAS 004.
    ``table0_text``: chữ của bảng bìa (Table 0) — xét dòng 'Nội dung yêu cầu' và 'Căn cứ'."""
    t = to_nfc(table0_text).lower()
    if "/byt" in t.replace(" ", ""):
        return False
    m = re.search(r"(nội dung yêu cầu giám định|inspection request content)(.{0,200})", t, re.S)
    # chỉ xét "Nội dung yêu cầu" (+ "Căn cứ"), không xét cả bảng: tên khách có chữ "Nước sạch" (140604) không phải BYT;
    # cắt trước ô Địa điểm cho cả VIMCERTS: "Nước giải khát" trong tên Swire Coca-Cola (150039 khí nén) không phải mẫu nước
    scope = (m.group(2) if m else "").split("địa điểm")[0].split("location")[0]
    if _BYT_WATER_RE.search(scope):
        return False
    return bool(_ENV_WATER_RE.search(scope))


VIMCERTS_KEY = "vimcerts 078"


# Bang ket qua = dong tieu de co cot ket qua / vi tri do (khong tinh bang thong tin khu vuc, bang anh/so do)
RESULT_TABLE_RE = re.compile(r"kết quả|result|vị trí đo|measuring point|measurement point")

def to_nfc(s: str) -> str:
    return unicodedata.normalize("NFC", s or "")


def _effective_size(run, para, default_pt):
    """Cỡ chữ hiệu lực của run: rPr của run -> style ký tự -> style đoạn (theo chuỗi base) -> docDefaults."""
    if run.font.size is not None:
        return run.font.size.pt
    for st in (run.style if run.style is not None and run.style.name != "Default Paragraph Font" else None, para.style):
        while st is not None:
            if st.font is not None and st.font.size is not None:
                return st.font.size.pt
            st = st.base_style
    return default_pt


def check_note_label(docx_path: str) -> list:
    """[Note Label] — nhãn 'Ghi chú' / 'Note' của bảng Ghi chú phải gạch chân đủ cả nhãn (AGENTS mục 3)."""
    from docx import Document as _Doc
    from docx.oxml.ns import qn as _qn
    out = []
    doc = _Doc(docx_path)
    for i, tbl in enumerate(doc.element.body.iter(_qn("w:tbl"))):
        for p in tbl.iter(_qn("w:p")):
            txt = "".join(t.text or "" for t in p.iter(_qn("w:t")))
            lab = next((lb for lb in ("Ghi chú", "Note") if txt.lstrip().startswith(lb + ":")
                        or txt.lstrip().startswith(lb + " :")), None)
            if not lab:
                continue
            flags, done = [], False
            for r in p.iter(_qn("w:r")):
                u = r.find(_qn("w:rPr") + "/" + _qn("w:u"))
                ul = u is not None and u.get(_qn("w:val")) not in ("none", None)
                for ch in "".join(t.text or "" for t in r.iter(_qn("w:t"))):
                    if ch == ":":
                        done = True
                        break
                    if ch.strip():
                        flags.append(ul)
                if done:
                    break
            if any(flags) and not all(flags):   # gạch một phần (form không gạch nhãn thì bỏ qua)
                out.append(f"[Note Label] bảng Ghi chú #{i}: nhãn '{lab}' gạch chân chưa đủ")
            break
    return out


def check_table0_align(docx_path: str, tol_twips: int = 20) -> list:
    """[Table0 Align] — hàng 'nhãn | : | giá trị' của Table 0 TBKQ: dòng đầu ô giá trị phải cùng một cột
    (thụt trái − treo + dòng đầu lệch nhau quá `tol_twips` là lỗi; AGENTS mục 3)."""
    from docx import Document as _Doc
    doc = _Doc(docx_path)
    if not doc.tables:
        return []
    offs = {}
    for row in doc.tables[0].rows:
        cells, seen = [], set()
        for c in row.cells:
            if c._tc not in seen:
                seen.add(c._tc)
                cells.append(c)
        if len(cells) != 3 or cells[1].text.strip() != ":" or not cells[2].text.strip():
            continue
        ind = cells[2].paragraphs[0]._p.find(f".//{{{W_NS}}}ind")
        g = (lambda k: int(ind.get(f"{{{W_NS}}}{k}", 0) or 0)) if ind is not None else (lambda k: 0)
        offs[to_nfc(cells[0].text.strip())[:30]] = g("left") - g("hanging") + g("firstLine")
    if offs and max(offs.values()) - min(offs.values()) > tol_twips:
        base = max(set(offs.values()), key=list(offs.values()).count)
        odd = [f"'{k}' {v:+d}" for k, v in offs.items() if v != base]
        return [f"[Table0 Align] Table 0: ô giá trị không thẳng cột ({', '.join(odd)} twips so với {base:+d}) "
                f"— dựng lại (tag_context.align_table0_values)"]
    return []


def check_layout_rules(docx_path: str, is_bckq: bool) -> tuple[list, list]:
    """Quy tắc rút ra từ hồ sơ 132809 (05/11/2026, AGENTS mục 3, 4, 7):
    - [Font Size] TBKQ: đoạn văn, Table 0, bảng kết quả/thông tin 13pt; bảng 'Ghi chú:'/'Note:' 11pt in nghiêng (09/11/2026). BCKQ: mọi chữ 13pt.
    - [Row Too Tall] (cảnh báo) hàng dữ liệu 1 dòng cao > 760 twips (1,34 cm) trong bảng kết quả.
    - [Note Gap] (cảnh báo) đoạn trống giữa bảng kết quả và bảng Ghi chú không thu về <= 2pt exact (Ghi chú phải sát bảng)."""
    import docx
    from docx.text.paragraph import Paragraph
    from docx.table import Table
    issues, warnings = [], []
    doc = docx.Document(docx_path)
    dd = doc.styles.element.find(f"{{{W_NS}}}docDefaults")
    sz = dd.find(f".//{{{W_NS}}}rPrDefault//{{{W_NS}}}sz") if dd is not None else None
    default_pt = int(sz.get(f"{{{W_NS}}}val")) / 2 if sz is not None else 10.0

    def is_note_tbl(el):
        return el is not None and el.tag == f"{{{W_NS}}}tbl" and \
            to_nfc("".join(el.itertext())).strip().startswith(("Ghi chú", "Note"))

    bad = {}
    def scan(paras, where, want):
        for p in paras:
            for r in p.runs:
                if not r.text.strip():
                    continue
                s = _effective_size(r, p, default_pt)
                if s != want:
                    bad.setdefault((where, s, want), to_nfc(p.text.strip())[:50])

    t_idx = 0
    for el in doc.element.body.iterchildren():
        if el.tag == f"{{{W_NS}}}p":
            scan([Paragraph(el, doc)], "đoạn văn", 13)
        elif el.tag == f"{{{W_NS}}}tbl":
            note = is_note_tbl(el)
            want = 13 if (is_bckq or not note) else 11
            tbl = Table(el, doc)
            seen = set()
            for row in tbl.rows:
                for c in row.cells:
                    if id(c._tc) not in seen:
                        seen.add(id(c._tc))
                        scan(c.paragraphs, f"bảng #{t_idx}" + (" (Ghi chú)" if note else ""), want)
            if not is_bckq and not note and t_idx > 0 and el.find(f".//{{{W_NS}}}drawing") is None:
                for r_i, tr in enumerate(el.findall(f"{{{W_NS}}}tr")[1:], start=1):
                    th = tr.find(f"{{{W_NS}}}trPr/{{{W_NS}}}trHeight")
                    if th is None or int(th.get(f"{{{W_NS}}}val", "0")) <= 760:
                        continue
                    one_line = all(len(tc.findall(f".//{{{W_NS}}}p")) <= 1 and tc.find(f".//{{{W_NS}}}br") is None
                                   and len(to_nfc("".join(tc.itertext()))) <= 25 for tc in tr.findall(f"{{{W_NS}}}tc"))
                    if one_line and "".join(tr.itertext()).strip():
                        warnings.append(f"[Row Too Tall] bảng #{t_idx} hàng #{r_i}: hàng 1 dòng cao {th.get(f'{{{W_NS}}}val')} twips "
                                        f"(> 760) — hạ về ~440 (AGENTS mục 3)")
            if note and not is_bckq:
                # Bảng Ghi chú in nghiêng toàn bộ (người dùng chốt 09/11/2026)
                not_it = [to_nfc("".join(t.text or "" for t in r.iter(f"{{{W_NS}}}t")))
                          for r in el.iter(f"{{{W_NS}}}r")
                          if "".join(t.text or "" for t in r.iter(f"{{{W_NS}}}t")).strip()
                          and r.find(f"{{{W_NS}}}rPr/{{{W_NS}}}i") is None]
                if not_it:
                    issues.append(f"[Note Style] bảng Ghi chú #{t_idx}: chữ chưa in nghiêng — vd '{not_it[0][:40]}' "
                                  f"(AGENTS mục 3: 11pt in nghiêng)")
                gap = el.getprevious()
                if gap is not None and gap.tag == f"{{{W_NS}}}p" and not "".join(gap.itertext()).strip() \
                        and gap.getprevious() is not None and gap.getprevious().tag == f"{{{W_NS}}}tbl":
                    sp = gap.find(f"{{{W_NS}}}pPr/{{{W_NS}}}spacing")
                    ok = sp is not None and sp.get(f"{{{W_NS}}}lineRule") == "exact" and \
                        int(sp.get(f"{{{W_NS}}}line", "999")) <= 40
                    if not ok:
                        warnings.append(f"[Note Gap] bảng Ghi chú #{t_idx} cách bảng kết quả một đoạn trống cao bình thường "
                                        f"— thu về 1pt exact để Ghi chú nằm sát bảng (AGENTS mục 3)")
            t_idx += 1
    for (where, s, want), sample in bad.items():
        issues.append(f"[Font Size] {where}: chữ {s:g}pt (phải {want}pt) — vd '{sample}'")
    return issues, warnings


def check_layout_stale(docx_path: str) -> list:
    """[Layout Stale] — sơ đồ draw.io (<hồ sơ>/TBKQ/_diagrams/<tên>.drawio) chưa vào DOCX (AGENTS 8C):
      (a) .drawio lưu sau PNG xuất ra (người dùng kéo lại điểm, chưa chạy lại script), hoặc
      (b) PNG hiện tại (<tên>_vn.png cho TBKQ VN/BCKQ, <tên>_en.png cho TBKQ EN) không có trong word/media của DOCX
          (đã xuất lại sơ đồ nhưng chưa dựng lại DOCX). DOCX ở TBKQ\\ hoặc ThucHien\\."""
    import glob
    import hashlib
    d = os.path.dirname(os.path.abspath(docx_path))
    if os.path.basename(d).lower() not in ("tbkq", "thuchien"):
        return []
    lang = "en" if re.search(r"(^|[\s-])en([\s.-]|$)", os.path.basename(docx_path).lower()) else "vn"
    fmt = lambda t: time.strftime("%d/%m/%Y %H:%M", time.localtime(t))      # noqa: E731
    media = None
    out = []
    for f in glob.glob(os.path.join(os.path.dirname(d), "TBKQ", "_diagrams", "*.drawio")):
        png = f"{os.path.splitext(f)[0]}_{lang}.png"
        name = os.path.basename(f)
        if not os.path.isfile(png):
            continue
        if os.path.getmtime(f) > os.path.getmtime(png) + 2:
            out.append(f"[Layout Stale] {name} sửa lúc {fmt(os.path.getmtime(f))}, sau lần xuất "
                       f"{os.path.basename(png)} ({fmt(os.path.getmtime(png))}) — chạy lại script hồ sơ.")
            continue
        if media is None:
            with zipfile.ZipFile(docx_path) as zf:
                media = {hashlib.sha256(zf.read(n)).hexdigest() for n in zf.namelist() if n.startswith("word/media/")}
        if hashlib.sha256(open(png, "rb").read()).hexdigest() not in media:
            out.append(f"[Layout Stale] DOCX chưa chứa {os.path.basename(png)} hiện tại (xuất {fmt(os.path.getmtime(png))}) "
                       f"— dựng lại DOCX (chạy script hồ sơ không kèm --chi-so-do).")
    return out


# --- Khoảng trắng trang (AGENTS mục 3 "Chừa trắng mỗi trang < 20 %", mục 4) -----------------
PAGE_BLANK_MAX = 0.20   # tỉ lệ chiều cao vùng in được để trống tối đa (trừ trang cuối, trang bìa TBKQ)


def is_page_fill_target(file_name_or_path: str) -> bool:
    """TBKQ VN/EN và BCKQ (kể cả tên PDF Odoo `Q326D…​.01[-EN].pdf`); bỏ phiếu tính toán, tem tủ, Edoc."""
    fn = os.path.basename(file_name_or_path).lower()
    if not fn.endswith(".pdf") or fn.startswith("~$"):
        return False
    if any(k in fn for k in ("tinhtoan", "tinh toan", "calc", "tem tu", "bblm", "ghi chep", ".check.")):
        return False
    return "tbkq" in fn or "bckq" in fn or bool(re.match(r"q3\d{2}[a-d]\d{6}", fn))


def _page_content_spans(page, footer_y: float):
    """Các khoảng dọc (y0, y1) có nội dung thân trang: chữ, ảnh, nét vẽ (bỏ khung trang, vùng footer)."""
    W, H = page.rect.width, page.rect.height
    blocks = page.get_text("blocks")
    # Footer đánh số `Trang X/Y` / `Page X/Y` (TBKQ phụ lục) -> mọi thứ từ đó trở xuống là chân trang
    for b in blocks:
        if b[1] > H * 0.8 and re.fullmatch(r"\s*(Trang|Page)\s*\d+\s*/\s*\d+\s*", b[4] or ""):
            footer_y = min(footer_y, b[1] - 1)
    spans = []
    for b in blocks:
        x0, y0, x1, y1, txt, _no, btype = b[:7]
        if y0 >= footer_y:
            continue
        if btype == 1 or (txt or "").strip():
            spans.append((y0, min(y1, footer_y)))
    for im in page.get_image_info():                    # ảnh hiện trường, sơ đồ (blocks không trả ảnh)
        y0, y1 = im["bbox"][1], im["bbox"][3]
        if y0 < footer_y and (y1 - y0) < 0.9 * H:      # bỏ ảnh nền cả trang (giấy tiêu đề)
            spans.append((y0, min(y1, footer_y)))
    for d in page.get_drawings():
        r = d.get("rect")
        if r is None or r.y0 >= footer_y:
            continue
        if r.height > 0.5 * H and r.width > 0.5 * W:   # khung viền trang (BCKQ)
            continue
        fill = d.get("fill")
        if d.get("color") is None and (fill is None or tuple(round(c, 2) for c in fill) == (1.0, 1.0, 1.0)):
            continue                                    # hình nền trắng, không nhìn thấy
        spans.append((r.y0, min(r.y1, footer_y)))
    return spans


def check_page_fill(pdf_path: str, max_blank: float = PAGE_BLANK_MAX) -> tuple[list, list]:
    """Trang nào (trừ trang cuối và trang bìa TBKQ) để trống >= max_blank chiều cao vùng in
    -> lỗi [Page Blank] (khoảng trắng cuối trang: nội dung bị đẩy sang trang sau) hoặc cảnh báo
    [Page Gap] (khoảng trắng giữa trang). Đáy vùng in lấy theo trang đầy nhất của chính file."""
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    issues, warnings = [], []
    doc = pymupdf.open(pdf_path)
    try:
        n = doc.page_count
        if n < 2:
            return issues, warnings
        is_tbkq = not "bckq" in os.path.basename(pdf_path).lower()
        pages = []
        for p in doc:
            H = p.rect.height
            footer_y = H * 0.94                         # footer `Trang X/Y`, chân trang form
            spans = _page_content_spans(p, footer_y)
            text = to_nfc(p.get_text())
            cover = p.number == 0 and is_tbkq and bool(re.search(r"GIÁM ĐỐC|DIRECTOR", text))
            pages.append((p.number + 1, H, spans, cover))
        body = [s for (_no, _H, spans, cover) in pages if not cover for s in spans]
        if not body:
            return issues, warnings
        name = os.path.basename(pdf_path)

        def _frame(h):
            # đáy vùng in theo từng khổ trang (dọc / ngang — 156148: phụ lục khổ ngang sau bìa khổ dọc)
            bd = [s for (_no, _h, spans, cover) in pages if not cover and abs(_h - h) < 1 for s in spans] or body
            t = min(s[0] for s in bd)
            b = max(max(s[1] for s in bd), h - 85)  # đáy vùng in: trang đầy nhất, tối thiểu lề dưới 3 cm
            return t, b, b - t

        for no, _H, spans, cover in pages:
            if cover or no == n or not spans:
                continue
            top, bottom, area = _frame(_H)
            last = max(s[1] for s in spans)
            blank = (bottom - last) / area
            if blank >= max_blank:
                issues.append(f"[Page Blank] {name} trang {no}/{n}: trống {blank:.0%} cuối trang (≥ {max_blank:.0%}) — "
                              "dựng lại: chỉnh cỡ ảnh / sơ đồ trong khung, bỏ keepNext thừa, cho bảng ngắt trong trang (AGENTS mục 3).")
                continue
            ivs = sorted(s for s in spans if s[0] >= top - 1)
            reach = ivs[0][1] if ivs else top
            for y0, y1 in ivs[1:]:
                if (y0 - reach) / area >= max_blank:
                    warnings.append(f"[Page Gap] {name} trang {no}/{n}: khoảng trắng giữa trang {(y0 - reach) / area:.0%} "
                                    f"(y {reach:.0f} → {y0:.0f} pt) — soát PDF.")
                reach = max(reach, y1)
    finally:
        doc.close()
    return issues, warnings


# Đầu ra gọn (mặc định — người dùng 08/12/2026: "tối ưu thuật toán để giảm thời gian chạy, và tiết kiệm Token"): file
# sạch một dòng, cảnh báo cùng loại gộp một dòng kèm số lần, dòng dài cắt bớt; ``--day-du`` in đủ như trước.
COMPACT = True
_MSG_MAX = 230


def _short(msg: str, n: int = _MSG_MAX) -> str:
    msg = re.sub(r"\s+", " ", msg).strip()
    return msg if len(msg) <= n else msg[:n - 1] + "…"


def _grouped(msgs: list[str]) -> list[str]:
    """Gộp các dòng cùng nhãn đầu ([Tag]) thành một dòng: '[Tag] ×N — <dòng đầu>'."""
    order, groups = [], {}
    for m in msgs:
        tag = (re.match(r"\[[^\]]+\]", m) or [m[:40]])[0]
        if tag not in groups:
            order.append(tag)
            groups[tag] = []
        groups[tag].append(m)
    out = []
    for t in order:
        g = groups[t]
        out.append(_short(g[0]) if len(g) == 1 else _short(f"{t} ×{len(g)} — {g[0][len(t):].strip()}"))
    return out


def is_dossier_dir(path: str) -> bool:
    return os.path.isdir(path) and any(os.path.isdir(os.path.join(path, d)) for d in ("TBKQ", "ThucHien"))


def is_result_docx(path: str, dossier: str) -> bool:
    """DOCX nằm ngay trong <hồ sơ>\\TBKQ hoặc <hồ sơ>\\ThucHien (kết quả AI dựng)."""
    parent = os.path.dirname(os.path.abspath(path))
    return (os.path.basename(parent).lower() in ("tbkq", "thuchien")
            and os.path.normcase(os.path.dirname(parent)) == os.path.normcase(os.path.abspath(dossier)))


def _print_compact(name: str, status: str, issues: list[str], pending: list[str], warnings: list[str]) -> None:
    if status == "CLEAN" and not warnings:
        print(f"[CLEAN] {name}")
        return
    print(f"=== {name} [{status}] ===")
    for x in _grouped(issues):
        print(f"  [ERROR] {x}")
    for x in _grouped(pending):
        print(f"  [PENDING] {x}")
    for x in _grouped(warnings):
        print(f"  [WARN]  {x}")


def check_page_fill_targets(targets: list[str], max_blank: float = PAGE_BLANK_MAX) -> bool:
    """In kết quả [Page Blank]/[Page Gap] cho các PDF TBKQ/BCKQ. Trả False nếu có lỗi."""
    pdfs = []
    for t in targets:
        if os.path.isdir(t) and os.path.isdir(os.path.join(t, "pdf")):
            # thư mục hồ sơ: chỉ đo PDF xuất ra trong pdf\ (scan đầu vào như "… - Scan PYC.pdf" không phải kết quả)
            t = os.path.join(t, "pdf")
        if os.path.isdir(t):
            for root, _, files in os.walk(t):
                pdfs += [os.path.join(root, f) for f in sorted(files) if is_page_fill_target(f)]
        elif is_page_fill_target(t):
            pdfs.append(t)
    print(f"\n--- [Page Fill] Khoảng trắng trang < {max_blank:.0%} (AGENTS mục 3) — {len(pdfs)} PDF ---")
    ok, n_ok = True, 0
    for p in pdfs:
        try:
            iss, warn = check_page_fill(p, max_blank)
        except Exception as e:
            print(f"  [WARN]  [Page Fill Skipped] {os.path.basename(p)}: {e}")
            continue
        for i in iss:
            print(f"  [ERROR] {_short(i) if COMPACT else i}")
        for w in warn:
            print(f"  [WARN]  {_short(w) if COMPACT else w}")
        if not iss and not warn:
            n_ok += 1
            if not COMPACT:
                print(f"  [OK]    {os.path.basename(p)}")
        ok = ok and not iss
    if COMPACT and n_ok:
        print(f"  [OK]    {n_ok} PDF")
    return ok


def _pdf_of_docx(docx_path: str):
    """PDF xuất từ DOCX: `<hồ sơ>\\pdf\\<cùng tên>.pdf` (DOCX nằm trong ThucHien\\ hoặc TBKQ\\)."""
    stem = os.path.splitext(os.path.basename(docx_path))[0] + ".pdf"
    d = os.path.dirname(os.path.abspath(docx_path))
    for base in (d, os.path.dirname(d)):
        cand = os.path.join(base, "pdf", stem)
        if os.path.isfile(cand):
            return cand
    # PDF TBKQ đặt tên theo Odoo (`Q326D139329.03.pdf`, `-EN`) theo số chứng thư ở header (AGENTS mục 1)
    try:
        try:
            from .qa_cheo import tbkq_pdf
        except ImportError:
            from Core.Tools.qa_cheo import tbkq_pdf
        return tbkq_pdf(docx_path)
    except Exception:
        return None


_FORM_CT = {}


def _form_chi_tieu(docx_path: str, text: str) -> bool:
    """Ô "Chỉ tiêu thử nghiệm" ghi gộp nhưng **trùng chữ form TBKQ người dùng làm sẵn** (`3. TBKQ*.docx` ở gốc thư mục
    hồ sơ, cạnh TBKQ\\ / ThucHien\\) -> giữ chữ form, không báo [Chi Tieu Gop] (AGENTS mục 13, người dùng 27/11/2026,
    139920: "sửa giúp tôi phần chỉ tiêu thử nghiệm theo form đi"; 149070, 09/12/2026)."""
    import glob
    root = os.path.dirname(os.path.dirname(os.path.abspath(docx_path)))
    if root not in _FORM_CT:
        found = set()
        for f in glob.glob(os.path.join(root, "3. TBKQ*.docx")):
            try:
                with zipfile.ZipFile(f) as zf:
                    r = etree.fromstring(zf.read("word/document.xml"))
            except Exception:
                continue
            for tbl in r.iter(f"{{{W_NS}}}tbl"):
                trs = tbl.findall(f"{{{W_NS}}}tr")
                if not trs:
                    continue
                heads = [to_nfc("".join(tc.itertext())).strip() for tc in trs[0].findall(f"{{{W_NS}}}tc")]
                col = next((i for i, h_ in enumerate(heads)
                            if h_.startswith(("Chỉ tiêu thử nghiệm", "Test parameter"))), None)
                for tr in trs[1:] if col is not None else []:
                    tcs = tr.findall(f"{{{W_NS}}}tc")
                    if col < len(tcs):
                        found.add(re.sub(r"\s+", "", to_nfc("".join(tcs[col].itertext()))).lower())   # bỏ hết khoảng trắng: form xuống dòng bằng <w:br/>
        _FORM_CT[root] = found
    return re.sub(r"\s+", "", text).lower() in _FORM_CT[root]


PENDING_TAGS = ("[Placeholder Found]", "[Yellow Highlight]")


_FORM_REF = False                              # đang chạy QA trên chính form gốc (form_goc.soften) -> không so form


def check_single_docx(docx_path: str, code: str = None, old_terms: list[str] = None) -> dict:
    issues = []
    warnings = []
    highlights = []
    dots = []

    # Auto-infer dossier code from filename if not explicitly provided
    if not code:
        m_code = re.search(r"(Q3\d{2}[A-Z]\d{5,6})", os.path.basename(docx_path))
        if m_code:
            code = m_code.group(1)

    code_6 = re.search(r"(\d{6})$", code).group(1) if code and re.search(r"(\d{6})$", code) else None
    base_lower = os.path.basename(docx_path).lower()
    is_bckq = "bckq" in base_lower
    is_tem = "tem" in base_lower

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = zf.namelist()

        # 1. Check [Content_Types].xml vs word/media/* (Bẫy 6)
        ct_root = etree.fromstring(zf.read("[Content_Types].xml"))
        declared_exts = {
            (el.get("Extension") or "").lower()
            for el in ct_root.findall(f"{{{CT_NS}}}Default")
        }
        for n in names:
            if n.startswith("word/media/"):
                ext = os.path.splitext(n)[1].lstrip(".").lower()
                if ext and ext not in declared_exts:
                    issues.append(f"[Bẫy 6 - Content_Types]: Media '{n}' extension '{ext}' not in [Content_Types].xml")

        # 1b. Check Header Certificate Numbers consistency across headers
        header_certs = []
        for h_ent in sorted(n for n in names if n.startswith("word/header") and n.endswith(".xml")):
            h_root = etree.fromstring(zf.read(h_ent))
            # nối theo đoạn: khung "Ngày:" (form mới 02/12/2026) là đoạn riêng, không dính vào số chứng thư
            _wp = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p"
            h_txt = to_nfc("\n".join("".join(p.itertext()) for p in h_root.iter(_wp)) or "".join(h_root.itertext()))
            found_certs = re.findall(r"(?:Số|No)\s*:\s*([A-Za-z0-9/]+)", h_txt)
            for fc in found_certs:
                header_certs.append((h_ent, fc))
                base = fc.split("/")[0]
                if code and base != code:
                    issues.append(f"[Header Code Mismatch] in {h_ent}: cert '{fc}' base '{base}' != expected '{code}'")

        distinct_certs = sorted(set(c for _, c in header_certs))
        if len(distinct_certs) > 1:
            issues.append(f"[Header Inconsistency]: Conflicting certificate numbers across headers: {distinct_certs}")

        # 2. Check document.xml + all header*.xml + footer*.xml
        xml_entries = ["word/document.xml"]
        xml_entries += sorted(n for n in names if n.startswith("word/header") and n.endswith(".xml"))
        xml_entries += sorted(n for n in names if n.startswith("word/footer") and n.endswith(".xml"))

        for ent in xml_entries:
            if ent not in names:
                continue
            root = etree.fromstring(zf.read(ent))
            full_text = to_nfc(" ".join(t.strip() for t in root.itertext() if t.strip()))

            # Check malformed 7-digit code (Bẫy 5)
            bad_7 = re.findall(r"Q3\d{2}[A-Z]\d{7,}", full_text)
            if bad_7:
                issues.append(f"[Bẫy 5 - 7-digit code] in {ent}: {bad_7}")

            # Check foreign Q3 codes — tem gộp nhiều hồ sơ (`tem_gop.py`: "Tem gop - 143231 - 146827 - 153857.docx")
            # mang mã của mọi hồ sơ có tên trong tên file (146827, 09/12/2026: báo nhầm Q326D153857)
            gop = (set(re.findall(r"(?<!\d)\d{6}(?!\d)", os.path.basename(docx_path)))
                   if re.match(r"(?i)tem gop\b", os.path.basename(docx_path)) else set())
            found_codes = re.findall(r"Q3\d{2}[A-Z]\d{5,6}", full_text)
            for fc in set(found_codes):
                if code and fc != code and fc[-6:] not in gop:
                    issues.append(f"[Foreign Code] in {ent}: found '{fc}' (expected '{code}')")

            # Check old terms
            if old_terms:
                for term in old_terms:
                    t_nfc = to_nfc(term).strip()
                    if t_nfc and t_nfc.lower() in full_text.lower():
                        issues.append(f"[Leftover Old Term] in {ent}: found '{t_nfc}'")

            # Check highlights and dots per run/paragraph
            for p_i, p_el in enumerate(root.findall(f".//{{{W_NS}}}p")):
                p_txt = to_nfc("".join(p_el.itertext())).strip()
                if "……" in p_txt or "..." in p_txt:
                    dots.append(f"{ent} P#{p_i}: '{p_txt[:80]}'")
                    issues.append(f"[Placeholder Found] in {ent} P#{p_i}: Placeholder '……'/'...' chưa điền: '{p_txt[:80]}'")
                if "{{" in p_txt or "{%" in p_txt:
                    issues.append(f"[Leftover TAG] in {ent} P#{p_i}: TAG template chưa được điền: '{p_txt[:80]}'")
                hl_els = p_el.findall(f".//{{{W_NS}}}highlight")
                if hl_els:
                    highlights.append(f"{ent} P#{p_i} ({len(hl_els)} hl): '{p_txt[:80]}'")
                    issues.append(f"[Yellow Highlight] in {ent} P#{p_i}: Còn {len(hl_els)} đoạn bôi vàng: '{p_txt[:80]}'")

            if ent == "word/document.xml":
                # Check that dossier code in body does NOT contain suffixes (/1, /2, /E, etc.)
                suffixed = re.findall(r"(Q3\d{2}[A-Z]\d{5,6}(?:/\w+)+)", full_text)   # \w: cả chữ có dấu
                if is_bckq or is_tem:
                    # BCKQ: số báo cáo và số phiếu tính toán theo số chứng thư; tem tủ: số tem = số chứng thư
                    # -> cho phép '<mã>/<số>' (AGENTS mục 4, 7), vẫn báo lỗi nếu có /E hoặc đuôi khác.
                    # Phiếu tính toán đánh số theo tên phiếu ('<mã>/Bui', '<mã>/Lưu Lượng'… — người dùng chốt
                    # 05/11/2026, hồ sơ 138143) -> cho phép hậu tố chữ từ 2 ký tự (vẫn bắt '/E').
                    # Hồ sơ nhiều chứng thư: phiếu tính toán '<mã>/<n>/Bụi' (120423 đợt 7) cũng hợp lệ.
                    suffixed = [s for s in suffixed
                                if not re.fullmatch(r"Q3\d{2}[A-Z]\d{5,6}/(\d+(?:/[^\W\d_]{2,})?|[^\W\d_]{2,})", s)]
                if suffixed:
                    issues.append(f"[Body Dossier Code With Suffix] in document.xml: found {set(suffixed)} (Dossier code in body text/tables must be bare without /1, /2, /E, etc.)")

                # Check Table 0 Row 4 label cell vs code cell
                tbls = root.findall(f".//{{{W_NS}}}tbl")
                if tbls:
                    t0 = tbls[0]
                    rows = t0.findall(f".//{{{W_NS}}}tr")
                    if len(rows) > 4:
                        r4 = rows[4]
                        cells = r4.findall(f".//{{{W_NS}}}tc")
                        if cells:
                            c0_txt = to_nfc("".join(cells[0].itertext())).strip()
                            if re.search(r"Q3\d{2}[A-Z]\d{5,6}", c0_txt):
                                issues.append(f"[Table 0 Label Overwritten] in Table 0 row 4: cell 0 contains code '{c0_txt}' instead of application label")

                    # Dòng '- ' trong Table 0 (Thiết bị, Căn cứ) phải thẳng hàng: không thụt treo / thụt dòng đầu (AGENTS mục 14)
                    for p_el in t0.iter(f"{{{W_NS}}}p"):
                        if not to_nfc("".join(p_el.itertext())).lstrip().startswith("-"):
                            continue
                        for ind in p_el.findall(f"{{{W_NS}}}pPr/{{{W_NS}}}ind"):
                            if any(ind.get(f"{{{W_NS}}}{k}") not in (None, "0") for k in ("hanging", "firstLine")):
                                issues.append(f"[Table 0 Dash Misaligned] dòng '{to_nfc(''.join(p_el.itertext()))[:50]}' còn thụt treo/thụt dòng đầu -> các gạch '- ' không thẳng hàng")
                                break

                    # Một máy một tên (AGENTS mục 14): dòng thiết bị phải đúng tên chuẩn trong Core/Tools/equipment_names.py
                    try:
                        from Core.Tools.equipment_names import nonstandard_lines
                        t0_txt = "\n".join(
                            "".join("\n" if el.tag in (f"{{{W_NS}}}br", f"{{{W_NS}}}cr") else (el.text or "")
                                    for el in p_el.iter(f"{{{W_NS}}}t", f"{{{W_NS}}}br", f"{{{W_NS}}}cr"))
                            for p_el in t0.iter(f"{{{W_NS}}}p"))
                        for cur, std in nonstandard_lines(t0_txt):
                            issues.append(f"[Equipment Name] Table 0 ghi '{cur}' -> tên chuẩn '{std}'")
                    except ImportError:
                        pass

                    # Không ghi gọn (AGENTS mục 15): Table 0 tiếng Việt không còn viết tắt; Địa điểm phải nêu tên đơn vị
                    try:
                        from Core.Tools.no_abbrev import find_abbrev, location_missing_org
                        is_en_doc = bool(re.search(r"(^|[ _-])en([ _.-]|$)", base_lower)) and not is_bckq   # cả `<mã>-EN.docx` (mục 18)
                        for tr in rows:
                            tcs = tr.findall(f"{{{W_NS}}}tc")
                            if len(tcs) < 2:
                                continue
                            label = to_nfc("".join(tcs[0].itertext())).strip()
                            val = to_nfc(" ".join("".join(p.itertext()) for p in tcs[-1].findall(f".//{{{W_NS}}}p"))).strip()
                            if not is_en_doc and re.search(r"(Đơn vị|Địa chỉ|Địa điểm)", label):
                                ab = find_abbrev(val)
                                if ab:
                                    issues.append(f"[Abbreviation] Table 0 '{label[:30]}' còn viết tắt {ab}: '{val[:80]}'")
                            if (re.search(r"(Địa điểm|Inspection address)", label) and val.strip(" :.…") != ""   # ô chờ '………' -> [PENDING]
                                    and location_missing_org(val, is_en_doc)):
                                issues.append(f"[Location Short] Table 0 '{label[:30]}' không nêu tên đơn vị: '{val[:80]}'"
                                              " -> ghi đủ như BBLM mục 5 (Địa điểm thực hiện), không rút gọn")
                    except ImportError:
                        pass

                    # Check Table 0 signature horizontal alignment (AGENTS.md Section 3)
                    # When right cell has 2 title lines (KT. GIÁM ĐỐC / FOR DIRECTOR on line 1, PHÓ GIÁM ĐỐC / VICE DIRECTOR on line 2),
                    # left cell MUST have line 1 as blank spacer and line 2 as GIÁM ĐỊNH VIÊN / INSPECTOR
                    # so that INSPECTOR aligns horizontally with VICE DIRECTOR, and GIÁM ĐỊNH VIÊN with PHÓ GIÁM ĐỐC.
                    if rows:
                        last_row = rows[-1]
                        cells = last_row.findall(f".//{{{W_NS}}}tc")
                        if len(cells) >= 2:
                            c_left, c_right = cells[0], cells[-1]
                            p_left = [to_nfc("".join(p.itertext())).strip() for p in c_left.findall(f".//{{{W_NS}}}p")]
                            p_right = [to_nfc("".join(p.itertext())).strip() for p in c_right.findall(f".//{{{W_NS}}}p")]
                            p0_r = p_right[0].upper() if len(p_right) > 0 else ""
                            p1_r = p_right[1].upper() if len(p_right) > 1 else ""
                            if ("KT. GIÁM ĐỐC" in p0_r or "FOR DIRECTOR" in p0_r) and ("PHÓ GIÁM ĐỐC" in p1_r or "VICE DIRECTOR" in p1_r):
                                p0_l = p_left[0].upper() if len(p_left) > 0 else ""
                                p1_l = p_left[1].upper() if len(p_left) > 1 else ""
                                if "GIÁM ĐỊNH VIÊN" in p0_l or "INSPECTOR" in p0_l:
                                    issues.append(f"[Table 0 Signature Misaligned] Left title '{p_left[0]}' is on line 1 (aligned with '{p_right[0]}'). It MUST be on line 2 to align horizontally with '{p_right[1]}'.")
                                elif not ("GIÁM ĐỊNH VIÊN" in p1_l or "INSPECTOR" in p1_l):
                                    issues.append(f"[Table 0 Signature Missing] Line 2 of left signature cell must be GIÁM ĐỊNH VIÊN or INSPECTOR to align horizontally with '{p_right[1]}'.")

                                # Check 3.0 cm signature space (w:before >= 1650 twips ~ 3.0 cm)
                                paras_l = c_left.findall(f".//{{{W_NS}}}p")
                                if paras_l:
                                    last_p = paras_l[-1]
                                    sp = last_p.find(f".//{{{W_NS}}}spacing")
                                    if sp is not None:
                                        before_val = int(sp.get(f"{{{W_NS}}}before", "0"))
                                        if before_val < 1650:
                                            cm_val = before_val / 567.0
                                            issues.append(f"[Table 0 Signature Space Too Small] Left signature space is only {cm_val:.2f} cm ({before_val} twips). Must be 3.0 cm (~1701 twips).")

                    # Check Table 0 Align Top in BCKQ (AGENTS.md Section 7)
                    if is_bckq and rows:
                        for r_i, row in enumerate(rows):
                            for c_i, cell in enumerate(row.findall(f"{{{W_NS}}}tc")):
                                tcPr = cell.find(f"{{{W_NS}}}tcPr")
                                if tcPr is not None:
                                    v = tcPr.find(f"{{{W_NS}}}vAlign")
                                    if v is not None and v.get(f"{{{W_NS}}}val") not in ("top", None):
                                        warnings.append(f"[BCKQ Table 0 vAlign] Row {r_i} Cell {c_i} has vAlign='{v.get(f'{{{W_NS}}}val')}' instead of 'top'")

                # Check duplicate wp:docPr IDs (Bẫy 34)
                docPr_ids = [
                    dp.get("id")
                    for dp in root.findall(f".//{{{WP_NS}}}docPr")
                    if dp.get("id") is not None
                ]
                dup_ids = sorted(set(x for x in docPr_ids if docPr_ids.count(x) > 1))
                if dup_ids:
                    issues.append(f"[Bẫy 34 - Duplicate docPr id]: {dup_ids}")

                # Check leftover comments (Bẫy 50)
                comments_ref = root.findall(f".//{{{W_NS}}}commentRangeStart") + root.findall(f".//{{{W_NS}}}commentReference")
                if comments_ref:
                    warnings.append(f"[Bẫy 50 - Word Comments]: {len(comments_ref)} comment tag(s) in document.xml")

                # Check keepNext on 'Đánh giá:' / 'Assessment:' (Phần 5)
                for p_el in root.findall(f".//{{{W_NS}}}p"):
                    pt = to_nfc("".join(p_el.itertext())).strip()
                    if pt.startswith("Đánh giá") or pt.startswith("Assessment"):
                        pPr = p_el.find(f"{{{W_NS}}}pPr")
                        if pPr is None or pPr.find(f"{{{W_NS}}}keepNext") is None:
                            warnings.append(f"[Phần 5 - Missing keepNext] on paragraph: '{pt[:50]}'")

                # Check repeat header row (<w:tblHeader/>) on data tables (Phần 5)
                for t_idx, tbl_el in enumerate(root.findall(f".//{{{W_NS}}}tbl")):
                    if t_idx == 0:
                        continue
                    tbl_rows = tbl_el.findall(f"{{{W_NS}}}tr")
                    if len(tbl_rows) <= 1:
                        continue
                    first_txt = to_nfc("".join(tbl_rows[0].itertext())).strip()
                    if first_txt.startswith("Ghi chú") or first_txt.startswith("Note"):
                        continue
                    if tbl_rows[0].find(f".//{{{W_NS}}}drawing") is not None:
                        continue
                    trPr0 = tbl_rows[0].find(f"{{{W_NS}}}trPr")
                    if trPr0 is None or trPr0.find(f"{{{W_NS}}}tblHeader") is None:
                        warnings.append(f"[Phần 5 - Missing tblHeader] Table #{t_idx} header row missing <w:tblHeader/> (Repeat Header Row)")

                # Check vertical STT merge for indicators with child rows (AGENTS.md Section 3)
                if not is_tem and not is_bckq:
                    for t_idx, tbl_el in enumerate(root.findall(f".//{{{W_NS}}}tbl")):
                        tbl_rows = tbl_el.findall(f"{{{W_NS}}}tr")
                        if len(tbl_rows) <= 2:
                            continue
                        row0_cells = tbl_rows[0].findall(f"{{{W_NS}}}tc")
                        if not row0_cells:
                            continue
                        c0_hdr = to_nfc("".join(row0_cells[0].itertext())).strip().lower()
                        if c0_hdr not in ["stt", "no.", "no", "tt"]:
                            continue

                        curr_stt = None
                        curr_start_r = None
                        for r_idx in range(1, len(tbl_rows)):
                            row_el = tbl_rows[r_idx]
                            cells = row_el.findall(f"{{{W_NS}}}tc")
                            if not cells:
                                continue
                            if len(cells) == 1 or row_el.find(f".//{{{W_NS}}}drawing") is not None:
                                curr_stt = None
                                continue
                            c0 = cells[0]
                            c0_txt = "".join(c0.itertext()).strip()
                            vMerge = c0.find(f".//{{{W_NS}}}vMerge")
                            row_txt = "".join(row_el.itertext()).strip()
                            if not row_txt:
                                curr_stt = None
                                continue

                            if c0_txt:
                                curr_stt = c0_txt
                                curr_start_r = r_idx
                            elif curr_stt is not None:
                                if vMerge is None:
                                    issues.append(
                                        f"[Unmerged STT Child Row] Table #{t_idx} row #{r_idx} is a child row under STT '{curr_stt}' (row #{curr_start_r}) but STT cell is not vertically merged (<w:vMerge>)."
                                    )

                # Check accreditation sentence in the 'Ghi chú:' / 'Note:' table right under every result-data table
                # (AGENTS.md Section 3; area-info / photo / layout tables are not checked)
                if not is_tem and not is_bckq:
                    is_en_doc = " - en - " in base_lower or base_lower.endswith("-en.docx")
                    accredit = ACCREDIT_EN if is_en_doc else ACCREDIT_VN
                    acc_norm = re.sub(r"\s+", " ", accredit.lower())
                    body = root.find(f"{{{W_NS}}}body")
                    body_tbls = body.findall(f"{{{W_NS}}}tbl") if body is not None else []
                    tbl_txt = [to_nfc("".join(t.itertext())).strip() for t in body_tbls]
                    # Câu công nhận theo quy chuẩn: nước QCVN …/BYT -> VIAS 004; nước / bùn / chất thải còn lại -> VIMCERTS 078
                    # (người dùng chốt 16/11/2026, AGENTS mục 3, 8C)
                    vim = is_vimcerts(tbl_txt[0]) if tbl_txt else False
                    vim_txt = "Parameters are accredited to VIMCERTS 078" if is_en_doc else "Các thông số được chứng nhận VIMCERTS 078"
                    is_note = [t.startswith(("Ghi chú", "Note")) for t in tbl_txt]
                    for t_idx, tbl_el in enumerate(body_tbls):
                        if t_idx == 0 or is_note[t_idx]:
                            continue
                        tbl_rows = tbl_el.findall(f"{{{W_NS}}}tr")
                        if tbl_el.find(f".//{{{W_NS}}}drawing") is not None:
                            continue    # bảng ảnh / sơ đồ (chú thích "Vị trí đo …" không phải bảng kết quả)
                        hdr = to_nfc(" ".join("".join(r.itertext()) for r in tbl_rows[:2])).lower()
                        if not RESULT_TABLE_RE.search(hdr):
                            continue
                        want = vim_txt if vim else accredit
                        if not (t_idx + 1 < len(body_tbls) and is_note[t_idx + 1]):
                            issues.append(f"[Missing Accreditation Note] Table #{t_idx} (result table) has no 'Ghi chú:/Note:' table right below it (must contain '{want}').")
                            continue
                        nt = _note_norm(tbl_txt[t_idx + 1])
                        has_vias, has_vim = acc_norm in nt, VIMCERTS_KEY in nt
                        if vim:
                            if not has_vim:
                                issues.append(f"[Missing Accreditation Note] Note table under result table #{t_idx}: mẫu nước / bùn / chất thải không theo QCVN …/BYT phải ghi '● {vim_txt}.' ở dòng đầu (AGENTS mục 3, 8C).")
                            else:
                                note_rows = body_tbls[t_idx + 1].findall(f"{{{W_NS}}}tr")
                                first = _note_norm("".join(note_rows[1].itertext())) if len(note_rows) > 1 else ""
                                if VIMCERTS_KEY not in first:
                                    issues.append(f"[Accreditation Order] Note table under result table #{t_idx}: câu VIMCERTS 078 phải ở dòng đầu bảng Ghi chú.")
                            if has_vias:
                                issues.append(f"[Wrong Accreditation Note] Note table under result table #{t_idx}: hồ sơ VIMCERTS không ghi câu VIAS 004 — chỉ ghi câu VIMCERTS 078.")
                        else:
                            if has_vim:
                                issues.append(f"[Wrong Accreditation Note] Note table under result table #{t_idx}: câu VIMCERTS 078 chỉ dùng cho mẫu nước / bùn / chất thải không theo QCVN …/BYT — hồ sơ này ghi '{accredit}.'")
                            if not has_vias:
                                issues.append(f"[Missing Accreditation Note] Note table under result table #{t_idx} lacks '{accredit}.'")

                # Check 2-column / 3-column image tables and image crop (AGENTS.md Section 3)
                for t_idx, tbl_el in enumerate([] if is_tem else root.findall(f".//{{{W_NS}}}tbl")):
                    tbl_rows = tbl_el.findall(f"{{{W_NS}}}tr")
                    if not tbl_rows:
                        continue
                    drawings = tbl_el.findall(f".//{{{W_NS}}}drawing")
                    if not drawings:
                        continue
                    # Check if table is a 2-column image grid
                    row0_cells = tbl_rows[0].findall(f"{{{W_NS}}}tc")
                    if len(row0_cells) == 2:
                        for drw in drawings:
                            ext = drw.find(f".//{{{WP_NS}}}extent")
                            if ext is not None:
                                cx = int(ext.get("cx", 0))
                                cx_cm = cx / 360000.0
                                # Rule: horizontal width 7 - 8 cm (tolerate 6.8 - 8.2 cm)
                                if cx > 0 and (cx < 2448000 or cx > 2952000):
                                    warnings.append(f"[Image Width in 2-Col Grid] Table #{t_idx} image width is {cx_cm:.2f} cm (expected 7 - 8 cm per rule).")
                    elif len(row0_cells) == 3:
                        # Hồ sơ 1 kết quả 1 điểm đo (khí nén, nước) tối đa 2 cột (AGENTS mục 3, người dùng chốt 20/11/2026)
                        fname = os.path.basename(str(docx_path)).lower()
                        if any(k in fname for k in ("khi nen", "nuoc", "nước")) and len(drawings) >= 2:
                            warnings.append(f"[Photo Grid 3-Col] Table #{t_idx}: hồ sơ 1 điểm đo (khí nén / nước) dùng tối đa 2 cột ảnh.")
                        for drw in drawings:
                            ext = drw.find(f".//{{{WP_NS}}}extent")
                            if ext is not None:
                                cx = int(ext.get("cx", 0))
                                cx_cm = cx / 360000.0
                                # Rule: horizontal width 4 - 5 cm (tolerate 3.8 - 5.2 cm)
                                if cx > 0 and (cx < 1368000 or cx > 1872000):
                                    warnings.append(f"[Image Width in 3-Col Grid] Table #{t_idx} image width is {cx_cm:.2f} cm (expected 4 - 5 cm per rule).")

                # Check strictly NO crop on images in reports
                if not is_tem:
                    for drw in root.findall(f".//{{{W_NS}}}drawing"):
                        sr = drw.find(f".//{{{A_NS}}}srcRect")
                        if sr is not None and sr.attrib:
                            crop_vals = {k: v for k, v in sr.attrib.items() if int(v) > 0}
                            if crop_vals:
                                issues.append(f"[Image Crop Detected] in {ent}: Image has active crop {crop_vals} (Quy tắc: tuyệt đối không crop ảnh).")

                # Ảnh hiện trường rộng > 8 cm -> dựng lại (AGENTS mục 3, 4; người dùng 05/12/2026)
                if ent == "word/document.xml" and not is_tem:
                    for pname, pcm in photos_too_wide(zf, root):
                        issues.append(f"[Photo Too Wide] ảnh '{pname}' rộng {pcm:.2f} cm > {PHOTO_MAX_CM:g} cm — ảnh hiện "
                                      f"trường tối đa 8 cm kể cả khi chỉ có 1 ảnh (sơ đồ / layout không tính); dựng lại "
                                      f"với ảnh 7 – 8 cm (lưới 2 cột) / 4 – 5 cm (lưới 3 cột), xuất lại PDF.")

                # Check for unnumbered KN when numbered KN (e.g. KN2) is present in the document
                if "KN2" in full_text:
                    bad_kn_captions = re.findall(r"(?:lấy\s+mẫu|vị\s+trí)\s+KN(?![0-9])", full_text, re.IGNORECASE)
                    if bad_kn_captions:
                        issues.append(f"[Unnumbered KN in Multi-Point Dossier] found {bad_kn_captions} when dossier has KN2. First point must be 'KN1', not generic 'KN'.")

                # Cách gọi "vị trí đo" (không "điểm đo"), độ sáng không ghi số lượng — AGENTS mục 6 (11/11/2026)
                if ent == "word/document.xml" and " - en - " not in base_lower and not base_lower.endswith("-en.docx") and not is_tem:
                    from Core.Tools.wording import find_point_terms
                    bad_terms = find_point_terms(full_text)
                    if bad_terms:
                        issues.append(f"[Point Term] còn {bad_terms} — gọi 'vị trí đo' / 'vị trí', độ sáng ghi "
                                      f"'Cường độ sáng trung bình' không kèm số lượng (Core/Tools/wording.py)")

                # Ô "Chỉ tiêu thử nghiệm" ghi đủ tên từng thông số, không gộp "n thông số" / "… nhóm A" — mẫu nước
                # thải, nước cấp / sinh hoạt / uống, bùn thải (người dùng chốt 21/11/2026, 135225; AGENTS mục 8C)
                if ent == "word/document.xml" and not is_tem:
                    for tbl in root.iter(f"{{{W_NS}}}tbl"):
                        trs = tbl.findall(f"{{{W_NS}}}tr")
                        if not trs:
                            continue
                        heads = [to_nfc("".join(tc.itertext())).strip() for tc in trs[0].findall(f"{{{W_NS}}}tc")]
                        col = next((i for i, h_ in enumerate(heads) if h_.startswith(("Chỉ tiêu thử nghiệm", "Test parameter"))), None)
                        if col is None:
                            continue
                        for tr in trs[1:]:
                            tcs = tr.findall(f"{{{W_NS}}}tc")
                            if col < len(tcs):
                                v = to_nfc("".join(tcs[col].itertext())).strip()
                                if re.search(r"\b\d+\s*(thông số|chỉ tiêu|parameters?)\b", v, re.IGNORECASE) \
                                        and not _form_chi_tieu(docx_path, v):
                                    issues.append(f"[Chi Tieu Gop] ô Chỉ tiêu thử nghiệm ghi gộp '{v[:60]}' -> ghi đủ tên "
                                                  "từng thông số như bảng kết quả (AGENTS mục 8C)")

                # Check standard QUATEST 3 ending double line (thinThick, 4.5pt, centered) - TBKQ only, not required for BCKQ or tem tu
                if is_bckq or is_tem:
                    # Rule: BCKQ is created BEFORE TBKQ / Chứng thư giám định.
                    # BCKQ MUST NOT cite "TBKQ" or "Thông báo kết quả" or "Chứng thư giám định".
                    # It must ONLY cite calculation sheets ("phiếu tính toán").
                    bad_cites = re.findall(r"(?:TBKQ\s+số|Thông\s+báo\s+kết\s+quả\s+số|Chứng\s+thư\s+(?:giám\s+định\s+)?số)", full_text, re.IGNORECASE)
                    if bad_cites:
                        issues.append(f"[BCKQ Cites Certificate/TBKQ] in {ent}: found {bad_cites}. BCKQ is created before TBKQ and must ONLY cite calculation sheets ('phiếu tính toán').")
                else:
                    body_paras = root.findall(f".//{{{W_NS}}}body/{{{W_NS}}}p")
                    total_body_paras = len(body_paras)
                    ending_lines = []
                    for p_idx, p_el in enumerate(body_paras):
                        p_xml = etree.tostring(p_el).decode("utf-8")
                        if "thinThick" in p_xml or "Straight Connector" in p_xml:
                            is_centered = (
                                ("<wp:align>center</wp:align>" in p_xml)
                                or ("mso-position-horizontal:center" in p_xml)
                                or ("1094105" in p_xml)
                                or ("1050290" in p_xml)
                                or ("1121728" in p_xml)
                            )
                            has_tt = "thinThick" in p_xml
                            from_end = total_body_paras - p_idx
                            ending_lines.append({
                                "p_idx": p_idx,
                                "from_end": from_end,
                                "is_centered": is_centered,
                                "has_thin_thick": has_tt
                            })

                    if not ending_lines:
                        issues.append("[Missing Ending Line] in document.xml: Document is missing the standard QUATEST 3 ending double line (thinThick, 4.5pt, centered) at the end of the document.")
                    else:
                        valid_end_lines = [el for el in ending_lines if el["from_end"] <= 3 and el["has_thin_thick"] and el["is_centered"]]
                        if not valid_end_lines:
                            issues.append(f"[Invalid Ending Line] in document.xml: Ending line found at paragraph(s) {[el['p_idx'] for el in ending_lines]} but is not properly configured at the end with thinThick and center alignment.")
                        # Đoạn trống ngay trước đường kết thúc -> đường kẻ xa dòng cuối, dễ sinh khoảng trắng/trang chỉ có
                        # đường kẻ (AGENTS mục 3, 5; 127215/120423 10/11/2026 có 6 đoạn trống)
                        last_el = body_paras[ending_lines[-1]["p_idx"]]
                        gap_n, prev_el = 0, last_el.getprevious()
                        while prev_el is not None and prev_el.tag == f"{{{W_NS}}}p":
                            if "".join(t.text or "" for t in prev_el.iter(f"{{{W_NS}}}t")).strip():
                                break
                            if any(True for x in prev_el.iter() if isinstance(x.tag, str) and
                                   x.tag.split("}")[-1] in ("drawing", "pict", "object", "AlternateContent", "sectPr")):
                                break
                            gap_n += 1
                            prev_el = prev_el.getprevious()
                        if gap_n:
                            issues.append(f"[Ending Gap] in document.xml: {gap_n} đoạn trống ngay trước đường kết thúc — đường kẻ phải sát dòng cuối (dựng lại bằng Core mới: add_document_ending_line tự xóa).")
                        orphaned = [el for el in ending_lines if el["from_end"] > 3]
                        if orphaned:
                            warnings.append(f"[Orphaned Connector] in document.xml: Found misplaced connector line at paragraph(s) {[el['p_idx'] for el in orphaned]} (should only be at the end of the document).")

        # Check BCKQ 'Người báo cáo' tab count to prevent line wrapping (AGENTS.md Section 7)
        if is_bckq and "word/document.xml" in names:
            root = etree.fromstring(zf.read("word/document.xml"))
            for p_el in root.findall(f".//{{{W_NS}}}p"):
                pt = to_nfc("".join(p_el.itertext())).strip()
                if "Người báo cáo" in pt or "Người  báo cáo" in pt:
                    tab_count = len(p_el.findall(f".//{{{W_NS}}}tab"))
                    if tab_count > 7:
                        issues.append(f"[Line Wrap Risk] 'Người báo cáo' has {tab_count} tabs (maximum 7 tabs allowed to prevent line wrapping)")

    # Cỡ chữ, hàng cao thừa, Ghi chú sát bảng (TBKQ, BCKQ; không áp cho tem tủ)
    if not is_tem:
        try:
            li, lw = check_layout_rules(docx_path, is_bckq)
            issues.extend(li)
            warnings.extend(lw)
        except Exception as e:
            warnings.append(f"[Layout Check Skipped] {e}")

    # Ô giá trị Table 0 thẳng cột (người dùng báo 137035, 09/11/2026 — 'From …' lùi trái so với các dòng khác)
    if not is_tem and not is_bckq:
        try:
            issues.extend(check_table0_align(docx_path))
        except Exception as e:
            warnings.append(f"[Table0 Align Skipped] {e}")
        try:
            issues.extend(sorted(set(check_note_label(docx_path))))
        except Exception as e:
            warnings.append(f"[Note Label Skipped] {e}")

    # Ngưỡng đánh giá theo thư viện quy chuẩn + đánh giá / in đậm tính lại từ kết quả (người dùng 08/12/2026, 139329:
    # nước cấp ghi nitrat 2 / nitrit 0,05 của QCVN 01-1:2018 trong khi căn cứ QCVN 01-1:2024/BYT) — Core/Tools/nguong.py
    if not is_tem and not is_bckq:
        try:
            from Core.Tools.nguong import check_docx as _limit_check
            li, lw = _limit_check(docx_path)
            issues.extend(li)
            warnings.extend(lw)
        except Exception as e:
            warnings.append(f"[Limit Check Skipped] {e}")
        try:                                   # kết quả TBKQ so phiếu KQTN KQ-*.pdf của hồ sơ (AGENTS mục 4, 13)
            from Core.Tools.nguong import kqtn_qa as _kqtn_qa
            ki, kw = _kqtn_qa(docx_path)
            issues.extend(ki)
            warnings.extend(kw)
        except Exception as e:
            warnings.append(f"[Result Check Skipped] {e}")

    # QA chéo (người dùng yêu cầu 08/12/2026) — Core/Tools/qa_cheo.py: VN ↔ EN, TBKQ ↔ BCKQ ↔ phiếu Excel, ngưỡng EN 12469 /
    # SEFA / ISO 14644-1 / GMP / ISO 8573-1 + cột Đánh giá, giấy hiệu chuẩn, chỉ tiêu 9.1 = bảng kết quả (TBKQ); thứ tự
    # ngày, KQTN trễ hạn, số phiếu viện dẫn (BCKQ); số tem, ngày, nội dung kiểm tra (tem tủ)
    try:
        try:
            from . import qa_cheo as _qc
        except ImportError:
            from Core.Tools import qa_cheo as _qc
        if is_tem:
            ci, cw = _qc.check_seal(docx_path)
        elif is_bckq:
            ci, cw = _qc.check_bckq(docx_path)
        else:
            ci, cw = _qc.check_tbkq(docx_path)
        issues.extend(ci)
        warnings.extend(cw)
    except Exception as e:
        warnings.append(f"[Cross Check Skipped] {type(e).__name__}: {e}")

    # DOCX chứng thư cùng gốc tên PDF DocHub (người dùng chốt 16/12/2026, AGENTS mục 18)
    if not is_tem and not is_bckq:
        try:
            try:
                from . import docx_ten as _dt
            except ImportError:
                from Core.Tools import docx_ten as _dt
            issues.extend(_dt.check(docx_path))
            warnings.extend(_dt.r_orphan(docx_path))
        except Exception as e:
            warnings.append(f"[DOCX Name Skipped] {type(e).__name__}: {e}")

    # So với bản đã ban hành (đợt trước / cùng khách / form GĐV) — chỉ trình bày (AGENTS mục 4, người dùng 11/12/2026)
    if not is_tem:
        try:
            try:
                from . import so_ban_hanh as _sbh
            except ImportError:
                from Core.Tools import so_ban_hanh as _sbh
            si, sw = _sbh.qa_issues(docx_path)
            issues.extend(si)
            warnings.extend(sw)
        except Exception as e:
            warnings.append(f"[So Ban Hanh Skipped] {type(e).__name__}: {e}")

    # Sơ đồ draw.io sửa sau khi dựng DOCX -> DOCX đang chứa sơ đồ cũ (AGENTS 8C)
    if not is_tem:
        warnings.extend(check_layout_stale(docx_path))

    # Khoảng trắng trang < 20 % (AGENTS mục 3, 4) — đo trên PDF đã xuất của chính DOCX này
    if not is_tem:
        pdf = _pdf_of_docx(docx_path)
        if pdf is None:
            warnings.append("[Page Fill Skipped] chưa có PDF trong pdf\\ — xuất PDF rồi chạy lại final-check để kiểm khoảng trắng trang.")
        elif os.path.getmtime(pdf) + 1 < os.path.getmtime(docx_path):
            warnings.append("[Page Fill Skipped] PDF cũ hơn DOCX — xuất lại PDF rồi chạy lại final-check.")
        else:
            try:
                pi, pw = check_page_fill(pdf)
                issues.extend(pi)
                warnings.extend(pw)
            except Exception as e:
                warnings.append(f"[Page Fill Skipped] {e}")

    # QUY TẮC FORM GỐC (AGENTS mục 13, người dùng chốt 10/12/2026): TBKQ có form GĐV để sẵn -> bảng kết quả phải giống y
    # form ([Form Mismatch], [Form Limit Lost] — LỖI, không chép Z); lỗi QA khác trùng chữ / định dạng có sẵn của form
    # hạ thành cảnh báo [Form Text] (QA không được đè lên chữ nằm trong form) — Core/Tools/form_goc.py
    global _FORM_REF
    if not is_tem and not _FORM_REF:
        try:
            from Core.Tools import form_goc as _fg
            fe, fw, fpath = _fg.check_docx(docx_path)
            warnings.extend(fw)
            if fpath:
                _FORM_REF = True
                try:                                   # cùng loại lỗi có sẵn ở chính form -> không bắt sửa
                    import contextlib, io as _io
                    with contextlib.redirect_stdout(_io.StringIO()):
                        ref = check_single_docx(fpath, code=code)
                    ftags = {re.match(r"^\[[^\]]+\]", i).group(0) for i in ref.get("issues", []) if i.startswith("[")}
                except Exception:
                    ftags = set()
                finally:
                    _FORM_REF = False
                issues, soft = _fg.soften(issues, fpath, ftags, docx_path)
                warnings.extend(soft)
            issues.extend(fe)
        except Exception as e:
            warnings.append(f"[Form Check Skipped] {type(e).__name__}: {e}")

    # Ô chờ KQTN / số liệu (……… tô vàng) không chặn chép Z (người dùng chốt 05/12/2026: "hồ sơ nếu chưa đầy đủ
    # KQTN hoặc số liệu thì vẫn chép lên Z, nhưng highlight vàng các vị trí thiếu số liệu") -> trạng thái CHO_SO_LIEU;
    # bản hoàn tất (đủ KQTN) vẫn phải CLEAN.
    pending = [i for i in issues if i.startswith(PENDING_TAGS)]
    issues = [i for i in issues if not i.startswith(PENDING_TAGS)]
    _loc = lambda i: re.search(r" in (\S+ P#\d+)", i).group(1) if re.search(r" in (\S+ P#\d+)", i) else None
    lit = {_loc(i) for i in pending if i.startswith("[Yellow Highlight]")}
    for i in pending:
        if i.startswith("[Placeholder Found]") and _loc(i) not in lit:
            issues.append("[Pending Not Highlighted] " + i[len("[Placeholder Found] "):]
                          + " — ô thiếu số liệu phải tô vàng (AGENTS mục 13).")
    status = "ISSUES_FOUND" if issues else ("CHO_SO_LIEU" if pending else "CLEAN")
    if COMPACT:
        _print_compact(os.path.basename(docx_path), status, issues, pending, warnings)
    else:
        print(f"\n=== QA Check: {os.path.basename(docx_path)} [{status}] ===")
        for iss in issues:
            print(f"  [ERROR] {iss}")
        for iss in pending:
            print(f"  [PENDING] {iss}")
        for w in warnings:
            print(f"  [WARN]  {w}")
        print(f"  Placeholders ('……'/'...'): {len(dots)} paragraph(s)")
        for d in dots[:10]:
            print(f"    - {d}")
        print(f"  Yellow Highlights (<w:highlight>): {len(highlights)} paragraph(s)")
        for h in highlights[:10]:
            print(f"    - {h}")

    return {
        "file": docx_path,
        "status": status,
        "issues": issues,
        "pending": pending,
        "warnings": warnings,
        "dots": dots,
        "highlights": highlights,
    }


def test_open_word(targets: list[str], export_pdf: bool = False) -> bool:
    """Open each .docx in Word COM to check readability and actual page counts (Bẫy 11, 24, 27, 36). Returns True if all passed."""
    try:
        from Core.Exporters.pdf_exporter import avoid_label_printer
        avoid_label_printer()
    except Exception as _e:
        pass

    import win32com.client

    all_ok = True
    w = win32com.client.DispatchEx("Word.Application")
    w.Visible = False
    w.DisplayAlerts = 0
    try:
        for fpath in targets:
            abs_p = os.path.abspath(fpath)
            try:
                doc = w.Documents.Open(abs_p, ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False)
                doc.Repaginate()
                pages = doc.ComputeStatistics(2)  # wdStatisticPages = 2
                secs = doc.Sections.Count
                print(f"  [WORD OPEN OK] {os.path.basename(fpath)} -> Pages={pages}, Sections={secs}")
                if "bckq" in os.path.basename(fpath).lower():
                    for wp in doc.Paragraphs:
                        if "Người báo cáo" in wp.Range.Text:
                            lines = wp.Range.ComputeStatistics(1)
                            if lines > 1:
                                print(f"    [FAIL] 'Người báo cáo' wrapped into {lines} lines (expected 1 line)!")
                                all_ok = False
                            else:
                                print(f"    [PASS] 'Người báo cáo' is properly on a single line.")
                if export_pdf:
                    pdf_out = os.path.splitext(abs_p)[0] + ".check.pdf"
                    doc.SaveAs2(pdf_out, FileFormat=17)
                    print(f"    Exported PDF -> {pdf_out}")
                doc.Close(SaveChanges=False)
            except Exception as e:
                print(f"  [WORD OPEN FAILED] {os.path.basename(fpath)} -> {e}")
                all_ok = False
    finally:
        w.Quit()
    return all_ok




def check_pdf_with_upchungthu(targets: list[str], cert_date: str = None, add_bg: bool = False) -> bool:
    """Run UpChungThu comprehensive verification on PDF file(s). Returns True if all passed."""
    try:
        from Core.Services.upchungthu_bridge import process_tbkq_pdf, verify_tbkq_pdf, is_tbkq_file
    except Exception as e:
        print(f"  [Warning] Cannot load UpChungThu bridge: {e}")
        return False

    print("\n--- [UpChungThu QA] Verifying TBKQ Deliverable PDFs ---")
    pdf_targets = []
    for t in targets:
        if os.path.isdir(t):
            for root, _, files in os.walk(t):
                for f in sorted(files):
                    if f.lower().endswith(".pdf") and is_tbkq_file(f):
                        pdf_targets.append(os.path.join(root, f))
        elif t.lower().endswith(".pdf"):
            pdf_targets.append(t)

    if not pdf_targets:
        print("  No TBKQ PDF files found to verify.")
        return True

    # Cache theo file (kích thước + giờ sửa): UpChungThu đọc chữ mọi trang bằng PyPDF2 (139329: 16 PDF, 27 s) — PDF
    # không đổi thì lấy kết quả lần trước (08/12/2026). Chỉ khi chỉ kiểm (không chèn nền) và in gọn; cache 1 ngày.
    use_cache = COMPACT and not add_bg and os.environ.get("LAMKQ_QA_PDF_CACHE", "1") != "0"
    cache, cpath = ({}, _pdf_qa_cache_path(pdf_targets)) if use_cache else ({}, None)
    if cpath:
        try:
            with open(cpath, encoding="utf-8") as fh:
                cache = json.load(fh)
        except (OSError, ValueError):
            cache = {}
    now = time.time()
    all_ok, passed = True, []
    for p in pdf_targets:
        st = os.stat(p)
        key = f"{os.path.normcase(os.path.abspath(p))}|{st.st_size}|{int(st.st_mtime)}|{cert_date or ''}|" \
              f"{os.environ.get('LAMKQ_HEADER_NGAY', '')}"
        c = cache.get(key) if cpath else None
        if c and now - c.get("t", 0) < 86400:
            res = c["res"]
        else:
            res = process_tbkq_pdf(p, cert_date=cert_date, add_bg=add_bg, print_log=not COMPACT)
            if cpath:
                cache[key] = {"t": now, "res": {k: res.get(k) for k in ("status", "issues", "signers", "signer_status",
                                                                         "id_status", "page_status", "date_status")}}
        if res.get("status") != "OK":
            all_ok = False
            if COMPACT:
                insp, boss = res.get("signers") or ("?", "?")
                print(f"  ❌ {os.path.basename(p)}: {_short(', '.join(res.get('issues') or []) or 'ISSUES')} "
                      f"(mã: {res.get('id_status')}; ký: {res.get('signer_status')} GĐV={insp or '?'}; "
                      f"trang: {res.get('page_status')})")
        else:
            passed.append(os.path.basename(p))
    if COMPACT and passed:
        print(f"  ✅ {len(passed)} PDF đạt" + (f": {', '.join(passed)}" if len(passed) <= 6 else ""))
    if cpath:
        try:
            cache = {k: v for k, v in cache.items() if now - v.get("t", 0) < 86400}
            with open(cpath + ".tmp", "w", encoding="utf-8") as fh:
                json.dump(cache, fh, ensure_ascii=False, default=str)
            os.replace(cpath + ".tmp", cpath)
        except OSError:
            pass
    return all_ok


def _pdf_qa_cache_path(pdfs: list[str]) -> str:
    """<hồ sơ>\\ThucHien\\_checkpoint\\pdf_qa.json khi thư mục đó đã có (PDF trong <hồ sơ>\\pdf), không thì thư mục tạm."""
    import tempfile
    d = os.path.dirname(os.path.dirname(os.path.abspath(pdfs[0]))) if pdfs else ""
    ck = os.path.join(d, "ThucHien", "_checkpoint")
    if d and os.path.isdir(ck) and not d.lower().startswith("z:"):
        return os.path.join(ck, "pdf_qa.json")
    return os.path.join(tempfile.gettempdir(), "lamkq_pdf_qa.json")


def _log_final_check(target, code, rows, pending, has_issues) -> None:
    """Một dòng log chạy chung cho mỗi lần final-check (AGENTS mục 17) — không bao giờ đổi mã thoát."""
    try:
        try:
            from . import runlog
        except ImportError:
            from Core.Tools import runlog
        n = {}
        for _, st, iss in rows:
            k = "LỖI" if (st not in ("CLEAN", "CHO_SO_LIEU") or iss) else st
            n[k] = n.get(k, 0) + 1
        tags = sorted({m for _, _, iss in rows for x in iss for m in re.findall(r"\[[^\]]+\]", str(x))[:1]})
        kq = "final-check " + ", ".join(f"{k} {v}" for k, v in sorted(n.items()))
        if has_issues:
            kq += " — CÒN LỖI" + (f": {' '.join(tags[:8])}" if tags else " (Edoc / PDF)")
        thieu = [f"ô ……… tô vàng (chờ số liệu): {'; '.join(pending)}"] if pending else []
        runlog.ghi(runlog.code_of(code, target), "final-check", kq, con_thieu=thieu, files=[target])
    except Exception as e:  # noqa: BLE001
        print(f"[log] bỏ qua ({type(e).__name__}: {e})")


def main():
    parser = argparse.ArgumentParser(description="QA & Final Check Tool for QUATEST 3")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_fc = sub.add_parser("final-check", help="Run XML & rule verification on .docx file(s)")
    p_fc.add_argument("target", help="Path to .docx file or directory")
    p_fc.add_argument("--code", help="Expected profile code e.g. Q326D108033")
    p_fc.add_argument("--old", help="Comma-separated list of old strings to check against")
    p_fc.add_argument("--tat-ca", action="store_true",
                      help="thư mục hồ sơ: kiểm mọi DOCX (mặc định chỉ file kết quả trong TBKQ\\, ThucHien\\)")
    p_fc.add_argument("--day-du", action="store_true", help="in đủ từng dòng (mặc định gọn)")

    p_to = sub.add_parser("test-open", help="Open .docx file(s) in Word COM and verify page counts")
    p_to.add_argument("target", help="Path to .docx file or directory")
    p_to.add_argument("--export-pdf", action="store_true", help="Export .check.pdf for visual inspection")

    p_cp = sub.add_parser("check-pdf", help="Run UpChungThu error-checking on exported TBKQ PDF file(s)")
    p_cp.add_argument("target", help="Path to PDF file or directory")
    p_cp.add_argument("--date", help="Expected certificate date (dd/mm/yyyy)")
    p_cp.add_argument("--add-bg", action="store_true", help="Also apply background template if missing")
    p_cp.add_argument("--day-du", action="store_true", help="in đủ từng dòng (mặc định gọn)")

    p_pf = sub.add_parser("page-fill", help="Kiểm khoảng trắng mỗi trang PDF TBKQ/BCKQ < 20 %% vùng in (AGENTS mục 3)")
    p_pf.add_argument("target", help="PDF hoặc thư mục (hồ sơ / pdf\\)")
    p_pf.add_argument("--max", type=float, default=PAGE_BLANK_MAX, help="Tỉ lệ trống tối đa (mặc định 0.20)")

    p_zf = sub.add_parser("z-folder", help="Kiểm tên thư mục '<mã> - TBKQ', '<mã> - Thuc Hien' trên Z (AGENTS mục 0)")
    p_zf.add_argument("codes", nargs="+", help="6 số hồ sơ")
    p_zf.add_argument("--z", help="thư mục hồ sơ trên Z (khi tìm thấy nhiều)")

    args = parser.parse_args()
    global COMPACT
    COMPACT = not getattr(args, "day_du", False)
    if args.cmd == "z-folder":
        try:
            from . import ai_files
        except ImportError:
            from Core.Tools import ai_files
        rc = max(ai_files.cmd_check_z(c, args.z) for c in args.codes)
        sys.exit(1 if rc else 0)
    if args.cmd == "page-fill":
        if not check_page_fill_targets([args.target], args.max):
            sys.exit(1)
        return
    targets = []
    if os.path.isdir(args.target):
        for root, _, files in os.walk(args.target):
            for f in sorted(files):
                if args.cmd == "check-pdf":
                    if f.lower().endswith(".pdf") and not f.startswith("~$"):
                        try:
                            from ..Services.upchungthu_bridge import is_tbkq_file
                        except ImportError:
                            from Core.Services.upchungthu_bridge import is_tbkq_file
                        if is_tbkq_file(f):
                            targets.append(os.path.join(root, f))
                else:
                    if f.lower().endswith(".docx") and not f.startswith("~$"):
                        targets.append(os.path.join(root, f))
    else:
        targets.append(args.target)

    has_issues = False
    pending_files = []
    if args.cmd == "final-check" and is_dossier_dir(args.target) and not args.tat_ca:
        # Thư mục hồ sơ: chỉ file kết quả ngay trong TBKQ\ / ThucHien\ (AGENTS mục 1). Form, phiếu ghi chép / BBLM dạng
        # Word, hồ sơ cũ người dùng để trong thư mục hồ sơ (_Z, KQ Cu 2025, THUC HIEN -…) không phải kết quả — trước đây
        # kiểm cả, 139329 mất 67 s và in ~100 KB (08/12/2026).
        keep = [t for t in targets if is_result_docx(t, args.target)]
        if len(keep) < len(targets):
            print(f"(final-check: {len(keep)} DOCX kết quả trong TBKQ\\, ThucHien\\; bỏ qua {len(targets) - len(keep)} "
                  "DOCX khác — form / đầu vào / bản cũ; --tat-ca để kiểm cả)")
        targets = keep
    if args.cmd == "final-check":
        old_list = [x.strip() for x in args.old.split(",") if x.strip()] if args.old else []
        fc_rows = []
        for t in targets:
            res = check_single_docx(t, args.code, old_list)
            fc_rows.append((os.path.basename(t), res.get("status"), res.get("issues") or []))
            if res.get("status") not in ("CLEAN", "CHO_SO_LIEU") or res.get("issues"):
                has_issues = True
            elif res.get("status") == "CHO_SO_LIEU":
                pending_files.append(os.path.basename(t))
        # Edoc của hồ sơ (AGENTS mục 8A): BBLM / Ghi Chép, trang trắng, trang mang mã hồ sơ khác, hướng trang
        if os.path.isdir(args.target) and os.path.isdir(os.path.join(args.target, "TBKQ")):
            try:
                try:
                    from . import qa_cheo as _qc
                except ImportError:
                    from Core.Tools import qa_cheo as _qc
                ei, ew = _qc.check_dossier(args.target)
            except Exception as e:
                ei, ew = [], [f"[Edoc Check Skipped] {type(e).__name__}: {e}"]
            st = "ISSUES_FOUND" if ei else "CLEAN"
            if COMPACT and not ei and not ew:
                print("[CLEAN] Edoc + tính toán sẵn")
            else:
                print(f"\n=== QA Check: Edoc + tính toán sẵn [{st}] ===")
                for x in (_grouped(ei) if COMPACT else ei):
                    print(f"  [ERROR] {x}")
                for x in (_grouped(ew) if COMPACT else ew):
                    print(f"  [WARN]  {x}")
            has_issues = has_issues or bool(ei)
        # Also auto-check TBKQ PDFs if target is a dossier directory
        if os.path.isdir(args.target):
            pdf_dir = os.path.join(args.target, "pdf")
            if os.path.isdir(pdf_dir):
                pdf_ok = check_pdf_with_upchungthu([pdf_dir])
                if not pdf_ok:
                    has_issues = True
        if pending_files:
            print(f"\n[CHỜ SỐ LIỆU] {len(pending_files)} file còn ô ……… tô vàng (chờ KQTN / số liệu) — vẫn chép Z được, "
                  "liệt kê ô thiếu trong báo cáo cuối; đủ số liệu thì dựng lại tới CLEAN: " + "; ".join(pending_files))
        _log_final_check(args.target, args.code, fc_rows, pending_files, has_issues)
        if has_issues:
            sys.exit(1)
    elif args.cmd == "test-open":
        ok = test_open_word(targets, args.export_pdf)
        if not ok:
            sys.exit(1)
    elif args.cmd == "check-pdf":
        ok = check_pdf_with_upchungthu(targets, cert_date=args.date, add_bg=args.add_bg)
        # Khoảng trắng trang: cả TBKQ lẫn BCKQ (targets ở trên chỉ gồm TBKQ)
        ok = check_page_fill_targets([args.target]) and ok
        if not ok:
            sys.exit(1)


if __name__ == "__main__":
    main()
