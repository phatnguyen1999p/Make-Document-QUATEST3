# -*- coding: utf-8 -*-
r"""Nhận diện tính toán có sẵn do người dùng làm trong thư mục hồ sơ (người dùng yêu cầu 08/12/2026: "hồ sơ của t sẽ do
AI đọc OCR để thực hiện tính toán, các hồ sơ khác có thể có tính toán có sẵn … có thể còn thông tin từ hồ sơ cũ, nhận
nhầm tính toán có sẵn, nhưng thực ra là tính toán copy hồ sơ khác và số liệu là của hồ sơ khác (nhận diện bằng số hồ
sơ, ngày tạo)"; AGENTS mục 11).

Mỗi file Excel (xlsx / xlsm / xls) và PDF tên kiểu tính toán / kết quả đo trong thư mục hồ sơ (Input; thêm Z với
``--z``) -> một kết luận:

  LOẠI         không dùng số liệu của file: chỉ mang mã hồ sơ khác (ô, header, tên sheet, tên file), hoặc lưu lần
               cuối trước ngày đo (số liệu không thể của hồ sơ này). Tính lại từ scan (OCR); muốn dùng thì hỏi người dùng.
  KIỂM TRA     dùng được sau khi soát: còn mã hồ sơ khác lẫn mã hồ sơ này (thông tin hồ sơ cũ sót), header ghi ngày
               trước ngày đo, không có mã hồ sơ nào, tên đơn vị khác khách hàng, dữ liệu máy không có ngày đo, file tạo
               trước hồ sơ mà không mang mã hồ sơ này. Soát 2 – 3 số mốc với scan; không chép thông tin cũ sang kết quả.
  ĐÃ GHI NHẬN  mã lạ đã được nêu trong script / YAML của hồ sơ (vd "khung chép từ hồ sơ Q326D112119"), hoặc người dùng
               đã duyệt: ``tinh_toan_san: {<tên file>: <quyết định, ngày>}`` ở đầu ``HoSo/<6 số>.yaml``.
  DÙNG ĐƯỢC    mang mã hồ sơ này, không mã lạ, lưu sau ngày đo (vẫn soát số mốc — AGENTS mục 11).

Mã khác loại (vd giấy hiệu chuẩn ``Q326C032208`` trong hồ sơ ``Q326D…``) không tính là hồ sơ khác. Không xét: phiếu
tính toán AI dựng (``ThucHien\<mã> - … TinhToan….xlsx`` — QA chéo kiểm), ``_checkpoint``, ``_optimized``, ``pdf\``,
Edoc, ``_backup…``, thư mục ảnh, thư mục mang mã hồ sơ khác / năm cũ (form — mục 13).

Nhanh, gọn (người dùng: "tối ưu thuật toán để giảm thời gian chạy, và tiết kiệm Token"): Excel đọc thẳng XML trong
file zip (chuỗi, header / footer, tên sheet, docProps) — không mở bằng openpyxl / Excel, không nạp Core; PDF lấy lớp
chữ 2 trang đầu, PDF scan gom một lần OCR phần trên trang 1; kết quả lưu ``ThucHien\_checkpoint\tinh_toan_san.json``
theo kích thước + giờ sửa (lần sau không đọc lại). Mặc định chỉ in file cần soát (một dòng / file).

    python Core/Tools/tinh_toan_san.py <6 số | thư mục hồ sơ | file> [--z] [--ngay-do dd/mm/yyyy[,…]]
                                       [--pyc dd/mm/yyyy] [--khach "<tên>"] [--day-du] [--json]
Ngày đo / ngày PYC / khách tự lấy từ ``HoSo/<6 số>*.yaml``, không có thì từ Table 0 TBKQ VN / BCKQ đã dựng.
Mã thoát 1 khi có file LOẠI mà script / YAML hồ sơ đang dùng.
"""
from __future__ import annotations

import datetime as dt
import glob
import html
import json
import os
import re
import sys
import unicodedata
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

CACHE_NAME = "tinh_toan_san.json"
CACHE_VER = 3
Z_ROOT = os.environ.get("LAMKQ_Z_ROOT", r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026")
# Hồ sơ MTLĐ 2026 nằm ở `<...>\1.Ho So Moi Truong\1.Môi trường lao động\2026` (AGENTS mục 0 (a), 16/12/2026)
Z_SUBDIRS = ("", "0.VIMCERTS078", "0.1.Tân Hiệp",
             os.path.join("..", "1.Môi trường lao động", os.path.basename(Z_ROOT)))

CODE_RE = re.compile(r"Q3\s?\d{2}\s?([A-D])\s?(\d{6})(?!\d)")
CODE_SUB = re.compile(r"Q3\s?\d{2}\s?[A-D]\s?\d{6}")
NUM_RE = re.compile(r"(?<![\d.,/])(\d{5,6})(?![\d.,/])")      # số hồ sơ 6 số (hoặc 5 số bỏ số 0 đầu) trong tên
DMY_RE = re.compile(r"(?<!\d)(\d{1,2})[/.-](\d{1,2})[/.-](20\d{2})(?!\d)")
YMD_RE = re.compile(r"(?<!\d)(20\d{2})[/.-](\d{1,2})[/.-](\d{1,2})(?!\d)")
DMY2_RE = re.compile(r"(?<![\d/.-])(\d{1,2})/(\d{1,2})/(\d{2})(?![\d/.-])")
STAMP_RE = re.compile(r"(?<![\d/.-])(\d{1,2})[/.-](\d{1,2})[/.-](20\d{2}|\d{2})(?![\d/.-])[ T]+\d{1,2}:\d{2}")  # ngày + giờ = bản ghi máy
CALC_NAME_RE = re.compile(r"tinh ?toan|tinhtoan|tinh_toan|\bcalc|ket qua do|\bkq do\b|tong ?hop|6channel|database"
                          r"|data ?do|so lieu")
CALC_ONLY_RE = re.compile(r"tinh ?toan|tinhtoan|tinh_toan|tinh ?phong|\bcalc")   # bảng tính người dùng (không phải file máy)
DEVICE_RE = re.compile(r"6channel|database|aerotrak|lasair|testo|\bdata\b|export|tong ?hop")
FORM_NAME_RE = re.compile(r"bien ban|bblm|yeu cau|\bpyc\b|yctn|bao gia|quotation|\bbm\.? ?vs\b|ke hoach|danh sach"
                          r"|de cuong|hop dong|hoa don|payment|\bpo\b|\btbkq\b|\bbckq\b|tem tu")  # biểu mẫu, không phải tính toán
DEVICE_OLD_DAYS = 60       # dữ liệu máy cũ hơn ngày đo quá số ngày này -> của lần đo khác (lệch ít hơn: đồng hồ máy / đợt khác)
SKIP_DIR_RE = re.compile(r"^(?:_checkpoint|_optimized|pdf|edoc|_backup.*|_form.*|claude - work|thumbs)$")
OLD_DIR_RE = re.compile(r"\b(?:kq ?cu|cu|old|nam truoc|nam cu)\b|\b20(?:1\d|2[0-5])\b")
PHOTO_DIR_RE = re.compile(r"\b(?:photo|photos|anh|hinh|image|images|use|used)\b")
OWN_ORG_RE = re.compile(r"quatest|tieu chuan do luong|ky thuat tieu chuan|tong cuc|uy ban tieu chuan")
COMPANY_RE = re.compile(r"\b(?:cong ty|chi nhanh|benh vien|nha may|company|co\.?,? ?ltd|corporation|jsc)\b")
COMPANY_HINT = re.compile(r"(?i)c[oô]ng ty|chi nh|b[eệ]nh vi|nh[aà] m[aá]y|compan|ltd|corp|jsc")


# ---------------------------------------------------------------------------------------------------------------
def fold(s: str) -> str:
    s = unicodedata.normalize("NFD", s or "")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").replace("đ", "d").replace("Đ", "D")
    return re.sub(r"\s+", " ", s.lower()).strip()


def _d(s) -> dt.date | None:
    if isinstance(s, dt.datetime):
        return s.date()
    if isinstance(s, dt.date):
        return s
    t = str(s or "").strip()
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", t) or None
    try:
        if m:
            return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})", t)
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else None
    except ValueError:
        return None


def fmt(d) -> str:
    d = _d(d)
    return d.strftime("%d/%m/%Y") if d else "?"


def dates_in(text: str, us: bool = False, limit: int = 400, short: bool = False) -> list[str]:
    """Ngày trong chữ -> ['yyyy-mm-dd', …]. ``us=True`` (dữ liệu máy đo, có thể mm/dd/yyyy) thêm cả cách đọc kia;
    ``short=True`` nhận cả năm 2 chữ số (máy đo xuất ``19/11/25``)."""
    out = set()
    if short:
        for m in DMY2_RE.finditer(text or ""):
            a, b, y = (int(x) for x in m.groups())
            for mo, da in ((b, a), (a, b)) if us else ((b, a),):
                try:
                    out.add(dt.date(2000 + y, mo, da).isoformat())
                except ValueError:
                    pass
            if len(out) >= limit:
                return sorted(out)
    for m in DMY_RE.finditer(text or ""):
        a, b, y = (int(x) for x in m.groups())
        for mo, da in ((b, a), (a, b)) if us else ((b, a),):
            try:
                out.add(dt.date(y, mo, da).isoformat())
            except ValueError:
                pass
        if len(out) >= limit:
            return sorted(out)
    for m in YMD_RE.finditer(text or ""):
        try:
            out.add(dt.date(*(int(x) for x in m.groups())).isoformat())
        except ValueError:
            pass
        if len(out) >= limit:
            break
    return sorted(out)


def stamps_in(text: str, limit: int = 200) -> list[str]:
    """Ngày của các bản ghi 'ngày giờ' (dữ liệu máy dán vào bảng tính) — cả 2 cách đọc dd/mm, mm/dd."""
    out = set()
    for m in STAMP_RE.finditer(text or ""):
        a, b, y = (int(x) for x in m.groups())
        y = y + 2000 if y < 100 else y
        for mo, da in ((b, a), (a, b)):
            try:
                out.add(dt.date(y, mo, da).isoformat())
            except ValueError:
                pass
        if len(out) >= limit:
            break
    return sorted(out)


def _utc_local(s: str | None) -> str | None:
    """'2026-11-13T07:58:33Z' (docProps, giờ UTC) -> ngày theo giờ VN."""
    if not s:
        return None
    try:
        t = dt.datetime.fromisoformat(s.replace("Z", "+00:00"))
        return (t + dt.timedelta(hours=7)).date().isoformat() if t.tzinfo else t.date().isoformat()
    except ValueError:
        return None


def _pdf_date(s: str | None) -> str | None:
    m = re.match(r"D:(\d{4})(\d{2})(\d{2})", s or "")
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}" if m else None


def numbers_in(name: str, code6: str) -> tuple[bool, list[str]]:
    """Mã / số hồ sơ trong một tên -> (có số hồ sơ này, [số hồ sơ khác]); so theo giá trị (96547 = 096547)."""
    nums = [m[1] for m in CODE_RE.findall(name)] + NUM_RE.findall(CODE_SUB.sub(" ", name))
    return any(int(n) == int(code6) for n in nums), sorted({n.zfill(6) for n in nums if int(n) != int(code6)})


def code_of(path: str) -> str:
    """6 số hồ sơ từ tên thư mục (``Input\\<6 số>``, thư mục Z ``Q326D<6 số> - …``)."""
    b = os.path.basename(os.path.normpath(path))
    m = CODE_RE.search(b)
    if m:
        return m.group(2)
    m = re.match(r"(\d{6})(?!\d)", b)
    return m.group(1) if m else ""


# ---------------------------------------------------------------------------------------------------------------
# Đọc file (nhanh: XML trong zip / lớp chữ PDF)
# ---------------------------------------------------------------------------------------------------------------
def _blank() -> dict:
    return dict(text="", header="", sheets=[], created=None, modified=None, creator="", last_by="")


def _read_part(z, name: str, head: int = 2_000_000) -> tuple[str, str]:
    """-> (đầu phần XML, 64 KB cuối); phần lớn (dữ liệu máy) giải nén theo luồng, không giữ hết trong bộ nhớ."""
    with z.open(name) as fh:
        h = fh.read(head).decode("utf-8", "ignore")
        tail = h[-65536:]
        while True:
            chunk = fh.read(4_000_000)
            if not chunk:
                break
            tail = (tail + chunk.decode("utf-8", "ignore"))[-65536:]
    return h, tail


def read_xlsx(path: str) -> dict:
    out = _blank()
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if "docProps/core.xml" in names:
            core = z.read("docProps/core.xml").decode("utf-8", "ignore")

            def g(tag):
                m = re.search(rf"<{tag}[^>]*>([^<]*)<", core)
                return m.group(1) if m else None
            out.update(created=_utc_local(g("dcterms:created")), modified=_utc_local(g("dcterms:modified")),
                       creator=g("dc:creator") or "", last_by=g("cp:lastModifiedBy") or "")
        parts = []
        if "xl/sharedStrings.xml" in names:
            parts += re.findall(r"<t[^>]*>([^<]*)</t>", _read_part(z, "xl/sharedStrings.xml", 5_000_000)[0])
        if "xl/workbook.xml" in names:
            out["sheets"] = re.findall(r'<sheet [^>]*name="([^"]*)"', z.read("xl/workbook.xml").decode("utf-8", "ignore"))
        hdr = []
        for n in sorted(names):
            if n.startswith("xl/worksheets/") and n.endswith(".xml"):
                x, tail = _read_part(z, n)
                i = tail.rfind("<headerFooter")
                if i >= 0:
                    hf = tail[i:tail.find("</headerFooter>", i) + 15]
                    hdr.append(re.sub(r"&amp;[A-Za-z]|&amp;&quot;[^&]*&quot;|&amp;\d+|<[^>]+>", " ", hf))
                if "<is>" in x:                                   # chuỗi ghi thẳng trong ô (openpyxl, máy đo xuất)
                    parts += re.findall(r"<is><t[^>]*>([^<]*)</t></is>", x)[:3000]
        out["header"] = html.unescape(" | ".join(hdr))
        out["text"] = html.unescape("\n".join(parts))
    return out


def read_xls(path: str) -> dict:
    out = _blank()
    with open(path, "rb") as fh:
        head = fh.read(4096)
    if head[:4] != b"\xd0\xcf\x11\xe0":                           # không phải xls thật: HTML / XML 2003 / chữ máy xuất
        with open(path, "rb") as fh:
            data = fh.read(8_000_000)
        enc = "utf-16" if data[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8"
        data = data.decode(enc, "ignore")
        if data.lstrip()[:1] == "<":
            data = re.sub(r"\n\s*\n+", "\n", html.unescape(re.sub(r"<[^>]+>", "\n", data)))
        else:
            out["export"] = True                                   # file chữ do máy đo xuất (TSI, testo…) đổi đuôi .xls
        out["text"] = data
        return out
    import xlrd
    wb = xlrd.open_workbook(path, on_demand=True)
    parts = []
    for i in range(wb.nsheets):
        sh = wb.sheet_by_index(i)
        out["sheets"].append(sh.name)
        for r in range(min(sh.nrows, 400)):
            parts += [str(c.value) for c in sh.row(r) if c.ctype == 1]
        wb.unload_sheet(i)
    out["text"] = "\n".join(parts)
    return out


def read_pdf(path: str) -> dict:
    out = _blank()
    import fitz
    with fitz.open(path) as doc:
        md = doc.metadata or {}
        out.update(created=_pdf_date(md.get("creationDate")), modified=_pdf_date(md.get("modDate")),
                   creator=md.get("creator") or md.get("producer") or "")
        txt = "\n".join(doc[i].get_text() for i in range(min(2, doc.page_count)))
        out["text"] = txt
        out["need_ocr"] = bool(doc.page_count) and len(re.sub(r"\s", "", txt)) < 40
        out["header"] = " | ".join(ln for ln in txt.splitlines()[:25]
                                   if re.search(r"\b(?:ngay|date|so|no)\b", fold(ln)))
    return out


def read_file(path: str) -> dict:
    fl = path.lower()
    if fl.endswith(".pdf"):
        return read_pdf(path)
    if zipfile.is_zipfile(path):
        return read_xlsx(path)
    return read_xls(path)


def _ocr_pdfs(paths: list[str]) -> dict[str, str]:
    """OCR phần trên (40 %) trang 1 các PDF scan — một lần gọi Windows OCR cho cả loạt."""
    if not paths:
        return {}
    import shutil
    import tempfile
    import fitz
    from Core.Tools.scan_splitter import ocr_images_batch
    tmp = tempfile.mkdtemp(prefix="tts_")
    imgs = {}
    try:
        for p in paths:
            with fitz.open(p) as doc:
                r = doc[0].rect
                pix = doc[0].get_pixmap(clip=fitz.Rect(r.x0, r.y0, r.x1, r.y0 + r.height * .4), dpi=150)
                f = os.path.abspath(os.path.join(tmp, f"{len(imgs)}.png"))
                pix.save(f)
                imgs[os.path.normcase(f)] = p
        res = ocr_images_batch([k for k in imgs])
        return {imgs[os.path.normcase(k)]: v for k, v in (res or {}).items() if os.path.normcase(k) in imgs}
    except Exception as e:                                         # noqa: BLE001
        print(f"[Tính toán sẵn] OCR lỗi ({type(e).__name__}: {e}) — PDF scan chỉ xét tên file / ngày")
        return {}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def facts_of(path: str, raw: dict) -> dict:
    """Rút gọn những gì cần để kết luận (lưu cache — không giữ nguyên văn file)."""
    text, header = raw.get("text", ""), raw.get("header", "")
    is_xl = not path.lower().endswith(".pdf")
    codes: dict[str, list[str]] = {}                               # "D096547" -> nơi gặp

    def add(m, where):
        k = m.group(1) + m.group(2)
        codes.setdefault(k, [])
        if where not in codes[k]:
            codes[k].append(where)

    for m in CODE_RE.finditer(header):
        add(m, "header")
    for m in CODE_RE.finditer(text):
        add(m, "ô" if is_xl else "nội dung")
    for s in raw.get("sheets", []):
        for m in CODE_RE.finditer(s):
            add(m, "tên sheet")
    base = os.path.splitext(os.path.basename(path))[0]
    for m in CODE_RE.finditer(base):
        add(m, "tên file")
    fname_nums = sorted({n.zfill(6) for n in NUM_RE.findall(CODE_SUB.sub(" ", base))} - {k[1:] for k in codes})
    comps = []
    for seg in re.split(r"[\n|;]| {3,}", text[:300_000]):
        if 8 < len(seg) < 160 and COMPANY_HINT.search(seg):
            f = fold(seg)
            if COMPANY_RE.search(f) and not OWN_ORG_RE.search(f) and f not in comps:
                comps.append(f)
    hdr_part = " ".join(re.findall(r"(?:Ngày|Ngay|NGÀY|Date|ngày)[^|]{0,30}", header)) or header
    fb = fold(base)
    device = not CALC_ONLY_RE.search(fb) and bool(DEVICE_RE.search(fb) or raw.get("export")
                                                  or re.search(r"(?i)\bserial\b|\bS/N\b|\bmodel\s*:", text[:3000]))
    return dict(
        v=CACHE_VER, kind="pdf" if not is_xl else "excel", codes=codes, fname_nums=fname_nums,
        created=raw.get("created"), modified=raw.get("modified"),
        mtime=dt.date.fromtimestamp(os.path.getmtime(path)).isoformat(),
        hdr_dates=dates_in(hdr_part, limit=20), dates=dates_in(text, us=True, short=device), stamps=stamps_in(text),
        device=device, companies=comps[:6], error=raw.get("error"), ocr=bool(raw.get("ocr")),
    )


# ---------------------------------------------------------------------------------------------------------------
# Tìm file, cache
# ---------------------------------------------------------------------------------------------------------------
def _is_ai_output(rel: str, code6: str) -> bool:
    """Phiếu do code dựng: ``<mã> - [n - | KNn - ]TinhToan<Loại>.xlsx`` trong thư mục ThucHien / ``<mã> - Thuc Hien``
    (kể cả ThucHien của từng đợt, vd ``Dot8\\ThucHien``)."""
    parts = rel.replace("\\", "/").lower().split("/")
    if len(parts) >= 2 and (parts[-2] == "thuchien" or re.search(r"(?:^|[ -])(thuc ?hien)$", fold(parts[-2]))):
        return re.fullmatch(rf"q3\d{{2}}[a-d]{code6}( - [\w ]{{1,6}})? - tinhtoan\w+\.(xlsx|pdf)", parts[-1]) is not None
    return False


def find_files(base: str, code6: str) -> tuple[list[str], list[str]]:
    """-> (file cần xét, thư mục bỏ qua vì là form / hồ sơ khác / năm cũ)."""
    out, skipped = [], []
    base = os.path.normpath(base)
    for dp, dns, fns in os.walk(base):
        rel_dir = os.path.relpath(dp, base)
        depth = 0 if rel_dir == "." else rel_dir.count(os.sep) + 1
        keep = []
        for d in dns:
            fd = fold(d)
            if SKIP_DIR_RE.match(fd) or depth >= 4 or PHOTO_DIR_RE.search(fd):
                continue
            own, other = numbers_in(d, code6)
            if (other and not own) or OLD_DIR_RE.search(fd):       # form / hồ sơ khác / năm cũ (mục 13)
                skipped.append(d if rel_dir == "." else os.path.join(rel_dir, d))
                continue
            keep.append(d)
        dns[:] = keep
        for f in fns:
            if f.startswith("~$"):
                continue
            fl = f.lower()
            p = os.path.join(dp, f)
            if _is_ai_output(os.path.relpath(p, base), code6):
                continue
            ff = fold(f)
            if FORM_NAME_RE.search(ff):
                continue
            if fl.endswith((".xlsx", ".xlsm", ".xls")) or (fl.endswith(".pdf") and CALC_NAME_RE.search(ff)):
                out.append(p)
    return sorted(out), skipped


def _on_z(p: str) -> bool:
    return os.path.abspath(p).lower().startswith(Z_ROOT.lower())


def _cache_path(code6: str, bases: list[str]) -> str:
    """ThucHien\\_checkpoint của hồ sơ Input (chỉ khi đã có — không tạo thư mục ở hồ sơ chưa dựng, không ghi lên Z);
    không có thì thư mục tạm."""
    for b in [x for x in bases if os.path.isdir(x) and not _on_z(x)] + [os.path.join(ROOT, "Input", code6)]:
        ck = os.path.join(b, "ThucHien", "_checkpoint")
        if os.path.isdir(ck):
            return os.path.join(ck, CACHE_NAME)
    import tempfile
    return os.path.join(tempfile.gettempdir(), f"lamkq_{code6}_{CACHE_NAME}")


def scan_files(paths: list[str], code6: str, bases: list[str]) -> dict[str, dict]:
    cp = _cache_path(code6, bases)
    try:
        with open(cp, encoding="utf-8") as fh:
            cache = json.load(fh)
    except (OSError, ValueError):
        cache = {}
    res, raws = {}, {}
    for p in paths:
        try:
            st = os.stat(p)
        except OSError:
            continue
        c = cache.get(os.path.normcase(os.path.abspath(p)))
        if c and c.get("size") == st.st_size and c.get("mt") == int(st.st_mtime) and c["facts"].get("v") == CACHE_VER:
            res[p] = c["facts"]
            continue
        try:
            raws[p] = read_file(p)
        except Exception as e:                                     # noqa: BLE001 — file hỏng / đang mở
            raws[p] = dict(_blank(), error=f"{type(e).__name__}: {str(e)[:80]}")
    scans = [p for p, r in raws.items() if r.get("need_ocr")]
    if scans and os.environ.get("LAMKQ_TTS_OCR", "1") != "0":
        for p, t in _ocr_pdfs(scans).items():
            raws[p].update(text=t, header=t, ocr=True)
    for p, raw in raws.items():
        st = os.stat(p)
        res[p] = facts_of(p, raw)
        cache[os.path.normcase(os.path.abspath(p))] = dict(size=st.st_size, mt=int(st.st_mtime), facts=res[p])
    if raws:
        try:
            with open(cp + ".tmp", "w", encoding="utf-8") as fh:
                json.dump(cache, fh, ensure_ascii=False)
            os.replace(cp + ".tmp", cp)
        except OSError:
            pass
    return res


# ---------------------------------------------------------------------------------------------------------------
# Ngữ cảnh hồ sơ (ngày đo, PYC, khách, loại mã) — không nạp Core
# ---------------------------------------------------------------------------------------------------------------
def _yaml_light(path: str) -> dict:
    """HoSo YAML, bỏ qua thẻ (!in, !draft_params…) — không đọc file đầu vào."""
    import yaml

    class L(yaml.SafeLoader):
        pass

    L.add_multi_constructor("!", lambda loader, suffix, node: None)
    with open(path, encoding="utf-8") as fh:
        return yaml.load(fh, Loader=L) or {}                       # noqa: S506 — SafeLoader con


def docx_ctx(path: str, code6: str) -> dict:
    """Table 0 TBKQ VN / BCKQ (đọc XML): ngày giám định / thực hiện, ngày PYC, đơn vị, chữ loại mã hồ sơ."""
    out = dict(dates=[], pyc=None, client="", letter="")
    with zipfile.ZipFile(path) as z:
        x = z.read("word/document.xml").decode("utf-8", "ignore")
    x = re.sub(r"<w:instrText[^>]*>[^<]*</w:instrText>", "", x)
    x = x.replace("</w:tc>", " ¦ ").replace("</w:tr>", "\n¶\n").replace("</w:p>", " ")
    txt = html.unescape(re.sub(r"<[^>]+>", "", x))
    m = re.search(rf"Q3\s?\d{{2}}\s?([A-D])\s?{code6}(?!\d)", txt)
    out["letter"] = m.group(1) if m else ""
    for row in txt.split("¶")[:40]:
        f = fold(row)
        if "thoi gian" in f and not out["dates"]:
            out["dates"] = dates_in(row)
        elif "yeu cau" in f and ("giay" in f or "phieu" in f) and not out["pyc"]:
            ds = dates_in(row)
            out["pyc"] = ds[0] if ds else None
        elif re.match(r"^\W*(?:\d+\.\s*)?(?:ten\s+)?don vi", f) and not out["client"]:
            cells = [c.strip() for c in row.split("¦") if c.strip() and c.strip() != ":"]
            out["client"] = cells[-1] if len(cells) > 1 else ""
    return out


def dossier_context(code6: str, bases: list[str] | None = None) -> dict:
    ctx = dict(dates=[], pyc=None, client="", letter="", approved={}, notes_text="", source="")
    texts = []
    yamls = sorted(glob.glob(os.path.join(ROOT, "HoSo", f"{code6}.yaml")) +
                   glob.glob(os.path.join(ROOT, "HoSo", f"{code6} - *.yaml")))
    for y in yamls:
        try:
            with open(y, encoding="utf-8") as fh:
                texts.append(fh.read())
            data = _yaml_light(y)
        except Exception:                                          # noqa: BLE001
            continue
        ctx["approved"].update({str(k): str(v) for k, v in (data.get("tinh_toan_san") or {}).items()})
        c = data.get("cau_hinh") or {}
        for k in ("dates", "inspection_dates", "sample_dates"):
            ctx["dates"] += [x for x in (c.get(k) or []) if _d(x)]
        for k in ("sample_date", "ngay_do"):
            if _d(c.get(k)):
                ctx["dates"].append(c[k])
        ctx["pyc"] = ctx["pyc"] or (c.get("reg_date") if _d(c.get("reg_date")) else None)
        cl = c.get("client")
        ctx["client"] = ctx["client"] or (cl.get("name_vn") if isinstance(cl, dict) else "") or c.get("client_vn") or ""
        ctx["source"] = ctx["source"] or os.path.basename(y)
    for s in sorted(set(glob.glob(os.path.join(ROOT, f"*_{code6}*.py")))):
        try:
            with open(s, encoding="utf-8") as fh:
                texts.append(fh.read())
        except OSError:
            pass
    ctx["notes_text"] = "\n".join(texts)
    m = re.search(rf"Q3\s?\d{{2}}\s?([A-D])\s?{code6}(?!\d)", ctx["notes_text"])
    ctx["letter"] = m.group(1) if m else ""
    if not ctx["dates"] or not ctx["letter"]:                       # Table 0 TBKQ VN / BCKQ đã dựng
        docs = []
        for b in [x for x in (bases or []) + [os.path.join(ROOT, "Input", code6)] if os.path.isdir(x)]:
            docs += sorted(glob.glob(os.path.join(b, "*TBKQ*", "TBKQ - viet*.docx")))
            docs += sorted(glob.glob(os.path.join(b, "*hu*ien*", "BCKQ*.docx")))
        for f in docs:
            if os.path.basename(f).startswith("~$"):
                continue
            try:
                t0 = docx_ctx(f, code6)
            except Exception:                                      # noqa: BLE001
                continue
            ctx["letter"] = ctx["letter"] or t0["letter"]
            if not ctx["dates"] and t0["dates"]:
                ctx.update(dates=t0["dates"], source=os.path.basename(f))
                ctx["pyc"] = ctx["pyc"] or t0["pyc"]
                ctx["client"] = ctx["client"] or t0["client"]
            if ctx["dates"] and ctx["letter"]:
                break
    ctx["dates"] = sorted({_d(x) for x in ctx["dates"] if _d(x)})
    ctx["pyc"] = _d(ctx["pyc"])
    return ctx


def _tokens(s: str) -> set[str]:
    stop = {"cong", "ty", "tnhh", "co", "phan", "chi", "nhanh", "tai", "viet", "nam", "company", "limited", "ltd",
            "joint", "stock", "the", "of", "va", "and", "mot", "thanh", "vien", "jsc", "corporation", "tinh", "pho"}
    return {w for w in re.findall(r"[a-z0-9]+", fold(s)) if len(w) > 1 and w not in stop}


# ---------------------------------------------------------------------------------------------------------------
# Kết luận
# ---------------------------------------------------------------------------------------------------------------
ORDER = {"LOẠI": 0, "KIỂM TRA": 1, "ĐÃ GHI NHẬN": 2, "DÙNG ĐƯỢC": 3}


def verdict(path: str, f: dict, code6: str, ctx: dict, rel: str = "") -> tuple[str, list[str], list[str]]:
    """-> (mức, lý do, ghi chú)."""
    reasons, notes = [], []
    letter = ctx.get("letter") or next((k[0] for k in f["codes"] if k[1:] == code6), "D")
    own = any(k[1:] == code6 for k in f["codes"]) or any(int(n) == int(code6) for n in f["fname_nums"])
    foreign, other_kind = {}, []
    for k, w in f["codes"].items():
        if k[1:] == code6:
            continue
        if k[0] != letter:                                          # vd giấy hiệu chuẩn Q326C… trong hồ sơ Q326D…
            other_kind.append(f"Q3…{k}")
            continue
        foreign[k[1:]] = w
    for n in f["fname_nums"]:
        if int(n) != int(code6) and n not in foreign:
            foreign[n] = ["tên file"]
    own_dir = numbers_in(os.path.dirname(rel), code6)[0]
    first = ctx["dates"][0] if ctx["dates"] else None
    modified = _d(f.get("modified")) or _d(f.get("mtime"))
    created = _d(f.get("created"))
    fdates = {d for d in (_d(x) for x in f["dates"]) if d}
    hit = any(abs((d - m).days) <= 1 for d in fdates for m in ctx["dates"])
    fx = "; ".join(f"{c} ({', '.join(w)})" for c, w in sorted(foreign.items()))
    dev_miss = bool(f["device"] and fdates and first and not hit)
    dev_old = dev_miss and max(fdates) < first - dt.timedelta(days=DEVICE_OLD_DAYS)
    ds = ", ".join(fmt(d) for d in sorted(fdates)[-3:])
    level = "DÙNG ĐƯỢC"
    if foreign and not own:
        level = "LOẠI"
        reasons.append(f"chỉ mang số hồ sơ khác {fx} — tính toán chép từ hồ sơ khác")
    elif foreign:
        reasons.append(f"còn số hồ sơ khác {fx} lẫn số hồ sơ này — thông tin hồ sơ cũ sót")
    if dev_old:
        level = "LOẠI"
        reasons.append(f"dữ liệu máy ghi ngày {ds}, trước ngày đo {fmt(first)} hơn {DEVICE_OLD_DAYS} ngày — "
                       "dữ liệu của lần đo khác")
    elif dev_miss:
        reasons.append(f"dữ liệu máy ghi ngày {ds}, khác ngày đo {', '.join(fmt(d) for d in ctx['dates'][:3])} — "
                       "đồng hồ máy lệch hay đợt đo khác: đối chiếu giờ trên phiếu ghi chép")
    elif hit:
        pass
    elif not f["device"] and f.get("stamps") and first and not any(
            abs((_d(s) - m).days) <= 1 for s in f["stamps"] for m in ctx["dates"]):
        reasons.append(f"còn bản ghi máy ngày {', '.join(fmt(s) for s in f['stamps'][-3:])}, không trùng ngày đo — "
                       "số liệu hồ sơ / đợt khác sót trong bảng tính?")
    if first and modified and modified < first and not hit and not dev_miss:
        if own:                                                     # biểu mẫu / kế hoạch mang số hồ sơ, điền trước
            reasons.append(f"lưu lần cuối {fmt(modified)}, trước ngày đo {fmt(first)} — chưa có số liệu đo của hồ sơ")
        else:
            level = "LOẠI"
            reasons.append(f"lưu lần cuối {fmt(modified)}, trước ngày đo {fmt(first)} — số liệu không thể của hồ sơ này")
    if first:
        old = sorted({d for d in (_d(x) for x in f["hdr_dates"]) if d and d < first - dt.timedelta(days=1)
                      and (not ctx["pyc"] or d < ctx["pyc"])})
        if old:
            reasons.append(f"header ghi ngày {', '.join(fmt(d) for d in old[:3])} trước ngày đo {fmt(first)}")
    if not own and not foreign:
        if hit:
            notes.append("không có mã hồ sơ — ngày dữ liệu trùng ngày đo")
        elif dev_miss:
            pass                                                     # đã nêu ở trên
        elif own_dir:
            notes.append("không có mã trong file (thư mục mang số hồ sơ này)")
        elif f["kind"] == "pdf":
            notes.append("không có mã hồ sơ (phiếu in / scan)")
        else:
            reasons.append("không có mã hồ sơ nào trong file — chưa xác định được của hồ sơ nào")
    ref = ctx["pyc"] or first
    if created and ref and created.year >= 2010 and created < ref - dt.timedelta(days=1):   # < 2010: ngày của mẫu Excel
        (notes if (own or own_dir or hit) else reasons).append(f"tạo {fmt(created)}, trước hồ sơ (chép từ file cũ)")
    if ctx["client"] and f["companies"]:
        ct = _tokens(ctx["client"])
        if ct and not any(len(ct & _tokens(c)) >= min(2, len(ct)) for c in f["companies"]):
            reasons.append(f"đơn vị trong file '{f['companies'][0][:50]}' khác khách hàng hồ sơ")
    if f.get("error"):
        reasons.append(f"không đọc được ({f['error']})")
    if other_kind:
        notes.append(f"mã khác loại {', '.join(sorted(set(other_kind))[:3])} (giấy hiệu chuẩn…) — không tính")
    if level == "DÙNG ĐƯỢC" and reasons:
        level = "KIỂM TRA"
    base = os.path.basename(path)
    appr = next((v for k, v in ctx["approved"].items() if fold(k) == fold(base)), None)
    told = foreign and all(re.search(rf"(?<!\d)0*{int(c)}(?!\d)", ctx["notes_text"]) for c in foreign)
    if level != "DÙNG ĐƯỢC" and (appr or told):
        notes.insert(0, f"người dùng đã duyệt: {appr}" if appr else "số hồ sơ khác đã được nêu trong script / YAML")
        level = "ĐÃ GHI NHẬN"
    return level, reasons, notes


def used_by(path: str, ctx: dict) -> bool:
    """Tên file có trong script / YAML của hồ sơ (bộ dựng đang đọc file này)."""
    b = os.path.basename(path)
    return b in ctx["notes_text"] or b.strip() in ctx["notes_text"]


def z_dirs(code6: str) -> list[str]:
    out = []
    for sub in Z_SUBDIRS:
        b = os.path.join(Z_ROOT, sub) if sub else Z_ROOT
        try:
            out += [os.path.join(b, n) for n in os.listdir(b)
                    if code6 in n and not re.search(r" \(\d+\)$", n) and os.path.isdir(os.path.join(b, n))]
        except OSError:
            continue
    return out


def check(code6: str, bases: list[str] | None = None, z: bool = False, ctx: dict | None = None) -> dict:
    """-> {"rows": [(mức, đường dẫn, lý do, ghi chú, đang dùng, đường dẫn ngắn)], "skipped": [...], "ctx": ctx}."""
    bases = list(bases) if bases else [os.path.join(ROOT, "Input", code6)]
    if z:
        bases += z_dirs(code6)
    ctx = ctx or dossier_context(code6, bases)
    files, skipped, short = [], [], {}
    for b in bases:
        if os.path.isfile(b):
            files.append(b)
            short[b] = os.path.basename(b)
        elif os.path.isdir(b):
            fs, sk = find_files(b, code6)
            for p in fs:
                short[p] = ("Z\\" if _on_z(b) else "") + os.path.relpath(p, b)
            files += fs
            skipped += sk
    facts = scan_files(files, code6, bases)
    rows = []
    for p in files:
        if p in facts:
            lv, rs, ns = verdict(p, facts[p], code6, ctx, short.get(p, ""))
            rows.append((lv, p, rs, ns, used_by(p, ctx), short.get(p, p)))
    rows.sort(key=lambda r: (ORDER[r[0]], r[5]))
    return dict(rows=rows, skipped=sorted(set(skipped)), ctx=ctx)


def qa(dossier_dir: str) -> tuple[list[str], list[str]]:
    """Cho final-check: LOẠI mà script / YAML hồ sơ đang dùng -> lỗi; LOẠI chưa dùng, KIỂM TRA -> cảnh báo."""
    code6 = code_of(dossier_dir)
    if not code6:
        return [], []
    issues, warns = [], []
    for lv, p, rs, ns, used, rel in check(code6, [dossier_dir])["rows"]:
        msg = f"{rel}: {'; '.join(rs)}"
        if lv == "LOẠI" and used:
            issues.append(f"[Calc Foreign] {msg} — script / YAML hồ sơ đang dùng file này: hỏi người dùng (đã chốt thì "
                          "khai tinh_toan_san trong HoSo YAML)")
        elif lv == "LOẠI":
            warns.append(f"[Calc Foreign] {msg} — không dùng số liệu file này")
        elif lv == "KIỂM TRA":
            warns.append(f"[Calc Check] {msg}")
    return issues, warns


def report(code6: str, res: dict, full: bool = False) -> str:
    ctx, rows = res["ctx"], res["rows"]
    if not rows:
        return f"[Tính toán sẵn] {code6}: không có file tính toán / Excel người dùng."
    cnt = [f"{n} {k}" for k in ORDER if (n := sum(1 for r in rows if r[0] == k))]
    lines = [f"[Tính toán sẵn] {code6}: {', '.join(cnt)} (ngày đo {', '.join(fmt(d) for d in ctx['dates'][:4]) or '? — thêm --ngay-do'}"
             f"; PYC {fmt(ctx['pyc'])}{'; ' + ctx['source'] if ctx['source'] and full else ''})"]
    for lv, p, rs, ns, used, where in rows:
        if lv == "DÙNG ĐƯỢC" and not full:
            continue
        txt = "; ".join(rs + ns) if full or lv != "ĐÃ GHI NHẬN" else ns[0]
        lines.append(f"  {lv}: {where}{' [đang dùng]' if used else ''} — {txt}")
    if full and res["skipped"]:
        lines.append("  bỏ qua (form / hồ sơ khác / năm cũ): " + "; ".join(res["skipped"][:8]))
    return "\n".join(lines)


def main(argv=None) -> int:
    import argparse
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="Nhận diện tính toán có sẵn của người dùng (số hồ sơ, ngày tạo / lưu)")
    ap.add_argument("target", help="6 số | thư mục hồ sơ | file")
    ap.add_argument("--z", action="store_true", help="xét cả thư mục hồ sơ trên Z (chỉ đọc)")
    ap.add_argument("--ngay-do", default="", help="ngày đo dd/mm/yyyy[,…] (mặc định từ HoSo YAML / TBKQ / BCKQ)")
    ap.add_argument("--pyc", default="", help="ngày PYC dd/mm/yyyy")
    ap.add_argument("--khach", default="", help="tên khách hàng")
    ap.add_argument("--code", default="", help="6 số khi target không mang số hồ sơ")
    ap.add_argument("--day-du", action="store_true", help="in cả file dùng được, ghi chú, thư mục bỏ qua")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)
    t = a.target
    code6 = a.code or (t if re.fullmatch(r"\d{6}", t) else code_of(t) or code_of(os.path.dirname(t)))
    if not re.fullmatch(r"\d{6}", code6 or ""):
        print("[LỖI] không xác định được 6 số hồ sơ — thêm --code")
        return 2
    bases = None if re.fullmatch(r"\d{6}", t) else [t]
    ctx = dossier_context(code6, bases or [os.path.join(ROOT, "Input", code6)])
    if a.ngay_do:
        ctx["dates"] = sorted({_d(x) for x in a.ngay_do.split(",") if _d(x)})
    if a.pyc:
        ctx["pyc"] = _d(a.pyc)
    if a.khach:
        ctx["client"] = a.khach
    res = check(code6, bases, z=a.z, ctx=ctx)
    if a.json:
        print(json.dumps([dict(muc=lv, file=p, ly_do=rs, ghi_chu=ns, dang_dung=u) for lv, p, rs, ns, u, _ in res["rows"]],
                         ensure_ascii=False, indent=1))
    else:
        print(report(code6, res, a.day_du))
    return 1 if any(r[0] == "LOẠI" and r[4] for r in res["rows"]) else 0


if __name__ == "__main__":
    sys.exit(main())
