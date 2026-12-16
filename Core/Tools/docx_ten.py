"""Tên DOCX chứng thư (TBKQ) theo cùng gốc tên PDF chuẩn DocHub / Odoo (người dùng chốt 16/12/2026, AGENTS mục 1, 18).

DOCX và PDF trình ký cùng gốc tên, chỉ khác đuôi:
    VN   Q326D151669.docx      <-> Q326D151669.pdf
    EN   Q326D151669-EN.docx   <-> Q326D151669-EN.pdf
    /n   Q326D151669.01.docx   <-> Q326D151669.01.pdf   (EN .01-EN)
Tên suy từ số chứng thư ở header DOCX (như ``upchungthu_bridge.odoo_pdf_name`` đọc header trang 1 PDF).
Hậu tố ``.R`` CHỈ cho bản THAY THẾ chứng thư đã ban hành / đã up bị sai (16/12/2026); chứng thư lần đầu không có ``.R``
(``r_orphan`` -> cảnh báo ``[R Without Original]``).
Không đổi: bản thay thế /R (PDF giữ tên DOCX — hai bên vốn cùng gốc), báo cáo QTMTLĐ form riêng (tên có ``MTLD`` mà header
còn ngày), tem tủ, BCKQ (PDF BCKQ cùng tên DOCX), ``LAMKQ_TEN_PDF_CU=1``.

    python Core/Tools/docx_ten.py <6 số | thư mục hồ sơ> [--ghi]     # chạy thử / đổi tên DOCX trong TBKQ\\
    python Core/Tools/docx_ten.py kiem <thư mục>                     # liệt kê DOCX lệch tên (không đổi gì)
"""
from __future__ import annotations

import os
import re
import sys
import zipfile

CERT_RE = re.compile(r"(?:Số|So|No)\s*\.?\s*:\s*(Q3\d{2}[A-D]\d{6})((?:/\d+)?)((?:/E)?)((?:/R\d*)?)(?![\w/])")
ODOO_DOCX_RE = re.compile(r"^Q3\d{2}[A-D]\d{6}(?:\.\d{2})?(?:-(?:EN|VE))?(?:\.R)?\.docx$", re.I)
R_MARK = re.compile(r"\.R$")      # bản đã sửa: tên kết thúc ".R" (người dùng 11/12/2026) -> giữ đuôi .R: Q326D120423.07.R.docx
DATE_IN_HDR = re.compile(r"Ng[àa]y\s*:?\s*\d{1,2}/\d{1,2}/\d{4}|Date\s*:?\s*\d{1,2}/\d{1,2}/\d{4}", re.I)


def disabled() -> bool:
    return os.environ.get("LAMKQ_TEN_PDF_CU", "").strip().lower() in ("1", "true", "yes", "co", "có")


def is_en_name(name: str) -> bool:
    """Tên file là bản tiếng Anh: tên cũ ``… - en - …`` hoặc tên DocHub ``…-EN.docx|pdf``."""
    low = os.path.basename(name).lower()
    return " - en - " in low or bool(re.search(r"-en\.(docx|pdf)$", low))


def header_text(docx_path: str) -> str:
    from xml.etree import ElementTree as ET
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    out = []
    with zipfile.ZipFile(docx_path) as z:
        for n in sorted(x for x in z.namelist() if re.match(r"word/header\d*\.xml$", x)):
            root = ET.fromstring(z.read(n))
            for p in root.iter(w + "p"):
                out.append("".join(t.text or "" for t in p.iter(w + "t")))
    return "\n".join(out)


def is_tbkq_docx(path: str) -> bool:
    """DOCX chứng thư trong TBKQ\\ (không tem tủ, không BCKQ, không file tạm Word)."""
    b = os.path.basename(path)
    low = b.lower()
    if not low.endswith(".docx") or low.startswith("~$"):
        return False
    if "bckq" in low or "tem tu" in low or "tem gop" in low or "tinhtoan" in low:
        return False
    if os.path.basename(os.path.dirname(os.path.abspath(path))).lower() != "tbkq":
        return False
    return bool(ODOO_DOCX_RE.match(b)) or low.startswith("tbkq") or "tbkq" in low


def odoo_stem(docx_path: str) -> str | None:
    """Gốc tên DocHub theo số chứng thư ở header; None khi không áp (xem docstring module)."""
    if disabled():
        return None
    try:
        hdr = header_text(docx_path)
    except Exception:
        return None
    m = CERT_RE.search(hdr)
    if not m or m.group(4):
        return None                       # không đọc được số / bản thay thế /R
    if "mtld" in os.path.basename(docx_path).lower() and DATE_IN_HDR.search(hdr):
        return None                       # QTMTLĐ form riêng (header còn ngày) giữ tên cũ
    code, sub, en = m.group(1), m.group(2), m.group(3)
    stem = code + (f".{int(sub[1:]):02d}" if sub else "") + ("-EN" if en else "")
    if R_MARK.search(os.path.splitext(os.path.basename(docx_path))[0]):
        stem += ".R"
    return stem


def plan(files) -> list[tuple[str, str, str]]:
    """[(nguồn, đích, ghi chú)] cho các DOCX TBKQ chưa đúng tên. Hai DOCX cùng ra một tên -> không đổi, ghi chú TRÙNG."""
    out, seen = [], {}
    for f in files:
        if not is_tbkq_docx(f):
            continue
        stem = odoo_stem(f)
        if not stem:
            continue
        dst = os.path.join(os.path.dirname(f), stem + ".docx")
        if os.path.normcase(os.path.abspath(dst)) == os.path.normcase(os.path.abspath(f)):
            seen.setdefault(stem.lower(), f)
            continue
        if stem.lower() in seen:
            out.append((f, dst, f"TRÙNG số chứng thư với {os.path.basename(seen[stem.lower()])} — giữ tên"))
            continue
        seen[stem.lower()] = f
        out.append((f, dst, ""))
    return out


def rename_files(files, write: bool = True, log=print) -> dict:
    """Đổi tên DOCX TBKQ về gốc DocHub. Đích đã có (bản AI dựng lần trước) -> ghi đè. Trả {cũ: mới}."""
    done = {}
    for src, dst, note in plan(files):
        if note:
            log(f"  [CẢNH BÁO] [DOCX Name] {os.path.basename(src)}: {note}")
            continue
        if not write:
            log(f"  sẽ đổi tên DOCX: {os.path.basename(src)} -> {os.path.basename(dst)}")
            continue
        try:
            os.replace(src, dst)
            done[src] = dst
            log(f"  [Tên DocHub] {os.path.basename(src)} -> {os.path.basename(dst)}")
        except OSError as e:
            log(f"  [CẢNH BÁO] [DOCX Name] không đổi được {os.path.basename(src)} (đang mở?): {e}")
    return done


def rename_in_dir(tbkq_dir: str, write: bool = True, log=print) -> dict:
    if not os.path.isdir(tbkq_dir):
        return {}
    files = [os.path.join(tbkq_dir, n) for n in os.listdir(tbkq_dir)]
    return rename_files(files, write, log)


def check(docx_path: str) -> list[str]:
    """Lỗi [DOCX Name] khi DOCX chứng thư trong TBKQ\\ chưa cùng gốc tên PDF DocHub tương ứng."""
    if not is_tbkq_docx(docx_path):
        return []
    stem = odoo_stem(docx_path)
    if not stem:
        return []
    cur = os.path.splitext(os.path.basename(docx_path))[0]
    if cur.lower() == stem.lower():
        return []
    return [f"[DOCX Name] {os.path.basename(docx_path)} phải đặt tên {stem}.docx (cùng gốc PDF {stem}.pdf — DocHub, "
            f"AGENTS mục 18) -> python Core/Tools/docx_ten.py <6 số> --ghi"]


def r_orphan(docx_path: str) -> list[str]:
    """Cảnh báo [R Without Original] — hậu tố ``.R`` CHỈ dành cho bản THAY THẾ chứng thư ĐÃ ban hành / đã up bị sai
    (người dùng chốt 16/12/2026); chứng thư lần đầu KHÔNG có ``.R``. Tên ``….R.docx`` mà không thấy bản gốc (cùng gốc
    tên không ``.R``, ``.docx`` hoặc ``.pdf``) trong ``TBKQ\\`` hoặc ``pdf\\`` của hồ sơ -> cảnh báo (bản gốc chỉ nằm
    trên Z thì vẫn cảnh báo — soát tay, có bằng chứng đã up / ban hành thì bỏ qua)."""
    if not is_tbkq_docx(docx_path):
        return []
    stem = os.path.splitext(os.path.basename(docx_path))[0]
    if not R_MARK.search(stem):
        return []
    base = R_MARK.sub("", stem)
    tb = os.path.dirname(os.path.abspath(docx_path))
    pdf = os.path.join(os.path.dirname(tb), "pdf")
    for d in (tb, pdf):
        for ext in (".docx", ".pdf"):
            if os.path.exists(os.path.join(d, base + ext)):
                return []
    return [f"[R Without Original] {os.path.basename(docx_path)}: hậu tố .R chỉ cho bản thay thế chứng thư ĐÃ ban hành / "
            f"đã up bị sai — không thấy bản gốc {base}.docx / .pdf trong TBKQ\\ hoặc pdf\\; chứng thư lần đầu không có .R "
            f"(AGENTS mục 18)"]


def _dossier_dir(arg: str) -> str:
    if os.path.isdir(arg):
        return arg
    root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    return os.path.join(root, "Input", re.sub(r"\D", "", arg)[-6:])


def main(argv=None) -> int:
    a = list(argv if argv is not None else sys.argv[1:])
    write = "--ghi" in a
    a = [x for x in a if x != "--ghi"]
    only_check = bool(a) and a[0] == "kiem"
    if only_check:
        a = a[1:]
    if not a:
        print(__doc__)
        return 2
    bad = 0
    for arg in a:
        d = _dossier_dir(arg)
        tb = d if os.path.basename(d).lower() == "tbkq" else os.path.join(d, "TBKQ")
        if only_check:
            for n in sorted(os.listdir(tb)) if os.path.isdir(tb) else []:
                for msg in check(os.path.join(tb, n)):
                    bad += 1
                    print(f"  [ERROR] {msg}")
        else:
            rename_in_dir(tb, write)
            for n in sorted(os.listdir(tb)) if os.path.isdir(tb) else []:
                for msg in r_orphan(os.path.join(tb, n)):
                    print(f"  [CẢNH BÁO] {msg}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
