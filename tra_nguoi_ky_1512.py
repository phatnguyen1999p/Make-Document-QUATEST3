"""ĐỔI NGƯỢC người ký (Minh 15/12/2026 10:31: anh Huyền ký bình thường lại) — 142430, 141523; thêm 150271 (Minh 15/12/2026).

Ô ký lãnh đạo TBKQ: '(trống) / GIÁM ĐỐC / Trần Quốc Dũng' (do doi_nguoi_ky_1412.py) -> trả đúng form gốc
'KT. GIÁM ĐỐC / PHÓ GIÁM ĐỐC / Lê Đăng Huyền' (khôi phục cả cách chia run của form: 'KT.',' ','GIÁM ĐỐC' / 'PHÓ G','IÁM ĐỐC').

python tra_nguoi_ky_1512.py chuan-bi <code>...      sao lưu bản Z vào Input\\<code>\\_checkpoint\\tra_ky_1512\\saoluu_z,
                                                    sửa ô ký trên bản sao, xuất PDF (UpChungThu), so chữ PDF cũ–mới
python tra_nguoi_ky_1512.py chep <code>... [--ghi]   chép lên Z (+ Input) — dừng nếu bản Z đổi sau lúc sao lưu hoặc đang mở (~$)
"""
import contextlib, difflib, hashlib, io, json, os, re, shutil, sys, types, warnings, zipfile
warnings.filterwarnings("ignore")
WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS); os.chdir(WS)
import docx
from Core.Tools import ai_files as A

ZROOT = r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026\0.VIMCERTS078"
ZDIR = {"142430": ZROOT + r"\Q326D142430 - LEEMAN - Nước thải Hằng Tuần", "141523": ZROOT + r"\Q326D141523 - LEEMAN",
        "150271": r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026\Q326D150271 - SIG - khi tron"}
SKIPD = {"_cu_cho_xoa", "draft", "claude - work", "edoc", "4. edoc", "0", "0. vi tri", "141523 - photo"}
NEWN = ("Trần Quốc Dũng", "Tran Quoc Dung")
OLDN = ("Lê Đăng Huyền", "Le Dang Huyen")
SIGN_WORDS = re.compile(r"GIÁM ĐỐC|DIRECTOR|Huyền|Dũng|Huyen|Dung|^KT\.?$", re.I)


def sha(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def norm(s):
    return re.sub(r"\s+", " ", s.replace("\xa0", " ")).strip()


def text_of(p):
    if p.lower().endswith(".docx"):
        return re.sub(r"<[^>]+>", "", zipfile.ZipFile(p).read("word/document.xml").decode("utf8", "ignore"))
    import fitz
    with fitz.open(p) as d:
        return "".join(pg.get_text() for pg in d)


def stage_dir(code):
    return os.path.join(WS, "Input", code, "_checkpoint", "tra_ky_1512")


def put(p, parts):
    """Đặt chữ vào đoạn: số run trống khớp số phần của form -> chia như form; không thì dồn vào run đầu."""
    runs = p.runs
    if not runs:
        p.add_run("".join(parts)).bold = True
        return
    if len(runs) == len(parts):
        for r, t in zip(runs, parts):
            r.text = t
    else:
        runs[0].text = "".join(parts)
        for r in runs[1:]:
            r.text = ""


def edit(path):
    d = docx.Document(path)
    seen, done, notes = set(), [], []

    def walk(tables):
        for t in tables:
            for row in t.rows:
                for c in row.cells:
                    if id(c._tc) in seen:
                        continue
                    seen.add(id(c._tc))
                    yield c
                    yield from walk(c.tables)

    for c in list(walk(d.tables)):
        for lang, nn, on, title, kt, vice in (
                ("VN", NEWN[0], OLDN[0], "GIÁM ĐỐC", ["KT.", " ", "GIÁM ĐỐC"], ["PHÓ G", "IÁM ĐỐC"]),
                ("EN", NEWN[1], OLDN[1], "DIRECTOR", ["FOR DIRECTOR"], ["VICE DIRECTOR"])):
            ps = c.paragraphs
            iname = [i for i, p in enumerate(ps) if norm(p.text) == nn]
            if not iname:
                continue
            ititle = [i for i, p in enumerate(ps) if norm(p.text) == title]
            if len(iname) != 1 or len(ititle) != 1 or ititle[0] < 1 or norm(ps[ititle[0] - 1].text) != "":
                notes.append(f"{lang}: ô ký không đúng mẫu: {[norm(p.text) for p in ps]}")
                continue
            it = ititle[0]
            put(ps[it - 1], kt)
            put(ps[it], vice)
            put(ps[iname[0]], [on])
            done.append(lang)
    if done:
        d.save(path)
    t = text_of(path)
    left = [n for n in NEWN if n in t]
    return done, notes, left


def pdf_lines(p):
    import fitz
    with fitz.open(p) as d:
        return [norm(l) for pg in d for l in pg.get_text().splitlines() if norm(l)], d.page_count


def compare(old, new):
    a, na = pdf_lines(old)
    b, nb = pdf_lines(new)
    bad = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        for l in a[i1:i2] + b[j1:j2]:
            if not SIGN_WORDS.search(l):
                bad.append(l)
    return na, nb, bad


def inventory(code):
    z = ZDIR[code]
    docs, pdfs = [], []
    for dp, dns, fns in os.walk(z):
        dns[:] = [x for x in dns if x.lower() not in SKIPD]
        for f in fns:
            p = os.path.join(dp, f)
            if f.startswith("~$") or not f.lower().endswith((".docx", ".pdf")):
                continue
            if re.match(r"^\d\.\s", f):          # form GĐV '3. TBKQ - …', '2. BCKQ' — không đụng
                continue
            try:
                t = text_of(p)
            except Exception:
                continue
            if any(n in t for n in NEWN):
                (docs if f.lower().endswith(".docx") else pdfs).append(p)
    return z, docs, pdfs


def chuan_bi(code):
    from Core.Exporters.pdf_exporter import PDFExporter
    st = stage_dir(code)
    if os.path.isdir(st):
        shutil.rmtree(st)
    for s in ("saoluu_z", "saoluu_input", "docx", "pdf"):
        os.makedirs(os.path.join(st, s))
    z, docs, pdfs = inventory(code)
    man = {"code": code, "z": z, "docx": [], "pdf": []}
    for p in docs + pdfs:
        rel = os.path.relpath(p, z)
        bk = os.path.join(st, "saoluu_z", rel)
        os.makedirs(os.path.dirname(bk), exist_ok=True)
        shutil.copy2(p, bk)
        h = sha(p)
        assert sha(bk) == h
        rec = {"rel": rel, "sha": h}
        if p in docs:
            stg = os.path.join(st, "docx", os.path.basename(p))
            shutil.copy2(p, stg)
            rec["stage"] = stg
            rec["done"], rec["notes"], rec["left"] = edit(stg)
            man["docx"].append(rec)
        else:
            man["pdf"].append(rec)
    ok = [r["stage"] for r in man["docx"] if r["done"] and not r["left"]]
    dd = types.SimpleNamespace(code=f"Q326D{code}", cert_date="", pdf_dir=os.path.join(st, "pdf"), output_dir="",
                               network_dir="", ensure_output_directories=lambda: None)
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        PDFExporter(dd).export_files(ok)
    open(os.path.join(st, "xuat_pdf.log"), "w", encoding="utf-8").write(buf.getvalue())
    newp = {f: os.path.join(st, "pdf", f) for f in os.listdir(os.path.join(st, "pdf")) if f.lower().endswith(".pdf")}
    for r in man["pdf"]:
        f = os.path.basename(r["rel"])
        r["new"] = newp.get(f)
        if r["new"]:
            r["pages_old"], r["pages_new"], r["diff_ngoai_o_ky"] = compare(os.path.join(st, "saoluu_z", r["rel"]), r["new"])
            t = text_of(r["new"])
            r["new_ok"] = any(x in t for x in OLDN) and not any(x in t for x in NEWN)
    man["log_qa"] = [l.strip() for l in buf.getvalue().splitlines()
                     if any(k in l for k in ("Signer", "Chữ ký", "PASS", "FAIL", "CẢNH BÁO", "Warning", "ERROR", "Lỗi"))][:200]
    json.dump(man, open(os.path.join(st, "manifest.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return man


def chep(code, write):
    st = stage_dir(code)
    man = json.load(open(os.path.join(st, "manifest.json"), encoding="utf-8"))
    z = man["z"]
    plan, rep, stop = [], [], False
    for r in man["docx"]:
        if r["done"] and not r["left"]:
            plan.append((r["stage"], r["rel"], r["sha"], "TBKQ"))
    for r in man["pdf"]:
        if not r.get("new") or r.get("diff_ngoai_o_ky") or not r.get("new_ok") or r["pages_old"] != r["pages_new"]:
            rep.append(f"  [BỎ] {r['rel']}: PDF mới thiếu / khác ngoài ô ký / khác số trang"); stop = True
            continue
        plan.append((r["new"], r["rel"], r["sha"], "pdf"))
    for src, rel, h, kind in plan:
        dst = os.path.join(z, rel)
        if sha(dst) != h:
            rep.append(f"  [DỪNG] {rel}: bản Z đổi sau lúc sao lưu"); stop = True
        if os.path.exists(os.path.join(os.path.dirname(dst), "~$" + os.path.basename(dst)[2:])):
            rep.append(f"  [DỪNG] {rel}: đang mở (~$)"); stop = True
    if stop:
        return rep + ["  -> KHÔNG chép hồ sơ này"], 0
    led = A.load(code)
    n = 0
    for src, rel, h, kind in plan:
        dst = os.path.join(z, rel)
        if not write:
            rep.append(f"  sẽ chép {rel}")
            continue
        tmp = dst + ".tmp_ky"
        try:
            shutil.copy2(src, tmp); os.replace(tmp, dst)
        except OSError as e:
            rep.append(f"  [LỖI] {rel}: {e}")
            if os.path.exists(tmp):
                os.remove(tmp)
            continue
        if sha(dst) != sha(src):
            rep.append(f"  [LỖI] {rel}: mã băm sau chép khác bản nguồn")
            continue
        n += 1
        sub = "TBKQ" if kind == "TBKQ" else ("TBKQ" if rel.lower().startswith(f"q326d{code} - tbkq") else "pdf")
        r2 = f"{sub}/{os.path.basename(dst)}"
        if A.known(led, r2, h):
            A.record(led, r2, dst)
        # Input: thay bản cùng tên (sao lưu trước)
        ip = os.path.join(WS, "Input", code, "TBKQ" if src.lower().endswith(".docx") else "pdf", os.path.basename(dst))
        if os.path.isfile(ip) and sha(ip) != sha(src):
            bk = os.path.join(st, "saoluu_input", os.path.relpath(ip, os.path.join(WS, "Input", code)))
            os.makedirs(os.path.dirname(bk), exist_ok=True)
            if not os.path.isfile(bk):
                shutil.copy2(ip, bk)
            shutil.copy2(src, ip)
    if write and os.path.isfile(A.ledger_path(code)):
        A.save(code, led)
    return rep, n


if __name__ == "__main__":
    cmd, *rest = sys.argv[1:]
    write = "--ghi" in rest
    for c in [x for x in rest if x in ZDIR]:
        if cmd == "chuan-bi":
            m = chuan_bi(c)
            print(f"## {c}: docx {len(m['docx'])}, pdf {len(m['pdf'])}")
            for r in m["docx"]:
                if r["done"] != ["VN"] or r["notes"] or r["left"]:
                    print("   DOCX", r["rel"], r["done"], r["notes"], r["left"])
            for r in m["pdf"]:
                if not r.get("new") or r.get("diff_ngoai_o_ky") or not r.get("new_ok") or r.get("pages_old") != r.get("pages_new"):
                    print("   PDF", r["rel"], r.get("pages_old"), r.get("pages_new"), r.get("new_ok"), (r.get("diff_ngoai_o_ky") or [])[:5])
            print("   PDF đạt (chỉ khác ô ký, cùng số trang):",
                  sum(1 for r in m["pdf"] if r.get("new") and not r.get("diff_ngoai_o_ky") and r.get("new_ok") and r["pages_old"] == r["pages_new"]))
        else:
            rep, n = chep(c, write)
            print(f"## {c}: {'đã chép' if write else 'chạy thử'} {n}")
            print("\n".join(rep[:60]))
