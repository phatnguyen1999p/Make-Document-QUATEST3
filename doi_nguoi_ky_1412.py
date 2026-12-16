"""ĐÃ CHẠY 14/12/2026 (yêu cầu Minh) trên 140063 149426 149424 137040 149070 156073 148162 141523 142430 — 316 file lên Z. Không chạy lại cho 9 hồ sơ này.

Đổi người ký lãnh đạo trên TBKQ: KT. GIÁM ĐỐC / PHÓ GIÁM ĐỐC / Lê Đăng Huyền -> GIÁM ĐỐC / Trần Quốc Dũng.

python doi_ky.py chuan-bi <code>...      lấy bản Z về thư mục tạm, sửa ô ký, xuất PDF, so số trang
python doi_ky.py chep <code>... [--ghi]  chép lên Z (kiểm mã băm bản Z lúc chép = lúc lấy)
"""
import hashlib, json, os, re, shutil, sys, time, types, io, contextlib
WS = os.path.dirname(os.path.abspath(__file__))  # thư mục workspace của máy đang chạy
sys.path.insert(0, WS); os.chdir(WS)
from Core.Tools import so_ban_hanh as S, ai_files as A
import docx

import tempfile
HERE = os.path.join(tempfile.gettempdir(), "doi_nguoi_ky")  # thư mục làm việc tạm (bản Z lấy về, PDF mới, sao lưu)
BK = os.path.join(HERE, "saoluu")
VN = {"kt": re.compile(r"^KT\.?\s*GIÁM ĐỐC$", re.I), "vice": re.compile(r"^PHÓ GIÁM ĐỐC$", re.I),
      "name": "Lê Đăng Huyền", "new_title": "GIÁM ĐỐC", "new_name": "Trần Quốc Dũng"}
EN = {"kt": re.compile(r"^(FOR DIRECTOR|P\.?\s*P\.?\s*DIRECTOR|P\.P\.)$", re.I),
      "vice": re.compile(r"^(VICE DIRECTOR|DEPUTY DIRECTOR)$", re.I),
      "name": "Le Dang Huyen", "new_title": "DIRECTOR", "new_name": "Tran Quoc Dung"}
SKIPD = {"claude - work", "edoc", "4. e.doc", "_checkpoint", "0. photo", "photo", "photos"}


def sha(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def norm(s):
    return re.sub(r"\s+", " ", s.replace("\xa0", " ")).strip()


def set_text(p, txt):
    runs = [r for r in p.runs if r.text]
    if not runs:
        return False
    runs[0].text = txt
    for r in runs[1:]:
        r.text = ""
    return True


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
        txt = c.text
        for L in (VN, EN):
            if L["name"] not in txt:
                continue
            ps = c.paragraphs
            idx = {k: [i for i, p in enumerate(ps) if (L[k].match(norm(p.text)) if k != "name" else norm(p.text) == L["name"])]
                   for k in ("kt", "vice", "name")}
            if not all(len(v) == 1 for v in idx.values()):
                notes.append(f"ô ký không đúng mẫu 3 dòng: {[norm(p.text) for p in ps if p.text.strip()]}")
                continue
            old = [norm(ps[idx[k][0]].text) for k in ("kt", "vice", "name")]
            for r in ps[idx["kt"][0]].runs:
                r.text = ""                                    # giữ đoạn trống: GIÁM ĐỐC vẫn ngang GIÁM ĐỊNH VIÊN
            set_text(ps[idx["vice"][0]], L["new_title"])
            set_text(ps[idx["name"][0]], L["new_name"])
            done.append((" / ".join(old), f"(trống) / {L['new_title']} / {L['new_name']}"))
    if done:
        d.save(path)
    # còn tên cũ ở chỗ khác?
    left = []
    d2 = docx.Document(path)
    import zipfile
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith("word/") and n.endswith(".xml"):
                t = re.sub(r"<[^>]+>", "", z.read(n).decode("utf8", "ignore"))
                for L in (VN, EN):
                    if L["name"] in t:
                        left.append(f"{n}: còn '{L['name']}'")
    return done, notes, left


def pages(p):
    import fitz
    with fitz.open(p) as f:
        return f.page_count


def targets(code):
    """[(nguồn, loại)] — TBKQ kết quả trên Z (không form '3. …'), + bản EN chỉ có ở Input (149070)."""
    z = S.z_folder(code)
    out = []
    sub = A.z_sub(z, "TBKQ")
    tb = os.path.join(z, sub) if sub else None
    for dp, dns, fns in os.walk(z):
        dns[:] = [x for x in dns if x.lower() not in SKIPD]
        for f in fns:
            if not f.lower().endswith(".docx") or f.startswith("~$") or re.match(r"^3\.\s", f):
                continue
            p = os.path.join(dp, f)
            in_tb = tb and os.path.normcase(dp) == os.path.normcase(tb)
            special = code == "156073" and f == "Q326D156073.docx"
            if not (in_tb or special):
                continue
            t = re.sub(r"<[^>]+>", "", __import__("zipfile").ZipFile(p).read("word/document.xml").decode("utf8", "ignore"))
            if VN["name"] in t or EN["name"] in t:
                out.append((p, "Z"))
    inp = os.path.join(WS, "Input", code, "TBKQ")
    zn = {os.path.basename(p) for p, _ in out}
    if os.path.isdir(inp):
        for f in sorted(os.listdir(inp)):
            if f.lower().endswith(".docx") and " - en - " in f.lower() and f not in zn and not f.startswith("~$"):
                t = re.sub(r"<[^>]+>", "", __import__("zipfile").ZipFile(os.path.join(inp, f)).read("word/document.xml").decode("utf8", "ignore"))
                if EN["name"] in t:
                    out.append((os.path.join(inp, f), "Input"))
    return z, out


def z_pdfs(z):
    res = {}
    for dp, dns, fns in os.walk(z):
        dns[:] = [x for x in dns if x.lower() not in SKIPD]
        for f in fns:
            if f.lower().endswith(".pdf"):
                res.setdefault(f, []).append(os.path.join(dp, f))
    return res


def chuan_bi(code):
    from Core.Exporters.pdf_exporter import PDFExporter
    st = os.path.join(HERE, code)
    if os.path.isdir(st):
        shutil.rmtree(st)
    os.makedirs(os.path.join(st, "docx")); os.makedirs(os.path.join(st, "pdf"))
    z, tg = targets(code)
    man = {"code": code, "z": z, "files": [], "pdf_z": {}}
    zp = z_pdfs(z)
    for p, src in tg:
        name = os.path.basename(p)
        stage_name = "TBKQ - viet - Q326D156073.docx" if name == "Q326D156073.docx" else name
        dst = os.path.join(st, "docx", stage_name)
        shutil.copy2(p, dst)
        bk = os.path.join(BK, code, src); os.makedirs(bk, exist_ok=True)
        shutil.copy2(p, os.path.join(bk, name))
        done, notes, left = edit(dst)
        man["files"].append({"src": p, "kind": src, "sha_src": sha(p), "stage": dst, "done": done,
                             "notes": notes, "left": left})
    ok = [f["stage"] for f in man["files"] if f["done"]]
    dd = types.SimpleNamespace(code=f"Q326D{code}", cert_date="", pdf_dir=os.path.join(st, "pdf"), output_dir="",
                               network_dir="", ensure_output_directories=lambda: None)
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        PDFExporter(dd).export_files(ok)
    log = buf.getvalue()
    open(os.path.join(st, "xuat_pdf.log"), "w", encoding="utf-8").write(log)
    man["pdf_log_tail"] = [l for l in log.splitlines() if any(k in l for k in ("[OK]", "Tên Odoo", "Chữ ký", "Warning", "CẢNH BÁO", "FAIL", "Lỗi", "ERROR", "applied"))]
    for f in os.listdir(os.path.join(st, "pdf")):
        np_ = os.path.join(st, "pdf", f)
        olds = zp.get(f, [])
        # tên cũ (TBKQ - viet - … .pdf) cùng chứng thư
        man["pdf_z"][f] = [{"path": o, "sha": sha(o), "pages_old": pages(o)} for o in olds]
        man["pdf_z"][f + "|pages_new"] = pages(np_)
    # ánh xạ PDF tên cũ theo DOCX
    for fr in man["files"]:
        stem = os.path.splitext(os.path.basename(fr["src"]))[0] + ".pdf"
        if stem in zp:
            fr["old_name_pdf"] = [{"path": o, "sha": sha(o), "pages_old": pages(o)} for o in zp[stem]]
    json.dump(man, open(os.path.join(st, "manifest.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return man


def find_pdf_for(man, fr):
    """PDF mới tương ứng DOCX (đọc log: Converting <docx> … [Tên Odoo] a -> b)."""
    log = open(os.path.join(HERE, man["code"], "xuat_pdf.log"), encoding="utf-8").read()
    stem = os.path.splitext(os.path.basename(fr["stage"]))[0] + ".pdf"
    m = re.search(re.escape("[Tên Odoo] " + stem + " -> ") + r"(\S+\.pdf)", log)
    return m.group(1) if m else stem


def chep(code, write):
    st = os.path.join(HERE, code)
    man = json.load(open(os.path.join(st, "manifest.json"), encoding="utf-8"))
    led = A.load(code)
    rep, stop = [], False
    plan = []
    for fr in man["files"]:
        if not fr["done"]:
            continue
        if fr["kind"] == "Z":
            plan.append((fr["stage"], fr["src"], fr["sha_src"], "docx"))
        pdfn = find_pdf_for(man, fr)
        newp = os.path.join(st, "pdf", pdfn)
        for o in man["pdf_z"].get(pdfn, []):
            plan.append((newp, o["path"], o["sha"], "pdf"))
        for o in fr.get("old_name_pdf", []):
            plan.append((newp, o["path"], o["sha"], "pdf tên cũ"))
        if not man["pdf_z"].get(pdfn) and not fr.get("old_name_pdf"):
            rep.append(f"  [MỚI] {pdfn}: chưa có trên Z -> chép vào pdf\\")
            plan.append((newp, os.path.join(man["z"], "pdf", pdfn), None, "pdf mới"))
    for src, dst, h, kind in plan:
        cur = sha(dst) if os.path.isfile(dst) else None
        if h and cur != h:
            rep.append(f"  [DỪNG] {dst}: bản Z đã đổi sau lúc lấy về — không chép"); stop = True
        elif h is None and cur is not None:
            rep.append(f"  [DỪNG] {dst}: đã có file — không chép"); stop = True
        lock = os.path.join(os.path.dirname(dst), "~$" + os.path.basename(dst)[2:])
        if os.path.exists(lock):
            rep.append(f"  [DỪNG] {dst}: đang mở (~$)"); stop = True
    if stop:
        return rep + ["  -> KHÔNG chép hồ sơ này"], 0
    n = 0
    for src, dst, h, kind in plan:
        rep.append(f"  {'chép' if write else 'sẽ chép'} [{kind}] {os.path.relpath(dst, man['z'])}")
        if write:
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            tmp = dst + ".tmp_ky"
            shutil.copy2(src, tmp); os.replace(tmp, dst)
            if sha(dst) != sha(src):
                rep.append(f"  [LỖI] {dst}: mã băm sau chép khác bản nguồn")
            n += 1
            # sổ ai_files: bản cũ có trong sổ -> ghi bản mới
            sub = "TBKQ" if kind == "docx" else "pdf"
            rel = f"{sub}/{os.path.basename(dst)}"
            if h and A.known(led, rel, h):
                A.record(led, rel, dst)
    # Input: thay bản cũ nếu có (sao lưu trước)
    if write:
        inp = os.path.join(WS, "Input", code)
        for fr in man["files"]:
            if not fr["done"]:
                continue
            name = os.path.basename(fr["src"])
            ip = os.path.join(inp, "TBKQ", name)
            if fr["kind"] == "Input" or os.path.isfile(ip):
                if os.path.isfile(ip):
                    bk = os.path.join(BK, code, "Input"); os.makedirs(bk, exist_ok=True)
                    if not os.path.isfile(os.path.join(bk, name)):
                        shutil.copy2(ip, os.path.join(bk, name))
                shutil.copy2(fr["stage"], ip)
                if A.known(led, f"TBKQ/{name}", fr["sha_src"]):
                    A.record(led, f"TBKQ/{name}", ip)
            pdfn = find_pdf_for(man, fr)
            ipp = os.path.join(inp, "pdf", pdfn)
            if os.path.isfile(ipp) or fr["kind"] == "Input":
                if os.path.isfile(ipp):
                    bk = os.path.join(BK, code, "Input", "pdf"); os.makedirs(bk, exist_ok=True)
                    if not os.path.isfile(os.path.join(bk, pdfn)):
                        shutil.copy2(ipp, os.path.join(bk, pdfn))
                os.makedirs(os.path.dirname(ipp), exist_ok=True)
                shutil.copy2(os.path.join(st, "pdf", pdfn), ipp)
        if os.path.isfile(A.ledger_path(code)):
            A.save(code, led)
    return rep, n


if __name__ == "__main__":
    cmd, *rest = sys.argv[1:]
    write = "--ghi" in rest
    codes = [c for c in rest if c.isdigit()]
    for c in codes:
        if cmd == "chuan-bi":
            m = chuan_bi(c)
            print(f"## {c}: {len(m['files'])} file")
            for f in m["files"]:
                print(f"   {os.path.basename(f['src'])} [{f['kind']}] sửa {len(f['done'])} ô", f["done"][:1], f["notes"], f["left"])
            for k, v in m["pdf_z"].items():
                if k.endswith("|pages_new"):
                    pn = k[:-10]
                    olds = m["pdf_z"].get(pn, [])
                    print(f"   PDF {pn}: trang mới {v}, cũ {[o['pages_old'] for o in olds]}")
            for f in m["files"]:
                for o in f.get("old_name_pdf", []):
                    print(f"   PDF tên cũ {os.path.basename(o['path'])}: trang cũ {o['pages_old']}")
            for l in m["pdf_log_tail"]:
                if "Chữ ký" in l or "Warning" in l or "CẢNH BÁO" in l or "FAIL" in l:
                    print("   log:", l.strip()[:200])
        else:
            rep, n = chep(c, write)
            print(f"## {c}: {'đã chép' if write else 'chạy thử'} {n}")
            print("\n".join(rep))
