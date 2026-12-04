# -*- coding: utf-8 -*-
r"""Q326D137038 — đổi TIÊU ĐỀ, SỐ, NGÀY của TBKQ theo form `BM201.05-Mẫu CTGĐ-02.12.26.dotx` (người dùng đưa 03/12/2026).

Quyết định của người dùng (03/12/2026): "Hồ sơ 137038 đổi tiêu đề như form này cho tôi, chỉ đổi tiêu đề số hồ sơ và ngày,
k đổi nội dung"; "làm file khác, k ghi đè file đã có".
Nguồn: TBKQ docx người dùng đã sửa trên Z (30/11/2026) — thân văn bản giữ nguyên từng byte; chỉ thay header / footer
trang bìa (giấy tiêu đề + tiêu đề + Số + Ngày của form) và header phụ lục. Ngày giữ 30/11/2026.

Chạy: python fill_137038_form.py <TBKQ.docx nguồn> <form.dotx> <file docx mới>   (có sẵn file đích thì dừng)
"""
import re
import sys
import zipfile
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
q = lambda t: f"{{{W}}}{t}"            # noqa: E731
CODE, DATE = "Q326D137038", "30/11/2026"
RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def unwrap_sdt(root):
    for s in list(root.iter(q("sdt"))):
        c = s.find(q("sdtContent"))
        for k in list(c) if c is not None else []:
            s.addprevious(k)
        s.getparent().remove(s)


def shift_tbl(tbl, dx):                # lề trái bìa 1701, form 1418
    ind = tbl.find(f"{q('tblPr')}/{q('tblInd')}")
    ind.set(q("w"), str(int(ind.get(q("w"))) + dx))


def ptext(p):
    return "".join(t.text or "" for t in p.iter(q("t")))


def main(src, form, out):
    zs, zf = zipfile.ZipFile(src), zipfile.ZipFile(form)
    files = {n: zs.read(n) for n in zs.namelist()}
    rels = files["word/_rels/document.xml.rels"].decode("utf8")
    tgt = lambda rid: "word/" + re.search(rf'<Relationship [^>]*Id="{rid}"[^>]*/>', rels).group(0).split('Target="')[1].split('"')[0]  # noqa
    doc = files["word/document.xml"].decode("utf8")
    s1, s2 = re.findall(r"<w:sectPr[ >].*?</w:sectPr>", doc, flags=re.S)
    ref = lambda s, kind: re.search(rf'<w:{kind}Reference w:type="default" r:id="(\w+)"', s).group(1)  # noqa
    h1, f1, h2 = tgt(ref(s1, "header")), tgt(ref(s1, "footer")), tgt(ref(s2, "header"))

    # --- header bìa: giấy tiêu đề của form + bảng tiêu đề / Số / Ngày (bảng đầu thân form)
    hd = etree.fromstring(zf.read("word/header2.xml"))
    unwrap_sdt(hd)
    fb = etree.fromstring(zf.read("word/document.xml"))
    unwrap_sdt(fb)
    tt = fb.find(f"{q('body')}/{q('tbl')}")
    for p in tt.iter(q("p")):
        x = ptext(p)
        if x.startswith("Số:"):
            for t in p.iter(q("t")):
                if "…" in (t.text or ""):
                    t.text = CODE
        if "Ngày:" in x:
            list(p.iter(q("t")))[-1].text = "ày: " + DATE
    for b in tt.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
        b.set(f"{{{RT}}}embed", "rId90")
    for t in hd.findall(q("tbl")) + [tt]:
        shift_tbl(t, -283)
    last = hd.findall(q("tbl"))[-1]
    # bỏ đoạn trống / trường TITLE sau bảng giấy tiêu đề, trừ đoạn chứa ảnh nền
    tail = [p for p in hd.findall(q("p"))]
    last.addnext(tt)
    sep = etree.Element(q("p"))
    sep.append(etree.fromstring(f'<w:pPr xmlns:w="{W}"><w:spacing w:before="0" w:after="0" w:line="170" w:lineRule="exact"/></w:pPr>'))
    last.addnext(sep)
    mid = tt.find(q("tr")).findall(q("tc"))[1]
    mid.remove(mid.findall(q("p"))[-1])             # đoạn trống cuối ô tiêu đề: thân văn bản về sát như form
    for sh in hd.iter("{urn:schemas-microsoft-com:vml}shape"):      # nền phủ đúng khổ giấy dù lề khác form
        st = re.sub(r"margin-(left|top):[-0-9.]+pt", lambda m: f"margin-{m.group(1)}:0", sh.get("style")).replace("relative:margin", "relative:page")
        sh.set("style", st)
        for w in list(sh):
            if w.tag.endswith("}wrap"):
                w.set("anchorx", "page")
                w.set("anchory", "page")
    for p in tail:
        pic = [r for r in p.findall(q("r")) if r.find(f".//{q('drawing')}") is not None or r.find(f".//{q('pict')}") is not None]
        for r in list(p):
            if r.tag != q("pPr") and r not in pic:
                p.remove(r)
    keep = [p for p in tail if len([c for c in p if c.tag != q("pPr")])] or tail[:1]
    for p in tail:
        if p not in keep:
            hd.remove(p)
    for p in keep:
        pp = p.find(q("pPr"))
        if pp is not None:
            p.remove(pp)
        p.insert(0, etree.fromstring(f'<w:pPr xmlns:w="{W}"><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>'))
        if p.getnext() is not None or p is not hd[-1]:
            hd.append(p)
    files[h1] = etree.tostring(hd, xml_declaration=True, encoding="UTF-8", standalone=True)

    # --- footer bìa: theo form, bỏ "Trang x/y" (bìa cũ không có)
    ft = etree.fromstring(zf.read("word/footer2.xml"))
    unwrap_sdt(ft)
    old = etree.fromstring(files[f1])               # dòng "Ghi chú: Kết quả giám định này…" của bìa cũ giữ lại
    note = [p for p in old.findall(q("p")) if ptext(p).startswith("Ghi chú")]
    assert note
    for t in ft.findall(q("tbl")):
        shift_tbl(t, -283)
    for p in ft.iter(q("p")):
        if ptext(p).strip().startswith("Trang"):
            for c in [c for c in p if c.tag != q("pPr")]:
                p.remove(c)
    ft.insert(0, note[0])
    files[f1] = etree.tostring(ft, xml_declaration=True, encoding="UTF-8", standalone=True)

    def copy_rels(part, dst, extra=()):
        n = f"word/_rels/{part}.rels"
        r = zf.read(n).decode("utf8") if n in zf.namelist() else (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
        for m in set(re.findall(r'Target="(media/[^"]+)"', r)):
            files["word/" + m.replace("media/", "media/form_")] = zf.read("word/" + m)
        r = r.replace('Target="media/', 'Target="media/form_')
        for rid, m in extra:
            files["word/media/form_" + m] = zf.read("word/media/" + m)
            r = r.replace("</Relationships>", f'<Relationship Id="{rid}" Type="{RT}/image" Target="media/form_{m}"/></Relationships>')
        files[dst.replace("word/", "word/_rels/") + ".rels"] = r.encode("utf8")
    copy_rels("header2.xml", h1, [("rId90", "image1.png")])
    copy_rels("footer2.xml", f1)

    # --- header phụ lục: 3 dòng như form (tiêu đề Arial xanh, "Số:" đậm + số thường, không ngày)
    hp = etree.fromstring(files[h2])
    want = [copy for copy in fb.find(q("body")).findall(q("p")) if ptext(copy).strip() in ("Phụ lục", "CHỨNG THƯ GIÁM ĐỊNH")
            or (ptext(copy).startswith("Số:") and "…" in ptext(copy))]
    assert len(want) == 3, [ptext(x) for x in want]
    for t in want[2].iter(q("t")):
        if "…" in (t.text or ""):
            t.text = CODE
    for p in list(hp):
        hp.remove(p)
    for p in want:
        for z in list(p.iter(q("lastRenderedPageBreak"))):
            z.getparent().remove(z)
        sp = p.find(f"{q('pPr')}/{q('spacing')}")
        sp.set(q("line"), "240")
        sp.set(q("lineRule"), "auto")
        hp.append(p)
    files[h2] = etree.tostring(hp, xml_declaration=True, encoding="UTF-8", standalone=True)

    # --- khoảng cách header / footer trang bìa theo form
    n1 = re.sub(r'w:header="\d+"', 'w:header="181"', re.sub(r'w:footer="\d+"', 'w:footer="0"', s1))
    files["word/document.xml"] = doc.replace(s1, n1, 1).encode("utf8")
    ct = files["[Content_Types].xml"].decode("utf8")
    for e, m in (("png", "image/png"), ("gif", "image/gif")):
        if f'Extension="{e}"' not in ct:
            ct = re.sub(r"(<Types[^>]*>)", rf'\1<Default Extension="{e}" ContentType="{m}"/>', ct, count=1)
    files["[Content_Types].xml"] = ct.encode("utf8")
    if 'w:styleId="TableGrid"' not in files["word/styles.xml"].decode("utf8"):
        st = re.search(r'<w:style [^>]*w:styleId="TableGrid".*?</w:style>', zf.read("word/styles.xml").decode("utf8"), re.S).group(0)
        files["word/styles.xml"] = files["word/styles.xml"].replace(b"</w:styles>", st.encode("utf8") + b"</w:styles>")
    with zipfile.ZipFile(out, "x", zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)
    print("->", out)


if __name__ == "__main__":
    main(*sys.argv[1:4])
