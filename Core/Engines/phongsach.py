# -*- coding: utf-8 -*-
r"""
Bộ dựng chung hồ sơ PHÒNG SẠCH — ``bo_dung: phongsach`` (đợt 5, 12/12/2026; AGENTS mục 8C, 10).
Thay ``build_<6 số>.py`` riêng cho hồ sơ phòng sạch thông thường: nồng độ hạt bụi (AeroTrak 9350, 3 kênh ISO),
nhiệt độ - độ ẩm, độ ồn, chênh áp, lưu lượng HEPA + ACH. Mẫu: ``HoSo/146815.yaml`` (chỉ bụi, sơ đồ người dùng vẽ),
``HoSo/138143.yaml`` (đủ 5 chỉ tiêu, sơ đồ draw.io, độ ồn không đánh giá, PYC bổ sung đổi tên).
Chưa gồm (vẫn script riêng): Lasair 6 kênh / nhiều trạng thái (132809), GMP A–D (127215, 125256, 120423),
vi sinh (131671, 143038), quét rò rỉ HEPA (067460), bảng tự dựng (098696).

    python lam.py <6 số> [--pdf]

``cau_hinh``:

    code, reg_date, sample_date, start, end          # BBLM
    client: {name_vn, name_en, address_vn, address_en}
    client_tbkq: {...}                               # PYC bổ sung đổi tên: TBKQ ghi tên này, BCKQ / Excel theo BBLM
    location_vn, location_en                         # mặc định "Phòng sạch của <KH> - <địa chỉ>"
    executor: Phát                                   # người thực hiện (BBLM) -> GĐV ký, người báo cáo
    scope_vn, scope_en                               # mặc định "Giám định chất lượng phòng sạch"
    procedure                                        # mặc định "QUATEST 3 3030:2025, N2.TC.PS.01"
    standards_vn, standards_en                       # Căn cứ (mặc định ISO 14644-1:2015)
    equipments: [aerotrak_9350, testo_625, ...]      # mã eq() (AGENTS mục 14)
    trang_thai: {vn: Trạng thái nghỉ, en: At rest}
    ngon_ngu: [vn, en]                               # PYC mục 15
    phong: [{vn, en, area: "26", cap: ISO 8, chi_tieu_vn: [...], chi_tieu_en: [...]}]
                                                     # chi_tieu_* bỏ trống -> tự ghi theo số vị trí bụi
    anh: {thu_muc: Photos/Use, files: [tên | [tên, chú thích VN, EN]]}   # files bỏ trống -> mọi .jpg
    so_do: {anh: <png> | {vn: <png>, en: <png>}}     # sơ đồ người dùng vẽ (không chú thích)
         | {drawio: {thu_muc, mat_bang: {pdf, trang, dpi, clip, xoay}, tay: [[[x0,y0,x1,y1], nhãn, dust|hepa]],
                     ky_hieu: [...], chu_giai: {vn: [...], en: [...]}, cot: {vn: 2, en: 1}}}
    results_data: {layout_cols: 1, layout_width_cm: 12.0, photo_cols: 3, ...}   # thêm vào results_data
    bui: {file: <6ChannelFixed.xlsx>, trang_so_do: "2", nhom: [{phong, zero, files: [..] | "a-b", nhan: [..]}],
          gioi_han: [0,5; 1; 5 µm] (mặc định theo cấp ISO)}
    nhiet_am: {dong: [{phong, vi_tri, t: [..], rh: [..]}], muc_t, muc_rh,
               cal: {t: [MT, đại lượng, thiết bị, đơn vị, [[chỉ thị, chuẩn, sai số], ..]], rh: [...]}}
    do_on: {dong: [{phong, vi_tri, rnd: <file .rnd Rion> | doc: [..]}], muc: "≤ 65",
            khong_danh_gia: {vn, en, bckq}}          # có mức nhưng không đánh giá do điều kiện hiện trường (8C)
    chenh_ap: {dong: [{a, b, b_en, sign, doc: [..], muc}], cal: [MT, đại lượng, thiết bị, đơn vị]}
    luu_luong: {csv: <thư mục CSV testo 420>, phong, dien_tich, cao, muc_ach, so_file, trang_so_do}
    muc_nguon: {vn, en}                              # mức lấy trong tài liệu KH (đề cương …) — câu Đánh giá
    lap_trang: {hang: 454, cot_chenh_ap: {"Area 1": [..], "*": [..]}, anh_cx: {cũ: mới}}   # bước lap_trang
    edoc: {BBLM: [[file, [trang]]], Ghi Chep: [...], Khac: [...]}   # scan_splitter.write_edoc
    bckq: {can_cu: "…", nhan: {bui: "Nồng độ hạt bụi"}}
    tbkq_sau: [bước, ...]   # mặc định TBKQ_SAU — thứ tự chạy hậu xử lý TBKQ (bảng OPS dưới)
    bckq_sau: [bước, ...]   # mặc định BCKQ_SAU

Đường dẫn tương đối tính từ ``Input\<6 số>``. Không đồng bộ Z (AGENTS mục 0).
"""
from __future__ import annotations

import copy
import datetime as _dt
import glob
import os
import re

from .hoso_yaml import WORKSPACE

ISO_3KENH = {  # ISO 14644-1:2015 Bảng 1, d ≥ 0,5 / 1 / 5 µm, hạt/m³
    6: [35200, 8320, 293], 7: [352000, 83200, 2930], 8: [3520000, 832000, 29300], 9: [35200000, 8320000, 293000],
}
TBKQ_SAU = ["bia_danh_sach", "bo_3_kenh", "hang_khu_vuc_560", "giu_tieu_de_bang", "giu_khoi_ket_qua",
            "giu_nhom_phong", "ghi_chu_11pt", "tong_trang_phu_luc", "to_vang"]
BCKQ_SAU = ["giu_tieu_de_bang", "giu_doan_dan", "to_vang"]


# ---------------------------------------------------------------------------------------------------------------------
# Số liệu
# ---------------------------------------------------------------------------------------------------------------------
def r1(x):
    """Làm tròn 1 số lẻ kiểu nửa lên (như ROUND của Excel)."""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def vn(x, nd=1):
    return f"{x:.{nd}f}".replace(".", ",")


def _th(n) -> str:
    return f"{n:,}".replace(",", " ")


def _files(spec):
    if isinstance(spec, str):
        a, b = (int(x) for x in spec.split("-"))
        return list(range(a, b + 1))
    return [int(x) for x in spec]


def _inp(cfg, p):
    if not p:
        return p
    return p if os.path.isabs(p) else os.path.join(cfg["_input"], p)


def _cal(spec, date):
    if not spec:
        return None
    from Core.Tools.cleanroom_calc import CalTable
    code, qty, dev, unit = spec[:4]
    fb = [tuple(x) for x in spec[4]] if len(spec) > 4 and spec[4] else None
    return CalTable.from_library(code, qty, date, device=dev, unit=unit, **({"fallback": fb} if fb else {}))


def read_noise_rnd(path):
    for line in open(path, encoding="utf-8", errors="ignore"):
        if line.startswith("Leq"):
            return float(line.split(",")[1])
    raise SystemExit(f"[FATAL] không đọc được LAeq: {path}")


def read_flows(folder, expect=None):
    """CSV testo 420 -> [(hepa, phần, thời điểm, [số đọc m³/h], trung bình máy)] theo ghi chú '1-1' … '3-3'."""
    out = []
    for f in sorted(glob.glob(os.path.join(folder, "*.csv"))):
        t = open(f, "rb").read().decode("utf-8", "ignore")
        t = t[t.find("Date/Time,380"):]
        lines = t.splitlines()
        reads = [int(ln.split(",")[4]) for ln in lines if re.match(r"\d+/\d+/\d+ ", ln)]
        avg = int([ln for ln in lines if ln.startswith("Overall Average")][0].split(",")[4])
        m = re.search(r"Basic View,([^,]+),(\d)-(\d),", t)
        out.append((int(m.group(2)), int(m.group(3)), m.group(1), reads, avg))
    if expect and len(out) != expect:
        raise SystemExit(f"[FATAL] cần {expect} file lưu lượng, có {len(out)}")
    return out


class R:
    """Số liệu tính sẵn của hồ sơ (dùng chung TBKQ, BCKQ, Excel và các bước hậu xử lý)."""

    def __init__(self, cfg):
        from Core.Builders.tag_context import within
        from Core.Tools.cleanroom_calc import apply_cal, read_aerotrak
        sd = cfg["sample_date"]
        self.ok = {}
        self.rooms = {r["vn"]: r for r in cfg["phong"]}
        b = cfg.get("bui")
        self.bui = None
        if b:
            self.labels, self.recs = read_aerotrak(_inp(cfg, b["file"]))
            groups = []
            for g in b["nhom"]:
                room = self.rooms[g["phong"]]
                cls = int(str(room["cap"]).split()[-1])
                lim = list(b.get("gioi_han") or g.get("gioi_han") or ISO_3KENH[cls])
                files = _files(g["files"])
                need = [g["zero"]] + files if g.get("zero") else files
                miss = [f for f in need if f not in self.recs]
                if miss:
                    raise SystemExit(f"[FATAL] file đếm hạt thiếu {miss}")
                for f in files:
                    dt = str(self.recs[f].get("Date/Time (dd/mm/yyyy)", ""))[:10]
                    if dt and dt != sd:
                        print(f"[CẢNH BÁO] file đếm hạt {f} đo ngày {dt}, khác ngày đo {sd}")
                if g.get("zero") and any(self.recs[g["zero"]][k] for k in ("Ch1", "Ch2", "Ch3", "Ch6")):
                    print(f"[WARNING] file zero {g['zero']} khác 0")
                groups.append({"room": room, "cap": room["cap"], "lim": lim, "zero": g.get("zero"), "files": files,
                               "nhan": g.get("nhan") or list(range(1, len(files) + 1))})
            self.bui = groups
            self.ok["dust"] = all(v <= lim for g in groups for f in g["files"]
                                  for v, lim in zip(self.dust_vals(f), g["lim"]))
        na = cfg.get("nhiet_am")
        self.na = []
        if na:
            ct, crh = (_cal((na.get("cal") or {}).get(k), sd) for k in ("t", "rh"))
            self.cal_t, self.cal_rh = ct, crh
            for row in na["dong"]:
                t = r1(sum(apply_cal(v, ct) for v in row["t"]) / len(row["t"]))
                rh = r1(sum(apply_cal(v, crh) for v in row["rh"]) / len(row["rh"]))
                self.na.append({**row, "t_avg": t, "rh_avg": rh})
            self.ok["t"] = self._all([within(vn(x["t_avg"]), na.get("muc_t")) for x in self.na], na.get("muc_t"))
            self.ok["rh"] = self._all([within(vn(x["rh_avg"]), na.get("muc_rh")) for x in self.na], na.get("muc_rh"))
        no = cfg.get("do_on")
        self.on = []
        if no:
            for row in no["dong"]:
                reads = [read_noise_rnd(_inp(cfg, row["rnd"]))] if row.get("rnd") else list(row["doc"])
                self.on.append({**row, "reads": reads, "avg": r1(sum(reads) / len(reads))})
            self.ok["noise"] = None if no.get("khong_danh_gia") else \
                self._all([within(vn(x["avg"]), no.get("muc")) for x in self.on], no.get("muc"))
        ca = cfg.get("chenh_ap")
        self.dp = []
        if ca:
            self.cal_dp = _cal(ca.get("cal"), sd)
            for row in ca["dong"]:
                self.dp.append({**row, "avg": r1(sum(apply_cal(v, self.cal_dp) for v in row["doc"]) / len(row["doc"]))})
            self.ok["dp"] = self._all([within(vn(x["avg"]), x.get("muc")) for x in self.dp],
                                      any(x.get("muc") for x in self.dp))
        ll = cfg.get("luu_luong")
        self.ll = None
        if ll:
            flows = read_flows(_inp(cfg, ll["csv"]), ll.get("so_file"))
            hepa = {}
            for h, _part, _w, reads, _a in flows:
                hepa[h] = hepa.get(h, 0) + round(sum(reads) / len(reads))     # = ROUND(AVERAGE(...),0) từng phần
            total = sum(hepa.values())
            vol = float(ll["dien_tich"]) * float(ll["cao"])
            self.ll = {**ll, "flows": flows, "hepa": hepa, "total": total, "vol": vol, "ach": r1(total / vol)}
            self.ok["ach"] = (self.ll["ach"] >= float(ll["muc_ach"])) if ll.get("muc_ach") else None

    @staticmethod
    def _all(xs, has_lim):
        if not has_lim:
            return None
        return all(x is not False for x in xs) if all(x is not None for x in xs) else None

    def dust_vals(self, f):
        return [self.recs[f]["Ch2"], self.recs[f]["Ch3"], self.recs[f]["Ch6"]]


# ---------------------------------------------------------------------------------------------------------------------
# Dossier
# ---------------------------------------------------------------------------------------------------------------------
def _optimized(path: str, max_w: int = 1200) -> str:
    """Ảnh nén trong <thư mục ảnh>/_optimized (AGENTS mục 1, 7): xoay EXIF, ảnh dọc xoay ngang, không crop."""
    from PIL import Image, ImageOps
    out_dir = os.path.join(os.path.dirname(path), "_optimized")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0] + ".jpg")
    im = ImageOps.exif_transpose(Image.open(path))
    if im.height > im.width:
        im = im.rotate(90, expand=True)
    if im.width > max_w:
        im = im.resize((max_w, round(im.height * max_w / im.width)), Image.Resampling.LANCZOS)
    im.convert("RGB").save(out, "JPEG", quality=88)
    return out


def photos(cfg):
    a = cfg.get("anh")
    if not a:
        return []
    folder = _inp(cfg, a["thu_muc"])
    files = a.get("files") or [f for f in sorted(os.listdir(folder)) if f.lower().endswith((".jpg", ".jpeg"))]
    out = []
    for f in files:
        name, c_vn, c_en = (f, "", "") if isinstance(f, str) else (list(f) + ["", ""])[:3]
        out.append({"path": _optimized(os.path.join(folder, name)), "caption_vn": c_vn, "caption_en": c_en})
    return out


def _erase_handwriting(plan, boxes):
    """Xóa nét bút xanh trong các hộp (số viết tay thay bằng ký hiệu draw.io kéo thả được)."""
    import numpy as np
    from PIL import Image, ImageFilter
    a = np.asarray(plan).astype(int)
    r, g, b = a[..., 0], a[..., 1], a[..., 2]
    ink = (b > r + 20) & (b > g + 5)
    out = np.asarray(plan).copy()
    for x0, y0, x1, y1 in boxes:
        x0, y0, x1, y1 = x0 - 4, y0 - 4, x1 + 4, y1 + 4
        m = np.zeros(ink.shape, bool)
        m[y0:y1, x0:x1] = ink[y0:y1, x0:x1]
        mm = Image.fromarray((m * 255).astype("uint8")).filter(ImageFilter.MaxFilter(5))
        out[np.asarray(mm) > 0] = 255
    return Image.fromarray(out)


def layouts(cfg) -> dict:
    s = cfg.get("so_do") or {}
    if "anh" in s:
        a = s["anh"]
        paths = {"vn": a, "en": a} if isinstance(a, str) else a
        return {lg: [{"path": _inp(cfg, p), "caption_vn": "", "caption_en": ""}] for lg, p in paths.items()}
    if "drawio" not in s:
        return {"vn": [], "en": []}
    from Core.Tools.drawio_layout import ensure_layout
    dr = s["drawio"]
    folder = _inp(cfg, dr.get("thu_muc") or os.path.join("TBKQ", "_diagrams"))
    tay = dr.get("tay") or []

    def make_plan():
        import fitz
        from PIL import Image
        mb = dr["mat_bang"]
        os.makedirs(folder, exist_ok=True)
        raw = os.path.join(folder, "_mat_bang_raw.png")
        fitz.open(_inp(cfg, mb["pdf"]))[mb["trang"] - 1].get_pixmap(
            dpi=mb.get("dpi", 600), clip=fitz.Rect(*mb["clip"])).save(raw)
        plan = Image.open(raw).convert("RGB").rotate(mb.get("xoay", 0), expand=True)
        os.remove(raw)
        return _erase_handwriting(plan, [t[0] for t in tay])

    markers = []
    for (x0, y0, x1, y1), text, kind in tay:
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        if kind == "hepa":
            markers.append({"preset": "hepa", "text": text, "x": cx - 12, "y": cy + 4})
        else:
            markers.append({"preset": "dust", "text": text, "x": cx, "y": cy, "font_size": 46})
    sym = dr.get("ky_hieu") or []
    legend = {lg: list(zip(sym, dr["chu_giai"][lg])) for lg in ("vn", "en")} if dr.get("chu_giai") else None
    pngs = ensure_layout(folder, make_plan, markers, legend=legend, legend_cols=dr.get("cot"))
    return {lang: [{"path": p, "caption_vn": "", "caption_en": ""}] for lang, p in pngs.items()}


def _summary(cfg, R_, room, en):
    key = "chi_tieu_en" if en else "chi_tieu_vn"
    if room.get(key):
        return list(room[key])
    n = sum(len(g["files"]) for g in (R_.bui or []) if g["room"]["vn"] == room["vn"])
    return [f"Particle concentration: {n:02d} locations (1 – {n})." if en else
            f"Nồng độ hạt bụi: {n:02d} vị trí (1 – {n})."] if n else []


def results_data(cfg, R_) -> dict:
    rd = {}
    if R_.bui:
        rd["bui_3kenh"] = []
        for cap in dict.fromkeys(g["cap"] for g in R_.bui):
            gs = [g for g in R_.bui if g["cap"] == cap]
            rd["bui_3kenh"].append({
                "cap": cap, "gioi_han": list(gs[0]["lim"]), "trang_so_do": str(cfg["bui"].get("trang_so_do") or ""),
                "diem": [{"khu_vuc": g["room"]["vn"], "khu_vuc_en": g["room"]["en"], "vi_tri": n,
                          "gia_tri": R_.dust_vals(f)} for g in gs for n, f in zip(g["nhan"], g["files"])]})
    if R_.na:
        na, no = cfg["nhiet_am"], cfg.get("do_on") or {}
        on = {x["phong"]: x for x in R_.on}
        rd["nhiet_am"] = {
            "dong": [{"khu_vuc": x["phong"], "nhiet_do": vn(x["t_avg"]), "do_am": vn(x["rh_avg"]),
                      "do_on": vn(on[x["phong"]]["avg"]) if x["phong"] in on else "-"} for x in R_.na],
            "muc_nhiet_do": na.get("muc_t") or "-", "muc_do_am": na.get("muc_rh") or "-",
            "muc_do_on": "-" if (no.get("khong_danh_gia") or not no.get("muc")) else no["muc"]}
    if R_.dp:
        rd["chenh_ap"] = {"dong": [{"khu_vuc_1": x["a"], "khu_vuc_2": x["b"], "khu_vuc_2_en": x.get("b_en", x["b"]),
                                    "gia_tri": vn(x["avg"]), "muc": x.get("muc") or "-"} for x in R_.dp]}
    if R_.ll:
        ll = R_.ll
        rd["luu_luong"] = [{"muc_ach": ll.get("muc_ach"), "trang_so_do": str(ll.get("trang_so_do") or ""),
                            "diem": [{"khu_vuc": ll["phong"], "vi_tri": f"HEPA {h}", "luu_luong": ll["hepa"][h]}
                                     for h in sorted(ll["hepa"])],
                            "phong": {ll["phong"]: {"tong": ll["total"], "the_tich": vn(ll["vol"]), "ach": vn(ll["ach"])}}}]
    rd.update(cfg.get("results_data") or {})
    return rd


def make_dossier(cfg, R_, lay):
    from Core.Models import Dossier, ClientInfo, PersonnelInfo, MonitoringLocation
    from Core.Tools.equipment_names import eq
    cl = ClientInfo(**cfg["client"])
    sd = cfg["sample_date"]
    st = cfg.get("trang_thai") or {}
    proc = cfg.get("procedure") or "QUATEST 3 3030:2025, N2.TC.PS.01"
    locs = [MonitoringLocation(name_vn=r["vn"], name_en=r["en"], area_m2=str(r.get("area", "")),
                               clean_class=r["cap"], state_vn=st.get("vn", ""), state_en=st.get("en", ""),
                               points_summary_vn=_summary(cfg, R_, r, False),
                               points_summary_en=_summary(cfg, R_, r, True)) for r in cfg["phong"]]
    return Dossier(
        code=cfg["code"], cert_date=_dt.date.today().strftime("%d/%m/%Y"), sample_date=sd, reg_date=cfg["reg_date"],
        sample_time_vn=f"Ngày {sd} từ {cfg['start']} đến {cfg['end']}", sample_time_en=f"From {sd}",
        sub_no=None, is_multi_cert=False, dossier_type="cleanroom",
        scope_vn=cfg.get("scope_vn") or "Giám định chất lượng phòng sạch",
        scope_en=cfg.get("scope_en") or "Cleanroom performance inspection",
        location_desc_vn=cfg.get("location_vn") or f"Phòng sạch của {cl.name_vn} - {cl.address_vn}",
        location_desc_en=cfg.get("location_en") or f"Cleanroom of {cl.name_en} - {cl.address_en}",
        procedure_vn=proc, procedure_en=proc,
        standards_vn=cfg.get("standards_vn") or "ISO 14644-1:2015",
        standards_en=cfg.get("standards_en") or "ISO 14644-1:2015",
        client=cl, personnel=PersonnelInfo(executor=cfg["executor"]),
        equipments=[eq(x) for x in cfg["equipments"]], locations=locs,
        photos=photos(cfg), layouts=lay.get("vn") or [], results_data=results_data(cfg, R_),
        input_dir=cfg["_input"], output_dir="", network_dir="",
    )


# ---------------------------------------------------------------------------------------------------------------------
# Hậu xử lý DOCX — mỗi bước một hàm op(doc, c); YAML chọn bước và thứ tự (tbkq_sau / bckq_sau)
# ---------------------------------------------------------------------------------------------------------------------
class C:
    def __init__(self, cfg, R_, is_en, bckq, client):
        self.cfg, self.R, self.is_en, self.bckq, self.client = cfg, R_, is_en, bckq, client


def _qn(x):
    from docx.oxml.ns import qn
    return qn(x)


def _el(tag):
    from docx.oxml import OxmlElement
    return OxmlElement(tag)


def _ptext(el):
    return "".join(t.text or "" for t in el.iter(_qn("w:t")))


def _keep(p_el):
    pPr = p_el.get_or_add_pPr()
    if pPr.find(_qn("w:keepNext")) is None:
        pPr.insert(0, _el("w:keepNext"))


def _is_note_table(el) -> bool:
    return el is not None and el.tag == _qn("w:tbl") and _ptext(el).strip().startswith(("Ghi chú", "Note"))


def _replace_in_paragraph(p_el, old: str, new: str) -> bool:
    ts = list(p_el.iter(_qn("w:t")))
    full = "".join(t.text or "" for t in ts)
    i = full.find(old)
    if i < 0:
        return False
    j, pos, done = i + len(old), 0, False
    for t in ts:
        s, e = pos, pos + len(t.text or "")
        pos = e
        if e <= i or s >= j:
            continue
        txt = t.text or ""
        a, b = max(i, s) - s, min(j, e) - s
        t.text = txt[:a] + ("" if done else new) + txt[b:]
        t.set(_qn("xml:space"), "preserve")
        done = True
    return True


def op_bia_danh_sach(doc, c):
    """Thiết bị / Căn cứ (Table 0): bỏ numPr (tránh '- - '), thụt 0 để mọi dòng '- ' thẳng hàng (AGENTS mục 14)."""
    for row in doc.tables[0].rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                if not p.text.lstrip().startswith("- "):
                    continue
                pPr = p._p.get_or_add_pPr()
                for el in pPr.findall(_qn("w:numPr")) + pPr.findall(_qn("w:ind")):
                    pPr.remove(el)
                ind = _el("w:ind")
                ind.set(_qn("w:left"), "0")
                ind.set(_qn("w:hanging"), "0")
                pPr.append(ind)


def op_bo_3_kenh(doc, c):
    old = " (3 particle sizes)" if c.is_en else " (3 kênh hạt)"
    for p in doc.element.body.iter(_qn("w:p")):
        while _replace_in_paragraph(p, old, ""):
            pass


def op_hang_khu_vuc_560(doc, c):
    """Bảng khu vực: hàng ép cao -> 560 atLeast (AGENTS 15 [Row Too Tall])."""
    for t in doc.tables:
        hdr = " ".join(cc.text for cc in t.rows[0].cells)
        if ("Cấp sạch" in hdr or "Class" in hdr) and len(t.columns) >= 3:
            for tr in t._tbl.findall(_qn("w:tr"))[1:]:
                for h in tr.iter(_qn("w:trHeight")):
                    if int(h.get(_qn("w:val"), "0")) > 760:
                        h.set(_qn("w:val"), "560")


def op_giu_tieu_de_bang(doc, c):
    """Tiêu đề mục ngay trước bảng -> keepNext; tiêu đề cột + vài dòng đầu đi liền (AGENTS mục 3)."""
    for el in doc.element.body.iterchildren(_qn("w:tbl")):
        prev = el.getprevious()
        if prev is not None and prev.tag == _qn("w:p") and _ptext(prev).strip():
            _keep(prev)
            rows = el.findall(_qn("w:tr"))
            for tr in rows[:min(5, len(rows) - 1)]:
                for p_el in tr.iter(_qn("w:p")):
                    _keep(p_el)


def op_giu_khoi_ket_qua(doc, c):
    """Bảng kết quả ngắn + bảng Ghi chú + 'Đánh giá:' + câu kết luận cùng trang; câu kết luận chỉ keepLines."""
    def kn(el, on=True):
        for p_el in ([el] if el.tag == _qn("w:p") else list(el.iter(_qn("w:p")))):
            ppr = p_el.get_or_add_pPr()
            for x in ppr.findall(_qn("w:keepNext")):
                ppr.remove(x)
            if on:
                ppr.insert(0, _el("w:keepNext"))

    for tbl in list(doc.element.body.iterchildren(_qn("w:tbl")))[1:]:
        nxt, gaps = tbl.getnext(), []
        while nxt is not None and nxt.tag == _qn("w:p") and not _ptext(nxt).strip():
            gaps.append(nxt)
            nxt = nxt.getnext()
        if nxt is None or nxt.tag != _qn("w:tbl") or not _ptext(nxt).strip().startswith(("Ghi chú", "Note")):
            continue
        rows = tbl.findall(_qn("w:tr"))
        for tr in (rows if len(rows) <= 12 else rows[-2:]):
            kn(tr)
        for g in gaps:
            kn(g)
        head = nxt.getnext()
        if head is None or head.tag != _qn("w:p"):
            continue
        if _ptext(head).strip() not in ("Đánh giá:", "Assessment:"):
            kn(nxt, False)      # Ghi chú không có Đánh giá theo sau -> không keepNext (E32)
            continue
        kn(nxt)
        kn(head)
        sent = head.getnext()
        if sent is not None and sent.tag == _qn("w:p"):
            kn(sent, False)
            ppr = sent.get_or_add_pPr()
            if ppr.find(_qn("w:keepLines")) is None:
                ppr.insert(0, _el("w:keepLines"))


def op_giu_nhom_phong(doc, c):
    """Bảng kết quả có cột khu vực gộp dọc: các dòng cùng một khu vực đi liền nhau."""
    for tbl in list(doc.element.body.iterchildren(_qn("w:tbl")))[1:]:
        rows = tbl.findall(_qn("w:tr"))

        def cont(tr):
            tcs = tr.findall(_qn("w:tc"))
            vm = tcs[0].find(f"{_qn('w:tcPr')}/{_qn('w:vMerge')}") if tcs else None
            return vm is not None and vm.get(_qn("w:val")) in (None, "continue")
        size, group, k = {}, {}, None
        for i, tr in enumerate(rows):
            k = k if cont(tr) and k is not None else i
            size[k] = size.get(k, 0) + 1
            group[i] = k
        for i, (tr, nxt) in enumerate(zip(rows[2:], rows[3:]), 2):
            if cont(nxt) and size[group[i]] <= 8:
                for p_el in tr.iter(_qn("w:p")):
                    _keep(p_el)


def op_giu_duoi_bang(doc, c):
    """2 dòng cuối bảng + bảng Ghi chú (+ Đánh giá) đi liền (AGENTS mục 3)."""
    def keep(trs):
        for tr in trs:
            for p_el in tr.iter(_qn("w:p")):
                _keep(p_el)
    for tbl in list(doc.element.body.iterchildren(_qn("w:tbl"))):
        note, gaps = tbl.getnext(), []
        while note is not None and note.tag == _qn("w:p") and not _ptext(note).strip():
            gaps.append(note)
            note = note.getnext()
        if _is_note_table(tbl) or not _is_note_table(note):
            continue
        keep(gaps)
        after = note.getnext()
        assess = after is not None and after.tag == _qn("w:p") and \
            _ptext(after).strip().startswith(("Đánh giá", "Assessment"))
        keep(tbl.findall(_qn("w:tr"))[-2:])
        note_rows = note.findall(_qn("w:tr"))
        keep(note_rows if assess else note_rows[:-1])


def op_bo_doan_trong_muc(doc, c):
    """Đoạn trống sót giữa câu Đánh giá và tiêu đề mục kế -> bỏ, tiêu đề sau space_before 6pt; câu kết luận
    sau 'Đánh giá:' chỉ keepLines (AGENTS mục 3)."""
    from docx.shared import Pt
    from docx.text.paragraph import Paragraph
    body = doc.element.body

    def empty(el):
        return el.tag == _qn("w:p") and not _ptext(el).strip() and el.find(_qn("w:r")) is None
    for el in list(body.iterchildren(_qn("w:p"))):
        if el.getparent() is None or _ptext(el).strip() or el.find(_qn("w:r")) is not None \
                or el.find(f"{_qn('w:pPr')}/{_qn('w:sectPr')}") is not None:
            continue
        prev = el.getprevious()
        while prev is not None and empty(prev):
            prev = prev.getprevious()
        nxt = el.getnext()
        while nxt is not None and empty(nxt):
            nxt = nxt.getnext()
        if prev is None or nxt is None or prev.tag != _qn("w:p") or nxt.tag != _qn("w:p") or not _ptext(nxt).strip():
            continue
        el.getparent().remove(el)
        Paragraph(nxt, None).paragraph_format.space_before = Pt(6)
    for el in body.iterchildren(_qn("w:p")):
        prev = el.getprevious()
        if prev is None or prev.tag != _qn("w:p") or not _ptext(prev).strip().startswith(("Đánh giá", "Assessment")):
            continue
        pf = Paragraph(el, None).paragraph_format
        pf.keep_with_next = False
        pf.keep_together = True


def op_bo_doan_trong_cuoi(doc, c):
    """Bỏ đoạn trống cuối văn bản và ngay trước đoạn chứa đường kết thúc."""
    MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
    paras = list(doc.element.body.iterchildren(_qn("w:p")))
    for el in reversed(paras):
        if el.find(_qn("w:r")) is not None or el.find(f"{_qn('w:pPr')}/{_qn('w:sectPr')}") is not None:
            break
        el.getparent().remove(el)
    paras = list(doc.element.body.iterchildren(_qn("w:p")))
    ending = next((p for p in reversed(paras) if next(p.iter(MC), None) is not None), None)
    if ending is None:
        return
    prev = ending.getprevious()
    while prev is not None and prev.tag == _qn("w:p") and not _ptext(prev).strip() \
            and next(prev.iter(MC), None) is None and prev.find(_qn("w:r")) is None:
        nxt = prev.getprevious()
        prev.getparent().remove(prev)
        prev = nxt


def op_tong_trang_phu_luc(doc, c):
    from Core.Builders.tag_context import appendix_total_field
    appendix_total_field(doc)


def op_chi_so_tren_ghi_chu(doc, c):
    """'(n) …' đầu dòng bảng Ghi chú -> '(n)' chỉ số trên."""
    from docx.text.run import Run
    for tbl in doc.element.body.iterchildren(_qn("w:tbl")):
        if not _is_note_table(tbl):
            continue
        for r_el in list(tbl.iter(_qn("w:r"))):
            ts = r_el.findall(_qn("w:t"))
            m = re.match(r"^\s*(\(\d\))(.*)$", ts[0].text or "") if len(ts) == 1 else None
            if not m:
                continue
            run = Run(r_el, None)
            if run.font.superscript:
                continue
            if m.group(2):
                rest = copy.deepcopy(r_el)
                r_el.addnext(rest)
                Run(rest, None).text = m.group(2)
            run.text = m.group(1)
            run.font.superscript = True


def op_ghi_chu_11pt(doc, c):
    from Core.Builders.tag_context import style_note_tables
    style_note_tables(doc)


def op_to_vang(doc, c):
    """Tô vàng riêng phần '………' (thân văn bản, bảng, header/footer)."""
    from Core.Builders.tag_context import PLACEHOLDER
    roots = [doc.element.body]
    for s in doc.sections:
        roots += [s.header._element, s.footer._element, s.first_page_header._element]
    for root in roots:
        for r in list(root.iter(_qn("w:r"))):
            t = r.find(_qn("w:t"))
            if t is None or PLACEHOLDER not in (t.text or "") or len(r.findall(_qn("w:t"))) != 1:
                continue
            parts = t.text.split(PLACEHOLDER)
            pieces = []
            for i, part in enumerate(parts):
                if part:
                    pieces.append((part, False))
                if i < len(parts) - 1:
                    pieces.append((PLACEHOLDER, True))
            parent, idx = r.getparent(), r.getparent().index(r)
            if [x for x in r if x.tag not in (_qn("w:rPr"), _qn("w:t"))]:
                lead = copy.deepcopy(r)
                for x in list(lead):
                    if x.tag == _qn("w:t"):
                        lead.remove(x)
                parent.insert(idx + 1, lead)
                idx += 1
            for k, (txt, hl) in enumerate(pieces):
                nr = copy.deepcopy(r)
                for x in list(nr):
                    if x.tag not in (_qn("w:rPr"), _qn("w:t")):
                        nr.remove(x)
                nt = nr.find(_qn("w:t"))
                nt.text = txt
                nt.set(_qn("xml:space"), "preserve")
                if hl:
                    rpr = nr.find(_qn("w:rPr"))
                    if rpr is None:
                        rpr = _el("w:rPr")
                        nr.insert(0, rpr)
                    h = _el("w:highlight")
                    h.set(_qn("w:val"), "yellow")
                    rpr.append(h)
                parent.insert(idx + 1 + k, nr)
            parent.remove(r)


def op_to_vang_ca_run(doc, c):
    """Tô vàng cả run chứa '………' (thân văn bản) — cách của 138143."""
    from Core.Builders.tag_context import PLACEHOLDER
    for r in list(doc.element.body.iter(_qn("w:r"))):
        t = r.find(_qn("w:t"))
        if t is None or PLACEHOLDER not in (t.text or ""):
            continue
        rpr = r.find(_qn("w:rPr"))
        if rpr is None:
            rpr = _el("w:rPr")
            r.insert(0, rpr)
        if rpr.find(_qn("w:highlight")) is None:
            h = _el("w:highlight")
            h.set(_qn("w:val"), "yellow")
            rpr.append(h)


def op_giu_doan_dan(doc, c):
    """BCKQ: 'Hình ảnh', 'Sơ đồ', 'Báo cáo của GĐV' đi liền phần sau."""
    for p in doc.paragraphs:
        if p.text.strip().startswith(("Hình ảnh", "Sơ đồ", "Báo cáo của GĐV")):
            p.paragraph_format.keep_with_next = True


def op_ghi_chu_so_vi_tri_bui(doc, c):
    """Ghi chú bảng khu vực: số vị trí đo bụi do khách hàng chỉ định (BBLM), không theo Bảng A.1."""
    new = (f"Number of particle concentration measuring points was indicated by {c.client.name_en}." if c.is_en else
           f"Số lượng vị trí đo nồng độ hạt bụi được chỉ định bởi {c.client.name_vn}.")
    hit = 0
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if re.search(r"(bảng A1|Table A\.?1|table A\.?1)", p.text) and p.text.strip() != new:
                        runs = p.runs
                        runs[0].text = new
                        for r in runs[1:]:
                            r._r.getparent().remove(r._r)
                        hit += 1
    if not hit:
        print("[WARNING] không tìm thấy ghi chú 'bảng A1' để sửa")


def _src(c):
    mn = c.cfg.get("muc_nguon") or {}
    return mn.get("en" if c.is_en else "vn")


def op_muc_trong_tai_lieu(doc, c):
    """'… được cung cấp bởi <KH>.' -> '… được cung cấp trong <tài liệu KH>.' ở câu Đánh giá (muc_nguon)."""
    from Core.Styling.paragraphs import set_assessment_paragraph
    old = f"provided by {c.client.name_en}." if c.is_en else f"được cung cấp bởi {c.client.name_vn}."
    new = f"provided in {_src(c)}." if c.is_en else f"được cung cấp trong {_src(c)}."
    for p in doc.paragraphs:
        s = p.text.strip()
        if s.endswith(old) and any(w in s for w in ("phù hợp", "compl")):
            set_assessment_paragraph(p, s[: -len(old)] + new, font_size=13)


def op_danh_gia_nhiet_am(doc, c):
    """Câu đánh giá nhiệt độ - độ ẩm - độ ồn: tách chỉ tiêu đạt / không đạt (1 phòng, mức trong muc_nguon)."""
    from Core.Styling.paragraphs import set_assessment_paragraph
    is_en, OK = c.is_en, c.R.ok
    names = ({"t": "temperature", "rh": "humidity", "noise": "noise level"} if is_en else
             {"t": "nhiệt độ", "rh": "độ ẩm", "noise": "độ ồn"})
    ok = [names[k] for k in ("t", "rh", "noise") if OK.get(k) is True]
    ng = [names[k] for k in ("t", "rh", "noise") if OK.get(k) is False]

    def join(xs):
        return xs[0] if len(xs) == 1 else ", ".join(xs[:-1]) + (" and " if is_en else " và ") + xs[-1]
    rm = c.R.rooms[c.R.na[0]["phong"]]
    room = f"“{rm['en'] if is_en else rm['vn']}”"
    src = _src(c)
    if not ng or not ok:
        xs, good = (ok, True) if ok else (ng, False)
        if is_en:
            txt = (f"The measurement result of {join(xs)} in {room} {'complied' if good else 'did not comply'} with "
                   f"the corresponding permissible limits provided in {src}.")
        else:
            txt = (f"Kết quả đo {join(xs)} tại {room} {'phù hợp' if good else 'không phù hợp'} với mức quy định "
                   f"tương ứng được cung cấp trong {src}.")
    elif is_en:
        txt = (f"The measurement result of {join(ok)} in {room} complied with, and the measurement result of "
               f"{join(ng)} did not comply with the corresponding permissible limits provided in {src}.")
    else:
        txt = (f"Kết quả đo {join(ok)} tại {room} phù hợp, kết quả đo {join(ng)} không phù hợp với mức quy định "
               f"tương ứng được cung cấp trong {src}.")
    key = ("temperature", "humidity") if is_en else ("nhiệt độ", "độ ẩm")
    for p in doc.paragraphs:
        s = p.text.strip()
        if all(k in s.lower() for k in key) and any(w in s for w in ("phù hợp", "compl", "did not", "………")) \
                and not s.startswith(("Đánh giá", "Assessment")):
            set_assessment_paragraph(p, txt, font_size=13)
            return
    print("[WARNING] không tìm thấy câu đánh giá nhiệt độ - độ ẩm")


def _set_cell_runs(cell, text):
    runs = cell.paragraphs[0].runs
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def op_do_on_khong_danh_gia(doc, c):
    """Độ ồn có mức nhưng không đánh giá (do_on.khong_danh_gia, AGENTS 8C): TBKQ — tiêu đề cột 'Độ ồn ⁽ⁿ⁾' + ghi
    chú ⁽ⁿ⁾ lý do dưới bảng nhiệt ẩm; BCKQ — dòng '- Chỉ tiêu không đánh giá: Độ ồn …' dưới bảng Đánh giá."""
    kd = (c.cfg.get("do_on") or {}).get("khong_danh_gia") or {}
    if c.bckq:
        from docx.shared import Pt
        from docx.text.paragraph import Paragraph
        tbl = next(t for t in doc.tables if "Chỉ tiêu không đạt" in t._tbl.xpath("string(.)"))
        ref = next(p for p in doc.paragraphs if p.text.strip().startswith("- Kết quả đo"))
        el = copy.deepcopy(ref._p)
        tbl._tbl.addnext(el)
        p = Paragraph(el, ref._parent)
        runs = p.runs
        runs[0].text = f"- Chỉ tiêu không đánh giá: Độ ồn ({vn(c.R.on[0]['avg'])} dBA) — {kd['bckq']}"
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        p.paragraph_format.space_before = Pt(6)
        return
    from docx.table import Table, _Row
    from docx.text.run import Run
    head = "Noise" if c.is_en else "Độ ồn"
    for tbl in doc.element.body.iterchildren(_qn("w:tbl")):
        s = tbl.xpath("string(.)")
        if "%RH" not in s or head not in s:
            continue
        nt = tbl.getnext()
        while nt is not None and nt.tag != _qn("w:tbl"):
            nt = nt.getnext()
        assert nt is not None and _is_note_table(nt)
        notes = Table(nt, doc)
        marks = [(int(m.group(1)), r) for r in notes.rows
                 for m in [re.match(r"\((\d)\)", r.cells[0].text.strip())] if m]
        n, src = max(marks, key=lambda x: x[0])
        n += 1
        t = Table(tbl, doc)
        cell = next(cc for cc in t.rows[0].cells if cc.text.strip().startswith(head))
        r0 = cell.paragraphs[0].runs[0]
        rest = r0.text[len(head):]
        r0.text = head + " "
        sup = copy.deepcopy(r0._r)
        r0._r.addnext(sup)
        tail = copy.deepcopy(r0._r)
        sup.addnext(tail)
        Run(sup, r0._parent).text = f"({n})"
        Run(sup, r0._parent).font.superscript = True
        Run(tail, r0._parent).text = rest
        new = copy.deepcopy(src._tr)
        src._tr.addnext(new)
        row = _Row(new, notes)
        _set_cell_runs(row.cells[0], f"({n}) …")
        _set_cell_runs(row.cells[1], kd["en" if c.is_en else "vn"])
        return
    print("[WARNING] không tìm thấy bảng nhiệt ẩm - độ ồn")


def op_dam_khong_dat(doc, c):
    """Giá trị không đạt in đậm (AGENTS mục 3): nhiệt độ, độ ẩm, độ ồn, chênh áp, ACH."""
    R_, OK = c.R, c.R.ok
    targets = []
    if OK.get("t") is False:
        targets += [vn(x["t_avg"]) for x in R_.na]
    if OK.get("rh") is False:
        targets += [vn(x["rh_avg"]) for x in R_.na]
    if OK.get("noise") is False:
        targets += [vn(x["avg"]) for x in R_.on]
    if OK.get("dp") is False:
        targets += [vn(x["avg"]) for x in R_.dp]
    if OK.get("ach") is False:
        targets.append(vn(R_.ll["ach"]))
    targets = [x.replace(",", ".") if c.is_en else x for x in targets]
    for t in doc.tables:
        if not any(k in t._tbl.xpath("string(.)") for k in ("%RH", "Pa", "ACH")):
            continue
        for row in t.rows[1:]:
            if "Mức quy định" in row.cells[0].text or "limit" in row.cells[0].text.lower():
                continue
            for cell in row.cells:
                if cell.text.strip() in targets:
                    for p in cell.paragraphs:
                        for r in p.runs:
                            r.bold = True


def op_lap_trang(doc, c):
    """Lấp trang phụ lục (cau_hinh.lap_trang): hàng dữ liệu bảng nhiệt ẩm / chênh áp cao `hang` twips; độ rộng cột
    bảng chênh áp (pct, tổng 5000); đổi cỡ ảnh theo bảng cx cũ -> mới (EMU)."""
    lt = c.cfg.get("lap_trang") or {}
    W = _qn("w:w")
    for t in doc.tables:
        s = t._tbl.xpath("string(.)")
        if "%RH" in s and ("Độ ồn" in s or "Noise" in s):
            rows = t.rows[1:-1]
        elif "Khu vực đo 2" in s or "Measurement area 2" in s or "area 2" in s.lower():
            rows = t.rows[1:]
            cw = lt.get("cot_chenh_ap") or {}
            widths = cw.get("Area 1") if "Area 1" in s else cw.get("*")
            if widths:
                grid = t._tbl.find(_qn("w:tblGrid"))
                tot = sum(int(g.get(W)) for g in grid)
                for g, w in zip(grid, widths):
                    g.set(W, str(round(tot * w / 5000)))
                for r in t.rows:
                    for tc, w in zip(r._tr.findall(_qn("w:tc")), widths):
                        tcw = tc.find(f"{_qn('w:tcPr')}/{_qn('w:tcW')}")
                        if tcw is not None and tcw.get(_qn("w:type")) == "pct":
                            tcw.set(W, str(w))
        else:
            continue
        if lt.get("hang"):
            for r in rows:
                h = r._tr.find(f"{_qn('w:trPr')}/{_qn('w:trHeight')}")
                if h is not None:
                    h.set(_qn("w:val"), str(lt["hang"]))
                    h.set(_qn("w:hRule"), "atLeast")
    cxmap = {int(k): int(v) for k, v in (lt.get("anh_cx") or {}).items()}
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
    a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    for inl in doc.element.body.iter(f"{ns}inline"):
        ext = inl.find(f"{ns}extent")
        cx, cy = int(ext.get("cx")), int(ext.get("cy"))
        new = cxmap.get(cx)
        if not new:
            continue
        ncy = round(cy * new / cx)
        ext.set("cx", str(new))
        ext.set("cy", str(ncy))
        for e in inl.iter(f"{a}ext"):
            if e.get("cx") == str(cx):
                e.set("cx", str(new))
                e.set("cy", str(ncy))


def op_kh_bo_sung_pyc(doc, c):
    """BCKQ: 'Các bất thường …: [X] Có' + dòng nghiêng KH bổ sung PYC đổi tên (client_tbkq — AGENTS 15)."""
    from docx.text.run import Run
    p = next(p for p in doc.paragraphs if p.text.strip().startswith("Các bất thường trong quá trình giám định"))
    runs = p.runs
    for r in runs:
        if "] Có" in r.text:
            r.text = r.text.replace("[  ] Có", "[X] Có").replace("[X] không", "[  ] không")
    assert p.text.startswith("Các bất thường trong quá trình giám định: [X] Có"), p.text
    br = copy.deepcopy(runs[-1]._r)
    for t in [x for x in br if x.tag != _qn("w:rPr")]:
        br.remove(t)
    br.append(_el("w:br"))
    runs[-1]._r.addnext(br)
    note = copy.deepcopy(runs[0]._r)
    br.addnext(note)
    r = Run(note, p)
    r.text = (f"Khách hàng bổ sung Phiếu yêu cầu & nhận thẩm định/ giám định ngày với tên mới "
              f"“{c.cfg['client_tbkq']['name_vn']}”; TBKQ ghi theo tên mới.")
    r.italic = True


OPS = {k[3:]: v for k, v in globals().items() if k.startswith("op_")}


def post(path, ops, c):
    from docx import Document
    doc = Document(path)
    for name in ops:
        if name not in OPS:
            raise SystemExit(f"[LỖI] bước hậu xử lý '{name}' chưa có (có: {', '.join(OPS)})")
        OPS[name](doc, c)
    doc.save(path)


# ---------------------------------------------------------------------------------------------------------------------
# BCKQ, Excel
# ---------------------------------------------------------------------------------------------------------------------
def so(cfg, tail):
    return f"{cfg['code']}/{tail}"


def bckq_refs(cfg, R_):
    sd, out = cfg["sample_date"], []
    if R_.bui:
        out.append(f"- Kết quả đo nồng độ hạt bụi: xem tại phiếu Tính toán kết quả nồng độ hạt bụi số {so(cfg, 'Bụi')} "
                   f"ngày {sd}.")
    if R_.na:
        out.append(f"- Kết quả đo nhiệt độ, độ ẩm: xem tại phiếu Tính toán kết quả nhiệt độ, độ ẩm số "
                   f"{so(cfg, 'Nhiệt độ, độ ẩm')} ngày {sd}.")
    if R_.on:
        out.append(f"- Kết quả đo độ ồn: xem tại phiếu Tính toán kết quả độ ồn số {so(cfg, 'Độ ồn')} ngày {sd}.")
    if R_.dp:
        out.append(f"- Kết quả đo chênh lệch áp suất: xem tại phiếu Kết quả đo chênh lệch áp suất "
                   f"số {so(cfg, 'Chênh áp')} ngày {sd}.")
    if R_.ll:
        out.append(f"- Kết quả đo lưu lượng và số lần trao đổi khí: xem tại phiếu Tính toán vận tốc gió và lưu lượng "
                   f"qua lọc HEPA số {so(cfg, 'Lưu lượng')} ngày {sd}.")
    return out


def bckq_assessment(cfg, R_):
    bk = cfg.get("bckq") or {}
    nhan = bk.get("nhan") or {}
    OK, items = R_.ok, []
    caps = list(dict.fromkeys(g["cap"] for g in (R_.bui or [])))
    if R_.bui:
        items.append(("dust", nhan.get("bui") or f"Nồng độ hạt bụi ({', '.join(caps)})"))
    na, no = cfg.get("nhiet_am") or {}, cfg.get("do_on") or {}
    one = len(R_.na) == 1
    if R_.na:
        items.append(("t", f"Nhiệt độ ({vn(R_.na[0]['t_avg'])} °C; mức {na.get('muc_t')} °C)" if one else
                      f"Nhiệt độ (mức {na.get('muc_t')} °C)"))
        items.append(("rh", f"Độ ẩm ({vn(R_.na[0]['rh_avg'])} %RH; mức {na.get('muc_rh')} %RH)" if one else
                      f"Độ ẩm (mức {na.get('muc_rh')} %RH)"))
    if R_.on:
        items.append(("noise", f"Độ ồn ({vn(R_.on[0]['avg'])} dBA; mức {no.get('muc')} dBA)" if len(R_.on) == 1 else
                      f"Độ ồn (mức {no.get('muc')} dBA)"))
    if R_.dp:
        items.append(("dp", f"Chênh lệch áp suất ({vn(R_.dp[0]['avg'])} Pa; mức {R_.dp[0].get('muc')} Pa)"
                      if len(R_.dp) == 1 else "Chênh lệch áp suất"))
    if R_.ll:
        items.append(("ach", f"Số lần trao đổi khí ({vn(R_.ll['ach'])} lần/giờ; mức ≥ {R_.ll.get('muc_ach')})"))
    dat = [t for k, t in items if OK.get(k) is True]
    khong = [t for k, t in items if OK.get(k) is False]
    can_cu = bk.get("can_cu")
    if not can_cu:
        parts = []
        for cap in caps:
            lim = next(g["lim"] for g in R_.bui if g["cap"] == cap)
            parts.append(f"cấp sạch {cap}: d ≥ 0,5 µm ≤ {_th(lim[0])} hạt/m³; d ≥ 1 µm ≤ {_th(lim[1])} hạt/m³; "
                         f"d ≥ 5 µm ≤ {_th(lim[2])} hạt/m³")
        can_cu = f"ISO 14644-1:2015 ({'; '.join(parts)})" if parts else ""
        if any(OK.get(k) is not None for k in ("t", "rh", "noise", "dp", "ach")):
            can_cu += (";\n" if can_cu else "") + \
                f"Mức quy định do đại diện {cfg['client']['name_vn']} cung cấp."
    return [{"khu_vuc": "; ".join(f"“{r['vn']}”" for r in cfg["phong"]),
             "dat": ";\n".join(dat) or "Không", "khong_dat": ";\n".join(khong) or "Không", "can_cu": can_cu}]


def build_bckq(d, cfg, R_):
    from Core.Builders.bckq_builder import BCKQBuilder
    b = BCKQBuilder(d)
    ctx = b.build_context()
    ctx["tham_chieu"] = bckq_refs(cfg, R_)
    ctx["danh_gia"] = bckq_assessment(cfg, R_)
    out = b.build(ctx=ctx, out_name=f"BCKQ - 1 - phong sach - {cfg['code']}.docx")
    post(out, cfg.get("bckq_sau") or BCKQ_SAU, C(cfg, R_, False, True, d.client))
    return out


def build_excel(cfg, R_):
    """Phiếu tính toán theo form phòng sạch chung (Core/Tools/cleanroom_calc.py, AGENTS 8C)."""
    from Core.Tools.cleanroom_calc import CleanroomCalcBook
    book = CleanroomCalcBook()
    sd = cfg["sample_date"]
    if R_.bui:
        book.dust_aerotrak([{"room": g["room"]["vn"], "cap": g["cap"],
                             "limits": dict(zip(("Ch2", "Ch3", "Ch6"), g["lim"])),
                             "zero": R_.recs[g["zero"]] if g["zero"] else None,
                             "points": [R_.recs[f] for f in g["files"]], "labels": list(g["nhan"])}
                            for g in R_.bui], so=so(cfg, "Bụi"), date=sd, labels=R_.labels)
    if R_.na:
        na = cfg["nhiet_am"]
        book.temp_rh([{"room": x["phong"], "loc": x.get("vi_tri", 1), "t": x["t"], "rh": x["rh"],
                       "lim_t": na.get("muc_t"), "lim_rh": na.get("muc_rh")} for x in R_.na],
                     R_.cal_t, R_.cal_rh, so=so(cfg, "Nhiệt độ, độ ẩm"), date=sd)
    if R_.on:
        no = cfg["do_on"]
        lim = None if no.get("khong_danh_gia") else no.get("muc")
        book.noise([{"room": x["phong"], "loc": x.get("vi_tri", 1), "reads": x["reads"], "lim": lim} for x in R_.on],
                   so=so(cfg, "Độ ồn"), date=sd)
    if R_.dp:
        book.pressure([{"a": x["a"], "b": x["b"], "sign": x.get("sign", ""), "reads": x["doc"], "lim": x.get("muc")}
                       for x in R_.dp], so=so(cfg, "Chênh áp"), date=sd, cal=R_.cal_dp)
    if R_.ll:
        ll = R_.ll
        hepas = [{"name": f"HEPA {hp}", "parts": [
            {"part": f"{hp}-{part}", "date": sd, "time": when.split(" ", 1)[1], "reads": reads}
            for h2, part, when, reads, _avg in ll["flows"] if h2 == hp]} for hp in sorted(ll["hepa"])]
        book.flow([{"room": ll["phong"], "area": float(ll["dien_tich"]), "height": float(ll["cao"]),
                    "lim_ach": f"≥ {ll['muc_ach']}" if ll.get("muc_ach") else None, "hepas": hepas}],
                  so=so(cfg, "Lưu lượng"), date=sd)
    out = os.path.join(cfg["_input"], "ThucHien", f"{cfg['code']} - TinhToanPhongSach.xlsx")
    book.save(out)
    for n in book.notes:
        print(f"[phongsach] {n}")
    print(f"[phongsach] Excel -> {out}")
    return out


# ---------------------------------------------------------------------------------------------------------------------
def run(cfg: dict, pdf: bool = False, only=None, **_):
    from Core.Models import ClientInfo
    from Core.Builders.handlers.cleanroom import CleanroomHandler
    from Core.Tools.qa_check import check_single_docx
    cfg = dict(cfg)
    code, code6 = cfg["code"], cfg["code"][-6:]
    cfg["_input"] = os.path.join(WORKSPACE, "Input", code6)
    R_ = R(cfg)
    print(f"[phongsach] {code}: đạt {R_.ok}")
    lay = layouts(cfg)
    d = make_dossier(cfg, R_, lay)
    d.ensure_output_directories()
    if cfg.get("edoc"):
        from Core.Tools.scan_splitter import write_edoc
        write_edoc(cfg["_input"], code6, {k: [(os.path.normpath(_inp(cfg, f)), p) for f, p in v]
                                          for k, v in cfg["edoc"].items()})
    bblm_client = d.client
    tb_client = ClientInfo(**cfg["client_tbkq"]) if cfg.get("client_tbkq") else bblm_client
    d.client = tb_client                    # TBKQ ghi tên theo PYC bổ sung (AGENTS 15)
    h = CleanroomHandler(d)
    tbkqs = []
    for lg in cfg.get("ngon_ngu") or ["vn", "en"]:
        is_en = lg == "en"
        d.layouts = lay.get(lg) or []
        src = h.build_tbkq(is_en=is_en)
        post(src, cfg.get("tbkq_sau") or TBKQ_SAU, C(cfg, R_, is_en, False, tb_client))
        dst = os.path.join(os.path.dirname(src), f"TBKQ - {'en' if is_en else 'viet'} - phong sach - {code}.docx")
        if os.path.abspath(src) != os.path.abspath(dst):
            os.replace(src, dst)
        tbkqs.append(dst)
    d.layouts = lay.get("vn") or []
    d.client = bblm_client                  # BCKQ + Excel: tên theo BBLM
    bckq = build_bckq(d, cfg, R_)
    xlsx = build_excel(cfg, R_)
    docs = [bckq] + tbkqs
    if pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        ex = PDFExporter(d)
        ex.export_files(docs)
        ex.export_excel_files([xlsx])
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=d.code).get('status')}\t{os.path.basename(p)}")
    return docs + [xlsx]
