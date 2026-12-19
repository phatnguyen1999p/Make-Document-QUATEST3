# -*- coding: utf-8 -*-
r"""
Bộ dựng chung hồ sơ PHÒNG SẠCH — ``bo_dung: phongsach`` (đợt 5, 12/12/2026; AGENTS mục 8C, 10).
Thay ``build_<6 số>.py`` riêng cho hồ sơ phòng sạch thông thường: nồng độ hạt bụi (AeroTrak 9350, 3 kênh ISO),
nhiệt độ - độ ẩm, độ ồn, chênh áp, lưu lượng HEPA + ACH. Mẫu: ``HoSo/146815.yaml`` (chỉ bụi, sơ đồ người dùng vẽ),
``HoSo/138143.yaml`` (đủ 5 chỉ tiêu, sơ đồ draw.io, độ ồn không đánh giá, PYC bổ sung đổi tên).
Đợt 6 (12/12/2026): Lasair III 110 (6 / 3 kênh, nhiều trạng thái — 132809), cấp sạch GMP A–D theo WHO TRS 961
kèm vi sinh không khí Buck (127215), nhiều ngày đo (``dot``), bỏ phần mức khi KH không cung cấp.
Đợt 7 (12/12/2026): GMP theo căn cứ khác WHO (TT 14/2012 — 131671), hiệu chỉnh Feller vi sinh, BCKQ bảng vi sinh.
Vi sinh không khí / bề mặt khuôn K Pack: bộ dựng ``vi_sinh`` (143038).
Chưa gồm (vẫn script riêng): buồng LAF tự dựng TBKQ (125256), ICU nhiều đợt (120423), quét rò rỉ HEPA (067460),
bảng tự dựng (098696).

    python lam.py <6 số> [--pdf]

``cau_hinh``:

    code, reg_date, sample_date, start, end          # BBLM
    dot: [{ngay, start, end}, ...]                   # nhiều ngày hiện trường (thay sample_date / start / end)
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
    bui: {may: aerotrak | lasair, file: <6ChannelFixed.xlsx | database.csv>, ngay, trang_so_do: "2",
          nhom: [{phong, zero, files: [..] | "a-b", nhan: [..], trang_thai: nghi | hd, kenh: [chỉ số Size Lasair]}],
          gioi_han: [...] (mặc định theo cấp ISO / GMP), khong_gioi_han: "- (3)",
          ghi_chu_khong_gioi_han: {vn, en}}
    gmp: {basis_vn, basis_en, gioi_han: {C: [352000, 2900]}}   # cấp phòng A–D = GMP (WHO TRS 961, trạng thái nghỉ)
    vi_sinh: {luu_luong_lpm, phut, kqtn: {so, ngay, ngay_gui_mau, ngay_yc, ngay_nhan}, blank: {mau, kq}, muc: {C: 100},
              trang_so_do, feller_lo: 380 (hiệu chỉnh theo bảng Conversion Buck B30120), bckq_bang: true (BCKQ bảng
              viện dẫn vi sinh + khối "Gửi mẫu thử nghiệm" — 131671),
              dong: [{phong, vi_tri: VS1, mau: 5, cfu: 0 | "< 1" | kq: "< 5"}]}   # Buck, tổng số VSV hiếu khí
    nhiet_am: {dong: [{phong, vi_tri, t: [..], rh: [..]}], muc_t, muc_rh,
               cal: {t: [MT, đại lượng, thiết bị, đơn vị, [[chỉ thị, chuẩn, sai số], ..]], rh: [...]}}
    do_on: {dong: [{phong, vi_tri, rnd: <file .rnd Rion> | doc: [..]}], muc: "≤ 65",
            khong_danh_gia: {vn, en, bckq}}          # có mức nhưng không đánh giá do điều kiện hiện trường (8C)
    chenh_ap: {dong: [{a, b, b_en, sign, doc: [..], muc}], cal: [MT, đại lượng, thiết bị, đơn vị]}
    luu_luong: {csv: <thư mục CSV testo 420>, phong, dien_tich, cao, muc_ach, so_file, trang_so_do}
    muc_nguon: {vn, en}                              # mức lấy trong tài liệu KH (đề cương …) — câu Đánh giá
    lap_trang: {hang: 454, cot_chenh_ap: {"Area 1": [..], "*": [..]}, anh_cx: {cũ: mới}}   # bước lap_trang
    edoc: {BBLM: [[file, [trang]]], Ghi Chep: [...], Khac: [...]}   # scan_splitter.write_edoc
    bckq: {can_cu: "…" | {cấp: "…"}, nhan: {bui: "Nồng độ hạt bụi", vi_sinh: "…"}, noi: ", ", ngoac: false}
    thay_tbkq / thay_bckq: [[chữ cũ, chữ mới], ...]   # bước `thay_chu` (sửa tay của người dùng trên Z)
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
ISO_BANG1 = {  # ISO 14644-1:2015 Bảng 1, d ≥ 0,1 / 0,2 / 0,3 / 0,5 / 1 / 5 µm (None = không quy định)
    1: [10, 2, None, None, None, None], 2: [100, 24, 10, None, None, None], 3: [1000, 237, 102, 35, None, None],
    4: [10000, 2370, 1020, 352, 83, None], 5: [100000, 23700, 10200, 3520, 832, None],
    6: [1000000, 237000, 102000, 35200, 8320, 293], 7: [None, None, None, 352000, 83200, 2930],
    8: [None, None, None, 3520000, 832000, 29300], 9: [None, None, None, 35200000, 8320000, 293000],
}
LASAIR_COT = {0: 0, 2: 1, 4: 2, 5: 3, 6: 4, 7: 5}   # chỉ số Size Lasair (0,1; 0,15; 0,2; 0,25; 0,3; 0,5; 1; 5) -> cột Bảng 1
GMP_NGHI = {"A": [3520, 20], "B": [3520, 29], "C": [352000, 2900], "D": [3520000, 29000]}   # WHO TRS 961, nghỉ
GMP_VS = {"B": 10, "C": 100, "D": 200}                                                       # CFU/m³
STATES = {"nghi": ("trạng thái nghỉ", "at-rest state", "Nghỉ"),
          "hd": ("trạng thái hoạt động", "operational state", "Hoạt động")}
VS_NAME = "Vi sinh vật trong không khí (tổng số vi sinh vật hiếu khí)"
VS_LINE_BCKQ = "- Kết quả lấy mẫu vi sinh vật trong không khí:"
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


def r0(x):
    from decimal import Decimal, ROUND_HALF_UP
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def buck_feller(r: int, holes: int) -> int:
    """Số khuẩn lạc sau hiệu chỉnh theo bảng Conversion Buck B30120 (Feller, N lỗ) — như form người dùng:
    Pr = ROUND(N × Σ 1/(N - i + 1), 0), tổng cộng dồn làm tròn 6 số lẻ."""
    acc = 0.0
    for i in range(1, r + 1):
        acc = round(acc + 1 / (holes - i + 1), 6)
    return round(acc * holes)


def is_gmp(cap) -> bool:
    return str(cap).strip() in GMP_NGHI


def sample_date(cfg):
    return cfg.get("sample_date") or cfg["dot"][0]["ngay"]


def sec_date(cfg, key):
    return (cfg.get(key) or {}).get("ngay") or sample_date(cfg)


class R:
    """Số liệu tính sẵn của hồ sơ (dùng chung TBKQ, BCKQ, Excel và các bước hậu xử lý)."""

    def __init__(self, cfg):
        from Core.Builders.tag_context import within
        from Core.Tools.cleanroom_calc import apply_cal
        sd = sample_date(cfg)
        self.ok = {}
        self.rooms = {r["vn"]: r for r in cfg["phong"]}
        self.gmp_lim = {**GMP_NGHI, **{k: list(v) for k, v in ((cfg.get("gmp") or {}).get("gioi_han") or {}).items()}}
        self.bui = None
        b = cfg.get("bui")
        if b:
            self._dust(cfg, b)
        vs = cfg.get("vi_sinh")
        self.vs = []
        if vs:
            vol = float(vs.get("luu_luong_lpm", 100)) * float(vs.get("phut", 2)) / 1000.0
            self.vs_vol = vol
            muc = {**GMP_VS, **(vs.get("muc") or {})}
            for row in vs["dong"]:
                cap = str(self.rooms[row["phong"]]["cap"])
                self.vs.append({**row, "cap": cap, "lim": muc.get(cap),
                                "val": self._vs_value(row, vol, vs.get("feller_lo"))})
            self.vs_caps = list(dict.fromkeys(x["cap"] for x in self.vs))
        na = cfg.get("nhiet_am")
        self.na = []
        if na:
            ct, crh = (_cal((na.get("cal") or {}).get(k), sec_date(cfg, "nhiet_am")) for k in ("t", "rh"))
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
            self.cal_dp = _cal(ca.get("cal"), sec_date(cfg, "chenh_ap"))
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

    # --- bụi ---
    def _dust(self, cfg, b):
        from Core.Tools.cleanroom_calc import read_aerotrak, read_lasair_csv, lasair_conc
        sd = sec_date(cfg, "bui")
        self.may = b.get("may", "aerotrak")
        if self.may == "lasair":
            self.labels, self.recs = None, read_lasair_csv(_inp(cfg, b["file"]))
        else:
            self.labels, self.recs = read_aerotrak(_inp(cfg, b["file"]))
        groups = []
        for g in b["nhom"]:
            room = self.rooms[g["phong"]]
            cap = str(room["cap"])
            files = _files(g["files"])
            need = ([g["zero"]] if g.get("zero") else []) + files
            miss = [f for f in need if f not in self.recs]
            if miss:
                raise SystemExit(f"[FATAL] file đếm hạt thiếu {miss}")
            if self.may == "lasair":
                cls = int(cap.split()[-1])
                kenh = list(g.get("kenh") or ([0, 2, 4, 5, 6, 7] if cls <= 5 else [5, 6, 7]))
                lim = list(g.get("gioi_han") or b.get("gioi_han") or [ISO_BANG1[cls][LASAIR_COT[k]] for k in kenh])
                vals = [[r0(lasair_conc(self.recs[f])[k]) for k in kenh] for f in files]
            else:
                kenh = None
                for f in files:
                    dt = str(self.recs[f].get("Date/Time (dd/mm/yyyy)", ""))[:10]
                    if dt and dt != sd:
                        print(f"[CẢNH BÁO] file đếm hạt {f} đo ngày {dt}, khác ngày đo {sd}")
                if g.get("zero") and any(self.recs[g["zero"]][k] for k in ("Ch1", "Ch2", "Ch3", "Ch6")):
                    print(f"[WARNING] file zero {g['zero']} khác 0")
                if is_gmp(cap):
                    l05, l5 = self.gmp_lim[cap]
                    lim = list(g.get("gioi_han") or [l05, None, l5])
                else:
                    lim = list(g.get("gioi_han") or b.get("gioi_han") or ISO_3KENH[int(cap.split()[-1])])
                vals = [[self.recs[f]["Ch2"], self.recs[f]["Ch3"], self.recs[f]["Ch6"]] for f in files]
            ok = all(v <= l for row in vals for v, l in zip(row, lim) if l is not None)
            groups.append({"room": room, "cap": cap, "lim": lim, "zero": g.get("zero"), "files": files,
                           "nhan": g.get("nhan") or list(range(1, len(files) + 1)), "nhan_yaml": "nhan" in g,
                           "state": g.get("trang_thai"), "kenh": kenh, "vals": vals, "ok": ok})
        self.bui = groups
        self.states = list(dict.fromkeys(g["state"] for g in groups if g["state"]))
        self.ok["dust"] = all(g["ok"] for g in groups)

    def dust_ok(self, cap, state=None):
        gs = [g for g in self.bui or [] if g["cap"] == cap and (state is None or g["state"] == state)]
        return all(g["ok"] for g in gs) if gs else None

    def dust_vals(self, f):
        return [self.recs[f]["Ch2"], self.recs[f]["Ch3"], self.recs[f]["Ch6"]]

    # --- vi sinh ---
    @staticmethod
    def _vs_value(row, vol, feller=None):
        """CFU/đĩa theo KQTN -> CFU/m³; KPH (0 / '< 1') -> '< LOD' theo thể tích; feller = số lỗ đầu Buck (hiệu chỉnh
        theo bảng Conversion trước khi chia thể tích — 131671)."""
        from Core.Builders.tag_context import PLACEHOLDER
        if row.get("kq") not in (None, ""):
            return row["kq"]
        cfu = row.get("cfu")
        if cfu is None:
            return PLACEHOLDER
        if isinstance(cfu, str) or cfu == 0:
            return f"< {round(1 / vol)}"
        return round((buck_feller(cfu, feller) if feller else cfu) / vol)

    def vs_ok(self, cap):
        from Core.Builders.tag_context import PLACEHOLDER, within
        rows = [x for x in self.vs if x["cap"] == cap]
        if not rows:
            return None
        if any(x["val"] == PLACEHOLDER for x in rows) or rows[0]["lim"] is None:
            return None
        return all(within(str(x["val"]).replace(".", ","), f"≤ {x['lim']}") for x in rows)

    @staticmethod
    def _all(xs, has_lim):
        if not has_lim:
            return None
        return all(x is not False for x in xs) if all(x is not None for x in xs) else None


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


def _erase_handwriting(plan, boxes, nguong=(20, 5)):
    """Xóa nét bút xanh trong các hộp (số viết tay thay bằng ký hiệu draw.io kéo thả được).
    nguong (dr, dg): điểm ảnh là mực khi b > r + dr và b > g + dg (tường xanh lơ có g ≈ b -> tăng dg)."""
    import numpy as np
    from PIL import Image, ImageFilter
    a = np.asarray(plan).astype(int)
    r, g, b = a[..., 0], a[..., 1], a[..., 2]
    ink = (b > r + nguong[0]) & (b > g + nguong[1])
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
        if isinstance(a, list):          # nhiều sơ đồ có chú thích: [{anh, vn, en}, ...]
            items = [{"path": _inp(cfg, x["anh"]), "caption_vn": x.get("vn", ""), "caption_en": x.get("en", "")}
                     for x in a]
            return {"vn": items, "en": items}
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
        return _erase_handwriting(plan, [t[0] for t in tay], tuple(dr.get("nguong_but") or (20, 5)))

    markers = []
    for item in tay:          # [hộp, nhãn, preset, {dx, dy, font_size, …}]
        (x0, y0, x1, y1), text, kind = item[:3]
        extra = dict(item[3]) if len(item) > 3 and item[3] else {}
        dx, dy = extra.pop("dx", 0), extra.pop("dy", 0)
        markers.append({"preset": kind, "text": text, "x": (x0 + x1) / 2 + dx, "y": (y0 + y1) / 2 + dy, **extra})
    sym = dr.get("ky_hieu") or []
    legend = {lg: list(zip(sym, dr["chu_giai"][lg])) for lg in ("vn", "en")} if dr.get("chu_giai") else None
    rooms = {lg: [tuple(x) for x in v] for lg, v in dr["phong_chu"].items()} if dr.get("phong_chu") else None
    pngs = ensure_layout(folder, make_plan, markers, rooms, legend, legend_cols=dr.get("cot"))
    return {lang: [{"path": p, "caption_vn": "", "caption_en": ""}] for lang, p in pngs.items()}


def _summary(cfg, R_, room, en):
    key = "chi_tieu_en" if en else "chi_tieu_vn"
    if room.get(key):
        return list(room[key])
    n = sum(len(g["files"]) for g in (R_.bui or []) if g["room"]["vn"] == room["vn"])
    return [f"Particle concentration: {n:02d} locations (1 – {n})." if en else
            f"Nồng độ hạt bụi: {n:02d} vị trí (1 – {n})."] if n else []


def _ket_luan(ok, state, en):
    from Core.Builders.tag_context import verdict
    if not state:
        return verdict(ok, en)
    st = STATES[state]
    return (f"in {st[1]} {'complied' if ok else 'did not comply'}" if en else
            f"ở {st[0]} {'phù hợp' if ok else 'không phù hợp'}")


def results_data(cfg, R_) -> dict:
    rd = {}
    if R_.bui:
        b = cfg["bui"]
        blank = b.get("khong_gioi_han", "-")
        tb = {}
        for g in R_.bui:
            key = (len(g["lim"]), g["cap"], g["state"])
            if key not in tb:
                tb[key] = {"cap": g["cap"], "gioi_han": [("" if is_gmp(g["cap"]) else blank) if x is None else x
                                                         for x in g["lim"]],
                           "trang_so_do": str(b.get("trang_so_do") or ""), "diem": [], "_ok": []}
            t = tb[key]
            t["diem"] += [{"khu_vuc": g["room"]["vn"], "khu_vuc_en": g["room"]["en"], "vi_tri": n, "gia_tri": v}
                          for n, v in zip(g["nhan"], g["vals"])]
            t["_ok"].append(g["ok"])
        for (n, _cap, state), t in tb.items():
            ok = all(t.pop("_ok"))
            if state or is_gmp(_cap):   # kết luận theo trạng thái / GMP; còn lại handler tự tính từ số liệu
                t["ket_luan_vn"], t["ket_luan_en"] = _ket_luan(ok, state, False), _ket_luan(ok, state, True)
            rd.setdefault("bui_6kenh" if n == 6 else "bui_3kenh", []).append(t)
    if R_.vs:
        vs = cfg["vi_sinh"]
        rd["vi_sinh"] = [{"cap": cap, "gioi_han": next(x["lim"] for x in R_.vs if x["cap"] == cap),
                          "trang_so_do": str(vs.get("trang_so_do") or ""),
                          "diem": [{"khu_vuc": x["phong"], "vi_tri": x["vi_tri"], "gia_tri": x["val"]}
                                   for x in R_.vs if x["cap"] == cap]} for cap in R_.vs_caps]
    if R_.na:
        na, no = cfg["nhiet_am"], cfg.get("do_on") or {}
        on = {x["phong"]: x for x in R_.on}
        rd["nhiet_am"] = {
            "dong": [{"khu_vuc": x["phong"], "khu_vuc_en": R_.rooms[x["phong"]]["en"], "nhiet_do": vn(x["t_avg"]),
                      "do_am": vn(x["rh_avg"]),
                      "do_on": vn(on[x["phong"]]["avg"]) if x["phong"] in on else "-"} for x in R_.na],
            "muc_nhiet_do": na.get("muc_t") or "-", "muc_do_am": na.get("muc_rh") or "-",
            "muc_do_on": "-" if (no.get("khong_danh_gia") or not no.get("muc")) else no["muc"]}
        if not (na.get("muc_t") or na.get("muc_rh") or no.get("muc")):
            rd["nhiet_am"].update(ket_luan_vn="-", ket_luan_en="-")
    if R_.dp:
        def en(name, explicit):
            return explicit or (R_.rooms[name]["en"] if name in R_.rooms else name)
        rd["chenh_ap"] = {"dong": [{"khu_vuc_1": x["a"], "khu_vuc_1_en": en(x["a"], x.get("a_en")),
                                    "khu_vuc_2": x["b"], "khu_vuc_2_en": en(x["b"], x.get("b_en")),
                                    "gia_tri": vn(x["avg"]), "muc": x.get("muc") or "-"} for x in R_.dp]}
        if not any(x.get("muc") for x in R_.dp):
            rd["chenh_ap"].update(ket_luan_vn="-", ket_luan_en="-")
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
    sd = sample_date(cfg)
    dots = cfg.get("dot") or [{"ngay": sd, "start": cfg.get("start"), "end": cfg.get("end")}]
    tg_vn = "; ".join(f"{'Ngày' if i == 0 else 'ngày'} {x['ngay']} từ {x['start']} đến {x['end']}"
                      for i, x in enumerate(dots))
    extra = {"inspection_dates": [x["ngay"] for x in dots]} if len(dots) > 1 else {}
    st = cfg.get("trang_thai") or {}
    proc = cfg.get("procedure") or "QUATEST 3 3030:2025, N2.TC.PS.01"
    locs = [MonitoringLocation(name_vn=r["vn"], name_en=r["en"], area_m2=str(r.get("area", "")),
                               clean_class=r["cap"], state_vn=st.get("vn", ""), state_en=st.get("en", ""),
                               points_summary_vn=_summary(cfg, R_, r, False),
                               points_summary_en=_summary(cfg, R_, r, True)) for r in cfg["phong"]]
    return Dossier(
        code=cfg["code"], cert_date=_dt.date.today().strftime("%d/%m/%Y"), sample_date=sd, reg_date=cfg["reg_date"],
        sample_time_vn=tg_vn, sample_time_en=f"From {sd}", **extra,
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


def _keep_front(p_el):
    """keepNext đặt lại ở đầu pPr (bỏ keepNext đã có) — cách của 131671."""
    pPr = p_el.get_or_add_pPr()
    for x in pPr.findall(_qn("w:keepNext")):
        pPr.remove(x)
    pPr.insert(0, _el("w:keepNext"))


def op_giu_tieu_de_bang_dau(doc, c):
    """Như giu_tieu_de_bang nhưng keepNext luôn đặt lại ở đầu pPr (131671)."""
    for el in doc.element.body.iterchildren(_qn("w:tbl")):
        prev = el.getprevious()
        if prev is not None and prev.tag == _qn("w:p") and _ptext(prev).strip():
            _keep_front(prev)
            rows = el.findall(_qn("w:tr"))
            for tr in rows[:min(5, len(rows) - 1)]:
                for p_el in tr.iter(_qn("w:p")):
                    _keep_front(p_el)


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
        if p.text.strip().startswith(("Hình ảnh", "Sơ đồ", "Báo cáo của GĐV", "Gửi mẫu thử nghiệm")):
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
    """Giá trị không đạt in đậm (AGENTS mục 3): nhiệt độ, độ ẩm, độ ồn, chênh áp, ACH.
    Từ 19/12/2026 handler phòng sạch tự in đậm TỪNG ô vượt mức (Core/Styling/fail_style) cho mọi hồ sơ — bước này
    (in đậm cả cột khi có phòng không đạt, kể cả phòng đạt) không chạy nữa; giữ tên để YAML cũ không lỗi."""
    return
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


# --- bảng: lưới cột ---
def _set_tcw(tcW, widths, c0, span):
    w = sum(widths[c0:c0 + span])
    if tcW.get(_qn("w:type")) == "pct":
        tcW.set(_qn("w:w"), str(round(5000 * w / sum(widths))))
    elif tcW.get(_qn("w:type")) == "dxa":
        tcW.set(_qn("w:w"), str(w))


def _grid_cells(tr):
    out, col = [], 0
    trPr = tr.find(_qn("w:trPr"))
    gb = trPr.find(_qn("w:gridBefore")) if trPr is not None else None
    if gb is not None:
        col = int(gb.get(_qn("w:val")))
    for tc in tr.findall(_qn("w:tc")):
        tcPr = tc.find(_qn("w:tcPr"))
        gs = tcPr.find(_qn("w:gridSpan")) if tcPr is not None else None
        span = int(gs.get(_qn("w:val"))) if gs is not None else 1
        out.append((tc, col, span))
        col += span
    return out


def _refresh_tcw(tbl):
    widths = [int(c.get(_qn("w:w"))) for c in tbl.find(_qn("w:tblGrid")).findall(_qn("w:gridCol"))]
    for tr in tbl.findall(_qn("w:tr")):
        for tc, c0, span in _grid_cells(tr):
            tcPr = tc.find(_qn("w:tcPr"))
            tcW = tcPr.find(_qn("w:tcW")) if tcPr is not None else None
            if tcW is not None:
                _set_tcw(tcW, widths, c0, span)


def _drop_grid_column(tbl, gcol: int):
    """Xóa cột lưới `gcol`; nửa độ rộng cho cột 0 (Khu vực), nửa chia các cột số liệu còn lại."""
    grid = tbl.find(_qn("w:tblGrid"))
    cols = grid.findall(_qn("w:gridCol"))
    w_drop = int(cols[gcol].get(_qn("w:w")))
    grid.remove(cols[gcol])
    cols = grid.findall(_qn("w:gridCol"))
    cols[0].set(_qn("w:w"), str(int(cols[0].get(_qn("w:w"))) + w_drop // 2))
    for k in range(2, len(cols)):
        cols[k].set(_qn("w:w"), str(int(cols[k].get(_qn("w:w"))) + w_drop // 2 // (len(cols) - 2)))
    for tr in tbl.findall(_qn("w:tr")):
        for tc, c0, span in _grid_cells(tr):
            if not (c0 <= gcol < c0 + span):
                continue
            tcPr = tc.find(_qn("w:tcPr"))
            if span > 1:
                gs = tcPr.find(_qn("w:gridSpan"))
                if span - 1 == 1:
                    tcPr.remove(gs)
                else:
                    gs.set(_qn("w:val"), str(span - 1))
            else:
                tr.remove(tc)
            break
    _refresh_tcw(tbl)


def _shift_width(tbl, src: int, dst: int, frac: float):
    cols = tbl.find(_qn("w:tblGrid")).findall(_qn("w:gridCol"))
    d = int(int(cols[src].get(_qn("w:w"))) * frac)
    cols[src].set(_qn("w:w"), str(int(cols[src].get(_qn("w:w"))) - d))
    cols[dst].set(_qn("w:w"), str(int(cols[dst].get(_qn("w:w"))) + d))
    _refresh_tcw(tbl)


def _keep_table_together(tbl):
    rows = tbl.rows
    for i, row in enumerate(rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(_qn("w:cantSplit")) is None:
            trPr.append(_el("w:cantSplit"))
        for tc in row._tr.tc_lst:
            for p_el in tc.iter(_qn("w:p")):
                pPr = p_el.get_or_add_pPr()
                for el in pPr.findall(_qn("w:keepNext")):
                    pPr.remove(el)
                if i < len(rows) - 1:
                    pPr.insert(0, _el("w:keepNext"))


def _superscript_header_marks(tbl):
    from docx.text.run import Run
    for row in tbl.rows[:2]:
        for cell in row.cells:
            for p in cell.paragraphs:
                for r in list(p.runs):
                    m = re.search(r"\(\d\)", r.text)
                    if not m:
                        continue
                    if r.text.strip() == m.group(0):
                        r.font.superscript = True
                        continue
                    if r.font.superscript:
                        continue
                    before, mark, after = r.text[:m.start()], m.group(0), r.text[m.end():]
                    r.text = before
                    nr = copy.deepcopy(r._r)
                    r._r.addnext(nr)
                    sr = Run(nr, p)
                    sr.text = mark
                    sr.font.superscript = True
                    if after.strip():
                        ar = copy.deepcopy(r._r)
                        nr.addnext(ar)
                        Run(ar, p).text = after


def _gmp_caps(c):
    return [k for k in dict.fromkeys(str(r["cap"]) for r in c.cfg["phong"]) if is_gmp(k)]


def _basis(c):
    g = c.cfg.get("gmp") or {}
    return (g.get("basis_en") or "WHO TRS 961 (2011) – Annex 6") if c.is_en else \
        (g.get("basis_vn") or "WHO TRS 961 (2011) – Phụ lục 6")


def op_gmp_khu_vuc(doc, c):
    """Bảng khu vực: ô cấp 'ISO C' -> 'GMP Grade C' (AGENTS 8C), cột Cấp sạch rộng thêm, hàng ép cao -> 560."""
    for t in doc.tables:
        hdr = " ".join(x.text for x in t.rows[0].cells)
        if ("Cấp sạch" in hdr or "Class" in hdr) and len(t.columns) >= 3:
            if len(t._tbl.find(_qn("w:tblGrid")).findall(_qn("w:gridCol"))) == 4:
                _shift_width(t._tbl, src=3, dst=2, frac=0.07)
            for tr in t._tbl.findall(_qn("w:tr"))[1:]:
                for h in tr.iter(_qn("w:trHeight")):
                    if int(h.get(_qn("w:val"), "0")) > 760:
                        h.set(_qn("w:val"), "560")
            for row in t.rows[1:]:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for g in GMP_NGHI:
                            if p.text.strip() == f"ISO {g}":
                                _replace_in_paragraph(p._p, f"ISO {g}", f"GMP Grade {g}")


def op_vi_sinh_lod(doc, c):
    """Ghi chú '< 10 CFU/m³' -> theo thể tích lấy mẫu thực tế (AGENTS 8C)."""
    lod = round(1 / c.R.vs_vol)
    for p in doc.element.body.iter(_qn("w:p")):
        while _replace_in_paragraph(p, "“< 10 CFU/m³”", f"“< {lod} CFU/m³”"):
            pass


def op_gmp_bang_bui(doc, c):
    """Bảng bụi GMP: bỏ cột d ≥ 1 µm (WHO TRS 961 chỉ có 0,5 và 5 µm); dòng giới hạn + câu Đánh giá theo cấp GMP."""
    is_en, basis = c.is_en, _basis(c)
    pat = (re.compile(r"The maximum permissible limit for ISO Class (\w) cleanroom specified in ISO 14644-1:2015") if is_en
           else re.compile(r"Giới hạn tối đa cho phép đối với phòng sạch cấp ISO (\w) quy định tại ISO 14644-1:2015"))
    n = 0
    for t in doc.tables:
        last = t._tbl.findall(_qn("w:tr"))[-1]
        m = pat.search(_ptext(last))
        if not m:
            continue
        g = m.group(1)
        new = (f"Maximum permissible limit for GMP Grade {g} cleanroom (at rest) specified in {basis}" if is_en
               else f"Giới hạn tối đa cho phép đối với khu vực sạch GMP Grade {g} (trạng thái nghỉ) theo {basis}")
        for p in last.iter(_qn("w:p")):
            _replace_in_paragraph(p, m.group(0), new)
        _drop_grid_column(t._tbl, 3)
        for src in (2, 3):
            _shift_width(t._tbl, src=src, dst=0, frac=0.15)
        n += 1
    for g in _gmp_caps(c):
        for p in doc.element.body.iter(_qn("w:p")):
            if is_en:
                while _replace_in_paragraph(
                        p, f"with the specified limit for ISO Class {g} cleanroom according to ISO 14644-1:2015",
                        f"with the specified limit for GMP Grade {g} cleanroom (at rest) according to {basis}"):
                    pass
                while _replace_in_paragraph(p, f"for Grade {g} specified in", f"for GMP Grade {g} cleanroom specified in"):
                    pass
            else:
                while _replace_in_paragraph(
                        p, f"với mức quy định đối với khu vực cấp sạch ISO {g} theo ISO 14644-1:2015",
                        f"với mức quy định đối với khu vực sạch GMP Grade {g} (trạng thái nghỉ) theo {basis}"):
                    pass
                while _replace_in_paragraph(p, f"đối với cấp sạch {g} nêu tại", f"đối với khu vực sạch GMP Grade {g} nêu tại"):
                    pass
    need = len({g["cap"] for g in c.R.bui or [] if is_gmp(g["cap"])})
    if n != need:
        print(f"[Warning] phongsach: sửa {n} bảng bụi GMP (cần {need})")


def op_vi_sinh_danh_gia(doc, c):
    """Mỗi bảng vi sinh: thêm đoạn Đánh giá sau bảng Ghi chú (template không có — E44c), bảng + Ghi chú liền nhau."""
    from Core.Builders.tag_context import verdict
    from Core.Styling.paragraphs import set_assessment_paragraph
    from docx.text.paragraph import Paragraph
    is_en, basis = c.is_en, _basis(c)
    key = "Annex 6" if is_en else "Phụ lục 6"
    vs_tbls = [t for t in doc.tables
               if key in t.rows[-1].cells[0].text and ("microbial" in t.rows[-1].cells[0].text.lower()
                                                        or "vi sinh" in t.rows[-1].cells[0].text)]
    caps = c.R.vs_caps
    if len(vs_tbls) != len(caps):
        print(f"[Warning] phongsach: thấy {len(vs_tbls)} bảng vi sinh (cần {len(caps)})")
    paras = list(doc.paragraphs)
    head = next(p for p in paras if p.text.strip() in ("Đánh giá:", "Assessment:"))
    sent = paras[paras.index(head) + 1]
    for t, cap in zip(vs_tbls, caps):
        _shift_width(t._tbl, src=2, dst=0, frac=0.5)
        _keep_table_together(t)
        _superscript_header_marks(t)
        note_el = t._tbl.getnext()
        while note_el is not None and note_el.tag != _qn("w:tbl"):
            note_el = note_el.getnext()
        new_head, new_sent = copy.deepcopy(head._p), copy.deepcopy(sent._p)
        note_el.addnext(new_head)
        new_head.addnext(new_sent)
        chain = [t._tbl.findall(_qn("w:tr"))[-1]]
        gap = t._tbl.getnext()
        while gap is not None and gap is not note_el:
            chain.append(gap)
            gap = gap.getnext()
        for el in chain + [note_el, new_head]:
            for p_el in el.iter(_qn("w:p")):
                _keep(p_el)
        names = [g["room"]["vn"] for g in c.R.bui or [] if g["cap"] == cap]    # theo thứ tự vị trí bụi
        names = list(dict.fromkeys(names + [x["phong"] for x in c.R.vs if x["cap"] == cap]))
        rooms = "; ".join(f"“{(c.R.rooms[n]['en'] if is_en else n)}”" for n in names)
        kl = verdict(c.R.vs_ok(cap), is_en)
        if is_en:
            txt = (f"The analysis result of total aerobic plate count in the air of {rooms} {kl} with the specified "
                   f"limit for GMP Grade {cap} cleanroom according to {basis}.")
        else:
            txt = (f"Kết quả phân tích tổng số vi sinh vật hiếu khí trong không khí tại {rooms} {kl} với mức quy định "
                   f"đối với khu vực sạch GMP Grade {cap} theo {basis}.")
        set_assessment_paragraph(Paragraph(new_sent, head._parent), txt, font_size=13, keep_next=False)


def op_thu_hang_1_dong(doc, c):
    """Hàng 1 dòng chữ mà template ép cao > 760 twips -> 440 twips atLeast (AGENTS mục 9, 15 [Row Too Tall])."""
    for tbl in doc.element.body.iterchildren(_qn("w:tbl")):
        if _is_note_table(tbl) or next(tbl.iter(_qn("w:drawing")), None) is not None:
            continue
        for tr in tbl.findall(_qn("w:tr")):
            h = tr.find(f"{_qn('w:trPr')}/{_qn('w:trHeight')}")
            if h is None or int(h.get(_qn("w:val"), "0")) <= 760:
                continue
            if all(len([p for p in tc.findall(_qn("w:p")) if _ptext(p).strip()]) <= 1 and len(_ptext(tc).strip()) <= 22
                   for tc in tr.findall(_qn("w:tc"))):
                h.set(_qn("w:val"), "440")
                h.set(_qn("w:hRule"), "atLeast")


def op_bui_theo_trang_thai(doc, c):
    """Mục bụi nhiều trạng thái: 'Kết quả đo nồng độ hạt bụi' -> mục con theo từng trạng thái (nghỉ, hoạt động),
    mỗi mục con gồm các bảng 6 kênh rồi 3 kênh của trạng thái đó (người dùng yêu cầu 04/11/2026, 132809)."""
    from docx.shared import Pt
    from docx.text.paragraph import Paragraph
    is_en, states = c.is_en, c.R.states
    body = doc.element.body
    paras = list(body.iterchildren(_qn("w:p")))
    k3 = "(3 particle sizes)" if is_en else "(3 kênh hạt)"
    k6 = "(6 particle sizes)" if is_en else "(6 kênh hạt)"
    h3 = next((p for p in paras if _ptext(p).strip().endswith(k3)), None)
    h6 = next((p for p in paras if _ptext(p).strip().endswith(k6)), None)
    nxt_head = next(p for p in paras if _ptext(p).strip().startswith(
        "Measurement result of temperature" if is_en else "Kết quả đo nhiệt độ"))
    heads = sorted([h for h in (h3, h6) if h is not None], key=lambda e: body.index(e))

    def groups(start, stop):
        els, el = [], start.getnext()
        while el is not None and el is not stop:
            els.append(el)
            el = el.getnext()
        out, cur = [], None
        for e in els:
            if e.tag == _qn("w:tbl") and not _is_note_table(e):
                cur = [e]
                out.append(cur)
            elif cur is not None:
                cur.append(e)
        if len(out) != len(states):
            raise SystemExit(f"[FATAL] mục bụi: cần {len(states)} nhóm theo trạng thái, thấy {len(out)}")
        return out

    gr = {}
    for i, h in enumerate(heads):
        gr[id(h)] = groups(h, heads[i + 1] if i + 1 < len(heads) else nxt_head)
    main = h3 if h3 is not None else h6

    def set_text(p_el, text):
        rs = p_el.findall(_qn("w:r"))
        ts = rs[0].findall(_qn("w:t"))
        ts[0].text = text
        for t in ts[1:]:
            t.getparent().remove(t)
        for r in rs[1:]:
            r.getparent().remove(r)

    def sub(text):
        p = copy.deepcopy(main)
        p.find(f"{_qn('w:pPr')}/{_qn('w:numPr')}/{_qn('w:ilvl')}").set(_qn("w:val"), "2")
        set_text(p, text)
        return p

    set_text(main, "Measurement result of particle concentration" if is_en else "Kết quả đo nồng độ hạt bụi")
    subs = [sub(f"Measurement result of particle concentration in {STATES[s][1]}" if is_en else
                f"Kết quả đo nồng độ hạt bụi ở {STATES[s][0]}") for s in states]
    for p_el in [main] + subs:
        _keep(p_el)
    order, flat = [], []
    for i, sp in enumerate(subs):
        order.append(sp)
        for h in (h6, h3):
            if h is not None:
                order += gr[id(h)][i]
                flat.append(gr[id(h)][i])
    anchor = main
    for e in order:
        anchor.addnext(e)
        anchor = e
    for h in (h3, h6):
        if h is not None and h is not main:
            h.getparent().remove(h)
    starts = ("Measurement result of particle concentration in", "Kết quả đo nồng độ hạt bụi ở")
    for g in flat[1:]:
        tbl = g[0]
        prev = tbl.getprevious()
        while prev is not None and prev.tag == _qn("w:p") and not _ptext(prev).strip() and prev.find(_qn("w:r")) is None:
            p0 = prev.getprevious()
            prev.getparent().remove(prev)
            prev = p0
        if prev is not None and prev.tag == _qn("w:p") and not _ptext(prev).strip().startswith(starts):
            Paragraph(prev, None).paragraph_format.space_after = Pt(12)
        rows = tbl.findall(_qn("w:tr"))
        for tr in rows[:min(5, len(rows) - 1)]:
            for p_el in tr.iter(_qn("w:p")):
                _keep(p_el)


def _drop_last_column(t):
    tbl = t._tbl
    grid = tbl.find(_qn("w:tblGrid"))
    cols = grid.findall(_qn("w:gridCol"))
    w_last = int(cols[-1].get(_qn("w:w")))
    grid.remove(cols[-1])
    for i in (0, 2):
        cols[i].set(_qn("w:w"), str(int(cols[i].get(_qn("w:w"))) + w_last // 2))
    for tr in tbl.findall(_qn("w:tr")):
        tcs = tr.findall(_qn("w:tc"))
        last = tcs[-1]
        span = last.find(f"{_qn('w:tcPr')}/{_qn('w:gridSpan')}")
        tr.remove(last)
        for i in (0, 2):
            if i < len(tcs) - 1:
                w = tcs[i].find(f"{_qn('w:tcPr')}/{_qn('w:tcW')}")
                if w is not None and w.get(_qn("w:type")) == "dxa":
                    w.set(_qn("w:w"), str(int(w.get(_qn("w:w"))) + w_last // 2))
        if span is not None:
            print("[WARNING] cột mức chênh áp có gridSpan — kiểm tra bảng")


def op_bo_muc_khong_muc(doc, c):
    """Nhiệt độ - độ ẩm - độ ồn và chênh áp không có mức (KH không cung cấp): bỏ dòng / cột mức, ghi chú (3) và
    đoạn Đánh giá (AGENTS mục 3)."""
    from docx.table import Table
    is_en, body = c.is_en, doc.element.body
    heads = ("Measurement result of temperature", "Measurement result of pressure") if is_en else \
        ("Kết quả đo nhiệt độ", "Kết quả đo chênh lệch áp suất")
    for head in heads:
        hp = next((p for p in body.iterchildren(_qn("w:p")) if _ptext(p).strip().startswith(head)), None)
        if hp is None:
            print(f"[WARNING] không thấy mục '{head}'")
            continue
        tbl = hp.getnext()
        while tbl is not None and tbl.tag != _qn("w:tbl"):
            tbl = tbl.getnext()
        t = Table(tbl, doc)
        if "nhiệt" in head or "temperature" in head:
            last = t.rows[-1]._tr
            if re.search(r"Mức quy định|limit|Specif", _ptext(last)):
                last.getparent().remove(last)
        else:
            _drop_last_column(t)
        note = tbl.getnext()
        while note is not None and not _is_note_table(note):
            note = note.getnext()
        for tr in note.findall(_qn("w:tr")):
            if "(3)" in _ptext(tr):
                tr.getparent().remove(tr)
        a = note.getnext()
        if a is not None and a.tag == _qn("w:p") and _ptext(a).strip().startswith(("Đánh giá", "Assessment")):
            s = a.getnext()
            a.getparent().remove(a)
            if s is not None and s.tag == _qn("w:p") and _ptext(s).strip():
                s.getparent().remove(s)
        else:
            print(f"[WARNING] '{head}': không thấy đoạn Đánh giá để bỏ")


def op_ghi_chu_khong_gioi_han(doc, c):
    """Bảng bụi có ô giới hạn '- (3)' (cỡ hạt cấp sạch không quy định, vd ISO 5 d ≥ 5 µm): thêm ghi chú ⁽³⁾."""
    gc = (c.cfg.get("bui") or {}).get("ghi_chu_khong_gioi_han") or {
        "vn": "ISO 14644-1:2015 (Bảng 1) không quy định giới hạn nồng độ hạt d ≥ 5 µm đối với cấp sạch ISO 5.",
        "en": "No limit is specified for particles d ≥ 5 µm for ISO Class 5 (ISO 14644-1:2015, Table 1)."}
    txt = gc["en" if c.is_en else "vn"]
    n = 0
    for tbl in doc.element.body.iterchildren(_qn("w:tbl")):
        if _is_note_table(tbl) or "(3)" not in _ptext(tbl):
            continue
        note = tbl.getnext()
        while note is not None and not _is_note_table(note):
            note = note.getnext()
        src = next(tr for tr in note.findall(_qn("w:tr")) if "(2)" in _ptext(tr))
        new = copy.deepcopy(src)
        tcs = new.findall(_qn("w:tc"))
        for tc, val in ((tcs[0], "(3) …"), (tcs[-1], txt)):
            ts = list(tc.iter(_qn("w:t")))
            ts[0].text = val
            for t in ts[1:]:
                t.text = ""
        src.addnext(new)
        n += 1
    if not n:
        print("[WARNING] ghi chú ⁽³⁾ giới hạn không quy định: không thêm được")


def op_bo_doan_trong_sau_bang(doc, c):
    """Như bo_doan_trong_muc, nhưng bỏ cả đoạn trống sau bảng (trừ giữa bảng kết quả và bảng Ghi chú) — 132809."""
    from docx.shared import Pt
    from docx.text.paragraph import Paragraph
    body = doc.element.body
    for el in list(body.iterchildren(_qn("w:p"))):
        if el.getparent() is None or _ptext(el).strip() or el.find(_qn("w:r")) is not None \
                or el.find(f"{_qn('w:pPr')}/{_qn('w:sectPr')}") is not None:
            continue
        prev = el.getprevious()
        while prev is not None and prev.tag == _qn("w:p") and not _ptext(prev).strip() and prev.find(_qn("w:r")) is None:
            prev = prev.getprevious()
        nxt = el.getnext()
        while nxt is not None and nxt.tag == _qn("w:p") and not _ptext(nxt).strip() and nxt.find(_qn("w:r")) is None:
            nxt = nxt.getnext()
        if prev is None or nxt is None or nxt.tag != _qn("w:p") or not _ptext(nxt).strip():
            continue
        if prev.tag == _qn("w:tbl") and not _is_note_table(prev):
            continue                                    # khoảng giữa bảng kết quả và bảng Ghi chú giữ nguyên
        el.getparent().remove(el)
        Paragraph(nxt, None).paragraph_format.space_before = Pt(6)
    for el in body.iterchildren(_qn("w:p")):
        prev = el.getprevious()
        if prev is None or prev.tag != _qn("w:p") or not _ptext(prev).strip().startswith(("Đánh giá", "Assessment")):
            continue
        pf = Paragraph(el, None).paragraph_format
        pf.keep_with_next = False
        pf.keep_together = True


def op_chi_so_tren_gioi_han(doc, c):
    """'(n) …' đầu dòng bảng Ghi chú và '(3)' cuối ô giới hạn bụi ('- (3)') -> chỉ số trên — 132809."""
    from docx.text.run import Run
    for tbl in doc.element.body.iterchildren(_qn("w:tbl")):
        note = _is_note_table(tbl)
        for r_el in list(tbl.iter(_qn("w:r"))):
            ts = r_el.findall(_qn("w:t"))
            if len(ts) != 1:
                continue
            txt = ts[0].text or ""
            m = re.match(r"^\s*(\(\d\))(.*)$", txt) if note else re.match(r"^(.*?)\s*(\(3\))$", txt)
            if not m:
                continue
            run = Run(r_el, None)
            if run.font.superscript:
                continue
            if note:
                mark, rest = m.group(1), m.group(2)
                if rest:
                    el = copy.deepcopy(r_el)
                    r_el.addnext(el)
                    Run(el, None).text = rest
                run.text = mark
                run.font.superscript = True
            else:
                before, mark = m.group(1), m.group(2)
                el = copy.deepcopy(r_el)
                r_el.addnext(el)
                run.text = before + " "
                Run(el, None).text = mark
                Run(el, None).font.superscript = True


def op_giu_tieu_de_bang_ngan(doc, c):
    """Như giu_tieu_de_bang, nhưng bỏ qua bảng ảnh / sơ đồ (cho ngắt giữa các hàng ảnh) và giữ trọn bảng ngắn
    (≤ 10 hàng) — tránh chẻ bảng bụi ISO 5 mà VN / EN ngắt khác chỗ (132809, 05/11/2026)."""
    for el in doc.element.body.iterchildren(_qn("w:tbl")):
        if next(el.iter(_qn("w:drawing")), None) is not None:
            continue
        prev = el.getprevious()
        if prev is not None and prev.tag == _qn("w:p") and _ptext(prev).strip():
            _keep(prev)
            rows = el.findall(_qn("w:tr"))
            n = len(rows) - 1 if len(rows) <= 10 else min(5, len(rows) - 1)
            for tr in rows[:n]:
                for p_el in tr.iter(_qn("w:p")):
                    _keep(p_el)


# --- kiểu 131671: GMP theo TT 14/2012/TT-BYT, chữ "tiểu phân" (bản người dùng sửa trên Z 10/11/2026) ---
def _set_paragraph_text(p_el, text: str):
    """Ghi lại chữ của đoạn: giữ định dạng run đầu, bỏ chữ các run sau."""
    ts = [t for r in p_el.findall(_qn("w:r")) for t in r.findall(_qn("w:t"))]
    if not ts:
        return
    ts[0].text = text
    ts[0].set(_qn("xml:space"), "preserve")
    for t in ts[1:]:
        t.text = ""


def _replace_doc(doc, old, new):
    """Thay mọi lần xuất hiện trong từng đoạn (chữ mới chứa chữ cũ -> chỉ thay 1 lần; tối đa 10 lần / đoạn)."""
    for p in doc.element.body.iter(_qn("w:p")):
        guard = 0
        while old in _ptext(p) and _replace_in_paragraph(p, old, new) and guard < 10:
            guard += 1
            if old in new:
                break


def op_thay_chu(doc, c):
    """Thay chữ theo danh sách `thay_tbkq` / `thay_bckq` ([[cũ, mới], ...]; TBKQ EN: `thay_tbkq_en`)."""
    key = "thay_bckq" if c.bckq else ("thay_tbkq_en" if c.is_en else "thay_tbkq")
    for old, new in c.cfg.get(key) or []:
        _replace_doc(doc, old, new)


def op_gop_dong_khu_vuc(doc, c):
    """'Khu vực thực hiện theo sự chỉ định của …:' + đoạn '“Phòng …”' -> 1 dòng."""
    body = doc.element.body
    for p in list(body.iterchildren(_qn("w:p"))):
        t = _ptext(p).strip()
        if not t.startswith(("Khu vực thực hiện theo sự chỉ định", "The performance location was indicated")):
            continue
        nxt = p.getnext()
        if nxt is None or nxt.tag != _qn("w:p") or not _ptext(nxt).strip().startswith("“"):
            continue
        runs = [r for r in nxt.findall(_qn("w:r")) if r.find(_qn("w:t")) is not None]
        if runs:
            sp = copy.deepcopy(runs[0])
            for x in sp.findall(_qn("w:t")):
                sp.remove(x)
            tt = _el("w:t")
            tt.text = " "
            tt.set(_qn("xml:space"), "preserve")
            sp.append(tt)
            p.append(sp)
            for r in runs:
                p.append(r)
        body.remove(nxt)


def op_bo_ngoac_ten_phong(doc, c):
    """Tên phòng trong ô bảng không ngoặc kép."""
    names = [x for r in c.cfg["phong"] for x in (r["vn"], r["en"])]
    for tbl in doc.element.body.iter(_qn("w:tbl")):
        for tc in tbl.iter(_qn("w:tc")):
            for p in tc.iter(_qn("w:p")):
                for name in names:
                    _replace_in_paragraph(p, f"“{name}”", name)


def op_khu_vuc_gmp_dat_lai(doc, c):
    """Bảng khu vực: ô cấp 'ISO D' / 'D' -> 'GMP Grade D' (ghi lại cả đoạn); hàng ép cao -> 560."""
    caps = _gmp_caps(c)
    for t in doc.tables:
        hdr = " ".join(x.text for x in t.rows[0].cells)
        if not ("Cấp sạch" in hdr or "Class" in hdr):
            continue
        for row in t.rows[1:]:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for g in caps:
                        if p.text.strip() in (f"ISO {g}", g):
                            _set_paragraph_text(p._p, f"GMP Grade {g}")
            for h in row._tr.iter(_qn("w:trHeight")):
                if int(h.get(_qn("w:val"), "0")) > 760:
                    h.set(_qn("w:val"), "560")


def op_bang_tieu_phan(doc, c):
    """Bảng bụi GMP theo `gmp.basis_*`: bỏ cột d ≥ 1 µm, dòng giới hạn và tiêu đề cột chữ 'tiểu phân' (VN)."""
    is_en, basis = c.is_en, _basis(c)
    g = _gmp_caps(c)[0]
    for t in doc.tables:
        last = t._tbl.findall(_qn("w:tr"))[-1]
        txt = _ptext(last)
        if "ISO 14644-1:2015" not in txt or not re.search(r"(ISO Class|cấp ISO) \w", txt):
            continue
        lim_txt = (f"Maximum permissible particle count (particles/m3) for GMP Grade {g} cleanroom (at rest) specified "
                   f"in {basis}" if is_en else
                   f"Số lượng tiểu phân tối đa cho phép (tiểu phân/m3) trong khu vực sạch GMP Grade {g} (trạng thái "
                   f"nghỉ) quy định tại {basis}")
        _set_paragraph_text(next(iter(last.iter(_qn("w:p")))), lim_txt)
        _drop_grid_column(t._tbl, 3)
        if not is_en:
            for tr in t._tbl.findall(_qn("w:tr"))[:2]:
                for p in tr.iter(_qn("w:p")):
                    _replace_in_paragraph(p, "Nồng độ hạt bụi trong không khí, hạt/m3",
                                          "Số lượng tiểu phân có trong 1 m3 không khí, tiểu phân/m3")
                    _replace_in_paragraph(p, "Kích thước hạt bụi", "Kích thước tiểu phân")
        for tr in t._tbl.findall(_qn("w:tr"))[:2]:
            for p in tr.iter(_qn("w:p")):
                _replace_in_paragraph(p, "d ≥ 5 ", "d ≥ 5.0 " if is_en else "d ≥ 5,0 ")
        return
    print("[Warning] phongsach: không thấy bảng bụi (bang_tieu_phan)")


def op_chu_tieu_phan(doc, c):
    """Tiêu đề mục, câu đánh giá bụi theo GMP `gmp.basis_*`, chữ 'tiểu phân' (VN); EN gọi 'location'."""
    basis = _basis(c)
    if c.is_en:
        _replace_doc(doc, " (3 particle sizes)", "")
        _replace_doc(doc, "Determination result of microbial contamination level",
                     "Determination result of airborne microbial contamination")
        for g in _gmp_caps(c):
            _replace_doc(doc, f"with the specified limit for ISO Class {g} cleanroom according to ISO 14644-1:2015",
                         f"with the specified limit for GMP Grade {g} cleanroom (at rest) according to {basis}")
        _replace_doc(doc, "The cleanroom specifications provided by",
                     "The cleanroom specifications provided by the representative of")
        for old, new in (("number of monitoring point", "number of monitoring locations"),
                         ("measurement points determined", "measurement locations determined"),
                         ("Measurement point", "Measurement location"), ("Sampling point", "Sampling location"),
                         ("See measuring points", "See measurement locations"),
                         ("See sampling points", "See sampling locations")):
            _replace_doc(doc, old, new)
    else:
        _replace_doc(doc, "Kết quả đo nồng độ hạt bụi (3 kênh hạt)", "Kết quả đo nồng độ tiểu phân")
        _replace_doc(doc, "Kết quả xác định mức độ nhiễm bẩn vi sinh vật",
                     "Kết quả xác định độ nhiễm bẩn vi sinh vật trong không khí")
        _replace_doc(doc, "Kết quả đo nồng độ hạt bụi trong không khí tại",
                     "Kết quả đo nồng độ tiểu phân trong không khí tại")
        for g in _gmp_caps(c):
            _replace_doc(doc, f"với mức quy định đối với khu vực cấp sạch ISO {g} theo ISO 14644-1:2015",
                         f"với mức quy định đối với khu vực sạch GMP Grade {g} (trạng thái nghỉ) nêu tại {basis}")
        _replace_doc(doc, "Thông số kỹ thuật phòng sạch do Công ty", "Thông số kỹ thuật phòng sạch do đại diện Công ty")


def op_vi_sinh_tieu_phan(doc, c):
    """Bảng vi sinh (1 cấp GMP): dòng mức theo `gmp.basis_*`, tiêu đề 'Khu vực lấy mẫu' 1 dòng, thêm Đánh giá."""
    from Core.Builders.tag_context import verdict
    from Core.Styling.paragraphs import set_assessment_paragraph
    from docx.text.paragraph import Paragraph
    is_en, basis = c.is_en, _basis(c)
    cap = c.R.vs_caps[0]
    vs_tbl = next((t for t in doc.tables
                   if any(k in t.rows[-1].cells[0].text for k in ("WHO TRS 961", "microbial contamination", "vi sinh"))
                   and "Ghi chú" not in t.rows[0].cells[0].text and "Note" not in t.rows[0].cells[0].text), None)
    if vs_tbl is None:
        print("[Warning] phongsach: không thấy bảng vi sinh trong TBKQ")
        return
    lim_txt = (f"Microbial limit for GMP Grade {cap} cleanroom specified in {basis}" if is_en else
               f"Giới hạn vi sinh vật đối với khu vực sạch GMP Grade {cap} nêu tại {basis}")
    _set_paragraph_text(next(iter(vs_tbl.rows[-1]._tr.iter(_qn("w:p")))), lim_txt)
    if not is_en:
        ps = vs_tbl.rows[0].cells[0].paragraphs
        if len(ps) == 2 and ps[0].text.strip() == "Khu vực" and ps[1].text.strip() == "lấy mẫu":
            _set_paragraph_text(ps[0]._p, "Khu vực lấy mẫu")
            ps[1]._p.getparent().remove(ps[1]._p)
    _keep_table_together(vs_tbl)
    _superscript_header_marks(vs_tbl)
    note_el = vs_tbl._tbl.getnext()
    while note_el is not None and note_el.tag != _qn("w:tbl"):
        note_el = note_el.getnext()
    paras = list(doc.paragraphs)
    head = next(p for p in paras if p.text.strip() in ("Đánh giá:", "Assessment:"))
    sent = paras[paras.index(head) + 1]
    new_head, new_sent = copy.deepcopy(head._p), copy.deepcopy(sent._p)
    note_el.addnext(new_head)
    new_head.addnext(new_sent)
    chain = [vs_tbl._tbl.findall(_qn("w:tr"))[-1]]
    gap = vs_tbl._tbl.getnext()
    while gap is not None and gap is not note_el:
        chain.append(gap)
        gap = gap.getnext()
    for el in chain + [note_el, new_head]:
        for p_el in el.iter(_qn("w:p")):
            _keep(p_el)
    names = list(dict.fromkeys(x["phong"] for x in c.R.vs if x["cap"] == cap))
    rooms = ", ".join(f"“{(c.R.rooms[n]['en'] if is_en else n)}”" for n in names)
    kl = verdict(c.R.vs_ok(cap), is_en)
    if is_en:
        txt = (f"The analysis result of total aerobic microbial count in the air of {rooms} {kl} with the "
               f"specified limit for GMP Grade {cap} cleanroom according to {basis}.")
    else:
        txt = (f"Kết quả xác định tổng số vi sinh vật hiếu khí trong không khí tại {rooms} {kl} với mức quy định "
               f"đối với khu vực sạch GMP Grade {cap} nêu tại {basis}.")
    set_assessment_paragraph(Paragraph(new_sent, head._parent), txt, font_size=13, keep_next=False)


def op_to_vang_ca_run_header(doc, c):
    """Tô vàng cả run chứa '………' (thân văn bản, header / footer) — cách của 131671."""
    from Core.Builders.tag_context import PLACEHOLDER
    roots = [doc.element.body]
    for sec in doc.sections:
        roots += [sec.header._element, sec.footer._element, sec.first_page_header._element]
    for root in roots:
        for r in list(root.iter(_qn("w:r"))):
            t = r.find(_qn("w:t"))
            if t is None or PLACEHOLDER not in (t.text or "") or len(r.findall(_qn("w:t"))) != 1:
                continue
            rpr = r.find(_qn("w:rPr"))
            if rpr is None:
                rpr = _el("w:rPr")
                r.insert(0, rpr)
            if rpr.find(_qn("w:highlight")) is None:
                h = _el("w:highlight")
                h.set(_qn("w:val"), "yellow")
                rpr.append(h)


def _bckq_cell(cell, text, size=13, align="center"):
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    from Core.Builders.tag_context import PLACEHOLDER
    for p in list(cell.paragraphs)[1:]:
        p._p.getparent().remove(p._p)
    p0 = cell.paragraphs[0]
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    for i, line in enumerate(text.split("\n")):
        p = p0 if i == 0 else cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.LEFT
        pf = p.paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(1), Pt(1), 1.0
        run = p.add_run(line)
        run.font.size = Pt(size)
        run.font.name = "Times New Roman"
        if PLACEHOLDER in line:
            run.font.highlight_color = 7
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def op_bang_vien_dan_vi_sinh(doc, c):
    """BCKQ: bảng viện dẫn vi sinh ngay sau dòng '- Kết quả lấy mẫu vi sinh vật trong không khí:'
    (Vị trí lấy mẫu | Ký hiệu mẫu | KQTN | KQTT) — một hàng mỗi phòng + hàng blank."""
    from Core.Builders.tag_context import PLACEHOLDER
    from Core.Styling.styles import set_cell_shading
    from Core.Styling.tables import format_table_structure, add_tbl_header
    vs = c.cfg["vi_sinh"]
    kq = vs.get("kqtn") or {}
    kqtn, ngay = kq.get("so") or PLACEHOLDER, kq.get("ngay") or PLACEHOLDER
    blank = vs.get("blank") or {}
    rooms = list(dict.fromkeys(x["phong"] for x in c.R.vs))
    anchor = next(p for p in doc.element.body.iter(_qn("w:p")) if _ptext(p).strip() == VS_LINE_BCKQ)
    _keep(anchor)
    n = len(rooms) + (1 if blank else 0)
    t = doc.add_table(rows=1 + n, cols=4)
    anchor.addnext(t._tbl)
    format_table_structure(t, row_height=440)
    for mar in list(t._tbl.iter(_qn("w:tcMar"))):
        mar.getparent().remove(mar)
    widths = [24, 14, 30, 32]
    for gc, w in zip(t._tbl.tblGrid.findall(_qn("w:gridCol")), widths):
        gc.set(_qn("w:w"), str(round(9355 * w / 100)))
    for row in t.rows:
        for tc, w in zip(row._tr.findall(_qn("w:tc")), widths):
            tcPr = tc.get_or_add_tcPr()
            old = tcPr.find(_qn("w:tcW"))
            if old is not None:
                tcPr.remove(old)
            tcW = _el("w:tcW")
            tcW.set(_qn("w:w"), str(round(50 * w)))
            tcW.set(_qn("w:type"), "pct")
            tcPr.insert(0, tcW)
    add_tbl_header(t.rows[0])
    for j, h in enumerate(["Vị trí lấy mẫu", "Ký hiệu mẫu", "KQTN (CFU/ đĩa)", "KQTT (CFU/ m3)"]):
        _bckq_cell(t.rows[0].cells[j], h)
        set_cell_shading(t.rows[0].cells[j], "D9D9D9")
    for i, room in enumerate(rooms, 1):
        ms = sorted(x["mau"] for x in c.R.vs if x["phong"] == room)
        _bckq_cell(t.rows[i].cells[0], room)
        _bckq_cell(t.rows[i].cells[1], f"{ms[0]} → {ms[-1]}" if len(ms) > 1 else str(ms[0]))
        _bckq_cell(t.rows[i].cells[3], f"Xem tại phiếu Tính toán vi sinh không khí số {so(c.cfg, 'Vi sinh')} "
                                       f"ngày {ngay}")
    if blank:
        _bckq_cell(t.rows[n].cells[0], "Blank")
        _bckq_cell(t.rows[n].cells[1], str(blank["mau"]))
        _bckq_cell(t.rows[n].cells[3], "-")
    m = t.rows[1].cells[2].merge(t.rows[n].cells[2]) if n > 1 else t.rows[1].cells[2]
    _bckq_cell(m, f"Xem tại phiếu số {kqtn}\nngày {ngay}")
    for tr in t._tbl.findall(_qn("w:tr")):
        trPr = tr.get_or_add_trPr()
        if trPr.find(_qn("w:cantSplit")) is None:
            trPr.append(_el("w:cantSplit"))
    for tr in t._tbl.findall(_qn("w:tr"))[:-1]:
        for p_el in tr.iter(_qn("w:p")):
            _keep(p_el)


def op_gui_mau_thu_nghiem(doc, c):
    """BCKQ: khối 'Gửi mẫu thử nghiệm:' (số + ngày KQTN, ngày gửi mẫu, yêu cầu cấp, nhận KQTN, trễ hạn) trước
    'Báo cáo của GĐV' (AGENTS mục 7, 13)."""
    from Core.Builders.tag_context import PLACEHOLDER
    from Core.Tools.kqtn_late import tre_han_text
    kq = c.cfg["vi_sinh"].get("kqtn") or {}
    so_, ngay = kq.get("so") or PLACEHOLDER, kq.get("ngay") or PLACEHOLDER
    gui = kq.get("ngay_gui_mau") or sample_date(c.cfg)
    yc, nhan = kq.get("ngay_yc") or PLACEHOLDER, kq.get("ngay_nhan") or kq.get("ngay") or PLACEHOLDER
    body = doc.element.body
    gdv = next(p for p in body.iterchildren(_qn("w:p")) if _ptext(p).strip().startswith("Báo cáo của GĐV"))
    proto = next(p for p in body.iterchildren(_qn("w:p")) if _ptext(p).strip().startswith("Ngày kết thúc hồ sơ"))
    tre = tre_han_text(kq.get("ngay"), gui, kq.get("ngay_yc"), PLACEHOLDER)
    head = copy.deepcopy(gdv)
    _set_paragraph_text(head, "Gửi mẫu thử nghiệm:")
    lines = [head]
    for txt in (f"Phiếu KQTN số {so_} ngày {ngay}", f"Ngày gửi mẫu: {gui}", f"Ngày yêu cầu cấp KQTN: {yc}",
                f"Ngày nhận KQTN: {nhan}", f"KQTN có trễ hạn so với yêu cầu của GĐV hay không? {tre}"):
        el = copy.deepcopy(proto)
        _set_paragraph_text(el, txt)
        lines.append(el)
    for el in lines:
        gdv.addprevious(el)
    for el in lines[:-1]:
        _keep(el)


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
    from Core.Builders.tag_context import PLACEHOLDER
    out = []
    if R_.bui:
        st = (" (trạng thái " + " và ".join(STATES[x][0].replace("trạng thái ", "") for x in R_.states) + ")"
              if len(R_.states) > 1 else "")
        out.append(f"- Kết quả đo nồng độ hạt bụi{st}: xem tại phiếu Tính toán kết quả nồng độ hạt bụi số "
                   f"{so(cfg, 'Bụi')} ngày {sec_date(cfg, 'bui')}.")
    if R_.vs and cfg["vi_sinh"].get("bckq_bang"):     # 131671: dòng dẫn + bảng (bước bang_vien_dan_vi_sinh)
        blank = (cfg["vi_sinh"].get("blank") or {}).get("kq") or PLACEHOLDER
        out += [VS_LINE_BCKQ,
                f"+ KQ được biểu thị < 1 CFU/đĩa ~ < {round(1 / R_.vs_vol)} CFU/m³ → không phát hiện vi sinh vật mục "
                f"tiêu trong thể tích không khí được lấy mẫu.",
                f"+ KQTN của mẫu Blank: {blank} CFU/ mẫu → môi trường lấy mẫu đảm bảo kết quả."]
    elif R_.vs:
        vs = cfg["vi_sinh"]
        kq = vs.get("kqtn") or {}
        kqtn, vd = kq.get("so") or PLACEHOLDER, kq.get("ngay") or PLACEHOLDER
        blank = (vs.get("blank") or {})
        out.append(f"- Kết quả lấy mẫu vi sinh vật trong không khí ({len(R_.vs):02d} mẫu"
                   f"{' và 01 mẫu blank' if blank else ''}): xem tại phiếu Kết quả thử nghiệm số {kqtn} ngày {vd} "
                   f"và phiếu Tính toán kết quả vi sinh vật trong không khí số {so(cfg, 'Vi sinh')} ngày {vd}.")
        mapping = "; ".join(f"mẫu {x['mau']} – {x['vi_tri']} ({x['phong']})" for x in sorted(R_.vs, key=lambda x: x["mau"]))
        out.append(f"- Ký hiệu mẫu vi sinh (phiếu ghi chép) – vị trí trên sơ đồ: {mapping}"
                   + (f"; mẫu blank: {blank['mau']}." if blank else "."))
    if R_.na:
        out.append(f"- Kết quả đo nhiệt độ, độ ẩm: xem tại phiếu Tính toán kết quả nhiệt độ, độ ẩm số "
                   f"{so(cfg, 'Nhiệt độ, độ ẩm')} ngày {sec_date(cfg, 'nhiet_am')}.")
    if R_.on:
        out.append(f"- Kết quả đo độ ồn: xem tại phiếu Tính toán kết quả độ ồn số {so(cfg, 'Độ ồn')} "
                   f"ngày {sec_date(cfg, 'do_on')}.")
    if R_.dp:
        out.append(f"- Kết quả đo chênh lệch áp suất: xem tại phiếu Kết quả đo chênh lệch áp suất "
                   f"số {so(cfg, 'Chênh áp')} ngày {sec_date(cfg, 'chenh_ap')}.")
    if R_.ll:
        out.append(f"- Kết quả đo lưu lượng và số lần trao đổi khí: xem tại phiếu Tính toán vận tốc gió và lưu lượng "
                   f"qua lọc HEPA số {so(cfg, 'Lưu lượng')} ngày {sec_date(cfg, 'luu_luong')}.")
    if R_.vs and (cfg["vi_sinh"].get("blank") or {}) and not cfg["vi_sinh"].get("bckq_bang"):
        kq = cfg["vi_sinh"]["blank"].get("kq")
        out.append(f"- KQTN của mẫu Blank: {kq if kq is not None else PLACEHOLDER}.")
    return out


def _can_cu_auto(cfg, R_, cap, other):
    if is_gmp(cap):
        basis = (cfg.get("gmp") or {}).get("basis_vn") or "WHO TRS 961 (2011) – Phụ lục 6"
        l05, l5 = R_.gmp_lim[cap]
        vs = next((x["lim"] for x in R_.vs if x["cap"] == cap), None)
        return (f"{basis} (khu vực sạch GMP Grade {cap}, trạng thái nghỉ: d ≥ 0,5 µm ≤ {_th(l05)} hạt/m³; "
                f"d ≥ 5 µm ≤ {_th(l5)} hạt/m³" + (f"; vi sinh vật ≤ {vs} CFU/m³" if vs else "") + ")")
    g = next((g for g in R_.bui or [] if g["cap"] == cap), None)
    txt = ""
    if g and len(g["lim"]) == 3 and None not in g["lim"]:
        lim = g["lim"]
        txt = (f"ISO 14644-1:2015 (cấp sạch {cap}: d ≥ 0,5 µm ≤ {_th(lim[0])} hạt/m³; d ≥ 1 µm ≤ {_th(lim[1])} hạt/m³; "
               f"d ≥ 5 µm ≤ {_th(lim[2])} hạt/m³)")
    elif g:
        txt = f"ISO 14644-1:2015 (cấp sạch {cap})."
    if other:
        txt += (";\n" if txt else "") + f"Mức quy định do đại diện {cfg['client']['name_vn']} cung cấp."
    return txt


def bckq_assessment(cfg, R_):
    """Bảng 'Đánh giá' BCKQ: một dòng cho mỗi cấp sạch (thứ tự theo nhóm bụi / phòng)."""
    from Core.Builders.tag_context import PLACEHOLDER
    bk = cfg.get("bckq") or {}
    nhan = bk.get("nhan") or {}
    noi = bk.get("noi", ";\n")
    vs_name = nhan.get("vi_sinh") or VS_NAME
    OK = R_.ok
    caps = list(dict.fromkeys([g["cap"] for g in (R_.bui or [])] + [x["cap"] for x in R_.vs]
                              or [str(r["cap"]) for r in cfg["phong"]]))
    na, no = cfg.get("nhiet_am") or {}, cfg.get("do_on") or {}
    others = []
    if len(caps) == 1:
        one = len(R_.na) == 1
        if R_.na:
            others.append(("t", f"Nhiệt độ ({vn(R_.na[0]['t_avg'])} °C; mức {na.get('muc_t')} °C)" if one else
                           f"Nhiệt độ (mức {na.get('muc_t')} °C)"))
            others.append(("rh", f"Độ ẩm ({vn(R_.na[0]['rh_avg'])} %RH; mức {na.get('muc_rh')} %RH)" if one else
                           f"Độ ẩm (mức {na.get('muc_rh')} %RH)"))
        if R_.on:
            others.append(("noise", f"Độ ồn ({vn(R_.on[0]['avg'])} dBA; mức {no.get('muc')} dBA)"
                           if len(R_.on) == 1 else f"Độ ồn (mức {no.get('muc')} dBA)"))
        if R_.dp:
            others.append(("dp", f"Chênh lệch áp suất ({vn(R_.dp[0]['avg'])} Pa; mức {R_.dp[0].get('muc')} Pa)"
                           if len(R_.dp) == 1 else "Chênh lệch áp suất"))
        if R_.ll:
            others.append(("ach", f"Số lần trao đổi khí ({vn(R_.ll['ach'])} lần/giờ; mức ≥ {R_.ll.get('muc_ach')})"))
    has_other = any(OK.get(k) is not None for k, _ in others)
    rows = []
    for cap in caps:
        items = []
        if R_.bui:
            if R_.states:
                items += [(R_.dust_ok(cap, st), f"Nồng độ hạt bụi ở {STATES[st][0]} ({cap})") for st in R_.states
                          if R_.dust_ok(cap, st) is not None]
            elif R_.dust_ok(cap) is not None:
                items.append((R_.dust_ok(cap), nhan.get("bui") or f"Nồng độ hạt bụi ({cap})"))
        pending = False
        if any(x["cap"] == cap for x in R_.vs):
            vok = R_.vs_ok(cap)
            pending = vok is None
            items.append((vok, vs_name))
        items += [(OK.get(k), t) for k, t in others]
        dat = [t for ok, t in items if ok is True] + ([f"{vs_name}: {PLACEHOLDER}"] if pending else [])
        khong = [t for ok, t in items if ok is False]
        rooms = [g["room"]["vn"] for g in R_.bui or [] if g["cap"] == cap] + \
                [x["phong"] for x in R_.vs if x["cap"] == cap] + \
                [r["vn"] for r in cfg["phong"] if str(r["cap"]) == cap]
        cc = bk.get("can_cu")
        cc = (cc.get(cap) if isinstance(cc, dict) else cc) or _can_cu_auto(cfg, R_, cap, has_other)
        q = (lambda r: f"“{r}”") if bk.get("ngoac", True) else (lambda r: r)
        rows.append({"khu_vuc": "; ".join(q(r) for r in dict.fromkeys(rooms)),
                     "dat": noi.join(dat) or "Không",
                     "khong_dat": noi.join(khong) or (PLACEHOLDER if pending else "Không"), "can_cu": cc})
    return rows


def build_bckq(d, cfg, R_):
    from Core.Builders.bckq_builder import BCKQBuilder
    b = BCKQBuilder(d)
    ctx = b.build_context()
    ctx["tham_chieu"] = bckq_refs(cfg, R_)
    ctx["danh_gia"] = bckq_assessment(cfg, R_)
    out = b.build(ctx=ctx, out_name=f"BCKQ - 1 - phong sach - {cfg['code']}.docx")
    post(out, cfg.get("bckq_sau") or BCKQ_SAU, C(cfg, R_, False, True, d.client))
    return out


def _vi_sinh_sheet_feller(book, cfg, R_):
    """Sheet 'Vi sinh' kiểu 131671: KQTN CFU/đĩa -> hiệu chỉnh theo bảng Conversion Buck B30120 (sheet ẩn, công thức
    động như form người dùng) -> CFU/m³; mẫu xếp theo ký hiệu, blank đúng số mẫu."""
    from openpyxl.styles import PatternFill
    from Core.Builders.tag_context import PLACEHOLDER
    from Core.Tools.cleanroom_calc import LEFT
    yellow = PatternFill("solid", fgColor="FFFF00")
    vs = cfg["vi_sinh"]
    holes = int(vs["feller_lo"])
    sheet = "BuckConversion"
    wv = book.extra_sheet("Vi sinh", so=so(cfg, "Vi sinh"), date=(vs.get("kqtn") or {}).get("ngay") or PLACEHOLDER,
                          widths=(6, 30, 9, 11, 10, 10, 14, 16, 13, 12, 11),
                          title="TÍNH TOÁN KẾT QUẢ VI SINH VẬT TRONG KHÔNG KHÍ")
    hdr = ("STT", "Vị trí lấy mẫu", "Ký hiệu mẫu", "Lưu lượng, L/phút", "Thời gian, phút", "Thể tích, L",
           "Tổng số VSV hiếu khí theo KQTN, CFU/đĩa", "Sau hiệu chỉnh theo bảng Conversion Buck B30120, CFU/đĩa",
           "Kết quả, CFU/m³", "Mức quy định, CFU/m³", "Đánh giá")
    for c_, lbl in enumerate(hdr, 1):
        book.put(wv, 1, c_, lbl, bold=True)
    wv.row_dimensions[1].height = 62
    tbl = f"{sheet}!$A$2:$B${holes + 1}"
    blank = vs.get("blank") or {}
    rows = sorted([(x["mau"], x) for x in R_.vs] + ([(blank["mau"], None)] if blank else []), key=lambda t: t[0])
    for i, (mau, x) in enumerate(rows):
        r = 2 + i
        book.put(wv, r, 1, mau)
        book.put(wv, r, 2, "Mẫu blank" if x is None else f"{x['phong']} - vị trí {x['vi_tri']}", align=LEFT)
        book.put(wv, r, 3, mau)
        cfu = blank.get("kq") if x is None else x.get("cfu")
        cell = book.put(wv, r, 7, cfu)
        if cfu is None:
            cell.fill = yellow
        if x is None:
            for col in (4, 5, 6, 8, 9, 10, 11):
                book.put(wv, r, col, "-")
            continue
        book.put(wv, r, 4, vs.get("luu_luong_lpm", 100))
        book.put(wv, r, 5, vs.get("phut", 2))
        book.put(wv, r, 6, f"=D{r}*E{r}")
        book.put(wv, r, 8, f'=IF(G{r}="","",IF(OR(G{r}="< 1",G{r}=0),"< 1",VLOOKUP(G{r},{tbl},2,FALSE)))')
        book.put(wv, r, 9, f'=IF(H{r}="","",IF(H{r}="< 1","< "&ROUND(1000/F{r},0),ROUND(H{r}*1000/F{r},0)))',
                 fmt="0")
        lim = x["lim"]
        book.put(wv, r, 10, f"≤ {lim}")
        book.put(wv, r, 11, f'=IF(I{r}="","",IF(ISNUMBER(I{r}),IF(I{r}<={lim},"Đạt","Không đạt"),"Đạt"))')
    wb_ = book.wb.create_sheet(sheet)       # bảng Conversion Buck B30120 (Feller, N lỗ) — sheet ẩn
    wb_["A1"], wb_["B1"], wb_["C1"], wb_["D1"], wb_["E1"] = \
        "r (CFU/đĩa)", "Pr (sau hiệu chỉnh)", "Σ 1/(N-i+1)", "N (số lỗ)", holes
    for k in range(1, holes + 1):
        r = k + 1
        wb_[f"A{r}"] = k
        wb_[f"C{r}"] = "=ROUND(1/$E$1,6)" if k == 1 else f"=ROUND(C{r - 1}+1/($E$1-A{r}+1),6)"
        wb_[f"B{r}"] = f"=ROUND(C{r}*$E$1,0)"
    wb_.sheet_state = "hidden"


def _vi_sinh_sheet(book, cfg, R_):
    """Sheet 'Vi sinh': lưu lượng × thời gian -> thể tích, CFU/đĩa theo KQTN -> CFU/m³ (công thức), mức, đánh giá."""
    from openpyxl.styles import PatternFill
    from Core.Builders.tag_context import PLACEHOLDER
    from Core.Tools.cleanroom_calc import LEFT
    yellow = PatternFill("solid", fgColor="FFFF00")
    vs = cfg["vi_sinh"]
    vd = (vs.get("kqtn") or {}).get("ngay") or PLACEHOLDER
    wv = book.extra_sheet("Vi sinh", so=so(cfg, "Vi sinh"), date=vd, widths=(6, 34, 9, 11, 10, 10, 15, 13, 12, 11),
                          title="TÍNH TOÁN KẾT QUẢ VI SINH VẬT TRONG KHÔNG KHÍ")
    hdr = ("STT", "Vị trí lấy mẫu", "Ký hiệu mẫu", "Lưu lượng, L/phút", "Thời gian, phút", "Thể tích, L",
           "Số khuẩn lạc, CFU/đĩa (theo KQTN)", "Kết quả, CFU/m³", "Mức quy định, CFU/m³", "Đánh giá")
    for c_, lbl in enumerate(hdr, 1):
        book.put(wv, 1, c_, lbl, bold=True)
    wv.row_dimensions[1].height = 45
    blank = vs.get("blank")
    for i, x in enumerate(R_.vs + ([None] if blank else [])):
        r = 2 + i
        book.put(wv, r, 1, i + 1)
        if x is None:
            book.put(wv, r, 2, "Mẫu blank (TS)", align=LEFT)
            book.put(wv, r, 3, blank["mau"])
            for col in (4, 5, 6, 8, 9, 10):
                book.put(wv, r, col, "-")
            cell = book.put(wv, r, 7, blank.get("kq"))
            if blank.get("kq") is None:
                cell.fill = yellow
            continue
        book.put(wv, r, 2, f"{x['phong']} - {x['vi_tri']}", align=LEFT)
        book.put(wv, r, 3, x["mau"])
        book.put(wv, r, 4, vs.get("luu_luong_lpm", 100))
        book.put(wv, r, 5, vs.get("phut", 2))
        book.put(wv, r, 6, f"=D{r}*E{r}")
        cfu = x.get("cfu")
        cell = book.put(wv, r, 7, "< 1" if cfu == 0 else cfu)       # KQTN KPH -> "< 1", không ghi 0 (18/11/2026)
        if cfu is None:
            cell.fill = yellow
        if x.get("kq") not in (None, ""):
            book.put(wv, r, 8, x["kq"])
        else:
            book.put(wv, r, 8, f'=IF(G{r}="","",IF(ISNUMBER(G{r}),ROUND(G{r}*1000/F{r},0),"< "&ROUND(1000/F{r},0)))',
                     fmt="0")
        lim = x["lim"]
        book.put(wv, r, 9, f"≤ {lim}")
        book.put(wv, r, 10, f'=IF(H{r}="","",IF(ISNUMBER(H{r}),IF(H{r}<={lim},"Đạt","Không đạt"),"Đạt"))')


def build_excel(cfg, R_):
    """Phiếu tính toán theo form phòng sạch chung (Core/Tools/cleanroom_calc.py, AGENTS 8C)."""
    from Core.Tools.cleanroom_calc import CleanroomCalcBook
    book = CleanroomCalcBook()
    if R_.bui:
        groups = []
        for g in R_.bui:
            x = {"room": g["room"]["vn"], "cap": f"GMP Grade {g['cap']}" if is_gmp(g["cap"]) else g["cap"],
                 "zero": R_.recs[g["zero"]] if g["zero"] else None, "points": [R_.recs[f] for f in g["files"]]}
            if R_.may == "lasair":
                x["limits"] = dict(zip(g["kenh"], g["lim"]))
                if g["nhan_yaml"]:
                    x["labels"] = list(g["nhan"])
            else:
                x["limits"] = {ch: v for ch, v in zip(("Ch2", "Ch3", "Ch6"), g["lim"]) if v is not None}
                x["labels"] = list(g["nhan"])
            if g["state"]:
                x["state"] = STATES[g["state"]][2]
            if is_gmp(g["cap"]):
                x["basis"] = (cfg.get("gmp") or {}).get("basis_vn") or "WHO TRS 961 (2011) – Phụ lục 6"
            groups.append(x)
        if R_.may == "lasair":
            book.dust_lasair(groups, so=so(cfg, "Bụi"), date=sec_date(cfg, "bui"))
        else:
            book.dust_aerotrak(groups, so=so(cfg, "Bụi"), date=sec_date(cfg, "bui"), labels=R_.labels)
    if R_.vs:
        (_vi_sinh_sheet_feller if cfg["vi_sinh"].get("feller_lo") else _vi_sinh_sheet)(book, cfg, R_)
    if R_.na:
        na = cfg["nhiet_am"]
        book.temp_rh([{"room": x["phong"], "loc": x.get("vi_tri", 1), "t": x["t"], "rh": x["rh"],
                       "lim_t": na.get("muc_t"), "lim_rh": na.get("muc_rh")} for x in R_.na],
                     R_.cal_t, R_.cal_rh, so=so(cfg, "Nhiệt độ, độ ẩm"), date=sec_date(cfg, "nhiet_am"))
    if R_.on:
        no = cfg["do_on"]
        lim = None if no.get("khong_danh_gia") else no.get("muc")
        book.noise([{"room": x["phong"], "loc": x.get("vi_tri", 1), "reads": x["reads"], "lim": lim} for x in R_.on],
                   so=so(cfg, "Độ ồn"), date=sec_date(cfg, "do_on"))
    if R_.dp:
        book.pressure([{"a": x["a"], "b": x["b"], "sign": x.get("sign", ""), "reads": x["doc"], "lim": x.get("muc")}
                       for x in R_.dp], so=so(cfg, "Chênh áp"), date=sec_date(cfg, "chenh_ap"), cal=R_.cal_dp)
    if R_.ll:
        ll, sd = R_.ll, sec_date(cfg, "luu_luong")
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
