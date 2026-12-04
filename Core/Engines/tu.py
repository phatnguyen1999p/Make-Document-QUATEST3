# -*- coding: utf-8 -*-
r"""
Bộ dựng chung hồ sơ TỦ — ``bo_dung: tu`` (BSC cấp I / II, tủ cấy / LAF / clean bench, tủ hút có / không đánh giá).
Thay ``build_<6 số>.py`` riêng (người dùng yêu cầu 02/12/2026, AGENTS mục 10). Mẫu: ``HoSo/136839.yaml`` (1 tủ BSC),
``HoSo/132488.yaml`` (tủ cấy + 3 tủ hút), ``HoSo/134792.yaml`` (vi sinh + KQTN), ``HoSo/139329 - tu.yaml``.

    python lam.py <6 số> [--pdf] [--only 1,3] [--bckq-rieng] [--khac-phuc]

``cau_hinh`` (khóa chung, rồi danh sách ``tu``):

    code, reg_date, sample_date, start, end      # BBLM
    client: {name_vn, name_en, address_vn, address_en}
    location_vn, location_en                     # Địa điểm giám định (BBLM mục 5, ghi đủ)
    executor: Phát                               # người thực hiện (BBLM) -> GĐV ký, người báo cáo
    edoc: {BBLM: [[file, [1, 2]]], Ghi Chep: [[file, [3, 4]], [file2, null]], Khac: [...]}   # scan_splitter.write_edoc
    to_vang: true                                # tô vàng mọi "………" còn lại (TBKQ, BCKQ, tem)
    bckq: {ten, tham_chieu_them: [...], khoi_kqtn: {so, ngay, gui, yc, nhan}}   # tùy chọn BCKQ
    khac_phuc: {ngay_cu: dd/mm/yyyy, thu_muc: TBKQ/Khắc Phục}                   # chứng thư thay thế /n/R (--khac-phuc)
    tem_gom: true                                # nhiều tủ: gom tem 1 file <6 số> - tem tu.docx (mặc định khi > 1 tủ)
    tu:
      - loai: bsc | fumehood
        anh: <thư mục ảnh, tương đối Input\<6 số>>   # Use/USE do người dùng chọn
        ngon_ngu: [vn, en]                         # PYC mục 15 (mặc định cả hai)
        dossier: {scope_vn, scope_en, procedure_vn, procedure_en, standards_vn, standards_en, basis_vn, basis_en,
                  has_assessment, equipments: [mã eq()], locations: [{name_vn, name_en}], assessment: {...}}
        results_data: {...}                        # số đọc; số suy ra (trung bình, vận tốc, ồn hiệu chỉnh) để trống
                                                   # thì bộ dựng tự tính (_derive) — ghi số thì dùng số đó
        cals: {downflow: [MT01-1, Tốc độ gió, <thiết bị>, m/s], lux: [...], uvc: [...], inflow_kanomax: [...]}
                                                   # chỉ dùng khi AP_HIEU_CHINH bật (AGENTS 8B)
        vi_sinh_so_do: {VT1: [x, y], ...}          # sơ đồ vị trí thử lọc vô trùng (0..1, x trái->phải, y cửa->vách)
        excel: {ten: BSC | TuCay | Fumehood, kieu: finalize | mac_dinh, tinh_lai: true, inflow_gia: true,
                bo_gop: {sheet: [vùng]}, bo_gop_chua: {sheet: [chuỗi]}, vung: {sheet: [{o: C20:I24, xoa: true,
                vien: khung | xoa}]}, gach_cheo: {sheet: [vùng]}, o: {sheet: {ô: giá trị | {v, can, doc, wrap,
                shrink, fmt, font}}}, luoi: [{sheet, hang, cot, du_lieu: <đường dẫn trong results_data>, fmt}],
                an_dong: {sheet: ["32-62", 71]}, cao_dong: {sheet: {"101-105": 27}},
                thay: [{sheets, khop: bang | strip_trong | chua | doi, cu, moi}], dau_trang: {sheet: {trai, phai}}}
        tbkq_sau: {bia_gon: true | 2 | tight, dam_khong_dat: true, anh_3cot_cm: 4.2,
                   de_muc_10_thanh_9: true, bui_mot_dong: true, bo_doan_trong_cuoi: true,
                   tieu_de_anh_gon: true}

Chuỗi trong ô Excel / BCKQ được thay ``{ref}`` (ký hiệu ghi chú hình thái dòng khí), ``{procedure_vn}``,
``{cert_no_vn}``, ``{cert_date}``, ``{code}``.
Không đồng bộ Z (AGENTS mục 0).
"""
from __future__ import annotations

import copy
import datetime as _dt
import os
import re

from .hoso_yaml import WORKSPACE

PLACEHOLDER = "………"
IMG_EXT = (".jpg", ".jpeg", ".png")
# Ô dùng chung của phiếu tính toán (người ký in trên sheet TBKQ); GĐV theo người thực hiện (AGENTS mục 13)
LEADER = {"leader_name_vn": "Lê Đăng Huyền", "leader_name_en": "Le Dang Huyen"}


# ---------------------------------------------------------------------------------------------------------------------
# Số liệu suy ra (trung bình, vận tốc, ồn hiệu chỉnh) — cùng công thức các script tủ cũ
# ---------------------------------------------------------------------------------------------------------------------
def _flat(grid):
    return [v for row in grid for v in row] if grid and isinstance(grid[0], (list, tuple)) else list(grid)


def _mean(grid):
    vals = _flat(grid)
    return sum(vals) / len(vals)


def make_cals(spec: dict, sample_date: str) -> dict:
    """Bảng hiệu chuẩn theo thư viện HieuChuan/ — chỉ khi công tắc chung AP_HIEU_CHINH bật (AGENTS 8B)."""
    from Core.Tools.cleanroom_calc import AP_HIEU_CHINH, CalTable
    if not AP_HIEU_CHINH or not spec:
        return {}
    out = {}
    for k, v in spec.items():
        out[k] = None if not v else CalTable.from_library(v[0], v[1], sample_date, device=v[2], unit=v[3])
    return out


def derive(rd: dict, cals: dict, loai: str) -> dict:
    """Điền số suy ra còn thiếu — số đã ghi trong YAML giữ nguyên."""
    from Core.Tools.bsc_cal_blocks import corrected_values
    from Core.Tools.noise_corr import noise_correction_value
    rd = copy.deepcopy(rd)
    inf = rd.get("inflow") or {}
    if not inf.get("skip") and "velocity" not in inf:
        if inf.get("method") == 1 and inf.get("q_readings"):
            q = sum(inf["q_readings"]) / len(inf["q_readings"])
            inf["velocity"] = round(q / (inf["height_mm"] * inf["width_mm"] / 1e6) / 3600, 2)
        elif inf.get("method") == 2 and inf.get("readings"):
            v = _mean(corrected_values(inf["readings"], cals.get("inflow_kanomax")))
            inf["velocity"] = round(v * inf["k_factor"], 2) if "k_factor" in inf else round(v, 2)
    df = rd.get("downflow") or {}
    if df.get("readings") and "avg" not in df:
        df["avg"] = round(_mean(corrected_values(df["readings"], cals.get("downflow"))), 2)
    lux = rd.get("lux") or {}
    if lux.get("readings") and "avg" not in lux:
        lux["avg"] = _mean(corrected_values(lux["readings"], cals.get("lux")))
    if lux.get("readings") and "avg_rounded" not in lux:
        lux["avg_rounded"] = int(round(lux["avg"]))
    uvc = rd.get("uvc") or {}
    if uvc.get("readings") and "avg" not in uvc:
        m = _mean(corrected_values(uvc["readings"], cals.get("uvc")))
        uvc["avg"] = round(m, 1)
        uvc.setdefault("avg_rounded", int(round(m)))
    nz = rd.get("noise") or {}
    if "ambient" in nz and "operating" in nz and "corrected_dba" not in nz:
        corr = nz.get("corr_override")
        if corr is None:
            corr = noise_correction_value(nz["ambient"], nz["operating"])
        nz["corrected_dba"] = round(nz["operating"] - corr, 1)
    for op in rd.get("openings") or []:
        if op.get("readings") and "avg" not in op:
            op["avg"] = round(_mean(op["readings"]), 2)
    return rd


def noise_corr(rd: dict) -> float:
    from Core.Tools.noise_corr import noise_correction_value
    nz = rd["noise"]
    ov = nz.get("corr_override")
    return float(ov) if ov is not None else noise_correction_value(nz["ambient"], nz["operating"])


# ---------------------------------------------------------------------------------------------------------------------
# Dossier
# ---------------------------------------------------------------------------------------------------------------------
def _input_dir(cfg):
    return os.path.join(WORKSPACE, "Input", cfg["code"][-6:])


def photos(folder: str):
    if not folder or not os.path.isdir(folder):
        return []
    return [{"path": os.path.join(folder, f), "caption_vn": "", "caption_en": ""}
            for f in sorted(os.listdir(folder)) if f.lower().endswith(IMG_EXT)]


def micro_diagram(tbkq_dir: str, points: dict, is_en: bool) -> str:
    """Sơ đồ vị trí lấy mẫu thử khả năng lọc vô trùng (theo hình vẽ trên phiếu ghi chép), chữ Times New Roman."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Rectangle
    plt.rcParams["font.family"] = "Times New Roman"
    out_dir = os.path.join(tbkq_dir, "_diagrams")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"vi_tri_vi_sinh_{'en' if is_en else 'vn'}.png")
    fig, ax = plt.subplots(figsize=(6.4, 3.6), dpi=200)
    ax.add_patch(Rectangle((0, 0), 1, 1, fill=False, lw=2, ec="black"))
    for name, (x, y) in points.items():
        ax.plot(x, y, marker="+", ms=14, mew=2, color="#1F4E9E")
        ax.text(x + 0.025, y - 0.02, name, fontsize=14, va="top", ha="left")
    ax.text(0.5, 1.04, "Back wall" if is_en else "Vách trong", ha="center", va="bottom", fontsize=14, style="italic")
    ax.text(0.5, -0.04, "Front opening" if is_en else "Cửa", ha="center", va="top", fontsize=14, style="italic")
    ax.set_xlim(-0.05, 1.05)
    ax.set_ylim(-0.18, 1.18)
    ax.set_aspect("auto")
    ax.axis("off")
    fig.savefig(out, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def make_dossier(cfg: dict, t: dict, multi: bool):
    from Core.Models import Dossier, ClientInfo, PersonnelInfo, MonitoringLocation
    from Core.Tools.equipment_names import eq
    inp = _input_dir(cfg)
    tbkq = os.path.join(inp, "TBKQ")
    cals = make_cals(t.get("cals") or {}, cfg["sample_date"])
    rd = {"start_time": cfg["start"], "end_time": cfg["end"]}
    rd.update(derive(t.get("results_data") or {}, cals, t["loai"]))
    if t.get("vi_sinh_so_do"):
        mic = rd.setdefault("microbial", {})
        mic["diagram"] = micro_diagram(tbkq, t["vi_sinh_so_do"], False)
        mic["diagram_en"] = micro_diagram(tbkq, t["vi_sinh_so_do"], True)
    ds = dict(t.get("dossier") or {})
    ds["equipments"] = [eq(k) for k in ds.get("equipments", [])]
    ds["locations"] = [MonitoringLocation(**x) for x in ds.get("locations", [])]
    anh = t.get("anh")
    d = Dossier(
        code=cfg["code"], cert_date=_dt.date.today().strftime("%d/%m/%Y"),
        sample_date=cfg["sample_date"], reg_date=cfg["reg_date"],
        sample_time_vn=f"Ngày {cfg['sample_date']} từ {cfg['start']} đến {cfg['end']}",
        sample_time_en=f"From {cfg['sample_date']}",
        sub_no=None, is_multi_cert=multi,
        location_desc_vn=cfg["location_vn"], location_desc_en=cfg["location_en"],
        client=ClientInfo(**cfg["client"]), personnel=PersonnelInfo(executor=cfg.get("executor", "Phát")),
        input_dir=inp, tbkq_dir=tbkq, output_dir="", network_dir="",
        dossier_type=t["loai"],
        photos=photos(os.path.normpath(anh if os.path.isabs(anh) else os.path.join(inp, anh)) if anh else ""),
        results_data=rd,
        **ds,
    )
    d._cals = cals
    return d


# ---------------------------------------------------------------------------------------------------------------------
# Phiếu tính toán Excel
# ---------------------------------------------------------------------------------------------------------------------
def calc_common(d, cfg) -> dict:
    c = dict(d.results_data)
    c.update({
        "code": d.code, "sub_no": d.sub_no, "reg_date": d.reg_date, "sample_date": d.sample_date,
        "cert_date": d.cert_date, "start_time": cfg["start"], "end_time": cfg["end"], "photos": d.photos,
        "input_dir": d.input_dir,
        "client_name_vn": d.client.name_vn, "client_name_en": d.client.name_en,
        "client_address_vn": d.client.address_vn, "client_address_en": d.client.address_en,
        "scope_vn": d.scope_vn, "scope_en": d.scope_en,
        "location_vn": d.location_desc_vn, "location_en": d.location_desc_en,
        **LEADER,
        "gdv_name_vn": d.personnel.sign_gdv_vn.split("\n")[-1].strip(),
        "gdv_name_en": d.personnel.sign_gdv_en.split("\n")[-1].strip(),
        "equipments": [e.name_vn for e in d.equipments], "equipments_en": [e.name_en for e in d.equipments],
    })
    cab = d.results_data.get("cabinet", {})
    for k in ("cabinet_name", "brand", "model", "serial", "device_id"):
        c[k] = cab.get(k, "")
    return c


def _subst(s, d, ref):
    if not isinstance(s, str) or "{" not in s:
        return s
    for k, v in (("{ref}", ref), ("{procedure_vn}", d.procedure_vn), ("{cert_no_vn}", d.cert_no_vn),
                 ("{cert_date}", d.cert_date), ("{code}", d.code)):
        if k in s:
            s = s.replace(k, v() if callable(v) else str(v))
    return s


def _rows(spec):
    for x in spec:
        if isinstance(x, str) and "-" in x:
            a, b = x.split("-")
            yield from range(int(a), int(b) + 1)
        else:
            yield int(x)


def _get(rd, path):
    cur = rd
    for p in str(path).split("."):
        cur = cur[int(p)] if isinstance(cur, list) else cur[p]
    return cur


def _set_cell(cell, spec, d, ref):
    from openpyxl.styles import Alignment, Font
    if not isinstance(spec, dict):
        cell.value = _subst(spec, d, ref)
        return
    if "v" in spec:
        cell.value = _subst(spec["v"], d, ref)
    if "font" in spec:
        cell.font = Font(**spec["font"])
    if any(k in spec for k in ("can", "doc", "wrap", "shrink")):
        kw = {}
        if "can" in spec:
            kw["horizontal"] = spec["can"]
        if "doc" in spec:
            kw["vertical"] = spec["doc"]
        if spec.get("wrap"):
            kw["wrap_text"] = True
        if spec.get("shrink"):
            kw["shrink_to_fit"] = True
        cell.alignment = Alignment(**kw)
    if "fmt" in spec:
        cell.number_format = spec["fmt"]


def _box(ws, rng, clear):
    from openpyxl.styles import Border, Side
    from openpyxl.utils import range_boundaries
    thin = Side(style="thin", color="000000")
    c0, r0, c1, r1 = range_boundaries(rng)
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            if clear:
                ws.cell(r, c).value = None
            ws.cell(r, c).border = Border(left=thin if c == c0 else None, right=thin if c == c1 else None,
                                          top=thin if r == r0 else None, bottom=thin if r == r1 else None)


def _wipe(ws, rng):
    from openpyxl.styles import Border
    from openpyxl.utils import range_boundaries
    c0, r0, c1, r1 = range_boundaries(rng)
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            ws.cell(r, c).value = None
            ws.cell(r, c).border = Border()


def _match(rule, val):
    if not isinstance(val, str):
        return False
    k, cu = rule.get("khop", "bang"), rule["cu"]
    cus = cu if isinstance(cu, list) else [cu]
    if k == "bang":
        return val in cus
    if k == "strip_trong":
        return val.strip() in cus
    return any(c in val for c in cus)     # chua / doi


def excel_ops(wb, spec: dict, d, ref):
    """Hậu xử lý phiếu tính toán theo khai báo (giữ khung form gốc, AGENTS mục 8B, 11)."""
    from Core.Tools.excel_borders import strike_box
    has = lambda n: n in wb.sheetnames
    for sh, rngs in (spec.get("bo_gop") or {}).items():
        for rng in rngs:
            try:
                wb[sh].unmerge_cells(rng)
            except (KeyError, ValueError):
                pass
    for sh, keys in (spec.get("bo_gop_chua") or {}).items():
        ws = wb[sh]
        for m in list(ws.merged_cells.ranges):
            if any(k in str(m) for k in keys):
                ws.unmerge_cells(str(m))
    for sh, items in (spec.get("vung") or {}).items():
        for it in items:
            if it.get("vien") == "xoa":
                _wipe(wb[sh], it["o"])
            else:
                _box(wb[sh], it["o"], it.get("xoa", False))
    for sh, rngs in (spec.get("gach_cheo") or {}).items():
        for rng in rngs:
            strike_box(wb[sh], rng)
    for it in spec.get("luoi") or []:
        from openpyxl.styles import Alignment, Font
        ws = wb[it["sheet"]]
        vals = _get(d.results_data, it["du_lieu"])
        for r_i, row_idx in enumerate(it["hang"]):
            for c_i, v in enumerate(vals[r_i]):
                cell = ws.cell(row_idx, it["cot"][c_i])
                cell.value = float(v)
                cell.font = Font(name="Times New Roman", size=12)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = it.get("fmt", "General")
    for sh, cells in (spec.get("o") or {}).items():
        if not has(sh):
            continue
        ws = wb[sh]
        for ref_cell, v in cells.items():
            _set_cell(ws[ref_cell], v, d, ref)
    for sh, rows in (spec.get("an_dong") or {}).items():
        if has(sh):
            for r in _rows(rows):
                wb[sh].row_dimensions[r].hidden = True
    for sh, mp in (spec.get("cao_dong") or {}).items():
        for rows, h in mp.items():
            for r in _rows([rows]):
                wb[sh].row_dimensions[r].height = h
    rules = spec.get("thay") or []
    if rules:
        sheets = []
        for rl in rules:
            for s in rl.get("sheets", ["TBKQ-VN", "TBKQ - ENG"]):
                if s not in sheets and has(s):
                    sheets.append(s)
        for s in sheets:
            for row in wb[s].iter_rows():
                for cell in row:
                    for rl in rules:
                        if s in rl.get("sheets", ["TBKQ-VN", "TBKQ - ENG"]) and _match(rl, cell.value):
                            moi = rl["moi"][s] if isinstance(rl["moi"], dict) else rl["moi"]
                            moi = _subst(moi, d, ref)
                            if rl.get("khop") == "doi":
                                v = cell.value
                                for c in (rl["cu"] if isinstance(rl["cu"], list) else [rl["cu"]]):
                                    v = v.replace(c, moi)
                                cell.value = v
                            else:
                                cell.value = moi
                            break
    for sh, hd in (spec.get("dau_trang") or {}).items():
        ws = wb[sh]
        if "trai" in hd:
            ws.oddHeader.left.text = _subst(hd["trai"], d, ref)
        if "phai" in hd:
            ws.oddHeader.right.text = _subst(hd["phai"], d, ref)


def recalc(path: str):
    """Tính lại công thức bằng Excel COM (openpyxl lưu lại làm mất giá trị đã tính)."""
    try:
        import gc
        import win32com.client
    except ImportError:
        print("[tu] Không có pywin32 - bỏ qua tính lại Excel")
        return
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(os.path.abspath(path))
        excel.CalculateFull()
        wb.Close(SaveChanges=True)
        wb = None
    finally:
        excel.Quit()
        del excel
        gc.collect()


def build_excel(d, t: dict, cfg: dict) -> str:
    import openpyxl
    spec = t.get("excel") or {}
    ten = spec.get("ten") or ("Fumehood" if t["loai"] == "fumehood" else "BSC")
    sub = f" - {d.sub_no}" if d.sub_no else ""
    out = os.path.join(d.thuchien_dir, f"{d.code}{sub} - TinhToan{ten}.xlsx")
    os.makedirs(d.thuchien_dir, exist_ok=True)
    calc = calc_common(d, cfg)
    kieu = spec.get("kieu", "finalize" if t["loai"] != "fumehood" else "mac_dinh")
    if t["loai"] == "fumehood":
        from Core.Tools.fumehood_calc import build_fumehood_calculation_workbook
        build_fumehood_calculation_workbook(calc, out)
    else:
        from Core.Tools.bsc_calc import build_bsc_calculation_workbook
        if spec.get("inflow_gia"):   # inflow không làm: bộ dựng cần số giả (phương pháp 1), sau đó gạch "-"
            calc["inflow"] = {"method": 1, "width_mm": 1000, "height_mm": 1000, "q_readings": [3600]}
        if kieu == "finalize":
            build_bsc_calculation_workbook(calc, out, cals=d._cals, finalize=False)
        else:
            build_bsc_calculation_workbook(calc, out)
    wb = openpyxl.load_workbook(out)
    ref = None
    if t["loai"] != "fumehood":
        from Core.Builders.handlers.bsc import BSCHandler
        ref = lambda: BSCHandler(d).airflow_mark()
    if spec.get("o_ho_hut_on"):   # tủ hút: ồn nền / vận hành / hiệu chỉnh (công thức I84/I85 giữ)
        ws = wb["Bảng tính"]
        nz = d.results_data["noise"]
        ws["I81"], ws["I82"], ws["I83"] = nz["ambient"], nz["operating"], noise_corr(d.results_data)
    excel_ops(wb, spec, d, ref)
    wb.save(out)
    if kieu == "finalize":
        from Core.Tools.bsc_cal_blocks import finalize_bsc_workbook
        finalize_bsc_workbook(out, d._cals)
    elif spec.get("tinh_lai"):
        recalc(out)
    print(f"[tu] Excel {d.cert_no_vn} -> {out}")
    return out


# ---------------------------------------------------------------------------------------------------------------------
# Hậu xử lý DOCX
# ---------------------------------------------------------------------------------------------------------------------
def _shrink_photos(doc, width_cm: float):
    """Thu ảnh lưới 3 cột (bảng >= 5 ảnh) về width_cm, giữ tỉ lệ, không crop (AGENTS mục 3)."""
    from docx.oxml.ns import qn
    new_cx = int(width_cm * 360000)
    for t in doc.tables:
        inl = t._tbl.findall(".//" + qn("wp:inline"))
        if len(inl) < 5:
            continue
        for el in inl:
            ext = el.find(qn("wp:extent"))
            cx, cy = int(ext.get("cx")), int(ext.get("cy"))
            if cx <= new_cx:
                continue
            ncy = int(cy * new_cx / cx)
            ext.set("cx", str(new_cx)); ext.set("cy", str(ncy))
            for a_ext in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}ext"):
                if a_ext.get("cx"):
                    a_ext.set("cx", str(new_cx)); a_ext.set("cy", str(ncy))


def _tight_photo_heading(doc):
    """Tiêu đề mục ảnh ("9.4. Hình ảnh…" / "Photos of…"): giãn dòng 1,0, trước / sau 0 pt — đủ chỗ cho tiêu đề + hàng ảnh
    đầu ở cuối trang bảng kết quả, VN = EN cùng số trang (143231: ghi chú ⁽³⁾ NSX đẩy mục ảnh VN sang trang mới; dựng lại
    04/12/2026 còn thiếu ~1 pt -> VN 5 trang, bỏ luôn khoảng sau)."""
    from docx.oxml.ns import qn
    for p in doc.paragraphs:
        t = p.text.strip()
        if re.match(r"^\d+(\.\d+)+\.?\s+(Hình ảnh|Photos?)", t):
            sp = p._p.get_or_add_pPr().find(qn("w:spacing"))
            if sp is not None:
                sp.set(qn("w:line"), "240")
                sp.set(qn("w:lineRule"), "auto")
                sp.set(qn("w:before"), "0")
                sp.set(qn("w:after"), "0")
            else:
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = 0
                p.paragraph_format.space_after = 0


def _cover(doc, compact):
    from docx.oxml.ns import qn
    from Core.Builders.tag_context import shrink_cover_break
    if compact == "tight":   # ô bìa đã 1,5pt -> đưa khoảng trên / dưới các đoạn mục 1–9 về 0 (139329)
        shrink_cover_break(doc, compact=2)
        for tr in doc.tables[0]._tbl.findall(qn("w:tr"))[:-2]:
            for sp in tr.iter(qn("w:spacing")):
                for k in ("w:before", "w:after"):
                    if sp.get(qn(k)) in ("30", "60"):
                        sp.set(qn(k), "0")
    else:
        shrink_cover_break(doc, compact=compact)


def _heading_10_to_9(doc):
    for p in doc.paragraphs:
        m = re.match(r"^10\.([1-4])", p.text)
        if m and p.runs and p.runs[0].text.startswith("10."):
            p.runs[0].text = "9." + p.runs[0].text[3:]


def _dust_one_line(doc):
    """Ô mức bụi "≤ 10 200<ngắt dòng>hạt/m³" -> 1 dòng (bản người dùng sửa tay trên Z, 139329)."""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    for br in list(doc.element.body.iter(qn("w:br"))):
        if br.get(qn("w:type")) is not None:
            continue
        nxt = br.getnext()
        if nxt is None:
            nr = br.getparent().getnext()
            nxt = nr.find(qn("w:t")) if nr is not None and nr.tag == qn("w:r") else None
        if nxt is not None and nxt.tag == qn("w:t") and (nxt.text or "").startswith("hạt/m³"):
            prev_r = br.getparent().getprevious() if br.getprevious() is None else br.getparent()
            for t in (prev_r.iter(qn("w:t")) if prev_r is not None else []):
                t.text = re.sub(r"(\d) (\d{3})", "\\1\u00a0\\2", t.text or "")
            sp = OxmlElement("w:t")
            sp.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            sp.text = " "
            br.addprevious(sp)
            br.getparent().remove(br)


def _drop_last_empty(doc):
    from docx.oxml.ns import qn
    last = doc.paragraphs[-1] if doc.paragraphs else None
    if last is not None and not last.text.strip() and last._p.getnext() is not None \
            and last._p.getnext().tag == qn("w:sectPr") and last._p.find(".//" + qn("w:drawing")) is None \
            and last._p.find(".//" + qn("w:sectPr")) is None:
        last._p.getparent().remove(last._p)


def tbkq_post(path: str, ops: dict):
    if not ops:
        return
    import docx
    doc = docx.Document(path)
    if "bia_gon" in ops:
        _cover(doc, ops["bia_gon"])
    if ops.get("dam_khong_dat"):   # giá trị Không đạt -> in đậm (AGENTS mục 3)
        for t in doc.tables:
            for r in t.rows:
                cells = r.cells
                if len(cells) >= 5 and cells[-1].text.strip() in ("Không đạt", "Fail"):
                    for p in cells[2].paragraphs:
                        for run in p.runs:
                            run.bold = True
    if ops.get("anh_3cot_cm"):
        _shrink_photos(doc, ops["anh_3cot_cm"])
    if ops.get("de_muc_10_thanh_9"):
        _heading_10_to_9(doc)
    if ops.get("bui_mot_dong"):
        _dust_one_line(doc)
    if ops.get("bo_doan_trong_cuoi"):
        _drop_last_empty(doc)
    if ops.get("tieu_de_anh_gon"):
        _tight_photo_heading(doc)
    doc.save(path)


def highlight_placeholders(path: str):
    """Tô vàng "………" còn sót (chờ KQTN / thiếu dữ liệu — AGENTS mục 13)."""
    import docx
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    doc = docx.Document(path)
    roots = [doc.element.body]
    for s in doc.sections:
        roots += [s.header._element, s.footer._element, s.first_page_header._element]
    n = 0
    for root in roots:
        for r in list(root.iter(qn("w:r"))):
            t = r.find(qn("w:t"))
            if t is None or PLACEHOLDER not in (t.text or "") or len(r.findall(qn("w:t"))) != 1:
                continue
            parts = t.text.split(PLACEHOLDER)
            parent, idx = r.getparent(), r.getparent().index(r)
            k = 0
            for i, part in enumerate(parts):
                for txt, hl in ([(part, False)] if part else []) + ([(PLACEHOLDER, True)] if i < len(parts) - 1 else []):
                    nr = copy.deepcopy(r)
                    for c in list(nr):
                        if c.tag not in (qn("w:rPr"), qn("w:t")):
                            nr.remove(c)
                    nt = nr.find(qn("w:t"))
                    nt.text = txt
                    nt.set(qn("xml:space"), "preserve")
                    if hl:
                        rpr = nr.find(qn("w:rPr"))
                        if rpr is None:
                            rpr = OxmlElement("w:rPr")
                            nr.insert(0, rpr)
                        h = OxmlElement("w:highlight")
                        h.set(qn("w:val"), "yellow")
                        rpr.append(h)
                        n += 1
                    parent.insert(idx + 1 + k, nr)
                    k += 1
            extras = [c for c in r if c.tag not in (qn("w:rPr"), qn("w:t"))]
            if extras:
                lead = copy.deepcopy(r)
                for c in list(lead):
                    if c.tag == qn("w:t"):
                        lead.remove(c)
                parent.insert(idx, lead)
            parent.remove(r)
    doc.save(path)
    if n:
        print(f"[tu] Tô vàng {n} ô '{PLACEHOLDER}' -> {os.path.basename(path)}")


def _ptext(p_el) -> str:
    from docx.oxml.ns import qn
    return "".join(t.text or "" for t in p_el.iter(qn("w:t")))


def _para_with_text(proto, text: str):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    p = copy.deepcopy(proto)
    runs = p.findall(qn("w:r"))
    rpr = runs[0].find(qn("w:rPr")) if runs else None
    for r in runs:
        p.remove(r)
    for k, part in enumerate(text.split("\t")):
        if k:
            r = OxmlElement("w:r")
            if rpr is not None:
                r.append(copy.deepcopy(rpr))
            r.append(OxmlElement("w:tab"))
            p.append(r)
        if part:
            r = OxmlElement("w:r")
            if rpr is not None:
                r.append(copy.deepcopy(rpr))
            t = OxmlElement("w:t")
            t.text = part
            t.set(qn("xml:space"), "preserve")
            r.append(t)
            p.append(r)
    return p


def add_kqtn_block(path: str, k: dict):
    """BCKQ: khối "Gửi mẫu thử nghiệm" (số / ngày KQTN, ngày gửi mẫu, yêu cầu cấp, nhận, trễ hạn) trước
    "Báo cáo của GĐV" (AGENTS mục 7, 13)."""
    import docx
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from Core.Tools.kqtn_late import tre_han_text
    ph = lambda s: s or PLACEHOLDER
    doc = docx.Document(path)
    body = doc.element.body
    gdv = next(p for p in body.iterchildren(qn("w:p")) if _ptext(p).strip().startswith("Báo cáo của GĐV"))
    proto = next(p for p in body.iterchildren(qn("w:p")) if _ptext(p).strip().startswith("Ngày kết thúc hồ sơ"))
    tre = tre_han_text(k.get("ngay"), k.get("gui"), k.get("yc"), PLACEHOLDER)
    lines = [_para_with_text(gdv, "Gửi mẫu thử nghiệm:")] + [_para_with_text(proto, s) for s in (
        f"Phiếu KQTN số {ph(k.get('so'))} ngày {ph(k.get('ngay'))}",
        f"Ngày gửi mẫu: {ph(k.get('gui'))}",
        f"Ngày yêu cầu cấp KQTN: {ph(k.get('yc'))}",
        f"Ngày nhận KQTN: {ph(k.get('nhan'))}",
        f"KQTN có trễ hạn so với yêu cầu của GĐV hay không? {tre}")]
    for el in lines:
        gdv.addprevious(el)
    for el in lines[:-1]:
        Paragraph(el, None).paragraph_format.keep_with_next = True
    doc.save(path)


def patch_revision(src: str, dst: str, code: str, n, is_en: bool, old_date: str):
    """Chứng thư thay thế (khắc phục): số -> /n/R (EN /n/E/R) ở mọi header, dòng "thay thế …" dưới số ở trang bìa
    (khuôn hồ sơ mẫu 112124)."""
    import docx
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    base = f"{code}/{n}" if n else code
    old = f"{base}/E" if is_en else base
    new = old + "/R"
    doc = docx.Document(src)
    hdr_parts = []
    for s in doc.sections:
        for nm in ("header", "first_page_header", "even_page_header", "footer", "first_page_footer"):
            hf = getattr(s, nm)
            if not hf.is_linked_to_previous and hf._element not in [h for h, _ in hdr_parts]:
                hdr_parts.append((hf._element, s))
    n_rep = 0
    for el in [doc.element.body] + [h for h, _ in hdr_parts]:
        for t in el.iter(qn("w:t")):
            if t.text and old in t.text and new not in t.text:
                t.text = t.text.replace(old, new)
                n_rep += 1
    if n_rep < 2:
        raise RuntimeError(f"[KhacPhuc] {os.path.basename(src)}: chỉ đổi được {n_rep} chỗ số chứng thư")
    hdr0 = doc.sections[0].header._element
    num_p = next(p for p in hdr0.iter(qn("w:p")) if new in "".join(x.text or "" for x in p.iter(qn("w:t"))))
    run_tpl = [r for r in num_p.findall(qn("w:r")) if r.find(qn("w:t")) is not None][0]
    text = (f"(This inspection certificate replaces the Inspection certificate No. {old} dated {old_date})" if is_en
            else f"(Chứng thư giám định này thay thế Chứng thư giám định số {old} ngày {old_date})")
    p2 = copy.deepcopy(num_p)
    for r in p2.findall(qn("w:r")):
        p2.remove(r)
    r2 = copy.deepcopy(run_tpl)
    rpr = r2.find(qn("w:rPr"))
    for tag in ("w:b", "w:bCs", "w:i", "w:iCs"):
        e = rpr.find(qn(tag))
        if e is not None:
            rpr.remove(e)
    rpr.append(OxmlElement("w:i"))
    r2.find(qn("w:t")).text = text
    p2.append(r2)
    num_p.addnext(p2)
    doc.save(dst)
    print(f"[KhacPhuc] {os.path.basename(dst)}: {old} -> {new} ({n_rep} chỗ) + dòng thay thế")
    return dst


# ---------------------------------------------------------------------------------------------------------------------
def run(cfg: dict, pdf: bool = False, only=None, bckq_rieng: bool = False, khac_phuc: bool = False, **_):
    from Core.Models import assign_cert_numbers
    from Core.Builders.bckq_builder import BCKQBuilder
    from Core.Builders.handlers.bsc import BSCHandler
    from Core.Builders.handlers.fumehood import FumeHoodHandler
    from Core.Builders.tag_context import build_tem_tu_sheet
    from Core.Tools.qa_check import check_single_docx
    tus = cfg["tu"]
    inp = _input_dir(cfg)
    code6 = cfg["code"][-6:]
    if cfg.get("edoc"):
        from Core.Tools.scan_splitter import write_edoc
        write_edoc(inp, code6, {k: [(os.path.normpath(f), p) for f, p in v] for k, v in cfg["edoc"].items()})
    jobs = [(make_dossier(cfg, t, len(tus) > 1), t) for t in tus]
    ds = [d for d, _ in jobs]
    assign_cert_numbers(ds)
    bk = cfg.get("bckq") or {}
    single = len(jobs) == 1
    merge = not single and not only and not bckq_rieng
    summary, tems, docs_pdf, xlsxs, rev_docs = [], [], [], [], []
    for d, t in jobs:
        if only and d.sub_no not in only:
            continue
        d.ensure_output_directories()
        print(f"\n===== {d.cert_no_vn} ({t['loai']}) =====")
        h = FumeHoodHandler(d) if t["loai"] == "fumehood" else BSCHandler(d)
        langs = t.get("ngon_ngu") or ["vn", "en"]
        tbkqs = []
        for lg in langs:
            if t["loai"] == "fumehood":
                p = h.build_tbkq(is_en=(lg == "en"), has_assessment=d.has_assessment)
            else:
                p = h.build_tbkq(is_en=(lg == "en"))
            tbkq_post(p, t.get("tbkq_sau") or {})
            tbkqs.append((p, lg == "en"))
        tem = h.build_tem_tu()
        tems.append(tem)
        xlsxs.append(build_excel(d, t, cfg))
        bckq = None
        if not merge:
            b = BCKQBuilder(d)
            if bk.get("tham_chieu_them"):
                ctx = b.build_context()
                ctx["tham_chieu"].extend(_subst(x, d, None) for x in bk["tham_chieu_them"])
                bckq = b.build(ctx=ctx, out_name=_subst(bk.get("ten"), d, None) if bk.get("ten") else None)
            else:
                bckq = b.build(out_name=_subst(bk["ten"], d, None)) if bk.get("ten") else b.build()
            if bk.get("khoi_kqtn"):
                add_kqtn_block(bckq, bk["khoi_kqtn"])
        docs = [p for p in [bckq] + [p for p, _ in tbkqs] if p]
        if single or only:
            docs_pdf += docs + ([tem] if tem else [])
        else:
            docs_pdf += docs
        if cfg.get("to_vang"):
            for p in docs + ([tem] if tem else []):
                highlight_placeholders(p)
        for p in docs:
            summary.append((os.path.basename(p), check_single_docx(p, code=d.code).get("status")))
        if khac_phuc and cfg.get("khac_phuc"):
            kp = cfg["khac_phuc"]
            kdir = os.path.join(inp, kp.get("thu_muc", os.path.join("TBKQ", "Khắc Phục")))
            os.makedirs(kdir, exist_ok=True)
            for p, is_en in tbkqs:
                parts = os.path.basename(p).split(" - ")
                dst = os.path.join(kdir, " - ".join(parts[:3] + ["R"] + parts[3:]))
                r = patch_revision(p, dst, d.code, d.sub_no, is_en, kp["ngay_cu"])
                summary.append((os.path.basename(r), check_single_docx(r, code=d.code).get("status")))
                rev_docs.append(r)
    sheet = None
    if merge:
        bckq = BCKQBuilder.build_merged(ds)
        summary.insert(0, (os.path.basename(bckq), check_single_docx(bckq, code=cfg["code"]).get("status")))
        docs_pdf.append(bckq)
    if not single and not only and cfg.get("tem_gom", True):
        sheet = build_tem_tu_sheet(tems, os.path.join(inp, "TBKQ", f"{code6} - tem tu.docx"))
        if sheet and os.path.isfile(sheet):
            for tm in tems:
                if tm and os.path.isfile(tm) and os.path.abspath(tm) != os.path.abspath(sheet):
                    os.remove(tm)
            docs_pdf.append(sheet)
    if pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        ex = PDFExporter(ds[0])
        if khac_phuc and rev_docs:
            ex.export_files(rev_docs)          # bản gốc đã ban hành không xuất lại
        else:
            ex.export_files(docs_pdf)
            ex.export_excel_files(xlsxs)
    print("\n===== QA =====")
    for name, st in summary:
        print(f"  {st}\t{name}")
    return summary
