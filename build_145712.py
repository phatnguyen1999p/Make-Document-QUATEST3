# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D145712 - Công ty TNHH Koyu & Unitek (30/11/2026).

1 chứng thư (mã trần): Tủ an toàn sinh học cấp 2 CHC - Biolus, model CHC-222A2-04, mã tài sản KU2RMLAB4
-> BSCHandler (không đo UVC, không đo hạt bụi), bố cục theo form người dùng (3. TBKQ .docx / 2. BCKQ .docx trên Z).

Nguồn (chỉ đọc):
  - "0.  BBLM .pdf" (2 trang): BBLM ngày 26/11/2026 09h00 - 11h30, PYC Q326D145712 ngày 13/11/2026;
    "CÔNG TY TNHH KOYU & UNITEK", "KCN Long Bình (Loteco), Bùi Văn Hòa, Phường Long Bình, Thành phố Đồng Nai";
    nội dung "Đo kiểm tra các yếu tố môi trường của tủ an toàn sinh học"; địa điểm "tại địa chỉ nêu tại mục 3";
    thiết bị Kanomax 6501, Testo 440, Rion NL-53, TSI 8380, ATI 6D + 2i, Smoke pencil (không có máy đếm hạt);
    quy trình "QUATEST 3 3030:2025, N2.TC.BSC.02"; bảng: "Tủ CHC-222A2-04", "tủ BSC", 01 tủ;
    trang 2 ghi tay "Tủ được đặt tại Phòng Lab của Công ty"; người thực hiện Phạm Quốc Nghĩa, đại diện Hoàng Thị Lý.
  - "1.  GHI CHEP DO DAC HIEN TRUONG .pdf" (3 trang): 26/11/26; tủ "ATSH cấp 2"; hãng "CHC - Biolus"; model
    CHC-222A2-04; S/n, mã thiết bị trống. Inflow DIM 365 363 364 362 360 -> 363 m³/h, cửa 200 x 1240 mm -> 0,41 m/s;
    downflow 8 vị trí (rộng 1200 mm, sâu 50 cm) 0,27 0,25 0,26 0,26 / 0,25 0,27 0,24 0,26 -> 0,26; độ sáng 5 vị trí
    1215 1298 1284 1268 1193 (phiếu ghi TB 1251; tính 1251,6 -> 1252); độ ồn nền file 205 55,4 dBA, vận hành file 204
    61,0 dBA (0,3 m) -> ΔN 5,6 -> 6 -> trừ 1 -> 60,0 dBA; HEPA lọc cấp 0,0022 %, lọc thải 0,0016 % (upstream 38);
    khói đạt 2 vị trí; UVC, hạt bụi: gạch (không đo).
  - "1.  KQ SCAN LOC .pdf": ATI 2i 26/11/2026: lọc cấp gasket 0,0022 % / media 0,0010 %; lọc thải gasket 0,0016 % /
    media 0,0005 %.
  - THUC HIEN/D145712 - LUU LUONG .xls: TSI 8380 Test 017 26/11/2026 09:44 - 09:45: -365 -363 -364 -362 -360.
  - THUC HIEN/20261126 - do sang/*.csv (Testo 440, đồng hồ máy ghi 27/11): 1215,0 1298,4 1284,7 1268,3 (2 file) 1193,1.
  - THUC HIEN/do on -/Auto_0204 - TU CHAY 61,0 dBA, Auto_0205 - NEN 55,4 dBA.
  - THUC HIEN/PHOTO -/PHOTO USE: 4 ảnh người dùng chọn; "ten tu .jpg": nhãn "TỦ AN TOÀN SINH HỌC CẤP 2",
    "MODEL: CHC-222A2-04", "MTS: KU2RMLAB4".
  - "3.  TBKQ  .docx", "2.  BCKQ  .docx" (28/11, người dùng): bản 141246 sửa tay làm form — 10.1 bảng "Tên thiết bị" /
    "Mã thiết bị" / "Nhãn hiệu" / "Model, Số Serial"; mục 10.3 "Hình ảnh thực hiện" trước 10.4 "Kết quả giám định";
    BCKQ người thực hiện "Nghĩa + Việt", có mục "Hình ảnh thực hiện".
  - MST 3600696715 (người dùng 30/11/2026; tax_helper): "CÔNG TY TNHH KOYU & UNITEK", tên quốc tế "KOYU & UNITEK CO., LTD",
    địa chỉ ĐKKD trùng BBLM, đang hoạt động -> EXACT_MATCH.

Kết quả (mức EN 12469:2000): tất cả Đạt — inflow 0,41 (≥ 0,40, sát ngưỡng: 0,4066), downflow 0,26, độ sáng 1252,
độ ồn 60,0 (sau hiệu chỉnh ồn nền), HEPA cấp 0,0022 % / thải 0,0016 %, hình thái dòng khí.

Quyết định của người dùng (30/11/2026): "1. 3600696715 2. mỗi tiếng Việt 3. oke 4. oke 5. oke"
  - MST 3600696715; chỉ dựng TBKQ tiếng Việt; người thực hiện BCKQ "Nghĩa + Việt" (GĐV ký Phạm Quốc Nghĩa);
    serial "N/A", mã thiết bị KU2RMLAB4 (MTS trên nhãn); độ sáng TB 1252 lux (1251,6 làm tròn).
  - Bố cục TBKQ / BCKQ theo form 141246 người dùng sửa (28/11/2026).
Suy luận của AI (còn lại):
  - Tên EN (tem, Excel) "Koyu & Unitek Company Limited" theo tên quốc tế MST "KOYU & UNITEK CO., LTD".
  - Địa điểm "Phòng Lab - Công ty TNHH Koyu & Unitek - <địa chỉ>" (BBLM trang 2).

Chạy:  python build_145712.py [--pdf]
"""

import os
import sys
import argparse
import datetime as _dt

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ.setdefault("QUATEST3_NETWORK_ROOT", os.path.join(WORKSPACE, "_khong_co_Z_"))

from Core.Models import Dossier, ClientInfo, PersonnelInfo, MonitoringLocation, assign_cert_numbers
from Core.Builders.bckq_builder import BCKQBuilder
from Core.Builders.handlers.bsc import BSCHandler
from Core.Tools.bsc_calc import build_bsc_calculation_workbook
from Core.Tools.bsc_cal_blocks import finalize_bsc_workbook
from Core.Tools.scan_splitter import write_edoc
from Core.Tools.noise_corr import noise_correction_value
from Core.Tools.qa_check import check_single_docx
from Core.Tools.equipment_names import eq

CODE = "Q326D145712"
CODE6 = "145712"
REG_DATE = "13/11/2026"
SAMPLE_DATE = "26/11/2026"
CERT_DATE = _dt.date.today().strftime("%d/%m/%Y")   # không có KQTN -> ngày dựng (AGENTS mục 2)
START, END = "09:00", "11:30"                       # BBLM
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
PHOTO_DIR = os.path.join(INPUT_DIR, "THUC HIEN", "PHOTO -", "PHOTO USE")
BUILD_EN = False                                    # PYC: chỉ tiếng Việt (người dùng 30/11/2026)
EXECUTOR_BCKQ = "Nghĩa + Việt"                       # theo form người dùng (BBLM: Phạm Quốc Nghĩa)

CLIENT = ClientInfo(
    name_vn="Công ty TNHH Koyu & Unitek",
    name_en="Koyu & Unitek Company Limited",
    address_vn="Khu công nghiệp Long Bình (Loteco), Bùi Văn Hòa, phường Long Bình, Thành phố Đồng Nai",
    address_en="Long Binh Industrial Park (Loteco), Bui Van Hoa, Long Binh ward, Dong Nai City",
)
LOCATION_VN = "Phòng Lab - Công ty TNHH Koyu & Unitek - " + CLIENT.address_vn
LOCATION_EN = "Laboratory - Koyu & Unitek Company Limited - " + CLIENT.address_en

EQUIPMENTS = [eq("tsi_8380"), eq("kanomax_6501"), eq("ati_6d_2i"), eq("smoke"), eq("testo_440"), eq("rion_nl53")]

# --- Số liệu phiếu ghi chép 26/11/2026 ---
Q_READINGS = [365, 363, 364, 362, 360]       # TSI 8380 Test 017
SASH_H, SASH_W = 200, 1240                   # mm -> 0,248 m²
DOWNFLOW = [[0.27, 0.25, 0.26, 0.26],
            [0.25, 0.27, 0.24, 0.26]]
LUX = [[1215, 1298, 1284, 1268, 1193]]
NOISE_AMB, NOISE_OP = 55.4, 61.0
HEPA_SUPPLY, HEPA_EXHAUST = 0.0022, 0.0016

CAB = {"name_vn": "Tủ an toàn sinh học cấp 2", "name_en": "Biosafety cabinet class II",
       "brand": "CHC - Biolus", "model": "CHC-222A2-04", "serial": "N/A", "device_id": "KU2RMLAB4"}

CALS = {}


def _edoc():
    write_edoc(INPUT_DIR, CODE6, {
        "BBLM": [("0.  BBLM .pdf", None)],
        "Ghi Chep": [("1.  GHI CHEP DO DAC HIEN TRUONG .pdf", None), ("1.  KQ SCAN LOC .pdf", None)],
    })


def _photos():
    if not os.path.isdir(PHOTO_DIR):
        return []
    return [{"path": os.path.join(PHOTO_DIR, f), "caption_vn": "", "caption_en": ""}
            for f in sorted(os.listdir(PHOTO_DIR)) if f.lower().endswith((".jpg", ".jpeg", ".png"))]


def _avg(grid):
    v = [x for r in grid for x in r]
    return sum(v) / len(v)


def dossier() -> Dossier:
    v_in = sum(Q_READINGS) / len(Q_READINGS) / (SASH_H * SASH_W / 1e6) / 3600
    df_avg, lux_avg = _avg(DOWNFLOW), _avg(LUX)
    corr = noise_correction_value(NOISE_AMB, NOISE_OP)
    rd = {
        "start_time": START, "end_time": END,
        "file_label": "BSC", "bckq_label": "bsc",
        "cabinet": {
            "cabinet_name": CAB["name_vn"], "cabinet_name_en": CAB["name_en"],
            "cap_tu": "II", "bsc_class": 2,
            "brand": CAB["brand"], "model": CAB["model"], "serial": CAB["serial"], "device_id": CAB["device_id"],
            "seal_item_name": f"“{CAB['name_vn']}”",
        },
        "inflow": {"method": 1, "method_name": "DIM - TSI 8380", "q_readings": Q_READINGS,
                   "width_mm": SASH_W, "height_mm": SASH_H, "velocity": round(v_in, 2)},
        "downflow": {"readings": DOWNFLOW, "avg": round(df_avg, 2), "tolerance_pct": 20,
                     "width_mm": 1200, "depth_mm": 500},
        "lux": {"readings": LUX, "avg": lux_avg, "avg_rounded": int(round(lux_avg))},
        "noise": {"ambient": NOISE_AMB, "operating": NOISE_OP, "corrected_dba": round(NOISE_OP - corr, 1),
                  "file_ambient": "0205"},
        "hepa": {"downflow_pct": HEPA_SUPPLY, "exhaust_pct": HEPA_EXHAUST, "aerosol_conc": 38},
        "airflow_pattern": {},
        "tasks_vn": ["Đo tốc độ dòng khí qua cửa làm việc;", "Đo tốc độ dòng khí cấp qua lọc HEPA;",
                     "Đo cường độ sáng bên trong tủ;", "Đo độ ồn của tủ khi vận hành;",
                     "Kiểm tra độ rò rỉ của các lọc HEPA;", "Kiểm tra hình thái dòng khí của tủ."],
    }
    std = "EN 12469:2000"
    return Dossier(
        code=CODE, cert_date=CERT_DATE, sample_date=SAMPLE_DATE, reg_date=REG_DATE,
        sample_time_vn=f"Ngày {SAMPLE_DATE} từ {START} đến {END}",
        sample_time_en=f"From {SAMPLE_DATE}",
        sub_no=None, is_multi_cert=False,
        location_desc_vn=LOCATION_VN, location_desc_en=LOCATION_EN,
        client=CLIENT, personnel=PersonnelInfo(executor="Nghĩa"),
        input_dir=INPUT_DIR, tbkq_dir=os.path.join(INPUT_DIR, "TBKQ"), output_dir="", network_dir="",
        dossier_type="bsc",
        standards_vn=std, standards_en=std, basis_vn=std, basis_en=std,
        equipments=EQUIPMENTS,
        assessment={"basis_vn": "EN 12469:2000"},
        procedure_vn="QUATEST 3 3030:2025, N2.TC.BSC.02",
        procedure_en="QUATEST 3 3030:2025, N2.TC.BSC.02",
        scope_vn="Giám định tủ an toàn sinh học cấp 2",
        scope_en="Inspection of Biosafety cabinet class II",
        locations=[MonitoringLocation(name_vn=f"{CAB['name_vn']} {CAB['brand']} {CAB['model']}",
                                      name_en=f"{CAB['name_en']} {CAB['brand']} {CAB['model']}")],
        photos=_photos(),
        results_data=rd,
    )


def _calc_common(d: Dossier) -> dict:
    c = dict(d.results_data)
    c.update({
        "code": d.code, "sub_no": d.sub_no, "reg_date": d.reg_date, "sample_date": d.sample_date,
        "cert_date": d.cert_date, "start_time": START, "end_time": END, "photos": d.photos, "input_dir": d.input_dir,
        "client_name_vn": d.client.name_vn, "client_name_en": d.client.name_en,
        "client_address_vn": d.client.address_vn, "client_address_en": d.client.address_en,
        "scope_vn": d.scope_vn, "scope_en": d.scope_en,
        "location_vn": d.location_desc_vn, "location_en": d.location_desc_en,
        "leader_name_vn": "Lê Đăng Huyền", "gdv_name_vn": "Phạm Quốc Nghĩa",
        "leader_name_en": "Le Dang Huyen", "gdv_name_en": "Pham Quoc Nghia",
        "equipments": [e.name_vn for e in d.equipments], "equipments_en": [e.name_en for e in d.equipments],
    })
    cab = d.results_data.get("cabinet", {})
    for k in ("cabinet_name", "brand", "model", "serial", "device_id"):
        c[k] = cab.get(k, "")
    return c


def build_excel(d: Dossier) -> str:
    out = os.path.join(d.thuchien_dir, f"{d.code} - TinhToanBSC.xlsx")
    os.makedirs(d.thuchien_dir, exist_ok=True)
    build_bsc_calculation_workbook(_calc_common(d), out, cals=CALS, finalize=False)
    finalize_bsc_workbook(out, CALS)
    print(f"[{CODE6}] Excel -> {out}")
    return out


# ---------------------------------------------------------------------------
# Bố cục theo form người dùng (3. TBKQ .docx, 28/11/2026)
# ---------------------------------------------------------------------------
def _set_cell(cell, text):
    p = cell.paragraphs[0]
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    if p.runs:
        p.runs[0].text = text
    else:
        p.add_run(text)
    from docx.shared import Pt
    p.runs[0].font.size = Pt(13)
    p.runs[0].font.name = "Times New Roman"
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def _form_layout(path: str, is_en: bool):
    """10.1: dòng Tên thiết bị / Mã thiết bị + Nhãn hiệu / Model, Số Serial; ảnh (10.3) đặt trước kết quả (10.4)."""
    import docx
    from Core.Builders.tag_context import shrink_cover_break
    doc = docx.Document(path)
    shrink_cover_break(doc, compact=2 if is_en else True)
    if is_en:
        from docx.oxml.ns import qn
        for tr in doc.tables[0]._tbl.findall(qn("w:tr"))[:-2]:
            for sp in tr.iter(qn("w:spacing")):
                for k in ("w:before", "w:after"):
                    if sp.get(qn(k)) == "30":
                        sp.set(qn(k), "0")
    # 10.1 bảng thông tin thiết bị (bảng ngay sau tiêu đề 10.1)
    info = next(t for t in doc.tables[1:] if "Nhãn hiệu" in t.cell(0, 0).text or "Manufacturer" in t.cell(0, 0).text)
    if len(info.rows) >= 2:
        if is_en:
            vals = [(f"- Device name: “{CAB['name_en']}”", f"- Device's ID: {CAB['device_id']}"),
                    (f"- Manufacturer: {CAB['brand']}", f"- Model: {CAB['model']}, Serial: {CAB['serial']}")]
        else:
            vals = [(f"- Tên thiết bị: “{CAB['name_vn']}”", f"- Mã thiết bị: {CAB['device_id']}"),
                    (f"- Nhãn hiệu: {CAB['brand']}", f"- Model: {CAB['model']}, Số Serial: {CAB['serial']}")]
        for i, (a, b) in enumerate(vals):
            _set_cell(info.rows[i].cells[0], a)
            _set_cell(info.rows[i].cells[-1], b)
    # ảnh lên trước kết quả
    body = doc.element.body
    paras = {p.text.strip(): p for p in doc.paragraphs}
    res_h = next((p for t, p in paras.items() if t.startswith(("10.3. Kết quả", "10.3. Inspection result"))), None)
    pho_h = next((p for t, p in paras.items() if t.startswith(("10.4. Hình ảnh", "10.4. Photos"))), None)
    if res_h is not None and pho_h is not None:
        block = [pho_h._p]
        nxt = pho_h._p.getnext()
        while nxt is not None and nxt.tag.endswith("}tbl"):
            block.append(nxt)
            nxt = nxt.getnext()
        for el in block:
            res_h._p.addprevious(el)
        _retext(pho_h, "10.3. Photos of performance process:" if is_en else "10.3. Hình ảnh thực hiện:")
        _retext(res_h, "10.4. Inspection result" if is_en else "10.4. Kết quả giám định")
        pho_h.paragraph_format.keep_with_next = True
    doc.save(path)


def _retext(p, text):
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    p.runs[0].text = text


def _bckq_form(path: str):
    """Theo form 2. BCKQ (người dùng 28/11): người thực hiện; bỏ dòng "Chỉ tiêu không đánh giá"; thêm mục
    "Hình ảnh thực hiện:" + lưới ảnh 2 cột trước "Báo cáo của GĐV"."""
    import docx
    from docx.shared import Pt
    from Core.Builders.tag_context import _build_grid
    doc = docx.Document(path)
    for t in doc.tables:
        for r in t.rows:
            cells = r.cells
            if cells[0].text.strip().endswith("Người thực hiện"):
                _set_cell(cells[-1], EXECUTOR_BCKQ)
    for p in list(doc.paragraphs):
        if p.text.strip().startswith("+ Chỉ tiêu không đánh giá"):
            p._p.getparent().remove(p._p)
    gdv = next((p for p in doc.paragraphs if p.text.strip().startswith("Báo cáo của GĐV")), None)
    photos = _photos()
    if gdv is not None and photos:
        head = gdv.insert_paragraph_before("Hình ảnh thực hiện:")
        for r in head.runs:
            r.font.size = Pt(13); r.font.name = "Times New Roman"; r.bold = True
        head.paragraph_format.keep_with_next = True
        head.paragraph_format.space_before = Pt(6)
        for el in _build_grid(doc, None, None, photos, False, None, True, 13.0, captions=False):
            gdv._p.addprevious(el)
    doc.save(path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true")
    args = ap.parse_args()
    d = dossier()
    assign_cert_numbers([d])
    d.ensure_output_directories()
    _edoc()
    h = BSCHandler(d)
    docs = []
    vn = h.build_tbkq(is_en=False); _form_layout(vn, False); docs.append(vn)
    if BUILD_EN:
        en = h.build_tbkq(is_en=True); _form_layout(en, True); docs.append(en)
    tem = h.build_tem_tu()
    xlsx = build_excel(d)
    bckq = BCKQBuilder(d).build()
    _bckq_form(bckq)
    docs.append(bckq)
    if args.pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        ex = PDFExporter(d)
        ex.export_files([p for p in docs + [tem] if p])
        ex.export_excel_files([xlsx])
    print("\n===== QA =====")
    for p in docs:
        print(f"  {check_single_docx(p, code=d.code).get('status')}\t{os.path.basename(p)}")
    print(f"  tem: {tem}")


if __name__ == "__main__":
    main()
