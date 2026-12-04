# -*- coding: utf-8 -*-
"""
Hồ sơ Q326D141246 - Công ty TNHH Dược phẩm Nhất Nhất (27/11/2026).

1 chứng thư (mã trần): Tủ an toàn sinh học cấp 2 ESCO AC2-4E8, S/N 2016-90766, mã thiết bị TATSH-3
-> BSCHandler đầy đủ + nồng độ hạt bụi + UVC.

Nguồn (chỉ đọc):
  - Scan/Q326D141246 - BBLM.pdf (2 trang, người dùng đưa lên Z 27/11/2026): BBLM ngày 25/11/2026 9h00 - 14h30,
    PYC Q326D141246 ngày 05/11/2026; "CÔNG TY TNHH DƯỢC PHẨM NHẤT NHẤT", "Đường số 3, Cụm công nghiệp Liên Hưng,
    ấp Bình Tiền 2, Xã Đức Hòa, Tỉnh Tây Ninh"; nội dung "Đo kiểm tra các yếu tố môi trường của tủ an toàn sinh học,
    và tủ cấy vi sinh"; địa điểm "tại địa chỉ nêu tại mục 3"; quy trình "QUATEST 3 3030:2025, N2.TC.BSC.02, N2.TC.T.01";
    người thực hiện Phạm Quốc Nghĩa; bảng: "Tủ AC2-4E8 (seri 2016-90766)", "tủ BSC Esco", 01 tủ.
    Trang 2 ghi tay: tủ "ATTSH-2" và "TATSH 251-1" khách hàng đề nghị chưa thực hiện, sẽ báo sau.
  - Scan/Q326D141246 - ghi chep.pdf (3 trang): Ghi chép các thông số tủ "Esco (1)": 25/11/2026 từ 9h20; Tủ an toàn
    sinh học; ESCO CLASS II BSC; ESCO AC2-4E8; S/n 2016-90766 (chữ số thứ 6 có thể là 8); mã TATSH-3.
    Inflow DIM 0,216 m² (180 x 1200 mm) 282, 281, 282, 279, 279 m³/h -> 281 -> 0,36 m/s; downflow 8 vị trí (khung
    120 x 60 cm, cách mép 15 cm) 0,34 0,38 0,35 0,40 / 0,32 0,34 0,40 0,40 -> 0,37; độ sáng 5 vị trí 566 642 669 654 571
    -> 620 lux (nền 27,5); độ ồn nền file 200 54,5 dBA, vận hành file 201 65,4 dBA (cách 0,3 m); HEPA lọc cấp 0,0021 %,
    lọc thải 0,0009 % (nồng độ upstream 28); khói: đạt 2 vị trí; UVC 170 171 170 -> 170; hạt bụi file zero 1401, ghi 1402.
  - "1.   SCAN LOC  .pdf": phiếu ATI 2i 25/11/2026 (13:40 "Lọc cấp" 0,0009 %; 13:43 "Lọc thải" 0,0009 %; 13:45 0,0007 %;
    13:47 0,0021 %) -> ghi chép lấy lọc cấp 0,0021 %, lọc thải 0,0009 % (lần quét lớn nhất, AGENTS 8C).
  - "1.  KQ DO NONG HAT .pdf": AeroTrak 9350 "tủ Esco": mẫu 1401 (zero), 1402 1000 L 09:32 - 09:52 -> mọi cỡ hạt 0.
  - THUC HIEN/D141246 - LUU LUONG .xls: TSI 8380 S/N T83802018011 Test 007 25/11/2026 13:52 - 13:53: -282 -281 -282 -279 -279.
  - 20261125 - do sang/*.csv (Testo 440): 10:30 - 10:35 566,4 (566,5) 641,7 668,9 654,3 570,5; nền 27,5 -> khớp ghi chép.
  - do on -/Auto_0200 - NEN 54,5 dBA, Auto_0201 - TU ESCO 65,4 dBA (Auto_0197 - 0199 không dùng — không có trên phiếu).
  - Không có PYC, GCN, ảnh hiện trường; "81967 - TBKQ - 1.xlsx", "3.  TBKQ  .xlsx", "2.  BCKQ.docx" là form khách khác.
  - MST 0311089392 (người dùng cung cấp 27/11/2026; tax_helper): "CÔNG TY TNHH DƯỢC PHẨM NHẤT NHẤT", tên quốc tế
    "NHAT NHAT PHARMACEUTICAL COMPANY LIMITED", địa chỉ ĐKKD trùng BBLM, đang hoạt động -> EXACT_MATCH.

KHÔNG ĐẠT theo số liệu (mức EN 12469:2000): inflow 0,36 m/s (< 0,40); độ sáng 620 lux (< 750); độ ồn 65,4 dBA (> 65,
ồn nền 54,5 ≤ 55 -> không hiệu chỉnh). Đạt: downflow 0,37, HEPA, khói, hạt bụi 0.

Quyết định của người dùng (27/11/2026): "1. 0311089392 2. đúng rồi, dựng cả 2 3. oke 4. 90766 5. oke 6. oke; theo BBLM
  7. oke, không đạt nhớ tô đen nhé"
  - MST 0311089392 -> tên EN theo tên quốc tế MST; chứng thư VN + EN; chưa có ảnh -> bỏ mục ảnh; serial 2016-90766;
    quy trình chỉ N2.TC.BSC.02; thiết bị gồm Extech SDL470, inflow TSI 8380 theo BBLM; đánh giá EN 12469 —
    3 chỉ tiêu không đạt (inflow, độ sáng, độ ồn), giá trị không đạt in đậm (TBKQ VN/EN, BCKQ).
Suy luận của AI (còn lại):
  - Nội dung yêu cầu "Giám định tủ an toàn sinh học cấp 2" (tủ cấy vi sinh không thực hiện).
  - Địa điểm: "Công ty TNHH Dược phẩm Nhất Nhất - <địa chỉ>" (BBLM: "tại địa chỉ nêu tại mục 3").

Chạy:  python build_141246.py [--pdf]
Không đồng bộ ổ mạng Z (network_dir trống; chép Z theo AGENTS mục 0).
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

CODE = "Q326D141246"
CODE6 = "141246"
REG_DATE = "05/11/2026"
SAMPLE_DATE = "25/11/2026"
CERT_DATE = _dt.date.today().strftime("%d/%m/%Y")   # không có KQTN -> ngày dựng (AGENTS mục 2)
START, END = "09:00", "14:30"                       # BBLM
INPUT_DIR = os.path.join(WORKSPACE, "Input", CODE6)
PHOTO_DIR = os.path.join(INPUT_DIR, "Photo", "Use")
BUILD_EN = True

CLIENT = ClientInfo(
    name_vn="Công ty TNHH Dược phẩm Nhất Nhất",
    name_en="Nhat Nhat Pharmaceutical Company Limited",
    address_vn="Đường số 3, Cụm công nghiệp Liên Hưng, ấp Bình Tiền 2, xã Đức Hòa, tỉnh Tây Ninh",
    address_en="Road No. 3, Lien Hung Industrial Cluster, Binh Tien 2 hamlet, Duc Hoa commune, Tay Ninh province",
)
LOCATION_VN = "Công ty TNHH Dược phẩm Nhất Nhất - " + CLIENT.address_vn
LOCATION_EN = "Nhat Nhat Pharmaceutical Company Limited - " + CLIENT.address_en

EQUIPMENTS = [eq("tsi_8380"), eq("kanomax_6501"), eq("ati_6d_2i"), eq("smoke"), eq("testo_440"),
              eq("rion_nl53"), eq("extech_sdl470"), eq("aerotrak_9350")]

# --- Số liệu phiếu ghi chép 25/11/2026 ---
Q_READINGS = [282, 281, 282, 279, 279]       # TSI 8380 (file máy: -282 -281 -282 -279 -279 m³/h)
SASH_H, SASH_W = 180, 1200                   # mm -> 0,216 m²
DOWNFLOW = [[0.34, 0.38, 0.35, 0.40],
            [0.32, 0.34, 0.40, 0.40]]
LUX = [[566, 642, 669, 654, 571]]
NOISE_AMB, NOISE_OP = 54.5, 65.4
HEPA_SUPPLY, HEPA_EXHAUST = 0.0021, 0.0009
UVC = [170, 171, 170]
PARTICLE = [0, 0, 0, 0]                      # d ≥ 0,3 / 0,5 / 1,0 / 5,0 µm, hạt/m³ (mẫu 1402, 1000 L)

from Core.Tools.cleanroom_calc import AP_HIEU_CHINH  # noqa: F401  (đang tắt -> phiếu 1 phần)
CALS = {}


def _edoc():
    write_edoc(INPUT_DIR, CODE6, {
        "BBLM": [(os.path.join("Scan", "Q326D141246 - BBLM.pdf"), None)],
        "Ghi Chep": [(os.path.join("Scan", "Q326D141246 - ghi chep.pdf"), None),
                     ("1.   SCAN LOC  .pdf", None), ("1.  KQ DO NONG HAT .pdf", None)],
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
    df_avg, lux_avg, uvc_avg = _avg(DOWNFLOW), _avg(LUX), sum(UVC) / len(UVC)
    corr = noise_correction_value(NOISE_AMB, NOISE_OP)
    rd = {
        "start_time": START, "end_time": END,
        "file_label": "BSC", "bckq_label": "bsc",
        "cabinet": {
            "cabinet_name": "Tủ an toàn sinh học cấp 2",
            "cabinet_name_en": "Biosafety cabinet class II",
            "cap_tu": "II", "bsc_class": 2,
            "brand": "ESCO", "model": "AC2-4E8", "serial": "2016-90766", "device_id": "TATSH-3",
            "seal_item_name": "“Tủ an toàn sinh học cấp 2”",
        },
        "inflow": {"method": 1, "method_name": "DIM - TSI 8380", "q_readings": Q_READINGS,
                   "width_mm": SASH_W, "height_mm": SASH_H, "velocity": round(v_in, 2)},
        "downflow": {"readings": DOWNFLOW, "avg": round(df_avg, 2), "tolerance_pct": 20,
                     "width_mm": 1200, "depth_mm": 600},
        "lux": {"readings": LUX, "avg": lux_avg, "avg_rounded": int(round(lux_avg))},
        "noise": {"ambient": NOISE_AMB, "operating": NOISE_OP, "corrected_dba": round(NOISE_OP - corr, 1),
                  "file_ambient": "0200"},
        "hepa": {"downflow_pct": HEPA_SUPPLY, "exhaust_pct": HEPA_EXHAUST, "aerosol_conc": 28},
        "airflow_pattern": {},
        "uvc": {"readings": UVC, "avg": round(uvc_avg, 1), "avg_rounded": int(round(uvc_avg))},
        "particle": {"readings": PARTICLE, "file_zero": "1401", "file_ghi": "1402", "clean_class": "ISO 5"},
        "tasks_vn": ["Đo tốc độ dòng khí qua cửa làm việc;", "Đo tốc độ dòng khí cấp qua lọc HEPA;",
                     "Đo cường độ sáng bên trong tủ;", "Đo độ ồn của tủ khi vận hành;",
                     "Kiểm tra độ rò rỉ của các lọc HEPA;", "Kiểm tra hình thái dòng khí của tủ;",
                     "Đo cường độ tia UV dải C trong khoang làm việc;", "Đo nồng độ hạt bụi trong tủ."],
    }
    std = "EN 12469:2000; ISO 14644-1:2015"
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
        assessment={"basis_vn": "EN 12469:2000; ISO 14644-1:2015"},
        procedure_vn="QUATEST 3 3030:2025, N2.TC.BSC.02",
        procedure_en="QUATEST 3 3030:2025, N2.TC.BSC.02",
        scope_vn="Giám định tủ an toàn sinh học cấp 2",
        scope_en="Inspection of Biosafety cabinet class II",
        locations=[MonitoringLocation(name_vn="Tủ an toàn sinh học cấp 2 ESCO AC2-4E8",
                                      name_en="Biosafety cabinet class II ESCO AC2-4E8")],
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


def _bold_fail(path: str, is_en: bool = False):
    """Bìa 1 trang (EN địa chỉ dài -> compact=2) + giá trị Không đạt in đậm (AGENTS mục 3, 14);
    chưa có ảnh -> bỏ đầu mục "Hình ảnh quá trình thực hiện" trống."""
    import docx
    from Core.Builders.tag_context import shrink_cover_break
    doc = docx.Document(path)
    shrink_cover_break(doc, compact=2 if is_en else True)
    if is_en:   # handler đã thu 3pt -> 1,5pt; compact=2 chỉ bắt "60" -> đặt 1,5pt -> 0 cho bìa EN (địa chỉ EN dài)
        from docx.oxml.ns import qn
        for tr in doc.tables[0]._tbl.findall(qn("w:tr"))[:-2]:
            for sp in tr.iter(qn("w:spacing")):
                for k in ("w:before", "w:after"):
                    if sp.get(qn(k)) == "30":
                        sp.set(qn(k), "0")
    if not _photos():
        for p in list(doc.paragraphs):
            if p.text.strip().startswith(("10.4. Hình ảnh", "10.4. Photos")):
                p._p.getparent().remove(p._p)
    for t in doc.tables:
        for r in t.rows:
            cells = r.cells
            if len(cells) >= 5 and cells[-1].text.strip() in ("Không đạt", "Fail"):
                for p in cells[2].paragraphs:
                    for run in p.runs:
                        run.bold = True
    doc.save(path)


FAIL_VALUES = ["0,36 m/s", "620 lux", "65,4 dBA"]   # giá trị Không đạt -> in đậm ở BCKQ (người dùng 27/11/2026)


def _bold_bckq_fails(path: str):
    """BCKQ: in đậm giá trị Không đạt trong dòng "+ Chỉ tiêu không phù hợp" (AGENTS mục 3)."""
    import copy
    import docx
    doc = docx.Document(path)
    n = 0
    for p in doc.paragraphs:
        if "không phù hợp" not in p.text:
            continue
        for val in FAIL_VALUES:
            for r in list(p.runs):
                if val in r.text and not r.bold:
                    before, after = r.text.split(val, 1)
                    r.text = before
                    mid = copy.deepcopy(r._r); r._r.addnext(mid)
                    tail = copy.deepcopy(r._r); mid.addnext(tail)
                    from docx.text.run import Run
                    m, t = Run(mid, p), Run(tail, p)
                    m.text, t.text = val, after
                    m.bold = True
                    n += 1
                    break
    doc.save(path)
    print(f"[{CODE6}] BCKQ in đậm {n} giá trị không đạt")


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
    vn = h.build_tbkq(is_en=False); _bold_fail(vn, False); docs.append(vn)
    if BUILD_EN:
        en = h.build_tbkq(is_en=True); _bold_fail(en, True); docs.append(en)
    tem = h.build_tem_tu()
    xlsx = build_excel(d)
    bckq = BCKQBuilder(d).build()
    _bold_bckq_fails(bckq)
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
