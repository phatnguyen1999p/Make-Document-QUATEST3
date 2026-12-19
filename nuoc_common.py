# -*- coding: utf-8 -*-
"""
Bộ dựng chung hồ sơ nước NHIỀU MẪU (nước thải, nước dưới đất, nước uống / sinh hoạt) — mỗi mẫu một chứng thư /n,
BCKQ gộp 1 file (AGENTS mục 8C "Nước thải / …", "Nước uống / NSH"). Khuôn bìa / phụ lục / Ghi chú lấy từ
`build_nuoc_mau.py` (hồ sơ ảo người dùng đã xem 16/11/2026); số liệu phòng thí nghiệm đọc thẳng từ phiếu KQTN PDF
(`Core/Tools/kqtn_reader.py`) — tên chỉ tiêu, phương pháp, kết quả, giới hạn phát hiện ghi theo phiếu KQTN.

Hồ sơ mới (từ 02/12/2026): CONFIG ghi trong `HoSo/<6 số>.yaml` (khóa ``cau_hinh``, ``bo_dung: nuoc``), chạy
``python lam.py <6 số>`` — không viết `build_<6 số>.py` (AGENTS mục 10). Mẫu: `HoSo/135228.yaml`.

Quy tắc áp:
  - KQTN ``KPH`` -> ``< <giới hạn phát hiện>``; ``< x (LOQ)`` -> ``< x`` + ghi chú "Giới hạn định lượng của phương pháp
    thử." (AGENTS mục 13, 8C).
  - Nhóm chất (PCBs, thuốc BVTV): 1 STT, cấu tử ``+ …`` trong cùng ô (form nước thải).
  - Nước không theo QCVN …/BYT: Ghi chú dòng đầu ``● Các thông số được chứng nhận VIMCERTS 078.``; ``mg/L``; chữ
    "thông số"; không có mức -> bảng 5 cột, Căn cứ ``-``, không Đánh giá (AGENTS mục 3, 8C).
  - Chưa có KQTN -> ô kết quả ``………`` tô vàng, ngày ban hành ``………`` (AGENTS mục 2, 13).
"""
import os
import re
import sys
import copy
import glob
import datetime

sys.stdout.reconfigure(encoding="utf-8")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
if WORKSPACE not in sys.path:
    sys.path.insert(0, WORKSPACE)
os.environ["QUATEST3_NETWORK_ROOT"] = r"C:\__khong_dong_bo_Z__"     # không đồng bộ Z từ code (AGENTS mục 0, E21)

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.enum.text import WD_COLOR_INDEX

import build_nuoc_mau as M
from build_nuoc_mau import (Body, cell_text, note_table, fix_cover, appendix_protos, make_head, _keep, _keep_rows,
                            merge_text_runs, evaluate, en_num)
from Core.Models import Dossier, ClientInfo, PersonnelInfo
from Core.Builders.bckq_builder import BCKQBuilder
from Core.Builders.handlers.cleanroom import CleanroomHandler
from Core.Builders.tag_context import (PLACEHOLDER, merge_same_vertical, style_note_tables, appendix_total_field,
                                       cover_context, render, open_tag_template, find_tagged_tables,
                                       justify_body_text)
from Core.Styling.elements import add_document_ending_line, strip_all_highlights
from Core.Styling.tables import set_table_autofit_window, insert_image_to_cell, add_cant_split
from Core.Styling.fail_style import mark_fail, bold_marked   # giá trị không phù hợp in đậm (AGENTS mục 3)
from Core.Tools.equipment_names import eq
from Core.Tools.kqtn_reader import read_kqtn, read_kqtn_all
from Core.Tools.qa_check import check_single_docx

FIELD = "Đo tại hiện trường"
PHOTO_MAX_CM = 8.0    # ảnh hiện trường rộng tối đa 8 cm, kể cả 1 ảnh (AGENTS mục 3; người dùng 01/12/2026, 139329)
TODAY = datetime.date.today().strftime("%d/%m/%Y")

# Tên gọn cho cột "Chỉ tiêu thử nghiệm" (bảng 9.1) — khóa: chuỗi con trong tên chỉ tiêu KQTN (chữ thường)
SHORT = [
    ("permanganat", "chỉ số permanganat"),         # trước "mangan" ("permanganat" chứa "mangan" -> Mn sai, 21/11/2026)
    ("clo dư tự do", "clo dư tự do"), ("độ mặn", "độ mặn"), ("độ đục", "độ đục"), ("nitrat", "nitrat"), ("nitrit", "nitrit"),
    ("phosphat", "phosphat"), ("động thực vật", "dầu mỡ động thực vật"),
    ("cadimi", "Cd"), ("crom (vi)", "Cr⁶⁺"), ("crom (iii)", "Cr³⁺"),
    ("nhiệt độ", "nhiệt độ"), ("ph", "pH"), ("độ màu", "độ màu"), ("màu sắc", "độ màu"), ("bod", "BOD₅"), ("cod", "COD"),
    ("tss", "TSS"), ("chất rắn lơ lửng", "TSS"), ("asen", "As"), ("thủy ngân", "Hg"), ("chì", "Pb"), ("cadmi", "Cd"),
    ("xyanua", "CN⁻"), ("crom vi", "Cr⁶⁺"), ("crom iii", "Cr³⁺"), ("đồng", "Cu"), ("kẽm", "Zn"), ("niken", "Ni"),
    ("mangan", "Mn"), ("sắt", "Fe"), ("phenol", "tổng phenol"), ("dầu mỡ khoáng", "dầu mỡ khoáng"),
    ("sunfua", "S²⁻"), ("florua", "F⁻"), ("clorua", "Cl⁻"), ("amoni", "amoni"), ("nitơ", "tổng nitơ"),
    ("phospho", "tổng phốt pho"), ("photpho", "tổng phốt pho"), ("clo dư", "clo dư"), ("coliform", "Coliform"),
    ("polychlorinated", "PCBs"), ("chlor hữu cơ", "hóa chất BVTV clo hữu cơ"),
    ("phospho hữu cơ", "hóa chất BVTV phốt pho hữu cơ"), ("alpha", "tổng hoạt độ phóng xạ α"),
    ("beta", "tổng hoạt độ phóng xạ β"), ("tds", "TDS"), ("tổng chất rắn hòa tan", "TDS"),
]


def en_name(name, names_en):
    """Tên EN của một hàng: tra cả chuỗi; dòng nhóm nhiều dòng ('Dư lượng PCBs\n+ PCB 101…') tra từng dòng — dòng đầu
    theo tên nhóm, dòng '+ cấu tử' theo tên cấu tử (145330, 19/12/2026: bản EN còn tên nhóm tiếng Việt)."""
    if name in names_en or "\n" not in name:
        return names_en.get(name, name)
    out = []
    for line in name.split("\n"):
        if line.startswith("+ "):
            out.append("+ " + names_en.get(line[2:], names_en.get("Hàm lượng " + line[2:], line[2:])))
        else:
            out.append(names_en.get(line, line))
    return "\n".join(out)


def short_name(name):
    low = name.lower()
    for key in ("phospho hữu cơ", "chlor hữu cơ", "polychlorinated"):
        if key in low:
            return dict(SHORT)[key]
    if re.fullmatch(r"\s*(độ\s+)?ph\s*", low):       # KQTN ghi "Độ pH", khung ghi "pH" (145103, 23/11/2026)
        return "pH"
    if "permanganat" in low:                        # "permanganate" chứa "mangan" -> từng bị gọn thành "Mn" (139329)
        return name[:1].lower() + name[1:]
    for k, v in SHORT:
        if k == "ph":
            continue
        if k in low:
            return v
    return re.sub(r"^Hàm lượng\s+", "", name)


def unit_fmt(u):
    u = (u or "").strip()
    if u.lower() in ("mg/l",):
        return "mg/L"
    if u.replace(" ", "").upper().startswith("MPN/100"):
        return "MPN/ 100 mL"
    m = re.match(r"^CFU/\s*(\d+)\s*ml$", u.replace(" ", ""), re.I)
    if m:                                           # CFU/250mL -> CFU/ 250 mL (như khung người dùng)
        return f"CFU/ {m.group(1)} mL"
    u = re.sub(r"/l$", "/L", u)
    return u or "-"


# ---------------------------------------------------------------------------
# KQTN -> hàng bảng kết quả
# ---------------------------------------------------------------------------
KPH_LOD = False   # cfg["kph_lod"]: KPH -> giới hạn phát hiện, không "<" (AGENTS mục 13, 19/11/2026); đặt trong run()


def _kv(r):
    if KPH_LOD:
        v, loq, _ = r.ket_qua()
        return v, loq
    return r.value()


def kqtn_rows(kq):
    """Trả list dict(name, unit, method, result, loq, vim) — nhóm chất gộp 1 hàng, cấu tử '+ …'."""
    rows, i, src = [], 0, kq["rows"]
    while i < len(src):
        r = src[i]
        if r.level == 0 and r.result.strip() == "-" and i + 1 < len(src) and src[i + 1].level >= 1:
            names, res, loq, vim = [r.name], [""], False, bool(r.marks)
            j = i + 1
            while j < len(src) and src[j].level >= 1:
                c = src[j]
                if c.result.strip() != "-":
                    v, lq = _kv(c)
                    names.append("+ " + re.sub(r"^Hàm lượng\s+", "", c.name))
                    res.append(re.sub(r"^<\s*(?=\d)", "<\u00a0", v))   # "< 0,00005" không gãy dòng (145330, 19/12/2026)
                    loq = loq or lq
                j += 1
            rows.append(dict(name="\n".join(names), unit=unit_fmt(r.unit), method=r.method,
                             result="\n".join(res), loq=loq, vim=vim, group=True))
            i = j
            continue
        v, lq = _kv(r)
        v = re.sub(r"\s*⁽[ᵃ-ᶻa-z]⁾$", "", v)         # '<1⁽ᶜ⁾' (KQTN: '< 1 CFU' = không phát hiện) -> '< 1'
        v = re.sub(r"^<\s*(?=\d)", "< ", v)
        if v.strip().lower() == "error":            # phiếu KQTN in "Error" (chưa có số) -> chờ, tô vàng (143325, 11/12/2026)
            v = PLACEHOLDER
        rows.append(dict(name=r.name, unit=unit_fmt(r.unit), method=r.method, result=v, loq=lq, vim=bool(r.marks),
                         group=False))
        i += 1
    return rows


def field_rows(sample):
    """Hàng đo / cảm quan tại hiện trường của TBKQ (theo thứ tự ``field_tbkq``) khi đã có KQTN."""
    out = []
    for key in sample.get("field_tbkq", ()):
        out.append(dict(name=FIELD_NAMES.get(key, key), unit=FIELD_UNITS.get(key, "-"),
                        method="Cảm quan" if key == "Mùi" else FIELD, result=sample["field"][key], loq=False,
                        vim=True, group=False))
    return out


def clo(v):
    """Clo dư đo nhanh Hach DR900 / DR300 đọc dưới 0,1 mg/L -> '< 0,1' (AGENTS mục 8C, nước uống / NSH điểm 5)."""
    try:
        return "< 0,1" if float(v.replace(",", ".")) < 0.1 else v
    except ValueError:
        return v


NEN_MAU = ("nen_mau", "nền mẫu", "ảnh hưởng nền mẫu", "Không xác định")
NEN_MAU_NOTE = ("Clo dư không trả kết quả do ảnh hưởng của nền mẫu (mẫu đục/ có màu).",
                "Residual chlorine result is not reported due to sample matrix interference (turbid/ coloured sample).")


def clo_nen_mau(cfg):
    """Clo dư / tổng clo nước thải bị ảnh hưởng nền mẫu (BBLM ghi nước đục / có màu) -> ô kết quả '-' + ghi chú.

    Khai trong HoSo: ``field: {Clo dư: nen_mau}`` (nhận cả 'nền mẫu', 'Không xác định'). GĐV Nguyễn Xuân Nam
    14/12/2026 (AGENTS mục 8C nước thải): nước đục / có màu không trả kết quả clo; nước trong, không màu ghi bình thường."""
    for s in cfg.get("samples", []):
        for d in [s] + list(s.get("members") or []):
            f = d.get("field") or {}
            for k, v in list(f.items()):
                if k.lower().startswith(("clo", "tổng clo")) and isinstance(v, str) \
                        and v.strip().lower() in [x.lower() for x in NEN_MAU]:
                    f[k] = "-"
                    s["nen_mau_clo"] = True


def pyc_index(path):
    """{đuôi tên mẫu PYC (N1, NT, M3…): [(tên, phương pháp)]} + dict PYC (ngày dự kiến trả…)."""
    from Core.Tools.pyc_reader import read_pyc
    p = read_pyc(path)
    return {re.split(r"\s*-\s*", s["ten"])[-1].replace(" ", ""): s["params"] for s in p["samples"]}, p


def placeholder_rows(sample):
    """Chưa có KQTN: hàng theo danh sách chỉ tiêu (CONFIG ``params`` hoặc đọc từ khung làm tay ``draft``), kết quả
    phòng thí nghiệm '………'; hàng đo / cảm quan tại hiện trường lấy số BBLM khai trong ``field``."""
    params = sample.get("params") or params_from_draft(sample["draft"])
    out = []
    for n, u, m in params:
        if m.startswith(("Đo tại hiện trường", "Cảm quan")):
            val = sample.get("field", {}).get(_field_key(n), PLACEHOLDER)
            out.append(dict(name=n, unit=unit_fmt(u), method=m, result=val, loq=False, vim=True, group=False))
        else:
            grp = "\n" in n
            res = "\n".join([""] + [PLACEHOLDER] * n.count("\n")) if grp else PLACEHOLDER
            # chưa KQTN: phương pháp để trống cùng kết quả, thay theo phiếu KQTN khi về (người dùng chốt 17/11/2026,
            # hồ sơ 131873 — AGENTS mục 13)
            out.append(dict(name=n, unit=unit_fmt(u), method=PLACEHOLDER, result=res, loq=False, vim=True, group=grp))
    return out


def _field_key(name):
    low = name.lower()
    for k in ("Nhiệt độ", "pH", "Clo dư tự do", "Clo dư", "Mùi", "TDS", "DO", "Oxy hòa tan"):
        if k.lower() in low:
            return k
    return name


def params_from_draft(path, with_limit=False):
    """Đọc bảng kết quả (STT | tên | đơn vị | phương pháp | kết quả …) của khung TBKQ làm tay -> [(tên, đơn vị,
    phương pháp)]; ô phương pháp gộp dọc (trống) lấy theo hàng trên; sửa lỗi gõ của khung (SWEWW, BOD5…)."""
    d = Document(path)
    for t in d.tables:
        head = [c.text.strip().lower() for c in t.rows[0].cells]
        if not head or head[0] != "stt" or "phương pháp" not in " ".join(head):
            continue
        out, last_m, last_field = [], "", False
        for r in t.rows[1:]:
            cells = [c.text.strip() for c in r.cells]
            if not cells[0].isdigit():
                continue
            name = re.sub(r"[ \t]*\n[ \t]*", "\n", cells[1]).strip()
            if "\n" in name and not name.split("\n")[1].startswith("+"):
                name = " ".join(name.split("\n"))
            for a, b in (("BOD5", "BOD₅"), ("O2", "O₂"), ("NH4+", "NH₄⁺"), ("NH3", "NH₃"), ("CN-", "CN⁻"),
                         ("S2-", "S²⁻"), ("F-)", "F⁻)"), ("Cl-)", "Cl⁻)"), ("PCB-", "PCB ")):
                name = name.replace(a, b)
            m = " ".join(cells[3].split())
            if not m:
                m = last_m
            last_m = m
            for a, b in (("SWEWW", "SMEWW"), ("4500-S2- ", "4500-S²⁻ "), ("4500-S2 ", "4500-S²⁻ "), ("3500-Cr. B", "3500-Cr B")):
                m = m.replace(a, b)
            unit = " ".join(cells[2].split())
            if with_limit:
                lim = cells[5] if len(cells) > 5 else "-"
                out.append((name, unit, m, " ".join(lim.split()).replace(" - ", " – ")))
            else:
                out.append((name, unit, m))
        return out
    return []


FIELD_UNITS = {"Nhiệt độ": "°C", "pH": "-", "Clo dư": "mg/L", "Clo dư tự do": "mg/L", "TDS": "mg/L",
               "DO": "mg/L", "Mùi": "-"}
FIELD_NAMES = {"DO": "Oxy hòa tan (DO)"}
# Gói chỉ tiêu trên PYC -> chỉ tiêu con (tạm, KQTN về thì ghi theo KQTN)
PKG = {
    "QCVN 40:2025/BTNMT - Vi sinh": [("Coliforms", "MPN/100mL", "SMEWW 9221B:2023")],
    "QCVN 01-1:2024/BYT Nhóm A - Vi sinh": [("Coliforms", "CFU/ 100 mL", "ISO 9308-1:2014/Amd 1:2016"),     # 151462
                                            ("Escherichia coli", "CFU/ 100 mL", "ISO 9308-1:2014/Amd 1:2016")],
    "Hoạt độ phóng xạ": [("Tổng hoạt độ phóng xạ α", "Bq/L", PLACEHOLDER),
                         ("Tổng hoạt độ phóng xạ β", "Bq/L", PLACEHOLDER)],
}


def unit_guess(name):
    """Đơn vị tạm cho chỉ tiêu PYC (PYC không ghi đơn vị) — khi KQTN về thì ghi theo KQTN."""
    low = name.lower()
    if "coli" in low:
        return "MPN/100mL"
    if "độ màu" in low or "ðộ màu" in low:
        return "Pt-Co"
    if "độ đục" in low or "ðộ đục" in low:
        return "NTU"
    if "phóng xạ" in low:
        return "Bq/L"
    if "pcb" in low or "bảo vệ thực vật" in low or "voc" in low:
        return "µg/L"
    return "mg/L"


def pyc_params(pyc_list, field=(), packages=None):
    """[(tên, phương pháp)] của PYC -> [(tên, đơn vị, phương pháp)] cho khung chứng thư chưa có KQTN.
    ``field``: chỉ tiêu đo hiện trường (thứ tự TBKQ) đặt đầu bảng; ``packages``: {chuỗi con tên gói PYC: [(tên, đơn vị,
    phương pháp), …]} — gói (vd "… Vi sinh", "Hoạt độ phóng xạ") bung thành các chỉ tiêu con."""
    out = [(FIELD_NAMES.get(k, k), FIELD_UNITS.get(k, "-"), "Cảm quan" if k == "Mùi" else FIELD) for k in field]
    packages = PKG if packages is None else packages
    for name, meth in pyc_list:
        name = name.replace("Ð", "Đ")
        pk = next((v for k, v in (packages or {}).items() if k.lower() in name.lower()), None)
        if pk is not None:
            out += pk
            continue
        out.append((name, unit_guess(name), meth))
    return out


def pyc_sample(code6, key, pyc, time, vi_tri, field=None, tbkq=("pH",), equip=("mettler_s2",), photo=None, **kw):
    """Một mẫu khung (chưa KQTN) với chỉ tiêu theo PYC thử nghiệm (``pyc`` = dict của ``pyc_index``); hàng đo hiện
    trường ``tbkq`` (chỉ những đại lượng có số trong ``field``) đặt đầu bảng; không đo hiện trường -> không thiết bị."""
    field = dict(field or {})
    tb = [k for k in tbkq if k in field]
    return dict(dict(ky_hieu=f"{code6}-{key}", kqtn_key=key, time=time, vi_tri=vi_tri, field=field, field_tbkq=tb,
                     params=pyc_params(pyc[key], field=tb), equip=list(equip) if field else [], photo=photo), **kw)


NSH_STD ="QCVN 01-1:2024/BYT - Quy chuẩn kỹ thuật quốc gia về chất lượng nước sạch sử dụng cho mục đích sinh hoạt"
NSH_DRAFT = os.path.join(WORKSPACE, "Input", "134486", "3. TBKQ - 1 - Q326D134486.docx")


def nsh_base(draft=None):
    """Khung mẫu nước sinh hoạt (10 thông số nhóm A, QCVN 01-1:2024/BYT) — danh sách thông số, phương pháp, mức lấy
    theo khung TBKQ nước sinh hoạt người dùng đã làm (mặc định 134486/1)."""
    draft = draft or NSH_DRAFT
    return dict(kind="nsh", scope_vn="Lấy mẫu và giám định chất lượng nước sinh hoạt", standard_vn=NSH_STD,
                chi_tieu="10 thông số nhóm A nêu tại QCVN 01-1:2024/BYT",
                params=params_from_draft(draft), limits=limits_from_draft(draft),
                field_tbkq=["pH", "Clo dư tự do", "Mùi"],
                limit_head="Ngưỡng giới hạn cho phép ^(1)",
                limit_note="Ngưỡng giới hạn tối đa cho phép quy định tại QCVN 01-1:2024/BYT.",
                intro="So sánh kết quả thử nghiệm các thông số của mẫu nước nêu trên so với mức quy định tương ứng tại "
                      "QCVN 01-1:2024/BYT:")


def limits_from_draft(path):
    """{tên thông số: mức} từ cột thứ 6 của bảng kết quả khung TBKQ (chứng thư cũ cùng khách) — suy luận, cần hỏi."""
    return {n: lim for n, _u, _m, lim in params_from_draft(path, with_limit=True)}


# ---------------------------------------------------------------------------
# Dossier
# ---------------------------------------------------------------------------
def _gdv_override(name):
    """cfg["gdv"] = "Toàn" -> chữ ký GĐV theo bảng gdv_signer của người đó (không đổi Người thực hiện)."""
    if not name:
        return {}
    from Core.Models.dossier import gdv_signer
    vn, en = gdv_signer(name)
    nl = chr(10) * 4
    return {"sign_gdv_vn": f"GIÁM ĐỊNH VIÊN{nl}{vn}", "sign_gdv_en": f"INSPECTOR{nl}{en}"}


def make_dossier(cfg, sample=None, sub_no=None, multi=True):
    sd = (sample or {}).get("date")                 # mẫu lấy ở một ngày riêng (hồ sơ nhiều đợt, vd 138952)
    d0 = sd or cfg["dates"][0]
    dates = [sd] if sd else cfg["dates"]
    loc =(sample or {}).get("site_vn") or (cfg.get("site_bckq") if sample is None else None) or cfg["site_vn"]
    equip = (sample or {}).get("equip", cfg["equip"]) if sample else cfg["equip"]
    return Dossier(
        code=f"Q326D{cfg['code6']}", sample_date=d0,   # cert_date riêng của mẫu chỉ dùng khi keep_cert_date
        cert_date=(sample or {}).get("cert_date") or cfg.get("cert_date") or PLACEHOLDER,
        keep_cert_date=bool((sample or {}).get("keep_cert_date") or cfg.get("keep_cert_date")),
        header_ngay=bool((sample or {}).get("header_ngay") or cfg.get("header_ngay")),   # luồng form cũ (02/12/2026)
        reg_date=cfg["reg_date"], inspection_dates=dates if len(dates) > 1 else [],
        sample_time_vn=cfg["time_bckq"] if sample is None else f"Ngày {d0}", sample_time_en=f"From {d0}",
        sub_no=sub_no, is_multi_cert=multi, dossier_type="cleanroom",
        scope_vn=(sample or {}).get("scope_vn") or cfg["scope_vn"],
        scope_en=(sample or {}).get("scope_en") or cfg.get("scope_en") or (sample or {}).get("scope_vn") or cfg["scope_vn"],
        location_desc_vn=loc, location_desc_en=(sample or {}).get("site_en") or cfg.get("site_en") or loc,
        procedure_vn=(sample or {}).get("procedure") or cfg["procedure"],
        procedure_en=(sample or {}).get("procedure") or cfg["procedure"],
        standards_vn=(sample or {}).get("standard_vn") or "-", standards_en=(sample or {}).get("standard_en") or (sample or {}).get("standard_vn") or "-",
        client=ClientInfo(name_vn=cfg["client_vn"], name_en=cfg.get("client_en", cfg["client_vn"]),
                          address_vn=cfg["address_vn"], address_en=cfg.get("address_en", cfg["address_vn"])),
        personnel=PersonnelInfo(executor=cfg["executor"], reporter=cfg.get("reporter", ""),
                                **_gdv_override(cfg.get("gdv"))),   # GĐV người dùng chốt riêng (146198, 07/12/2026)
        equipments=[eq(k) for k in equip], locations=[], photos=[], results_data={},
        input_dir=os.path.join(WORKSPACE, "Input", cfg["code6"]), output_dir="", network_dir="",
    )


def _set_hl(r_el):
    from docx.oxml import OxmlElement
    rpr = r_el.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r_el.insert(0, rpr)
    if rpr.find(qn("w:highlight")) is None:
        h = OxmlElement("w:highlight")
        h.set(qn("w:val"), "yellow")
        rpr.append(h)


def highlight_text(doc, needles, headers=False):
    """Tô vàng các run chứa (một phần) chuỗi cần người dùng soát lại — CONFIG ``highlight`` (người dùng yêu cầu
    16/11/2026: chỗ AI theo nguồn chưa chốt thì tô vàng để soát). ``headers``: xét cả header các section."""
    needles = [n for n in needles if n]
    if not needles:
        return
    roots = [doc.element.body]
    if headers:
        for sec in doc.sections:
            for part in (sec.header, sec.first_page_header, sec.even_page_header):
                if part is not None and not part.is_linked_to_previous:
                    roots.append(part._element)
    for p_el in (p for root in roots for p in root.iter(qn("w:p"))):
        runs = [r for r in p_el.iter(qn("w:r"))]
        texts = ["".join(x.text or "" for x in r.iter(qn("w:t"))) for r in runs]
        full = "".join(texts)
        if any(nd in full for nd in needles):       # run nhiều phần (t, br, t…) -> tách mỗi phần một run để tô đúng chỗ
            for r in runs:
                kids = [c for c in r if c.tag != qn("w:rPr")]
                if len(kids) > 1:
                    rpr = r.find(qn("w:rPr"))
                    for c in kids:
                        nr = copy.deepcopy(rpr) if rpr is not None else None
                        r_new = copy.deepcopy(r)
                        for x in list(r_new):
                            r_new.remove(x)
                        if nr is not None:
                            r_new.append(nr)
                        r_new.append(copy.deepcopy(c))
                        r.addprevious(r_new)
                    r.getparent().remove(r)
            runs = [r for r in p_el.iter(qn("w:r"))]
            texts = ["".join(x.text or "" for x in r.iter(qn("w:t"))) for r in runs]
        for nd in needles:
            start = 0
            while True:
                k = full.find(nd, start)
                if k < 0:
                    break
                pos = 0
                for r, t in zip(runs, texts):
                    if t and pos < k + len(nd) and pos + len(t) > k:
                        a, b_ = max(k - pos, 0), min(k + len(nd) - pos, len(t))
                        ts_ = r.findall(qn("w:t"))
                        if (a > 0 or b_ < len(t)) and len(ts_) == 1:   # chỉ tô phần khớp: tách run (121198)
                            parts = [(t[:a], False), (t[a:b_], True), (t[b_:], False)]
                            for txt_, hl_ in parts:
                                if not txt_:
                                    continue
                                nr = copy.deepcopy(r)
                                for x in nr.findall(qn("w:t"))[1:]:
                                    nr.remove(x)
                                tt = nr.find(qn("w:t"))
                                tt.text = txt_
                                tt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                                if hl_:
                                    _set_hl(nr)
                                r.addprevious(nr)
                            r.getparent().remove(r)
                        else:
                            _set_hl(r)
                    pos += len(t)
                start = k + len(nd)
                runs = [r for r in p_el.iter(qn("w:r"))]
                texts = ["".join(x.text or "" for x in r.iter(qn("w:t"))) for r in runs]


def _keep_proc_placeholder(doc, procedure):
    """Quy trình còn để trống ('………', người dùng chọn 16/11/2026) — bộ chuẩn hóa quy trình của Core bỏ mất '………'
    -> ghi lại vào ô Quy trình của Table 0 (sau đó _highlight_ph tô vàng)."""
    if PLACEHOLDER not in (procedure or ""):
        return
    for row in doc.tables[0].rows:
        cells = row.cells
        if cells[0].text.strip().startswith("Quy trình") and PLACEHOLDER not in cells[-1].text:
            p = cells[-1].paragraphs[-1]
            rpr = p.runs[0]._r.find(qn("w:rPr")) if p.runs else None
            r = p.add_run(", " + PLACEHOLDER if p.text.strip() else PLACEHOLDER)
            if rpr is not None:                     # cùng font / cỡ chữ với phần trước
                r._r.insert(0, copy.deepcopy(rpr))


def _highlight_ph(doc):
    """Tô vàng mọi run còn '………' (AGENTS mục 13: thiếu dữ liệu)."""
    for r_el in doc.element.body.iter(qn("w:r")):
        t = "".join(x.text or "" for x in r_el.iter(qn("w:t")))
        if PLACEHOLDER in t:
            rpr = r_el.find(qn("w:rPr"))
            if rpr is None:
                from docx.oxml import OxmlElement
                rpr = OxmlElement("w:rPr")
                r_el.insert(0, rpr)
            if rpr.find(qn("w:highlight")) is None:
                from docx.oxml import OxmlElement
                h = OxmlElement("w:highlight")
                h.set(qn("w:val"), "yellow")
                rpr.append(h)


def keep_merged_groups(doc, max_rows=10):
    """Ô gộp dọc (phương pháp, mức "Không phát hiện" của nhóm vi sinh) không bị ngắt trang: Word chỉ in chữ ở trang
    đầu, các dòng sang trang sau trông như thiếu mức (145046, 25/11/2026). Dòng nào có dòng kế tiếp là phần nối của ô
    gộp -> keepNext + cantSplit; nhóm dài hơn max_rows dòng thì để Word ngắt như thường."""
    from docx.oxml import OxmlElement
    for t in doc.tables:
        trs = t._tbl.findall(qn("w:tr"))
        cont = [any(vm.get(qn("w:val")) in (None, "continue") for vm in tr.iter(qn("w:vMerge"))) for tr in trs]
        i = 0
        while i < len(trs):
            j = i
            while j + 1 < len(trs) and cont[j + 1]:
                j += 1
            if 0 < j - i < max_rows:
                for tr in trs[i:j]:
                    for p in tr.iter(qn("w:p")):
                        ppr = p.find(qn("w:pPr"))
                        if ppr is None:
                            ppr = OxmlElement("w:pPr"); p.insert(0, ppr)
                        if ppr.find(qn("w:keepNext")) is None:
                            ppr.insert(0, OxmlElement("w:keepNext"))
                for tr in trs[i:j + 1]:
                    trpr = tr.find(qn("w:trPr"))
                    if trpr is None:
                        trpr = OxmlElement("w:trPr"); tr.insert(0, trpr)
                    if trpr.find(qn("w:cantSplit")) is None:
                        trpr.append(OxmlElement("w:cantSplit"))
            i = j + 1


def split_merge_at(tbl, k):
    """Tách mọi ô gộp dọc đi qua ranh giới trước hàng ``k`` (chỉ số trong ``w:tr``, tính cả hàng tiêu đề): hàng ``k``
    thành ô đầu nhóm mới, chép lại chữ của ô đầu nhóm cũ. Dùng khi bảng nằm tiếp nối ảnh (``table_follow``) mà ô mức
    "Không phát hiện" gộp hết bảng: ``keep_merged_groups`` giữ trọn nhóm -> cả bảng nhảy trang, để trống trang trước
    (139329 NU, 05/12/2026, [Page Blank]). Tách ở 2 hàng cuối thì bảng ngắt được trước đuôi, trang nào cũng có chữ mức."""
    trs = tbl.findall(qn("w:tr"))
    if not 1 < k < len(trs):
        return

    def grid(tr):
        out, g = {}, 0
        for tc in tr.findall(qn("w:tc")):
            out[g] = tc
            sp = tc.find(qn("w:tcPr") + "/" + qn("w:gridSpan"))
            g += int(sp.get(qn("w:val"))) if sp is not None else 1
        return out

    for g, tc in grid(trs[k]).items():
        vm = tc.find(qn("w:tcPr") + "/" + qn("w:vMerge"))
        if vm is None or vm.get(qn("w:val")) not in (None, "continue"):
            continue
        src = None
        for tr in reversed(trs[:k]):
            c = grid(tr).get(g)
            v = c.find(qn("w:tcPr") + "/" + qn("w:vMerge")) if c is not None else None
            if v is None:
                break
            if v.get(qn("w:val")) == "restart":
                src = c
                break
        if src is None:
            continue
        vm.set(qn("w:val"), "restart")
        for p in tc.findall(qn("w:p")):
            tc.remove(p)
        for p in src.findall(qn("w:p")):
            tc.append(copy.deepcopy(p))


# ---------------------------------------------------------------------------
# TBKQ một mẫu
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Template TAG TBKQ nước (Core/Templates/TBKQ - viet|en - nuoc.docx, người dùng yêu cầu 19/12/2026): bìa + khung
# "Nội dung thực hiện" (bảng vị trí, niêm phong, ảnh). "Kết quả giám định" vẫn dựng bằng code (_tbkq_results).
# Dựng lại template: python -m Core.Tools.build_tag_templates --only nuoc
# Đường cũ (dựng TBKQ phòng sạch rồi xóa phụ lục, khung vẽ bằng code) giữ cho mẫu khách gửi (gui_mau), mẫu cùng vị trí
# khác giờ (member_times), hoặc khi khai `tbkq_template: false` (cấu hình / mẫu).
# ---------------------------------------------------------------------------
WATER_TPL = os.path.join(WORKSPACE, "Core", "Templates", "TBKQ - {} - nuoc.docx")
BUN_TPL = os.path.join(WORKSPACE, "Core", "Templates", "TBKQ - {} - bun thai.docx")
_MARK = {"seal": "§§ANH_NIEM_PHONG§§", "photo": "§§ANH_VI_TRI§§", "kq": "§§KET_QUA§§"}


def _is_bun(sample):
    """Mẫu bùn thải / chất thải dựng theo template 3 bảng QCVN 07 (khai ``bun_thai: true`` hoặc dict, 19/12/2026)."""
    return bool(sample.get("bun_thai"))


def _use_water_template(cfg, sample):
    if not sample.get("tbkq_template", cfg.get("tbkq_template", True)):
        return False
    if sample.get("gui_mau") or (sample.get("members") and sample.get("member_times")):
        return False
    tpl = BUN_TPL if _is_bun(sample) else WATER_TPL
    return os.path.isfile(tpl.format("viet")) and os.path.isfile(tpl.format("en"))


# ---------------------------------------------------------------------------
# Bùn thải / chất thải (QCVN 07:2025/BNNMT — AGENTS mục 8C): 9.2.1 tính chất nguy hại (pH), 9.2.2 nồng độ ngâm chiết
# (mg/L), 9.2.3 hàm lượng tuyệt đối (ppm). Hàng kết quả chia theo tên / đơn vị: pH -> 9.2.1; mg/L -> 9.2.2; còn lại
# -> 9.2.3. Ngưỡng theo ``limits`` (lim_of); pH mặc định "pH ≥ 12,5 hoặc pH ≤ 2,0". Khai trong mẫu:
#   bun_thai: true | {qc: <quy chuẩn>, do_am: "86,6" (quy đổi hàm lượng tuyệt đối về mẫu rắn khô), nguong_ph: …}
# ---------------------------------------------------------------------------
BUN_QC = "QCVN 07:2025/BNNMT"
BUN_PH_LIMIT = "pH ≥ 12,5 hoặc\npH ≤ 2,0"


def _bun_en(thr):
    return (thr or "").replace("Không quy định", "Not regulated").replace("hoặc", "or")


def _bun_split(rows):
    tc, nc, td = [], [], []
    for r in rows:
        if re.search(r"\bpH\b", r["name"]):
            tc.append(r)
        elif (r.get("unit") or "").replace(" ", "").lower() == "mg/l":
            nc.append(r)
        else:
            td.append(r)
    return tc, nc, td


def _bun_over(res, thr):
    """Kết quả >= ngưỡng CTNH ('≥ 5,0') -> True; '< LOD', chưa có kết quả, 'Không quy định' -> False."""
    op, v = M._num(res.split("\n")[0])
    _, lv = M._num((thr or "").lstrip("≥> "))
    return v is not None and lv is not None and op != "<" and v >= lv


def _bun_context(sample, rows, is_en, names_en):
    L = (lambda vn, en: en if is_en else vn)
    num = (lambda x: M.en_num(x) if is_en and x else x)
    opt = sample["bun_thai"] if isinstance(sample.get("bun_thai"), dict) else {}
    qc = opt.get("qc", BUN_QC)
    tc, nc, td = _bun_split(rows)
    pending = (lambda rs: any(PLACEHOLDER in r["result"] for r in rs))
    ctx, k = dict(qc=qc, tc=None, nc=None, td=None, danh_gia=[]), 0

    def name(r):
        return en_name(r["name"], names_en) if is_en else r["name"]

    if tc:
        k += 1
        r = tc[0]
        thr = lim_of(sample, r["name"])
        thr = opt.get("nguong_ph") or (BUN_PH_LIMIT if thr in ("", "-") else thr)
        _, v = M._num(r["result"])
        ok = None if v is None else 2.0 < v < 12.5          # ngưỡng CTNH: pH ≥ 12,5 hoặc pH ≤ 2,0
        ctx["tc"] = dict(muc=f"9.2.{k}.", mark=f"({k})", ten=L("Tính kiềm/ tính axit (pH)", "Alkalinity/ acidity (pH)"),
                         pp=r["method"], kq=mark_fail(num(r["result"]), ok), nguong=num(L(thr, _bun_en(thr))),
                         danh_gia=PLACEHOLDER if ok is None else
                         L("không vượt" if ok else "vượt", "does not exceed" if ok else "exceeds"))
    moist = opt.get("do_am")
    for key, rs, loai in (("nc", nc, L("nồng độ ngâm chiết", "leachate concentration")),
                          ("td", td, L("hàm lượng tuyệt đối", "absolute content"))):
        if not rs:
            continue
        k += 1
        dong = []
        for r in rs:
            res = r["result"]
            if key == "td" and moist and "\n" not in res and PLACEHOLDER not in res:
                res = M.dry_value(res, moist)
            over = _bun_over(res, lim_of(sample, r["name"]))
            dong.append(dict(ten=name(r), pp=r["method"].replace(" & ", " &\n"),
                             kq=mark_fail(num(res), not over),       # vượt ngưỡng CTNH in đậm (AGENTS mục 3)
                             nguong=num(L(lim_of(sample, r["name"]), _bun_en(lim_of(sample, r["name"])))), _over=over))
        ctx[key] = dict(muc=f"9.2.{k}.", mark=f"({k})", dong=dong)
        hi = [x["ten"].split("\n")[0] for x in dong if x["_over"]]
        ctx["danh_gia"].append(dict(
            loai=loai,
            cao=PLACEHOLDER if pending(rs) and not hi else (", ".join(hi) or "-"),
            thap=PLACEHOLDER if pending(rs) else (L("Tất cả các chỉ tiêu", "All parameters") if not hi
                                                  else L("các chỉ tiêu còn lại", "the remaining parameters"))))
    return ctx


def _finish_bun(cfg, n, sample, d, src, doc, is_en=False):
    """Sau khi điền template bùn thải: gộp ô phương pháp, giữ hàng, bỏ nhãn bảng, kết thúc như _tbkq_results."""
    L = (lambda vn, en: en if is_en else vn)
    for key in ("bun_tc", "bun_nc", "bun_td"):
        for t in find_tagged_tables(doc, key):
            # ô có xuống dòng (ngưỡng pH, phương pháp "… &", nhóm PCB): TAG ra ngắt dòng trong một đoạn -> ghi lại bằng
            # cell_text thành nhiều đoạn như đường cũ (QA đọc ô theo đoạn: 'hoặc' + 'pH' không dính nhau)
            for row in t.rows[1:]:
                for c in row.cells:
                    ps = c._tc.findall(qn("w:p"))
                    if len(ps) == 1 and ps[0].find(".//" + qn("w:br")) is not None:
                        txt = "".join("\n" if el.tag == qn("w:br") else (el.text or "")
                                      for el in ps[0].iter(qn("w:t"), qn("w:br")))
                        jc = ps[0].find(f"{qn('w:pPr')}/{qn('w:jc')}")
                        cell_text(c, txt, align="left" if jc is not None and jc.get(qn("w:val")) == "left" else "center")
            trs = t._tbl.findall(qn("w:tr"))
            if key != "bun_tc":
                merge_same_vertical(t, 2, 1)
                _keep_rows(t._tbl, trs[:4])
                _keep_rows(t._tbl, trs[-2:])
            for x in t._tbl.tblPr.findall(qn("w:tblDescription")):
                t._tbl.tblPr.remove(x)
    bold_marked(doc)                                # giá trị vượt ngưỡng in đậm (Core/Styling/fail_style)
    style_note_tables(doc)
    _highlight_ph(doc)
    highlight_text(doc, L(list(cfg.get("highlight", [])) + list(sample.get("highlight", [])),
                          list(cfg.get("highlight_en", [])) + list(sample.get("highlight_en", []))))
    keep_merged_groups(doc)
    add_document_ending_line(doc)
    appendix_total_field(doc)
    if cfg.get("no_highlight"):
        roots = [doc.element.body] + [hp._element for s_ in doc.sections for hp in (s_.header, s_.first_page_header)]
        for root in roots:
            for h in list(root.iter(qn("w:highlight"))):
                h.getparent().remove(h)
    doc.save(src)
    print(f"[nuoc_common] TBKQ {L('VN', 'EN')} /{n} {sample['ky_hieu']} (bùn thải) -> {os.path.relpath(src, WORKSPACE)}")
    return src


def _site_photos(sample):
    if sample.get("members"):
        return [m["photo"] for m in (sample.get("members") or []) if m.get("photo")]
    return [sample["photo"]] if sample.get("photo") else []


def _water_context(d, cfg, sample, rows, is_en):
    L = (lambda vn, en: en if is_en else vn)
    ctx = cover_context(d, is_en)
    ct = ct_full(sample, rows, is_en, dict(cfg.get("names_en", {}), **sample.get("names_en", {})))
    seal = sample.get("seal")
    ctx.update(
        nd_chi_dinh="được chỉ định bởi" if cfg.get("chi_dinh") else "theo yêu cầu của",   # form 120476 (138689)
        nd_khach=cfg.get("client_en", cfg["client_vn"]) if is_en else cfg["client_vn"],
        mau=[dict(vi_tri=(m.get("vi_tri_en") if is_en else None) or m["vi_tri"], ky_hieu=m["ky_hieu"], chi_tieu=ct)
             for m in (sample.get("members") or [sample])],
        niem_phong=dict(nguoi=L(sample.get("witness_vn", cfg.get("witness_vn", "")),
                                sample.get("witness_en", cfg.get("witness_en", cfg.get("witness_vn", "")))),
                        ky_hieu=sample["ky_hieu"], thoi_diem=sample["time"], so_niem=seal) if seal else None,
        anh_niem_phong=_MARK["seal"] if seal else "",
        # `thong_tin_mau: false` (mẫu hoặc cấu hình) -> bỏ hẳn dòng này (người dùng 17/12/2026, hồ sơ 145330)
        thong_tin_mau=bool(sample.get("thong_tin_mau", cfg.get("thong_tin_mau", True))),
        anh_vi_tri=_MARK["photo"] if _site_photos(sample) else "",
        # ảnh chưa đặt tên -> để trống, ghi chú (người dùng chốt 16/11/2026); chứng thư gộp nhiều mẫu thì không
        ghi_chu_anh="" if sample.get("members") else (sample.get("photo_note") or ""),
        ket_qua=_MARK["kq"],
    )
    return ctx, ct


def _render_water_template(d, cfg, sample, rows, is_en):
    """Điền template nước; trả (doc, khuôn đoạn, khuôn Ghi chú, khuôn tiêu đề mục, chữ cột Chỉ tiêu)."""
    bun = _is_bun(sample)
    doc = open_tag_template((BUN_TPL if bun else WATER_TPL).format("en" if is_en else "viet"))
    ctx, ct = _water_context(d, cfg, sample, rows, is_en)
    if bun:
        ctx.update(_bun_context(sample, rows, is_en, dict(cfg.get("names_en", {}), **sample.get("names_en", {}))))
    render(doc, ctx, label=f"TBKQ nước {'EN' if is_en else 'VN'}")
    strip_all_highlights(doc)
    body = doc.element.body
    kq = next(p for p in body.iter(qn("w:p")) if M._ptext(p).strip() == _MARK["kq"])
    text_proto = copy.deepcopy(kq)                  # đoạn trơn của template (khuôn đoạn cho Body, như đường cũ)
    for ch in [c for c in text_proto if c.tag != qn("w:pPr")]:
        text_proto.remove(ch)
    note_el = kq.getnext()                          # khuôn bảng Ghi chú nằm ngay sau {{ ket_qua }}
    note_proto = copy.deepcopy(note_el)
    body.remove(note_el)
    head_el = next(p for p in body.iter(qn("w:p"))
                   if M._ptext(p).strip() in ("Nội dung thực hiện", "Performance content"))
    head_proto = copy.deepcopy(head_el)
    justify_body_text(doc)                          # như đường cũ (save_outputs căn đều bìa; AGENTS mục 3, 30/11/2026)
    return doc, text_proto, note_proto, head_proto, ct


def _finish_water_frame(doc, b, sample, ct, is_en=False):
    """Sau khi điền template: độ rộng / căn chữ / gộp ô bảng vị trí, chèn ảnh vào chỗ đánh dấu, xóa đánh dấu."""
    sites = find_tagged_tables(doc, "nuoc_vi_tri")
    if sites:
        t = sites[0]
        # ghi lại ô bằng cell_text như đường cũ: chữ có xuống dòng (vd "Trạm …\ntại thời điểm …", 160955) thành
        # nhiều đoạn trong ô, không phải ngắt dòng của TAG
        members = sample.get("members") or [sample]
        for row, m in zip(t.rows[1:], members):
            cell_text(row.cells[0], (m.get("vi_tri_en") if is_en else None) or m["vi_tri"])
            cell_text(row.cells[1], m["ky_hieu"])
            cell_text(row.cells[2], ct, align="left" if len(ct) > 40 else "center")
        if sample.get("site_cols"):                 # độ rộng cột riêng mẫu (như Body.table)
            ws = sample["site_cols"]
            for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), ws):
                gc.set(qn("w:w"), str(round(9355 * w / 100)))
            for row in t.rows:
                for c, w in zip(row._tr.findall(qn("w:tc")), ws):
                    tcw = c.get_or_add_tcPr().find(qn("w:tcW"))
                    if tcw is not None:
                        tcw.set(qn("w:w"), str(round(50 * w)))
                        tcw.set(qn("w:type"), "pct")
        if len(t.rows) > 2:
            merge_same_vertical(t, 2, 1)
    for name in ("nuoc_vi_tri", "nuoc_niem_phong"):
        for t in find_tagged_tables(doc, name):
            for x in t._tbl.tblPr.findall(qn("w:tblDescription")):
                t._tbl.tblPr.remove(x)
    body = doc.element.body
    for key in ("seal", "photo", "kq"):
        p = next((p for p in body.iter(qn("w:p")) if M._ptext(p).strip() == _MARK[key]), None)
        if p is None:
            continue
        b.anchor = p
        if key == "seal" and sample.get("seal_photo"):
            b.photo(sample["seal_photo"])
        elif key == "photo":
            photos = _site_photos(sample)
            if sample.get("members"):
                photo_grid(b, doc, photos, width_cm=min(sample.get("photo_cm", 7.5), PHOTO_MAX_CM),
                           cols=sample.get("photo_cols"))
            elif photos:                            # cỡ ảnh để bỏ trang thừa (135226)
                b.photo(photos[0], width_cm=min(sample.get("photo_cm", 7.0), PHOTO_MAX_CM))
        body.remove(p)
    b.anchor = body.find(qn("w:sectPr"))


def build_tbkq(cfg, n, sample, rows, is_en=False):
    """``is_en``: bản tiếng Anh (CONFIG ``en=True``; tên chỉ tiêu EN theo ``names_en``, câu chữ EN theo khung
    người dùng 131229 — người dùng yêu cầu 17/11/2026)."""
    d = make_dossier(cfg, sample, sub_no=n, multi=len(cfg["samples"]) > 1)
    d.ensure_output_directories()
    L = (lambda vn, en: en if is_en else vn)
    use_tpl = _use_water_template(cfg, sample)
    if use_tpl:                                     # template nước (19/12/2026); src = tên đích, không có file tạm
        doc, text_proto, note_proto, head_proto, ct_tpl = _render_water_template(d, cfg, sample, rows, is_en)
        mid = f"{n} - " if n else ""
        src = os.path.join(d.tbkq_dir, f"TBKQ - {L('viet', 'en')} - {mid}{sample.get('loai', cfg['loai'])} - {d.code}.docx")
    else:
        src = CleanroomHandler(d).build_tbkq(is_en=is_en)
        doc = Document(src)
    kind = sample.get("kind", cfg.get("kind"))
    fix_cover(doc, is_en, header_colon=kind in ("nu", "nsh"))
    if kind in ("nu", "nsh") and not is_en:                       # header nước BYT 'Ngày: ' cả khi ngày còn '………' (AGENTS mục 2)
        for sec in doc.sections:
            for part in (sec.header, sec.first_page_header):
                for t_el in part._element.iter(qn("w:t")):
                    if t_el.text and re.search(r"Ngày\s*" + PLACEHOLDER, t_el.text):
                        t_el.text = re.sub(r"Ngày\s*" + PLACEHOLDER, "Ngày: " + PLACEHOLDER, t_el.text)
                    elif t_el.text and t_el.text.rstrip().endswith("Ngày") and "Ngày:" not in t_el.text:
                        t_el.text = t_el.text.rstrip() + ": "
    _keep_proc_placeholder(doc, (sample or {}).get("procedure") or cfg["procedure"])
    for row in doc.tables[0].rows:                  # không có mức -> Căn cứ "-" (AGENTS mục 8C nước thải)
        cells = row.cells
        if (cells[0].text.strip().startswith(("Căn cứ", "Applicable")) and not cells[-1].text.strip()
                and ((sample or {}).get("standard_vn") or "-").strip() in ("-", "")):   # nhiều căn cứ: danh sách ở dòng dưới
            ps = cells[-1].paragraphs
            r = ps[0].runs[0] if ps[0].runs else ps[0].add_run()
            r.text = "-"
            r.font.size = Pt(13)
            r.font.name = "Times New Roman"
    trs = doc.tables[0]._tbl.findall(qn("w:tr"))    # Căn cứ "-": bỏ hàng danh sách căn cứ chỉ còn "-" (in lẻ dưới bìa)
    for i, tr in enumerate(trs[:-1]):
        tcs = tr.findall(qn("w:tc"))
        if tcs and "".join(x.text or "" for x in tcs[0].iter(qn("w:t"))).strip().startswith(("Căn cứ", "Applicable")):
            nxt = trs[i + 1].findall(qn("w:tc"))
            if len(nxt) == 1 and "".join(x.text or "" for x in nxt[0].iter(qn("w:t"))).strip() in ("-", ""):
                trs[i + 1].getparent().remove(trs[i + 1])
            break
    if cfg.get("hl_can_cu") or sample.get("hl_can_cu"):   # Căn cứ chưa chốt -> tô vàng ô giá trị (138139, 17/11/2026)
        for row in doc.tables[0].rows:
            if row.cells[0].text.strip().startswith(("Căn cứ", "Applicable")):
                for r_el in row.cells[-1]._tc.iter(qn("w:r")):
                    _set_hl(r_el)
    if use_tpl:
        b = Body(doc, text_proto)
        head = make_head(b, head_proto)
        _finish_water_frame(doc, b, sample, ct_tpl, is_en)
        if _is_bun(sample):
            return _finish_bun(cfg, n, sample, d, src, doc, is_en)
        return _tbkq_results(cfg, n, sample, rows, d, src, doc, b, head, kind, note_proto, is_en)
    text_proto, note_proto, head_proto = appendix_protos(doc)
    b = Body(doc, text_proto)
    head = make_head(b, head_proto)

    head(L("Nội dung thực hiện", "Performance content"))
    if sample.get("gui_mau"):                       # mẫu khách gửi (vd 145103) — khuôn theo khung người dùng
        info_table(b, [("Tên mẫu theo khai báo", sample["ten_mau"]), ("Số lượng mẫu", sample.get("so_luong", "01")),
                       ("Ngày nhận mẫu", cfg["ngay_nhan_mau"]), ("Người gửi mẫu", cfg["nguoi_gui"]),
                       ("Mô tả tình trạng mẫu", sample["mo_ta"]),
                       ("Chỉ tiêu yêu cầu thử nghiệm", ct_full(sample, rows))])
        if sample.get("photo"):
            b.para("- Hình ảnh mẫu gửi:", keep_next=True, space_before=6)
            b.photo(sample["photo"])
        return _tbkq_results(cfg, n, sample, rows, d, src, doc, b, head, kind, note_proto, is_en)
    b.para(L(f"- Vị trí lấy mẫu và chỉ tiêu thử nghiệm {'được chỉ định bởi' if cfg.get('chi_dinh') else 'theo yêu cầu của'} "
             f"{cfg['client_vn']}, cụ thể như sau:",          # chi_dinh: theo form 120476 (người dùng 19/11/2026, 138689)
             f"- Sampling location and parameters were indicated by {cfg.get('client_en', cfg['client_vn'])}, "
             f"detailed as follows:"), keep_next=True)
    members = sample.get("members") or [sample]   # chứng thư gộp nhiều mẫu (vd 141523 nước thải NT1 – NT3)
    if sample.get("members") and sample.get("member_times"):   # cùng vị trí, khác giờ (vd 138139): gộp ô vị trí
        t = b.table(1 + len(members), 4, [30, 14, 18, 38])
        for j, h in enumerate(L(["Vị trí lấy mẫu", "Ký hiệu mẫu", "Thời điểm lấy mẫu", "Chỉ tiêu thử nghiệm"],
                                ["Sampling location", "Sampling code", "Sampling time", "Parameter"])):
            cell_text(t.rows[0].cells[j], h)
        ct = ct_full(sample, rows, is_en, dict(cfg.get("names_en", {}), **sample.get("names_en", {})))
        for i, m in enumerate(members, start=1):
            cell_text(t.cell(i, 1), m["ky_hieu"])
            cell_text(t.cell(i, 2), m["time"])
        if len({m.get("vi_tri") for m in members}) > 1:  # mỗi lần đo một vị trí riêng (đo ồn 138167, 30/11/2026)
            for i, m in enumerate(members, start=1):
                cell_text(t.cell(i, 0), (m.get("vi_tri_en") if is_en else None) or m["vi_tri"])
        else:
            t.cell(1, 0).merge(t.cell(len(members), 0))
            cell_text(t.cell(1, 0), (sample.get("vi_tri_en") if is_en else None) or sample["vi_tri"])
        t.cell(1, 3).merge(t.cell(len(members), 3))
        cell_text(t.cell(1, 3), ct, align="left" if len(ct) > 40 else "center")
        _keep_rows(t._tbl, t._tbl.findall(qn("w:tr"))[:-1])
        members = []                                # đã ghi xong bảng vị trí
    else:
        t = b.table(1 + len(members), 3, sample.get("site_cols") or [32, 18, 50])
    if members:
        for j, h in enumerate(L(["Vị trí lấy mẫu", "Ký hiệu mẫu", "Chỉ tiêu thử nghiệm"],
                                ["Sampling location", "Sampling code", "Parameter"])):
            cell_text(t.rows[0].cells[j], h)
    ct = ct_full(sample, rows, is_en, dict(cfg.get("names_en", {}), **sample.get("names_en", {})))
    for i, m in enumerate(members, start=1):
        cell_text(t.rows[i].cells[0], (m.get("vi_tri_en") if is_en else None) or m["vi_tri"])
        cell_text(t.rows[i].cells[1], m["ky_hieu"])
        cell_text(t.rows[i].cells[2], ct, align="left" if len(ct) > 40 else "center")
    if len(members) > 1:
        merge_same_vertical(t, 2, 1)
    if members:
        _keep_rows(t._tbl, t._tbl.findall(qn("w:tr"))[:1])
    members = sample.get("members") or [sample]
    if sample.get("seal"):
        b.para(L("- Thông tin về quá trình lấy mẫu và hình ảnh mẫu niêm phong:",
                 "- Information on the sampling process and photo of sealed sample:"), keep_next=True, space_before=6)
        t = b.table(2, 4, [40, 18, 20, 22])
        for j, h in enumerate(L(["Người chứng kiến", "Ký hiệu mẫu", "Thời điểm lấy mẫu", "Số niêm phong"],
                                ["Witness", "Sampling code", "Sampling time", "Sealing number"])):
            cell_text(t.rows[0].cells[j], h)
        for j, v in enumerate([L(sample.get("witness_vn", cfg["witness_vn"]), sample.get("witness_en", cfg.get("witness_en", cfg["witness_vn"]))), sample["ky_hieu"], sample["time"], sample["seal"]]):
            cell_text(t.rows[1].cells[j], v)
        _keep_rows(t._tbl, t._tbl.findall(qn("w:tr")))
        if sample.get("seal_photo"):
            b.photo(sample["seal_photo"])
    elif sample.get("thong_tin_mau", cfg.get("thong_tin_mau", True)):
        # `thong_tin_mau: false` (mẫu hoặc cấu hình) -> bỏ hẳn dòng này (người dùng 17/12/2026, hồ sơ 145330)
        b.para(L("- Thông tin về quá trình lấy mẫu và hình ảnh mẫu niêm phong: -",
                 "- Information on the sampling process and photo of sealed sample: -"), space_before=6)
    if sample.get("members"):
        photos = [m["photo"] for m in members if m.get("photo")]
        if photos:
            b.para(L("- Hình ảnh vị trí lấy mẫu:", "- Photo of sampling location:"), keep_next=True, space_before=6)
            photo_grid(b, doc, photos, width_cm=min(sample.get("photo_cm", 7.5), PHOTO_MAX_CM), cols=sample.get("photo_cols"))
    elif sample.get("photo"):
        b.para(L("- Hình ảnh vị trí lấy mẫu:", "- Photo of sampling location:"), keep_next=True, space_before=6)
        b.photo(sample["photo"], width_cm=min(sample.get("photo_cm", 7.0), PHOTO_MAX_CM))   # cỡ ảnh để bỏ trang thừa (135226)
    elif sample.get("photo_note"):                  # ảnh chưa đặt tên -> để trống, ghi chú (người dùng chốt 16/11/2026)
        b.para(f"- Hình ảnh vị trí lấy mẫu: {sample['photo_note']}", space_before=6)
    return _tbkq_results(cfg, n, sample, rows, d, src, doc, b, head, kind, note_proto, is_en)


def info_table(b, pairs, widths=(36, 3, 61)):
    """Bảng 'nhãn | : | giá trị' không viền (mẫu khách gửi, 9.1)."""
    t = b.table(len(pairs), 3, list(widths), header_rows=0, row_height=0)
    tb = t._tbl.tblPr
    for old in tb.findall(qn("w:tblBorders")):
        tb.remove(old)
    for tcb in list(t._tbl.iter(qn("w:tcBorders"))):
        tcb.getparent().remove(tcb)
    from docx.oxml import OxmlElement
    brd = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), "none")
        brd.append(e)
    tb.append(brd)
    for row, (k, v) in zip(t.rows, pairs):
        cell_text(row.cells[0], k, align="left")
        cell_text(row.cells[1], ":")
        cell_text(row.cells[2], v, align="left")
        for c in row.cells:
            c.vertical_alignment = M.WD_CELL_VERTICAL_ALIGNMENT.TOP
    return t


EN_LIMIT = {"Không phát hiện": "Not detected", "Không có mùi lạ": "No strange odor", "Không quy định": "Not specified"}
EN_METHOD = {FIELD: "On-site measurement", "Cảm quan tại hiện trường": "On-site sensory", "Cảm quan": "Sensory"}


def _two_level_header(tbl, n_fixed, n_res, label, names):
    """Hàng tiêu đề 1 tầng -> 2 tầng: n_fixed cột đầu gộp dọc 2 hàng, n_res cột kết quả gộp ngang dưới nhãn `label`,
    hàng 2 ghi `names` (giữ định dạng chữ của hàng gốc; cả 2 hàng lặp khi sang trang)."""
    import copy
    from docx.oxml import OxmlElement
    tr0 = tbl.findall(qn("w:tr"))[0]
    tr1 = copy.deepcopy(tr0)
    tr0.addnext(tr1)

    def set_text(tc, text):
        ts = [x for x in tc.iter(qn("w:t"))]
        if ts:
            ts[0].text = text
            for x in ts[1:]:
                x.text = ""

    def vmerge(tc, val):
        pr = tc.find(qn("w:tcPr"))
        old_ = pr.find(qn("w:vMerge"))
        if old_ is not None:
            pr.remove(old_)
        e = OxmlElement("w:vMerge")
        if val:
            e.set(qn("w:val"), val)
        w_ = pr.find(qn("w:tcW"))
        (w_.addnext(e) if w_ is not None else pr.insert(0, e))

    c0, c1 = tr0.findall(qn("w:tc")), tr1.findall(qn("w:tc"))
    for k in range(n_fixed):
        vmerge(c0[k], "restart")
        vmerge(c1[k], None)
        set_text(c1[k], "")
    first = c0[n_fixed]
    tot = sum(int((c.find(qn("w:tcPr")).find(qn("w:tcW")).get(qn("w:w")) or 0)) for c in c0[n_fixed:n_fixed + n_res]
              if c.find(qn("w:tcPr")).find(qn("w:tcW")) is not None)
    for c in c0[n_fixed + 1:n_fixed + n_res]:
        tr0.remove(c)
    pr = first.find(qn("w:tcPr"))
    gs = OxmlElement("w:gridSpan")
    gs.set(qn("w:val"), str(n_res))
    w_ = pr.find(qn("w:tcW"))
    if w_ is not None and tot:
        w_.set(qn("w:w"), str(tot))
    (w_.addnext(gs) if w_ is not None else pr.insert(0, gs))
    set_text(first, label)
    for k, nm in enumerate(names):
        set_text(c1[n_fixed + k], nm)


def _tbkq_results(cfg, n, sample, rows, d, src, doc, b, head, kind, note_proto, is_en=False):
    members = sample.get("members") or [sample]
    L = (lambda vn, en: en if is_en else vn)
    num = (lambda x: en_num(x) if is_en and x else x)
    names_en = dict(cfg.get("names_en", {}), **sample.get("names_en", {}))
    head(L("Kết quả giám định", "Inspection result"))
    word = L("Thông số" if sample.get("word", cfg.get("word", "thông số")) == "thông số" else "Chỉ tiêu", "Parameter")
    has_lim = bool(sample.get("limits"))
    has_lim2 = has_lim and bool(sample.get("limits2"))   # so 2 quy chuẩn cùng lúc (141523: QCVN 40 + QCVN 12)
    sample2 = dict(sample, limits=sample.get("limits2") or {})
    hdr = L(["STT", word, "Đơn vị", "Phương pháp", "Kết quả"], ["No.", word, "Unit", "Method", "Result"]) + (
        [L(sample.get("limit_head", "Giới hạn tối đa ^(1)"), sample.get("limit_head_en", "Maximum limit ^(1)"))]
        if has_lim else []) + ([sample.get("limit_head2", "Giới hạn tối đa ^(2)")] if has_lim2 else [])
    widths = ([7, 23, 13, 20, 15, 22] if kind == "nsh" else [7, 31, 12, 22, 13, 15]) if has_lim else [8, 40, 13, 24, 15]
    if has_lim2:
        widths = [6, 26, 9, 20, 13, 13, 13]
    if sample.get("col_widths"):                    # nới cột riêng một mẫu để bỏ trang thừa (135226)
        widths = sample["col_widths"]
    if sample.get("headers"):
        hdr, widths = L(sample["headers"], sample.get("headers_en", sample["headers"])), sample["widths"]
    if sample.get("members") and sample.get("rows") is None:   # mỗi mẫu một cột kết quả
        many = len(members) > 3                     # từ 4 mẫu: tiêu đề chỉ ký hiệu, nới cột kết quả (138139)
        hdr = L(["STT", word, "Đơn vị", "Phương pháp"], ["No.", word, "Unit", "Method"]) + [
            (m['ky_hieu'] if many else
             f"{L('Kết quả', 'Result')} {re.sub(r'^[0-9]{6}\s*-\s*', '', m['ky_hieu']).strip()}") for m in members]
        widths = ([6, 27, 8, 16] if many else [7, 30, 11, 20])
        if has_lim and sample.get("member_limit"):  # cột mức sau các cột kết quả (121198, theo form người dùng)
            hdr = hdr + [L(sample.get("limit_head", "Giới hạn tối đa ^(1)"), sample.get("limit_head_en", "Maximum limit ^(1)"))]
            widths = ([6, 22, 9, 15] if many else [7, 25, 10, 18])
            lw = 14
            widths = widths + [(100 - sum(widths) - lw) / len(members)] * len(members) + [lw]
        else:
            widths = widths + [(100 - sum(widths)) / len(members)] * len(members)
        if sample.get("member_widths"):             # độ rộng cột riêng bảng nhiều mẫu (121198)
            widths = sample["member_widths"]
    if not is_en:                                   # chữ tiêu đề cột theo nguyên văn form / bản đã ban hành (14/12/2026:
        thay = dict(cfg.get("hdr_thay") or {}, **(sample.get("hdr_thay") or {}))   # 152115 "Chất ô nhiễm", "Stt")
        hdr = [thay.get(h, h) for h in hdr]
    t = b.table(1 + len(rows), len(hdr), widths)
    if sample.get("member_widths"):                 # giữ đúng độ rộng cột (Word autofit theo nội dung làm "ST/T" gãy)
        from docx.oxml import OxmlElement
        lay = OxmlElement("w:tblLayout")
        lay.set(qn("w:type"), "fixed")
        t._tbl.tblPr.append(lay)
        mar = OxmlElement("w:tblCellMar")           # lề ô hẹp để cột kết quả nhiều mẫu đủ chỗ
        for side in ("left", "right"):
            e = OxmlElement(f"w:{side}")
            e.set(qn("w:w"), "45")
            e.set(qn("w:type"), "dxa")
            mar.append(e)
        t._tbl.tblPr.append(mar)
    for j, h in enumerate(hdr):
        cell_text(t.rows[0].cells[j], h)
    loq_mark = "(3)" if has_lim2 else "(2)" if has_lim else "(1)"
    lnotes = sample.get("limit_notes") if has_lim else None   # 1 cột mức, ký hiệu ⁽ⁿ⁾ theo từng dòng (142430, 08/12/2026:
    if lnotes:                                      # giấy phép môi trường ghi ⁽¹⁾ QCVN 12 / ⁽²⁾ QCVN 40 trong cùng cột)
        loq_mark = f"({len(lnotes) + 1})"
    for i, r in enumerate(rows, start=1):
        c = t.rows[i].cells
        res = r["result"]
        if r["loq"] and not r["group"]:
            res = f"{res} ^{loq_mark}"
        lim = lim_of(sample, r["name"]) if has_lim else None
        ok = evaluate(r["result"], lim) if has_lim and not r["group"] and PLACEHOLDER not in r["result"] else None
        lim2 = lim_of(sample2, r["name"]) if has_lim2 else None
        if has_lim2 and not r["group"] and PLACEHOLDER not in r["result"] and evaluate(r["result"], lim2) is False:
            ok = False                              # không đạt theo một trong hai quy chuẩn -> in đậm
        cols = sample.get("cols") or (["name", "unit", "method", "result"] + (["limit"] if has_lim else [])
                                  + (["limit2"] if has_lim2 else []))
        vals = {"name": r["name"], "unit": r["unit"], "method": r["method"], "result": res, "limit": lim,
                "limit2": lim2}
        if is_en:
            vals.update(name=en_name(r["name"], names_en), method=EN_METHOD.get(r["method"], r["method"]),
                        result=num(res), limit=EN_LIMIT.get(lim, num(lim)) if lim else lim)
        mk_ = lim_of(dict(limits=sample.get("limit_marks") or {}), r["name"]) if lnotes else "-"
        if mk_ != "-" and vals["limit"] and vals["limit"] != "-":
            vals["limit"] = f"{vals['limit']} ^{mk_}"
        if sample.get("members") and sample.get("rows") is None:
            cols = ["name", "unit", "method"] + [f"res{k}" for k in range(len(members))] + (
                ["limit"] if has_lim and sample.get("member_limit") else [])
            vals.update({f"res{k}": (num(v) or "").replace("< ", "< ")   # "< 0,5" không gãy dòng
                         for k, v in enumerate(r["results"])})
            for k in range(len(r["results"])):      # ký hiệu LOQ từng mẫu (138167, 30/11/2026)
                if (r.get("loqs") or [])[k:k + 1] == [True] and not r["group"]:
                    vals[f"res{k}"] += f" ^{loq_mark}"
        bad = {}                                    # mẫu thành phần vượt mức -> in đậm cột của mẫu đó (AGENTS mục 3)
        if sample.get("members") and sample.get("rows") is None and not r["group"]:
            for k, v in enumerate(r["results"]):
                if v and PLACEHOLDER not in str(v):
                    bad[f"res{k}"] = ((has_lim and evaluate(v, lim) is False)
                                      or (has_lim2 and evaluate(v, lim2) is False))
        cell_text(c[0], str(i))
        for j, key in enumerate(cols, start=1):
            cell_text(c[j], vals[key], align="left" if key == "name" else "center",
                      bold=(key == "result" and ok is False) or bool(bad.get(key)))
    cols = sample.get("cols") or (["name", "unit", "method", "result"] + (["limit"] if has_lim else [])
                                  + (["limit2"] if has_lim2 else []))
    if sample.get("members") and sample.get("rows") is None:   # vị trí cột theo bảng nhiều mẫu
        cols = ["name", "unit", "method"] + [f"res{k}" for k in range(len(members))] + (
            ["limit"] if has_lim and sample.get("member_limit") else [])
    if "method" not in cols:                        # bảng không có cột phương pháp (tiếng ồn 138167)
        pass
    elif not any(r["method"] == PLACEHOLDER for r in rows) and not any(r["group"] for r in rows):
        merge_same_vertical(t, cols.index("method") + 1, 1)  # phương pháp còn "………" (chưa KQTN): không gộp dọc —
                                                             # ô gộp cả bảng không tách trang được (138167)
    elif not any(r["method"] == PLACEHOLDER for r in rows):  # có dòng nhóm (PCB, BVTV…): dòng nhóm không gộp với dòng
        i = 0                                                # bên cạnh — ô gộp vắt qua trang làm trang sau trống ô
        while i < len(rows):                                 # Phương pháp (145330, 19/12/2026)
            j = i
            while (j + 1 < len(rows) and not rows[i]["group"] and not rows[j + 1]["group"]
                   and rows[j + 1]["method"] == rows[i]["method"]):
                j += 1
            if j > i:
                merge_same_vertical(t, cols.index("method") + 1, i + 1, j + 1)
            i = j + 1
    else:                                           # chưa KQTN: vẫn gộp các ô phương pháp giống nhau, khác "………"
        i = 0                                       # (vd "Đo tại hiện trường" pH + clo dư — người dùng 19/11/2026, 138689)
        while i < len(rows):
            j = i
            while j + 1 < len(rows) and rows[j + 1]["method"] == rows[i]["method"]:
                j += 1
            if j > i and rows[i]["method"] != PLACEHOLDER:
                merge_same_vertical(t, cols.index("method") + 1, i + 1, j + 1)
            i = j + 1
    if has_lim and "limit" in cols and sample.get("merge_limit", True):   # False: mức chữ ghi từng dòng để bảng
        merge_text_runs(t, cols.index("limit") + 1, 1)                     # ngắt được giữa nhóm vi sinh (145067/4)
        if has_lim2:
            merge_text_runs(t, cols.index("limit2") + 1, 1)
        if sample.get("hl_limits"):                 # mức lấy theo hồ sơ cũ — tô vàng để người dùng soát
            hl = sample["hl_limits"]                # True: mọi ô mức; list: chỉ các thông số nêu tên
            for row, rr in zip(t.rows[1:], rows):
                if isinstance(hl, (list, tuple)) and rr["name"] not in hl:
                    continue
                for r_el in row.cells[cols.index("limit") + 1]._tc.iter(qn("w:r")):
                    _set_hl(r_el)
    if sample.get("hl_field") and not sample.get("members"):   # số đo hiện trường cần người dùng soát -> tô vàng
        for row, rr in zip(t.rows[1:], rows):
            if rr["method"].startswith(("Đo tại hiện trường", "Cảm quan")) or rr["method"] == FIELD:
                for r_el in row.cells[cols.index("result") + 1]._tc.iter(qn("w:r")):
                    _set_hl(r_el)
    if sample.get("hl_rows"):                       # hàng cần người dùng soát -> tô vàng cả hàng trừ STT (121198)
        for row, rr in zip(t.rows[1:], rows):
            if rr["name"] in sample["hl_rows"]:
                for j_, cc in enumerate(row.cells[1:], start=1):
                    if j_ == cols.index("method") + 1:  # ô phương pháp gộp chung với hàng khác: không tô
                        continue
                    for r_el in cc._tc.iter(qn("w:r")):
                        _set_hl(r_el)
    for row in t.rows[1:]:
        for cc in row.cells:
            for p in cc.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(13)
    trs = t._tbl.findall(qn("w:tr"))
    mcol = cols.index("method") + 1 if "method" in cols else 10 ** 6 # hàng chung ô phương pháp gộp dọc không tách trang
    follow = sample.get("table_follow", True)       # bảng nằm ngay sau ảnh, được ngắt trang — mặc định (AGENTS mục 3, 01/12/2026)
    for i in range(1, len(trs) - 1):
        nxt = trs[i + 1].findall(qn("w:tc"))
        vm = nxt[mcol].find(qn("w:tcPr") + "/" + qn("w:vMerge")) if len(nxt) > mcol else None
        if not follow and vm is not None and vm.get(qn("w:val")) in (None, "continue"):
            _keep_rows(t._tbl, [trs[i]])
    _keep_rows(t._tbl, trs[:3] if follow else trs[:5])
    _keep_rows(t._tbl, trs[-2:])
    if follow and sample.get("split_merge_tail", True):  # ô gộp dọc tách ở 2 hàng cuối -> bảng ngắt được; mặc định mọi
        split_merge_at(t._tbl, len(trs) - 2)             # hồ sơ nước (AGENTS mục 3, người dùng 05/12/2026), tắt: False
    for k in sample.get("split_merge_rows", []):    # tách thêm ô gộp dọc trước hàng STT k (nhóm phương pháp dài giữ cả khối
        split_merge_at(t._tbl, k)                   # đầu bảng -> nhảy trang, [Page Blank] 144115, 08/12/2026)
    if sample.get("hdr_2tang") and sample.get("members") and sample.get("rows") is None:
        _two_level_header(t._tbl, 4, len(members), L("Kết quả", "Result"),   # tiêu đề 2 tầng như form: "Kết quả" trên,
                          [re.sub(r'^[0-9]{6}\s*-\s*', '', m['ky_hieu']).strip() for m in members])   # NT1 | NT2 dưới (149075)
    byt = kind in ("nu", "nsh")
    notes = [] if byt else [("●", L("Các thông số được chứng nhận VIMCERTS 078.",
                                     "Parameters are accredited to VIMCERTS 078."))]
    if lnotes:
        notes += [(m_, L(vn_, en_ or vn_)) for m_, vn_, *en_l in lnotes for en_ in [(en_l or [None])[0]]]
    elif has_lim:
        notes.append(("(1)", L(sample["limit_note"], sample.get("limit_note_en", sample["limit_note"]))))
    if has_lim2:
        notes.append(("(2)", sample["limit_note2"]))
    if any(r["loq"] for r in rows):
        notes.append((loq_mark, L("Giới hạn định lượng của phương pháp thử.",
                                  "Limit of quantification of test method.")))
    if byt:
        notes += [("●", L("Phương pháp thử nghiệm được công nhận ISO 17025 - VILAS 004.",
                          "The test method is accredited to ISO 17025 - VILAS 004.")),
                  ("●", L("Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004.",
                          "The performance field is accredited to ISO 17020 - VIAS 004."))]
    if sample.get("nen_mau_clo"):                   # clo dư không trả kết quả do nền mẫu (GĐV Nam 14/12/2026)
        notes.insert(1 if not byt else 0, ("●", L(*NEN_MAU_NOTE)))
    if sample.get("notes") is not None:             # ghi chú riêng (vd đo độ dẫn điện chỉ câu VIAS 004 — 121198)
        notes = [(m_, L(vn_, en_)) for m_, vn_, en_ in sample["notes"]]
    nt = note_table(b, note_proto, notes)
    if has_lim and sample.get("no_assessment"):     # form có cột mức nhưng không có Đánh giá (138167/1, form 014)
        _keep_rows(nt, nt.findall(qn("w:tr"))[:-1])
    elif has_lim:
        _keep_rows(nt, nt.findall(qn("w:tr")))
        if is_en:
            M.assessment(b, sample.get("intro_en", sample["intro"]), eval_lines_en(rows, sample, names_en),
                         is_en=True)
        else:
            M.assessment(b, sample["intro"], eval_lines(rows, sample))
            if has_lim2:                            # đánh giá riêng theo quy chuẩn thứ hai
                b.para(sample["intro2"], keep_next=True, space_before=3)
                lines2 = eval_lines(rows, sample2)
                for k, (pre, key, val) in enumerate(lines2):
                    q = b.para(parts=[("+ " + (f"{pre} " if pre else ""), False, False), (key, True, True),
                                      ("\t: " + val, False, False)],
                               indent_cm=0.75, tab_cm=7.0, keep_next=k < len(lines2) - 1)
                    _keep(q._p, lines=True)
    else:
        _keep_rows(nt, nt.findall(qn("w:tr"))[:-1])
    if sample.get("after_results"):                 # phần thêm sau bảng kết quả (vd đo ồn 138167) — hàm (build cũ)
        sample["after_results"](b, doc, note_proto, is_en)
    if sample.get("noise_table"):                   # cùng phần đó khai bằng dữ liệu (HoSo/*.yaml, 02/12/2026)
        noise_table(b, note_proto, sample["noise_table"])
    style_note_tables(doc)
    _highlight_ph(doc)
    highlight_text(doc, L(list(cfg.get("highlight", [])) + list(sample.get("highlight", [])),
                          list(cfg.get("highlight_en", [])) + list(sample.get("highlight_en", []))))
    if sample.get("_hl_cert") and n:                # số chứng thư theo số mẫu, nhảy cóc -> tô vàng (16/11/2026)
        highlight_text(doc, [f"{d.code}/{n}"], headers=True)
    keep_merged_groups(doc)
    add_document_ending_line(doc)
    appendix_total_field(doc)
    mid = f"{n} - " if n else ""
    dst = os.path.join(os.path.dirname(src), f"TBKQ - {L('viet', 'en')} - {mid}{sample.get('loai', cfg['loai'])} - {d.code}.docx")
    if cfg.get("no_highlight"):                     # người dùng bỏ tô vàng tất cả (135228; 138167, 26/11/2026)
        roots = [doc.element.body] + [hp._element for s_ in doc.sections for hp in (s_.header, s_.first_page_header)]
        for root in roots:
            for h in list(root.iter(qn("w:highlight"))):
                h.getparent().remove(h)
    doc.save(dst)
    if os.path.abspath(src) != os.path.abspath(dst):
        os.remove(src)
    print(f"[nuoc_common] TBKQ {L('VN', 'EN')} /{n} {sample['ky_hieu']} -> {os.path.relpath(dst, WORKSPACE)}")
    return dst


def _landscape(path):
    """Ảnh dọc (sau xoay EXIF) -> bản xoay 90° trong `_optimized`; ảnh ngang trả nguyên đường dẫn."""
    from PIL import Image, ImageOps
    raw = Image.open(path)
    im = ImageOps.exif_transpose(raw)
    if im.height <= im.width and im.size == raw.size:   # khác cỡ: Word bỏ qua EXIF nên phải lưu lại bản đã xoay
        return path
    out = os.path.join(os.path.dirname(path), "_optimized", "xoay_" + os.path.splitext(os.path.basename(path))[0] + ".jpg")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    if im.height > im.width:
        im = im.rotate(90, expand=True)
    im.thumbnail((1600, 1600))
    im.convert("RGB").save(out, quality=90)
    return out


def noise_table(b, note_proto, spec):
    """Bảng đo tiếng ồn ngoài trời đặt sau bảng kết quả nước (khóa mẫu ``noise_table`` — vd 138167):
    ``{"head": "- Kết quả đo tiếng ồn ngoài trời:", "vi_tri": "Ngoài trời", "rows": [[giờ, LAeq], …],
    "notes": [["●", câu], …], "hl_vi_tri": true, "hl_notes": [1]}`` (hl_notes: số thứ tự dòng Ghi chú tô vàng)."""
    rows = spec["rows"]
    M.sub_head(b, spec.get("head", "- Kết quả đo tiếng ồn ngoài trời:"))
    t = b.table(1 + len(rows), 4, spec.get("widths", [10, 34, 30, 26]))
    for j, h in enumerate(spec.get("headers", ["STT", "Vị trí đo", "Thời gian đo", "Mức âm tương đương LAeq, dBA"])):
        cell_text(t.rows[0].cells[j], h)
    for i, (tm, v) in enumerate(rows, start=1):
        cell_text(t.cell(i, 0), str(i))
        cell_text(t.cell(i, 2), tm)
        cell_text(t.cell(i, 3), v)
    t.cell(1, 1).merge(t.cell(len(rows), 1))
    cell_text(t.cell(1, 1), spec.get("vi_tri", "Ngoài trời"))
    if spec.get("hl_vi_tri"):
        for r_el in t.cell(1, 1)._tc.iter(qn("w:r")):
            _set_hl(r_el)
    _keep_rows(t._tbl, t._tbl.findall(qn("w:tr"))[:-1])
    nt_el = note_table(b, note_proto, [tuple(x) for x in spec.get("notes", [])])
    trs = nt_el.findall(qn("w:tr"))
    for k in spec.get("hl_notes", []):
        for r_el in trs[k].iter(qn("w:r")):
            _set_hl(r_el)


def photo_grid(b, doc, photos, width_cm=7.5, cols=None):
    """Lưới ảnh 2 cột (AGENTS mục 3: 7 – 8 cm, không crop); 1 ảnh -> bảng 1 cột, ảnh giữa trang (138139, 20/11/2026).
    cols=3: hồ sơ nhiều vị trí (vi sinh, phòng sạch) thu gọn lưới 3 cột 4 – 5 cm (AGENTS mục 3, 121198/2 30/11/2026)."""
    cols = 1 if len(photos) == 1 else (cols or 2)
    pt = doc.add_table(rows=(len(photos) + cols - 1) // cols, cols=cols)
    b.emit(pt._tbl)
    set_table_autofit_window(pt)
    for k, ph in enumerate(photos):
        insert_image_to_cell(pt.rows[k // cols].cells[k % cols], ph, width=M.Cm(width_cm))
    for r in pt.rows:
        add_cant_split(r)


def member_rows(sample, kqs):
    """Hàng bảng kết quả chứng thư gộp nhiều mẫu khi đã có KQTN từng mẫu: đo hiện trường (``field_tbkq`` của chứng
    thư) rồi chỉ tiêu KQTN theo thứ tự phiếu mẫu đầu; mỗi mẫu một giá trị trong ``results``."""
    per = []
    for m, kq in zip(sample["members"], kqs):
        mm = dict(m, field_tbkq=m.get("field_tbkq", sample.get("field_tbkq", [])))
        per.append({r["name"]: r for r in field_rows(mm) + kqtn_rows(kq)})
    out = []
    for name, r0 in per[0].items():
        vals = [p.get(name, {}).get("result", "-") for p in per]
        out.append(dict(r0, result=vals[0], results=vals, loq=any(p.get(name, {}).get("loq") for p in per),
                        loqs=[bool(p.get(name, {}).get("loq")) for p in per]))   # ký hiệu LOQ từng mẫu (138167)
    return out


def group_rows(sample):
    """Hàng bảng kết quả của chứng thư gộp nhiều mẫu (chưa KQTN): đo hiện trường lấy số từng mẫu, còn lại '………'."""
    out = []
    for n, u, m in sample["params"]:
        if m.startswith(("Đo tại hiện trường", "Cảm quan")):
            vals = [mem.get("field", {}).get(_field_key(n), "-") for mem in sample["members"]]
        else:
            vals = [PLACEHOLDER] * len(sample["members"])
            m = PLACEHOLDER                         # chưa KQTN: phương pháp để trống (AGENTS mục 13, 17/11/2026)
        out.append(dict(name=n, unit=unit_fmt(u), method=m, result=vals[0], results=vals, loq=False, vim=True,
                        group=False))
    return out


def _shape_rows(s, rows):
    """Đổi tên thông số KQTN -> tên form (``rename``), lọc (``keep`` / ``drop``), xếp thứ tự (``order``) — dùng cho cả
    chứng thư một mẫu và nhiều mẫu (người dùng 27/11/2026: làm theo form; 138167 30/11/2026 bảng NT1 + NT2)."""
    for r_ in rows if s.get("rename") else []:
        low = r_["name"].lower()
        # khớp đúng tên trước, rồi nguyên từ; chuỗi con chỉ khi khóa ≥ 4 ký tự (152054 15/12/2026: khóa "ph" (pH) từng
        # đổi phenol, phosphate, photpho, phóng xạ thành "pH" -> BCKQ "pH không đạt")
        new = (next((nm for key_, nm in s["rename"] if key_ == low.strip()), None)
               or next((nm for key_, nm in s["rename"] if re.search(r"(?<!\w)" + re.escape(key_) + r"(?!\w)", low)), None)
               or next((nm for key_, nm in s["rename"] if len(key_) >= 4 and key_ in low), None))
        if not new:
            continue
        if "\n" in r_["name"]:                      # nhóm chất: giữ cấu tử, xếp theo số (PCB 18, 28 … 209 — 138167)
            lines_n = r_["name"].split("\n")
            idx = sorted(range(1, len(lines_n)), key=lambda i_: int(re.sub(r"\D", "", lines_n[i_]) or 0))
            r_["name"] = "\n".join([new] + [lines_n[i_] for i_ in idx])

            def _reorder(v):                        # kết quả ghép theo dòng: đổi thứ tự cùng tên cấu tử
                lines_r = str(v or "").split("\n")
                return "\n".join([lines_r[0]] + [lines_r[i_] for i_ in idx]) if len(lines_r) == len(lines_n) else v
            r_["result"] = _reorder(r_.get("result"))
            if r_.get("results"):
                r_["results"] = [_reorder(v) for v in r_["results"]]
        else:
            r_["name"] = new
    if s.get("keep"):                               # tách chứng thư theo chỉ tiêu (người dùng 28/11/2026, 139584: Fe /3 -> /5)
        rows = [r_ for r_ in rows if any(k_ in r_["name"].lower() for k_ in s["keep"])]
    if s.get("drop"):
        rows = [r_ for r_ in rows if not any(k_ in r_["name"].lower() for k_ in s["drop"])]
    if s.get("kph_text"):                           # "KPH" không LOD (vi sinh định tính) -> chữ của form (149426 như 146198)
        for r_ in rows:
            if str(r_.get("result", "")).strip().upper() == "KPH":
                r_["result"] = s["kph_text"]
            if r_.get("results"):
                r_["results"] = [s["kph_text"] if str(v).strip().upper() == "KPH" else v for v in r_["results"]]
    if s.get("order"):                              # thứ tự chỉ tiêu chung cho mọi chứng thư (phiếu KQTN xếp khác nhau)
        pos_ = {nm: i for i, nm in enumerate(s["order"])}
        rows = sorted(rows, key=lambda r: pos_.get(r["name"], pos_.get(r["name"].split("\n")[0], len(pos_))))
    return rows


def lim_of(sample, name):
    lims = sample.get("limits") or {}
    if name in lims:
        return lims[name]
    if "\n" in name and name.split("\n")[0] in lims:   # nhóm chất: mức khai theo dòng đầu (138952)
        return lims[name.split("\n")[0]]
    sn = short_name(name)
    for k, v in lims.items():
        if short_name(k) == sn:
            return v
    # tên KQTN khác tên form (hoa / thường, "Ni" ↔ "Nickel (Ni)", "chỉ số permanganate" ↔ "Permanganat"): ghép như
    # khi điền form (fill_form_ketqua.find_built). Dựng --bckq không qua apply_forms -> BCKQ từng xếp "không đánh giá"
    # các thông số form có giới hạn ([Form Limit Lost] 141523 NSH, 14/12/2026)
    if lims:
        try:
            from fill_form_ketqua import find_built, _nfc
            keys = list(lims)
            i = find_built(name, [{"name": k, "low": _nfc(k).lower().strip()} for k in keys], set())
            if i is not None:
                return lims[keys[i]]
        except Exception:
            pass
        sym = re.fullmatch(r"\s*([A-Z][a-z]?)\s*", name) or re.search(r"\(([A-Z][a-z]?)\)", name)   # "Ni" ↔ "Nickel (Ni)"
        if sym:
            hits = [k for k in lims if re.search(rf"\({sym.group(1)}\)", k)]
            if len(hits) == 1:
                return lims[hits[0]]
    return "-"


def _uniq(names):
    """Bỏ tên trùng, giữ thứ tự (Đánh giá từng ghi "pH, pH" — 143325, 14/12/2026)."""
    out = []
    for n in names:
        if n not in out:
            out.append(n)
    return out


def _en_short(name):
    """Tên EN gọn cho đoạn Đánh giá (như short_name bản VN): 'Iron (Fe)' -> 'Fe', 'Chemical oxygen demand (COD)' -> 'COD',
    'Mineral oil and grease (hydrocarbon)' -> 'Mineral oil and grease'."""
    m = re.match(r"^(.*?)\s*\(([^()]+)\)\s*$", name)
    if not m:
        return name
    return m.group(2) if len(m.group(2)) <= 6 and " " not in m.group(2) else m.group(1)


def eval_lines_en(rows, sample, names_en):
    """Đánh giá bản EN (câu chữ theo khung người dùng 131229). ``danh_gia_en_gon: true`` (cfg / mẫu): tên thông số gọn
    như bản VN (S²⁻, Fe, TSS…) — để khối Ghi chú + Đánh giá EN không dài hơn VN làm lệch trang (145330, 19/12/2026)."""
    if any(PLACEHOLDER in r["result"] for r in rows):
        return [("", "Non-compliant parameter", PLACEHOLDER), ("", "Compliant parameter", PLACEHOLDER)]
    no_eval, fail = [], []
    for r in rows:
        if r["group"]:
            continue
        v = evaluate(r["result"], lim_of(sample, r["name"]))
        nm = names_en.get(r["name"], r["name"])
        nm = _en_short(nm) if sample.get("danh_gia_en_gon") else nm
        if v is None:
            no_eval.append(nm)
        elif not v:
            fail.append(nm)
    no_eval, fail = _uniq(no_eval), _uniq(fail)
    lines = []
    if no_eval:
        lines.append(("", "Non-evaluated parameter", ", ".join(no_eval)))
    lines.append(("", "Non-compliant parameter", ", ".join(fail) or "-"))
    lines.append(("", "Compliant parameter", "all parameters" if not (fail or no_eval) else "the remaining parameters"))
    return lines


def eval_lines(rows, sample):
    w, bad, good = sample.get("eval_words", ("Thông số", "không đạt", "đạt"))
    if any(PLACEHOLDER in r["result"] for r in rows):
        return [(w, bad, PLACEHOLDER), (w, good, PLACEHOLDER)]
    no_eval, fail, ok = [], [], []
    for r in rows:
        if r["group"]:
            continue
        v = evaluate(r["result"], lim_of(sample, r["name"]))
        (no_eval if v is None else ok if v else fail).append(short_name(r["name"]))
    no_eval, fail, ok = _uniq(no_eval), _uniq(fail), _uniq(ok)   # "pH, pH" (pH hiện trường + PTN, 143325 14/12/2026)
    lines = []
    if no_eval and sample.get("no_eval_line", True):   # False: mức "-" trong bảng là đủ (người dùng 25/11/2026, 121198)
        lines.append((w, "không đánh giá", ", ".join(no_eval)))
    lines.append((w, bad, ", ".join(fail) or "-"))
    if sample.get("all_ok_text"):                   # form ghi "đạt: tất cả" dù có chỉ tiêu "Không quy định" (138167/2)
        no_eval = []
    lines.append((w, good, "-" if not ok else f"tất cả các {w.lower()}" if not (fail or no_eval)
                  else f"các {w.lower()} còn lại"))   # không thông số nào đạt -> "-" (139584/5 chỉ Fe, 28/11/2026)
    return lines


GOP_RE = re.compile(r"\b\d+\s*(thông số|chỉ tiêu)\b", re.IGNORECASE)


def ct_full(sample, rows, is_en=False, names_en=None):
    """Ô "Chỉ tiêu thử nghiệm": ghi đủ tên từng thông số (người dùng chốt 21/11/2026, 135225 — nước thải, nước cấp,
    bùn thải): chi_tieu gõ gộp ("13 thông số", "10 thông số nhóm A …") hoặc trống -> danh sách theo bảng kết quả.
    Bản EN không có chi_tieu_en: danh sách theo tên EN (``names_en``) — trước ra tên tiếng Việt (145330, 19/12/2026)."""
    ct = (sample.get("chi_tieu_en") if is_en else None) or sample.get("chi_tieu")
    if ct and sample.get("ct_form"):                # form có đúng bộ chỉ tiêu -> giữ chữ form (AGENTS mục 13, 27/11/2026)
        return ct
    if not ct or GOP_RE.search(ct):
        return chi_tieu_text_en(rows, names_en or {}) if is_en and not sample.get("chi_tieu_en") else chi_tieu_text(rows)
    return ct


def chi_tieu_text_en(rows, names_en):
    """Danh sách thông số bản EN: tên EN gọn ('Iron (Fe)' -> 'Fe'), chữ thường giữa danh sách trừ ký hiệu / vi sinh."""
    seen = []
    for r in rows:
        s = _en_short(en_name(r["name"].split("\n")[0], names_en))
        if s[:1].isupper() and s[1:2].islower() and not re.search(r"[⁰-⁹⁺⁻₀-₉]", s) and not re.match(
                r"((?:As|Cd|Pb|Hg|Cu|Zn|Mn|Ni|Fe|Cr)(?![a-z])|Coliform|Escherichia|E\.|Salmonella|Shigella|Vibrio|Staph|Pseudo|"
                r"Enteroc|Clostrid|Legionella|Bacillus|Gross)", s):
            s = s[:1].lower() + s[1:]
        if s not in seen:
            seen.append(s)
    txt = ", ".join(seen)
    return txt if txt.startswith("pH") else txt[:1].upper() + txt[1:]


def chi_tieu_text(rows):
    seen = []
    for r in rows:
        s = short_name(r["name"].split("\n")[0])
        # chữ thường cho tên tiếng Việt giữa danh sách ("Độ đục" -> "độ đục"); giữ ký hiệu / tên vi sinh viết hoa
        if s[:1].isupper() and s[1:2].islower() and not re.search(r"[⁰-⁹⁺⁻₀-₉]", s) and not re.match(
                r"((?:As|Cd|Pb|Hg|Cu|Zn|Mn|Ni|Fe|Cr)(?![a-zà-ỹ])|Coliform|Escherichia|E\.|Salmonella|Shigella|Vibrio|Staph|Pseudo|"
                r"Enteroc|Clostrid|Legionella|Bacillus)", s):
            s = s[:1].lower() + s[1:]
        if s not in seen:
            seen.append(s)
    txt = ", ".join(seen)
    return txt if txt.startswith("pH") else txt[:1].upper() + txt[1:]


# ---------------------------------------------------------------------------
# BCKQ gộp
# ---------------------------------------------------------------------------
def build_bckq(cfg, all_rows, kqs, qc):
    d = make_dossier(cfg, None, sub_no=None, multi=False)
    d.equipments = [eq(k) for k in cfg["equip"]]
    if cfg.get("scope_bckq"):
        d.scope_vn = d.scope_en = cfg["scope_bckq"]
    if cfg.get("procedure_bckq"):
        d.procedure_vn = d.procedure_en = cfg["procedure_bckq"]
    out = BCKQBuilder(d).build(out_name=f"BCKQ - {cfg['loai']} - {d.code}.docx")
    doc = Document(out)
    for row in doc.tables[0].rows:
        for c in row.cells:
            for p in c.paragraphs:
                for r in p.runs:
                    if PLACEHOLDER in r.text and "thiết bị" in row.cells[0].text.lower():
                        r.text = r.text.replace(PLACEHOLDER, "-")
    _keep_proc_placeholder(doc, cfg.get("procedure_bckq") or cfg["procedure"])
    if cfg.get("executor_bckq"):                    # nhiều người thực hiện theo BBLM (AGENTS mục 7: "Nghĩa + Minh")
        for row in doc.tables[0].rows:
            if row.cells[0].text.strip().startswith("Người thực hiện"):
                ts = [x for x in row.cells[-1]._tc.iter(qn("w:t")) if x.text]
                if ts:
                    ts[0].text = cfg["executor_bckq"]
                    for x in ts[1:]:
                        x.text = ""
    body_el = doc.element.body
    kids = list(body_el.iterchildren())
    h1 = next(el for el in kids if el.tag == qn("w:p") and M._ptext(el).strip().startswith("Nội dung thực hiện"))
    h2 = next(el for el in kids if el.tag == qn("w:p") and M._ptext(el).strip().startswith("Kết quả đo đạc"))
    gdv = next(el for el in kids if el.tag == qn("w:p") and M._ptext(el).strip().startswith("Báo cáo của GĐV"))
    text_proto = copy.deepcopy(h1.getnext())
    i1, i2, ig = kids.index(h1), kids.index(h2), kids.index(gdv)
    for el in kids[i1 + 1:i2] + kids[i2 + 1:ig]:
        body_el.remove(el)
    b = Body(doc, text_proto)
    samples = cfg["samples"]

    b.anchor = h2
    if cfg.get("gui_mau"):                          # mẫu khách gửi (vd 145103) — khuôn BCKQ theo khung người dùng
        for line in (f"Số lượng mẫu\t: {len(samples):02d}", f"Ngày nhận mẫu\t: {cfg['ngay_nhan_mau']}",
                     f"Người gửi mẫu\t: {cfg['nguoi_gui']}"):
            b.para(line, tab_cm=5.5)
        b.para("Tên mẫu, tình trạng mẫu và các chỉ tiêu thực hiện cụ thể như sau:", keep_next=True, space_before=3)
        t = b.table(1 + len(samples), 3, [28, 44, 28])
        for j, h in enumerate(["Tên mẫu theo khai báo", "Mô tả tình trạng mẫu", "Chỉ tiêu"]):
            cell_text(t.rows[0].cells[j], h)
        for i, s in enumerate(samples, start=1):
            cell_text(t.rows[i].cells[0], s["ten_mau"], align="left")
            cell_text(t.rows[i].cells[1], s["mo_ta"], align="left")
            cell_text(t.rows[i].cells[2], ct_full(s, all_rows[i - 1]), align="left")
        for extra in cfg.get("bckq_notes", []):
            b.para(extra, space_before=6)
        photos = [s["photo"] for s in samples if s.get("photo")]
        if photos:
            b.para("Hình ảnh mẫu gửi:", keep_next=True, space_before=6)
            photo_grid(b, doc, photos)
    else:
        _bckq_site_block(cfg, samples, all_rows, b, doc)
    _bckq_results(cfg, samples, all_rows, kqs, qc, b, doc, h2, gdv, out)
    return out


def _bckq_site_block(cfg, samples, all_rows, b, doc):
    if True:
        b.para(f"- Vị trí lấy mẫu và chỉ tiêu thử nghiệm được chỉ định bởi {cfg.get('chi_dinh_bckq') or cfg['witness_vn']}, cụ thể như sau:",
                   keep_next=True)
        t = b.table(1 + len(samples), 4, cfg.get("bckq_site_cols") or [33, 15, 12, 40])
        for j, h in enumerate(["Vị trí thực hiện", "Kí hiệu mẫu", "Thời điểm lấy mẫu", "Chỉ tiêu thử nghiệm"]):
            cell_text(t.rows[0].cells[j], h)
        site = []                                   # chứng thư gộp nhiều mẫu: mỗi mẫu một hàng (cfg bckq_expand_members, 121198)
        for s, rw in zip(samples, all_rows):
            ms = s.get("members") if cfg.get("bckq_expand_members") and s.get("members") else [s]
            site += [(m, ct_full(s, rw)) for m in ms]
        if len(site) != len(samples):
            t._tbl.getparent().remove(t._tbl)
            t = b.table(1 + len(site), 4, [33, 15, 12, 40])
            for j, h in enumerate(["Vị trí thực hiện", "Kí hiệu mẫu", "Thời điểm lấy mẫu", "Chỉ tiêu thử nghiệm"]):
                cell_text(t.rows[0].cells[j], h)
        for i, (s, ct_) in enumerate(site, start=1):
            cell_text(t.rows[i].cells[0], s["vi_tri"], align="left")
            cell_text(t.rows[i].cells[1], s["ky_hieu"])
            cell_text(t.rows[i].cells[2], s.get("time", "-"))
            if s.get("hl_time"):                    # giờ AI suy luận (EXIF ảnh…) -> tô vàng cho GĐV soát (E64, 141523)
                for r_el in t.rows[i].cells[2]._tc.iter(qn("w:r")):
                    _set_hl(r_el)
            cell_text(t.rows[i].cells[3], ct_, align="left")
        if len(site) != len(samples):
            merge_same_vertical(t, 3, 1)
        if cfg.get("bckq_site_merge"):              # gộp ô chỉ tiêu giống nhau, tách ở hàng ngắt trang để trang nào cũng có chữ
            cuts = [1] + [c + 1 for c in cfg["bckq_site_merge"]] + [len(t.rows)]      # (người dùng 02/12/2026, 138952)
            for a_, z_ in zip(cuts, cuts[1:]):
                txt_ = t.cell(a_, 3).text
                if z_ - a_ > 1 and all(t.cell(r, 3).text == txt_ for r in range(a_, z_)):
                    for r in range(a_ + 1, z_):
                        cell_text(t.cell(r, 3), "")
                    cell_text(t.cell(a_, 3).merge(t.cell(z_ - 1, 3)), txt_)
        for extra in cfg.get("bckq_notes", []):
            b.para(extra, space_before=6)
        b.para("- Thông tin về quá trình lấy mẫu niêm phong: -", space_before=6)
        photos = [s["photo"] for s in samples if s.get("photo")]
        if cfg.get("bckq_expand_members"):
            photos = [m["photo"] for s in samples for m in (s.get("members") or [s]) if m.get("photo")]
        if photos and cfg.get("bckq_rotate"):       # ảnh dọc xoay 90° (AGENTS mục 3)
            photos = [_landscape(p) for p in photos]
        if photos:
            b.para("- Hình ảnh vị trí lấy mẫu:", keep_next=True, space_before=6)
            ncol = 1 if len(photos) == 1 else 2         # 1 ảnh: bảng 1 cột -> ảnh giữa trang (người dùng 19/11/2026)
            if len(photos) > 1 and cfg.get("bckq_photo_cols") == 3:   # BCKQ gộp nhiều vị trí: lưới 3 cột 4–5 cm (AGENTS mục 3; 139911)
                ncol = 3
            nrow = (len(photos) + ncol - 1) // ncol
            pt = doc.add_table(rows=nrow, cols=ncol)
            b.emit(pt._tbl)
            set_table_autofit_window(pt)
            for k, ph in enumerate(photos):
                insert_image_to_cell(pt.rows[k // ncol].cells[k % ncol], ph,
                                     width=M.Cm(min(cfg.get("bckq_photo_cm", 7.5), PHOTO_MAX_CM)))   # [Page Blank] 139911
            for r in pt.rows:
                add_cant_split(r)
        nophoto = [s["ky_hieu"] for s in samples if not s.get("photo") and s.get("photo_note")]
        if nophoto:
            b.para(f"- Hình ảnh vị trí lấy mẫu {', '.join(nophoto)}: "
                   f"{next(s['photo_note'] for s in samples if not s.get('photo') and s.get('photo_note'))}",
                   space_before=6)


def _bckq_results(cfg, samples, all_rows, kqs, qc, b, doc, h2, gdv, out):
    b.anchor = gdv
    _keep(h2)
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    if cfg.get("bckq_ref_cert"):                    # kết quả xem tại chứng thư /n (người dùng 23/11/2026, 121198)
        code = f"Q326D{cfg['code6']}"
        refs = []                                   # một dòng mỗi chứng thư (mẫu đã bung theo _cert)
        for s in samples:
            key = s.get("_cert")
            if key not in [r[0] for r in refs]:
                refs.append((key, s.get("_grp") or s.get("ten_bckq") or s["vi_tri"], s.get("_grp_ky") or s["ky_hieu"]))
        for i_, (n_, name_, ky_) in enumerate(refs):
            end = "." if i_ == len(refs) - 1 else ";"
            b.para(f"- {name_}: xem tại hồ sơ {code}/{n_}{end}").alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        # Mẫu liên tục cùng phiếu, cùng ngày gộp 1 dòng "NU1 đến NU22 … .01 đến .22" (AGENTS mục 7, 11/12/2026)
        from Core.Tools.kqtn_ref import kqtn_ref_lines
        done_ref, run = set(), []

        def flush():
            for line in kqtn_ref_lines(run):
                b.para(line).alignment = WD_ALIGN_PARAGRAPH.LEFT
            run.clear()
        for s, kq in zip(samples, kqs or [None] * len(samples)):   # chưa có KQTN: vẫn ghi dòng "………"
            if s.get("bckq_ref"):                   # mẫu không gửi PTN (vd đo ồn 138167): một dòng viện dẫn riêng
                flush()
                if s["bckq_ref"] not in done_ref:
                    done_ref.add(s["bckq_ref"])
                    b.para(s["bckq_ref"]).alignment = WD_ALIGN_PARAGRAPH.LEFT
                continue
            # phiếu chưa ký: không tự điền ngày (ngày suy từ hạn thử nghiệm) — 143325, 14/12/2026
            run.append((s["ky_hieu"], kq["so_phieu"] if kq else None,
                        None if (kq or {}).get("chua_ky") else (kq or {}).get("ngay")))
        flush()
    for q in qc:
        qn_ = re.sub(r"^(?i:mẫu)\s+", "", q['ten_mau'].split('-')[-1].strip())   # "Mẫu QC" -> "QC"
        b.para(f"- KQTN mẫu {qn_} (mẫu kiểm soát chất lượng): xem tại phiếu KQTN "
               f"số {q['so_phieu']} ngày {q['ngay'] or PLACEHOLDER}.").alignment = WD_ALIGN_PARAGRAPH.LEFT
    if qc and cfg.get("qc_note"):                    # câu nhận xét mẫu QC người dùng ghi (146198, 04/12/2026)
        b.para(cfg["qc_note"]).alignment = WD_ALIGN_PARAGRAPH.LEFT
    fsamples = ([m for s in samples for m in (s.get("members") or [s])] if cfg.get("bckq_expand_members")
                else samples)
    fcols = [k for k in ("pH", "Nhiệt độ", "Clo dư", "Clo dư tự do", "TDS", "DO", "Mùi", "Độ dẫn điện")
             if any(k in s.get("field", {}) for s in fsamples)]
    if fcols and not cfg.get("bckq_ref_cert"):      # chỉ ghi số hồ sơ, không ghi kết quả đo (người dùng 25/11/2026, 121198)
        b.para("- Kết quả đo tại hiện trường:", keep_next=True, space_before=3)
        heads = {"pH": "pH", "Nhiệt độ": "Nhiệt độ [°C]", "Clo dư": "Clo dư [mg/L]", "Clo dư tự do": "Clo dư tự do [mg/L]",
                 "TDS": "TDS [mg/L]", "DO": "DO [mg/L]", "Mùi": "Mùi", "Độ dẫn điện": "Độ dẫn điện [µS/cm]"}
        fs = [s for s in fsamples if s.get("field")]
        t = b.table(1 + len(fs) + 1, 1 + len(fcols), [20] + [80 / len(fcols)] * len(fcols))
        cell_text(t.rows[0].cells[0], "Kí hiệu mẫu")
        for j, k in enumerate(fcols, start=1):
            cell_text(t.rows[0].cells[j], heads[k])
        for i, s in enumerate(fs, start=1):
            cell_text(t.rows[i].cells[0], s["ky_hieu"])
            for j, k in enumerate(fcols, start=1):
                cell_text(t.rows[i].cells[j], s["field"].get(k, "-"))
                if s.get("hl_field") and k in s["field"]:
                    for r_el in t.rows[i].cells[j]._tc.iter(qn("w:r")):
                        _set_hl(r_el)
        cell_text(t.rows[-1].cells[0], "Thiết bị sử dụng")
        for j, k in enumerate(fcols, start=1):
            dev = cfg.get("field_devices", {}).get(k, "-")
            cell_text(t.rows[-1].cells[j], dev, italic=dev != "-")
        trs_ = t._tbl.findall(qn("w:tr"))
        # bảng > 4 mẫu được ngắt trang: chỉ giữ liền tiêu đề + 2 dòng đầu, 2 dòng cuối (AGENTS mục 3; 139920;
        # 132930 08/12/2026: 9 mẫu giữ cả khối -> trang 4 BCKQ trống 22% [Page Blank])
        _keep_rows(t._tbl, trs_[:-1] if len(trs_) <= 6 else trs_[:2] + trs_[-3:-1])
    ev = [(sm, rw) for sm, rw, kq in zip(samples, all_rows, kqs) if kq and sm.get("limits")]
    # mẫu không có mức (vd hồ thu gom 141523, người dùng 08/12/2026) không đánh giá, các mẫu còn lại vẫn đánh giá
    n_lim = sum(1 for sm in samples if sm.get("limits"))
    if ev and len(ev) == n_lim:                     # đủ KQTN + có mức -> Đánh giá theo từng mẫu, khớp TBKQ (AGENTS mục 7)
        b.para("Đánh giá:", keep_next=True, space_before=6)
        groups = []                                 # cfg bckq_group_eval: gom mẫu cùng kết luận (138952 32 giếng, 02/12/2026)
        for sm, rw in ev:
            key_ = (sm.get('bckq_std') or sm.get('standard_vn', '').split(' - ')[0] or 'mức quy định', eval_lines(rw, sm))
            hit = next((g for g in groups if g[0] == key_), None) if cfg.get("bckq_group_eval") else None
            if hit:
                hit[1].append(sm['ky_hieu'])
            else:
                groups.append((key_, [sm['ky_hieu']]))
        for (std_, lines_), kys in groups:
            b.para(f"- Mẫu {', '.join(kys)} so với {std_}:", keep_next=True)
            for k_, (w, kind_, txt) in enumerate(lines_):
                # thụt 1 cm + tab 6,5 cm (tab đầu dòng cũ nhảy tới 5,5 cm -> dòng lùi sâu, ":" lệch — 139329, 01/12/2026)
                # khối một mẫu không chẻ qua trang (149070, 09/12/2026: "không đạt" cuối trang 2, "đạt" đầu trang 3)
                b.para(f"+ {w} {kind_}\t: {txt}", indent_cm=1.0, tab_cm=6.5, keep_next=k_ < len(lines_) - 1)
    else:
        b.para("Đánh giá: -", keep_next=True, space_before=6)
    from Core.Tools.kqtn_late import tre_han_text
    b.para("Gửi mẫu thử nghiệm:", bold=True, keep_next=True, space_before=6)
    got = [k for k in kqs if k] + list(qc)
    if got:
        # phiếu gộp (kqtn_gop: "MTTN….01 và MTTN….03") -> tách từng số phiếu
        got = [dict(k, so_phieu=sp.strip()) for k in got for sp in k["so_phieu"].split(" và ")]
        roots = sorted({k["so_phieu"].split(".")[0] for k in got})
        # phiếu chưa ký số không in ngày (137824 QC MTTN26023052, 09/12/2026) -> chưa biết ngày KQTN muộn nhất: "………"
        undated = [k["so_phieu"] for k in got if not k.get("ngay")]
        if undated:
            print(f"[CẢNH BÁO] [KQTN] phiếu không có ngày (chưa ký số?): {', '.join(undated)} -> ngày KQTN để {PLACEHOLDER}")
        kq_date = PLACEHOLDER if undated else \
            max(got, key=lambda k: datetime.datetime.strptime(k["ngay"], "%d/%m/%Y"))["ngay"]
        send = min((k["ngay_nhan_mau"] for k in got if k["ngay_nhan_mau"]),
                   key=lambda x: datetime.datetime.strptime(x, "%d/%m/%Y"), default=PLACEHOLDER)
        parts = []                                  # mỗi số phiếu gốc một nhóm đuôi (139329: MTTN … + VSTN …)
        for rt in roots:
            sl = ["." + k["so_phieu"].split(".")[1] for k in sorted(got, key=lambda x: x["so_phieu"])
                  if "." in k["so_phieu"] and k["so_phieu"].split(".")[0] == rt]   # 1 mẫu: không đuôi (137037)
            lien = len(sl) > 10 and int(sl[-1][1:]) - int(sl[0][1:]) == len(sl) - 1   # > 10 phiếu liền số: ".01 – .20"
            subs = f"{sl[0]} – {sl[-1]}" if lien else ", ".join(sl)
            parts.append(f"{rt} ({subs})" if subs else rt)
        so = ", ".join(parts)
    else:
        kq_date = send = so = PLACEHOLDER
    if got and any(k.get("chua_ky") for k in got):  # phiếu "đang xử lý" chưa ký -> ngày KQTN / yêu cầu cấp để trống, tô vàng
        print("[KQTN] phiếu chưa ký -> ngày KQTN, ngày yêu cầu cấp để '………' tô vàng")   # (người dùng 10/12/2026)
        kq_date = PLACEHOLDER
    samp = cfg.get("send_date") or (cfg.get("dates") or [None])[0]
    if samp:                                        # ngày gửi mẫu LUÔN = ngày lấy mẫu theo BBLM (AGENTS mục 13, người dùng chốt
        send = samp                                 # 11/12/2026 — thay quy tắc 18/11 "biên bản gửi mẫu / ngày nhận mẫu KQTN")
    # ngày yêu cầu cấp KQTN = ngày KQTN (người dùng 26–27/11/2026, kể cả khi PYC thử nghiệm có ngày dự kiến)
    # "kqtn" mà chưa có phiếu (bản khung) -> để trống, tô vàng (người dùng 09/12/2026, 151462) — trước in nguyên chữ "kqtn"
    rd = cfg.get("req_date")
    req = ((kq_date if rd in (None, "kqtn") else rd) if got else (None if rd == "kqtn" else rd)) or PLACEHOLDER
    for line in (f"Phiếu KQTN số {so} ngày {kq_date}", f"Ngày gửi mẫu\t: {cfg.get('send_text') or send}",
                 f"Ngày yêu cầu cấp KQTN\t: {req}", f"Ngày nhận KQTN\t: {kq_date}"):
        b.para(line, keep_next=True, tab_cm=5.5)
    if "tre_han" in cfg:                            # người dùng chốt riêng (vd để trống, tô vàng)
        b.para(f"KQTN có trễ hạn so với yêu cầu của GĐV hay không? {cfg['tre_han']}")
    elif got and PLACEHOLDER not in req and PLACEHOLDER not in kq_date and PLACEHOLDER not in send:
        b.para(f"KQTN có trễ hạn so với yêu cầu của GĐV hay không? {tre_han_text(kq_date, send, req, PLACEHOLDER)}")
    else:
        b.para(f"KQTN có trễ hạn so với yêu cầu của GĐV hay không? {PLACEHOLDER}")
    for p in doc.paragraphs:
        if p.text.strip().startswith(("Báo cáo của GĐV", "Gửi mẫu thử nghiệm")):
            p.paragraph_format.keep_with_next = True
    _highlight_ph(doc)
    highlight_text(doc, list(cfg.get("highlight", [])) + [h for s in samples for h in s.get("highlight", [])]
                   + list(cfg.get("highlight_bckq", [])))   # chỉ BCKQ (vd ngày gửi mẫu, trễ hạn — 131229)
    if cfg.get("no_highlight"):                     # người dùng bỏ tô vàng tất cả (135228, 20/11/2026)
        for h in list(doc.element.body.iter(qn("w:highlight"))):
            h.getparent().remove(h)
    _bckq_tail_together(doc)
    doc.save(out)
    print(f"[nuoc_common] BCKQ -> {os.path.relpath(out, WORKSPACE)}")
    return out


def _bckq_tail_together(doc):
    """Khối 'Báo cáo của GĐV' cuối BCKQ: bỏ khoảng sau đoạn, 'Ngày báo cáo' đi liền 'Người báo cáo'
    (138944, 30/11/2026: dòng 'Người báo cáo' rớt một mình sang trang 3)."""
    ps = doc.paragraphs
    i0 = next((i for i, p in enumerate(ps) if p.text.strip().startswith("Báo cáo của GĐV")), None)
    if i0 is None:
        return
    for p in ps[i0 + 1:]:
        if p.text.strip():
            p.paragraph_format.space_after = 0
        if p.text.strip().startswith("Ngày báo cáo"):
            p.paragraph_format.keep_with_next = True


# ---------------------------------------------------------------------------
def find_kqtn(cfg):
    """{ký hiệu mẫu (đuôi tên mẫu KQTN): dict}, [mẫu QC / blank]."""
    files = sorted(set(glob.glob(os.path.join(WORKSPACE, "Input", cfg["code6"], "**", "KQ-*.pdf"), recursive=True)))
    by, qc = {}, []
    seen, seen_qc = set(), set()
    for f in files:
        if cfg["code6"] not in os.path.basename(f) or os.path.basename(f) in seen:
            continue                                      # cùng file KQTN chép ở 2 thư mục (134486, 20/11/2026)
        seen.add(os.path.basename(f))
        for k in read_kqtn_all(f):                        # file gộp nhiều phiếu (134486) -> từng phiếu
            if k["so_phieu"] in cfg.get("kqtn_map", {}):    # tên mẫu KQTN không có ký hiệu (vd 138139 "Nước thải")
                key_ = cfg["kqtn_map"][k["so_phieu"]]
                if key_ == "QC":                          # mẫu QC trùng tên mẫu thật (138944 .02 "… - NT")
                    if k["so_phieu"] not in seen_qc:
                        seen_qc.add(k["so_phieu"])
                        qc.append(k)
                else:
                    by[key_] = k
                continue
            tail = k["ten_mau"].split("-")[-1].strip()
            if tail.upper().startswith(("QC", "BLANK", "TB")) or re.search(r"\bQC\b", tail.upper()):   # "MẪU QC"
                if k["so_phieu"] not in seen_qc:
                    seen_qc.add(k["so_phieu"])
                    qc.append(k)
            else:
                by[tail] = k
    for key_, parts in (cfg.get("kqtn_gop") or {}).items():   # {mẫu: [phiếu A, phiếu B]} -> 1 chứng thư gộp các phiếu
        got = [by.pop(p) for p in parts if p in by]        # (141523 NSH nhóm A + B, 02/12/2026; YAML 08/12/2026)
        if len(got) != len(parts):
            print(f"[kqtn_gop] {key_}: có {len(got)}/{len(parts)} phiếu {parts} -> chưa gộp")
            for g in got:
                by[cfg["kqtn_map"].get(g["so_phieu"], g["so_phieu"])] = g
            continue
        m = dict(got[0])
        m["rows"] = [r for g in got for r in g["rows"]]
        m["ngay"] = max((g["ngay"] for g in got), key=lambda x: x[6:] + x[3:5] + x[:2])
        m["so_phieu"] = " và ".join(g["so_phieu"] for g in got)
        by[key_] = m
    drop = cfg.get("kqtn_drop_groups")              # regex tên dòng nhóm cần bỏ, cấu tử lên 1 cấp (138952: phiếu M có
    if drop:                                        # "Dư lượng thuốc BVTV họ chlor hữu cơ", phiếu N không -> cùng khuôn)
        import copy
        for key_, k in list(by.items()):
            k = dict(k)
            rows_, in_grp = [], False
            for r in k["rows"]:
                if r.level == 0:
                    in_grp = bool(re.search(drop, r.name, re.I)) and r.result.strip() == "-"
                    if in_grp:
                        continue
                if in_grp:
                    r = copy.copy(r)
                    r.level -= 1
                rows_.append(r)
            k["rows"] = rows_
            by[key_] = k
    for k in by.values():                           # "1Hàm lượng 4,4’-DDD" (STT cấu tử con dính tên, 138952) -> bỏ số
        for r in k["rows"]:
            if r.level >= 1:
                r.name = re.sub(r"^\d(?=[^\d\s,.’'])", "", r.name)
    return by, qc


def apply_methods(rows, methods, label=""):
    """Ghi đè cột Phương pháp theo bảng {tên chỉ tiêu: phương pháp} (tên khớp nguyên văn, rồi theo short_name). Không đổi
    khi một bên là đo / cảm quan hiện trường còn bên kia là phòng thí nghiệm (vd TDS tháng trước đo hiện trường, tháng
    này KQTN SMEWW 2540C) — in cảnh báo để soát."""
    by_short = {short_name(k): v for k, v in methods.items()}
    for r in rows:
        if r.get("group"):
            continue
        m = methods.get(r["name"]) or by_short.get(short_name(r["name"]))
        if not m or m == r["method"]:
            continue
        field_new, field_old = m.startswith(("Đo tại", "Cảm quan")), r["method"].startswith(("Đo tại", "Cảm quan"))
        if field_new != field_old:
            print(f"[methods] {label} {r['name']}: giữ '{r['method']}' (chứng thư cũ '{m}' khác loại đo)")
            continue
        print(f"[methods] {label} {r['name']}: '{r['method']}' -> '{m}'")
        r["method"] = m


def split_edoc(cfg):
    """Tách Edoc từ scan (AGENTS mục 8A; người dùng yêu cầu 08/12/2026: "Thêm bước tách Edoc cho nước").
    cfg ``edoc``: không khai -> tự gom scan ở gốc ``Input\\<6 số>`` (``scan_splitter.split_root_scans``: BBLM, PYC,
    YCTN, báo giá, Payment…; bỏ phiếu KQTN); ``{BBLM: [[file, [trang]]], Ghi Chep: [...], Khac: [...]}`` -> tách tay
    theo trang (``write_edoc``, như bộ dựng tủ); ``false`` -> bỏ bước này. Lỗi không dừng việc dựng chứng thư."""
    edoc = cfg.get("edoc")
    if edoc is False:
        return None
    inp = os.path.join(WORKSPACE, "Input", cfg["code6"])
    try:
        from Core.Tools import scan_splitter
        if isinstance(edoc, dict):
            return scan_splitter.write_edoc(inp, cfg["code6"], {k: [(os.path.normpath(f), p) for f, p in v]
                                                                for k, v in edoc.items()})
        return scan_splitter.split_root_scans(inp, cfg["code6"])
    except Exception as e:                           # OCR / file scan đang mở… -> vẫn dựng TBKQ, QA báo [Edoc Missing]
        print(f"[CẢNH BÁO] [Edoc] {cfg['code6']}: không tách được Edoc ({type(e).__name__}: {e})")
        return None


def run(cfg, pdf=False, only=None):
    global KPH_LOD
    KPH_LOD = bool(cfg.get("kph_lod"))
    split_edoc(cfg)
    clo_nen_mau(cfg)                                # clo dư nền mẫu đục / có màu -> '-' + ghi chú (14/12/2026)
    by, qc = find_kqtn(cfg)
    for s_ in cfg["samples"]:                       # viết tắt trong tên vị trí (KV -> Khu vực, 20/11/2026) — AGENTS mục 15
        for d_ in [s_] + list(s_.get("members") or []):
            if isinstance(d_.get("vi_tri"), str):
                d_["vi_tri"] = re.sub(r"\bKV\b", "Khu vực", d_["vi_tri"])
    multi = len(cfg["samples"]) > 1
    kqs, all_rows, docs = [], [], []
    dates = []
    for s in cfg["samples"]:
        if s.get("rows") is not None:               # chứng thư tự khai hàng kết quả (vd tiếng ồn 138167, 30/11/2026)
            kqs.append(None)
            all_rows.append([dict(dict(unit="", method="", loq=False, group=False, vim=False), **r) for r in s["rows"]])
            continue
        if "field_tbkq" not in s and (s.get("params") or s.get("draft")):
            ps = s.get("params") or params_from_draft(s["draft"])
            s["field_tbkq"] = [_field_key(n) for n, _u, m in ps if m.startswith(("Đo tại hiện trường", "Cảm quan"))
                               and _field_key(n) in s.get("field", {})]
        if s.get("members"):                        # chứng thư gộp nhiều mẫu: mỗi mẫu một cột kết quả
            mk = [by.get(m.get("kqtn_key", m["ky_hieu"])) for m in s["members"]]
            if all(mk):
                kqs.append(mk)
                all_rows.append(_shape_rows(s, member_rows(s, mk)))   # đổi tên / thứ tự theo form cả bảng nhiều mẫu
                dates += [k["ngay"] for k in mk]
            else:                                   # chưa đủ KQTN -> khung
                kqs.append(None)
                all_rows.append(group_rows(s))
            continue
        kq = by.get(s["kqtn_key"])
        kqs.append(kq)
        rows = (field_rows(s) + kqtn_rows(kq)) if kq else placeholder_rows(s)
        if kq and s.get("kq_extra"):                # phiếu KQTN bổ sung đọc tay (vd .S1 E. coli 132930, 08/12/2026):
            rows += [dict(name=e[0], unit=unit_fmt(e[1]), method=e[2], result=e[3], loq=False, vim=True, group=False)
                     for e in s["kq_extra"]]        # [[tên, đơn vị, phương pháp, kết quả], …]
        if kq and s.get("methods"):                 # phương pháp theo chứng thư cũ cùng khách (người dùng 25/11/2026, 139584)
            apply_methods(rows, s["methods"], s.get("ky_hieu", ""))
        if kq and s.get("ket_qua_ghi_de"):          # {tên chỉ tiêu: kết quả} — cách ghi người dùng sửa tay trên Z (vd vi sinh
            want = {short_name(k): v for k, v in s["ket_qua_ghi_de"].items()}   # "75" thay "7,5 × 10¹", 141523 08/12/2026)
            for r in rows:
                v = s["ket_qua_ghi_de"].get(r["name"]) or want.get(short_name(r["name"]))
                if v is not None and not r.get("group"):
                    print(f"[ket_qua_ghi_de] {s.get('ky_hieu', '')} {r['name']}: '{r['result']}' -> '{v}'")
                    r["result"] = str(v)
        rows = _shape_rows(s, rows) if kq else _shape_rows(dict(s, rename=None), rows)
        all_rows.append(rows)
        if kq:
            dates.append(kq["ngay"])
    if not cfg.get("keep_cert_date"):                # ngày ban hành = ngày dựng, kể cả có KQTN (AGENTS mục 2, 01/12/2026)
        from Core.Models import issue_date
        cfg["cert_date"] = issue_date()
    cert_of = {}                                    # vị trí mẫu -> số chứng thư (form gốc)
    for pos, (s, rows) in enumerate(zip(cfg["samples"], all_rows), start=1):
        # cfg cert_by_key: số chứng thư = số của ký hiệu mẫu (N9 -> /9, bỏ trống số của mẫu không lấy được — người
        # dùng chốt 16/11/2026, 139925 / 140067); số khác thứ tự -> tô vàng
        n = s.get("cert_no") or (int(re.sub(r"\D", "", s["kqtn_key"])) if cfg.get("cert_by_key") else pos)
        s["_hl_cert"] = s["hl_cert"] if "hl_cert" in s else n != pos   # hl_cert=False: số đã chốt (139329 /3–/6)
        if only and n not in only:
            continue
        docs.append(build_tbkq(cfg, n if multi else None, s, rows))
        cert_of[pos - 1] = n if multi else None
        if cfg.get("en") or s.get("en"):           # chứng thư Việt - Anh (PYC mục 15 / người dùng chốt)
            docs.append(build_tbkq(cfg, n if multi else None, s, rows, is_en=True))
    # QUY TẮC FORM GỐC (AGENTS mục 13, người dùng chốt 10/12/2026): thư mục hồ sơ có form GĐV để sẵn -> điền TBKQ vào
    # form (giữ tên, thứ tự, số dòng, cột, giới hạn của form; chỉ thay Kết quả / Phương pháp) và BCKQ dùng tên + giới hạn
    # theo form. cfg["form_goc"]: None = tự tìm (Core/Tools/form_goc.py), False = tắt, {n | '*': form} = chỉ định.
    fg_cfg = cfg.get("form_goc")
    if fg_cfg is not False:
        if fg_cfg is None:
            from Core.Tools.form_goc import find_forms
            fg_cfg = find_forms(os.path.join(WORKSPACE, "Input", cfg["code6"]), cfg["code6"])
        if fg_cfg:
            from fill_form_ketqua import apply_forms
            yctn_of = {}                            # bộ chỉ tiêu YCTN (PYC) của từng chứng thư: params / draft / yctn
            for k_, s_ in enumerate(cfg["samples"]):
                try:
                    ps_ = s_.get("yctn") or s_.get("params") or (params_from_draft(s_["draft"]) if s_.get("draft") else None)
                except Exception:
                    ps_ = None
                if ps_:
                    yctn_of[cert_of.get(k_)] = [x if isinstance(x, str) else x[0] for x in ps_]
            fmaps = apply_forms(cfg, docs, fg_cfg, yctn_of)
            for k_, (s_, rows_) in enumerate(zip(cfg["samples"], all_rows)):
                mp = fmaps.get(cert_of.get(k_, "_"))
                if not mp or s_.get("members"):
                    continue
                s_["rename"] = [(b.lower(), f) for b, f, _l in mp if b] + list(s_.get("rename") or [])
                s_["order"] = [f for _b, f, _l in mp]
                lims = dict(s_.get("limits") or {})
                for _b, f, l_ in mp:
                    if l_ and re.sub(r"[\s\-–—]", "", l_) and f not in lims:
                        lims[f] = re.sub(r"\s*[⁽(]\s*\d\s*[⁾)]\s*$", "", l_).strip()
                s_["limits"] = lims
                all_rows[k_] = _shape_rows(s_, rows_)
    fs, fr, fk = [], [], []                         # BCKQ liệt kê từng mẫu (bung chứng thư gộp)
    for pos_, (s, rows, kq) in enumerate(zip(cfg["samples"], all_rows, kqs), start=1):
        for m in (s.get("members") or [s]):
            fs.append(dict(m, chi_tieu=m.get("chi_tieu") or s.get("chi_tieu"), _cert=s.get("cert_no") or pos_,
                           _grp=s.get("ten_bckq") or s["vi_tri"], _grp_ky=s["ky_hieu"]) if s.get("members")
                      else dict(m, _cert=m.get("cert_no") or pos_))
            fr.append(rows)
            fk.append(kq[s["members"].index(m)] if isinstance(kq, list) else kq)
    if not only or 999 in only:                     # --only n: chỉ dựng / xuất đúng chứng thư /n, không đụng BCKQ
        docs.insert(0, build_bckq(dict(cfg, samples=fs), fr, fk, qc))   # (141523 08/12/2026: --only 37,38 từng dựng
    else:                                           # lại BCKQ + xuất PDF cả 39 chứng thư); thêm 999 để dựng BCKQ
        print("[--only] bỏ qua BCKQ (thêm 999 vào --only, hoặc --bckq, để dựng lại BCKQ)")
    if pdf:
        from Core.Exporters.pdf_exporter import PDFExporter
        PDFExporter(make_dossier(cfg, None, None, False)).export_files(docs)
    report = []
    for p in docs:
        res = check_single_docx(p, code=f"Q326D{cfg['code6']}")
        report.append((res.get("status"), os.path.relpath(p, WORKSPACE), res.get("issues", [])))
    print("\n===== QA =====")
    for st, p, issues in report:
        print(f"  {st}\t{p}")
        for i in issues:
            print(f"      - {i}")
    return docs
