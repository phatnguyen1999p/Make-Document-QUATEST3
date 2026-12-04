# -*- coding: utf-8 -*-
r"""
BBLM (BM3030.02) hồ sơ Q326D143867 — Công ty Cổ phần Cấp thoát nước Phú Yên — đợt 6 (danh sách KH: đợt 8, tháng 12/2026).

Nguồn (chỉ đọc):
  - `D:\SYSTEM\Desktop\Q326D143867 - Cấp nước Phú Yên - Đợt 6\PYC.pdf` — PYC thử nghiệm Q326C151881 (MTTN26023208), ngày nhận
    26/11/2026, dự kiến trả 11/12/2026; 07 mẫu nước mặt (50 thông số, QCVN 08:2023/BTNMT), 11 mẫu nước dưới đất (41 thông số,
    QCVN 09:2023/BTNMT); "hiện trường 2 -> 4/12/2026"; trang 4 danh sách mẫu + địa chỉ nhà máy (mục I nước sạch gạch bỏ).
  - BBLM cũ `Z:\...\Q326D110622 - Cấp nước Phú Yên - Nước mặt, nước giếng - Đợt 4\Q326D110622 - Thực hiện\
    110622 - BIên bản giám định hiện trường.docx` — làm khung (bố cục, đơn vị yêu cầu, chi tiết vị trí nhà máy).

Yêu cầu người dùng (28/11/2026): "Dựa trên PYC và BBLM cũ hãy tạo giúp mình một BBLM mới với số hồ sơ 143867 mỗi mẫu hãy thể
hiện đo lặp lại chỉ tiêu hiện trường".

Suy luận của AI (cần người dùng xác nhận):
  1. Đo lặp 2 lần mỗi mẫu + dòng trung bình (cột "Lần đo" 1, 2, TB — người dùng chốt 28/11/2026); nước mặt đo pH/nhiệt độ + DO (như BBLM 129107), nước dưới đất pH/nhiệt độ + TDS.
  2. Mã QR = MTTN26023208.01 – .18 theo thứ tự danh sách PYC (nước mặt .01 – .07, nước dưới đất .08 – .18).
  3. Ngày PYC & nhận TĐ/GĐ = 26/11/2026 (ngày nhận trên PYC thử nghiệm).
  4. Mỗi nhà máy nước mặt 1 mẫu (PYC 07 mẫu) — BBLM 110622 lấy 2 mẫu (1), (2) mỗi nhà máy.

Chạy:  python bblm_143867.py
"""
import copy
import os
import sys

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

WS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, WS)
from Core.Tools.equipment_names import eq            # noqa: E402

SRC = (r"Z:\9.NV2 - MOI TRUONG\1.Ho So Moi Truong\2026\0.VIMCERTS078\Q326D110622 - Cấp nước Phú Yên - Nước mặt, nước giếng"
       r" - Đợt 4\Q326D110622 - Thực hiện\110622 - BIên bản giám định hiện trường.docx")
OUT = r"D:\SYSTEM\Desktop\Q326D143867 - Cấp nước Phú Yên - Đợt 6\143867 - Biên bản giám định hiện trường.docx"
CODE, PYC_DATE, LAB = "Q326D143867", "26/11/2026", "MTTN26023208"
REPEAT = 3
T = "tỉnh Đắk Lắk"
SURFACE = [
    ("Nước mặt nhà máy nước Tuy Hòa", f"07 Hải Dương, phường Tuy Hòa, {T}"),
    ("Nước mặt nhà máy nước Vũng Rô", f"Thôn Vũng Rô, xã Hòa Xuân, {T}"),
    ("Nước mặt nhà máy nước Sông Hinh", f"Nhà máy nước Hai Riêng: Buôn Krông, xã Sông Hinh, {T}"),
    ("Nước mặt nhà máy nước Sơn Hòa",
     f"Khu xử lý đồi Hòn Ngang - Nhà máy nước Củng Sơn: Thôn Trung Hòa, xã Sơn Hòa, {T}"),
    ("Nước mặt nhà máy nước Tuy An", f"Thôn Trường Xuân, xã Tuy An Bắc, {T}"),
    ("Nước mặt nhà máy nước Sông Cầu", f"Thôn Long Bình, phường Sông Cầu, {T}"),
    ("Nước mặt nhà máy nước Đông Bắc Sông Cầu", f"Thôn Bình Thạnh, xã Xuân Cảnh, {T}"),
]
PH = f"Thôn Định Thọ 1, xã Phú Hòa 1, {T}"
DX = f"Trường Chinh, thôn Long Thăng, xã Đồng Xuân, {T}"
SC = f"Thôn Long Bình, phường Sông Cầu, {T}"
GROUND = ([(f"Nước dưới đất Nhà máy nước Phú Hòa (Giếng {g})", PH) for g in (2, 3, 4)]       # tên theo PYC (28/11/2026)
          + [(f"Nước dưới đất Nhà máy nước Đồng Xuân (Giếng {g})", DX) for g in (1, 2, 3, 4)]
          + [(f"Nước dưới đất Nhà máy nước Sông Cầu (Giếng {g})", SC) for g in (1, 2, 3, 4)])
LAN = ["1", "2", "TB"]       # người dùng 28/11/2026: "chỉ cần đo 2 lần, 3 sẽ là TB"


def set_text(tc, text):
    """Ghi chữ vào ô, giữ định dạng run đầu tiên; xóa các đoạn / run thừa."""
    ps = tc.findall(qn("w:p"))
    for p in ps[1:]:
        tc.remove(p)
    p = ps[0]
    runs = p.findall(qn("w:r"))
    if not runs:
        r = OxmlElement("w:r"); p.append(r); runs = [r]
    for r in runs[1:]:
        p.remove(r)
    r = runs[0]
    for t in r.findall(qn("w:t")):
        r.remove(t)
    lines = text.split("\n")
    t = OxmlElement("w:t"); t.set(qn("xml:space"), "preserve"); t.text = lines[0]; r.append(t)
    for line in lines[1:]:            # mỗi dòng một đoạn (ngắt w:br trong ô căn đều làm giãn chữ)
        p2 = copy.deepcopy(p)
        p2.find(qn("w:r")).find(qn("w:t")).text = line
        p.addnext(p2); p = p2


def set_para(p, text):
    runs = p.findall(qn("w:r"))
    for r in runs[1:]:
        p.remove(r)
    r = runs[0]
    for t in r.findall(qn("w:t")):
        r.remove(t)
    t = OxmlElement("w:t"); t.set(qn("xml:space"), "preserve"); t.text = text; r.append(t)


def tcpr(tc):
    pr = tc.find(qn("w:tcPr"))
    if pr is None:
        pr = OxmlElement("w:tcPr"); tc.insert(0, pr)
    return pr


def set_w(tc, w):
    tcpr(tc).find(qn("w:tcW")).set(qn("w:w"), str(w))


def vmerge(tc, restart):
    pr = tcpr(tc)
    old = pr.find(qn("w:vMerge"))
    if old is not None:
        pr.remove(old)
    vm = OxmlElement("w:vMerge")
    if restart:
        vm.set(qn("w:val"), "restart")
    w = pr.find(qn("w:tcW")); gs = pr.find(qn("w:gridSpan"))
    (gs if gs is not None else w).addnext(vm)


TIME_COL, TIME_W, LAN_W = 7, 1134, 850          # cột "Thời gian" 1984 -> 1134 + cột "Lần đo" 850 (giữ tổng bề rộng)


def build_table(tbl, samples, field_heads, qr_start):
    grid = tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
    grid[TIME_COL].set(qn("w:w"), str(TIME_W))
    g = copy.deepcopy(grid[TIME_COL]); g.set(qn("w:w"), str(LAN_W)); grid[TIME_COL].addnext(g)
    trs = tbl.findall(qn("w:tr"))
    h0, h1, tmpl = trs[0], trs[1], trs[2]
    # dòng tiêu đề 1: "Thời gian" hẹp lại; "Đo nhanh hiện trường" thêm 1 cột
    c0 = h0.findall(qn("w:tc"))
    set_w(c0[6], TIME_W)
    tcpr(c0[7]).find(qn("w:gridSpan")).set(qn("w:val"), "3")
    set_w(c0[7], int(tcpr(c0[7]).find(qn("w:tcW")).get(qn("w:w"))) + LAN_W)
    # dòng tiêu đề 2: thêm ô "Lần đo", đổi tên chỉ tiêu đo nhanh
    c1 = h1.findall(qn("w:tc"))
    set_w(c1[7], TIME_W)
    lan = copy.deepcopy(c1[8]); set_w(lan, LAN_W); set_text(lan, "Lần đo"); c1[7].addnext(lan)
    for tc, head in zip(c1[8:], field_heads):
        set_text(tc, head)
    for tr in trs[2:]:
        tbl.remove(tr)
    for i, (name, addr) in enumerate(samples):
        for k in range(REPEAT):
            tr = copy.deepcopy(tmpl)
            tr.find(qn("w:trPr")).find(qn("w:trHeight")).set(qn("w:val"), "397")
            cs = tr.findall(qn("w:tc"))
            set_w(cs[TIME_COL], TIME_W)
            lan = copy.deepcopy(cs[8]); set_w(lan, LAN_W); cs[TIME_COL].addnext(lan)
            set_text(lan, LAN[k])
            vals = [f"{i + 1:02d}", name, addr, "Nước mặt" if field_heads[1].startswith("DO") else "Nước dưới đất",
                    "x", "x", f"{LAB}.{qr_start + i:02d}", ""]
            for j, tc in enumerate(cs[:8]):
                set_text(tc, vals[j] if k == 0 else "")
                vmerge(tc, k == 0)
            for tc in cs[8:]:
                set_text(tc, "")
            tbl.append(tr)
        # giữ 3 dòng của một mẫu trên cùng trang
        for tr in tbl.findall(qn("w:tr"))[-REPEAT:]:
            pr = tr.find(qn("w:trPr"))
            if pr.find(qn("w:cantSplit")) is None:
                pr.append(OxmlElement("w:cantSplit"))
            for p in tr.iter(qn("w:p")):
                ppr = p.find(qn("w:pPr"))
                if ppr is None:
                    ppr = OxmlElement("w:pPr"); p.insert(0, ppr)
                if tr is not tbl.findall(qn("w:tr"))[-1] and ppr.find(qn("w:keepNext")) is None:
                    ppr.insert(0, OxmlElement("w:keepNext"))


def main():
    d = docx.Document(SRC)
    t0, t1, t_sur, t_gnd = (t._tbl for t in d.tables[:4])
    set_text(t0.findall(qn("w:tr"))[0].findall(qn("w:tc"))[1], CODE)
    rows = t1.findall(qn("w:tr"))
    c = rows[0].findall(qn("w:tc")); set_text(c[1], CODE); set_text(c[3], PYC_DATE)
    set_text(rows[4].findall(qn("w:tc"))[2],
             "Nhà máy nước Tuy Hòa, Vũng Rô, Sông Hinh, Sơn Hòa, Tuy An, Sông Cầu, Đông Bắc Sông Cầu, Phú Hòa, Đồng Xuân\n"
             f"Công ty Cổ phần Cấp thoát nước Phú Yên, số 05 Hải Dương, phường Tuy Hòa, {T}")
    set_text(rows[6].findall(qn("w:tc"))[2],
             "\n".join(eq(k).name_vn for k in ("hanna_hi98190", "hanna_hi98192", "hanna_hi9142")))
    set_text(rows[7].findall(qn("w:tc"))[2], "QUATEST 3 3030:2025, N2.TC.N.04, N2.TC.N.05")
    # mục quá trình thực hiện: dòng chấm đầu tiên -> ghi chú đo lặp
    for p in rows[8].iter(qn("w:p")):
        if "".join(x.text or "" for x in p.iter(qn("w:t"))).startswith("……"):
            set_para(p, f"- Các chỉ tiêu đo nhanh tại hiện trường (pH, nhiệt độ, DO, TDS) được đo lặp lại 2 lần "
                        f"tại mỗi vị trí lấy mẫu, kết quả ghi giá trị trung bình (TB).")
            break
    new_sur = copy.deepcopy(t_gnd)                 # bảng nước mặt dựng theo khung bảng nước dưới đất (2 cột đo nhanh)
    t_sur.addprevious(new_sur); t_sur.getparent().remove(t_sur)
    build_table(new_sur, SURFACE, ["pH/Nhiệt độ (oC)", "DO (mg/L)"], 1)
    build_table(t_gnd, GROUND, ["pH/Nhiệt độ (oC)", "TDS (mg/L)"], len(SURFACE) + 1)
    d.save(OUT)
    print("[OK]", OUT)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
