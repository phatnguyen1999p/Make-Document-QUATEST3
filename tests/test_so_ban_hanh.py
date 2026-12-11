"""Test hồi quy so_ban_hanh — mỗi lỗi trong sổ lỗi (LoiDaSua.md) phải bị bắt.

E55 (148162 feacal → faecal): form quyết định (người dùng 10/12/2026) — sửa chính tả tên chỉ tiêu của form là LỖI.
Chạy: python -m unittest tests.test_so_ban_hanh -v
"""
import os
import shutil
import tempfile
import unittest

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from Core.Tools import so_ban_hanh as S

CODE = "123456"


def _hdr(row):
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:tblHeader"))


def make_doc(path, tables, header_code=f"Q326D{CODE}/1", notes=(), body=()):
    """tables: list[list[list[str] | ("H", [..]) ]] — hàng ("H", cells) là hàng tiêu đề (tblHeader)."""
    d = Document()
    d.sections[0].header.paragraphs[0].text = f"Số: {header_code}"
    t0 = d.add_table(rows=2, cols=2)
    t0.cell(0, 0).text, t0.cell(0, 1).text = "Đơn vị yêu cầu", "Công ty A"
    t0.cell(1, 0).text, t0.cell(1, 1).text = "Địa chỉ", "x"
    for p in body:
        d.add_paragraph(p)
    for spec in tables:
        ncol = max(len(r[1] if isinstance(r, tuple) else r) for r in spec)
        t = d.add_table(rows=0, cols=ncol)
        for r in spec:
            is_h = isinstance(r, tuple)
            cells = r[1] if is_h else r
            row = t.add_row()
            for i, c in enumerate(cells):
                row.cells[i].text = c
            if is_h:
                _hdr(row)
        if notes:
            n = d.add_table(rows=1 + len(notes), cols=1)
            n.cell(0, 0).text = "Ghi chú:"
            for i, x in enumerate(notes, 1):
                n.cell(i, 0).text = x
    d.save(path)
    return path


H_STT = ("H", ["STT", "Thông số", "Đơn vị", "Phương pháp", "Kết quả", "Giá trị giới hạn"])
ROWS = [["1", "pH", "-", "Đo tại hiện trường", "7,1", "6 – 9"],
        ["2", "Amoni", "mg/L", "TCVN 5988:1995", "< 0,5", "5,4"],
        ["3", "COD", "mg/L", "SMEWW 5220D:2023", "12", "81"],
        ["4", "Coliforms", "MPN/ 100 mL", "SMEWW 9221B:2023", "2,3", "3 000"]]


class Base(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()
        S._cache = {}
        S.CACHE = os.path.join(self.d, "cache.json")

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def run_cmp(self, ai_tables, base_tables, **kw):
        a = make_doc(os.path.join(self.d, "TBKQ - viet - 1 - a.docx"), ai_tables, **kw.get("ai", {}))
        b = make_doc(os.path.join(self.d, "TBKQ - viet - 1 - b.docx"), base_tables, header_code="Q326D111111/1",
                     **kw.get("base", {}))
        r = S.check_file(a, CODE, cands=[], accept=kw.get("accept", []), forced=b)
        return r["findings"]

    def errs(self, f):
        return [m for lvl, m in f if lvl == S.LOI]


class TestRegression(Base):
    def test_E55_sua_chinh_ta_form_feacal(self):
        h = ("H", ["STT", "Chỉ tiêu", "Đơn vị", "Phương pháp", "Kết quả", "Mức tối đa"])
        base = [[h, ["1", "Coliforms", "CFU/250 mL", "TCVN 6187-1:2019", "< 1", "Không phát hiện"],
                 ["2", "Streptococci feacal", "CFU/250 mL", "TCVN 6189-2:2009", "< 1", "Không phát hiện"]]]
        ai = [[h, ["1", "Coliforms", "CFU/250 mL", "TCVN 6187-1:2019", "< 1", "Không phát hiện"],
               ["2", "Streptococci faecal", "CFU/250 mL", "TCVN 6189-2:2009", "< 1", "Không phát hiện"]]]
        e = self.errs(self.run_cmp(ai, base))
        self.assertTrue(any("chính tả" in x and "feacal" in x for x in e), e)
    def test_E56_mat_hang_tieu_de_lap(self):
        base = [[H_STT] + ROWS[:2] + [("H", H_STT[1])] + ROWS[2:]]
        ai = [[H_STT] + ROWS]
        e = self.errs(self.run_cmp(ai, base))
        self.assertTrue(any("tiêu đề lặp" in x for x in e), e)

    def test_E57_mat_dong_trung_binh(self):
        h = ("H", ["Vị trí", "Tổng số VSV hiếu khí, CFU/m³", "Giới hạn", "Kết luận"])
        base = [[h, ["VT1", "< 10", "≤ 200", "Đạt"], ["VT2", "20", "≤ 200", "Đạt"], ["Trung bình", "10", "≤ 200", "Đạt"]]]
        ai = [[h, ["VT1", "< 10", "≤ 200", "Đạt"], ["VT2", "300", "≤ 200", "Không đạt"]]]
        e = self.errs(self.run_cmp(ai, base))
        self.assertTrue(any("trung bình" in x for x in e), e)

    def test_E57_E68_khuon_vi_sinh_chung(self):
        # 120423 đợt 7: bảng dựng theo khuôn vi sinh chung (tiêu đề khác hẳn form đợt 6) vẫn phải được ghép và báo
        h = ("H", ["Vị trí lấy mẫu", "Tổng số vi sinh vật hiếu khí, CFU/m³", "Giới hạn , CFU/m³", "Kết luận"])
        base = [[h, ["VT1", "< 10", "≤ 200", "Đạt"], ["Trung bình", "< 10", "≤ 200", "Đạt"]]]
        ai = [[("H", ["Khu vực lấy mẫu", "Vị trí lấy mẫu", "Số khuẩn lạc trong không khí, CFU/m3"]),
               ["Khu A", "VT1", "< 10"], ["Giới hạn", "", "≤ 200"]]]
        e = self.errs(self.run_cmp(ai, base))
        self.assertTrue(any("trung bình" in x for x in e), e)
        self.assertTrue(any("Kết luận" in x for x in e), e)

    def test_E58_cot_khac_form(self):
        h_ai = ("H", ["Stt", "Thông số", "Đơn vị", "Phương pháp", "Kết quả"])
        ai = [[h_ai] + [r[:5] for r in ROWS]]
        base = [[H_STT] + ROWS]
        e = self.errs(self.run_cmp(ai, base))
        self.assertTrue(any("số cột" in x for x in e), e)
        self.assertTrue(any("tiêu đề cột khác nguyên văn" in x for x in e), e)

    def test_E59_doi_ten_thu_tu_mat_gioi_han(self):
        ai = [[H_STT,
               ["1", "pH", "-", "Đo tại hiện trường", "7,1", "6 – 9"],
               ["2", "Nhu cầu oxy hóa học (COD)", "mg/L", "SMEWW 5220D:2023", "12", "81"],
               ["3", "Amoni", "mg/L", "TCVN 5988:1995", "< 0,5", "-"],
               ["4", "Coliforms", "MPN/ 100 mL", "SMEWW 9221B:2023", "2,3", "3 000"]]]
        e = self.errs(self.run_cmp(ai, [[H_STT] + ROWS]))
        self.assertTrue(any("không có trong bản chuẩn" in x for x in e), e)        # đổi tên
        self.assertTrue(any("mất giới hạn" in x for x in e), e)
        ai2 = [[H_STT, ROWS[0], ["2"] + ROWS[2][1:], ["3"] + ROWS[1][1:], ROWS[3]]]
        e2 = self.errs(self.run_cmp(ai2, [[H_STT] + ROWS]))
        self.assertTrue(any("thứ tự" in x for x in e2), e2)

    def test_E60_bckq_khong_gop_kqtn(self):
        bad = ["- KQTN mẫu NT1: xem tại phiếu KQTN số MTTN26022147.01 ngày ………;",
               "- KQTN mẫu NT2: xem tại phiếu KQTN số MTTN26022147.02 ngày ………;",
               "- KQTN mẫu NT3: xem tại phiếu KQTN số MTTN26022147.03 ngày ………;"]
        self.assertTrue(any(l == S.LOI for l, _ in S.bckq_kqtn_issues(bad)))
        good = ["- KQTN mẫu NT1 đến NT3: xem tại phiếu KQTN số MTTN26022147.01 đến MTTN26022147.03 ngày ………;",
                "- KQTN mẫu VT5 (mẫu kiểm soát chất lượng): xem tại phiếu KQTN số MTTN26022147.15 ngày ……….",
                "- KQTN mẫu VT6 (mẫu kiểm soát chất lượng): xem tại phiếu KQTN số MTTN26022147.16 ngày ……….",
                "- KQTN mẫu VT6-2: xem tại phiếu KQTN số MTTN26022147.05 ngày ………;",
                "- KQTN mẫu VT6-1: xem tại phiếu KQTN số MTTN26022147.04 ngày ………;"]
        self.assertEqual(S.bckq_kqtn_issues(good), [])
        p = os.path.join(self.d, "BCKQ - nuoc - Q326D123456.docx")
        doc = Document()
        for x in bad:
            doc.add_paragraph(x)
        doc.save(p)
        self.assertTrue(any(l == S.LOI for l, _ in S.check_file(p, CODE, cands=[], accept=[])["findings"]))

    def test_E61_tinh_dong_nai(self):
        e = self.errs(self.run_cmp([[H_STT] + ROWS], [[H_STT] + ROWS],
                                   ai={"body": ["Địa chỉ: KCN Nhơn Trạch 5, xã Hiệp Phước, tỉnh Đồng Nai"]}))
        self.assertTrue(any("Đồng Nai" in x for x in e), e)
        ok = self.errs(self.run_cmp([[H_STT] + ROWS], [[H_STT] + ROWS],
                                    ai={"body": ["Địa chỉ: xã Hiệp Phước, Thành phố Đồng Nai"]}))
        self.assertEqual(ok, [])


class TestHopLe(Base):
    def test_bo_dong_yctn_danh_lai_stt(self):
        ai = [[H_STT, ROWS[0], ["2"] + ROWS[2][1:], ["3"] + ROWS[3][1:]]]
        f = self.run_cmp(ai, [[H_STT] + ROWS])
        self.assertEqual(self.errs(f), [])
        self.assertTrue(any(l == S.HOP_LE and "YCTN" in m for l, m in f))

    def test_stt_khong_lien_tuc(self):
        ai = [[H_STT, ROWS[0], ROWS[2], ROWS[3]]]
        self.assertTrue(any("STT" in x for x in self.errs(self.run_cmp(ai, [[H_STT] + ROWS]))))

    def test_kph(self):
        ai = [[H_STT] + ROWS[:1] + [["2", "Amoni", "mg/L", "TCVN 5988:1995", "KPH", "5,4"]] + ROWS[2:]]
        self.assertTrue(any("KPH" in x for x in self.errs(self.run_cmp(ai, [[H_STT] + ROWS]))))

    def test_chap_nhan_trong_context(self):
        ai = [[H_STT] + ROWS[:1] + [["2", "Amoni", "mg/L", "TCVN 5988:1995", "< 0,5", "-"]] + ROWS[2:]]
        f = self.run_cmp(ai, [[H_STT] + ROWS], accept=["'Amoni' mất giới hạn"])
        self.assertEqual(self.errs(f), [])

    def test_sot_ma_ban_chuan(self):
        e = self.errs(self.run_cmp([[H_STT] + ROWS], [[H_STT] + ROWS],
                                   ai={"body": ["Giấy yêu cầu số Q326D111111 ngày 01/11/2026"]},
                                   base={"body": ["Giấy yêu cầu số Q326D111111 ngày 01/10/2026"]}))
        self.assertTrue(any("111111" in x for x in e), e)

    def test_gate_chan(self):
        old = S.check_dossier
        S.check_dossier = lambda code: [{"file": "x.docx", "base": None, "findings": [(S.LOI, "thiếu dòng 'trung bình'")]}]
        try:
            stop, lines = S.gate(CODE)
        finally:
            S.check_dossier = old
        self.assertTrue(stop)
        self.assertTrue(any("CHẶN" in x for x in lines))


@unittest.skipUnless(os.path.isdir("Z:/"), "không có ổ Z")
class TestThatTrenZ(Base):
    """E56 trên form thật của 140063: xóa 2 hàng tiêu đề lặp như lỗi đã gặp — phải bị bắt."""

    def test_E56_140063_form_that(self):
        import glob
        g = glob.glob("Z:/9.NV2 - MOI TRUONG/1.Ho So Moi Truong/2026/*140063*/3.*TBKQ*vn*swab*.docx")
        if not g:
            self.skipTest("không thấy form 140063")
        base = os.path.join(self.d, "TBKQ - viet - form.docx")
        shutil.copy2(g[0], base)
        doc = Document(base)
        f = S.doc_features(base)
        tgt = next((t for t in doc.tables if any(
            r._tr.trPr is not None and r._tr.trPr.find(qn("w:tblHeader")) is not None for r in t.rows[2:])), None)
        if tgt is None:
            rep = [t for t in f["tables"] if t["repeat"]]
            if not rep:
                self.skipTest("form không có hàng tiêu đề lặp đánh dấu tblHeader")
        ai = os.path.join(self.d, "TBKQ - viet - ai.docx")
        sigs = None
        for t in doc.tables:
            trs = t._tbl.findall(qn("w:tr"))
            head = {S._sig(S._row_info(tr)["cells"]) for tr in trs[:2]}
            mid = [tr for tr in trs[2:] if S._sig(S._row_info(tr)["cells"]) in head]
            if mid:
                for tr in mid:
                    tr.getparent().remove(tr)
                sigs = True
        if not sigs:
            self.skipTest("form không có hàng tiêu đề lặp giữa bảng")
        doc.save(ai)
        r = S.check_file(ai, "140063", cands=[], accept=[], forced=base)
        self.assertTrue(any("tiêu đề lặp" in m for l, m in r["findings"] if l == S.LOI), r["findings"])


if __name__ == "__main__":
    unittest.main()
