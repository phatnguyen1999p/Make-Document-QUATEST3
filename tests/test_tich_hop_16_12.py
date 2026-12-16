"""Test cho các thay đổi code tích hợp 15-16/12/2026: fill_form_ketqua.bold_failures, form_goc.copy_widths,
[Form Subset] (form_goc.compare), khinen.add_micro.  Chạy: python -m unittest tests.test_tich_hop_16_12 -v"""
import os
import sys
import tempfile
import unittest

import docx

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from Core.Tools import form_goc as g  # noqa: E402


def make(path, tables):
    """tables: [(head, rows)] -> docx có nhiều bảng, mỗi bảng 1 dòng tiêu đề + các dòng dữ liệu."""
    d = docx.Document()
    for head, rows in tables:
        t = d.add_table(rows=1 + len(rows), cols=len(head))
        for j, h in enumerate(head):
            t.rows[0].cells[j].text = h
        for i, r in enumerate(rows, 1):
            for j, v in enumerate(r):
                t.rows[i].cells[j].text = v
        d.add_paragraph("")
    d.save(path)
    return path


HEAD = ["STT", "Tên thông số", "Đơn vị", "Kết quả", "Mức quy định"]


class BoldFailures(unittest.TestCase):
    def test_in_dam_o_khong_dat_va_bo_qua_o_cho(self):
        from fill_form_ketqua import bold_failures
        p = make(os.path.join(tempfile.mkdtemp(), "a.docx"), [(HEAD, [
            ["1", "pH", "-", "9,2", "6,0 – 8,5"],
            ["2", "Độ đục", "NTU", "1,5", "2"],
            ["3", "Clo dư", "mg/L", "………", "0,3 – 0,5"]])])
        out = bold_failures(p)
        self.assertEqual(len(out), 1)
        t = docx.Document(p).tables[0]
        self.assertTrue(all(r.bold for r in t.rows[1].cells[3].paragraphs[0].runs))   # 9,2 không đạt -> đậm
        self.assertFalse(any(r.bold for r in t.rows[2].cells[3].paragraphs[0].runs))  # 1,5 đạt
        self.assertFalse(any(r.bold for r in t.rows[3].cells[3].paragraphs[0].runs))  # ô chờ không xét


class CopyWidths(unittest.TestCase):
    def test_copy_theo_form_cung_tieu_de(self):
        tmp = tempfile.mkdtemp()
        form = make(os.path.join(tmp, "form.docx"), [(HEAD, [["1", "pH", "-", "x", "6 – 8"]])])
        out = make(os.path.join(tmp, "out.docx"), [(HEAD, [["1", "pH", "-", "7", "6 – 8"]])])
        W = g.W
        fd = docx.Document(form)
        for gc, w in zip(fd.tables[0]._tbl.find(W + "tblGrid").findall(W + "gridCol"), (500, 3000, 800, 1200, 2500)):
            gc.set(W + "w", str(w))
        fd.save(form)
        d = docx.Document(out)
        self.assertEqual(g.copy_widths(d, form), 1)
        ws = [int(c.get(W + "w")) for c in d.tables[0]._tbl.find(W + "tblGrid").findall(W + "gridCol")]
        ratio = [w / sum(ws) for w in ws]
        exp = [w / 8000 for w in (500, 3000, 800, 1200, 2500)]
        for a, b in zip(ratio, exp):
            self.assertAlmostEqual(a, b, places=2)


class FormSubset(unittest.TestCase):
    def test_chung_thu_chi_dung_mot_phan_bang_form(self):
        tmp = tempfile.mkdtemp()
        h2 = ["STT", "Chỉ tiêu", "Đơn vị", "Phương pháp", "Kết quả"]
        form = make(os.path.join(tmp, "form.docx"), [(HEAD, [["1", "pH", "-", "x", "6"]]),
                                                     (h2, [["1", "Bụi", "mg", "pp", "x"]])])
        out = make(os.path.join(tmp, "out.docx"), [(h2, [["1", "Bụi", "mg", "pp", "5"]])])
        errs, warns = g.compare(out, form)
        self.assertTrue(any("[Form Subset]" in w for w in warns), warns)
        self.assertFalse(any("số bảng kết quả" in e for e in errs), errs)

    def test_bang_khong_co_trong_form_van_la_loi(self):
        tmp = tempfile.mkdtemp()
        form = make(os.path.join(tmp, "form.docx"), [(HEAD, [["1", "pH", "-", "x", "6"]]),
                                                     (HEAD, [["1", "Clo", "-", "x", "6"]])])
        lạ = ["STT", "Chỉ tiêu", "Đơn vị", "CFU", "Kết quả"]
        out = make(os.path.join(tmp, "out.docx"), [(lạ, [["1", "VS", "-", "1", "5"]])])
        errs, _ = g.compare(out, form)
        self.assertTrue(any("số bảng kết quả" in e for e in errs), errs)


class AddMicro(unittest.TestCase):
    def _doc(self):
        d = docx.Document()
        d.add_paragraph("Hàm lượng tổng dầu.")
        d.add_paragraph("9.2.1 Hàm lượng tổng dầu")
        t = d.add_table(rows=2, cols=3)
        for c, v in zip(t.rows[0].cells, ("Vị trí", "Chỉ tiêu", "Hàm lượng tổng dầu, mg/m³")):
            c.text = v
        for c, v in zip(t.rows[1].cells, ("KN1", "Dầu hơi", "0,1")):
            c.text = v
        d.add_paragraph("")
        n = d.add_table(rows=2, cols=2)
        n.rows[0].cells[0].text = "Ghi chú:"
        n.rows[1].cells[0].text = "●"
        n.rows[1].cells[1].text = "Lĩnh vực thực hiện được công nhận ISO 17020 - VIAS 004."
        d.add_paragraph("")
        return d

    def test_them_muc_vi_sinh_sau_muc_tong_dau(self):
        from Core.Engines import khinen
        d = self._doc()
        khinen.add_micro(d, False, "KN1", [("Tổng số vi sinh vật hiếu khí", "Total aerobic", "", "< 1", "< 1")])
        self.assertEqual(len(d.tables), 4)                      # + bảng kết quả vi sinh + bảng Ghi chú
        txt = "\n".join(t._tbl.xpath("string(.)") for t in d.tables)
        self.assertIn("Số khuẩn lạc trong khí nén", txt)
        self.assertIn("Tổng số vi sinh vật hiếu khí", txt)
        self.assertIn("Độ nhiễm bẩn vi sinh vật.", "\n".join(p.text for p in d.paragraphs))


if __name__ == "__main__":
    unittest.main()
