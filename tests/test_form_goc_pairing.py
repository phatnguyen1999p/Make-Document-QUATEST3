"""form_goc: ghép form theo số ``- n -`` chỉ khi chung chỉ tiêu / tiêu đề (144275), cột "Colony-forming units" không
phải cột đơn vị (156048).  Chạy: python -m unittest tests.test_form_goc_pairing -v"""
import os
import sys
import tempfile
import unittest

import docx

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from Core.Tools import form_goc as g  # noqa: E402


def make(path, head, rows):
    d = docx.Document()
    t = d.add_table(rows=1 + len(rows), cols=len(head))
    for j, h in enumerate(head):
        t.rows[0].cells[j].text = h
    for i, r in enumerate(rows, 1):
        for j, v in enumerate(r):
            t.rows[i].cells[j].text = v
    d.save(path)
    return path


NUOC_HEAD = ["STT", "Tên thông số", "Đơn vị", "Phương pháp", "Kết quả", "Ngưỡng giới hạn cho phép"]
NUOC_ROWS = [["1", "pH", "-", "TCVN 6492:2011", "………", "6,0 – 8,5"], ["2", "Độ đục", "NTU", "SMEWW", "………", "2"]]
VS_HEAD = ["Vị trí lấy mẫu", "Số khuẩn lạc có trong không khí, CFU/m3", "", ""]
VS_ROWS = [["KK1", "100", "20", "90"], ["KK2", "680", "40", "30"]]


class Pairing(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        p = lambda n: os.path.join(self.tmp, n)  # noqa: E731
        self.f_nuoc = make(p("3. TBKQ - 1 - 1 - nước sinh hoạt.docx"), NUOC_HEAD, NUOC_ROWS)
        self.f_vs = make(p("3. TBKQ - 2 - vskk + swab.docx"), VS_HEAD, VS_ROWS)
        os.makedirs(p("TBKQ"))
        self.c_nuoc2 = make(p("TBKQ/TBKQ - viet - 2 - nuoc sinh hoat - Q326D144275.docx"), NUOC_HEAD, NUOC_ROWS)
        self.c_vs5 = make(p("TBKQ/TBKQ - viet - 5 - vi sinh - Q326D144275.docx"), VS_HEAD, VS_ROWS)
        self.c_vs2 = make(p("TBKQ/TBKQ - viet - 2 - vi sinh - Q326D144275.docx"), VS_HEAD, VS_ROWS)

    def test_so_trung_nhung_khac_chi_tieu(self):
        self.assertEqual(g.pick_form(self.c_nuoc2, [self.f_nuoc, self.f_vs]), self.f_nuoc)

    def test_khong_so_chon_theo_cau_truc(self):
        self.assertEqual(g.pick_form(self.c_vs5, [self.f_nuoc, self.f_vs]), self.f_vs)

    def test_so_trung_cung_cau_truc_giu_theo_so(self):
        self.assertEqual(g.pick_form(self.c_vs2, [self.f_nuoc, self.f_vs]), self.f_vs)

    def test_colony_khong_la_cot_don_vi(self):
        p = make(os.path.join(self.tmp, "en.docx"),
                 ["Sampling location", "Colony-forming units in air, CFU/m3", "", ""], [["KK1", "100", "20", "90"]])
        rows = g.table_info(g.result_tables(p)[0])["rows"]
        self.assertEqual(rows[0]["unit"], "")    # cột kết quả không bị đọc làm cột đơn vị ("100")

if __name__ == "__main__":
    unittest.main()
