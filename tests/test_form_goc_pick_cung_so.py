"""form_goc.pick_form: nhiều form GĐV cùng số ``- 1 -`` (143325: '3. TBKQ - 1 - 1|12|16') -> chọn theo tên chỉ tiêu, ghép
mềm tên KQTN ("Hàm lượng amoni …") với tên form ("Amoni …"); hòa điểm -> form ít dòng thừa.
Chạy: python -m unittest tests.test_form_goc_pick_cung_so -v"""
import os
import sys
import tempfile
import unittest

import docx

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from Core.Tools import form_goc as g  # noqa: E402

HEAD = ["STT", "Thông số", "Đơn vị", "Phương pháp", "Kết quả", "Giới hạn"]


def make(path, names):
    d = docx.Document()
    t = d.add_table(rows=1 + len(names), cols=len(HEAD))
    for j, h in enumerate(HEAD):
        t.rows[0].cells[j].text = h
    for i, n in enumerate(names, 1):
        for j, v in enumerate([str(i), n, "mg/L", "SMEWW", "………", "1"]):
            t.rows[i].cells[j].text = v
    d.save(path)
    return path


VT5 = ["pH", "Amoni (NH₄⁺ tính theo N)", "Asen (As)", "Sắt (Fe)"]
VT7 = VT5 + ["Cadimi (Cd)", "Chì (Pb)", "Đồng (Cu)", "Kẽm (Zn)", "Thủy ngân (Hg)", "Xyanua (CN⁻)"]
PQL2 = ["Cadimi (Cd)", "Chì (Pb)"]


class PickCungSo(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        p = lambda n: os.path.join(self.tmp, n)  # noqa: E731
        self.forms = [make(p("3. TBKQ - 1 - 1.docx"), VT7), make(p("3. TBKQ - 1 - 12.docx"), VT5),
                      make(p("3. TBKQ - 1 - 16.docx"), PQL2)]
        os.makedirs(p("TBKQ"))
        self.p = p

    def test_vt5_ten_kqtn_chon_form_it_dong(self):
        c = make(self.p("TBKQ/TBKQ - viet - 1 - nuoc duoi dat - Q326D143325.docx"),
                 ["pH", "Hàm lượng amoni (NH₄⁺ tính theo N)", "Hàm lượng asen (As)", "Hàm lượng sắt (Fe)"])
        self.assertEqual(os.path.basename(g.pick_form(c, self.forms)), "3. TBKQ - 1 - 12.docx")

    def test_vt7_chon_form_du(self):
        c = make(self.p("TBKQ/TBKQ - viet - 7 - nuoc duoi dat - Q326D143325.docx"),
                 ["pH", "Hàm lượng amoni (NH₄⁺ tính theo N)", "Hàm lượng asen (As)", "Hàm lượng sắt (Fe)",
                  "Hàm lượng cadmi (Cd)", "Hàm lượng chì (Pb)", "Hàm lượng đồng (Cu)", "Hàm lượng kẽm (Zn)",
                  "Hàm lượng thủy ngân (Hg)", "Hàm lượng xyanua (CN⁻)"])
        self.assertEqual(os.path.basename(g.pick_form(c, self.forms)), "3. TBKQ - 1 - 1.docx")

    def test_pql2_khong_lay_form_trung_so_dau_tien(self):
        c = make(self.p("TBKQ/TBKQ - viet - 1 - nuoc duoi dat - Q326D143325.docx"),
                 ["Hàm lượng cadmi (Cd)", "Hàm lượng chì (Pb)"])
        self.assertEqual(os.path.basename(g.pick_form(c, self.forms)), "3. TBKQ - 1 - 16.docx")


if __name__ == "__main__":
    unittest.main()
