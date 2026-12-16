"""Test tên DOCX chứng thư theo gốc tên PDF DocHub (Core/Tools/docx_ten.py, 16/12/2026)."""
import os
import shutil
import tempfile
import unittest
import zipfile

from Core.Tools import docx_ten

HDR = ('<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>{}</w:t>'
       '</w:r></w:p></w:hdr>')


def make(path, header):
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("word/document.xml", "<x/>")
        z.writestr("word/header1.xml", HDR.format(header))


class T(unittest.TestCase):
    def setUp(self):
        self.d = os.path.join(tempfile.mkdtemp(), "151669", "TBKQ")
        os.makedirs(self.d)

    def tearDown(self):
        shutil.rmtree(os.path.dirname(os.path.dirname(self.d)), ignore_errors=True)

    def p(self, n):
        return os.path.join(self.d, n)

    def test_stems(self):
        make(self.p("TBKQ - viet - nuoc - Q326D151669.docx"), "Số: Q326D151669")
        make(self.p("TBKQ - en - nuoc - Q326D151669.docx"), "No: Q326D151669/E")
        make(self.p("TBKQ - viet - 2 - nuoc - Q326D151669.docx"), "Số: Q326D151669/2")
        make(self.p("TBKQ - en - 2 - nuoc - Q326D151669.docx"), "No: Q326D151669/2/E")
        make(self.p("TBKQ - viet - 3 - nuoc - Q326D151669.R.docx"), "Số: Q326D151669/3/R")
        self.assertEqual(docx_ten.odoo_stem(self.p("TBKQ - viet - nuoc - Q326D151669.docx")), "Q326D151669")
        self.assertEqual(docx_ten.odoo_stem(self.p("TBKQ - en - nuoc - Q326D151669.docx")), "Q326D151669-EN")
        self.assertEqual(docx_ten.odoo_stem(self.p("TBKQ - viet - 2 - nuoc - Q326D151669.docx")), "Q326D151669.02")
        self.assertEqual(docx_ten.odoo_stem(self.p("TBKQ - en - 2 - nuoc - Q326D151669.docx")), "Q326D151669.02-EN")
        self.assertIsNone(docx_ten.odoo_stem(self.p("TBKQ - viet - 3 - nuoc - Q326D151669.R.docx")))
        self.assertTrue(docx_ten.check(self.p("TBKQ - viet - nuoc - Q326D151669.docx")))
        self.assertFalse(docx_ten.check(self.p("TBKQ - viet - 3 - nuoc - Q326D151669.R.docx")))
        done = docx_ten.rename_in_dir(self.d, log=lambda *_: None)
        self.assertEqual(len(done), 4)
        names = sorted(os.listdir(self.d))
        self.assertIn("Q326D151669.docx", names)
        self.assertIn("Q326D151669.02-EN.docx", names)
        for n in names:
            self.assertFalse(docx_ten.check(self.p(n)), n)

    def test_r_suffix_kept(self):
        # bản sửa ".R" (header không /R, người dùng 11/12/2026): DOCX cùng gốc PDF Q326D120423.11.R.pdf
        make(self.p("TBKQ - viet - 11 - phong sach - Q326D120423.R.docx"), "Số: Q326D120423/11")
        self.assertEqual(docx_ten.odoo_stem(self.p("TBKQ - viet - 11 - phong sach - Q326D120423.R.docx")), "Q326D120423.11.R")
        make(self.p("Q326D120423.07.R.docx"), "Số: Q326D120423/7")
        self.assertFalse(docx_ten.check(self.p("Q326D120423.07.R.docx")))

    def test_r_orphan_khong_co_ban_goc(self):
        # ".R" chỉ cho bản thay thế chứng thư đã ban hành (người dùng 16/12/2026)
        make(self.p("Q326D120423.09.R.docx"), "Số: Q326D120423/9")
        w = docx_ten.r_orphan(self.p("Q326D120423.09.R.docx"))
        self.assertEqual(len(w), 1)
        self.assertIn("[R Without Original]", w[0])

    def test_r_co_ban_goc_thi_khong_canh_bao(self):
        make(self.p("Q326D120423.07.R.docx"), "Số: Q326D120423/7")
        make(self.p("Q326D120423.07.docx"), "Số: Q326D120423/7")
        self.assertEqual(docx_ten.r_orphan(self.p("Q326D120423.07.R.docx")), [])
        make(self.p("Q326D120423.08.R.docx"), "Số: Q326D120423/8")
        pdf = os.path.join(os.path.dirname(self.d), "pdf")
        os.makedirs(pdf)
        open(os.path.join(pdf, "Q326D120423.08.pdf"), "wb").write(b"%PDF")
        self.assertEqual(docx_ten.r_orphan(self.p("Q326D120423.08.R.docx")), [])

    def test_ten_thuong_khong_canh_bao_r(self):
        make(self.p("Q326D151669.01.docx"), "Số: Q326D151669/1")
        self.assertEqual(docx_ten.r_orphan(self.p("Q326D151669.01.docx")), [])

    def test_duplicate_kept(self):
        make(self.p("TBKQ - viet - 1 - tu - Q326D139329.docx"), "Số: Q326D139329/1")
        make(self.p("TBKQ - viet - 1 - nuoc - Q326D139329.docx"), "Số: Q326D139329/1")
        done = docx_ten.rename_in_dir(self.d, log=lambda *_: None)
        self.assertEqual(len(done), 1)

    def test_not_tbkq(self):
        make(self.p("BCKQ - nuoc - Q326D151669.docx"), "Số: Q326D151669")
        make(self.p("151669 - tem tu.docx"), "Số: Q326D151669")
        self.assertFalse(docx_ten.check(self.p("BCKQ - nuoc - Q326D151669.docx")))
        self.assertFalse(docx_ten.check(self.p("151669 - tem tu.docx")))

    def test_en_name(self):
        self.assertTrue(docx_ten.is_en_name("Q326D151669.01-EN.docx"))
        self.assertTrue(docx_ten.is_en_name("TBKQ - en - nuoc - Q326D151669.docx"))
        self.assertFalse(docx_ten.is_en_name("Q326D151669.01.docx"))


if __name__ == "__main__":
    unittest.main()
