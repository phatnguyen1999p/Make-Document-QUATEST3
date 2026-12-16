"""context.py dau-phien in file QuyTac cần đọc theo loại hồ sơ (người dùng 16/12/2026)."""
import os
import tempfile
import unittest

from Core.Tools import context

MD = """# x
## Bảng khác
| a | b |
|---|---|
| nước | không được đọc |

## Loại hồ sơ → file `QuyTac/` cần đọc
| Loại hồ sơ | File cần đọc |
|---|---|
| chung (mọi hồ sơ) | 3-dinh-dang.md, 4-QA.md |
| nước | 8C-nuoc.md |
"""


class T(unittest.TestCase):
    def test_doc_bang(self):
        p = os.path.join(tempfile.mkdtemp(), "d.md")
        open(p, "w", encoding="utf-8").write(MD)
        self.assertEqual(context.quy_tac_theo_loai(p), [("chung (mọi hồ sơ)", ["3-dinh-dang.md", "4-QA.md"]),
                                                       ("nước", ["8C-nuoc.md"])])

    def test_bang_that_du_loai_va_file_ton_tai(self):
        rows = dict(context.quy_tac_theo_loai())
        for k in ("nước", "khí nén", "phòng sạch", "MTLĐ"):
            self.assertIn(k, rows)
        self.assertTrue(any(k.startswith("chung") for k in rows))
        for files in rows.values():
            for f in files:
                self.assertTrue(os.path.exists(os.path.join(context.ROOT, "QuyTac", f)), f)


if __name__ == "__main__":
    unittest.main()
