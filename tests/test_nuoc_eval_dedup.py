"""Lỗi code dựng 143325 (14/12/2026): Đánh giá ghi "pH, pH" khi bảng có pH hiện trường + pH PTN cùng không đạt."""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import nuoc_common as nc  # noqa: E402


def row(name, result):
    return {"name": name, "result": result, "group": False}


class EvalDedup(unittest.TestCase):
    def setUp(self):
        self.sample = {"limits": {"pH": "5,5 – 8,5", "Amoni": "1"}}

    def test_vn_no_duplicate_ph(self):
        rows = [row("pH", "4,9"), row("pH", "5,0"), row("Amoni", "3,2")]
        lines = nc.eval_lines(rows, self.sample)
        bad = [t for w, k, t in lines if k == "không đạt"][0]
        self.assertEqual(bad, "pH, amoni")

    def test_en_no_duplicate_ph(self):
        rows = [row("pH", "4,9"), row("pH", "5,0")]
        lines = nc.eval_lines_en(rows, self.sample, {"pH": "pH"})
        bad = [t for w, k, t in lines if k == "Non-compliant parameter"][0]
        self.assertEqual(bad, "pH")

    def test_uniq_keeps_order(self):
        self.assertEqual(nc._uniq(["b", "a", "b", "c", "a"]), ["b", "a", "c"])


if __name__ == "__main__":
    unittest.main()
