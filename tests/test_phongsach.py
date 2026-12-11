# -*- coding: utf-8 -*-
"""Bộ dựng phòng sạch (Core/Engines/phongsach.py): phần tính toán không cần đầu vào thật."""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from Core.Engines import ENGINES
from Core.Engines import phongsach as ps
from Core.Engines.hoso_yaml import load, HOSO_DIR


class _R:
    """R giả: một phòng ISO 8, bụi đạt, nhiệt độ không đạt."""
    bui = [{"room": {"vn": "P1"}, "cap": "ISO 8", "lim": ps.ISO_3KENH[8], "files": [1], "nhan": [1]}]
    na = [{"phong": "P1", "t_avg": 25.3, "rh_avg": 55.0}]
    on, dp, ll = [], [], None
    ok = {"dust": True, "t": False, "rh": True}


class TestPhongSach(unittest.TestCase):
    def test_registered(self):
        self.assertIn("phongsach", ENGINES)

    def test_files_range(self):
        self.assertEqual(ps._files("1334-1336"), [1334, 1335, 1336])
        self.assertEqual(ps._files([5, 6]), [5, 6])

    def test_round_half_up(self):
        self.assertEqual(ps.r1(21.75), 21.8)
        self.assertEqual(ps.vn(65.0), "65,0")

    def test_default_ops_exist(self):
        for name in ps.TBKQ_SAU + ps.BCKQ_SAU:
            self.assertIn(name, ps.OPS)

    def test_bckq_assessment_auto(self):
        cfg = {"phong": [{"vn": "P1"}], "client": {"name_vn": "Công ty A"},
               "nhiet_am": {"muc_t": "20 - 24", "muc_rh": "40 - 60"}}
        row = ps.bckq_assessment(cfg, _R())[0]
        self.assertEqual(row["khu_vuc"], "“P1”")
        self.assertIn("Nồng độ hạt bụi (ISO 8)", row["dat"])
        self.assertIn("Nhiệt độ (25,3 °C; mức 20 - 24 °C)", row["khong_dat"])
        self.assertIn("d ≥ 0,5 µm ≤ 3 520 000 hạt/m³", row["can_cu"])
        self.assertIn("do đại diện Công ty A cung cấp", row["can_cu"])

    def test_bckq_refs(self):
        refs = ps.bckq_refs({"code": "Q326D000001", "sample_date": "01/12/2026"}, _R())
        self.assertTrue(refs[0].endswith("số Q326D000001/Bụi ngày 01/12/2026."))
        self.assertIn("Q326D000001/Nhiệt độ, độ ẩm", refs[1])

    def test_yaml_samples_load(self):
        for code in ("138143", "146815"):
            d = load(os.path.join(HOSO_DIR, f"{code}.yaml"))
            self.assertEqual(d["bo_dung"], "phongsach")
            for name in d["cau_hinh"].get("tbkq_sau") or []:
                self.assertIn(name, ps.OPS)


if __name__ == "__main__":
    unittest.main()
