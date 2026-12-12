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
    bui = [{"room": {"vn": "P1"}, "cap": "ISO 8", "lim": ps.ISO_3KENH[8], "files": [1], "nhan": [1], "state": None,
            "ok": True}]
    na = [{"phong": "P1", "t_avg": 25.3, "rh_avg": 55.0}]
    on, dp, ll, vs, states = [], [], None, [], []
    ok = {"dust": True, "t": False, "rh": True}
    gmp_lim = ps.GMP_NGHI
    dust_ok = ps.R.dust_ok


class _RGmp(_R):
    """R giả GMP: phòng C có vi sinh 10 CFU/m³ (≤ 100), phòng D chưa có KQTN."""
    bui = [{"room": {"vn": "P2"}, "cap": "D", "lim": [3520000, None, 29000], "files": [1], "nhan": [1],
            "state": None, "ok": True},
           {"room": {"vn": "P1"}, "cap": "C", "lim": [352000, None, 2900], "files": [2], "nhan": [2],
            "state": None, "ok": False}]
    na = []
    vs = [{"phong": "P2", "cap": "D", "lim": 200, "val": "………", "mau": 2, "vi_tri": "VS1"},
          {"phong": "P1", "cap": "C", "lim": 100, "val": 10, "mau": 1, "vi_tri": "VS2"}]
    vs_caps = ["D", "C"]
    vs_ok = ps.R.vs_ok
    ok = {"dust": False}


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
        cfg = {"phong": [{"vn": "P1", "cap": "ISO 8"}], "client": {"name_vn": "Công ty A"},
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

    def test_gmp_assessment(self):
        cfg = {"phong": [{"vn": "P1", "cap": "C"}, {"vn": "P2", "cap": "D"}], "client": {"name_vn": "Công ty A"},
               "bckq": {"nhan": {"bui": "Nồng độ hạt bụi"}}}
        rows = ps.bckq_assessment(cfg, _RGmp())
        self.assertEqual([r["khu_vuc"] for r in rows], ["“P2”", "“P1”"])
        self.assertIn("Vi sinh vật trong không khí (tổng số vi sinh vật hiếu khí): ………", rows[0]["dat"])
        self.assertEqual(rows[0]["khong_dat"], "………")        # chờ KQTN vi sinh (như build_127215)
        self.assertEqual(rows[1]["khong_dat"], "Nồng độ hạt bụi")
        self.assertIn(ps.VS_NAME, rows[1]["dat"])
        self.assertIn("GMP Grade C, trạng thái nghỉ: d ≥ 0,5 µm ≤ 352 000 hạt/m³; d ≥ 5 µm ≤ 2 900 hạt/m³; "
                      "vi sinh vật ≤ 100 CFU/m³", rows[1]["can_cu"])

    def test_vi_sinh_value(self):
        self.assertEqual(ps.R._vs_value({"cfu": 0}, 0.2), "< 5")       # KPH -> < LOD theo thể tích
        self.assertEqual(ps.R._vs_value({"cfu": 2}, 0.2), 10)
        self.assertEqual(ps.R._vs_value({"kq": "< 5", "cfu": 3}, 0.2), "< 5")
        self.assertEqual(ps.R._vs_value({}, 0.2), "………")
        # Feller (bảng Conversion Buck 380 lỗ) trước khi chia thể tích — 131671
        self.assertEqual(ps.R._vs_value({"cfu": 2}, 0.1, 380), 20)
        self.assertEqual(ps.R._vs_value({"cfu": "< 1"}, 0.1, 380), "< 10")

    def test_buck_feller(self):
        self.assertEqual([ps.buck_feller(r, 380) for r in (1, 2, 5)], [1, 2, 5])
        self.assertEqual(ps.buck_feller(100, 380), 116)

    def test_lasair_limits(self):
        lim = [ps.ISO_BANG1[5][ps.LASAIR_COT[k]] for k in (0, 2, 4, 5, 6, 7)]
        self.assertEqual(lim, [100000, 23700, 10200, 3520, 832, None])
        self.assertEqual([ps.ISO_BANG1[7][ps.LASAIR_COT[k]] for k in (5, 6, 7)], [352000, 83200, 2930])

    def test_is_gmp(self):
        self.assertTrue(ps.is_gmp("C"))
        self.assertFalse(ps.is_gmp("ISO 8"))

    def test_yaml_samples_load(self):
        for code in ("127215", "131671", "132809", "138143", "146815"):
            d = load(os.path.join(HOSO_DIR, f"{code}.yaml"))
            self.assertEqual(d["bo_dung"], "phongsach")
            for name in (d["cau_hinh"].get("tbkq_sau") or []) + (d["cau_hinh"].get("bckq_sau") or []):
                self.assertIn(name, ps.OPS)


class TestViSinh(unittest.TestCase):
    """Bộ dựng vi sinh không khí / bề mặt (Core/Engines/vi_sinh.py)."""

    def _v(self, **over):
        from Core.Engines import vi_sinh as vs
        cfg = {"code": "Q326D999901", "_input": "x", "client": {"name_vn": "Công ty A", "name_en": "A Company"},
               "phong": {"P": ["Phòng P", "Room P"]},
               "khong_khi": {"luu_luong_lpm": 100, "phut": 2, "feller_lo": 380,
                             "muc": {"chap_nhan": 400, "don_vi": "CFU/m³"},
                             "dong": [["K1", 1, "P", "Vị trí 1", "Location 1", 2],
                                      ["K2", 2, "P", "Vị trí 2", "Location 2", "< 1"]]},
               "be_mat": {"dong": [["BM1", 3, "P", "Vách", "Wall", "4,0 × 10⁰"]]}}
        cfg.update(over)
        return vs, vs.V(cfg)

    def test_registered(self):
        self.assertIn("vi_sinh", ENGINES)

    def test_values(self):
        vs, v = self._v()
        self.assertEqual(v.kinds, ["air", "bm"])
        self.assertEqual(v.results("air"), ["10", "< 5"])
        self.assertEqual(v.results("bm"), ["4,0 × 10⁰"])
        self.assertEqual(v.value("bm", "4,0 × 10⁰", True), "4.0 × 10⁰")
        self.assertTrue(v.all_ok("air"))
        self.assertEqual(vs.num("2,0 × 10²"), 200.0)
        self.assertEqual(vs.num("< 5"), 0.0)

    def test_pending_and_fail(self):
        _vs, v = self._v()
        v.rows["air"][1] = ("K2", 2, "P", "Vị trí 2", "Location 2", None)
        self.assertIsNone(v.all_ok("air"))
        v.rows["air"][1] = ("K2", 2, "P", "Vị trí 2", "Location 2", 100)
        self.assertFalse(v.all_ok("air"))          # 100 CFU/đĩa -> > 400 CFU/m³

    def test_assessment_customer_source(self):
        _vs, v = self._v()
        t = v.assessment_text("air", False)
        self.assertIn("K1 – K2", t)
        self.assertIn("do đại diện Công ty A cung cấp", t)

    def test_yaml_sample(self):
        d = load(os.path.join(HOSO_DIR, "143038.yaml"))
        self.assertEqual(d["bo_dung"], "vi_sinh")
        self.assertEqual(len(d["cau_hinh"]["khong_khi"]["dong"]), 9)


if __name__ == "__main__":
    unittest.main()
