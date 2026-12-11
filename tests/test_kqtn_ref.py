import unittest

from Core.Tools.kqtn_ref import kqtn_ref_lines


class TestKqtnRef(unittest.TestCase):
    def test_jabil_22(self):
        refs = [(f"NU{i}", f"VSTN26031458.{i:02d}", "09/12/2026") for i in range(1, 23)]
        self.assertEqual(kqtn_ref_lines(refs), [
            "- KQTN mẫu NU1 đến NU22: xem tại phiếu KQTN số VSTN26031458.01 đến VSTN26031458.22 ngày 09/12/2026;"])

    def test_one_sample_unchanged(self):
        self.assertEqual(kqtn_ref_lines([("NT", "MTTN26023042.01", "10/12/2026")]),
                         ["- KQTN mẫu NT: xem tại phiếu KQTN số MTTN26023042.01 ngày 10/12/2026;"])

    def test_gap_splits(self):
        refs = [("NU1", "X.01", "d"), ("NU2", "X.02", "d"), ("NU3", "X.04", "d"), ("NU4", "X.05", "d")]
        self.assertEqual(kqtn_ref_lines(refs), [
            "- KQTN mẫu NU1 đến NU2: xem tại phiếu KQTN số X.01 đến X.02 ngày d;",
            "- KQTN mẫu NU3 đến NU4: xem tại phiếu KQTN số X.04 đến X.05 ngày d;"])

    def test_other_date_and_other_slip(self):
        refs = [("N1", "X.01", "01/12"), ("N2", "X.02", "02/12"), ("N3", "Y.03", "02/12"), ("N4", "Y.04", "02/12")]
        self.assertEqual(kqtn_ref_lines(refs), [
            "- KQTN mẫu N1: xem tại phiếu KQTN số X.01 ngày 01/12;",
            "- KQTN mẫu N2: xem tại phiếu KQTN số X.02 ngày 02/12;",
            "- KQTN mẫu N3 đến N4: xem tại phiếu KQTN số Y.03 đến Y.04 ngày 02/12;"])

    def test_undated_and_pending(self):
        refs = [("NU1", "X.01", None), ("NU2", "X.02", None), ("NSH1", None, None), ("NSH2", None, None)]
        self.assertEqual(kqtn_ref_lines(refs), [
            "- KQTN mẫu NU1 đến NU2: xem tại phiếu KQTN số X.01 đến X.02 ngày ………;",
            "- KQTN mẫu NSH1 đến NSH2: xem tại phiếu KQTN số ………;"])

    def test_non_consecutive_codes_listed(self):
        refs = [("NC", "X.01", "d"), ("NT", "X.02", "d")]
        self.assertEqual(kqtn_ref_lines(refs), ["- KQTN mẫu NC, NT: xem tại phiếu KQTN số X.01 đến X.02 ngày d;"])


if __name__ == "__main__":
    unittest.main()
