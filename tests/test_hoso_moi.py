# -*- coding: utf-8 -*-
"""Test khung HoSo mới (``lam.py --moi --tu``) và các tùy chọn thẻ YAML thêm 11/12/2026 (``ten_sua``, ``bo_ten``,
``!draft_names``, ``!names_en``, ``$sample``) — không cần Input, khung TBKQ hay Z:

    python -m unittest tests.test_hoso_moi -v
"""
import os
import sys
import tempfile
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from Core.Engines import hoso_moi as M  # noqa: E402
from Core.Engines import hoso_yaml as HY  # noqa: E402

SRC = """bo_dung: nuoc
mo_ta: |
  Q326D152054 — Phú Điền — nước thải.

  Nguồn:
    - BBLM 152054 ngày 30/11/2026
cau_hinh:
  code6: '152054'
  cert_date: 01/12/2026
  keep_cert_date: true
  client_vn: Công ty Cổ phần Phú Điền
  address_vn: Số 31 Tân Canh, phường Tân Sơn Hòa,
    Thành phố Hồ Chí Minh
  dates: [30/11/2026]
  executor: Huy
  procedure: QUATEST 3 3030:2025, N2.TC.N.06
  highlight: [Phú Điền]
  samples:
  - ky_hieu: 152054-BH
    time: '13:50'
    vi_tri: Điểm nước thải đầu ra
    params: !draft_params {path: !in '3. TBKQ - 152054.docx'}
    field:
      pH: 6,87
      Nhiệt độ: 31,5
    field_tbkq: [pH]
    photo: !in 'Q326D152054 - Photo/a.jpg'
  - highlight: [x]
    ky_hieu: 152054-B2
    field: {pH: '7,1', Clo dư: '0,2'}
"""

ROWS = [("pH", "-", "Đo tại hiện trường"), ("Streptococci feacal", "CFU/250 mL", "TCVN 6189-2"),
        ("Nitrat (NO3-)", "mg/L", "SMEWW"), ("Hoạt độ phóng xạ alpha", "Bq/L", "ISO 9696"),
        ("TDS", "mg/L", "SMEWW 2540C")]


def _fake_params(path, with_limit=False):
    """Khung TBKQ giả: ROWS, mức = 'M-<tên>'."""
    return [r + (f"M-{r[0]}",) for r in ROWS] if with_limit else list(ROWS)


class TestKhung(unittest.TestCase):
    def setUp(self):
        self.out = M.make("999970", SRC, "152054", "152054")

    def test_doi_ma_va_xoa_thong_tin_rieng(self):
        o = self.out
        self.assertIn("code6: '999970'", o)
        self.assertIn("3. TBKQ - 999970.docx", o)
        self.assertIn("ky_hieu: 999970-BH", o)
        for bo in ("cert_date", "keep_cert_date", "highlight", "Phú Điền", "Tân Canh", "Huy", "13:50", "6,87"):
            self.assertNotIn(bo, o, bo)
        self.assertIn("client_vn: '………'", o)
        self.assertIn("dates: ['………']", o)
        self.assertIn("photo: null", o)
        self.assertIn("procedure: QUATEST 3 3030:2025, N2.TC.N.06", o)   # khung giữ nguyên
        self.assertIn("Nhiệt độ: '………'", o)                              # giữ tên số đo, xóa số
        self.assertIn("field: {pH: '………', Clo dư: '………'}", o)
        self.assertIn("  - ky_hieu: 999970-B2", o)                         # khóa đầu phần tử bị bỏ -> giữ dấu '-'

    def test_mo_ta_khuon_4_khoi(self):
        o = self.out
        for k in ("Nguồn:", "Quyết định của người dùng:", "Suy luận của AI", "Chạy:  python lam.py 999970"):
            self.assertIn(k, o)
        self.assertNotIn("BBLM 999970 ngày 30/11/2026", o)                  # mo_ta cũ (cả sau dòng trống) bị thay

    def test_doc_lai_duoc(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "999970.yaml")
            with open(p, "w", encoding="utf-8") as f:
                f.write(self.out)
            with mock.patch("nuoc_common.params_from_draft", _fake_params):
                cfg = HY.load(p)["cau_hinh"]
        self.assertEqual(cfg["code6"], "999970")
        self.assertEqual(len(cfg["samples"]), 2)
        self.assertEqual(cfg["samples"][0]["params"][0][0], "pH")

    def test_chi_bo_dung_nuoc(self):
        with self.assertRaises(SystemExit):
            M.run("999970", "140349")          # khinen: không sinh khung


class TestTheMoi(unittest.TestCase):
    def _load(self, body):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "999971.yaml")
            with open(p, "w", encoding="utf-8") as f:
                f.write("bo_dung: nuoc\nmo_ta: x\ncau_hinh:\n  code6: '999971'\n" + body)
            with mock.patch("nuoc_common.params_from_draft", _fake_params):
                return HY.load(p)["cau_hinh"]

    def test_ten_sua_bo_ten_method_sub(self):
        c = self._load("  params: !draft_params {path: f.docx, ten_sua: [[feacal, faecal], [NO3-, NO₃⁻]],"
                       " bo_ten: [phóng xạ], method_sub: {TDS: Đo tại hiện trường}}\n"
                       "  limits: !draft_limits {path: f.docx, ten_sua: [[feacal, faecal]], ghi_de: {Độ màu: '150'}}\n"
                       "  order: !draft_names {path: f.docx, ten_sua: [[feacal, faecal]], bo_ten: [phóng xạ]}\n")
        names = [r[0] for r in c["params"]]
        self.assertEqual(names, ["pH", "Streptococci faecal", "Nitrat (NO₃⁻)", "TDS"])
        self.assertEqual(c["params"][3][2], "Đo tại hiện trường")
        self.assertEqual(c["limits"]["Streptococci faecal"], "M-Streptococci feacal")
        self.assertEqual(c["limits"]["Độ màu"], "150")
        self.assertEqual(c["order"], ["pH", "Streptococci faecal", "Nitrat (NO3-)", "TDS"])

    def test_names_en(self):
        fake = {"Streptococci feacal": " Streptococci feacal  ", "Sunfua": "Sulfur"}
        with mock.patch("form_names_en.names_en_from_forms", lambda vn, en: dict(fake)):
            c = self._load("  names_en: !names_en {vn: a.docx, en: b.docx, ten_sua: [[feacal, faecal]],"
                           " en_sua: [[Sulfur, Sulfide]]}\n")
        self.assertEqual(c["names_en"], {"Streptococci faecal": "Streptococci faecal", "Sunfua": "Sulfide"})

    def test_sample_bo_ten(self):
        base = {"params": list(ROWS), "limits": {"pH": "6,5 – 8,5"}, "kind": "nu"}
        with mock.patch.object(HY, "sample", lambda c, i=0, phan=None: {k: (list(v) if isinstance(v, list) else v)
                                                                       for k, v in base.items()}):
            c = self._load("  samples:\n  - $sample: {ho_so: '139854', bo_ten: [phóng xạ]}\n    ky_hieu: NU\n")
        s = c["samples"][0]
        self.assertEqual(s["ky_hieu"], "NU")
        self.assertEqual(len(s["params"]), 4)
        self.assertEqual(s["kind"], "nu")


if __name__ == "__main__":
    unittest.main()
