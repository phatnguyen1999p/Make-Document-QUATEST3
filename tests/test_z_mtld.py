"""Tìm thư mục hồ sơ MTLĐ 2026 trên Z (AGENTS mục 0 (a), 16/12/2026): ai_files, context, tinh_toan_san.
Chạy: python -m unittest tests.test_z_mtld -v"""
import importlib
import os
import shutil
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)


class ZMtld(unittest.TestCase):
    def setUp(self):
        self.base = tempfile.mkdtemp()
        hs = os.path.join(self.base, "1.Ho So Moi Truong")
        self.z_root = os.path.join(hs, "2026")
        os.makedirs(os.path.join(self.z_root, "Q326D111111 - Khach A - tu"))
        self.mtld = os.path.join(hs, "1.Môi trường lao động", "2026", "Q326D222222 - Khach B - MTLD")
        os.makedirs(self.mtld)
        os.makedirs(os.path.join(hs, "1.Môi trường lao động", "2026", "Q326D222222 - Khach B - MTLD (1)"))  # thư mục trùng
        self._old = os.environ.get("LAMKQ_Z_ROOT")
        os.environ["LAMKQ_Z_ROOT"] = self.z_root

    def tearDown(self):
        if self._old is None:
            os.environ.pop("LAMKQ_Z_ROOT", None)
        else:
            os.environ["LAMKQ_Z_ROOT"] = self._old
        shutil.rmtree(self.base, ignore_errors=True)
        for n in ("ai_files", "context", "tinh_toan_san"):       # trả hằng số về giá trị mặc định cho test khác
            importlib.reload(importlib.import_module(f"Core.Tools.{n}"))

    def _mod(self, name):
        m = importlib.import_module(f"Core.Tools.{name}")
        return importlib.reload(m)

    def test_ai_files_tim_thu_muc_mtld(self):
        m = self._mod("ai_files")
        self.assertEqual(os.path.normpath(m.z_folder("222222")), os.path.normpath(self.mtld))
        self.assertEqual(os.path.basename(m.z_folder("111111")), "Q326D111111 - Khach A - tu")
        names = [os.path.basename(p) for p in m.z_all_folders()]
        self.assertIn("Q326D222222 - Khach B - MTLD", names)

    def test_context_index_co_mtld(self):
        m = self._mod("context")
        m._Z_INDEX = None
        found = [os.path.basename(f) for f in m._z_folders("222222")]
        self.assertEqual(found, ["Q326D222222 - Khach B - MTLD"])      # bỏ thư mục trùng "(1)"

    def test_tinh_toan_san_z_dirs(self):
        m = self._mod("tinh_toan_san")
        d = m.z_dirs("222222")
        self.assertEqual([os.path.basename(p) for p in d], ["Q326D222222 - Khach B - MTLD"])

    def test_khong_co_mtld_thi_van_chay(self):
        shutil.rmtree(os.path.join(self.base, "1.Ho So Moi Truong", "1.Môi trường lao động"))
        m = self._mod("ai_files")
        self.assertIsNone(m.z_folder("222222"))


if __name__ == "__main__":
    unittest.main()
