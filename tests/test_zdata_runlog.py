# -*- coding: utf-8 -*-
"""Test data hồ sơ trên Z (zdata) và log chạy chung (runlog) — AGENTS mục 17.

Chạy trên một "ổ Z giả" trong thư mục tạm, không đụng Z thật, repo thật hay Input:

    python -m unittest tests.test_zdata_runlog -v
"""
import contextlib
import datetime as dt
import importlib
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TMP = tempfile.mkdtemp(prefix="lamkq_test_")
Z = os.path.join(TMP, "Z", "2026")
REPO = os.path.join(TMP, "repo")
ENV = {
    "LAMKQ_Z_ROOT": Z,
    "LAMKQ_ZDATA_REPO": REPO,
    "LAMKQ_ZDATA_STATE": os.path.join(TMP, "state.json"),
    "LAMKQ_LOG_CHO": os.path.join(TMP, "log_cho.jsonl"),
    "LAMKQ_HOST": "MAY-A",
    "LAMKQ_USER": "tester",
}
for k in ("LAMKQ_CONTEXT_DIR", "LAMKQ_ZDATA", "LAMKQ_LOG"):
    os.environ.pop(k, None)
os.environ.update(ENV)
sys.path.insert(0, ROOT)

from Core.Tools import context as ctx  # noqa: E402
from Core.Tools import zdata, runlog  # noqa: E402

CODE = "123456"
ZDOS = os.path.join(Z, f"Q326D{CODE} - Khach thu - Nuoc")


def write(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(text)


def read(path):
    with open(path, encoding="utf-8") as f:
        return f.read()


def quiet(fn, *a, **k):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        r = fn(*a, **k)
    return r, buf.getvalue()


class Base(unittest.TestCase):
    def setUp(self):
        for p in (Z, REPO):
            shutil.rmtree(p, ignore_errors=True)
        for p in (ENV["LAMKQ_ZDATA_STATE"], ENV["LAMKQ_LOG_CHO"]):
            if os.path.exists(p):
                os.remove(p)
        os.makedirs(ZDOS)
        os.makedirs(os.path.join(REPO, "HoSo"))
        os.environ["LAMKQ_HOST"] = "MAY-A"
        ctx.Z_ROOT = Z
        ctx._Z_INDEX = None
        self.yaml = os.path.join(REPO, "HoSo", f"{CODE}.yaml")
        write(self.yaml, "bo_dung: nuoc\ncau_hinh:\n  a: 1\n")
        write(os.path.join(REPO, f"build_{CODE}.py"), "RENAME = [('as', 'Arsen (As)')]\n")
        write(os.path.join(REPO, "build_1234567.py"), "khong phai ho so nay\n")   # 7 số — không lấy

    def zfile(self, rel):
        return os.path.join(ZDOS, "Claude - Work", "data", *rel.split("/"))

    def states(self):
        return {r["rel"]: r["trang_thai"] for r in zdata.compare(CODE)}


class TestZData(Base):
    def test_repo_files_dung_ma(self):
        self.assertEqual(set(zdata.repo_files(CODE)), {f"HoSo/{CODE}.yaml", f"build_{CODE}.py"})

    def test_chuyen_dan_roi_giong(self):
        self.assertEqual(set(self.states().values()), {"CHỈ REPO"})
        quiet(zdata.push, CODE, write=False)
        self.assertFalse(os.path.exists(self.zfile(f"HoSo/{CODE}.yaml")), "chạy thử không được ghi")
        quiet(zdata.migrate, CODE)
        self.assertEqual(read(self.zfile(f"HoSo/{CODE}.yaml")), read(self.yaml))
        self.assertEqual(set(self.states().values()), {"GIỐNG"})
        self.assertFalse(os.path.exists(os.path.join(ZDOS, "Claude - Work", f"{CODE}.lock")), "khóa tạm phải trả")
        # migrate lần nữa: Z đã có data -> không ghi gì
        write(self.yaml, "bo_dung: nuoc\nsua: 1\n")
        quiet(zdata.migrate, CODE)
        self.assertNotIn("sua", read(self.zfile(f"HoSo/{CODE}.yaml")))

    def test_crlf_khong_tinh_la_khac(self):
        quiet(zdata.migrate, CODE)
        write(self.yaml, read(self.yaml).replace("\n", "\r\n"))
        self.assertEqual(self.states()[f"HoSo/{CODE}.yaml"], "GIỐNG")

    def test_may_nay_sua_duoc_day(self):
        quiet(zdata.migrate, CODE)
        write(self.yaml, "bo_dung: nuoc\ncau_hinh:\n  a: 2\n")
        self.assertEqual(self.states()[f"HoSo/{CODE}.yaml"], "MÁY NÀY SỬA")
        ok, _ = quiet(zdata.prepare, CODE)
        self.assertTrue(ok)
        quiet(zdata.push, CODE, write=True)
        self.assertIn("a: 2", read(self.zfile(f"HoSo/{CODE}.yaml")))

    def test_z_moi_hon_dung_va_in_diff(self):
        quiet(zdata.migrate, CODE)
        write(self.zfile(f"HoSo/{CODE}.yaml"), "bo_dung: nuoc\ncau_hinh:\n  a: 99\n")   # máy khác sửa
        self.assertEqual(self.states()[f"HoSo/{CODE}.yaml"], "Z MỚI HƠN")
        ok, out = quiet(zdata.prepare, CODE)
        self.assertFalse(ok)
        self.assertIn("+  a: 99", out)
        self.assertIn("-  a: 1", out)
        b, _ = quiet(zdata.push, CODE, write=True)
        self.assertEqual(b, 1)
        self.assertIn("a: 99", read(self.zfile(f"HoSo/{CODE}.yaml")), "không được ghi đè bản Z")
        quiet(zdata.pull, CODE, write=True)                                   # người dùng chọn bản Z
        self.assertIn("a: 99", read(self.yaml))
        self.assertEqual(self.states()[f"HoSo/{CODE}.yaml"], "GIỐNG")

    def test_lech_khi_ca_hai_sua_hoac_chua_dong_bo(self):
        write(self.zfile(f"HoSo/{CODE}.yaml"), "khac\n")                     # chưa từng đồng bộ
        self.assertEqual(self.states()[f"HoSo/{CODE}.yaml"], "LỆCH")
        ok, _ = quiet(zdata.prepare, CODE)
        self.assertFalse(ok)
        quiet(zdata.push, CODE, write=True, force=True)                      # người dùng chọn bản máy này
        self.assertEqual(read(self.zfile(f"HoSo/{CODE}.yaml")), read(self.yaml))

    def test_chi_z_duoc_keo_ve(self):
        write(self.zfile(f"HoSo/{CODE} - tu.yaml"), "bo_dung: tu\n")         # máy khác dựng
        self.assertEqual(self.states()[f"HoSo/{CODE} - tu.yaml"], "CHỈ Z")
        ok, _ = quiet(zdata.prepare, CODE)
        self.assertTrue(ok)
        self.assertTrue(os.path.isfile(os.path.join(REPO, "HoSo", f"{CODE} - tu.yaml")))

    def test_khoa_may_khac_khong_ghi(self):
        now = dt.datetime.now().isoformat(timespec="seconds")
        lock = os.path.join(ZDOS, "Claude - Work", f"{CODE}.lock")
        write(lock, json.dumps({"ai": "phien-B", "may": "MAY-B", "bat_dau": now, "gia_han": now}))
        with self.assertRaises(zdata.LockBusy):
            quiet(zdata.push, CODE, write=True)
        self.assertFalse(os.path.exists(self.zfile(f"HoSo/{CODE}.yaml")))
        old = (dt.datetime.now() - dt.timedelta(days=2)).isoformat(timespec="seconds")
        write(lock, json.dumps({"ai": "phien-B", "may": "MAY-B", "bat_dau": old, "gia_han": old}))
        with self.assertRaises(zdata.LockBusy):                                # khóa cũ của máy khác: vẫn không ghi
            quiet(zdata.push, CODE, write=True)
        write(lock, json.dumps({"ai": "phien-A", "may": "MAY-A", "bat_dau": now, "gia_han": now}))
        quiet(zdata.push, CODE, write=True)                                    # máy này giữ khóa: ghi
        self.assertTrue(os.path.exists(self.zfile(f"HoSo/{CODE}.yaml")))
        self.assertTrue(os.path.exists(lock), "không được xóa khóa của phiên")

    def test_trich_xuat_checkpoint(self):
        ck = os.path.join(REPO, "Input", CODE, "ThucHien", "_checkpoint")
        write(os.path.join(ck, "ocr.json"), '{"trang": 1}')
        quiet(zdata.push, CODE, write=True)
        self.assertTrue(os.path.isfile(self.zfile("_checkpoint/ocr.json")))
        self.assertNotIn("_checkpoint/ocr.json", self.states(), "trích xuất không vào phép so nguồn")
        shutil.rmtree(ck)
        quiet(zdata.prepare, CODE)                                             # máy thiếu -> kéo về
        self.assertTrue(os.path.isfile(os.path.join(ck, "ocr.json")))

    def test_khong_vao_duoc_z(self):
        ctx.Z_ROOT = os.path.join(TMP, "khong_co")
        with self.assertRaises(zdata.ZUnavailable):
            zdata.data_dir(CODE)

    def test_ho_so_chua_co_thu_muc_z(self):
        d = zdata.data_dir("654321")
        self.assertTrue(d.endswith(os.path.join("Claude - Work", "HoSo", "654321 - data")))

    def test_data_o_thu_muc_chung_duoc_dung_tiep(self):
        common = os.path.join(Z, "Claude - Work", "HoSo", f"{CODE} - data")
        os.makedirs(common)
        self.assertEqual(zdata.data_dir(CODE), common)

    def test_chuyen_khong_chay_khi_khong_co_nguon(self):
        write(os.path.join(REPO, "Input", "654321", "ThucHien", "_checkpoint", "ocr.json"), "{}")
        os.makedirs(os.path.join(Z, "Q326D654321 - Khach - Khi nen"))
        ctx._Z_INDEX = None
        b, out = quiet(zdata.push, "654321", write=True, only_missing=True)
        self.assertEqual((b, out), (0, ""))
        self.assertFalse(os.path.exists(os.path.join(Z, "Q326D654321 - Khach - Khi nen", "Claude - Work")))


class TestLamPy(unittest.TestCase):
    """lam.py thật, repo thật (chỉ đọc HoSo), Z giả: bản Z khác bản repo -> dừng trước khi dựng."""

    def test_lam_dung_khi_lech_z(self):
        code = "096547"
        src = os.path.join(ROOT, "HoSo", f"{code}.yaml")
        if not os.path.isfile(src):
            self.skipTest("không có HoSo/096547.yaml")
        z = os.path.join(TMP, "Zlam", "2026")
        shutil.rmtree(os.path.dirname(z), ignore_errors=True)
        zd = os.path.join(z, f"Q326D{code} - Khach - Khi nen", "Claude - Work", "data", "HoSo")
        os.makedirs(zd)
        with open(src, encoding="utf-8") as f:
            write(os.path.join(zd, f"{code}.yaml"), f.read() + "\n# máy khác sửa\n")
        env = {k: v for k, v in os.environ.items() if not k.startswith("LAMKQ_")}
        env.update(LAMKQ_Z_ROOT=z, LAMKQ_ZDATA_STATE=os.path.join(TMP, "state_lam.json"),
                   LAMKQ_HOST="MAY-LAM", LAMKQ_TTS="0", PYTHONIOENCODING="utf-8")
        before = os.path.getmtime(src)
        p = subprocess.run([sys.executable, os.path.join(ROOT, "lam.py"), code], cwd=ROOT, env=env,
                           capture_output=True, text=True, encoding="utf-8", timeout=300)
        out = p.stdout + p.stderr
        self.assertEqual(p.returncode, 1, out)
        self.assertIn("[LỆCH]", out)
        self.assertIn("+# máy khác sửa", out)
        self.assertIn("dừng dựng", out)
        self.assertEqual(os.path.getmtime(src), before, "không được sửa YAML trong repo")
        log = os.path.join(z, "Claude - Work", "Log", "log_MAY-LAM.jsonl")
        with open(log, encoding="utf-8") as f:
            e = json.loads(f.readline())
        self.assertEqual(e["ho_so"], code)
        self.assertIn("DỪNG", e["ket_qua"])


class TestRunLog(Base):
    def test_ghi_va_con_thieu_tu_context(self):
        write(os.path.join(ZDOS, "Claude - Work", f"{CODE}.md"),
              "# x\n\n- **Trạng thái:** a\n- **Bước tiếp:** b\n- **Cần người dùng quyết:** chờ GĐV xác nhận bụi KN1\n")
        e = runlog.ghi(CODE, "final-check", "CLEAN 3", con_thieu=["ô ……… dầu hơi"],
                       files=[os.path.join(ROOT, "Input", CODE, "a.docx"), r"Z:\x\y.pdf"])
        self.assertEqual(e["may"], "MAY-A")
        self.assertEqual(e["tai_khoan"], "tester")
        self.assertIn("ô ……… dầu hơi", e["con_thieu"])
        self.assertTrue(any("chờ GĐV" in x for x in e["con_thieu"]))
        self.assertEqual(e["file"], [f"Input/{CODE}/a.docx", r"Z:\x\y.pdf"])
        rows = runlog.read_all()
        self.assertEqual(len(rows), 1)
        self.assertTrue(os.path.isfile(os.path.join(Z, "Claude - Work", "Log", "log_MAY-A.jsonl")))

    def test_nhieu_may_ghi_cung_luc(self):
        code = ("import os,sys; sys.path.insert(0, os.environ['R']); from Core.Tools import runlog\n"
                "for i in range(40): runlog.ghi('123456', 'p' + os.environ['P'], str(i))")
        procs = []
        for host in ("MAY-A", "MAY-B"):
            for p in ("1", "2"):
                env = dict(os.environ, LAMKQ_HOST=host, P=p, R=ROOT)
                procs.append(subprocess.Popen([sys.executable, "-c", code], env=env))
        for p in procs:
            self.assertEqual(p.wait(timeout=120), 0)
        rows = runlog.read_all()
        self.assertEqual(len(rows), 160)
        self.assertFalse([r for r in rows if "dòng hỏng" in r.get("viec", "")])
        self.assertEqual({r["may"] for r in rows}, {"MAY-A", "MAY-B"})
        files = os.listdir(os.path.join(Z, "Claude - Work", "Log"))
        self.assertEqual(sorted(files), ["log_MAY-A.jsonl", "log_MAY-B.jsonl"])

    def test_mat_z_giu_tam_roi_day_len(self):
        ctx.Z_ROOT = os.path.join(TMP, "khong_co")
        runlog.ghi(CODE, "dựng", "xong")
        self.assertTrue(os.path.isfile(ENV["LAMKQ_LOG_CHO"]))
        ctx.Z_ROOT = Z
        runlog.ghi(CODE, "final-check", "CLEAN")
        self.assertFalse(os.path.exists(ENV["LAMKQ_LOG_CHO"]))
        self.assertEqual([r["viec"] for r in runlog.read_all()], ["dựng", "final-check"])

    def test_tong_hop(self):
        runlog.ghi(CODE, "dựng", "xong")
        os.environ["LAMKQ_HOST"] = "MAY-B"
        runlog.ghi("654321", "chép Z", "đã chép 3", chep_z=True, con_thieu=["chờ KQTN"])
        rows = runlog.read_all()
        self.assertEqual(len(runlog.filt(rows, ho_so=CODE)), 1)
        self.assertEqual(len(runlog.filt(rows, may="may-b")), 1)
        today = dt.date.today().strftime("%d/%m/%Y")
        self.assertEqual(len(runlog.filt(rows, tu=today, den=today)), 2)
        for theo in ("", "ngay", "ho-so", "may"):
            _, out = quiet(runlog.show, rows, theo)
            self.assertIn("654321", out)
        _, out = quiet(runlog.show, rows, "ho-so")
        self.assertIn("Còn thiếu (lần cuối): chờ KQTN", out)
        _, out = quiet(runlog.main, ["xem", "--theo", "may", "--n", "0"])
        self.assertIn("== MAY-B", out)

    def test_tat_log(self):
        os.environ["LAMKQ_LOG"] = "0"
        try:
            self.assertIsNone(runlog.ghi(CODE, "x"))
        finally:
            os.environ.pop("LAMKQ_LOG")


if __name__ == "__main__":
    unittest.main()
