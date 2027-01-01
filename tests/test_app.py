import hashlib
import json
import sys
import tempfile
import unittest
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from threading import Thread
from unittest import mock

sys.path[:0] = [str(Path(__file__).resolve().parents[1]), str(Path(__file__).resolve().parent)]
import capnhat as cn  # noqa: E402
import tonghop as th  # noqa: E402
from tao_mau import file_pcgd, tre_mau  # noqa: E402


class DuLieu(unittest.TestCase):
    def setUp(self):
        d = tempfile.TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.d = Path(d.name)

    def doc(self, them, **kw):
        """Đọc và chỉnh lý 40 trẻ hợp lệ cộng các trẻ cần thử, trả về các trẻ cần thử."""
        file_pcgd(self.d / "a.xlsx", tre_mau(2023) + them, **kw)
        return th.chinh_ly(th.doc_file(self.d / "a.xlsx").tre)[40:]

    def test_sua_gioi_tinh_theo_so(self):
        t, = self.doc([("Lê Thu Hà", "02/03/2023", "Nam", "020323000123")])
        self.assertEqual((t.gioi_tinh, t.can_xem), ("Nữ", ()))
        self.assertIn("Nam thành Nữ", t.da_sua)

    def test_khong_sua_khi_ten_trai_voi_so(self):
        t, = self.doc([("Lê Yến Nhi", "02/03/2023", "Nữ", "020223000123")])
        self.assertEqual((t.gioi_tinh, t.da_sua), ("Nữ", ""))
        self.assertEqual(t.can_xem, ("Số định danh trái với giới tính và họ tên",))

    def test_so_sai_cau_truc_khong_duoc_dung_de_sua(self):
        so = ["002022300111", "020223", "000223000123", "020023000123", "020224000123", "020223990123"]
        ds = self.doc([(f"Trẻ Thử {c}", "02/03/2023", "Nữ", s) for c, s in zip("ABDEGH", so)])
        for t, s in zip(ds, so):
            self.assertEqual((t.gioi_tinh, t.cccd, len(t.can_xem)), ("Nữ", s, 1), t)

    def test_khai_sinh_nuoc_ngoai_hop_le(self):
        t, = self.doc([("Trẻ Thử A", "02/03/2023", "Nam", "174223000123")])
        self.assertEqual(t.can_xem, ())

    def test_chua_co_so_trung_va_ten(self):
        a, b, c = self.doc([("Lê An", "02/03/2023", "Nam", "000000000000"), ("Lê An", "02/03/2023", "Nam", None),
                            ("Lê Trưc(tí)", "02/03/2023", "Nam", 20223000123)])
        self.assertEqual(a.can_xem, ("Chưa có số định danh", "Trùng họ tên và ngày sinh"))
        self.assertEqual(a.can_xem, b.can_xem)
        self.assertEqual((c.ho_ten, c.cccd, c.can_xem), ("Lê Trưc", "020223000123", ("Họ tên có thể gõ sai",)))

    def test_loc_phuong_xa(self):
        file_pcgd(self.d / "a.xlsx", tre_mau(2023, 5))
        file_pcgd(self.d / "b.xlsx", tre_mau(2022, 7), xa="Chi Lăng")
        tre = th.doc_file(self.d / "a.xlsx").tre + th.doc_file(self.d / "b.xlsx").tre
        self.assertEqual({t.xa for t in tre}, {"Phường Lương Văn Tri", "Xã Chi Lăng"})
        self.assertEqual(len(th.loc(tre, {"Xã Chi Lăng"})), 7)

    def test_bieu_doc_lai_dung_va_bao_cao_bi_bo_qua(self):
        tre = self.doc([("Lê Thu Hà", "02/03/2023", "Nam", "020323000123")])
        th.xuat_bieu_cong_an(tre, self.d / "b.xlsx")
        b = th.doc_file(self.d / "b.xlsx")
        self.assertEqual((b.loai, b.tre[0].ho_ten, b.tre[0].gioi_tinh, b.tre[0].sheet),
                         (th.BIEU_CA, "Lê Thu Hà", "Nữ", "3 TUỔI"))
        th.xuat_tong_hop(tre, self.d / "c.xlsx")
        self.assertIn("bỏ qua", th.doc_file(self.d / "c.xlsx").loi)


class CapNhat(unittest.TestCase):
    """Máy chủ giả đứng thay GitHub."""

    def setUp(self):
        d = tempfile.TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.exe = Path(d.name) / cn.TEN_EXE
        self.exe.write_bytes(b"ban cu")
        self.noi_dung = b"ban moi" * 50000
        self.tt = {"phien_ban": "1.10.0", "sha256": hashlib.sha256(self.noi_dung).hexdigest(), "ghi_chu": "x"}
        ca = self

        class May(BaseHTTPRequestHandler):
            def do_GET(self):
                nd = {"/latest/download/phien_ban.json": json.dumps(ca.tt).encode(),
                      f"/download/v1.10.0/{cn.TEN_EXE}": ca.noi_dung}.get(self.path)
                self.send_response(200 if nd else 404)
                self.send_header("Content-Length", str(len(nd or b"")))
                self.end_headers()
                self.wfile.write(nd or b"")

            def log_message(self, *_):
                pass

        may = HTTPServer(("127.0.0.1", 0), May)
        Thread(target=may.serve_forever, daemon=True).start()
        self.addCleanup(may.server_close)
        self.addCleanup(may.shutdown)
        self.enterContext(mock.patch.object(cn, "TRANG", f"http://127.0.0.1:{may.server_port}"))

    def test_so_phien_ban(self):
        self.assertEqual(cn.tim_ban_moi("1.9.0").phien_ban, "1.10.0")
        self.assertIsNone(cn.tim_ban_moi("1.10.0"))
        self.assertIsNone(cn.tim_ban_moi("2.0"))

    def test_noi_ro_ly_do_khi_khong_kiem_tra_duoc(self):
        trang = cn.TRANG
        for dia_chi, loi in ((f"{trang}/khong-co", "Chưa có bản nào"), ("http://127.0.0.1:1", "Không kết nối được")):
            with mock.patch.object(cn, "TRANG", dia_chi), self.assertRaisesRegex(cn.LoiCapNhat, loi):
                cn.tim_ban_moi("1.0")

    def test_tai_va_thay(self):
        with mock.patch.object(cn.subprocess, "run", return_value=mock.Mock(returncode=0)):
            moi = cn.tai_ve(cn.tim_ban_moi("1.0"), self.exe)
        with mock.patch.object(cn.subprocess, "Popen") as mo:
            cn.thay_va_mo_lai(self.exe, moi)
        self.assertEqual(self.exe.read_bytes(), self.noi_dung)
        self.assertEqual(mo.call_args[0][0], [str(self.exe)])
        cn.don_dep(self.exe)
        self.assertEqual([p.name for p in self.exe.parent.iterdir()], [cn.TEN_EXE])

    def _giu_ban_cu(self, ma_thoat):
        with mock.patch.object(cn.subprocess, "run", return_value=mock.Mock(returncode=ma_thoat)):
            with self.assertRaises(cn.LoiCapNhat):
                cn.tai_ve(cn.tim_ban_moi("1.0"), self.exe)
        self.assertEqual([p.read_bytes() for p in self.exe.parent.iterdir()], [b"ban cu"])

    def test_sai_ma_kiem_tra(self):
        self.tt["sha256"] = "0" * 64
        self._giu_ban_cu(0)

    def test_ban_moi_khong_chay_duoc(self):
        self._giu_ban_cu(1)


if __name__ == "__main__":
    unittest.main()
