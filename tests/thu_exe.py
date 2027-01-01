"""Chạy thử file .exe thật: soạn biểu từ dữ liệu giả, rồi thay file khi app đang mở như lúc cập nhật.

python tests/thu_exe.py dist/TongHopPCGD.exe <thư mục dữ liệu giả>
"""
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import capnhat as cn  # noqa: E402
import tonghop as th  # noqa: E402

goc, mau = Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve()
d = Path(tempfile.mkdtemp(prefix="Thư mục thử "))  # đường dẫn có dấu và khoảng trắng
exe = d / goc.name
shutil.copy(goc, exe)

ra = d / "biểu.xlsx"
assert subprocess.run([str(exe), "--kiem-tra", str(mau), str(ra)], timeout=120).returncode == 0, "exe báo lỗi"
b = th.doc_file(ra)
assert (b.loai, len(b.tre), len({t.sheet for t in b.tre})) == (th.BIEU_CA, 160, 4), (b.loi, len(b.tre))
print("soạn biểu: đúng 160 trẻ, 4 sheet")

dang_mo = subprocess.Popen([str(exe)])
time.sleep(8)
assert dang_mo.poll() is None, "app tự thoát"
moi = exe.with_name(f"{exe.stem}.moi.exe")
shutil.copy(goc, moi)
mo_lai = []
that = subprocess.Popen
cn.subprocess.Popen = lambda *a, **k: mo_lai.append(that(*a, **k))
cn.thay_va_mo_lai(exe, moi)
dang_mo.kill() if sys.platform != "win32" else subprocess.run(["taskkill", "/T", "/F", "/PID", str(dang_mo.pid)])
time.sleep(10)
assert mo_lai[0].poll() is None, "bản mới không mở được"
con = sorted(p.name for p in d.iterdir())
subprocess.run(["taskkill", "/T", "/F", "/PID", str(mo_lai[0].pid)]) if sys.platform == "win32" else mo_lai[0].kill()
assert con == sorted([exe.name, ra.name]), f"còn sót file: {con}"
print("thay bản khi app đang mở: bản mới chạy, bản cũ đã được xoá")
