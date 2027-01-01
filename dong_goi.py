"""Đóng gói thành dist/TongHopPCGD.exe và dist/phien_ban.json. Chạy trên Windows: python dong_goi.py"""
import hashlib
import json
import re
import sys
from pathlib import Path

GOC = Path(__file__).resolve().parent
TEN = "TongHopPCGD"


def phien_ban() -> str:
    return re.search(r'^PHIEN_BAN = "([\d.]+)"', (GOC / "app.py").read_text("utf-8"), re.M)[1]


def ghi_chu(pb: str) -> str:
    """Phần ghi chú của phiên bản pb trong THAY_DOI.md."""
    m = re.search(rf"^## {re.escape(pb)}\n(.*?)(?=^## |\Z)", (GOC / "THAY_DOI.md").read_text("utf-8"), re.M | re.S)
    if not m or not m[1].strip():
        raise SystemExit(f"THAY_DOI.md chưa có mục '## {pb}'")
    return m[1].strip()


def main():
    import PyInstaller.__main__

    pb, chu = phien_ban(), ghi_chu(phien_ban())
    so = tuple(int(x) for x in (pb.split(".") + ["0"] * 4)[:4])
    tam = GOC / "build"
    tam.mkdir(exist_ok=True)
    tt = {"FileDescription": "Tổng hợp báo cáo PCGD", "FileVersion": pb, "OriginalFilename": f"{TEN}.exe",
          "ProductName": "Tổng hợp báo cáo PCGD", "ProductVersion": pb}
    dong = ", ".join(f"StringStruct({k!r}, {v!r})" for k, v in tt.items())
    (tam / "phien_ban.txt").write_text(
        f"VSVersionInfo(ffi=FixedFileInfo(filevers={so}, prodvers={so}), kids=["
        f"StringFileInfo([StringTable('042A04B0', [{dong}])]), "
        "VarFileInfo([VarStruct('Translation', [0x042A, 1200])])])", "utf-8")
    PyInstaller.__main__.run([
        "--noconfirm", "--clean", "--onefile", "--windowed", "--noupx", "--name", TEN,
        "--distpath", str(GOC / "dist"), "--workpath", str(tam), "--specpath", str(tam),
        "--icon", str(GOC / "bieu_tuong.ico"), "--version-file", str(tam / "phien_ban.txt"),
        "--add-data", f"{GOC / 'HUONG_DAN.txt'};.", "--add-data", f"{GOC / 'bieu_tuong.ico'};.",
        "--exclude-module", "PIL", "--exclude-module", "numpy", "--exclude-module", "lxml", str(GOC / "app.py")])
    exe = GOC / "dist" / f"{TEN}.exe"
    (GOC / "dist" / "phien_ban.json").write_text(json.dumps(
        {"phien_ban": pb, "sha256": hashlib.sha256(exe.read_bytes()).hexdigest(), "ghi_chu": chu},
        ensure_ascii=False, indent=1), "utf-8")
    (GOC / "dist" / "ghi_chu.md").write_text(chu + "\n", "utf-8")
    sys.stdout.reconfigure(errors="replace")  # cửa sổ lệnh Windows có thể không in được tiếng Việt
    print(f"Xong bản {pb}: {exe}")


if __name__ == "__main__":
    main()
