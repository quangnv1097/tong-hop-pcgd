"""Cập nhật app từ GitHub Releases.

Mỗi bản phát hành có hai file: TongHopPCGD.exe và phien_ban.json (số phiên bản, mã SHA-256, ghi chú).
App chỉ tải về và so mã, không gửi dữ liệu nào đi.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import ssl
import subprocess
import time
import urllib.error
import urllib.request
from dataclasses import dataclass
from pathlib import Path

KHO = "quangnv1097/tong-hop-pcgd"
TRANG = f"https://github.com/{KHO}/releases"
TEN_EXE = "TongHopPCGD.exe"


class LoiCapNhat(Exception):
    """Lỗi có nội dung hiển thị được cho người dùng."""


@dataclass
class BanMoi:
    phien_ban: str
    sha256: str
    ghi_chu: str


def _so(phien_ban: str) -> tuple:
    return tuple(int(x) for x in phien_ban.split("."))


def _mo(url: str):
    ctx = ssl.create_default_context()
    try:  # kho chứng chỉ của Windows cũ có thể thiếu, dùng thêm bộ đi kèm app
        import certifi
        ctx.load_verify_locations(certifi.where())
    except ImportError:
        pass
    yc = urllib.request.Request(url, headers={"User-Agent": "TongHopPCGD", "Cache-Control": "no-cache"})
    return urllib.request.urlopen(yc, timeout=20, context=ctx)


def tim_ban_moi(dang_dung: str) -> BanMoi | None:
    try:
        with _mo(f"{TRANG}/latest/download/phien_ban.json") as r:
            tt = json.loads(r.read(65536).decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise LoiCapNhat("Chưa có bản nào được phát hành công khai, nên chưa có gì để cập nhật. "
                             "Bạn vẫn dùng app bình thường.") from e
        raise LoiCapNhat(f"Trang tải đang gặp sự cố (lỗi {e.code}). Hãy thử lại sau.") from e
    except OSError as e:
        raise LoiCapNhat(f"Không kết nối được tới GitHub. Hãy xem lại mạng rồi thử lại.\n\n({e})") from e
    ban = BanMoi(str(tt["phien_ban"]), str(tt["sha256"]).lower(), str(tt.get("ghi_chu", "")))
    if not re.fullmatch(r"\d+(\.\d+){1,3}", ban.phien_ban) or not re.fullmatch(r"[0-9a-f]{64}", ban.sha256):
        raise LoiCapNhat("Thông tin bản mới không đúng định dạng.")
    return ban if _so(ban.phien_ban) > _so(dang_dung) else None


def tai_ve(ban: BanMoi, exe: Path, tien_do=lambda phan_tram: None) -> Path:
    """Tải bản mới về cạnh file đang chạy, kiểm tra mã SHA-256 và chạy thử. Trả về đường dẫn file mới."""
    moi = exe.with_name(f"{exe.stem}.moi.exe")
    bam = hashlib.sha256()
    try:
        with _mo(f"{TRANG}/download/v{ban.phien_ban}/{TEN_EXE}") as r, open(moi, "wb") as f:
            tong = int(r.headers.get("Content-Length") or 0)
            da = 0
            while khoi := r.read(1 << 16):
                f.write(khoi)
                bam.update(khoi)
                da += len(khoi)
                if tong:
                    tien_do(da * 100 // tong)
        if bam.hexdigest() != ban.sha256:
            raise LoiCapNhat("File tải về bị lỗi (sai mã kiểm tra). Hãy thử lại.")
        # Bản mới phải tự mở được trên máy này thì mới thay bản đang dùng.
        if subprocess.run([str(moi), "--kiem-tra"], env=_moi_truong(), timeout=120).returncode:
            raise LoiCapNhat("Bản mới không chạy được trên máy này, app giữ nguyên bản đang dùng.")
    except BaseException:
        xoa(moi)
        raise
    return moi


def thay_va_mo_lai(exe: Path, moi: Path) -> subprocess.Popen:
    """Đổi chỗ bản mới và bản đang chạy rồi mở bản mới. Windows cho đổi tên file .exe đang chạy."""
    cu = exe.with_name(f"{exe.stem}.cu")
    xoa(cu)
    os.replace(exe, cu)
    try:
        os.replace(moi, exe)
    except OSError:
        os.replace(cu, exe)
        raise
    return subprocess.Popen([str(exe)], env=_moi_truong(), close_fds=True)


def don_dep(exe: Path) -> None:
    """Xoá bản cũ còn lại sau khi cập nhật. Bản cũ có thể cần vài giây mới thoát hẳn."""
    cu = exe.with_name(f"{exe.stem}.cu")
    for _ in range(20):
        if xoa(cu):
            return
        time.sleep(1)


def xoa(p: Path) -> bool:
    try:
        p.unlink(missing_ok=True)
        return True
    except OSError:
        return False


def _moi_truong() -> dict:
    """PyInstaller: báo cho file .exe biết nó là một lần chạy độc lập, không phải tiến trình con."""
    return {**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"}
