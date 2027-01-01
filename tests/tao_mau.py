"""Tạo file PCGD giả, cùng bố cục file thật, để kiểm thử. Không dùng dữ liệu trẻ thật."""
import sys
from pathlib import Path

import openpyxl

TIEU_DE = ["STT", "Thôn/xóm", "Số ĐNCN chủ hộ", "CCCD", "Họ tên học sinh", "Họ", "Tên", "Ngày sinh", "Giới tính",
           "Dân tộc", "Loại khuyết tật", "HCĐB", "Cấp học", "Trường", "Có KNHT"]


def file_pcgd(duong_dan, tre, xa="Lương Văn Tri", tinh="Lạng Sơn"):
    """tre: danh sách (họ tên, ngày sinh, giới tính, số định danh)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for dong, nhan, gt in ((2, "Tỉnh/Thành: ", tinh), (3, "Phường/Xã: ", xa), (4, "Năm học: ", "2026 - 2027")):
        ws.cell(dong, 1, nhan)
        ws.cell(dong, 2, gt)
    for j, v in enumerate(TIEU_DE, 1):
        ws.cell(7, j, v)
    for i, (ten, ngay, gioi, so) in enumerate(tre, 1):
        ho, _, t = ten.rpartition(" ")
        for j, v in enumerate([i, f"Khối {i % 3 + 1}", "020000000000", so, ten, ho, t, ngay, gioi, "Kinh", None, None,
                               "Mầm non", "Mầm non Mẫu - 00000001", None], 1):
            ws.cell(8 + i, j, v)
    wb.save(duong_dan)


def tre_mau(nam, n=40):
    """n trẻ hợp lệ, xen kẽ nam nữ."""
    kq = []
    for i in range(n):
        nu = i % 2
        kq.append((f"Trẻ Mẫu {'Nhi' if nu else 'Hùng'}", f"{i % 28 + 1:02d}/{i % 12 + 1:02d}/{nam}",
                   "Nữ" if nu else "Nam", f"020{2 + nu}{nam % 100:02d}{i * 37 + 1:06d}"))
    return kq


if __name__ == "__main__":
    thu_muc = Path(sys.argv[1])
    thu_muc.mkdir(parents=True, exist_ok=True)
    for nam in range(2021, 2025):
        file_pcgd(thu_muc / f"PCGD {nam}.xlsx", tre_mau(nam))
