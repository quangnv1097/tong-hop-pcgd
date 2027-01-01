"""Phần xử lý dữ liệu: đọc file Excel, lọc, tổng hợp, so sánh và xuất báo cáo.

Không phụ thuộc giao diện, có thể gọi từ script khác:
    from tonghop import doc_file, loc, xuat_tong_hop
"""
from __future__ import annotations

import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field, replace
from datetime import date, datetime
from difflib import SequenceMatcher
from pathlib import Path

import openpyxl
import xlsxwriter
import xlsxwriter.exceptions

PCGD = "PCGD"                # danh sách đối tượng phổ cập (file đánh số 0..5)
BIEU_CA = "Biểu công an"     # biểu lấy xác nhận công an
CHUA_GHI = "(chưa ghi)"
COT_DEM = ["Tổng", "Nam", "Nữ", "Chưa có số ĐD"]

# Tiêu đề cột (đã bỏ dấu, viết thường) -> tên trường dữ liệu.
COT = {
    "stt": "stt",
    "thon/xom": "thon", "thon/khoi": "thon", "thon": "thon", "to/thon": "thon",
    "so dncn chu ho": "chu_ho",
    "cccd": "cccd", "cmnd/cccd": "cccd",
    "so dinh danh ca nhan khai bao": "dinh_danh",
    "ho ten hoc sinh": "ho_ten", "ho ten": "ho_ten", "ho va ten": "ho_ten",
    "ngay sinh": "ngay_sinh", "gioi tinh": "gioi_tinh", "dan toc": "dan_toc",
    "loai khuyet tat": "khuyet_tat", "hcdb": "hcdb", "cap hoc": "cap_hoc",
    "truong": "truong", "co knht": "knht",
    "phuong/xa": "xa", "xa/phuong": "xa", "tinh/thanh pho": "tinh", "tinh/thanh": "tinh",
}
# Các phường của tỉnh Lạng Sơn từ 01/7/2025; các đơn vị còn lại là xã.
PHUONG_THEO_TINH = {"lang son": {"tam thanh", "luong van tri", "ky lua", "dong kinh"}}
# Mã nơi đăng ký khai sinh: 63 tỉnh, thành phố cũ. Mã từ 101 trở lên là mã quốc gia (khai sinh ở nước ngoài).
MA_TINH = set("""001 002 004 006 008 010 011 012 014 015 017 019 020 022 024 025 026 027 030 031 033 034 035 036
037 038 040 042 044 045 046 048 049 051 052 054 056 058 060 062 064 066 067 068 070 072 074 075 077 079 080 082
083 084 086 087 089 091 092 093 094 095 096""".split())
TP_TRUNG_UONG = {"ha noi", "hai phong", "hue", "da nang", "can tho", "ho chi minh"}
# Tên sheet trong các báo cáo app xuất ra, để không đọc nhầm chúng thành dữ liệu đầu vào.
SHEET_BAO_CAO = ({"Tổng hợp", "Danh sách", "Cần kiểm tra"}, {"Tóm tắt", "Khác nhau về mẫu", "Lệch thông tin"})
DAU_THANH = {"\u0300", "\u0301", "\u0303", "\u0309", "\u0323"}


@dataclass
class Tre:
    ho_ten: str = ""
    ngay_sinh: str = ""
    gioi_tinh: str = ""
    cccd: str = ""           # rỗng nếu file ghi 000000000000 hoặc để trống
    dan_toc: str = ""
    thon: str = ""
    chu_ho: str = ""
    khuyet_tat: str = ""
    hcdb: str = ""
    cap_hoc: str = ""
    truong: str = ""
    knht: str = ""
    xa: str = ""
    tinh: str = ""
    nam_hoc: str = ""
    nguon_so: str = ""       # "Điền từ biểu công an" nếu số định danh không có trong file PCGD
    xa_tt: str = ""          # nơi thường trú theo biểu công an, rỗng nếu chưa biết
    tinh_tt: str = ""
    da_sua: str = ""         # mô tả chỗ đã sửa theo logic, rỗng nếu giữ nguyên như file
    can_xem: tuple = ()      # các điểm cần người dùng kiểm tra
    nguon: str = ""
    sheet: str = ""
    dong: int = 0

    @property
    def nam_sinh(self) -> int | None:
        m = re.search(r"(\d{4})$", self.ngay_sinh)
        return int(m.group(1)) if m else None

    @property
    def tuoi(self) -> int | None:
        """Tuổi theo năm học: năm bắt đầu năm học trừ năm sinh."""
        m = re.match(r"\d{4}", self.nam_hoc)
        return int(m.group()) - self.nam_sinh if m and self.nam_sinh else None


@dataclass
class KetQuaDoc:
    duong_dan: str
    loai: str = ""
    tre: list[Tre] = field(default_factory=list)
    loi: str = ""


# ---------------------------------------------------------------- chuẩn hoá

def gon(v) -> str:
    """Chuỗi gọn: Unicode dựng sẵn, bỏ khoảng trắng thừa, sửa chữ Ð (sai mã) thành Đ."""
    if v is None:
        return ""
    s = unicodedata.normalize("NFC", str(v)).replace("\u00d0", "Đ").replace("\u00f0", "đ")
    return re.sub(r"\s+", " ", s).strip()


def bo_dau(v) -> str:
    s = unicodedata.normalize("NFD", gon(v).lower().replace("đ", "d"))
    return "".join(c for c in s if not unicodedata.combining(c))


def khoa_ten(v) -> str:
    """Khoá so tên: không phân biệt hoa/thường và kiểu đặt dấu (Thùy = Thuỳ)."""
    tu = []
    for t in unicodedata.normalize("NFD", gon(v).lower()).split(" "):
        tu.append("".join(c for c in t if c not in DAU_THANH) + "".join(c for c in t if c in DAU_THANH))
    return " ".join(tu)


def chuan_ngay(v) -> str:
    if isinstance(v, (datetime, date)):
        return v.strftime("%d/%m/%Y")
    s = gon(v)
    m = re.fullmatch(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", s)
    return f"{int(m[1]):02d}/{int(m[2]):02d}/{m[3]}" if m else s


def chuan_so(v) -> str:
    """Số định danh. Ô kiểu số bị Excel cắt số 0 ở đầu nên được bù lại cho đủ 12 số."""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        s = str(int(v)).zfill(12)
    else:
        s = re.sub(r"[\s.'-]", "", gon(v))
    return "" if not s.strip("0") else s


def ten_xa(xa: str, tinh: str) -> str:
    """Thêm 'Phường'/'Xã' nếu file chỉ ghi tên và biết chắc loại đơn vị."""
    xa = gon(xa)
    if not xa or re.match(r"(phuong|xa|thi tran|dac khu)\b", bo_dau(xa)):
        return xa
    phuong = PHUONG_THEO_TINH.get(re.sub(r"^tinh ", "", bo_dau(tinh)))
    return xa if phuong is None else ("Phường " if bo_dau(xa) in phuong else "Xã ") + xa


def ten_tinh(tinh: str) -> str:
    tinh = gon(tinh)
    if not tinh or re.match(r"(tinh|thanh pho)\b", bo_dau(tinh)):
        return tinh
    return ("Thành phố " if bo_dau(tinh) in TP_TRUNG_UONG else "Tỉnh ") + tinh


# ---------------------------------------------------------------- đọc file

def _dau_trang(ws, den_dong: int) -> dict:
    """Đọc Tỉnh, Phường/Xã, Năm học ở phần đầu trang (nhãn một ô, giá trị ô bên cạnh)."""
    kq = {}
    nhan = {"tinh": r"tinh(/thanh( pho)?)?", "xa": r"(phuong/xa|xa/phuong)", "nam_hoc": r"nam hoc"}
    for hang in ws.iter_rows(min_row=1, max_row=den_dong, values_only=True):
        for i, v in enumerate(hang):
            s = gon(v)
            for ten, mau in nhan.items():
                if ten not in kq and re.match(mau + r" ?:", bo_dau(s)):
                    sau = s.split(":", 1)[1].strip()
                    kq[ten] = sau or next((gon(x) for x in hang[i + 1:] if gon(x)), "")
    if kq.get("nam_hoc"):
        kq["nam_hoc"] = re.sub(r"\s*-\s*", "-", kq["nam_hoc"])
    return kq


def _tim_tieu_de(ws):
    """Trả về (dòng tiêu đề, {tên trường: chỉ số cột})."""
    hang = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 31), values_only=True))
    for i, h in enumerate(hang[:30]):
        cot = {}
        duoi = hang[i + 1] if i + 1 < len(hang) else ()
        for j, v in enumerate(h):
            # Tiêu đề có thể gộp 2 dòng (vd "Thông tin thường trú" -> "Phường/Xã").
            for o in (v, duoi[j] if j < len(duoi) else None):
                ten = COT.get(bo_dau(o)) if isinstance(o, str) else None
                if ten and ten not in cot:
                    cot[ten] = j
        if "ho_ten" in cot and "ngay_sinh" in cot and any(
                COT.get(bo_dau(v)) == "ho_ten" for v in h if isinstance(v, str)):
            return i + 1, cot
    return None, {}


def doc_file(duong_dan) -> KetQuaDoc:
    p = Path(duong_dan)
    kq = KetQuaDoc(str(p))
    try:
        wb = openpyxl.load_workbook(p, data_only=True)
    except PermissionError:
        kq.loi = "Không mở được: file đang bị khoá, hãy đóng file trong Excel"
        return kq
    except Exception:
        kq.loi = ("File .xls cũ: mở bằng Excel rồi lưu lại thành .xlsx"
                  if p.suffix.lower() == ".xls" else "Không đọc được, file hỏng hoặc không phải .xlsx")
        return kq

    if any(ten <= set(wb.sheetnames) for ten in SHEET_BAO_CAO):
        kq.loi = "Báo cáo do app xuất ra, bỏ qua để không đếm hai lần"
        return kq

    for ws in wb.worksheets:
        dong, cot = _tim_tieu_de(ws)
        if not dong:
            continue
        loai = BIEU_CA if "dinh_danh" in cot else PCGD
        if kq.loai and loai != kq.loai:
            continue
        kq.loai = loai
        dau = _dau_trang(ws, dong - 1)
        for so, h in enumerate(ws.iter_rows(min_row=dong + 1, values_only=True), dong + 1):
            def lay(ten):
                j = cot.get(ten)
                return h[j] if j is not None and j < len(h) else None
            ngay = chuan_ngay(lay("ngay_sinh"))
            ten = gon(lay("ho_ten"))
            # Bỏ dòng tiêu đề phụ, dòng tổng và phần chữ ký cuối trang.
            if not ten or COT.get(bo_dau(ten)) or not (ngay or re.fullmatch(r"\d+(\.0)?", gon(lay("stt")))):
                continue
            tinh = gon(lay("tinh")) or dau.get("tinh", "")
            t = Tre(ho_ten=ten, ngay_sinh=ngay,
                    cccd=chuan_so(lay("dinh_danh")) or chuan_so(lay("cccd")),
                    chu_ho=gon(lay("chu_ho")), tinh=ten_tinh(tinh),
                    xa=ten_xa(gon(lay("xa")) or dau.get("xa", ""), tinh),
                    nam_hoc=dau.get("nam_hoc", ""), nguon=p.name, sheet=ws.title, dong=so)
            for ten_cot in ("gioi_tinh", "dan_toc", "thon", "khuyet_tat", "hcdb", "cap_hoc", "truong", "knht"):
                setattr(t, ten_cot, gon(lay(ten_cot)))
            kq.tre.append(t)
    wb.close()
    if not kq.loai:
        kq.loi = "Không tìm thấy cột 'Họ tên' và 'Ngày sinh'"
    elif not kq.tre:
        kq.loi = "Không có dòng dữ liệu nào"
    return kq


# ---------------------------------------------------------------- lọc, kiểm tra

def loc(tre, xa=None, thon=None, truong=None) -> list[Tre]:
    """Lọc danh sách. Mỗi điều kiện là tập giá trị được chọn, None nghĩa là lấy tất cả."""
    return [t for t in tre
            if (xa is None or (t.xa or CHUA_GHI) in xa)
            and (thon is None or (t.thon or CHUA_GHI) in thon)
            and (truong is None or (t.truong or CHUA_GHI) in truong)]


def loi_so(t: Tre) -> str:
    """Lỗi cấu trúc của số định danh, rỗng nếu số hợp lệ.

    12 chữ số: 3 số mã nơi khai sinh, 1 số thế kỷ và giới tính, 2 số cuối năm sinh, 6 số thứ tự.
    """
    so = t.cccd
    if not re.fullmatch(r"\d{12}", so):
        return "không đủ 12 chữ số"
    if so[:3] not in MA_TINH and so[:3] <= "100":
        return "mã nơi khai sinh không có thật"
    if t.nam_sinh:
        if so[4:6] != f"{t.nam_sinh % 100:02d}":
            return "không khớp năm sinh"
        if int(so[3]) // 2 != t.nam_sinh // 100 - 19:
            return "không khớp thế kỷ sinh"
    return ""


def gioi_theo_so(t: Tre) -> str:
    return "Nam" if int(t.cccd[3]) % 2 == 0 else "Nữ"


def chinh_ly(tre) -> list[Tre]:
    """Sửa những chỗ chắc chắn sai theo logic và đánh dấu chỗ cần người xem. Trả về danh sách mới.

    Chỉ dựa vào chính các file đầu vào. Cần đưa cả danh sách một lần để đối chiếu các trẻ với nhau.
    """
    hop_le = [bool(t.cccd) and not loi_so(t) for t in tre]

    # Số thứ tự được cấp tăng dần trong năm, nên số lớn gấp nhiều lần các trẻ cùng mã tỉnh là dấu hiệu gõ nhầm.
    thu_tu = defaultdict(list)
    for t, ok in zip(tre, hop_le):
        if ok:
            thu_tu[t.cccd[:3]].append(int(t.cccd[6:]))
    nguong = {ma: 10 * sorted(ds)[int(len(ds) * 0.95)] for ma, ds in thu_tu.items() if len(ds) >= 30}
    bat_thuong = [ok and int(t.cccd[6:]) > nguong.get(t.cccd[:3], 10 ** 6) for t, ok in zip(tre, hop_le)]

    # Tên chỉ gặp ở một giới, lấy từ các trẻ có giới tính và số định danh khớp nhau.
    gioi_cua_ten = defaultdict(Counter)
    for t, ok, la in zip(tre, hop_le, bat_thuong):
        if ok and not la and gioi_theo_so(t) == t.gioi_tinh:
            gioi_cua_ten[khoa_ten(t.ho_ten).split(" ")[-1]][t.gioi_tinh] += 1

    dem_so = Counter(t.cccd for t in tre if t.cccd)
    dem_nguoi = Counter((khoa_ten(t.ho_ten), t.ngay_sinh) for t in tre)
    kq = []
    for t, ok, la in zip(tre, hop_le, bat_thuong):
        moi, sua, xem = {}, [], []
        ten = gon(re.sub(r"\(.*?\)", " ", t.ho_ten))
        if ten and ten != t.ho_ten:
            sua.append(f"Họ tên: bỏ phần ghi chú trong ngoặc của \"{t.ho_ten}\"")
            moi["ho_ten"] = ten
        if not t.cccd:
            xem.append("Chưa có số định danh")
        elif not ok:
            xem.append("Số định danh sai: " + loi_so(t))
        elif la:
            xem.append("Số định danh bất thường, có thể gõ nhầm")
        elif t.gioi_tinh != gioi_theo_so(t):
            gioi = gioi_theo_so(t)
            dem = gioi_cua_ten[khoa_ten(ten).split(" ")[-1]]
            if t.gioi_tinh and not dem[gioi] and dem[t.gioi_tinh] >= 5:
                xem.append("Số định danh trái với giới tính và họ tên")
            else:
                sua.append(f"Giới tính: {t.gioi_tinh or 'trống'} thành {gioi}, theo số định danh")
                moi["gioi_tinh"] = gioi
        if t.cccd and dem_so[t.cccd] > 1:
            xem.append("Trùng số định danh")
        if dem_nguoi[khoa_ten(t.ho_ten), t.ngay_sinh] > 1:
            xem.append("Trùng họ tên và ngày sinh")
        if not re.fullmatch(r"\d\d/\d\d/\d{4}", t.ngay_sinh):
            xem.append("Ngày sinh thiếu hoặc sai dạng")
        if moi.get("gioi_tinh", t.gioi_tinh) not in ("Nam", "Nữ"):
            xem.append("Giới tính thiếu hoặc sai")
        if _ten_la(ten):
            xem.append("Họ tên có thể gõ sai")
        if t.truong and not t.dan_toc:  # chỉ file PCGD có hai cột này
            xem.append("Chưa ghi dân tộc")
        kq.append(replace(t, **moi, da_sua="; ".join(sua), can_xem=tuple(xem)))
    return kq


def _ten_la(ten: str) -> bool:
    """Có ký tự lạ, hoặc có tiếng tận cùng c, ch, p, t mà thiếu dấu sắc/nặng (vd "Trưc")."""
    if re.search(r"[^\w\s'-]|\d|_", ten):
        return True
    for tu in unicodedata.normalize("NFD", ten.lower()).split():
        goc = "".join(c for c in tu if not unicodedata.combining(c))
        if re.search(r"(c|ch|p|t)$", goc) and not {"\u0301", "\u0323"} & set(tu):
            return True
    return False


def can_kiem_tra(tre) -> list[tuple[Tre, str]]:
    """Các điểm cần xem của danh sách đã qua chinh_ly()."""
    return [(t, x) for t in tre for x in t.can_xem]


def thong_ke(tre, thuoc_tinh):
    """Đếm theo nhóm. Trả về (các năm sinh, [(khoá nhóm, số liệu)], số liệu tổng).

    Số liệu gồm: số trẻ từng năm sinh, tổng, nam, nữ, chưa có số định danh.
    """
    nam = sorted({t.nam_sinh for t in tre if t.nam_sinh})

    def dem(ds):
        y = Counter(t.nam_sinh for t in ds)
        return [y[n] for n in nam] + [len(ds), sum(t.gioi_tinh == "Nam" for t in ds),
                                      sum(t.gioi_tinh == "Nữ" for t in ds), sum(not t.cccd for t in ds)]

    nhom = defaultdict(list)
    for t in tre:
        nhom[tuple(getattr(t, a) for a in thuoc_tinh)].append(t)
    khoa = sorted(nhom, key=lambda k: (bo_dau(k[0]) if len(k) > 1 else "", -len(nhom[k])))
    return nam, [(k, dem(nhom[k])) for k in khoa], dem(tre)


# ---------------------------------------------------------------- xuất báo cáo

COT_DS = [  # tiêu đề, thuộc tính, độ rộng
    ("STT", None, 6), ("Phường/Xã", "xa", 24), ("Thôn/xóm", "thon", 25), ("Họ tên", "ho_ten", 26),
    ("Ngày sinh", "ngay_sinh", 12), ("Năm sinh", "nam_sinh", 9), ("Giới tính", "gioi_tinh", 9),
    ("Dân tộc", "dan_toc", 10), ("Số định danh", "cccd", 15), ("Số ĐDCN chủ hộ", "chu_ho", 16),
    ("Loại khuyết tật", "khuyet_tat", 20), ("HCĐB", "hcdb", 12), ("Cấp học", "cap_hoc", 11),
    ("Trường", "truong", 46), ("Có KNHT", "knht", 9),
    ("Đã sửa theo logic", "da_sua", 46), ("Nguồn số định danh", "nguon_so", 23), ("Thường trú (theo biểu công an)", "xa_tt", 27), ("File nguồn", "nguon", 24), ("Dòng", "dong", 7),
]


def _dinh_dang(wb):
    f = {"font_name": "Times New Roman", "font_size": 12, "valign": "vcenter"}
    b = {**f, "border": 1}
    return {
        "chu": wb.add_format(f), "dam": wb.add_format({**f, "bold": True}),
        "nho": wb.add_format({**f, "font_size": 11, "italic": True}),
        "td": wb.add_format({**f, "bold": True, "font_size": 14}),
        "giua": wb.add_format({**f, "align": "center"}),
        "giua_nghieng": wb.add_format({**f, "italic": True, "align": "center"}),
        "giua_dam": wb.add_format({**f, "bold": True, "align": "center"}),
        "giua_xuong": wb.add_format({**f, "bold": True, "align": "center", "text_wrap": True}),
        "nghieng": wb.add_format({**f, "bold": True, "italic": True}),
        "cot": wb.add_format({**b, "bold": True, "align": "center", "text_wrap": True, "bg_color": "#DDEBF7"}),
        "cot_trang": wb.add_format({**b, "bold": True, "align": "center", "text_wrap": True}),
        "o": wb.add_format(b), "o_giua": wb.add_format({**b, "align": "center"}),
        "o_xuong": wb.add_format({**b, "text_wrap": True}),
        "so": wb.add_format({**b, "align": "right", "num_format": "#,##0;-#,##0;-"}),
        "so_dam": wb.add_format({**b, "bold": True, "align": "right", "num_format": "#,##0;-#,##0;-"}),
        "o_dam": wb.add_format({**b, "bold": True}),
    }


def _ghi_bang(ws, f, cot, hang, dong=0):
    """Bảng dữ liệu dạng danh sách: cột là [(tiêu đề, độ rộng)], hàng là list giá trị."""
    for j, (ten, rong) in enumerate(cot):
        ws.set_column(j, j, rong)
        ws.write(dong, j, ten, f["cot"])
    for i, h in enumerate(hang, dong + 1):
        for j, v in enumerate(h):
            if isinstance(v, int):
                ws.write_number(i, j, v, f["o_giua"])
            else:
                ws.write_string(i, j, v or "", f["o"]) if v else ws.write_blank(i, j, None, f["o"])
    ws.freeze_panes(dong + 1, 0)
    if hang:
        ws.autofilter(dong, 0, dong + len(hang), len(cot) - 1)
    ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 0); ws.repeat_rows(dong)


def xuat_tong_hop(tre, duong_dan, mo_ta_loc="Tất cả") -> None:
    """Báo cáo tổng hợp: số liệu, danh sách gộp và các dòng cần kiểm tra."""
    wb = xlsxwriter.Workbook(str(duong_dan))
    f = _dinh_dang(wb)
    ws = wb.add_worksheet("Tổng hợp")
    ds = wb.add_worksheet("Danh sách")
    kt = wb.add_worksheet("Cần kiểm tra")
    ds_sua = wb.add_worksheet("Đã sửa")

    # --- Danh sách
    hang = [[i if a is None else getattr(t, a) for _, a, _ in COT_DS] for i, t in enumerate(tre, 1)]
    _ghi_bang(ds, f, [(a, c) for a, _, c in COT_DS], hang)
    n = len(tre)
    cot = {a: xlsxwriter.utility.xl_col_to_name(j) for j, (_, a, _) in enumerate(COT_DS) if a}
    vung = {a: f"'Danh sách'!${c}$2:${c}${n + 1}" for a, c in cot.items()}
    for i, t in enumerate(tre):  # năm sinh tính từ ngày sinh để sửa một chỗ là đủ
        if t.nam_sinh:
            ds.write_formula(i + 1, 5, f"=VALUE(RIGHT({cot['ngay_sinh']}{i + 2},4))", f["o_giua"], t.nam_sinh)

    # --- Cần kiểm tra
    ck = can_kiem_tra(tre)
    _ghi_bang(kt, f, [("Nội dung cần kiểm tra", 36), ("Họ tên", 26), ("Ngày sinh", 12), ("Giới tính", 9),
                      ("Số định danh", 15), ("Phường/Xã", 24), ("Thôn/xóm", 25), ("Trường", 46),
                      ("File nguồn", 24), ("Dòng", 7)],
              [[x, t.ho_ten, t.ngay_sinh, t.gioi_tinh, t.cccd, t.xa, t.thon, t.truong, t.nguon, t.dong]
               for t, x in sorted(ck, key=lambda c: c[1])])

    _ghi_bang(ds_sua, f, [("Nội dung đã sửa", 60), ("Họ tên", 26), ("Ngày sinh", 12), ("Số định danh", 15),
                          ("Phường/Xã", 24), ("Thôn/xóm", 25), ("Trường", 46), ("File nguồn", 24), ("Dòng", 7)],
              [[t.da_sua, t.ho_ten, t.ngay_sinh, t.cccd, t.xa, t.thon, t.truong, t.nguon, t.dong]
               for t in tre if t.da_sua])

    # --- Tổng hợp
    nam = sorted({t.nam_sinh for t in tre if t.nam_sinh})
    ws.set_column(0, 0, 46); ws.set_column(1, 1, 26); ws.set_column(2, 2 + len(nam) + 3, 10)
    ws.write(0, 0, "BÁO CÁO TỔNG HỢP ĐỐI TƯỢNG PHỔ CẬP GIÁO DỤC", f["td"])
    ws.write(1, 0, "Năm học: " + ", ".join(sorted({t.nam_hoc for t in tre if t.nam_hoc})), f["chu"])
    ws.write(2, 0, "Điều kiện lọc: " + mo_ta_loc, f["chu"])
    ws.write(3, 0, "File nguồn: " + ", ".join(dict.fromkeys(t.nguon for t in tre)), f["chu"])
    ws.write(4, 0, "Số liệu là công thức tính từ sheet Danh sách, sửa danh sách thì số liệu tự cập nhật.", f["nho"])
    r = 6

    def dem(dk):
        return "=COUNTIFS(" + ",".join(f"{vung[a]},{v}" for a, v in dk) + ")"

    def bang(tieu_de, nhan, thuoc_tinh):
        nonlocal r
        nam, hang, tong = thong_ke(tre, thuoc_tinh)
        ws.write(r, 0, tieu_de, f["dam"]); r += 1
        so_nhan = 2  # nhãn luôn chiếm cột A:B, bảng một nhãn thì gộp hai cột
        if len(nhan) == 1:
            ws.merge_range(r, 0, r, 1, nhan[0], f["cot"])
        else:
            for j, v in enumerate(nhan):
                ws.write(r, j, v, f["cot"])
        for j, v in enumerate([str(y) for y in nam] + COT_DEM):
            ws.write(r, so_nhan + j, v, f["cot"])
        ws.set_row(r, 34)
        r += 1
        dau = r
        for k, so in hang:
            if len(k) == 1:
                ws.merge_range(r, 0, r, 1, k[0] or CHUA_GHI, f["o"])
            else:
                for j, v in enumerate(k):
                    ws.write(r, j, v or CHUA_GHI, f["o"])
            dk = [(a, f"${'AB'[j]}${r + 1}" if k[j] else '""') for j, a in enumerate(thuoc_tinh)]
            them = [("nam_sinh", y) for y in nam] + [
                ("ho_ten", '"?*"'), ("gioi_tinh", '"Nam"'), ("gioi_tinh", '"Nữ"'), ("cccd", '""')]
            for j, (d, v) in enumerate(zip(them, so)):
                ws.write_formula(r, so_nhan + j, dem(dk + [d]), f["so"], v)
            r += 1
        ws.merge_range(r, 0, r, 1, "Tổng cộng", f["o_dam"])
        for j, v in enumerate(tong):
            c = xlsxwriter.utility.xl_col_to_name(so_nhan + j)
            ws.write_formula(r, so_nhan + j, f"=SUM({c}{dau + 1}:{c}{r})", f["so_dam"], v)
        r += 2

    if tre:
        bang("1. Theo phường/xã", ["Phường/Xã"], ["xa"])
        bang("2. Theo thôn/khối", ["Phường/Xã", "Thôn/khối"], ["xa", "thon"])
        bang("3. Theo trường đang học", ["Trường"], ["truong"])
        bang("4. Theo dân tộc", ["Dân tộc"], ["dan_toc"])
        ws.write(r, 0, "5. Dữ liệu cần kiểm tra", f["dam"]); r += 1
        for v, sl in Counter(x for _, x in ck).most_common():
            ws.merge_range(r, 0, r, 1, v, f["o"])
            ws.write_formula(r, 2, f"=COUNTIF('Cần kiểm tra'!$A$2:$A${len(ck) + 1},$A${r + 1})", f["so"], sl)
            r += 1
    ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 0)
    wb.close()


def _ghi_chu(t: Tre) -> str:
    if not t.cccd:
        return "Chưa có số định danh"
    return "Số định danh cần kiểm tra" if any("định danh" in x for x in t.can_xem) else ""


def xuat_bieu_cong_an(tre, duong_dan, nguoi_ky="", ngay: date | None = None) -> None:
    """Biểu lấy xác nhận công an của MỘT phường/xã, mỗi độ tuổi một sheet."""
    ngay = ngay or date.today()
    xa = tre[0].xa or "Phường/Xã ……………"
    ten_ngan = re.sub(r"^(Phường|Xã|Thị trấn|Đặc khu) ", "", xa)
    nhom = defaultdict(list)
    for t in tre:  # trẻ dưới 2 tuổi ghép vào sheet 2 TUỔI như file mẫu
        nhom[max(t.tuoi, 2) if t.tuoi is not None else None].append(t)
    wb = xlsxwriter.Workbook(str(duong_dan))
    f = _dinh_dang(wb)
    for tuoi in sorted(nhom, key=lambda x: (x is None, x)):
        ds = nhom[tuoi]
        ws = wb.add_worksheet(f"{tuoi} TUỔI" if tuoi is not None else "CHƯA RÕ TUỔI")
        for j, w in enumerate((5.6, 26, 13, 9, 16, 17, 17, 25, 26)):
            ws.set_column(j, j, w)
        nh = ds[0].nam_hoc
        ws.merge_range("A1:C1", f"UBND {xa.upper()}", f["giua_dam"])
        ws.merge_range("A2:C2", ("CÔNG TÁC PHỔ CẬP GDMN " if (tuoi or 0) <= 5 else "CÔNG TÁC PHỔ CẬP GIÁO DỤC ") + nh[:4],
                       f["giua_dam"])
        ws.merge_range("A4:I4", "DANH SÁCH XÁC THỰC, ĐỒNG BỘ SỐ ĐỊNH DANH CÁ NHÂN", f["giua_dam"])
        ws.merge_range("A5:I5", f"NĂM HỌC: {nh}", f["giua_dam"])
        for c, v in zip("ABCDEF", ("STT", "Họ tên", "Ngày sinh", "Giới tính", "CMND/CCCD",
                                   "Số định danh cá nhân khai báo")):
            ws.merge_range(f"{c}7:{c}8", v, f["cot_trang"])
        ws.merge_range("G7:H7", "Thông tin thường trú", f["cot_trang"])
        ws.write("G8", "Tỉnh/Thành Phố", f["cot_trang"]); ws.write("H8", "Phường/Xã", f["cot_trang"])
        ws.merge_range("I7:I8", "Ghi chú", f["cot_trang"])
        ws.set_row(6, 20); ws.set_row(7, 34)
        for i, t in enumerate(ds):
            r = 8 + i
            ws.write_number(r, 0, i + 1, f["o_giua"])
            for j, (v, kieu) in enumerate(((t.ho_ten, "o"), (t.ngay_sinh, "o_giua"), (t.gioi_tinh, "o_giua"),
                                           (t.cccd, "o_giua"), (t.cccd, "o_giua"),
                                           (t.tinh_tt or t.tinh, "o"), (t.xa_tt or t.xa, "o"),
                                           (_ghi_chu(t), "o")), 1):
                ws.write_string(r, j, v, f[kieu]) if v else ws.write_blank(r, j, None, f[kieu])
        r = 8 + len(ds) + 1
        ws.write(r, 1, f"Danh sách này gồm có: {len(ds)} Trẻ", f["nghieng"])
        ws.merge_range(r + 1, 6, r + 1, 8, f"{ten_ngan}, ngày {ngay.day} tháng {ngay.month} năm {ngay.year}", f["giua_nghieng"])
        ws.merge_range(r + 2, 0, r + 2, 4, f"XÁC NHẬN CỦA CÔNG AN {xa.upper()}", f["giua_dam"])
        ws.merge_range(r + 2, 6, r + 2, 8, "HIỆU TRƯỞNG", f["giua_dam"])
        ws.merge_range(r + 8, 0, r + 8, 4, "…......................................", f["giua"])
        ws.merge_range(r + 8, 6, r + 8, 8, nguoi_ky, f["giua_dam"])
        ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 0); ws.repeat_rows(6, 7)
        ws.set_margins(left=0.44, right=0.17, top=0.4, bottom=0.37)
    wb.close()


# ---------------------------------------------------------------- so sánh

@dataclass
class SoSanh:
    khop: list = field(default_factory=list)       # (pcgd, biểu, [(mục, giá trị pcgd, giá trị biểu, ghi chú)])
    nghi: list = field(default_factory=list)       # (pcgd, biểu) có thể cùng một trẻ
    trung_so: list = field(default_factory=list)   # (pcgd, biểu) cùng số nhưng là hai trẻ khác nhau
    chi_pcgd: list = field(default_factory=list)   # (trẻ, nhận định, cần kiểm tra?)
    chi_bieu: list = field(default_factory=list)
    truong: str = ""                               # trường lập biểu, suy ra từ các trẻ khớp


def _dao_ngay_thang(a: str, b: str) -> bool:
    return a != b and len(a) == len(b) == 10 and a[:2] == b[3:5] and a[3:5] == b[:2] and a[6:] == b[6:]


def so_sanh(pcgd, bieu) -> SoSanh:
    kq = SoSanh()
    con_a, con_b = dict(enumerate(pcgd)), dict(enumerate(bieu))
    cap = []

    def giong(x, y):
        return SequenceMatcher(None, bo_dau(x.ho_ten), bo_dau(y.ho_ten)).ratio()

    def ghep(khoa, noi, dieu_kien=lambda x, y: True):
        """Ghép khi khoá chỉ có đúng một trẻ ở mỗi bên."""
        ga, gb = defaultdict(list), defaultdict(list)
        for i, t in con_a.items():
            ga[khoa(t)].append(i)
        for i, t in con_b.items():
            gb[khoa(t)].append(i)
        for k, ia in ga.items():
            ib = gb.get(k, [])
            if k and len(ia) == len(ib) == 1 and dieu_kien(con_a[ia[0]], con_b[ib[0]]):
                noi.append((con_a.pop(ia[0]), con_b.pop(ib[0])))

    def cung_tre(x, y):
        if x.ngay_sinh == y.ngay_sinh or giong(x, y) >= 0.8:
            return True
        kq.trung_so.append((x, y))
        return False

    def co_the_cung(x, y):
        if x.cccd and y.cccd and not loi_so(x) and not loi_so(y):
            return sum(c != d for c, d in zip(x.cccd, y.cccd)) <= 2  # hai số đều hợp lệ mà khác hẳn: hai trẻ
        return True

    ghep(lambda t: t.cccd, cap, cung_tre)
    ghep(lambda t: (khoa_ten(t.ho_ten), t.ngay_sinh), cap)
    ghep(lambda t: (bo_dau(t.ho_ten), t.ngay_sinh), cap)
    ghep(lambda t: (bo_dau(t.ho_ten), t.nam_sinh), kq.nghi, co_the_cung)
    theo_ngay = defaultdict(list)
    for j, y in con_b.items():
        theo_ngay[y.ngay_sinh].append(j)
    for i, x in list(con_a.items()):
        ung = [j for j in theo_ngay[x.ngay_sinh]
               if j in con_b and giong(x, con_b[j]) >= 0.8 and co_the_cung(x, con_b[j])]
        if len(ung) == 1:
            kq.nghi.append((con_a.pop(i), con_b.pop(ung[0])))

    if cap:
        kq.truong = Counter(x.truong for x, _ in cap).most_common(1)[0][0]
    for x, y in cap:
        lech = []
        if khoa_ten(x.ho_ten) != khoa_ten(y.ho_ten):
            lech.append(("Họ tên", x.ho_ten, y.ho_ten, ""))
        if x.ngay_sinh != y.ngay_sinh:
            lech.append(("Ngày sinh", x.ngay_sinh, y.ngay_sinh,
                         "Đảo ngày và tháng" if _dao_ngay_thang(x.ngay_sinh, y.ngay_sinh) else ""))
        if x.gioi_tinh != y.gioi_tinh:
            so = next((t for t in (x, y) if t.cccd and not loi_so(t)), None)
            lech.append(("Giới tính", x.gioi_tinh, y.gioi_tinh,
                         f"Theo số định danh là {gioi_theo_so(so)}" if so else ""))
        if x.cccd and x.cccd != y.cccd:
            lech.append(("Số định danh", x.cccd, y.cccd, "Số trong PCGD " + loi_so(x) if loi_so(x) else ""))
        if x.truong != kq.truong:
            lech.append(("Trường", x.truong, kq.truong, "Trẻ có trong biểu của trường này"))
        kq.khop.append((x, y, lech))

    cac_xa = {t.xa for t in pcgd}
    nam_b, nam_a = {t.nam_sinh for t in bieu}, {t.nam_sinh for t in pcgd}
    for x in con_a.values():
        if x.truong != kq.truong:
            kq.chi_pcgd.append((x, "Học trường khác", False))
        elif x.nam_sinh not in nam_b:
            kq.chi_pcgd.append((x, "Biểu không có độ tuổi này", False))
        else:
            kq.chi_pcgd.append((x, "Ghi học trường này nhưng không có trong biểu", True))
    for y in con_b.values():
        if y.xa not in cac_xa:
            kq.chi_bieu.append((y, "Thường trú ở xã/phường khác" if y.xa else "Chưa ghi phường/xã", not y.xa))
        elif y.nam_sinh not in nam_a:
            kq.chi_bieu.append((y, "Chưa có file PCGD của năm sinh này", False))
        else:
            kq.chi_bieu.append((y, "Thường trú trong địa bàn nhưng không có trong PCGD", True))
    return kq


def dien_so(pcgd, bieu) -> list[Tre]:
    """Điền số định danh còn thiếu và nơi thường trú từ biểu công an, trả về danh sách mới.

    Chỉ điền cho trẻ khớp chắc chắn (cùng họ tên và ngày sinh) và chỉ dùng số đúng cấu trúc.
    Số đã có trong file PCGD được giữ nguyên, kể cả khi khác biểu.
    """
    dung = {t.cccd: t for t in reversed(bieu) if t.cccd and not loi_so(t)}  # bỏ trẻ lặp lại ở nhiều biểu
    theo_dong = {(x.nguon, x.sheet, x.dong): y for x, y, _ in so_sanh(pcgd, list(dung.values())).khop}
    kq = []
    for t in pcgd:
        y = theo_dong.get((t.nguon, t.sheet, t.dong))
        moi = {}
        if y and y.xa:
            moi.update(xa_tt=y.xa, tinh_tt=y.tinh)
        if y and not t.cccd:
            moi.update(cccd=y.cccd, nguon_so="Điền từ biểu công an")
        kq.append(replace(t, **moi) if moi else t)
    return kq


MAU_KHAC = [
    ("Nội dung", "Danh sách trẻ phổ cập trên địa bàn phường/xã, học ở mọi trường",
     "Danh sách trẻ của một trường, gửi công an phường xác nhận số định danh"),
    ("Cách chia", "Mỗi năm sinh một file", "Một file, mỗi độ tuổi một sheet"),
    ("Phường/xã", "Ghi một lần ở đầu trang, áp dụng cho cả file", "Ghi riêng cho từng trẻ, theo nơi thường trú"),
    ("Số định danh", "Cột CCCD, trẻ chưa có số ghi 000000000000", "Hai cột CMND/CCCD và Số định danh khai báo"),
    ("Chỉ PCGD có", "Thôn/xóm, số ĐDCN chủ hộ, dân tộc, khuyết tật, HCĐB, cấp học, trường, KNHT", ""),
    ("Chỉ biểu công an có", "", "Tỉnh và phường/xã thường trú của từng trẻ, phần ký xác nhận"),
]


def xuat_so_sanh(kq: SoSanh, pcgd, bieu, duong_dan) -> None:
    wb = xlsxwriter.Workbook(str(duong_dan))
    f = _dinh_dang(wb)
    ws = wb.add_worksheet("Tóm tắt")
    thieu = [(x, y) for x, y, _ in kq.khop if not x.cccd and y.cccd]
    lech = [(x, y, m) for x, y, l in kq.khop for m in l]

    ws.write(0, 0, "SO SÁNH DANH SÁCH PCGD VỚI BIỂU LẤY XÁC NHẬN CÔNG AN", f["td"])
    ws.write(1, 0, "File PCGD: " + ", ".join(dict.fromkeys(t.nguon for t in pcgd)), f["chu"])
    ws.write(2, 0, "Biểu công an: " + ", ".join(dict.fromkeys(t.nguon for t in bieu)), f["chu"])
    ws.write(3, 0, f"Trường lập biểu (suy ra từ các trẻ khớp): {kq.truong}", f["chu"])
    nam = sorted({t.nam_sinh for t in pcgd + bieu if t.nam_sinh})
    ws.write(5, 0, "1. Số trẻ theo năm sinh", f["dam"])
    ws.write(6, 0, "Chỉ tiêu", f["cot"])
    for j, v in enumerate([str(y) for y in nam] + ["Tổng"], 1):
        ws.write(6, j, v, f["cot"])
    dong = [
        ("Số trẻ trong file PCGD", [t.nam_sinh for t in pcgd]),
        ("Số trẻ trong biểu công an", [t.nam_sinh for t in bieu]),
        ("Khớp (có ở cả hai bên)", [x.nam_sinh for x, _, _ in kq.khop]),
        ("   trong đó lệch ít nhất một thông tin", [x.nam_sinh for x, _, l in kq.khop if l]),
        ("   trong đó PCGD chưa có số, biểu công an có", [x.nam_sinh for x, _ in thieu]),
        ("Nghi cùng một trẻ, cần xem lại", [x.nam_sinh for x, _ in kq.nghi]),
        ("Chỉ có trong PCGD, học trường khác", [x.nam_sinh for x, _, k in kq.chi_pcgd if not k]),
        ("Chỉ có trong PCGD, cần kiểm tra", [x.nam_sinh for x, _, k in kq.chi_pcgd if k]),
        ("Chỉ có trong biểu, thường trú nơi khác hoặc ngoài độ tuổi", [x.nam_sinh for x, _, k in kq.chi_bieu if not k]),
        ("Chỉ có trong biểu, cần kiểm tra", [x.nam_sinh for x, _, k in kq.chi_bieu if k]),
    ]
    cuoi = xlsxwriter.utility.xl_col_to_name(len(nam))
    for i, (ten, v) in enumerate(dong, 7):
        ws.write(i, 0, ten, f["o"])
        for j, y in enumerate(nam, 1):
            ws.write_number(i, j, v.count(y), f["so"])
        ws.write_formula(i, len(nam) + 1, f"=SUM(B{i + 1}:{cuoi}{i + 1})", f["so_dam"], sum(v.count(y) for y in nam))
    r = 7 + len(dong) + 1
    ws.write(r, 0, "2. Các thông tin bị lệch ở trẻ khớp", f["dam"])
    ws.write(r + 1, 0, "Thông tin", f["cot"]); ws.write(r + 1, 1, "Số trẻ", f["cot"])
    r += 2
    for ten, sl in Counter(m[0] for _, _, m in lech).most_common():
        ws.write(r, 0, ten, f["o"]); ws.write_number(r, 1, sl, f["so"]); r += 1
    ws.set_column(0, 0, 58); ws.set_column(1, len(nam) + 1, 10)
    ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 0)

    ws = wb.add_worksheet("Khác nhau về mẫu")
    for j, (v, w) in enumerate((("", 22), ("File PCGD (đánh số)", 58), ("Biểu lấy xác nhận công an", 58))):
        ws.set_column(j, j, w); ws.write(0, j, v, f["cot"])
    for i, h in enumerate(MAU_KHAC, 1):
        for j, v in enumerate(h):
            ws.write(i, j, v, f["o_xuong"])
        ws.set_row(i, 34)
    ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 0)

    def vt(t):
        return f"{t.nguon}, dòng {t.dong}" if t.thon or t.truong else f"Sheet {t.sheet}, dòng {t.dong}"

    _ghi_bang(wb.add_worksheet("Lệch thông tin"), f,
              [("Thông tin lệch", 15), ("Họ tên (PCGD)", 26), ("Ngày sinh (PCGD)", 13), ("Trong PCGD", 44),
               ("Trong biểu công an", 30), ("Ghi chú", 32), ("Vị trí PCGD", 32), ("Vị trí biểu", 24)],
              [[m[0], x.ho_ten, x.ngay_sinh, m[1], m[2], m[3], vt(x), vt(y)]
               for x, y, m in sorted(lech, key=lambda l: l[2][0])])
    _ghi_bang(wb.add_worksheet("Bổ sung số định danh"), f,
              [("Họ tên", 26), ("Ngày sinh", 13), ("Thôn/xóm", 26), ("Số định danh theo biểu", 18),
               ("Vị trí PCGD", 32), ("Vị trí biểu", 24)],
              [[x.ho_ten, x.ngay_sinh, x.thon, y.cccd, vt(x), vt(y)] for x, y in thieu])
    _ghi_bang(wb.add_worksheet("Nghi cùng trẻ"), f,
              [("Lý do", 34), ("Họ tên (PCGD)", 26), ("Ngày sinh (PCGD)", 13), ("Số ĐD (PCGD)", 15),
               ("Họ tên (biểu)", 26), ("Ngày sinh (biểu)", 13), ("Số ĐD (biểu)", 15),
               ("Vị trí PCGD", 32), ("Vị trí biểu", 24)],
              [[ly_do, x.ho_ten, x.ngay_sinh, x.cccd, y.ho_ten, y.ngay_sinh, y.cccd, vt(x), vt(y)]
               for ly_do, x, y in
               [("Cùng tên, đảo ngày và tháng" if _dao_ngay_thang(x.ngay_sinh, y.ngay_sinh) else
                 "Cùng ngày sinh, tên gần giống" if x.ngay_sinh == y.ngay_sinh else
                 "Cùng tên và năm sinh, khác ngày", x, y) for x, y in kq.nghi]
               + [("Trùng số nhưng là hai trẻ khác nhau", x, y) for x, y in kq.trung_so]])
    for ten, ds in (("Chỉ có trong PCGD", kq.chi_pcgd), ("Chỉ có trong biểu", kq.chi_bieu)):
        ds = sorted(ds, key=lambda d: not d[2])
        _ghi_bang(wb.add_worksheet(ten), f,
                  [("Nhận định", 50), ("Cần kiểm tra", 12), ("Họ tên", 26), ("Ngày sinh", 13), ("Giới tính", 9),
                   ("Số định danh", 15), ("Phường/Xã", 24), ("Thôn/xóm", 26), ("Trường", 46), ("Vị trí", 32)],
                  [[nd, "Có" if k else "", t.ho_ten, t.ngay_sinh, t.gioi_tinh, t.cccd, t.xa, t.thon, t.truong, vt(t)]
                   for t, nd, k in ds])
    wb.close()
