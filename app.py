"""Giao diện tổng hợp báo cáo phổ cập giáo dục. Chạy: python app.py"""
import os
import re
import subprocess
import sys
import threading
import tkinter as tk
import traceback
import webbrowser
from collections import Counter
from pathlib import Path
from tkinter import filedialog, font, messagebox, ttk

import capnhat as cn
import tonghop as th

TEN_APP = "Tổng hợp báo cáo PCGD"
PHIEN_BAN = "1.1.2"
LOAI_EXCEL = [("File Excel", "*.xlsx *.xlsm")]
TOI_DA_DONG = 5000  # số dòng tối đa vẽ trên màn hình, file xuất ra luôn đủ
NHOM = {
    "Phường/xã": ["xa"],
    "Thôn/khối": ["xa", "thon"],
    "Trường": ["truong"],
    "Dân tộc": ["dan_toc"],
}


def tep_kem(ten):
    """Đường dẫn file đi kèm app, đúng cả khi chạy từ file .exe đã đóng gói."""
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / ten


class OChon(ttk.Frame):
    """Ô lọc chọn nhiều giá trị, dùng như bộ lọc của Excel. gia_tri = None là tất cả."""

    def __init__(self, cha, nhan, khi_doi):
        super().__init__(cha)
        self.nhan, self.khi_doi = nhan, khi_doi
        self.gia_tri = None
        self.ds = []  # [(giá trị, số trẻ)]
        ttk.Label(self, text=nhan).pack(anchor="w")
        self.nut = ttk.Button(self, width=32, command=self.mo)
        self.nut.pack(fill="x")
        self.ve_nut()

    def dat_ds(self, dem):
        self.ds = sorted(dem.items(), key=lambda x: th.bo_dau(x[0]))
        if self.gia_tri:  # bỏ các giá trị không còn trong danh sách, tập rỗng (chưa chọn gì) thì giữ
            self.gia_tri &= set(dem)
            if not self.gia_tri or len(self.gia_tri) == len(dem):
                self.gia_tri = None
        self.ve_nut()

    def mo_ta(self):
        if self.gia_tri is None:
            return "Tất cả"
        return "; ".join(v for v, _ in self.ds if v in self.gia_tri) or "Chưa chọn mục nào"

    def ve_nut(self):
        s = self.mo_ta()
        if self.gia_tri is not None and len(self.gia_tri) > 1:
            s = f"Đã chọn {len(self.gia_tri)}/{len(self.ds)}"
        self.nut.config(text=(s if len(s) <= 30 else s[:29] + "…") + "  ▾")

    def mo(self):
        if not self.ds:
            return
        w = tk.Toplevel(self)
        w.title("Lọc theo " + self.nhan.lower())
        w.transient(self.winfo_toplevel())
        w.geometry(f"430x420+{self.nut.winfo_rootx()}+{self.nut.winfo_rooty() + self.nut.winfo_height()}")
        tim = tk.StringVar()
        ttk.Label(w, text="Tìm nhanh (không cần gõ dấu):").pack(anchor="w", padx=8, pady=(8, 0))
        o = ttk.Entry(w, textvariable=tim)
        o.pack(fill="x", padx=8, pady=4)
        khung = ttk.Frame(w)
        khung.pack(fill="both", expand=True, padx=8)
        bang = ttk.Treeview(khung, show="tree", selectmode="browse")
        cuon = ttk.Scrollbar(khung, command=bang.yview)
        bang.config(yscrollcommand=cuon.set)
        cuon.pack(side="right", fill="y")
        bang.pack(side="left", fill="both", expand=True)
        ttk.Button(w, text="Xong", command=w.destroy).pack(pady=8)
        chon = {v for v, _ in self.ds} if self.gia_tri is None else set(self.gia_tri)

        def dang_hien():
            k = th.bo_dau(tim.get())
            return [(i, v, n) for i, (v, n) in enumerate(self.ds) if k in th.bo_dau(v)]

        def ve(*_):
            vi_tri = bang.yview()[0]
            bang.delete(*bang.get_children())
            hien = dang_hien()
            if hien:
                het = all(v in chon for _, v, _ in hien)
                bang.insert("", "end", iid="tat_ca", text=("☑" if het else "☐") + "  (Chọn tất cả)")
            for i, v, n in hien:
                bang.insert("", "end", iid=str(i), text=f"{'☑' if v in chon else '☐'}  {v}  ({n})")
            bang.yview_moveto(vi_tri)

        def bam(muc):
            if not muc:
                return
            nhom = {v for _, v, _ in dang_hien()} if muc == "tat_ca" else {self.ds[int(muc)][0]}
            if nhom <= chon:
                chon.difference_update(nhom)
            else:
                chon.update(nhom)
            self.gia_tri = None if len(chon) == len(self.ds) else set(chon)
            ve()
            self.ve_nut()
            self.khi_doi()

        bang.bind("<ButtonRelease-1>", lambda e: bam(bang.identify_row(e.y)))
        bang.bind("<space>", lambda e: bam(bang.focus()))
        w.bind("<Escape>", lambda e: w.destroy())
        tim.trace_add("write", ve)
        ve()
        w.wait_visibility()
        w.grab_set()
        o.focus_set()
        self.cua_so, self.bam, self.tim = w, bam, tim


def chu_dam(co):
    """Phông chữ của hệ thống, in đậm. Gọi theo bộ ("TkDefaultFont", cỡ) thì Windows thay bằng Arial."""
    f = font.nametofont("TkDefaultFont").copy()
    f.config(size=co, weight="bold")
    return f


class NutXuat(tk.Button):
    """Nút to, nền xanh. Giao diện Windows không cho đổi màu nền của ttk.Button nên dùng tk.Button."""

    NEN, RE_CHUOT, NHAN = "#1f6f54", "#2a8a69", "#17553f"

    def __init__(self, cha, ten, lenh):
        self.phong = chu_dam(12)  # phải giữ lại, mất biến là Tk xoá phông
        super().__init__(cha, text=ten, command=lenh, font=self.phong, fg="white", bg=self.NEN,
                         activeforeground="white", activebackground=self.NHAN, relief="flat", bd=0,
                         padx=20, pady=10, cursor="hand2")
        self.bind("<Enter>", lambda e: self.config(bg=self.RE_CHUOT), add="+")
        self.bind("<Leave>", lambda e: self.config(bg=self.NEN), add="+")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(TEN_APP)
        if sys.platform == "win32":
            self.iconbitmap(default=str(tep_kem("bieu_tuong.ico")))
        self.geometry("1180x780")
        self.minsize(1120, 660)
        self.file = {}  # đường dẫn -> KetQuaDoc
        self.tat_ca = []  # trẻ trong các file PCGD, đã điền số nếu có biểu công an
        self.da_loc = []
        ttk.Style(self).configure("Treeview", rowheight=24)
        self._tao_dau()
        self._tao_file()
        self._tao_loc()
        self._tao_xuat()
        self._tao_bang()
        self.cap_nhat()

    # ------------------------------------------------------------ dựng giao diện

    def _tao_dau(self):
        k = ttk.Frame(self)
        k.pack(fill="x", padx=10, pady=(8, 0))
        self.chu_phien_ban = ttk.Label(k, text=f"Phiên bản {PHIEN_BAN}")
        self.chu_phien_ban.pack(side="left")
        self.nut_ban_moi = ttk.Button(k, command=self.cap_nhat_app)  # chỉ hiện khi có bản mới
        ttk.Button(k, text="Hướng dẫn", command=self.huong_dan).pack(side="right")
        ttk.Button(k, text="Kiểm tra cập nhật", command=self.tim_ban_moi).pack(side="right", padx=6)

    def _tao_file(self):
        self.khung_file = ttk.LabelFrame(self, text=" 1. File Excel đầu vào ", padding=8)
        k = ttk.Frame(self.khung_file)
        self.khung_file.pack(fill="x", padx=10, pady=(10, 4))
        k.pack(fill="x")
        nut = ttk.Frame(k)
        nut.pack(side="right", fill="y", padx=(8, 0))
        for ten, lenh in (("Thêm file…", self.them_file), ("Thêm cả thư mục…", self.them_thu_muc),
                          ("Bỏ file đang chọn", self.bo_file), ("Xoá danh sách", self.xoa_het)):
            ttk.Button(nut, text=ten, command=lenh, width=20).pack(pady=1)
        self.bang_file = self._bang(k, [("File", 330), ("Phường/Xã", 190), ("Năm học", 90),
                                        ("Số trẻ", 70), ("Trạng thái", 300)], cao=6)
        self.tu_dien = tk.BooleanVar(value=False)
        self.o_dien = ttk.Checkbutton(self.khung_file, variable=self.tu_dien, command=self.tinh_lai,
                                      text="Lấy thêm số định danh còn thiếu và nơi thường trú từ biểu công an "
                                           "(chỉ bật khi biểu đã được công an xác nhận)")
        self.o_dien.pack(side="bottom", anchor="w", pady=(6, 0))

    def _tao_loc(self):
        k = ttk.LabelFrame(self, text=" 2. Chọn lọc ", padding=8)
        k.pack(fill="x", padx=10, pady=4)
        self.loc_xa = OChon(k, "Phường/Xã", self.cap_nhat)
        self.loc_thon = OChon(k, "Thôn/khối", self.cap_nhat)
        self.loc_truong = OChon(k, "Trường", self.cap_nhat)
        for o in (self.loc_xa, self.loc_thon, self.loc_truong):
            o.pack(side="left", padx=(0, 12))
        ttk.Button(k, text="Bỏ lọc", command=self.bo_loc).pack(side="left", anchor="s")

    def _tao_bang(self):
        k = ttk.Frame(self)
        k.pack(fill="both", expand=True, padx=10, pady=4)
        self.phong_tom_tat = chu_dam(11)
        self.tom_tat = ttk.Label(k, font=self.phong_tom_tat)
        self.tom_tat.pack(anchor="w", pady=(2, 4))
        self.the = ttk.Notebook(k)
        self.the.pack(fill="both", expand=True)
        t1, t2, t3, t4 = (ttk.Frame(self.the, padding=4) for _ in range(4))
        self.the.add(t1, text="Số liệu tổng hợp")
        self.the.add(t2, text="Danh sách")
        self.the.add(t3, text="Cần kiểm tra")
        self.the.add(t4, text="Đã sửa")
        h = ttk.Frame(t1)
        h.pack(fill="x", pady=(0, 4))
        ttk.Label(h, text="Tổng hợp theo:").pack(side="left")
        self.nhom = ttk.Combobox(h, values=list(NHOM), state="readonly", width=18)
        self.nhom.current(0)
        self.nhom.pack(side="left", padx=6)
        self.nhom.bind("<<ComboboxSelected>>", lambda e: self.ve_so_lieu())
        self.bang_so = self._bang(t1, [])
        cot = [("STT", 50), ("Họ tên", 190), ("Ngày sinh", 90), ("Giới tính", 70), ("Dân tộc", 75),
               ("Số định danh", 115), ("Phường/Xã", 170), ("Thôn/khối", 175), ("Trường", 300)]
        self.bang_ds = self._bang(t2, cot)
        self.bang_kt = self._bang(t3, [("Nội dung cần kiểm tra", 250)] + cot[1:4] + [cot[5]] + cot[7:]
                                  + [("File nguồn", 170), ("Dòng", 60)])
        self.bang_sua = self._bang(t4, [("Nội dung đã sửa", 360)] + cot[1:3] + [cot[5]] + cot[7:]
                                   + [("File nguồn", 170), ("Dòng", 60)])

    def _tao_xuat(self):
        k = ttk.LabelFrame(self, text=" 3. Xuất file Excel (theo bộ lọc đang chọn) ", padding=8)
        k.pack(side="bottom", fill="x", padx=10, pady=(4, 10))
        for ten, lenh in (("Soạn biểu công an…", self.xuat_bieu),
                          ("Báo cáo tổng hợp…", self.xuat_tong_hop),
                          ("So sánh với biểu công an…", self.so_sanh)):
            NutXuat(k, ten, lenh).pack(side="left", padx=(0, 10))
        self.nguoi_ky = tk.StringVar()
        ttk.Entry(k, textvariable=self.nguoi_ky, width=26).pack(side="right")
        ttk.Label(k, text="Hiệu trưởng ký biểu công an:").pack(side="right", padx=6)

    @staticmethod
    def _bang(cha, cot, cao=10):
        k = ttk.Frame(cha)
        k.pack(side="left", fill="both", expand=True)
        b = ttk.Treeview(k, show="headings", height=cao)
        doc, ngang = ttk.Scrollbar(k, command=b.yview), ttk.Scrollbar(k, orient="horizontal", command=b.xview)
        b.config(yscrollcommand=doc.set, xscrollcommand=ngang.set)
        doc.pack(side="right", fill="y")
        ngang.pack(side="bottom", fill="x")
        b.pack(fill="both", expand=True)
        App._dat_cot(b, cot)
        return b

    @staticmethod
    def _dat_cot(b, cot, so=()):
        b.config(columns=[c for c, _ in cot])
        for c, w in cot:
            canh = "e" if c in so else "w"
            b.heading(c, text=c, anchor=canh)
            b.column(c, width=w, minwidth=50, anchor=canh, stretch=False)

    @staticmethod
    def _do(b, hang):
        b.delete(*b.get_children())
        for h in hang[:TOI_DA_DONG]:
            b.insert("", "end", values=h)
        if len(hang) > TOI_DA_DONG:
            b.insert("", "end", values=["…", f"Còn {len(hang) - TOI_DA_DONG} dòng, xem trong file xuất ra"])

    # ------------------------------------------------------------ file đầu vào

    def nap(self, ds):
        """Đọc các file. File đã có trong danh sách thì đọc lại để lấy nội dung mới."""
        self.config(cursor="watch")
        try:
            for i, p in enumerate(ds, 1):
                self.tom_tat.config(text=f"Đang đọc {i}/{len(ds)}: {Path(p).name}")
                self.update_idletasks()
                self.file[os.path.abspath(p)] = th.doc_file(p)
        finally:
            self.config(cursor="")
        self.ve_file()
        self.tinh_lai()

    def them_file(self):
        self.nap(filedialog.askopenfilenames(title="Chọn các file Excel", filetypes=LOAI_EXCEL))

    def them_thu_muc(self):
        d = filedialog.askdirectory(title="Chọn thư mục chứa file Excel")
        if d:
            ds = sorted(p for p in Path(d).rglob("*.xls*") if not p.name.startswith("~$"))
            if ds:
                self.nap(ds)
            else:
                messagebox.showinfo(TEN_APP, "Thư mục này không có file Excel nào.")

    def bo_file(self):
        for i in self.bang_file.selection():
            self.file.pop(i, None)
        self.ve_file()
        self.tinh_lai()

    def xoa_het(self):
        self.file.clear()
        self.ve_file()
        self.tinh_lai()

    def ve_file(self):
        self.bang_file.delete(*self.bang_file.get_children())
        for p, k in self.file.items():
            xa = Counter(t.xa or th.CHUA_GHI for t in k.tre)
            ten_xa = next(iter(xa), "") if len(xa) <= 1 else f"{len(xa)} phường/xã"
            trang_thai = k.loi or ("Đã đọc" if k.loai == th.PCGD else "Biểu công an: chỉ để so sánh")
            self.bang_file.insert("", "end", iid=p, values=(
                Path(p).name, ten_xa, k.tre[0].nam_hoc if k.tre else "", len(k.tre), trang_thai))

    def huong_dan(self):
        w = tk.Toplevel(self)
        w.title(f"Hướng dẫn - {TEN_APP} {PHIEN_BAN}")
        w.transient(self)
        w.geometry("860x600")
        chu = tk.Text(w, wrap="word", font="TkDefaultFont", padx=14, pady=10, spacing1=2)
        cuon = ttk.Scrollbar(w, command=chu.yview)
        chu.config(yscrollcommand=cuon.set)
        cuon.pack(side="right", fill="y")
        chu.pack(fill="both", expand=True)
        nd = tep_kem("HUONG_DAN.txt").read_text(encoding="utf-8-sig")
        chu.insert("1.0", nd[nd.index("SOẠN BIỂU CÔNG AN"):])  # bỏ phần cài đặt ở đầu
        chu.config(state="disabled")
        w.bind("<Escape>", lambda e: w.destroy())

    # ------------------------------------------------------------ lọc và hiển thị

    def _tre(self, loai=th.PCGD):
        return [t for k in self.file.values() if k.loai == loai for t in k.tre]

    def tinh_lai(self):
        """Tính lại danh sách gộp và chỉnh lý khi đổi file hoặc bật/tắt việc lấy thêm số."""
        bieu = self._tre(th.BIEU_CA)
        self.o_dien.config(state="normal" if bieu else "disabled")
        self.tat_ca = self._tre()
        if bieu and self.tat_ca and self.tu_dien.get():
            self.tat_ca = th.dien_so(self.tat_ca, bieu)
        self.tat_ca = th.chinh_ly(self.tat_ca)
        self.cap_nhat()

    def bo_loc(self):
        for o in (self.loc_xa, self.loc_thon, self.loc_truong):
            o.gia_tri = None
        self.cap_nhat()

    def cap_nhat(self):
        tat_ca = self.tat_ca
        self.loc_xa.dat_ds(Counter(t.xa or th.CHUA_GHI for t in tat_ca))
        # Thôn và trường chỉ liệt kê các giá trị thuộc phường/xã đang chọn.
        theo_xa = th.loc(tat_ca, self.loc_xa.gia_tri)
        for o, a in ((self.loc_thon, "thon"), (self.loc_truong, "truong")):
            o.dat_ds(Counter(getattr(t, a) or th.CHUA_GHI for t in theo_xa))
        self.da_loc = ds = th.loc(theo_xa, None, self.loc_thon.gia_tri, self.loc_truong.gia_tri)
        kt = th.can_kiem_tra(ds)
        if not tat_ca:
            self.tom_tat.config(text="Chưa có dữ liệu. Bấm \"Thêm file…\" để chọn các file Excel.")
        else:
            da_dien = sum(bool(t.nguon_so) for t in ds)
            self.tom_tat.config(text=f"{len(ds)} trẻ (trên tổng {len(tat_ca)})   |   "
                                     f"Nam {sum(t.gioi_tinh == 'Nam' for t in ds)}   "
                                     f"Nữ {sum(t.gioi_tinh == 'Nữ' for t in ds)}   |   "
                                     f"Chưa có số định danh: {sum(not t.cccd for t in ds)}"
                                     + (f"   (đã lấy {da_dien} số từ biểu công an)" if da_dien else ""))
        sua = [t for t in ds if t.da_sua]
        self.the.tab(2, text=f"Cần kiểm tra ({len(kt)})")
        self.the.tab(3, text=f"Đã sửa ({len(sua)})")
        self._do(self.bang_sua, [(t.da_sua, t.ho_ten, t.ngay_sinh, t.cccd, t.thon, t.truong, t.nguon, t.dong)
                                 for t in sua])
        self._do(self.bang_ds, [(i, t.ho_ten, t.ngay_sinh, t.gioi_tinh, t.dan_toc, t.cccd, t.xa, t.thon, t.truong)
                                for i, t in enumerate(ds, 1)])
        self._do(self.bang_kt, [(x, t.ho_ten, t.ngay_sinh, t.gioi_tinh, t.cccd, t.thon, t.truong, t.nguon, t.dong)
                                for t, x in sorted(kt, key=lambda k: k[1])])
        self.ve_so_lieu()

    def ve_so_lieu(self):
        ten = self.nhom.get()
        nam, hang, tong = th.thong_ke(self.da_loc, NHOM[ten])
        nhan = ["Phường/Xã", "Thôn/khối"] if ten == "Thôn/khối" else [ten]
        so = [str(y) for y in nam] + th.COT_DEM
        self._dat_cot(self.bang_so, [(c, 360 if c == "Trường" else 220) for c in nhan]
                      + [(c, 110 if c == th.COT_DEM[-1] else 70) for c in so], so)
        dong = [[v or th.CHUA_GHI for v in k] + s for k, s in hang]
        if dong:
            dong.append(["TỔNG CỘNG"] + [""] * (len(nhan) - 1) + tong)
        self._do(self.bang_so, dong)

    # ------------------------------------------------------------ xuất file

    def _co_du_lieu(self):
        if not self.da_loc:
            messagebox.showwarning(TEN_APP, "Chưa có dữ liệu để xuất. Hãy thêm file hoặc nới bộ lọc.")
        return bool(self.da_loc)

    def _hoi_luu(self, ten):
        return filedialog.asksaveasfilename(title="Lưu file", defaultextension=".xlsx", filetypes=LOAI_EXCEL,
                                            initialfile=re.sub(r'[\\/:*?"<>|]', "-", ten))

    def _xong(self, duong_dan, them=""):
        if messagebox.askyesno(TEN_APP, f"Đã lưu:\n{duong_dan}\n{them}\nMở ngay?"):
            if sys.platform == "win32":
                os.startfile(duong_dan)
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(duong_dan)])

    def xuat_tong_hop(self):
        if not self._co_du_lieu():
            return
        loc = [f"{o.nhan}: {o.mo_ta()}" for o in (self.loc_xa, self.loc_thon, self.loc_truong) if o.gia_tri is not None]
        xa = {t.xa for t in self.da_loc}
        p = self._hoi_luu("Báo cáo tổng hợp PCGD" + (f" - {xa.pop()}" if len(xa) == 1 else "") + ".xlsx")
        if p:
            th.xuat_tong_hop(self.da_loc, p, " | ".join(loc) or "Tất cả")
            self._xong(p)

    def xuat_bieu(self):
        """Mỗi phường/xã một file, vì công an nơi nào xác nhận cho nơi đó."""
        if not self._co_du_lieu():
            return
        theo_xa = {}
        for t in self.da_loc:
            theo_xa.setdefault(t.xa, []).append(t)
        loi = Counter(x for _, x in th.can_kiem_tra(self.da_loc))
        nhac = "\nCần kiểm tra trước khi gửi:\n" + "\n".join(f"- {x}: {n}" for x, n in loi.most_common()) + "\n" if loi else ""

        def ten(xa):
            return re.sub(r'[\\/:*?"<>|]', "-", f"Biểu xác nhận công an - {xa or 'chưa ghi xã'}.xlsx")

        if len(theo_xa) == 1:
            xa, ds = next(iter(theo_xa.items()))
            p = self._hoi_luu(ten(xa))
            if p:
                th.xuat_bieu_cong_an(ds, p, self.nguoi_ky.get().strip())
                self._xong(p, nhac)
            return
        d = filedialog.askdirectory(title=f"Chọn thư mục lưu {len(theo_xa)} file (mỗi phường/xã một file)")
        if not d:
            return
        cu = [ten(x) for x in theo_xa if (Path(d) / ten(x)).exists()]
        if cu and not messagebox.askyesno(TEN_APP, f"Thư mục đã có {len(cu)} file trùng tên. Ghi đè?"):
            return
        for xa, ds in theo_xa.items():
            th.xuat_bieu_cong_an(ds, Path(d) / ten(xa), self.nguoi_ky.get().strip())
        self._xong(d, f"{len(theo_xa)} file, mỗi phường/xã một file.\n{nhac}")

    def so_sanh(self):
        if not self._co_du_lieu():
            return
        bieu = self._tre(th.BIEU_CA)
        if not bieu:
            p = filedialog.askopenfilename(title="Chọn biểu lấy xác nhận công an", filetypes=LOAI_EXCEL)
            if not p:
                return
            k = th.doc_file(p)
            if k.loi or k.loai != th.BIEU_CA:
                messagebox.showerror(TEN_APP, k.loi or "File này không phải biểu lấy xác nhận công an "
                                                       "(không có cột \"Số định danh cá nhân khai báo\").")
                return
            bieu = k.tre
        # So sánh trên dữ liệu chưa lấy thêm số, để thấy đủ chỗ thiếu.
        goc = th.loc(th.chinh_ly(self._tre()), self.loc_xa.gia_tri, self.loc_thon.gia_tri, self.loc_truong.gia_tri)
        kq = th.so_sanh(goc, bieu)
        p = self._hoi_luu("So sánh PCGD và biểu công an.xlsx")
        if p:
            th.xuat_so_sanh(kq, goc, bieu, p)
            self._xong(p, f"Khớp {len(kq.khop)} trẻ, trong đó {sum(1 for k in kq.khop if k[2])} trẻ lệch thông tin.\n")

    # ------------------------------------------------------------ cập nhật app

    def chay_nen(self, ham, xong):
        """Chạy ham() ở luồng riêng để cửa sổ không đứng, rồi gọi xong(kết quả, lỗi) ở luồng giao diện."""
        kq = []

        def chay():
            try:
                kq.append((ham(), None))
            except Exception as loi:  # noqa: BLE001 - lỗi được đưa ra giao diện ở xong()
                kq.append((None, loi))

        def cho():
            xong(*kq[0]) if kq else self.after(150, cho)

        threading.Thread(target=chay, daemon=True).start()
        cho()

    def tim_ban_moi(self, im_lang=False):
        def xong(ban, loi):
            if ban:
                self.ban_moi = ban
                self.nut_ban_moi.config(text=f"Có bản mới {ban.phien_ban}, bấm để cập nhật")
                self.nut_ban_moi.pack(side="left", padx=10)
                if not im_lang:
                    self.cap_nhat_app()
            elif not im_lang and loi:
                messagebox.showwarning(TEN_APP, str(loi) if isinstance(loi, cn.LoiCapNhat)
                                       else f"Chưa kiểm tra được bản mới ({loi}).")
            elif not im_lang:
                messagebox.showinfo(TEN_APP, f"Bạn đang dùng bản mới nhất ({PHIEN_BAN}).")

        self.chay_nen(lambda: cn.tim_ban_moi(PHIEN_BAN), xong)

    def cap_nhat_app(self):
        ban = self.ban_moi
        if not getattr(sys, "frozen", False):  # chạy từ mã nguồn thì không có file .exe để thay
            webbrowser.open(f"{cn.TRANG}/latest")
            return
        if not messagebox.askyesno(TEN_APP, f"Cập nhật từ bản {PHIEN_BAN} lên bản {ban.phien_ban}?\n\n{ban.ghi_chu}\n\n"
                                            "App sẽ tải bản mới rồi tự mở lại. Bạn cần thêm lại các file đang mở."):
            return
        exe = Path(sys.executable)
        phan_tram = [0]
        self.nut_ban_moi.config(state="disabled")

        def ve_tien_do():
            if phan_tram:
                self.nut_ban_moi.config(text=f"Đang tải {phan_tram[0]}%" if phan_tram[0] < 100 else "Đang kiểm tra bản mới")
                self.after(200, ve_tien_do)

        def xong(moi, loi):
            phan_tram.clear()
            self.nut_ban_moi.config(state="normal", text=f"Có bản mới {ban.phien_ban}, bấm để cập nhật")
            try:
                if loi:
                    raise loi
                cn.thay_va_mo_lai(exe, moi)
            except Exception as e:  # noqa: BLE001 - mọi lỗi đều dẫn tới cách tải tay
                ly_do = str(e) if isinstance(e, cn.LoiCapNhat) else f"Chưa cập nhật được ({e})."
                if messagebox.askyesno(TEN_APP, f"{ly_do}\n\nMở trang tải để tải tay?"):
                    webbrowser.open(f"{cn.TRANG}/latest")
                return
            self.destroy()

        self.chay_nen(lambda: cn.tai_ve(ban, exe, lambda p: phan_tram and phan_tram.__setitem__(0, p)), xong)
        ve_tien_do()

    def report_callback_exception(self, loai, loi, tb):
        """Mọi lỗi khi bấm nút đều hiện ra thay vì im lặng."""
        traceback.print_exception(loai, loi, tb)
        if isinstance(loi, (PermissionError, th.xlsxwriter.exceptions.FileCreateError)):
            messagebox.showerror(TEN_APP, "Không ghi được file. Nếu file đang mở trong Excel, hãy đóng lại rồi thử lại.")
        else:
            messagebox.showerror(TEN_APP, f"Có lỗi: {loi}")


def tu_kiem_tra(tham_so) -> int:
    """Chạy không cần người bấm: dựng giao diện và, nếu có tham số, soạn biểu từ một thư mục.

    Dùng khi đóng gói và trước khi thay bản mới: TongHopPCGD.exe --kiem-tra [thư mục vào] [file ra]
    """
    try:
        a = App()
        a.withdraw()
        a.update()
        th_muc = tham_so[:2]
        if th_muc:
            a.nap(sorted(Path(th_muc[0]).glob("*.xlsx")))
            th.xuat_bieu_cong_an(a.da_loc, th_muc[1])
        a.destroy()
        return 0
    except Exception:  # noqa: BLE001 - chỉ cần mã thoát, không được hiện hộp thoại
        traceback.print_exc()
        return 1


def chinh():
    if "--kiem-tra" in sys.argv:
        sys.exit(tu_kiem_tra(sys.argv[sys.argv.index("--kiem-tra") + 1:]))
    if sys.platform == "win32":  # chữ nét trên màn hình phóng to 125%, 150%
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError, OSError):
            pass
    a = App()
    if getattr(sys, "frozen", False):
        threading.Thread(target=cn.don_dep, args=(Path(sys.executable),), daemon=True).start()
        a.after(1500, lambda: a.tim_ban_moi(im_lang=True))
    a.mainloop()


if __name__ == "__main__":
    chinh()
