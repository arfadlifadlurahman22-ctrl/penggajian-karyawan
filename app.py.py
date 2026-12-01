"""
Aplikasi Penggajian Karyawan
Python 3 + Tkinter + MySQL (XAMPP) + mysql-connector-python

Install:  pip install mysql-connector-python openpyxl reportlab
Jalankan: python app.py   (pastikan MySQL di XAMPP sudah Start & db_penggajian sudah diimport)
"""
import os
import shutil
import subprocess
import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import mysql.connector

root = tk.Tk()

DB = dict(host="localhost", user="root", password="", database="db_penggajian")

# ---------------------------------------------------------------- tema & tampilan
NAVY, BLUE, BLUE_D = "#1F2A44", "#3B82F6", "#2563EB"
GREEN, RED, ORANGE, TEAL = "#10B981", "#EF4444", "#F59E0B", "#0EA5E9"
GRAY, LINE, ZEBRA = "#6B7280", "#E5E7EB", "#F5F7FB"


def setup_style():
    import tkinter.font as tkfont
    for n in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        tkfont.nametofont(n).configure(family="Segoe UI", size=10)
    st = ttk.Style(root)
    st.theme_use("clam")
    st.configure(".", background="white", foreground="#111827", font=("Segoe UI", 10))
    st.configure("TFrame", background="white")
    st.configure("TLabel", background="white", foreground="#111827")
    st.configure("TLabelframe", background="white", bordercolor=LINE,
                 lightcolor="white", darkcolor="white", relief="solid", borderwidth=1)
    st.configure("TLabelframe.Label", background="white", foreground=NAVY, font=("Segoe UI", 10, "bold"))
    st.configure("TEntry", padding=6, fieldbackground="white", bordercolor=LINE,
                 lightcolor=LINE, darkcolor=LINE)
    st.map("TEntry", bordercolor=[("focus", BLUE)], lightcolor=[("focus", BLUE)], darkcolor=[("focus", BLUE)])
    st.configure("TCombobox", padding=5, fieldbackground="white", background="white",
                 bordercolor=LINE, lightcolor=LINE, darkcolor=LINE, arrowcolor=NAVY)
    st.map("TCombobox", fieldbackground=[("readonly", "white")],
           selectbackground=[("readonly", "white")], selectforeground=[("readonly", "#111827")],
           bordercolor=[("focus", BLUE)])
    st.configure("Treeview", background="white", fieldbackground="white", foreground="#111827",
                 rowheight=30, borderwidth=0, font=("Segoe UI", 10))
    st.configure("Treeview.Heading", background=NAVY, foreground="white", relief="flat",
                 padding=8, font=("Segoe UI", 10, "bold"))
    st.map("Treeview", background=[("selected", BLUE)], foreground=[("selected", "white")])
    st.map("Treeview.Heading", background=[("active", "#2B3A5E")])
    st.configure("Vertical.TScrollbar", background="#CBD5E1", troughcolor="#F1F5F9",
                 bordercolor="#F1F5F9", arrowcolor=NAVY)
    for nama, warna, hover, fg in (("Primary", BLUE, BLUE_D, "white"), ("Success", GREEN, "#059669", "white"),
                                   ("Danger", RED, "#DC2626", "white"), ("Warning", ORANGE, "#D97706", "white"),
                                   ("Info", TEAL, "#0284C7", "white"), ("Ghost", LINE, "#D1D5DB", NAVY)):
        st.configure(f"{nama}.TButton", background=warna, foreground=fg, borderwidth=0,
                     focusthickness=0, padding=(14, 7), font=("Segoe UI", 10, "bold"))
        st.map(f"{nama}.TButton", background=[("active", hover), ("pressed", hover)])


def tombol(parent, text, command, **kw):
    t = text.lower()
    if "hapus" in t or "pdf" in t:
        gaya = "Danger"
    elif "excel" in t or "backup database" in t:
        gaya = "Success"
    elif "ubah" in t or "restore" in t:
        gaya = "Warning"
    elif "cetak" in t:
        gaya = "Info"
    elif "bersih" in t or "muat" in t:
        gaya = "Ghost"
    else:
        gaya = "Primary"
    return ttk.Button(parent, text=text, command=command, style=f"{gaya}.TButton", cursor="hand2", **kw)


root.configure(bg="white")
setup_style()


# ---------------------------------------------------------------- helper DB
def query(sql, params=(), fetch=False):
    conn = mysql.connector.connect(**DB)
    try:
        cur = conn.cursor()
        cur.execute(sql, params)
        if fetch:
            return cur.fetchall()
        conn.commit()
        return cur.lastrowid
    finally:
        conn.close()


def run(func, *args):
    """Jalankan fungsi dan tampilkan error DB dengan rapi."""
    try:
        return func(*args)
    except mysql.connector.Error as e:
        messagebox.showerror("Error Database", str(e))


def rp(n):
    return "Rp {:,.0f}".format(float(n)).replace(",", ".")


def num(s):
    try:
        return float(str(s).strip() or 0)
    except ValueError:
        raise ValueError("Isi angka dengan benar (tanpa titik/koma).")


def make_tree(parent, cols, widths, height=8):
    frame = ttk.Frame(parent)
    tree = ttk.Treeview(frame, columns=cols, show="headings", height=height)
    for c, w in zip(cols, widths):
        tree.heading(c, text=c, anchor="w")
        tree.column(c, width=w, anchor="w")
    tree.tag_configure("odd", background=ZEBRA)
    tree.tag_configure("even", background="white")
    sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    return frame, tree


def fill(tree, rows):
    tree.delete(*tree.get_children())
    for i, r in enumerate(rows):
        tree.insert("", "end", values=r, tags=("odd" if i % 2 else "even",))


# ---------------------------------------------------------------- tab Jabatan
class TabJabatan(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, padding=10)
        self.v = {k: tk.StringVar() for k in ("nama", "gaji", "tunj")}
        self.sel = None
        form = ttk.LabelFrame(self, text="Data Jabatan", padding=10)
        form.pack(fill="x")
        for i, (lbl, k) in enumerate((("Nama Jabatan", "nama"),
                                      ("Gaji Pokok", "gaji"),
                                      ("Tunjangan", "tunj"))):
            ttk.Label(form, text=lbl).grid(row=i, column=0, sticky="w", pady=3)
            ttk.Entry(form, textvariable=self.v[k], width=30).grid(row=i, column=1, padx=8)
        bar = ttk.Frame(form)
        bar.grid(row=3, column=0, columnspan=2, pady=8, sticky="w")
        for t, c in (("Simpan", self.simpan), ("Ubah", self.ubah),
                     ("Hapus", self.hapus), ("Bersih", self.bersih)):
            tombol(bar, text=t, command=c).pack(side="left", padx=3)

        f, self.tree = make_tree(self, ("ID", "Jabatan", "Gaji Pokok", "Tunjangan"),
                                 (50, 200, 130, 130))
        f.pack(fill="both", expand=True, pady=8)
        self.tree.bind("<<TreeviewSelect>>", self.pilih)
        self.load()

    def load(self):
        rows = run(query, "SELECT id_jabatan, nama_jabatan, gaji_pokok, tunjangan FROM jabatan", (), True)
        fill(self.tree, rows or [])

    def pilih(self, _=None):
        s = self.tree.selection()
        if not s:
            return
        v = self.tree.item(s[0])["values"]
        self.sel = v[0]
        self.v["nama"].set(v[1])
        self.v["gaji"].set(int(float(v[2])))
        self.v["tunj"].set(int(float(v[3])))

    def data(self):
        if not self.v["nama"].get().strip():
            raise ValueError("Nama jabatan wajib diisi.")
        return (self.v["nama"].get().strip(), num(self.v["gaji"].get()), num(self.v["tunj"].get()))

    def simpan(self):
        try:
            d = self.data()
        except ValueError as e:
            return messagebox.showwarning("Validasi", str(e))
        run(query, "INSERT INTO jabatan (nama_jabatan, gaji_pokok, tunjangan) VALUES (%s,%s,%s)", d)
        self.bersih(); self.load()

    def ubah(self):
        if not self.sel:
            return messagebox.showinfo("Info", "Pilih data di tabel dulu.")
        try:
            d = self.data()
        except ValueError as e:
            return messagebox.showwarning("Validasi", str(e))
        run(query, "UPDATE jabatan SET nama_jabatan=%s, gaji_pokok=%s, tunjangan=%s WHERE id_jabatan=%s",
            d + (self.sel,))
        self.bersih(); self.load()

    def hapus(self):
        if not self.sel:
            return messagebox.showinfo("Info", "Pilih data di tabel dulu.")
        if messagebox.askyesno("Konfirmasi", "Hapus jabatan ini?"):
            run(query, "DELETE FROM jabatan WHERE id_jabatan=%s", (self.sel,))
            self.bersih(); self.load()

    def bersih(self):
        self.sel = None
        for var in self.v.values():
            var.set("")


# ---------------------------------------------------------------- tab Karyawan
class TabKaryawan(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, padding=10)
        self.sel = None
        self.v = {k: tk.StringVar() for k in ("nik", "nama", "jabatan", "telp", "alamat", "masuk", "cari")}
        self.v["masuk"].set(datetime.date.today().isoformat())
        form = ttk.LabelFrame(self, text="Data Karyawan", padding=10)
        form.pack(fill="x")
        fields = (("NIK", "nik"), ("Nama", "nama"), ("Jabatan", "jabatan"),
                  ("Telepon", "telp"), ("Alamat", "alamat"), ("Tgl Masuk (YYYY-MM-DD)", "masuk"))
        for i, (lbl, k) in enumerate(fields):
            ttk.Label(form, text=lbl).grid(row=i, column=0, sticky="w", pady=3)
            if k == "jabatan":
                self.cb = ttk.Combobox(form, textvariable=self.v[k], state="readonly", width=28)
                self.cb.grid(row=i, column=1, padx=8)
            else:
                ttk.Entry(form, textvariable=self.v[k], width=30).grid(row=i, column=1, padx=8)
        bar = ttk.Frame(form)
        bar.grid(row=len(fields), column=0, columnspan=2, pady=8, sticky="w")
        for t, c in (("Simpan", self.simpan), ("Ubah", self.ubah),
                     ("Hapus", self.hapus), ("Bersih", self.bersih)):
            tombol(bar, text=t, command=c).pack(side="left", padx=3)

        sf = ttk.Frame(self)
        sf.pack(fill="x", pady=(8, 0))
        ttk.Label(sf, text="Cari (NIK/Nama):").pack(side="left")
        ttk.Entry(sf, textvariable=self.v["cari"], width=25).pack(side="left", padx=6)
        tombol(sf, text="Cari", command=self.load).pack(side="left")

        cols = ("ID", "NIK", "Nama", "Jabatan", "Telepon", "Alamat", "Tgl Masuk")
        f, self.tree = make_tree(self, cols, (40, 70, 140, 120, 100, 150, 90))
        f.pack(fill="both", expand=True, pady=8)
        self.tree.bind("<<TreeviewSelect>>", self.pilih)
        self.refresh()

    def refresh(self):
        rows = run(query, "SELECT id_jabatan, nama_jabatan FROM jabatan", (), True) or []
        self.cb["values"] = [f"{i} - {n}" for i, n in rows]
        self.load()

    def load(self):
        c = f"%{self.v['cari'].get().strip()}%"
        rows = run(query,
                   "SELECT k.id_karyawan, k.nik, k.nama, j.nama_jabatan, k.telepon, k.alamat, k.tgl_masuk "
                   "FROM karyawan k JOIN jabatan j ON k.id_jabatan=j.id_jabatan "
                   "WHERE k.nik LIKE %s OR k.nama LIKE %s ORDER BY k.id_karyawan", (c, c), True)
        fill(self.tree, rows or [])

    def pilih(self, _=None):
        s = self.tree.selection()
        if not s:
            return
        v = self.tree.item(s[0])["values"]
        self.sel = v[0]
        self.v["nik"].set(v[1]); self.v["nama"].set(v[2])
        for val in self.cb["values"]:
            if val.split(" - ", 1)[1] == v[3]:
                self.v["jabatan"].set(val)
        self.v["telp"].set(v[4]); self.v["alamat"].set(v[5]); self.v["masuk"].set(v[6])

    def data(self):
        if not (self.v["nik"].get().strip() and self.v["nama"].get().strip() and self.v["jabatan"].get()):
            raise ValueError("NIK, Nama, dan Jabatan wajib diisi.")
        try:
            datetime.date.fromisoformat(self.v["masuk"].get().strip())
        except ValueError:
            raise ValueError("Format tanggal harus YYYY-MM-DD.")
        return (self.v["nik"].get().strip(), self.v["nama"].get().strip(),
                int(self.v["jabatan"].get().split(" - ")[0]), self.v["telp"].get().strip(),
                self.v["alamat"].get().strip(), self.v["masuk"].get().strip())

    def simpan(self):
        try:
            d = self.data()
        except ValueError as e:
            return messagebox.showwarning("Validasi", str(e))
        run(query, "INSERT INTO karyawan (nik,nama,id_jabatan,telepon,alamat,tgl_masuk) "
                   "VALUES (%s,%s,%s,%s,%s,%s)", d)
        self.bersih(); self.load()

    def ubah(self):
        if not self.sel:
            return messagebox.showinfo("Info", "Pilih data di tabel dulu.")
        try:
            d = self.data()
        except ValueError as e:
            return messagebox.showwarning("Validasi", str(e))
        run(query, "UPDATE karyawan SET nik=%s,nama=%s,id_jabatan=%s,telepon=%s,alamat=%s,tgl_masuk=%s "
                   "WHERE id_karyawan=%s", d + (self.sel,))
        self.bersih(); self.load()

    def hapus(self):
        if not self.sel:
            return messagebox.showinfo("Info", "Pilih data di tabel dulu.")
        if messagebox.askyesno("Konfirmasi", "Hapus karyawan ini?"):
            run(query, "DELETE FROM karyawan WHERE id_karyawan=%s", (self.sel,))
            self.bersih(); self.load()

    def bersih(self):
        self.sel = None
        for k, var in self.v.items():
            if k != "cari":
                var.set("")
        self.v["masuk"].set(datetime.date.today().isoformat())


# ---------------------------------------------------------------- tab Penggajian
class TabGaji(ttk.Frame):
    BPJS = 0.03    # 3% dari gaji pokok
    PAJAK = 0.02   # 2% dari total pendapatan
    HARI_KERJA = 26

    def __init__(self, parent):
        super().__init__(parent, padding=10)
        self.hasil = None
        self.v = {k: tk.StringVar(value="0") for k in ("gp", "tj", "lembur", "bonus", "absen", "pinjam")}
        self.periode = tk.StringVar(value=datetime.date.today().strftime("%Y-%m"))
        self.kar = tk.StringVar()

        form = ttk.LabelFrame(self, text="Proses Gaji  (* wajib diisi)", padding=10)
        form.pack(fill="x")
        ttk.Label(form, text="Karyawan *").grid(row=0, column=0, sticky="w", pady=3)
        self.cb = ttk.Combobox(form, textvariable=self.kar, state="readonly", width=28)
        self.cb.grid(row=0, column=1, padx=8)
        self.cb.bind("<<ComboboxSelected>>", self.isi_default)
        ttk.Label(form, text="Periode (YYYY-MM) *").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(form, textvariable=self.periode, width=30).grid(row=1, column=1, padx=8)
        fields = (("Gaji Pokok (Rp) *", "gp"), ("Tunjangan (Rp) *", "tj"),
                  ("Lembur (Rp)", "lembur"), ("Bonus (Rp)", "bonus"),
                  ("Absen (hari)", "absen"), ("Pinjaman (Rp)", "pinjam"))
        for i, (lbl, k) in enumerate(fields, start=2):
            ttk.Label(form, text=lbl).grid(row=i, column=0, sticky="w", pady=3)
            ttk.Entry(form, textvariable=self.v[k], width=30).grid(row=i, column=1, padx=8)

        bar = ttk.Frame(form)
        bar.grid(row=8, column=0, columnspan=2, pady=8, sticky="w")
        for t, c in (("Hitung", self.hitung), ("Simpan", self.simpan),
                     ("Cetak Slip", self.cetak), ("Hapus", self.hapus)):
            tombol(bar, text=t, command=c).pack(side="left", padx=3)

        self.out = tk.Label(form, text="Klik Hitung untuk melihat rincian gaji.",
                            justify="left", anchor="nw", font=("Consolas", 10), bg="white", fg=NAVY)
        self.out.grid(row=0, column=2, rowspan=9, padx=15, sticky="n")

        cols = ("ID", "Karyawan", "Periode", "Pendapatan", "Potongan", "Gaji Bersih")
        f, self.tree = make_tree(self, cols, (40, 150, 80, 120, 110, 120))
        f.pack(fill="both", expand=True, pady=8)
        self.refresh()

    def refresh(self):
        rows = run(query, "SELECT id_karyawan, nama FROM karyawan", (), True) or []
        self.cb["values"] = [f"{i} - {n}" for i, n in rows]
        self.load()

    def load(self):
        rows = run(query,
                   "SELECT p.id_penggajian, k.nama, p.periode, p.total_pendapatan, p.total_potongan, p.gaji_bersih "
                   "FROM penggajian p JOIN karyawan k ON p.id_karyawan=k.id_karyawan "
                   "ORDER BY p.periode DESC, p.id_penggajian DESC", (), True)
        fill(self.tree, rows or [])

    def isi_default(self, _=None):
        """Isi otomatis gaji pokok & tunjangan dari jabatan (tetap bisa diubah)."""
        idk = int(self.kar.get().split(" - ")[0])
        r = run(query, "SELECT j.gaji_pokok, j.tunjangan FROM karyawan k "
                       "JOIN jabatan j ON k.id_jabatan=j.id_jabatan WHERE k.id_karyawan=%s", (idk,), True)
        if r:
            self.v["gp"].set(int(r[0][0]))
            self.v["tj"].set(int(r[0][1]))

    def hitung(self):
        self.hasil = None
        if not self.kar.get():
            return messagebox.showwarning("Validasi", "Pilih karyawan dulu.")
        try:
            datetime.datetime.strptime(self.periode.get().strip(), "%Y-%m")
        except ValueError:
            return messagebox.showwarning("Validasi", "Periode harus format YYYY-MM, contoh 2026-11.")
        try:
            gp, tj = num(self.v["gp"].get()), num(self.v["tj"].get())
            lembur, bonus = num(self.v["lembur"].get()), num(self.v["bonus"].get())
            absen, pinjam = num(self.v["absen"].get()), num(self.v["pinjam"].get())
        except ValueError as e:
            return messagebox.showwarning("Validasi", str(e))
        if gp <= 0:
            return messagebox.showwarning("Validasi", "Gaji pokok wajib diisi dan harus lebih dari 0.")
        if min(tj, lembur, bonus, absen, pinjam) < 0:
            return messagebox.showwarning("Validasi", "Nilai tidak boleh negatif.")

        pendapatan = gp + tj + lembur + bonus
        items = [("pendapatan", "Gaji Pokok", gp), ("pendapatan", "Tunjangan", tj),
                 ("pendapatan", "Lembur", lembur), ("pendapatan", "Bonus", bonus),
                 ("potongan", "BPJS (3% gaji pokok)", gp * self.BPJS),
                 ("potongan", f"Absen ({absen:g} hari)", absen * gp / self.HARI_KERJA),
                 ("potongan", "Pinjaman", pinjam),
                 ("potongan", "Pajak (2% pendapatan)", pendapatan * self.PAJAK)]
        tot_p = sum(j for t, _, j in items if t == "pendapatan")
        tot_k = sum(j for t, _, j in items if t == "potongan")
        self.hasil = dict(idk=int(self.kar.get().split(" - ")[0]), gp=gp, tj=tj,
                          items=items, p=tot_p, k=tot_k, b=tot_p - tot_k)

        L = ["PENDAPATAN"]
        L += [f" {k:<22}{rp(j):>15}" for t, k, j in items if t == "pendapatan"]
        L += [f" {'Total Pendapatan':<22}{rp(tot_p):>15}", "", "POTONGAN"]
        L += [f" {k:<22}{rp(j):>15}" for t, k, j in items if t == "potongan"]
        L += [f" {'Total Potongan':<22}{rp(tot_k):>15}", "-" * 38,
              f" {'GAJI BERSIH':<22}{rp(tot_p - tot_k):>15}"]
        self.out.config(text="\n".join(L))

    def simpan(self):
        self.hitung()                      # selalu hitung ulang agar sesuai input terakhir
        if not self.hasil:
            return
        h = self.hasil
        per = self.periode.get().strip()
        try:
            conn = mysql.connector.connect(**DB)
            cur = conn.cursor()
            cur.execute("INSERT INTO penggajian (id_karyawan, periode, gaji_pokok, tunjangan, "
                        "total_pendapatan, total_potongan, gaji_bersih) VALUES (%s,%s,%s,%s,%s,%s,%s)",
                        (h["idk"], per, h["gp"], h["tj"], h["p"], h["k"], h["b"]))
            idp = cur.lastrowid
            cur.executemany("INSERT INTO detail_gaji (id_penggajian, jenis, keterangan, jumlah) VALUES (%s,%s,%s,%s)",
                            [(idp, t, ket, j) for t, ket, j in h["items"]])
            conn.commit()
            conn.close()
        except mysql.connector.IntegrityError:
            return messagebox.showwarning("Duplikat", "Gaji karyawan ini untuk periode tersebut sudah ada.")
        except mysql.connector.Error as e:
            return messagebox.showerror("Error Database", str(e))
        self.hasil = None
        self.load()
        if messagebox.askyesno("Sukses", "Data gaji tersimpan.\nCetak slip gaji sekarang?"):
            self.cetak_id(idp)

    def hapus(self):
        s = self.tree.selection()
        if s and messagebox.askyesno("Konfirmasi", "Hapus data gaji ini?"):
            run(query, "DELETE FROM penggajian WHERE id_penggajian=%s", (self.tree.item(s[0])["values"][0],))
            self.load()

    def cetak(self):
        s = self.tree.selection()
        if not s:
            return messagebox.showinfo("Info", "Pilih data gaji di tabel dulu.")
        self.cetak_id(self.tree.item(s[0])["values"][0])

    def cetak_id(self, idp):
        head = run(query, "SELECT k.nik, k.nama, j.nama_jabatan, p.periode, p.total_pendapatan, "
                          "p.total_potongan, p.gaji_bersih FROM penggajian p "
                          "JOIN karyawan k ON p.id_karyawan=k.id_karyawan "
                          "JOIN jabatan j ON k.id_jabatan=j.id_jabatan WHERE p.id_penggajian=%s", (idp,), True)
        if not head:
            return
        det = run(query, "SELECT jenis, keterangan, jumlah FROM detail_gaji WHERE id_penggajian=%s "
                         "ORDER BY id_detail", (idp,), True)
        nik, nama, jab, per, tp, tk_, gb = head[0]
        L = ["=" * 44, "SLIP GAJI KARYAWAN".center(44), "=" * 44,
             f"NIK     : {nik}", f"Nama    : {nama}", f"Jabatan : {jab}", f"Periode : {per}",
             f"Dicetak : {datetime.datetime.now():%d-%m-%Y %H:%M}",
             "-" * 44, "PENDAPATAN"]
        L += [f"  {k:<26}{rp(j):>16}" for t, k, j in det if t == "pendapatan"]
        L += [f"  {'Total Pendapatan':<26}{rp(tp):>16}", "", "POTONGAN"]
        L += [f"  {k:<26}{rp(j):>16}" for t, k, j in det if t == "potongan"]
        L += [f"  {'Total Potongan':<26}{rp(tk_):>16}", "-" * 44,
              f"{'GAJI BERSIH':<28}{rp(gb):>16}", "=" * 44]
        os.makedirs("slip", exist_ok=True)
        path = os.path.abspath(os.path.join("slip", f"slip_{nik}_{per}.txt"))
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(L))
        try:
            os.startfile(path)  # Windows
        except AttributeError:
            messagebox.showinfo("Slip", f"Slip tersimpan di:\n{path}")


# ---------------------------------------------------------------- tab Dashboard
def singkat(v):
    v = float(v)
    if v >= 1e6:
        return f"{v / 1e6:.1f}jt"
    if v >= 1e3:
        return f"{v / 1e3:.0f}rb"
    return f"{v:.0f}"


def gambar_bar(cv, labels, values, warna, judul, fmt=singkat):
    cv.delete("all")
    W = cv.winfo_width() if cv.winfo_width() > 50 else int(cv["width"])
    H = cv.winfo_height() if cv.winfo_height() > 50 else int(cv["height"])
    cv.create_text(18, 20, text=judul, anchor="w", font=("Segoe UI", 11, "bold"), fill=NAVY)
    if not values:
        cv.create_text(W / 2, H / 2, text="Belum ada data", fill="#9CA3AF")
        return
    mx = max(values) or 1
    kiri, kanan, atas, bawah = 24, 16, 54, 40
    area = H - atas - bawah
    for g in range(5):
        y = atas + area * g / 4
        cv.create_line(kiri, y, W - kanan, y, fill="#EEF0F4")
    lebar = (W - kiri - kanan) / len(values)
    bw = min(lebar * 0.6, 70)
    for i, (lb, v) in enumerate(zip(labels, values)):
        cx = kiri + (i + 0.5) * lebar
        y1 = H - bawah
        y0 = y1 - area * v / mx
        cv.create_rectangle(cx - bw / 2, y0, cx + bw / 2, y1, fill=warna, outline="")
        cv.create_text(cx, y0 - 10, text=fmt(v), font=("Segoe UI", 9, "bold"), fill=NAVY)
        cv.create_text(cx, y1 + 16, text=str(lb)[:14], font=("Segoe UI", 9), fill=GRAY)


class TabDashboard(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, padding=10)
        self.cards = {}
        row = ttk.Frame(self)
        row.pack(fill="x")
        for k, judul in (("kar", "Total Karyawan"), ("jab", "Total Jabatan"),
                         ("trx", "Transaksi Gaji"), ("tot", "Total Gaji Dibayar"),
                         ("avg", "Rata-rata Gaji Bersih")):
            wr = {"kar": BLUE, "jab": "#8B5CF6", "trx": ORANGE, "tot": GREEN, "avg": RED}[k]
            box = tk.Frame(row, bg=wr, padx=16, pady=14)
            box.pack(side="left", padx=5, fill="x", expand=True)
            tk.Label(box, text=judul, bg=wr, fg="white", font=("Segoe UI", 9)).pack(anchor="w")
            self.cards[k] = tk.Label(box, text="-", bg=wr, fg="white", font=("Segoe UI", 15, "bold"))
            self.cards[k].pack(anchor="w")
        charts = ttk.Frame(self)
        charts.pack(fill="both", expand=True, pady=12)
        self.d1 = self.d2 = None
        self.cv1 = tk.Canvas(charts, width=400, height=300, bg="white", highlightthickness=1,
                             highlightbackground=LINE)
        self.cv2 = tk.Canvas(charts, width=400, height=300, bg="white", highlightthickness=1,
                             highlightbackground=LINE)
        self.cv1.pack(side="left", padx=5, fill="both", expand=True)
        self.cv2.pack(side="left", padx=5, fill="both", expand=True)
        self.cv1.bind("<Configure>", lambda e: self.gambar())
        self.cv2.bind("<Configure>", lambda e: self.gambar())
        tombol(self, text="Muat Ulang", command=self.refresh).pack(anchor="w")
        self.refresh()

    def refresh(self):
        try:
            kar = query("SELECT COUNT(*) FROM karyawan", (), True)[0][0]
            jab = query("SELECT COUNT(*) FROM jabatan", (), True)[0][0]
            trx, tot, avg = query("SELECT COUNT(*), COALESCE(SUM(gaji_bersih),0), COALESCE(AVG(gaji_bersih),0) "
                                  "FROM penggajian", (), True)[0]
            per = query("SELECT periode, SUM(gaji_bersih) FROM penggajian GROUP BY periode "
                        "ORDER BY periode DESC LIMIT 6", (), True)[::-1]
            pj = query("SELECT j.nama_jabatan, COUNT(k.id_karyawan) FROM jabatan j "
                       "LEFT JOIN karyawan k ON k.id_jabatan=j.id_jabatan "
                       "GROUP BY j.id_jabatan, j.nama_jabatan", (), True)
        except mysql.connector.Error as e:
            return messagebox.showerror("Error Database", str(e))
        self.cards["kar"].config(text=str(kar))
        self.cards["jab"].config(text=str(jab))
        self.cards["trx"].config(text=str(trx))
        self.cards["tot"].config(text=rp(tot))
        self.cards["avg"].config(text=rp(avg))
        self.d1 = ([p for p, _ in per], [float(v) for _, v in per], BLUE,
                   "Total Gaji Bersih per Periode", singkat)
        self.d2 = ([n for n, _ in pj], [int(c) for _, c in pj], GREEN,
                   "Jumlah Karyawan per Jabatan", lambda v: f"{v:.0f}")
        self.gambar()

    def gambar(self):
        for cv, d in ((self.cv1, self.d1), (self.cv2, self.d2)):
            if d:
                gambar_bar(cv, *d)


# ---------------------------------------------------------------- tab Laporan
HEAD_LAP = ("NIK", "Nama", "Jabatan", "Periode", "Gaji Pokok", "Tunjangan",
            "Pendapatan", "Potongan", "Gaji Bersih")


def data_laporan(periode):
    sql = ("SELECT k.nik, k.nama, j.nama_jabatan, p.periode, p.gaji_pokok, p.tunjangan, "
           "p.total_pendapatan, p.total_potongan, p.gaji_bersih FROM penggajian p "
           "JOIN karyawan k ON p.id_karyawan=k.id_karyawan "
           "JOIN jabatan j ON k.id_jabatan=j.id_jabatan ")
    params = ()
    if periode:
        sql += "WHERE p.periode=%s "
        params = (periode,)
    sql += "ORDER BY p.periode, k.nama"
    return query(sql, params, True)


class TabLaporan(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, padding=10)
        self.periode = tk.StringVar()
        bar = ttk.Frame(self)
        bar.pack(fill="x")
        ttk.Label(bar, text="Periode (YYYY-MM, kosong = semua):").pack(side="left")
        ttk.Entry(bar, textvariable=self.periode, width=12).pack(side="left", padx=6)
        for t, c in (("Tampilkan", self.load), ("Ekspor Excel", self.ekspor_excel),
                     ("Ekspor PDF", self.ekspor_pdf)):
            tombol(bar, text=t, command=c).pack(side="left", padx=3)
        f, self.tree = make_tree(self, HEAD_LAP, (80, 140, 120, 80, 100, 100, 110, 100, 110), height=18)
        f.pack(fill="both", expand=True, pady=8)
        self.rows = []
        self.load()

    def load(self):
        p = self.periode.get().strip()
        if p:
            try:
                datetime.datetime.strptime(p, "%Y-%m")
            except ValueError:
                return messagebox.showwarning("Validasi", "Periode harus format YYYY-MM.")
        self.rows = run(data_laporan, p) or []
        fill(self.tree, [r[:4] + tuple(rp(x) for x in r[4:]) for r in self.rows])

    def _siap(self):
        self.load()
        if not self.rows:
            messagebox.showinfo("Info", "Tidak ada data gaji untuk diekspor.")
            return False
        return True

    def _nama_file(self, ext):
        p = self.periode.get().strip() or "semua"
        return f"laporan_gaji_{p}.{ext}"

    def ekspor_excel(self):
        if not self._siap():
            return
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment
        except ImportError:
            return messagebox.showerror("Library belum ada", "Jalankan: pip install openpyxl")
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=self._nama_file("xlsx"),
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Laporan Gaji"
        ws.append(HEAD_LAP)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="4E79A7")
            c.alignment = Alignment(horizontal="center")
        for r in self.rows:
            ws.append([r[0], r[1], r[2], r[3]] + [float(x) for x in r[4:]])
        n = len(self.rows) + 1
        ws.append(["", "", "", "TOTAL"] + [f"=SUM({chr(64 + c)}2:{chr(64 + c)}{n})" for c in range(5, 10)])
        for c in ws[n + 1]:
            c.font = Font(bold=True)
        for row in ws.iter_rows(min_row=2, min_col=5, max_col=9):
            for c in row:
                c.number_format = "#,##0"
        for col, w in zip("ABCDEFGHI", (10, 22, 20, 10, 14, 14, 16, 14, 16)):
            ws.column_dimensions[col].width = w
        try:
            wb.save(path)
        except PermissionError:
            return messagebox.showerror("Gagal", "File sedang dibuka di program lain. Tutup dulu lalu coba lagi.")
        messagebox.showinfo("Sukses", f"Excel tersimpan:\n{path}")

    def ekspor_pdf(self):
        if not self._siap():
            return
        try:
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib import colors
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
        except ImportError:
            return messagebox.showerror("Library belum ada", "Jalankan: pip install reportlab")
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=self._nama_file("pdf"),
                                            filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        st = getSampleStyleSheet()
        p = self.periode.get().strip() or "Semua periode"
        els = [Paragraph("LAPORAN PENGGAJIAN KARYAWAN", st["Title"]),
               Paragraph(f"Periode: {p} &nbsp;|&nbsp; Dicetak: {datetime.datetime.now():%d-%m-%Y %H:%M}",
                         st["Normal"]), Spacer(1, 10)]
        data = [list(HEAD_LAP)]
        for r in self.rows:
            data.append(list(r[:4]) + [rp(x) for x in r[4:]])
        tot = [sum(float(r[i]) for r in self.rows) for i in range(4, 9)]
        data.append(["", "", "", "TOTAL"] + [rp(x) for x in tot])
        t = Table(data, repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4E79A7")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
            ("ALIGN", (4, 1), (-1, -1), "RIGHT"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F2F2F2")]),
        ]))
        els.append(t)
        try:
            SimpleDocTemplate(path, pagesize=landscape(A4), leftMargin=24, rightMargin=24,
                              topMargin=24, bottomMargin=24).build(els)
        except PermissionError:
            return messagebox.showerror("Gagal", "File sedang dibuka di program lain. Tutup dulu lalu coba lagi.")
        messagebox.showinfo("Sukses", f"PDF tersimpan:\n{path}")


# ---------------------------------------------------------------- tab Backup & Restore
XAMPP_BIN = r"C:\xampp\mysql\bin"


def cari_exe(nama):
    p = os.path.join(XAMPP_BIN, nama + ".exe")
    return p if os.path.exists(p) else shutil.which(nama)


class TabBackup(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, padding=10)
        ttk.Label(self, text="Backup & Restore Database", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        ttk.Label(self, text=f"Database: {DB['database']}   |   Folder MySQL: {XAMPP_BIN}").pack(anchor="w", pady=4)
        bar = ttk.Frame(self)
        bar.pack(anchor="w", pady=8)
        tombol(bar, text="Backup Database", command=self.backup).pack(side="left", padx=3)
        tombol(bar, text="Restore Database", command=self.restore).pack(side="left", padx=3)
        self.log = tk.Text(self, height=14, state="disabled", bg="#fafafa")
        self.log.pack(fill="both", expand=True)

    def tulis(self, teks):
        self.log.config(state="normal")
        self.log.insert("end", f"[{datetime.datetime.now():%H:%M:%S}] {teks}\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def _arg(self):
        a = ["-h", DB["host"], "-u", DB["user"]]
        if DB["password"]:
            a.append(f"-p{DB['password']}")
        return a

    def backup(self):
        exe = cari_exe("mysqldump")
        if not exe:
            return messagebox.showerror("Tidak ditemukan", "mysqldump tidak ditemukan.\n"
                                        "Cek nilai XAMPP_BIN di app.py.")
        path = filedialog.asksaveasfilename(
            defaultextension=".sql", filetypes=[("SQL", "*.sql")],
            initialfile=f"backup_{DB['database']}_{datetime.datetime.now():%Y%m%d_%H%M}.sql")
        if not path:
            return
        r = subprocess.run([exe] + self._arg() + ["--routines", f"--result-file={path}", DB["database"]],
                           capture_output=True, text=True)
        if r.returncode == 0:
            self.tulis(f"Backup berhasil: {path}")
            messagebox.showinfo("Sukses", f"Backup tersimpan:\n{path}")
        else:
            self.tulis(f"Backup GAGAL: {r.stderr.strip()}")
            messagebox.showerror("Backup gagal", r.stderr.strip() or "Terjadi kesalahan.")

    def restore(self):
        exe = cari_exe("mysql")
        if not exe:
            return messagebox.showerror("Tidak ditemukan", "mysql.exe tidak ditemukan.\n"
                                        "Cek nilai XAMPP_BIN di app.py.")
        path = filedialog.askopenfilename(filetypes=[("SQL", "*.sql")])
        if not path:
            return
        if not messagebox.askyesno("Konfirmasi", "Restore akan MENIMPA data saat ini dengan isi file backup.\n"
                                                 "Lanjutkan?"):
            return
        try:
            conn = mysql.connector.connect(host=DB["host"], user=DB["user"], password=DB["password"])
            conn.cursor().execute(f"CREATE DATABASE IF NOT EXISTS `{DB['database']}`")
            conn.close()
            with open(path, "rb") as f:
                r = subprocess.run([exe] + self._arg() + [DB["database"]], stdin=f,
                                   capture_output=True, text=True)
        except (mysql.connector.Error, OSError) as e:
            self.tulis(f"Restore GAGAL: {e}")
            return messagebox.showerror("Restore gagal", str(e))
        if r.returncode == 0:
            self.tulis(f"Restore berhasil dari: {path}")
            messagebox.showinfo("Sukses", "Restore berhasil. Buka tab lain untuk melihat data terbaru.")
        else:
            self.tulis(f"Restore GAGAL: {r.stderr.strip()}")
            messagebox.showerror("Restore gagal", r.stderr.strip() or "Terjadi kesalahan.")


# ---------------------------------------------------------------- main
PASSWORD = "12345"  # username bebas, password harus ini


def tampil_login(on_success):
    win = tk.Toplevel(root)
    win.title("Login - Penggajian Karyawan")
    win.geometry("760x440")
    win.resizable(False, False)
    win.configure(bg="white")
    kiri = tk.Frame(win, bg=NAVY, width=300)
    kiri.pack(side="left", fill="y")
    kiri.pack_propagate(False)
    tk.Label(kiri, text="\U0001F4BC", font=("Segoe UI Emoji", 44), bg=NAVY, fg="white").pack(pady=(90, 10))
    tk.Label(kiri, text="Penggajian\nKaryawan", font=("Segoe UI", 20, "bold"), bg=NAVY, fg="white").pack()
    tk.Label(kiri, text="Sistem pengolahan gaji bulanan", bg=NAVY, fg="#94A3B8").pack(pady=8)
    kanan = tk.Frame(win, bg="white", padx=44)
    kanan.pack(side="left", fill="both", expand=True)
    tk.Label(kanan, text="Selamat Datang", font=("Segoe UI", 18, "bold"), bg="white", fg=NAVY).pack(
        anchor="w", pady=(80, 0))
    tk.Label(kanan, text="Masuk untuk melanjutkan", bg="white", fg=GRAY).pack(anchor="w", pady=(0, 20))
    u, p = tk.StringVar(), tk.StringVar()
    tk.Label(kanan, text="Username", bg="white", fg=NAVY, font=("Segoe UI", 10, "bold")).pack(anchor="w")
    eu = ttk.Entry(kanan, textvariable=u)
    eu.pack(fill="x", pady=(2, 12))
    tk.Label(kanan, text="Password", bg="white", fg=NAVY, font=("Segoe UI", 10, "bold")).pack(anchor="w")
    ttk.Entry(kanan, textvariable=p, show="\u2022").pack(fill="x", pady=(2, 16))

    def masuk(_=None):
        if not u.get().strip():
            return messagebox.showwarning("Login", "Username wajib diisi.", parent=win)
        if p.get() != PASSWORD:
            p.set("")
            return messagebox.showerror("Login", "Password salah.", parent=win)
        win.destroy()
        on_success(u.get().strip())

    tombol(kanan, text="Masuk", command=masuk).pack(fill="x")
    win.bind("<Return>", masuk)
    win.protocol("WM_DELETE_WINDOW", root.destroy)
    win.grab_set()
    eu.focus()


def mulai(user):
    halaman = [("Dashboard", "\U0001F4CA", "Ringkasan statistik penggajian", TabDashboard),
               ("Jabatan", "\U0001F3E2", "Kelola jabatan, gaji pokok, dan tunjangan", TabJabatan),
               ("Karyawan", "\U0001F465", "Kelola data karyawan", TabKaryawan),
               ("Penggajian", "\U0001F4B0", "Proses perhitungan gaji dan cetak slip", TabGaji),
               ("Laporan", "\U0001F4C4", "Ekspor laporan ke Excel dan PDF", TabLaporan),
               ("Backup & Restore", "\U0001F4BE", "Cadangkan dan pulihkan database", TabBackup)]
    root.title("Aplikasi Penggajian Karyawan")
    root.geometry("1150x720")
    root.minsize(1000, 620)
    root.deiconify()

    side = tk.Frame(root, bg=NAVY, width=225)
    side.pack(side="left", fill="y")
    side.pack_propagate(False)
    tk.Label(side, text="\U0001F4BC Penggajian", font=("Segoe UI", 15, "bold"), bg=NAVY, fg="white",
             anchor="w", padx=20).pack(fill="x", pady=(24, 2))
    tk.Label(side, text="Sistem Gaji Karyawan", bg=NAVY, fg="#94A3B8", anchor="w", padx=20).pack(
        fill="x", pady=(0, 24))

    main_ = tk.Frame(root, bg="white")
    main_.pack(side="left", fill="both", expand=True)
    head = tk.Frame(main_, bg="white", padx=24, pady=14)
    head.pack(fill="x")
    lj = tk.Label(head, bg="white", fg=NAVY, font=("Segoe UI", 18, "bold"))
    lj.pack(anchor="w")
    ls = tk.Label(head, bg="white", fg=GRAY)
    ls.pack(anchor="w")
    tk.Frame(main_, bg=LINE, height=1).pack(fill="x")
    body = tk.Frame(main_, bg="white")
    body.pack(fill="both", expand=True, padx=14, pady=10)

    pages, navs, aktif = {}, {}, {"n": None}
    try:
        for nama, _, _, kelas in halaman:
            pages[nama] = kelas(body)
    except mysql.connector.Error as e:
        messagebox.showerror("Koneksi gagal", f"Tidak bisa konek ke MySQL.\nNyalakan MySQL di XAMPP.\n\n{e}")
        root.destroy()
        return

    def tampil(nama):
        for pg in pages.values():
            pg.pack_forget()
        for lb in navs.values():
            lb.config(bg=NAVY, fg="#CBD5E1")
        navs[nama].config(bg=BLUE, fg="white")
        aktif["n"] = nama
        pg = pages[nama]
        pg.pack(fill="both", expand=True)
        if hasattr(pg, "refresh"):
            pg.refresh()
        elif hasattr(pg, "load"):
            pg.load()
        for n, _, desk, _ in halaman:
            if n == nama:
                lj.config(text=n)
                ls.config(text=desk)

    for nama, ikon, _, _ in halaman:
        lb = tk.Label(side, text=f"  {ikon}   {nama}", anchor="w", bg=NAVY, fg="#CBD5E1",
                      font=("Segoe UI", 11), padx=14, pady=11, cursor="hand2")
        lb.pack(fill="x", padx=10, pady=2)
        lb.bind("<Button-1>", lambda e, n=nama: tampil(n))
        lb.bind("<Enter>", lambda e, n=nama: aktif["n"] != n and navs[n].config(bg="#2B3A5E"))
        lb.bind("<Leave>", lambda e, n=nama: aktif["n"] != n and navs[n].config(bg=NAVY))
        navs[nama] = lb

    keluar = tk.Label(side, text="\u23FB  Keluar", bg=NAVY, fg="#FCA5A5", anchor="w", padx=24,
                      pady=10, cursor="hand2")
    keluar.pack(side="bottom", fil  c l="x", pady=(0, 14))
    keluar.bind("<Button-1>", lambda e: root.destroy())
    tk.Label(side, text=f"\U0001F464  {user}", bg=NAVY, fg="white", anchor="w", padx=24).pack(
        side="bottom", fill="x")
    tampil("Dashboard")


def main():
    root.withdraw()          # sembunyikan jendela utama sampai login berhasil
    tampil_login(mulai)
    root.mainloop()


if __name__ == "__main__":
    main()
