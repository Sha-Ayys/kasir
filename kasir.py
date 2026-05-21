"""
==============================================
  APLIKASI KASIR - POS System
  Python + Tkinter | Data lokal JSON
  Ekspor: Excel (.xlsx) & Word (.docx)
==============================================
Dependencies:
  pip install openpyxl python-docx
==============================================
"""

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import json, os, datetime
from pathlib import Path

# ── opsi ekspor ──────────────────────────────
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    WORD_OK = True
except ImportError:
    WORD_OK = False

# ── path data ────────────────────────────────
BASE_DIR   = Path.home() / "KasirApp"
BASE_DIR.mkdir(exist_ok=True)
PRODUK_FILE  = BASE_DIR / "produk.json"
TRANSAKSI_FILE = BASE_DIR / "transaksi.json"

# ── tema warna ───────────────────────────────
C = {
    "bg"       : "#F0F2F5",
    "panel"    : "#FFFFFF",
    "accent"   : "#2563EB",
    "accent2"  : "#1D4ED8",
    "danger"   : "#EF4444",
    "success"  : "#10B981",
    "warning"  : "#F59E0B",
    "text"     : "#1E293B",
    "subtext"  : "#64748B",
    "border"   : "#E2E8F0",
    "row_alt"  : "#F8FAFC",
    "header_bg": "#2563EB",
    "header_fg": "#FFFFFF",
    "sel"      : "#DBEAFE",
}

# ══════════════════════════════════════════════
#  DATA LAYER
# ══════════════════════════════════════════════
def load_json(path, default):
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return default
    return default

def save_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

def load_produk():
    return load_json(PRODUK_FILE, [])

def save_produk(data):
    save_json(PRODUK_FILE, data)

def load_transaksi():
    return load_json(TRANSAKSI_FILE, [])

def save_transaksi(data):
    save_json(TRANSAKSI_FILE, data)

# ══════════════════════════════════════════════
#  HELPER UI
# ══════════════════════════════════════════════
def fmt_rp(n):
    return f"Rp {int(n):,}".replace(",", ".")

def make_btn(parent, text, cmd, color=None, fg="#fff", width=None, pad=6):
    c = color or C["accent"]
    kw = dict(text=text, command=cmd, bg=c, fg=fg,
               relief="flat", cursor="hand2",
               font=("Segoe UI", 9, "bold"),
               padx=12, pady=pad, activebackground=C["accent2"],
               activeforeground="#fff", bd=0)
    if width:
        kw["width"] = width
    b = tk.Button(parent, **kw)
    return b

def sep(parent, **kw):
    tk.Frame(parent, bg=C["border"], height=1, **kw).pack(fill="x", padx=10, pady=4)

# ══════════════════════════════════════════════
#  DIALOG TAMBAH/EDIT PRODUK
# ══════════════════════════════════════════════
class DialogProduk(tk.Toplevel):
    def __init__(self, parent, produk=None):
        super().__init__(parent)
        self.result = None
        self.title("Edit Produk" if produk else "Tambah Produk")
        self.resizable(False, False)
        self.configure(bg=C["panel"])
        self.grab_set()

        # center
        self.geometry("360x220")
        self.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width()  - 360) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - 220) // 2
        self.geometry(f"+{px}+{py}")

        pad = dict(padx=16, pady=6)

        tk.Label(self, text="Nama Produk", bg=C["panel"], fg=C["subtext"],
                 font=("Segoe UI", 9)).pack(anchor="w", **pad)
        self.e_nama = tk.Entry(self, font=("Segoe UI", 10),
                               relief="flat", bd=0,
                               highlightthickness=1, highlightbackground=C["border"],
                               highlightcolor=C["accent"])
        self.e_nama.pack(fill="x", padx=16, ipady=6)

        tk.Label(self, text="Harga (Rp)", bg=C["panel"], fg=C["subtext"],
                 font=("Segoe UI", 9)).pack(anchor="w", **pad)
        self.e_harga = tk.Entry(self, font=("Segoe UI", 10),
                                relief="flat", bd=0,
                                highlightthickness=1, highlightbackground=C["border"],
                                highlightcolor=C["accent"])
        self.e_harga.pack(fill="x", padx=16, ipady=6)

        if produk:
            self.e_nama.insert(0, produk["nama"])
            self.e_harga.insert(0, str(produk["harga"]))

        row = tk.Frame(self, bg=C["panel"])
        row.pack(fill="x", padx=16, pady=14)
        make_btn(row, "Batal",  self.destroy, color=C["subtext"]).pack(side="left")
        make_btn(row, "Simpan", self._simpan).pack(side="right")

    def _simpan(self):
        nama  = self.e_nama.get().strip()
        harga = self.e_harga.get().strip().replace(".", "").replace(",", "")
        if not nama:
            messagebox.showwarning("Peringatan", "Nama produk tidak boleh kosong.", parent=self)
            return
        try:
            harga = int(harga)
            if harga < 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Peringatan", "Harga harus angka positif.", parent=self)
            return
        self.result = {"nama": nama, "harga": harga}
        self.destroy()

# ══════════════════════════════════════════════
#  DIALOG LAPORAN & EKSPOR
# ══════════════════════════════════════════════
class DialogLaporan(tk.Toplevel):
    def __init__(self, parent, transaksi_list, produk_list):
        super().__init__(parent)
        self.title("Laporan Penjualan")
        self.configure(bg=C["bg"])
        self.geometry("760x520")
        self.grab_set()
        self.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width()  - 760) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - 520) // 2
        self.geometry(f"+{px}+{py}")

        self.transaksi = transaksi_list
        self.produk    = produk_list

        # ── toolbar ──────────────────────────
        bar = tk.Frame(self, bg=C["panel"], pady=8)
        bar.pack(fill="x")
        tk.Label(bar, text="  📊  LAPORAN PENJUALAN", bg=C["panel"],
                 fg=C["text"], font=("Segoe UI", 11, "bold")).pack(side="left")

        if EXCEL_OK:
            make_btn(bar, "⬇ Ekspor Excel", self._excel,
                     color=C["success"]).pack(side="right", padx=6)
        if WORD_OK:
            make_btn(bar, "⬇ Ekspor Word", self._word,
                     color=C["warning"], fg=C["text"]).pack(side="right", padx=6)

        sep(self)

        # ── ringkasan ────────────────────────
        self.stats = self._hitung_stats()
        sf = tk.Frame(self, bg=C["bg"])
        sf.pack(fill="x", padx=12, pady=4)
        self._kartu(sf, "Total Transaksi", str(self.stats["jml_trx"]))
        self._kartu(sf, "Item Terjual",    str(self.stats["total_item"]))
        self._kartu(sf, "Total Pendapatan", fmt_rp(self.stats["total_rp"]))

        sep(self)

        # ── tabel per-produk ─────────────────
        tk.Label(self, text="  Ringkasan Per Produk",
                 bg=C["bg"], fg=C["subtext"],
                 font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=12)

        cols = ("Nama Produk", "Harga Satuan", "Qty Terjual", "Total")
        tv   = ttk.Treeview(self, columns=cols, show="headings", height=14)
        for c in cols:
            tv.heading(c, text=c)
            tv.column(c, anchor="center", width=160 if c == "Nama Produk" else 120)
        tv.column("Nama Produk", anchor="w")

        for i, row in enumerate(self.stats["per_produk"]):
            tag = "alt" if i % 2 else ""
            tv.insert("", "end", values=(
                row["nama"], fmt_rp(row["harga"]),
                row["qty"], fmt_rp(row["total"])
            ), tags=(tag,))

        tv.tag_configure("alt", background=C["row_alt"])
        sb = ttk.Scrollbar(self, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y", padx=(0, 8), pady=4)
        tv.pack(fill="both", expand=True, padx=12, pady=4)

        self._style_tree(tv)

    def _kartu(self, parent, label, val):
        f = tk.Frame(parent, bg=C["panel"], relief="flat", bd=0,
                     highlightthickness=1, highlightbackground=C["border"])
        f.pack(side="left", fill="x", expand=True, padx=4, pady=4, ipadx=10, ipady=8)
        tk.Label(f, text=label, bg=C["panel"], fg=C["subtext"],
                 font=("Segoe UI", 8)).pack()
        tk.Label(f, text=val, bg=C["panel"], fg=C["accent"],
                 font=("Segoe UI", 13, "bold")).pack()

    def _hitung_stats(self):
        per = {}
        total_item = 0
        total_rp   = 0
        for trx in self.transaksi:
            for item in trx.get("items", []):
                n = item["nama"]
                if n not in per:
                    per[n] = {"nama": n, "harga": item["harga"],
                               "qty": 0, "total": 0}
                per[n]["qty"]   += item["qty"]
                per[n]["total"] += item["subtotal"]
                total_item      += item["qty"]
                total_rp        += item["subtotal"]
        return {
            "jml_trx"    : len(self.transaksi),
            "total_item" : total_item,
            "total_rp"   : total_rp,
            "per_produk" : sorted(per.values(), key=lambda x: x["total"], reverse=True),
        }

    def _style_tree(self, tv):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview",
                         background=C["panel"], foreground=C["text"],
                         rowheight=28, fieldbackground=C["panel"],
                         font=("Segoe UI", 9))
        style.configure("Treeview.Heading",
                         background=C["header_bg"], foreground=C["header_fg"],
                         font=("Segoe UI", 9, "bold"), relief="flat")
        style.map("Treeview", background=[("selected", C["sel"])],
                  foreground=[("selected", C["text"])])

    # ── EKSPOR EXCEL ─────────────────────────
    def _excel(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"laporan_{datetime.date.today()}.xlsx",
            parent=self
        )
        if not path:
            return
        wb  = openpyxl.Workbook()
        ws  = wb.active
        ws.title = "Laporan Penjualan"

        # header
        accent = "2563EB"
        hf     = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        hfill  = PatternFill("solid", fgColor=accent)
        center = Alignment(horizontal="center", vertical="center")
        thin   = Side(style="thin", color="D1D5DB")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.merge_cells("A1:D1")
        ws["A1"] = "LAPORAN PENJUALAN"
        ws["A1"].font      = Font(name="Calibri", bold=True, size=14, color=accent)
        ws["A1"].alignment = center

        ws.merge_cells("A2:D2")
        ws["A2"] = f"Tanggal cetak: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}"
        ws["A2"].alignment = center
        ws["A2"].font      = Font(name="Calibri", size=9, color="64748B")

        ws.append([])

        # ringkasan
        s = self.stats
        ws.append(["Total Transaksi", s["jml_trx"], "", ""])
        ws.append(["Item Terjual", s["total_item"], "", ""])
        ws.append(["Total Pendapatan", s["total_rp"], "", ""])
        ws.append([])

        # header tabel
        heads = ["Nama Produk", "Harga Satuan", "Qty Terjual", "Total"]
        ws.append(heads)
        hr = ws.max_row
        for col in range(1, 5):
            c = ws.cell(hr, col)
            c.font      = hf
            c.fill      = hfill
            c.alignment = center
            c.border    = border

        # data
        alt_fill = PatternFill("solid", fgColor="F8FAFC")
        for i, row in enumerate(s["per_produk"]):
            ws.append([row["nama"], row["harga"], row["qty"], row["total"]])
            r = ws.max_row
            fill = alt_fill if i % 2 else PatternFill("solid", fgColor="FFFFFF")
            for col in range(1, 5):
                c = ws.cell(r, col)
                c.fill     = fill
                c.border   = border
                c.alignment = Alignment(vertical="center",
                                         horizontal="right" if col > 1 else "left")
                if col in (2, 4):
                    c.number_format = '#,##0'

        ws.column_dimensions["A"].width = 28
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 18

        wb.save(path)
        messagebox.showinfo("Sukses", f"File disimpan:\n{path}", parent=self)

    # ── EKSPOR WORD ──────────────────────────
    def _word(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word", "*.docx")],
            initialfile=f"laporan_{datetime.date.today()}.docx",
            parent=self
        )
        if not path:
            return
        doc = Document()
        s   = doc.sections[0]
        s.left_margin = s.right_margin = Inches(1)

        h = doc.add_heading("LAPORAN PENJUALAN", 0)
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        h.runs[0].font.color.rgb = RGBColor(0x25, 0x63, 0xEB)

        p = doc.add_paragraph(
            f"Tanggal cetak: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}"
        )
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].font.color.rgb = RGBColor(0x64, 0x74, 0x8B)

        doc.add_paragraph()

        stats = self.stats
        for label, val in [
            ("Total Transaksi", str(stats["jml_trx"])),
            ("Item Terjual",    str(stats["total_item"])),
            ("Total Pendapatan", fmt_rp(stats["total_rp"])),
        ]:
            p = doc.add_paragraph()
            r = p.add_run(f"{label}: ")
            r.bold = True
            r.font.size = Pt(11)
            r2 = p.add_run(val)
            r2.font.size = Pt(11)

        doc.add_paragraph()
        doc.add_heading("Ringkasan Per Produk", 2)

        table = doc.add_table(rows=1, cols=4)
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        for i, h in enumerate(["Nama Produk", "Harga Satuan", "Qty Terjual", "Total"]):
            hdr[i].text = h
            hdr[i].paragraphs[0].runs[0].bold = True

        for row in stats["per_produk"]:
            cells = table.add_row().cells
            cells[0].text = row["nama"]
            cells[1].text = fmt_rp(row["harga"])
            cells[2].text = str(row["qty"])
            cells[3].text = fmt_rp(row["total"])

        doc.save(path)
        messagebox.showinfo("Sukses", f"File disimpan:\n{path}", parent=self)

# ══════════════════════════════════════════════
#  MAIN APP
# ══════════════════════════════════════════════
class KasirApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("🛒  Kasir POS")
        self.geometry("1100x680")
        self.minsize(900, 580)
        self.configure(bg=C["bg"])

        self.produk_list  = load_produk()
        self.transaksi    = load_transaksi()
        self.keranjang    = []   # [{"id","nama","harga","qty","subtotal"}, ...]
        self.var_search   = tk.StringVar()
        self.var_search.trace_add("write", lambda *_: self._refresh_produk())

        self._build_style()
        self._build_ui()
        self._refresh_produk()
        self._refresh_keranjang()

    # ── STYLE ─────────────────────────────────
    def _build_style(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("Treeview",
                     background=C["panel"], foreground=C["text"],
                     rowheight=30, fieldbackground=C["panel"],
                     font=("Segoe UI", 9))
        s.configure("Treeview.Heading",
                     background=C["header_bg"], foreground=C["header_fg"],
                     font=("Segoe UI", 9, "bold"), relief="flat")
        s.map("Treeview",
              background=[("selected", C["sel"])],
              foreground=[("selected", C["text"])])

    # ── UI ────────────────────────────────────
    def _build_ui(self):
        # ── top bar ──────────────────────────
        top = tk.Frame(self, bg=C["accent"], pady=10)
        top.pack(fill="x")
        tk.Label(top, text="  🛒  KASIR POS",
                 bg=C["accent"], fg="#fff",
                 font=("Segoe UI", 14, "bold")).pack(side="left")
        tk.Label(top, text=f"Data: {BASE_DIR}",
                 bg=C["accent"], fg="#BFDBFE",
                 font=("Segoe UI", 8)).pack(side="left", padx=16)
        make_btn(top, "📊 Laporan", self._buka_laporan,
                 color="#1D4ED8").pack(side="right", padx=12)

        # ── body (kiri | kanan) ───────────────
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=8, pady=8)
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        self._build_kiri(body)
        self._build_kanan(body)

    # ── PANEL KIRI: DAFTAR PRODUK ──────────────
    def _build_kiri(self, parent):
        f = tk.Frame(parent, bg=C["panel"],
                     highlightthickness=1, highlightbackground=C["border"])
        f.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        # header kiri
        hdr = tk.Frame(f, bg=C["panel"], pady=8)
        hdr.pack(fill="x", padx=10)
        tk.Label(hdr, text="Daftar Produk", bg=C["panel"],
                 fg=C["text"], font=("Segoe UI", 10, "bold")).pack(side="left")
        make_btn(hdr, "+ Tambah", self._tambah_produk,
                 color=C["success"], pad=4).pack(side="right")

        sep(f)

        # search
        sf = tk.Frame(f, bg=C["panel"])
        sf.pack(fill="x", padx=10, pady=(0, 6))
        tk.Label(sf, text="🔍", bg=C["panel"], fg=C["subtext"],
                 font=("Segoe UI", 10)).pack(side="left")
        e = tk.Entry(sf, textvariable=self.var_search, relief="flat", bd=0,
                     font=("Segoe UI", 9),
                     highlightthickness=1, highlightbackground=C["border"],
                     highlightcolor=C["accent"])
        e.pack(side="left", fill="x", expand=True, ipady=5, padx=4)

        # tabel produk
        cols = ("Nama Produk", "Harga")
        self.tv_produk = ttk.Treeview(f, columns=cols, show="headings")
        self.tv_produk.heading("Nama Produk", text="Nama Produk",
                                command=lambda: self._sort_produk("Nama Produk"))
        self.tv_produk.heading("Harga", text="Harga",
                                command=lambda: self._sort_produk("Harga"))
        self.tv_produk.column("Nama Produk", width=180)
        self.tv_produk.column("Harga", width=110, anchor="e")
        self.tv_produk.tag_configure("alt", background=C["row_alt"])

        sb = ttk.Scrollbar(f, orient="vertical", command=self.tv_produk.yview)
        self.tv_produk.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y", padx=(0, 6), pady=4)
        self.tv_produk.pack(fill="both", expand=True, padx=10, pady=4)
        self.tv_produk.bind("<Double-1>", lambda e: self._tambah_ke_keranjang())

        sep(f)

        # action produk
        ar = tk.Frame(f, bg=C["panel"], pady=6)
        ar.pack(fill="x", padx=10)
        make_btn(ar, "✏ Edit",   self._edit_produk,
                 color=C["warning"], fg=C["text"], pad=4).pack(side="left", padx=(0,4))
        make_btn(ar, "🗑 Hapus", self._hapus_produk,
                 color=C["danger"], pad=4).pack(side="left")
        make_btn(ar, "➕ Masuk Keranjang", self._tambah_ke_keranjang,
                 color=C["accent"], pad=4).pack(side="right")

        self._sort_asc = True

    # ── PANEL KANAN: KERANJANG ─────────────────
    def _build_kanan(self, parent):
        f = tk.Frame(parent, bg=C["panel"],
                     highlightthickness=1, highlightbackground=C["border"])
        f.grid(row=0, column=1, sticky="nsew", padx=(4, 0))

        # header kanan
        hdr = tk.Frame(f, bg=C["panel"], pady=8)
        hdr.pack(fill="x", padx=10)
        tk.Label(hdr, text="Keranjang Belanja", bg=C["panel"],
                 fg=C["text"], font=("Segoe UI", 10, "bold")).pack(side="left")
        make_btn(hdr, "🗑 Kosongkan", self._kosongkan,
                 color=C["danger"], pad=4).pack(side="right")

        sep(f)

        # tabel keranjang
        cols = ("Nama", "Harga", "Qty", "Subtotal")
        self.tv_keranjang = ttk.Treeview(f, columns=cols, show="headings", height=12)
        self.tv_keranjang.heading("Nama",     text="Nama")
        self.tv_keranjang.heading("Harga",    text="Harga")
        self.tv_keranjang.heading("Qty",      text="Qty")
        self.tv_keranjang.heading("Subtotal", text="Subtotal")
        self.tv_keranjang.column("Nama",     width=150)
        self.tv_keranjang.column("Harga",    width=90,  anchor="e")
        self.tv_keranjang.column("Qty",      width=50,  anchor="center")
        self.tv_keranjang.column("Subtotal", width=110, anchor="e")
        self.tv_keranjang.tag_configure("alt", background=C["row_alt"])

        sb2 = ttk.Scrollbar(f, orient="vertical", command=self.tv_keranjang.yview)
        self.tv_keranjang.configure(yscrollcommand=sb2.set)
        sb2.pack(side="right", fill="y", padx=(0,6), pady=4)
        self.tv_keranjang.pack(fill="both", expand=True, padx=10, pady=4)

        sep(f)

        # kontrol qty & batalkan
        ctrl = tk.Frame(f, bg=C["panel"])
        ctrl.pack(fill="x", padx=10, pady=4)
        make_btn(ctrl, "➕ Qty",  self._plus_qty,
                 color=C["success"], pad=4).pack(side="left", padx=(0,4))
        make_btn(ctrl, "➖ Qty",  self._minus_qty,
                 color=C["warning"], fg=C["text"], pad=4).pack(side="left", padx=(0,4))
        make_btn(ctrl, "❌ Batalkan Item", self._batalkan_item,
                 color=C["danger"], pad=4).pack(side="left")

        sep(f)

        # total
        tf = tk.Frame(f, bg=C["panel"])
        tf.pack(fill="x", padx=10, pady=4)
        tk.Label(tf, text="TOTAL", bg=C["panel"],
                 fg=C["subtext"], font=("Segoe UI", 10, "bold")).pack(side="left")
        self.lbl_total = tk.Label(tf, text="Rp 0",
                                   bg=C["panel"], fg=C["accent"],
                                   font=("Segoe UI", 16, "bold"))
        self.lbl_total.pack(side="right")

        sep(f)

        # bayar
        make_btn(f, "💳  PROSES PEMBAYARAN", self._proses_bayar,
                 color=C["accent"], pad=10).pack(fill="x", padx=10, pady=8)

    # ══════════════════════════════════════════
    #  LOGIKA PRODUK
    # ══════════════════════════════════════════
    def _refresh_produk(self, *_):
        q = self.var_search.get().lower()
        self.tv_produk.delete(*self.tv_produk.get_children())
        for i, p in enumerate(self.produk_list):
            if q and q not in p["nama"].lower():
                continue
            tag = "alt" if i % 2 else ""
            self.tv_produk.insert("", "end",
                                   iid=str(p["id"]),
                                   values=(p["nama"], fmt_rp(p["harga"])),
                                   tags=(tag,))

    def _sort_produk(self, col):
        rev = not self._sort_asc
        self._sort_asc = not self._sort_asc
        key = "nama" if col == "Nama Produk" else "harga"
        self.produk_list.sort(key=lambda x: x[key], reverse=rev)
        self._refresh_produk()

    def _tambah_produk(self):
        d = DialogProduk(self)
        self.wait_window(d)
        if d.result:
            pid = max((p["id"] for p in self.produk_list), default=0) + 1
            self.produk_list.append({"id": pid, **d.result})
            save_produk(self.produk_list)
            self._refresh_produk()

    def _edit_produk(self):
        sel = self.tv_produk.focus()
        if not sel:
            messagebox.showinfo("Info", "Pilih produk terlebih dahulu."); return
        pid  = int(sel)
        prod = next((p for p in self.produk_list if p["id"] == pid), None)
        if not prod:
            return
        d = DialogProduk(self, prod)
        self.wait_window(d)
        if d.result:
            prod.update(d.result)
            save_produk(self.produk_list)
            self._refresh_produk()
            # update keranjang jika ada
            for k in self.keranjang:
                if k["id"] == pid:
                    k["nama"]     = prod["nama"]
                    k["harga"]    = prod["harga"]
                    k["subtotal"] = prod["harga"] * k["qty"]
            self._refresh_keranjang()

    def _hapus_produk(self):
        sel = self.tv_produk.focus()
        if not sel:
            messagebox.showinfo("Info", "Pilih produk terlebih dahulu."); return
        pid  = int(sel)
        prod = next((p for p in self.produk_list if p["id"] == pid), None)
        if not prod:
            return
        if messagebox.askyesno("Hapus", f"Hapus produk '{prod['nama']}'?"):
            self.produk_list = [p for p in self.produk_list if p["id"] != pid]
            save_produk(self.produk_list)
            self._refresh_produk()

    # ══════════════════════════════════════════
    #  LOGIKA KERANJANG
    # ══════════════════════════════════════════
    def _tambah_ke_keranjang(self):
        sel = self.tv_produk.focus()
        if not sel:
            messagebox.showinfo("Info", "Pilih produk terlebih dahulu."); return
        pid  = int(sel)
        prod = next((p for p in self.produk_list if p["id"] == pid), None)
        if not prod:
            return
        exist = next((k for k in self.keranjang if k["id"] == pid), None)
        if exist:
            exist["qty"]     += 1
            exist["subtotal"] = exist["harga"] * exist["qty"]
        else:
            self.keranjang.append({
                "id": pid, "nama": prod["nama"],
                "harga": prod["harga"], "qty": 1,
                "subtotal": prod["harga"]
            })
        self._refresh_keranjang()

    def _refresh_keranjang(self):
        self.tv_keranjang.delete(*self.tv_keranjang.get_children())
        total = 0
        for i, k in enumerate(self.keranjang):
            tag = "alt" if i % 2 else ""
            self.tv_keranjang.insert("", "end",
                                      iid=str(k["id"]),
                                      values=(k["nama"],
                                              fmt_rp(k["harga"]),
                                              k["qty"],
                                              fmt_rp(k["subtotal"])),
                                      tags=(tag,))
            total += k["subtotal"]
        self.lbl_total.config(text=fmt_rp(total))

    def _batalkan_item(self):
        sel = self.tv_keranjang.focus()
        if not sel:
            messagebox.showinfo("Info", "Pilih item di keranjang."); return
        pid = int(sel)
        self.keranjang = [k for k in self.keranjang if k["id"] != pid]
        self._refresh_keranjang()

    def _plus_qty(self):
        sel = self.tv_keranjang.focus()
        if not sel:
            return
        pid = int(sel)
        for k in self.keranjang:
            if k["id"] == pid:
                k["qty"]     += 1
                k["subtotal"] = k["harga"] * k["qty"]
        self._refresh_keranjang()

    def _minus_qty(self):
        sel = self.tv_keranjang.focus()
        if not sel:
            return
        pid = int(sel)
        for k in self.keranjang:
            if k["id"] == pid:
                if k["qty"] > 1:
                    k["qty"]     -= 1
                    k["subtotal"] = k["harga"] * k["qty"]
                else:
                    self.keranjang = [x for x in self.keranjang if x["id"] != pid]
                break
        self._refresh_keranjang()

    def _kosongkan(self):
        if self.keranjang and messagebox.askyesno("Konfirmasi", "Kosongkan keranjang?"):
            self.keranjang = []
            self._refresh_keranjang()

    # ══════════════════════════════════════════
    #  PROSES PEMBAYARAN
    # ══════════════════════════════════════════
    def _proses_bayar(self):
        if not self.keranjang:
            messagebox.showinfo("Info", "Keranjang masih kosong!"); return

        total = sum(k["subtotal"] for k in self.keranjang)

        # dialog bayar
        win = tk.Toplevel(self)
        win.title("Pembayaran")
        win.configure(bg=C["panel"])
        win.geometry("320x240")
        win.resizable(False, False)
        win.grab_set()
        px = self.winfo_rootx() + (self.winfo_width()  - 320) // 2
        py = self.winfo_rooty() + (self.winfo_height() - 240) // 2
        win.geometry(f"+{px}+{py}")

        tk.Label(win, text="💳 Pembayaran", bg=C["panel"],
                 fg=C["text"], font=("Segoe UI", 11, "bold")).pack(pady=(12,4))
        tk.Label(win, text=f"Total: {fmt_rp(total)}", bg=C["panel"],
                 fg=C["accent"], font=("Segoe UI", 14, "bold")).pack()

        tk.Label(win, text="Uang Diterima (Rp)", bg=C["panel"],
                 fg=C["subtext"], font=("Segoe UI", 9)).pack(pady=(10, 2))
        e_bayar = tk.Entry(win, font=("Segoe UI", 11),
                            relief="flat", bd=0,
                            highlightthickness=1, highlightbackground=C["border"],
                            highlightcolor=C["accent"])
        e_bayar.pack(padx=20, ipady=6, fill="x")
        e_bayar.insert(0, str(total))
        e_bayar.focus()

        lbl_kembalian = tk.Label(win, text="Kembalian: Rp 0",
                                  bg=C["panel"], fg=C["success"],
                                  font=("Segoe UI", 10, "bold"))
        lbl_kembalian.pack(pady=4)

        def hitung(*_):
            try:
                bayar = int(e_bayar.get().replace(".", "").replace(",", ""))
                kem   = bayar - total
                lbl_kembalian.config(
                    text=f"Kembalian: {fmt_rp(max(kem, 0))}",
                    fg=C["success"] if kem >= 0 else C["danger"]
                )
            except Exception:
                lbl_kembalian.config(text="Kembalian: —", fg=C["subtext"])

        e_bayar.bind("<KeyRelease>", hitung)
        hitung()

        def konfirmasi():
            try:
                bayar = int(e_bayar.get().replace(".", "").replace(",", ""))
            except Exception:
                messagebox.showwarning("Error", "Masukkan jumlah uang yang valid.", parent=win)
                return
            if bayar < total:
                messagebox.showwarning("Error", "Uang tidak cukup!", parent=win); return
            # simpan transaksi
            trx = {
                "id"       : len(self.transaksi) + 1,
                "waktu"    : datetime.datetime.now().isoformat(),
                "items"    : [dict(k) for k in self.keranjang],
                "total"    : total,
                "bayar"    : bayar,
                "kembalian": bayar - total,
            }
            self.transaksi.append(trx)
            save_transaksi(self.transaksi)
            self.keranjang = []
            self._refresh_keranjang()
            win.destroy()
            messagebox.showinfo("Sukses",
                                 f"✅ Transaksi berhasil!\nKembalian: {fmt_rp(bayar - total)}")
        
        make_btn(win, "✅ Konfirmasi Bayar", konfirmasi,
                 color=C["accent"], pad=8).pack(fill="x", padx=20, pady=8)

    # ══════════════════════════════════════════
    #  LAPORAN
    # ══════════════════════════════════════════
    def _buka_laporan(self):
        if not self.transaksi:
            messagebox.showinfo("Info", "Belum ada transaksi."); return
        DialogLaporan(self, self.transaksi, self.produk_list)


# ══════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════
if __name__ == "__main__":
    app = KasirApp()
    app.mainloop()
