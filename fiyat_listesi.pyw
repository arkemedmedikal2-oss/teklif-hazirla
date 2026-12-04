# -*- coding: utf-8 -*-
"""
Teklif Hazırla
-------------------------
Excel'deki ürün listesinden (i-stil, Arche ... her marka ayrı sayfada; kod, UBB, ad,
Peşin / Bayi / Doğrudan Temin / İhale fiyatları) formülle uğraşmadan
firma antetli fiyat teklifi (Word/PDF) veya formülsüz Excel fiyat listesi hazırlar.

Çalıştırmak için:  "Baslat.bat" dosyasına çift tıklayın.
"""
import json
import os
import queue
import re
import subprocess
import sys
import threading
from datetime import date

if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    sys.path.insert(0, APP_DIR)

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import ag
import fiyat_core as core
import guncelleme
import surum

APP_TITLE = "Teklif Hazırla"
SOURCE_SHORTCUTS = {"pesin": "Ctrl+1", "bayi": "Ctrl+2", "dt": "Ctrl+3", "ihale": "Ctrl+4"}
DEFAULT_COLS = ["sira", "ad", "adet", "birim_fiyat", "tutar"]
DEFAULT_TEMPLATE = os.path.join(APP_DIR, "sablon_teklif.docx")
SYNC_DIR = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "FiyatListesi")
SYNC_TEMPLATE = os.path.join(SYNC_DIR, "sablon_teklif.docx")   # GitHub'dan güncellenen şablon


def auto_template():
    """Elle şablon seçilmediyse kullanılacak şablon: önce GitHub'dan gelen, yoksa program klasöründeki."""
    for p in (SYNC_TEMPLATE, DEFAULT_TEMPLATE):
        if os.path.exists(p):
            return p
    return ""
QTY_WARN = "Adet tam sayı olmalı (1, 2, 3, 100 gibi)."


def open_file(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror(APP_TITLE, "Dosya açılamadı:\n%s" % e)


def safe_grab(win):
    """Pencere görünür olduktan sonra odak kilidini al."""
    def _g():
        try:
            win.grab_set()
        except tk.TclError:
            pass
    win.after(30, _g)


def safe_filename(s):
    s = re.sub(r'[\\/:*?"<>|]+', " ", s)
    return re.sub(r"\s+", " ", s).strip()[:120] or "Fiyat Listesi"


# =============================================================================
class ScrollFrame(ttk.Frame):
    """İçeriği kaydırılabilen çerçeve (çok sütun varsa onay kutuları için)."""

    def __init__(self, master, height=150, **kw):
        super().__init__(master, **kw)
        self.canvas = tk.Canvas(self, height=height, highlightthickness=0, borderwidth=0)
        vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.inner.bind("<Configure>",
                        lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.bind("<Configure>",
                         lambda e: self.canvas.itemconfigure(self._win, width=e.width))
        self.canvas.configure(yscrollcommand=vsb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.canvas.bind_all("<MouseWheel>", self._wheel, add="+")

    def _wheel(self, e):
        if not str(e.widget).startswith(str(self.canvas)):
            return
        step = int(-e.delta / 120) or (-1 if e.delta > 0 else 1)
        self.canvas.yview_scroll(step, "units")

    def clear(self):
        for w in self.inner.winfo_children():
            w.destroy()


# =============================================================================
class SearchDialog(tk.Toplevel):
    """Kod / UBB / ad ile arama yapıp ürün seçme penceresi."""

    def __init__(self, app, query="", qty=1.0, replace_index=None):
        super().__init__(app.root)
        self.app = app
        self.replace_index = replace_index      # doluysa: o kalemin ürünü değiştirilir
        self.title("Ürün Ara" if replace_index is None else "Kalemin ürününü değiştir - yeni ürünü seçin")
        self.transient(app.root)
        self.geometry("980x480")
        self.minsize(600, 300)

        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        ttk.Label(top, text="Ara (kod, UBB veya ürün adı):").pack(side="left")
        self.q_var = tk.StringVar(value=query)
        self.q_entry = ttk.Entry(top, textvariable=self.q_var, width=40)
        self.q_entry.pack(side="left", padx=6, fill="x", expand=True)
        ttk.Label(top, text="Adet:").pack(side="left", padx=(10, 2))
        self.qty_var = tk.StringVar(value=core.fmt_qty(qty))
        ttk.Spinbox(top, textvariable=self.qty_var, from_=1, to=1000000, increment=1,
                    width=7).pack(side="left")

        mid = ttk.Frame(self, padding=(8, 0))
        mid.pack(fill="both", expand=True)
        cols = ("marka", "kod", "ubb", "ad", "fiyat")
        self.tree = ttk.Treeview(mid, columns=cols, show="headings", selectmode="extended")
        src_label = core.PRICE_LABELS.get(app.source_var.get(), "")
        for c, t, w, anchor in (("marka", "Marka", 90, "w"), ("kod", "Ürün Kodu", 120, "w"),
                                ("ubb", "UBB / Barkod", 140, "w"), ("ad", "Ürün Adı", 420, "w"),
                                ("fiyat", "%s Fiyatı" % src_label, 110, "e")):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=anchor, stretch=(c == "ad"))
        if not app.cat.multi():
            self.tree["displaycolumns"] = ("kod", "ubb", "ad", "fiyat")
        vsb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        bot = ttk.Frame(self, padding=8)
        bot.pack(fill="x")
        self.info = ttk.Label(bot, text="")
        self.info.pack(side="left")
        ttk.Button(bot, text="Kapat (Esc)", command=self.destroy).pack(side="right")
        ttk.Button(bot, text="Seçilenleri Ekle (Enter)", command=self.add_selected).pack(side="right", padx=6)

        self.q_var.trace_add("write", lambda *a: self.fill())
        self.tree.bind("<Double-1>", lambda e: self.add_selected())
        self.tree.bind("<Return>", lambda e: self.add_selected())
        self.q_entry.bind("<Return>", lambda e: self.add_selected())
        self.q_entry.bind("<Down>", self._to_tree)
        self.bind("<Escape>", lambda e: self.destroy())

        self.fill()
        self.q_entry.focus_set()
        self.q_entry.icursor("end")
        safe_grab(self)

    def _to_tree(self, e=None):
        kids = self.tree.get_children()
        if kids:
            self.tree.focus_set()
            if not self.tree.selection():
                self.tree.selection_set(kids[0])
                self.tree.focus(kids[0])
        return "break"

    def fill(self):
        cat = self.app.cat
        q = self.q_var.get().strip()
        if q:
            idxs = cat.search(q, limit=500)
        else:
            idxs = cat.products_in_enabled()[:500]
        self.tree.delete(*self.tree.get_children())
        src = self.app.source_var.get()
        for i in idxs:
            p = cat.products[i]
            pr = cat.price(p, src)
            self.tree.insert("", "end", iid=str(i), values=(
                p.sheet, cat.text(p, "kod"), cat.text(p, "ubb"), cat.text(p, "ad"),
                core.fmt_money(pr, " " + core.sym(cat.currency(p))) if pr is not None else "-"))
        kids = self.tree.get_children()
        if kids:
            self.tree.selection_set(kids[0])
            self.tree.focus(kids[0])
        more = " (ilk 500 gösteriliyor, aramayı daraltın)" if len(idxs) >= 500 else ""
        self.info.configure(text="%d ürün%s" % (len(idxs), more))

    def add_selected(self):
        sel = self.tree.selection()
        if not sel:
            self.bell()
            return
        if self.replace_index is not None:
            self.app.replace_product(self.replace_index, int(sel[0]))
            self.destroy()
            return
        qty = core.parse_qty(self.qty_var.get())
        if not qty:
            messagebox.showwarning(APP_TITLE, QTY_WARN, parent=self)
            return
        for iid in sel:
            self.app.add_product(int(iid), qty, refresh=False)
        self.app.refresh()
        self.app.reset_entry()
        self.destroy()


# =============================================================================
class BulkDialog(tk.Toplevel):
    """Birden çok kodu (ve adedi) yapıştırarak toplu ekleme."""

    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.title("Toplu Ekle")
        self.transient(app.root)
        self.geometry("560x480")
        ttk.Label(self, padding=8, justify="left", text=(
            "Her satıra bir ürün yazın veya Excel'den iki sütun kopyalayıp yapıştırın:\n"
            "   KOD (veya UBB)   ADET\n"
            "Adet yazılmazsa 1 kabul edilir. Örnek:\n"
            "   IS-103   10\n"
            "   8681234500303   5")).pack(fill="x")
        frm = ttk.Frame(self, padding=(8, 0))
        frm.pack(fill="both", expand=True)
        self.text = tk.Text(frm, wrap="none", font=("Consolas", 10), undo=True)
        vsb = ttk.Scrollbar(frm, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=vsb.set)
        self.text.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        bot = ttk.Frame(self, padding=8)
        bot.pack(fill="x")
        ttk.Button(bot, text="Kapat", command=self.destroy).pack(side="right")
        ttk.Button(bot, text="Listeye Ekle", command=self.do_add).pack(side="right", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.text.focus_set()
        safe_grab(self)

    @staticmethod
    def parse_line(line):
        line = line.strip()
        if not line:
            return None, None
        if "\t" in line or ";" in line:
            parts = [p.strip() for p in re.split(r"[\t;]", line) if p.strip()]
        else:
            parts = line.rsplit(None, 1)
        code, qty = parts[0], 1
        if len(parts) > 1:
            q = core.parse_qty(parts[1])
            if q:
                qty = q
            else:
                code = line  # son parça adet değil -> tüm satır kod
        return code, qty

    def do_add(self):
        cat = self.app.cat
        added, missing, multi = 0, [], []
        for raw in self.text.get("1.0", "end").splitlines():
            code, qty = self.parse_line(raw)
            if not code:
                continue
            found = cat.find_all(code)
            if not found:
                missing.append(code)
                continue
            if len(found) > 1:
                multi.append("%s (%s)" % (code, ", ".join(cat.products[i].sheet for i in found)))
            self.app.add_product(found[0], qty, refresh=False)
            added += 1
        self.app.refresh()
        msg = "%d ürün listeye eklendi." % added
        if multi:
            msg += ("\n\nŞu kodlar birden fazla markada var, ilki eklendi "
                    "(yanlışsa listeden silip doğru markayı Ara ile ekleyin):\n" + "\n".join(multi[:15]))
        if missing:
            shown = "\n".join(missing[:30]) + ("\n..." if len(missing) > 30 else "")
            msg += "\n\nBulunamayan %d kod (bunlar kutuda bırakıldı):\n%s" % (len(missing), shown)
            self.text.delete("1.0", "end")
            self.text.insert("1.0", "\n".join(missing))
            messagebox.showwarning(APP_TITLE, msg, parent=self)
        else:
            (messagebox.showwarning if multi else messagebox.showinfo)(APP_TITLE, msg, parent=self)
            self.destroy()


# =============================================================================
class MappingDialog(tk.Toplevel):
    """Her Excel sayfası (marka) için sütunların hangi bilgiye karşılık geldiğini ayarlama."""

    def __init__(self, app, sheet=None):
        super().__init__(app.root)
        self.app = app
        cat = app.cat
        self.sheet_map = {s.name: s for s in cat.all_sheets}
        names = [s.name for s in cat.all_sheets]
        self.title("Sütun Eşleştirme")
        self.transient(app.root)
        self.resizable(False, False)

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Dosya: " + os.path.basename(cat.path)).grid(row=0, column=0, columnspan=3, sticky="w")

        ttk.Label(frm, text="Sayfa (marka):").grid(row=1, column=0, sticky="w", pady=(10, 2))
        first = sheet or (cat.skipped[0] if cat.skipped and not cat.order else (cat.order[0] if cat.order else names[0]))
        self.sheet_var = tk.StringVar(value=first)
        cb = ttk.Combobox(frm, textvariable=self.sheet_var, values=names, state="readonly", width=30)
        cb.grid(row=1, column=1, sticky="w", pady=(10, 2))
        cb.bind("<<ComboboxSelected>>", lambda e: self.load_sheet())
        self.sheet_state = ttk.Label(frm, text="", foreground="#555")
        self.sheet_state.grid(row=1, column=2, sticky="w", padx=6)

        ttk.Label(frm, text="Başlık satırı:").grid(row=2, column=0, sticky="w", pady=2)
        self.hr_var = tk.StringVar(value="1")
        hr = ttk.Spinbox(frm, from_=1, to=200, textvariable=self.hr_var, width=6, command=lambda: self.reload())
        hr.grid(row=2, column=1, sticky="w", pady=2)
        hr.bind("<Return>", lambda e: self.reload())
        ttk.Button(frm, text="Otomatik bul", command=lambda: self.reload(auto=True)).grid(row=2, column=2, sticky="w")

        ttk.Separator(frm).grid(row=3, column=0, columnspan=3, sticky="ew", pady=8)
        ttk.Label(frm, text="Bilgi", font=("", 9, "bold")).grid(row=4, column=0, sticky="w")
        ttk.Label(frm, text="Excel sütunu", font=("", 9, "bold")).grid(row=4, column=1, sticky="w")
        ttk.Label(frm, text="İlk üründeki değer", font=("", 9, "bold")).grid(row=4, column=2, sticky="w")

        self.combos, self.samples = {}, {}
        for n, key in enumerate(core.FIELD_KEYS):
            lbl = core.FIELD_LABELS[key] + (" fiyatı" if key in core.PRICE_KEYS else "")
            ttk.Label(frm, text=lbl + ":").grid(row=5 + n, column=0, sticky="w", pady=2)
            c = ttk.Combobox(frm, state="readonly", width=34)
            c.grid(row=5 + n, column=1, sticky="w", pady=2, padx=(0, 10))
            c.bind("<<ComboboxSelected>>", lambda e: self.update_samples())
            s = ttk.Label(frm, text="", width=32, foreground="#555")
            s.grid(row=5 + n, column=2, sticky="w")
            self.combos[key], self.samples[key] = c, s

        ttk.Label(frm, foreground="#777", justify="left", text=(
            "Ürün sayfası olmayan sayfalar (açıklama vb.) için tüm alanları '(yok)' bırakın.")
        ).grid(row=19, column=0, columnspan=3, sticky="w", pady=(10, 0))
        bot = ttk.Frame(frm)
        bot.grid(row=20, column=0, columnspan=3, sticky="e", pady=(10, 0))
        ttk.Button(bot, text="Kapat", command=self.destroy).pack(side="right")
        ttk.Button(bot, text="Bu sayfa için uygula", command=self.apply).pack(side="right", padx=6)

        self.rows = []
        self.load_sheet()
        self.bind("<Escape>", lambda e: self.destroy())
        safe_grab(self)

    def load_sheet(self):
        sd = self.sheet_map[self.sheet_var.get()]
        self.rows = sd.rows
        self.hr_var.set(str(sd.header_row + 1))
        self.fill_combos(sd.headers, sd.mapping)
        if sd.usable():
            self.sheet_state.configure(text="✓ kullanılıyor (%d ürün)" % sum(
                1 for p in self.app.cat.products if p.sheet == sd.name))
        else:
            self.sheet_state.configure(text="✗ ürün sayfası olarak tanınmadı")

    def header_index(self):
        try:
            return max(0, int(self.hr_var.get()) - 1)
        except ValueError:
            return 0

    def reload(self, auto=False):
        if not self.rows:
            return
        if auto:
            self.hr_var.set(str(core.detect_header_row(self.rows) + 1))
        hi = min(self.header_index(), len(self.rows) - 1)
        sd = core.build_sheet("tmp", self.rows, header_row=hi)
        self.fill_combos(sd.headers, sd.mapping)

    def fill_combos(self, headers, mapping):
        self.headers = headers
        values = ["(yok)"] + ["%s : %s" % (core.col_letter(i), core.cell_text(h) or "(başlıksız)")
                              for i, h in enumerate(headers)]
        for key, c in self.combos.items():
            c["values"] = values
            i = mapping.get(key)
            c.current(0 if i is None else i + 1)
        self.update_samples()

    def first_data_row(self):
        hi = self.header_index()
        for r in (self.rows or [])[hi + 1:]:
            if any(core.cell_text(v) for v in r):
                return r
        return []

    def current_mapping(self):
        return {k: (c.current() - 1 if c.current() > 0 else None) for k, c in self.combos.items()}

    def update_samples(self):
        row = self.first_data_row()
        for key, i in self.current_mapping().items():
            v = core.cell_text(row[i]) if (i is not None and i < len(row)) else ""
            self.samples[key].configure(text=v[:40])

    def apply(self):
        m = self.current_mapping()
        has_any = any(v is not None for v in m.values())
        if has_any:
            if m["kod"] is None and m["ubb"] is None:
                messagebox.showwarning(APP_TITLE, "En azından 'Ürün Kodu' veya 'UBB' sütununu seçin.", parent=self)
                return
            if not any(m[k] is not None for k in core.PRICE_KEYS):
                messagebox.showwarning(APP_TITLE, "En az bir fiyat sütunu seçin.", parent=self)
                return
        name = self.sheet_var.get()
        self.app.set_sheet_override(name, self.header_index(), m)
        # pencereyi güncel katalogla tazele
        self.sheet_map = {s.name: s for s in self.app.cat.all_sheets}
        self.load_sheet()
        self.app.status_var.set("'%s' sayfasının sütun ayarı kaydedildi." % name)


# =============================================================================
class App:
    def __init__(self, root):
        self.root = root
        self.cfg = core.load_config()
        self.cat = None
        self.lines = []
        self.col_vars = {}
        self.sheet_vars = {}
        self.source_buttons = {}

        root.title("%s  —  sürüm %s" % (APP_TITLE, surum.VERSION))
        root.geometry(self.cfg.get("geometry", "1320x780"))
        root.minsize(1050, 640)

        style = ttk.Style(root)

        def fixed_map(option):  # bazı Tk sürümlerinde Treeview satır rengi hatası
            return [e for e in style.map("Treeview", query_opt=option) if e[:2] != ("!disabled", "!selected")]
        style.map("Treeview", foreground=fixed_map("foreground"), background=fixed_map("background"))
        style.configure("Treeview", rowheight=24)
        style.configure("Big.TLabel", font=("", 11, "bold"))
        style.configure("Accent.TButton", font=("", 10, "bold"))

        custom = self.cfg.get("template_custom")
        tpl = custom if custom and os.path.exists(custom) else auto_template()
        self.template_var = tk.StringVar(value=tpl)

        self.file_var = tk.StringVar(value="Henüz ürün dosyası seçilmedi")
        self.status_var = tk.StringVar(value="Başlamak için 'Excel Dosyası Seç' düğmesine tıklayın.")
        self.source_var = tk.StringVar(value=self.cfg.get("source", "pesin"))
        self.discount_var = tk.StringVar(value="0")
        self.kdv_on = tk.BooleanVar(value=self.cfg.get("kdv_on", False))
        self.kdv_rate_var = tk.StringVar(value=str(self.cfg.get("kdv_rate", "20")))
        self.show_totals = tk.BooleanVar(value=self.cfg.get("show_totals", True))
        self.firma_var = tk.StringVar(value=self.cfg.get("firma", ""))
        self.baslik_var = tk.StringVar(value=self.cfg.get("baslik", "FİYAT TEKLİFİ"))
        self.musteri_var = tk.StringVar(value="")
        self.not_var = tk.StringVar(value=self.cfg.get("notlar", "KDV Hariç fiyattır."))
        self.code_var = tk.StringVar()
        self.qty_var = tk.StringVar(value="1")

        # döviz / kur
        self.to_tl_var = tk.BooleanVar(value=self.cfg.get("to_tl", False))
        rt = self.cfg.get("rate_type", "doviz_satis")
        self.rate_type_var = tk.StringVar(value=dict(core.RATE_TYPES).get(rt, "Döviz Satış"))
        saved_rates = self.cfg.get("rates") or {}
        self.usd_var = tk.StringVar(value=core.fmt_rate(saved_rates.get("USD")))
        self.eur_var = tk.StringVar(value=core.fmt_rate(saved_rates.get("EUR")))
        self.kur_note_var = tk.BooleanVar(value=self.cfg.get("kur_note", True))
        self.tcmb_label_var = tk.StringVar(value=self.tcmb_text())
        self._fetch_q = queue.Queue()
        self._bg_q = queue.Queue()
        self._update_busy = False

        self.build_ui()

        for v in (self.source_var, self.discount_var, self.kdv_on, self.kdv_rate_var,
                  self.to_tl_var, self.usd_var, self.eur_var):
            v.trace_add("write", lambda *a: self.refresh())
        self.rate_type_var.trace_add("write", lambda *a: self.apply_tcmb_rates())

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        for n, key in enumerate(core.PRICE_KEYS, 1):
            root.bind("<Control-Key-%d>" % n, lambda e, k=key: self.set_source(k))
        root.bind("<Control-f>", lambda e: self.open_search())
        root.bind("<Control-p>", lambda e: self.export("pdf"))
        root.bind("<Control-w>", lambda e: self.export("docx"))
        root.bind("<Control-e>", lambda e: self.export("xlsx"))

        last = self.cfg.get("path")
        if last and os.path.exists(last):
            root.after(50, lambda: self.load_file(last))
        self.update_source_buttons()
        root.after(300, lambda: self.fetch_rates(silent=True))
        if guncelleme.is_frozen():
            guncelleme.cleanup()
        root.after(1500, lambda: self.check_updates(silent=True))
        root.after(2500, lambda: self.sync_template(silent=True))

    # ------------------------------------------------------------------ UI
    def build_ui(self):
        root = self.root
        bar = ttk.Frame(root, padding=(10, 8, 10, 4))
        bar.pack(fill="x")
        ttk.Button(bar, text="Excel Dosyası Seç...", command=self.choose_file).pack(side="left")
        ttk.Button(bar, text="Yenile", command=self.reload_file).pack(side="left", padx=4)
        ttk.Button(bar, text="Sütunlar...", command=self.open_mapping).pack(side="left")
        ttk.Button(bar, text="Güncellemeleri denetle",
                   command=lambda: (self.check_updates(), self.sync_template(silent=False))).pack(side="right")
        ttk.Label(bar, text="Sürüm " + surum.VERSION, foreground="#777").pack(side="right", padx=8)
        ttk.Label(bar, textvariable=self.file_var, foreground="#444").pack(side="left", padx=10)

        # ---------------- alt kısım: durum çubuğu + HER ZAMAN GÖRÜNEN çıktı düğmeleri
        ttk.Label(root, textvariable=self.status_var, relief="sunken", anchor="w",
                  padding=(8, 3)).pack(fill="x", side="bottom")
        actions = ttk.Frame(root, padding=(10, 6, 10, 6))
        actions.pack(fill="x", side="bottom")
        ttk.Separator(root).pack(fill="x", side="bottom")
        ttk.Button(actions, text="PDF teklif (antetli)  Ctrl+P", style="Accent.TButton",
                   command=lambda: self.export("pdf")).pack(side="left")
        ttk.Button(actions, text="Word teklif (antetli)  Ctrl+W", style="Accent.TButton",
                   command=lambda: self.export("docx")).pack(side="left", padx=6)
        ttk.Button(actions, text="Excel (formülsüz, bayi için)  Ctrl+E", style="Accent.TButton",
                   command=lambda: self.export("xlsx")).pack(side="left")
        ttk.Button(actions, text="Liste aç", command=self.load_list).pack(side="right")
        ttk.Button(actions, text="Liste kaydet", command=self.save_list).pack(side="right", padx=6)
        ttk.Button(actions, text="Panoya kopyala", command=self.copy_clipboard).pack(side="right")

        body = ttk.Frame(root, padding=(10, 4, 10, 4))
        body.pack(fill="both", expand=True)

        # ---------------- sağ panel (kaydırılabilir; küçük ekranda da her şey erişilebilir)
        right_outer = ScrollFrame(body, height=200)
        self.right_scroll = right_outer
        right_outer.canvas.configure(width=300)
        right_outer.pack(side="right", fill="y", padx=(10, 0))
        right = right_outer.inner

        src = ttk.LabelFrame(right, text=" Fiyatlar nereden alınsın? ", padding=(8, 4))
        src.pack(fill="x")
        for key in core.PRICE_KEYS:
            rb = ttk.Radiobutton(src, text="%s   (%s)" % (core.PRICE_LABELS[key], SOURCE_SHORTCUTS[key]),
                                 value=key, variable=self.source_var)
            rb.pack(anchor="w", pady=1)
            self.source_buttons[key] = rb

        kur = ttk.LabelFrame(right, text=" Döviz / TL çevirme ", padding=(8, 4))
        kur.pack(fill="x", pady=(6, 0))
        ttk.Checkbutton(kur, text="Fiyatları TL'ye çevir (kamu kurumları)",
                        variable=self.to_tl_var).pack(anchor="w")
        g = ttk.Frame(kur)
        g.pack(fill="x", pady=(3, 0))
        ttk.Label(g, text="Kur türü:").grid(row=0, column=0, sticky="w")
        rcb = ttk.Combobox(g, textvariable=self.rate_type_var, state="readonly", width=14,
                           values=[lbl for _, lbl in core.RATE_TYPES])
        rcb.grid(row=0, column=1, columnspan=2, sticky="w", pady=1)
        self.no_wheel(rcb)
        ttk.Label(g, text="1 $ =").grid(row=1, column=0, sticky="w")
        ttk.Entry(g, textvariable=self.usd_var, width=10).grid(row=1, column=1, sticky="w", pady=1)
        ttk.Label(g, text="TL").grid(row=1, column=2, sticky="w")
        ttk.Label(g, text="1 € =").grid(row=2, column=0, sticky="w")
        ttk.Entry(g, textvariable=self.eur_var, width=10).grid(row=2, column=1, sticky="w", pady=1)
        ttk.Label(g, text="TL").grid(row=2, column=2, sticky="w")
        ttk.Button(kur, text="TCMB'den güncel kuru al", command=self.fetch_rates).pack(fill="x", pady=(4, 0))
        ttk.Label(kur, textvariable=self.tcmb_label_var, foreground="#555").pack(anchor="w")
        ttk.Checkbutton(kur, text="Kur bilgisini belgeye not olarak yaz",
                        variable=self.kur_note_var).pack(anchor="w")

        self.brand_box = ttk.LabelFrame(right, text=" Markalar ve para birimleri ", padding=(8, 4))
        self.brand_box.pack(fill="x", pady=(6, 0))
        self.brand_inner = ttk.Frame(self.brand_box)
        self.brand_inner.pack(fill="x")
        ttk.Label(self.brand_inner, text="(dosya seçilmedi)", foreground="#777").pack(anchor="w")
        ttk.Button(self.brand_box, text="Seçili markaların TÜM ürünlerini ekle",
                   command=self.add_all).pack(fill="x", pady=(4, 0))

        opt = ttk.LabelFrame(right, text=" Hesap ", padding=(8, 4))
        opt.pack(fill="x", pady=(6, 0))
        r1 = ttk.Frame(opt)
        r1.pack(fill="x", pady=1)
        ttk.Label(r1, text="İskonto %:").pack(side="left")
        ttk.Entry(r1, textvariable=self.discount_var, width=6).pack(side="left", padx=4)
        ttk.Label(r1, text="(0 = yok)", foreground="#777").pack(side="left")
        r2 = ttk.Frame(opt)
        r2.pack(fill="x", pady=1)
        ttk.Checkbutton(r2, text="KDV ekle  %", variable=self.kdv_on).pack(side="left")
        ttk.Entry(r2, textvariable=self.kdv_rate_var, width=5).pack(side="left", padx=4)
        ttk.Checkbutton(opt, text="Belgede toplamları göster", variable=self.show_totals).pack(anchor="w", pady=1)

        cols = ttk.LabelFrame(right, text=" Belgede gösterilecek bilgiler ", padding=(8, 4))
        cols.pack(fill="x", pady=(6, 0))
        self.cols_inner = ttk.Frame(cols)
        self.cols_inner.pack(fill="x")

        tpl = ttk.LabelFrame(right, text=" Antetli şablon (Word) ", padding=(8, 4))
        tpl.pack(fill="x", pady=(6, 0))
        self.template_label = ttk.Label(tpl, text="", foreground="#335")
        self.template_label.pack(anchor="w")
        tr_ = ttk.Frame(tpl)
        tr_.pack(fill="x", pady=(2, 0))
        ttk.Button(tr_, text="Başka şablon seç...", command=self.choose_template).pack(side="left", fill="x", expand=True)
        ttk.Button(tr_, text="Otomatik", command=self.use_auto_template).pack(side="left", padx=(4, 0))
        self.update_template_label()

        # ---------------- sol: ürün ekleme + tablo
        left = ttk.Frame(body)
        left.pack(side="left", fill="both", expand=True)

        add = ttk.LabelFrame(left, text=" Ürün ekle  (kodu veya UBB'yi yazıp Enter'a basın; barkod okuyucu da kullanılabilir) ",
                             padding=8)
        add.pack(fill="x")
        ttk.Label(add, text="Kod / UBB / Ad:").pack(side="left")
        self.code_entry = ttk.Entry(add, textvariable=self.code_var, width=28, font=("", 11))
        self.code_entry.pack(side="left", padx=(4, 10))
        ttk.Label(add, text="Adet:").pack(side="left")
        self.qty_entry = ttk.Spinbox(add, textvariable=self.qty_var, from_=1, to=1000000, increment=1,
                                     width=6, font=("", 11))
        self.qty_entry.pack(side="left", padx=(4, 10))
        ttk.Button(add, text="Ekle", style="Accent.TButton", command=self.on_add).pack(side="left")
        ttk.Button(add, text="Ara... (Ctrl+F)", command=self.open_search).pack(side="left", padx=4)
        ttk.Button(add, text="Toplu Ekle...", command=self.open_bulk).pack(side="left")
        for w in (self.code_entry, self.qty_entry):
            w.bind("<Return>", self.on_add)
            w.bind("<KP_Enter>", self.on_add)

        doc = ttk.LabelFrame(left, text=" Belge bilgileri ", padding=(8, 4))
        doc.pack(fill="x", side="bottom", pady=(6, 0))
        doc.columnconfigure(1, weight=1)
        doc.columnconfigure(3, weight=1)
        ttk.Label(doc, text="Sayın (kurum / bayi):").grid(row=0, column=0, sticky="w")
        ttk.Entry(doc, textvariable=self.musteri_var).grid(row=0, column=1, sticky="ew", padx=(4, 12), pady=2)
        ttk.Label(doc, text="Başlık:").grid(row=0, column=2, sticky="w")
        ttk.Entry(doc, textvariable=self.baslik_var).grid(row=0, column=3, sticky="ew", padx=4, pady=2)
        ttk.Label(doc, text="Notlar (; ile ayırın):").grid(row=1, column=0, sticky="w")
        ttk.Entry(doc, textvariable=self.not_var).grid(row=1, column=1, sticky="ew", padx=(4, 12), pady=2)
        ttk.Label(doc, text="Firma adı (Excel için):").grid(row=1, column=2, sticky="w")
        ttk.Entry(doc, textvariable=self.firma_var).grid(row=1, column=3, sticky="ew", padx=4, pady=2)

        legend = ttk.Frame(left)
        legend.pack(fill="x", side="bottom", pady=(2, 0))
        tk.Label(legend, text="  ", bg="#ffd9d9").pack(side="left")
        ttk.Label(legend, text=" fiyatı / kuru yok     ", foreground="#666").pack(side="left")
        tk.Label(legend, text="  ", bg="#fff3c4").pack(side="left")
        ttk.Label(legend, text=" fiyat elle girildi (*)     Çift tık: Kod/Ad sütunu = ürünü değiştir, Adet = adet, Fiyat = fiyat;  + / - adedi artırır/azaltır.",
                  foreground="#666").pack(side="left")

        btns = ttk.Frame(left)
        btns.pack(fill="x", side="bottom", pady=(6, 0))
        ttk.Button(btns, text="Adet", command=self.edit_qty).pack(side="left")
        ttk.Button(btns, text="+", width=3, command=lambda: self.bump(1)).pack(side="left", padx=(2, 0))
        ttk.Button(btns, text="−", width=3, command=lambda: self.bump(-1)).pack(side="left", padx=(2, 0))
        ttk.Button(btns, text="Kodu değiştir", command=self.change_code).pack(side="left", padx=(4, 0))
        ttk.Button(btns, text="Fiyatı elle gir", command=self.edit_price).pack(side="left", padx=4)
        ttk.Button(btns, text="▲", width=3, command=lambda: self.move(-1)).pack(side="left")
        ttk.Button(btns, text="▼", width=3, command=lambda: self.move(1)).pack(side="left", padx=(2, 4))
        ttk.Button(btns, text="Sil (Del)", command=self.delete_selected).pack(side="left")
        ttk.Button(btns, text="Temizle", command=self.clear_list).pack(side="left", padx=4)
        self.total_label = ttk.Label(btns, text="", style="Big.TLabel")
        self.total_label.pack(side="right")

        tf = ttk.Frame(left)
        tf.pack(fill="both", expand=True, pady=(8, 0))
        cols_def = (("sira", "No", 40, "center"), ("marka", "Marka", 75, "w"),
                    ("kod", "Ürün Kodu", 100, "w"), ("ubb", "UBB / Barkod", 120, "w"),
                    ("ad", "Ürün Adı", 280, "w"), ("adet", "Adet", 60, "center"),
                    ("fiyat", "Birim Fiyat", 120, "e"), ("tutar", "Tutar", 130, "e"))
        self.tree = ttk.Treeview(tf, columns=[c[0] for c in cols_def], show="headings", selectmode="extended")
        for c, t, w, a in cols_def:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a, stretch=(c == "ad"))
        vsb = ttk.Scrollbar(tf, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.tag_configure("missing", background="#ffd9d9")
        self.tree.tag_configure("manual", background="#fff3c4")
        self.tree.bind("<Double-1>", self.on_double)
        self.tree.bind("<Delete>", lambda e: self.delete_selected())
        for k in ("<plus>", "<KP_Add>"):
            self.tree.bind(k, lambda e: self.bump(1))
        for k in ("<minus>", "<KP_Subtract>"):
            self.tree.bind(k, lambda e: self.bump(-1))
        self.tree.bind("<Button-3>", self.on_right_click)

        self.menu = tk.Menu(root, tearoff=0)
        self.menu.add_command(label="Ürün kodunu değiştir", command=self.change_code)
        self.menu.add_command(label="Adedi değiştir", command=self.edit_qty)
        self.menu.add_command(label="Birim fiyatı elle gir", command=self.edit_price)
        self.menu.add_command(label="Elle girilen fiyatı kaldır", command=self.clear_manual)
        self.menu.add_separator()
        self.menu.add_command(label="Yukarı taşı", command=lambda: self.move(-1))
        self.menu.add_command(label="Aşağı taşı", command=lambda: self.move(1))
        self.menu.add_separator()
        self.menu.add_command(label="Sil", command=self.delete_selected)

        self.code_entry.focus_set()

    def no_wheel(self, widget):
        """Fare tekerleği açılır kutunun değerini değiştirmesin, paneli kaydırsın."""
        def h(e):
            self.right_scroll._wheel(e)
            return "break"
        widget.bind("<MouseWheel>", h)

    # ------------------------------------------------------------ arka plan işleri
    def run_bg(self, func, done):
        """func'u ayrı iş parçacığında çalıştırır, sonucu ana pencerede done(ok, sonuç) ile verir."""
        def work():
            try:
                self._bg_q.put((done, True, func()))
            except Exception as e:
                self._bg_q.put((done, False, e))
        threading.Thread(target=work, daemon=True).start()
        self.root.after(150, self._poll_bg)

    def _poll_bg(self):
        try:
            while True:
                done, ok, val = self._bg_q.get_nowait()
                done(ok, val)
        except queue.Empty:
            pass
        if threading.active_count() > 1 or not self._bg_q.empty():
            self.root.after(150, self._poll_bg)

    # ------------------------------------------------------------ güncelleme
    def check_updates(self, silent=False):
        if self._update_busy:
            return
        src = surum.UPDATE_SOURCE
        if not src:
            if not silent:
                messagebox.showinfo(APP_TITLE, "Bu kopyada güncelleme adresi tanımlı değil.\n"
                                               "(Programın GitHub'da derlenmiş EXE sürümü kendiliğinden güncellenir.)")
            return
        self._update_busy = True
        if not silent:
            self.status_var.set("Güncelleme denetleniyor...")
        self.run_bg(lambda: guncelleme.latest(src), lambda ok, val: self._update_checked(ok, val, silent))

    def _update_checked(self, ok, info, silent):
        self._update_busy = False
        if not ok:
            if not silent:
                messagebox.showwarning(APP_TITLE, "Güncelleme denetlenemedi.\n\n%s" % ag.error_text(info))
                self.status_var.set("Güncelleme denetlenemedi.")
            return
        if not info or not guncelleme.is_newer(info.get("version"), surum.VERSION):
            if not silent:
                messagebox.showinfo(APP_TITLE, "En güncel sürümü kullanıyorsunuz (%s)." % surum.VERSION)
                self.status_var.set("Program güncel.")
            return
        if silent and self.cfg.get("skip_version") == info["version"]:
            return
        notes = info.get("notes") or ""
        if len(notes) > 900:
            notes = notes[:900] + "..."
        if not (guncelleme.is_frozen() and info.get("url")):
            if messagebox.askyesno(APP_TITLE, "Yeni sürüm var: %s  (sizdeki: %s)\n\n%s\n\nİndirme sayfası açılsın mı?"
                                   % (info["version"], surum.VERSION, notes)):
                import webbrowser
                webbrowser.open(info.get("page") or info.get("url"))
            return
        extra = "\n\nListedeki ürünleri saklamak istiyorsanız önce 'Hayır' deyip 'Liste kaydet' yapın." \
            if self.lines else ""
        if not messagebox.askyesno(APP_TITLE, "Yeni sürüm var: %s  (sizdeki: %s)\n\n%s\n\n"
                                              "Şimdi güncellensin mi? Program kapanıp yeni sürümle açılacak.%s"
                                   % (info["version"], surum.VERSION, notes, extra)):
            self.cfg["skip_version"] = info["version"]
            self.save_config()
            self.status_var.set("Güncelleme ertelendi. 'Güncellemeleri denetle' ile istediğiniz zaman yapabilirsiniz.")
            return
        self._update_busy = True
        dest = guncelleme.new_exe_path()
        prog = {"t": ""}

        def progress(done, total):
            prog["t"] = ("%d%%" % (done * 100 // total)) if total else ("%.1f MB" % (done / 1048576.0))

        def tick():
            if self._update_busy:
                self.status_var.set("Yeni sürüm indiriliyor... " + prog["t"])
                self.root.after(300, tick)
        tick()
        self.run_bg(lambda: guncelleme.download(info["url"], dest, progress), self._update_downloaded)

    def _update_downloaded(self, ok, val):
        self._update_busy = False
        if not ok:
            messagebox.showerror(APP_TITLE, "Yeni sürüm indirilemedi:\n%s\n\nDaha sonra tekrar deneyin."
                                 % ag.error_text(val))
            self.status_var.set("Güncelleme indirilemedi.")
            return
        try:
            guncelleme.install_and_restart(val)
        except Exception as e:
            messagebox.showerror(APP_TITLE, "Güncelleme kurulamadı:\n%s" % e)
            return
        self.cfg.pop("skip_version", None)
        self.save_config()
        self.root.destroy()

    # ------------------------------------------------------------ kur
    def tcmb_text(self):
        t = self.cfg.get("tcmb")
        if not t:
            return "Kur henüz alınmadı."
        return "TCMB %s bülteni (%s)" % (t.get("tarih", "?"), t.get("bulten", ""))

    def rate_type_key(self):
        lbl = self.rate_type_var.get()
        return next((k for k, v in core.RATE_TYPES if v == lbl), "doviz_satis")

    def apply_tcmb_rates(self):
        t = self.cfg.get("tcmb")
        if not t:
            return
        key = self.rate_type_key()
        for code, var in (("USD", self.usd_var), ("EUR", self.eur_var)):
            v = (t.get("rates", {}).get(code) or {}).get(key)
            if v:
                var.set(core.fmt_rate(v))

    def rates_match_tcmb(self, t):
        if not t:
            return False
        key = self.rate_type_key()
        m = self.money().rates
        for code in ("USD", "EUR"):
            v = (t.get("rates", {}).get(code) or {}).get(key)
            if code in m and (v is None or abs(v - m[code]) > 0.00005):
                return False
        return True

    def fetch_rates(self, silent=False):
        if not silent:
            self.status_var.set("TCMB kurları alınıyor...")

        def work():
            try:
                self._fetch_q.put(("ok", core.fetch_tcmb()))
            except Exception as e:
                self._fetch_q.put(("err", e))
        threading.Thread(target=work, daemon=True).start()
        self.root.after(200, lambda: self._poll_fetch(silent))

    def _poll_fetch(self, silent):
        try:
            kind, val = self._fetch_q.get_nowait()
        except queue.Empty:
            self.root.after(200, lambda: self._poll_fetch(silent))
            return
        if kind == "ok":
            old = self.cfg.get("tcmb")
            # açılışta kendiliğinden alınırken, kullanıcının elle yazdığı kurları ezme
            manual = silent and self.usd_var.get() and not self.rates_match_tcmb(old)
            self.cfg["tcmb"] = val
            if not manual:
                self.apply_tcmb_rates()
            self.tcmb_label_var.set(self.tcmb_text())
            self.save_config()
            if not silent:
                self.status_var.set("Kurlar güncellendi: 1 $ = %s TL, 1 € = %s TL  (%s, %s)" % (
                    self.usd_var.get(), self.eur_var.get(), self.tcmb_text(), self.rate_type_var.get()))
        else:
            if not silent:
                messagebox.showwarning(APP_TITLE, "TCMB kurları alınamadı (internet bağlantısını kontrol edin).\n"
                                                  "Kurları elle de yazabilirsiniz.\n\n%s" % ag.error_text(val))
            self.status_var.set("TCMB kurları alınamadı; kayıtlı / elle girilen kurlar kullanılıyor.")

    def money(self):
        rates = {"TL": 1.0}
        for code, var in (("USD", self.usd_var), ("EUR", self.eur_var)):
            v = core.parse_number(var.get())
            if v and v > 0:
                rates[code] = v
        return core.Money(to_tl=self.to_tl_var.get(), rates=rates)

    def kur_note(self, money):
        used = [c for c in ("USD", "EUR") if c in core.used_foreign(self.cat, self.lines)]
        if not (money.to_tl and used):
            return ""
        parts = ["1 %s = %s TL" % (core.sym(c), core.fmt_rate(money.rates.get(c))) for c in used]
        t = self.cfg.get("tcmb") or {}
        key = self.rate_type_key()
        from_tcmb = all(abs((t.get("rates", {}).get(c, {}).get(key) or 0) - money.rates.get(c, 0)) < 0.00005
                        for c in used)
        src = ("TCMB %s %s kuru" % (t.get("tarih", ""), self.rate_type_var.get())) if from_tcmb else "uygulanan kur"
        return "Döviz kurları (%s): %s" % (src, ", ".join(parts))

    # ------------------------------------------------------------ şablon
    def update_template_label(self):
        t = self.template_var.get()
        if not t:
            txt = "(şablon yok - PDF düz biçimde çıkar)"
        elif self.cfg.get("template_custom"):
            txt = "%s\n(elle seçildi, otomatik güncellenmez)" % os.path.basename(t)
        else:
            txt = "%s\n(GitHub'dan otomatik güncellenir)" % os.path.basename(t)
        self.template_label.configure(text=txt, wraplength=270, justify="left")

    def choose_template(self):
        init = os.path.dirname(self.template_var.get()) or APP_DIR
        path = filedialog.askopenfilename(title="Antetli teklif şablonunu (Word) seçin", initialdir=init,
                                          filetypes=[("Word belgesi", "*.docx")])
        if path:
            self.cfg["template_custom"] = path
            self.template_var.set(path)
            self.update_template_label()
            self.save_config()

    def use_auto_template(self):
        self.cfg["template_custom"] = None
        self.template_var.set(auto_template())
        self.update_template_label()
        self.save_config()
        self.status_var.set("Otomatik güncellenen şablon kullanılıyor.")

    def sync_template(self, silent=True):
        """GitHub'daki antetli şablon değiştiyse indirir (sadece durum çubuğunda bilgi verir)."""
        src = surum.UPDATE_SOURCE
        if not src:
            return

        def checked(ok, info):
            if not ok or not info:
                if not silent:
                    self.status_var.set("Şablon denetlenemedi." if not ok else "GitHub'da şablon bulunamadı.")
                return
            if info["id"] == self.cfg.get("template_id") and os.path.exists(SYNC_TEMPLATE):
                if not silent:
                    self.status_var.set("Antetli şablon güncel.")
                return
            self.run_bg(lambda: guncelleme.download_file(info["url"], SYNC_TEMPLATE, magic=b"PK"),
                        lambda ok2, val: downloaded(ok2, val, info))

        def downloaded(ok, val, info):
            if not ok:
                self.status_var.set("Yeni şablon indirilemedi (dosya Word'de açıksa kapatın): %s" % val)
                return
            self.cfg["template_id"] = info["id"]
            if not self.cfg.get("template_custom"):
                self.template_var.set(SYNC_TEMPLATE)
                self.update_template_label()
            self.save_config()
            self.status_var.set("Antetli şablon GitHub'dan güncellendi.")

        self.run_bg(lambda: guncelleme.template_info(src), checked)

    # ------------------------------------------------------------ dosya
    def choose_file(self):
        init = os.path.dirname(self.cfg.get("path", "")) or os.path.join(os.path.expanduser("~"), "Desktop")
        path = filedialog.askopenfilename(
            title="Ürün / fiyat Excel dosyasını seçin", initialdir=init,
            filetypes=[("Excel dosyaları", "*.xlsx *.xlsm"), ("CSV", "*.csv"), ("Tüm dosyalar", "*.*")])
        if path:
            if path != self.cfg.get("path"):
                self.cfg["overrides"] = {}
                self.cfg["enabled_sheets"] = None
            self.load_file(path)

    def reload_file(self):
        if not self.cat:
            return self.choose_file()
        self.load_file(self.cat.path)

    def overrides(self):
        return self.cfg.get("overrides") or {}

    def set_sheet_override(self, name, header_row, mapping):
        rows = next(s.rows for s in self.cat.all_sheets if s.name == name)
        sd = core.build_sheet(name, rows, header_row=header_row, mapping=mapping)
        ov = dict(self.overrides())
        if not any(v is not None for v in mapping.values()):
            ov[name] = {"exclude": True}            # ürün sayfası değil
        else:
            ov[name] = {"header_row": header_row, "mapping_names": core.mapping_names(sd)}
        self.cfg["overrides"] = ov
        en = set(self.cat.enabled)
        if sd.usable():
            en.add(name)
        self.cfg["enabled_sheets"] = sorted(en)
        self.load_file(self.cat.path)

    def load_file(self, path):
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        try:
            same = self.cfg.get("path") == path
            cat = core.load_catalog(path, overrides=self.overrides() if same else {},
                                    enabled=self.cfg.get("enabled_sheets") if same else None,
                                    currencies=self.cfg.get("currencies") if same else None)
        except PermissionError:
            messagebox.showerror(APP_TITLE, "Dosya okunamadı. Başka bir programda kilitli olabilir:\n" + path)
            return
        except Exception as e:
            messagebox.showerror(APP_TITLE, "Dosya okunamadı:\n%s\n\n%s" % (path, e))
            return
        finally:
            self.root.config(cursor="")

        old = self.cat
        self.cat = cat
        self.cfg["path"] = path

        # mevcut listedeki ürünleri yeni dosyada tekrar bul (fiyatlar güncellenir)
        lost = []
        if old is not None and self.lines:
            new_lines = []
            for l in self.lines:
                kod, ubb = old.text(l.prod, "kod"), old.text(l.prod, "ubb")
                idx = cat.find_any_sheet(kod, ubb, l.prod.sheet)
                if idx is None:
                    lost.append(kod or ubb)
                    continue
                new_lines.append(core.Line(cat.products[idx], l.qty, l.manual_price, l.manual_cur, l.kod_override))
            self.lines = new_lines

        brands = ", ".join("%s (%d ürün, %s)" % (n, sum(1 for p in cat.products if p.sheet == n),
                                                  core.sym(cat.sheet_currency(n))) for n in cat.order)
        self.file_var.set("%s  —  %s" % (os.path.basename(path), brands or "ürün sayfası bulunamadı"))
        self.build_brand_checks()
        self.build_column_checks()
        self.update_source_buttons()
        self.refresh()
        self.save_config()

        if not cat.order:
            messagebox.showwarning(APP_TITLE,
                                   "Hiçbir sayfada ürün kodu/UBB ve fiyat sütunları bulunamadı.\n"
                                   "Açılan pencereden her marka sayfası için sütunları seçin.")
            self.open_mapping()
            return
        msg = "%d ürün yüklendi: %s." % (len(cat.products), brands)
        if cat.skipped:
            msg += "  Ürün sayfası olarak alınmayan: %s" % ", ".join(cat.skipped)
        notes = []
        for n in cat.order:
            miss = [core.FIELD_LABELS[k] for k in core.FIELD_KEYS if cat.sheets[n].mapping.get(k) is None]
            if miss:
                notes.append("%s: %s yok" % (n, ", ".join(miss)))
        if notes:
            msg += "   |   " + "; ".join(notes) + "  (gerekirse 'Sütunlar...' ile ayarlayın)"
        if lost:
            messagebox.showwarning(APP_TITLE, "Şu ürünler yeni dosyada bulunamadı ve listeden çıkarıldı:\n\n" +
                                   "\n".join(lost))
        self.status_var.set(msg)

    def open_mapping(self):
        if not self.require_catalog():
            return
        MappingDialog(self)

    def build_brand_checks(self):
        for w in self.brand_inner.winfo_children():
            w.destroy()
        self.sheet_vars = {}
        self.cur_vars = {}
        ttk.Label(self.brand_inner, text="Ara / Fiyat birimi", foreground="#777").grid(
            row=0, column=0, columnspan=2, sticky="w")
        for r, n in enumerate(self.cat.order, 1):
            cnt = sum(1 for p in self.cat.products if p.sheet == n)
            var = tk.BooleanVar(value=n in self.cat.enabled)
            ttk.Checkbutton(self.brand_inner, text="%s  (%d)" % (n, cnt), variable=var,
                            command=self.on_brand_toggle).grid(row=r, column=0, sticky="w")
            cvar = tk.StringVar(value=core.sym(self.cat.sheet_currency(n)))
            cb = ttk.Combobox(self.brand_inner, textvariable=cvar, values=[core.sym(c) for c in core.CURRENCIES],
                              state="readonly", width=5)
            cb.grid(row=r, column=1, sticky="e", padx=(6, 0), pady=1)
            cb.bind("<<ComboboxSelected>>", lambda e, name=n: self.on_currency_change(name))
            self.no_wheel(cb)
            self.sheet_vars[n] = var
            self.cur_vars[n] = cvar
        self.brand_inner.columnconfigure(0, weight=1)
        if not self.cat.order:
            ttk.Label(self.brand_inner, text="(ürün sayfası yok)", foreground="#777").grid(row=1, column=0)

    def on_currency_change(self, name):
        shown = self.cur_vars[name].get()
        cur = next((c for c in core.CURRENCIES if core.sym(c) == shown), "TL")
        self.cat.cur_override[name] = cur
        c = dict(self.cfg.get("currencies") or {})
        c[name] = cur
        self.cfg["currencies"] = c
        self.save_config()
        self.refresh()
        self.status_var.set("'%s' fiyatları %s olarak kabul ediliyor." % (name, core.CURRENCY_NAMES[cur]))

    def on_brand_toggle(self):
        en = {n for n, v in self.sheet_vars.items() if v.get()}
        if not en:
            self.root.bell()
            self.status_var.set("En az bir marka seçili olmalı.")
            for n, v in self.sheet_vars.items():
                if n in self.cat.enabled:
                    v.set(True)
            return
        self.cat.enabled = en
        self.cfg["enabled_sheets"] = sorted(en)
        self.update_source_buttons()
        self.status_var.set("Aramalar şu markalarda yapılacak: " + ", ".join(n for n in self.cat.order if n in en))

    def update_source_buttons(self):
        avail = self.cat.available_sources() if self.cat else core.PRICE_KEYS
        for key, rb in self.source_buttons.items():
            rb.state(["!disabled"] if key in avail else ["disabled"])
        if self.cat and avail and self.source_var.get() not in avail:
            self.source_var.set(avail[0])

    def set_source(self, key):
        if self.cat and key not in self.cat.available_sources():
            self.root.bell()
            return
        self.source_var.set(key)

    def build_column_checks(self):
        prev = {k: v.get() for k, v in self.col_vars.items()}
        saved = self.cfg.get("columns")
        for w in self.cols_inner.winfo_children():
            w.destroy()
        self.col_vars = {}
        for key, label in core.all_columns(self.cat):
            if key in prev:
                val = prev[key]
            elif saved is not None:
                val = key in saved
            else:
                val = key in DEFAULT_COLS
            var = tk.BooleanVar(value=val)
            ttk.Checkbutton(self.cols_inner, text=label, variable=var).pack(anchor="w")
            self.col_vars[key] = var
        multi = self.cat is not None and self.cat.multi()
        self.tree["displaycolumns"] = [c for c in self.tree["columns"] if multi or c != "marka"]

    def selected_columns(self):
        return [(k, lbl) for k, lbl in core.all_columns(self.cat)
                if self.col_vars.get(k) is not None and self.col_vars[k].get()]

    # ------------------------------------------------------------ yardımcı
    def require_catalog(self):
        if self.cat is None:
            messagebox.showinfo(APP_TITLE, "Önce ürünlerin bulunduğu Excel dosyasını seçin.")
            self.choose_file()
            return self.cat is not None
        if not self.cat.order:
            messagebox.showwarning(APP_TITLE, "Ürün sayfası tanımlı değil. 'Sütunlar...' düğmesinden ayarlayın.")
            return False
        return True

    def discount(self):
        d = core.parse_number(self.discount_var.get()) or 0.0
        return min(max(d, 0.0), 100.0)

    def kdv_rate(self):
        if not self.kdv_on.get():
            return None
        r = core.parse_number(self.kdv_rate_var.get())
        return r if r and r > 0 else None

    def selected_indices(self):
        return sorted(int(i) for i in self.tree.selection())

    def reset_entry(self):
        self.code_var.set("")
        self.qty_var.set("1")
        self.code_entry.focus_set()

    # ------------------------------------------------------------ ekleme
    def on_add(self, event=None):
        if not self.require_catalog():
            return "break"
        q = self.code_var.get().strip()
        if not q:
            self.code_entry.focus_set()
            return "break"
        qty = core.parse_qty(self.qty_var.get())
        if not qty:
            messagebox.showwarning(APP_TITLE, QTY_WARN)
            self.qty_entry.focus_set()
            return "break"
        found = self.cat.find_all(q)
        if len(found) > 1:                      # aynı kod iki markada var -> seçtir
            SearchDialog(self, q, qty)
            return "break"
        idx = found[0] if found else None
        if idx is None:
            matches = self.cat.search(q, limit=2)
            if len(matches) == 1:
                idx = matches[0]
            elif not matches:
                self.root.bell()
                self.status_var.set("'%s' seçili markalarda bulunamadı. Ürün adından aramak için 'Ara...' "
                                    "düğmesini kullanabilirsiniz." % q)
                self.code_entry.select_range(0, "end")
                self.code_entry.focus_set()
                return "break"
            else:
                SearchDialog(self, q, qty)
                return "break"
        self.add_product(idx, qty)
        self.reset_entry()
        return "break"

    def add_product(self, idx, qty, refresh=True):
        p = self.cat.products[idx]
        self.lines.append(core.Line(p, qty))     # aynı ürün tekrar eklenirse de ayrı kalem olur
        if refresh:
            self.refresh(select=len(self.lines) - 1)
        pr = self.cat.price(p, self.source_var.get())
        self.status_var.set("Eklendi: [%s] %s %s  —  %s x %s" % (
            p.sheet, self.cat.text(p, "kod"), self.cat.text(p, "ad"), core.fmt_qty(qty),
            core.fmt_money(pr, " " + core.sym(self.cat.currency(p))) if pr is not None else "FİYAT YOK"))

    def add_all(self):
        if not self.require_catalog():
            return
        idxs = self.cat.products_in_enabled()
        names = ", ".join(n for n in self.cat.order if n in self.cat.enabled)
        if not messagebox.askyesno(APP_TITLE, "%s markalarındaki %d ürünün tamamı listeye eklensin mi?\n\n"
                                              "(Bayiye tam fiyat listesi göndermek için kullanışlıdır; "
                                              "sağdan 'Adet' ve 'Tutar' işaretlerini kaldırabilirsiniz.)"
                                   % (names, len(idxs))):
            return
        present = {id(l.prod) for l in self.lines}
        for i in idxs:
            if id(self.cat.products[i]) not in present:
                self.lines.append(core.Line(self.cat.products[i], 1))
        self.refresh()
        self.status_var.set("%d ürün listede." % len(self.lines))

    def open_search(self):
        if not self.require_catalog():
            return
        qty = core.parse_qty(self.qty_var.get()) or 1
        SearchDialog(self, self.code_var.get().strip(), qty)

    def open_bulk(self):
        if not self.require_catalog():
            return
        BulkDialog(self)

    # ------------------------------------------------------------ tablo
    def refresh(self, select=None):
        if not hasattr(self, "tree"):
            return
        keep = self.selected_indices() if select is None else [select]
        self.tree.delete(*self.tree.get_children())
        if self.cat is None:
            self.total_label.configure(text="")
            return
        src, disc, money = self.source_var.get(), self.discount(), self.money()
        missing = 0
        for i, l in enumerate(self.lines):
            u = core.unit_price(self.cat, l, src, disc, money)
            t = core.line_total(self.cat, l, src, disc, money)
            cur = core.line_currency(self.cat, l, money)
            tags = ()
            if u is None:
                tags = ("missing",)
                missing += 1
                has_price = l.manual_price is not None or self.cat.price(l.prod, src) is not None
                fiyat = ("KUR YOK (%s)" % core.sym(self.cat.currency(l.prod))) if has_price else "FİYAT YOK"
            else:
                fiyat = core.fmt_money(u, " " + core.sym(cur)) + (" *" if l.manual_price is not None else "")
                if l.manual_price is not None:
                    tags = ("manual",)
            self.tree.insert("", "end", iid=str(i), tags=tags, values=(
                i + 1, l.prod.sheet, core.line_text(self.cat, l, "kod"), self.cat.text(l.prod, "ubb"),
                self.cat.text(l.prod, "ad"), core.fmt_qty(l.qty), fiyat,
                core.fmt_money(t, " " + core.sym(cur)) if t is not None else "-"))
        keep = [str(i) for i in keep if 0 <= i < len(self.lines)]
        if keep:
            self.tree.selection_set(keep)
            self.tree.see(keep[-1])

        tots = core.totals(self.cat, self.lines, src, disc, self.kdv_rate(), money)
        parts = []
        for t in tots:
            if self.kdv_rate():
                parts.append("Genel Toplam: %s %s (KDV dahil)" % (core.fmt_money(t["genel"]), core.sym(t["cur"])))
            else:
                parts.append("Toplam: %s %s" % (core.fmt_money(t["ara"]), core.sym(t["cur"])))
        txt = "%d kalem   |   " % len(self.lines) + "   +   ".join(parts)
        if missing:
            txt = "⚠ %d üründe fiyat/kur yok   |   " % missing + txt
        self.total_label.configure(text=txt, foreground="#b00000" if missing else "")

    def on_double(self, e):
        if self.tree.identify_region(e.x, e.y) != "cell":
            return
        item = self.tree.identify_row(e.y)
        if not item:
            return
        col = self.tree.identify_column(e.x)          # görünen sütun sırası
        shown = list(self.tree["displaycolumns"])
        if shown in (["#all"], ("#all",)):
            shown = list(self.tree["columns"])
        name = shown[int(col[1:]) - 1]
        self.tree.selection_set(item)
        if name in ("fiyat", "tutar"):
            self.edit_price()
        elif name in ("kod", "ubb", "ad", "marka"):
            self.change_code()
        else:
            self.edit_qty()

    def on_right_click(self, e):
        item = self.tree.identify_row(e.y)
        if item:
            if item not in self.tree.selection():
                self.tree.selection_set(item)
            self.menu.tk_popup(e.x_root, e.y_root)

    def _selection_or_warn(self):
        sel = self.selected_indices()
        if not sel:
            messagebox.showinfo(APP_TITLE, "Önce listeden bir satır seçin.")
            return None
        return sel

    def change_code(self):
        """Seçili kalemin ürün kodunu değiştirir (Excel'de varsa ürünü değiştirir, yoksa sadece kod yazısını)."""
        sel = self._selection_or_warn()
        if not sel:
            return
        i = sel[0]
        l = self.lines[i]
        cur = core.line_text(self.cat, l, "kod")
        s = simpledialog.askstring(
            "Ürün kodunu değiştir",
            "%s. kalem: %s\n\nYeni ürün kodu veya UBB:\n"
            "(Excel'de varsa kalem o ürüne dönüşür; adet aynı kalır.)" % (i + 1, self.cat.text(l.prod, "ad")),
            initialvalue=cur, parent=self.root)
        if s is None:
            return
        q = s.strip()
        if not q:
            if l.kod_override:
                l.kod_override = None
                self.refresh(select=i)
                self.status_var.set("%d. kalemin kodu Excel'deki haline döndü." % (i + 1))
            return
        if q == cur:
            return
        found = self.cat.find_all(q)
        if not found:
            idx = self.cat.find_any_sheet(q, q, l.prod.sheet)     # seçili olmayan markalarda da ara
            found = [idx] if idx is not None else []
        if len(found) == 1:
            self.replace_product(i, found[0])
        elif len(found) > 1:
            SearchDialog(self, q, l.qty, replace_index=i)
        elif messagebox.askyesno(
                APP_TITLE, "'%s' Excel'de bulunamadı.\n\nÜrün aynı kalsın, sadece bu kalemin belgede görünen "
                           "kodu '%s' olarak değiştirilsin mi?\n(Ürün adı, UBB ve fiyat değişmez.)" % (q, q)):
            l.kod_override = q
            self.refresh(select=i)
            self.status_var.set("%d. kalemin kodu '%s' olarak değiştirildi (ürün ve fiyat aynı)." % (i + 1, q))

    def replace_product(self, i, idx):
        """i. kalemin ürününü katalogdaki idx ürünüyle değiştirir; adet korunur."""
        if not (0 <= i < len(self.lines)):
            return
        l = self.lines[i]
        old = core.line_text(self.cat, l, "kod")
        l.prod = self.cat.products[idx]
        l.kod_override = None
        note = ""
        if l.manual_price is not None:
            l.manual_price, l.manual_cur = None, None
            note = "  (elle girilen fiyat kaldırıldı, yeni ürünün fiyatı kullanılıyor)"
        self.refresh(select=i)
        self.status_var.set("%d. kalem: %s -> [%s] %s %s%s" % (
            i + 1, old, l.prod.sheet, self.cat.text(l.prod, "kod"), self.cat.text(l.prod, "ad"), note))

    def edit_qty(self):
        sel = self._selection_or_warn()
        if not sel:
            return
        l = self.lines[sel[0]]
        name = self.cat.text(l.prod, "ad") or self.cat.text(l.prod, "kod")
        if len(sel) > 1:
            name = "%d satır seçili" % len(sel)
        s = simpledialog.askstring("Adet", "%s\n\nYeni adet:" % name,
                                   initialvalue=core.fmt_qty(l.qty), parent=self.root)
        if s is None:
            return
        q = core.parse_qty(s)
        if not q:
            messagebox.showwarning(APP_TITLE, QTY_WARN)
            return
        for i in sel:
            self.lines[i].qty = q
        self.refresh()

    def bump(self, d):
        """Seçili satırların adedini 1 artır / azalt (en az 1)."""
        sel = self.selected_indices()
        if not sel:
            return "break"
        for i in sel:
            self.lines[i].qty = max(1, int(self.lines[i].qty) + d)
        self.refresh()
        return "break"

    def edit_price(self):
        sel = self._selection_or_warn()
        if not sel:
            return
        l = self.lines[sel[0]]
        money = self.money()
        cur = core.unit_price(self.cat, l, self.source_var.get(), self.discount(), money)
        pcur = core.line_currency(self.cat, l, money)
        name = self.cat.text(l.prod, "ad") or self.cat.text(l.prod, "kod")
        s = simpledialog.askstring(
            "Birim fiyat", "%s\n\nBu ürün için birim fiyatı %s olarak elle girin.\n"
                           "(Boş bırakıp Tamam derseniz Excel'deki fiyat kullanılır.)" % (name, core.sym(pcur)),
            initialvalue=core.fmt_money(cur) if cur is not None else "", parent=self.root)
        if s is None:
            return
        if not s.strip():
            for i in sel:
                self.lines[i].manual_price = None
        else:
            p = core.parse_number(s)
            if p is None or p < 0:
                messagebox.showwarning(APP_TITLE, "Geçerli bir fiyat girin. Örnek: 1.250,50")
                return
            for i in sel:
                self.lines[i].manual_price = p
                self.lines[i].manual_cur = core.line_currency(self.cat, self.lines[i], money)
        self.refresh()

    def clear_manual(self):
        for i in self.selected_indices():
            self.lines[i].manual_price = None
        self.refresh()

    def move(self, d):
        sel = self.selected_indices()
        if not sel:
            return
        if (d < 0 and sel[0] == 0) or (d > 0 and sel[-1] == len(self.lines) - 1):
            return
        order = sel if d < 0 else list(reversed(sel))
        for i in order:
            self.lines[i], self.lines[i + d] = self.lines[i + d], self.lines[i]
        self.refresh()
        self.tree.selection_set([str(i + d) for i in sel])

    def delete_selected(self):
        sel = self.selected_indices()
        if not sel:
            return
        for i in reversed(sel):
            del self.lines[i]
        self.refresh(select=min(sel[0], len(self.lines) - 1) if self.lines else None)

    def clear_list(self):
        if self.lines and messagebox.askyesno(APP_TITLE, "Listedeki tüm ürünler silinsin mi?"):
            self.lines = []
            self.refresh()

    # ------------------------------------------------------------ çıktı
    def make_doc(self):
        money = self.money()
        notlar = self.not_var.get().strip()
        kn = self.kur_note(money) if self.kur_note_var.get() else ""
        if kn:
            notlar = (notlar + ";" if notlar else "") + kn
        return core.DocInfo(
            firma=self.firma_var.get().strip(),
            baslik=self.baslik_var.get().strip() or "FİYAT TEKLİFİ",
            musteri=self.musteri_var.get().strip(),
            notlar=notlar,
            tarih=date.today().strftime("%d.%m.%Y"),
            show_totals=self.show_totals.get(),
            kdv_rate=self.kdv_rate(),
            money=money,
        )

    def check_ready(self):
        if not self.require_catalog():
            return None
        if not self.lines:
            messagebox.showinfo(APP_TITLE, "Liste boş. Önce ürün ekleyin.")
            return None
        cols = self.selected_columns()
        if not cols:
            messagebox.showwarning(APP_TITLE, "Sağdaki 'Belgede gösterilecek bilgiler' bölümünden en az bir bilgi seçin.")
            return None
        src, disc, money = self.source_var.get(), self.discount(), self.money()
        if money.to_tl:
            need = [c for c in sorted(core.used_foreign(self.cat, self.lines)) if c not in money.rates]
            if need:
                messagebox.showwarning(APP_TITLE, "TL'ye çevirmek için %s kurunu girin veya "
                                                  "'TCMB'den güncel kuru al' düğmesine basın." % ", ".join(core.sym(c) for c in need))
                return None
        missing = [self.cat.text(l.prod, "kod") or self.cat.text(l.prod, "ubb")
                   for l in self.lines if core.unit_price(self.cat, l, src, disc, money) is None]
        if missing:
            if not messagebox.askyesno(
                    APP_TITLE, "%d üründe '%s' fiyatı yok (belgede '-' görünecek):\n\n%s\n\nYine de devam edilsin mi?"
                               % (len(missing), core.PRICE_LABELS[src], "\n".join(missing[:20]))):
                return None
        return cols

    def default_name(self, ext):
        parts = [self.musteri_var.get().strip() or self.baslik_var.get().strip() or "Fiyat Listesi",
                 core.PRICE_LABELS.get(self.source_var.get(), "") + (" TL" if self.to_tl_var.get() else ""),
                 date.today().strftime("%d.%m.%Y")]
        return safe_filename(" - ".join(p for p in parts if p)) + "." + ext

    def export(self, kind):
        cols = self.check_ready()
        if not cols:
            return
        template = self.template_var.get()
        if kind == "docx" and not (template and os.path.exists(template)):
            messagebox.showinfo(APP_TITLE, "Word teklifi için önce antetli şablonu seçin (sağda 'Şablonu değiştir...').")
            self.choose_template()
            template = self.template_var.get()
            if not template:
                return
        ext = kind
        types = {"xlsx": [("Excel dosyası", "*.xlsx")], "pdf": [("PDF dosyası", "*.pdf")],
                 "docx": [("Word belgesi", "*.docx")]}[kind]
        init_dir = self.cfg.get("export_dir") or os.path.join(os.path.expanduser("~"), "Desktop")
        path = filedialog.asksaveasfilename(
            title="Kaydet", initialdir=init_dir, initialfile=self.default_name(ext),
            defaultextension="." + ext, filetypes=types)
        if not path:
            return
        args = (self.cat, self.lines, self.source_var.get(), self.discount(), cols, self.make_doc())
        self.root.config(cursor="watch")
        if kind == "pdf" and template:
            self.status_var.set("PDF hazırlanıyor (Word ile dönüştürülüyor, birkaç saniye sürebilir)...")
        self.root.update_idletasks()
        try:
            if kind == "xlsx":
                core.export_xlsx(path, *args)
            elif kind == "docx":
                core.export_docx(path, template, *args)
            elif template and os.path.exists(template):
                ok, msg, kept = core.export_docx_pdf(path, template, *args)
                if not ok:
                    self.status_var.set("PDF'e çevrilemedi; Word dosyası kaydedildi.")
                    if messagebox.askyesno(
                            APP_TITLE, "Antetli PDF oluşturulamadı:\n%s\n\nTeklif Word dosyası olarak kaydedildi:\n%s\n"
                                       "(Word'de açıp Dosya > Farklı Kaydet > PDF ile çevirebilirsiniz.)\n\n"
                                       "Word dosyası açılsın mı?" % (msg, kept)):
                        open_file(kept)
                    return
            else:
                core.export_pdf(path, *args)
        except PermissionError:
            messagebox.showerror(APP_TITLE, "Dosya kaydedilemedi. Aynı isimli dosya açık olabilir; "
                                            "kapatıp tekrar deneyin.\n\n" + path)
            return
        except ImportError as e:
            messagebox.showerror(APP_TITLE, "Gerekli eklenti eksik: %s\n\nBaslat.bat dosyasını tekrar çalıştırın." % e)
            return
        except Exception as e:
            messagebox.showerror(APP_TITLE, "Kaydedilirken hata oluştu:\n%s" % e)
            return
        finally:
            self.root.config(cursor="")
        self.cfg["export_dir"] = os.path.dirname(path)
        self.save_config()
        self.status_var.set("Kaydedildi: " + path)
        if messagebox.askyesno(APP_TITLE, "Kaydedildi:\n%s\n\nDosya açılsın mı?" % path):
            open_file(path)

    def copy_clipboard(self):
        cols = self.check_ready()
        if not cols:
            return
        txt = core.table_as_tsv(self.cat, self.lines, self.source_var.get(), self.discount(), cols, self.make_doc())
        self.root.clipboard_clear()
        self.root.clipboard_append(txt)
        self.status_var.set("Tablo panoya kopyalandı. Excel veya Word'e yapıştırabilirsiniz (Ctrl+V).")

    # ------------------------------------------------------------ liste kaydet/aç
    def save_list(self):
        if not self.lines:
            messagebox.showinfo(APP_TITLE, "Kaydedilecek ürün yok.")
            return
        init_dir = self.cfg.get("export_dir") or os.path.expanduser("~")
        path = filedialog.asksaveasfilename(
            title="Listeyi kaydet", initialdir=init_dir, initialfile=self.default_name("liste"),
            defaultextension=".liste", filetypes=[("Fiyat listesi", "*.liste")])
        if not path:
            return
        data = {
            "musteri": self.musteri_var.get(), "baslik": self.baslik_var.get(),
            "notlar": self.not_var.get(), "source": self.source_var.get(),
            "discount": self.discount_var.get(),
            "lines": [{"marka": l.prod.sheet, "kod": self.cat.text(l.prod, "kod"),
                       "ubb": self.cat.text(l.prod, "ubb"), "ad": self.cat.text(l.prod, "ad"),
                       "qty": l.qty, "manual": l.manual_price, "manual_cur": l.manual_cur,
                       "kod_override": l.kod_override}
                      for l in self.lines],
        }
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
        except Exception as e:
            messagebox.showerror(APP_TITLE, "Kaydedilemedi:\n%s" % e)
            return
        self.status_var.set("Liste kaydedildi: " + path)

    def load_list(self):
        if not self.require_catalog():
            return
        init_dir = self.cfg.get("export_dir") or os.path.expanduser("~")
        path = filedialog.askopenfilename(title="Liste aç", initialdir=init_dir,
                                          filetypes=[("Fiyat listesi", "*.liste"), ("Tüm dosyalar", "*.*")])
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception as e:
            messagebox.showerror(APP_TITLE, "Liste açılamadı:\n%s" % e)
            return
        if self.lines and not messagebox.askyesno(APP_TITLE, "Mevcut liste silinip bu liste açılsın mı?"):
            return
        self.lines, lost = [], []
        for d in data.get("lines", []):
            idx = self.cat.find_any_sheet(d.get("kod"), d.get("ubb"), d.get("marka"))
            if idx is None:
                lost.append("%s %s" % (d.get("kod") or d.get("ubb"), d.get("ad", "")))
                continue
            self.lines.append(core.Line(self.cat.products[idx], core.parse_qty(d.get("qty")) or 1, d.get("manual"),
                                        d.get("manual_cur"), d.get("kod_override")))
        self.musteri_var.set(data.get("musteri", ""))
        self.baslik_var.set(data.get("baslik", self.baslik_var.get()))
        self.not_var.set(data.get("notlar", self.not_var.get()))
        self.discount_var.set(data.get("discount", "0"))
        if data.get("source") in self.cat.available_sources():
            self.source_var.set(data["source"])
        self.refresh()
        if lost:
            messagebox.showwarning(APP_TITLE, "Şu ürünler Excel'de bulunamadı:\n\n" + "\n".join(lost))
        self.status_var.set("Liste açıldı: %s  (%d ürün)" % (os.path.basename(path), len(self.lines)))

    # ------------------------------------------------------------ ayarlar
    def save_config(self):
        c = self.cfg
        if self.cat and self.col_vars:
            c["columns"] = [k for k, _ in core.all_columns(self.cat)
                            if self.col_vars.get(k) is not None and self.col_vars[k].get()]
        if self.cat:
            c["enabled_sheets"] = sorted(self.cat.enabled)
        c["template_custom"] = self.cfg.get("template_custom")
        c["to_tl"] = self.to_tl_var.get()
        c["rate_type"] = self.rate_type_key()
        c["rates"] = {k: v for k, v in self.money().rates.items() if k != "TL"}
        c["kur_note"] = self.kur_note_var.get()
        c["source"] = self.source_var.get()
        c["kdv_on"] = self.kdv_on.get()
        c["kdv_rate"] = self.kdv_rate_var.get()
        c["show_totals"] = self.show_totals.get()
        c["firma"] = self.firma_var.get()
        c["baslik"] = self.baslik_var.get()
        c["notlar"] = self.not_var.get()
        try:
            c["geometry"] = self.root.geometry()
        except Exception:
            pass
        core.save_config(c)

    def on_close(self):
        if self.lines and not messagebox.askyesno(
                APP_TITLE, "Programdan çıkılsın mı?\n(Listeyi saklamak istiyorsanız önce 'Liste kaydet' deyin.)"):
            return
        self.save_config()
        self.root.destroy()


def main():
    try:
        if sys.platform.startswith("win"):
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
