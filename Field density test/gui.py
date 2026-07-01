"""
Field Density Test - GUI Application
Premium dark-themed desktop application with CustomTkinter.
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
import os
import sys
import tempfile
from datetime import datetime

import re
from calculator import ProctorReference, TestPoint, calculate_all
from chart_generator import create_compaction_chart, create_density_comparison_chart
from excel_handler import (
    create_template, import_from_excel, export_to_excel,
    get_sheet_names, import_professional_summary
)
from pdf_report import generate_pdf

# ════════════════════════ Color Palette (Premium Dark) ══════════════════
C = {
    "bg":           "#0c1222", # Deep navy
    "bg_card":      "#162032", # Card surface
    "bg_card2":     "#1e2d45", # Elevated card
    "bg_input":     "#0c1222",
    "bg_header":    "#060d1a", # Deepest header
    "bg_toolbar":   "#162032",
    "accent":       "#3b82f6", # Blue 500
    "accent2":      "#60a5fa", # Blue 400
    "accent_glow":  "#1d4ed8", # Blue 700 (hover glow)
    "green":        "#34d399", # Emerald 400
    "green_dim":    "#064e3b",
    "red":          "#f87171", # Red 400
    "red_dim":      "#7f1d1d",
    "orange":       "#fbbf24", # Amber 400
    "blue":         "#60a5fa",
    "purple":       "#a78bfa", # Violet 400
    "teal":         "#2dd4bf", # Teal 400
    "text":         "#f1f5f9", # Slate 100
    "text_header":  "#ffffff",
    "text2":        "#94a3b8", # Slate 400
    "text3":        "#64748b", # Slate 500
    "border":       "#1e2d45", # Softer border
    "border2":      "#2a3f5f", # Hover border
    "row_even":     "#162032",
    "row_odd":      "#1a2740",
    "selected":     "#1e3a5f",
    "btn_primary":  "#3b82f6",
    "btn_hover":    "#2563eb",
    "btn_success":  "#059669",
    "btn_danger":   "#dc2626",
    "btn_neutral":  "#1e2d45",
    "pass_bg":      "#052e16",
    "fail_bg":      "#450a0a",
}

def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


class FieldDensityApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Field Density Test — γd Lapangan vs MDD Lab")
        self.root.configure(fg_color=C["bg"])

        self.proctor = ProctorReference(1.65, 15.0, 95.0)
        self.test_points = []
        self.results = []
        self.summary = {}
        self.grouped_results = {}
        self.project_info = {
            "nama_proyek": "", "lokasi": "", "kontraktor": "",
            "tanggal": "", "sumber_borrow": ""
        }

        self._load_icon()
        self._setup_styles()
        self._build_ui()
        self._add_sample_data()

    def _load_icon(self):
        icon_path = resource_path("icon.ico")
        try:
            if os.path.exists(icon_path):
                self.root.iconbitmap(icon_path)
        except Exception:
            pass

    # ──────────────────── STYLES ──────────────────────────────────────
    def _setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use('clam')

        # Treeview — modern dark grid
        self.style.configure("Custom.Treeview", background=C["bg_card"],
            foreground=C["text"], fieldbackground=C["bg_card"], borderwidth=0,
            font=("Segoe UI", 10), rowheight=34)
        self.style.configure("Custom.Treeview.Heading",
            background=C["bg_card2"], foreground=C["text2"],
            font=("Segoe UI Semibold", 9), borderwidth=0, relief="flat",
            padding=(0, 6))
        self.style.map("Custom.Treeview",
            background=[("selected", C["selected"])],
            foreground=[("selected", C["accent2"])])
        self.style.map("Custom.Treeview.Heading",
            background=[("active", C["border2"])])

        self.style.configure("Custom.Vertical.TScrollbar",
            background=C["bg_card2"], troughcolor=C["bg"], borderwidth=0,
            arrowcolor=C["accent"])

    # ──────────────────── BUILD UI ────────────────────────────────────
    def _build_ui(self):
        # ── Header Bar ───────────────────────────────────────────────
        header = ctk.CTkFrame(self.root, fg_color=C["bg_header"], height=78, corner_radius=0)
        header.pack(fill="x")
        header.pack_propagate(False)

        # Accent line under header
        ctk.CTkFrame(self.root, fg_color=C["accent"], height=2, corner_radius=0).pack(fill="x")

        brand = ctk.CTkFrame(header, fg_color="transparent")
        brand.pack(side="left", padx=28, pady=12)
        ctk.CTkLabel(brand, text="◆", text_color=C["accent"], font=("Segoe UI", 28, "bold")).pack(side="left", padx=(0, 12))
        
        tb = ctk.CTkFrame(brand, fg_color="transparent")
        tb.pack(side="left")
        ctk.CTkLabel(tb, text="FIELD DENSITY TEST", text_color=C["text_header"], font=("Segoe UI", 17, "bold"), anchor="w").pack(fill="x")
        ctk.CTkLabel(tb, text="Sand Cone Method · SNI 2828:2011", text_color=C["text3"], font=("Segoe UI", 10), anchor="w").pack(fill="x")

        actions = ctk.CTkFrame(header, fg_color="transparent")
        actions.pack(side="right", padx=24, pady=18)
        
        self._hbtn(actions, "📋 Template", self._create_template, C["btn_neutral"], text_color=C["text2"], hover_color=C["border2"]).pack(side="left", padx=3)
        self._hbtn(actions, "📥 Import", self._import_excel, "transparent", border_color=C["border2"], text_color=C["text"], border_width=1, hover_color=C["btn_neutral"]).pack(side="left", padx=3)
        self._hbtn(actions, "📊 Summary", self._analisa_summary, "transparent", border_color=C["border2"], text_color=C["text"], border_width=1, hover_color=C["btn_neutral"]).pack(side="left", padx=3)
        ctk.CTkFrame(actions, fg_color=C["border"], width=1, height=24).pack(side="left", padx=8)
        self._hbtn(actions, "📤 Export Excel", self._export_excel, "transparent", border_color=C["accent"], text_color=C["accent2"], border_width=1, hover_color=C["accent_glow"]).pack(side="left", padx=3)
        self._hbtn(actions, "🖨 PDF", self._export_pdf, C["btn_success"], hover_color="#047857", text_color="#d1fae5").pack(side="left", padx=3)

        # ── Tab View ─────────────────────────────────────────────────
        self.notebook = ctk.CTkTabview(self.root, 
                                      segmented_button_selected_color=C["accent"], 
                                      segmented_button_selected_hover_color=C["accent2"],
                                      segmented_button_unselected_color=C["bg_card2"],
                                      segmented_button_unselected_hover_color=C["border2"],
                                      text_color=C["text"], fg_color=C["bg_card"],
                                      border_width=0, corner_radius=10)
        self.notebook.pack(fill="both", expand=True, padx=16, pady=(8, 6))
        
        self.tab_project = self.notebook.add("🏗  Proyek & Proctor")
        self.tab_data = self.notebook.add("📋  Data Pengujian")
        self.tab_results = self.notebook.add("📈  Hasil & Grafik")

        self._build_tab1()
        self._build_tab2()
        self._build_tab3()

        # ── Status Bar ───────────────────────────────────────────────
        self.status_var = tk.StringVar(value="● Siap  —  Masukkan data γd lapangan atau import dari Excel")
        sbar = ctk.CTkFrame(self.root, fg_color=C["bg_header"], height=28, corner_radius=0)
        sbar.pack(fill="x", side="bottom")
        sbar.pack_propagate(False)
        ctk.CTkLabel(sbar, textvariable=self.status_var, text_color=C["text3"], font=("Segoe UI", 10), anchor="w").pack(side="left", fill="both", padx=20)

    # ──────────────────── TAB 1: PROJECT & PROCTOR ────────────────────
    def _build_tab1(self):
        scroll = ctk.CTkScrollableFrame(self.tab_project, fg_color="transparent")
        scroll.pack(fill="both", expand=True)

        # Project Information
        proj_card = self._card(scroll, "🏢  INFORMASI PROYEK")
        proj_card.pack(fill="x", pady=(8, 12), padx=4)
        
        pf = ctk.CTkFrame(proj_card, fg_color="transparent")
        pf.pack(fill="x", padx=20, pady=(10, 16))
        
        pl = ctk.CTkFrame(pf, fg_color="transparent")
        pl.pack(side="left", fill="x", expand=True, padx=(0, 24))
        pr = ctk.CTkFrame(pf, fg_color="transparent")
        pr.pack(side="right", fill="x", expand=True)

        self.proj_entries = {}
        self.proj_entries["nama_proyek"] = self._field(pl, "Nama Proyek")
        self.proj_entries["lokasi"] = self._field(pl, "Lokasi")
        self.proj_entries["sumber_borrow"] = self._field(pl, "Sumber Borrow")

        self.proj_entries["kontraktor"] = self._field(pr, "Kontraktor")
        self.proj_entries["tanggal"] = self._field(pr, "Tgl Cetak Laporan", default=datetime.now().strftime("%d-%b-%Y"))

        # Proctor Data
        proc_card = self._card(scroll, "🔬  DATA PROCTOR (REFERENSI)")
        proc_card.pack(fill="x", padx=4)
        
        pcf = ctk.CTkFrame(proc_card, fg_color="transparent")
        pcf.pack(fill="x", padx=20, pady=(10, 16))

        pcl = ctk.CTkFrame(pcf, fg_color="transparent")
        pcl.pack(side="left", fill="x", expand=True, padx=(0, 24))
        pcr = ctk.CTkFrame(pcf, fg_color="transparent")
        pcr.pack(side="right", fill="x", expand=True)

        self.proc_entries = {}
        self.proc_entries["max_dry_density"] = self._field(pcl, "MDD Lab", "gr/cm³", "1.650")
        self.proc_entries["omc"] = self._field(pcl, "OMC", "%", "15.0")
        self.proc_entries["specification"] = self._field(pcr, "Spesifikasi Min.", "%", "95.0")

        # Formula info box
        info_box = ctk.CTkFrame(pcr, fg_color=C["bg"], corner_radius=8, border_width=1, border_color=C["border"])
        info_box.pack(fill="x", pady=(12, 0))
        ctk.CTkLabel(info_box, text="ⓘ  DoC = (γd Lapangan / MDD Lab) × 100%",
                     text_color=C["accent2"], font=("Segoe UI", 10), anchor="w").pack(fill="x", padx=12, pady=(8, 2))
        ctk.CTkLabel(info_box, text="PASS jika DoC ≥ Spesifikasi Minimum",
                     text_color=C["text3"], font=("Segoe UI", 10), anchor="w").pack(fill="x", padx=12, pady=(0, 8))

        # Sync button
        sync_btn = ctk.CTkButton(pcl, text="↻  Sync MDD Lab ke Semua Baris", 
                                 command=self._sync_proctor_to_rows,
                                 fg_color="transparent", border_color=C["accent"], border_width=1,
                                 text_color=C["accent2"], hover_color=C["accent_glow"], 
                                 font=("Segoe UI", 11, "bold"), height=32, corner_radius=8)
        sync_btn.pack(pady=(12, 0), anchor="w")

    # ──────────────────── TAB 2: DATA INPUT ──────────────────────────
    def _build_tab2(self):
        toolbar = ctk.CTkFrame(self.tab_data, fg_color="transparent")
        toolbar.pack(fill="x", pady=(8, 8))

        left = ctk.CTkFrame(toolbar, fg_color="transparent")
        left.pack(side="left")
        self._tbtn(left, "＋ Tambah", self._add_row, "transparent", border_color=C["accent"], border_width=1).pack(side="left", padx=3)
        self._tbtn(left, "＋ 5 Baris", lambda: self._add_rows(5), "transparent", border_color=C["accent"], border_width=1).pack(side="left", padx=3)
        ctk.CTkFrame(left, fg_color=C["border"], width=1, height=22).pack(side="left", padx=8)
        self._tbtn(left, "✕ Hapus", self._delete_row, "transparent", border_color="#991b1b", text_color=C["red"], border_width=1).pack(side="left", padx=3)
        self._tbtn(left, "✕ Semua", self._clear_all, "transparent", border_color="#991b1b", text_color=C["red"], border_width=1).pack(side="left", padx=3)

        calc_btn = ctk.CTkButton(toolbar, text="▶  HITUNG SEMUA", command=self._calculate,
                                 fg_color="#065f46", text_color="#6ee7b7", hover_color="#059669",
                                 font=("Segoe UI", 13, "bold"), corner_radius=8, height=36, width=160)
        calc_btn.pack(side="right")

        # Treeview container
        tc = ctk.CTkFrame(self.tab_data, fg_color=C["bg_card"], corner_radius=10, border_width=1, border_color=C["border"])
        tc.pack(fill="both", expand=True)

        columns = ("no", "date", "layer", "patok", "station", "gd_max", "elevasi", "gd_field")
        self.data_tree = ttk.Treeview(tc, columns=columns, show="headings",
                                      style="Custom.Treeview", height=18)

        headings = {
            "no":       ("No",                50),
            "date":     ("Tanggal",          110),
            "layer":    ("Layer",            100),
            "patok":    ("Patok",            110),
            "station":  ("Station / Lokasi", 180),
            "gd_max":   ("MDD Lab",          120),
            "elevasi":  ("Elevasi",           90),
            "gd_field": ("γd Lapangan (gr/cm³)", 150),
        }
        for col, (text, width) in headings.items():
            self.data_tree.heading(col, text=text, anchor="center", 
                                   command=lambda c=col: self._sort_treeview(self.data_tree, c, False))
            self.data_tree.column(col, width=width, anchor="center", minwidth=50)

        sb = ctk.CTkScrollbar(tc, command=self.data_tree.yview, button_color=C["border2"], button_hover_color=C["accent"])
        self.data_tree.configure(yscrollcommand=sb.set)
        
        self.data_tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        sb.pack(side="right", fill="y", padx=4, pady=8)

        self.data_tree.bind("<Double-1>", self._on_dbl_click)
        self.data_tree.tag_configure("even", background=C["row_even"])
        self.data_tree.tag_configure("odd", background=C["row_odd"])

        ctk.CTkLabel(self.tab_data, text="💡  Double-click cell untuk edit  ·  Tentukan Layer untuk laporan terpisah",
                     text_color=C["text3"], font=("Segoe UI", 10)).pack(pady=(4, 2))

    # ──────────────────── TAB 3: RESULTS ─────────────────────────────
    def _build_tab3(self):
        # Toolbar filter
        rf_top = ctk.CTkFrame(self.tab_results, fg_color="transparent")
        rf_top.pack(fill="x", pady=(8, 8))
        
        ctk.CTkLabel(rf_top, text="Filter Layer", text_color=C["text2"], 
                     font=("Segoe UI", 11, "bold")).pack(side="left", padx=(0, 8))
                 
        self.layer_var = tk.StringVar(value="Keseluruhan")
        self.layer_combo = ctk.CTkComboBox(rf_top, variable=self.layer_var, state="readonly", 
                                           font=("Segoe UI", 11), width=220, height=30,
                                           values=["Keseluruhan"], command=self._on_layer_changed,
                                           border_color=C["border2"], button_color=C["accent"],
                                           fg_color=C["bg"], dropdown_fg_color=C["bg_card"])
        self.layer_combo.pack(side="left")

        # ── KPI Summary Cards ────────────────────────────────────────
        cf = ctk.CTkFrame(self.tab_results, fg_color="transparent")
        cf.pack(fill="x", pady=(0, 8))

        self.cards = {}
        for key, label, default, color, icon in [
            ("total", "TOTAL TITIK", "0",  C["accent"], "◆"),
            ("pass",  "PASS",        "0",  C["green"],  "✓"),
            ("fail",  "FAIL",        "0",  C["red"],    "✗"),
            ("rate",  "PASS RATE",   "0%", C["orange"], "◎"),
            ("avg_doc","AVG DoC",    "0%", C["blue"],   "◉"),
            ("avg_gd", "AVG MDD",     "0",  C["purple"], "◈"),
        ]:
            card = ctk.CTkFrame(cf, fg_color=C["bg_card"], corner_radius=10, border_width=1, border_color=C["border"])
            card.pack(side="left", fill="x", expand=True, padx=3)
            ctk.CTkFrame(card, fg_color=color, height=3, corner_radius=0).pack(fill="x")
            
            inner = ctk.CTkFrame(card, fg_color="transparent")
            inner.pack(fill="x", padx=14, pady=(10, 12))
            
            ctk.CTkLabel(inner, text=label, text_color=C["text3"], font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
            
            vr = ctk.CTkFrame(inner, fg_color="transparent")
            vr.pack(fill="x", pady=(2, 0))
            vl = ctk.CTkLabel(vr, text=default, text_color=color, font=("Segoe UI", 22, "bold"), anchor="w")
            vl.pack(side="left")
            self.cards[key] = vl
            ctk.CTkLabel(vr, text=icon, text_color=color, font=("Segoe UI", 16)).pack(side="right")

        # ── Results Table ────────────────────────────────────────────
        rf = ctk.CTkFrame(self.tab_results, fg_color=C["bg_card"], corner_radius=10, border_width=1, border_color=C["border"])
        rf.pack(fill="both", expand=True, pady=(0, 6))

        rcols = ("no", "date", "layer", "patok", "station", "elevasi", "gd_field", "gd_max", "doc", "status")
        self.result_tree = ttk.Treeview(rf, columns=rcols, show="headings",
                                        style="Custom.Treeview", height=8)
        for col, (text, w) in {
            "no":       ("No",              50),
            "date":     ("Tanggal",         100),
            "layer":    ("Layer",           100),
            "patok":    ("Patok",           110),
            "station":  ("Station",         160),
            "elevasi":  ("Elevasi",          90),
            "gd_field": ("γd Lapangan",     120),
            "gd_max":   ("MDD Lab",         110),
            "doc":      ("DoC (%)",          90),
            "status":   ("Status",           90),
        }.items():
            self.result_tree.heading(col, text=text, anchor="center",
                                     command=lambda c=col: self._sort_treeview(self.result_tree, c, False))
            self.result_tree.column(col, width=w, anchor="center", minwidth=50)

        rs = ctk.CTkScrollbar(rf, command=self.result_tree.yview, button_color=C["border2"], button_hover_color=C["accent"])
        self.result_tree.configure(yscrollcommand=rs.set)
        
        self.result_tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        rs.pack(side="right", fill="y", padx=4, pady=8)
        
        self.result_tree.tag_configure("pass", background=C["pass_bg"], foreground=C["green"])
        self.result_tree.tag_configure("fail", background=C["fail_bg"], foreground=C["red"])

        # ── Chart Area ───────────────────────────────────────────────
        chart_outer = ctk.CTkFrame(self.tab_results, fg_color=C["bg_card"], corner_radius=10, border_width=1, border_color=C["border"])
        chart_outer.pack(fill="both", expand=True)
        self.chart_label = tk.Label(chart_outer, text="◉  Grafik akan muncul setelah perhitungan",
                                    bg=C["bg_card"], fg=C["text3"], font=("Segoe UI", 11))
        self.chart_label.pack(fill="both", expand=True, pady=4)

    # ════════════════════ UI HELPERS ══════════════════════════════════
    def _card(self, parent, title):
        card = ctk.CTkFrame(parent, fg_color=C["bg_card"], corner_radius=10, border_width=1, border_color=C["border"])
        hdr = ctk.CTkFrame(card, fg_color="transparent")
        hdr.pack(fill="x", padx=18, pady=(14, 0))
        # Accent dot before title
        ctk.CTkLabel(hdr, text="●", text_color=C["accent"], font=("Segoe UI", 8)).pack(side="left", padx=(0, 8))
        ctk.CTkLabel(hdr, text=title, text_color=C["text"], font=("Segoe UI", 12, "bold"), anchor="w").pack(side="left")
        ctk.CTkFrame(card, fg_color=C["border"], height=1).pack(fill="x", pady=8, padx=18)
        return card

    def _field(self, parent, label, unit="", default=""):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", pady=6)
        ctk.CTkLabel(row, text=label, text_color=C["text2"], font=("Segoe UI", 11), anchor="w", width=140).pack(side="left")
        entry = ctk.CTkEntry(row, fg_color=C["bg_input"], text_color=C["text"],
                             font=("Segoe UI", 11), border_color=C["border2"],
                             corner_radius=8, height=34)
        entry.pack(side="left", fill="x", expand=True)
        if default:
            entry.insert(0, default)
        if unit:
            ctk.CTkLabel(row, text=unit, text_color=C["text3"], font=("Segoe UI", 10), width=55).pack(side="right")
        return entry

    def _hbtn(self, p, text, cmd, fg_color, hover_color=None, text_color=None, border_color=None, border_width=0):
        kwargs = {"fg_color": fg_color, "text_color": text_color or C["text"], "corner_radius": 8, "command": cmd, "font": ("Segoe UI", 11, "bold")}
        if hover_color: kwargs["hover_color"] = hover_color
        if border_color: kwargs["border_color"] = border_color
        if border_width: kwargs["border_width"] = border_width
        b = ctk.CTkButton(p, text=text, width=110, height=34, **kwargs)
        return b

    def _tbtn(self, p, text, cmd, fg_color, hover_color=None, text_color=None, border_color=None, border_width=0):
        kwargs = {"fg_color": fg_color, "text_color": text_color or C["text"], "corner_radius": 8, "command": cmd, "font": ("Segoe UI", 11)}
        if hover_color: kwargs["hover_color"] = hover_color
        if border_color: kwargs["border_color"] = border_color
        if border_width: kwargs["border_width"] = border_width
        b = ctk.CTkButton(p, text=text, width=90, height=30, **kwargs)
        return b

    def _recolor(self, tree):
        for i, item in enumerate(tree.get_children()):
            tree.item(item, tags=("even" if i % 2 == 0 else "odd",))

    def _sort_treeview(self, tree, col, reverse):
        """Numerical-aware sorting for Treeview columns."""
        l = [(tree.set(k, col), k) for k in tree.get_children('')]
        
        def convert_val(val):
            # Try converting to float for numerical sorting (e.g., "10", "95.5%")
            clean = str(val).replace('%', '').replace(',', '').strip()
            try:
                return float(clean)
            except ValueError:
                return str(val).lower()

        l.sort(key=lambda t: convert_val(t[0]), reverse=reverse)

        for index, (val, k) in enumerate(l):
            tree.move(k, '', index)

        # Toggle sort order for next click
        tree.heading(col, command=lambda: self._sort_treeview(tree, col, not reverse))
        self._recolor(tree)

    # ════════════════════ DATA OPS ════════════════════════════════════
    def _add_sample_data(self):
        tgl = datetime.now().strftime("%d-%b-%Y")
        gdm = f"{self.proctor.max_dry_density:.3f}"
        for row in [
            ("1", tgl, "Lapis 1", "H16-H17", "0+846", gdm, "+2.50", "1.580"),
            ("2", tgl, "Lapis 1", "H16-H17", "0+819", gdm, "+2.50", "1.620"),
            ("3", tgl, "Lapis 2", "H16-H17", "0+798", gdm, "+3.00", "1.550"),
            ("4", tgl, "Lapis 2", "H16-H17", "0+790", gdm, "+3.00", "1.600"),
            ("5", tgl, "Lapis 2", "H16-H17", "0+790", gdm, "+2.50", "1.480"),
        ]:
            self.data_tree.insert("", "end", values=row)
        self._recolor(self.data_tree)

    def _add_row(self):
        n = len(self.data_tree.get_children()) + 1
        gdm = f"{self.proctor.max_dry_density:.3f}"
        self.data_tree.insert("", "end", values=(str(n), "", "", "", "", gdm, "", "0.000"))
        self._recolor(self.data_tree)
        self.status_var.set(f"● Baris {n} ditambahkan")

    def _add_rows(self, c):
        for _ in range(c): self._add_row()

    def _delete_row(self):
        sel = self.data_tree.selection()
        if not sel:
            messagebox.showwarning("Peringatan", "Pilih baris yang ingin dihapus.")
            return
        for item in sel:
            self.data_tree.delete(item)
        for i, item in enumerate(self.data_tree.get_children(), 1):
            v = list(self.data_tree.item(item, "values"))
            v[0] = str(i)
            self.data_tree.item(item, values=v)
        self._recolor(self.data_tree)

    def _clear_all(self):
        if messagebox.askyesno("Konfirmasi", "Hapus semua data?"):
            for item in self.data_tree.get_children():
                self.data_tree.delete(item)

    def _on_dbl_click(self, event):
        item = self.data_tree.identify_row(event.y)
        column = self.data_tree.identify_column(event.x)
        if not item or not column: return
        ci = int(column.replace("#", "")) - 1
        if ci == 0: return

        x, y, w, h = self.data_tree.bbox(item, column)
        cv = self.data_tree.item(item, "values")[ci]
        
        # Adjust entry position slightly for ttk integration
        e = tk.Entry(self.data_tree, bg=C["bg_input"], fg=C["accent"],
                     font=("Cascadia Code", 10), insertbackground=C["accent"],
                     highlightthickness=2, highlightcolor=C["accent"],
                     highlightbackground=C["accent"], bd=0, justify="center")
        e.place(x=x, y=y, width=w, height=h)
        e.insert(0, cv)
        e.select_range(0, "end")
        e.focus_set()

        def save(ev=None):
            v = list(self.data_tree.item(item, "values"))
            v[ci] = e.get()
            self.data_tree.item(item, values=v)
            e.destroy()
        e.bind("<Return>", save)
        e.bind("<Escape>", lambda ev: e.destroy())
        e.bind("<FocusOut>", save)
        e.bind("<Tab>", save)

    def _sync_proctor_to_rows(self):
        """Copies the global Proctor MDD value to all rows in the data table."""
        try:
            val = self.proc_entries["max_dry_density"].get()
            if not val:
                messagebox.showwarning("Peringatan", "Isi nilai γd max terlebih dahulu.")
                return
            
            # Formatting to 3 decimal places
            float_val = float(val)
            formatted_val = f"{float_val:.3f}"
            
            count = 0
            for item in self.data_tree.get_children():
                v = list(self.data_tree.item(item, "values"))
                v[5] = formatted_val # Index 5 is gd_max column
                self.data_tree.item(item, values=v)
                count += 1
            
            self.status_var.set(f"✔  γd max {formatted_val} diterapkan ke {count} baris.")
        except ValueError:
            messagebox.showerror("Error", "Nilai γd max tidak valid.")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal sinkronisasi: {e}")

    # ════════════════════ CALCULATIONS ════════════════════════════════
    def _read_proctor(self):
        try:
            self.proctor.max_dry_density = float(self.proc_entries["max_dry_density"].get() or 0)
            self.proctor.omc = float(self.proc_entries["omc"].get() or 0)
            self.proctor.specification = float(self.proc_entries["specification"].get() or 95)
        except ValueError:
            messagebox.showerror("Error", "Data Proctor tidak valid!")
            return False
        return True

    def _read_project(self):
        for k, e in self.proj_entries.items():
            self.project_info[k] = e.get()

    def _read_data(self):
        self.test_points = []
        for item in self.data_tree.get_children():
            v = self.data_tree.item(item, "values")
            pt = TestPoint()
            pt.date = str(v[1]).strip()
            pt.layer = str(v[2]).strip()
            pt.patok = str(v[3]).strip()
            pt.station = str(v[4]).strip()
            try:
                pt.max_dry_density_ref = float(v[5] or 0)
            except:
                pt.max_dry_density_ref = None
                
            pt.elevation = str(v[6]).strip()
            try:
                pt.dry_density_field = float(v[7] or 0)
            except ValueError:
                messagebox.showerror("Error", f"γd tidak valid pada baris {v[0]}!")
                return False
            self.test_points.append(pt)
        return True


    def _group_results(self, results):
        self.grouped_results = {}
        
        def natural_key(text):
            return [int(c) if c.isdigit() else c.lower() for c in re.split(r'(\d+)', str(text))]

        # Get unique layers and sort them naturally (1, 2, 10 instead of 1, 10, 2)
        layers = sorted(list(set(r.layer for r in results)), key=natural_key)
        
        _, all_summary = calculate_all(results, self.proctor)
        self.grouped_results["Keseluruhan"] = {
            "results": list(results),
            "summary": all_summary
        }

        for l in layers:
            l_name = l if l else "Tanpa Layer"
            l_res = [r for r in results if r.layer == l]
            _, l_sum = calculate_all(l_res, self.proctor)
            self.grouped_results[l_name] = {
                "results": l_res,
                "summary": l_sum
            }

        opts = list(self.grouped_results.keys())
        self.layer_combo.configure(values=opts)
        self.layer_var.set("Keseluruhan")

    def _calculate(self):
        if not self._read_proctor(): return
        if not self._read_data(): return
        self._read_project()
        if not self.test_points:
            messagebox.showwarning("Peringatan", "Tidak ada data.")
            return

        self.results, self.summary = calculate_all(self.test_points, self.proctor)
        self._group_results(self.results)
        
        self._on_layer_changed()
        self.notebook.set("📈  Hasil & Grafik")

    def _on_layer_changed(self, event=None):
        if not self.grouped_results:
            return
            
        selected_layer = self.layer_var.get()
        if selected_layer not in self.grouped_results:
            selected_layer = "Keseluruhan"
            
        data = self.grouped_results[selected_layer]
        r_list = data["results"]
        s = data["summary"]

        for item in self.result_tree.get_children():
            self.result_tree.delete(item)
        for i, r in enumerate(r_list, 1):
            tag = "pass" if "PASS" in r.status else "fail"
            
            d_str = str(r.date)
            if " " in d_str:
                d_str = d_str.split(" ")[0]
                
            row_max = r.max_dry_density_ref if r.max_dry_density_ref is not None else self.proctor.max_dry_density
            
            self.result_tree.insert("", "end", values=(
                str(i), d_str, r.layer, r.patok, r.station, r.elevation,
                f"{r.dry_density_field:.3f}",
                f"{row_max:.3f}",
                f"{r.degree_of_compaction:.2f}", r.status
            ), tags=(tag,))

        self.cards["total"].configure(text=str(s["total_points"]))
        self.cards["pass"].configure(text=str(s["pass_count"]))
        self.cards["fail"].configure(text=str(s["fail_count"]))
        self.cards["rate"].configure(text=f"{s['pass_rate']:.0f}%")
        self.cards["avg_doc"].configure(text=f"{s['avg_compaction']:.1f}%")
        self.cards["avg_gd"].configure(text=f"{s['avg_dry_density']:.3f}")

        rate = s["pass_rate"]
        self.cards["rate"].configure(text_color=C["green"] if rate >= 100 else (C["orange"] if rate >= 80 else C["red"]))

        self._update_chart(r_list, selected_layer)
        
        self.status_var.set(
            f"✔  Tampil: {selected_layer}  —  {s['pass_count']} PASS, {s['fail_count']} FAIL  "
            f"dari {s['total_points']} titik  |  Avg DoC: {s['avg_compaction']:.1f}%")

    def _update_chart(self, results_subset, layer_name):
        if not results_subset:
            self.chart_label.config(image="", text="◉  Tidak ada grafik untuk data ini")
            return
            
        try:
            suffix = layer_name if layer_name != "Keseluruhan" else ""
            p = os.path.join(tempfile.gettempdir(), "fd_chart.png")
            create_compaction_chart(results_subset, self.proctor.specification, p, suffix)
            from PIL import Image, ImageTk
            img = Image.open(p)
            self.chart_label.update_idletasks()
            mw = max(self.chart_label.winfo_width(), 800)
            mh = max(self.chart_label.winfo_height(), 300)
            ratio = min(mw / img.width, mh / img.height)
            img = img.resize((int(img.width * ratio), int(img.height * ratio)), Image.LANCZOS)
            self._ci = ImageTk.PhotoImage(img)
            self.chart_label.config(image=self._ci, text="")
        except ImportError:
            self.chart_label.config(text=f"◉  Chart saved. Install Pillow for preview.", fg=C["text2"])
        except Exception as e:
            self.chart_label.config(text=f"⚠  {e}", fg=C["red"])

    # ════════════════════ IMPORT / EXPORT ═════════════════════════════
    def _import_excel(self):
        fp = filedialog.askopenfilename(title="Import Excel",
            filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
        if not fp: return
        try:
            proc, pts, info = import_from_excel(fp)
            self.proctor = proc
            for k, e in [("max_dry_density", f"{proc.max_dry_density:.3f}"),
                         ("omc", f"{proc.omc:.1f}"),
                         ("specification", f"{proc.specification:.1f}")]:
                self.proc_entries[k].delete(0, "end")
                self.proc_entries[k].insert(0, e)
            self.project_info = info
            for k, entry in self.proj_entries.items():
                entry.delete(0, "end")
                entry.insert(0, info.get(k, ""))

            for item in self.data_tree.get_children():
                self.data_tree.delete(item)
            for i, pt in enumerate(pts, 1):
                gdm = f"{pt.max_dry_density_ref:.3f}" if pt.max_dry_density_ref is not None else ""
                self.data_tree.insert("", "end", values=(
                    str(i), pt.date, pt.layer, pt.patok, pt.station, gdm, pt.elevation, f"{pt.dry_density_field:.3f}"))
            self._recolor(self.data_tree)
            self.notebook.set("📋  Data Pengujian")
            self.status_var.set(f"✔  Import: {len(pts)} titik dari {os.path.basename(fp)}")
            messagebox.showinfo("Sukses", f"Import {len(pts)} titik uji berhasil.")
        except Exception as e:
            messagebox.showerror("Error", f"Gagal import:\n{e}")

    def _export_excel(self):
        if not self.results:
            messagebox.showwarning("Peringatan", "Hitung terlebih dahulu.")
            return
        fp = filedialog.asksaveasfilename(title="Export Excel", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")], initialfile="Hasil_Field_Density.xlsx")
        if not fp: return
        try:
            self._read_project()
            layer_names = ["Keseluruhan"] + [k for k in self.grouped_results.keys() if k != "Keseluruhan"]
            export_layers = {k: self.grouped_results[k] for k in layer_names if k in self.grouped_results}
                
            export_data_package = {}
            for layer_name, data in export_layers.items():
                suffix = layer_name if layer_name != "Keseluruhan" else ""
                cp = os.path.join(tempfile.gettempdir(), f"fd_chart_xls_{hash(layer_name)}.png")
                create_compaction_chart(data["results"], self.proctor.specification, cp, suffix)
                dp = os.path.join(tempfile.gettempdir(), f"fd_density_xls_{hash(layer_name)}.png")
                create_density_comparison_chart(data["results"], self.proctor.max_dry_density, dp, suffix)
                
                export_data_package[layer_name] = {
                    "results": data["results"],
                    "summary": data["summary"],
                    "comp_chart": cp,
                    "dens_chart": dp
                }

            export_to_excel(fp, export_data_package, self.proctor, self.project_info)
            messagebox.showinfo("Sukses", f"Export ke:\n{fp}")
            os.startfile(fp)
        except Exception as e:
            messagebox.showerror("Error", f"Gagal export:\n{e}")

    def _export_pdf(self):
        if not self.results:
            messagebox.showwarning("Peringatan", "Hitung terlebih dahulu.")
            return
        fp = filedialog.asksaveasfilename(title="Cetak PDF", defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")], initialfile="Laporan_Field_Density.pdf")
        if not fp: return
        try:
            self._read_project()
            layer_names = ["Keseluruhan"] + [k for k in self.grouped_results.keys() if k != "Keseluruhan"]
            export_layers = {k: self.grouped_results[k] for k in layer_names if k in self.grouped_results}
                
            pdf_data_package = {}
            for layer_name, data in export_layers.items():
                suffix = layer_name if layer_name != "Keseluruhan" else ""
                cp = os.path.join(tempfile.gettempdir(), f"fd_chart_pdf_{hash(layer_name)}.png")
                create_compaction_chart(data["results"], self.proctor.specification, cp, suffix)
                dp = os.path.join(tempfile.gettempdir(), f"fd_density_pdf_{hash(layer_name)}.png")
                create_density_comparison_chart(data["results"], self.proctor.max_dry_density, dp, suffix)
                
                pdf_data_package[layer_name] = {
                    "results": data["results"],
                    "summary": data["summary"],
                    "comp_chart": cp,
                    "dens_chart": dp
                }

            generate_pdf(fp, pdf_data_package, self.proctor, self.project_info)
            messagebox.showinfo("Sukses", f"PDF:\n{fp}")
            os.startfile(fp)
        except Exception as e:
            messagebox.showerror("Error", f"Gagal cetak PDF:\n{e}")

    def _create_template(self):
        fp = filedialog.asksaveasfilename(title="Simpan Template", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")], initialfile="Template_Field_Density.xlsx")
        if not fp: return
        try:
            create_template(fp)
            messagebox.showinfo("Sukses", f"Template:\n{fp}")
            os.startfile(fp)
        except Exception as e:
            messagebox.showerror("Error", f"Gagal:\n{e}")

    def _analisa_summary(self):
        fp = filedialog.askopenfilename(title="Pilih File Summary",
            filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
        if not fp: return
        
        sheets = get_sheet_names(fp)
        if not sheets:
            messagebox.showerror("Error", "Gagal membaca sheet dari file Excel.")
            return

        selected_sheet = None
        if len(sheets) == 1:
            selected_sheet = sheets[0]
        else:
            top = ctk.CTkToplevel(self.root)
            top.title("Pilih Sheet")
            top.geometry("300x400")
            top.configure(fg_color=C["bg_card"])
            top.transient(self.root)
            top.grab_set()
            
            ctk.CTkLabel(top, text="Ditemukan beberapa sheet.\nPilih yang ingin dianalisa:", 
                         text_color=C["text"], font=("Segoe UI", 12)).pack(pady=10)
            
            lb = tk.Listbox(top, bg=C["bg_input"], fg=C["text"], 
                            selectbackground=C["selected"], bd=0, font=("Segoe UI", 12))
            lb.pack(fill="both", expand=True, padx=20, pady=10)
            for s in sheets: lb.insert("end", s)
            
            def on_select():
                nonlocal selected_sheet
                sel = lb.curselection()
                if sel:
                    selected_sheet = lb.get(sel[0])
                    top.destroy()
            
            btn = ctk.CTkButton(top, text="ANALISA SHEET INI", command=on_select, fg_color=C["btn_primary"], 
                      text_color="white", font=("Segoe UI", 12, "bold"), corner_radius=6)
            btn.pack(pady=15)
            
            self.root.wait_window(top)
            
        if not selected_sheet: return
        
        try:
            pts, proc, info = import_professional_summary(fp, selected_sheet)
            if not pts:
                messagebox.showwarning("Peringatan", f"Tidak ada data ditemukan di sheet '{selected_sheet}'")
                return
            
            for k, e in [("max_dry_density", f"{proc.max_dry_density:.3f}"),
                         ("specification", f"{proc.specification:.1f}")]:
                self.proc_entries[k].delete(0, "end")
                self.proc_entries[k].insert(0, e)
            
            for k, entry in self.proj_entries.items():
                entry.delete(0, "end")
                entry.insert(0, info.get(k, ""))
            
            for item in self.data_tree.get_children():
                self.data_tree.delete(item)
            for i, pt in enumerate(pts, 1):
                d_str = str(pt.date)
                if " " in d_str: d_str = d_str.split(" ")[0]
                gdm = f"{pt.max_dry_density_ref:.3f}" if pt.max_dry_density_ref is not None else ""
                self.data_tree.insert("", "end", values=(
                    str(i), d_str, pt.layer, pt.patok, pt.station, gdm, pt.elevation, f"{pt.dry_density_field:.3f}"))
            self._recolor(self.data_tree)
            
            self._calculate()
            self.status_var.set(f"✔  Analisa Sheet '{selected_sheet}' berhasil dilakukan.")
            
        except Exception as e:
            messagebox.showerror("Error", f"Gagal analisa summary:\n{e}")

if __name__ == "__main__":
    pass
