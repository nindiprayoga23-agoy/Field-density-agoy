"""
Excel Handler for Field Density Test.
Simplified: input γd lapangan directly + Layer, Date & Sumber Borrow support.
"""

import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from collections import defaultdict
import re
from calculator import TestPoint, ProctorReference


# ── Style constants (Professional Light Mode) ──────────────────────────────
HEADER_FILL = PatternFill(start_color="1A3A5C", end_color="1A3A5C", fill_type="solid") # Dark Blue
HEADER_FONT = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
DATA_FONT = Font(name="Segoe UI", size=11, color="333333")
PASS_FILL = PatternFill(start_color="C8E6C9", end_color="C8E6C9", fill_type="solid")
FAIL_FILL = PatternFill(start_color="FFCDD2", end_color="FFCDD2", fill_type="solid")
PASS_FONT = Font(name="Segoe UI", size=11, bold=True, color="2E7D32")
FAIL_FONT = Font(name="Segoe UI", size=11, bold=True, color="C62828")
TITLE_FONT = Font(name="Segoe UI", size=16, bold=True, color="1A3A5C")
SUBTITLE_FONT = Font(name="Segoe UI", size=11, bold=True, color="555555")
THIN_BORDER = Border(
    left=Side(style='thin', color="BBBBBB"), right=Side(style='thin', color="BBBBBB"),
    top=Side(style='thin', color="BBBBBB"), bottom=Side(style='thin', color="BBBBBB")
)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)


def create_template(filepath):
    """Create an Excel template for field density test data input."""
    wb = Workbook()

    # ── Sheet 1: Proctor Reference ──────────────────────────────────
    ws1 = wb.active
    ws1.title = "Proctor"
    ws1.sheet_view.showGridLines = True

    ws1.merge_cells('A1:D1')
    ws1['A1'] = "DATA PROCTOR & INFORMASI PROYEK"
    ws1['A1'].font = TITLE_FONT
    ws1['A1'].alignment = CENTER

    ws1['A3'] = "Nama Proyek:"
    ws1['A4'] = "Lokasi:"
    ws1['A5'] = "Kontraktor:"
    ws1['A6'] = "Tanggal Pembuatan Laporan:"
    ws1['A7'] = "Sumber Borrow:"
    for r in range(3, 8):
        ws1[f'A{r}'].font = SUBTITLE_FONT
        ws1[f'B{r}'].font = DATA_FONT
        ws1[f'B{r}'].border = THIN_BORDER

    ws1['A9'] = "DATA PROCTOR"
    ws1['A9'].font = SUBTITLE_FONT
    ws1['A10'] = "MDD Lab (gr/cm³)"
    ws1['B10'] = 1.65
    ws1['A11'] = "OMC (%)"
    ws1['B11'] = 15.0
    ws1['A12'] = "Spesifikasi Min. (%)"
    ws1['B12'] = 95.0
    for r in range(10, 13):
        ws1[f'A{r}'].font = DATA_FONT
        ws1[f'B{r}'].font = DATA_FONT
        ws1[f'B{r}'].border = THIN_BORDER

    ws1.column_dimensions['A'].width = 30
    ws1.column_dimensions['B'].width = 25

    # ── Sheet 2: Data Pengujian ─────────────────────────────────────
    ws2 = wb.create_sheet("Data Pengujian")
    ws2.sheet_view.showGridLines = True

    headers = ["No", "Tanggal Uji", "Layer", "Patok", "Station / Lokasi", "Elevasi", "MDD Lab", "γd Lapangan (gr/cm³)"]


    for col, header in enumerate(headers, 1):
        cell = ws2.cell(row=1, column=col, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    sample_data = [
        [1, "25-Mar-2026", "Lapis 1", "H16-H17", "0+846", "21,760", 1.650, 1.58],
        [2, "25-Mar-2026", "Lapis 1", "H16-H17", "0+819", "21,776", 1.650, 1.62],
        [3, "25-Mar-2026", "Lapis 2", "H16-H17", "0+798", "21,776", 1.650, 1.55],
        [4, "26-Mar-2026", "Lapis 2", "H16-H17", "0+790", "22,022", 1.650, 1.60],
        [5, "26-Mar-2026", "Lapis 2", "H16-H17", "0+790", "22,022", 1.650, 1.48],
    ]


    for row_idx, data in enumerate(sample_data, 2):
        for col_idx, val in enumerate(data, 1):
            cell = ws2.cell(row=row_idx, column=col_idx, value=val)
            cell.font = DATA_FONT
            cell.alignment = CENTER
            cell.border = THIN_BORDER

    widths = [6, 14, 12, 14, 22, 12, 18, 22]

    for i, w in enumerate(widths, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.row_dimensions[1].height = 30

    wb.save(filepath)
    return filepath


def import_from_excel(filepath):
    """Import data from Excel. Returns (proctor, test_points, project_info)."""
    wb = load_workbook(filepath, data_only=True)

    ws1 = wb["Proctor"]
    project_info = {
        "nama_proyek": ws1['B3'].value or "",
        "lokasi": ws1['B4'].value or "",
        "kontraktor": ws1['B5'].value or "",
        "tanggal": str(ws1['B6'].value or ""),
        "sumber_borrow": str(ws1['B7'].value or ""),
    }

    max_dd = float(ws1['B10'].value or 0)
    omc = float(ws1['B11'].value or 0)
    spec = float(ws1['B12'].value or 95)
    proctor = ProctorReference(max_dd, omc, spec)

    ws2 = wb["Data Pengujian"]
    test_points = []
    
    # Map headers to column indices
    headers = [str(cell.value or "").lower() for cell in ws2[1]]
    col_map = {
        "no": -1, "tanggal": -1, "layer": -1, "patok": -1, 
        "station": -1, "lokasi": -1, "elevasi": -1, 
        "max": -1, "proctor": -1, "lapangan": -1, "dry": -1
    }
    
    for i, h in enumerate(headers):
        if "no" in h: col_map["no"] = i
        elif "tanggal" in h: col_map["tanggal"] = i
        elif "layer" in h: col_map["layer"] = i
        elif "patok" in h: col_map["patok"] = i
        elif "station" in h or "lokasi" in h: col_map["station"] = i
        elif "elevasi" in h: col_map["elevasi"] = i
        elif "max" in h or "proctor" in h: col_map["max"] = i
        elif "lapangan" in h or "field" in h: col_map["lapangan"] = i

    for row_idx, row in enumerate(ws2.iter_rows(min_row=2, values_only=True), 2):
        if row[0] is None:
            break
        pt = TestPoint()
        
        if col_map["no"] != -1: pass # just marker
        if col_map["tanggal"] != -1: pt.date = str(row[col_map["tanggal"]] or "")
        if col_map["layer"] != -1: pt.layer = str(row[col_map["layer"]] or "")
        if col_map["patok"] != -1: pt.patok = str(row[col_map["patok"]] or "")
        if col_map["station"] != -1: pt.station = str(row[col_map["station"]] or "")
        if col_map["elevasi"] != -1: pt.elevation = str(row[col_map["elevasi"]] or "")
        
        if col_map["max"] != -1:
            try:
                pt.max_dry_density_ref = float(row[col_map["max"]] or 0)
            except (ValueError, TypeError):
                pt.max_dry_density_ref = None
        
        if col_map["lapangan"] != -1:
            try:
                pt.dry_density_field = float(row[col_map["lapangan"]] or 0)
            except (ValueError, TypeError):
                pt.dry_density_field = 0.0
            
        test_points.append(pt)


    wb.close()
    return proctor, test_points, project_info


def _create_dashboard_sheet(wb, export_data_package, proctor, project_info):
    """Create a modern Power BI-style dashboard sheet with KPIs, pivot tables, and charts."""
    from openpyxl.chart import PieChart, BarChart, LineChart, Reference
    from openpyxl.chart.series import DataPoint
    from openpyxl.chart.label import DataLabelList
    from collections import defaultdict

    ws = wb.create_sheet(title="📊 DASHBOARD", index=0)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "3B82F6"

    # ── Design System ────────────────────────────────────────────────
    # Background
    BG_PAGE = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")  # Soft gray page bg

    # Header palette
    HEADER_DARK = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")   # Slate 900
    HEADER_MID = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")    # Slate 800
    ACCENT_BAR = PatternFill(start_color="3B82F6", end_color="3B82F6", fill_type="solid")    # Blue 500
    ACCENT_TEAL = PatternFill(start_color="14B8A6", end_color="14B8A6", fill_type="solid")   # Teal 500

    # KPI card fills
    KPI_BLUE = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    KPI_EMERALD = PatternFill(start_color="059669", end_color="059669", fill_type="solid")
    KPI_ROSE = PatternFill(start_color="E11D48", end_color="E11D48", fill_type="solid")
    KPI_AMBER = PatternFill(start_color="D97706", end_color="D97706", fill_type="solid")
    KPI_TEAL = PatternFill(start_color="0D9488", end_color="0D9488", fill_type="solid")
    KPI_BODY = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    # Table fills
    TBL_WHITE = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    TBL_STRIPE = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")    # Slate 100
    TBL_TOTAL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")     # Slate 200
    TBL_HEADER_1 = PatternFill(start_color="1A3A5C", end_color="1A3A5C", fill_type="solid")  # Deep navy
    TBL_HEADER_2 = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")  # Midnight
    TBL_HEADER_3 = PatternFill(start_color="4338CA", end_color="4338CA", fill_type="solid")   # Indigo
    STAT_BG = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")        # Blue 50
    GOOD_BG = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")        # Green 50
    BAD_BG = PatternFill(start_color="FEF2F2", end_color="FEF2F2", fill_type="solid")         # Red 50

    # Fonts
    F_TITLE = Font(name="Segoe UI", size=20, bold=True, color="FFFFFF")
    F_SUB = Font(name="Segoe UI", size=10, color="94A3B8")
    F_KPI_NUM = Font(name="Segoe UI", size=26, bold=True, color="1E293B")
    F_KPI_LBL = Font(name="Segoe UI", size=9, bold=True, color="64748B")
    F_SECTION = Font(name="Segoe UI", size=12, bold=True, color="0F172A")
    F_SECTION_ACCENT = Font(name="Segoe UI", size=10, color="3B82F6")
    F_TH = Font(name="Segoe UI", size=9, bold=True, color="FFFFFF")
    F_TD = Font(name="Segoe UI", size=9, color="334155")
    F_TD_BOLD = Font(name="Segoe UI", size=9, bold=True, color="1E293B")
    F_STAT = Font(name="Segoe UI", size=9, bold=True, color="1E40AF")
    F_PASS = Font(name="Segoe UI", size=9, bold=True, color="059669")
    F_FAIL = Font(name="Segoe UI", size=9, bold=True, color="DC2626")
    F_FOOTER = Font(name="Segoe UI", size=8, italic=True, color="94A3B8")
    F_TINY = Font(size=1, color="F8FAFC")  # For hidden helper data

    # Borders
    B_THIN = Border(
        left=Side(style='thin', color="E2E8F0"), right=Side(style='thin', color="E2E8F0"),
        top=Side(style='thin', color="E2E8F0"), bottom=Side(style='thin', color="E2E8F0")
    )
    B_CARD = Border(
        left=Side(style='thin', color="CBD5E1"), right=Side(style='thin', color="CBD5E1"),
        top=Side(style='thin', color="CBD5E1"), bottom=Side(style='thin', color="CBD5E1")
    )
    B_BOTTOM_ACCENT = Border(bottom=Side(style='medium', color="3B82F6"))
    B_NONE = Border()

    AL_C = Alignment(horizontal='center', vertical='center', wrap_text=True)
    AL_L = Alignment(horizontal='left', vertical='center')

    # ── Gather data ──────────────────────────────────────────────────
    all_data = export_data_package.get("Keseluruhan", {})
    all_results = all_data.get("results", [])
    all_summary = all_data.get("summary", {})

    def natural_key(text):
        return [int(c) if c.isdigit() else c.lower() for c in re.split(r'(\d+)', str(text))]
    
    # ── Value Propagation (Fill-down) for empty metadata ─────────────
    # This handles cases where user only fills first row of a group
    cur_date = ""
    cur_layer = ""
    cur_patok = ""
    for r in all_results:
        # Propagation to ensure summaries work even if data left blank in GUI
        if r.date and str(r.date).strip(): cur_date = r.date
        else: r.date = cur_date
        
        if r.layer and str(r.layer).strip(): cur_layer = r.layer
        else: r.layer = cur_layer
        
        if r.patok and str(r.patok).strip(): cur_patok = r.patok
        else: r.patok = cur_patok

    layers_data = {k: v for k, v in export_data_package.items() if k != "Keseluruhan"}
    
    # Sort layers naturally (1, 2, 10 instead of 1, 10, 2)
    s_layers = sorted(layers_data.keys(), key=natural_key)
    layers_data = {k: layers_data[k] for k in s_layers}

    total_pts = all_summary.get("total_points", 0)
    pass_count = all_summary.get("pass_count", 0)
    fail_count = all_summary.get("fail_count", 0)
    pass_rate = all_summary.get("pass_rate", 0)
    avg_doc = all_summary.get("avg_compaction", 0)
    avg_gd = all_summary.get("avg_dry_density", 0)
    min_doc = all_summary.get("min_compaction", 0)
    max_doc = all_summary.get("max_compaction", 0)
    min_gd = all_summary.get("min_dry_density", 0)
    max_gd = all_summary.get("max_dry_density", 0)

    # ── Column widths (wider for breathing room) ─────────────────────
    widths = {'A': 2.5, 'B': 20, 'C': 16, 'D': 16, 'E': 16, 'F': 16,
              'G': 16, 'H': 16, 'I': 16, 'J': 16, 'K': 16, 'L': 2.5, 'M': 2}
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w

    # Paint entire visible area with page background
    for r in range(1, 120):
        for c in range(1, 14):
            ws.cell(row=r, column=c).fill = BG_PAGE

    # ═══════════════════════════════════════════════════════════════════
    #                    SECTION 1: HEADER BANNER
    # ═══════════════════════════════════════════════════════════════════
    for c in range(1, 13):
        for rr in range(1, 5):
            ws.cell(row=rr, column=c).fill = HEADER_DARK

    ws.row_dimensions[1].height = 8   # Top padding
    ws.row_dimensions[2].height = 36  # Title
    ws.row_dimensions[3].height = 20  # Subtitle 1
    ws.row_dimensions[4].height = 20  # Subtitle 2

    ws.merge_cells('B2:K2')
    ws['B2'] = "FIELD DENSITY TEST"
    ws['B2'].font = F_TITLE
    ws['B2'].alignment = AL_L

    proj_name = project_info.get("nama_proyek", "-") if project_info else "-"
    proj_loc = project_info.get("lokasi", "-") if project_info else "-"
    proj_kontraktor = project_info.get("kontraktor", "-") if project_info else "-"
    proj_tanggal = project_info.get("tanggal", "-") if project_info else "-"
    proj_borrow = project_info.get("sumber_borrow", "-") if project_info else "-"

    ws.merge_cells('B3:K3')
    ws['B3'] = f"Proyek: {proj_name}  ·  Lokasi: {proj_loc}  ·  Kontraktor: {proj_kontraktor}"
    ws['B3'].font = F_SUB
    ws['B3'].alignment = AL_L

    ws.merge_cells('B4:K4')
    ws['B4'] = f"Tgl: {proj_tanggal}  ·  Borrow: {proj_borrow}  ·  MDD Lab: {proctor.max_dry_density:.3f}  ·  OMC: {proctor.omc:.1f}%  ·  Spec: ≥{proctor.specification:.0f}%"
    ws['B4'].font = F_SUB
    ws['B4'].alignment = AL_L

    # Accent line
    ws.row_dimensions[5].height = 4
    for c in range(1, 13):
        ws.cell(row=5, column=c).fill = ACCENT_BAR



    # ═══════════════════════════════════════════════════════════════════
    #                   SECTION 3: PIVOT — BY LAYER
    # ═══════════════════════════════════════════════════════════════════
    ws.row_dimensions[12].height = 8  # Spacer

    row = 13
    # Section header with accent bar
    ws[f'B{row}'].fill = ACCENT_BAR
    ws.merge_cells(f'C{row}:K{row}')
    ws[f'C{row}'] = "RINGKASAN PER LAYER"
    ws[f'C{row}'].font = F_SECTION
    ws[f'C{row}'].fill = BG_PAGE
    ws[f'C{row}'].alignment = AL_L
    ws.row_dimensions[row].height = 28
    row += 1

    # Table headers
    lyr_hdrs = ["Layer", "Titik", "PASS", "FAIL", "Pass Rate", "Avg MDD", "Avg DoC", "Min DoC", "Max DoC", "Status"]
    for i, hdr in enumerate(lyr_hdrs):
        cell = ws.cell(row=row, column=2 + i, value=hdr)
        cell.font = F_TH
        cell.fill = TBL_HEADER_1
        cell.alignment = AL_C
        cell.border = B_THIN
    ws.row_dimensions[row].height = 24
    row += 1

    for idx, (layer_name, ldata) in enumerate(layers_data.items()):
        ls = ldata.get("summary", {})
        lpr = ls.get("pass_rate", 0)
        is_ok = lpr >= 100
        status_txt = "✓ OK" if is_ok else ("⚠ Partial" if lpr >= 80 else "✗ Gagal")

        vals = [layer_name, ls.get("total_points", 0), ls.get("pass_count", 0), ls.get("fail_count", 0),
                f"{lpr:.1f}%", f"{ls.get('avg_dry_density', 0):.3f}", f"{ls.get('avg_compaction', 0):.1f}%",
                f"{ls.get('min_compaction', 0):.1f}%", f"{ls.get('max_compaction', 0):.1f}%", status_txt]
        stripe = TBL_STRIPE if idx % 2 == 0 else TBL_WHITE
        for i, val in enumerate(vals):
            cell = ws.cell(row=row, column=2 + i, value=val)
            cell.font = F_TD
            cell.fill = stripe
            cell.alignment = AL_C
            cell.border = B_THIN
            if i == 9:  # Status
                cell.font = F_PASS if is_ok else F_FAIL
                cell.fill = GOOD_BG if is_ok else BAD_BG
        ws.row_dimensions[row].height = 22
        row += 1

    # Total row
    total_vals = ["TOTAL / RATA-RATA", total_pts, pass_count, fail_count,
                  f"{pass_rate:.1f}%", f"{avg_gd:.3f}", f"{avg_doc:.1f}%",
                  f"{min_doc:.1f}%", f"{max_doc:.1f}%",
                  "✓ OK" if pass_rate >= 100 else ("⚠ Partial" if pass_rate >= 80 else "✗ Gagal")]
    for i, val in enumerate(total_vals):
        cell = ws.cell(row=row, column=2 + i, value=val)
        cell.font = F_TD_BOLD
        cell.fill = TBL_TOTAL
        cell.alignment = AL_C
        cell.border = B_THIN
        if i == 9:
            cell.font = F_PASS if pass_rate >= 100 else F_FAIL
    ws.row_dimensions[row].height = 24
    layer_end_row = row
    row += 1

    # ═══════════════════════════════════════════════════════════════════
    #                   SECTION 4: PIVOT — BY PATOK
    # ═══════════════════════════════════════════════════════════════════
    row += 1  # spacer
    ws.row_dimensions[row - 1].height = 10

    ws[f'B{row}'].fill = PatternFill(start_color="14B8A6", end_color="14B8A6", fill_type="solid")
    ws.merge_cells(f'C{row}:K{row}')
    ws[f'C{row}'] = "RINGKASAN PER PATOK"
    ws[f'C{row}'].font = F_SECTION
    ws[f'C{row}'].fill = BG_PAGE
    ws[f'C{row}'].alignment = AL_L
    ws.row_dimensions[row].height = 28
    row += 1

    # Aggregate by patok
    patok_agg = defaultdict(lambda: {"count": 0, "pass": 0, "fail": 0, "doc_sum": 0, "gd_sum": 0, "docs": []})
    for r in all_results:
        key = r.patok if r.patok else "(Tanpa Patok)"
        patok_agg[key]["count"] += 1
        if "PASS" in r.status: patok_agg[key]["pass"] += 1
        else: patok_agg[key]["fail"] += 1
        patok_agg[key]["doc_sum"] += r.degree_of_compaction
        patok_agg[key]["gd_sum"] += r.dry_density_field
        patok_agg[key]["docs"].append(r.degree_of_compaction)

    ptk_hdrs = ["Patok", "Titik", "PASS", "FAIL", "Pass Rate", "Avg MDD Lab", "Avg DoC", "Min DoC", "Max DoC"]
    for i, hdr in enumerate(ptk_hdrs):
        cell = ws.cell(row=row, column=2 + i, value=hdr)
        cell.font = F_TH
        cell.fill = TBL_HEADER_2
        cell.alignment = AL_C
        cell.border = B_THIN
    ws.row_dimensions[row].height = 24
    row += 1

    for idx, patok_name in enumerate(sorted(patok_agg.keys(), key=natural_key)):
        pd = patok_agg[patok_name]
        p_rate = (pd["pass"] / pd["count"] * 100) if pd["count"] > 0 else 0
        vals = [patok_name, pd["count"], pd["pass"], pd["fail"], f"{p_rate:.1f}%",
                f"{pd['gd_sum']/pd['count']:.3f}" if pd["count"] > 0 else "0",
                f"{pd['doc_sum']/pd['count']:.1f}%" if pd["count"] > 0 else "0",
                f"{min(pd['docs']):.1f}%" if pd["docs"] else "0",
                f"{max(pd['docs']):.1f}%" if pd["docs"] else "0"]
        stripe = TBL_STRIPE if idx % 2 == 0 else TBL_WHITE
        for i, val in enumerate(vals):
            cell = ws.cell(row=row, column=2 + i, value=val)
            cell.font = F_TD
            cell.fill = stripe
            cell.alignment = AL_C
            cell.border = B_THIN
        ws.row_dimensions[row].height = 22
        row += 1

    # ═══════════════════════════════════════════════════════════════════
    #                   SECTION 5: PIVOT — BY DATE
    # ═══════════════════════════════════════════════════════════════════
    row += 1
    ws.row_dimensions[row - 1].height = 10

    ws[f'B{row}'].fill = PatternFill(start_color="8B5CF6", end_color="8B5CF6", fill_type="solid")
    ws.merge_cells(f'C{row}:K{row}')
    ws[f'C{row}'] = "RINGKASAN PER TANGGAL"
    ws[f'C{row}'].font = F_SECTION
    ws[f'C{row}'].fill = BG_PAGE
    ws[f'C{row}'].alignment = AL_L
    ws.row_dimensions[row].height = 28
    row += 1

    date_agg = defaultdict(lambda: {"count": 0, "pass": 0, "fail": 0, "doc_sum": 0, "gd_sum": 0})
    for r in all_results:
        d_str = str(r.date)
        if " " in d_str: d_str = d_str.split(" ")[0]
        key = d_str if d_str else "(Tanpa Tanggal)"
        date_agg[key]["count"] += 1
        if "PASS" in r.status: date_agg[key]["pass"] += 1
        else: date_agg[key]["fail"] += 1
        date_agg[key]["doc_sum"] += r.degree_of_compaction
        date_agg[key]["gd_sum"] += r.dry_density_field

    dt_hdrs = ["Tanggal", "Titik", "PASS", "FAIL", "Pass Rate", "Avg MDD Lab", "Avg DoC"]
    # Headers
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    h_cell = ws.cell(row=row, column=2, value="Tanggal")
    h_cell.font = F_TH
    h_cell.fill = TBL_HEADER_3
    h_cell.alignment = AL_C
    h_cell.border = B_THIN
    # Fill border for the rest of merged header
    for cc in [3, 4]:
        ws.cell(row=row, column=cc).border = B_THIN
        ws.cell(row=row, column=cc).fill = TBL_HEADER_3

    for i, hdr in enumerate(dt_hdrs[1:]):
        cell = ws.cell(row=row, column=5 + i, value=hdr)
        cell.font = F_TH
        cell.fill = TBL_HEADER_3
        cell.alignment = AL_C
        cell.border = B_THIN
    ws.row_dimensions[row].height = 24
    row += 1

    for idx, date_name in enumerate(sorted(date_agg.keys())):
        dd = date_agg[date_name]
        d_rate = (dd["pass"] / dd["count"] * 100) if dd["count"] > 0 else 0
        vals = [date_name, dd["count"], dd["pass"], dd["fail"], f"{d_rate:.1f}%",
                f"{dd['gd_sum']/dd['count']:.3f}" if dd["count"] > 0 else "0",
                f"{dd['doc_sum']/dd['count']:.1f}%" if dd["count"] > 0 else "0"]
        stripe = TBL_STRIPE if idx % 2 == 0 else TBL_WHITE
        
        # Merge Tanggal (Columns B, C, D)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
        d_cell = ws.cell(row=row, column=2, value=vals[0])
        d_cell.font = F_TD
        d_cell.fill = stripe
        d_cell.alignment = AL_C
        d_cell.border = B_THIN
        # Borders for merged area
        for cc in [3, 4]:
            ws.cell(row=row, column=cc).border = B_THIN
            ws.cell(row=row, column=cc).fill = stripe

        # Other values starting at column 5 (E)
        for i, val in enumerate(vals[1:]):
            cell = ws.cell(row=row, column=5 + i, value=val)
            cell.font = F_TD
            cell.fill = stripe
            cell.alignment = AL_C
            cell.border = B_THIN
        ws.row_dimensions[row].height = 22
        row += 1

    # ═══════════════════════════════════════════════════════════════════
    #                   SECTION 6: DETAIL DATA TABLE
    # ═══════════════════════════════════════════════════════════════════
    row += 1
    ws.row_dimensions[row - 1].height = 10

    ws[f'B{row}'].fill = PatternFill(start_color="F59E0B", end_color="F59E0B", fill_type="solid")
    ws.merge_cells(f'C{row}:K{row}')
    ws[f'C{row}'] = "DATA DETAIL — SELURUH TITIK UJI"
    ws[f'C{row}'].font = F_SECTION
    ws[f'C{row}'].fill = BG_PAGE
    ws[f'C{row}'].alignment = AL_L
    ws.row_dimensions[row].height = 28
    row += 1

    # Hidden Reference Values
    ws['S1'] = proctor.specification
    SPEC_CELL = "$S$1"

    det_hdrs = ["No", "Tanggal", "Layer", "Patok", "Station", "Elevasi", "γd Lap.", "MDD Lab", "DoC (%)", "Status"]
    for i, hdr in enumerate(det_hdrs):
        cell = ws.cell(row=row, column=2 + i, value=hdr)
        cell.font = F_TH
        cell.fill = TBL_HEADER_1
        cell.alignment = AL_C
        cell.border = B_THIN
    
    detail_table_start = row + 1
    
    # Table markers for merging
    group_no = 0
    last_metadata = (None, None, None) # Date, Layer, Patok
    merge_trackers = {
        2: {"start": row, "last_val": None}, # No
        3: {"start": row, "last_val": None}, # Tanggal
        4: {"start": row, "last_val": None}, # Layer
        5: {"start": row, "last_val": None}  # Patok
    }

    total_res = len(all_results)
    for idx, r in enumerate(all_results, 1):
        d_str = str(r.date)
        if " " in d_str: d_str = d_str.split(" ")[0]
        
        # Determine group_no
        if (d_str, r.layer, r.patok) != last_metadata:
            group_no += 1
            last_metadata = (d_str, r.layer, r.patok)
            
        row_max = r.max_dry_density_ref if r.max_dry_density_ref is not None else proctor.max_dry_density
        is_pass = "PASS" in r.status

        # Column Positions: H=8 (gd_lap), I=9 (gd_max), J=10 (DoC), K=11 (Status)
        doc_formula = f"=(H{row+1}/I{row+1})*100"
        status_formula = f'=IF(J{row+1}>={SPEC_CELL}, "PASS ✓", "FAIL ✗")'

        # Fixed values for first columns, formulas for last columns
        vals = [group_no, d_str, r.layer, r.patok, r.station, r.elevation,
                r.dry_density_field, row_max, doc_formula, status_formula]
        
        stripe = TBL_STRIPE if group_no % 2 == 0 else TBL_WHITE
        for i, val in enumerate(vals):
            cell = ws.cell(row=row+1, column=2 + i, value=val)
            cell.alignment = AL_C
            cell.border = B_THIN
            if i >= 6: # From gd_lap onwards
                if i == 6: cell.number_format = '0.000'
                if i == 7: cell.number_format = '0.000'
                if i == 8: cell.number_format = '0.00'
                
                # Dynamic conditional formatting isn't easy with openpyxl without it being complex,
                # so we stick to static color based on initial pass/fail, 
                # or just use standard colors.
                cell.fill = GOOD_BG if is_pass else BAD_BG
                cell.font = F_PASS if is_pass else F_FAIL
            else:
                cell.font = F_TD
                cell.fill = stripe
        
        # --- Merging Logic ---
        row_val = row + 1
        for col_idx in [2, 3, 4, 5]:
            curr_val = str(vals[col_idx-2])
            tracker = merge_trackers[col_idx]
            if tracker["last_val"] is not None and curr_val != tracker["last_val"]:
                if row_val - 1 > tracker["start"] + 1:
                    ws.merge_cells(start_row=tracker["start"] + 1, start_column=col_idx, end_row=row_val-1, end_column=col_idx)
                tracker["start"] = row_val - 1
            tracker["last_val"] = curr_val
            
            if idx == total_res:
                if row_val > tracker["start"] + 1:
                    ws.merge_cells(start_row=tracker["start"] + 1, start_column=col_idx, end_row=row_val, end_column=col_idx)

        ws.row_dimensions[row+1].height = 22
        row += 1
    detail_end = row

    # ═══════════════════════════════════════════════════════════════════
    #                    SECTION 2: KPI SCORECARDS (Written with Formulas)
    # ═══════════════════════════════════════════════════════════════════
    ws.row_dimensions[6].height = 6   # Spacer
    ws.row_dimensions[7].height = 6   # Color bar
    ws.row_dimensions[8].height = 48  # KPI value
    ws.row_dimensions[9].height = 22  # KPI label
    ws.row_dimensions[10].height = 6  # Spacer

    # Column Positions in Detail Table: F=6 (Station), K=11 (Status), J=10 (DoC), H=8 (Gd_Lap)
    r_start = detail_table_start
    r_end = detail_end
    
    kpis = [
        ("B", "C", "◆  TOTAL TITIK", f"=COUNTA(F{r_start}:F{r_end})", KPI_BLUE),
        ("D", "E", "✓  PASS", f'=COUNTIF(K{r_start}:K{r_end}, "*PASS*")', KPI_EMERALD),
        ("F", "G", "✗  FAIL", f'=COUNTIF(K{r_start}:K{r_end}, "*FAIL*")', KPI_ROSE),
        ("H", "I", "◎  PASS RATE", f"=IF(B8>0, D8/B8, 0)", KPI_AMBER if pass_rate < 100 else KPI_EMERALD),
        ("J", "K", "◉  AVG DoC", f"=AVERAGE(J{r_start}:J{r_end})", KPI_TEAL),
    ]

    for c1, c2, label, formula, accent_fill in kpis:
        ws[f'{c1}7'].fill = accent_fill
        ws[f'{c2}7'].fill = accent_fill
        ws.merge_cells(f'{c1}8:{c2}8')
        vc = ws[f'{c1}8']
        vc.value = formula
        if "RATE" in label: vc.number_format = '0.0%'
        elif "AVG" in label: vc.number_format = '0.0"%"'
        vc.font = F_KPI_NUM
        vc.fill = KPI_BODY
        vc.alignment = AL_C
        vc.border = B_CARD

        ws.merge_cells(f'{c1}9:{c2}9')
        lc = ws[f'{c1}9']
        lc.value = label
        lc.font = F_KPI_LBL
        lc.fill = KPI_BODY
        lc.alignment = AL_C
        lc.border = B_CARD

    # ── Stats strip ──────────────────────────────────────────────────
    ws.row_dimensions[11].height = 28
    stats = [
        ("B", "C", f'=CONCATENATE("AVG gd: ", TEXT(AVERAGE(H{r_start}:H{r_end}), "0.000"))'),
        ("D", "E", f'=CONCATENATE("gd Range: ", TEXT(MIN(H{r_start}:H{r_end}), "0.000"), " - ", TEXT(MAX(H{r_start}:H{r_end}), "0.000"))'),
        ("F", "G", f'=CONCATENATE("DoC Range: ", TEXT(MIN(J{r_start}:J{r_end}), "0.0%"), " - ", TEXT(MAX(J{r_start}:J{r_end}), "0.0%"))'),
        ("H", "I", f"gd max Proctor: {proctor.max_dry_density:.3f}"),
        ("J", "K", f"Spec: >= {proctor.specification:.0f}%"),
    ]
    for c1, c2, formula in stats:
        ws.merge_cells(f'{c1}11:{c2}11')
        sc = ws[f'{c1}11']
        sc.value = formula
        sc.font = F_STAT
        sc.fill = STAT_BG
        sc.alignment = AL_C
        sc.border = B_CARD



    # ── Footer ───────────────────────────────────────────────────────
    row += 1
    ws.row_dimensions[row - 1].height = 8
    ws.merge_cells(f'B{row}:K{row}')
    ws[f'B{row}'] = f"Generated by Field Density Test App  ·  SNI 2828:2011  ·  {proj_tanggal}"
    ws[f'B{row}'].font = F_FOOTER
    ws[f'B{row}'].fill = BG_PAGE
    ws[f'B{row}'].alignment = AL_C
    # Bottom accent line
    row += 1
    for c in range(2, 12):
        ws.cell(row=row, column=c).fill = ACCENT_BAR
    ws.row_dimensions[row].height = 3

    charts_start_row = row + 2

    # ═══════════════════════════════════════════════════════════════════
    #                       CHART DATA (Hidden)
    # ═══════════════════════════════════════════════════════════════════
    # Use far-right columns (O-R) for chart source data, hidden
    for c_ltr in ['N', 'O', 'P', 'Q', 'R']:
        ws.column_dimensions[c_ltr].width = 0.5

    # 1. Pie data
    ws.cell(row=1, column=15, value="Status").font = F_TINY
    ws.cell(row=2, column=15, value="PASS").font = F_TINY
    ws.cell(row=3, column=15, value="FAIL").font = F_TINY
    ws.cell(row=1, column=16, value="Jumlah").font = F_TINY
    ws.cell(row=2, column=16, value=pass_count).font = F_TINY
    ws.cell(row=3, column=16, value=fail_count).font = F_TINY

    # 2. Layer chart data
    lcs = 5
    ws.cell(row=lcs, column=15, value="Layer").font = F_TINY
    ws.cell(row=lcs, column=16, value="Avg DoC (%)").font = F_TINY
    ws.cell(row=lcs, column=17, value="Pass Rate (%)").font = F_TINY
    ws.cell(row=lcs, column=18, value=f"Target {proctor.specification}%").font = F_TINY
    lcr = lcs + 1
    for ln, ld in layers_data.items():
        ls = ld.get("summary", {})
        ws.cell(row=lcr, column=15, value=ln).font = F_TINY
        ws.cell(row=lcr, column=16, value=round(ls.get("avg_compaction", 0), 2)).font = F_TINY
        ws.cell(row=lcr, column=17, value=round(ls.get("pass_rate", 0), 1)).font = F_TINY
        ws.cell(row=lcr, column=18, value=proctor.specification).font = F_TINY
        lcr += 1
    lce = lcr - 1

    # 3. Per-point data
    pcs = lcr + 1
    ws.cell(row=pcs, column=15, value="Station").font = F_TINY
    ws.cell(row=pcs, column=16, value="DoC (%)").font = F_TINY
    ws.cell(row=pcs, column=17, value=f"Target {proctor.specification}%").font = F_TINY
    ws.cell(row=pcs, column=18, value="γd Lapangan").font = F_TINY
    pcr = pcs + 1
    for r in all_results:
        lbl = f"{r.patok} | {r.station}" if r.patok else (r.station or f"Titik {pcr - pcs}")
        ws.cell(row=pcr, column=15, value=lbl).font = F_TINY
        ws.cell(row=pcr, column=16, value=round(r.degree_of_compaction, 2)).font = F_TINY
        ws.cell(row=pcr, column=17, value=proctor.specification).font = F_TINY
        ws.cell(row=pcr, column=18, value=round(r.dry_density_field, 3)).font = F_TINY
        pcr += 1
    pce = pcr - 1

    # ═══════════════════════════════════════════════════════════════════
    #                        EXCEL CHARTS
    # ═══════════════════════════════════════════════════════════════════

    # Chart 1: Pie — Pass/Fail Distribution
    if total_pts > 0:
        pie = PieChart()
        pie.title = "Distribusi PASS / FAIL"
        pie.style = 26
        pie.width = 16
        pie.height = 11

        data_ref = Reference(ws, min_col=16, min_row=1, max_row=3)
        cats_ref = Reference(ws, min_col=15, min_row=2, max_row=3)
        pie.add_data(data_ref, titles_from_data=True)
        pie.set_categories(cats_ref)

        sp = DataPoint(idx=0)
        sp.graphicalProperties.solidFill = "10B981"
        pie.series[0].data_points.append(sp)
        sf = DataPoint(idx=1)
        sf.graphicalProperties.solidFill = "EF4444"
        pie.series[0].data_points.append(sf)

        pie.dataLabels = DataLabelList()
        pie.dataLabels.showPercent = True
        pie.dataLabels.showVal = True
        pie.dataLabels.showCatName = True

        ws.add_chart(pie, f"B{charts_start_row}")

    # Chart 2: Layer comparison — Bar + target line
    if lce >= lcs + 1:
        bar_l = BarChart()
        bar_l.type = "col"
        bar_l.style = 26
        bar_l.title = "Avg DoC & Pass Rate per Layer"
        bar_l.y_axis.title = "Percentage (%)"
        bar_l.width = 16
        bar_l.height = 11

        bar_l.add_data(Reference(ws, min_col=16, min_row=lcs, max_row=lce), titles_from_data=True)
        bar_l.add_data(Reference(ws, min_col=17, min_row=lcs, max_row=lce), titles_from_data=True)
        bar_l.set_categories(Reference(ws, min_col=15, min_row=lcs + 1, max_row=lce))
        bar_l.series[0].graphicalProperties.solidFill = "3B82F6"
        bar_l.series[1].graphicalProperties.solidFill = "10B981"

        tl = LineChart()
        tl.add_data(Reference(ws, min_col=18, min_row=lcs, max_row=lce), titles_from_data=True)
        tl.series[0].graphicalProperties.line.solidFill = "EF4444"
        tl.series[0].graphicalProperties.line.width = 22000
        tl.series[0].graphicalProperties.line.dashStyle = "dash"
        bar_l += tl

        ws.add_chart(bar_l, f"G{charts_start_row}")

    # Chart 3: DoC per test point
    if pce >= pcs + 1:
        bar_p = BarChart()
        bar_p.type = "col"
        bar_p.style = 26
        bar_p.title = "Degree of Compaction — Per Titik Uji"
        bar_p.y_axis.title = "DoC (%)"
        bar_p.x_axis.title = "Station"
        bar_p.width = 30
        bar_p.height = 13

        bar_p.add_data(Reference(ws, min_col=16, min_row=pcs, max_row=pce), titles_from_data=True)
        bar_p.set_categories(Reference(ws, min_col=15, min_row=pcs + 1, max_row=pce))
        bar_p.series[0].graphicalProperties.solidFill = "3B82F6"

        tl2 = LineChart()
        tl2.add_data(Reference(ws, min_col=17, min_row=pcs, max_row=pce), titles_from_data=True)
        tl2.series[0].graphicalProperties.line.solidFill = "EF4444"
        tl2.series[0].graphicalProperties.line.width = 22000
        bar_p += tl2

        ws.add_chart(bar_p, f"B{charts_start_row + 17}")

    # Chart 4: γd per test point
    if pce >= pcs + 1:
        bar_g = BarChart()
        bar_g.type = "col"
        bar_g.style = 26
        bar_g.title = "γd Lapangan — Per Titik Uji"
        bar_g.y_axis.title = "γd (gr/cm³)"
        bar_g.x_axis.title = "Station"
        bar_g.width = 30
        bar_g.height = 13

        bar_g.add_data(Reference(ws, min_col=18, min_row=pcs, max_row=pce), titles_from_data=True)
        bar_g.set_categories(Reference(ws, min_col=15, min_row=pcs + 1, max_row=pce))
        bar_g.series[0].graphicalProperties.solidFill = "8B5CF6"

        ws.add_chart(bar_g, f"B{charts_start_row + 33}")

    return ws


def export_to_excel(filepath, export_data_package, proctor, project_info=None):
    """Export results and charts to a formatted Excel file, separated by layer."""
    wb = Workbook()
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])

    # ── Create Dashboard as first sheet ──────────────────────────────
    _create_dashboard_sheet(wb, export_data_package, proctor, project_info)

    for layer_name, data in export_data_package.items():
        results = data["results"]
        summary = data["summary"]
        
        # ── Propagation (Fill-down) for empty metadata ─────────────
        cur_date = ""
        cur_layer = ""
        cur_patok = ""
        for r in results:
            if r.date and str(r.date).strip(): cur_date = r.date
            else: r.date = cur_date
            
            if r.layer and str(r.layer).strip(): cur_layer = r.layer
            else: r.layer = cur_layer
            
            if r.patok and str(r.patok).strip(): cur_patok = r.patok
            else: r.patok = cur_patok
        
        sheet_title = "Keseluruhan" if layer_name == "Keseluruhan" else str(layer_name)[:31]
        
        # Ensure unique sheet names
        base_title = sheet_title
        counter = 1
        while sheet_title in wb.sheetnames:
            sheet_title = f"{base_title}_{counter}"[:31]
            counter += 1

        ws = wb.create_sheet(title=sheet_title)
        ws.sheet_view.showGridLines = False

        row = 1
        ws.merge_cells(f'A{row}:H{row}')
        title_text = "LAPORAN HASIL PENGUJIAN FIELD DENSITY TEST"
        if layer_name != "Keseluruhan":
            title_text += f" — {layer_name.upper()}"
        ws[f'A{row}'] = title_text
        ws[f'A{row}'].font = TITLE_FONT
        ws[f'A{row}'].alignment = CENTER
        row += 2

        # Project info
        if project_info:
            for label, key in [("Nama Proyek", "nama_proyek"), ("Lokasi", "lokasi"),
                               ("Kontraktor", "kontraktor"), ("Tgl Laporan", "tanggal"),
                               ("Sumber Borrow", "sumber_borrow")]:
                ws[f'A{row}'] = f"{label}:"
                ws[f'A{row}'].font = SUBTITLE_FONT
                ws[f'B{row}'] = project_info.get(key, "")
                ws[f'B{row}'].font = DATA_FONT
                row += 1
            row += 1

        # Proctor info
        ws[f'A{row}'] = "γd max Proctor:"
        ws[f'A{row}'].font = SUBTITLE_FONT
        ws[f'B{row}'] = f"{proctor.max_dry_density:.3f} gr/cm³"
        ws[f'B{row}'].font = DATA_FONT
        row += 1
        ws[f'A{row}'] = "OMC:"
        ws[f'A{row}'].font = SUBTITLE_FONT
        ws[f'B{row}'] = f"{proctor.omc:.1f} %"
        ws[f'B{row}'].font = DATA_FONT
        row += 1
        ws[f'A{row}'] = "Spesifikasi:"
        ws[f'A{row}'].font = SUBTITLE_FONT
        ws[f'B{row}'] = f"≥ {proctor.specification:.0f} %"
        ws[f'B{row}'].font = DATA_FONT
        row += 2
        
        # Hidden Spec for formulas
        ws['Z1'] = proctor.specification
        SPEC_REF = "$Z$1"

        # Results table with vertical merging
        table_start_row = row
        headers = ["No", "Tanggal", "Layer", "Patok", "Station", "Elevasi", "γd Lap.\n(gr/cm³)",
                   "γd max\n(gr/cm³)", "DoC (%)", "Status"]

        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col, value=header)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = CENTER
            cell.border = THIN_BORDER
        row += 1

        # trackers for merging
        group_no = 0
        last_date_patok = (None, None)
        merge_trackers = {
            1: {"start": row, "last_val": None}, # No
            2: {"start": row, "last_val": None}, # Tanggal
            4: {"start": row, "last_val": None}  # Patok
        }

        total_res = len(results)
        for i, r in enumerate(results, 1):
            # Clean date from time
            d_str = str(r.date)
            if " " in d_str:
                d_str = d_str.split(" ")[0]
            
            if (d_str, r.patok) != last_date_patok:
                group_no += 1
                last_date_patok = (d_str, r.patok)

            # Get relevant proctor max for this row
            row_max = r.max_dry_density_ref if r.max_dry_density_ref is not None else proctor.max_dry_density
            
            # Column mapping: G=7 (gd_lap), H=8 (gd_max), I=9 (DoC), J=10 (Status)
            doc_formula = f"=(G{row}/H{row})*100"
            status_formula = f'=IF(I{row}>={SPEC_REF}, "PASS ✓", "FAIL ✗")'

            row_data = [group_no, d_str, r.layer, r.patok, r.station, r.elevation,
                        r.dry_density_field, row_max, doc_formula, status_formula]

            is_pass = "PASS" in r.status
            for col_idx, val in enumerate(row_data, 1):
                cell = ws.cell(row=row, column=col_idx, value=val)
                cell.alignment = CENTER
                cell.border = THIN_BORDER
                if col_idx >= 7:
                    if col_idx == 7 or col_idx == 8: cell.number_format = '0.000'
                    if col_idx == 9: cell.number_format = '0.00'
                    cell.fill = PASS_FILL if is_pass else FAIL_FILL
                    cell.font = PASS_FONT if is_pass else FAIL_FONT
                else:
                    cell.font = DATA_FONT
            
            # --- Merging Logic ---
            for col_idx in [1, 2, 4]:
                curr_val = str(row_data[col_idx-1])
                tracker = merge_trackers[col_idx]
                if tracker["last_val"] is not None and curr_val != tracker["last_val"]:
                    if row - 1 > tracker["start"]:
                        ws.merge_cells(start_row=tracker["start"], start_column=col_idx, end_row=row-1, end_column=col_idx)
                    tracker["start"] = row
                tracker["last_val"] = curr_val
                
                if i == total_res: # Last row
                    if row > tracker["start"]:
                        ws.merge_cells(start_row=tracker["start"], start_column=col_idx, end_row=row, end_column=col_idx)

            row += 1

        data_end_row_captured = row - 1
        row += 1


        # Summary
        ws[f'A{row}'] = "RINGKASAN HASIL"
        ws[f'A{row}'].font = TITLE_FONT
        row += 1

        for label, val in [
            ("Total Titik Uji", len(results)),
            ("PASS", sum(1 for r in results if "PASS" in r.status)),
            ("FAIL", sum(1 for r in results if "FAIL" in r.status)),
            ("Pass Rate", f"{summary.get('pass_rate', 0):.1f} %"),
            ("Rata-rata γd", f"{summary.get('avg_dry_density', 0):.3f} gr/cm³"),
            ("Rata-rata DoC", f"{summary.get('avg_compaction', 0):.2f} %"),
            ("DoC Min / Max", f"{summary.get('min_compaction', 0):.2f} / {summary.get('max_compaction', 0):.2f} %"),
        ]:
            ws[f'A{row}'] = label
            ws[f'A{row}'].font = SUBTITLE_FONT
            ws[f'B{row}'] = val
            ws[f'B{row}'].font = DATA_FONT
            ws[f'A{row}'].border = THIN_BORDER
            ws[f'B{row}'].border = THIN_BORDER
            row += 1

        col_widths = [6, 14, 12, 16, 18, 12, 14, 14, 12, 12]
        for i, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        # Native Excel Charts (Dynamic)
        data_start_row = table_start_row
        data_end_row = data_end_row_captured

        
        if data_end_row > data_start_row:
            # Helper columns for target lines (Hidden)
            ws.cell(row=data_start_row, column=12).value = f"Target {proctor.specification}%"
            ws.cell(row=data_start_row, column=13).value = f"γd max {proctor.max_dry_density:.3f}"
            
            for r in range(data_start_row + 1, data_end_row + 1):
                ws.cell(row=r, column=12).value = proctor.specification
                ws.cell(row=r, column=13).value = proctor.max_dry_density
            
            # Common Category Axis (Station - Col E)
            cats = Reference(ws, min_col=5, min_row=data_start_row + 1, max_row=data_end_row)
            
            # 1. Degree of Compaction Chart
            chart1 = BarChart()
            chart1.style = 2  # Professional Light Style
            chart1.title = f"Degree of Compaction (%) - {sheet_title}"
            chart1.y_axis.title = "DoC (%)"
            chart1.x_axis.title = "Patok / Station"
            chart1.width = 24
            chart1.height = 10
            
            # Bar Series (Col I: DoC - index 9)
            doc_data = Reference(ws, min_col=9, min_row=data_start_row, max_row=data_end_row)
            chart1.add_data(doc_data, titles_from_data=True)
            chart1.set_categories(cats)
            
            # Target Line (95%) - Series Col L (index 12)
            line1 = LineChart()
            target_ref = Reference(ws, min_col=12, min_row=data_start_row, max_row=data_end_row)
            line1.add_data(target_ref, titles_from_data=True)
            s1 = line1.series[0]
            s1.graphicalProperties.line.solidFill = "FF0000"
            s1.graphicalProperties.line.width = 25000 # ~2pt
            
            chart1 += line1
            ws.add_chart(chart1, "M2")
            
            # 2. Density Comparison Chart
            chart2 = BarChart()
            chart2.style = 2
            chart2.title = f"Field Density vs Proctor Max - {sheet_title}"
            chart2.y_axis.title = "Dry Density (gr/cm³)"
            chart2.x_axis.title = "Patok / Station"
            chart2.width = 24
            chart2.height = 10
            
            # Bar Series (Col G: Field Density - index 7)
            dens_data = Reference(ws, min_col=7, min_row=data_start_row, max_row=data_end_row)
            chart2.add_data(dens_data, titles_from_data=True)
            chart2.set_categories(cats)
            
            # Proctor Max Line - Series Col M (index 13)
            line2 = LineChart()
            max_ref = Reference(ws, min_col=13, min_row=data_start_row, max_row=data_end_row)
            line2.add_data(max_ref, titles_from_data=True)
            s2 = line2.series[0]
            s2.graphicalProperties.line.solidFill = "FF9800"
            s2.graphicalProperties.line.width = 25000
            
            chart2 += line2
            ws.add_chart(chart2, "M22")
            
            # Hide helper columns
            ws.column_dimensions['L'].visible = False
            ws.column_dimensions['M'].visible = False

    if not wb.sheetnames:
        wb.create_sheet("Data Kosong")
        
    wb.save(filepath)
    return filepath


def get_sheet_names(filepath):
    """Return a list of sheet names in the Excel file."""
    try:
        wb = load_workbook(filepath, read_only=True)
        names = wb.sheetnames
        wb.close()
        return names
    except Exception:
        return []


def import_professional_summary(filepath, sheet_name):
    """
    Import data from the professional summary format shown in user's image.
    Returns (test_points, proctor, project_info).
    """
    wb = load_workbook(filepath, data_only=True)
    if sheet_name not in wb.sheetnames:
        return [], None, {}
    
    ws = wb[sheet_name]
    
    # --- Metadata Extraction ---
    # Row 9: Contractor (Col B), Contract No (Col J)
    raw_contractor = str(ws['B9'].value or "")
    contractor = raw_contractor
    if ":" in raw_contractor:
        contractor = raw_contractor.split(":", 1)[1].strip()
    
    # Row 10: Canal Name (Col C), Borrow Area (Col I)
    project_name = str(ws['C10'].value or "")
    if ":" in project_name:
        project_name = project_name.split(":", 1)[1].strip()
        
    loc_val = str(ws['I10'].value or "")
    if ":" in loc_val:
        location = loc_val.split(":", 1)[1].strip()
    else:
        location = loc_val
    
    project_info = {
        "nama_proyek": project_name,
        "lokasi": location,
        "kontraktor": contractor,
        "tanggal": "", 
        "sumber_borrow": location
    }
    
    test_points = []
    found_proctor_val = 0.0
    
    # --- Data Extraction starting Row 13 ---
    # Col B: No, Col D: Station, Col E: Elevation, Col F: Layer, Col H: Date, 
    # Col K: gamma_d_max, Col M: gamma_d_field
    
    for row_idx in range(13, ws.max_row + 1):
        sta_val = ws.cell(row=row_idx, column=4).value # Col D
        gd_field_val = ws.cell(row=row_idx, column=13).value # Col M
        
        # If both Station and Dry Density are empty, it's likely end of data
        if sta_val is None and gd_field_val is None:
            # Check if next few rows are also empty to be sure
            if row_idx > 20: # arbitrary limit to avoid hanging
                 break
            continue

        pt = TestPoint()
        pt.patok = str(ws.cell(row=row_idx, column=3).value or "") # Col C
        pt.station = str(sta_val or "")
        pt.elevation = str(ws.cell(row=row_idx, column=5).value or "") # Col E

        pt.layer = str(ws.cell(row=row_idx, column=6).value or "") # Col F
        
        # Handle Date (Col H)
        date_val = ws.cell(row=row_idx, column=8).value
        pt.date = str(date_val or "")
        
        # Proctor (Col K) - Store for each row
        try:
            val = ws.cell(row=row_idx, column=11).value
            if val is not None:
                gd_max = float(val)
                if gd_max > 0:
                    found_proctor_val = gd_max
            
            # Assign the row-specific proctor value
            if found_proctor_val > 0:
                pt.max_dry_density_ref = found_proctor_val
        except:
            pass
            
        # Field Density (Col M)
        try:
            pt.dry_density_field = float(gd_field_val or 0)
        except:
            pt.dry_density_field = 0
            
        # We only add if there's either a station or a density
        if pt.station or pt.dry_density_field > 0:
            test_points.append(pt)

    wb.close()
    
    proctor = ProctorReference(found_proctor_val if found_proctor_val > 0 else 1.65, 0, 95)
        
    return test_points, proctor, project_info
