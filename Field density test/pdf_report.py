"""
PDF Report Generator for Field Density Test.
Supports rendering multiple layers separately. Data now includes Date.
"""

import os
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image,
    PageBreak, HRFlowable
)
from reportlab.lib.enums import TA_CENTER


def _get_styles():
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle('ReportTitle', parent=styles['Title'],
        fontName='Helvetica-Bold', fontSize=16,
        textColor=colors.HexColor('#1A3A5C'), alignment=TA_CENTER, spaceAfter=6))
    styles.add(ParagraphStyle('ReportSubtitle', parent=styles['Normal'],
        fontName='Helvetica', fontSize=11,
        textColor=colors.HexColor('#64748B'), alignment=TA_CENTER, spaceAfter=12))
    styles.add(ParagraphStyle('SectionHeader', parent=styles['Heading2'],
        fontName='Helvetica-Bold', fontSize=12,
        textColor=colors.HexColor('#1A3A5C'), spaceAfter=8, spaceBefore=12))
    return styles


def generate_pdf(filepath, results_by_layer, proctor, project_info=None):
    """
    Generate PDF grouped by layer.
    """
    doc = SimpleDocTemplate(filepath, pagesize=landscape(A4),
        leftMargin=1.5*cm, rightMargin=1.5*cm, topMargin=1.5*cm, bottomMargin=1.5*cm)

    styles = _get_styles()
    elements = []

    # Title
    elements.append(Paragraph("LAPORAN HASIL PENGUJIAN FIELD DENSITY TEST", styles['ReportTitle']))
    elements.append(Paragraph("Perbandingan γd Lapangan vs γd max Proctor", styles['ReportSubtitle']))
    elements.append(HRFlowable(width="100%", thickness=1.5,
        color=colors.HexColor('#1A3A5C'), spaceAfter=12))

    # Project info
    if project_info:
        elements.append(Paragraph("INFORMASI PROYEK", styles['SectionHeader']))
        info_data = [
            ["Nama Proyek", ": " + str(project_info.get("nama_proyek", "-")),
             "Tgl Laporan", ": " + str(project_info.get("tanggal", "-"))],
            ["Lokasi", ": " + str(project_info.get("lokasi", "-")),
             "Kontraktor", ": " + str(project_info.get("kontraktor", "-"))],
            ["Sumber Borrow", ": " + str(project_info.get("sumber_borrow", "-")), "", ""],
        ]
        t = Table(info_data, colWidths=[4*cm, 8*cm, 4*cm, 8*cm])
        t.setStyle(TableStyle([
            ('FONTNAME', (0,0), (0,-1), 'Helvetica-Bold'),
            ('FONTNAME', (2,0), (2,-1), 'Helvetica-Bold'),
            ('FONTSIZE', (0,0), (-1,-1), 10),
            ('TEXTCOLOR', (0,0), (-1,-1), colors.HexColor('#333333')),
            ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ]))
        elements.append(t)
        elements.append(Spacer(1, 8))

    # Proctor reference
    elements.append(Paragraph("DATA PROCTOR", styles['SectionHeader']))
    cal_data = [
        ["γd max Proctor", f": {proctor.max_dry_density:.3f} gr/cm³",
         "Spesifikasi", f": ≥ {proctor.specification:.0f} %"],
        ["OMC", f": {proctor.omc:.1f} %", "", ""],
    ]
    t2 = Table(cal_data, colWidths=[4*cm, 8*cm, 4*cm, 8*cm])
    t2.setStyle(TableStyle([
        ('FONTNAME', (0,0), (0,-1), 'Helvetica-Bold'),
        ('FONTNAME', (2,0), (2,-1), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('TEXTCOLOR', (0,0), (-1,-1), colors.HexColor('#333333')),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
    ]))
    elements.append(t2)
    elements.append(Spacer(1, 12))

    # Render per Layer
    for i, (layer_name, data) in enumerate(results_by_layer.items()):
        if i > 0:
            elements.append(PageBreak())

        # Layer Header
        header_text = f"HASIL PENGUJIAN — {layer_name.upper() if layer_name else 'KESELURUHAN'}"
        elements.append(Paragraph(header_text, styles['SectionHeader']))

        # Results table - added "Tanggal" and "Patok"
        table_data = [["No", "Tanggal", "Patok", "Station", "Elevasi", "γd Lapangan\n(gr/cm³)",
                       "γd max Proctor\n(gr/cm³)", "DoC\n(%)", "Status"]]

        for idx, r in enumerate(data['results'], 1):
            # Clean date from time
            d_str = str(r.date)
            if " " in d_str:
                d_str = d_str.split(" ")[0]
                
            # Use specific proctor max for this row if available
            row_max = r.max_dry_density_ref if r.max_dry_density_ref is not None else proctor.max_dry_density
            
            table_data.append([
                str(idx), d_str, r.patok, r.station, r.elevation,
                f"{r.dry_density_field:.3f}",
                f"{row_max:.3f}",
                f"{r.degree_of_compaction:.2f}", r.status
            ])

        col_widths = [1*cm, 2.5*cm, 3.2*cm, 4*cm, 2.5*cm, 3.4*cm, 3.4*cm, 2.5*cm, 2.5*cm]
        result_table = Table(table_data, colWidths=col_widths, repeatRows=1)


        ts = [
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1A3A5C')),
            ('TEXTCOLOR', (0,0), (-1,0), colors.white),
            ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
            ('FONTSIZE', (0,0), (-1,0), 9),
            ('FONTSIZE', (0,1), (-1,-1), 9),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#cccccc')),
            ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor('#f5f5f5')]),
            ('TOPPADDING', (0,0), (-1,-1), 4),
            ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ]

        for idx, r in enumerate(data['results'], 1):
            is_pass = "PASS" in r.status
            bg = colors.HexColor('#DCFCE7') if is_pass else colors.HexColor('#FEE2E2')
            fg = colors.HexColor('#059669') if is_pass else colors.HexColor('#DC2626')
            ts.append(('BACKGROUND', (7,idx), (8,idx), bg))
            ts.append(('TEXTCOLOR', (7,idx), (8,idx), fg))
            ts.append(('FONTNAME', (7,idx), (8,idx), 'Helvetica-Bold'))


        result_table.setStyle(TableStyle(ts))
        elements.append(result_table)
        elements.append(Spacer(1, 12))

        # Summary
        s = data['summary']
        sum_data = [
            ["Total Titik Uji", str(s['total_points']),
             "Rata-rata γd", f"{s['avg_dry_density']:.3f} gr/cm³"],
            ["PASS", str(s['pass_count']),
             "Rata-rata DoC", f"{s['avg_compaction']:.2f} %"],
            ["FAIL", str(s['fail_count']),
             "DoC Min / Max", f"{s['min_compaction']:.2f} / {s['max_compaction']:.2f} %"],
            ["Pass Rate", f"{s['pass_rate']:.1f} %", "", ""],
        ]
        st = Table(sum_data, colWidths=[4*cm, 5*cm, 4*cm, 8*cm])
        st.setStyle(TableStyle([
            ('FONTNAME', (0,0), (0,-1), 'Helvetica-Bold'),
            ('FONTNAME', (2,0), (2,-1), 'Helvetica-Bold'),
            ('FONTSIZE', (0,0), (-1,-1), 10),
            ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#dddddd')),
            ('TOPPADDING', (0,0), (-1,-1), 4),
            ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ]))
        elements.append(st)

        # Charts
        chart_path = data.get('comp_chart')
        density_chart_path = data.get('dens_chart')

        if chart_path and os.path.exists(chart_path) and density_chart_path and os.path.exists(density_chart_path):
            elements.append(Spacer(1, 16))
            elements.append(Image(chart_path, width=17*cm, height=8.5*cm))
            elements.append(Spacer(1, 8))
            elements.append(Image(density_chart_path, width=17*cm, height=8.5*cm))

    # Signatures
    elements.append(Spacer(1, 30))
    sig = [["Diuji oleh,","","Disetujui oleh,"],["","",""],["","",""],["","",""],
           ["(.........................)","","(.........................)"],
           ["Teknisi Lapangan","","Project Manager"]]
    sig_t = Table(sig, colWidths=[8*cm, 6*cm, 8*cm])
    sig_t.setStyle(TableStyle([
        ('ALIGN',(0,0),(-1,-1),'CENTER'),
        ('FONTSIZE',(0,0),(-1,-1),10),
        ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),
    ]))
    elements.append(sig_t)

    doc.build(elements)
    return filepath
