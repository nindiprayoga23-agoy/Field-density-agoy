"""Test script for dashboard export."""
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from excel_handler import export_to_excel
from calculator import ProctorReference, TestPoint, calculate_all

# Create test proctor
proctor = ProctorReference(1.65, 15.0, 95.0)

# Create test data
pts = []
test_data = [
    ('25-Mar-2026', 'Lapis 1', 'H16-H17', '0+846', '+2.50', 1.580),
    ('25-Mar-2026', 'Lapis 1', 'H16-H17', '0+819', '+2.50', 1.620),
    ('25-Mar-2026', 'Lapis 2', 'H16-H17', '0+798', '+3.00', 1.550),
    ('26-Mar-2026', 'Lapis 2', 'H16-H17', '0+790', '+3.00', 1.600),
    ('26-Mar-2026', 'Lapis 2', 'H16-H17', '0+790', '+2.50', 1.480),
]

for d, l, p, s, e, gd in test_data:
    pt = TestPoint()
    pt.date = d
    pt.layer = l
    pt.patok = p
    pt.station = s
    pt.elevation = e
    pt.dry_density_field = gd
    pt.max_dry_density_ref = 1.65
    pts.append(pt)

results, summary = calculate_all(pts, proctor)

# Group by layer
grouped = {}
grouped['Keseluruhan'] = {'results': results, 'summary': summary}
for layer in ['Lapis 1', 'Lapis 2']:
    lr = [r for r in results if r.layer == layer]
    _, ls = calculate_all(lr, proctor)
    grouped[layer] = {'results': lr, 'summary': ls}

project_info = {
    'nama_proyek': 'Proyek Jalan Tol Semarang-Demak',
    'lokasi': 'Semarang, Jawa Tengah',
    'kontraktor': 'PT ABC Konstruksi',
    'tanggal': '20-Apr-2026',
    'sumber_borrow': 'Quarry A, Ungaran'
}

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'test_dashboard_output.xlsx')
export_to_excel(out, grouped, proctor, project_info)
print(f'SUCCESS: Dashboard exported to {out}')
