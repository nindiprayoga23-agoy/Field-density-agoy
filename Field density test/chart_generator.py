"""
Chart Generator for Field Density Test Results.
Modern Light Theme.
"""

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import os
import tempfile


def create_compaction_chart(results, specification=95.0, save_path=None, title_suffix=""):
    """Bar chart of degree of compaction per test point."""
    if not results:
        return None

    plt.style.use('default')
    fig, ax = plt.subplots(figsize=(10, 5))
    fig.patch.set_facecolor('#FFFFFF')
    ax.set_facecolor('#F8F9FA')

    stations = [(f"{r.patok}\n{r.station}" if r.patok else r.station) if r.station else f"Titik {i+1}" for i, r in enumerate(results)]
    compactions = [r.degree_of_compaction for r in results]

    # Modern professional colors
    colors = ['#10b981' if c >= specification else '#ef4444' for c in compactions]

    bars = ax.bar(range(len(stations)), compactions, color=colors,
                  width=0.6, edgecolor='white', linewidth=1, alpha=0.8, zorder=3)

    for bar, val in zip(bars, compactions):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.5,
                f'{val:.1f}%', ha='center', va='bottom',
                color='#1f2937', fontsize=9, fontweight='bold')

    ax.axhline(y=specification, color='#f59e0b', linewidth=2,
               linestyle='--', label=f'Spesifikasi ({specification:.0f}%)', zorder=4)
    ax.axhline(y=100, color='#3b82f6', linewidth=1,
               linestyle=':', alpha=0.5, label='100%', zorder=4)

    ax.set_xlabel('Titik Uji / Station', color='#475569', fontsize=10, fontweight='bold')
    ax.set_ylabel('Degree of Compaction (%)', color='#475569', fontsize=10, fontweight='bold')
    
    title = 'HASIL PENGUJIAN FIELD DENSITY TEST'
    if title_suffix:
        title += f' — {title_suffix.upper()}'
    
    ax.set_title(title, color='#1e293b', fontsize=12, fontweight='bold', pad=20)

    ax.set_xticks(range(len(stations)))
    ax.set_xticklabels(stations, rotation=45, ha='right', color='#475569', fontsize=9)
    ax.tick_params(axis='y', colors='#475569', labelsize=9)

    if compactions:
        y_min = max(0, min(compactions) - 10)
        y_max = max(compactions) + 10
        ax.set_ylim(y_min, max(y_max, specification + 10))

    ax.yaxis.set_major_formatter(ticker.FormatStrFormatter('%.1f'))
    ax.grid(axis='y', alpha=0.3, color='#cbd5e1', linestyle='--', zorder=1)

    legend = ax.legend(loc='upper right', facecolor='white', edgecolor='#e2e8f0', fontsize=9)
    for t in legend.get_texts():
        t.set_color('#1f2937')

    for spine in ax.spines.values():
        spine.set_color('#e2e8f0')
        spine.set_linewidth(1)

    plt.tight_layout()

    if save_path is None:
        save_path = os.path.join(tempfile.gettempdir(), 'field_density_chart.png')
    fig.savefig(save_path, dpi=150, bbox_inches='tight', facecolor=fig.get_facecolor())
    plt.close(fig)
    return save_path


def create_density_comparison_chart(results, proctor_max, save_path=None, title_suffix=""):
    """Bar chart comparing field γd with Proctor γd max."""
    if not results:
        return None

    plt.style.use('default')
    fig, ax = plt.subplots(figsize=(10, 5))
    fig.patch.set_facecolor('#FFFFFF')
    ax.set_facecolor('#F8F9FA')

    stations = [(f"{r.patok}\n{r.station}" if r.patok else r.station) if r.station else f"Titik {i+1}" for i, r in enumerate(results)]
    densities = [r.dry_density_field for r in results]

    bars = ax.bar(range(len(stations)), densities, color='#3b82f6',
                  width=0.6, edgecolor='white', linewidth=1, alpha=0.8, zorder=3,
                  label='γd Lapangan')

    for bar, val in zip(bars, densities):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.005,
                f'{val:.3f}', ha='center', va='bottom',
                color='#1f2937', fontsize=9, fontweight='bold')

    ax.axhline(y=proctor_max, color='#f97316', linewidth=2,
               linestyle='--', label=f'γd max Proctor ({proctor_max:.3f} gr/cm³)', zorder=4)

    ax.set_xlabel('Titik Uji / Station', color='#475569', fontsize=10, fontweight='bold')
    ax.set_ylabel('Kepadatan Kering γd (gr/cm³)', color='#475569', fontsize=10, fontweight='bold')
    
    title = 'PERBANDINGAN γd LAPANGAN vs γd max PROCTOR'
    if title_suffix:
        title += f' — {title_suffix.upper()}'
    
    ax.set_title(title, color='#1e293b', fontsize=12, fontweight='bold', pad=20)

    ax.set_xticks(range(len(stations)))
    ax.set_xticklabels(stations, rotation=45, ha='right', color='#475569', fontsize=9)
    ax.tick_params(axis='y', colors='#475569', labelsize=9)
    ax.grid(axis='y', alpha=0.3, color='#cbd5e1', linestyle='--', zorder=1)

    legend = ax.legend(loc='upper right', facecolor='white', edgecolor='#e2e8f0', fontsize=9)
    for t in legend.get_texts():
        t.set_color('#1f2937')

    for spine in ax.spines.values():
        spine.set_color('#e2e8f0')
        spine.set_linewidth(1)

    plt.tight_layout()

    if save_path is None:
        save_path = os.path.join(tempfile.gettempdir(), 'density_comparison_chart.png')
    fig.savefig(save_path, dpi=150, bbox_inches='tight', facecolor=fig.get_facecolor())
    plt.close(fig)
    return save_path
