"""
Field Density Test Calculator (SNI 2828:2011)
Simplified: input γd lapangan directly, compare with Proctor γd max.
"""


class ProctorReference:
    """Stores Proctor test reference data."""

    def __init__(self, max_dry_density=0.0, omc=0.0, specification=95.0):
        self.max_dry_density = max_dry_density  # γd max (gr/cm³)
        self.omc = omc                          # Optimum Moisture Content (%)
        self.specification = specification      # Min. degree of compaction (%)


class TestPoint:
    """Represents a single field density test point."""

    def __init__(self, station="", elevation="", layer="", date="", patok=""):
        self.station = station
        self.elevation = elevation
        self.layer = layer
        self.date = date
        self.patok = patok
        
        # New: Specific Proctor Max for this point (overrides global if set)
        self.max_dry_density_ref = None 


        # Input — langsung dari hasil pengujian lapangan
        self.dry_density_field = 0.0            # γd lapangan (gr/cm³)

        # Calculated
        self.degree_of_compaction = 0.0         # DoC (%)
        self.status = ""                        # PASS / FAIL


def calculate_test_point(point, proctor):
    """
    Calculate degree of compaction for a single test point.
    DoC = (γd lapangan / γd max Proctor) × 100%
    """
    # Priority: Row-specific max_dry_density_ref, then proctor.max_dry_density
    ref_max = point.max_dry_density_ref if point.max_dry_density_ref is not None else proctor.max_dry_density
    
    if ref_max > 0:
        point.degree_of_compaction = (point.dry_density_field / ref_max) * 100
    else:
        point.degree_of_compaction = 0

    if point.degree_of_compaction >= proctor.specification:
        point.status = "PASS ✓"
    else:
        point.status = "FAIL ✗"

    return point


def calculate_all(test_points, proctor):
    """Calculate for all test points. Returns (results, summary)."""
    results = []
    for pt in test_points:
        results.append(calculate_test_point(pt, proctor))

    if results:
        densities = [r.dry_density_field for r in results]
        compactions = [r.degree_of_compaction for r in results]
        pass_count = sum(1 for r in results if "PASS" in r.status)

        summary = {
            "total_points": len(results),
            "pass_count": pass_count,
            "fail_count": len(results) - pass_count,
            "avg_dry_density": sum(densities) / len(densities),
            "min_dry_density": min(densities),
            "max_dry_density": max(densities),
            "avg_compaction": sum(compactions) / len(compactions),
            "min_compaction": min(compactions),
            "max_compaction": max(compactions),
            "pass_rate": (pass_count / len(results)) * 100,
        }
    else:
        summary = {
            "total_points": 0, "pass_count": 0, "fail_count": 0,
            "avg_dry_density": 0, "min_dry_density": 0, "max_dry_density": 0,
            "avg_compaction": 0, "min_compaction": 0, "max_compaction": 0,
            "pass_rate": 0,
        }

    return results, summary
