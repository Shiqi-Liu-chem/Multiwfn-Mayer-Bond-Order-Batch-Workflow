#!/usr/bin/env python3
"""
Automated Mayer Bond Order analysis using Multiwfn.
Usage: python mayer_bond_order.py <fchk_filename>

Place this script in the same directory as the fchk folder, or adjust paths.
Output: <fchk_basename>_Mayer_bond_order.xlsx in current directory.

Two sheets:
  1. "RawData"     - All bond orders with absolute value >= 0.05
  2. "Summary"     - Average Mayer bond order grouped by bond type (e.g., Cu-Cu, Cu-N)
"""

import sys
import os
import re
import subprocess
from collections import defaultdict

# ============ CONFIGURATION ============
# Path to Multiwfn.exe — modify this to match your setup.
# You can also set the MULTIWFN_EXE environment variable.
MULTIWFN_EXE = os.environ.get(
    "MULTIWFN_EXE",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "Multiwfn.exe"),
)

# Directory containing .fchk files. Modify or set FCHK_DIR env var.
FCHK_DIR = os.environ.get(
    "FCHK_DIR",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "fchk"),
)

# Current working directory (where Excel will be saved).
# Defaults to the directory of this script.
OUTPUT_DIR = os.environ.get(
    "OUTPUT_DIR",
    os.path.dirname(os.path.abspath(__file__)),
)
# =====================================


def run_multiwfn_mayer(fchk_path: str) -> str:
    """
    Run Multiwfn with the Mayer bond order analysis.
    Returns the captured stdout as a string.
    """
    # Input sequence:
    #   9  -> Bond order analysis
    #   1  -> Mayer bond order analysis
    #   n  -> Do NOT output bndmat.txt
    #   0  -> Return
    #   q  -> Exit
    input_str = "9\n1\nn\n0\nq\n"

    # Multiwfn must be run from its own directory (it looks for settings.ini etc.)
    multiwfn_dir = os.path.dirname(MULTIWFN_EXE)

    try:
        result = subprocess.run(
            [MULTIWFN_EXE, fchk_path],
            input=input_str,
            capture_output=True,
            text=True,
            cwd=multiwfn_dir,
            timeout=300,  # 5 min timeout
        )
        return result.stdout + result.stderr
    except subprocess.TimeoutExpired:
        print(f"ERROR: Multiwfn timed out (300s) for {fchk_path}")
        return ""
    except FileNotFoundError:
        print(f"ERROR: Multiwfn.exe not found at {MULTIWFN_EXE}")
        return ""


def parse_mayer_output(output: str) -> list[dict]:
    """
    Parse the Mayer bond order section from Multiwfn output.
    Returns a list of dicts with keys: index, atom1_idx, atom1_type,
    atom2_idx, atom2_type, bond_order, bond_type (e.g. "Cu-Cu").
    """
    # Find the bond order table
    # It starts after "Bond orders with absolute value >=  0.050000"
    # Each line: #   XX:    atom_idx(type)   atom_idx(type)    value
    # It ends at "Total valences and free valences defined by Mayer:"

    bond_lines = []
    in_section = False

    for line in output.splitlines():
        if "Bond orders with absolute value >=" in line:
            in_section = True
            continue
        if in_section:
            if "Total valences and free valences defined by Mayer:" in line:
                break
            stripped = line.strip()
            if stripped.startswith("#"):
                bond_lines.append(stripped)

    bonds = []
    # Pattern: #  <idx>:    <atom1_idx>(<type1>)    <atom2_idx>(<type2>)    <value>
    # Atom types may have trailing spaces (e.g., "N "), so match non-")" chars
    pattern = re.compile(
        r"#\s+(\d+):\s+(\d+)\(([^)]+)\)\s+(\d+)\(([^)]+)\)\s+([\d\.\-]+)"
    )

    for line in bond_lines:
        m = pattern.match(line)
        if m:
            idx = int(m.group(1))
            atom1_idx = int(m.group(2))
            atom1_type = m.group(3).strip()
            atom2_idx = int(m.group(4))
            atom2_type = m.group(5).strip()
            bond_order = float(m.group(6))

            # Normalize bond type: sort element types alphabetically
            # e.g. Cu-Cu stays Cu-Cu, but Cu-N and N-Cu both become Cu-N
            types = sorted([atom1_type, atom2_type])
            bond_type = f"{types[0]}-{types[1]}"

            bonds.append({
                "index": idx,
                "atom1_idx": atom1_idx,
                "atom1_type": atom1_type,
                "atom2_idx": atom2_idx,
                "atom2_type": atom2_type,
                "bond_order": bond_order,
                "bond_type": bond_type,
                "bond_pair": f"{atom1_type}({atom1_idx})-{atom2_type}({atom2_idx})",
            })

    return bonds


def cluster_bond_orders(values: list[float], rel_gap_threshold: float = 0.15) -> list[list[float]]:
    """
    Automatically cluster bond orders into subgroups based on relative gaps.

    Algorithm:
      1. Sort values ascending.
      2. Compute relative gap = (next - prev) / prev for each adjacent pair.
      3. Split where relative gap > rel_gap_threshold (default 15%).
      4. Return list of clusters (each cluster is a list of values).

    If all gaps are below threshold, all values belong to one cluster.
    """
    if len(values) <= 1:
        return [values]

    sorted_vals = sorted(values)
    clusters = []
    current_cluster = [sorted_vals[0]]

    for i in range(1, len(sorted_vals)):
        gap = sorted_vals[i] - sorted_vals[i - 1]
        rel_gap = gap / sorted_vals[i - 1] if sorted_vals[i - 1] != 0 else float("inf")

        if rel_gap > rel_gap_threshold:
            # Split: start a new cluster
            clusters.append(current_cluster)
            current_cluster = [sorted_vals[i]]
        else:
            current_cluster.append(sorted_vals[i])

    clusters.append(current_cluster)
    return clusters


def classify_bonds(bonds: list[dict], rel_gap_threshold: float = 0.15) -> list[dict]:
    """
    Assign each bond a refined bond type (e.g., Cu-Cu1, Cu-Cu2) by
    automatically clustering bond orders within each element pair.

    Returns a new list of bonds with updated "bond_type" field.
    """
    # Step 1: Group bonds by raw element pair
    by_elem = defaultdict(list)
    for b in bonds:
        raw_type = "-".join(sorted([b["atom1_type"], b["atom2_type"]]))
        by_elem[raw_type].append(b)

    # Step 2: For each raw type, cluster and label
    refined_bonds = []
    for raw_type in sorted(by_elem.keys()):
        group = by_elem[raw_type]
        values = [b["bond_order"] for b in group]
        clusters = cluster_bond_orders(values, rel_gap_threshold)

        if len(clusters) == 1:
            # Only one cluster → keep the raw type as-is
            for b in group:
                b["bond_type"] = raw_type
                refined_bonds.append(b)
        else:
            # Multiple clusters → label them raw_type + number
            # Sort clusters by their mean value descending (largest B.O. = 1)
            cluster_means = [(sum(c) / len(c), c) for c in clusters]
            cluster_means.sort(key=lambda x: x[0], reverse=True)

            assigned = set()
            for label_idx, (mean_val, cluster_vals) in enumerate(cluster_means, 1):
                label = f"{raw_type}{label_idx}"
                for b in group:
                    bid = b["index"]
                    if bid in assigned:
                        continue
                    for cv in cluster_vals:
                        if abs(b["bond_order"] - cv) < 1e-8:
                            b["bond_type"] = label
                            assigned.add(bid)
                            break

            refined_bonds.extend(group)

    return refined_bonds


def group_and_average(bonds: list[dict]) -> list[dict]:
    """
    Group bonds by refined bond_type (e.g., Cu-Cu1, Cu-Cu2) and compute
    average bond order. Also count how many bonds of each type.
    Returns a list of summary dicts sorted by bond_type.
    """
    groups = defaultdict(list)
    for b in bonds:
        groups[b["bond_type"]].append(b["bond_order"])

    summary = []
    for bond_type in sorted(groups.keys()):
        vals = groups[bond_type]
        summary.append({
            "bond_type": bond_type,
            "count": len(vals),
            "sum_bond_order": sum(vals),
            "average_bond_order": sum(vals) / len(vals),
            "min_bond_order": min(vals),
            "max_bond_order": max(vals),
        })
    return summary


def write_excel(bonds: list[dict], summary: list[dict], output_path: str):
    """
    Write raw data and summary to an Excel file using openpyxl.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    # ============ Sheet 1: Raw Data ============
    ws_raw = wb.active
    ws_raw.title = "RawData"

    # Header styling
    header_font = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    headers_raw = [
        "Index", "Bond Type", "Atom 1", "Atom 1 (Idx)",
        "Atom 2", "Atom 2 (Idx)", "Bond Pair", "Mayer Bond Order"
    ]

    for col, header in enumerate(headers_raw, 1):
        cell = ws_raw.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # Write data rows
    data_font = Font(name="Arial", size=10)
    data_alignment = Alignment(horizontal="center", vertical="center")

    for row_idx, b in enumerate(bonds, 2):
        values = [
            b["index"],
            b["bond_type"],
            b["atom1_type"],
            b["atom1_idx"],
            b["atom2_type"],
            b["atom2_idx"],
            b["bond_pair"],
            b["bond_order"],
        ]
        for col, val in enumerate(values, 1):
            cell = ws_raw.cell(row=row_idx, column=col, value=val)
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = thin_border

    # Format bond order column to 8 decimal places
    for row_idx in range(2, len(bonds) + 2):
        cell = ws_raw.cell(row=row_idx, column=8)
        cell.number_format = "0.00000000"

    # Auto-fit column widths
    col_widths_raw = [8, 14, 10, 14, 10, 14, 26, 20]
    for col, width in enumerate(col_widths_raw, 1):
        ws_raw.column_dimensions[get_column_letter(col)].width = width

    # Freeze header row
    ws_raw.freeze_panes = "A2"

    # ============ Sheet 2: Summary ============
    ws_summary = wb.create_sheet("Summary")

    headers_sum = [
        "Bond Type", "Count", "Sum Mayer Bond Order",
        "Average Mayer Bond Order", "Min Bond Order", "Max Bond Order"
    ]

    for col, header in enumerate(headers_sum, 1):
        cell = ws_summary.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # Write summary data
    for row_idx, s in enumerate(summary, 2):
        values = [
            s["bond_type"],
            s["count"],
            s["sum_bond_order"],
            s["average_bond_order"],
            s["min_bond_order"],
            s["max_bond_order"],
        ]
        for col, val in enumerate(values, 1):
            cell = ws_summary.cell(row=row_idx, column=col, value=val)
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = thin_border

    # Format bond order columns to 8 decimal places
    for row_idx in range(2, len(summary) + 2):
        for col in [3, 4, 5, 6]:
            cell = ws_summary.cell(row=row_idx, column=col)
            cell.number_format = "0.00000000"

    col_widths_sum = [14, 10, 22, 26, 20, 20]
    for col, width in enumerate(col_widths_sum, 1):
        ws_summary.column_dimensions[get_column_letter(col)].width = width

    # Freeze header row
    ws_summary.freeze_panes = "A2"

    # Add a second summary row: the grand average for each bond type
    # (placing it below with a blank row separator)
    last_row = len(summary) + 3
    ws_summary.cell(row=last_row, column=1, value="Total bonds analyzed:").font = Font(name="Arial", bold=True, size=10)
    ws_summary.cell(row=last_row, column=2, value=len(bonds)).font = data_font
    ws_summary.cell(row=last_row + 1, column=1, value="Total bond types:").font = Font(name="Arial", bold=True, size=10)
    ws_summary.cell(row=last_row + 1, column=2, value=len(summary)).font = data_font

    # Save
    wb.save(output_path)
    print(f"Excel file saved to: {output_path}")


def process_one(fchk_name: str):
    """Process a single fchk file and write the Excel output."""
    # Allow just the filename or full path
    if os.path.isabs(fchk_name) or "/" in fchk_name or "\\" in fchk_name:
        fchk_path = fchk_name
        fchk_name = os.path.basename(fchk_path)
    else:
        fchk_path = os.path.join(FCHK_DIR, fchk_name)

    if not os.path.isfile(fchk_path):
        print(f"ERROR: fchk file not found: {fchk_path}")
        return False

    basename = os.path.splitext(fchk_name)[0]
    output_excel = os.path.join(OUTPUT_DIR, f"{basename}_Mayer_bond_order.xlsx")

    print(f"\n{'='*60}")
    print(f"Processing: {fchk_path}")
    print(f"Output: {output_excel}")
    print(f"{'='*60}")

    # Step 1: Run Multiwfn
    print("Running Multiwfn Mayer bond order analysis...")
    output = run_multiwfn_mayer(fchk_path)

    # Step 2: Parse output
    print("Parsing bond order data...")
    bonds = parse_mayer_output(output)

    if not bonds:
        print("ERROR: No bond orders found in Multiwfn output!")
        print("--- Multiwfn output (last 30 lines) ---")
        lines = output.splitlines()
        for line in lines[-30:]:
            print(line)
        return False

    print(f"Found {len(bonds)} bond entries with |B.O.| >= 0.05")

    # Step 3: Auto-cluster bonds within each element pair
    print("Clustering bond types by order of magnitude...")
    bonds = classify_bonds(bonds)

    # Step 4: Group and average
    summary = group_and_average(bonds)

    print(f"\nBond type summary for {fchk_name}:")
    print("-" * 60)
    print(f"{'Bond Type':<14} {'Count':>6} {'Sum B.O.':>16} {'Avg B.O.':>16} {'Min B.O.':>16} {'Max B.O.':>16}")
    print("-" * 86)
    for s in summary:
        print(f"{s['bond_type']:<14} {s['count']:>6} {s['sum_bond_order']:>16.8f} {s['average_bond_order']:>16.8f} {s['min_bond_order']:>16.8f} {s['max_bond_order']:>16.8f}")
    print("-" * 86)

    # Step 5: Write Excel
    write_excel(bonds, summary, output_excel)
    return True


def main():
    if len(sys.argv) < 2:
        print("Usage: python mayer_bond_order.py <fchk_file1> [fchk_file2] [...]")
        print("Example: python mayer_bond_order.py L1A.fchk")
        print("Example: python mayer_bond_order.py L1A.fchk L2A.fchk L3A.fchk")
        sys.exit(1)

    fchk_files = sys.argv[1:]
    success = 0
    fail = 0

    for fchk in fchk_files:
        if process_one(fchk):
            success += 1
        else:
            fail += 1

    print(f"\n{'='*60}")
    print(f"Done. {success} succeeded, {fail} failed out of {len(fchk_files)} total.")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
