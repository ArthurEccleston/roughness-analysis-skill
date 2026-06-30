"""
Roughness Data Analyzer

Reads a roughness measurement Excel file, extracts Ra and Rz values per sample,
computes mean / std with outlier removal, and saves results to:
  Desktop/粗糙度处理/YYYYMMDD_粗糙度处理.xlsx
"""

import sys
import os
import statistics
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill


def read_numeric_row(ws, row_num, start_col=2):
    """Read numeric values from a row starting at start_col, skipping '-' and blanks."""
    vals = []
    for col in range(start_col, ws.max_column + 1):
        v = ws.cell(row=row_num, column=col).value
        if v is None or str(v).strip() in ("-", "", "None"):
            continue
        try:
            vals.append(float(v))
        except (ValueError, TypeError):
            continue
    return vals


def remove_outliers(values):
    """
    Flag single most extreme outlier if it deviates >30% from the median.
    Only for n >= 3. Returns (cleaned, removed_indices).
    """
    if len(values) < 3:
        return values, []
    median = statistics.median(values)
    threshold = 0.30 * abs(median) if median != 0 else 0.01
    suspect = []
    for i, v in enumerate(values):
        dev = abs(v - median)
        if dev > threshold:
            suspect.append((i, v, dev))
    if not suspect:
        return values, []
    suspect.sort(key=lambda x: x[2], reverse=True)
    worst_idx = suspect[0][0]
    return [v for i, v in enumerate(values) if i != worst_idx], [(worst_idx, suspect[0][1])]


def parse_samples(ws):
    """Parse sample data from a worksheet. Returns list of dicts."""
    samples = []
    row = 2  # Skip row 1 (date)
    while row <= ws.max_row:
        sample_id = ws.cell(row=row, column=1).value
        if sample_id is None or str(sample_id).strip() in ("-", ""):
            row += 1
            continue
        try:
            sample_id = int(sample_id)
        except (ValueError, TypeError):
            row += 1
            continue

        ra_vals = read_numeric_row(ws, row)
        rz_vals = read_numeric_row(ws, row + 1) if row + 1 <= ws.max_row else []

        samples.append({
            "id": sample_id,
            "ra_raw": ra_vals,
            "rz_raw": rz_vals,
        })
        row += 2  # Next sample pair
    return samples


def style_header(ws, row, ncols):
    hf = Font(bold=True, size=11)
    hfill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    bd = Border(left=Side("thin"), right=Side("thin"), top=Side("thin"), bottom=Side("thin"))
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = hf
        cell.fill = hfill
        cell.border = bd
        cell.alignment = Alignment(horizontal="center")


def style_data(ws, start_row, end_row, ncols):
    bd = Border(left=Side("thin"), right=Side("thin"), top=Side("thin"), bottom=Side("thin"))
    for r in range(start_row, end_row + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = bd
            cell.alignment = Alignment(horizontal="center")


def main():
    if len(sys.argv) < 2:
        print("Usage: python analyze_roughness.py <excel_file>")
        sys.exit(1)

    src = Path(sys.argv[1])
    if not src.is_file():
        print(f"ERROR: '{src}' not found.")
        sys.exit(1)

    wb_in = load_workbook(src, data_only=True)

    # Collect all samples across all sheets
    all_samples = []
    for ws in wb_in.worksheets:
        samples = parse_samples(ws)
        all_samples.extend(samples)
        if samples:
            print(f"Sheet '{ws.title}': {len(samples)} samples")

    if not all_samples:
        print("No samples found.")
        sys.exit(0)

    print(f"\nTotal: {len(all_samples)} samples\n")

    # Output directory
    out_dir = Path.home() / "Desktop" / "粗糙度处理"
    out_dir.mkdir(parents=True, exist_ok=True)

    date_str = datetime.now().strftime("%Y%m%d")
    base = f"{date_str}_粗糙度处理"
    out_path = out_dir / f"{base}.xlsx"
    counter = 1
    while out_path.exists():
        counter += 1
        out_path = out_dir / f"{base}({counter}).xlsx"

    # Build output workbook
    out_wb = Workbook()

    # ---- Sheet 1: 原始数据明细 ----
    ws1 = out_wb.active
    ws1.title = "原始数据明细"
    h1 = ["样品编号", "Ra测量数", "Ra原始值", "Ra均值", "Ra标准差", "Ra异常值",
           "Rz测量数", "Rz原始值", "Rz均值", "Rz标准差", "Rz异常值"]
    for c, h in enumerate(h1, 1):
        ws1.cell(row=1, column=c, value=h)
    style_header(ws1, 1, len(h1))

    # ---- Sheet 2: 统计汇总 ----
    ws2 = out_wb.create_sheet("统计汇总")
    h2 = ["样品编号", "Ra有效数", "Ra均值", "Ra标准差",
           "Rz有效数", "Rz均值", "Rz标准差", "异常值明细"]
    for c, h in enumerate(h2, 1):
        ws2.cell(row=1, column=c, value=h)
    style_header(ws2, 1, len(h2))

    note_font = Font(color="FF0000", size=10)
    r1 = 2
    r2 = 2

    for s in all_samples:
        sid = s["id"]
        ra_raw = s["ra_raw"]
        rz_raw = s["rz_raw"]

        # Ra stats
        ra_clean, ra_removed = remove_outliers(ra_raw)
        ra_mean = round(statistics.mean(ra_clean), 4) if ra_clean else "-"
        ra_std = round(statistics.stdev(ra_clean), 4) if len(ra_clean) >= 2 else "-"
        ra_out = "; ".join(f"#{i+1}={v:.4f}" for i, v in ra_removed) if ra_removed else "无"

        # Rz stats
        rz_clean, rz_removed = remove_outliers(rz_raw)
        rz_mean = round(statistics.mean(rz_clean), 4) if rz_clean else "-"
        rz_std = round(statistics.stdev(rz_clean), 4) if len(rz_clean) >= 2 else "-"
        rz_out = "; ".join(f"#{i+1}={v:.4f}" for i, v in rz_removed) if rz_removed else "无"

        print(f"Sample {sid}: Ra={ra_mean}±{ra_std} (n={len(ra_clean)})"
              f"{' *' + ra_out if ra_removed else ''}"
              f" | Rz={rz_mean}±{rz_std} (n={len(rz_clean)})"
              f"{' *' + rz_out if rz_removed else ''}")

        # Sheet 1
        ws1.cell(row=r1, column=1, value=sid)
        ws1.cell(row=r1, column=2, value=len(ra_raw))
        ws1.cell(row=r1, column=3, value=", ".join(f"{v:.4f}" for v in ra_raw))
        ws1.cell(row=r1, column=4, value=ra_mean)
        ws1.cell(row=r1, column=5, value=ra_std)
        c6 = ws1.cell(row=r1, column=6, value=ra_out)
        if ra_removed:
            c6.font = note_font
        ws1.cell(row=r1, column=7, value=len(rz_raw))
        ws1.cell(row=r1, column=8, value=", ".join(f"{v:.4f}" for v in rz_raw))
        ws1.cell(row=r1, column=9, value=rz_mean)
        ws1.cell(row=r1, column=10, value=rz_std)
        c11 = ws1.cell(row=r1, column=11, value=rz_out)
        if rz_removed:
            c11.font = note_font
        r1 += 1

        # Sheet 2
        notes = []
        if ra_removed:
            notes.append(f"Ra: {ra_out}")
        if rz_removed:
            notes.append(f"Rz: {rz_out}")

        ws2.cell(row=r2, column=1, value=sid)
        ws2.cell(row=r2, column=2, value=len(ra_clean))
        ws2.cell(row=r2, column=3, value=ra_mean)
        ws2.cell(row=r2, column=4, value=ra_std)
        ws2.cell(row=r2, column=5, value=len(rz_clean))
        ws2.cell(row=r2, column=6, value=rz_mean)
        ws2.cell(row=r2, column=7, value=rz_std)
        c8 = ws2.cell(row=r2, column=8, value="; ".join(notes) if notes else "无")
        if notes:
            c8.font = note_font
        r2 += 1

    style_data(ws1, 2, r1 - 1, len(h1))
    style_data(ws2, 2, r2 - 1, len(h2))

    for col, w in [("A", 10), ("B", 10), ("C", 55), ("D", 12), ("E", 12),
                    ("F", 28), ("G", 10), ("H", 55), ("I", 12), ("J", 12), ("K", 28)]:
        ws1.column_dimensions[col].width = w
    for col, w in [("A", 10), ("B", 10), ("C", 12), ("D", 12),
                    ("E", 10), ("F", 12), ("G", 12), ("H", 35)]:
        ws2.column_dimensions[col].width = w

    out_wb.save(str(out_path))
    print(f"\nDone. {len(all_samples)} samples processed.")
    print(f"Output: {out_path}")


if __name__ == "__main__":
    main()
