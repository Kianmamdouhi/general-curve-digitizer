"""
Resistance / Resistivity (R, rho, R_s) -> Electrical Conductivity (sigma) Converter & Plotter
---------------------------------------------------------------------------------------------
Companion module to General Scientific Curve Digitizer.

Supports:
  1. Volume Resistivity rho in Ohm*cm   -> sigma [S/m] = 100 / rho
  2. Volume Resistivity rho in Ohm*m    -> sigma [S/m] = 1 / rho
  3. Electrical Resistance R in Ohm     -> sigma [S/m] = L / (R * A)
       (with sample length L and area A, OR width*thickness, OR circular diameter D)
  4. Surface / Sheet Resistance R_s     -> sigma [S/m] = 1 / (R_s * h)
       (with film thickness h)
  5. Optional pre-logged inputs (if column holds log10(R/rho) or ln(R/rho))
  6. Optional X conversion: wt% -> volume fraction (phi_f) & vol% using rho_f, rho_m

Outputs:
  - Formatted Excel workbook (.xlsx) with live summary & embedded conductivity scatter chart
  - CSV (.csv)
  - 2-panel comparison plot (.png): Original R/rho Curve vs. New Calculated Conductivity Curve
"""

import os
import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import ScatterChart, Reference, Series


UNIT_TO_METERS = {
    "m": 1.0,
    "cm": 1e-2,
    "mm": 1e-3,
    "um": 1e-6,
    "µm": 1e-6,
    "nm": 1e-9,
}


def length_to_m(val, unit="mm"):
    u = unit.strip().lower()
    if u not in UNIT_TO_METERS:
        raise ValueError(f"Unsupported length unit '{unit}'. Use one of: m, cm, mm, um, nm.")
    return float(val) * UNIT_TO_METERS[u]


def area_to_m2(val, unit="mm2"):
    u = unit.strip().lower().replace("^", "").replace("²", "2")
    mapping = {"m2": 1.0, "cm2": 1e-4, "mm2": 1e-6, "um2": 1e-12, "µm2": 1e-12}
    if u not in mapping:
        raise ValueError(f"Unsupported area unit '{unit}'. Use one of: m2, cm2, mm2, um2.")
    return float(val) * mapping[u]


def compute_conductivity_arrays(
    r_values,
    input_mode="rho_ohm_cm",
    value_transform="exact",
    length_m=None,
    area_m2=None,
    thickness_m=None,
):
    """
    Convert resistance or resistivity array to SI conductivity sigma (S/m) and
    standardized volume resistivity rho (Ohm*m and Ohm*cm).

    input_mode:
      - 'rho_ohm_cm'     : Volume resistivity in Ohm*cm
      - 'rho_ohm_m'      : Volume resistivity in Ohm*m
      - 'resistance_ohm' : Electrical resistance R in Ohm (requires length_m and area_m2)
      - 'sheet_ohm_sq'   : Sheet / surface resistance R_s in Ohm/sq (requires thickness_m)

    value_transform:
      - 'exact' : values are already raw R or rho
      - 'log10' : values are log10(R or rho) -> computes 10**val first
      - 'ln'    : values are ln(R or rho)    -> computes exp(val) first
    """
    raw = np.asarray(r_values, dtype=float)
    if value_transform == "log10":
        val = 10.0 ** raw
    elif value_transform == "ln":
        val = np.exp(raw)
    else:
        val = raw.copy()

    valid = np.isfinite(val) & (val > 0)
    safe_val = np.where(valid, val, np.nan)

    if input_mode == "rho_ohm_cm":
        rho_ohm_cm = safe_val
        rho_ohm_m = safe_val * 0.01
        sigma_S_m = 100.0 / safe_val
        formula_str = "sigma [S/m] = 100 / rho [Ohm*cm]"
    elif input_mode == "rho_ohm_m":
        rho_ohm_m = safe_val
        rho_ohm_cm = safe_val * 100.0
        sigma_S_m = 1.0 / safe_val
        formula_str = "sigma [S/m] = 1 / rho [Ohm*m]"
    elif input_mode == "resistance_ohm":
        if not (length_m and area_m2 and length_m > 0 and area_m2 > 0):
            raise ValueError("input_mode='resistance_ohm' requires positive length_m and area_m2.")
        rho_ohm_m = safe_val * (area_m2 / length_m)
        rho_ohm_cm = rho_ohm_m * 100.0
        sigma_S_m = length_m / (safe_val * area_m2)
        formula_str = f"sigma [S/m] = L / (R * A)  [L={length_m:.4g} m, A={area_m2:.4g} m^2]"
    elif input_mode == "sheet_ohm_sq":
        if not (thickness_m and thickness_m > 0):
            raise ValueError("input_mode='sheet_ohm_sq' requires positive thickness_m.")
        rho_ohm_m = safe_val * thickness_m
        rho_ohm_cm = rho_ohm_m * 100.0
        sigma_S_m = 1.0 / (safe_val * thickness_m)
        formula_str = f"sigma [S/m] = 1 / (R_s * h)  [h={thickness_m:.4g} m]"
    else:
        raise ValueError(f"Unknown input_mode '{input_mode}'.")

    sigma_S_cm = sigma_S_m / 100.0
    log10_sigma = np.where(np.isfinite(sigma_S_m) & (sigma_S_m > 0), np.log10(np.where(sigma_S_m > 0, sigma_S_m, 1.0)), np.nan)
    ln_sigma = np.where(np.isfinite(sigma_S_m) & (sigma_S_m > 0), np.log(np.where(sigma_S_m > 0, sigma_S_m, 1.0)), np.nan)
    return {
        "raw_exact_r": safe_val,
        "rho_ohm_cm": rho_ohm_cm,
        "rho_ohm_m": rho_ohm_m,
        "sigma_S_m": sigma_S_m,
        "sigma_S_cm": sigma_S_cm,
        "log10_sigma_S_m": log10_sigma,
        "ln_sigma_S_m": ln_sigma,
        "formula": formula_str,
    }


def wt_pct_to_vol(wt_pct, rho_filler, rho_matrix):
    w = np.asarray(wt_pct, dtype=float) / 100.0
    ratio = float(rho_filler) / float(rho_matrix)
    phi_f = w / (w + ratio * (1.0 - w))
    return phi_f, phi_f * 100.0, ratio


def _save_formatted_excel(df_out, meta_rows, xlsx_path, x_plot_col, y_plot_col, series_name):
    wb = Workbook()
    ws = wb.active
    ws.title = "Conductivity_Data"

    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    zebra_fill = PatternFill("solid", fgColor="F7F9FC")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=13, bold=True, color="1E3A5F")
    body_font = Font(name="Calibri", size=10.5, color="1F2937")
    bold_font = Font(name="Calibri", size=10.5, bold=True, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    n_cols = len(df_out.columns)
    ws["A1"] = f"Calculated Electrical Conductivity Dataset — {series_name}"
    ws["A1"].font = title_font
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(n_cols, 5))

    ws.append([])  # row 2 blank
    ws.append(list(df_out.columns))  # row 3 headers
    ws.row_dimensions[3].height = 24
    for c in range(1, n_cols + 1):
        cell = ws.cell(3, c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for r_i, row_vals in enumerate(df_out.itertuples(index=False), start=4):
        fill = zebra_fill if r_i % 2 == 0 else white_fill
        for c_i, val in enumerate(row_vals, start=1):
            cell = ws.cell(r_i, c_i, None if (isinstance(val, float) and not np.isfinite(val)) else val)
            cell.fill = fill
            col_name = df_out.columns[c_i - 1]
            cell.font = bold_font if ("Sigma_SI" in col_name or col_name == x_plot_col) else body_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if c_i == 1 else "right", vertical="center")
            if isinstance(val, (int, np.integer)):
                cell.number_format = "0"
            elif isinstance(val, (float, np.floating)) and np.isfinite(val):
                a = abs(val)
                cell.number_format = "0.000E+00" if (a != 0 and (a < 1e-3 or a >= 1e5)) else "0.0000"

    ws.freeze_panes = "A4"
    for c in range(1, n_cols + 1):
        col_letter = get_column_letter(c)
        best = max(len(str(df_out.columns[c - 1])) + 3, 14)
        ws.column_dimensions[col_letter].width = min(best, 34)

    # Embed scatter chart of log10(Sigma_SI) vs X
    if x_plot_col in df_out.columns and y_plot_col in df_out.columns and len(df_out) >= 2:
        x_idx = list(df_out.columns).index(x_plot_col) + 1
        y_idx = list(df_out.columns).index(y_plot_col) + 1
        chart = ScatterChart()
        chart.title = f"Calculated Conductivity Curve — {series_name}"
        chart.style = 13
        chart.x_axis.title = x_plot_col
        chart.y_axis.title = y_plot_col
        chart.width = 17
        chart.height = 10
        s = Series(
            Reference(ws, min_col=y_idx, min_row=4, max_row=3 + len(df_out)),
            Reference(ws, min_col=x_idx, min_row=4, max_row=3 + len(df_out)),
            title=series_name,
        )
        s.graphicalProperties.line.solidFill = "059669"
        s.marker.symbol = "square"
        chart.series.append(s)
        ws.add_chart(chart, f"A{len(df_out) + 6}")

    # Sheet 2: Conversion_Summary
    ws2 = wb.create_sheet("Conversion_Summary")
    ws2["A1"] = "Conversion Parameters & Summary Statistics"
    ws2["A1"].font = title_font
    ws2.merge_cells("A1:B1")
    ws2.append([])
    ws2.append(["Metric", "Value"])
    for c in (1, 2):
        cell = ws2.cell(3, c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.border = border
    for idx, (k, v) in enumerate(meta_rows, start=4):
        ws2.cell(idx, 1, k).font = bold_font
        ws2.cell(idx, 2, v).font = body_font
        for c in (1, 2):
            ws2.cell(idx, c).border = border
            ws2.cell(idx, c).fill = zebra_fill if idx % 2 == 0 else white_fill
    ws2.column_dimensions["A"].width = 34
    ws2.column_dimensions["B"].width = 58

    wb.save(xlsx_path)


def convert_file_to_conductivity(
    input_path,
    x_col,
    r_col,
    input_mode="rho_ohm_cm",
    value_transform="exact",
    sheet_name=0,
    header_row=0,
    length_m=None,
    area_m2=None,
    thickness_m=None,
    x_is_wt_pct=False,
    rho_filler=None,
    rho_matrix=None,
    percolation_x=None,
    series_name=None,
    out_dir=None,
    show_plot=True,
):
    """Read CSV/Excel file, calculate conductivity sigma, plot new curve, and export Excel + CSV + PNG."""
    ext = os.path.splitext(input_path)[1].lower()
    if ext in (".xlsx", ".xls"):
        df_in = pd.read_excel(input_path, sheet_name=sheet_name, header=header_row)
    else:
        df_in = pd.read_csv(input_path)

    if x_col not in df_in.columns:
        raise KeyError(f"X column '{x_col}' not found. Available: {list(df_in.columns)}")
    if r_col not in df_in.columns:
        raise KeyError(f"R/rho column '{r_col}' not found. Available: {list(df_in.columns)}")

    df_clean = df_in[[x_col, r_col]].dropna().copy()
    x_vals = pd.to_numeric(df_clean[x_col], errors="coerce").to_numpy(dtype=float)
    r_vals = pd.to_numeric(df_clean[r_col], errors="coerce").to_numpy(dtype=float)
    mask = np.isfinite(x_vals) & np.isfinite(r_vals)
    x_vals, r_vals = x_vals[mask], r_vals[mask]

    res = compute_conductivity_arrays(
        r_vals,
        input_mode=input_mode,
        value_transform=value_transform,
        length_m=length_m,
        area_m2=area_m2,
        thickness_m=thickness_m,
    )

    out_cols = {
        "Point_ID": np.arange(1, len(x_vals) + 1),
        f"Input_X ({x_col})": x_vals,
    }
    x_plot_vals = x_vals
    x_plot_col = f"Input_X ({x_col})"
    x_plot_label = x_col
    ratio_info = "N/A (X kept unchanged)"

    if x_is_wt_pct and rho_filler and rho_matrix:
        phi_f, vol_pct, ratio = wt_pct_to_vol(x_vals, rho_filler, rho_matrix)
        out_cols["phi_f (vol_frac)"] = phi_f
        out_cols["Filler_vol% (%)"] = vol_pct
        x_plot_vals = vol_pct
        x_plot_col = "Filler_vol% (%)"
        x_plot_label = "Filler Volume Fraction (vol%)"
        ratio_info = f"rho_f/rho_m = {rho_filler}/{rho_matrix} = {ratio:.4f}"

    out_cols.update({
        f"Input_R_or_Rho ({r_col})": r_vals,
        "Rho_vol (Ohm*cm)": res["rho_ohm_cm"],
        "Rho_vol (Ohm*m)": res["rho_ohm_m"],
        "Sigma_SI (S/m)": res["sigma_S_m"],
        "Sigma (S/cm)": res["sigma_S_cm"],
        "log10(Sigma_SI [S/m])": res["log10_sigma_S_m"],
        "ln(Sigma_SI [S/m])": res["ln_sigma_S_m"],
    })
    df_out = pd.DataFrame(out_cols)

    if not series_name:
        series_name = os.path.splitext(os.path.basename(input_path))[0]
    series_safe = re.sub(r'[<>:"/\\|?*]+', "_", series_name).strip() or "conductivity_output"
    save_dir = out_dir or os.path.dirname(os.path.abspath(input_path))

    csv_path = os.path.join(save_dir, f"{series_safe}_conductivity.csv")
    xlsx_path = os.path.join(save_dir, f"{series_safe}_conductivity.xlsx")
    png_path = os.path.join(save_dir, f"{series_safe}_conductivity_curve.png")

    df_out.to_csv(csv_path, index=False)

    sigma_valid = res["sigma_S_m"][np.isfinite(res["sigma_S_m"])]
    meta_rows = [
        ("Source File", os.path.basename(input_path)),
        ("Series Name", series_name),
        ("Number of Points", len(df_out)),
        ("Input Mode", f"{input_mode} (transform={value_transform})"),
        ("Formula Applied", res["formula"]),
        ("X-Axis Density Conversion", ratio_info),
        ("Min Conductivity (S/m)", f"{float(np.min(sigma_valid)):.4e}" if len(sigma_valid) else "N/A"),
        ("Max Conductivity (S/m)", f"{float(np.max(sigma_valid)):.4e}" if len(sigma_valid) else "N/A"),
        ("Span (Orders of Magnitude)", f"{np.log10(np.max(sigma_valid)/np.min(sigma_valid)):.2f} decades" if len(sigma_valid) and np.min(sigma_valid) > 0 else "N/A"),
    ]
    _save_formatted_excel(df_out, meta_rows, xlsx_path, x_plot_col, "log10(Sigma_SI [S/m])", series_name)

    # 2-Panel Comparison Plot: Original R/rho vs. New Conductivity Curve
    fig, axes = plt.subplots(1, 2, figsize=(13.8, 5.2), dpi=220)
    fig.patch.set_facecolor("white")

    # Panel 1: Original Input R / rho
    axes[0].plot(x_vals, res["raw_exact_r"], "o-", color="#1d4ed8", lw=2.0, ms=6)
    axes[0].set_yscale("log")
    axes[0].set_xlabel(x_col, fontsize=10.5, fontweight="bold")
    y1_lbl = {
        "rho_ohm_cm": "Volume Resistivity, ρ (Ω·cm)",
        "rho_ohm_m": "Volume Resistivity, ρ (Ω·m)",
        "resistance_ohm": "Electrical Resistance, R (Ω)",
        "sheet_ohm_sq": "Surface / Sheet Resistance, R_s (Ω/sq)",
    }[input_mode]
    axes[0].set_ylabel(y1_lbl, fontsize=10.5, fontweight="bold")
    axes[0].set_title("1. Input Resistance / Resistivity Curve", fontsize=11, fontweight="bold")
    axes[0].grid(True, which="both", ls="--", alpha=0.45)

    # Panel 2: New Calculated Conductivity Curve
    axes[1].plot(x_plot_vals, res["sigma_S_m"], "s-", color="#059669", lw=2.2, ms=6.5, label=series_name)
    if percolation_x is not None:
        axes[1].axvline(float(percolation_x), color="#dc2626", ls="--", lw=1.4, label=f"Percolation onset = {percolation_x:g}")
    axes[1].set_yscale("log")
    axes[1].set_xlabel(x_plot_label, fontsize=10.5, fontweight="bold")
    axes[1].set_ylabel("Calculated Conductivity, σ (S/m)", fontsize=10.5, fontweight="bold")
    axes[1].set_title(f"2. New Calculated Conductivity Curve\n({res['formula']})", fontsize=10.5, fontweight="bold")
    axes[1].grid(True, which="both", ls="--", alpha=0.45)
    axes[1].legend(loc="best", fontsize=9)

    plt.suptitle(f"Resistance/Resistivity → Electrical Conductivity — {series_name}", fontsize=12.5, fontweight="bold")
    plt.tight_layout()
    plt.savefig(png_path, dpi=220, bbox_inches="tight")
    if show_plot:
        plt.show()
    else:
        plt.close(fig)

    print(f"[Saved] Excel -> {xlsx_path}")
    print(f"[Saved] CSV   -> {csv_path}")
    print(f"[Saved] Plot  -> {png_path}")
    return df_out


def run_interactive_cli():
    print("=" * 70)
    print("  RESISTANCE / RESISTIVITY (R, rho, R_s) -> CONDUCTIVITY (sigma)")
    print("=" * 70)

    path = input("Enter path to your digitized Excel (.xlsx) or CSV (.csv) file: ").strip().strip('"').strip("'")
    if not os.path.exists(path):
        raise FileNotFoundError(f"File not found: {path}")

    sheet_name = 0
    if os.path.splitext(path)[1].lower() in (".xlsx", ".xls"):
        xls = pd.ExcelFile(path)
        print("\nAvailable sheets:")
        for i, s in enumerate(xls.sheet_names):
            print(f"  {i}) {s}")
        s_in = input("Select sheet number [0]: ").strip()
        sheet_name = int(s_in) if s_in else 0
        df_preview = pd.read_excel(path, sheet_name=sheet_name)
    else:
        df_preview = pd.read_csv(path)

    cols = list(df_preview.columns)
    print("\nAvailable columns:")
    for i, c in enumerate(cols):
        print(f"  {i}) {c}")

    x_col = cols[int(input("Select X-axis column index: ").strip())]
    r_col = cols[int(input("Select Resistance/Resistivity (R or rho) column index: ").strip())]

    print("\nWhat physical quantity is in that column?")
    print("  1) Volume Resistivity rho (Ohm*cm)    [default]")
    print("  2) Volume Resistivity rho (Ohm*m)")
    print("  3) Electrical Resistance R (Ohm)      [needs sample length L & area A]")
    print("  4) Surface / Sheet Resistance R_s     [needs film thickness h]")
    m_key = input("Select (1-4) [1]: ").strip() or "1"
    mode_map = {"1": "rho_ohm_cm", "2": "rho_ohm_m", "3": "resistance_ohm", "4": "sheet_ohm_sq"}
    input_mode = mode_map.get(m_key, "rho_ohm_cm")

    print("\nAre the numbers in that column exact values or already logged?")
    print("  1) Exact values [default]   2) Already log10(value)   3) Already ln(value)")
    t_key = input("Select (1-3) [1]: ").strip() or "1"
    value_transform = {"1": "exact", "2": "log10", "3": "ln"}.get(t_key, "exact")

    length_m = area_m2 = thickness_m = None
    if input_mode == "resistance_ohm":
        l_val = float(input("  Sample length L (distance between electrodes): "))
        l_u = input("  Length unit (m / cm / mm / um) [mm]: ").strip() or "mm"
        length_m = length_to_m(l_val, l_u)
        g_type = input("  Specify cross-sectional area by (1) Area A, (2) Width*Thickness, or (3) Circle Diameter? [1]: ").strip() or "1"
        if g_type == "2":
            w_val = float(input("    Width W: "))
            t_val = float(input("    Thickness h: "))
            wt_u = input("    Unit for W and h (m / cm / mm / um) [mm]: ").strip() or "mm"
            area_m2 = length_to_m(w_val, wt_u) * length_to_m(t_val, wt_u)
        elif g_type == "3":
            d_val = float(input("    Diameter D: "))
            d_u = input("    Unit for D (m / cm / mm / um) [mm]: ").strip() or "mm"
            d_m = length_to_m(d_val, d_u)
            area_m2 = np.pi * (d_m / 2.0) ** 2
        else:
            a_val = float(input("    Cross-sectional Area A: "))
            a_u = input("    Area unit (m2 / cm2 / mm2 / um2) [mm2]: ").strip() or "mm2"
            area_m2 = area_to_m2(a_val, a_u)
    elif input_mode == "sheet_ohm_sq":
        h_val = float(input("  Film thickness h: "))
        h_u = input("  Thickness unit (m / cm / mm / um / nm) [um]: ").strip() or "um"
        thickness_m = length_to_m(h_val, h_u)

    x_is_wt = input("\nConvert X from filler wt% to vol% (phi_f)? (y/N): ").strip().lower() == "y"
    rho_f = rho_m = None
    if x_is_wt:
        rho_f = float(input("  Filler density rho_f (g/cm^3): "))
        rho_m = float(input("  Matrix density rho_m (g/cm^3): "))

    pc_raw = input("Optional percolation marker X value on plot (leave blank to skip): ").strip()
    pc_val = float(pc_raw) if pc_raw else None
    series = input("Output series name [converted_curve]: ").strip() or "converted_curve"

    df_out = convert_file_to_conductivity(
        input_path=path,
        x_col=x_col,
        r_col=r_col,
        input_mode=input_mode,
        value_transform=value_transform,
        sheet_name=sheet_name,
        length_m=length_m,
        area_m2=area_m2,
        thickness_m=thickness_m,
        x_is_wt_pct=x_is_wt,
        rho_filler=rho_f,
        rho_matrix=rho_m,
        percolation_x=pc_val,
        series_name=series,
        show_plot=True,
    )
    print("\n" + df_out.to_string(index=False))


if __name__ == "__main__":
    run_interactive_cli()
