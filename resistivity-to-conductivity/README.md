# Resistance / Resistivity (`R`, `ρ`) → Electrical Conductivity (`σ`) Converter & Curve Plotter

[![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/Kianmamdouhi/general-curve-digitizer/blob/main/resistivity-to-conductivity/conductivity_colab.ipynb)
![Back to Main Tool](https://img.shields.io/badge/Main%20Tool-General%20Curve%20Digitizer-blue)

A companion post-processing tool for the [General Scientific Curve Digitizer](../README.md). If your digitized Excel/CSV file (or experimental lab sheet) contains **electrical resistance (`R`)**, **volume resistivity (`ρ`)**, or **surface/sheet resistance (`R_s`)**, this module automatically **calculates electrical conductivity (`σ`)** in both `S/m` and `S/cm`, optionally converts filler `wt%` → `vol%` (`φ_f`), **plots the new conductivity curve**, and exports a formatted Excel workbook with live formulas and an embedded chart.

![Resistance/Resistivity to Conductivity Demo](conductivity_demo.png)

---

## Supported Input Types & Exact Formulas

| Input Quantity You Have | Required Geometry (if any) | Volume Resistivity (`ρ`) | Electrical Conductivity (`σ`, SI `S/m`) |
| --- | --- | --- | --- |
| **Volume Resistivity `ρ` (`Ω·cm`)** | None | `ρ [Ω·m] = 0.01 × ρ [Ω·cm]` | `σ [S/m] = 100 / ρ [Ω·cm]` (`σ [S/cm] = 1 / ρ`) |
| **Volume Resistivity `ρ` (`Ω·m`)** | None | `ρ [Ω·cm] = 100 × ρ [Ω·m]` | `σ [S/m] = 1 / ρ [Ω·m]` |
| **Log Resistivity `log₁₀(ρ)` or `ln(ρ)`** | None (auto-exponentiates first) | `ρ = 10^Y` or `ρ = e^Y` | `σ [S/m] = 100 / ρ [Ω·cm]` or `1 / ρ [Ω·m]` |
| **Electrical Resistance `R` (`Ω`)** | Sample length `L` & cross-sectional area `A` | `ρ [Ω·m] = R × (A / L)` | `σ [S/m] = L / (R × A)` |
| **Sheet / Surface Resistance `R_s` (`Ω/sq`)** | Film thickness `h` | `ρ [Ω·m] = R_s × h` | `σ [S/m] = 1 / (R_s × h)` |

### Optional Filler Loading Conversion (`wt%` → `vol%` / `φ_f`)
If your X-axis is filler **weight percent (`wt%`)**, supply filler density (`ρ_f`) and polymer matrix density (`ρ_m`) to automatically compute volume fraction (`φ_f`) and `vol%`:

    φ_f = w_f / [ w_f + (ρ_f / ρ_m) × (1 − w_f) ],   where w_f = wt% / 100

---

## Quick Start

### Option 1: Run in Google Colab (Recommended — Zero Install)
Click the blue **Open in Colab** badge at the top of this page and run the cells to upload your digitized `.xlsx` or `.csv` file, pick your `R`/`ρ` mode, inspect the newly plotted conductivity curve, and download the output Excel + PNG.

### Option 2: Run Locally (Python / VS Code / Terminal)

    cd general-curve-digitizer/resistivity-to-conductivity
    python resistivity_to_conductivity.py

### Option 3: Import Directly in Your Own Python Script

    from resistivity_to_conductivity import convert_file_to_conductivity

    df_out = convert_file_to_conductivity(
        input_path="PMMA_ATO_digitized.xlsx",
        sheet_name="Exact_XY_Clean",
        x_col="ATO_exact (wt%)",
        r_col="Rho_exact (Ohm*cm)",
        input_mode="rho_ohm_cm",      # options: rho_ohm_cm, rho_ohm_m, resistance_ohm, sheet_ohm_sq
        x_is_wt_pct=True,
        rho_filler=6.68,              # g/cm^3 (optional, only if x_is_wt_pct=True)
        rho_matrix=1.19,              # g/cm^3
        percolation_x=0.27,           # optional vertical marker on the new conductivity plot
        series_name="PMMA_ATO_Polydisperse"
    )

---

## Output Files Generated

1. **`<series>_conductivity.xlsx`** — Formatted 2-sheet Excel workbook:
   * `Conductivity_Data`: Input `X` and `R`/`ρ`, standardized `ρ (Ω·cm)` and `ρ (Ω·m)`, calculated **`σ (S/m)`**, **`σ (S/cm)`**, **`log₁₀(σ [S/m])`**, **`ln(σ [S/m])`**, optional `φ_f` & `vol%`, and an embedded conductivity scatter chart.
   * `Conversion_Summary`: Input mode, geometry (`L`, `A`, `h`), density ratio, and min/max conductivity stats.
2. **`<series>_conductivity.csv`** — Full-precision CSV table.
3. **`<series>_conductivity_curve.png`** — Publication-ready 2-panel comparison figure (`Input Resistance/Resistivity Curve` side-by-side with the `New Calculated Conductivity Curve`).
