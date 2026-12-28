# General Scientific Curve Digitizer

[![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/Kianmamdouhi/general-curve-digitizer/blob/main/demo.ipynb)
![Python](https://img.shields.io/badge/Python-3.9%2B-blue)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)
![Output](https://img.shields.io/badge/Export-Excel%20%7C%20CSV%20%7C%20QC%20Plot-green)

A fast, interactive **Python & Google Colab** scientific curve digitizer for extracting **exact numerical `(X, Y)` parameters** from any published figure—supporting **linear, log<sub>10</sub>, ln, exp, reciprocal (k/x), and custom-base log<sub>b</sub>** axes, with one-click auto-detection, back-projection QC validation, and 4-sheet Excel export.

![General Curve Digitizer QC Validation](demo.png)

---

## Why Use This Instead of Standard Web Digitizers?

* **Calculates the exact parameter value on any axis scale:** Handles both logarithmic/exponential tick spacing and pre-transformed axes (`log₁₀(x)`, `ln(x)`, `exp(x)`, or `k/x`)—automatically exporting the **exact untransformed `(X, Y)` values** alongside `log₁₀`, `ln`, and `exp` columns in Excel.
* **Tilt- and skew-safe 2D oblique calibration:** Automatically compensates for slightly rotated or skewed PDF screenshots.
* **One-click auto-extraction + live editing:** Click a single marker or curve pixel to detect the entire series, tune color tolerance live, left-click to add overlapping points, or right-click to delete false positives.
* **Built-in double-check validation:** Computes round-trip pixel back-projection error (`~0 px`), optionally checks accuracy against a known value from the paper's text/table, and saves a **3-panel QC validation figure** comparing your extracted data directly against the original plot.

---

## Supported Axis Scales & Exact Recovery Formulas

| Mode | Axis Appearance in Paper | Exact Parameter Recovery |
| --- | --- | --- |
| **Linear** | Evenly spaced ticks (`0, 5, 10`) | `x = tick` |
| **Log<sub>10</sub> ticks** | Decade-spaced ticks (`0.01, 0.1, 1, 10`) | `x = tick` |
| **Already log<sub>10</sub>(x)** | Even ticks showing `log₁₀(x)` (`3, 5, ..., 19`) | `x = 10^(tick)` |
| **Natural log (ln) ticks** | `ln`-spaced ticks (`1, e, e²`) | `x = tick` |
| **Already ln(x)** | Even ticks showing `ln(x)` (`0, 1, 2`) | `x = exp(tick)` |
| **Already exp(x)** | Even ticks showing `exp(x)` (`1, 7.39, 20.09`) | `x = ln(tick)` |
| **Exp-spaced ticks** | Ticks labeled `x`, spaced proportionally to `eˣ` | `x = tick` |
| **Reciprocal (`k/x`)** | Even ticks showing `1/T` or `1000/T` | `x = k / tick` |
| **Custom-base log<sub>b</sub>** | Spaced by `log_b` or pre-logged `log_b(x)` | `x = tick` or `x = b^(tick)` |

---

## Quick Start

### Option 1: Run in Google Colab (Recommended — Zero Install)
Click the blue **Open in Colab** badge at the top of this page and run **Cell 1** and **Cell 2**. Upload any cropped plot image, set the X/Y axis scales, calibrate with the 4× zoom loupe, auto-extract points, and download the 4-sheet Excel (`.xlsx`) workbook and 3-panel QC figure directly in your browser.

### Option 2: Run Locally (Desktop Python / VS Code / Terminal)

    git clone https://github.com/Kianmamdouhi/general-curve-digitizer.git
    cd general-curve-digitizer
    pip install -r requirements.txt
    python general_curve_digitizer.py

*(If running inside local Jupyter Notebook/Lab, run `%matplotlib tk` or `%matplotlib qt` in a cell first so interactive zoom/click windows open.)*

---

## Step-by-Step Workflow

1. **Crop the figure** from any paper and save it as `.png` or `.jpg`.
2. **Configure X & Y axes** (name, unit, scale mode, and 2 reference ticks per axis—accepts `1e-12`, `10^-12`, `e^2`, `exp(1.5)`, `ln(10)`).
3. **Calibrate Axes (4 clicks):** Click the 4 reference ticks in order (`X1 → X2 → Y1 → Y2`).
4. **Extract Data:** Choose **Auto-Markers**, **Auto-Curve**, or **Manual Add/Edit**. For auto modes, click top-left and bottom-right inside the plot frame, then click 1 target marker/line pixel.
5. **Refine & Export:** Adjust color tolerance live, Left-click to add missed/overlapping points, Right-click to delete noise, optionally check a known table anchor, and export **Excel (`.xlsx`)**, **CSV**, and the **3-panel QC figure**.

---

## Output Files (Exact Parameter Extraction)

1. **`<series>_digitized.xlsx`** — Formatted 4-sheet Excel workbook:
   * `Exact_and_Transforms`: Plotted value, exact untransformed value, `log₁₀`, `ln`, and `exp` (plus `log_b` / `k/x` when selected) for both X and Y
   * `Exact_XY_Clean`: Clean 3-column table (`Point_ID`, `X_exact`, `Y_exact`)
   * `Raw_Pixels_Audit`: Clicked pixel coordinates vs. back-projected pixels and pixel error
   * `Calibration_QC`: Calibration ticks, tilt angle, monotonicity check, and optional paper anchor check
2. **`<series>_digitized.csv`** — Full floating-point CSV table
3. **`<series>_QC_validation.png`** — 3-panel visual proof (Direct Overlay | Original-Scale Reconstruction | Exact Untransformed X–Y)

---

## Optional Add-On: Resistance / Resistivity → Conductivity Converter & Curve Plotter

Have you digitized a **resistance (`R`)**, **volume resistivity (`ρ`)**, or **sheet resistance (`R_s`)** curve and now want to **calculate electrical conductivity (`σ`)** and **plot the new conductivity curve**?

Open the dedicated add-on module in this repository:
* **Folder & Guide:** [`resistivity-to-conductivity/`](resistivity-to-conductivity/)
* **1-Click Google Colab:** [![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/Kianmamdouhi/general-curve-digitizer/blob/main/resistivity-to-conductivity/conductivity_colab.ipynb)

---

## License

Released under the [MIT License](LICENSE).
