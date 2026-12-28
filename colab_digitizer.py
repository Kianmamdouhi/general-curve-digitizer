# General Scientific Curve Digitizer

[![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/Kianmamdouhi/general-curve-digitizer/blob/main/demo.ipynb)
![Python](https://img.shields.io/badge/Python-3.9%2B-blue)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)
![Output](https://img.shields.io/badge/Export-Excel%20%7C%20CSV%20%7C%20QC%20Plot-green)

A fast, interactive **Python & Google Colab** curve digitizer for extracting exact numerical `(X, Y)` datasets from published scientific figures—supporting **linear, log<sub>10</sub>, ln, exp, reciprocal (k/x), and custom-base log<sub>b</sub>** axes, with one-click auto-detection, mathematical back-projection validation, and 4-sheet Excel export.

![General Curve Digitizer QC Validation](demo.png)

---

## Why Use This Instead of Web Digitizers?

* **Handles every scientific axis scale automatically:** Supports both true logarithmic/exponential tick spacing and pre-transformed axes (`log₁₀(x)`, `ln(x)`, `exp(x)`, or Arrhenius `1000/T`)—automatically recovering **exact untransformed values** alongside `log₁₀`, `ln`, and `exp` columns in Excel.
* **Tilt- and skew-safe 2D calibration:** Oblique-basis vector calibration compensates automatically for rotated or slightly skewed PDF screenshots.
* **One-click auto-extraction + live editing:** Click a single marker or curve pixel to detect the entire series, tune color tolerance live, left-click to add, or right-click to delete.
* **Built-in double-check validation:** Computes round-trip pixel back-projection error (`~0 px`), optionally verifies accuracy against a known table/text value from the paper, and generates a **3-panel QC validation figure** overlaying your digitized points directly onto the original plot.

---

## Supported Axis Scales & Transforms

| Mode | Axis Appearance in Paper | Recovery Formula (`exact`) |
| --- | --- | --- |
| **Linear** | Evenly spaced ticks (`0, 5, 10`) | `x = tick` |
| **Log<sub>10</sub> ticks** | Decade-spaced ticks (`0.01, 0.1, 1, 10`) | `x = tick` |
| **Already log<sub>10</sub>(x)** | Even ticks showing `log₁₀(x)` (`-2, 0, 2`) | `x = 10^(tick)` |
| **Natural log (ln) ticks** | `ln`-spaced ticks (`1, e, e²`) | `x = tick` |
| **Already ln(x)** | Even ticks showing `ln(x)` (`0, 1, 2`) | `x = exp(tick)` |
| **Already exp(x)** | Even ticks showing `exp(x)` (`1, 7.39, 20.09`) | `x = ln(tick)` |
| **Exp-spaced ticks** | Ticks labeled `x`, spaced proportionally to `eˣ` | `x = tick` |
| **Reciprocal (`k/x`)** | Even ticks showing `1/T` or `1000/T` | `x = k / tick` |
| **Custom-base log<sub>b</sub>** | Spaced by `log_b` or pre-logged `log_b(x)` | `x = tick` or `x = b^(tick)` |

---

## Quick Start

### Option 1: Run in Google Colab (Recommended — Zero Install)
Click the blue **Open in Colab** badge at the top of this page and run **Cell 1** and **Cell 2** to upload any cropped plot, calibrate using the 4× zoom loupe, auto-extract points, and download the 4-sheet Excel (`.xlsx`) workbook and 3-panel QC figure directly in your browser.

### Option 2: Run Locally (Desktop Python / VS Code / Terminal)
```bash
git clone [https://github.com/Kianmamdouhi/general-curve-digitizer.git](https://github.com/Kianmamdouhi/general-curve-digitizer.git)
cd general-curve-digitizer
pip install -r requirements.txt
python general_curve_digitizer.py
```
*(If running inside local Jupyter Notebook/Lab, run `%matplotlib tk` or `%matplotlib qt` in a cell first so interactive zoom/click windows open.)*

---

## Step-by-Step Workflow

1. **Crop the figure** from a paper and save it as `.png` or `.jpg`.
2. **Configure X & Y axes** (name, unit, scale mode, and 2 reference ticks per axis—accepts `1e-12`, `10^-12`, `e^2`, `exp(1.5)`, `ln(10)`).
3. **Calibrate Axes (4 clicks):** Click the 4 reference ticks in order (`X1 → X2 → Y1 → Y2`).
4. **Extract Data:** Choose **Auto-Markers**, **Auto-Curve**, or **Manual Add/Edit**. For auto modes, click top-left and bottom-right inside the plot frame, then click 1 target marker/line pixel.
5. **Refine & Export:** Adjust color tolerance live, Left-click to add, Right-click to delete, optionally test against a known table anchor, and export **Excel (`.xlsx`)**, **CSV**, and the **3-panel QC figure**.

---

## Output Files

1. **`<series>_digitized.xlsx`** — Formatted 4-sheet Excel workbook:
   * `Exact_and_Transforms`: Plotted value, exact untransformed value, `log₁₀`, `ln`, and `exp` (plus `log_b` / `k/x` when selected) for both X and Y
   * `Exact_XY_Clean`: Clean 3-column table (`Point_ID`, `X_exact`, `Y_exact`)
   * `Raw_Pixels_Audit`: Clicked pixels vs. back-projected pixels and pixel error
   * `Calibration_QC`: Calibration ticks, tilt angle, monotonicity check, and optional anchor check
2. **`<series>_digitized.csv`** — Full floating-point CSV table
3. **`<series>_QC_validation.png`** — 3-panel visual proof (Direct Overlay | Original-Scale Reconstruction | Exact X–Y)

---

## License

Released under the [MIT License](LICENSE).
