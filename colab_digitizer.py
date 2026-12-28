"""
General Scientific Curve Digitizer — Google Colab HTML5 Edition (colab_digitizer.py)
------------------------------------------------------------------------------------
Interactive browser-based digitizer for Google Colab and Jupyter:
  - Supports linear, log10, already log10, ln, already ln, already exp,
    exp-spaced ticks, reciprocal (k/x), and custom-base log_b axes.
  - 4x live crosshair zoom loupe + mouse-wheel zoom & Shift+drag pan.
  - Tilt- and skew-safe 2D oblique-basis calibration.
  - One-click Auto-Detect Markers, Auto-Trace Curve (with live tolerance slider),
    and Manual Click / Right-click Delete editing.
  - Direct browser downloads for CSV, Overlay PNG, 4-sheet formatted Excel (.xlsx),
    and high-resolution 3-panel Matplotlib QC validation PNG.
"""

import base64
import io
import json
import os
import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
from IPython.display import display, HTML, JSON

try:
    from google.colab import output as colab_output
    from google.colab import files as colab_files
    IN_COLAB = True
except ImportError:
    IN_COLAB = False


def _safe_log10(arr):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (a > 0)
    return np.where(valid, np.log10(np.where(valid, a, 1.0)), np.nan)


def _safe_ln(arr):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (a > 0)
    return np.where(valid, np.log(np.where(valid, a, 1.0)), np.nan)


def _safe_logb(arr, base):
    return _safe_ln(arr) / np.log(base)


def _safe_exp(arr):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (a <= 700.0)
    return np.where(valid, np.exp(np.clip(a, -745.0, 700.0)), np.nan)


def _safe_recip(arr, k=1.0):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (a != 0.0)
    return np.where(valid, k / np.where(valid, a, 1.0), np.nan)


def _build_axis_cols(axis_val, exact_val, cfg):
    name = cfg["name"]
    unit = cfg.get("unit", "")
    u_sfx = f" ({unit})" if unit else ""
    cols = {
        f"{name}_axis_as_plotted": axis_val,
        f"{name}_exact{u_sfx}": exact_val,
        f"log10({name}_exact)": _safe_log10(exact_val),
        f"ln({name}_exact)": _safe_ln(exact_val),
        f"exp({name}_exact)": _safe_exp(exact_val),
    }
    if cfg.get("base") is not None:
        b = float(cfg["base"])
        cols[f"log_{b:g}({name}_exact)"] = _safe_logb(exact_val, b)
    if cfg.get("k") is not None:
        k = float(cfg["k"])
        cols[f"{k:g}/{name}_exact"] = _safe_recip(exact_val, k=k)
    return cols


def _format_ws(ws, df):
    for c_idx, col_name in enumerate(df.columns, start=1):
        col_letter = ws.cell(row=1, column=c_idx).column_letter
        s = df[col_name]
        max_len = len(str(col_name))
        if pd.api.types.is_integer_dtype(s):
            num_fmt = "0"
        elif pd.api.types.is_float_dtype(s):
            nz = np.abs(s.to_numpy(dtype=float))
            nz = nz[np.isfinite(nz) & (nz > 0)]
            if len(nz) > 0 and (np.median(nz) < 1e-3 or np.median(nz) >= 1e5 or (nz.max() / nz.min() > 1e4)):
                num_fmt = "0.0000E+00"
            else:
                num_fmt = "0.00000"
        else:
            num_fmt = None
        for r_idx in range(2, len(df) + 2):
            cell = ws.cell(row=r_idx, column=c_idx)
            if num_fmt and cell.value is not None:
                cell.number_format = num_fmt
            max_len = max(max_len, len(str(cell.value or "")) if num_fmt is None else 13)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 14), 44)


def _apply_panel2_scale(ax, vals, cfg, is_x=True):
    mode = cfg["mode"]
    set_scale = ax.set_xscale if is_x else ax.set_yscale
    set_fmt = ax.xaxis.set_major_formatter if is_x else ax.yaxis.set_major_formatter
    if mode == "log10_ticks":
        set_scale("log", base=10)
        return vals
    if mode == "ln_ticks":
        set_scale("log", base=np.e)
        set_fmt(FuncFormatter(lambda v, _: f"{v:.3g}" if v > 0 else ""))
        return vals
    if mode == "logb_ticks":
        set_scale("log", base=float(cfg["base"]))
        set_fmt(FuncFormatter(lambda v, _: f"{v:.3g}" if v > 0 else ""))
        return vals
    if mode == "exp_ticks":
        set_fmt(FuncFormatter(lambda u, _: f"{np.log(u):.3g}" if u > 0 else ""))
        return _safe_exp(vals)
    return vals


LAST_EXPORT = {}


def _colab_export_callback(payload_json):
    try:
        data = json.loads(payload_json)
        series = re.sub(r'[<>:"/\\|?*]+', "_", data.get("series_name", "digitized_curve")).strip() or "digitized_curve"
        x_cfg = data["x_cfg"]
        y_cfg = data["y_cfg"]
        rows = data["rows"]
        cal = data["cal"]
        qc_meta = data["qc"]
        img_b64 = data["image_data_url"]

        n = len(rows)
        if n == 0:
            return JSON({"status": "error", "message": "No points to export."})

        ids = np.arange(1, n + 1)
        px_x = np.array([r["px_x"] for r in rows], dtype=float)
        px_y = np.array([r["px_y"] for r in rows], dtype=float)
        px_xb = np.array([r["px_x_back"] for r in rows], dtype=float)
        px_yb = np.array([r["px_y_back"] for r in rows], dtype=float)
        err_px = np.array([r["err_px"] for r in rows], dtype=float)
        x_axis = np.array([r["x_axis"] for r in rows], dtype=float)
        x_exact = np.array([r["x_exact"] for r in rows], dtype=float)
        y_axis = np.array([r["y_axis"] for r in rows], dtype=float)
        y_exact = np.array([r["y_exact"] for r in rows], dtype=float)

        x_cols = _build_axis_cols(x_axis, x_exact, x_cfg)
        y_cols = _build_axis_cols(y_axis, y_exact, y_cfg)
        x_exact_col = list(x_cols.keys())[1]
        y_exact_col = list(y_cols.keys())[1]

        df_main = pd.DataFrame({"Point_ID": ids, **x_cols, **y_cols})
        df_clean = df_main[["Point_ID", x_exact_col, y_exact_col]].copy()
        df_audit = pd.DataFrame({
            "Point_ID": ids,
            "px_x": px_x,
            "px_y": px_y,
            "px_x_backproj": px_xb,
            "px_y_backproj": px_yb,
            "backproj_err_px": err_px,
            f"{x_cfg['name']}_axis_as_plotted": x_axis,
            x_exact_col: x_exact,
            f"{y_cfg['name']}_axis_as_plotted": y_axis,
            y_exact_col: y_exact,
        })

        qc_rows = [
            {"Metric": "Series Name", "Value": series},
            {"Metric": "Points Extracted", "Value": n},
            {"Metric": "X Quantity / Unit / Scale", "Value": f"{x_cfg['name']} / {x_cfg['unit'] or '-'} / {x_cfg['mode']} (base={x_cfg['base']}, k={x_cfg['k']})"},
            {"Metric": "Y Quantity / Unit / Scale", "Value": f"{y_cfg['name']} / {y_cfg['unit'] or '-'} / {y_cfg['mode']} (base={y_cfg['base']}, k={y_cfg['k']})"},
            {"Metric": "X Calibration Ticks", "Value": f"{x_cfg['v1']:g} ({cal['x1'][0]:.1f},{cal['x1'][1]:.1f}) -> {x_cfg['v2']:g} ({cal['x2'][0]:.1f},{cal['x2'][1]:.1f})"},
            {"Metric": "Y Calibration Ticks", "Value": f"{y_cfg['v1']:g} ({cal['y1'][0]:.1f},{cal['y1'][1]:.1f}) -> {y_cfg['v2']:g} ({cal['y2'][0]:.1f},{cal['y2'][1]:.1f})"},
            {"Metric": "Axis Tilt (X / Y deg)", "Value": f"{qc_meta['x_tilt']:+.2f} / {qc_meta['y_tilt']:+.2f}"},
            {"Metric": "Max Round-Trip Back-Projection Err", "Value": f"{qc_meta['max_px_err']:.2e} px ({'PASS' if qc_meta['max_px_err'] < 1e-6 else 'CHECK'})"},
            {"Metric": "X Strictly Increasing?", "Value": str(bool(np.all(np.diff(x_exact) > 0)))},
        ]
        if qc_meta.get("anchor_summary"):
            qc_rows.append({"Metric": "Known Anchor QC Check", "Value": qc_meta["anchor_summary"]})
        df_qc = pd.DataFrame(qc_rows)

        csv_path = f"{series}_digitized.csv"
        xlsx_path = f"{series}_digitized.xlsx"
        qc_png_path = f"{series}_QC_validation.png"
        df_main.to_csv(csv_path, index=False)

        xlsx_buf = io.BytesIO()
        with pd.ExcelWriter(xlsx_buf, engine="openpyxl") as writer:
            df_main.to_excel(writer, sheet_name="Exact_and_Transforms", index=False)
            df_clean.to_excel(writer, sheet_name="Exact_XY_Clean", index=False)
            df_audit.to_excel(writer, sheet_name="Raw_Pixels_Audit", index=False)
            df_qc.to_excel(writer, sheet_name="Calibration_QC", index=False)
            _format_ws(writer.sheets["Exact_and_Transforms"], df_main)
            _format_ws(writer.sheets["Exact_XY_Clean"], df_clean)
            _format_ws(writer.sheets["Raw_Pixels_Audit"], df_audit)
            _format_ws(writer.sheets["Calibration_QC"], df_qc)

        xlsx_bytes = xlsx_buf.getvalue()
        with open(xlsx_path, "wb") as f_out:
            f_out.write(xlsx_bytes)

        img_bytes = base64.b64decode(img_b64.split(",", 1)[1])
        img_arr = plt.imread(io.BytesIO(img_bytes), format="png")

        fig, axes = plt.subplots(1, 3, figsize=(18.5, 5.6))
        axes[0].imshow(img_arr)
        axes[0].plot([cal["x1"][0], cal["x2"][0]], [cal["x1"][1], cal["x2"][1]], color="cyan", ls="--", lw=1.4, label="Calib axes")
        axes[0].plot([cal["y1"][0], cal["y2"][0]], [cal["y1"][1], cal["y2"][1]], color="cyan", ls="--", lw=1.4)
        axes[0].plot(px_xb, px_yb, color="red", lw=1.9, alpha=0.85, label="Reconstructed")
        axes[0].scatter(px_xb, px_yb, facecolors="none", edgecolors="lime", s=90, lw=1.8, label="Back-proj pts")
        for idx, (xb, yb) in enumerate(zip(px_xb, px_yb), start=1):
            axes[0].text(xb + 5, yb - 5, str(idx), color="yellow", fontsize=7.5, fontweight="bold",
                         bbox=dict(facecolor="black", alpha=0.55, pad=0.6))
        axes[0].set_title(f"1. Direct Overlay Check\n(Back-proj err = {qc_meta['max_px_err']:.1e} px)")
        axes[0].legend(loc="best", fontsize=8)
        axes[0].axis("off")

        x_p2 = _apply_panel2_scale(axes[1], x_axis, x_cfg, is_x=True)
        y_p2 = _apply_panel2_scale(axes[1], y_axis, y_cfg, is_x=False)
        axes[1].plot(x_p2, y_p2, "o-", color="navy", lw=1.8, ms=5.5)
        xu = f" ({x_cfg['unit']})" if x_cfg["unit"] else ""
        yu = f" ({y_cfg['unit']})" if y_cfg["unit"] else ""
        axes[1].set_xlabel(f"{x_cfg['name']}{xu} [{x_cfg['mode']}]")
        axes[1].set_ylabel(f"{y_cfg['name']}{yu} [{y_cfg['mode']}]")
        axes[1].set_title("2. Original-Scale Reconstruction\n(Compare shape vs. Panel 1)")
        axes[1].grid(True, which="both", ls="--", alpha=0.45)

        axes[2].plot(x_exact, y_exact, "s-", color="darkgreen", lw=1.8, ms=5.5)
        axes[2].set_xlabel(f"{x_cfg['name']} (exact){xu}")
        axes[2].set_ylabel(f"{y_cfg['name']} (exact){yu}")
        axes[2].set_title("3. Exact Untransformed Values\n(True physical X-Y data)")
        axes[2].grid(True, which="both", ls="--", alpha=0.45)

        plt.suptitle(f"General Curve Digitization QC — {series}", fontsize=13, fontweight="bold")
        plt.tight_layout()

        qc_buf = io.BytesIO()
        fig.savefig(qc_buf, format="png", dpi=220)
        plt.close(fig)
        qc_bytes = qc_buf.getvalue()
        with open(qc_png_path, "wb") as f_png:
            f_png.write(qc_bytes)

        LAST_EXPORT.clear()
        LAST_EXPORT.update({
            "series": series,
            "df_main": df_main,
            "df_clean": df_clean,
            "df_qc": df_qc,
            "xlsx_path": os.path.abspath(xlsx_path),
            "csv_path": os.path.abspath(csv_path),
            "qc_png_path": os.path.abspath(qc_png_path),
        })

        return JSON({
            "status": "ok",
            "xlsx_name": xlsx_path,
            "csv_name": csv_path,
            "qc_png_name": qc_png_path,
            "xlsx_b64": base64.b64encode(xlsx_bytes).decode("ascii"),
            "qc_png_b64": base64.b64encode(qc_bytes).decode("ascii"),
        })
    except Exception as exc:
        return JSON({"status": "error", "message": str(exc)})


def download_last_qc_plot():
    path = LAST_EXPORT.get("qc_png_path")
    if not path or not os.path.exists(path):
        print("No QC plot generated yet. Click 'Generate & Download Excel (.xlsx) + 3-Panel QC' first.")
        return
    if IN_COLAB:
        colab_files.download(path)
    else:
        print(f"Saved locally at: {path}")


HTML_APP = r"""
<style>
  #gcd-app { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; color: #1e293b; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 10px; padding: 14px; max-width: 1180px; }
  #gcd-app h3 { margin: 0 0 8px 0; font-size: 17px; color: #0f172a; }
  .gcd-card { background: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px 12px; margin-bottom: 10px; }
  .gcd-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(290px, 1fr)); gap: 10px; }
  .gcd-row { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 6px; }
  .gcd-field { display: flex; flex-direction: column; font-size: 12px; }
  .gcd-field label { font-weight: 600; color: #475569; margin-bottom: 2px; }
  .gcd-field input, .gcd-field select { padding: 5px 7px; border: 1px solid #cbd5e1; border-radius: 5px; font-size: 12.5px; background: #fff; color: #0f172a; }
  .gcd-btn { padding: 6px 11px; border-radius: 6px; border: 1px solid #cbd5e1; background: #f1f5f9; color: #0f172a; font-size: 12.5px; font-weight: 600; cursor: pointer; }
  .gcd-btn:hover { background: #e2e8f0; }
  .gcd-btn.primary { background: #2563eb; border-color: #1d4ed8; color: #fff; }
  .gcd-btn.primary:hover { background: #1d4ed8; }
  .gcd-btn.success { background: #059669; border-color: #047857; color: #fff; }
  .gcd-btn.success:hover { background: #047857; }
  .gcd-btn.danger { background: #dc2626; border-color: #b91c1c; color: #fff; }
  .gcd-btn.active { outline: 2px solid #0f172a; background: #dbeafe; border-color: #2563eb; color: #1e3a8a; }
  .gcd-status { background: #0f172a; color: #f8fafc; padding: 7px 12px; border-radius: 6px; font-size: 12.5px; font-weight: 500; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 6px; }
  .gcd-canvas-wrap { position: relative; width: 100%; height: 520px; overflow: hidden; background: #1e293b; border-radius: 8px; border: 1px solid #94a3b8; cursor: crosshair; user-select: none; }
  #gcd-canvas { display: block; width: 100%; height: 100%; }
  #gcd-loupe { position: absolute; right: 12px; bottom: 12px; width: 144px; height: 144px; border: 2px solid #38bdf8; border-radius: 8px; background: #0f172a; pointer-events: none; box-shadow: 0 4px 12px rgba(0,0,0,0.45); }
  .gcd-table-wrap { max-height: 250px; overflow: auto; border: 1px solid #e2e8f0; border-radius: 6px; }
  table.gcd-tbl { width: 100%; border-collapse: collapse; font-size: 11.5px; }
  table.gcd-tbl th, table.gcd-tbl td { border-bottom: 1px solid #e2e8f0; padding: 4px 7px; text-align: right; white-space: nowrap; }
  table.gcd-tbl th { background: #f1f5f9; position: sticky; top: 0; font-weight: 700; color: #334155; }
  .gcd-badge { display: inline-block; padding: 2px 7px; border-radius: 999px; font-size: 11px; font-weight: 700; background: #dcfce7; color: #166534; }
  .gcd-badge.warn { background: #fef3c7; color: #92400e; }
  #gcd-qc-img { max-width: 100%; border-radius: 6px; border: 1px solid #cbd5e1; margin-top: 8px; display: none; }
</style>

<div id="gcd-app">
  <h3>General Scientific Curve Digitizer (Google Colab HTML5 Edition)</h3>

  <div class="gcd-card">
    <div class="gcd-row">
      <div class="gcd-field">
        <label>1. Load Cropped Plot Image (PNG / JPG)</label>
        <input type="file" id="gcd-file" accept="image/*" />
      </div>
      <div class="gcd-field" style="flex:1; min-width:190px;">
        <label>Dataset / Series Name</label>
        <input type="text" id="gcd-series" value="curve_dataset" />
      </div>
    </div>

    <div class="gcd-grid">
      <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:6px; padding:8px;">
        <div style="font-weight:700; font-size:12.5px; margin-bottom:6px; color:#1d4ed8;">X-Axis Configuration</div>
        <div class="gcd-row">
          <div class="gcd-field" style="flex:1;"><label>Name</label><input id="x-name" value="X" /></div>
          <div class="gcd-field" style="width:95px;"><label>Unit</label><input id="x-unit" placeholder="e.g. wt%, s" /></div>
        </div>
        <div class="gcd-row">
          <div class="gcd-field" style="flex:1;">
            <label>Scale / Transform</label>
            <select id="x-mode">
              <option value="linear" selected>Linear (x)</option>
              <option value="log10_ticks">Log10-spaced ticks (0.1, 1, 10)</option>
              <option value="already_log10">Already log10(x) plotted linearly</option>
              <option value="ln_ticks">ln-spaced ticks (1, e, e^2)</option>
              <option value="already_ln">Already ln(x) plotted linearly</option>
              <option value="already_exp">Already exp(x) plotted linearly</option>
              <option value="exp_ticks">Exp-spaced ticks</option>
              <option value="reciprocal">Reciprocal k/x (e.g. 1000/T)</option>
              <option value="logb_ticks">Custom log_b ticks</option>
              <option value="already_logb">Already log_b(x) linearly</option>
            </select>
          </div>
          <div class="gcd-field" id="x-extra-wrap" style="width:76px; display:none;">
            <label id="x-extra-lbl">Base / k</label><input id="x-extra" value="2" />
          </div>
        </div>
        <div class="gcd-row">
          <div class="gcd-field" style="flex:1;"><label>X1 (left tick, e.g. 0, 1, 10^-2, e)</label><input id="x-v1" value="0" /></div>
          <div class="gcd-field" style="flex:1;"><label>X2 (right tick)</label><input id="x-v2" value="10" /></div>
        </div>
      </div>

      <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:6px; padding:8px;">
        <div style="font-weight:700; font-size:12.5px; margin-bottom:6px; color:#047857;">Y-Axis Configuration</div>
        <div class="gcd-row">
          <div class="gcd-field" style="flex:1;"><label>Name</label><input id="y-name" value="Y" /></div>
          <div class="gcd-field" style="width:95px;"><label>Unit</label><input id="y-unit" placeholder="e.g. S/cm, Pa" /></div>
        </div>
        <div class="gcd-row">
          <div class="gcd-field" style="flex:1;">
            <label>Scale / Transform</label>
            <select id="y-mode">
              <option value="linear" selected>Linear (y)</option>
              <option value="log10_ticks">Log10-spaced ticks (10^-10, 10^-2)</option>
              <option value="already_log10">Already log10(y) plotted linearly</option>
              <option value="ln_ticks">ln-spaced ticks (1, e, e^2)</option>
              <option value="already_ln">Already ln(y) plotted linearly</option>
              <option value="already_exp">Already exp(y) plotted linearly</option>
              <option value="exp_ticks">Exp-spaced ticks</option>
              <option value="reciprocal">Reciprocal k/y</option>
              <option value="logb_ticks">Custom log_b ticks</option>
              <option value="already_logb">Already log_b(y) linearly</option>
            </select>
          </div>
          <div class="gcd-field" id="y-extra-wrap" style="width:76px; display:none;">
            <label id="y-extra-lbl">Base / k</label><input id="y-extra" value="2" />
          </div>
        </div>
        <div class="gcd-row">
          <div class="gcd-field" style="flex:1;"><label>Y1 (bottom tick, e.g. 0, 10^-10)</label><input id="y-v1" value="0" /></div>
          <div class="gcd-field" style="flex:1;"><label>Y2 (top tick, e.g. 10, 10^-2)</label><input id="y-v2" value="10" /></div>
        </div>
      </div>
    </div>
  </div>

  <div class="gcd-card">
    <div class="gcd-row">
      <button class="gcd-btn primary" id="btn-cal">1. Calibrate Axes (4 clicks)</button>
      <button class="gcd-btn" id="btn-auto-markers">2A. Auto-Markers (Box + 1 click)</button>
      <button class="gcd-btn" id="btn-auto-curve">2B. Auto-Curve (Box + 1 click)</button>
      <button class="gcd-btn" id="btn-manual">2C. Manual Add / Edit</button>
      <button class="gcd-btn" id="btn-undo">Undo</button>
      <button class="gcd-btn danger" id="btn-clear-pts">Clear Points</button>
      <button class="gcd-btn" id="btn-reset-view">Reset Zoom</button>
    </div>
    <div class="gcd-row" style="font-size:12px;">
      <label><b>Color Tol:</b> <span id="tol-val">24</span>
        <input type="range" id="tol-slider" min="4" max="85" value="24" style="vertical-align:middle; width:110px;" />
      </label>
      <label><b>Curve Samples:</b>
        <input type="number" id="curve-samples" value="25" min="3" max="200" style="width:55px; padding:3px;" />
      </label>
      <label><input type="checkbox" id="chk-sortx" checked /> Sort by X</label>
      <span style="color:#64748b;">| <b>Wheel</b>=Zoom | <b>Shift+Drag</b>=Pan | <b>Right-Click</b>=Delete nearest pt</span>
    </div>

    <div class="gcd-status">
      <span id="gcd-msg">Load a cropped plot image above to begin.</span>
      <span id="gcd-qc-badges"></span>
    </div>

    <div class="gcd-canvas-wrap" id="gcd-wrap">
      <canvas id="gcd-canvas"></canvas>
      <canvas id="gcd-loupe" width="144" height="144"></canvas>
    </div>
  </div>

  <div class="gcd-card">
    <div class="gcd-row">
      <div class="gcd-field"><label>Optional Anchor QC: Known X (exact)</label><input id="anc-x" placeholder="e.g. 1.48" style="width:125px;" /></div>
      <div class="gcd-field"><label>Known Y (exact)</label><input id="anc-y" placeholder="e.g. 1.98e6" style="width:125px;" /></div>
      <button class="gcd-btn" id="btn-anchor" style="margin-top:15px;">Check Anchor Error</button>
      <span id="anc-result" style="font-size:12px; font-weight:600; color:#0f172a; margin-top:14px;"></span>
    </div>
    <div class="gcd-row" style="margin-top:8px;">
      <button class="gcd-btn success" id="btn-export-xlsx">Generate &amp; Download Excel (.xlsx) + 3-Panel QC</button>
      <button class="gcd-btn" id="btn-dl-qc-png" style="display:none;">Download 3-Panel QC PNG</button>
      <button class="gcd-btn" id="btn-dl-csv">Download CSV (Instant)</button>
      <button class="gcd-btn" id="btn-dl-overlay">Download Overlay PNG</button>
      <span id="export-status" style="font-size:12px; color:#047857; font-weight:600;"></span>
    </div>
    <img id="gcd-qc-img" alt="3-Panel QC Validation" />
  </div>

  <div class="gcd-card">
    <div style="font-weight:700; font-size:12.5px; margin-bottom:6px;">Live Calculated Table (Plotted Axis + Exact + log<sub>10</sub> + ln + exp)</div>
    <div class="gcd-table-wrap">
      <table class="gcd-tbl" id="gcd-tbl"><thead></thead><tbody></tbody></table>
    </div>
  </div>
</div>

<script>
(function() {
  const IN_COLAB = __IN_COLAB__;
  const canvas = document.getElementById("gcd-canvas");
  const ctx = canvas.getContext("2d");
  const loupe = document.getElementById("gcd-loupe");
  const lctx = loupe.getContext("2d");
  const wrap = document.getElementById("gcd-wrap");

  const srcCanvas = document.createElement("canvas");
  const sctx = srcCanvas.getContext("2d", { willReadFrequently: true });

  let img = null, imgDataUrl = null;
  let view = { scale: 1, ox: 0, oy: 0 };
  let isPanning = false, panStart = { x: 0, y: 0 }, viewStart = { ox: 0, oy: 0 };
  let toolMode = "idle", autoKind = "markers";
  let calPts = [], roiPts = [], seedPt = null, dataPts = [], lastRows = [];
  let lastQC = { x_tilt: 0, y_tilt: 0, max_px_err: 0, anchor_summary: "" };
  let lastQcPng = { b64: null, name: "QC_validation.png" };

  const $ = id => document.getElementById(id);
  function setMsg(txt) { $("gcd-msg").textContent = txt; }

  function parseExpr(raw) {
    let s = String(raw || "").trim().replace(/\s+/g, "").replace(/×/g, "*").replace(/[−–]/g, "-");
    s = s.replace(/(\d)[xX](?=10)/g, "$1*");
    if (!s) return NaN;
    if (s.toLowerCase() === "e") return Math.E;
    if (s.toLowerCase() === "pi" || s === "π") return Math.PI;
    let m;
    if ((m = s.match(/^exp\(([^)]+)\)$/i))) return Math.exp(parseExpr(m[1]));
    if ((m = s.match(/^ln\(([^)]+)\)$/i))) { const v = parseExpr(m[1]); return v > 0 ? Math.log(v) : NaN; }
    if ((m = s.match(/^log(?:10)?\(([^)]+)\)$/i))) { const v = parseExpr(m[1]); return v > 0 ? Math.log10(v) : NaN; }
    if ((m = s.match(/^([+-]?\d+(?:\.\d+)?)\*(e|E|\d+(?:\.\d+)?)(?:\^|\*\*)([+-]?\d+(?:\.\d+)?)$/))) {
      const base = m[2].toLowerCase() === "e" ? Math.E : parseFloat(m[2]);
      return parseFloat(m[1]) * Math.pow(base, parseFloat(m[3]));
    }
    if ((m = s.match(/^([+-]?)(e|E|\d+(?:\.\d+)?)(?:\^|\*\*)([+-]?\d+(?:\.\d+)?)$/))) {
      const sign = m[1] === "-" ? -1 : 1;
      const base = m[2].toLowerCase() === "e" ? Math.E : parseFloat(m[2]);
      return sign * Math.pow(base, parseFloat(m[3]));
    }
    return Number(s);
  }

  function safeLog10(v) { return (isFinite(v) && v > 0) ? Math.log10(v) : NaN; }
  function safeLn(v)    { return (isFinite(v) && v > 0) ? Math.log(v) : NaN; }
  function safeLogB(v, b) { return (isFinite(v) && v > 0 && isFinite(b) && b > 0 && b !== 1) ? Math.log(v) / Math.log(b) : NaN; }
  function safeExp(v)   { return (isFinite(v) && v <= 700) ? Math.exp(Math.max(v, -745)) : NaN; }
  function safePow10(v) { return (isFinite(v) && Math.abs(v) <= 300) ? Math.pow(10, v) : NaN; }
  function safePowB(v, b) { return safeExp(v * Math.log(b)); }
  function safeRecip(v, k) { return (isFinite(v) && v !== 0 && isFinite(k)) ? (k / v) : NaN; }

  function getAxisCfg(prefix) {
    const mode = $(prefix + "-mode").value;
    const extraVal = parseExpr($(prefix + "-extra").value);
    return {
      name: $(prefix + "-name").value.trim() || prefix.toUpperCase(),
      unit: $(prefix + "-unit").value.trim(),
      mode,
      base: (mode === "logb_ticks" || mode === "already_logb") ? extraVal : null,
      k: (mode === "reciprocal") ? extraVal : null,
      v1: parseExpr($(prefix + "-v1").value),
      v2: parseExpr($(prefix + "-v2").value),
    };
  }

  function tickToScreen(v, cfg) {
    if (cfg.mode === "log10_ticks") return safeLog10(v);
    if (cfg.mode === "ln_ticks") return safeLn(v);
    if (cfg.mode === "logb_ticks") return safeLogB(v, cfg.base);
    if (cfg.mode === "exp_ticks") return safeExp(v);
    return v;
  }

  function screenToTick(u, cfg) {
    if (cfg.mode === "log10_ticks") return safePow10(u);
    if (cfg.mode === "ln_ticks") return safeExp(u);
    if (cfg.mode === "logb_ticks") return safePowB(u, cfg.base);
    if (cfg.mode === "exp_ticks") return safeLn(u);
    return u;
  }

  function axisToExact(v, cfg) {
    if (cfg.mode === "already_log10") return safePow10(v);
    if (cfg.mode === "already_ln") return safeExp(v);
    if (cfg.mode === "already_exp") return safeLn(v);
    if (cfg.mode === "already_logb") return safePowB(v, cfg.base);
    if (cfg.mode === "reciprocal") return safeRecip(v, cfg.k);
    return v;
  }

  function updateExtraVisibility(prefix) {
    const mode = $(prefix + "-mode").value;
    const box = $(prefix + "-extra-wrap");
    const lbl = $(prefix + "-extra-lbl");
    if (mode === "logb_ticks" || mode === "already_logb") { box.style.display = "flex"; lbl.textContent = "Base b"; }
    else if (mode === "reciprocal") { box.style.display = "flex"; lbl.textContent = "Num k"; }
    else { box.style.display = "none"; }
    recomputeAndRender();
  }
  $("x-mode").addEventListener("change", () => updateExtraVisibility("x"));
  $("y-mode").addEventListener("change", () => updateExtraVisibility("y"));
  ["x-name","x-unit","x-v1","x-v2","x-extra","y-name","y-unit","y-v1","y-v2","y-extra","chk-sortx"].forEach(id => {
    $(id).addEventListener("change", recomputeAndRender);
  });

  function resizeCanvas() {
    const rect = wrap.getBoundingClientRect();
    canvas.width = Math.max(300, Math.floor(rect.width));
    canvas.height = Math.max(300, Math.floor(rect.height));
    draw();
  }
  window.addEventListener("resize", resizeCanvas);

  function fitImage() {
    if (!img) return;
    const rect = wrap.getBoundingClientRect();
    canvas.width = Math.max(300, Math.floor(rect.width));
    canvas.height = Math.max(300, Math.floor(rect.height));
    const sx = canvas.width / img.width, sy = canvas.height / img.height;
    view.scale = Math.min(sx, sy) * 0.96;
    view.ox = (canvas.width - img.width * view.scale) / 2;
    view.oy = (canvas.height - img.height * view.scale) / 2;
    draw();
  }

  function screenToImg(cx, cy) { return { x: (cx - view.ox) / view.scale, y: (cy - view.oy) / view.scale }; }
  function imgToScreen(ix, iy) { return { x: ix * view.scale + view.ox, y: iy * view.scale + view.oy }; }

  $("gcd-file").addEventListener("change", (ev) => {
    const f = ev.target.files[0];
    if (!f) return;
    $("gcd-series").value = f.name.replace(/\.[^.]+$/, "");
    const reader = new FileReader();
    reader.onload = (e) => {
      const im = new Image();
      im.onload = () => {
        img = im; srcCanvas.width = im.width; srcCanvas.height = im.height;
        sctx.drawImage(im, 0, 0); imgDataUrl = srcCanvas.toDataURL("image/png");
        calPts = []; roiPts = []; seedPt = null; dataPts = [];
        fitImage(); startCalibration();
      };
      im.src = e.target.result;
    };
    reader.readAsDataURL(f);
  });

  function highlightBtn(activeId) {
    ["btn-cal", "btn-auto-markers", "btn-auto-curve", "btn-manual"].forEach(id => $(id).classList.toggle("active", id === activeId));
  }

  function startCalibration() {
    if (!img) { setMsg("Please load an image first."); return; }
    calPts = []; toolMode = "cal"; highlightBtn("btn-cal");
    setMsg("CALIBRATION (1/4): Click X1 (left tick) using the 4x magnifier loupe.");
    recomputeAndRender();
  }

  $("btn-cal").addEventListener("click", startCalibration);
  $("btn-auto-markers").addEventListener("click", () => {
    if (calPts.length < 4) { setMsg("Finish 4-click calibration first!"); return; }
    autoKind = "markers"; roiPts = []; seedPt = null; toolMode = "box1"; highlightBtn("btn-auto-markers");
    setMsg("AUTO-MARKERS (1/3): Click TOP-LEFT corner inside the plot frame."); draw();
  });
  $("btn-auto-curve").addEventListener("click", () => {
    if (calPts.length < 4) { setMsg("Finish 4-click calibration first!"); return; }
    autoKind = "curve"; roiPts = []; seedPt = null; toolMode = "box1"; highlightBtn("btn-auto-curve");
    setMsg("AUTO-CURVE (1/3): Click TOP-LEFT corner inside the plot frame."); draw();
  });
  $("btn-manual").addEventListener("click", () => {
    if (calPts.length < 4) { setMsg("Finish 4-click calibration first!"); return; }
    toolMode = "manual"; highlightBtn("btn-manual");
    setMsg("MANUAL / EDIT: Left-click to ADD a point, Right-click to DELETE nearest point."); draw();
  });
  $("btn-undo").addEventListener("click", () => {
    if (toolMode === "cal" && calPts.length > 0) { calPts.pop(); setMsg(`CALIBRATION (${calPts.length+1}/4): Click next tick.`); }
    else if (dataPts.length > 0) { dataPts.pop(); }
    recomputeAndRender();
  });
  $("btn-clear-pts").addEventListener("click", () => { dataPts = []; seedPt = null; recomputeAndRender(); });
  $("btn-reset-view").addEventListener("click", fitImage);

  $("tol-slider").addEventListener("input", () => {
    $("tol-val").textContent = $("tol-slider").value;
    if (roiPts.length === 2 && seedPt) { runAutoDetect(); recomputeAndRender(); }
  });
  $("curve-samples").addEventListener("change", () => {
    if (roiPts.length === 2 && seedPt && autoKind === "curve") { runAutoDetect(); recomputeAndRender(); }
  });

  function colorDist(r1, g1, b1, r2, g2, b2) {
    const dr = r1 - r2, dg = g1 - g2, db = b1 - b2;
    return Math.sqrt(2 * dr * dr + 4 * dg * dg + 3 * db * db) / 3.0;
  }

  function runAutoDetect() {
    if (!img || roiPts.length < 2 || !seedPt) return;
    const x0 = Math.max(0, Math.floor(Math.min(roiPts[0].x, roiPts[1].x)));
    const x1 = Math.min(img.width - 1, Math.ceil(Math.max(roiPts[0].x, roiPts[1].x)));
    const y0 = Math.max(0, Math.floor(Math.min(roiPts[0].y, roiPts[1].y)));
    const y1 = Math.min(img.height - 1, Math.ceil(Math.max(roiPts[0].y, roiPts[1].y)));
    const rw = x1 - x0 + 1, rh = y1 - y0 + 1;
    if (rw < 10 || rh < 10) return;

    const imgData = sctx.getImageData(x0, y0, rw, rh).data;
    const rs = [], gs = [], bs = [];
    const step = Math.max(1, Math.floor(Math.sqrt((rw * rh) / 2500)));
    for (let y = 0; y < rh; y += step) {
      for (let x = 0; x < rw; x += step) {
        const idx = (y * rw + x) * 4;
        rs.push(imgData[idx]); gs.push(imgData[idx+1]); bs.push(imgData[idx+2]);
      }
    }
    rs.sort((a,b)=>a-b); gs.sort((a,b)=>a-b); bs.sort((a,b)=>a-b);
    const mid = Math.floor(rs.length / 2);
    const bgR = rs[mid], bgG = gs[mid], bgB = bs[mid];

    const sx = Math.round(seedPt.x) - x0, sy = Math.round(seedPt.y) - y0;
    let bestD = -1, tR = 0, tG = 0, tB = 0;
    for (let dy = -4; dy <= 4; dy++) {
      for (let dx = -4; dx <= 4; dx++) {
        const px = sx + dx, py = sy + dy;
        if (px < 0 || px >= rw || py < 0 || py >= rh) continue;
        const idx = (py * rw + px) * 4;
        const d = colorDist(imgData[idx], imgData[idx+1], imgData[idx+2], bgR, bgG, bgB);
        if (d > bestD) { bestD = d; tR = imgData[idx]; tG = imgData[idx+1]; tB = imgData[idx+2]; }
      }
    }

    const tol = parseFloat($("tol-slider").value);
    const mask = new Uint8Array(rw * rh);
    for (let i = 0, p = 0; i < mask.length; i++, p += 4) {
      const r = imgData[p], g = imgData[p+1], b = imgData[p+2];
      if (colorDist(r, g, b, tR, tG, tB) <= tol && colorDist(r, g, b, bgR, bgG, bgB) > 14) mask[i] = 1;
    }

    let modeToUse = autoKind;
    let pts = [];
    if (modeToUse === "markers") {
      const visited = new Uint8Array(rw * rh);
      const qx = new Int32Array(rw * rh), qy = new Int32Array(rw * rh);
      let giantCurve = false;
      for (let y = 0; y < rh; y++) {
        for (let x = 0; x < rw; x++) {
          const start = y * rw + x;
          if (!mask[start] || visited[start]) continue;
          let head = 0, tail = 0; qx[tail] = x; qy[tail] = y; tail++; visited[start] = 1;
          let sumX = 0, sumY = 0, area = 0, minX = x, maxX = x, minY = y, maxY = y;
          while (head < tail) {
            const cx = qx[head], cy = qy[head]; head++;
            sumX += cx; sumY += cy; area++;
            if (cx < minX) minX = cx; if (cx > maxX) maxX = cx;
            if (cy < minY) minY = cy; if (cy > maxY) maxY = cy;
            for (let ny = cy - 1; ny <= cy + 1; ny++) {
              if (ny < 0 || ny >= rh) continue;
              for (let nx = cx - 1; nx <= cx + 1; nx++) {
                if (nx < 0 || nx >= rw) continue;
                const ni = ny * rw + nx;
                if (mask[ni] && !visited[ni]) { visited[ni] = 1; qx[tail] = nx; qy[tail] = ny; tail++; }
              }
            }
          }
          const bw = maxX - minX + 1, bh = maxY - minY + 1;
          if (area < 5) continue;
          if (bw > 0.45 * rw && area > 100) { giantCurve = true; continue; }
          if (bw > 0.6 * rw || bh > 0.6 * rh) continue;
          pts.push({ x: sumX / area + x0, y: sumY / area + y0 });
        }
      }
      if (giantCurve && pts.length < 3) { modeToUse = "curve"; pts = []; }
    }

    if (modeToUse === "curve") {
      const xs = [], ys = [];
      let minX = rw, maxX = 0;
      for (let y = 0; y < rh; y++) {
        for (let x = 0; x < rw; x++) {
          if (mask[y * rw + x]) { xs.push(x); ys.push(y); if (x < minX) minX = x; if (x > maxX) maxX = x; }
        }
      }
      const nBins = Math.max(3, parseInt($("curve-samples").value, 10) || 25);
      if (xs.length > 0 && maxX > minX) {
        const bw = (maxX - minX) / nBins;
        for (let b = 0; b < nBins; b++) {
          const lo = minX + b * bw, hi = (b === nBins - 1) ? maxX + 1 : lo + bw;
          const bx = [], by = [];
          for (let i = 0; i < xs.length; i++) if (xs[i] >= lo && xs[i] < hi) { bx.push(xs[i]); by.push(ys[i]); }
          if (bx.length > 0) {
            bx.sort((a,c)=>a-c); by.sort((a,c)=>a-c);
            const m = Math.floor(bx.length / 2);
            pts.push({ x: bx[m] + x0, y: by[m] + y0 });
          }
        }
      }
    }
    dataPts = pts;
    setMsg(`Auto-detected ${pts.length} points (${modeToUse}). Drag Tolerance slider, Left-click=Add, Right-click=Delete.`);
  }

  canvas.addEventListener("contextmenu", e => e.preventDefault());
  canvas.addEventListener("wheel", (e) => {
    if (!img) return;
    e.preventDefault();
    const rect = canvas.getBoundingClientRect();
    const mx = e.clientX - rect.left, my = e.clientY - rect.top;
    const before = screenToImg(mx, my);
    const factor = e.deltaY < 0 ? 1.18 : 1 / 1.18;
    view.scale = Math.max(0.15, Math.min(20, view.scale * factor));
    view.ox = mx - before.x * view.scale; view.oy = my - before.y * view.scale;
    draw();
  }, { passive: false });

  canvas.addEventListener("mousedown", (e) => {
    if (!img) return;
    const rect = canvas.getBoundingClientRect();
    const mx = e.clientX - rect.left, my = e.clientY - rect.top;
    if (e.shiftKey || e.button === 1) { isPanning = true; panStart = { x: mx, y: my }; viewStart = { ox: view.ox, oy: view.oy }; return; }
    const pt = screenToImg(mx, my);
    if (e.button === 2) {
      if (dataPts.length === 0) return;
      let bestI = -1, bestD = 28 / view.scale;
      dataPts.forEach((p, i) => { const d = Math.hypot(p.x - pt.x, p.y - pt.y); if (d < bestD) { bestD = d; bestI = i; } });
      if (bestI >= 0) { dataPts.splice(bestI, 1); recomputeAndRender(); }
      return;
    }
    if (e.button !== 0) return;
    if (toolMode === "cal") {
      calPts.push(pt);
      const labels = ["X1 (left tick)", "X2 (right tick)", "Y1 (bottom tick)", "Y2 (top tick)"];
      if (calPts.length < 4) setMsg(`CALIBRATION (${calPts.length+1}/4): Click ${labels[calPts.length]}.`);
      else { toolMode = "manual"; highlightBtn("btn-manual"); setMsg("Calibration complete! Click 2A (Auto-Markers), 2B (Auto-Curve), or Left-click points directly."); }
      recomputeAndRender();
    } else if (toolMode === "box1") { roiPts = [pt]; toolMode = "box2"; setMsg("AUTO-DETECT (2/3): Click BOTTOM-RIGHT corner inside the plot frame."); draw(); }
    else if (toolMode === "box2") { roiPts.push(pt); toolMode = "seed"; setMsg("AUTO-DETECT (3/3): Click directly ON ONE target marker or curve line."); draw(); }
    else if (toolMode === "seed") { seedPt = pt; toolMode = "manual"; highlightBtn("btn-manual"); runAutoDetect(); recomputeAndRender(); }
    else if (toolMode === "manual") { dataPts.push(pt); recomputeAndRender(); }
  });

  window.addEventListener("mousemove", (e) => {
    if (!img) return;
    const rect = canvas.getBoundingClientRect();
    const mx = e.clientX - rect.left, my = e.clientY - rect.top;
    if (isPanning) { view.ox = viewStart.ox + (mx - panStart.x); view.oy = viewStart.oy + (my - panStart.y); draw(); }
    if (mx >= 0 && mx <= rect.width && my >= 0 && my <= rect.height) drawLoupe(screenToImg(mx, my));
  });
  window.addEventListener("mouseup", () => { isPanning = false; });

  function drawLoupe(pt) {
    lctx.fillStyle = "#0f172a"; lctx.fillRect(0, 0, 144, 144);
    if (!img) return;
    const half = 18;
    lctx.imageSmoothingEnabled = false;
    lctx.drawImage(srcCanvas, pt.x - half, pt.y - half, half * 2, half * 2, 0, 0, 144, 144);
    lctx.strokeStyle = "rgba(239, 68, 68, 0.9)"; lctx.lineWidth = 1;
    lctx.beginPath(); lctx.moveTo(72, 0); lctx.lineTo(72, 144); lctx.moveTo(0, 72); lctx.lineTo(144, 72); lctx.stroke();
  }

  function recomputeAndRender() {
    if ($("chk-sortx").checked && dataPts.length > 1) dataPts.sort((a, b) => a.x - b.x);
    lastRows = [];
    const xCfg = getAxisCfg("x"), yCfg = getAxisCfg("y");

    if (calPts.length === 4) {
      const [px1, px2, py1, py2] = calPts;
      const ux0 = px2.x - px1.x, ux1 = px2.y - px1.y, uy0 = py2.x - py1.x, uy1 = py2.y - py1.y;
      const det = ux0 * uy1 - ux1 * uy0;
      const sx1 = tickToScreen(xCfg.v1, xCfg), sx2 = tickToScreen(xCfg.v2, xCfg);
      const sy1 = tickToScreen(yCfg.v1, yCfg), sy2 = tickToScreen(yCfg.v2, yCfg);

      if (!isFinite(det) || Math.abs(det) < 1e-6 || !isFinite(sx1) || !isFinite(sx2) || sx1 === sx2 || !isFinite(sy1) || !isFinite(sy2) || sy1 === sy2) {
        $("gcd-qc-badges").innerHTML = `<span class="gcd-badge warn">Check X1/X2 &amp; Y1/Y2 tick values for selected scale!</span>`;
        renderTable(xCfg, yCfg); draw(); return;
      }

      const d0 = py1.x - px1.x, d1 = py1.y - px1.y;
      const s0 = (d0 * uy1 - d1 * uy0) / det, t0 = (ux0 * d1 - ux1 * d0) / det;
      const ox = px1.x + s0 * ux0, oy = px1.y + s0 * ux1;
      const xTilt = Math.atan2(ux1, ux0) * 180 / Math.PI;
      const yTilt = 90 - Math.abs(Math.atan2(uy1, uy0) * 180 / Math.PI);

      let maxErr = 0;
      for (let i = 0; i < dataPts.length; i++) {
        const p = dataPts[i];
        const fx = ((p.x - px1.x) * uy1 - (p.y - px1.y) * uy0) / det;
        const fy = (ux0 * (p.y - py1.y) - ux1 * (p.x - py1.x)) / det;
        const xAxis = screenToTick(sx1 + fx * (sx2 - sx1), xCfg);
        const yAxis = screenToTick(sy1 + fy * (sy2 - sy1), yCfg);
        const xExact = axisToExact(xAxis, xCfg), yExact = axisToExact(yAxis, yCfg);

        const fxBack = (tickToScreen(xAxis, xCfg) - sx1) / (sx2 - sx1);
        const fyBack = (tickToScreen(yAxis, yCfg) - sy1) / (sy2 - sy1);
        const xb = ox + (fxBack - s0) * ux0 + (fyBack + t0) * uy0;
        const yb = oy + (fxBack - s0) * ux1 + (fyBack + t0) * uy1;
        const err = Math.hypot(xb - p.x, yb - p.y);
        if (isFinite(err) && err > maxErr) maxErr = err;

        lastRows.push({
          id: i + 1, px_x: p.x, px_y: p.y, px_x_back: xb, px_y_back: yb, err_px: err,
          x_axis: xAxis, x_exact: xExact, x_log10: safeLog10(xExact), x_ln: safeLn(xExact), x_exp: safeExp(xExact),
          x_logb: xCfg.base !== null ? safeLogB(xExact, xCfg.base) : NaN,
          x_recip: xCfg.k !== null ? safeRecip(xExact, xCfg.k) : NaN,
          y_axis: yAxis, y_exact: yExact, y_log10: safeLog10(yExact), y_ln: safeLn(yExact), y_exp: safeExp(yExact),
          y_logb: yCfg.base !== null ? safeLogB(yExact, yCfg.base) : NaN,
          y_recip: yCfg.k !== null ? safeRecip(yExact, yCfg.k) : NaN,
        });
      }
      lastQC.x_tilt = xTilt; lastQC.y_tilt = yTilt; lastQC.max_px_err = maxErr;
      const errCls = maxErr < 1e-6 ? "gcd-badge" : "gcd-badge warn";
      $("gcd-qc-badges").innerHTML =
        `<span class="${errCls}">Back-proj err: ${maxErr.toExponential(1)} px</span> ` +
        `<span class="gcd-badge">Tilt: X ${xTilt.toFixed(1)}°, Y ${yTilt.toFixed(1)}°</span> ` +
        `<span class="gcd-badge">Pts: ${lastRows.length}</span>`;
    } else {
      $("gcd-qc-badges").innerHTML = "";
    }
    renderTable(xCfg, yCfg); draw();
  }

  function fmt(v) {
    if (!isFinite(v)) return "";
    const a = Math.abs(v);
    if (a !== 0 && (a < 1e-3 || a >= 1e5)) return v.toExponential(4);
    return Number(v.toPrecision(5)).toString();
  }

  function getExportSchema(xCfg, yCfg) {
    const xu = xCfg.unit ? ` (${xCfg.unit})` : "", yu = yCfg.unit ? ` (${yCfg.unit})` : "";
    const cols = [
      { key: "id", label: "Point_ID" },
      { key: "x_axis", label: `${xCfg.name}_axis_as_plotted` },
      { key: "x_exact", label: `${xCfg.name}_exact${xu}`, bold: true },
      { key: "x_log10", label: `log10(${xCfg.name}_exact)` },
      { key: "x_ln", label: `ln(${xCfg.name}_exact)` },
      { key: "x_exp", label: `exp(${xCfg.name}_exact)` },
    ];
    if (xCfg.base !== null) cols.push({ key: "x_logb", label: `log_${xCfg.base}(${xCfg.name}_exact)` });
    if (xCfg.k !== null) cols.push({ key: "x_recip", label: `${xCfg.k}/${xCfg.name}_exact` });
    cols.push(
      { key: "y_axis", label: `${yCfg.name}_axis_as_plotted` },
      { key: "y_exact", label: `${yCfg.name}_exact${yu}`, bold: true },
      { key: "y_log10", label: `log10(${yCfg.name}_exact)` },
      { key: "y_ln", label: `ln(${yCfg.name}_exact)` },
      { key: "y_exp", label: `exp(${yCfg.name}_exact)` }
    );
    if (yCfg.base !== null) cols.push({ key: "y_logb", label: `log_${yCfg.base}(${yCfg.name}_exact)` });
    if (yCfg.k !== null) cols.push({ key: "y_recip", label: `${yCfg.k}/${yCfg.name}_exact` });
    return cols;
  }

  function renderTable(xCfg, yCfg) {
    const tbl = $("gcd-tbl");
    const schema = getExportSchema(xCfg, yCfg);
    tbl.querySelector("thead").innerHTML = "<tr>" + schema.map(c => `<th>${c.label}</th>`).join("") + "</tr>";
    tbl.querySelector("tbody").innerHTML = lastRows.map(r =>
      "<tr>" + schema.map(c => {
        const txt = c.key === "id" ? r.id : fmt(r[c.key]);
        return c.bold ? `<td><b>${txt}</b></td>` : `<td>${txt}</td>`;
      }).join("") + "</tr>"
    ).join("");
  }

  function draw() {
    ctx.fillStyle = "#1e293b"; ctx.fillRect(0, 0, canvas.width, canvas.height);
    if (!img) return;
    ctx.drawImage(img, view.ox, view.oy, img.width * view.scale, img.height * view.scale);
    const calLabels = ["X1", "X2", "Y1", "Y2"];
    if (calPts.length >= 2) {
      const a = imgToScreen(calPts[0].x, calPts[0].y), b = imgToScreen(calPts[1].x, calPts[1].y);
      ctx.strokeStyle = "#38bdf8"; ctx.setLineDash([5, 4]); ctx.lineWidth = 1.6;
      ctx.beginPath(); ctx.moveTo(a.x, a.y); ctx.lineTo(b.x, b.y); ctx.stroke();
    }
    if (calPts.length === 4) {
      const a = imgToScreen(calPts[2].x, calPts[2].y), b = imgToScreen(calPts[3].x, calPts[3].y);
      ctx.strokeStyle = "#34d399"; ctx.setLineDash([5, 4]); ctx.lineWidth = 1.6;
      ctx.beginPath(); ctx.moveTo(a.x, a.y); ctx.lineTo(b.x, b.y); ctx.stroke();
    }
    ctx.setLineDash([]);
    calPts.forEach((p, i) => {
      const s = imgToScreen(p.x, p.y);
      ctx.strokeStyle = "#22c55e"; ctx.lineWidth = 2;
      ctx.beginPath(); ctx.moveTo(s.x - 7, s.y); ctx.lineTo(s.x + 7, s.y); ctx.moveTo(s.x, s.y - 7); ctx.lineTo(s.x, s.y + 7); ctx.stroke();
      ctx.fillStyle = "rgba(0,0,0,0.7)"; ctx.fillRect(s.x + 6, s.y - 16, 22, 14);
      ctx.fillStyle = "#fde047"; ctx.font = "bold 11px sans-serif"; ctx.fillText(calLabels[i], s.x + 9, s.y - 5);
    });
    if (roiPts.length === 2) {
      const a = imgToScreen(roiPts[0].x, roiPts[0].y), b = imgToScreen(roiPts[1].x, roiPts[1].y);
      ctx.strokeStyle = "#22d3ee"; ctx.setLineDash([6, 4]); ctx.lineWidth = 1.5;
      ctx.strokeRect(Math.min(a.x, b.x), Math.min(a.y, b.y), Math.abs(b.x - a.x), Math.abs(b.y - a.y));
      ctx.setLineDash([]);
    }
    if (dataPts.length > 1) {
      ctx.strokeStyle = "rgba(239, 68, 68, 0.85)"; ctx.lineWidth = 2;
      ctx.beginPath();
      dataPts.forEach((p, i) => { const s = imgToScreen(p.x, p.y); if (i === 0) ctx.moveTo(s.x, s.y); else ctx.lineTo(s.x, s.y); });
      ctx.stroke();
    }
    dataPts.forEach((p, i) => {
      const s = imgToScreen(p.x, p.y);
      ctx.beginPath(); ctx.arc(s.x, s.y, 5, 0, Math.PI * 2);
      ctx.fillStyle = "#4ade80"; ctx.fill(); ctx.strokeStyle = "#0f172a"; ctx.lineWidth = 1.5; ctx.stroke();
      ctx.fillStyle = "rgba(0,0,0,0.65)"; ctx.fillRect(s.x + 6, s.y - 14, 18, 12);
      ctx.fillStyle = "#fef08a"; ctx.font = "bold 10px sans-serif"; ctx.fillText(String(i + 1), s.x + 8, s.y - 5);
    });
  }

  function downloadBase64File(b64, mime, filename) {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const blob = new Blob([bytes], { type: mime });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
  }

  $("btn-anchor").addEventListener("click", () => {
    if (lastRows.length === 0) { $("anc-result").textContent = "Digitize points first."; return; }
    const kx = parseExpr($("anc-x").value), ky = parseExpr($("anc-y").value);
    if (!isFinite(kx) || !isFinite(ky)) { $("anc-result").textContent = "Enter valid X and Y numbers."; return; }
    let best = 0, bestDx = Infinity;
    lastRows.forEach((r, i) => { const d = Math.abs(r.x_exact - kx); if (d < bestDx) { bestDx = d; best = i; } });
    const r = lastRows[best];
    const dxPct = Math.abs(r.x_exact - kx) / Math.max(Math.abs(kx), 1e-300) * 100;
    const dyPct = Math.abs(r.y_exact - ky) / Math.max(Math.abs(ky), 1e-300) * 100;
    const dec = (r.y_exact > 0 && ky > 0) ? ` | ${Math.abs(Math.log10(r.y_exact) - Math.log10(ky)).toFixed(3)} log10-dec` : "";
    const msg = `Nearest Pt #${r.id}: X_err=${dxPct.toFixed(2)}%, Y_err=${dyPct.toFixed(2)}%${dec}`;
    lastQC.anchor_summary = msg; $("anc-result").textContent = msg;
  });

  $("btn-dl-csv").addEventListener("click", () => {
    if (lastRows.length === 0) return;
    const schema = getExportSchema(getAxisCfg("x"), getAxisCfg("y"));
    const lines = [schema.map(c => `"${c.label}"`).join(",")].concat(
      lastRows.map(r => schema.map(c => (c.key === "id" || isFinite(r[c.key])) ? r[c.key] : "").join(","))
    );
    const blob = new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
    a.download = ($("gcd-series").value.trim() || "digitized") + "_digitized.csv"; a.click();
  });

  $("btn-dl-overlay").addEventListener("click", () => {
    if (!img) return;
    const out = document.createElement("canvas"); out.width = img.width; out.height = img.height;
    const octx = out.getContext("2d"); octx.drawImage(img, 0, 0);
    if (dataPts.length > 1) {
      octx.strokeStyle = "rgba(239, 68, 68, 0.9)"; octx.lineWidth = Math.max(2, img.width / 350);
      octx.beginPath(); dataPts.forEach((p, i) => i === 0 ? octx.moveTo(p.x, p.y) : octx.lineTo(p.x, p.y)); octx.stroke();
    }
    const rad = Math.max(4, img.width / 160);
    dataPts.forEach(p => { octx.beginPath(); octx.arc(p.x, p.y, rad, 0, Math.PI * 2); octx.fillStyle = "#4ade80"; octx.fill(); octx.strokeStyle = "#000"; octx.lineWidth = 1.5; octx.stroke(); });
    const a = document.createElement("a"); a.href = out.toDataURL("image/png");
    a.download = ($("gcd-series").value.trim() || "digitized") + "_overlay.png"; a.click();
  });

  $("btn-dl-qc-png").addEventListener("click", () => {
    if (lastQcPng.b64) downloadBase64File(lastQcPng.b64, "image/png", lastQcPng.name);
  });

  $("btn-export-xlsx").addEventListener("click", async () => {
    if (lastRows.length === 0) { $("export-status").textContent = "Calibrate and digitize points first."; return; }
    if (!IN_COLAB || !window.google || !google.colab || !google.colab.kernel) {
      $("export-status").textContent = "Colab kernel not detected — use 'Download CSV (Instant)' or run in Google Colab.";
      return;
    }
    $("export-status").textContent = "Building 4-sheet Excel (.xlsx) & 3-panel QC figure...";
    const payload = {
      series_name: $("gcd-series").value.trim() || "digitized_curve",
      x_cfg: getAxisCfg("x"), y_cfg: getAxisCfg("y"),
      cal: { x1: [calPts[0].x, calPts[0].y], x2: [calPts[1].x, calPts[1].y], y1: [calPts[2].x, calPts[2].y], y2: [calPts[3].x, calPts[3].y] },
      qc: lastQC, rows: lastRows, image_data_url: imgDataUrl,
    };
    try {
      const res = await google.colab.kernel.invokeFunction("gcd.export_excel", [JSON.stringify(payload)], {});
      const info = res.data["application/json"];
      if (info && info.status === "ok") {
        downloadBase64File(info.xlsx_b64, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", info.xlsx_name);
        lastQcPng = { b64: info.qc_png_b64, name: info.qc_png_name };
        const qcImg = $("gcd-qc-img"); qcImg.src = "data:image/png;base64," + info.qc_png_b64; qcImg.style.display = "block";
        $("btn-dl-qc-png").style.display = "inline-block";
        $("export-status").textContent = `Downloaded ${info.xlsx_name} & generated 3-panel QC plot!`;
      } else {
        $("export-status").textContent = "Export error: " + JSON.stringify(info);
      }
    } catch (err) {
      $("export-status").textContent = "Callback error: " + err;
    }
  });

  setTimeout(resizeCanvas, 80);
})();
</script>
"""


def launch_curve_digitizer():
    """Launch the interactive HTML5 curve digitizer inside Google Colab or Jupyter."""
    if IN_COLAB:
        colab_output.register_callback("gcd.export_excel", _colab_export_callback)
    html_code = HTML_APP.replace("__IN_COLAB__", "true" if IN_COLAB else "false")
    display(HTML(html_code))
