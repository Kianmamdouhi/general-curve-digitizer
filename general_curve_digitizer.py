"""
General Scientific Curve Digitizer — Desktop Edition (general_curve_digitizer.py)
---------------------------------------------------------------------------------
Works for ANY X-Y scientific plot (conductivity, stress-strain, TGA, UV-Vis, Arrhenius, etc.).

Features:
  1. Independent X & Y axis configuration:
       linear, log10 ticks, already log10(x), ln ticks, already ln(x),
       already exp(x), exp-spaced ticks, reciprocal k/x (e.g. 1000/T),
       custom-base log_b ticks, and already log_b(x).
  2. Tilt- and skew-safe 2D oblique-basis calibration (accurate on rotated screenshots).
  3. One-click Auto-Detect Markers, Auto-Trace Curve, or Manual Click mode
     (works on both light-background and dark-background figures).
  4. Live interactive editor: Left-click=Add | Right-click=Delete | [+]/[-]=Color Tol |
     [S]=Toggle X-sorting | [U]=Undo | ENTER=Finish.
  5. Exports:
       - 4-sheet formatted Excel (.xlsx): Exact_and_Transforms, Exact_XY_Clean,
         Raw_Pixels_Audit, Calibration_QC
       - Full-precision CSV (.csv)
       - 3-panel QC validation figure (.png).
"""

import os
import re
import cv2
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
from matplotlib.ticker import FuncFormatter


# ==============================================================================
# SAFE MATH HELPERS
# ==============================================================================
def safe_log10(arr):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (a > 0)
    return np.where(valid, np.log10(np.where(valid, a, 1.0)), np.nan)


def safe_ln(arr):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (a > 0)
    return np.where(valid, np.log(np.where(valid, a, 1.0)), np.nan)


def safe_logb(arr, base):
    return safe_ln(arr) / np.log(base)


def safe_exp(arr):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (a <= 700.0)
    return np.where(valid, np.exp(np.clip(a, -745.0, 700.0)), np.nan)


def safe_pow10(arr):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (np.abs(a) <= 300.0)
    return np.where(valid, 10.0 ** np.clip(a, -300.0, 300.0), np.nan)


def safe_powb(arr, base):
    return safe_exp(np.asarray(arr, dtype=float) * np.log(base))


def safe_recip(arr, k=1.0):
    a = np.asarray(arr, dtype=float)
    valid = np.isfinite(a) & (a != 0.0)
    return np.where(valid, k / np.where(valid, a, 1.0), np.nan)


def cross2d(a, b):
    return float(a[0] * b[1] - a[1] * b[0])


# ==============================================================================
# AXIS SCALE DEFINITIONS
# ==============================================================================
SCALE_MENU = {
    "1": ("linear",        "Linear (ticks are exact values x, evenly spaced)"),
    "2": ("log10_ticks",   "Log10-spaced ticks (e.g. 0.01, 0.1, 1, 10 spaced by decade)"),
    "3": ("already_log10", "Already log10(x) plotted linearly (e.g. ticks -2, 0, 2 -> recovers x = 10^tick)"),
    "4": ("ln_ticks",      "Natural-log (ln) spaced ticks (e.g. 1, e, e^2 spaced by ln)"),
    "5": ("already_ln",    "Already ln(x) plotted linearly (e.g. ticks 0, 1, 2 -> recovers x = e^tick)"),
    "6": ("already_exp",   "Already exp(x) plotted linearly (e.g. ticks 1, 7.39, 20.09 -> recovers x = ln(tick))"),
    "7": ("exp_ticks",     "Exp-spaced ticks (ticks are x, spaced proportionally to e^x)"),
    "8": ("reciprocal",    "Reciprocal k/x plotted linearly (e.g. 1/T or 1000/T -> recovers x = k/tick)"),
    "9": ("logb_ticks",    "Custom-base log_b spaced ticks (asks base b)"),
    "10": ("already_logb", "Already log_b(x) plotted linearly (asks base b -> recovers x = b^tick)"),
}


def tick_to_screen_coord(val, cfg):
    mode = cfg["mode"]
    if mode == "log10_ticks":
        return safe_log10(val)
    if mode == "ln_ticks":
        return safe_ln(val)
    if mode == "logb_ticks":
        return safe_logb(val, cfg["base"])
    if mode == "exp_ticks":
        return safe_exp(val)
    return np.asarray(val, dtype=float)


def screen_coord_to_tick(u, cfg):
    mode = cfg["mode"]
    if mode == "log10_ticks":
        return safe_pow10(u)
    if mode == "ln_ticks":
        return safe_exp(u)
    if mode == "logb_ticks":
        return safe_powb(u, cfg["base"])
    if mode == "exp_ticks":
        return safe_ln(u)
    return np.asarray(u, dtype=float)


def axis_to_exact(axis_val, cfg):
    mode = cfg["mode"]
    if mode == "already_log10":
        return safe_pow10(axis_val)
    if mode == "already_ln":
        return safe_exp(axis_val)
    if mode == "already_exp":
        return safe_ln(axis_val)
    if mode == "already_logb":
        return safe_powb(axis_val, cfg["base"])
    if mode == "reciprocal":
        return safe_recip(axis_val, k=cfg["k"])
    return np.asarray(axis_val, dtype=float)


def exact_to_axis(exact_val, cfg):
    mode = cfg["mode"]
    if mode == "already_log10":
        return safe_log10(exact_val)
    if mode == "already_ln":
        return safe_ln(exact_val)
    if mode == "already_exp":
        return safe_exp(exact_val)
    if mode == "already_logb":
        return safe_logb(exact_val, cfg["base"])
    if mode == "reciprocal":
        return safe_recip(exact_val, k=cfg["k"])
    return np.asarray(exact_val, dtype=float)


def validate_tick_value(val, cfg, tick_name):
    mode = cfg["mode"]
    if mode in ("log10_ticks", "ln_ticks", "logb_ticks", "already_exp") and val <= 0:
        raise ValueError(f"{tick_name} must be > 0 for mode '{mode}'.")
    if mode == "reciprocal" and val == 0:
        raise ValueError(f"{tick_name} cannot be 0 for mode 'reciprocal'.")
    if mode == "exp_ticks" and val > 700:
        raise ValueError(f"{tick_name} must be <= 700 for mode 'exp_ticks'.")


# ==============================================================================
# CONSOLE PROMPTS & EXPRESSION PARSER
# ==============================================================================
def pick_image_file():
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        path = filedialog.askopenfilename(
            title="Select cropped plot image (PNG / JPG / TIFF)",
            filetypes=[("Image files", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff"), ("All files", "*.*")],
        )
        root.destroy()
        if path:
            return path
    except Exception:
        pass
    return input("Enter path to cropped plot image: ").strip().strip('"').strip("'")


def parse_number(text):
    s = text.strip().replace(" ", "").replace("×", "*").replace("−", "-").replace("–", "-")
    s = re.sub(r"(?<=\d)[xX](?=10)", "*", s)
    if s.lower() == "e":
        return float(np.e)
    if s.lower() in ("pi", "π"):
        return float(np.pi)
    m = re.fullmatch(r"exp\(([^)]+)\)", s, flags=re.IGNORECASE)
    if m:
        return float(np.exp(parse_number(m.group(1))))
    m = re.fullmatch(r"ln\(([^)]+)\)", s, flags=re.IGNORECASE)
    if m:
        v = parse_number(m.group(1))
        if v <= 0:
            raise ValueError("ln requires a positive value.")
        return float(np.log(v))
    m = re.fullmatch(r"log(?:10)?\(([^)]+)\)", s, flags=re.IGNORECASE)
    if m:
        v = parse_number(m.group(1))
        if v <= 0:
            raise ValueError("log10 requires a positive value.")
        return float(np.log10(v))
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\*(e|E|\d+(?:\.\d+)?)(?:\^|\*\*)([+-]?\d+(?:\.\d+)?)", s)
    if m:
        coef = float(m.group(1))
        base = np.e if m.group(2).lower() == "e" else float(m.group(2))
        return float(coef * (base ** float(m.group(3))))
    m = re.fullmatch(r"([+-]?)(e|E|\d+(?:\.\d+)?)(?:\^|\*\*)([+-]?\d+(?:\.\d+)?)", s)
    if m:
        sign = -1.0 if m.group(1) == "-" else 1.0
        base = np.e if m.group(2).lower() == "e" else float(m.group(2))
        return float(sign * (base ** float(m.group(3))))
    return float(s)


def ask_choice(prompt, options, default_key):
    print(f"\n{prompt}")
    for k, label in options.items():
        tag = " [default]" if k == default_key else ""
        print(f"  {k:>2}) {label}{tag}")
    while True:
        ans = input(f"Select [{default_key}]: ").strip().lower()
        if ans == "":
            return default_key
        if ans in options:
            return ans
        print("  Invalid choice, try again.")


def ask_float(prompt, default=None):
    while True:
        suffix = f" [{default}]" if default is not None else ""
        raw = input(f"{prompt}{suffix}: ").strip()
        if raw == "" and default is not None:
            return float(default)
        try:
            return parse_number(raw)
        except ValueError as err:
            print(f"  Invalid number ({err}). Examples: 0.1, 1e-12, 10^-12, e^2, exp(1.5), ln(10).")


def configure_axis(axis_letter):
    print("\n" + "-" * 64)
    print(f"  CONFIGURE {axis_letter}-AXIS")
    print("-" * 64)
    name = input(f"  {axis_letter}-axis quantity name (e.g. Time, Temp, Stress, Concentration) [{axis_letter}]: ").strip() or axis_letter
    unit = input(f"  {axis_letter}-axis unit (leave blank if dimensionless) []: ").strip()

    menu_labels = {k: v[1] for k, v in SCALE_MENU.items()}
    key = ask_choice(f"  {axis_letter}-axis mathematical scale / transform:", menu_labels, "1")
    mode = SCALE_MENU[key][0]
    cfg = {"axis": axis_letter, "name": name, "unit": unit, "mode": mode, "base": None, "k": None}

    if mode in ("logb_ticks", "already_logb"):
        while True:
            b = ask_float(f"  Custom logarithm base b (>0, !=1) for {axis_letter}-axis", default=2.0)
            if b > 0 and b != 1.0:
                cfg["base"] = b
                break
            print("  Base must be > 0 and != 1.")
    elif mode == "reciprocal":
        while True:
            k = ask_float(f"  Numerator k in (k / {name}) [1 for 1/T, 1000 for 1000/T]", default=1.0)
            if k != 0.0:
                cfg["k"] = k
                break
            print("  Numerator k cannot be 0.")

    side1 = "left" if axis_letter == "X" else "bottom"
    side2 = "right" if axis_letter == "X" else "top"
    print(f"  Enter 2 widely spaced tick values AS PRINTED on the {axis_letter}-axis:")
    while True:
        v1 = ask_float(f"    {axis_letter}1 ({side1} tick value)")
        v2 = ask_float(f"    {axis_letter}2 ({side2} tick value)")
        try:
            validate_tick_value(v1, cfg, f"{axis_letter}1")
            validate_tick_value(v2, cfg, f"{axis_letter}2")
            if v1 == v2:
                raise ValueError(f"{axis_letter}1 and {axis_letter}2 must differ.")
            cfg["v1"], cfg["v2"] = v1, v2
            break
        except ValueError as err:
            print(f"    Error: {err}. Please re-enter.")
    return cfg


# ==============================================================================
# INTERACTIVE PICKER, AUTO-EXTRACTOR & LIVE EDITOR
# ==============================================================================
class ZoomSafePicker:
    """Collects N exact clicks while allowing Matplotlib zoom/pan toolbar use."""
    def __init__(self, img_rgb, labels, title):
        self.labels = labels
        self.pts = []
        self.artists = []

        self.fig, self.ax = plt.subplots(figsize=(11, 7.5))
        self.ax.imshow(img_rgb)
        self.base_title = title
        self._update_title()

        self.fig.canvas.mpl_connect("button_press_event", self._on_click)
        self.fig.canvas.mpl_connect("key_press_event", self._on_key)
        plt.tight_layout()
        plt.show()

    def _toolbar_active(self):
        tb = getattr(self.fig.canvas, "toolbar", None)
        return bool(tb and getattr(tb, "mode", ""))

    def _update_title(self):
        idx = len(self.pts)
        if idx < len(self.labels):
            msg = f"{self.base_title}\nNEXT CLICK ({idx+1}/{len(self.labels)}): {self.labels[idx]}  |  [U]=Undo  (Zoom/Pan safe)"
        else:
            msg = f"{self.base_title}\nDONE — Press ENTER or close window  |  [U]=Undo"
        self.ax.set_title(msg, fontsize=10.5, fontweight="bold")
        self.fig.canvas.draw_idle()

    def _on_click(self, event):
        if event.inaxes != self.ax or event.button != 1 or self._toolbar_active():
            return
        if len(self.pts) >= len(self.labels):
            return
        x, y = event.xdata, event.ydata
        self.pts.append((x, y))
        sc = self.ax.scatter([x], [y], c="lime", marker="+", s=180, lw=2, zorder=10)
        txt = self.ax.text(x + 8, y - 8, self.labels[len(self.pts) - 1],
                           color="yellow", fontsize=9, fontweight="bold",
                           bbox=dict(facecolor="black", alpha=0.65, pad=1.5))
        self.artists.append((sc, txt))
        self._update_title()
        if len(self.pts) == len(self.labels):
            plt.pause(0.25)
            plt.close(self.fig)

    def _on_key(self, event):
        if event.key in ("u", "backspace") and self.pts:
            self.pts.pop()
            sc, txt = self.artists.pop()
            sc.remove()
            txt.remove()
            self._update_title()
        elif event.key == "enter" and len(self.pts) == len(self.labels):
            plt.close(self.fig)


def estimate_bg_lab(roi_lab):
    return np.median(roi_lab.reshape(-1, 3), axis=0).astype(np.float32)


def sample_ink_lab(img_lab, cx, cy, bg_lab, half_win=4):
    h, w = img_lab.shape[:2]
    x0, x1 = max(0, int(round(cx)) - half_win), min(w, int(round(cx)) + half_win + 1)
    y0, y1 = max(0, int(round(cy)) - half_win), min(h, int(round(cy)) + half_win + 1)
    patch = img_lab[y0:y1, x0:x1].astype(np.float32)
    dist_bg = np.linalg.norm(patch - bg_lab, axis=2)
    iy, ix = np.unravel_index(np.argmax(dist_bg), dist_bg.shape)
    return patch[iy, ix]


def auto_extract_points(img_rgb, roi_box, seed_xy, mode="markers", tol=22.0, n_curve_samples=25):
    x0, y0, x1, y1 = [int(round(v)) for v in roi_box]
    x0, x1 = sorted([max(0, x0), min(img_rgb.shape[1] - 1, x1)])
    y0, y1 = sorted([max(0, y0), min(img_rgb.shape[0] - 1, y1)])

    img_lab = cv2.cvtColor(img_rgb, cv2.COLOR_RGB2LAB)
    roi_lab = img_lab[y0:y1, x0:x1].astype(np.float32)
    bg_lab = estimate_bg_lab(roi_lab)
    target_lab = sample_ink_lab(img_lab, seed_xy[0], seed_xy[1], bg_lab, half_win=4)

    dist_target = np.linalg.norm(roi_lab - target_lab, axis=2)
    dist_bg = np.linalg.norm(roi_lab - bg_lab, axis=2)
    mask = ((dist_target <= tol) & (dist_bg > 8.0)).astype(np.uint8) * 255

    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
    mask_clean = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)

    pts = []
    if mode == "markers":
        num_labels, _, stats, centroids = cv2.connectedComponentsWithStats(mask_clean, connectivity=8)
        roi_w, roi_h = max(1, x1 - x0), max(1, y1 - y0)
        candidates = []
        giant_curve = False
        for i in range(1, num_labels):
            area = stats[i, cv2.CC_STAT_AREA]
            bw = stats[i, cv2.CC_STAT_WIDTH]
            bh = stats[i, cv2.CC_STAT_HEIGHT]
            if area < 6:
                continue
            if bw > 0.45 * roi_w and area > 120:
                giant_curve = True
                continue
            if bw > 0.6 * roi_w or bh > 0.6 * roi_h:
                continue
            cx, cy = centroids[i]
            candidates.append((cx + x0, cy + y0))
        if giant_curve and len(candidates) < 3:
            mode = "curve"
        else:
            pts = candidates

    if mode == "curve":
        ys, xs = np.where(mask_clean > 0)
        if len(xs) > 0:
            bins = np.linspace(int(xs.min()), int(xs.max()), n_curve_samples + 1)
            for b0, b1 in zip(bins[:-1], bins[1:]):
                sel = (xs >= b0) & (xs <= b1)
                if np.any(sel):
                    pts.append((float(np.median(xs[sel])) + x0, float(np.median(ys[sel])) + y0))

    pts.sort(key=lambda p: p[0])
    return pts


class LivePointEditor:
    def __init__(self, img_rgb, roi_box, seed_xy, mode, init_tol=22.0, n_curve_samples=25):
        self.img = img_rgb
        self.roi_box = roi_box
        self.seed_xy = seed_xy
        self.mode = mode
        self.tol = init_tol
        self.n_curve_samples = n_curve_samples
        self.sort_by_x = (mode != "manual")

        if mode in ("markers", "curve") and seed_xy is not None:
            self.pts = auto_extract_points(img_rgb, roi_box, seed_xy, mode=mode,
                                           tol=self.tol, n_curve_samples=self.n_curve_samples)
        else:
            self.pts = []

        self.fig, self.ax = plt.subplots(figsize=(11.5, 7.5))
        self.ax.imshow(img_rgb)
        if roi_box is not None:
            x0, y0, x1, y1 = roi_box
            self.ax.add_patch(Rectangle((x0, y0), x1 - x0, y1 - y0,
                                        fill=False, edgecolor="cyan", linestyle="--", lw=1.2))
        self.scatter = self.ax.scatter([], [], c="lime", edgecolors="black", s=90, lw=1.2, zorder=10)
        (self.line,) = self.ax.plot([], [], color="red", lw=1.5, alpha=0.75, zorder=9)
        self.texts = []
        self._redraw()

        self.fig.canvas.mpl_connect("button_press_event", self._on_click)
        self.fig.canvas.mpl_connect("key_press_event", self._on_key)
        plt.tight_layout()
        plt.show()

    def _toolbar_active(self):
        tb = getattr(self.fig.canvas, "toolbar", None)
        return bool(tb and getattr(tb, "mode", ""))

    def _redraw(self):
        if self.sort_by_x:
            self.pts.sort(key=lambda p: p[0])
        for t in self.texts:
            t.remove()
        self.texts.clear()

        if self.pts:
            arr = np.array(self.pts)
            self.scatter.set_offsets(arr)
            self.line.set_data(arr[:, 0], arr[:, 1])
            for idx, (px, py) in enumerate(self.pts, start=1):
                t = self.ax.text(px + 6, py - 6, str(idx), color="yellow", fontsize=8,
                                 fontweight="bold", bbox=dict(facecolor="black", alpha=0.55, pad=0.8))
                self.texts.append(t)
        else:
            self.scatter.set_offsets(np.empty((0, 2)))
            self.line.set_data([], [])

        tol_hint = f" | [+]/[-]=Tol({self.tol:.0f})" if self.mode in ("markers", "curve") else ""
        sort_hint = f"[S]=SortX({'ON' if self.sort_by_x else 'OFF'})"
        self.ax.set_title(
            f"REVIEW ({len(self.pts)} pts) — LClick=Add | RClick=Del | {sort_hint}{tol_hint} | [U]=Undo | ENTER=Done",
            fontsize=9.8, fontweight="bold",
        )
        self.fig.canvas.draw_idle()

    def _on_click(self, event):
        if event.inaxes != self.ax or self._toolbar_active():
            return
        if event.button == 1:
            self.pts.append((event.xdata, event.ydata))
            self._redraw()
        elif event.button == 3 and self.pts:
            arr = np.array(self.pts)
            dists = np.hypot(arr[:, 0] - event.xdata, arr[:, 1] - event.ydata)
            nearest = int(np.argmin(dists))
            if dists[nearest] < 35.0:
                self.pts.pop(nearest)
                self._redraw()

    def _on_key(self, event):
        if event.key == "s":
            self.sort_by_x = not self.sort_by_x
            self._redraw()
        elif event.key in ("+", "=", "]") and self.mode in ("markers", "curve"):
            self.tol = min(80.0, self.tol + 4.0)
            self.pts = auto_extract_points(self.img, self.roi_box, self.seed_xy,
                                           mode=self.mode, tol=self.tol,
                                           n_curve_samples=self.n_curve_samples)
            self._redraw()
        elif event.key in ("-", "_") and self.mode in ("markers", "curve"):
            self.tol = max(4.0, self.tol - 4.0)
            self.pts = auto_extract_points(self.img, self.roi_box, self.seed_xy,
                                           mode=self.mode, tol=self.tol,
                                           n_curve_samples=self.n_curve_samples)
            self._redraw()
        elif event.key in ("u", "backspace") and self.pts:
            self.pts.pop()
            self._redraw()
        elif event.key == "enter":
            plt.close(self.fig)


# ==============================================================================
# EXCEL & PLOT HELPERS
# ==============================================================================
def build_axis_columns(axis_val, exact_val, cfg):
    unit_sfx = f" ({cfg['unit']})" if cfg["unit"] else ""
    base_name = cfg["name"]
    cols = {
        f"{base_name}_axis_as_plotted": axis_val,
        f"{base_name}_exact{unit_sfx}": exact_val,
        f"log10({base_name}_exact)": safe_log10(exact_val),
        f"ln({base_name}_exact)": safe_ln(exact_val),
        f"exp({base_name}_exact)": safe_exp(exact_val),
    }
    if cfg["base"] is not None:
        b = cfg["base"]
        cols[f"log_{b:g}({base_name}_exact)"] = safe_logb(exact_val, b)
    if cfg["k"] is not None:
        k = cfg["k"]
        cols[f"{k:g}/{base_name}_exact"] = safe_recip(exact_val, k=k)
    return cols


def apply_excel_formatting(ws, df):
    for col_idx, col_name in enumerate(df.columns, start=1):
        col_letter = ws.cell(row=1, column=col_idx).column_letter
        series = df[col_name]
        max_len = len(str(col_name))

        if pd.api.types.is_integer_dtype(series):
            num_fmt = "0"
        elif pd.api.types.is_float_dtype(series):
            nz = np.abs(series.to_numpy(dtype=float))
            nz = nz[np.isfinite(nz) & (nz > 0)]
            if len(nz) > 0 and (np.median(nz) < 1e-3 or np.median(nz) >= 1e5 or (nz.max() / nz.min() > 1e4)):
                num_fmt = "0.0000E+00"
            else:
                num_fmt = "0.00000"
        else:
            num_fmt = None

        for row_idx in range(2, len(df) + 2):
            cell = ws.cell(row=row_idx, column=col_idx)
            if num_fmt and cell.value is not None:
                cell.number_format = num_fmt
            max_len = max(max_len, len(str(cell.value or "")) if num_fmt is None else 13)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 14), 44)


def apply_panel2_scale(ax, vals, cfg, is_x=True):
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
        set_scale("log", base=cfg["base"])
        set_fmt(FuncFormatter(lambda v, _: f"{v:.3g}" if v > 0 else ""))
        return vals
    if mode == "exp_ticks":
        set_fmt(FuncFormatter(lambda u, _: f"{np.log(u):.3g}" if u > 0 else ""))
        return safe_exp(vals)
    return vals


# ==============================================================================
# MAIN PIPELINE
# ==============================================================================
def run_digitizer():
    print("=" * 68)
    print("  GENERAL SCIENTIFIC CURVE DIGITIZER (linear / log / ln / exp / 1/x)")
    print("=" * 68)

    img_path = pick_image_file()
    if not img_path or not os.path.exists(img_path):
        raise FileNotFoundError("No valid image selected.")

    img_bgr = cv2.imread(img_path)
    if img_bgr is None:
        raise RuntimeError(f"OpenCV could not read image: {img_path}")
    img_rgb = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2RGB)

    default_name = os.path.splitext(os.path.basename(img_path))[0]
    raw_name = input(f"\nDataset / Series name [{default_name}]: ").strip() or default_name
    series_name = re.sub(r'[<>:"/\\|?*]+', "_", raw_name)
    out_dir = os.path.dirname(os.path.abspath(img_path))

    # 1. Configure X & Y axes
    x_cfg = configure_axis("X")
    y_cfg = configure_axis("Y")

    # 2. Oblique 2D Calibration (compensates both rotation/tilt and slight shear)
    print("\n[Window 1] Click the 4 calibration ticks in order: X1 -> X2 -> Y1 -> Y2.")
    cal_picker = ZoomSafePicker(
        img_rgb,
        labels=[f"X1={x_cfg['v1']:g}", f"X2={x_cfg['v2']:g}", f"Y1={y_cfg['v1']:g}", f"Y2={y_cfg['v2']:g}"],
        title="STEP 1: AXIS CALIBRATION (Zoom/Pan allowed before clicking)",
    )
    if len(cal_picker.pts) < 4:
        raise RuntimeError("Calibration incomplete (4 clicks required).")

    p_x1, p_x2, p_y1, p_y2 = [np.array(pt, dtype=float) for pt in cal_picker.pts]
    ux, uy = p_x2 - p_x1, p_y2 - p_y1
    det = cross2d(ux, uy)
    if abs(det) < 1e-6:
        raise ValueError("X and Y calibration vectors are degenerate or collinear.")

    delta = p_y1 - p_x1
    s0 = cross2d(delta, uy) / det
    t0 = cross2d(ux, delta) / det
    p_origin = p_x1 + s0 * ux

    x_tilt_deg = float(np.degrees(np.arctan2(ux[1], ux[0])))
    y_tilt_deg = float(90.0 - abs(np.degrees(np.arctan2(uy[1], uy[0]))))
    print(f"  [Calibration OK] Axis tilt compensated: X={x_tilt_deg:+.2f} deg, Y={y_tilt_deg:+.2f} deg")

    # 3. Extraction Mode
    mode_key = ask_choice(
        "Extraction mode:",
        {
            "1": "Auto-Detect Markers (click plot box corners + 1 marker -> finds all matching symbols)",
            "2": "Auto-Trace Continuous Curve (click plot box corners + 1 line pixel -> samples N points)",
            "3": "Manual Fast-Click (click points directly; press [S] to toggle X-sorting)",
        },
        "1",
    )
    mode = {"1": "markers", "2": "curve", "3": "manual"}[mode_key]

    roi_box, seed_xy, n_samples = None, None, 25
    if mode in ("markers", "curve"):
        if mode == "curve":
            n_samples = max(2, int(ask_float("  Number of points to sample along the curve", default=25)))
        print("\n[Window 2] Click 3 points: (1) Plot Box Top-Left, (2) Plot Box Bottom-Right, (3) 1 Target Marker/Line.")
        seed_picker = ZoomSafePicker(
            img_rgb,
            labels=["1: Box Top-Left", "2: Box Bottom-Right", "3: Target Color/Marker"],
            title="STEP 2: DEFINE PLOT REGION & CLICK 1 TARGET POINT",
        )
        if len(seed_picker.pts) < 3:
            raise RuntimeError("Auto-detect setup incomplete (3 clicks required).")
        roi_box = (seed_picker.pts[0][0], seed_picker.pts[0][1], seed_picker.pts[1][0], seed_picker.pts[1][1])
        seed_xy = seed_picker.pts[2]

    # 4. Interactive Live Review
    print("\n[Window 3] Review points: LClick=Add | RClick=Delete | [+]/[-]=Tol | [S]=SortX | [U]=Undo | ENTER=Done.")
    editor = LivePointEditor(img_rgb, roi_box, seed_xy, mode=mode, init_tol=22.0, n_curve_samples=n_samples)
    if not editor.pts:
        raise RuntimeError("No data points selected.")

    pts = np.array(editor.pts, dtype=float)

    # 5. Forward Map (Pixels -> Axis Values -> Exact Values)
    dx_pts = pts - p_x1
    dy_pts = pts - p_y1
    fx = (dx_pts[:, 0] * uy[1] - dx_pts[:, 1] * uy[0]) / det
    fy = (ux[0] * dy_pts[:, 1] - ux[1] * dy_pts[:, 0]) / det

    ux1, ux2 = float(tick_to_screen_coord(x_cfg["v1"], x_cfg)), float(tick_to_screen_coord(x_cfg["v2"], x_cfg))
    uy1, uy2 = float(tick_to_screen_coord(y_cfg["v1"], y_cfg)), float(tick_to_screen_coord(y_cfg["v2"], y_cfg))

    x_axis = screen_coord_to_tick(ux1 + fx * (ux2 - ux1), x_cfg)
    y_axis = screen_coord_to_tick(uy1 + fy * (uy2 - uy1), y_cfg)
    x_exact = axis_to_exact(x_axis, x_cfg)
    y_exact = axis_to_exact(y_axis, y_cfg)

    # 6. Round-Trip Back-Projection QC Check
    fx_back = (tick_to_screen_coord(x_axis, x_cfg) - ux1) / (ux2 - ux1)
    fy_back = (tick_to_screen_coord(y_axis, y_cfg) - uy1) / (uy2 - uy1)
    pts_back = p_origin + np.outer(fx_back - s0, ux) + np.outer(fy_back + t0, uy)
    pt_err_px = np.hypot(pts_back[:, 0] - pts[:, 0], pts_back[:, 1] - pts[:, 1])
    valid_errs = pt_err_px[np.isfinite(pt_err_px)]
    max_px_err = float(np.max(valid_errs)) if len(valid_errs) else float("nan")

    # 7. Assemble DataFrames
    x_cols = build_axis_columns(x_axis, x_exact, x_cfg)
    y_cols = build_axis_columns(y_axis, y_exact, y_cfg)
    x_exact_col = list(x_cols.keys())[1]
    y_exact_col = list(y_cols.keys())[1]

    df_main = pd.DataFrame({"Point_ID": np.arange(1, len(pts) + 1), **x_cols, **y_cols})
    df_clean = df_main[["Point_ID", x_exact_col, y_exact_col]].copy()
    df_audit = pd.DataFrame({
        "Point_ID": np.arange(1, len(pts) + 1),
        "px_x": pts[:, 0],
        "px_y": pts[:, 1],
        "px_x_backproj": pts_back[:, 0],
        "px_y_backproj": pts_back[:, 1],
        "backproj_err_px": pt_err_px,
        f"{x_cfg['name']}_axis_as_plotted": x_axis,
        x_exact_col: x_exact,
        f"{y_cfg['name']}_axis_as_plotted": y_axis,
        y_exact_col: y_exact,
    })

    # 8. Optional Paper Anchor Check
    anchor_rows = []
    if input("\nOptional QC: Verify against a known value from paper text/table? (y/N): ").strip().lower() == "y":
        ref_type = ask_choice(
            "  Is the known value you are entering:",
            {"1": "EXACT untransformed value", "2": "As printed on the plotted axis"},
            "1",
        )
        kx_in = ask_float(f"  Known {x_cfg['name']} value")
        ky_in = ask_float(f"  Known {y_cfg['name']} value")
        if ref_type == "1":
            kx_exact, ky_exact = kx_in, ky_in
            kx_axis, ky_axis = float(exact_to_axis(kx_in, x_cfg)), float(exact_to_axis(ky_in, y_cfg))
        else:
            kx_axis, ky_axis = kx_in, ky_in
            kx_exact, ky_exact = float(axis_to_exact(kx_in, x_cfg)), float(axis_to_exact(ky_in, y_cfg))

        idx = int(np.nanargmin(np.abs(x_exact - kx_exact)))
        dx_pct = abs(x_exact[idx] - kx_exact) / max(abs(kx_exact), 1e-300) * 100.0
        dy_pct = abs(y_exact[idx] - ky_exact) / max(abs(ky_exact), 1e-300) * 100.0
        dy_dec = f" | {abs(np.log10(y_exact[idx]) - np.log10(ky_exact)):.3f} log10-dec" if (y_exact[idx] > 0 and ky_exact > 0) else ""
        print(f"  -> Nearest point #{idx+1}: X_err = {dx_pct:.2f}% | Y_err = {dy_pct:.2f}%{dy_dec}")
        anchor_rows = [
            {"Metric": "Anchor Nearest Point #", "Value": idx + 1},
            {"Metric": "Anchor X (Exact Known -> Digitized)", "Value": f"{kx_exact:.6g} -> {x_exact[idx]:.6g} ({dx_pct:.2f}%)"},
            {"Metric": "Anchor Y (Exact Known -> Digitized)", "Value": f"{ky_exact:.6g} -> {y_exact[idx]:.6g} ({dy_pct:.2f}%{dy_dec})"},
            {"Metric": "Anchor X/Y (As Plotted)", "Value": f"({kx_axis:.6g}, {ky_axis:.6g}) -> ({x_axis[idx]:.6g}, {y_axis[idx]:.6g})"},
        ]

    df_qc = pd.DataFrame([
        {"Metric": "Source Image", "Value": os.path.basename(img_path)},
        {"Metric": "Series Name", "Value": series_name},
        {"Metric": "Points Extracted", "Value": len(pts)},
        {"Metric": "X Quantity / Unit / Scale", "Value": f"{x_cfg['name']} / {x_cfg['unit'] or '-'} / {x_cfg['mode']} (base={x_cfg['base']}, k={x_cfg['k']})"},
        {"Metric": "Y Quantity / Unit / Scale", "Value": f"{y_cfg['name']} / {y_cfg['unit'] or '-'} / {y_cfg['mode']} (base={y_cfg['base']}, k={y_cfg['k']})"},
        {"Metric": "X Calibration Ticks", "Value": f"{x_cfg['v1']:g} ({p_x1[0]:.1f},{p_x1[1]:.1f}) -> {x_cfg['v2']:g} ({p_x2[0]:.1f},{p_x2[1]:.1f})"},
        {"Metric": "Y Calibration Ticks", "Value": f"{y_cfg['v1']:g} ({p_y1[0]:.1f},{p_y1[1]:.1f}) -> {y_cfg['v2']:g} ({p_y2[0]:.1f},{p_y2[1]:.1f})"},
        {"Metric": "Axis Tilt (X / Y deg)", "Value": f"{x_tilt_deg:+.2f} / {y_tilt_deg:+.2f}"},
        {"Metric": "Max Round-Trip Back-Projection Err", "Value": f"{max_px_err:.2e} px ({'PASS' if max_px_err < 1e-6 else 'CHECK'})"},
        {"Metric": "X Strictly Increasing?", "Value": str(bool(np.all(np.diff(x_exact) > 0)))},
        *anchor_rows,
    ])

    # 9. Console Table + CSV + 4-Sheet Excel Export
    print("\n" + "=" * 78)
    print(f"  EXACT & TRANSFORMED DATA — {series_name} (N = {len(pts)})")
    print("=" * 78)
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 180)
    with pd.option_context("display.float_format", lambda v: f"{v:.4g}"):
        print(df_main.to_string(index=False))

    csv_path = os.path.join(out_dir, f"{series_name}_digitized.csv")
    xlsx_path = os.path.join(out_dir, f"{series_name}_digitized.xlsx")
    df_main.to_csv(csv_path, index=False)
    print(f"\n[Saved] CSV   -> {csv_path}")

    try:
        with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
            df_main.to_excel(writer, sheet_name="Exact_and_Transforms", index=False)
            df_clean.to_excel(writer, sheet_name="Exact_XY_Clean", index=False)
            df_audit.to_excel(writer, sheet_name="Raw_Pixels_Audit", index=False)
            df_qc.to_excel(writer, sheet_name="Calibration_QC", index=False)
            apply_excel_formatting(writer.sheets["Exact_and_Transforms"], df_main)
            apply_excel_formatting(writer.sheets["Exact_XY_Clean"], df_clean)
            apply_excel_formatting(writer.sheets["Raw_Pixels_Audit"], df_audit)
            apply_excel_formatting(writer.sheets["Calibration_QC"], df_qc)
        print(f"[Saved] Excel -> {xlsx_path}")
    except ImportError:
        print("[Note] Install openpyxl (`pip install openpyxl`) to enable Excel .xlsx export.")

    # 10. 3-Panel Validation QC Plot
    fig, axes = plt.subplots(1, 3, figsize=(18.5, 5.6))

    axes[0].imshow(img_rgb)
    axes[0].plot([p_x1[0], p_x2[0]], [p_x1[1], p_x2[1]], color="cyan", ls="--", lw=1.4, label="Calib axes")
    axes[0].plot([p_y1[0], p_y2[0]], [p_y1[1], p_y2[1]], color="cyan", ls="--", lw=1.4)
    axes[0].plot(pts_back[:, 0], pts_back[:, 1], color="red", lw=1.9, alpha=0.85, label="Reconstructed")
    axes[0].scatter(pts_back[:, 0], pts_back[:, 1], facecolors="none", edgecolors="lime", s=95, lw=1.8, label="Back-proj pts")
    for idx, (xb, yb) in enumerate(pts_back, start=1):
        axes[0].text(xb + 5, yb - 5, str(idx), color="yellow", fontsize=7.5, fontweight="bold",
                     bbox=dict(facecolor="black", alpha=0.55, pad=0.6))
    axes[0].set_title(f"1. Direct Overlay Check\n(Back-proj err = {max_px_err:.1e} px)")
    axes[0].legend(loc="best", fontsize=8)
    axes[0].axis("off")

    x_p2 = apply_panel2_scale(axes[1], x_axis, x_cfg, is_x=True)
    y_p2 = apply_panel2_scale(axes[1], y_axis, y_cfg, is_x=False)
    axes[1].plot(x_p2, y_p2, "o-", color="navy", lw=1.8, ms=5.5)
    xu = f" ({x_cfg['unit']})" if x_cfg["unit"] else ""
    yu = f" ({y_cfg['unit']})" if y_cfg["unit"] else ""
    axes[1].set_xlabel(f"{x_cfg['name']}{xu}  [{x_cfg['mode']}]")
    axes[1].set_ylabel(f"{y_cfg['name']}{yu}  [{y_cfg['mode']}]")
    axes[1].set_title("2. Original-Scale Reconstruction\n(Compare shape vs. Panel 1)")
    axes[1].grid(True, which="both", ls="--", alpha=0.45)

    axes[2].plot(x_exact, y_exact, "s-", color="darkgreen", lw=1.8, ms=5.5)
    axes[2].set_xlabel(f"{x_cfg['name']} (exact){xu}")
    axes[2].set_ylabel(f"{y_cfg['name']} (exact){yu}")
    axes[2].set_title("3. Exact Untransformed Values\n(True physical X-Y data)")
    axes[2].grid(True, which="both", ls="--", alpha=0.45)

    plt.suptitle(f"General Curve Digitization QC — {series_name}", fontsize=13, fontweight="bold")
    plt.tight_layout()
    qc_fig_path = os.path.join(out_dir, f"{series_name}_QC_validation.png")
    plt.savefig(qc_fig_path, dpi=250)
    print(f"[Saved] QC Plot -> {qc_fig_path}")
    plt.show()


if __name__ == "__main__":
    run_digitizer()
