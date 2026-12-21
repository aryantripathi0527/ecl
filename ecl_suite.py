"""
ECL Suite — unified ElectroChemiluminescence image / video / calibration tool
=============================================================================
Merges the earlier internship scripts (ecl_video_analyzer.py, roi_extractor.py,
Hough-circle video script) into one multi-purpose CLI.

Modes
-----
  video  : intensity-vs-time from a phone video (.mp4 / .LS / .mov ...)
  raw    : dark-frame-corrected ROI analysis from RAW stills (DNG/CR2/NEF/ARW)
  calib  : calibration curve, linear range and LOD from concentration data

Usage
-----
  python ecl_suite.py video  clip.LS            [--out DIR] [--baseline-frames 15] [--roi auto|hough|threshold]
  python ecl_suite.py raw    black_dir ecl_dir  [--out DIR] [--name sample_01]     [--roi auto|hough|threshold]
  python ecl_suite.py calib  calibration.csv    [--out DIR]

  calibration.csv needs columns: concentration,intensity
  (repeat a concentration for replicates; rows with concentration 0 are blanks -> LOD)

Key design choices
------------------
  * ROI is detected ONCE on a background-subtracted reference image and reused,
    so dark/baseline frames are measured in the same place as bright ones.
  * ROI = Hough circle (electrode/well geometry) with brightness-threshold fallback.
  * Background is subtracted (black frames for RAW, pre-reaction frames for video).
  * Saturated-pixel fraction is reported so clipped peaks are visible.
  * Video time comes from the container timestamps (handles variable frame rate).

Dependencies
------------
  pip install opencv-python numpy matplotlib openpyxl
  optional: rawpy (raw mode), scipy (saturation fit in calib mode)
"""

import argparse
import csv
import os
import shutil
import sys
import tempfile
from datetime import datetime

import cv2
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from openpyxl import Workbook, load_workbook
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill
from openpyxl.styles import Side
from openpyxl.utils import get_column_letter

RAW_EXT = (".dng", ".raw", ".arw", ".cr2", ".nef")

# ══════════════════════════════════════════════════════════════════════════
# Excel styling
# ══════════════════════════════════════════════════════════════════════════
C_DARK, C_MID, C_LIGHT, C_PEAK = "1F4E79", "2E75B6", "DEEAF1", "FFE699"
THIN = Border(*(Side(style="thin"),) * 4)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _hdr(cell, bg=C_DARK):
    cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", start_color=bg)
    cell.alignment, cell.border = CENTER, THIN


def _dat(cell, bg="FFFFFF", bold=False, color="000000"):
    cell.font = Font(name="Arial", size=10, bold=bold, color=color)
    cell.fill = PatternFill("solid", start_color=bg)
    cell.alignment, cell.border = CENTER, THIN


def _kv_block(ws, start_row, items, title=None):
    r = start_row
    if title:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        _hdr(ws.cell(row=r, column=1, value=title), C_MID)
        r += 1
    for k, v in items:
        _dat(ws.cell(row=r, column=1, value=k), C_LIGHT, bold=True)
        _dat(ws.cell(row=r, column=2, value=v))
        r += 1
    return r


def _add_image(ws, path, anchor, w=None, h=None):
    if path and os.path.exists(path):
        img = XLImage(path)
        if w and h:
            img.width, img.height = w, h
        ws.add_image(img, anchor)


# ══════════════════════════════════════════════════════════════════════════
# ROI detection  (shared by all image modes)
# ══════════════════════════════════════════════════════════════════════════

def _to_u8(img):
    img = img.astype(np.float32)
    if img.ndim == 3:
        img = 0.2126 * img[..., 0] + 0.7152 * img[..., 1] + 0.0722 * img[..., 2]
    return cv2.normalize(img, None, 0, 255, cv2.NORM_MINMAX).astype(np.uint8)


def roi_hough(gray_u8):
    blur = cv2.GaussianBlur(gray_u8, (9, 9), 2)
    h, w = gray_u8.shape
    circles = cv2.HoughCircles(blur, cv2.HOUGH_GRADIENT, dp=1.2,
                               minDist=min(h, w) // 4, param1=100, param2=30,
                               minRadius=10, maxRadius=min(h, w) // 2)
    if circles is None:
        return None
    # choose the circle whose interior is brightest (the emitting electrode)
    best, best_val = None, -1
    for x, y, r in np.around(circles[0]).astype(int):
        m = np.zeros_like(gray_u8)
        cv2.circle(m, (x, y), r, 255, -1)
        v = gray_u8[m > 0].mean() if m.any() else -1
        if v > best_val:
            best, best_val = m, v
    return best


def roi_threshold(gray_u8, pct=99.5):
    thr = np.percentile(gray_u8, pct)
    binary = (gray_u8 >= max(thr, 1)).astype(np.uint8) * 255
    k = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (15, 15))
    binary = cv2.morphologyEx(binary, cv2.MORPH_CLOSE, k, iterations=2)
    binary = cv2.morphologyEx(binary, cv2.MORPH_OPEN, k, iterations=1)
    n, labels, stats, _ = cv2.connectedComponentsWithStats(binary, 8)
    if n <= 1:
        return None
    largest = np.argmax(stats[1:, cv2.CC_STAT_AREA]) + 1
    return np.where(labels == largest, 255, 0).astype(np.uint8)


def detect_roi(reference_img, method="auto"):
    """reference_img: background-subtracted image (any dtype, RGB or gray)."""
    g = _to_u8(reference_img)
    mask, used = None, None
    if method in ("auto", "hough"):
        mask, used = roi_hough(g), "hough"
    if mask is None and method in ("auto", "threshold"):
        mask, used = roi_threshold(g), "threshold"
    if mask is None:
        sys.exit("[ERROR] ROI detection failed (no circle, no bright region).")
    print(f"  ROI method : {used}   pixels: {int((mask > 0).sum())}")
    return mask, used


def save_overlay(img_rgb_u8, mask, path):
    ov = cv2.cvtColor(img_rgb_u8, cv2.COLOR_RGB2BGR).copy()
    cnts, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    cv2.drawContours(ov, cnts, -1, (0, 255, 0), 2)
    cv2.imwrite(path, ov)
    return path


# ══════════════════════════════════════════════════════════════════════════
# Cumulative run log (TXT + Excel), shared by video and raw modes
# ══════════════════════════════════════════════════════════════════════════
LOG_HEADERS = ["#", "Run", "Mode", "Timestamp", "Source", "ROI method",
               "ROI pixels", "Mean red (bg-corr)", "Peak / max red",
               "Integrated signal", "Saturated %", "Status"]
LOG_WIDTHS = [5, 26, 8, 20, 34, 12, 12, 18, 16, 18, 12, 9]
SUMMARY_LABEL = "TOTAL AVERAGE"


def append_run_log(out_dir, row):
    xl = os.path.join(out_dir, "results_log.xlsx")
    rows = []
    if os.path.exists(xl):
        ws_old = load_workbook(xl).active
        for r in ws_old.iter_rows(min_row=2, values_only=True):
            if r[1] and r[1] != SUMMARY_LABEL:       # drop old summary row(s)
                rows.append(list(r[1:]))
    rows.append(row)

    wb = Workbook()
    ws = wb.active
    ws.title = "ECL Runs"
    for i, (h, w) in enumerate(zip(LOG_HEADERS, LOG_WIDTHS), 1):
        _hdr(ws.cell(row=1, column=i, value=h))
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    for n, r in enumerate(rows, 1):
        bg = C_LIGHT if n % 2 == 0 else "FFFFFF"
        for ci, v in enumerate([n] + list(r), 1):
            c = ws.cell(row=n + 1, column=ci, value=v)
            ok = v == "OK"
            _dat(c, bg, bold=(ci == 12), color=("006100" if ok else "9C0006") if ci == 12 else "000000")
    last = len(rows) + 1
    sr = last + 1
    for ci in range(1, len(LOG_HEADERS) + 1):
        _hdr(ws.cell(row=sr, column=ci), C_MID)
    ws.cell(row=sr, column=2, value=SUMMARY_LABEL)
    for col in (8, 9, 10, 11):
        L = get_column_letter(col)
        c = ws.cell(row=sr, column=col, value=f"=AVERAGE({L}2:{L}{last})")
        c.number_format = "#,##0.00"
    wb.save(xl)

    with open(os.path.join(out_dir, "results_log.txt"), "a") as f:
        f.write("=" * 60 + "\n")
        for h, v in zip(LOG_HEADERS[1:], row):
            f.write(f"{h:<20}: {v}\n")
        f.write("\n")
    print(f"  Run log    -> {xl}")


# ══════════════════════════════════════════════════════════════════════════
# MODE 1 : VIDEO
# ══════════════════════════════════════════════════════════════════════════

def _open_video(path):
    tmp = None
    if path.upper().endswith(".LS"):           # .LS = MP4 with another extension
        fd, tmp = tempfile.mkstemp(suffix=".mp4")
        os.close(fd)
        shutil.copy2(path, tmp)
        path = tmp
    cap = cv2.VideoCapture(path)
    if not cap.isOpened():
        sys.exit(f"[ERROR] Cannot open video: {path}")
    return cap, tmp


def run_video(video, out_dir, baseline_frames=15, roi_method="auto", smooth=5,
              roi_from=None):
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(video))[0].replace(".", "_")
    P = lambda s: os.path.join(out_dir, f"{stem}_{s}")
    print(f"\n{'=' * 60}\n  VIDEO MODE : {os.path.basename(video)}\n{'=' * 60}")

    # Pass 1 — baseline average, max projection, timestamps
    cap, tmp = _open_video(video)
    fps = cap.get(cv2.CAP_PROP_FPS) or 30.0
    base_acc, n_base, maxproj, minproj, times = None, 0, None, None, []
    i = 0
    while True:
        ok, bgr = cap.read()
        if not ok:
            break
        t_ms = cap.get(cv2.CAP_PROP_POS_MSEC)
        times.append(t_ms / 1000.0 if t_ms > 0 or i == 0 else i / fps)
        rgb = cv2.cvtColor(bgr, cv2.COLOR_BGR2RGB)
        if i < max(baseline_frames, 0):
            base_acc = rgb.astype(np.float64) if base_acc is None else base_acc + rgb
            n_base += 1
        maxproj = rgb.copy() if maxproj is None else np.maximum(maxproj, rgb)
        minproj = rgb.copy() if minproj is None else np.minimum(minproj, rgb)
        i += 1
    cap.release()
    n_frames = i
    if n_frames == 0:
        sys.exit("[ERROR] No frames decoded.")
    times = np.array(times)
    times -= times[0]
    # Baseline: first N frames, or per-pixel minimum if N <= 0 (robust when the
    # reaction starts immediately).  Default is the minimum projection.
    baseline = ((base_acc / n_base) if baseline_frames > 0 else minproj).astype(np.float32)
    if baseline_frames <= 0:
        n_base = 0
    print(f"  Frames     : {n_frames}   duration: {times[-1]:.2f} s   "
          f"baseline frames: {n_base}")

    # ROI once, on (max projection − baseline), or reuse from another run
    if roi_from and os.path.exists(roi_from):
        mask = cv2.imread(roi_from, cv2.IMREAD_GRAYSCALE)
        roi_used = f"reused:{os.path.basename(roi_from)}"
        print(f"  ROI reused from {roi_from}  pixels: {int((mask > 0).sum())}")
    else:
        ref = np.clip(maxproj.astype(np.float32) - baseline, 0, None)
        mask, roi_used = detect_roi(ref, roi_method)
    sel = mask > 0
    base_red = float(baseline[..., 0][sel].mean())

    # Pass 2 — per-frame ROI red, background-corrected
    cap, _ = _open_video(video) if tmp is None else (cv2.VideoCapture(tmp), None)
    raw_red, sat_pct, peak_rgb, peak_val = [], [], None, -1e9
    while True:
        ok, bgr = cap.read()
        if not ok:
            break
        red = bgr[..., 2][sel]
        v = float(red.mean())
        raw_red.append(v)
        sat_pct.append(100.0 * float((red >= 254).mean()))
        if v > peak_val:
            peak_val, peak_rgb = v, cv2.cvtColor(bgr, cv2.COLOR_BGR2RGB)
    cap.release()
    if tmp and os.path.exists(tmp):
        os.remove(tmp)

    raw_red = np.array(raw_red)
    times = times[:len(raw_red)]
    corr = raw_red - base_red
    sm = (np.convolve(corr, np.ones(smooth) / smooth, mode="same")
          if smooth > 1 and len(corr) > smooth else corr.copy())
    pk = int(np.argmax(sm))
    auc = float(np.trapezoid(np.clip(corr, 0, None), times))
    sat_peak = sat_pct[pk]

    print(f"  Baseline red   : {base_red:.2f}")
    print(f"  Peak (smoothed): {sm[pk]:.2f} at {times[pk]:.3f} s (frame {pk})")
    print(f"  Integrated     : {auc:.2f} intensity·s")
    if sat_peak > 1:
        print(f"  [WARNING] {sat_peak:.1f}% of ROI pixels saturated at peak")

    # Images
    cv2.imwrite(P("roi_mask.png"), mask)
    save_overlay(peak_rgb, mask, P("roi_overlay.png"))
    cv2.imwrite(P("peak_frame.png"), cv2.cvtColor(peak_rgb, cv2.COLOR_RGB2BGR))

    # Plot
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.plot(times, corr, color="#9BB7D4", lw=0.8, label="Background-corrected")
    ax.plot(times, sm, color="#1F4E79", lw=1.6, label=f"Smoothed ({smooth} frames)")
    ax.axvline(times[pk], color="#C00000", ls="--", lw=1.1,
               label=f"Peak {times[pk]:.2f} s")
    ax.axhline(0, color="gray", lw=0.6)
    ax.set_xlabel("Time (s)")
    ax.set_ylabel("Mean red intensity − baseline")
    ax.set_title("ECL intensity vs time")
    ax.grid(alpha=0.3)
    ax.legend()
    fig.tight_layout()
    fig.savefig(P("intensity_profile.png"), dpi=150)
    plt.close(fig)

    # CSV
    with open(P("intensity_data.csv"), "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["frame", "time_s", "mean_red_raw", "mean_red_corrected",
                    "mean_red_smoothed", "saturated_pct"])
        for k in range(len(times)):
            w.writerow([k, round(times[k], 6), round(raw_red[k], 4),
                        round(corr[k], 4), round(sm[k], 4), round(sat_pct[k], 3)])

    # Excel report
    wb = Workbook()
    ws = wb.active
    ws.title = "Intensity Data"
    heads = ["Frame", "Time (s)", "Raw red", "Corrected", "Smoothed", "Saturated %"]
    for c, h in enumerate(heads, 1):
        _hdr(ws.cell(row=1, column=c, value=h))
        ws.column_dimensions[get_column_letter(c)].width = 14
    ws.freeze_panes = "A2"
    for k in range(len(times)):
        bg = C_PEAK if k == pk else "FFFFFF"
        vals = [k, round(times[k], 6), round(raw_red[k], 3), round(corr[k], 3),
                round(sm[k], 3), round(sat_pct[k], 3)]
        for c, v in enumerate(vals, 1):
            _dat(ws.cell(row=k + 2, column=c, value=v), bg, bold=(k == pk))
    last = len(times) + 1

    ch = ScatterChart()
    ch.title, ch.style = "Smoothed ECL intensity vs time", 13
    ch.x_axis.title, ch.y_axis.title = "Time (s)", "Intensity − baseline"
    ch.width, ch.height = 24, 12
    s = Series(Reference(ws, min_col=5, min_row=1, max_row=last),
               Reference(ws, min_col=2, min_row=2, max_row=last), title_from_data=True)
    s.marker.symbol = "none"
    s.smooth = False
    ch.series.append(s)

    ss = wb.create_sheet("Summary")
    ss.column_dimensions["A"].width, ss.column_dimensions["B"].width = 28, 30
    _kv_block(ss, 1, [
        ("Video", os.path.basename(video)),
        ("Frames analysed", len(times)),
        ("Duration (s)", round(float(times[-1]), 4)),
        ("Nominal FPS", round(fps, 3)),
        ("Baseline frames", n_base),
        ("Baseline red", round(base_red, 3)),
        ("ROI method", roi_used),
        ("ROI pixels", int(sel.sum())),
        ("Peak frame", pk),
        ("Peak time (s)", round(float(times[pk]), 4)),
        ("Peak intensity (smoothed, corr.)", round(float(sm[pk]), 4)),
        ("Integrated signal (intensity·s)", round(auc, 4)),
        ("Saturated % at peak", round(sat_peak, 3)),
        ("Generated", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
    ], title="ECL video summary")
    ss.add_chart(ch, "D1")
    _add_image(ss, P("intensity_profile.png"), "D26", 720, 300)
    _add_image(ss, P("roi_overlay.png"), "A18", 320, 240)
    wb.save(P("report.xlsx"))

    append_run_log(out_dir, [stem, "video", datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                             os.path.basename(video), roi_used, int(sel.sum()),
                             round(float(sm[pk]), 3), round(float(raw_red.max()), 3),
                             round(auc, 3), round(sat_peak, 3), "OK"])
    print(f"  Outputs    -> {os.path.abspath(out_dir)}\n")


# ══════════════════════════════════════════════════════════════════════════
# MODE 2 : RAW stills  (black-frame average subtraction)
# ══════════════════════════════════════════════════════════════════════════

def _load_raw(path):
    import rawpy
    with rawpy.imread(path) as raw:
        return raw.postprocess(demosaic_algorithm=rawpy.DemosaicAlgorithm.AHD,
                               use_camera_wb=False, no_auto_bright=True,
                               output_bps=16, gamma=(1, 1)).astype(np.float64)


def _average_folder(folder, label, limit=10):
    files = sorted(os.path.join(folder, f) for f in os.listdir(folder)
                   if f.lower().endswith(RAW_EXT))[:limit]
    if not files:
        sys.exit(f"[ERROR] No RAW files in {label} folder: {folder}")
    acc, used = None, 0
    for f in files:
        img = _load_raw(f)
        if acc is None:
            acc = img
        elif img.shape != acc.shape:
            print(f"  [WARNING] shape mismatch, skipped: {os.path.basename(f)}")
            continue
        else:
            acc += img
        used += 1
    print(f"  [{label}] averaged {used}/{len(files)} frames")
    return (acc / used).astype(np.float32), used     # divide by frames actually used


def _save16(img, path):
    u16 = np.clip(img, 0, 65535).astype(np.uint16)
    cv2.imwrite(path, cv2.cvtColor(u16, cv2.COLOR_RGB2BGR) if u16.ndim == 3 else u16)
    return u16


def run_raw(black_dir, ecl_dir, out_dir, name=None, roi_method="auto"):
    os.makedirs(out_dir, exist_ok=True)
    stem = name or f"{os.path.basename(os.path.normpath(ecl_dir))}_minus_" \
                   f"{os.path.basename(os.path.normpath(black_dir))}"
    P = lambda s: os.path.join(out_dir, f"{stem}_{s}")
    print(f"\n{'=' * 60}\n  RAW MODE : {stem}\n{'=' * 60}")

    black, nb = _average_folder(black_dir, "BLACK")
    ecl, ne = _average_folder(ecl_dir, "ECL")
    diff = np.clip(ecl - black, 0, 65535)
    for img, s in ((black, "avg_black"), (ecl, "avg_ecl"), (diff, "diff")):
        _save16(img, P(f"{s}_16bit.tif"))

    mask, roi_used = detect_roi(diff, roi_method)
    sel = mask > 0
    red = diff[..., 0][sel]
    ecl_red = ecl[..., 0][sel]
    stats = dict(n=int(red.size), mean=float(red.mean()), mx=float(red.max()),
                 mn=float(red.min()), total=float(red.sum()),
                 pct=float(red.mean() / 65535 * 100),
                 sat=float((ecl_red >= 0.98 * 65535).mean() * 100))

    preview = cv2.normalize(diff, None, 0, 255, cv2.NORM_MINMAX).astype(np.uint8)
    cv2.imwrite(P("roi_mask.png"), mask)
    save_overlay(preview, mask, P("roi_overlay.png"))
    roi_img = diff.copy()
    roi_img[~sel] = 0
    _save16(roi_img, P("roi_pixels_16bit.tif"))
    _save16(diff[..., 0], P("red_channel_16bit.tif"))

    print(f"  Mean red (ROI, bg-corrected): {stats['mean']:.2f}  "
          f"({stats['pct']:.4f}% of full scale)")
    print(f"  Total red: {stats['total']:.0f}   Saturated: {stats['sat']:.2f}%")

    append_run_log(out_dir, [stem, "raw", datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                             f"{ne} ECL / {nb} black", roi_used, stats["n"],
                             round(stats["mean"], 3), round(stats["mx"], 3),
                             round(stats["total"], 0), round(stats["sat"], 3), "OK"])
    print(f"  Outputs  -> {os.path.abspath(out_dir)}\n")
    return stats


# ══════════════════════════════════════════════════════════════════════════
# MODE 3 : CALIBRATION
# ══════════════════════════════════════════════════════════════════════════

def _r2(y, p):
    return 1 - np.sum((y - p) ** 2) / np.sum((y - y.mean()) ** 2)


def run_calib(csv_path, out_dir, r2_target=0.99):
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(csv_path))[0]
    P = lambda s: os.path.join(out_dir, f"{stem}_{s}")
    with open(csv_path) as f:
        rows = [(float(r["concentration"]), float(r["intensity"]))
                for r in csv.DictReader(f)]
    blanks = np.array([y for x, y in rows if x == 0])
    pts = [(x, y) for x, y in rows if x > 0]
    xs = np.array(sorted({x for x, _ in pts}))
    ym = np.array([np.mean([y for x, y in pts if x == c]) for c in xs])
    ysd = np.array([np.std([y for x, y in pts if x == c], ddof=1)
                    if sum(1 for x, _ in pts if x == c) > 1 else 0 for c in xs])
    if len(xs) < 3:
        sys.exit("[ERROR] Need at least 3 non-zero concentrations.")

    fits = {}
    m, b = np.polyfit(xs, ym, 1)
    fits["Linear (full)"] = (f"y = {m:.4f}x + {b:.4f}", _r2(ym, m * xs + b),
                             lambda x, m=m, b=b: m * x + b)
    k, lna = np.polyfit(np.log(xs), np.log(ym), 1)
    fits["Power"] = (f"y = {np.exp(lna):.4f}·x^{k:.4f}",
                     _r2(ym, np.exp(lna) * xs ** k),
                     lambda x, a=np.exp(lna), k=k: a * x ** k)
    try:
        from scipy.optimize import curve_fit
        f_sat = lambda x, a, K, c: a * x / (K + x) + c
        p, _ = curve_fit(f_sat, xs, ym, p0=[ym.max() * 1.5, xs.mean(), 0], maxfev=20000)
        if p[1] > 100 * xs.max():   # K far outside data -> curve is just a line
            raise ValueError
        fits["Saturation"] = (f"y = {p[0]:.3f}·x/({p[1]:.3f}+x) + {p[2]:.3f}",
                              _r2(ym, f_sat(xs, *p)), lambda x, p=p: f_sat(x, *p))
    except Exception:
        pass

    # Linear range: longest run starting above blanks with R² ≥ target
    # Skip concentrations whose mean is indistinguishable from blanks
    if len(blanks) >= 2:
        blank_thr = max(blanks.mean() + 3 * blanks.std(ddof=1),
                        blanks.mean() * 5)   # must be clearly above noise
    elif len(blanks) == 1:
        blank_thr = blanks[0] * 5
    else:
        blank_thr = 0
    start_idx = 0
    for si in range(len(xs)):
        if ym[si] > blank_thr:
            start_idx = si
            break
    xs_lin = xs[start_idx:]
    ym_lin = ym[start_idx:]
    lin_n = 2
    for n in range(3, len(xs_lin) + 1):
        mm, bb = np.polyfit(xs_lin[:n], ym_lin[:n], 1)
        if _r2(ym_lin[:n], mm * xs_lin[:n] + bb) >= r2_target:
            lin_n = n
        else:
            break
    lm, lb = np.polyfit(xs_lin[:lin_n], ym_lin[:lin_n], 1)
    lr2 = _r2(ym_lin[:lin_n], lm * xs_lin[:lin_n] + lb) if lin_n > 2 else 1.0
    lin_start = xs_lin[0]
    lin_end = xs_lin[lin_n - 1]

    if len(blanks) >= 2:
        lod = 3 * blanks.std(ddof=1) / lm
        loq = 10 * blanks.std(ddof=1) / lm
        lod_src = f"3σ of {len(blanks)} blanks / slope"
    elif lin_n > 2:
        s_y = np.sqrt(np.sum((ym[:lin_n] - (lm * xs[:lin_n] + lb)) ** 2) / (lin_n - 2))
        lod, loq = 3.3 * s_y / lm, 10 * s_y / lm
        lod_src = "3.3·s(y/x) / slope (no blanks supplied)"
    else:
        lod = loq = float("nan")
        lod_src = "not computable"

    print(f"\n{'=' * 60}\n  CALIBRATION : {stem}\n{'=' * 60}")
    for kname, (eq, r2, _) in fits.items():
        print(f"  {kname:<14} R²={r2:.4f}   {eq}")
    print(f"  Linear range   {lin_start:g}–{lin_end:g}   y = {lm:.4f}x + {lb:.4f}  R²={lr2:.4f}")
    print(f"  LOD = {lod:.3f}   LOQ = {loq:.3f}   ({lod_src})")

    fig, ax = plt.subplots(figsize=(8, 6))
    ax.errorbar(xs, ym, yerr=ysd if ysd.any() else None, fmt="o", color="#1F4E79",
                capsize=4, label="Mean ± SD" if ysd.any() else "Data")
    xx = np.linspace(xs.min(), xs.max(), 200)
    best = max(fits, key=lambda k: fits[k][1])
    ax.plot(xx, fits[best][2](xx), color="#C00000", lw=1.5,
            label=f"{best} (R²={fits[best][1]:.4f})")
    xl = np.linspace(lin_start, lin_end, 50)
    ax.plot(xl, lm * xl + lb, "--", color="#2E75B6",
            label=f"Linear range (R²={lr2:.4f})")
    ax.set_xlabel("Concentration")
    ax.set_ylabel("ECL intensity")
    ax.set_title("ECL calibration curve")
    ax.grid(alpha=0.3)
    ax.legend()
    fig.tight_layout()
    fig.savefig(P("calibration.png"), dpi=200)
    plt.close(fig)

    wb = Workbook()
    ws = wb.active
    ws.title = "Calibration"
    for c, h in enumerate(["Concentration", "Mean intensity", "SD", "n"], 1):
        _hdr(ws.cell(row=1, column=c, value=h))
        ws.column_dimensions[get_column_letter(c)].width = 18
    for i, c in enumerate(xs):
        n = sum(1 for x, _ in pts if x == c)
        for j, v in enumerate([c, round(ym[i], 4), round(ysd[i], 4), n], 1):
            _dat(ws.cell(row=i + 2, column=j, value=v))
    items = [(k, f"{eq}   (R²={r2:.4f})") for k, (eq, r2, _) in fits.items()]
    items += [("Linear range", f"{lin_start:g} – {lin_end:g}"),
              ("Linear-range fit", f"y = {lm:.4f}x + {lb:.4f}   (R²={lr2:.4f})"),
              ("LOD", round(lod, 4)), ("LOQ", round(loq, 4)), ("LOD method", lod_src)]
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 18, 48
    _kv_block(ws, len(xs) + 4, items, title="Fit results")
    _add_image(ws, P("calibration.png"), "F2", 560, 420)
    wb.save(P("calibration.xlsx"))
    print(f"  Outputs -> {os.path.abspath(out_dir)}\n")


# ══════════════════════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════════════════════

def main():
    ap = argparse.ArgumentParser(description="ECL Suite — video / RAW / calibration")
    sub = ap.add_subparsers(dest="mode", required=True)

    v = sub.add_parser("video", help="intensity-vs-time from a video")
    v.add_argument("video")
    v.add_argument("--out", default="ecl_results")
    v.add_argument("--baseline-frames", type=int, default=0,
                   help="0 = per-pixel minimum over all frames (default); N = mean of first N frames")
    v.add_argument("--roi", choices=["auto", "hough", "threshold"], default="auto")
    v.add_argument("--smooth", type=int, default=5)
    v.add_argument("--roi-from", default=None,
                   help="path to a _roi_mask.png from a bright run (reuse that ROI)")

    r = sub.add_parser("raw", help="black-frame-corrected RAW stills")
    r.add_argument("black_dir")
    r.add_argument("ecl_dir")
    r.add_argument("--out", default="ecl_results")
    r.add_argument("--name")
    r.add_argument("--roi", choices=["auto", "hough", "threshold"], default="auto")

    c = sub.add_parser("calib", help="calibration curve + LOD")
    c.add_argument("csv")
    c.add_argument("--out", default="ecl_results")

    a = ap.parse_args()
    if a.mode == "video":
        if not os.path.isfile(a.video):
            sys.exit(f"[ERROR] File not found: {a.video}")
        run_video(a.video, a.out, a.baseline_frames, a.roi, a.smooth, a.roi_from)
    elif a.mode == "raw":
        for d in (a.black_dir, a.ecl_dir):
            if not os.path.isdir(d):
                sys.exit(f"[ERROR] Folder not found: {d}")
        run_raw(a.black_dir, a.ecl_dir, a.out, a.name, a.roi)
    else:
        run_calib(a.csv, a.out)


if __name__ == "__main__":
    main()
