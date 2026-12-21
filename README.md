# ECL Suite

An open-source Python pipeline for automated smartphone electrochemiluminescence (ECL) video analysis with adaptive ROI detection, per-pixel baseline correction, and dual peak/AUC quantification.

## Features

- **Automatic ROI Detection** — Hough-circle + luminance-threshold fallback; no manual selection needed
- **ROI Reuse** — Pass a bright-run ROI mask to dark/blank videos via `--roi-from`
- **Adaptive Baseline** — Per-pixel minimum-projection across all frames; no dedicated dark-frame acquisition
- **Dual Quantification** — Peak red-channel intensity and time-integrated AUC (area under curve)
- **Calibration Engine** — Linear, power-law, and saturation (Michaelis–Menten) fits with automatic linear-range search, LOD/LOQ
- **RAW/DNG Support** — 16-bit linear pipeline via `rawpy` for gamma-free quantification
- **Batch Processing** — `batch_eclectic.py` sorts by concentration, processes brightest first, reuses ROI
- **Excel Reports** — Per-video `.xlsx` with intensity trace, ROI diagnostics, and calibration summary

## Requirements

```
Python >= 3.8
opencv-python
numpy
scipy
matplotlib
openpyxl
rawpy          # optional, for RAW/DNG mode
```

Install:
```bash
pip install opencv-python numpy scipy matplotlib openpyxl rawpy
```

## Quick Start

### Single Video

```bash
python ecl_suite.py video --input path/to/video.mp4 --output results/
```

### With ROI from a Bright Run

```bash
# Process bright sample first
python ecl_suite.py video --input 250uM.mp4 --output results/

# Reuse its ROI for a dark sample
python ecl_suite.py video --input 0.5uM.mp4 --output results/ \
    --roi-from results/250uM_roi_mask.png
```

### Batch Processing (ECLectic Dataset)

```bash
python batch_eclectic.py --video-dir path/to/videos/ --output-dir results/
```

This automatically:
1. Sorts videos by concentration (highest first)
2. Detects ROI on the brightest video
3. Reuses that ROI for all subsequent (darker) videos
4. Generates per-video Excel reports and a combined calibration CSV

### Calibration

```bash
python ecl_suite.py calibrate \
    --csv results/calib_peak.csv \
    --output results/calibration.png
```

## CLI Reference

### `ecl_suite.py video`

| Argument | Default | Description |
|----------|---------|-------------|
| `--input` | required | Path to video file (.mp4, .avi, .LS) or RAW DNG directory |
| `--output` | `./output` | Output directory |
| `--concentration` | — | Analyte concentration (µM) for labelling |
| `--baseline-frames` | `0` | Number of initial frames for baseline (`0` = min-projection) |
| `--roi-from` | — | Path to `_roi_mask.png` from a previous run |
| `--raw` | `false` | Enable RAW/DNG pipeline |
| `--smoothing` | `5` | Moving-average window for peak detection |

### `ecl_suite.py calibrate`

| Argument | Default | Description |
|----------|---------|-------------|
| `--csv` | required | Calibration CSV (columns: `concentration`, `mean`, `std`) |
| `--output` | `./calibration.png` | Output figure path |
| `--fit` | `all` | Fit type: `linear`, `power`, `saturation`, or `all` |

## Output Files

For each video:
- `{name}_trace.png` — Intensity vs. time profile
- `{name}_roi_overlay.png` — ROI contour on peak frame
- `{name}_roi_mask.png` — Binary ROI mask (reusable via `--roi-from`)
- `{name}_peak_frame.png` — Frame at peak emission
- `{name}_results.xlsx` — Excel report with all metrics

For calibration:
- `calib_peak.csv` / `calib_area.csv` — Tabulated results
- `calibration_combined.png` — Peak + AUC calibration curves

## How It Works

1. **Ingest** — Read video frames; extract VFR timestamps via `CAP_PROP_POS_MSEC`
2. **Baseline** — Compute per-pixel minimum projection across all frames (red channel)
3. **ROI** — Subtract baseline from max-projection; detect brightest circle (Hough) or largest bright region (threshold fallback)
4. **Extract** — For each frame: subtract baseline, compute mean red intensity within ROI → time-intensity trace
5. **Quantify** — Peak = max of smoothed trace; AUC = trapezoidal integral of full trace
6. **Calibrate** — Fit concentration vs. signal; auto-detect linear range above blank threshold

## Validation

Tested on the [ECLectic public dataset](https://zenodo.org/records/7812090) (41 videos, 14 concentrations, 0–250 µM Ru(bpy)₃²⁺/TPrA):

| Metric | Linear Range | R² | CV |
|--------|-------------|-----|-----|
| Peak intensity | 4–16 µM | 0.9995 | 3–7% |
| Integrated AUC | 4–32 µM | 0.997 | 3–7% |

## License

MIT

## Citation

If you use ECL Suite in your research, please cite:

```
Aryan Tripathi (2026). ECL Suite: An Open-Source Pipeline for Automated
Smartphone Electrochemiluminescence Quantification. GitHub.
```
