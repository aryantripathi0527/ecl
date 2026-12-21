"""
Batch-run ecl_suite.py on the ECLectic dataset and build the calibration curve.

Usage (from the folder containing ecl_suite.py and this file):
    python batch_eclectic.py "C:\\Users\\aryan\\ecl_data\\Videos_ECL_Chronoamperopetry"

Concentration is read from file names like 14E2_1_2_4uM_17.mp4  (0-5uM = 0.5 uM).
Outputs go to .\\eclectic_results
"""
import csv
import glob
import os
import re
import sys

import numpy as np

import ecl_suite

video_dir = sys.argv[1] if len(sys.argv) > 1 else "Videos_ECL_Chronoamperopetry"
out_dir = sys.argv[2] if len(sys.argv) > 2 else "eclectic_results"
os.makedirs(out_dir, exist_ok=True)

videos = sorted(glob.glob(os.path.join(video_dir, "*.mp4")))
if not videos:
    sys.exit(f"No .mp4 files found in {video_dir}")
print(f"Found {len(videos)} videos")

# Parse all videos and their concentrations
entries = []
for v in videos:
    name = os.path.basename(v)
    m = re.search(r"_([\d-]+)uM_", name)
    if not m:
        print(f"  skip (no concentration in name): {name}")
        continue
    conc = float(m.group(1).replace("-", "."))
    entries.append((v, name, conc))

# Sort: highest concentration first so we get a good ROI from a bright run
entries.sort(key=lambda e: -e[2])

vid_out = os.path.join(out_dir, "videos")
bright_roi = None   # path to _roi_mask.png from the brightest run

rows = []
for i, (v, name, conc) in enumerate(entries, 1):
    print(f"\n[{i}/{len(entries)}] {name}  ->  {conc} uM")
    try:
        ecl_suite.run_video(v, vid_out, roi_from=bright_roi)
    except SystemExit as e:
        print(f"  FAILED: {e}")
        continue
    stem = os.path.splitext(name)[0].replace(".", "_")
    roi_path = os.path.join(vid_out, f"{stem}_roi_mask.png")
    if bright_roi is None and os.path.exists(roi_path):
        bright_roi = roi_path
        print(f"  ** Using this ROI for subsequent dark runs: {roi_path}")
    data = np.genfromtxt(os.path.join(vid_out, f"{stem}_intensity_data.csv"),
                         delimiter=",", names=True)
    t = data["time_s"]
    corr = data["mean_red_corrected"]
    sm = data["mean_red_smoothed"]
    rows.append({
        "video": name,
        "concentration": conc,
        "peak": round(float(sm.max()), 4),
        "area": round(float(np.trapezoid(np.clip(corr, 0, None), t)), 4),
        "saturated_pct_max": round(float(data["saturated_pct"].max()), 3),
    })

summary = os.path.join(out_dir, "all_runs.csv")
with open(summary, "w", newline="") as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
    w.writeheader()
    w.writerows(rows)
print(f"\nPer-run summary -> {summary}")

for metric in ("peak", "area"):
    path = os.path.join(out_dir, f"calib_{metric}.csv")
    with open(path, "w", newline="") as f:
        f.write("concentration,intensity\n")
        for r in rows:
            f.write(f"{r['concentration']},{r[metric]}\n")
    ecl_suite.run_calib(path, out_dir)

print(f"\nDone. Everything is in {os.path.abspath(out_dir)}")
