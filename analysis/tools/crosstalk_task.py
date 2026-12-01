#!/usr/bin/env python3
"""Direct crosstalk estimate from a clench / jaw-opening task (no chewing).

Protocol (see Protocollo_test_crosstalk_IT.md): with the electrodes placed
exactly as in the eating recordings, the participant performs
  * clench : 5 x 3-s bites on the back teeth at moderate force, 5 s rest between
             (masseter active, suprahyoids ideally silent);
  * open   : 5 x 3-s jaw openings against manual resistance under the chin
             (suprahyoids active, masseter ideally silent);
  * (optional) 5 dry swallows, 10 s apart.
Each task is one recording of the dashboard (Data,Orario,Dato).

Analysis per task: bursts of the ACTIVE channel are found as runs of its
envelope above a fraction of its 95th percentile (default 0.3) lasting >= 1 s;
inside each burst the amplitude ratio passive / active channel (medians of
the envelopes, baseline removed) is the crosstalk fraction of that task:
  clench -> submental / masseter  (masseter activity leaking into the submental channel)
  open   -> masseter / submental  (the reverse)
Ratios well below the in-chewing ratio of the eating recordings (~0.8) mean
that the in-bout co-activation is mostly physiological; ratios close to it mean
that the submental channel largely mirrors the masseter by volume conduction.
The lag of the peak cross-correlation inside bursts is reported as well.

Usage:
    python3 analysis/tools/crosstalk_task.py <recording.txt> --task clench|open [--thr 0.3] [--min-dur 1.0]
    python3 analysis/tools/crosstalk_task.py <folder> --task clench     # every .txt in the folder
"""
from __future__ import annotations

import argparse
import glob
import os
import pathlib
import sys

import numpy as np
import pandas as pd

SRC = pathlib.Path(__file__).resolve().parents[1] / "src"
sys.path.insert(0, str(SRC))
import official          # noqa: E402

FS = official.SAMPLING_RATE


def bursts(active, thr_frac, min_dur_s, fs=FS, merge_gap_s=0.5):
    ref = np.percentile(active, 95)
    if ref <= 0:
        return []
    mask = active >= thr_frac * ref
    m = np.concatenate([[0], mask.astype(int), [0]]); d = np.diff(m)
    runs = list(zip(np.where(d == 1)[0], np.where(d == -1)[0]))
    merged = []
    for s, e in runs:
        if merged and s - merged[-1][1] < merge_gap_s * fs:
            merged[-1] = (merged[-1][0], e)
        else:
            merged.append((s, e))
    return [(s, e) for s, e in merged if e - s >= min_dur_s * fs]


def analyse(path, task, thr, min_dur):
    arr = official.load_and_preprocess_data(path)
    mast = official.adjust_signal(arr[:, 0], FS); deg = official.adjust_signal(arr[:, 1], FS)
    active, passive, lab = (mast, deg, "submental/masseter") if task == "clench" else (deg, mast, "masseter/submental")
    rows = []
    for k, (s, e) in enumerate(bursts(active, thr, min_dur), start=1):
        a, p = active[s:e], passive[s:e]
        # rest level of the passive channel just before the burst (2 s), to remove its own baseline
        pre = passive[max(0, s - int(2 * FS)):s]
        p_rest = float(np.median(pre)) if len(pre) else 0.0
        ratio_med = float(max(np.median(p) - p_rest, 0) / (np.median(a) + 1e-9))
        ratio_p95 = float(max(np.percentile(p, 95) - p_rest, 0) / (np.percentile(a, 95) + 1e-9))
        x = (a - a.mean()) / (a.std() + 1e-9); y = (p - p.mean()) / (p.std() + 1e-9)
        L = int(0.4 * FS)
        cc = [np.mean(x[l:] * y[:len(y) - l]) if l >= 0 else np.mean(x[:l] * y[-l:]) for l in range(-L, L + 1)]
        rows.append(dict(file=os.path.basename(path), task=task, burst=k, start_s=s / FS, dur_s=(e - s) / FS,
                         active_median=float(np.median(a)), passive_median=float(np.median(p)), passive_rest=p_rest,
                         ratio_median=ratio_med, ratio_p95=ratio_p95, xcorr_peak=float(np.max(cc)),
                         lag_ms=float((int(np.argmax(cc)) - L) * 1000 / FS), ratio_label=lab))
    return pd.DataFrame(rows)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("path"); ap.add_argument("--task", required=True, choices=["clench", "open"])
    ap.add_argument("--thr", type=float, default=0.3); ap.add_argument("--min-dur", type=float, default=1.0)
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    files = sorted(glob.glob(os.path.join(a.path, "*.txt"))) if os.path.isdir(a.path) else [a.path]
    df = pd.concat([analyse(f, a.task, a.thr, a.min_dur) for f in files], ignore_index=True) if files else pd.DataFrame()
    pd.set_option("display.width", 220, "display.max_columns", 30)
    if len(df):
        print(df.round(3).to_string(index=False))
        print(f"\n{a.task}: {len(df)} bursts in {df.file.nunique()} file(s); crosstalk fraction ({df.ratio_label.iloc[0]}) "
              f"median {df.ratio_median.median():.2f} [{df.ratio_median.quantile(.25):.2f}-{df.ratio_median.quantile(.75):.2f}] "
              f"(p95-based {df.ratio_p95.median():.2f}); lag median {df.lag_ms.median():.0f} ms")
        out = a.out or (os.path.join(a.path, f"crosstalk_{a.task}.csv") if os.path.isdir(a.path) else os.path.splitext(a.path)[0] + f"_crosstalk_{a.task}.csv")
        df.to_csv(out, index=False); print("saved ->", out)
    else:
        print("no bursts found (lower --thr or --min-dur, or check the task)")


if __name__ == "__main__":
    main()
