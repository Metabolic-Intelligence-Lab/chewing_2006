#!/usr/bin/env python3
"""Re-derive chewing-cycle counts from raw device recordings (any folder).

Use on the raw recordings of earlier studies (glucose 2024, trigeminal neuralgia
2025, ...) once they are recovered, to replace the legacy run-based "number of
chews" with the peak-based cycle count of the JOR manuscript.

Accepts, recursively, both device formats:
  * dashboard CSV  : header "Data,Orario,Dato", one row per sample, "Dato" = "ch1 ch2"
  * CoolTerm capture: "HH:MM:SS<TAB>ch1 ch2" per line (2022 Maker Faire device)

For every file and every channel that looks like a masseter (both channels for
bilateral recordings, channel 1 only with --channel 1) it reports: duration,
effective sampling rate, bouts, legacy chews (official run count), peak cycles,
merging factor (cycles / legacy chews), envelope floor inside bouts, chewing
frequency (1 / median inter-cycle interval) and the spectral peak.

Usage:
    python3 analysis/tools/recount_cycles.py <raw_folder> [--out counts.csv] [--channel 1|2|both]
"""
from __future__ import annotations

import argparse
import glob
import os
import pathlib
import re
import sys

import numpy as np
import pandas as pd

SRC = pathlib.Path(__file__).resolve().parents[1] / "src"
sys.path.insert(0, str(SRC))
import official          # noqa: E402
import chew_cycles       # noqa: E402

FS = official.SAMPLING_RATE


def load_any(path):
    """Return (array[n, 2], fs_eff) for either device format, or None."""
    with open(path, errors="ignore") as fh:
        head = fh.readline()
    if head.lower().startswith("data,orario"):
        arr = official.load_and_preprocess_data(path)
        df = pd.read_csv(path)
        ts = pd.to_datetime(df["Data"].astype(str) + " " + df["Orario"].astype(str), errors="coerce").dropna()
        span = (ts.iloc[-1] - ts.iloc[0]).total_seconds() if len(ts) > 1 else 0
        fs = (len(ts) - 1) / span if span > 0 else FS
        return arr, (fs if 50 < fs < 200 else FS)
    ts, rows = [], []
    for line in open(path, errors="ignore"):
        p = line.split()
        if len(p) >= 3 and re.match(r"^\d\d:\d\d:\d\d$", p[0]):
            try:
                rows.append((int(p[1]), int(p[2]))); ts.append(p[0])
            except ValueError:
                continue
    if len(rows) < 100:
        return None
    t = pd.to_datetime(pd.Series(ts), format="%H:%M:%S"); span = (t.iloc[-1] - t.iloc[0]).total_seconds()
    fs = (len(rows) - 1) / span if span > 0 else FS
    return np.asarray(rows, float), (fs if 50 < fs < 200 else FS)


def analyse_channel(sig, fs_eff):
    """Official bout segmentation + legacy run count + peak-based cycles on one channel."""
    mast = official.adjust_signal(sig, FS)
    try:
        _a, _d, thr = official.compute_start_and_threshold(mast, FS)
        phases = official.identify_mastication_phases(mast, thr, FS)
    except Exception:
        return None
    if not phases:
        return dict(bouts=0)
    msum = official.compute_metrics_on_events(mast, phases, FS)
    ici, n_cyc, floors = [], 0, []
    for s, e in phases:
        cyc, _sm = chew_cycles.detect_cycles_in_bout(mast[s:e], FS)
        pk = [c[0] for c in cyc]; n_cyc += len(pk)
        ici += list(np.diff(pk) / FS); floors.append(np.percentile(mast[s:e], 10))
    ici = np.array([x for x in ici if 0 < x < 3])
    chewing_time = sum(e - s for s, e in phases) / FS
    return dict(bouts=len(phases), chewing_time_s=chewing_time * FS / fs_eff,
                legacy_chews=int(msum["count_total"]), legacy_cycle_time_s=msum["mean_cycle_time_s"],
                peak_cycles=int(n_cyc), merging_factor=(n_cyc / msum["count_total"]) if msum["count_total"] else np.nan,
                floor_p10=float(np.median(floors)), chew_freq_hz=float(fs_eff / FS / np.median(ici)) if len(ici) else np.nan,
                spectral_peak_hz=chew_cycles._welch_peak(mast, phases, FS) * fs_eff / FS,
                work_rate=msum["work_rate"])


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("raw_folder"); ap.add_argument("--out", default=None)
    ap.add_argument("--channel", default="1", choices=["1", "2", "both"],
                    help="which channel(s) to treat as masseter (both for bilateral 2022 recordings)")
    a = ap.parse_args()
    files = sorted(glob.glob(os.path.join(a.raw_folder, "**", "*.txt"), recursive=True))
    rows = []
    for f in files:
        loaded = load_any(f)
        if loaded is None:
            continue
        arr, fs_eff = loaded
        chans = [0] if a.channel == "1" else [1] if a.channel == "2" else [0, 1]
        for ch in chans:
            r = analyse_channel(arr[:, ch], fs_eff)
            if r is None:
                continue
            rows.append(dict(file=os.path.relpath(f, a.raw_folder), channel=ch + 1, n_samples=len(arr),
                             duration_s=len(arr) / fs_eff, fs_eff=fs_eff, **r))
    df = pd.DataFrame(rows)
    out = a.out or os.path.join(a.raw_folder, "recount_cycles.csv")
    df.to_csv(out, index=False)
    pd.set_option("display.width", 220, "display.max_columns", 30)
    print(df.round(2).to_string(index=False))
    d = df.dropna(subset=["merging_factor"])
    if len(d):
        print(f"\n{len(df)} channel-recordings; merging factor median {d.merging_factor.median():.2f} "
              f"[{d.merging_factor.quantile(.25):.2f}-{d.merging_factor.quantile(.75):.2f}]; floor >= 1 a.u. in "
              f"{100 * (d.floor_p10 >= 1).mean():.0f}%; chewing frequency {d.chew_freq_hz.median():.2f} Hz; saved -> {out}")


if __name__ == "__main__":
    main()
