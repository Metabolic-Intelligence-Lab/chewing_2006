"""Two checks of the cohort results raised in the audit of 3 December 2026 (exploratory; swallow_rhythm.py unchanged).

1. Is the weaker cycle after the signal specific to the signalled swallows? The peak of the cycle that follows an
   interval is computed for every eligible interval (the eligibility rule of A1: four cycles of the same bout on each
   side), as a function of the interval's length; and, among long intervals (2-5 and 2-3.5 times the median), between
   intervals that contain a signal and intervals with no signal within 4 s of their midpoint (participant medians,
   Wilcoxon signed-rank test).
2. Does the size of the interval containing the signal depend on the cycle detector? A weak cycle below the detection
   threshold makes two intervals look like one. The cycles are re-detected with a prominence of 10% instead of 20% of
   the bout's 95th percentile, and the frozen A1 profile (swallow_rhythm.cycle_profile) is recomputed.
Tables: SR_nextpeak_by_length.csv, SR_long_intervals.csv, SR_detector_sensitivity.csv.
"""
from __future__ import annotations

import pathlib
import warnings

import numpy as np
import pandas as pd
from scipy import stats

import chew_cycles
import internal_validation as iv
import official
import swallow_rhythm as sr

BINS = [0, 0.8, 1.2, 1.6, 2.0, 3.0, 5.0, np.inf]
LONG = [(2.0, 5.0), (2.0, 3.5)]
PROM_LOW = 0.10


def _groups(ctx, cycles):
    by = {int(r): g for r, g in cycles.groupby("ID")}
    G = {}
    for c in ctx:
        if int(c["rid"]) in by:
            G.setdefault(int(c["rid"]), []).append(sr._prep(c, by[int(c["rid"])]))
    return G


def next_peak_table(G):
    K = sr.K
    rows = []
    for key, recs in G.items():
        for r in recs:
            n = len(r["pk_t"])
            if n < 2 * K + 2 or not np.isfinite(r["med"]):
                continue
            for j in range(K, n - K - 1):
                if len(set(r["bout"][j - K:j + K + 2])) != 1:
                    continue
                t0, t1 = r["pk_t"][j], r["pk_t"][j + 1]
                rows.append(dict(participant=key, length=r["ivl"][j] / r["med"], next_peak=r["peak"][j + 1] / r["med_peak"],
                                 has_signal=bool(np.any((r["marks"] > t0) & (r["marks"] <= t1))),
                                 no_signal=not bool(np.any(np.abs(r["marks"] - (t0 + t1) / 2) <= 4.0))))
    return pd.DataFrame(rows)


def run(raw_dir, phases_dir, out_dir, official_res=None, cycles=None):
    warnings.simplefilter("ignore")
    out_dir = pathlib.Path(out_dir); T = out_dir / "tables"
    res = official_res if official_res is not None else official.analyze_all(
        raw_dir, ids=set(int(i) for i in pd.read_csv(out_dir / "master_dataset.csv").ID))
    ctx = [c for c in iv._load_context(raw_dir, phases_dir, res) if c["has_ann"] and len(c["annots"])]
    cycles = cycles if cycles is not None else pd.read_csv(out_dir / "chew_cycles.csv")
    D = next_peak_table(_groups(ctx, cycles))
    # 1a. next peak by the length of the preceding interval (participant medians, then median across participants)
    D["bin"] = pd.cut(D.length, BINS, right=False)
    rows = []
    for b, g in D.groupby("bin", observed=True):
        pm = g.groupby("participant").next_peak.median()
        rows.append(dict(length_from=b.left, length_to=b.right, n_intervals=len(g), n_participants=len(pm),
                         next_peak_median=float(pm.median())))
    pd.DataFrame(rows).to_csv(T / "SR_nextpeak_by_length.csv", index=False)
    # 1b. long intervals with vs without a signal
    rows = []
    for lo, hi in LONG:
        S = D[(D.length >= lo) & (D.length < hi)]
        a = S[S.has_signal].groupby("participant"); b = S[S.no_signal & ~S.has_signal].groupby("participant")
        A, B = a.next_peak.median(), b.next_peak.median()
        j = A.index.intersection(B.index)
        w = stats.wilcoxon(A[j], B[j]) if len(j) >= 3 else None
        rows.append(dict(length_from=lo, length_to=hi, n_participants=len(j), next_peak_signal=float(A[j].median()),
                         next_peak_no_signal=float(B[j].median()), n_weaker_with_signal=int((A[j] < B[j]).sum()),
                         p=float(w.pvalue) if w else np.nan, length_signal=float(a.length.median()[j].median()),
                         length_no_signal=float(b.length.median()[j].median())))
    pd.DataFrame(rows).to_csv(T / "SR_long_intervals.csv", index=False)
    # 2. detector sensitivity of A1 (frozen profile, cycles at 10% prominence)
    cyc_low = chew_cycles.extract_cycles(res, prom_frac=PROM_LOW)
    rows = []
    for name, cyc in (("default (20%)", cycles), (f"low ({int(PROM_LOW * 100)}%)", cyc_low)):
        prof = sr.cycle_profile(_groups(ctx, cyc), np.random.default_rng(sr.SEED))
        K = sr.K
        s0 = np.array([p["iv_marks"][K] for p in prof]); o0 = np.array([p["iv_index"][K] for p in prof])
        s1 = np.array([p["pk_marks"][K + 1] for p in prof]); o1 = np.array([p["pk_index"][K + 1] for p in prof])
        rows.append(dict(detector=name, n_cycles=int(len(cyc)), n_participants=len(prof), interval0_signal=float(np.median(s0)),
                         interval0_other=float(np.median(o0)), n_longer=int((s0 > o0).sum()),
                         p_interval0=float(stats.wilcoxon(s0, o0).pvalue), next_peak_signal=float(np.median(s1)),
                         next_peak_other=float(np.median(o1)), n_weaker=int((s1 < o1).sum())))
    pd.DataFrame(rows).to_csv(T / "SR_detector_sensitivity.csv", index=False)
    print("      checks: next peak after long intervals with/without a signal and detector sensitivity written")


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    run(str(base / "dati_raw"), str(base / "phases"), str(base / "analysis" / "outputs"))
