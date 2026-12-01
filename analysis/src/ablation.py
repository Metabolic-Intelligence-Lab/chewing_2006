"""Stage-wise ablation of the phase-end submental event (PSE) detector and
simpler baseline detectors, all scored against the operator's manual marks on
the same recordings (analysis cohort), with a circular-shift chance level.

Detectors (all start from the same baseline-adjusted submental envelope):
  cand        every envelope candidate: peaks of the 151-sample median envelope
              (height >= 8, prominence >= 5, spacing >= 0.8 s) after the 5-s
              start delay — i.e. "a submental burst happened"
  +excl       candidates outside the exclusion zones (first 3 s of each chewing
              phase and the pre-analysis region)
  +window     ... and inside a phase-end window (-1 s .. +8 s around the end of a
              chewing phase)
  PSE         ... and passing the duration (0.15-5 s), amplitude (>= 10 a.u.),
              smoothness and masseter-context criteria = the published detector
Baselines (no phase-end window):
  amp25/amp50 amplitude-only detector: runs of the submental envelope above
              25% / 50% of its 95th percentile (after the start delay), >= 0.15 s,
              gaps < 0.5 s merged — the single-channel threshold family
  mastquiet   +excl candidates whose local masseter is below 1.5 x the chewing
              threshold — the detector's masseter-context rule without the window
  dominance   +excl candidates whose mean submental amplitude exceeds 1.3 x the
              mean masseter amplitude over the event — a dual-channel ratio rule

Scoring (pooled over recordings with marks): precision = fraction of detected
events with a mark within +-tol (greedy one-to-one matching); recall = fraction
of marks matched; chance = circular shift of each recording's marks (N_NULL
draws, same shifts for all detectors); enrichment = observed / null mean;
p = (#null >= observed + 1) / (N_NULL + 1). The marks are operator button
presses (not a gold standard), so these are concordance figures, not accuracy.
"""
from __future__ import annotations

import os
import pathlib

import numpy as np
import pandas as pd
from scipy.ndimage import median_filter

import official
import internal_validation as iv

FS = official.SAMPLING_RATE
TOLS = (3.0, 10.0)
N_NULL = 1000
SEED = 20260829
AMP_FRACS = (0.25, 0.50)
AMP_MIN_DUR_S = 0.15
AMP_MERGE_GAP_S = 0.5
DOM_RATIO = 1.3
MAST_RELAX = 1.50

ORDER = [("boutend", "bout end, masseter channel only"),
         ("cand", "all submental candidates"),
         ("excl", "+ exclusion zones"),
         ("window", "+ phase-end window"),
         ("pse", "+ duration/amplitude/smoothness/masseter criteria (PSE detector)"),
         ("amp25", "amplitude-only (25% of p95)"),
         ("amp50", "amplitude-only (50% of p95)"),
         ("mastquiet", "masseter-quiet rule, no window"),
         ("dominance", "submental > 1.3 x masseter, no window")]


def _runs(mask):
    """(start, end) index pairs of True runs (end exclusive)."""
    m = np.concatenate([[0], mask.astype(int), [0]])
    d = np.diff(m)
    return list(zip(np.where(d == 1)[0], np.where(d == -1)[0]))


def amplitude_detector(deg, deg_start, frac, fs=FS):
    env = median_filter(np.asarray(deg, float), size=151)
    ref = float(np.percentile(env[deg_start:], 95)) if len(env) > deg_start else 0.0
    if ref <= 0:
        return np.array([], float)
    mask = env >= frac * ref
    mask[:deg_start] = False
    runs = _runs(mask)
    merged = []
    for s, e in runs:
        if merged and (s - merged[-1][1]) < AMP_MERGE_GAP_S * fs:
            merged[-1] = (merged[-1][0], e)
        else:
            merged.append((s, e))
    return np.array([s / fs for s, e in merged if (e - s) >= AMP_MIN_DUR_S * fs], float)


def detectors_for_recording(c):
    """Onset times (s) of every detector on one recording context (from
    internal_validation._load_context)."""
    deg, mast = c["deg"], c["mast"]
    fs = float(c.get("fs", FS))          # effective sampling rate of the recording
    cand, _sm = iv.enumerate_candidates(deg, mast, c["phases"])
    out = {}
    # masseter-only reference: one event at the end of every masticatory bout
    # (no submental information at all)
    out["boutend"] = np.array([e / fs for _s, e in c["phases"]], float)
    if len(cand):
        t = cand.left.to_numpy(float) / fs
        ok_excl = ~cand.in_excluded.to_numpy(bool)
        ok_win = cand.in_allowed.to_numpy(bool)
        acc = cand.accepted.to_numpy(bool)
        out["cand"] = t
        out["excl"] = t[ok_excl]
        out["window"] = t[ok_excl & ok_win]
        out["pse"] = t[acc]
        thr = float(cand.mast_threshold.iloc[0])
        out["mastquiet"] = t[ok_excl & (cand.local_mast.to_numpy(float) < MAST_RELAX * thr)]
        dom = np.array([deg[l:r].mean() > DOM_RATIO * max(mast[l:r].mean(), 1e-9)
                        for l, r in cand[["left", "right"]].itertuples(index=False)], bool)
        out["dominance"] = t[ok_excl & dom]
    else:
        for k in ("cand", "excl", "window", "pse", "mastquiet", "dominance"):
            out[k] = np.array([], float)
    # fidelity check: the PSE stage must equal the official events
    off = np.array([s / fs for s, _e in c["events"]], float)
    assert len(off) == len(out["pse"]) and np.allclose(np.sort(off), np.sort(out["pse"])), \
        f"PSE ablation stage drifted from official events on {c['rid']}"
    for frac in AMP_FRACS:
        out[f"amp{int(frac*100)}"] = amplitude_detector(deg, int(c["deg_start"]), frac, fs=fs)
    return out


def score_sets(cs, dets, order, n_null=N_NULL, tols=TOLS, seed=SEED, spans=None):
    """Score arbitrary event sets against the marks of the contexts `cs`.

    cs:    recording contexts with marks (iv._load_context, has_ann)
    dets:  one dict per context, name -> array of onset times (s)
    order: [(name, label), ...] rows to report
    spans: optional, one (lo, hi) per context: the circular shift is then
           restricted to that span (marks outside it stay fixed), e.g. the
           eating period, to avoid placing pseudo-marks in dead time.
    Chance level: circular shift of each recording's marks, the same shifts for
    every event set (paired comparison)."""
    rng = np.random.default_rng(seed)
    names = [k for k, _ in order]
    n_marks = sum(len(c["annots"]) for c in cs)
    minutes = sum(c["T_s"] for c in cs) / 60.0
    n_ev = {k: sum(len(d[k]) for d in dets) for k in names}
    spans = spans or [None] * len(cs)

    def pooled(ann_list, key, tol):
        return sum(iv._match_float(a, d[key], tol)[0] for a, d in zip(ann_list, dets))

    def shift_one(c, sp):
        a = np.asarray(c["annots"], float)
        if sp is None:
            return (a + rng.uniform(0, c["T_s"])) % c["T_s"]
        lo, hi = sp
        L = max(hi - lo, 1e-9)
        sh = a.copy(); inside = (a >= lo) & (a <= hi)
        sh[inside] = lo + ((a[inside] - lo + rng.uniform(0, L)) % L)
        return sh

    obs = {(k, tol): pooled([c["annots"] for c in cs], k, tol) for k in names for tol in tols}
    null = {(k, tol): [] for k in names for tol in tols}
    for _ in range(n_null):
        shifted = [shift_one(c, sp) for c, sp in zip(cs, spans)]
        for k in names:
            for tol in tols:
                null[(k, tol)].append(pooled(shifted, k, tol))
    rows = []
    for k, label in order:
        for tol in tols:
            nv = np.asarray(null[(k, tol)], float)
            prec = obs[(k, tol)] / n_ev[k] if n_ev[k] else np.nan
            null_prec = nv / n_ev[k] if n_ev[k] else nv * np.nan
            rows.append(dict(
                detector=k, label=label, n_events=int(n_ev[k]),
                events_per_min=n_ev[k] / minutes if minutes else np.nan,
                tol_s=tol, matched=int(obs[(k, tol)]),
                precision=prec, recall=obs[(k, tol)] / n_marks if n_marks else np.nan,
                null_precision_mean=float(np.nanmean(null_prec)) if n_ev[k] else np.nan,
                null_precision_hi95=float(np.nanpercentile(null_prec, 97.5)) if n_ev[k] else np.nan,
                null_recall_mean=float(nv.mean() / n_marks) if n_marks else np.nan,
                enrichment=(prec / np.nanmean(null_prec)) if (n_ev[k] and np.nanmean(null_prec) > 0) else np.nan,
                p_value=(int(np.sum(nv >= obs[(k, tol)])) + 1) / (len(nv) + 1),
                n_recordings=len(cs), n_marks=int(n_marks), minutes=minutes, n_null=int(len(nv))))
    return pd.DataFrame(rows)


def score(ctx, n_null=N_NULL, tols=TOLS, seed=SEED):
    cs = [c for c in ctx if c["has_ann"]]
    dets = [detectors_for_recording(c) for c in cs]
    return score_sets(cs, dets, ORDER, n_null=n_null, tols=tols, seed=seed)


def _figure(df, path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    d = df[df.tol_s == 3.0].set_index("detector").loc[[k for k, _ in ORDER]]
    labels = [f"{k}\n({int(r.n_events)} ev.)" for k, r in d.iterrows()]
    y = np.arange(len(d))[::-1]
    fig, ax = plt.subplots(1, 2, figsize=(11, 4.6), sharey=True)
    ax[0].barh(y, 100 * d.precision, color="steelblue", label="observed")
    ax[0].scatter(100 * d.null_precision_mean, y, color="crimson", zorder=3, s=22,
                  label="chance (shift null)")
    ax[0].set_yticks(y); ax[0].set_yticklabels(labels, fontsize=8)
    ax[0].set_xlabel("% detected events within ±3 s of a manual mark")
    ax[0].set_title("(a) Precision proxy vs chance", fontsize=10); ax[0].legend(fontsize=8, loc="lower right")
    ax[1].barh(y, 100 * d.recall, color="darkorange")
    ax[1].set_xlabel("% manual marks recovered (±3 s)")
    ax[1].set_title("(b) Recall of marks", fontsize=10)
    for a in ax:
        a.tick_params(labelsize=8)
    fig.tight_layout(); fig.savefig(path, dpi=300); plt.close(fig)


def run(raw_dir, phases_dir, out_dir, official_res=None, n_null=N_NULL):
    T = pathlib.Path(out_dir) / "tables"; T.mkdir(parents=True, exist_ok=True)
    F = pathlib.Path(out_dir) / "figures"; F.mkdir(parents=True, exist_ok=True)
    ctx = iv._load_context(raw_dir, phases_dir, official_res)
    df = score(ctx, n_null=n_null)
    df.to_csv(T / "ABL_detectors.csv", index=False)
    _figure(df, F / "fig_ablation.png")
    d3 = df[df.tol_s == 3.0].set_index("detector")
    print("      ablation (±3 s): " + "; ".join(
        f"{k}: prec {d3.loc[k, 'precision']:.2f} (chance {d3.loc[k, 'null_precision_mean']:.2f}), "
        f"recall {d3.loc[k, 'recall']:.2f}, {int(d3.loc[k, 'n_events'])} ev" for k, _ in ORDER))
    return df


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    run(str(base / "dati_raw"), str(base / "phases"), str(out))
