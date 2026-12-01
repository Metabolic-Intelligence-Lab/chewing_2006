"""Chewing-cycle detection on the masseter envelope (peak-based).

The laboratory's legacy "number of chews" counts contiguous runs of the
baseline-clipped masseter envelope above 1 a.u. inside each masticatory bout
(official.segment_active_parts). When the envelope does not return below 1 a.u.
between successive chews, consecutive chews merge into one run: on this cohort
that happens in most recordings, so the legacy count underestimates the number
of chewing cycles by a factor of about 3 and the legacy "cycle time" (about 2 s)
exceeds the physiological chewing cycle (0.6-0.8 s). Here chewing cycles are
counted as peaks of the lightly smoothed masseter envelope inside each bout, and
the legacy count is kept only for comparison.

Per cycle: peak time, onset/offset (10% points between the neighbouring valleys
and the peak), duration, peak amplitude, area, rise and decay time, inter-cycle
interval (peak to peak, within the bout), instantaneous rate, order within the
bout and within the meal.

Outputs (tables/):
  CYC_legacy_vs_peaks.csv       per recording: legacy chews, peak cycles, floor, ratio
  CYC_legacy_summary.csv        cohort summary of the comparison
  CYC_detector_sensitivity.csv  cycle count and rank stability vs prominence/distance
  figures/fig_cycle_detector.png
"""
from __future__ import annotations

import os

import numpy as np
import pandas as pd
from scipy.signal import find_peaks, medfilt, welch
from scipy.stats import spearmanr

import official

FS = official.SAMPLING_RATE
SMOOTH_N = 11          # 0.11 s median filter before peak picking
PROM_FRAC = 0.20       # prominence >= 20% of the bout's 95th percentile
MIN_DIST_S = 0.35      # minimum peak spacing (2.9 Hz upper bound)
EDGE_FRAC = 0.10       # onset/offset at 10% of the valley-to-peak excursion
WELCH_BAND = (0.5, 3.0)


def _onset_offset(sm, lv, pk, rv):
    """10% rise/decay points between the valleys and the peak."""
    thr_l = sm[lv] + EDGE_FRAC * (sm[pk] - sm[lv])
    on = pk
    while on > lv and sm[on - 1] > thr_l:
        on -= 1
    thr_r = sm[rv] + EDGE_FRAC * (sm[pk] - sm[rv])
    off = pk
    while off < rv and sm[off + 1] > thr_r:
        off += 1
    return on, off


def detect_cycles_in_bout(seg, fs=FS, prom_frac=PROM_FRAC, min_dist_s=MIN_DIST_S):
    """Peaks (indices into seg) and their valleys/onsets/offsets for one bout."""
    seg = np.asarray(seg, float)
    sm = medfilt(seg, SMOOTH_N) if len(seg) >= SMOOTH_N else seg.copy()
    ref = float(np.percentile(sm, 95)) if len(sm) else 0.0
    if ref <= 0:
        return [], sm
    pk, _ = find_peaks(sm, prominence=prom_frac * ref, distance=max(1, int(min_dist_s * fs)))
    out = []
    for i, p in enumerate(pk):
        a = pk[i - 1] if i > 0 else 0
        b = pk[i + 1] if i + 1 < len(pk) else len(sm) - 1
        lv = a + int(np.argmin(sm[a:p + 1])) if p > a else p
        rv = p + int(np.argmin(sm[p:b + 1])) if b > p else p
        on, off = _onset_offset(sm, lv, p, rv)
        out.append((int(p), int(lv), int(rv), int(on), int(off)))
    return out, sm


def extract_cycles(official_res, fs=FS, prom_frac=PROM_FRAC, min_dist_s=MIN_DIST_S) -> pd.DataFrame:
    """Cycle table over all recordings in official_res."""
    rows = []
    for rid, (_summary, ex) in official_res.items():
        mast = np.asarray(ex["mast"], float)
        g_order = 0
        for ph_i, (ps, pe) in enumerate(ex["phases"]):
            seg = mast[ps:pe]
            cyc, sm = detect_cycles_in_bout(seg, fs, prom_frac, min_dist_s)
            prev_pk = None
            for c_i, (p, lv, rv, on, off) in enumerate(cyc):
                ici = (p - prev_pk) / fs if prev_pk is not None else np.nan
                raw = seg[on:off + 1]
                rows.append(dict(
                    ID=int(rid), phase_idx=ph_i, cycle_in_phase=c_i, global_order=g_order,
                    t_peak_s=(ps + p) / fs, t_start_s=(ps + on) / fs, t_end_s=(ps + off) / fs,
                    duration_s=(off - on) / fs, peak=float(sm[p]), mean_amp=float(raw.mean()),
                    area=float(np.trapezoid(raw) / fs),
                    rise_time_s=(p - on) / fs, decay_time_s=(off - p) / fs,
                    inter_cycle_interval_s=ici,
                    inst_rate_hz=(1.0 / ici) if (ici == ici and ici > 0) else np.nan,
                ))
                prev_pk = p; g_order += 1
    df = pd.DataFrame(rows)
    if not len(df):
        return df
    df["phase_n"] = df.groupby(["ID", "phase_idx"])["cycle_in_phase"].transform("max") + 1
    df["pos_in_phase"] = df["cycle_in_phase"] / df["phase_n"].clip(lower=1)
    df["meal_n"] = df.groupby("ID")["global_order"].transform("max") + 1
    df["pos_in_meal"] = df["global_order"] / df["meal_n"].clip(lower=1)
    return df


def per_recording(cycles: pd.DataFrame, official_res, fs=FS) -> pd.DataFrame:
    """Sequence descriptors per recording from the cycle table and the bouts."""
    rows = []
    for rid, (_summary, ex) in official_res.items():
        c = cycles[cycles.ID == rid] if len(cycles) else cycles
        ph = ex["phases"]
        bout_dur = np.array([(e - s) / fs for s, e in ph], float)
        ici = c["inter_cycle_interval_s"].dropna()
        ici = ici[(ici > 0) & (ici < 3)]
        per_bout = c.groupby("phase_idx").size() if len(c) else pd.Series(dtype=float)
        rows.append(dict(
            ID=int(rid), cyc_n=int(len(c)), bout_n=len(ph),
            bout_dur_s=float(np.median(bout_dur)) if len(bout_dur) else np.nan,
            first_bout_s=float(bout_dur[0]) if len(bout_dur) else np.nan,
            cycles_per_bout=float(per_bout.median()) if len(per_bout) else np.nan,
            cycles_first_bout=int(per_bout.iloc[0]) if len(per_bout) else 0,
            chew_freq_hz=float(1.0 / ici.median()) if len(ici) else np.nan,
            ici_cv=float(ici.std() / ici.mean()) if len(ici) > 2 else np.nan,
            cycle_peak_med=float(c["peak"].median()) if len(c) else np.nan,
            cycle_dur_med=float(c["duration_s"].median()) if len(c) else np.nan,
            cycle_rise_med=float(c["rise_time_s"].median()) if len(c) else np.nan,
        ))
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- legacy comparison
def _welch_peak(mast, phases, fs=FS):
    fpk = []
    for s, e in phases:
        seg = np.asarray(mast[s:e], float)
        if len(seg) < 5 * fs:
            continue
        f, P = welch(seg - seg.mean(), fs=fs, nperseg=min(1024, len(seg)))
        band = (f >= WELCH_BAND[0]) & (f <= WELCH_BAND[1])
        fpk.append(float(f[band][np.argmax(P[band])]))
    return float(np.median(fpk)) if fpk else np.nan


def legacy_comparison(official_res, cycles: pd.DataFrame, fs=FS):
    rows = []
    for rid, (summary, ex) in official_res.items():
        mast = np.asarray(ex["mast"], float)
        c = cycles[cycles.ID == rid] if len(cycles) else cycles
        ct = float(summary["chewing time_s"])
        floors = [np.percentile(mast[s:e], 10) for s, e in ex["phases"] if e > s]
        ici = c["inter_cycle_interval_s"].dropna()
        ici = ici[(ici > 0) & (ici < 3)]
        rows.append(dict(
            ID=int(rid), legacy_chews=int(summary["number of chews"]), legacy_cycle_time_s=float(summary["Cycle Time"]),
            chewing_time_s=ct, peak_cycles=int(len(c)),
            legacy_per_s=summary["number of chews"] / ct if ct else np.nan,
            cycles_per_s=len(c) / ct if ct else np.nan,
            ratio_cycles_legacy=(len(c) / summary["number of chews"]) if summary["number of chews"] else np.nan,
            floor_p10=float(np.median(floors)) if floors else np.nan,
            welch_peak_hz=_welch_peak(mast, ex["phases"], fs),
            cycle_rate_hz=float(1.0 / ici.median()) if len(ici) else np.nan,
        ))
    df = pd.DataFrame(rows)
    d = df.dropna(subset=["ratio_cycles_legacy", "floor_p10"])
    e = df.dropna(subset=["welch_peak_hz", "cycle_rate_hz"])
    summ = dict(
        n=len(df),
        legacy_per_s_median=df.legacy_per_s.median(), legacy_per_s_q1=df.legacy_per_s.quantile(.25), legacy_per_s_q3=df.legacy_per_s.quantile(.75),
        cycles_per_s_median=df.cycles_per_s.median(), cycles_per_s_q1=df.cycles_per_s.quantile(.25), cycles_per_s_q3=df.cycles_per_s.quantile(.75),
        legacy_cycle_time_median=df.legacy_cycle_time_s.median(),
        ratio_median=d.ratio_cycles_legacy.median(), ratio_q1=d.ratio_cycles_legacy.quantile(.25), ratio_q3=d.ratio_cycles_legacy.quantile(.75),
        frac_ratio_lt_1p3=float((d.ratio_cycles_legacy < 1.3).mean()), frac_ratio_gt_2=float((d.ratio_cycles_legacy > 2).mean()),
        floor_p10_median=d.floor_p10.median(), frac_floor_ge_1=float((d.floor_p10 >= 1).mean()),
        rho_ratio_vs_floor=float(spearmanr(d.ratio_cycles_legacy, d.floor_p10).correlation),
        rho_legacy_vs_cycles_per_s=float(spearmanr(df.legacy_per_s, df.cycles_per_s, nan_policy="omit").correlation),
        rho_legacy_cycle_time_vs_ratio=float(spearmanr(d.legacy_cycle_time_s, d.ratio_cycles_legacy).correlation),
        welch_peak_median=e.welch_peak_hz.median(), welch_peak_q1=e.welch_peak_hz.quantile(.25), welch_peak_q3=e.welch_peak_hz.quantile(.75),
        cycle_rate_median=e.cycle_rate_hz.median(), cycle_rate_q1=e.cycle_rate_hz.quantile(.25), cycle_rate_q3=e.cycle_rate_hz.quantile(.75),
        rho_cycle_rate_vs_welch=float(spearmanr(e.cycle_rate_hz, e.welch_peak_hz).correlation),
        ratio_cycle_rate_to_welch_median=float((e.cycle_rate_hz / e.welch_peak_hz).median()),
        frac_cycle_rate_within_15pct_of_welch=float(((e.cycle_rate_hz / e.welch_peak_hz).sub(1).abs() <= 0.15).mean()),
    )
    return df, pd.DataFrame([summ])


def detector_sensitivity(official_res, default_cycles: pd.DataFrame):
    base = default_cycles.groupby("ID").size()
    rows = [dict(prominence_frac=PROM_FRAC, min_dist_s=MIN_DIST_S, total_cycles=int(len(default_cycles)),
                 rank_corr_vs_default=1.0, is_default=True)]
    for pf in (0.10, 0.20, 0.30):
        for md in (0.30, 0.35, 0.40):
            if (pf, md) == (PROM_FRAC, MIN_DIST_S):
                continue
            c = extract_cycles(official_res, prom_frac=pf, min_dist_s=md)
            n = c.groupby("ID").size().reindex(base.index).fillna(0)
            rows.append(dict(prominence_frac=pf, min_dist_s=md, total_cycles=int(len(c)),
                             rank_corr_vs_default=float(spearmanr(base, n).correlation), is_default=False))
    return pd.DataFrame(rows)


def _figure(official_res, cycles, comp, out, example_id=11):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(2, 2, figsize=(12, 8))
    rid = example_id if example_id in official_res else next(iter(official_res))
    _s, ex = official_res[rid]
    mast = np.asarray(ex["mast"], float); fs = ex["fs"]
    ps, pe = ex["phases"][min(1, len(ex["phases"]) - 1)]
    t0 = ps + int(3 * fs); t1 = min(t0 + int(8 * fs), pe)
    t = np.arange(t0, t1) / fs
    ax[0, 0].plot(t, mast[t0:t1], color="steelblue", lw=.8, label="masseter envelope")
    c = cycles[(cycles.ID == rid) & (cycles.t_peak_s >= t0 / fs) & (cycles.t_peak_s <= t1 / fs)]
    ax[0, 0].scatter(c.t_peak_s, c.peak, color="crimson", s=25, zorder=3, label="cycle peak")
    for _, r in c.iterrows():
        ax[0, 0].axvspan(r.t_start_s, r.t_end_s, color="crimson", alpha=.08, lw=0)
    ax[0, 0].axhline(1, color="0.4", ls=":", lw=.8, label="legacy run threshold (1 a.u.)")
    ax[0, 0].set_xlabel("time (s)"); ax[0, 0].set_ylabel("a.u."); ax[0, 0].legend(fontsize=8, frameon=False)
    ax[0, 0].set_title(f"(a) Cycle detection inside a bout (ID {rid})", loc="left", fontsize=10, fontweight="bold")
    ax[0, 1].scatter(comp.legacy_per_s, comp.cycles_per_s, s=22, color="0.3", alpha=.7)
    lim = [0, max(comp.cycles_per_s.max(), comp.legacy_per_s.max()) * 1.05]
    ax[0, 1].plot(lim, lim, "k--", lw=.8); ax[0, 1].set_xlim(lim); ax[0, 1].set_ylim(lim)
    ax[0, 1].set_xlabel("legacy chews per s of chewing"); ax[0, 1].set_ylabel("peak cycles per s of chewing")
    ax[0, 1].set_title("(b) Legacy run count vs peak cycles", loc="left", fontsize=10, fontweight="bold")
    ax[1, 0].scatter(comp.floor_p10, comp.ratio_cycles_legacy, s=22, color="0.3", alpha=.7)
    ax[1, 0].axvline(1, color="crimson", ls=":", lw=1, label="legacy run threshold (1 a.u.)")
    ax[1, 0].set_xscale("symlog", linthresh=1); ax[1, 0].set_xlim(0, float(comp.floor_p10.max()) * 1.3); ax[1, 0].legend(fontsize=8, frameon=False)
    ax[1, 0].set_xlabel("masseter 10th percentile inside bouts (a.u.)"); ax[1, 0].set_ylabel("cycles / legacy chews")
    ax[1, 0].set_title("(c) Merging grows with the envelope floor", loc="left", fontsize=10, fontweight="bold")
    e = comp.dropna(subset=["welch_peak_hz", "cycle_rate_hz"])
    ax[1, 1].scatter(e.welch_peak_hz, e.cycle_rate_hz, s=22, color="purple", alpha=.7)
    lim = [0.5, 2.5]; ax[1, 1].plot(lim, lim, "k--", lw=.8); ax[1, 1].set_xlim(lim); ax[1, 1].set_ylim(lim)
    ax[1, 1].set_xlabel("spectral peak of the masseter envelope (Hz)"); ax[1, 1].set_ylabel("1 / median inter-cycle interval (Hz)")
    ax[1, 1].set_title("(d) Chewing frequency: spectral vs cycle count", loc="left", fontsize=10, fontweight="bold")
    for a in ax.ravel():
        a.tick_params(labelsize=8)
    fig.tight_layout(); fig.savefig(out, dpi=300); plt.close(fig)


def device_counts(master_csv, outdir):
    """Real-time counts of the acquisition dashboard (transcribed into the study
    database by the operator) against the peak-based cycles, the legacy run count
    and the marks. A comparison between two algorithms on the same signal, not a
    validation (S3)."""
    from scipy.stats import spearmanr
    m = pd.read_csv(master_csv)
    subj = pd.read_csv(f"{outdir}/tables/PE_subject.csv")[["ID", "n_marks"]]
    d = m.merge(subj, on="ID", how="left")
    c = d.dropna(subset=["device_chews", "chew_n", "chew_n_legacy"])
    c = c[c.device_chews > 0]
    w = d.dropna(subset=["device_swallows", "n_marks"])
    q = lambda s, k: float(s.quantile(k))
    row = dict(n_chews=len(c), device_chews_median=float(c.device_chews.median()), device_chews_q1=q(c.device_chews, .25),
               device_chews_q3=q(c.device_chews, .75), peaks_median=float(c.chew_n.median()), peaks_q1=q(c.chew_n, .25),
               peaks_q3=q(c.chew_n, .75), legacy_median=float(c.chew_n_legacy.median()),
               rho_peaks_device=float(spearmanr(c.chew_n, c.device_chews)[0]), p_peaks_device=float(spearmanr(c.chew_n, c.device_chews)[1]),
               rho_legacy_device=float(spearmanr(c.chew_n_legacy, c.device_chews)[0]),
               p_legacy_device=float(spearmanr(c.chew_n_legacy, c.device_chews)[1]),
               ratio_peaks_device_median=float((c.chew_n / c.device_chews).median()),
               ratio_legacy_device_median=float((c.chew_n_legacy / c.device_chews).median()),
               n_swallows=len(w), device_swallows_median=float(w.device_swallows.median()), device_swallows_q1=q(w.device_swallows, .25),
               device_swallows_q3=q(w.device_swallows, .75), marks_median=float(w.n_marks.median()),
               rho_marks_device=float(spearmanr(w.n_marks, w.device_swallows)[0]),
               p_marks_device=float(spearmanr(w.n_marks, w.device_swallows)[1]),
               ratio_marks_device_median=float((w.n_marks / w.device_swallows).median()))
    pd.DataFrame([row]).to_csv(f"{outdir}/tables/CYC_device_counts.csv", index=False)
    print(f"      dashboard counts (n={row['n_chews']}): chews {row['device_chews_median']:.0f} vs peaks {row['peaks_median']:.0f} "
          f"(rho {row['rho_peaks_device']:.2f}) and legacy {row['legacy_median']:.0f} (rho {row['rho_legacy_device']:.2f}); "
          f"swallows {row['device_swallows_median']:.0f} vs marks {row['marks_median']:.0f} (rho {row['rho_marks_device']:.2f})")
    return row


def run(raw_dir, outdir, official_res=None, ids=None):
    os.makedirs(f"{outdir}/tables", exist_ok=True); os.makedirs(f"{outdir}/figures", exist_ok=True)
    res = official_res or official.analyze_all(raw_dir, ids=ids)
    cycles = extract_cycles(res)
    cycles.to_csv(f"{outdir}/chew_cycles.csv", index=False)
    comp, summ = legacy_comparison(res, cycles)
    comp.to_csv(f"{outdir}/tables/CYC_legacy_vs_peaks.csv", index=False)
    summ.to_csv(f"{outdir}/tables/CYC_legacy_summary.csv", index=False)
    sens = detector_sensitivity(res, cycles)
    sens.to_csv(f"{outdir}/tables/CYC_detector_sensitivity.csv", index=False)
    _figure(res, cycles, comp, f"{outdir}/figures/fig_cycle_detector.png")
    s = summ.iloc[0]
    print(f"      {len(cycles)} cycles in {cycles.ID.nunique()} recordings; legacy {s.legacy_per_s_median:.2f}/s vs "
          f"peaks {s.cycles_per_s_median:.2f}/s; ratio {s.ratio_median:.2f}; floor>=1 in {100*s.frac_floor_ge_1:.0f}%; "
          f"cycle rate {s.cycle_rate_median:.2f} Hz vs Welch {s.welch_peak_median:.2f} Hz (rho {s.rho_cycle_rate_vs_welch:.2f})")
    return cycles, comp, summ, sens


if __name__ == "__main__":
    import pathlib
    base = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    m = pd.read_csv(out / "master_dataset.csv")
    cyc, comp, summ, sens = run(str(base / "dati_raw"), str(out), ids=set(int(i) for i in m.ID))
    pd.set_option("display.width", 200, "display.max_columns", 40)
    print(summ.T.round(3).to_string())
    print(sens.to_string(index=False))
