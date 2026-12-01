"""Independent replication cohort (no operator marks).

Recordings made with the same two-channel device (masseter + submental) in a
separate study (patients and controls; 1-2 short consecutive trials per
participant, no swallow marks). Internal check only: not part of the manuscript.
Everything that does not need the marks is recomputed here with the same
code as the main analysis:
  (a) peak-based chewing cycles vs the legacy run count (merging factor,
      cycle rate vs spectral peak);
  (b) in-bout co-activation of the two channels (phase, coherence, lag,
      cycle-wise amplitude coupling, amplitude ratio);
  (c) bout structure and PSE rate;
  (d) within-episode dynamics of the chewing cycle (mixed models);
  (e) split-half reliability of the sequence metrics between the two
      consecutive trials of the same participant (ICC(1), Spearman).
Subjects are identified by folder; numeric folders are patients, C* folders
controls. Results are reported for all recordings and for the controls alone.

Outputs (tables/): REP_recordings.csv, REP_subjects.csv, REP_summary.csv,
  REP_within_sequence.csv, REP_reliability.csv; figures/fig_replication.png
"""
from __future__ import annotations

import glob
import os
import pathlib
import re
import warnings

import numpy as np
import pandas as pd
from scipy.stats import spearmanr

import official
import chew_cycles
import crosstalk
from cycles import within_sequence

FS = official.SAMPLING_RATE


def _fs_eff(path):
    df = pd.read_csv(path)
    ts = pd.to_datetime(df["Data"].astype(str) + " " + df["Orario"].astype(str), errors="coerce").dropna()
    if len(ts) < 2:
        return FS
    span = (ts.iloc[-1] - ts.iloc[0]).total_seconds()
    fs = (len(ts) - 1) / span if span > 0 else FS
    return fs if 50 < fs < 200 else FS


def list_files(raw_dir):
    """[(subject, group, trial, path)] ; numeric subject folders = patients, C* = controls."""
    out = []
    for d in sorted(glob.glob(os.path.join(raw_dir, "*"))):
        if not os.path.isdir(d):
            continue
        sid = os.path.basename(d)
        group = "control" if sid.upper().startswith("C") else "patient"
        for k, f in enumerate(sorted(glob.glob(os.path.join(d, "*.txt"))), start=1):
            m = re.search(r"-(\d+)\.txt$", f)
            out.append((sid, group, int(m.group(1)) if m else k, f))
    return out


def analyse(raw_dir):
    """official results keyed by an integer recording id + a key table."""
    res, keys = {}, []
    for i, (sid, group, trial, path) in enumerate(list_files(raw_dir), start=1):
        r = official.analyze_file(path, i)
        if r is None:
            continue
        summ, ex = r
        if len(ex["mast"]) < 10 * FS:
            continue
        ex["fs_eff"] = _fs_eff(path)
        res[i] = (summ, ex)
        keys.append(dict(rid=i, subject=sid, group=group, trial=trial, file=os.path.basename(path)))
    return res, pd.DataFrame(keys)


def recording_table(res, keys, cycles):
    per = chew_cycles.per_recording(cycles, res).set_index("ID")
    comp, _ = chew_cycles.legacy_comparison(res, cycles)
    comp = comp.set_index("ID")
    rows = []
    for rid, (summ, ex) in res.items():
        x = crosstalk.per_recording(ex["mast"], ex["deg"], ex["phases"], cycles[cycles.ID == rid], FS)
        p = per.loc[rid]; c = comp.loc[rid]
        dur = len(ex["mast"]) / ex["fs_eff"]
        ends = [e for _s, e in ex["phases"]]
        ev = np.array([s for s, _e in ex["events"]], float)
        with_pse = sum(bool(np.any((ev >= e - 1.0 * FS) & (ev <= e + 8.0 * FS))) for e in ends)
        rows.append(dict(rid=rid, duration_s=dur, bout_n=len(ex["phases"]), bouts_per_min=len(ex["phases"]) / dur * 60,
                         bout_dur_s=p.bout_dur_s, cycles_per_bout=p.cycles_per_bout, cyc_n=p.cyc_n,
                         chew_freq_hz=p.chew_freq_hz, cycle_peak_med=p.cycle_peak_med, cycle_dur_med=p.cycle_dur_med,
                         cycle_rise_med=p.cycle_rise_med, chew_work_rate=summ["work rate"], chew_active_s=summ["chewing time_s"],
                         legacy_chews=c.legacy_chews, legacy_per_s=c.legacy_per_s, cycles_per_s=c.cycles_per_s,
                         ratio_cycles_legacy=c.ratio_cycles_legacy, floor_p10=c.floor_p10, welch_peak_hz=c.welch_peak_hz,
                         cycle_rate_hz=c.cycle_rate_hz,
                         n_pse=len(ex["events"]), pse_per_min=len(ex["events"]) / dur * 60,
                         frac_bout_ends_with_pse=(with_pse / len(ends)) if ends else np.nan,
                         **{k: v for k, v in x.items() if k != "n_bouts_used"}))
    df = pd.DataFrame(rows)
    return keys.merge(df, on="rid")


def _q(s, nd=2):
    s = pd.to_numeric(s, errors="coerce").dropna()
    return f"{s.median():.{nd}f} [{s.quantile(.25):.{nd}f}-{s.quantile(.75):.{nd}f}]" if len(s) else "-"


def summarise(rec, subj):
    rows = []
    for label, d, ds in (("all", rec, subj), ("controls", rec[rec.group == "control"], subj[subj.group == "control"]),
                         ("patients", rec[rec.group == "patient"], subj[subj.group == "patient"])):
        e = d.dropna(subset=["welch_peak_hz", "cycle_rate_hz"])
        f = d.dropna(subset=["ratio_cycles_legacy", "floor_p10"])
        x = d.dropna(subset=["phase_deg"])
        rows.append(dict(
            subset=label, n_recordings=len(d), n_subjects=d.subject.nunique(),
            duration_s=_q(d.duration_s, 0), bouts_per_recording=_q(d.bout_n, 0), bout_dur_s=_q(d.bout_dur_s, 0),
            cycles_per_bout=_q(d.cycles_per_bout, 0), chew_freq_hz=_q(d.chew_freq_hz, 2),
            cycle_rate_median=float(e.cycle_rate_hz.median()), welch_peak_median=float(e.welch_peak_hz.median()),
            rho_cycle_rate_vs_welch=float(spearmanr(e.cycle_rate_hz, e.welch_peak_hz).correlation) if len(e) > 5 else np.nan,
            legacy_per_s_median=float(d.legacy_per_s.median()), cycles_per_s_median=float(d.cycles_per_s.median()),
            ratio_median=float(f.ratio_cycles_legacy.median()), ratio_q1=float(f.ratio_cycles_legacy.quantile(.25)),
            ratio_q3=float(f.ratio_cycles_legacy.quantile(.75)), frac_floor_ge_1=float((f.floor_p10 >= 1).mean()),
            rho_legacy_vs_cycles=float(spearmanr(d.legacy_per_s, d.cycles_per_s, nan_policy="omit").correlation),
            pse_per_min=_q(d.pse_per_min, 1), frac_recordings_with_pse=float((d.n_pse > 0).mean()),
            frac_bout_ends_with_pse=float(d.frac_bout_ends_with_pse.median()) if d.frac_bout_ends_with_pse.notna().any() else np.nan,
            coherence_median=float(x.coherence_at_peak.median()), phase_deg_median=float(x.phase_deg.median()),
            phase_deg_q1=float(x.phase_deg.quantile(.25)), phase_deg_q3=float(x.phase_deg.quantile(.75)),
            lag_ms_median=float(x.lag_ms.median()), frac_abs_lag_le50=float((x.lag_ms.abs() <= 50).mean()),
            amp_ratio_median=float(x.amp_ratio_p95.median()), r_cycle_median=float(x.r_cycle_amp.median()),
            r_cycle_q1=float(x.r_cycle_amp.quantile(.25)), r_cycle_q3=float(x.r_cycle_amp.quantile(.75)),
            frac_r_gt08=float((x.r_cycle_amp > 0.8).mean()),
            subjects_with_two_trials=int((ds.n_trials >= 2).sum()) if "n_trials" in ds else 0,
        ))
    return pd.DataFrame(rows)


def subject_table(rec):
    agg = rec.groupby(["subject", "group"]).agg(n_trials=("rid", "size"), duration_s=("duration_s", "sum"),
                                                 chew_freq_hz=("chew_freq_hz", "median"), cycles_per_bout=("cycles_per_bout", "median"),
                                                 bout_dur_s=("bout_dur_s", "median"), chew_work_rate=("chew_work_rate", "median"),
                                                 cycle_peak_med=("cycle_peak_med", "median"), pse_per_min=("pse_per_min", "mean"),
                                                 coherence_at_peak=("coherence_at_peak", "median"), lag_ms=("lag_ms", "median"),
                                                 r_cycle_amp=("r_cycle_amp", "median"), amp_ratio_p95=("amp_ratio_p95", "median"),
                                                 ratio_cycles_legacy=("ratio_cycles_legacy", "median")).reset_index()
    return agg


def _icc1(a, b):
    """One-way random-effects ICC(1) for two measurements per subject."""
    x = np.column_stack([a, b]).astype(float); n, k = x.shape
    gm = x.mean(); msb = k * np.sum((x.mean(axis=1) - gm) ** 2) / (n - 1)
    msw = np.sum((x - x.mean(axis=1, keepdims=True)) ** 2) / (n * (k - 1))
    return float((msb - msw) / (msb + (k - 1) * msw)) if (msb + (k - 1) * msw) > 0 else np.nan


def reliability(rec):
    rows = []
    two = rec[rec.trial.isin([1, 2])].pivot_table(index="subject", columns="trial", values=["chew_freq_hz", "cycles_per_bout", "bout_dur_s", "chew_work_rate", "cycle_peak_med", "pse_per_min", "coherence_at_peak", "r_cycle_amp", "amp_ratio_p95", "lag_ms"])
    for m in ["chew_freq_hz", "cycles_per_bout", "bout_dur_s", "chew_work_rate", "cycle_peak_med", "pse_per_min", "coherence_at_peak", "r_cycle_amp", "amp_ratio_p95", "lag_ms"]:
        if (m, 1) not in two.columns or (m, 2) not in two.columns:
            continue
        d = two[[(m, 1), (m, 2)]].dropna()
        if len(d) < 8:
            continue
        a, b = d[(m, 1)].to_numpy(float), d[(m, 2)].to_numpy(float)
        rows.append(dict(metric=m, n_subjects=len(d), icc1=_icc1(a, b), spearman=float(spearmanr(a, b).correlation),
                         median_trial1=float(np.median(a)), median_trial2=float(np.median(b)),
                         median_abs_diff=float(np.median(np.abs(a - b)))))
    return pd.DataFrame(rows)


def _figure(rec, summ, out):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(2, 2, figsize=(11, 8))
    a = ax[0, 0]
    a.scatter(rec.legacy_per_s, rec.cycles_per_s, s=18, c=np.where(rec.group == "control", "seagreen", "0.4"), alpha=.75)
    lim = [0, max(rec.cycles_per_s.max(), rec.legacy_per_s.max()) * 1.05]; a.plot(lim, lim, "k--", lw=.8)
    a.set_xlabel("legacy chews per s of chewing"); a.set_ylabel("peak cycles per s of chewing")
    a.set_title("(a) Legacy run count vs peak cycles", loc="left", fontsize=10, fontweight="bold")
    a = ax[0, 1]
    e = rec.dropna(subset=["welch_peak_hz", "cycle_rate_hz"])
    a.scatter(e.welch_peak_hz, e.cycle_rate_hz, s=18, color="purple", alpha=.75); lim = [0.5, 2.5]; a.plot(lim, lim, "k--", lw=.8)
    a.set_xlim(lim); a.set_ylim(lim); a.set_xlabel("spectral peak (Hz)"); a.set_ylabel("1 / median inter-cycle interval (Hz)")
    a.set_title("(b) Chewing frequency: spectral vs cycle count", loc="left", fontsize=10, fontweight="bold")
    a = ax[1, 0]
    a.hist(rec.lag_ms.dropna(), bins=np.arange(-400, 401, 20), color="darkorange", alpha=.9); a.axvline(0, color="k", lw=1)
    a.set_xlabel("lag inside bouts (ms; >0 submental after masseter)"); a.set_ylabel("recordings")
    a.set_title("(c) Submental-masseter lag", loc="left", fontsize=10, fontweight="bold")
    a = ax[1, 1]
    a.hist(rec.r_cycle_amp.dropna(), bins=np.arange(-0.3, 1.01, 0.1), color="purple", alpha=.85)
    a.set_xlabel("cycle-wise amplitude coupling (Spearman r within recording)"); a.set_ylabel("recordings")
    a.set_title("(d) Amplitude coupling cycle by cycle", loc="left", fontsize=10, fontweight="bold")
    for x_ in ax.ravel():
        x_.tick_params(labelsize=8)
    fig.suptitle("Independent replication cohort (same device, no swallow marks); green = controls", fontsize=10)
    fig.tight_layout(); fig.savefig(out, dpi=300); plt.close(fig)


def run(raw_dir, out_dir):
    T = pathlib.Path(out_dir) / "tables"; T.mkdir(parents=True, exist_ok=True)
    F = pathlib.Path(out_dir) / "figures"; F.mkdir(parents=True, exist_ok=True)
    if not os.path.isdir(raw_dir):
        print(f"      replication cohort not found at {raw_dir}; skipped")
        return None
    res, keys = analyse(raw_dir)
    cycles = chew_cycles.extract_cycles(res)
    rec = recording_table(res, keys, cycles)
    rec.to_csv(T / "REP_recordings.csv", index=False)
    subj = subject_table(rec); subj.to_csv(T / "REP_subjects.csv", index=False)
    summ = summarise(rec, subj); summ.to_csv(T / "REP_summary.csv", index=False)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        ws = within_sequence(cycles, list(res.keys()))
    ws.to_csv(T / "REP_within_sequence.csv", index=False)
    rel = reliability(rec); rel.to_csv(T / "REP_reliability.csv", index=False)
    _figure(rec, summ, F / "fig_replication.png")
    s = summ.iloc[0]
    print(f"      replication: {s.n_recordings} recordings / {s.n_subjects} subjects; cycle rate {s.cycle_rate_median:.2f} Hz vs "
          f"Welch {s.welch_peak_median:.2f} (rho {s.rho_cycle_rate_vs_welch:.2f}); merging {s.ratio_median:.2f}; coherence "
          f"{s.coherence_median:.2f}, phase {s.phase_deg_median:.0f} deg, lag {s.lag_ms_median:.0f} ms, cycle-wise r {s.r_cycle_median:.2f}, "
          f"ratio {s.amp_ratio_median:.2f}; PSE {s.pse_per_min}/min")
    return dict(recordings=rec, subjects=subj, summary=summ, within=ws, reliability=rel)


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    r = run(os.environ.get("CHEWING_REPLICATION_RAW", str(base / "replication_raw")), str(out))
    pd.set_option("display.width", 250, "display.max_columns", 50)
    if r:
        print(r["summary"].T.to_string())
        print(r["within"].round(4).to_string(index=False))
        print(r["reliability"].round(3).to_string(index=False))
