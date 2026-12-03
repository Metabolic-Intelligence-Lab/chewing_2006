"""In-bout co-activation of the masseter and submental envelopes: common drive
or crosstalk?

Inside the masticatory bouts the submental envelope rises and falls with the
masseter. Antagonist alternation (jaw depressors firing during opening, i.e.
200-300 ms after the masseter closing burst) would give a lag of a fraction of
the chewing cycle; volume-conducted crosstalk from the masseter would give a
zero lag AND a tight, proportional cycle-by-cycle amplitude relation; in-phase
co-contraction of the floor-of-mouth/tongue muscles during the power stroke
would give a zero lag with a looser amplitude relation. Per recording (bouts
>= 5 s):
  - masseter spectral peak in the chewing band (Welch, 2.56-s segments pooled
    over bouts), cross-spectral phase and magnitude-squared coherence at that
    peak (and the implied lag in ms);
  - time-domain lag of the peak cross-correlation of the high-passed envelopes
    (1-s moving average removed; +-400 ms);
  - cycle-wise amplitude coupling: Spearman r between the masseter peak of each
    chewing cycle and the submental value at the same instant (+-100 ms);
  - amplitude ratio submental/masseter (95th percentiles inside bouts).
Outputs (tables/): XT_subject.csv, XT_summary.csv; figures/fig_crosstalk.png
"""
from __future__ import annotations

import os
import pathlib

import numpy as np
import pandas as pd
from scipy.signal import welch, csd
from scipy.stats import spearmanr

import official
import chew_cycles

FS = official.SAMPLING_RATE
NPERSEG = 256            # 2.56 s, 0.39-Hz resolution
BAND = (0.5, 3.0)
MIN_BOUT_S = 5.0
MAXLAG_S = 0.4
HP_S = 1.0
AMP_WIN = 10             # +-100 ms around the cycle peak


def _hp(x, w=int(HP_S * FS)):
    k = np.ones(w) / w
    return x - np.convolve(x, k, mode="same")


def per_recording(mast, deg, phases, cycles_rid, fs=FS):
    Pxx = Pyy = Pxy = None; wsum = 0.0; f = None
    cc_sum = None; cc_w = 0.0
    ratios = []
    for s, e in phases:
        if e - s < MIN_BOUT_S * fs:
            continue
        m = np.asarray(mast[s:e], float); d = np.asarray(deg[s:e], float)
        nper = min(NPERSEG, len(m))
        f, pxx = welch(m - m.mean(), fs=fs, nperseg=nper)
        _, pyy = welch(d - d.mean(), fs=fs, nperseg=nper)
        _, pxy = csd(m - m.mean(), d - d.mean(), fs=fs, nperseg=nper)
        w = max(1.0, (len(m) - nper / 2) / (nper / 2))      # number of 50%-overlap segments
        if Pxx is None or len(pxx) != len(Pxx):
            if Pxx is not None:
                continue
            Pxx, Pyy, Pxy = w * pxx, w * pyy, w * pxy
        else:
            Pxx += w * pxx; Pyy += w * pyy; Pxy += w * pxy
        wsum += w
        hm, hd = _hp(m), _hp(d)
        hm = (hm - hm.mean()) / (hm.std() + 1e-9); hd = (hd - hd.mean()) / (hd.std() + 1e-9)
        L = int(MAXLAG_S * fs)
        cc = np.array([np.mean(hm[k:] * hd[:len(hd) - k]) if k >= 0 else np.mean(hm[:k] * hd[-k:])
                       for k in range(-L, L + 1)])
        cc_sum = cc * len(m) if cc_sum is None else cc_sum + cc * len(m); cc_w += len(m)
        ratios.append(np.percentile(d, 95) / (np.percentile(m, 95) + 1e-9))
    out = dict(n_bouts_used=int(len([1 for s, e in phases if e - s >= MIN_BOUT_S * fs])))
    if Pxx is None:
        return out
    band = (f >= BAND[0]) & (f <= BAND[1])
    i = np.where(band)[0][np.argmax(Pxx[band])]
    coh = float(np.abs(Pxy[i]) ** 2 / (Pxx[i] * Pyy[i] + 1e-12))
    phase = float(np.angle(Pxy[i], deg=True))
    out.update(peak_hz=float(f[i]), coherence_at_peak=coh, phase_deg=phase,
               implied_lag_ms=phase / 360.0 / f[i] * 1000.0,
               lag_ms=float((np.argmax(cc_sum) - int(MAXLAG_S * fs)) * 1000.0 / fs),
               xcorr_peak_hp=float(cc_sum.max() / cc_w),
               amp_ratio_p95=float(np.median(ratios)))
    # cycle-wise amplitude coupling
    c = cycles_rid
    if len(c) >= 10:
        pk = (c.t_peak_s.to_numpy(float) * fs).astype(int)
        mv = c.peak.to_numpy(float)
        dv = np.array([deg[max(0, p - AMP_WIN):p + AMP_WIN + 1].max() for p in pk], float)
        out.update(n_cycles=len(c), r_cycle_amp=float(spearmanr(mv, dv).correlation),
                   cycle_ratio_median=float(np.median(dv / (mv + 1e-9))))
    return out


def summarise(df):
    d = df.dropna(subset=["phase_deg"])
    r = df.dropna(subset=["r_cycle_amp"])
    q = lambda s, p: float(np.nanpercentile(s, p))
    return pd.DataFrame([dict(
        n=len(d), n_with_cycles=len(r),
        peak_hz_median=q(d.peak_hz, 50),
        coherence_median=q(d.coherence_at_peak, 50), coherence_q1=q(d.coherence_at_peak, 25), coherence_q3=q(d.coherence_at_peak, 75),
        phase_deg_median=q(d.phase_deg, 50), phase_deg_q1=q(d.phase_deg, 25), phase_deg_q3=q(d.phase_deg, 75),
        frac_abs_phase_lt30=float((d.phase_deg.abs() < 30).mean()), frac_abs_phase_gt120=float((d.phase_deg.abs() > 120).mean()),
        implied_lag_ms_median=q(d.implied_lag_ms, 50), implied_lag_ms_q1=q(d.implied_lag_ms, 25), implied_lag_ms_q3=q(d.implied_lag_ms, 75),
        lag_ms_median=q(d.lag_ms, 50), lag_ms_q1=q(d.lag_ms, 25), lag_ms_q3=q(d.lag_ms, 75),
        frac_abs_lag_le50=float((d.lag_ms.abs() <= 50).mean()), frac_abs_lag_ge200=float((d.lag_ms.abs() >= 200).mean()),
        frac_lag_positive=float((d.lag_ms > 0).mean()),
        xcorr_hp_median=q(d.xcorr_peak_hp, 50),
        amp_ratio_median=q(d.amp_ratio_p95, 50), amp_ratio_q1=q(d.amp_ratio_p95, 25), amp_ratio_q3=q(d.amp_ratio_p95, 75),
        r_cycle_median=q(r.r_cycle_amp, 50), r_cycle_q1=q(r.r_cycle_amp, 25), r_cycle_q3=q(r.r_cycle_amp, 75),
        frac_r_gt08=float((r.r_cycle_amp > 0.8).mean()), frac_r_lt05=float((r.r_cycle_amp < 0.5).mean()),
        cycle_ratio_median=q(r.cycle_ratio_median, 50),
        rho_r_vs_ratio=float(spearmanr(r.r_cycle_amp, r.amp_ratio_p95).correlation) if len(r) > 5 else np.nan,
    )])


def _figure(res, cycles, df, out, example_ids=(11,)):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(2, 3, figsize=(15, 8))
    ids = [r for r in example_ids if r in res]
    # second example: the participant whose coherence at the peak is closest to the cohort median
    d = df.dropna(subset=["coherence_at_peak"])
    d = d[~d.ID.isin(ids)]
    if len(d):
        ids.append(int(d.iloc[(d.coherence_at_peak - d.coherence_at_peak.median()).abs().argsort().iloc[0]].ID))
    for j, rid in enumerate(ids[:2]):
        _s, ex = res[rid]; fs = ex["fs"]
        mast, deg = np.asarray(ex["mast"], float), np.asarray(ex["deg"], float)
        ph = [p for p in ex["phases"] if p[1] - p[0] >= 8 * fs] or ex["phases"]
        ps, pe = ph[min(1, len(ph) - 1)]
        t0 = ps + int(2 * fs); t1 = min(t0 + int(8 * fs), pe); t = np.arange(t0, t1) / fs
        a = ax[0, j]
        a.plot(t, mast[t0:t1], color="steelblue", lw=.9, label="masseter")
        a.plot(t, deg[t0:t1], color="darkorange", lw=.9, label="submental")
        c = cycles[(cycles.ID == rid) & (cycles.t_peak_s >= t0 / fs) & (cycles.t_peak_s <= t1 / fs)]
        a.scatter(c.t_peak_s, c.peak, color="crimson", s=18, zorder=3, label="cycle peak")
        a.set_xlabel("time (s)"); a.set_ylabel("a.u."); a.legend(fontsize=8, frameon=False)
        a.set_title(f"({'ab'[j]}) Inside a bout, ID {rid}" + ("" if j == 0 else " (median coherence)"), loc="left", fontsize=10, fontweight="bold")
    a = ax[0, 2]
    a.hist(df.lag_ms.dropna(), bins=np.arange(-400, 401, 20), color="0.35")
    a.axvline(0, color="k", lw=1); a.set_xlabel("lag of peak cross-correlation (ms; <0: submental after masseter)"); a.set_ylabel("participants")
    a.set_title("(c) Time-domain lag", loc="left", fontsize=10, fontweight="bold")
    a = ax[1, 0]
    a.hist(df.phase_deg.dropna(), bins=np.arange(-180, 181, 15), color="purple", alpha=.85)
    a.axvline(0, color="k", lw=1); a.set_xlabel("cross-spectral phase at the chewing peak (deg)"); a.set_ylabel("participants")
    a.set_title("(d) Phase at the chewing frequency", loc="left", fontsize=10, fontweight="bold")
    a = ax[1, 1]
    a.hist(df.r_cycle_amp.dropna(), bins=np.arange(-0.3, 1.01, 0.1), color="seagreen", alpha=.85)
    a.set_xlabel("cycle-wise amplitude coupling, Spearman r (within participant)"); a.set_ylabel("participants")
    a.set_title("(e) Amplitude coupling cycle by cycle", loc="left", fontsize=10, fontweight="bold")
    a = ax[1, 2]
    a.scatter(df.amp_ratio_p95, df.coherence_at_peak, s=20, color="0.3", alpha=.7)
    a.set_xlabel("amplitude ratio submental / masseter (p95 inside bouts)"); a.set_ylabel("coherence at the chewing peak")
    a.set_title("(f) Ratio vs coherence", loc="left", fontsize=10, fontweight="bold")
    for x_ in ax.ravel():
        x_.tick_params(labelsize=8)
    fig.tight_layout(); fig.savefig(out, dpi=300); plt.close(fig)


def run(raw_dir, out_dir, official_res=None, cycles=None, ids=None):
    T = pathlib.Path(out_dir) / "tables"; T.mkdir(parents=True, exist_ok=True)
    F = pathlib.Path(out_dir) / "figures"; F.mkdir(parents=True, exist_ok=True)
    res = official_res or official.analyze_all(raw_dir, ids=ids)
    if cycles is None:
        cycles = chew_cycles.extract_cycles(res)
    rows = []
    for rid, (_s, ex) in res.items():
        r = per_recording(ex["mast"], ex["deg"], ex["phases"], cycles[cycles.ID == rid] if len(cycles) else cycles, ex["fs"])
        r["ID"] = int(rid); rows.append(r)
    df = pd.DataFrame(rows).sort_values("ID")
    df.to_csv(T / "XT_subject.csv", index=False)
    summ = summarise(df); summ.to_csv(T / "XT_summary.csv", index=False)
    _figure(res, cycles, df, F / "fig_crosstalk.png")
    s = summ.iloc[0]
    print(f"      co-activation: phase {s.phase_deg_median:.0f} deg (lag {s.implied_lag_ms_median:.0f} ms), coherence at peak "
          f"{s.coherence_median:.2f}, time-domain lag {s.lag_ms_median:.0f} ms (|lag|<=50 ms in {100*s.frac_abs_lag_le50:.0f}%), "
          f"cycle-wise r {s.r_cycle_median:.2f} (r>0.8 in {100*s.frac_r_gt08:.0f}%), ratio {s.amp_ratio_median:.2f}")
    return df, summ


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    m = pd.read_csv(out / "master_dataset.csv")
    df, summ = run(str(base / "dati_raw"), str(out), ids=set(int(i) for i in m.ID))
    pd.set_option("display.width", 200)
    print(summ.T.round(3).to_string())
