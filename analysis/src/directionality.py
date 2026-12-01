"""Frequency-domain coupling and temporal precedence between the masseter
(chewing) and submental envelopes, with a surrogate null.

- Magnitude-squared coherence in the chewing band (0.5-3 Hz): Welch estimate on
  the decimated (20 Hz) baseline-adjusted envelopes, 256-sample (12.8 s) Hann
  segments, 50% overlap, averaged over the band.
- Bivariate Granger causality on the decimated, first-differenced, z-scored
  envelopes at ONE VAR order selected by BIC (1..MAXLAG lags, MAXLAG = 20 =
  1.0 s, about one chewing cycle). F test of the driver's lags (same statistic as statsmodels'
  grangercausalitytests 'ssr_ftest'), computed here with plain OLS so that it
  can be repeated cheaply on surrogates.
- Surrogate null: the submental series is circularly shifted by a random offset
  (>= SUR_MIN_SHIFT_S) N_SUR times; coherence and both Granger F statistics are
  recomputed at the observed lag. Empirical p = (#surrogates >= observed + 1)/(N+1).
- Net precedence = log10(F_chew->sub / F_sub->chew) (>0: masseter past predicts
  submental better than the reverse). The earlier p-value-difference statistic is
  not used because p-values hit the floating-point floor in most recordings.

Interpretation: with two channels co-activated by a common masticatory drive,
significant Granger in both directions and near-zero lag indicate shared
rhythmic drive (co-activation), not a sequential chew->swallow mechanism.
"""
from __future__ import annotations

import os
import warnings

import numpy as np
import pandas as pd
from scipy.signal import coherence, decimate
from scipy.stats import f as f_dist, wilcoxon
from statsmodels.tsa.api import VAR

import official

FS = official.SAMPLING_RATE
DS = 5                      # decimate 100 -> 20 Hz for Granger/coherence
FS_DS = FS // DS
CHEW_BAND = (0.5, 3.0)
MAXLAG = 20                 # up to 1.0 s at 20 Hz (about one chewing cycle)
NPERSEG = 256               # 12.8 s Welch segments
N_SUR = 100
SEED = 20260829
SUR_MIN_SHIFT_S = 5.0


def band_coherence(mast, deg, fs=FS_DS, band=CHEW_BAND):
    nper = min(len(mast), NPERSEG)
    if nper < 32:
        return np.nan
    f, Cxy = coherence(mast, deg, fs=fs, nperseg=nper)
    sel = (f >= band[0]) & (f <= band[1])
    return float(np.mean(Cxy[sel])) if sel.any() else np.nan


def _stationary(x):
    x = np.asarray(x, float)
    x = np.diff(x)                       # difference to remove drift
    s = x.std()
    return (x - x.mean()) / s if s > 0 else x - x.mean()


def select_lag(data, maxlag=MAXLAG):
    """Pick a single VAR order by BIC on the bivariate system. Reporting the
    Granger test at one principled lag avoids the false-positive inflation of
    taking the minimum p-value across all lags."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            lag = int(VAR(np.asarray(data, float)).select_order(maxlag).bic)
        except Exception:
            lag = 1
    return max(1, lag)


def _lagged(x, lag):
    """Design columns x[t-1], ..., x[t-lag] for t = lag .. n-1."""
    n = len(x)
    return np.column_stack([x[lag - k - 1:n - k - 1] for k in range(lag)])


def granger_F(target, driver, lag):
    """F test of driver -> target at a fixed lag: target[t] ~ const + own lags
    (restricted) vs + driver lags (full). Returns (F, p); identical to
    statsmodels grangercausalitytests()[lag][0]['ssr_ftest']."""
    target = np.asarray(target, float); driver = np.asarray(driver, float)
    if not (np.all(np.isfinite(target)) and np.all(np.isfinite(driver))):
        return np.nan, np.nan
    y = target[lag:]
    Xr = np.column_stack([np.ones(len(y)), _lagged(target, lag)])
    Xf = np.column_stack([Xr, _lagged(driver, lag)])
    with np.errstate(all="ignore"):
        rss_r = float(np.sum((y - Xr @ np.linalg.lstsq(Xr, y, rcond=None)[0]) ** 2))
        rss_f = float(np.sum((y - Xf @ np.linalg.lstsq(Xf, y, rcond=None)[0]) ** 2))
    if not (np.isfinite(rss_r) and np.isfinite(rss_f)):
        return np.nan, np.nan
    df_den = len(y) - Xf.shape[1]
    if rss_f <= 0 or df_den <= 0:
        return np.nan, np.nan
    F = ((rss_r - rss_f) / lag) / (rss_f / df_den)
    return float(F), float(f_dist.sf(F, lag, df_den))


def _emp_p(obs, sur):
    sur = np.asarray(sur, float); sur = sur[np.isfinite(sur)]
    if not len(sur) or not np.isfinite(obs):
        return np.nan
    return float((np.sum(sur >= obs) + 1) / (len(sur) + 1))


def analyze(mast, deg, rng=None, n_sur=N_SUR):
    rng = rng or np.random.default_rng(SEED)
    m = decimate(mast, DS, ftype="fir") if len(mast) > 3 * DS else mast[::DS]
    d = decimate(deg, DS, ftype="fir") if len(deg) > 3 * DS else deg[::DS]
    n = min(len(m), len(d))
    m, d = m[:n], d[:n]
    coh = band_coherence(m, d)
    ms, ds = _stationary(m), _stationary(d)
    n2 = min(len(ms), len(ds))
    out = dict(coherence_chewband=coh, n_samples_20hz=int(n))
    if n2 < 30:
        return out
    ms, ds = ms[:n2], ds[:n2]
    lag = select_lag(np.column_stack([ds, ms]))       # one BIC-selected order
    F_cs, p_cs = granger_F(ds, ms, lag)   # chew -> swallow (driver = masseter)
    F_sc, p_sc = granger_F(ms, ds, lag)   # swallow -> chew
    # ---- surrogate null: circular shift of the submental series ----
    min_shift = int(SUR_MIN_SHIFT_S * FS_DS)
    sur_coh, sur_cs, sur_sc = [], [], []
    if n - 2 * min_shift > 1:
        for _ in range(n_sur):
            k = int(rng.integers(min_shift, n - min_shift))
            d_sh = np.roll(d, k)
            sur_coh.append(band_coherence(m, d_sh))
            ds_sh = _stationary(d_sh)[:n2]
            sur_cs.append(granger_F(ds_sh, ms, lag)[0])
            sur_sc.append(granger_F(ms, ds_sh, lag)[0])
    sur_coh, sur_cs, sur_sc = map(lambda v: np.asarray(v, float), (sur_coh, sur_cs, sur_sc))
    q95 = lambda v: float(np.nanpercentile(v, 95)) if len(v) else np.nan
    out.update(
        coh_sur_mean=float(np.nanmean(sur_coh)) if len(sur_coh) else np.nan,
        coh_sur_p95=q95(sur_coh), coh_sur_p=_emp_p(coh, sur_coh),
        gc_lag=int(lag),
        gc_chew2swallow_F=F_cs, gc_chew2swallow_p=p_cs,
        gc_swallow2chew_F=F_sc, gc_swallow2chew_p=p_sc,
        gc_cs_sur_p95=q95(sur_cs), gc_cs_sur_p=_emp_p(F_cs, sur_cs),
        gc_sc_sur_p95=q95(sur_sc), gc_sc_sur_p=_emp_p(F_sc, sur_sc),
        gc_net_logF=(float(np.log10(F_cs / F_sc)) if (F_cs > 0 and F_sc > 0) else np.nan),
        n_surrogates=int(len(sur_cs)),
    )
    return out


def summarise(df):
    d = df.dropna(subset=["coherence_chewband"])
    g = d.dropna(subset=["gc_chew2swallow_p"])
    net = g.gc_net_logF.dropna()
    try:
        w_p = float(wilcoxon(net).pvalue) if len(net) >= 10 else np.nan
    except ValueError:
        w_p = np.nan
    return pd.DataFrame([dict(
        n=len(d),
        coherence_median=float(d.coherence_chewband.median()),
        coherence_q1=float(d.coherence_chewband.quantile(.25)),
        coherence_q3=float(d.coherence_chewband.quantile(.75)),
        coherence_sur_mean=float(d.coh_sur_mean.mean()),
        frac_coherence_above_surrogate=float((d.coh_sur_p < 0.05).mean()),
        frac_gc_chew2swallow_p05=float((g.gc_chew2swallow_p < 0.05).mean()),
        frac_gc_swallow2chew_p05=float((g.gc_swallow2chew_p < 0.05).mean()),
        frac_gc_chew2swallow_sur05=float((g.gc_cs_sur_p < 0.05).mean()),
        frac_gc_swallow2chew_sur05=float((g.gc_sc_sur_p < 0.05).mean()),
        frac_gc_both_sur05=float(((g.gc_cs_sur_p < 0.05) & (g.gc_sc_sur_p < 0.05)).mean()),
        lag_median=float(g.gc_lag.median()), lag_min=int(g.gc_lag.min()), lag_max=int(g.gc_lag.max()),
        frac_lag_at_cap=float((g.gc_lag >= MAXLAG).mean()),
        F_chew2swallow_median=float(g.gc_chew2swallow_F.median()),
        F_swallow2chew_median=float(g.gc_swallow2chew_F.median()),
        net_logF_median=float(net.median()) if len(net) else np.nan,
        net_logF_q1=float(net.quantile(.25)) if len(net) else np.nan,
        net_logF_q3=float(net.quantile(.75)) if len(net) else np.nan,
        frac_net_positive=float((net > 0).mean()) if len(net) else np.nan,
        net_wilcoxon_p=w_p, n_surrogates=int(N_SUR), maxlag=int(MAXLAG),
    )])


def run(raw_dir, outdir, official_res=None):
    os.makedirs(f"{outdir}/tables", exist_ok=True)
    os.makedirs(f"{outdir}/figures", exist_ok=True)
    res = official_res or official.analyze_all(raw_dir)
    rng = np.random.default_rng(SEED)
    rows = []
    for rid in sorted(res):
        summary, extra = res[rid]
        r = analyze(extra["mast"], extra["deg"], rng=rng)
        r["ID"] = int(rid)
        rows.append(r)
    df = pd.DataFrame(rows)
    df.to_csv(f"{outdir}/tables/DIR_directionality.csv", index=False)
    summ = summarise(df)
    summ.to_csv(f"{outdir}/tables/DIR_summary.csv", index=False)
    _figure(df, f"{outdir}/figures/fig_directionality.png")
    return df


def _figure(df, path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(1, 3, figsize=(13, 4))
    d = df.dropna(subset=["coherence_chewband", "coh_sur_p95"])
    ax[0].scatter(d.coh_sur_p95, d.coherence_chewband, s=16, color="purple", alpha=.7)
    lim = [0, max(1e-3, float(np.nanmax([d.coh_sur_p95.max(), d.coherence_chewband.max()])) * 1.05)]
    ax[0].plot(lim, lim, "k--", lw=1); ax[0].set_xlim(lim); ax[0].set_ylim(lim)
    ax[0].set_xlabel("surrogate 95th percentile"); ax[0].set_ylabel("observed chew-band coherence")
    ax[0].set_title("(a) Coherence vs shift-surrogate null", fontsize=10)
    g = df.dropna(subset=["gc_chew2swallow_p"])
    vals = [100 * (g.gc_chew2swallow_p < .05).mean(), 100 * (g.gc_cs_sur_p < .05).mean(),
            100 * (g.gc_swallow2chew_p < .05).mean(), 100 * (g.gc_sc_sur_p < .05).mean()]
    x = np.arange(2); w = 0.38
    ax[1].bar(x - w / 2, [vals[0], vals[2]], w, color="steelblue", label="parametric F test")
    ax[1].bar(x + w / 2, [vals[1], vals[3]], w, color="darkorange", label="vs surrogates")
    ax[1].set_xticks(x); ax[1].set_xticklabels(["masseter→submental", "submental→masseter"], fontsize=9)
    ax[1].set_ylabel("% recordings significant (p<0.05)"); ax[1].set_ylim(0, 105)
    ax[1].set_title("(b) Granger precedence prevalence", fontsize=10); ax[1].legend(fontsize=8)
    net = g.gc_net_logF.dropna()
    ax[2].hist(net, bins=20, color="seagreen", alpha=.8); ax[2].axvline(0, color="k", ls="--")
    ax[2].set_xlabel("log10(F masseter→submental / F submental→masseter)")
    ax[2].set_title("(c) Net precedence (>0: masseter leads)", fontsize=10)
    fig.tight_layout(); fig.savefig(path, dpi=300); plt.close(fig)


if __name__ == "__main__":
    import pathlib
    base = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    df = run(str(base / "dati_raw"), str(out))
    pd.set_option("display.width", 200, "display.max_columns", 40)
    print(summarise(df).T.to_string())
