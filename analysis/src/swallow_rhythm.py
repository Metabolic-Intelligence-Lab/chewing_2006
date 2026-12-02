"""How a swallow reorganises the chewing rhythm (revision i, December 2026).

Three analyses defined on the 2025 cohort and pre-registered (analysis/PREREG_session_tests.md) before being run,
unchanged, on the November 2026 confirmation session:

  A1  cycle-by-cycle profile around the swallows signalled during chewing: the inter-cycle interval that contains the
      signal and its neighbours, as multiples of the participant's median interval, against every other eligible
      interval of the same bouts (primary reference, free of length bias) and against random times (sensitivity
      reference, length-biased like the signals);
  A2  the masseter (and submental) envelope from the last chewing peak into the pauses inside a bout (intervals 2-5
      times the median), pauses with a signalled swallow against pauses without one: a prolonged closure of the last
      cycle (0.1-0.3 s after its peak) and a deeper silence (0.5-1.0 s);
  A3  both envelopes locked to the signalled swallows against random times of the eating period.

All quantities are ratios within a recording, so the nominal-clock scaling of the cycle table cancels; cycle times are
converted to the marks' clock (x 100 / effective sampling rate) before any comparison with the marks. Participants are
the units of inference (a participant's recordings are pooled).
"""
from __future__ import annotations

import pathlib
import warnings

import numpy as np
import pandas as pd
from scipy import stats
from scipy.ndimage import median_filter

import chew_cycles
import internal_validation as iv
import official

# ---------------------------------------------------------------- parameters (frozen before the session test)
K = 4                       # cycles of the same bout required on each side of the interval that contains a signal
PAUSE_MIN, PAUSE_MAX = 2.0, 5.0     # A2: pauses inside a bout, as multiples of the median inter-cycle interval
MARK_PRE, MARK_POST = 0.5, 1.5      # A2: a pause "has a signal" if one falls from 0.5 s before its start to 1.5 s after its end
FAR_S = 4.0                 # A2: a pause "has no signal" if none falls within 4 s of its midpoint
GUARD_S = 0.15              # A2: the trace stops 0.15 s before the next chewing peak
ALIGN = (-0.5, 1.5)         # A2: window from the last chewing peak, s
CLOSURE = (0.1, 0.3)        # A2: closure metric window, s after the last peak
SILENCE = (0.5, 1.0)        # A2: silence metric window, s after the last peak
POST_END = (0.3, 3.0)       # A2 (descriptive): window after a bout end, s
POST_MARK = (-1.0, 3.0)     # A2 (descriptive): a bout end "has a signal" if one falls in this window around it
POST_FAR = 6.0              # A2 (descriptive): a bout end "has no signal" if none falls within 6 s
ML_WIN = 6.0                # A3: half-width of the window around a signal, s
ML_STEP = 0.02              # A3: grid step, s
ML_CORE = 1.5               # A3: metric = mean within 1.5 s of the signal
ML_RAND = 20                # A3: random times per signal
MF = 11                     # 0.11-s median filter (samples at the nominal 100 Hz)
N_TIME_NULL = 20            # A1: random-time draws per eligible signal
N_BOOT = 2000
SEED = 20261202


# ---------------------------------------------------------------- per-recording preparation
def _prep(c, cyc_rec):
    """Arrays of one recording: cycle peaks on the marks' clock, bouts, intervals, normalised envelopes."""
    fs = float(c["fs"])
    cc = cyc_rec.sort_values("t_peak_s")
    pk_t = cc.t_peak_s.to_numpy(float) * 100.0 / fs
    keep = np.ones(len(pk_t), bool)
    span = c.get("span")
    if span is not None:                      # session: only the interval logged by the operator
        keep = (pk_t >= span[0]) & (pk_t <= span[1])
    cc = cc[keep]; pk_t = pk_t[keep]
    pk_idx = np.round(cc.t_peak_s.to_numpy(float) * 100.0).astype(int)
    bout = cc.phase_idx.to_numpy()
    peak = cc.peak.to_numpy(float)
    m = median_filter(np.asarray(c["mast"], float), size=MF)
    d = median_filter(np.asarray(c["deg"], float), size=MF)
    inb = np.zeros(len(m), bool)
    for s, e in c["phases"]:
        inb[int(s):int(e)] = True
    ref_m = np.percentile(m[inb], 95) if inb.any() else np.percentile(m, 95)
    ref_d = np.percentile(d[inb], 95) if inb.any() else np.percentile(d, 95)
    ivl = np.diff(pk_t)
    same = bout[1:] == bout[:-1] if len(bout) > 1 else np.zeros(0, bool)
    med = float(np.median(ivl[same])) if same.any() else np.nan
    return dict(fs=fs, pk_t=pk_t, pk_idx=pk_idx, bout=bout, peak=peak, ivl=ivl, same=same, med=med,
                med_peak=float(np.median(peak)) if len(peak) else np.nan,
                m=m / max(ref_m, 1e-9), d=d / max(ref_d, 1e-9),
                marks=np.asarray(c["annots"], float), span=span,
                ends=np.array([e / fs for _s, e in c["phases"]], float),
                starts=np.array([s / fs for s, _e in c["phases"]], float))


def _boot_ci(mat, rng, n=N_BOOT):
    """Median over participants and percentile interval of the median, column-wise (rows = participants)."""
    mat = np.asarray(mat, float)
    med = np.nanmedian(mat, 0)
    idx = rng.integers(0, len(mat), size=(n, len(mat)))
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        boots = np.vstack([np.nanmedian(mat[i], 0) for i in idx])
    return med, np.nanpercentile(boots, 2.5, 0), np.nanpercentile(boots, 97.5, 0)


def _paired(x, y):
    """Paired comparison over participants: medians, number with x > y, two-sided and one-sided Wilcoxon p
    (p_greater: x > y; p_less: x < y)."""
    x, y = np.asarray(x, float), np.asarray(y, float)
    ok = ~np.isnan(x) & ~np.isnan(y)
    x, y = x[ok], y[ok]
    if len(x) < 3:
        return dict(n=len(x), med_x=np.nan, med_y=np.nan, n_above=np.nan, p=np.nan, p_greater=np.nan, p_less=np.nan)
    d = x - y
    p = stats.wilcoxon(d).pvalue if np.any(d != 0) else 1.0
    pg = stats.wilcoxon(d, alternative="greater").pvalue if np.any(d != 0) else 1.0
    pl = stats.wilcoxon(d, alternative="less").pvalue if np.any(d != 0) else 1.0
    return dict(n=len(x), med_x=float(np.median(x)), med_y=float(np.median(y)), n_above=int((d > 0).sum()), p=float(p),
                p_greater=float(pg), p_less=float(pl))


# ---------------------------------------------------------------- A1: cycle-by-cycle profile
def cycle_profile(groups, rng):
    """groups: {participant: [prepared recordings]}. Returns one row per participant with mean profiles."""
    rows = []
    for key, recs in groups.items():
        mk_iv, mk_pk, ix_iv, ix_pk, tm_iv = [], [], [], [], []
        for r in recs:
            n = len(r["pk_t"])
            if n < 2 * K + 2 or not np.isfinite(r["med"]):
                continue
            elig = np.array([j for j in range(K, n - K - 1) if len(set(r["bout"][j - K:j + K + 2])) == 1], int)
            if len(elig) == 0:
                continue
            prof_iv = lambda j: r["ivl"][j - K:j + K + 1] / r["med"]
            prof_pk = lambda j: r["peak"][j - K:j + K + 2] / r["med_peak"]
            elig_set = set(elig.tolist())
            near = set()
            for t in r["marks"]:
                j = int(np.searchsorted(r["pk_t"], t) - 1)
                near.update((j - 1, j, j + 1))
                if j in elig_set:
                    mk_iv.append(prof_iv(j)); mk_pk.append(prof_pk(j))
            base = np.array([j for j in elig if j not in near], int)
            if len(base) == 0:
                continue
            for j in base:
                ix_iv.append(prof_iv(j)); ix_pk.append(prof_pk(j))
            w = r["ivl"][base] / r["ivl"][base].sum()
            for j in rng.choice(base, size=N_TIME_NULL * max(1, len(r["marks"])), p=w):
                tm_iv.append(prof_iv(j))
        if mk_iv and ix_iv:              # medians within a participant: robust to the long gaps of other swallows
            rows.append(dict(participant=key, n_signals=len(mk_iv), n_intervals=len(ix_iv),
                             iv_marks=np.median(mk_iv, 0), iv_index=np.median(ix_iv, 0), iv_time=np.median(tm_iv, 0),
                             pk_marks=np.median(mk_pk, 0), pk_index=np.median(ix_pk, 0)))
    return rows


# ---------------------------------------------------------------- A2: the start of the pauses inside a bout
def pause_signature(groups):
    G = np.round(np.arange(ALIGN[0], ALIGN[1] + 1e-9, 0.01), 2)
    rows, post = [], []
    for key, recs in groups.items():
        acc = {(ch, lab): [] for ch in ("m", "d") for lab in ("with", "without")}
        pe_with, pe_without = {"m": [], "d": []}, {"m": [], "d": []}
        for r in recs:
            if not np.isfinite(r["med"]):
                continue
            xs = np.arange(len(r["m"]))
            for j in np.where(r["same"])[0]:
                L = r["ivl"][j]
                if not (PAUSE_MIN * r["med"] <= L < PAUSE_MAX * r["med"]):
                    continue
                t0, t1 = r["pk_t"][j], r["pk_t"][j + 1]
                has = np.any((r["marks"] >= t0 - MARK_PRE) & (r["marks"] <= t1 + MARK_POST))
                far = not np.any(np.abs(r["marks"] - (t0 + t1) / 2) <= FAR_S)
                if not (has or far):
                    continue
                pos = r["pk_idx"][j] + G * r["fs"]
                if pos[0] < 0 or pos[-1] >= len(r["m"]):
                    continue
                valid = G < (L - GUARD_S)
                for ch in ("m", "d"):
                    tr = np.interp(pos, xs, r[ch]); tr[~valid] = np.nan
                    acc[(ch, "with" if has else "without")].append(tr)
            for e in r["ends"]:
                a, b = int((e + POST_END[0]) * r["fs"]), int((e + POST_END[1]) * r["fs"])
                if b >= len(r["m"]) or (r["span"] is not None and not (r["span"][0] <= e <= r["span"][1])):
                    continue
                if np.any((r["marks"] >= e + POST_MARK[0]) & (r["marks"] <= e + POST_MARK[1])):
                    for ch in ("m", "d"):
                        pe_with[ch].append(float(np.mean(r[ch][a:b])))
                elif not np.any(np.abs(r["marks"] - e) <= POST_FAR):
                    for ch in ("m", "d"):
                        pe_without[ch].append(float(np.mean(r[ch][a:b])))
        row = dict(participant=key)
        for ch in ("m", "d"):
            for lab in ("with", "without"):
                L_ = acc[(ch, lab)]
                row[f"n_{lab}"] = len(acc[("m", lab)])
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    row[f"trace_{ch}_{lab}"] = np.nanmean(np.vstack(L_), 0) if L_ else np.full(len(G), np.nan)
        rows.append(row)
        if pe_with["m"] and pe_without["m"]:
            post.append(dict(participant=key, m_with=np.mean(pe_with["m"]), m_without=np.mean(pe_without["m"]),
                             d_with=np.mean(pe_with["d"]), d_without=np.mean(pe_without["d"]),
                             n_with=len(pe_with["m"]), n_without=len(pe_without["m"])))
    return G, rows, post


def _window_mean(G, tr, win):
    sel = (G >= win[0] - 1e-9) & (G <= win[1] + 1e-9)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return float(np.nanmean(tr[sel]))


# ---------------------------------------------------------------- A3: envelopes locked to the signals
def mark_locked(groups, rng):
    G = np.round(np.arange(-ML_WIN, ML_WIN + 1e-9, ML_STEP), 2)
    rows = []
    for key, recs in groups.items():
        acc = {(ch, lab): [] for ch in ("m", "d") for lab in ("marks", "random")}
        for r in recs:
            if len(r["starts"]) == 0 or len(r["marks"]) == 0:
                continue
            t_rec = np.arange(len(r["m"])) / r["fs"]
            lo, hi = r["starts"].min(), r["ends"].max()
            if r["span"] is not None:
                lo, hi = max(lo, r["span"][0]), min(hi, r["span"][1])
            if hi <= lo:
                continue
            for lab, times in (("marks", r["marks"]), ("random", rng.uniform(lo, hi, size=ML_RAND * len(r["marks"])))):
                for t in times:
                    if t - ML_WIN < 0 or t + ML_WIN > t_rec[-1]:
                        continue
                    for ch in ("m", "d"):
                        acc[(ch, lab)].append(np.interp(t + G, t_rec, r[ch]))
        if acc[("m", "marks")] and acc[("m", "random")]:
            row = dict(participant=key, n_signals=len(acc[("m", "marks")]))
            for k, L_ in acc.items():
                row[f"{k[0]}_{k[1]}"] = np.mean(np.vstack(L_), 0)
            rows.append(row)
    return G, rows


# ---------------------------------------------------------------- tables and figure
def _tables(groups, label, rng):
    prof = cycle_profile(groups, rng)
    G2, sig, post = pause_signature(groups)
    G3, ml = mark_locked(groups, rng)
    summ, part = [], []

    # A1
    IV_M = np.vstack([p["iv_marks"] for p in prof]); IV_I = np.vstack([p["iv_index"] for p in prof])
    IV_T = np.vstack([p["iv_time"] for p in prof])
    PK_M = np.vstack([p["pk_marks"] for p in prof]); PK_I = np.vstack([p["pk_index"] for p in prof])
    # intervals -K..+K (0 = the one containing the signal); cycles -K-1..-1 (before the signal) and +1..+K+1 (after)
    pos_iv = np.arange(-K, K + 1); pos_pk = np.r_[np.arange(-K - 1, 0), np.arange(1, K + 2)]
    assert IV_M.shape[1] == len(pos_iv) and PK_M.shape[1] == len(pos_pk)
    prof_rows = []
    for measure, pos, M, I, Tn in (("interval", pos_iv, IV_M, IV_I, IV_T), ("cycle_peak", pos_pk, PK_M, PK_I, None)):
        mm, ml_, mh = _boot_ci(M, rng); im, il, ih = _boot_ci(I, rng)
        tm = _boot_ci(Tn, rng)[0] if Tn is not None else np.full(len(pos), np.nan)
        for k, p in enumerate(pos):
            prof_rows.append(dict(measure=measure, position=int(p), signals_median=mm[k], signals_lo=ml_[k],
                                  signals_hi=mh[k], other_median=im[k], other_lo=il[k], other_hi=ih[k],
                                  random_time_median=tm[k], n_participants=len(M)))
    for k, p in enumerate(pos_iv):
        a = _paired(IV_M[:, k], IV_I[:, k]); b = _paired(IV_M[:, k], IV_T[:, k])
        summ.append(dict(sample=label, analysis="A1", metric=f"interval_{p:+d}_vs_other", n_participants=a["n"],
                         n_events=int(sum(x["n_signals"] for x in prof)), signals=a["med_x"], reference=a["med_y"],
                         n_above=a["n_above"], p=a["p"], p_greater=a["p_greater"], p_less=a["p_less"]))
        summ.append(dict(sample=label, analysis="A1", metric=f"interval_{p:+d}_vs_random_time", n_participants=b["n"],
                         n_events=int(sum(x["n_signals"] for x in prof)), signals=b["med_x"], reference=b["med_y"],
                         n_above=b["n_above"], p=b["p"], p_greater=b["p_greater"], p_less=b["p_less"]))
    for k, p in enumerate(pos_pk):
        a = _paired(PK_M[:, k], PK_I[:, k])
        summ.append(dict(sample=label, analysis="A1", metric=f"cycle_peak_{p:+d}_vs_other", n_participants=a["n"],
                         n_events=int(sum(x["n_signals"] for x in prof)), signals=a["med_x"], reference=a["med_y"],
                         n_above=a["n_above"], p=a["p"], p_greater=a["p_greater"], p_less=a["p_less"]))
    for p in prof:
        part.append(dict(sample=label, participant=p["participant"], analysis="A1", n_signals=p["n_signals"],
                         interval0_signals=p["iv_marks"][K], interval0_other=p["iv_index"][K],
                         interval0_random_time=p["iv_time"][K]))

    # A2
    both = [s for s in sig if s["n_with"] > 0 and s["n_without"] > 0]
    sig_rows = []
    for ch in ("m", "d"):
        W = np.vstack([s[f"trace_{ch}_with"] for s in both]); WO = np.vstack([s[f"trace_{ch}_without"] for s in both])
        wm, wl, wh = _boot_ci(W, rng); om, ol, oh = _boot_ci(WO, rng)
        for k, t in enumerate(G2):
            sig_rows.append(dict(channel="masseter" if ch == "m" else "submental", t_s=float(t), with_median=wm[k],
                                 with_lo=wl[k], with_hi=wh[k], without_median=om[k], without_lo=ol[k],
                                 without_hi=oh[k], n_participants=len(both)))
        for mname, win in (("closure", CLOSURE), ("silence", SILENCE), ("last_peak", (0.0, 0.0))):
            x = [_window_mean(G2, s[f"trace_{ch}_with"], win) for s in both]
            y = [_window_mean(G2, s[f"trace_{ch}_without"], win) for s in both]
            a = _paired(x, y)
            summ.append(dict(sample=label, analysis="A2", metric=f"{'masseter' if ch == 'm' else 'submental'}_{mname}",
                             n_participants=a["n"], n_events=int(sum(s["n_with"] for s in both)), signals=a["med_x"],
                             reference=a["med_y"], n_above=a["n_above"], p=a["p"], p_greater=a["p_greater"], p_less=a["p_less"]))
    for s in both:
        part.append(dict(sample=label, participant=s["participant"], analysis="A2", n_with=s["n_with"],
                         n_without=s["n_without"],
                         closure_with=_window_mean(G2, s["trace_m_with"], CLOSURE),
                         closure_without=_window_mean(G2, s["trace_m_without"], CLOSURE),
                         silence_with=_window_mean(G2, s["trace_m_with"], SILENCE),
                         silence_without=_window_mean(G2, s["trace_m_without"], SILENCE)))
    for ch, lab in (("m", "masseter"), ("d", "submental")):
        a = _paired([p[f"{ch}_with"] for p in post], [p[f"{ch}_without"] for p in post])
        summ.append(dict(sample=label, analysis="A2", metric=f"{lab}_after_bout_end", n_participants=a["n"],
                         n_events=int(sum(p["n_with"] for p in post)), signals=a["med_x"], reference=a["med_y"],
                         n_above=a["n_above"], p=a["p"], p_greater=a["p_greater"], p_less=a["p_less"]))

    # A3
    ml_rows = []
    core = np.abs(G3) <= ML_CORE + 1e-9
    for ch, lab in (("m", "masseter"), ("d", "submental")):
        Mk = np.vstack([r[f"{ch}_marks"] for r in ml]); Rd = np.vstack([r[f"{ch}_random"] for r in ml])
        mm, mlo, mhi = _boot_ci(Mk, rng); rm, rlo, rhi = _boot_ci(Rd, rng)
        for k, t in enumerate(G3):
            ml_rows.append(dict(channel=lab, t_s=float(t), signals_median=mm[k], signals_lo=mlo[k], signals_hi=mhi[k],
                                random_median=rm[k], random_lo=rlo[k], random_hi=rhi[k], n_participants=len(Mk)))
        a = _paired(Mk[:, core].mean(1), Rd[:, core].mean(1))
        summ.append(dict(sample=label, analysis="A3", metric=f"{lab}_within_{ML_CORE:g}s", n_participants=a["n"],
                         n_events=int(sum(r["n_signals"] for r in ml)), signals=a["med_x"], reference=a["med_y"],
                         n_above=a["n_above"], p=a["p"], p_greater=a["p_greater"], p_less=a["p_less"]))
    return (pd.DataFrame(prof_rows), pd.DataFrame(sig_rows), pd.DataFrame(ml_rows), pd.DataFrame(summ),
            pd.DataFrame(part))


def figure(prof, sig, ml, out, title):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, axs = plt.subplots(1, 3, figsize=(15, 4.4))
    p = prof[prof.measure == "interval"]
    ax = axs[0]
    ax.fill_between(p.position, p.signals_lo, p.signals_hi, color="teal", alpha=.2, lw=0)
    ax.plot(p.position, p.signals_median, "o-", color="teal", label="around a signalled swallow")
    ax.fill_between(p.position, p.other_lo, p.other_hi, color="0.6", alpha=.25, lw=0)
    ax.plot(p.position, p.other_median, "o--", color="0.45", label="other intervals of the same bouts")
    ax.set_xlabel("inter-cycle interval (0 = the one containing the signal)"); ax.set_ylabel("interval / participant median")
    ax.set_title("(a) cycle-by-cycle chewing rhythm", loc="left", fontsize=10); ax.legend(fontsize=8, frameon=False)
    ax = axs[1]
    s = sig[sig.channel == "masseter"]
    ax.fill_between(s.t_s, s.with_lo, s.with_hi, color="crimson", alpha=.2, lw=0)
    ax.plot(s.t_s, s.with_median, color="crimson", label="pause with a signalled swallow")
    ax.fill_between(s.t_s, s.without_lo, s.without_hi, color="0.6", alpha=.25, lw=0)
    ax.plot(s.t_s, s.without_median, color="0.45", ls="--", label="pause without")
    for w, c_ in ((CLOSURE, "crimson"), (SILENCE, "steelblue")):
        ax.axvspan(*w, color=c_, alpha=.07, lw=0)
    ax.set_xlabel("time from the last chewing peak (s)"); ax.set_ylabel("masseter envelope / bout p95")
    ax.set_title("(b) the start of the pause", loc="left", fontsize=10); ax.legend(fontsize=8, frameon=False)
    ax = axs[2]
    for ch, col in (("masseter", "steelblue"), ("submental", "darkorange")):
        q = ml[ml.channel == ch]
        ax.fill_between(q.t_s, q.signals_lo, q.signals_hi, color=col, alpha=.18, lw=0)
        ax.plot(q.t_s, q.signals_median, color=col, label=f"{ch}, signalled swallows")
        ax.plot(q.t_s, q.random_median, color=col, ls=":", label=f"{ch}, random times")
    ax.axvline(0, color="k", lw=.6, ls=":")
    ax.set_xlabel("time from the signal (s)"); ax.set_ylabel("envelope / bout p95")
    ax.set_title("(c) both channels around the signal", loc="left", fontsize=10); ax.legend(fontsize=7.5, frameon=False)
    fig.suptitle(title, fontsize=10.5, x=0.01, ha="left")
    fig.tight_layout(); fig.savefig(out, dpi=200); plt.close(fig)


def _write(tabs, out_dir, prefix, title):
    T = pathlib.Path(out_dir) / "tables"; T.mkdir(parents=True, exist_ok=True)
    F = pathlib.Path(out_dir) / "figures"; F.mkdir(parents=True, exist_ok=True)
    prof, sig, ml, summ, part = tabs
    prof.to_csv(T / f"{prefix}_profile.csv", index=False)
    sig.to_csv(T / f"{prefix}_pause_start.csv", index=False)
    ml.to_csv(T / f"{prefix}_signal_locked.csv", index=False)
    summ.to_csv(T / f"{prefix}_summary.csv", index=False)
    part.to_csv(T / f"{prefix}_participants.csv", index=False)
    figure(prof, sig, ml, F / f"fig_{prefix.lower()}_swallow_rhythm.png", title)
    return summ


def run(raw_dir, phases_dir, out_dir, official_res=None, cycles=None):
    """Cohort (2025): the analyses on which the session test is pre-registered."""
    rng = np.random.default_rng(SEED)
    res = official_res if official_res is not None else official.analyze_all(raw_dir)
    ctx = [c for c in iv._load_context(raw_dir, phases_dir, res) if c["has_ann"] and len(c["annots"])]
    if cycles is None:
        cycles = pd.read_csv(pathlib.Path(out_dir) / "chew_cycles.csv")
    cyc_by = {int(r): g for r, g in cycles.groupby("ID")}
    groups = {}
    for c in ctx:
        if int(c["rid"]) in cyc_by:
            groups.setdefault(int(c["rid"]), []).append(_prep(c, cyc_by[int(c["rid"])]))
    summ = _write(_tables(groups, "cohort", rng), out_dir, "SR",
                  "Cohort 2025: the chewing rhythm around the signalled swallows")
    _report(summ)
    return summ


def run_session(session_dir, out_dir):
    """Confirmation session (November 2026): the same code and parameters, participants as units, logged interval only."""
    import confirmation
    rng = np.random.default_rng(SEED)
    res, ctx = confirmation.load(session_dir)
    cycles = chew_cycles.extract_cycles(res)
    cyc_by = {int(r): g for r, g in cycles.groupby("ID")}
    groups = {}
    for c in ctx:
        if len(c["annots"]) and int(c["rid"]) in cyc_by:
            groups.setdefault(str(c["participant"]), []).append(_prep(c, cyc_by[int(c["rid"])]))
    summ = _write(_tables(groups, "session", rng), out_dir, "SRS",
                  "Confirmation session 2026: the chewing rhythm around the signalled swallows")
    _report(summ)
    return summ


def _report(summ):
    keep = summ[summ.metric.isin(["interval_+0_vs_other", "interval_+0_vs_random_time", "interval_-1_vs_other",
                                  "interval_+1_vs_other", "masseter_closure", "masseter_silence", "submental_closure",
                                  "masseter_within_1.5s", "submental_within_1.5s"])]
    for _, r in keep.iterrows():
        print(f"      {r['sample']:7s} {r.analysis} {r.metric:30s} {r.signals:6.2f} vs {r.reference:6.2f} | "
              f"{r.n_above}/{r.n_participants} | p={r.p:.2g}")
