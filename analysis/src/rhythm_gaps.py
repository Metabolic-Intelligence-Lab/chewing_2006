"""Gaps in the chewing rhythm inside the masticatory bouts and the swallows
signalled during chewing (masseter channel only; exploratory, revision f).

Two thirds of the marks fall while chewing continues (phase_end.py), where the
bout end cannot see them. Swallows during chewing start in the intercuspal phase
of a masticatory cycle (Palmer et al. 1992) with the jaw held closed, so a swallow
should prolong that cycle and leave a gap in the chewing rhythm; a hand raise
could leave the same gap, and the marks cannot separate the two. Questions, each against the circular-shift chance level of
phase_end.py (same scorer, ablation.score_sets):

  (1) Do rhythm gaps - an inter-cycle interval longer than K times the
      recording's median interval, inside a bout and before its bout-end
      window - coincide with the marks better than chance, and how many marks
      do the bout ends and the gaps recover together? K = 2 (the interval left
      by one missing cycle) is the primary threshold; 1.5, 2.5 and 3 are the
      sensitivity analysis. Whole-recording and eating-period nulls.
  (2) Does the chewing rate dip around the marks signalled during chewing?
      Cycle rate in 0.5-s bins around the marks lying at least 6 s inside a
      bout, against random times inside the same bout spans (20 per mark);
      participant bootstrap and a paired Wilcoxon test over participants.
  (3) Timing: mark minus the nearest gap, for the marks within 3 s of a gap.
  (4) Submental activity inside the gaps with and without a mark within 2 s:
      does the second channel separate them? Because the marks undercount the
      swallows, an unmarked gap may still contain a swallow.

Times: cycle peaks (chew_cycles.py, nominal-rate seconds) are converted with
each recording's effective sampling rate (context field "fs"), as are the bout
ends and the marks.

Outputs (tables/): RG_concordance.csv, RG_concordance_eating.csv,
  RG_sensitivity.csv, RG_rate_profile.csv, RG_gaps.csv, RG_summary.csv;
  figures/fig_rhythm_gaps.png
"""
from __future__ import annotations

import pathlib
import warnings

import numpy as np
import pandas as pd
from scipy.stats import wilcoxon

import official
import internal_validation as iv
import chew_cycles
import phase_end as pe
from ablation import score_sets

FS = official.SAMPLING_RATE
K_MAIN = 2.0
K_SENS = (1.5, 2.0, 2.5, 3.0)
TOLS = (2.0, 3.0, 5.0, 10.0)
N_NULL = 1000
SEED = 20260829
EDGE_S = 6.0           # rate profile: marks and random times at least this far inside a bout
BIN_S = 0.5
PROFILE_S = 6.0
DIP = (-1.0, 2.0)      # summary window of the rate dip, s relative to the mark
N_RANDOM = 20          # random in-bout times per mark
N_BOOT = 1000
MATCH_S = 2.0          # a gap 'has a mark' when one lies within this distance of its midpoint
TIMING_S = 3.0
PEAK_GUARD_S = 0.2     # submental maximum taken between the two cycle peaks, this far from each

SETS = [("boutend", "bout end (masseter only)"),
        ("gaps", "rhythm gaps inside bouts (masseter only)"),
        ("boutend_gaps", "bout ends + rhythm gaps (masseter only)"),
        ("pse", "PSE detector (two channels)")]


def _by_rid(cycles):
    return {int(r): g.sort_values("t_peak_s") for r, g in cycles.groupby("ID")}


def gap_events(c, cyc_r, k=K_MAIN):
    """Rhythm gaps of one recording, rows (midpoint, left peak, right peak, interval/median),
    times in seconds of the recording's effective sampling rate."""
    if cyc_r is None or len(cyc_r) < 2:
        return np.empty((0, 4))
    scale = FS / pe._fs(c)                       # nominal-rate seconds -> effective-rate seconds
    med = float(cyc_r.inter_cycle_interval_s.median())
    ends = pe._ends(c)
    out = []
    for ph_i, b in cyc_r.groupby("phase_idx"):
        tn = b.t_peak_s.to_numpy()
        if len(tn) < 2:
            continue
        t = tn * scale
        end = ends[int(ph_i)] if int(ph_i) < len(ends) else t[-1]
        ici = np.diff(tn)
        for j in np.where(ici > k * med)[0]:
            mid = 0.5 * (t[j] + t[j + 1])
            if mid < end - pe.PRE_S:             # before the bout-end window
                out.append((mid, t[j], t[j + 1], ici[j] / med))
    return np.array(out, float).reshape(-1, 4)


def event_sets(cs, cyc_by, k=K_MAIN):
    dets = []
    for c in cs:
        g = gap_events(c, cyc_by.get(int(c["rid"])), k)[:, 0]
        ends = pe._ends(c)
        dets.append(dict(boutend=ends, gaps=g, boutend_gaps=np.sort(np.concatenate([ends, g])),
                         pse=np.asarray(c["ev_s"], float)))
    return dets


def _spans(c):
    return [(s + EDGE_S, e - EDGE_S) for s, e in zip(pe._starts(c), pe._ends(c)) if e - s > 2 * EDGE_S]


def rate_profile(cs, cyc_by, seed=SEED):
    """Mark-locked versus random-time chewing rate inside the bouts."""
    rng = np.random.default_rng(seed)
    bins = np.arange(-PROFILE_S, PROFILE_S + 1e-9, BIN_S)
    per = []
    for c in cs:
        cyc_r = cyc_by.get(int(c["rid"]))
        sp = _spans(c)
        if cyc_r is None or not len(cyc_r) or not sp:
            continue
        pk = cyc_r.t_peak_s.to_numpy() * FS / pe._fs(c)
        mk = np.asarray(c["annots"], float)
        mk = mk[[any(lo <= m <= hi for lo, hi in sp) for m in mk]]
        if not len(mk):
            continue
        w = np.array([hi - lo for lo, hi in sp]); w = w / w.sum()
        rt = np.array([rng.uniform(*sp[rng.choice(len(sp), p=w)]) for _ in range(N_RANDOM * len(mk))])
        cnt = lambda ts: np.array([np.histogram(pk - t, bins=bins)[0] for t in ts], float) / BIN_S
        per.append((int(c["rid"]), cnt(mk), cnt(rt)))
    lo_b = bins[:-1]
    dip = (lo_b >= DIP[0]) & (lo_b < DIP[1])
    M = np.vstack([p[1] for p in per]); R = np.vstack([p[2] for p in per])
    boot_m, boot_r = [], []
    for _ in range(N_BOOT):
        pick = rng.integers(0, len(per), len(per))
        boot_m.append(np.vstack([per[i][1] for i in pick]).mean(0)); boot_r.append(np.vstack([per[i][2] for i in pick]).mean(0))
    boot_m, boot_r = np.array(boot_m), np.array(boot_r)
    prof = pd.DataFrame(dict(bin_lo_s=lo_b, bin_hi_s=lo_b + BIN_S, rate_marks=M.mean(0), rate_marks_lo=np.percentile(boot_m, 2.5, 0),
                             rate_marks_hi=np.percentile(boot_m, 97.5, 0), rate_random=R.mean(0)))
    ratio = M[:, dip].mean() / R[:, dip].mean()
    ratio_boot = boot_m[:, dip].mean(1) / boot_r[:, dip].mean(1)
    subj_m = np.array([p[1][:, dip].mean() for p in per]); subj_r = np.array([p[2][:, dip].mean() for p in per])
    summ = dict(profile_marks=int(len(M)), profile_subjects=len(per), dip_rate_marks=float(M[:, dip].mean()),
                dip_rate_random=float(R[:, dip].mean()), dip_ratio=float(ratio), dip_ratio_lo=float(np.percentile(ratio_boot, 2.5)),
                dip_ratio_hi=float(np.percentile(ratio_boot, 97.5)), dip_subj_lower=float(np.mean(subj_m < subj_r)),
                dip_wilcoxon_p=float(wilcoxon(subj_m, subj_r).pvalue), min_bin_s=float(lo_b[int(np.argmin(M.mean(0)))]),
                rate_random_mean=float(R.mean()))
    return prof, summ


def gap_table(cs, cyc_by, k=K_MAIN):
    """One row per gap: timing, interval ratio, submental maximum inside the gap
    (relative to the recording's submental level at the cycle peaks), mark nearby."""
    rows = []
    for c in cs:
        cyc_r = cyc_by.get(int(c["rid"]))
        G = gap_events(c, cyc_r, k)
        if not len(G):
            continue
        fs = pe._fs(c); deg = np.asarray(c["deg"], float); h = int(0.1 * FS)
        idx = (cyc_r.t_peak_s.to_numpy() * FS).astype(int)
        lvl = float(np.median([deg[max(0, i - h): i + h + 1].max() for i in idx]))
        mk = np.asarray(c["annots"], float)
        for mid, tl, tr, ratio in G:
            a, b = int((tl + PEAK_GUARD_S) * fs), int((tr - PEAK_GUARD_S) * fs)
            sub = float(deg[a:b + 1].max()) / lvl if (b > a and lvl > 0) else np.nan
            dist = float(np.abs(mk - mid).min()) if len(mk) else np.nan
            rows.append(dict(ID=int(c["rid"]), mid_s=mid, gap_s=tr - tl, ratio=ratio, sub_rel=sub,
                             mark_dist_s=dist, marked=bool(dist <= MATCH_S) if dist == dist else False))
    return pd.DataFrame(rows)


def timing(cs, dets):
    d = []
    for c, e in zip(cs, dets):
        g = e["gaps"]
        if not len(g):
            continue
        for m in np.asarray(c["annots"], float):
            j = int(np.argmin(np.abs(g - m)))
            if abs(m - g[j]) <= TIMING_S:
                d.append(m - g[j])
    return np.array(d, float)


def _figure(cs, cyc_by, sens, gt, out, example_id=11):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, axs = plt.subplots(1, 3, figsize=(15, 4.4), gridspec_kw=dict(width_ratios=[1.5, 1, 1]))
    # (a) one marked gap: the bout around it
    ax = axs[0]
    m = gt[gt.marked].sort_values("mark_dist_s")
    pick = m[m.ID == example_id].head(1) if (m.ID == example_id).any() else m.head(1)
    if len(pick):
        r = pick.iloc[0]; c = next(c for c in cs if int(c["rid"]) == int(r.ID)); fs = pe._fs(c)
        lo, hi = r.mid_s - 6, r.mid_s + 6
        t = np.arange(len(c["mast"])) / fs; sel = (t >= lo) & (t <= hi)
        ax.plot(t[sel], np.asarray(c["mast"], float)[sel], color="steelblue", lw=.8, label="masseter")
        ax.plot(t[sel], np.asarray(c["deg"], float)[sel], color="darkorange", lw=.8, alpha=.9, label="submental")
        pk = cyc_by[int(r.ID)].t_peak_s.to_numpy() * FS / fs; pk = pk[(pk >= lo) & (pk <= hi)]
        ax.scatter(pk, np.interp(pk, t, np.asarray(c["mast"], float)), s=14, color="#1F3A5F", zorder=3, label="chewing cycle")
        ax.axvspan(r.mid_s - r.gap_s / 2, r.mid_s + r.gap_s / 2, color="teal", alpha=.15, lw=0, label="rhythm gap")
        mk = np.asarray(c["annots"], float); mk = mk[(mk >= lo) & (mk <= hi)]
        ymax = 1.45 * max(np.asarray(c["mast"], float)[sel].max(), np.asarray(c["deg"], float)[sel].max())
        ax.scatter(mk, np.full(len(mk), 0.78 * ymax), marker="|", s=160, color="k", lw=1.6, label="mark (signalled swallow)")
        ax.set_xlim(lo, hi); ax.set_ylim(0, ymax); ax.set_xlabel("time (s)"); ax.set_ylabel("envelope (a.u.)")
        ax.set_title(f"(a) A rhythm gap at a signalled swallow (participant {int(r.ID)})", loc="left", fontsize=10, fontweight="bold")
        ax.legend(fontsize=7, frameon=False, loc="upper left", ncol=3)
    # (b) sensitivity to K
    ax = axs[1]
    for det, col, lab in (("gaps", "teal", "rhythm gaps"), ("boutend_gaps", "seagreen", "bout ends + gaps")):
        d = sens[(sens.detector == det) & (sens.tol_s == 2.0)].sort_values("k")
        ax.plot(d.k, 100 * d.precision, "-o", color=col, label=f"{lab}: precision")
        ax.plot(d.k, 100 * d.recall, "-s", color=col, alpha=.6, label=f"{lab}: marks recovered")
        ax.plot(d.k, 100 * d.null_recall_mean, ":", color=col, alpha=.6)
    ax.set_xlabel("gap threshold K (x median inter-cycle interval)"); ax.set_ylabel("% within 2 s")
    ax.set_ylim(0, 100); ax.legend(fontsize=7, frameon=False)
    ax.set_title("(b) Sensitivity to the gap threshold", loc="left", fontsize=10, fontweight="bold")
    # (c) submental inside the gaps
    ax = axs[2]
    data = [gt.loc[gt.marked, "sub_rel"].dropna(), gt.loc[~gt.marked, "sub_rel"].dropna()]
    ax.boxplot(data, widths=.5, showfliers=False)
    ax.set_xticks([1, 2]); ax.set_xticklabels([f"gap with a mark\n(n={len(data[0])})", f"gap without a mark\n(n={len(data[1])})"])
    ax.set_ylabel("submental maximum in the gap\n(x submental level at the cycle peaks)")
    ax.set_title("(c) Submental activity inside the gaps", loc="left", fontsize=10, fontweight="bold")
    for a in axs:
        a.tick_params(labelsize=8)
    fig.tight_layout(); fig.savefig(out, dpi=200); plt.close(fig)


def run(raw_dir, phases_dir, out_dir, official_res=None, cycles=None, n_null=N_NULL):
    T = pathlib.Path(out_dir) / "tables"; T.mkdir(parents=True, exist_ok=True)
    F = pathlib.Path(out_dir) / "figures"; F.mkdir(parents=True, exist_ok=True)
    res = official_res if official_res is not None else official.analyze_all(raw_dir)
    ctx = iv._load_context(raw_dir, phases_dir, res)
    cs = [c for c in ctx if c["has_ann"]]
    if cycles is None:
        cycles = chew_cycles.extract_cycles(res)
    cyc_by = _by_rid(cycles)
    dets = event_sets(cs, cyc_by)
    conc = score_sets(cs, dets, SETS, n_null=n_null, tols=TOLS, seed=SEED)
    conc.to_csv(T / "RG_concordance.csv", index=False)
    conc_eat = score_sets(cs, dets, SETS[:3], n_null=n_null, tols=(2.0, 3.0, 10.0), seed=SEED, spans=pe.eating_spans(cs))
    conc_eat.to_csv(T / "RG_concordance_eating.csv", index=False)
    sens = []
    for k in K_SENS:
        s = score_sets(cs, event_sets(cs, cyc_by, k), SETS[1:3], n_null=n_null, tols=(2.0, 3.0), seed=SEED)
        s.insert(0, "k", k); sens.append(s)
    sens = pd.concat(sens, ignore_index=True)
    sens.to_csv(T / "RG_sensitivity.csv", index=False)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        prof, psumm = rate_profile(cs, cyc_by)
    prof.to_csv(T / "RG_rate_profile.csv", index=False)
    gt = gap_table(cs, cyc_by)
    gt.to_csv(T / "RG_gaps.csv", index=False)
    tm = timing(cs, dets)
    chew_min = sum(float(np.sum(pe._ends(c) - pe._starts(c))) for c in cs) / 60.0
    per_subj = gt.groupby(["ID", "marked"]).sub_rel.median().unstack()
    both = per_subj.dropna() if {True, False} <= set(per_subj.columns) else pd.DataFrame()
    inbout = sum(int(np.sum([(m > s) and (m < e - pe.PRE_S) for m in np.asarray(c["annots"], float)
                             for s, e in zip(pe._starts(c), pe._ends(c))])) for c in cs)
    summ = dict(n_recordings=len(cs), k=K_MAIN, n_gaps=int(len(gt)), gaps_per_min_chewing=len(gt) / chew_min, chewing_min=chew_min,
                subj_with_gap=int(gt.ID.nunique()), gap_s_median=float(gt.gap_s.median()), gap_ratio_median=float(gt.ratio.median()),
                marks_inside_bouts=int(inbout), frac_gaps_marked=float(gt.marked.mean()),
                timing_n=int(len(tm)), timing_median=float(np.median(tm)), timing_q1=float(np.quantile(tm, .25)), timing_q3=float(np.quantile(tm, .75)),
                sub_marked_median=float(gt.loc[gt.marked, "sub_rel"].median()), sub_unmarked_median=float(gt.loc[~gt.marked, "sub_rel"].median()),
                sub_subj_n=int(len(both)), sub_subj_wilcoxon_p=float(wilcoxon(both[True], both[False]).pvalue) if len(both) > 5 else np.nan,
                **psumm)
    pd.DataFrame([summ]).to_csv(T / "RG_summary.csv", index=False)
    _figure(cs, cyc_by, sens, gt, F / "fig_rhythm_gaps.png")
    r = conc.set_index(["detector", "tol_s"])
    print("      rhythm gaps (K=%g): %d gaps (%.1f/min of chewing); within 2 s precision %.2f (chance %.2f, x%.2f); "
          "bout ends + gaps recall %.2f (chance %.2f); rate dip ratio %.2f [%.2f-%.2f]"
          % (K_MAIN, len(gt), summ["gaps_per_min_chewing"], r.loc[("gaps", 2.0), "precision"], r.loc[("gaps", 2.0), "null_precision_mean"],
             r.loc[("gaps", 2.0), "enrichment"], r.loc[("boutend_gaps", 2.0), "recall"], r.loc[("boutend_gaps", 2.0), "null_recall_mean"],
             summ["dip_ratio"], summ["dip_ratio_lo"], summ["dip_ratio_hi"]))
    return dict(conc=conc, conc_eating=conc_eat, sensitivity=sens, profile=prof, gaps=gt, summary=summ)


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    m = pd.read_csv(out / "master_dataset.csv")
    res = official.analyze_all(str(base / "dati_raw"), ids=set(int(i) for i in m.ID))
    run(str(base / "dati_raw"), str(base / "phases"), str(out), official_res=res)
