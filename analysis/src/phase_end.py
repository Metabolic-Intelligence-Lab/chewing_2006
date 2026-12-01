"""Bout-end timing of the signalled swallows (masseter channel only).

The participant raised a hand at each swallow and the operator logged it by a
key press (1-s resolution, reporting delay; not a gold standard). Questions,
each against a circular-shift chance level where applicable:

  (1) Where do the marks fall relative to the masticatory bouts segmented on the
      masseter channel? (offset of every mark to the nearest bout end and bout
      start; region label)
  (2) Does "one event at every bout end", which uses no submental information,
      concord with the marks better than chance, and better than the
      two-channel PSE detector? (same shifts, paired). Two nulls: whole-recording
      circular shift, and a shift restricted to the eating period (first bout
      start - 5 s to the end of the last window) so that pseudo-marks are not
      placed in dead time.
  (3) At bout ends, does the presence of a PSE, or of any submental candidate in
      the window, raise the probability of a mark in the window? (2x2, Fisher;
      and a GEE logistic model clustered by participant)
  (4) When a bout end has both a PSE and a mark, is the PSE closer to the mark
      than the bout end itself? (paired timing)
  (5) Is the bout-end result sensitive to the pause threshold that defines a
      bout (2, 3, 4 s)?

Times: sample indices are converted with each recording's effective sampling
rate (context field "fs"), marks are in seconds from the first stored sample.

Outputs (tables/): PE_mark_offsets.csv, PE_boutend_concordance.csv,
  PE_boutend_concordance_eating.csv, PE_2x2.csv, PE_bout_ends.csv, PE_pairs.csv,
  PE_pairs_summary.csv, PE_pause_sensitivity.csv, PE_subject.csv, PE_summary.csv;
  figures/fig_phase_end.png
"""
from __future__ import annotations

import pathlib
import warnings

import numpy as np
import pandas as pd
from scipy.stats import fisher_exact, wilcoxon

import official
import internal_validation as iv
from ablation import score_sets

FS = official.SAMPLING_RATE
PRE_S, POST_S = 1.0, 8.0          # bout-end ("phase-end") window, as in the PSE detector
TOLS = (2.0, 3.0, 5.0, 10.0)
N_NULL = 1000
SEED = 20260829
WINDOW_MID_S = (POST_S - PRE_S) / 2.0
PAUSES = (2.0, 3.0, 4.0)
EATING_PRE_S = 5.0


def _fs(c):
    return float(c.get("fs", FS))


def _ends(c, phases=None):
    ph = c["phases"] if phases is None else phases
    return np.array([e / _fs(c) for _s, e in ph], float)


def _starts(c):
    return np.array([s / _fs(c) for s, _e in c["phases"]], float)


def _nearest(t, ref):
    ref = np.asarray(ref, float)
    if len(ref) == 0:
        return np.nan
    off = t - ref
    return float(off[np.argmin(np.abs(off))])


def _in_win(x, te):
    return bool(np.any((x >= te - PRE_S) & (x <= te + POST_S)))


def mark_offsets(cs):
    rows = []
    for c in cs:
        starts, ends = _starts(c), _ends(c)
        for m in c["annots"]:
            in_win = bool(np.any((m >= ends - PRE_S) & (m <= ends + POST_S)))
            in_bout = bool(np.any((m >= starts) & (m <= ends)))
            if len(starts) == 0:
                region = "no_bout"
            elif m < starts.min():
                region = "before_first_bout"
            elif in_win:
                region = "window"
            elif in_bout:
                region = "in_bout"
            elif m > ends.max() + POST_S:
                region = "after_last_window"
            else:
                region = "between_bouts"
            rows.append(dict(ID=c["rid"], mark_s=float(m), off_end_s=_nearest(m, ends),
                             off_start_s=_nearest(m, starts), in_window=in_win, in_bout=in_bout, region=region))
    return pd.DataFrame(rows)


def event_sets(cs):
    """Per-recording event sets for the concordance comparison."""
    dets = []
    for c in cs:
        ends = _ends(c); ev = np.asarray(c["ev_s"], float)
        union = list(ev)
        for te in ends:
            if not _in_win(ev, te):
                union.append(te + WINDOW_MID_S)
        dets.append(dict(boutend=ends, boutend_p2=ends + 2.0, boutend_mid=ends + WINDOW_MID_S,
                         pse=ev, boutend_or_pse=np.array(sorted(union), float)))
    return dets


SETS = [("boutend", "bout end (masseter only)"),
        ("boutend_p2", "bout end + 2 s"),
        ("boutend_mid", "bout end + window centre (3.5 s)"),
        ("pse", "PSE detector (two channels)"),
        ("boutend_or_pse", "PSE where present, else bout end + 3.5 s")]


def eating_spans(cs):
    """(lo, hi) per recording: from EATING_PRE_S before the first bout to the end
    of the last bout-end window, clipped to the recording."""
    out = []
    for c in cs:
        if len(c["phases"]):
            lo = max(0.0, _starts(c).min() - EATING_PRE_S); hi = min(c["T_s"], _ends(c).max() + POST_S)
            out.append((lo, hi) if hi > lo else None)
        else:
            out.append(None)
    return out


def _gee_p(d, col):
    """GEE logistic model has_mark ~ col with exchangeable correlation within participant."""
    try:
        import statsmodels.api as sm
        dd = d[["ID", "has_mark", col]].copy()
        dd["y"] = dd.has_mark.astype(int); dd["x"] = dd[col].astype(int)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            r = sm.GEE.from_formula("y ~ x", groups="ID", data=dd, family=sm.families.Binomial(),
                                    cov_struct=sm.cov_struct.Exchangeable()).fit()
        return float(r.pvalues["x"]), float(np.exp(r.params["x"]))
    except Exception:
        return np.nan, np.nan


def two_by_two(cs):
    rows = []
    for c in cs:
        cand, _sm = iv.enumerate_candidates(c["deg"], c["mast"], c["phases"])
        ct = (cand.loc[~cand.in_excluded.astype(bool), "left"].to_numpy(float) / _fs(c)) if len(cand) else np.array([], float)
        ev = np.asarray(c["ev_s"], float); mk = np.asarray(c["annots"], float)
        for te in _ends(c):
            rows.append(dict(ID=c["rid"], bout_end_s=te, has_mark=_in_win(mk, te), has_pse=_in_win(ev, te), has_cand=_in_win(ct, te)))
    d = pd.DataFrame(rows)
    out = []
    for rule, col in (("PSE in window", "has_pse"), ("any submental candidate in window", "has_cand")):
        a = int((d[col] & d.has_mark).sum()); b = int((d[col] & ~d.has_mark).sum())
        c2 = int((~d[col] & d.has_mark).sum()); d2 = int((~d[col] & ~d.has_mark).sum())
        p1 = a / (a + b) if (a + b) else np.nan; lo1, hi1 = iv._wilson(a, a + b)
        p0 = c2 / (c2 + d2) if (c2 + d2) else np.nan; lo0, hi0 = iv._wilson(c2, c2 + d2)
        OR, pf = fisher_exact([[a, b], [c2, d2]])
        gp, gor = _gee_p(d, col)
        out.append(dict(rule=rule, n_bout_ends=len(d), n_rule_pos=a + b, n_rule_neg=c2 + d2,
                        a_rule_mark=a, b_rule_nomark=b, c_norule_mark=c2, d_norule_nomark=d2,
                        p_mark_given_rule=p1, ci_lo_rule=lo1, ci_hi_rule=hi1,
                        p_mark_given_norule=p0, ci_lo_norule=lo0, ci_hi_norule=hi0,
                        risk_ratio=(p1 / p0) if p0 else np.nan, odds_ratio=OR, fisher_p=pf,
                        gee_odds_ratio=gor, gee_p=gp, frac_bout_ends_with_mark=float(d.has_mark.mean())))
    return d, pd.DataFrame(out)


def paired_timing(cs):
    rows = []
    for c in cs:
        ev = np.asarray(c["ev_s"], float); mk = np.asarray(c["annots"], float)
        for te in _ends(c):
            mw = mk[(mk >= te - PRE_S) & (mk <= te + POST_S)]
            pw = ev[(ev >= te - PRE_S) & (ev <= te + POST_S)]
            if len(mw) == 0 or len(pw) == 0:
                continue
            m = mw[np.argmin(np.abs(mw - te))]
            p = pw[np.argmin(np.abs(pw - m))]
            rows.append(dict(ID=c["rid"], bout_end_s=te, mark_s=m, pse_s=p, off_end_s=m - te, off_pse_s=m - p,
                             abs_end=abs(m - te), abs_pse=abs(m - p)))
    d = pd.DataFrame(rows)
    if not len(d):
        return d, pd.DataFrame()
    diff = d.abs_pse - d.abs_end
    try:
        wp = float(wilcoxon(d.abs_pse, d.abs_end).pvalue)
    except ValueError:
        wp = np.nan
    summ = pd.DataFrame([dict(n_pairs=len(d), n_recordings=d.ID.nunique(),
                              median_abs_end=d.abs_end.median(), median_abs_pse=d.abs_pse.median(),
                              median_off_end=d.off_end_s.median(), q1_off_end=d.off_end_s.quantile(.25), q3_off_end=d.off_end_s.quantile(.75),
                              median_off_pse=d.off_pse_s.median(), q1_off_pse=d.off_pse_s.quantile(.25), q3_off_pse=d.off_pse_s.quantile(.75),
                              frac_pse_closer=float((diff < 0).mean()), frac_end_closer=float((diff > 0).mean()), wilcoxon_p=wp)])
    return d, summ


def window_time_fraction(cs):
    """Share of the recording time covered by the bout-end windows (union, clipped)."""
    tot = win = 0.0
    for c in cs:
        T = float(c["T_s"]); tot += T
        cur = None
        for lo, hi in sorted((max(0.0, e - PRE_S), min(T, e + POST_S)) for e in _ends(c)):
            if cur and lo <= cur[1]:
                cur = (cur[0], max(cur[1], hi))
            else:
                if cur:
                    win += cur[1] - cur[0]
                cur = (lo, hi)
        if cur:
            win += cur[1] - cur[0]
    return win / tot if tot else np.nan


def per_subject(cs, offsets):
    rows = []
    for c in cs:
        ends = _ends(c); mk = np.asarray(c["annots"], float)
        with_mark = sum(_in_win(mk, te) for te in ends)
        o = offsets[offsets.ID == c["rid"]]
        rows.append(dict(ID=c["rid"], n_bout_ends=len(ends), n_marks=len(mk), n_bout_ends_with_mark=with_mark,
                         frac_bout_ends_with_mark=(with_mark / len(ends)) if len(ends) else np.nan,
                         n_marks_in_window=int(o.in_window.sum()),
                         frac_marks_in_window=float(o.in_window.mean()) if len(o) else np.nan,
                         n_pse=len(c["ev_s"]), T_s=c["T_s"]))
    return pd.DataFrame(rows)


def pause_sensitivity(cs, n_null=N_NULL):
    """Re-segment the bouts with a 2/3/4-s minimum pause and score the bout-end
    marker at every tolerance with the same shifts."""
    dets = [dict() for _ in cs]
    order = []
    for p in PAUSES:
        k = f"pause{p:g}"
        order.append((k, f"bout end, minimum pause {p:g} s"))
        for c, d in zip(cs, dets):
            ph = official.identify_mastication_phases(c["mast"], c["mast_threshold"], FS, min_pause_s=p)
            d[k] = _ends(c, ph)
    df = score_sets(cs, dets, order, n_null=n_null, tols=TOLS, seed=SEED)
    df["min_pause_s"] = df.detector.str.replace("pause", "").astype(float)
    return df


def _figure(offsets, conc, tt, subj, out):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(2, 2, figsize=(12, 8))
    a = ax[0, 0]
    a.axvspan(-PRE_S, POST_S, color="gold", alpha=.3, lw=0, label="bout-end window")
    lo_, hi_ = -45, 30
    a.hist(offsets.off_end_s[(offsets.off_end_s >= lo_) & (offsets.off_end_s <= hi_)], bins=np.arange(lo_, hi_ + 0.5, 1), color="0.35")
    a.axvline(0, color="k", lw=1); a.set_xlabel("mark time - nearest bout end (s)"); a.set_ylabel("operator marks"); a.set_xlim(lo_, hi_)
    a.legend(fontsize=8, frameon=False); a.set_title("(a) Marks relative to the bout ends", loc="left", fontsize=10, fontweight="bold")
    a = ax[0, 1]
    for k, lab, col, mk in (("boutend", "bout end (masseter only)", "seagreen", "o"), ("pse", "PSE detector", "crimson", "s")):
        d = conc[conc.detector == k].sort_values("tol_s")
        a.plot(d.tol_s, 100 * d.precision, "-", color=col, marker=mk, label=lab)
        a.plot(d.tol_s, 100 * d.null_precision_mean, ":", color=col, marker=mk, mfc="white", label=f"{lab}: chance")
    a.set_xticks(list(TOLS)); a.set_xlabel("matching tolerance (s)"); a.set_ylabel("% events with a mark within tolerance")
    a.legend(fontsize=7.5, frameon=False); a.set_title("(b) Concordance with the marks vs chance", loc="left", fontsize=10, fontweight="bold")
    a = ax[1, 0]
    x = np.arange(len(tt)); w = 0.38
    a.bar(x - w / 2, 100 * tt.p_mark_given_rule, w, color="crimson", label="rule present")
    a.errorbar(x - w / 2, 100 * tt.p_mark_given_rule, yerr=[100 * (tt.p_mark_given_rule - tt.ci_lo_rule), 100 * (tt.ci_hi_rule - tt.p_mark_given_rule)], fmt="none", ecolor="k", capsize=3)
    a.bar(x + w / 2, 100 * tt.p_mark_given_norule, w, color="0.6", label="rule absent")
    a.errorbar(x + w / 2, 100 * tt.p_mark_given_norule, yerr=[100 * (tt.p_mark_given_norule - tt.ci_lo_norule), 100 * (tt.ci_hi_norule - tt.p_mark_given_norule)], fmt="none", ecolor="k", capsize=3)
    a.set_xticks(x); a.set_xticklabels(tt.rule, fontsize=8); a.set_ylabel("% bout ends with a mark in the window")
    for xi, r in zip(x, tt.itertuples()):
        a.text(xi, 100 * max(r.ci_hi_rule, r.ci_hi_norule) + 2, f"Fisher p={r.fisher_p:.3f}; GEE p={r.gee_p:.3f}", ha="center", fontsize=7.5)
    a.set_ylim(0, 100); a.legend(fontsize=8, frameon=False); a.set_title("(c) What the submental channel adds at a bout end", loc="left", fontsize=10, fontweight="bold")
    a = ax[1, 1]
    a.hist(subj.frac_bout_ends_with_mark.dropna(), bins=np.arange(0, 1.05, 0.1), color="seagreen", alpha=.85)
    a.set_xlabel("fraction of bout ends with a mark in the window"); a.set_ylabel("participants")
    a.set_title("(d) Per participant", loc="left", fontsize=10, fontweight="bold")
    for x_ in ax.ravel():
        x_.tick_params(labelsize=8)
    fig.tight_layout(); fig.savefig(out, dpi=300); plt.close(fig)


def run(raw_dir, phases_dir, out_dir, official_res=None, n_null=N_NULL):
    T = pathlib.Path(out_dir) / "tables"; T.mkdir(parents=True, exist_ok=True)
    F = pathlib.Path(out_dir) / "figures"; F.mkdir(parents=True, exist_ok=True)
    ctx = iv._load_context(raw_dir, phases_dir, official_res)
    cs = [c for c in ctx if c["has_ann"]]
    offsets = mark_offsets(cs)
    offsets.to_csv(T / "PE_mark_offsets.csv", index=False)
    dets = event_sets(cs)
    conc = score_sets(cs, dets, SETS, n_null=n_null, tols=TOLS, seed=SEED)
    conc.to_csv(T / "PE_boutend_concordance.csv", index=False)
    conc_eat = score_sets(cs, dets, SETS[:1] + SETS[3:4], n_null=n_null, tols=TOLS, seed=SEED, spans=eating_spans(cs))
    conc_eat.to_csv(T / "PE_boutend_concordance_eating.csv", index=False)
    ends, tt = two_by_two(cs)
    ends.to_csv(T / "PE_bout_ends.csv", index=False); tt.to_csv(T / "PE_2x2.csv", index=False)
    pairs, ps = paired_timing(cs)
    pairs.to_csv(T / "PE_pairs.csv", index=False); ps.to_csv(T / "PE_pairs_summary.csv", index=False)
    subj = per_subject(cs, offsets)
    subj.to_csv(T / "PE_subject.csv", index=False)
    pause = pause_sensitivity(cs, n_null=n_null)
    pause.to_csv(T / "PE_pause_sensitivity.csv", index=False)
    reg = offsets.region.value_counts(normalize=True)
    win = offsets[offsets.in_window]
    summ = dict(n_recordings=len(cs), n_marks=len(offsets), n_bout_ends=int(subj.n_bout_ends.sum()),
                marks_per_bout_end=len(offsets) / max(1, subj.n_bout_ends.sum()),
                frac_marks_in_window=float(offsets.in_window.mean()),
                frac_time_in_windows=float(window_time_fraction(cs)),
                frac_marks_in_bout=float((offsets.region == "in_bout").mean()),
                frac_marks_before_first_bout=float(reg.get("before_first_bout", 0.0)),
                frac_marks_between_bouts=float(reg.get("between_bouts", 0.0)),
                frac_marks_after_last_window=float(reg.get("after_last_window", 0.0)),
                frac_marks_elsewhere=float(1.0 - offsets.in_window.mean() - (offsets.region == "in_bout").mean()),
                window_mark_offset_median=float(win.off_end_s.median()) if len(win) else np.nan,
                window_mark_offset_q1=float(win.off_end_s.quantile(.25)) if len(win) else np.nan,
                window_mark_offset_q3=float(win.off_end_s.quantile(.75)) if len(win) else np.nan,
                frac_window_marks_at_or_before_end=float((win.off_end_s <= 0).mean()) if len(win) else np.nan,
                frac_bout_ends_with_mark=float(ends.has_mark.mean()),
                frac_bout_ends_with_pse=float(ends.has_pse.mean()),
                frac_bout_ends_with_cand=float(ends.has_cand.mean()),
                subj_bout_ends_median=float(subj.n_bout_ends.median()),
                subj_frac_ends_with_mark_median=float(subj.frac_bout_ends_with_mark.median()),
                subj_frac_ends_with_mark_q1=float(subj.frac_bout_ends_with_mark.quantile(.25)),
                subj_frac_ends_with_mark_q3=float(subj.frac_bout_ends_with_mark.quantile(.75)),
                n_subjects_all_ends_marked=int((subj.frac_bout_ends_with_mark >= 0.999).sum()),
                n_subjects_no_end_marked=int((subj.frac_bout_ends_with_mark <= 0.001).sum()),
                all_group_bout_ends_median=float(subj.loc[subj.frac_bout_ends_with_mark >= 0.999, "n_bout_ends"].median()),
                none_group_bout_ends_median=float(subj.loc[subj.frac_bout_ends_with_mark <= 0.001, "n_bout_ends"].median()))
    pd.DataFrame([summ]).to_csv(T / "PE_summary.csv", index=False)
    _figure(offsets, conc, tt, subj, F / "fig_phase_end.png")
    c3 = conc[conc.tol_s == 3.0].set_index("detector"); e3 = conc_eat[conc_eat.tol_s == 3.0].set_index("detector")
    p3 = pause[pause.tol_s == 3.0]
    print("      bout-end timing: marks in window %.0f%%, bout ends with a mark %.0f%%; precision at 3 s: bout end %.2f (chance %.2f; eating-period chance %.2f), PSE %.2f (chance %.2f); P(mark|PSE)=%.2f vs %.2f (Fisher p=%.3f, GEE p=%.3f); pause 2/3/4 s enrichment %s"
          % (100 * summ["frac_marks_in_window"], 100 * summ["frac_bout_ends_with_mark"],
             c3.loc["boutend", "precision"], c3.loc["boutend", "null_precision_mean"], e3.loc["boutend", "null_precision_mean"],
             c3.loc["pse", "precision"], c3.loc["pse", "null_precision_mean"],
             tt.iloc[0].p_mark_given_rule, tt.iloc[0].p_mark_given_norule, tt.iloc[0].fisher_p, tt.iloc[0].gee_p,
             "/".join(f"{v:.2f}" for v in p3.enrichment)))
    return dict(offsets=offsets, conc=conc, conc_eating=conc_eat, two_by_two=tt, pairs=ps, subject=subj, pause=pause, summary=summ)


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    m = pd.read_csv(out / "master_dataset.csv")
    res = official.analyze_all(str(base / "dati_raw"), ids=set(int(i) for i in m.ID))
    r = run(str(base / "dati_raw"), str(base / "phases"), str(out), official_res=res)
    pd.set_option("display.width", 220, "display.max_columns", 40)
    print(r["conc"][["label", "tol_s", "n_events", "precision", "null_precision_mean", "enrichment", "p_value", "recall"]].round(3).to_string(index=False))
    print(r["conc_eating"][["label", "tol_s", "precision", "null_precision_mean", "enrichment", "p_value"]].round(3).to_string(index=False))
    print(r["pause"][["label", "tol_s", "n_events", "precision", "null_precision_mean", "enrichment", "p_value", "recall"]].round(3).to_string(index=False))
    print(r["two_by_two"].round(3).T.to_string())
    print(pd.Series(r["summary"]).round(3).to_string())
