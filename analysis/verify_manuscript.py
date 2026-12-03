"""Manuscript <-> pipeline-table consistency gate (JOR revision i, profile jor_i, the default; revision h on its frozen
copy, profile jor; JNER profile for the parked package).

Extracts the quantitative claims stated in the generated main text and compares
each against the value recomputed from the pipeline output tables. Prints a
diff table and exits non-zero if any claim is out of tolerance.

Usage:
    python analysis/verify_manuscript.py            # diff the JOR docx <-> existing tables
    python analysis/verify_manuscript.py --regen     # run_all first, then diff
    python analysis/verify_manuscript.py --docx <path>

A stated value written as "<0.001" passes when the computed value is below it;
"p>0.084" passes when the computed value is above it.
"""
from __future__ import annotations

import argparse
import pathlib
import re
import sys

import pandas as pd

BASE = pathlib.Path(__file__).resolve().parent
OUT = BASE / "outputs"
TABLES = OUT / "tables"
DEFAULT_DOCX = BASE / "report" / "JOR_Main_Text.docx"


def _csv(name):
    p = TABLES / name
    if not p.exists():
        p = OUT / name
    return pd.read_csv(p) if p.exists() else None


def _cell(df, where, col):
    if df is None or col not in df.columns:
        return None
    m = pd.Series(True, index=df.index)
    for k, v in where.items():
        if k not in df.columns:
            return None
        m &= (df[k] == v)
    sub = df[m]
    return float(sub[col].iloc[0]) if len(sub) else None


def _first(name, col, scale=1.0):
    df = _csv(name)
    return float(df[col].iloc[0]) * scale if (df is not None and col in df.columns and len(df)) else None


def master(col, fn="median", valid=False):
    df = _csv("master_dataset.csv")
    if df is None:
        return None
    if valid:
        df = df[df.valid_swallow]
    return float(getattr(df[col], fn)())


def master_q(col, q, valid=False):
    df = _csv("master_dataset.csv")
    if df is None:
        return None
    if valid:
        df = df[df.valid_swallow]
    return float(df[col].quantile(q))


def qc(col, fn):
    df = _csv("qc_table.csv"); m = _csv("master_dataset.csv")
    if df is None or m is None:
        return None
    return float(fn(df[df.ID.isin(m.ID)][col]))


def legacy(col, scale=1.0):
    return _first("CYC_legacy_summary.csv", col, scale)


def pe(col, scale=1.0):
    return _first("PE_summary.csv", col, scale)


def pc(det, tol, col, scale=1.0):
    v = _cell(_csv("PE_boutend_concordance.csv"), {"detector": det, "tol_s": float(tol)}, col)
    return None if v is None else v * scale


def tt(rule, col, scale=1.0):
    v = _cell(_csv("PE_2x2.csv"), {"rule": rule}, col)
    return None if v is None else v * scale


def pairs(col, scale=1.0):
    return _first("PE_pairs_summary.csv", col, scale)


def xt(col, scale=1.0):
    return _first("XT_summary.csv", col, scale)


def dirs(col, scale=1.0):
    return _first("DIR_summary.csv", col, scale)


def abl(det, col, scale=1.0):
    v = _cell(_csv("ABL_detectors.csv"), {"detector": det, "tol_s": 3.0}, col)
    return None if v is None else v * scale


def abl_nowin_max():
    df = _csv("ABL_detectors.csv")
    if df is None:
        return None
    d = df[(df.tol_s == 3.0) & df.detector.isin(["amp25", "amp50", "mastquiet", "dominance"])]
    return float(d.enrichment.max())


def null(null_name, metric, tol, col, scale=1.0):
    v = _cell(_csv("IV_null_concordance.csv"), {"null": null_name, "metric": metric, "tol_s": float(tol)}, col)
    return None if v is None else v * scale


def reasons(key):
    df = _csv("IV_reject_reasons.csv")
    if df is None:
        return None
    s = df.set_index("reject_reason")["n"]
    return float(s.sum()) if key == "total" else float(s.get(key, 0))


def coup(col):
    return _cell(_csv("A_coordination_corr.csv"), {"x": "chew_work_rate", "y": "swallow_work_rate"}, col)


def coup_cnt(col):
    return _cell(_csv("A_coordination_corr.csv"), {"x": "chew_n", "y": "swallow_n"}, col)


def partial(cov, col):
    return _cell(_csv("A_coordination_partials.csv"), {"covariates": cov}, col)


def cyc(out, col):
    return _cell(_csv("CYC_within_sequence.csv"), {"outcome": out}, col)


def cyc_sig_max_pfdr():
    df = _csv("CYC_within_sequence.csv")
    d = df[df.p_fdr < 0.05]
    return float(d.p_fdr.max()) if len(d) else None


def semi(alpha, col="recall_v1"):
    v = _cell(_csv("IV_semisynthetic_recall.csv"), {"alpha": float(alpha)}, col)
    return None if v is None else v * 100


def pilot(col):
    return _cell(_csv("IV_pilot_summary.csv"), {"pair": "POOLED_INCLUDED"}, col)


def events(col, fn="median"):
    df = _csv("swallow_events.csv")
    return None if df is None else float(getattr(df[col], fn)())


def events_q(col, q):
    df = _csv("swallow_events.csv")
    return None if df is None else float(df[col].quantile(q))


NUM = r"(-?\d+(?:\.\d+)?)"
# (label, regex, group, table_fn, tolerance)
CHECKS = [
    # cohort
    ("recorded n", r"(\d+) individuals were recorded once each", 1, lambda: float(len(_csv("qc_table.csv"))), 0),
    ("cohort n", r"analysis cohort comprised the (\d+) adults", 1, lambda: float(len(_csv("master_dataset.csv"))), 0),
    ("minors", r"the (\d+) participants younger than 18 years", 1, lambda: float(_csv("qc_table.csv").minor.sum()), 0),
    ("no-metadata", r"development, and the (\d+) recordings without a record", 1, lambda: float(_csv("qc_table.csv").age.isna().sum()), 0),
    ("duration min", r"Recordings lasted (\d+)-\d+ s", 1, lambda: qc("duration_s", lambda s: s.min()), 0.5),
    ("duration max", r"Recordings lasted \d+-(\d+) s", 1, lambda: qc("duration_s", lambda s: s.max()), 0.5),
    ("duration median", r"Recordings lasted \d+-\d+ s \(median (\d+) s", 1, lambda: qc("duration_s", lambda s: s.median()), 0.5),
    ("fs min", r"effective sampling rate \(" + NUM + r"-", 1, lambda: qc("fs_hz", lambda s: s.min()), 0.05),
    ("fs max", r"effective sampling rate \([\d.]+-" + NUM + r" Hz[,)]", 1, lambda: qc("fs_hz", lambda s: s.max()), 0.05),
    # bouts and cycles
    ("bouts median", r"Recordings contained (\d+) \[", 1, lambda: master("bout_n"), 0.5),
    ("bout duration median", r"masticatory bouts of (\d+) \[", 1, lambda: master("bout_dur_s"), 0.5),
    ("cycles per bout median", r"s with (\d+) \[\d+-\d+\] chewing cycles each", 1, lambda: master("cycles_per_bout"), 0.5),
    ("cycles total median", r"chewing cycles each, (\d+) \[", 1, lambda: master("chew_n"), 0.5),
    ("chewing frequency median", r"cycles in total at " + NUM + r" \[", 1, lambda: master("chew_freq_hz"), 0.005),
    ("chewing frequency Q1", r"cycles in total at [\d.]+ \[" + NUM, 1, lambda: master_q("chew_freq_hz", .25), 0.005),
    ("chewing frequency Q3", r"cycles in total at [\d.]+ \[[\d.]+-" + NUM, 1, lambda: master_q("chew_freq_hz", .75), 0.005),
    ("welch peak", r"spectral peak of the envelope \(" + NUM + r" Hz", 1, lambda: legacy("welch_peak_median"), 0.005),
    ("cycle vs welch rho", r"Hz, ρ=" + NUM + r"\) and was stable", 1, lambda: legacy("rho_cycle_rate_vs_welch"), 0.005),
    ("cycle sens min", r"detector parameters \(ρ≥" + NUM, 1, lambda: float(_csv("CYC_detector_sensitivity.csv").rank_corr_vs_default.min()), 0.005),
    ("legacy per s", r"count gave " + NUM + r" chews per second", 1, lambda: legacy("legacy_per_s_median"), 0.005),
    ("cycles per s", r"chews per second against " + NUM + r" cycles", 1, lambda: legacy("cycles_per_s_median"), 0.005),
    ("merging ratio", r"runs merged a median of " + NUM + r" cycles", 1, lambda: legacy("ratio_median"), 0.05),
    ("merging Q1", r"runs merged a median of [\d.]+ cycles \[" + NUM, 1, lambda: legacy("ratio_q1"), 0.05),
    ("merging Q3", r"runs merged a median of [\d.]+ cycles \[[\d.]+-" + NUM, 1, lambda: legacy("ratio_q3"), 0.05),
    ("floor >= 1 %", r"because in (\d+)% of recordings the envelope stayed above", 1, lambda: legacy("frac_floor_ge_1", 100), 0.5),
    ("legacy vs cycles rho", r"two counts correlated only at ρ=" + NUM, 1, lambda: legacy("rho_legacy_vs_cycles_per_s"), 0.005),
    ("marks total", r"The participants signalled (\d+) swallows", 1, lambda: pe("n_marks"), 0),
    ("marks per min", r"swallows \(" + NUM + r" per minute", 1,
     lambda: pe("n_marks") / (qc("duration_s", lambda s: s.sum()) / 60), 0.05),
    ("marks per bout end", r"per minute, " + NUM + r" per bout end", 1, lambda: pe("marks_per_bout_end"), 0.05),
    # bout-end timing
    ("marks in bout %", r"Of the marks, (\d+)% fell during ongoing chewing", 1, lambda: pe("frac_marks_in_bout", 100), 0.5),
    ("marks in window %", r"ongoing chewing, (\d+)% inside a bout-end window", 1, lambda: pe("frac_marks_in_window", 100), 0.5),
    ("marks elsewhere %", r"(?:bout-end window|recording time\)) and (\d+)% elsewhere", 1, lambda: pe("frac_marks_elsewhere", 100), 0.5),
    ("window offset median", r"followed the bout end by " + NUM + r" s \(median", 1, lambda: pe("window_mark_offset_median"), 0.05),
    ("window offset Q1", r"\(median; IQR " + NUM + r" to", 1, lambda: pe("window_mark_offset_q1"), 0.05),
    ("window offset Q3", r"\(median; IQR -?[\d.]+ to " + NUM + r" s;", 1, lambda: pe("window_mark_offset_q3"), 0.05),
    ("window marks at/before end %", r"s; (\d+)% at or before the bout end", 1, lambda: pe("frac_window_marks_at_or_before_end", 100), 0.5),
    ("bout ends with mark %", r"and (\d+)% of the \d+ bout ends had a mark", 1, lambda: pe("frac_bout_ends_with_mark", 100), 0.5),
    ("bout ends n", r"of the (\d+) bout ends had a mark", 1, lambda: pe("n_bout_ends"), 0),
    ("subject bout ends median", r"With a median of (\d+) bout ends per participant", 1, lambda: pe("subj_bout_ends_median"), 0.5),
    ("no-end participants", r"often 0 or 1 \((\d+) and \d+ participants", 1, lambda: pe("n_subjects_no_end_marked"), 0),
    ("all-ends participants", r"often 0 or 1 \(\d+ and (\d+) participants", 1, lambda: pe("n_subjects_all_ends_marked"), 0),
    ("boutend prec 3 s %", r"bout-end marker had a mark within 3 s in (\d+)% of cases", 1, lambda: pc("boutend", 3, "precision", 100), 0.5),
    ("boutend chance 3 s %", r"of cases against (\d+)% by chance \(×", 1, lambda: pc("boutend", 3, "null_precision_mean", 100), 0.5),
    ("boutend enr 3 s", r"by chance \(×" + NUM + r", p", 1, lambda: pc("boutend", 3, "enrichment"), 0.005),
    ("boutend p 3 s", r"by chance \(×[\d.]+, p[=<]" + NUM, 1, lambda: pc("boutend", 3, "p_value"), 0.0005),
    ("boutend prec 10 s %", r"and within 10 s in (\d+)% against", 1, lambda: pc("boutend", 10, "precision", 100), 0.5),
    ("boutend chance 10 s %", r"within 10 s in \d+% against (\d+)% \(×", 1, lambda: pc("boutend", 10, "null_precision_mean", 100), 0.5),
    ("boutend enr 10 s", r"within 10 s in \d+% against \d+% \(×" + NUM, 1, lambda: pc("boutend", 10, "enrichment"), 0.005),
    ("boutend recall 3 s %", r"recovering (\d+)% and \d+% of all marks", 1, lambda: pc("boutend", 3, "recall", 100), 0.5),
    ("boutend recall 10 s %", r"recovering \d+% and (\d+)% of all marks", 1, lambda: pc("boutend", 10, "recall", 100), 0.5),
    ("eating-null enr 3 s", r"enrichment was ×" + NUM + r" against the eating-period null", 1, lambda: _cell(_csv("PE_boutend_concordance_eating.csv"), {"detector": "boutend", "tol_s": 3.0}, "enrichment"), 0.005),
    ("pause enr min", r"eating-period null,? (?:and )?×" + NUM + r"-", 1, lambda: float(_csv("PE_pause_sensitivity.csv").query("tol_s == 3.0").enrichment.min()), 0.005),
    ("pause enr max", r"eating-period null,? (?:and )?×[\d.]+-" + NUM + r" with pauses", 1, lambda: float(_csv("PE_pause_sensitivity.csv").query("tol_s == 3.0").enrichment.max()), 0.005),
    ("pse prec 3 s %", r"two-channel PSE detector reached (\d+)% against", 1, lambda: pc("pse", 3, "precision", 100), 0.5),
    ("pse chance 3 s %", r"reached \d+% against (\d+)% within 3 s", 1, lambda: pc("pse", 3, "null_precision_mean", 100), 0.5),
    ("pse enr 3 s", r"within 3 s \(×" + NUM + r"\) and", 1, lambda: pc("pse", 3, "enrichment"), 0.005),
    ("pse prec 10 s %", r"\) and (\d+)% against \d+% within 10 s", 1, lambda: pc("pse", 10, "precision", 100), 0.5),
    ("pse chance 10 s %", r"\) and \d+% against (\d+)% within 10 s", 1, lambda: pc("pse", 10, "null_precision_mean", 100), 0.5),
    ("pse enr 10 s", r"within 10 s \(×" + NUM + r"\), recovering", 1, lambda: pc("pse", 10, "enrichment"), 0.005),
    ("pse recall 3 s %", r"recovering (\d+)% and \d+%\.", 1, lambda: pc("pse", 3, "recall", 100), 0.5),
    ("pse recall 10 s %", r"recovering \d+% and (\d+)%\.", 1, lambda: pc("pse", 10, "recall", 100), 0.5),
    # co-activation
    ("chewing peak Hz", r"At the chewing peak \(" + NUM + r" Hz", 1, lambda: xt("peak_hz_median"), 0.005),
    ("coherence at peak", r"the coherence was " + NUM + r" \(IQR", 1, lambda: xt("coherence_median"), 0.005),
    ("coherence Q1", r"the coherence was [\d.]+ \(IQR " + NUM, 1, lambda: xt("coherence_q1"), 0.005),
    ("coherence Q3", r"the coherence was [\d.]+ \(IQR [\d.]+-" + NUM, 1, lambda: xt("coherence_q3"), 0.005),
    ("phase median", r"and the phase " + NUM + r"°", 1, lambda: xt("phase_deg_median"), 0.5),
    ("phase Q1", r"and the phase -?\d+° \(" + NUM + r"°", 1, lambda: xt("phase_deg_q1"), 0.5),
    ("phase Q3", r"and the phase -?\d+° \(-?\d+° to " + NUM + r"°", 1, lambda: xt("phase_deg_q3"), 0.5),
    ("implied lag ms", r"a lag of " + NUM + r" ms; the cross-correlation", 1, lambda: xt("implied_lag_ms_median"), 0.5),
    ("time-domain lag ms", r"peaked at a lag of " + NUM + r" ms", 1, lambda: xt("lag_ms_median"), 0.5),
    ("lag within 50 ms %", r"within ±50 ms in (\d+)% of participants", 1, lambda: xt("frac_abs_lag_le50", 100), 0.5),
    ("amplitude ratio", r"submental amplitude was " + NUM + r" \[", 1, lambda: xt("amp_ratio_median"), 0.005),
    ("amplitude ratio Q1", r"submental amplitude was [\d.]+ \[" + NUM, 1, lambda: xt("amp_ratio_q1"), 0.005),
    ("amplitude ratio Q3", r"submental amplitude was [\d.]+ \[[\d.]+-" + NUM, 1, lambda: xt("amp_ratio_q3"), 0.005),
    ("cycle-wise r", r"within-participant ρ=" + NUM + r" \[", 1, lambda: xt("r_cycle_median"), 0.005),
    ("cycle-wise r Q1", r"within-participant ρ=[\d.]+ \[" + NUM, 1, lambda: xt("r_cycle_q1"), 0.005),
    ("cycle-wise r Q3", r"within-participant ρ=[\d.]+ \[[\d.]+-" + NUM, 1, lambda: xt("r_cycle_q3"), 0.005),
    ("cycle-wise r > 0.8 %", r"above 0.8 in (\d+)%", 1, lambda: xt("frac_r_gt08", 100), 0.5),
    ("coherence above surrogates %", r"chewing-band coherence exceeded surrogates in (\d+)% of participants", 1, lambda: dirs("frac_coherence_above_surrogate", 100), 0.5),
    ("granger both %", r"precedence was bidirectional in (\d+)%", 1, lambda: dirs("frac_gc_both_sur05", 100), 0.5),
    # PSE detector
    ("candidates", r"Of (\d+) submental candidates", 1, lambda: reasons("total"), 0),
    ("outside window %", r"submental candidates, (\d+)% fell in exclusion zones or outside", 1,
     lambda: 100 * (reasons("excluded_zone") + reasons("outside_window")) / reasons("total"), 0.5),
    ("PSEs accepted", r"; (\d+) PSEs were accepted in", 1, lambda: reasons("accepted"), 0),
    ("participants with PSE", r"PSEs were accepted in (\d+)/\d+ participants", 1, lambda: master("valid_swallow", "sum"), 0),
    ("zero-PSE participants", r"the (\d+) without a PSE carried", 1, lambda: float(len(_csv("master_dataset.csv")) - master("valid_swallow", "sum")), 0),
    ("zero-PSE marks", r"without a PSE carried (\d+) marks", 1, lambda: _first("IV_inscope_summary.csv", "zero_detection_annotations"), 0),
    ("zero-PSE in-window marks", r"carried \d+ marks, (\d+) in a window", 1, lambda: _first("IV_inscope_summary.csv", "zero_detection_in_scope_annotations"), 0),
    ("abl cand enr", r"barely above chance \(×" + NUM, 1, lambda: abl("cand", "enrichment"), 0.005),
    ("abl cand p", r"barely above chance \(×[\d.]+, p[=<]" + NUM, 1, lambda: abl("cand", "p_value"), 0.0005),
    ("abl window enr", r"raised the enrichment to ×" + NUM, 1, lambda: abl("window", "enrichment"), 0.005),
    ("abl cand rate", r"cut the event rate from " + NUM + r" to", 1, lambda: abl("cand", "events_per_min"), 0.05),
    ("abl window rate", r"event rate from [\d.]+ to " + NUM + r" per minute", 1, lambda: abl("window", "events_per_min"), 0.05),
    ("abl pse enr", r"event criteria gave ×" + NUM, 1, lambda: abl("pse", "enrichment"), 0.005),
    ("abl no-window max enr", r"no rule without the window exceeded ×" + NUM, 1, abl_nowin_max, 0.005),
    ("in-window null enr 3 s", r"placed at chance at 3 s \(×" + NUM, 1, lambda: null("in_window", "specificity", 3, "enrichment"), 0.005),
    ("in-window null p 3 s", r"at chance at 3 s \(×[\d.]+, p[=<]" + NUM, 1, lambda: null("in_window", "specificity", 3, "p_value"), 0.0005),
    ("in-window null enr 5 s", r"barely better at 5-10 s \(×" + NUM, 1, lambda: null("in_window", "specificity", 5, "enrichment"), 0.005),
    ("in-window null enr 10 s", r"barely better at 5-10 s \(×[\d.]+, ×" + NUM, 1, lambda: null("in_window", "specificity", 10, "enrichment"), 0.005),
    ("P(mark|no PSE) %", r"raised the probability of a mark from (\d+)% \(95% CI", 1, lambda: tt("PSE in window", "p_mark_given_norule", 100), 0.5),
    ("P(mark|no PSE) CI lo", r"probability of a mark from \d+% \(95% CI (\d+)-", 1, lambda: tt("PSE in window", "ci_lo_norule", 100), 0.5),
    ("P(mark|no PSE) CI hi", r"probability of a mark from \d+% \(95% CI \d+-(\d+)\)", 1, lambda: tt("PSE in window", "ci_hi_norule", 100), 0.5),
    ("P(mark|PSE) %", r"\(95% CI \d+-\d+\) to (\d+)% \(", 1, lambda: tt("PSE in window", "p_mark_given_rule", 100), 0.5),
    ("P(mark|PSE) CI lo", r"\(95% CI \d+-\d+\) to \d+% \((\d+)-", 1, lambda: tt("PSE in window", "ci_lo_rule", 100), 0.5),
    ("P(mark|PSE) CI hi", r"\(95% CI \d+-\d+\) to \d+% \(\d+-(\d+); risk ratio", 1, lambda: tt("PSE in window", "ci_hi_rule", 100), 0.5),
    ("PSE risk ratio", r"risk ratio " + NUM, 1, lambda: tt("PSE in window", "risk_ratio"), 0.005),
    ("PSE fisher p", r"risk ratio [\d.]+; Fisher p[=<]" + NUM, 1, lambda: tt("PSE in window", "fisher_p"), 0.0005),
    ("PSE GEE p", r"Fisher p[=<][\d.]+, clustered p[=<]" + NUM + r"\), and any", 1, lambda: tt("PSE in window", "gee_p"), 0.0005),
    ("P(mark|no cand) %", r"any submental candidate from (\d+)% to", 1, lambda: tt("any submental candidate in window", "p_mark_given_norule", 100), 0.5),
    ("P(mark|cand) %", r"any submental candidate from \d+% to (\d+)%", 1, lambda: tt("any submental candidate in window", "p_mark_given_rule", 100), 0.5),
    ("cand fisher p", r"any submental candidate from \d+% to \d+% \(Fisher p[=<]" + NUM, 1, lambda: tt("any submental candidate in window", "fisher_p"), 0.0005),
    ("cand GEE p", r"any submental candidate from \d+% to \d+% \(Fisher p[=<][\d.]+, clustered p[=<]" + NUM, 1, lambda: tt("any submental candidate in window", "gee_p"), 0.0005),
    ("pairs n", r"both a PSE and a mark \(n=(\d+)\)", 1, lambda: pairs("n_pairs"), 0),
    ("pairs |end|", r"the mark lay " + NUM + r" s from the bout end", 1, lambda: pairs("median_abs_end"), 0.05),
    ("pairs |pse|", r"from the bout end and " + NUM + r" s from the PSE", 1, lambda: pairs("median_abs_pse"), 0.05),
    ("pairs pse closer %", r"PSE closer in (\d+)%", 1, lambda: pairs("frac_pse_closer", 100), 0.5),
    ("pairs wilcoxon p", r"PSE closer in \d+%, p[=<]" + NUM, 1, lambda: pairs("wilcoxon_p"), 0.0005),
    ("semi 1x %", r"were recovered in (\d+)% of cases, and the ungated", 1, lambda: semi(1.0), 0.5),
    ("pilot chew ev/min", r"fired " + NUM + r" times per minute on chew-only", 1, lambda: pilot("chew_events_per_min"), 0.05),
    ("pilot swallow ev/min", r"chew-only and " + NUM + r" on swallow-only", 1, lambda: pilot("swal_events_per_min"), 0.05),
    ("PSE duration median", r"PSEs lasted " + NUM + r" \[", 1, lambda: events("duration_s"), 0.005),
    ("PSE duration Q1", r"PSEs lasted [\d.]+ \[" + NUM, 1, lambda: events_q("duration_s", .25), 0.005),
    ("PSE duration Q3", r"PSEs lasted [\d.]+ \[[\d.]+-" + NUM, 1, lambda: events_q("duration_s", .75), 0.005),
    ("PSE subpeaks median", r"s with (\d+) \[\d+-\d+\] sub-peaks", 1, lambda: events("n_subpeaks"), 0),
    ("PSE piecemeal %", r"sub-peaks \((\d+)% multiple", 1, lambda: 100 * float((_csv("swallow_events.csv").n_subpeaks >= 2).mean()), 0.5),
    # sequence metrics, coupling, within-episode
    ("first bout median", r"The first bout lasted (\d+) \[", 1, lambda: master("first_bout_s"), 0.5),
    ("first bout cycles median", r"s and held (\d+) \[\d+-\d+\] cycles", 1, lambda: master("cycles_first_bout"), 0.5),
    ("cycles per PSE median", r"chewed (\d+) \[\d+-\d+\] cycles per PSE", 1, lambda: master("chews_per_swallow", "median", True), 0.5),
    ("coupling rho", r"work rates were correlated \(ρ=" + NUM, 1, lambda: coup("r"), 0.005),
    ("coupling CI lo", r"correlated \(ρ=[\d.]+, 95% CI " + NUM + r" to", 1, lambda: coup("lo"), 0.005),
    ("coupling CI hi", r"correlated \(ρ=[\d.]+, 95% CI -?[\d.]+ to " + NUM, 1, lambda: coup("hi"), 0.005),
    ("coupling pFDR", r"to -?[\d.]+, pFDR[=<]" + NUM + r", n=", 1, lambda: coup("p_fdr"), 0.0005),
    ("coupling n", r"pFDR[=<][\d.]+, n=(\d+)\)", 1, lambda: coup("n"), 0),
    ("partial all rho", r"index, age and gender \(ρ=" + NUM, 1, lambda: partial("bmi+age+sex", "r"), 0.005),
    ("partial all p", r"index, age and gender \(ρ=[\d.]+, p[=<]" + NUM, 1, lambda: partial("bmi+age+sex", "p"), 0.0005),
    ("partial fat rho", r"body-fat percentage alone \(ρ=" + NUM, 1, lambda: partial("fat_pct", "r"), 0.005),
    ("partial fat p", r"body-fat percentage alone \(ρ=[\d.]+, p[=<]" + NUM, 1, lambda: partial("fat_pct", "p"), 0.0005),
    ("count rho", r"PSE counts were not correlated \(ρ=" + NUM, 1, lambda: coup_cnt("r"), 0.005),
    ("count pFDR", r"PSE counts were not correlated \(ρ=-?[\d.]+, pFDR[=<]" + NUM, 1, lambda: coup_cnt("p_fdr"), 0.0005),
    ("cycles n", r"Across (\d+) chewing cycles", 1, lambda: float(_csv("CYC_within_sequence.csv").n_cycles.max()), 0),
    ("rise beta", r"rise time \(β=" + NUM, 1, lambda: cyc("rise_time_s", "beta_per_sd"), 0.0005),
    ("rise CI lo", r"rise time \(β=-?[\d.]+, " + NUM + r" to", 1, lambda: cyc("rise_time_s", "ci_lo"), 0.0005),
    ("rise CI hi", r"rise time \(β=-?[\d.]+, -?[\d.]+ to " + NUM, 1, lambda: cyc("rise_time_s", "ci_hi"), 0.0005),
    ("duration beta", r"burst duration \(β=" + NUM, 1, lambda: cyc("duration_s", "beta_per_sd"), 0.0005),
    ("peak beta", r"peak amplitude \(β=" + NUM, 1, lambda: cyc("peak", "beta_per_sd"), 0.0005),
    ("rate beta", r"instantaneous rate \(β=" + NUM, 1, lambda: cyc("inst_rate_hz", "beta_per_sd"), 0.0005),
    ("sig max pFDR", r"pFDR at most " + NUM, 1, cyc_sig_max_pfdr, 0.0005),
    ("area beta", r"whereas area \(β=" + NUM, 1, lambda: cyc("area", "beta_per_sd"), 0.0005),
    ("area pFDR", r"whereas area \(β=-?[\d.]+, pFDR[=<]" + NUM, 1, lambda: cyc("area", "p_fdr"), 0.0005),
    ("ICC lo", r"intraclass correlations of " + NUM + r"-", 1, lambda: float(_csv("CYC_within_sequence.csv").icc.min()), 0.005),
    ("ICC hi", r"intraclass correlations of [\d.]+-" + NUM, 1, lambda: float(_csv("CYC_within_sequence.csv").icc.max()), 0.005),
    ("event-level min pFDR", r"all pFDR>" + NUM, 1, lambda: float(_csv("EV_within_meal.csv").p_fdr.min()), 0.001),
    ("selection bias min p", r"all p>" + NUM + r"; (?:Supporting|Additional)", 1, lambda: float(_csv("CONF_selection_bias.csv").p.min()), 0.001),
    # discussion
    ("discussion boutend 10 s %", r"within 10 s in (\d+)% of cases against \d+% by chance", 1, lambda: pc("boutend", 10, "precision", 100), 0.5),
    ("discussion boutend chance 10 s %", r"within 10 s in \d+% of cases against (\d+)% by chance", 1, lambda: pc("boutend", 10, "null_precision_mean", 100), 0.5),
]


# Claims of revision e that the JOR text of revisions f and g moved to the Supporting Information
# (S3, S5, S7, S9-S10, S13-S14) or dropped; the parked JNER manuscript still states them.
MOVED_TO_JNER = {
    "legacy vs cycles rho", "in-window null enr 5 s", "in-window null enr 10 s",
    # revision h: moved to the Supporting Information (S3, S5, S7, S8, S12) ...
    "legacy per s", "cycles per s", "merging Q1", "merging Q3", "floor >= 1 %", "chewing peak Hz", "coherence Q1", "coherence Q3",
    "phase median", "phase Q1", "phase Q3", "implied lag ms", "amplitude ratio", "amplitude ratio Q1", "amplitude ratio Q3",
    "cycle-wise r Q1", "cycle-wise r Q3", "cycle-wise r > 0.8 %", "candidates", "outside window %", "PSEs accepted",
    "participants with PSE", "abl cand enr", "abl cand p", "abl window enr", "abl pse enr", "in-window null enr 3 s",
    "in-window null p 3 s", "P(mark|no PSE) CI lo", "P(mark|no PSE) CI hi", "P(mark|PSE) CI lo", "P(mark|PSE) CI hi",
    "PSE risk ratio", "P(mark|no cand) %", "P(mark|cand) %", "cand fisher p", "cand GEE p", "pairs n", "pairs |end|",
    "pairs |pse|", "pairs pse closer %", "pairs wilcoxon p",
    # ... or reworded in the JOR text (checked there by the revision-h entries of CHECKS_JOR)
    "merging ratio", "eating-null enr 3 s", "coherence at peak", "time-domain lag ms", "cycle-wise r", "abl no-window max enr",
    "P(mark|no PSE) %", "P(mark|PSE) %", "PSE fisher p", "PSE GEE p",
    "subject bout ends median", "no-end participants", "all-ends participants", "pse prec 3 s %", "pse chance 3 s %",
    "pse enr 3 s", "pse prec 10 s %", "pse chance 10 s %", "pse enr 10 s", "pse recall 3 s %", "pse recall 10 s %",
    "coherence above surrogates %", "granger both %", "zero-PSE participants", "zero-PSE marks", "zero-PSE in-window marks",
    "abl cand rate", "abl window rate", "semi 1x %", "pilot chew ev/min", "pilot swallow ev/min", "PSE duration median",
    "PSE duration Q1", "PSE duration Q3", "PSE subpeaks median", "PSE piecemeal %", "first bout median",
    "first bout cycles median", "cycles per PSE median", "coupling rho", "coupling CI lo", "coupling CI hi", "coupling pFDR",
    "coupling n", "partial all rho", "partial all p", "partial fat rho", "partial fat p", "count rho", "count pFDR",
    "cycles n", "rise beta", "rise CI lo", "rise CI hi", "duration beta", "peak beta", "rate beta", "sig max pFDR",
    "area beta", "area pFDR", "ICC lo", "ICC hi", "event-level min pFDR", "selection bias min p",
    "discussion boutend 10 s %", "discussion boutend chance 10 s %"}
CHECKS_JNER_MOVED = [c for c in CHECKS if c[0] in MOVED_TO_JNER]
CHECKS = [c for c in CHECKS if c[0] not in MOVED_TO_JNER]
assert len(CHECKS_JNER_MOVED) == len(MOVED_TO_JNER)


def rg(det, tol, col, scale=1.0):
    v = _cell(_csv("RG_concordance.csv"), {"detector": det, "tol_s": float(tol)}, col)
    return None if v is None else v * scale


def rg_eat(det, tol, col):
    return _cell(_csv("RG_concordance_eating.csv"), {"detector": det, "tol_s": float(tol)}, col)


def rgs(col, scale=1.0):
    return _first("RG_summary.csv", col, scale)


def rg_sens(fn):
    df = _csv("RG_sensitivity.csv")
    return float(getattr(df[(df.tol_s == 3.0) & (df.detector == "gaps")].enrichment, fn)())


def sub(det, fn, col="enrichment"):
    df = _csv("SUB_concordance.csv")
    return float(getattr(df[(df.tol_s == 3.0) & (df.detector == det)][col], fn)())


def subseq(group, feature, col):
    return _cell(_csv("SUB_sequence.csv"), {"group": group, "feature": feature}, col)


def dev(col):
    return _first("CYC_device_counts.csv", col)


def _yes_count(col):
    df = _csv("master_dataset.csv")
    s = df[col].dropna().astype(str).str.normalize("NFKD").str.encode("ascii", "ignore").str.decode("ascii").str.lower()
    return float(s.str.startswith("si").sum())


def _side_right():
    return float(_csv("master_dataset.csv").chew_side.astype(str).str.contains("destra").sum())


# claims of the JOR text added in revision f (rhythm gaps, subgroups, dashboard counts, oral status)
CHECKS_JOR = [
    ("abstract gaps prec 3 s %", r"Rhythm gaps had a mark within 3 s in (\d+)% versus", 1, lambda: rg("gaps", 3, "precision", 100), 0.5),
    ("abstract gaps chance 3 s %", r"Rhythm gaps had a mark within 3 s in \d+% versus (\d+)%", 1, lambda: rg("gaps", 3, "null_precision_mean", 100), 0.5),
    ("abstract combined recall %", r"with the bout ends recovered (\d+)% of the marks \(chance", 1, lambda: rg("boutend_gaps", 3, "recall", 100), 0.5),
    ("abstract combined chance recall %", r"of the marks \(chance (\d+)%\)", 1, lambda: rg("boutend_gaps", 3, "null_recall_mean", 100), 0.5),
    ("dentures n", r"; (\d+) wore dentures", 1, lambda: _yes_count("dental_prosthesis"), 0),
    ("occlusion n", r"wore dentures, (\d+) reported missing teeth", 1, lambda: _yes_count("occlusion_problem"), 0),
    ("right chewers n", r"occlusion problems and (\d+) chewed mainly on the right", 1, _side_right, 0),
    ("dashboard rho peaks", r"agreed with the peak count \(ρ=" + NUM, 1, lambda: dev("rho_peaks_device"), 0.005),
    ("dashboard rho legacy", r"better than with the run count \(ρ=" + NUM, 1, lambda: dev("rho_legacy_device"), 0.005),
    ("window time %", r"the windows covered (\d+)% of the recording time", 1, lambda: pe("frac_time_in_windows", 100), 0.5),
    ("subgroup boutend enr min", r"×" + NUM + r"-[\d.]+ within every questionnaire subgroup", 1, lambda: sub("boutend", "min"), 0.005),
    ("subgroup boutend enr max", r"×[\d.]+-" + NUM + r" within every questionnaire subgroup", 1, lambda: sub("boutend", "max"), 0.005),
    ("subgroup boutend p max", r"questionnaire subgroup \(all p≤" + NUM, 1, lambda: sub("boutend", "max", "p_value"), 0.0005),
    ("dip rate marks", r"after a mark the rate was " + NUM + r" cycles", 1, lambda: rgs("dip_rate_marks"), 0.005),
    ("dip rate random", r"per second against " + NUM + r" around random times", 1, lambda: rgs("dip_rate_random"), 0.005),
    ("dip ratio", r"\(ratio " + NUM + r", 95% CI", 1, lambda: rgs("dip_ratio"), 0.005),
    ("dip ratio lo", r"\(ratio [\d.]+, 95% CI " + NUM + r"-", 1, lambda: rgs("dip_ratio_lo"), 0.005),
    ("dip ratio hi", r"\(ratio [\d.]+, 95% CI [\d.]+-" + NUM + r";", 1, lambda: rgs("dip_ratio_hi"), 0.005),
    ("dip lower %", r"lower in (\d+)% of \d+ participants", 1, lambda: rgs("dip_subj_lower", 100), 0.5),
    ("dip participants", r"lower in \d+% of (\d+) participants", 1, lambda: rgs("profile_subjects"), 0),
    ("dip p", r"of \d+ participants, p[=<]" + NUM, 1, lambda: rgs("dip_wilcoxon_p"), 0.0005),
    ("gaps n", r"The (\d+) rhythm gaps", 1, lambda: rgs("n_gaps"), 0),
    ("gaps per min", r"rhythm gaps \(" + NUM + r" per minute of chewing", 1, lambda: rgs("gaps_per_min_chewing"), 0.05),
    ("gaps participants", r"per minute of chewing, in (\d+) participants", 1, lambda: rgs("subj_with_gap"), 0),
    ("gap duration", r"participants; median " + NUM + r" s\)", 1, lambda: rgs("gap_s_median"), 0.05),
    ("gaps prec 3 s %", r"\) had a mark within 3 s in (\d+)% of cases", 1, lambda: rg("gaps", 3, "precision", 100), 0.5),
    ("gaps chance 3 s %", r"\) had a mark within 3 s in \d+% of cases against (\d+)% by chance", 1, lambda: rg("gaps", 3, "null_precision_mean", 100), 0.5),
    ("gaps enr 3 s", r"by chance \(×" + NUM + r", p[=<][\d.]+\) and recovered", 1, lambda: rg("gaps", 3, "enrichment"), 0.005),
    ("gaps p 3 s", r"by chance \(×[\d.]+, p[=<]" + NUM + r"\) and recovered", 1, lambda: rg("gaps", 3, "p_value"), 0.0005),
    ("gaps recall 3 s %", r"\) and recovered (\d+)% of the marks; with the bout ends", 1, lambda: rg("gaps", 3, "recall", 100), 0.5),
    ("combined recall 3 s %", r"with the bout ends they recovered (\d+)% against", 1, lambda: rg("boutend_gaps", 3, "recall", 100), 0.5),
    ("combined chance recall 3 s %", r"they recovered \d+% against (\d+)% by chance", 1, lambda: rg("boutend_gaps", 3, "null_recall_mean", 100), 0.5),
    ("gaps eating enr", r"enrichment of the gaps was ×" + NUM + r" against the eating-period null", 1, lambda: rg_eat("gaps", 3, "enrichment"), 0.005),
    ("gaps sens min", r"eating-period null, ×" + NUM + r"-[\d.]+ for thresholds", 1, lambda: rg_sens("min"), 0.005),
    ("gaps sens max", r"eating-period null, ×[\d.]+-" + NUM + r" for thresholds", 1, lambda: rg_sens("max"), 0.005),
    ("gaps subgroup min", r"median interval and ×" + NUM + r"-[\d.]+ within the subgroups", 1, lambda: sub("gaps", "min"), 0.005),
    ("gaps subgroup max", r"median interval and ×[\d.]+-" + NUM + r" within the subgroups", 1, lambda: sub("gaps", "max"), 0.005),
    ("gaps submental p", r"gaps with and without a mark \(p=" + NUM, 1, lambda: rgs("sub_subj_wilcoxon_p"), 0.0005),
    ("dentures cycles per bout", r"chew(?:ed)? more cycles per bout \((\d+) against", 1, lambda: subseq("dent", "cycles_per_bout", "median_yes"), 0.5),
    ("no-dentures cycles per bout", r"chew(?:ed)? more cycles per bout \(\d+ against (\d+)\)", 1, lambda: subseq("dent", "cycles_per_bout", "median_no"), 0.5),
]


def cs(col, scale=1.0):
    return _first("CS_summary.csv", col, scale)


def csc(det, tol, col, scale=1.0):
    v = _cell(_csv("CS_concordance.csv"), {"detector": det, "tol_s": float(tol)}, col)
    return None if v is None else v * scale


def csb(det, col):
    return _cell(_csv("CS_bootstrap.csv"), {"detector": det}, col)


def cst(col, scale=1.0, rule="PSE in window"):
    v = _cell(_csv("CS_2x2.csv"), {"rule": rule}, col)
    return None if v is None else v * scale


def csr(col, metric="cycles_per_mark"):
    return _cell(_csv("CS_repeat.csv"), {"metric": metric}, col)


def csu(subset, col, det="boutend"):
    return _cell(_csv("CS_subsets.csv"), {"subset": subset, "detector": det}, col)


def csx(measure, col="median"):
    return _cell(_csv("CS_coactivation.csv"), {"measure": measure}, col)


def _seq_cohort():
    m = _csv("master_dataset.csv"); ps = _csv("PE_subject.csv")
    d = m.merge(ps[["ID", "n_marks"]], on="ID", how="left")
    d["cpm"] = d.chew_n / d.n_marks.where(d.n_marks > 0)
    return d


def cyc_per_mark(q):
    return float(_seq_cohort().cpm.quantile(q))


def cpb_cpm_rho():
    d = _seq_cohort()[["cpm", "cycles_per_bout"]].dropna()
    return float(d.cpm.corr(d.cycles_per_bout, method="spearman"))


def cpm_dental(what):
    """Chewing cycles per signalled swallow by dental status: Mann-Whitney p-values and the denture medians."""
    from scipy.stats import mannwhitneyu
    d = _seq_cohort(); out = {}
    for col in ("dental_prosthesis", "occlusion_problem", "dysphagia"):
        e = d[d[col].notna() & d.cpm.notna()]
        y = e[col].astype(str).str.normalize("NFKD").str.encode("ascii", "ignore").str.decode("ascii").str.lower().str.startswith("si").to_numpy(bool)
        out[col] = (float(mannwhitneyu(e.cpm[y], e.cpm[~y]).pvalue), float(e.cpm[y].median()), float(e.cpm[~y].median()))
    return {"min_p": min(v[0] for v in out.values()), "dent_y": out["dental_prosthesis"][1], "dent_n": out["dental_prosthesis"][2]}[what]


# revision h (refocus on the chewing pauses): claims of revisions f and g that left the JOR main text or were reworded
LEFT_JOR_H = {"abstract gaps prec 3 s %", "abstract gaps chance 3 s %", "abstract combined recall %",
              "abstract combined chance recall %", "dashboard rho peaks", "dashboard rho legacy", "gaps eating enr",
              "gaps submental p"}
CHECKS_JOR = [c for c in CHECKS_JOR if c[0] not in LEFT_JOR_H]

_S3 = r"Figure 3\) a bout end had a mark within 3 s in "
_SG = r"Rhythm gaps had a mark within 3 s in "
_SU = r"together recovered "
_PC = r"probability of a mark from "
CHECKS_JOR += [
    # abstract
    ("abstract cohort n", r"cross-sectional study (\d+) adults ate", 1, lambda: float(len(_csv("master_dataset.csv"))), 0),
    ("abstract session participants", r"in a confirmation session of (\d+) volunteers", 1, lambda: cs("n_participants"), 0),
    ("abstract rate dip %", r"chewing slowed by (\d+)% around the marks", 1, lambda: 100 * (1 - rgs("dip_ratio")), 0.5),
    ("abstract boutend prec %", r"A bout end had a mark within 3 s in (\d+)% of cases versus", 1, lambda: pc("boutend", 3, "precision", 100), 0.5),
    ("abstract boutend chance %", r"A bout end had a mark within 3 s in \d+% of cases versus (\d+)% by chance", 1, lambda: pc("boutend", 3, "null_precision_mean", 100), 0.5),
    ("abstract session boutend prec %", r"and in (\d+)% versus \d+% in the confirmation session", 1, lambda: csc("boutend", 3, "precision", 100), 0.5),
    ("abstract session boutend chance %", r"and in \d+% versus (\d+)% in the confirmation session", 1, lambda: csc("boutend", 3, "null_precision_mean", 100), 0.5),
    ("abstract session all participants", r"in the confirmation session, in all (\d+) participants", 1, lambda: cs("n_boutend_above_chance"), 0),
    ("abstract pauses recall %", r"together accounted for (\d+)% of the marks \(chance", 1, lambda: rg("boutend_gaps", 3, "recall", 100), 0.5),
    ("abstract pauses chance recall %", r"together accounted for \d+% of the marks \(chance (\d+)%\)", 1, lambda: rg("boutend_gaps", 3, "null_recall_mean", 100), 0.5),
    ("abstract session pauses recall %", r"\(chance \d+%\) and for (\d+)% \(\d+%\) in the confirmation session", 1, lambda: csc("boutend_gaps", 3, "recall", 100), 0.5),
    ("abstract session pauses chance recall %", r"\(chance \d+%\) and for \d+% \((\d+)%\) in the confirmation session", 1, lambda: csc("boutend_gaps", 3, "null_recall_mean", 100), 0.5),
    ("abstract ICC", r"\(intraclass correlation " + NUM + r"\)", 1, lambda: csr("icc1"), 0.005),
    ("abstract ICC participants", r"between the two recordings of (\w+) participants \(intraclass", 1, lambda: csr("n_participants"), 0),
    # methods
    ("session volunteers", r"For the confirmation session, (\d+) adult volunteers", 1, lambda: cs("n_participants"), 0),
    ("session recorded twice", r"in November 2026, (\w+) of them twice in succession", 1, lambda: cs("n_participants_two"), 0),
    ("session recordings (methods)", r"twice in succession \((\d+) recordings\)", 1, lambda: cs("n_recordings"), 0),
    # 3.1
    ("merging ratio (reworded)", r"merged a median of " + NUM + r" cycles into one", 1, lambda: legacy("ratio_median"), 0.05),
    ("cycles per signalled swallow", r"one every " + NUM + r" \[", 1, lambda: cyc_per_mark(.5), 0.05),
    ("cycles per signalled swallow Q1", r"one every [\d.]+ \[" + NUM + r"-", 1, lambda: cyc_per_mark(.25), 0.05),
    ("cycles per signalled swallow Q3", r"one every [\d.]+ \[[\d.]+-" + NUM + r"\] chewing cycles", 1, lambda: cyc_per_mark(.75), 0.05),
    # 3.2
    ("eating-null enr 3 s (reworded)", r"enrichment of the bout ends was ×" + NUM + r" against the eating-period null", 1,
     lambda: _cell(_csv("PE_boutend_concordance_eating.csv"), {"detector": "boutend", "tol_s": 3.0}, "enrichment"), 0.005),
    ("gaps eating enr (reworded)", r"that of the gaps was ×" + NUM + r" against the eating-period null", 1, lambda: rg_eat("gaps", 3, "enrichment"), 0.005),
    # 3.3 confirmation session
    ("session participants", r"In the confirmation session \((\d+) participants,", 1, lambda: cs("n_participants"), 0),
    ("session recordings", r"In the confirmation session \(\d+ participants, (\d+) recordings,", 1, lambda: cs("n_recordings"), 0),
    ("session marks", r"In the confirmation session \(\d+ participants, \d+ recordings, (\d+) marks; Figure 3\)", 1, lambda: cs("n_marks"), 0),
    ("session boutend prec 3 s %", _S3 + r"(\d+)% of cases against", 1, lambda: csc("boutend", 3, "precision", 100), 0.5),
    ("session boutend chance 3 s %", _S3 + r"\d+% of cases against (\d+)% by chance", 1, lambda: csc("boutend", 3, "null_precision_mean", 100), 0.5),
    ("session boutend enr 3 s", r"by chance \(×" + NUM + r"; 95% CI", 1, lambda: csc("boutend", 3, "enrichment"), 0.005),
    ("session boutend enr CI lo", r"by chance \(×[\d.]+; 95% CI " + NUM + r"-", 1, lambda: csb("boutend", "enrichment_lo"), 0.005),
    ("session boutend enr CI hi", r"by chance \(×[\d.]+; 95% CI [\d.]+-" + NUM + r"\), above chance", 1, lambda: csb("boutend", "enrichment_hi"), 0.005),
    ("session participants above chance", r"above chance in all (\d+) participants", 1, lambda: cs("n_boutend_above_chance"), 0),
    ("session participants with bout ends", r"above chance in all (\d+) participants", 1, lambda: cs("n_boutend_participants"), 0),
    ("session first recordings enr", r"the enrichment was ×" + NUM + r" on the first recordings alone", 1, lambda: csu("first", "enrichment"), 0.005),
    ("session second recordings enr", r"first recordings alone and ×" + NUM + r" on the", 1, lambda: csu("second", "enrichment"), 0.005),
    ("session second recordings n", r"alone and ×[\d.]+ on the (\w+) second recordings", 1, lambda: csu("second", "n_recordings"), 0),
    ("session second recordings p", r"second recordings \(p[=<]" + NUM + r"\)", 1, lambda: csu("second", "p_value"), 0.0005),
    ("session gaps prec 3 s %", _SG + r"(\d+)% against", 1, lambda: csc("gaps", 3, "precision", 100), 0.5),
    ("session gaps chance 3 s %", _SG + r"\d+% against (\d+)% \(×", 1, lambda: csc("gaps", 3, "null_precision_mean", 100), 0.5),
    ("session gaps enr 3 s", _SG + r"\d+% against \d+% \(×" + NUM + r";", 1, lambda: csc("gaps", 3, "enrichment"), 0.005),
    ("session gaps enr CI lo", _SG + r"\d+% against \d+% \(×[\d.]+; " + NUM + r"-", 1, lambda: csb("gaps", "enrichment_lo"), 0.005),
    ("session gaps enr CI hi", _SG + r"\d+% against \d+% \(×[\d.]+; [\d.]+-" + NUM + r"\)", 1, lambda: csb("gaps", "enrichment_hi"), 0.005),
    ("session pauses recall 3 s %", _SU + r"(\d+)% of the marks \(\d+-\d+%\) against", 1, lambda: csc("boutend_gaps", 3, "recall", 100), 0.5),
    ("session pauses recall CI lo", _SU + r"\d+% of the marks \((\d+)-\d+%\) against", 1, lambda: 100 * csb("boutend_gaps", "recall_lo"), 0.5),
    ("session pauses recall CI hi", _SU + r"\d+% of the marks \(\d+-(\d+)%\) against", 1, lambda: 100 * csb("boutend_gaps", "recall_hi"), 0.5),
    ("session pauses chance recall 3 s %", _SU + r"\d+% of the marks \(\d+-\d+%\) against (\d+)% by chance \(Table 2\)", 1, lambda: csc("boutend_gaps", 3, "null_recall_mean", 100), 0.5),
    ("session pause enr min", r"enrichment of the bout ends was ×" + NUM + r"-[\d.]+ with pauses of 2-4 s", 1,
     lambda: float(_csv("CS_pause_sensitivity.csv").query("tol_s == 3.0").enrichment.min()), 0.005),
    ("session pause enr max", r"enrichment of the bout ends was ×[\d.]+-" + NUM + r" with pauses of 2-4 s", 1,
     lambda: float(_csv("CS_pause_sensitivity.csv").query("tol_s == 3.0").enrichment.max()), 0.005),
    # 3.4 chewing cycles per swallow
    ("repeat participants", r"repeatability in the (\w+) participants recorded twice", 1, lambda: csr("n_participants"), 0),
    ("repeat difference %", r"signalled swallow differed by (\d+)% \(median\)", 1, lambda: csr("median_abs_diff_pct"), 0.5),
    ("repeat ICC", r"had an intraclass correlation of " + NUM, 1, lambda: csr("icc1"), 0.005),
    ("repeat ICC CI lo", r"intraclass correlation of -?[\d.]+ \(95% CI " + NUM + r"-", 1, lambda: csr("icc_lo"), 0.005),
    ("repeat ICC CI hi", r"intraclass correlation of -?[\d.]+ \(95% CI -?[\d.]+-" + NUM, 1, lambda: csr("icc_hi"), 0.005),
    ("repeat ICC cycles per bout", r"against " + NUM + r" for the cycles per bout", 1, lambda: csr("icc1", "cycles_per_bout"), 0.005),
    ("repeat ICC bout duration", r"and " + NUM + r" for the bout duration", 1, lambda: csr("icc1", "bout_dur_s"), 0.005),
    ("cycles per bout vs per swallow rho", r"only in part \(ρ=" + NUM + r" in the cohort", 1, cpb_cpm_rho, 0.005),
    ("session cycles per bout vs per swallow rho", r"in the cohort, " + NUM + r" in the confirmation session\)", 1,
     lambda: cs("rho_cycles_per_bout_vs_per_mark"), 0.005),
    ("cycles per swallow by dental status, min p", r"swallowing difficulty \(all p>" + NUM, 1, lambda: cpm_dental("min_p"), 0.001),
    ("cycles per swallow, dentures", r"all p>[\d.]+; dentures " + NUM + r" against", 1, lambda: cpm_dental("dent_y"), 0.05),
    ("cycles per swallow, no dentures", r"all p>[\d.]+; dentures [\d.]+ against " + NUM + r"\)", 1, lambda: cpm_dental("dent_n"), 0.05),
    # 3.5 submental channel
    ("coherence at peak (reworded)", r"\(coherence " + NUM + r" at the chewing frequency", 1, lambda: xt("coherence_median"), 0.005),
    ("time-domain lag ms (reworded)", r"at the chewing frequency; lag " + NUM + r" ms", 1, lambda: xt("lag_ms_median"), 0.5),
    ("cycle-wise r (reworded)", r"within-participant ρ=" + NUM + r"\)", 1, lambda: xt("r_cycle_median"), 0.005),
    ("session coherence", r"gave the same picture \(coherence " + NUM, 1, lambda: csx("coherence_at_peak"), 0.005),
    ("session lag ms", r"gave the same picture \(coherence [\d.]+, lag " + NUM + r" ms", 1, lambda: csx("lag_ms"), 0.5),
    ("pse prec 3 s % (reworded)", r"The PSE detector had a mark within 3 s in (\d+)% of cases", 1, lambda: rg("pse", 3, "precision", 100), 0.5),
    ("pse chance 3 s % (reworded)", r"The PSE detector had a mark within 3 s in \d+% of cases against (\d+)% by chance", 1, lambda: rg("pse", 3, "null_precision_mean", 100), 0.5),
    ("pse enr 3 s (reworded)", r"by chance \(×" + NUM + r"\) in the cohort", 1, lambda: rg("pse", 3, "enrichment"), 0.005),
    ("session pse prec 3 s %", r"in the cohort and in (\d+)% against", 1, lambda: csc("pse", 3, "precision", 100), 0.5),
    ("session pse chance 3 s %", r"in the cohort and in \d+% against (\d+)% \(×", 1, lambda: csc("pse", 3, "null_precision_mean", 100), 0.5),
    ("session pse enr 3 s", r"in the cohort and in \d+% against \d+% \(×" + NUM + r"\) in the confirmation session", 1, lambda: csc("pse", 3, "enrichment"), 0.005),
    ("pse recall 3 s % (reworded)", r"and recovered (\d+)% and \d+% of the marks, fewer", 1, lambda: rg("pse", 3, "recall", 100), 0.5),
    ("session pse recall 3 s %", r"and recovered \d+% and (\d+)% of the marks, fewer", 1, lambda: csc("pse", 3, "recall", 100), 0.5),
    ("abl no-window max enr (reworded)", r"without the bout-end window exceeded ×" + NUM, 1, abl_nowin_max, 0.005),
    ("P(mark|no PSE) % (reworded)", _PC + r"(\d+)% to \d+% in the cohort", 1, lambda: tt("PSE in window", "p_mark_given_norule", 100), 0.5),
    ("P(mark|PSE) % (reworded)", _PC + r"\d+% to (\d+)% in the cohort", 1, lambda: tt("PSE in window", "p_mark_given_rule", 100), 0.5),
    ("PSE fisher p (reworded)", r"in the cohort \(Fisher p[=<]" + NUM, 1, lambda: tt("PSE in window", "fisher_p"), 0.0005),
    ("PSE GEE p (reworded)", r"in the cohort \(Fisher p[=<][\d.]+, clustered p[=<]" + NUM + r"\)", 1, lambda: tt("PSE in window", "gee_p"), 0.0005),
    ("session P(mark|no PSE) %", r"and from (\d+)% to \d+% in the confirmation session", 1, lambda: cst("p_mark_given_norule", 100), 0.5),
    ("session P(mark|PSE) %", r"and from \d+% to (\d+)% in the confirmation session", 1, lambda: cst("p_mark_given_rule", 100), 0.5),
    ("session PSE fisher p", r"in the confirmation session \(p[=<]" + NUM + r" and", 1, lambda: cst("fisher_p"), 0.0005),
    ("session PSE GEE p", r"in the confirmation session \(p[=<][\d.]+ and p[=<]" + NUM + r"\)", 1, lambda: cst("gee_p"), 0.0005),
    # discussion
    ("discussion pauses recall %", r"accounted for (\d+)% and \d+% of the signalled swallows in the two samples", 1, lambda: rg("boutend_gaps", 3, "recall", 100), 0.5),
    ("discussion session pauses recall %", r"accounted for \d+% and (\d+)% of the signalled swallows in the two samples", 1, lambda: csc("boutend_gaps", 3, "recall", 100), 0.5),
    ("discussion pauses chance %", r"in the two samples, against (\d+)% and \d+% expected by chance", 1, lambda: rg("boutend_gaps", 3, "null_recall_mean", 100), 0.5),
    ("discussion session pauses chance %", r"in the two samples, against \d+% and (\d+)% expected by chance", 1, lambda: csc("boutend_gaps", 3, "null_recall_mean", 100), 0.5),
    ("discussion marks in bout %", r"(\d+)% of the signalled swallows occurred while chewing continued", 1, lambda: pe("frac_marks_in_bout", 100), 0.5),
    ("discussion rate dip %", r"around which the chewing rate fell by (\d+)%", 1, lambda: 100 * (1 - rgs("dip_ratio")), 0.5),
    ("discussion window offset median", r"followed the end of a bout by about a second \(median " + NUM + r" s\)", 1,
     lambda: pe("window_mark_offset_median"), 0.05),
    ("discussion cycles per swallow ICC", r"same participant \(intraclass correlation " + NUM + r"\)", 1, lambda: csr("icc1"), 0.005),
]


def plaus(group, col):
    return _cell(_csv("IV_plausibility_summary.csv"), {"metric": "mast_ratio_phase", "group": group}, col)


def sens_min():
    df = _csv("SENS_swallow_params.csv")
    if df is None:
        return None
    nd = df[~df.parameter.isin({"(default)", "min_pause_s", "adaptive_percentile"})]
    return float(nd.rank_corr_vs_default.min())


def sens_param_min(p):
    df = _csv("SENS_swallow_params.csv")
    return None if df is None else float(df[df.parameter == p].rank_corr_vs_default.min())


def pau(det, tol, col, scale=1.0):
    v = _cell(_csv("PE_pause_sensitivity.csv"), {"detector": det, "tol_s": float(tol)}, col)
    return None if v is None else v * scale


def eat(det, tol, col, scale=1.0):
    v = _cell(_csv("PE_boutend_concordance_eating.csv"), {"detector": det, "tol_s": float(tol)}, col)
    return None if v is None else v * scale


def _dysphagia_n():
    df = _csv("master_dataset.csv")
    s = df.dysphagia.dropna().astype(str).str.normalize("NFKD").str.encode("ascii", "ignore").str.decode("ascii").str.lower()
    return float(s.str.startswith("si").sum())


# extra claims of the JNER manuscript (run with --profile jner, in addition to CHECKS)
CHECKS_JNER = CHECKS_JNER_MOVED + [
    ("abstract marks n", r"Of (\d+) marks, \d+% fell during ongoing chewing", 1, lambda: pe("n_marks"), 0),
    ("abstract merging", r"merged a median of " + NUM + r" cycles into one", 1, lambda: legacy("ratio_median"), 0.05),
    ("eating-null enr 10 s", r"kept an enrichment of ×" + NUM + r" within 10 s", 1, lambda: eat("boutend", 10, "enrichment"), 0.005),
    ("pause 2 s bout ends", r"yielded (\d+) and \d+ bout ends", 1, lambda: pau("pause2", 3, "n_events"), 0),
    ("pause 4 s bout ends", r"yielded \d+ and (\d+) bout ends", 1, lambda: pau("pause4", 3, "n_events"), 0),
    ("pause 2 s precision %", r"precision proxies of (\d+)% and \d+% within 3 s", 1, lambda: pau("pause2", 3, "precision", 100), 0.5),
    ("pause 4 s precision %", r"precision proxies of \d+% and (\d+)% within 3 s", 1, lambda: pau("pause4", 3, "precision", 100), 0.5),
    ("bout end +2 s enr", r"\(×" + NUM + r" and ×[\d.]+ within 3 s\)", 1, lambda: pc("boutend_p2", 3, "enrichment"), 0.005),
    ("window centre enr", r"\(×[\d.]+ and ×" + NUM + r" within 3 s\)", 1, lambda: pc("boutend_mid", 3, "enrichment"), 0.005),
    ("union enr", r"on the bout end alone \(×" + NUM, 1, lambda: pc("boutend_or_pse", 3, "enrichment"), 0.005),
    ("net wilcoxon p", r"no net direction \(Wilcoxon p[=<]" + NUM, 1, lambda: dirs("net_wilcoxon_p"), 0.0005),
    ("semi 0.5 %", r"rose from (\d+)% \(95% CI", 1, lambda: semi(0.5), 0.5),
    ("semi 0.5 CI lo", r"rose from \d+% \(95% CI (\d+)-", 1, lambda: semi(0.5, "recall_ci_lo"), 0.5),
    ("semi 0.5 CI hi", r"rose from \d+% \(95% CI \d+-(\d+)\)", 1, lambda: semi(0.5, "recall_ci_hi"), 0.5),
    ("semi 2 %", r"chewing level to (\d+)% \(", 1, lambda: semi(2.0), 0.5),
    ("masseter ratio accepted", r"ratio to the preceding bout " + NUM + r" versus", 1, lambda: plaus("accepted", "median"), 0.005),
    ("masseter ratio rejected", r"ratio to the preceding bout [\d.]+ versus " + NUM, 1, lambda: plaus("rejected_in_window", "median"), 0.005),
    ("PSE sens min", r"stable to the detector parameters \(Spearman at least " + NUM, 1, sens_min, 0.005),
    ("PSE sens pause", r"except for the pause threshold \(" + NUM, 1, lambda: sens_param_min("min_pause_s"), 0.005),
    ("PSE sens percentile", r"adaptive-threshold percentile \(" + NUM, 1, lambda: sens_param_min("adaptive_percentile"), 0.005),
    ("dysphagia n", r"and (\d+) participants \(\d+%\) reported some swallowing difficulty", 1, _dysphagia_n, 0),
]


# ---------------------------------------------------------------- revision i: the rewrite ("Swallowing reorganises the
# chewing rhythm"); profile jor_i, the default. Values are recomputed from the tables of swallow_rhythm.py (SR_* cohort,
# SRS_* confirmation session), phase_end.py, confirmation.py and the cohort tables, and the parameters from the code.
def _srm(name):
    if str(BASE / "src") not in sys.path:
        sys.path.insert(0, str(BASE / "src"))
    import swallow_rhythm
    return getattr(swallow_rhythm, name)


def srm(name, i=None):
    v = _srm(name)
    return float(v if i is None else v[i])


def sr(metric, col, sample="SR"):
    return _cell(_csv(f"{sample}_summary.csv"), {"metric": metric}, col)


def sr_dir(metric, below=False, sample="SR"):
    """Participants with a lower (below=True) or higher value around the signals, counted from the per-participant
    pairs (SR_pairs.csv / SRS_pairs.csv); exact ties are counted in neither direction."""
    d = _csv(f"{sample}_pairs.csv")
    if d is None:
        return None
    d = d[d.metric == metric]
    diff = d.signal - d.reference
    return float((diff < 0).sum() if below else (diff > 0).sum())


def srs(metric, col):
    return sr(metric, col, "SRS")


def srs_dir(metric, below=False):
    return sr_dir(metric, below, "SRS")


def holm(which):
    ps = sorted([("h1", srs("interval_+0_vs_other", "p_greater")), ("h2", srs("masseter_closure", "p_greater"))],
                key=lambda x: x[1])
    out = {ps[0][0]: min(1.0, 2 * ps[0][1])}
    out[ps[1][0]] = min(1.0, max(out[ps[0][0]], ps[1][1]))
    return out[which]


def sr_recovery():
    p = _csv("SR_profile.csv")
    p = p[(p.measure == "cycle_peak") & (p.position > 0)].sort_values("position")
    ok = p[(p.signals_median - p.other_median).abs() <= 0.05]
    return float(ok.position.iloc[0]) if len(ok) else None


def sr_extra_s():
    return (sr("interval_+0_vs_other", "signals") - sr("interval_+0_vs_other", "reference")) / master("chew_freq_hz")


def sr_weaker_pct():
    return 100 * (1 - sr("cycle_peak_+1_vs_other", "signals") / sr("cycle_peak_+1_vs_other", "reference"))


def sess_part(col, q=0.5):
    r = _csv("CS_recordings.csv")
    return float(r.groupby("participant")[col].median().quantile(q))


def demo_sex(v):
    return float((_csv("master_dataset.csv").sex == v).sum())


def bs(k, col):
    return _cell(_csv("BS_summary.csv"), {"comparison": k}, col)


def bs_med(group, col):
    d = _csv("BS_bursts.csv")
    return None if d is None else float(d[d.group == group][col].median())


def ds(row, col):
    """SR_detector_sensitivity.csv: row 0 default detector, row 1 sensitive detector."""
    d = _csv("SR_detector_sensitivity.csv")
    return None if d is None else float(d.iloc[row][col])


def npk(lo):
    return _cell(_csv("SR_nextpeak_by_length.csv"), {"length_from": float(lo)}, "next_peak_median")


def li(lo, hi, col):
    return _cell(_csv("SR_long_intervals.csv"), {"length_from": float(lo), "length_to": float(hi)}, col)


def csd(col):
    return _first("CS_demographics.csv", col)


def demo_age(fn):
    return float(getattr(_csv("master_dataset.csv").age.dropna(), fn)())


_COH = lambda: float(len(_csv("master_dataset.csv")))
REUSE_I = {"recorded n", "cohort n", "minors", "no-metadata", "duration min", "duration max", "duration median", "fs min",
           "fs max", "session volunteers", "session recorded twice", "session recordings (methods)",
           "occlusion n", "right chewers n", "welch peak", "cycle vs welch rho", "cycle sens min", "merging ratio (reworded)",
           "marks total", "marks per min", "cycles per signalled swallow", "cycles per signalled swallow Q1",
           "cycles per signalled swallow Q3", "repeat ICC cycles per bout", "repeat ICC bout duration",
           "cycles per swallow by dental status, min p", "cycles per swallow, dentures", "cycles per swallow, no dentures",
           "dentures cycles per bout", "coherence at peak (reworded)", "time-domain lag ms (reworded)", "lag within 50 ms %"}
_A3 = r"; lower in (\d+) of \d+ participants for each channel; Supporting Information S5"
_A3S = r"\(descriptive; lower in (\d+) of \d+ participants for each channel\)"
_GATE = r"on which the detector is gated \("
CHECKS_JOR_I = [
    # abstract
    ("i abstract cohort n", r"cross-sectional study, (\d+) adults wore", 1, _COH, 0),
    ("i abstract session n", r"confirmation session of (\d+) volunteers", 1, lambda: cs("n_participants"), 0),
    ("i abstract in bout %", r"Of the signals, (\d+)% fell during chewing", 1, lambda: pe("frac_marks_in_bout", 100), 0.5),
    ("i abstract window %", r"fell during chewing and (\d+)% near the end of a bout", 1, lambda: pe("frac_marks_in_window", 100), 0.5),
    ("i abstract iv0", r"the interval containing a signal lasted " + NUM + r" times the median interval", 1, lambda: sr("interval_+0_vs_other", "signals"), 0.005),
    ("i abstract iv0 ref", r"\(other intervals " + NUM + r";", 1, lambda: sr("interval_+0_vs_other", "reference"), 0.005),
    ("i abstract iv0 dir", r"other intervals [\d.]+; longer in (\d+) of \d+ participants", 1, lambda: sr_dir("interval_+0_vs_other"), 0),
    ("i abstract iv0 n", r"other intervals [\d.]+; longer in \d+ of (\d+) participants", 1, lambda: sr("interval_+0_vs_other", "n_participants"), 0),
    ("i abstract pkp1", r"The next cycle was weaker \(" + NUM + r" against", 1, lambda: sr("cycle_peak_+1_vs_other", "signals"), 0.005),
    ("i abstract pkp1 ref", r"The next cycle was weaker \([\d.]+ against " + NUM + r" of the median peak\)", 1, lambda: sr("cycle_peak_+1_vs_other", "reference"), 0.005),
    ("i abstract H3 dir", r"H3 was confirmed \((\d+) of \d+, p", 1, lambda: srs_dir("cycle_peak_+1_vs_other", True), 0),
    ("i abstract H3 n", r"H3 was confirmed \(\d+ of (\d+), p", 1, lambda: srs("cycle_peak_+1_vs_other", "n_participants"), 0),
    ("i abstract H3 p", r"H3 was confirmed \(\d+ of \d+, p[=<]" + NUM, 1, lambda: srs("cycle_peak_+1_vs_other", "p_less"), 0.0005),
    ("i abstract H1 dir", r"met the pre-specified criterion \((\d+) of \d+ participants, p", 1, lambda: srs_dir("interval_+0_vs_other"), 0),
    ("i abstract H1 n", r"met the pre-specified criterion \(\d+ of (\d+) participants, p", 1, lambda: srs("interval_+0_vs_other", "n_participants"), 0),
    ("i abstract H1 p", r"met the pre-specified criterion \(\d+ of \d+ participants, p[=<]" + NUM, 1, lambda: srs("interval_+0_vs_other", "p_greater"), 0.0005),
    ("i abstract cycles per swallow", r"The chewing cycles per signalled swallow \(median " + NUM + r"\)", 1, lambda: cyc_per_mark(.5), 0.05),
    ("i abstract ICC", r"recorded twice in one sitting \(intraclass correlation " + NUM + r"\)", 1, lambda: csr("icc1"), 0.005),
    ("i abstract repeat participants", r"almost identical in the (\w+) participants recorded twice in one sitting", 1, lambda: csr("n_participants"), 0),
    ("i abstract low detector", r"participants; " + NUM + r" with a more sensitive detector\)", 1, lambda: ds(1, "interval0_signal"), 0.005),
    # methods: parameters of the frozen code
    ("i K", r"at least (\w+) chewing cycles of the same bout on either side of the inter-cycle interval", 1, lambda: srm("K"), 0),
    ("i profile intervals", r"The (\w+) intervals centred on that interval", 1, lambda: 2 * srm("K") + 1, 0),
    ("i profile peaks", r"and the (\w+) surrounding cycle peaks", 1, lambda: 2 * srm("K") + 2, 0),
    ("i pause min", r"pauses inside the bouts, defined as intervals of " + NUM + r"-", 1, lambda: srm("PAUSE_MIN"), 0),
    ("i pause max", r"pauses inside the bouts, defined as intervals of [\d.]+-" + NUM + r" times the median", 1, lambda: srm("PAUSE_MAX"), 0),
    ("i closure lo", r"averaged " + NUM + r"-[\d.]+ s after it \(closure\)", 1, lambda: srm("CLOSURE", 0), 0.001),
    ("i closure hi", r"averaged [\d.]+-" + NUM + r" s after it \(closure\)", 1, lambda: srm("CLOSURE", 1), 0.001),
    ("i silence lo", r"\(closure\) and " + NUM + r"-[\d.]+ s after", 1, lambda: srm("SILENCE", 0), 0.001),
    ("i silence hi", r"\(closure\) and [\d.]+-" + NUM + r" s after", 1, lambda: srm("SILENCE", 1), 0.001),
    ("i mark pre", r"pauses with a signal \(from " + NUM + r" s before the pause", 1, lambda: srm("MARK_PRE"), 0.001),
    ("i mark post", r"s before the pause to " + NUM + r" s after it\)", 1, lambda: srm("MARK_POST"), 0.001),
    ("i far", r"and pauses without one within " + NUM + r" s", 1, lambda: srm("FAR_S"), 0.001),
    ("i ML core", r"averaged both envelopes within " + NUM + r" s of the signals", 1, lambda: srm("ML_CORE"), 0.001),
    ("i H2 closure window (methods)", r"masseter envelope " + NUM + r"-[\d.]+ s after the last chewing peak is higher", 1, lambda: srm("CLOSURE", 0), 0.001),
    # 3.1
    ("i cohort n (results)", r"The cohort comprised (\d+) adults", 1, _COH, 0),
    ("i dentures n", r"Of these, (\d+) wore dentures", 1, lambda: _yes_count("dental_prosthesis"), 0),
    ("i women", r"The cohort comprised \d+ adults \((\d+) women, \d+ men;", 1, lambda: demo_sex("Donna"), 0),
    ("i men", r"The cohort comprised \d+ adults \(\d+ women, (\d+) men;", 1, lambda: demo_sex("Uomo"), 0),
    ("i age median", r"\d+ men; median age (\d+) years, range \d+-\d+\)\. Of these", 1, lambda: demo_age("median"), 0.5),
    ("i age min", r"median age \d+ years, range (\d+)-\d+\)\. Of these", 1, lambda: demo_age("min"), 0),
    ("i age max", r"median age \d+ years, range \d+-(\d+)\)\. Of these", 1, lambda: demo_age("max"), 0),
    ("i session women", r"adult volunteers \((\d+) women, \d+ men; median age", 1, lambda: csd("n_women"), 0),
    ("i session men", r"adult volunteers \(\d+ women, (\d+) men; median age", 1, lambda: csd("n_men"), 0),
    ("i session age median", r"men; median age " + NUM + r" years, range \d+-\d+\) were recorded", 1, lambda: csd("age_median"), 0.05),
    ("i session age min", r"years, range (\d+)-\d+\) were recorded", 1, lambda: csd("age_min"), 0),
    ("i session age max", r"years, range \d+-(\d+)\) were recorded", 1, lambda: csd("age_max"), 0),
    ("i bouts median", r"Each recording held (\d+) \[", 1, lambda: master("bout_n"), 0.5),
    ("i bout duration median", r"masticatory bouts of (\d+) \[", 1, lambda: master("bout_dur_s"), 0.5),
    ("i cycles per bout", r"s with (\d+) \[\d+-\d+\] chewing cycles, ", 1, lambda: master("cycles_per_bout"), 0.5),
    ("i cycles total", r"chewing cycles, (\d+) \[\d+-\d+\] cycles in all", 1, lambda: master("chew_n"), 0.5),
    ("i chew freq", r"cycles in all at " + NUM + r" \[", 1, lambda: master("chew_freq_hz"), 0.005),
    ("i chew freq Q1", r"cycles in all at [\d.]+ \[" + NUM, 1, lambda: master_q("chew_freq_hz", .25), 0.005),
    ("i chew freq Q3", r"cycles in all at [\d.]+ \[[\d.]+-" + NUM, 1, lambda: master_q("chew_freq_hz", .75), 0.005),
    # 3.2
    ("i in bout %", r"Two thirds of the signals \((\d+)%\)", 1, lambda: pe("frac_marks_in_bout", 100), 0.5),
    ("i window %", r"Another (\d+)% fell in the window from 1 s before to 8 s after the end of a bout", 1, lambda: pe("frac_marks_in_window", 100), 0.5),
    ("i window time %", r"These windows covered (\d+)% of the recording time", 1, lambda: pe("frac_time_in_windows", 100), 0.5),
    ("i elsewhere %", r"and (\d+)% fell elsewhere", 1, lambda: pe("frac_marks_elsewhere", 100), 0.5),
    ("i offset median", r"The signals near a bout end followed it by " + NUM + r" s \(median", 1, lambda: pe("window_mark_offset_median"), 0.05),
    ("i offset Q1", r"\(median; IQR " + NUM + r" to [\d.]+ s;", 1, lambda: pe("window_mark_offset_q1"), 0.05),
    ("i offset Q3", r"\(median; IQR [\d.]+ to " + NUM + r" s;", 1, lambda: pe("window_mark_offset_q3"), 0.05),
    ("i at or before end %", r"s; (\d+)% at or before it\)", 1, lambda: pe("frac_window_marks_at_or_before_end", 100), 0.5),
    ("i boutend prec", r"Of the bout ends, (\d+)% had a signal within 3 s before or after them", 1, lambda: pc("boutend", 3, "precision", 100), 0.5),
    ("i boutend chance", r"within 3 s before or after them, against (\d+)% expected by chance", 1, lambda: pc("boutend", 3, "null_precision_mean", 100), 0.5),
    ("i boutend enr", r"expected by chance \(×" + NUM + r", p", 1, lambda: pc("boutend", 3, "enrichment"), 0.005),
    ("i boutend p", r"expected by chance \(×[\d.]+, p[=<]" + NUM, 1, lambda: pc("boutend", 3, "p_value"), 0.0005),
    ("i subgroup enr min", r"including denture wearers \(×" + NUM + r"-", 1, lambda: sub("boutend", "min"), 0.005),
    ("i subgroup enr max", r"including denture wearers \(×[\d.]+-" + NUM, 1, lambda: sub("boutend", "max"), 0.005),
    ("i subgroup p max", r"all p≤" + NUM + r"; Supporting Information S6, S8", 1, lambda: sub("boutend", "max", "p_value"), 0.0005),
    # 3.3 the cycles around a swallow (cohort)
    ("i A1 participants", r"In (\d+) participants, \d+ signals fell inside a bout", 1, lambda: sr("interval_+0_vs_other", "n_participants"), 0),
    ("i A1 signals", r"In \d+ participants, (\d+) signals fell inside a bout", 1, lambda: sr("interval_+0_vs_other", "n_events"), 0),
    ("i A1 K (results)", r"signals fell inside a bout with at least (\w+) cycles of the same bout", 1, lambda: srm("K"), 0),
    ("i iv0", r"The interval that contained the signal lasted " + NUM + r" times", 1, lambda: sr("interval_+0_vs_other", "signals"), 0.005),
    ("i iv0 ref", r"The other intervals of the recording lasted " + NUM + r" times the median", 1, lambda: sr("interval_+0_vs_other", "reference"), 0.005),
    ("i iv0 dir", r"The containing interval was longer in (\d+) of the \d+ participants", 1, lambda: sr_dir("interval_+0_vs_other"), 0),
    ("i iv0 n", r"The containing interval was longer in \d+ of the (\d+) participants", 1, lambda: sr("interval_+0_vs_other", "n_participants"), 0),
    ("i iv0 p", r"of the \d+ participants \(p[=<]" + NUM + r"; Figure 2c", 1, lambda: sr("interval_+0_vs_other", "p"), 0.0005),
    ("i iv0 vs random time", r"was still longer \(" + NUM + r" against", 1, lambda: sr("interval_+0_vs_random_time", "signals"), 0.005),
    ("i random time ref", r"was still longer \([\d.]+ against " + NUM + r";", 1, lambda: sr("interval_+0_vs_random_time", "reference"), 0.005),
    ("i random time dir", r"was still longer \([\d.]+ against [\d.]+; longer in (\d+) participants\)", 1, lambda: sr_dir("interval_+0_vs_random_time"), 0),
    ("i low detector iv0", r"the containing interval lasted " + NUM + r" times the median, against [\d.]+, and was longer in \d+ of \d+ participants \(Supporting", 1, lambda: ds(1, "interval0_signal"), 0.005),
    ("i low detector ref", r"the containing interval lasted [\d.]+ times the median, against " + NUM + r", and was longer in \d+ of \d+ participants \(Supporting", 1, lambda: ds(1, "interval0_other"), 0.005),
    ("i low detector dir", r"and was longer in (\d+) of \d+ participants \(Supporting Information S5\)\. Part", 1, lambda: ds(1, "n_longer"), 0),
    ("i low detector n", r"and was longer in \d+ of (\d+) participants \(Supporting Information S5\)\. Part", 1, lambda: ds(1, "n_participants"), 0),
    ("i ivm1", r"The interval before the signal lasted " + NUM + r" times the median", 1, lambda: sr("interval_-1_vs_other", "signals"), 0.005),
    ("i ivm1 dir", r"The interval before the signal lasted [\d.]+ times the median \(longer in (\d+) participants\)", 1, lambda: sr_dir("interval_-1_vs_other"), 0),
    ("i ivp1", r"and the interval after it lasted " + NUM + r" times the median \(", 1, lambda: sr("interval_+1_vs_other", "signals"), 0.005),
    ("i ivp1 dir", r"and the interval after it lasted [\d.]+ times the median \((\d+) participants\)", 1, lambda: sr_dir("interval_+1_vs_other"), 0),
    ("i pkm2", r"The last two cycles before the signal reached " + NUM + r" and", 1, lambda: sr("cycle_peak_-2_vs_other", "signals"), 0.005),
    ("i pkm1", r"The last two cycles before the signal reached [\d.]+ and " + NUM + r" of the median", 1, lambda: sr("cycle_peak_-1_vs_other", "signals"), 0.005),
    ("i pkm ref", r"of the median cycle peak, against " + NUM + r" for the other cycles", 1, lambda: sr("cycle_peak_-1_vs_other", "reference"), 0.005),
    ("i pkm2 ref", r"of the median cycle peak, against " + NUM + r" for the other cycles", 1, lambda: sr("cycle_peak_-2_vs_other", "reference"), 0.005),
    ("i pkp1", r"The first cycle after the signal reached " + NUM + r", against", 1, lambda: sr("cycle_peak_+1_vs_other", "signals"), 0.005),
    ("i pkp1 ref", r"The first cycle after the signal reached [\d.]+, against " + NUM + r", and was weaker", 1, lambda: sr("cycle_peak_+1_vs_other", "reference"), 0.005),
    ("i pkp1 dir", r"reached [\d.]+, against [\d.]+, and was weaker in (\d+) of \d+ participants \(p", 1, lambda: sr_dir("cycle_peak_+1_vs_other", True), 0),
    ("i pkp1 n", r"reached [\d.]+, against [\d.]+, and was weaker in \d+ of (\d+) participants \(p", 1, lambda: sr("cycle_peak_+1_vs_other", "n_participants"), 0),
    ("i pkp1 p", r"weaker in \d+ of \d+ participants \(p[=<]" + NUM + r"\)\. Strength", 1, lambda: sr("cycle_peak_+1_vs_other", "p"), 0.0005),
    ("i recovery cycle", r"Strength recovered by the (\w+) cycle", 1, sr_recovery, 0),
    ("i next peak 0.8-1.2", r"Its peak was " + NUM + r" of the median after intervals of 0\.8-1\.2", 1, lambda: npk(0.8), 0.005),
    ("i next peak 2-3", r"after intervals of 0\.8-1\.2 times the median, " + NUM + r" after intervals of 2-3 times", 1, lambda: npk(2.0), 0.005),
    ("i next peak 3-5", r"after intervals of 2-3 times and " + NUM + r" after intervals of 3-5 times", 1, lambda: npk(3.0), 0.005),
    ("i long with signal", r"not clearly weaker than after one without a signal \(" + NUM + r" against", 1, lambda: li(2.0, 5.0, "next_peak_signal"), 0.005),
    ("i long without", r"not clearly weaker than after one without a signal \([\d.]+ against " + NUM + r";", 1, lambda: li(2.0, 5.0, "next_peak_no_signal"), 0.005),
    ("i long n", r"without a signal \([\d.]+ against [\d.]+; (\d+) participants, p", 1, lambda: li(2.0, 5.0, "n_participants"), 0),
    ("i long p", r"without a signal \([\d.]+ against [\d.]+; \d+ participants, p[=<]" + NUM, 1, lambda: li(2.0, 5.0, "p"), 0.0005),
    ("i long length signal", r"the intervals with a signal were longer \(" + NUM + r" against", 1, lambda: li(2.0, 5.0, "length_signal"), 0.005),
    ("i long length without", r"the intervals with a signal were longer \([\d.]+ against " + NUM + r" times the median\)", 1, lambda: li(2.0, 5.0, "length_no_signal"), 0.005),
    ("i matched length signal", r"where the lengths were closer \(" + NUM + r" against", 1, lambda: li(2.0, 3.5, "length_signal"), 0.005),
    ("i matched length without", r"where the lengths were closer \([\d.]+ against " + NUM + r"\)", 1, lambda: li(2.0, 3.5, "length_no_signal"), 0.005),
    ("i matched with signal", r"the cycle after a signal was weaker \(" + NUM + r" against", 1, lambda: li(2.0, 3.5, "next_peak_signal"), 0.005),
    ("i matched without", r"the cycle after a signal was weaker \([\d.]+ against " + NUM + r";", 1, lambda: li(2.0, 3.5, "next_peak_no_signal"), 0.005),
    ("i matched dir", r"the cycle after a signal was weaker \([\d.]+ against [\d.]+; (\d+) of \d+ participants", 1, lambda: li(2.0, 3.5, "n_weaker_with_signal"), 0),
    ("i matched n", r"the cycle after a signal was weaker \([\d.]+ against [\d.]+; \d+ of (\d+) participants", 1, lambda: li(2.0, 3.5, "n_participants"), 0),
    ("i matched p", r"the cycle after a signal was weaker \([\d.]+ against [\d.]+; \d+ of \d+ participants, p[=<]" + NUM, 1, lambda: li(2.0, 3.5, "p"), 0.0005),
    ("i closure window (results)", r"the masseter envelope " + NUM + r"-[\d.]+ s after the last chewing peak was higher", 1, lambda: srm("CLOSURE", 0), 0.001),
    ("i close", r"when the pause contained a signal \(" + NUM + r" against", 1, lambda: sr("masseter_closure", "signals"), 0.005),
    ("i close ref", r"when the pause contained a signal \([\d.]+ against " + NUM + r" of the bout", 1, lambda: sr("masseter_closure", "reference"), 0.005),
    ("i close dir", r"95th percentile; (\d+) of the \d+ participants with both kinds of pause", 1, lambda: sr_dir("masseter_closure"), 0),
    ("i close n", r"95th percentile; \d+ of the (\d+) participants with both kinds of pause", 1, lambda: sr("masseter_closure", "n_participants"), 0),
    ("i close p", r"both kinds of pause, p[=<]" + NUM + r"; Figure 2e", 1, lambda: sr("masseter_closure", "p"), 0.0005),
    ("i dclose", r"The submental envelope showed the same difference \(" + NUM, 1, lambda: sr("submental_closure", "signals"), 0.005),
    ("i dclose ref", r"The submental envelope showed the same difference \([\d.]+ against " + NUM + r"\)", 1, lambda: sr("submental_closure", "reference"), 0.005),
    ("i ML core (results)", r"Within " + NUM + r" s of a signal, both envelopes were lower than at random times of the meal", 1, lambda: srm("ML_CORE"), 0.001),
    ("i A3 masseter", r"\(masseter " + NUM + r" against [\d.]+, submental", 1, lambda: sr("masseter_within_1.5s", "signals"), 0.005),
    ("i A3 masseter ref", r"\(masseter [\d.]+ against " + NUM + r", submental", 1, lambda: sr("masseter_within_1.5s", "reference"), 0.005),
    ("i A3 submental", r", submental " + NUM + r" against [\d.]+; lower in", 1, lambda: sr("submental_within_1.5s", "signals"), 0.005),
    ("i A3 submental ref", r", submental [\d.]+ against " + NUM + r"; lower in", 1, lambda: sr("submental_within_1.5s", "reference"), 0.005),
    ("i A3 dir masseter", _A3, 1, lambda: sr_dir("masseter_within_1.5s", True), 0),
    ("i A3 dir submental", _A3, 1, lambda: sr_dir("submental_within_1.5s", True), 0),
    ("i A3 n", r"; lower in \d+ of (\d+) participants for each channel; Supporting Information S5", 1, lambda: sr("masseter_within_1.5s", "n_participants"), 0),
    ("i gaps prec", r"more often than chance \((\d+)% against \d+%; Supporting Information S7\)", 1, lambda: rg("gaps", 3, "precision", 100), 0.5),
    ("i gaps chance", r"more often than chance \(\d+% against (\d+)%; Supporting Information S7\)", 1, lambda: rg("gaps", 3, "null_precision_mean", 100), 0.5),
    # 3.4 the confirmation session (pre-specified tests H1-H3)
    ("i session participants", r"In the confirmation session \((\d+) participants, \d+ recordings, \d+ signalled swallows", 1, lambda: cs("n_participants"), 0),
    ("i session recordings", r"In the confirmation session \(\d+ participants, (\d+) recordings", 1, lambda: cs("n_recordings"), 0),
    ("i session signals", r"\d+ recordings, (\d+) signalled swallows; Figure 3", 1, lambda: cs("n_marks"), 0),
    ("i session in bout %", r"Table 2\), (\d+)% of the signals fell during chewing", 1, lambda: cs("frac_marks_in_bout", 100), 0.5),
    ("i session window %", r"fell during chewing and (\d+)% near a bout end", 1, lambda: cs("frac_marks_in_window", 100), 0.5),
    ("i session offset", r"near a bout end, " + NUM + r" s after it \(median\)", 1, lambda: cs("window_mark_offset_median"), 0.05),
    ("i session offset vs cohort", r"later than in the cohort \(" + NUM + r" s\)", 1, lambda: pe("window_mark_offset_median"), 0.05),
    ("i H1 participants", r"later than in the cohort \([\d.]+ s\)\. (\w+) participants had signals inside a bout", 1, lambda: srs("interval_+0_vs_other", "n_participants"), 0),
    ("i H1 signals", r"on either side \((\d+) signals\)", 1, lambda: srs("interval_+0_vs_other", "n_events"), 0),
    ("i H2 participants", r"(\w+) participants had pauses both with and without a signal", 1, lambda: srs("masseter_closure", "n_participants"), 0),
    ("i H2 pauses", r"with and without a signal \((\d+) pauses with a signal\)", 1, lambda: srs("masseter_closure", "n_events"), 0),
    ("i H1 iv0", r"The interval containing the signal lasted " + NUM + r" times the median, against", 1, lambda: srs("interval_+0_vs_other", "signals"), 0.005),
    ("i H1 ref", r"times the median, against " + NUM + r", and was longer in", 1, lambda: srs("interval_+0_vs_other", "reference"), 0.005),
    ("i H1 dir", r"and was longer in (\d+) of \d+ participants \(one-sided", 1, lambda: srs_dir("interval_+0_vs_other"), 0),
    ("i H1 n", r"and was longer in \d+ of (\d+) participants \(one-sided", 1, lambda: srs("interval_+0_vs_other", "n_participants"), 0),
    ("i H1 p", r"participants \(one-sided p[=<]" + NUM + r"; Holm", 1, lambda: srs("interval_+0_vs_other", "p_greater"), 0.0005),
    ("i H1 Holm", r"; Holm p[=<]" + NUM + r"; Figure 3a", 1, lambda: holm("h1"), 0.0005),
    ("i session ivp3", r"The third interval after the signal was also long \(" + NUM + r" against", 1, lambda: srs("interval_+3_vs_other", "signals"), 0.005),
    ("i session ivp3 ref", r"was also long \([\d.]+ against " + NUM + r", longer in", 1, lambda: srs("interval_+3_vs_other", "reference"), 0.005),
    ("i session ivp3 dir", r"was also long \([\d.]+ against [\d.]+, longer in (\d+) of \d+ participants", 1, lambda: srs_dir("interval_+3_vs_other"), 0),
    ("i session ivp3 n", r"was also long \([\d.]+ against [\d.]+, longer in \d+ of (\d+) participants", 1, lambda: srs("interval_+3_vs_other", "n_participants"), 0),
    ("i H2 close", r"after the last chewing peak was " + NUM + r" at the start of pauses with a signal", 1, lambda: srs("masseter_closure", "signals"), 0.005),
    ("i H2 ref", r"pauses with a signal and " + NUM + r" at the start of pauses without one", 1, lambda: srs("masseter_closure", "reference"), 0.005),
    ("i H2 dir", r"pauses without one, higher in (\d+) of \d+ participants \(p", 1, lambda: srs_dir("masseter_closure"), 0),
    ("i H2 n", r"pauses without one, higher in \d+ of (\d+) participants \(p", 1, lambda: srs("masseter_closure", "n_participants"), 0),
    ("i H2 p", r"pauses without one, higher in \d+ of \d+ participants \(p[=<]" + NUM + r"; Figure 3b", 1, lambda: srs("masseter_closure", "p_greater"), 0.0005),
    ("i H3 pkp1", r"after the signal reached " + NUM + r" of the median cycle peak, against", 1, lambda: srs("cycle_peak_+1_vs_other", "signals"), 0.005),
    ("i H3 ref", r"of the median cycle peak, against " + NUM + r", and was weaker in", 1, lambda: srs("cycle_peak_+1_vs_other", "reference"), 0.005),
    ("i H3 dir", r"of the median cycle peak, against [\d.]+, and was weaker in (\d+) of \d+ participants", 1, lambda: srs_dir("cycle_peak_+1_vs_other", True), 0),
    ("i H3 n", r"of the median cycle peak, against [\d.]+, and was weaker in \d+ of (\d+) participants", 1, lambda: srs("cycle_peak_+1_vs_other", "n_participants"), 0),
    ("i H3 p", r"weaker in \d+ of \d+ participants \(p[=<]" + NUM + r"; Figure 3c", 1, lambda: srs("cycle_peak_+1_vs_other", "p_less"), 0.0005),
    ("i session boutend prec", r"parameters of the cohort, (\d+)% of the bout ends had a signal within 3 s", 1, lambda: csc("boutend", 3, "precision", 100), 0.5),
    ("i session boutend chance", r"of the bout ends had a signal within 3 s, against (\d+)% by chance", 1, lambda: csc("boutend", 3, "null_precision_mean", 100), 0.5),
    ("i session boutend enr", r"by chance \(×" + NUM + r"; 95% CI", 1, lambda: csc("boutend", 3, "enrichment"), 0.005),
    ("i session boutend CI lo", r"by chance \(×[\d.]+; 95% CI " + NUM + r"-", 1, lambda: csb("boutend", "enrichment_lo"), 0.005),
    ("i session boutend CI hi", r"by chance \(×[\d.]+; 95% CI [\d.]+-" + NUM + r"\), and each of the", 1, lambda: csb("boutend", "enrichment_hi"), 0.005),
    ("i session above chance", r"and each of the (\d+) participants was above chance", 1, lambda: cs("n_boutend_above_chance"), 0),
    ("i session bout-end participants", r"and each of the (\d+) participants was above chance", 1, lambda: cs("n_boutend_participants"), 0),
    ("i session ML core", r"Within " + NUM + r" s of a signal, both envelopes were again lower", 1, lambda: srm("ML_CORE"), 0.001),
    ("i session A3 dir masseter", _A3S, 1, lambda: srs_dir("masseter_within_1.5s", True), 0),
    ("i session A3 dir submental", _A3S, 1, lambda: srs_dir("submental_within_1.5s", True), 0),
    ("i session A3 n", r"\(descriptive; lower in \d+ of (\d+) participants", 1, lambda: srs("masseter_within_1.5s", "n_participants"), 0),
    # 3.5 chewing cycles per swallow
    ("i cpm cohort", r"The participants of the cohort performed " + NUM + r" \[", 1, lambda: cyc_per_mark(.5), 0.05),
    ("i cpm cohort Q1", r"cohort performed [\d.]+ \[" + NUM + r"-", 1, lambda: cyc_per_mark(.25), 0.05),
    ("i cpm cohort Q3", r"cohort performed [\d.]+ \[[\d.]+-" + NUM + r"\]", 1, lambda: cyc_per_mark(.75), 0.05),
    ("i cpm session", r"those of the confirmation session performed " + NUM + r" \[", 1, lambda: sess_part("cycles_per_mark"), 0.05),
    ("i cpm session Q1", r"those of the confirmation session performed [\d.]+ \[" + NUM + r"-", 1, lambda: sess_part("cycles_per_mark", .25), 0.05),
    ("i cpm session Q3", r"those of the confirmation session performed [\d.]+ \[[\d.]+-" + NUM + r"\] \(Figure 4a\)", 1, lambda: sess_part("cycles_per_mark", .75), 0.05),
    ("i repeat participants", r"In the (\w+) participants recorded twice", 1, lambda: csr("n_participants"), 0),
    ("i repeat difference %", r"this number differed by a median of (\d+)% between", 1, lambda: csr("median_abs_diff_pct"), 0.5),
    ("i repeat ICC", r"Its intraclass correlation was " + NUM + r" \(95% CI", 1, lambda: csr("icc1"), 0.005),
    ("i repeat ICC lo", r"Its intraclass correlation was [\d.]+ \(95% CI " + NUM + r"-", 1, lambda: csr("icc_lo"), 0.005),
    ("i repeat ICC hi", r"Its intraclass correlation was [\d.]+ \(95% CI [\d.]+-" + NUM + r"\)", 1, lambda: csr("icc_hi"), 0.005),
    ("i repeat spearman cpm", r"similar rank correlations \(Spearman " + NUM + r", ", 1, lambda: csr("spearman"), 0.005),
    ("i repeat spearman cpb", r"similar rank correlations \(Spearman [\d.]+, " + NUM + r" and", 1, lambda: csr("spearman", "cycles_per_bout"), 0.005),
    ("i repeat spearman bd", r"similar rank correlations \(Spearman [\d.]+, [\d.]+ and " + NUM + r";", 1, lambda: csr("spearman", "bout_dur_s"), 0.005),
    ("i no-dentures cycles per bout", r"more cycles per bout \(\d+ against (\d+);", 1, lambda: subseq("dent", "cycles_per_bout", "median_no"), 0.5),
    ("i dentures cycles per bout p", r"more cycles per bout \(\d+ against \d+; p[=<]" + NUM, 1, lambda: subseq("dent", "cycles_per_bout", "p_mwu"), 0.0005),
    ("i dentures cycles per bout age-adjusted p", r"their older age \(p[=<]" + NUM, 1, lambda: subseq("dent", "cycles_per_bout", "p_age_adjusted"), 0.0005),
    # 3.6 the submental channel
    ("i session coherence", r"The confirmation session gave the same result \(coherence " + NUM, 1, lambda: csx("coherence_at_peak"), 0.005),
    ("i session lag", r"The confirmation session gave the same result \(coherence [\d.]+, lag " + NUM + r" ms", 1, lambda: csx("lag_ms"), 0.5),
    ("i pse prec", r"Of the PSEs, (\d+)% had a signal within 3 s", 1, lambda: rg("pse", 3, "precision", 100), 0.5),
    ("i pse chance", r"Of the PSEs, \d+% had a signal within 3 s, against (\d+)% by chance, in the cohort", 1, lambda: rg("pse", 3, "null_precision_mean", 100), 0.5),
    ("i session pse prec", r"by chance, in the cohort, and (\d+)% against", 1, lambda: csc("pse", 3, "precision", 100), 0.5),
    ("i session pse chance", r"in the cohort, and \d+% against (\d+)% in the confirmation session", 1, lambda: csc("pse", 3, "null_precision_mean", 100), 0.5),
    ("i pse recall", r"The PSEs recovered (\d+)% and \d+% of the signals", 1, lambda: rg("pse", 3, "recall", 100), 0.5),
    ("i session pse recall", r"The PSEs recovered \d+% and (\d+)% of the signals", 1, lambda: csc("pse", 3, "recall", 100), 0.5),
    ("i boutend recall", _GATE + r"(\d+)% and \d+%\)", 1, lambda: pc("boutend", 3, "recall", 100), 0.5),
    ("i session boutend recall", _GATE + r"\d+% and (\d+)%\)", 1, lambda: csc("boutend", 3, "recall", 100), 0.5),
    ("i P(mark|no PSE)", r"\(from (\d+)% to \d+% and from", 1, lambda: tt("PSE in window", "p_mark_given_norule", 100), 0.5),
    ("i P(mark|PSE)", r"\(from \d+% to (\d+)% and from", 1, lambda: tt("PSE in window", "p_mark_given_rule", 100), 0.5),
    ("i session P(mark|no PSE)", r"and from (\d+)% to \d+%\), but the effect", 1, lambda: cst("p_mark_given_norule", 100), 0.5),
    ("i session P(mark|PSE)", r"and from \d+% to (\d+)%\), but the effect", 1, lambda: cst("p_mark_given_rule", 100), 0.5),
    # 3.6 the shape of the submental bursts (burst_shape.py)
    ("i bs swallow burst peak", r"median peak " + NUM + r" against [\d.]+ of the bout's", 1, lambda: bs_med("SW_END", "sub_peak"), 0.005),
    ("i bs chewing burst peak", r"median peak [\d.]+ against " + NUM + r" of the bout's", 1, lambda: bs_med("CHEW", "sub_peak"), 0.005),
    ("i bs swallow masseter", r"the masseter was silent \(" + NUM + r" against", 1, lambda: bs_med("SW_END", "mas_mean"), 0.005),
    ("i bs chewing masseter", r"the masseter was silent \([\d.]+ against " + NUM + r"\)", 1, lambda: bs_med("CHEW", "mas_mean"), 0.005),
    ("i bs C1", r"from all other bursts \(AUC " + NUM + r", 95% CI", 1, lambda: bs("C1", "auc"), 0.005),
    ("i bs C1 lo", r"from all other bursts \(AUC [\d.]+, 95% CI " + NUM + r"-", 1, lambda: bs("C1", "auc_lo"), 0.005),
    ("i bs C1 hi", r"from all other bursts \(AUC [\d.]+, 95% CI [\d.]+-" + NUM + r"\)", 1, lambda: bs("C1", "auc_hi"), 0.005),
    ("i bs C3", r"bout end without a signal \(AUC " + NUM + r", 95% CI", 1, lambda: bs("C3", "auc"), 0.005),
    ("i bs C3 lo", r"bout end without a signal \(AUC [\d.]+, 95% CI " + NUM + r"-", 1, lambda: bs("C3", "auc_lo"), 0.005),
    ("i bs C3 hi", r"bout end without a signal \(AUC [\d.]+, 95% CI [\d.]+-" + NUM + r"\)", 1, lambda: bs("C3", "auc_hi"), 0.005),
    ("i bs C4b", r"random times of chewing \(AUC " + NUM + r", 95% CI", 1, lambda: bs("C4b", "auc"), 0.005),
    ("i bs C4b lo", r"random times of chewing \(AUC [\d.]+, 95% CI " + NUM + r"-", 1, lambda: bs("C4b", "auc_lo"), 0.005),
    ("i bs C4b hi", r"random times of chewing \(AUC [\d.]+, 95% CI [\d.]+-" + NUM + r";", 1, lambda: bs("C4b", "auc_hi"), 0.005),
    # discussion
    ("i extra s", r"exceeded a typical interval by about " + NUM + r" s", 1, sr_extra_s, 0.05),
    ("i extra s, sensitive detector", r"or " + NUM + r" s with the more sensitive detector", 1, lambda: (ds(1, "interval0_signal") - ds(1, "interval0_other")) / master("chew_freq_hz"), 0.05),
    ("i discussion sensitive detector", r"or " + NUM + r" times with a more sensitive cycle detector", 1, lambda: ds(1, "interval0_signal"), 0.05),
    ("i session cycle-level participants", r"only (\w+) of its participants contributed to the cycle-level tests", 1, lambda: srs("interval_+0_vs_other", "n_participants"), 0),
    ("i strengths cohort n", r"a cohort of (\d+) adults recorded with a standardised protocol", 1, _COH, 0),
]


_WORDS = {w: i for i, w in enumerate("zero one two three four five six seven eight nine ten eleven twelve".split())}
_WORDS.update(first=1, second=2, third=3, fourth=4, fifth=5)
# the frozen revision-h text (chewing pauses) keeps its own profile, checked on the frozen copy of its main text
FROZEN_REV_H = BASE / "report" / "frozen_rev_h" / "JOR_Main_Text.docx"
PROFILES = {"jor_i": (DEFAULT_DOCX, lambda: [c for c in CHECKS + CHECKS_JOR if c[0] in REUSE_I] + CHECKS_JOR_I),
            "jor": (FROZEN_REV_H, lambda: CHECKS + CHECKS_JOR)}


def _num(raw):
    """A stated value: a number, or a small integer spelled out."""
    try:
        return float(raw)
    except ValueError:
        return float(_WORDS[raw.lower()])


def manuscript_text(docx_path):
    import docx
    d = docx.Document(str(docx_path))
    return "\n".join(p.text for p in d.paragraphs if p.text.strip())


def run(docx_path, profile="jor_i"):
    txt = manuscript_text(docx_path)
    rows, n_fail, n_missing = [], 0, 0
    checks = CHECKS + CHECKS_JNER if profile == "jner" else PROFILES[profile][1]()
    labels = [c[0] for c in checks]
    assert len(labels) == len(set(labels)), "duplicate check labels"
    for label, rgx, grp, fn, tol in checks:
        m = re.search(rgx, txt)
        raw = m.group(grp) if m else None
        less_than = greater_than = False
        if raw is not None:
            prev = txt[max(0, m.start(grp) - 1):m.start(grp)]
            less_than = prev == "<"
            greater_than = prev == ">"
        stated = _num(raw) if raw is not None else None
        try:
            computed = fn() if callable(fn) else None
        except Exception:
            computed = None
        if stated is None:
            status, n_missing = "CLAIM NOT FOUND", n_missing + 1
        elif computed is None:
            status, n_missing = "TABLE MISSING", n_missing + 1
        else:
            if less_than:
                ok = computed < stated
            elif greater_than:
                ok = computed > stated
            else:
                ok = abs(stated - computed) <= tol
            status = "ok" if ok else "*** MISMATCH ***"
            if not ok:
                n_fail += 1
        rows.append((label, "—" if stated is None else (("<" if less_than else ">" if greater_than else "") + f"{stated:g}"),
                     "—" if computed is None else f"{computed:.4g}",
                     "" if (stated is None or computed is None) else f"{stated - computed:+.3g}", status))
    w = max(len(r[0]) for r in rows)
    print(f"\nManuscript: {docx_path}\nTables:     {TABLES}\n")
    print(f"{'claim'.ljust(w)}  {'stated':>9}  {'computed':>9}  {'Δ':>8}  status")
    print("-" * (w + 42))
    for label, s, c, d, st in rows:
        print(f"{label.ljust(w)}  {s:>9}  {c:>9}  {d:>8}  {st}")
    print("-" * (w + 42))
    print(f"{len(rows)} checks: {len(rows) - n_fail - n_missing} ok, {n_fail} mismatch, {n_missing} unresolved")
    return n_fail + n_missing


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--regen", action="store_true", help="run the full pipeline first")
    ap.add_argument("--docx", default=None)
    ap.add_argument("--profile", default="jor_i", choices=["jor_i", "jor", "jner"],
                    help="jor_i: the rewritten JOR text (revision i, default); jor: the frozen revision-h text "
                         "(report/frozen_rev_h); jner: the parked JNER package")
    args = ap.parse_args()
    if args.profile == "jner":
        print("The JNER package is frozen at commit c853f00 (84-adult cohort; 175 checks passing there). "
              "Its tables are no longer regenerated: check out that commit to re-run this profile.")
        sys.exit(0)
    if args.docx is None:
        args.docx = str(PROFILES[args.profile][0])
    if args.regen:
        print("Regenerating pipeline outputs (this can take several minutes)...")
        sys.path.insert(0, str(BASE / "src"))
        import run_all
        run_all.main()
    sys.exit(1 if run(pathlib.Path(args.docx), args.profile) else 0)


if __name__ == "__main__":
    main()
