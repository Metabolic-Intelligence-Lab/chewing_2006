"""Confirmation session: the event sets of the article, with every parameter
unchanged, scored against the swallows signalled in an independent session.

In November 2026 adult volunteers who are not part of the 2025 cohort were
recorded with the same device and protocol (food sample, hand raise at each
swallow, key press of the operator logged with 1-s resolution); most of them
were recorded twice in succession (two repeated measures). Folder layout:

    validazione-groundtruth/<participant folder>/<name>-<trial>.txt
    validazione-groundtruth/<participant folder>/<name>-<trial>_phases.txt

Participants are coded P01.. by sorted folder name, so that no name reaches a
table or a figure. Everything is computed with the code of the main analysis
(official.py, chew_cycles.py, rhythm_gaps.py, ablation.py, phase_end.py):
no threshold was re-tuned on these recordings.

Differences from the cohort that the analysis has to handle:
  * the acquisition software kept storing samples after the operator stopped
    the log (up to several minutes; consecutive recordings of a participant are
    one continuous stream), so events and chance level are restricted to the
    logged interval of each recording (START_RECORDING to STOP_RECORDING, or to
    the last stored sample when the file ends first);
  * 20 recordings come from 12 participants, so confidence intervals resample
    participants, the 2x2 model is clustered by participant, and the analysis
    is repeated on the first recording of each participant;
  * two recordings carry a computed quality flag (acquisition interrupted
    before the log was stopped; submental channel that never returns to
    baseline); they stay in the primary analysis and are removed in a
    sensitivity analysis.

Outputs (tables/): CS_recordings.csv, CS_concordance.csv, CS_subsets.csv,
  CS_pause_sensitivity.csv, CS_gap_sensitivity.csv, CS_participants.csv,
  CS_bootstrap.csv, CS_mark_offsets.csv, CS_bout_ends.csv, CS_2x2.csv,
  CS_coactivation.csv, CS_repeat.csv, CS_summary.csv;
  figures/fig3_confirmation.png (Figure 3 of the main text)
"""
from __future__ import annotations

import os
import pathlib
import re
import shutil
import tempfile
import warnings

import numpy as np
import pandas as pd
from scipy.stats import binomtest, f as f_dist, fisher_exact, spearmanr

import official
import internal_validation as iv
import chew_cycles
import crosstalk
import phase_end as pe
import rhythm_gaps as rg
import ablation as ab
from replication import _icc1

FS = official.SAMPLING_RATE
TOLS = (2.0, 3.0, 5.0, 10.0)
N_NULL = 1000
N_BOOT = 5000
SEED = 20260829
PAUSES = (2.0, 3.0, 4.0)
ID_BASE = 9000
INTERRUPTED_S = 5.0     # raw file ends this long before the log's stop: acquisition interrupted
SUB_ZERO_MIN = 0.02     # submental at baseline in less than this share of the logged interval
EXAMPLE = ("P04", 1)    # recording shown in the figure
REPEAT_METRICS = [("chew_freq_hz", "Chewing frequency, Hz"), ("cycles_per_bout", "Chewing cycles per bout, n"),
                  ("bout_dur_s", "Bout duration, s"), ("cycles_per_mark", "Chewing cycles per signalled swallow, n"),
                  ("marks_per_min", "Signalled swallows per minute"), ("cycle_peak_med", "Chewing-cycle peak amplitude, a.u.")]

MAIN = [("boutend", "bout end (masseter only)"),
        ("gaps", "rhythm gaps inside bouts (masseter only)"),
        ("boutend_gaps", "bout ends + rhythm gaps (masseter only)"),
        ("pse", "PSE detector (two channels)")]
STAGES = [(k, lab) for k, lab in ab.ORDER if k not in ("boutend", "pse")]


# ---------------------------------------------------------------- loading
def list_files(session_dir):
    """[(participant code, trial, raw path, log path)], participants coded by sorted folder name."""
    out = []
    subs = sorted(d for d in os.listdir(session_dir)
                  if not d.startswith((".", "_")) and os.path.isdir(os.path.join(session_dir, d)))
    for i, sub in enumerate(subs, start=1):
        d = os.path.join(session_dir, sub)
        for f in sorted(os.listdir(d)):
            if not f.endswith(".txt") or f.endswith("_phases.txt"):
                continue
            m = re.search(r"(\d+)\.txt$", f)
            log = os.path.join(d, f[:-4] + "_phases.txt")
            if m is None or not os.path.exists(log):
                continue
            out.append((f"P{i:02d}", int(m.group(1)), os.path.join(d, f), log))
    return out


DEMO_FILE = "anagrafica_database-chewing-gt.xlsx"   # register of the volunteers (names, age, sex), private, at the root


def demographics(session_dir, out_dir):
    """Age and sex of the session volunteers from the private register (columns nome, cognome, eta, sesso; sent by the
    first author on 3 December 2026). The file sits at the root of the session folder, not in a sub-folder, so that
    list_files() keeps the participant codes. Only aggregates are written (tables/CS_demographics.csv), never names."""
    p = pathlib.Path(session_dir) / DEMO_FILE
    if not p.exists():
        return None
    d = pd.read_excel(p)
    n_part = len({c[0] for c in list_files(session_dir)})
    assert len(d) == n_part, "the register must list every participant of the session"
    sex = d.sesso.astype(str).str.strip().str.upper().str[0]
    age = pd.to_numeric(d.eta, errors="coerce")
    row = dict(n=len(d), n_women=int((sex == "F").sum()), n_men=int((sex == "M").sum()), age_median=float(age.median()),
               age_q1=float(age.quantile(.25)), age_q3=float(age.quantile(.75)), age_min=float(age.min()),
               age_max=float(age.max()), n_minors=int((age < 18).sum()))
    T = pathlib.Path(out_dir) / "tables"
    T.mkdir(parents=True, exist_ok=True)
    pd.DataFrame([row]).to_csv(T / "CS_demographics.csv", index=False)
    print("      confirmation session register: %d volunteers, %d women, %d men, age %.1f [%.1f-%.1f], range %.0f-%.0f"
          % (row["n"], row["n_women"], row["n_men"], row["age_median"], row["age_q1"], row["age_q3"], row["age_min"],
             row["age_max"]))
    return row


def parse_log(path):
    """START_RECORDING and STOP_RECORDING datetimes of one operator log."""
    start = stop = None
    with open(path, "r", encoding="utf-8") as fh:
        for line in fh:
            q = [p.strip() for p in line.rstrip("\n").split(",")]
            if len(q) < 3 or q[0].lower() == "data":
                continue
            ts = pd.to_datetime(f"{q[0]} {q[1]}", errors="coerce")
            if pd.isna(ts):
                continue
            if q[2] == "START_RECORDING" and start is None:
                start = ts
            elif q[2] == "STOP_RECORDING":
                stop = ts
    return start, stop


def load(session_dir):
    """Official results and recording contexts of the session.

    The files are copied under numeric names to a temporary folder so that the
    loaders of the main analysis (official.analyze_all, iv._load_context) read
    them unchanged. Each context gains: participant, trial, order (1 = first
    available recording of the participant), span (logged interval in seconds
    from the first stored sample) and the two quality flags."""
    files = list_files(session_dir)
    if not files:
        raise FileNotFoundError(f"no recordings of the confirmation session in {session_dir}")
    key = {}
    with tempfile.TemporaryDirectory() as tmp:
        raw = os.path.join(tmp, "raw"); logs = os.path.join(tmp, "phases")
        os.makedirs(raw); os.makedirs(logs)
        for code, trial, rp, lp in files:
            assert 0 < trial < 10, "trial number outside 1-9"
            rid = ID_BASE + 10 * int(code[1:]) + trial
            shutil.copyfile(rp, os.path.join(raw, f"{rid}.txt"))
            shutil.copyfile(lp, os.path.join(logs, f"{rid}_phases.txt"))
            key[rid] = (code, trial, lp)
        res = official.analyze_all(raw)
        ctx = iv._load_context(raw, logs, res)
    first = {}
    for rid in sorted(key):
        first.setdefault(key[rid][0], []).append(rid)
    for c in ctx:
        code, trial, lp = key[int(c["rid"])]
        start, stop = parse_log(lp)
        sec = lambda t: (t - c["first_ts"]).total_seconds()
        c.update(participant=code, trial=trial, order=first[code].index(int(c["rid"])) + 1,
                 n_rec_participant=len(first[code]), start_s=sec(start), stop_s=sec(stop))
        c["span"] = (c["start_s"], min(c["stop_s"], c["T_s"]))
        lo, hi = c["span"]
        mk = np.asarray(c["annots"], float)
        c["n_marks_logged"] = int(len(mk))
        c["annots"] = mk[(mk >= lo) & (mk <= hi)]
        seg = np.asarray(c["deg"], float)[int(lo * c["fs"]): int(hi * c["fs"])]
        c["sub_zero_frac"] = float((seg <= 0).mean()) if len(seg) else np.nan
        c["flag_interrupted"] = bool(c["stop_s"] - c["T_s"] > INTERRUPTED_S)
        c["flag_sub_drift"] = bool(c["sub_zero_frac"] < SUB_ZERO_MIN)
    return res, ctx


def _in_span(x, span):
    x = np.asarray(x, float)
    return x[(x >= span[0]) & (x <= span[1])]


# ---------------------------------------------------------------- event sets and scoring
def base_sets(cs):
    """Every event set of the ablation (bout end, submental stages and rules), inside the logged interval."""
    return [{k: _in_span(v, c["span"]) for k, v in ab.detectors_for_recording(c).items()} for c in cs]


def with_gaps(cs, base, cyc_by, k=rg.K_MAIN):
    dets = []
    for c, b in zip(cs, base):
        d = dict(b)
        d["gaps"] = _in_span(rg.gap_events(c, cyc_by.get(int(c["rid"])), k)[:, 0], c["span"])
        d["boutend_gaps"] = np.sort(np.concatenate([d["boutend"], d["gaps"]]))
        dets.append(d)
    return dets


def score(cs, dets, order, n_null=N_NULL, tols=TOLS, seed=SEED):
    """ablation.score_sets with the circular shift restricted to the logged interval;
    events per minute refer to the logged time, not to the length of the stored file."""
    df = ab.score_sets(cs, dets, order, n_null=n_null, tols=tols, seed=seed, spans=[c["span"] for c in cs])
    minutes = sum(c["span"][1] - c["span"][0] for c in cs) / 60.0
    df["minutes"] = minutes
    df["events_per_min"] = df.n_events / minutes if minutes else np.nan
    return df


def per_recording_scores(cs, dets, order, n_null=N_NULL, tol=3.0):
    """Observed and chance matches of every recording on its own (for the participant bootstrap).
    Each recording draws its own shifts (seed offset by the recording ID): with one common seed the
    chance estimates of the recordings would share their Monte-Carlo error."""
    rows = []
    for c, d in zip(cs, dets):
        s = score([c], [d], order, n_null=n_null, tols=(tol,), seed=SEED + int(c["rid"]))
        for r in s.itertuples():
            rows.append(dict(ID=int(c["rid"]), participant=c["participant"], detector=r.detector, n_events=int(r.n_events),
                             matched=int(r.matched), n_marks=int(r.n_marks),
                             null_matched=float(r.null_recall_mean * r.n_marks) if r.n_marks else 0.0))
    return pd.DataFrame(rows)


def participant_table(per):
    g = per.groupby(["participant", "detector"], as_index=False)[["n_events", "matched", "null_matched", "n_marks"]].sum()
    ev = g.n_events.replace(0, np.nan)
    g["precision"] = g.matched / ev
    g["chance_precision"] = g.null_matched / ev
    g["recall"] = g.matched / g.n_marks
    g["chance_recall"] = g.null_matched / g.n_marks
    g["above_chance"] = g.precision > g.chance_precision
    return g


def bootstrap(part, order, n_boot=N_BOOT, seed=SEED):
    """Percentile intervals of the pooled precision proxy, recall and enrichment
    over resamples of participants (the same resamples for every event set)."""
    rng = np.random.default_rng(seed)
    names = np.sort(part.participant.unique())
    idx = rng.integers(0, len(names), (n_boot, len(names)))
    rows = []
    for det, _lab in order:
        d = part[part.detector == det].set_index("participant").reindex(names).fillna(0.0)
        E, M, Z, K = (d[c].to_numpy(float) for c in ("n_events", "matched", "null_matched", "n_marks"))
        e, m, z, k = E[idx].sum(1), M[idx].sum(1), Z[idx].sum(1), K[idx].sum(1)
        with np.errstate(divide="ignore", invalid="ignore"):
            prec, rec, enr = m / e, m / k, m / z
        q = lambda v, p: float(np.nanpercentile(v[np.isfinite(v)], p)) if np.isfinite(v).any() else np.nan
        rows.append(dict(detector=det, n_participants=len(names), n_boot=n_boot,
                         precision=M.sum() / E.sum() if E.sum() else np.nan, precision_lo=q(prec, 2.5), precision_hi=q(prec, 97.5),
                         recall=M.sum() / K.sum(), recall_lo=q(rec, 2.5), recall_hi=q(rec, 97.5),
                         enrichment=M.sum() / Z.sum() if Z.sum() else np.nan, enrichment_lo=q(enr, 2.5), enrichment_hi=q(enr, 97.5)))
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- bout ends: marks and submental events
def bout_end_table(cs):
    rows = []
    for c in cs:
        lo, hi = c["span"]; fs = pe._fs(c)
        cand, _sm = iv.enumerate_candidates(c["deg"], c["mast"], c["phases"])
        ct = (cand.loc[~cand.in_excluded.astype(bool), "left"].to_numpy(float) / fs) if len(cand) else np.array([], float)
        ev = np.asarray(c["ev_s"], float); mk = np.asarray(c["annots"], float)
        for te in pe._ends(c):
            if lo <= te <= hi:
                rows.append(dict(ID=c["participant"], rid=int(c["rid"]), bout_end_s=float(te), has_mark=pe._in_win(mk, te),
                                 has_pse=pe._in_win(ev, te), has_cand=pe._in_win(ct, te)))
    return pd.DataFrame(rows)


def two_by_two(d):
    """Same table as phase_end.two_by_two; the GEE is clustered by participant (column ID)."""
    out = []
    for rule, col in (("PSE in window", "has_pse"), ("any submental candidate in window", "has_cand")):
        a = int((d[col] & d.has_mark).sum()); b = int((d[col] & ~d.has_mark).sum())
        c2 = int((~d[col] & d.has_mark).sum()); d2 = int((~d[col] & ~d.has_mark).sum())
        p1 = a / (a + b) if (a + b) else np.nan; lo1, hi1 = iv._wilson(a, a + b)
        p0 = c2 / (c2 + d2) if (c2 + d2) else np.nan; lo0, hi0 = iv._wilson(c2, c2 + d2)
        OR, pf = fisher_exact([[a, b], [c2, d2]])
        gp, gor = pe._gee_p(d, col)
        out.append(dict(rule=rule, n_bout_ends=len(d), n_rule_pos=a + b, n_rule_neg=c2 + d2,
                        a_rule_mark=a, b_rule_nomark=b, c_norule_mark=c2, d_norule_nomark=d2,
                        p_mark_given_rule=p1, ci_lo_rule=lo1, ci_hi_rule=hi1,
                        p_mark_given_norule=p0, ci_lo_norule=lo0, ci_hi_norule=hi0,
                        risk_ratio=(p1 / p0) if p0 else np.nan, odds_ratio=OR, fisher_p=pf,
                        gee_odds_ratio=gor, gee_p=gp, n_clusters=int(d.ID.nunique())))
    return pd.DataFrame(out)


def window_time_fraction(cs):
    """Share of the logged time covered by the bout-end windows (union, clipped to the logged interval)."""
    tot = win = 0.0
    for c in cs:
        lo, hi = c["span"]; tot += hi - lo
        cur = None
        for a, b in sorted((max(lo, e - pe.PRE_S), min(hi, e + pe.POST_S)) for e in pe._ends(c)):
            if b <= a:
                continue
            if cur and a <= cur[1]:
                cur = (cur[0], max(cur[1], b))
            else:
                if cur:
                    win += cur[1] - cur[0]
                cur = (a, b)
        if cur:
            win += cur[1] - cur[0]
    return win / tot if tot else np.nan


# ---------------------------------------------------------------- sequence metrics, co-activation, repeatability
def recording_table(cs, dets, cycles):
    """One row per recording: logged interval, events, sequence metrics and
    in-bout co-activation, all restricted to the logged interval."""
    cyc_by = rg._by_rid(cycles)
    rows = []
    for c, d in zip(cs, dets):
        lo, hi = c["span"]; fs = pe._fs(c)
        starts, ends = pe._starts(c), pe._ends(c)
        keep = (ends >= lo) & (ends <= hi)
        cr = cyc_by.get(int(c["rid"]))
        cin = cr[(cr.t_peak_s * FS / fs >= lo) & (cr.t_peak_s * FS / fs <= hi)] if cr is not None else pd.DataFrame()
        ici = cin.inter_cycle_interval_s.dropna() if len(cin) else pd.Series(dtype=float)
        ici = ici[(ici > 0) & (ici < 3)]
        kept_idx = set(np.where(keep)[0].tolist())
        cb = cr[cr.phase_idx.isin(kept_idx)] if cr is not None else pd.DataFrame()
        per_bout = cb.groupby("phase_idx").size() if len(cb) else pd.Series(dtype=float)
        x = {}
        if not c["flag_sub_drift"]:
            ph = [p for p, k in zip(c["phases"], keep) if k]
            x = crosstalk.per_recording(c["mast"], c["deg"], ph, cb, FS)
        n_mk = len(c["annots"])
        rows.append(dict(
            ID=int(c["rid"]), participant=c["participant"], trial=int(c["trial"]), order=int(c["order"]),
            n_rec_participant=int(c["n_rec_participant"]), flag_interrupted=c["flag_interrupted"], flag_sub_drift=c["flag_sub_drift"],
            fs_hz=fs, raw_s=c["T_s"], logged_s=hi - lo, start_lag_s=c["start_s"], raw_after_stop_s=c["T_s"] - c["stop_s"],
            sub_zero_frac=c["sub_zero_frac"], n_marks=n_mk, n_marks_logged=c["n_marks_logged"],
            n_bouts=int(keep.sum()), n_boutend=len(d["boutend"]), n_gaps=len(d["gaps"]), n_pse=len(d["pse"]), n_cand=len(d["cand"]),
            bout_dur_s=float(np.median((ends - starts)[keep])) if keep.any() else np.nan,
            cycles_per_bout=float(per_bout.median()) if len(per_bout) else np.nan,
            cyc_n=int(len(cin)), chew_freq_hz=float(1.0 / ici.median()) if len(ici) else np.nan,
            cycle_peak_med=float(cin.peak.median()) if len(cin) else np.nan,
            marks_per_min=n_mk / ((hi - lo) / 60.0), cycles_per_mark=(len(cin) / n_mk) if n_mk else np.nan,
            coherence_at_peak=x.get("coherence_at_peak", np.nan), phase_deg=x.get("phase_deg", np.nan),
            lag_ms=x.get("lag_ms", np.nan), amp_ratio_p95=x.get("amp_ratio_p95", np.nan), r_cycle_amp=x.get("r_cycle_amp", np.nan)))
    return pd.DataFrame(rows)


def coactivation(rec):
    """Median [IQR] across participants (median of their recordings) of the in-bout co-activation measures."""
    p = rec.groupby("participant")[["coherence_at_peak", "phase_deg", "lag_ms", "amp_ratio_p95", "r_cycle_amp"]].median()
    rows = []
    for col, lab in (("coherence_at_peak", "Coherence at the chewing peak"), ("phase_deg", "Cross-spectral phase at the chewing peak, degrees"),
                     ("lag_ms", "Lag of the peak cross-correlation inside bouts, ms"),
                     ("amp_ratio_p95", "Amplitude ratio submental / masseter inside bouts"),
                     ("r_cycle_amp", "Cycle-wise amplitude coupling, Spearman r")):
        s = p[col].dropna()
        rows.append(dict(measure=col, label=lab, n=int(len(s)), median=float(s.median()), q1=float(s.quantile(.25)), q3=float(s.quantile(.75))))
    out = pd.DataFrame(rows)
    out["frac_abs_lag_le50"] = float((p.lag_ms.dropna().abs() <= 50).mean())
    return out


def icc1_ci(a, b, alpha=0.05):
    """One-way random-effects ICC(1) of two measurements per participant with its exact
    F-based confidence interval (Shrout and Fleiss 1979)."""
    x = np.column_stack([a, b]).astype(float); n, k = x.shape
    gm = x.mean()
    msb = k * np.sum((x.mean(axis=1) - gm) ** 2) / (n - 1)
    msw = np.sum((x - x.mean(axis=1, keepdims=True)) ** 2) / (n * (k - 1))
    if msw <= 0 or n < 3:
        return _icc1(a, b), np.nan, np.nan
    f0 = msb / msw
    fl = f0 / f_dist.ppf(1 - alpha / 2, n - 1, n * (k - 1))
    fu = f0 * f_dist.ppf(1 - alpha / 2, n * (k - 1), n - 1)
    return float((f0 - 1) / (f0 + k - 1)), float((fl - 1) / (fl + k - 1)), float((fu - 1) / (fu + k - 1))


def repeatability(rec):
    """First versus second recording of the participants recorded twice: ICC(1) with its
    F-based 95% interval, Spearman correlation and absolute difference."""
    two = rec[rec.n_rec_participant >= 2]
    rows = []
    for m, lab in REPEAT_METRICS:
        w = two.pivot_table(index="participant", columns="order", values=m)
        if 1 not in w.columns or 2 not in w.columns:
            continue
        w = w[[1, 2]].dropna()
        if len(w) < 4:
            continue
        a, b = w[1].to_numpy(float), w[2].to_numpy(float)
        icc, lo, hi = icc1_ci(a, b)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            rho = float(spearmanr(a, b).correlation)
        rows.append(dict(metric=m, label=lab, n_participants=int(len(w)), median_first=float(np.median(a)), median_second=float(np.median(b)),
                         median_abs_diff=float(np.median(np.abs(a - b))),
                         median_abs_diff_pct=float(100 * np.median(np.abs(a - b) / ((a + b) / 2))),
                         icc1=icc, icc_lo=lo, icc_hi=hi, spearman=rho))
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- figure
def _figure(cs, dets, cycles, conc, boot, cohort, out):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    BLUE, ORANGE, GREEN, RED, GOLD, TEAL, NAVY = "steelblue", "darkorange", "seagreen", "crimson", "gold", "teal", "#1F3A5F"
    cyc_by = rg._by_rid(cycles)
    fig = plt.figure(figsize=(13, 10.2))
    gs = fig.add_gridspec(3, 2, height_ratios=[1.15, 1, 1])
    # (a) one recording
    ax = fig.add_subplot(gs[0, :])
    pick = [(c, d) for c, d in zip(cs, dets) if (c["participant"], c["trial"]) == EXAMPLE] or [(cs[0], dets[0])]
    c, d = pick[0]
    fs = pe._fs(c); lo, hi = c["span"]
    t = np.arange(len(c["mast"])) / fs; sel = (t >= lo - 2) & (t <= hi + 2)
    mast, deg = np.asarray(c["mast"], float), np.asarray(c["deg"], float)
    ymax = 1.32 * max(mast[sel].max(), deg[sel].max())
    for te in d["boutend"]:
        ax.axvspan(te - pe.PRE_S, te + pe.POST_S, color=GOLD, alpha=.22, lw=0)
        ax.axvline(te, color=GREEN, lw=1.3)
    ax.plot(t[sel], mast[sel], color=BLUE, lw=.7, label="masseter")
    ax.plot(t[sel], deg[sel], color=ORANGE, lw=.7, alpha=.9, label="submental")
    for s, e in c["phases"]:
        if lo <= e / fs <= hi or lo <= s / fs <= hi:
            ax.plot([s / fs, e / fs], [0.97 * ymax] * 2, color=GREEN, lw=4, solid_capstyle="butt")
    cr = cyc_by.get(int(c["rid"]))
    if cr is not None:
        pk = cr.t_peak_s.to_numpy(float) * FS / fs; pk = pk[(pk >= lo) & (pk <= hi)]
        ax.scatter(pk, np.interp(pk, t, mast), s=7, color=NAVY, zorder=3, label="chewing cycle")
    for mid, tl, tr, _r in rg.gap_events(c, cr, rg.K_MAIN):
        if lo <= mid <= hi:
            ax.plot([tl, tr], [0.02 * ymax] * 2, color=TEAL, lw=5, solid_capstyle="butt")
    for s, e in c["events"]:
        if lo <= s / fs <= hi:
            ax.plot([s / fs, e / fs], [0.90 * ymax] * 2, color=RED, lw=4, solid_capstyle="butt")
    mk = np.asarray(c["annots"], float)
    ax.scatter(mk, np.full(len(mk), 0.83 * ymax), marker="|", s=260, color="k", lw=1.8, label="mark (signalled swallow)")
    ax.plot([], [], color=GREEN, lw=4, label="bout and bout end"); ax.plot([], [], color=TEAL, lw=5, label="rhythm gap")
    ax.plot([], [], color=RED, lw=4, label="PSE"); ax.fill_between([], [], [], color=GOLD, alpha=.3, label="bout-end window")
    ax.set_xlim(lo - 2, hi + 2); ax.set_ylim(0, ymax); ax.set_xlabel("time from the first stored sample (s)"); ax.set_ylabel("envelope (a.u.)")
    ax.legend(fontsize=7.5, frameon=False, ncol=8, loc="upper center", bbox_to_anchor=(0.5, -0.16))
    ax.set_title("(a) A recording of the confirmation session, parameters unchanged", loc="left", fontsize=10, fontweight="bold")
    # (b) precision proxy, (c) marks recovered
    sets_b = (("boutend", "bout ends (long pauses)", GREEN, "o"), ("gaps", "rhythm gaps (short pauses)", TEAL, "D"), ("pse", "PSE detector (two channels)", RED, "s"))
    sets_c = (("boutend", "bout ends", GREEN, "o"), ("boutend_gaps", "bout ends + rhythm gaps (all pauses)", TEAL, "D"), ("pse", "PSE detector (two channels)", RED, "s"))
    for ax, sets, obs, null, ylab, ttl in (
            (fig.add_subplot(gs[1, 0]), sets_b, "precision", "null_precision_mean", "% events with a mark within tolerance", "(b) Pauses with a signalled swallow"),
            (fig.add_subplot(gs[1, 1]), sets_c, "recall", "null_recall_mean", "% marks with an event within tolerance", "(c) Signalled swallows found at a pause")):
        for k, lab, col, mkr in sets:
            q = conc[conc.detector == k].sort_values("tol_s")
            ax.plot(q.tol_s, 100 * q[obs], "-", color=col, marker=mkr, ms=6, label=lab)
            ax.plot(q.tol_s, 100 * q[null], ":", color=col, marker=mkr, ms=6, mfc="white")
        ax.plot([], [], ":", color="0.4", marker="o", mfc="white", label="chance (circular shift)")
        ax.set_xticks([2, 3, 5, 10]); ax.set_xlabel("matching tolerance (s)"); ax.set_ylabel(ylab); ax.set_ylim(0, 100)
        ax.legend(fontsize=7.5, frameon=False, loc="lower right")
        ax.set_title(ttl, loc="left", fontsize=10, fontweight="bold")
    # (d) enrichment, cohort versus confirmation session
    ax = fig.add_subplot(gs[2, 0])
    labs = [("boutend", "bout ends"), ("gaps", "rhythm gaps"), ("boutend_gaps", "bout ends\n+ rhythm gaps"), ("pse", "PSE detector")]
    b = boot.set_index("detector"); c3 = conc[conc.tol_s == 3.0].set_index("detector")
    for i, (k, _l) in enumerate(labs):
        if cohort is not None and k in cohort.index:
            ax.plot(i - 0.14, cohort.loc[k, "enrichment"], "o", color="0.45", ms=8, label="cohort (2025)" if i == 0 else None)
        y = c3.loc[k, "enrichment"]
        ax.errorbar(i + 0.14, y, yerr=[[max(0.0, y - b.loc[k, "enrichment_lo"])], [max(0.0, b.loc[k, "enrichment_hi"] - y)]], fmt="s", color=NAVY, ms=7, capsize=3,
                    label="confirmation session (95% participant bootstrap)" if i == 0 else None)
    ax.axhline(1, color="k", lw=.8, ls=":")
    ax.set_xticks(range(len(labs))); ax.set_xticklabels([l for _k, l in labs], fontsize=8)
    ax.set_ylabel("enrichment over chance within 3 s"); ax.set_ylim(0.5, None); ax.legend(fontsize=7.5, frameon=False, loc="upper right")
    ax.set_title("(d) Enrichment in the cohort and in the confirmation session", loc="left", fontsize=10, fontweight="bold")
    # (e) per participant
    ax = fig.add_subplot(gs[2, 1])
    p = boot.attrs["participants"]; p = p[(p.detector == "boutend") & p.precision.notna()].sort_values("participant")
    xs = np.arange(len(p))
    ax.bar(xs, 100 * p.precision, color=GREEN, alpha=.85, label="bout ends with a mark within 3 s")
    ax.scatter(xs, 100 * p.chance_precision, color="k", marker="_", s=260, lw=1.8, zorder=3, label="chance for that participant")
    for x_, n_ in zip(xs, p.n_events):
        ax.text(x_, 2, f"{int(n_)}", ha="center", fontsize=7, color="white")
    ax.set_xticks(xs); ax.set_xticklabels(p.participant, fontsize=7.5); ax.set_ylim(0, 125); ax.set_yticks([0, 20, 40, 60, 80, 100])
    ax.set_ylabel("% bout ends with a mark within 3 s"); ax.legend(fontsize=7.5, frameon=False, loc="upper center", ncol=2)
    ax.set_title("(e) Bout-end marker by participant (number of bout ends in the bars)", loc="left", fontsize=10, fontweight="bold")
    for a in fig.axes:
        a.tick_params(labelsize=8)
    fig.tight_layout(); fig.savefig(out, dpi=300); plt.close(fig)


# ---------------------------------------------------------------- run
def run(session_dir, out_dir, n_null=N_NULL):
    T = pathlib.Path(out_dir) / "tables"; T.mkdir(parents=True, exist_ok=True)
    F = pathlib.Path(out_dir) / "figures"; F.mkdir(parents=True, exist_ok=True)
    if not os.path.isdir(session_dir):
        raise FileNotFoundError(f"confirmation session not found at {session_dir}")
    res, ctx = load(session_dir)
    cs = [c for c in ctx if c["has_ann"] and len(c["annots"])]
    cycles = chew_cycles.extract_cycles(res)
    cyc_by = rg._by_rid(cycles)
    base = base_sets(cs)
    dets = with_gaps(cs, base, cyc_by)
    # ---- concordance, all recordings
    conc = score(cs, dets, MAIN + STAGES, n_null=n_null)
    conc.to_csv(T / "CS_concordance.csv", index=False)
    # ---- subsets
    subsets = [("all", "all recordings", lambda c: True),
               ("first", "first recording of each participant", lambda c: c["order"] == 1),
               ("second", "second recordings", lambda c: c["order"] == 2),
               ("unflagged", "without the flagged recordings", lambda c: not (c["flag_interrupted"] or c["flag_sub_drift"]))]
    rows = []
    for key, lab, keep in subsets:
        pick = [(c, d) for c, d in zip(cs, dets) if keep(c)]
        s = score([c for c, _d in pick], [d for _c, d in pick], MAIN, n_null=n_null, tols=(3.0,))
        s.insert(0, "subset_label", lab); s.insert(0, "subset", key)
        s["n_participants"] = len({c["participant"] for c, _d in pick})
        rows.append(s)
    sub = pd.concat(rows, ignore_index=True)
    sub.to_csv(T / "CS_subsets.csv", index=False)
    # ---- pause threshold and gap threshold
    pd_dets = [dict() for _ in cs]; porder = []
    for p in PAUSES:
        k = f"pause{p:g}"; porder.append((k, f"bout end, minimum pause {p:g} s"))
        for c, d in zip(cs, pd_dets):
            ph = official.identify_mastication_phases(c["mast"], c["mast_threshold"], FS, min_pause_s=p)
            d[k] = _in_span(pe._ends(c, ph), c["span"])
    pause = score(cs, pd_dets, porder, n_null=n_null)
    pause["min_pause_s"] = pause.detector.str.replace("pause", "").astype(float)
    pause.to_csv(T / "CS_pause_sensitivity.csv", index=False)
    sens = []
    for k in rg.K_SENS:
        s = score(cs, with_gaps(cs, base, cyc_by, k), MAIN[1:3], n_null=n_null, tols=(2.0, 3.0))
        s.insert(0, "k", k); sens.append(s)
    sens = pd.concat(sens, ignore_index=True)
    sens.to_csv(T / "CS_gap_sensitivity.csv", index=False)
    # ---- participants
    per = per_recording_scores(cs, dets, MAIN, n_null=n_null)
    part = participant_table(per)
    part.to_csv(T / "CS_participants.csv", index=False)
    boot = bootstrap(part, MAIN)
    boot.to_csv(T / "CS_bootstrap.csv", index=False)
    boot.attrs["participants"] = part
    # ---- marks and bout ends
    off = pe.mark_offsets(cs)
    off["participant"] = off.ID.map({int(c["rid"]): c["participant"] for c in cs})
    off.to_csv(T / "CS_mark_offsets.csv", index=False)
    be = bout_end_table(cs)
    be.to_csv(T / "CS_bout_ends.csv", index=False)
    tt = two_by_two(be)
    tt.to_csv(T / "CS_2x2.csv", index=False)
    # ---- recordings, co-activation, repeatability
    rec = recording_table(cs, dets, cycles)
    rec.to_csv(T / "CS_recordings.csv", index=False)
    co = coactivation(rec)
    co.to_csv(T / "CS_coactivation.csv", index=False)
    rep = repeatability(rec)
    rep.to_csv(T / "CS_repeat.csv", index=False)
    # ---- summary
    win = off[off.in_window]
    pb = part[(part.detector == "boutend") & part.precision.notna()]
    n_above = int(pb.above_chance.sum())
    # cycles per bout (no signal needed) against cycles per signalled swallow, one value per participant
    pp = rec.groupby("participant").agg(cyc=("cyc_n", "sum"), marks=("n_marks", "sum"), cpb=("cycles_per_bout", "median")).dropna()
    summ = dict(
        n_participants=int(rec.participant.nunique()), n_recordings=len(rec),
        n_participants_two=int((rec.groupby("participant").size() >= 2).sum()),
        n_marks=int(rec.n_marks.sum()), n_marks_logged=int(rec.n_marks_logged.sum()), logged_min=float(rec.logged_s.sum() / 60),
        marks_per_min=float(rec.n_marks.sum() / (rec.logged_s.sum() / 60)),
        logged_s_median=float(rec.logged_s.median()), logged_s_min=float(rec.logged_s.min()), logged_s_max=float(rec.logged_s.max()),
        raw_after_stop_max=float(rec.raw_after_stop_s.max()), fs_min=float(rec.fs_hz.min()), fs_max=float(rec.fs_hz.max()),
        n_bout_ends=int(rec.n_boutend.sum()), n_gaps=int(rec.n_gaps.sum()), n_pse=int(rec.n_pse.sum()), n_cand=int(rec.n_cand.sum()),
        marks_per_bout_end=float(rec.n_marks.sum() / max(1, rec.n_boutend.sum())),
        n_flag_interrupted=int(rec.flag_interrupted.sum()), n_flag_sub_drift=int(rec.flag_sub_drift.sum()),
        n_flagged=int((rec.flag_interrupted | rec.flag_sub_drift).sum()),
        frac_marks_in_bout=float((off.region == "in_bout").mean()), frac_marks_in_window=float(off.in_window.mean()),
        frac_marks_elsewhere=float(1.0 - off.in_window.mean() - (off.region == "in_bout").mean()),
        frac_time_in_windows=float(window_time_fraction(cs)),
        window_mark_offset_median=float(win.off_end_s.median()) if len(win) else np.nan,
        window_mark_offset_q1=float(win.off_end_s.quantile(.25)) if len(win) else np.nan,
        window_mark_offset_q3=float(win.off_end_s.quantile(.75)) if len(win) else np.nan,
        frac_bout_ends_with_mark=float(be.has_mark.mean()), frac_bout_ends_with_pse=float(be.has_pse.mean()),
        n_boutend_participants=int(len(pb)), n_boutend_above_chance=n_above,
        boutend_sign_p=float(binomtest(n_above, len(pb), 0.5, alternative="greater").pvalue) if len(pb) else np.nan,
        chew_freq_median=float(rec.groupby("participant").chew_freq_hz.median().median()),
        chew_freq_q1=float(rec.groupby("participant").chew_freq_hz.median().quantile(.25)),
        chew_freq_q3=float(rec.groupby("participant").chew_freq_hz.median().quantile(.75)),
        rho_cycles_per_bout_vs_per_mark=float(spearmanr(pp.cyc / pp.marks, pp.cpb).correlation), n_rho_participants=int(len(pp)),
        date_first=min(c["first_ts"] for c in cs).strftime("%Y-%m-%d"), date_last=max(c["first_ts"] for c in cs).strftime("%Y-%m-%d"),
        n_null=int(n_null), n_boot=N_BOOT)
    pd.DataFrame([summ]).to_csv(T / "CS_summary.csv", index=False)
    cohort = None
    if (T / "RG_concordance.csv").exists():
        rc = pd.read_csv(T / "RG_concordance.csv")
        cohort = rc[rc.tol_s == 3.0].set_index("detector")
    _figure(cs, dets, cycles, conc, boot, cohort, F / "fig3_confirmation.png")
    c3 = conc[conc.tol_s == 3.0].set_index("detector"); b = boot.set_index("detector"); f3 = sub[sub.subset == "first"].set_index("detector")
    print("      confirmation session: %d participants, %d recordings, %d marks in %.1f logged min; within 3 s: bout end %.2f "
          "(chance %.2f, x%.2f [%.2f-%.2f], above chance in %d/%d participants; first recordings x%.2f), gaps x%.2f, "
          "bout ends + gaps recall %.2f (chance %.2f), PSE x%.2f; P(mark|PSE) %.2f vs %.2f (Fisher p=%.3f, GEE p=%.3f)"
          % (summ["n_participants"], summ["n_recordings"], summ["n_marks"], summ["logged_min"],
             c3.loc["boutend", "precision"], c3.loc["boutend", "null_precision_mean"], c3.loc["boutend", "enrichment"],
             b.loc["boutend", "enrichment_lo"], b.loc["boutend", "enrichment_hi"], n_above, len(pb), f3.loc["boutend", "enrichment"],
             c3.loc["gaps", "enrichment"], c3.loc["boutend_gaps", "recall"], c3.loc["boutend_gaps", "null_recall_mean"],
             c3.loc["pse", "enrichment"], tt.iloc[0].p_mark_given_rule, tt.iloc[0].p_mark_given_norule, tt.iloc[0].fisher_p, tt.iloc[0].gee_p))
    return dict(recordings=rec, conc=conc, subsets=sub, pause=pause, gap_sensitivity=sens, participants=part, bootstrap=boot,
                two_by_two=tt, coactivation=co, repeat=rep, summary=summ)


if __name__ == "__main__":
    base_dir = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    r = run(str(base_dir / "validazione-groundtruth"), str(out))
    pd.set_option("display.width", 250, "display.max_columns", 60, "display.max_rows", 200)
    cols = ["label", "tol_s", "n_events", "precision", "null_precision_mean", "enrichment", "p_value", "recall", "null_recall_mean"]
    print(r["conc"][cols].round(3).to_string(index=False))
    print(r["subsets"][["subset_label", "n_recordings", "n_participants", "n_marks"] + cols].round(3).to_string(index=False))
    print(r["pause"][cols].round(3).to_string(index=False))
    print(r["gap_sensitivity"][["k"] + cols].round(3).to_string(index=False))
    print(r["bootstrap"].round(3).to_string(index=False))
    print(r["participants"].round(2).to_string(index=False))
    print(r["two_by_two"].round(3).T.to_string())
    print(r["coactivation"].round(2).to_string(index=False))
    print(r["repeat"].round(3).to_string(index=False))
    print(pd.Series({k: (round(v, 3) if isinstance(v, float) else v) for k, v in r["summary"].items()}).to_string())
    print(r["recordings"].round(2).to_string(index=False))
