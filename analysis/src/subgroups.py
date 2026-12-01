"""Bout-end and rhythm-gap concordance by oral-health subgroup, and masticatory
sequence metrics by dental status (exploratory, revision f).

Subgroups from the questionnaire (master dataset): preferred chewing side (the
recorded masseter is the left one, so for right-side chewers it is mostly the
balancing side), denture use, missing teeth or occlusion problems that hinder
chewing, self-reported swallowing difficulty, and age (18-49, 50 or more). Each
subgroup is scored on its own recordings with the scorer and chance level of
phase_end.py (whole-recording circular shift, 1000 draws, same seed).

Sequence metrics (cycles per bout, bout duration, first bout, chewing frequency,
cycles and bouts per recording) are compared between participants with and
without dentures, missing teeth or occlusion problems, or swallowing difficulty:
Mann-Whitney U, and a rank regression adjusted for age (denture wearers are
older). Exploratory, uncorrected.

Outputs (tables/): SUB_concordance.csv, SUB_sequence.csv
"""
from __future__ import annotations

import pathlib
import warnings

import numpy as np
import pandas as pd
import statsmodels.formula.api as smf
from scipy.stats import mannwhitneyu

import official
import internal_validation as iv
import chew_cycles
import rhythm_gaps as rg
from ablation import score_sets
from stats import _yes

N_NULL = 1000
SEED = 20260829
TOLS = (2.0, 3.0)
SETS = rg.SETS


def _side_right(m):
    s = m.chew_side.astype(str)
    return s.str.contains("destra", case=False) & m.chew_side.notna()


GROUPS = [
    ("side_right", "Chews mainly on the right (recorded left masseter on the balancing side)", lambda m: _side_right(m)),
    ("side_other", "Chews on the left or on both sides", lambda m: ~_side_right(m) & m.chew_side.notna()),
    ("dent_yes", "Wears dentures", lambda m: _yes(m.dental_prosthesis) & m.dental_prosthesis.notna()),
    ("dent_no", "No dentures", lambda m: ~_yes(m.dental_prosthesis) & m.dental_prosthesis.notna()),
    ("occl_yes", "Missing teeth or occlusion problem", lambda m: _yes(m.occlusion_problem) & m.occlusion_problem.notna()),
    ("occl_no", "No missing teeth or occlusion problem", lambda m: ~_yes(m.occlusion_problem) & m.occlusion_problem.notna()),
    ("dys_yes", "Self-reported swallowing difficulty", lambda m: _yes(m.dysphagia) & m.dysphagia.notna()),
    ("dys_no", "No swallowing difficulty", lambda m: ~_yes(m.dysphagia) & m.dysphagia.notna()),
    ("age_18_49", "Age 18-49 years", lambda m: (m.age >= 18) & (m.age < 50)),
    ("age50", "Age 50 years or more", lambda m: m.age >= 50),
]

SEQ_FEATURES = [("cycles_per_bout", "Chewing cycles per bout"), ("bout_dur_s", "Bout duration, s"),
                ("first_bout_s", "First bout duration, s"), ("cycles_first_bout", "Cycles in the first bout"),
                ("chew_freq_hz", "Chewing frequency, Hz"), ("chew_n", "Chewing cycles per recording"),
                ("bout_n", "Masticatory bouts per recording")]
SEQ_GROUPS = [("dent", "Dentures", lambda m: _yes(m.dental_prosthesis)),
              ("occl", "Missing teeth or occlusion problem", lambda m: _yes(m.occlusion_problem)),
              ("dys", "Self-reported swallowing difficulty", lambda m: _yes(m.dysphagia))]


def concordance(cs, dets, master, n_null=N_NULL):
    m = master.set_index("ID")
    rid = np.array([int(c["rid"]) for c in cs])
    rows = []
    for key, label, fn in GROUPS:
        ids = set(m.index[fn(m).fillna(False).astype(bool).to_numpy()])
        sel = [i for i, r in enumerate(rid) if r in ids]
        if not sel:
            continue
        s = score_sets([cs[i] for i in sel], [dets[i] for i in sel], SETS, n_null=n_null, tols=TOLS, seed=SEED)
        s.insert(0, "group", key); s.insert(1, "group_label", label); s.insert(2, "n_participants", len(sel))
        rows.append(s)
    return pd.concat(rows, ignore_index=True)


def sequence(master):
    rows = []
    for key, label, fn in SEQ_GROUPS:
        g = fn(master).fillna(False).astype(bool)
        for f, flab in SEQ_FEATURES:
            d = master[[f, "age"]].assign(grp=g.astype(int)).dropna()
            a, b = d.loc[d.grp == 1, f], d.loc[d.grp == 0, f]
            if len(a) < 3 or len(b) < 3:
                continue
            d = d.assign(r=d[f].rank(), ra=d.age.rank())
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                p_age = float(smf.ols("r ~ grp + ra", d).fit().pvalues["grp"])
            rows.append(dict(group=key, group_label=label, feature=f, feature_label=flab, n_yes=len(a), n_no=len(b),
                             median_yes=float(a.median()), q1_yes=float(a.quantile(.25)), q3_yes=float(a.quantile(.75)),
                             median_no=float(b.median()), q1_no=float(b.quantile(.25)), q3_no=float(b.quantile(.75)),
                             p_mwu=float(mannwhitneyu(a, b).pvalue), p_age_adjusted=p_age,
                             age_yes=float(d.loc[d.grp == 1, "age"].median()), age_no=float(d.loc[d.grp == 0, "age"].median())))
    return pd.DataFrame(rows)


def run(raw_dir, phases_dir, master_csv, out_dir, official_res=None, cycles=None, n_null=N_NULL):
    T = pathlib.Path(out_dir) / "tables"; T.mkdir(parents=True, exist_ok=True)
    master = pd.read_csv(master_csv)
    res = official_res if official_res is not None else official.analyze_all(raw_dir, ids=set(int(i) for i in master.ID))
    ctx = iv._load_context(raw_dir, phases_dir, res)
    cs = [c for c in ctx if c["has_ann"]]
    if cycles is None:
        cycles = chew_cycles.extract_cycles(res)
    dets = rg.event_sets(cs, rg._by_rid(cycles))
    conc = concordance(cs, dets, master, n_null)
    conc.to_csv(T / "SUB_concordance.csv", index=False)
    seq = sequence(master)
    seq.to_csv(T / "SUB_sequence.csv", index=False)
    b3 = conc[(conc.detector == "boutend") & (conc.tol_s == 3.0)]
    d = seq[(seq.group == "dent") & (seq.feature == "cycles_per_bout")].iloc[0]
    print("      subgroups: bout-end enrichment at 3 s x%.2f-x%.2f (max p=%.3f) over %d subgroups; dentures cycles per bout "
          "%.0f vs %.0f (p=%.3f; age-adjusted p=%.3f)" % (b3.enrichment.min(), b3.enrichment.max(), b3.p_value.max(), len(b3),
                                                         d.median_yes, d.median_no, d.p_mwu, d.p_age_adjusted))
    return conc, seq


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    out = pathlib.Path(__file__).resolve().parents[1] / "outputs"
    run(str(base / "dati_raw"), str(base / "phases"), str(out / "master_dataset.csv"), str(out))
