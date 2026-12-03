"""Per-participant paired values of every swallow_rhythm metric, for exact direction counts (3 December 2026).

swallow_rhythm.py (the registered code) reports, for each paired comparison, the number of participants with a HIGHER
value around the signals (n_above); the number LOWER was derived as n - n_above, which counts exact ties as lower. This
module recomputes the per-participant pairs with the frozen functions of swallow_rhythm.py, called in the same order and
with the same seed as swallow_rhythm._tables (so the values are identical), checks that its count of higher values equals
the registered n_above, and writes the counts of higher, lower and tied participants:
  tables/SR_pairs.csv, SR_direction.csv (cohort); SRS_pairs.csv, SRS_direction.csv (session).
swallow_rhythm.py itself is not modified.
"""
from __future__ import annotations

import pathlib

import numpy as np
import pandas as pd

import chew_cycles
import internal_validation as iv
import official
import swallow_rhythm as sr


def _pairs(groups, label):
    rng = np.random.default_rng(sr.SEED)          # same order of random calls as swallow_rhythm._tables
    prof = sr.cycle_profile(groups, rng)
    G2, sig, post = sr.pause_signature(groups)
    G3, ml = sr.mark_locked(groups, rng)
    K = sr.K
    pos_iv = np.arange(-K, K + 1)
    pos_pk = np.r_[np.arange(-K - 1, 0), np.arange(1, K + 2)]
    rows = []

    def add(part, metric, a, b):
        rows.append(dict(sample=label, participant=str(part), metric=metric, signal=float(a), reference=float(b)))
    for p in prof:
        for k, q in enumerate(pos_iv):
            add(p["participant"], f"interval_{q:+d}_vs_other", p["iv_marks"][k], p["iv_index"][k])
            add(p["participant"], f"interval_{q:+d}_vs_random_time", p["iv_marks"][k], p["iv_time"][k])
        for k, q in enumerate(pos_pk):
            add(p["participant"], f"cycle_peak_{q:+d}_vs_other", p["pk_marks"][k], p["pk_index"][k])
    both = [s for s in sig if s["n_with"] > 0 and s["n_without"] > 0]
    for s in both:
        for ch, lab in (("m", "masseter"), ("d", "submental")):
            for mname, win in (("closure", sr.CLOSURE), ("silence", sr.SILENCE), ("last_peak", (0.0, 0.0))):
                add(s["participant"], f"{lab}_{mname}", sr._window_mean(G2, s[f"trace_{ch}_with"], win),
                    sr._window_mean(G2, s[f"trace_{ch}_without"], win))
    for p in post:
        add(p["participant"], "masseter_after_bout_end", p["m_with"], p["m_without"])
        add(p["participant"], "submental_after_bout_end", p["d_with"], p["d_without"])
    core = np.abs(G3) <= sr.ML_CORE + 1e-9
    for r in ml:
        add(r["participant"], f"masseter_within_{sr.ML_CORE:g}s", r["m_marks"][core].mean(), r["m_random"][core].mean())
        add(r["participant"], f"submental_within_{sr.ML_CORE:g}s", r["d_marks"][core].mean(), r["d_random"][core].mean())
    D = pd.DataFrame(rows).dropna(subset=["signal", "reference"])
    d = D.signal - D.reference
    D["direction"] = np.where(d > 0, "higher", np.where(d < 0, "lower", "tie"))
    C = (D.groupby("metric").direction.value_counts().unstack(fill_value=0)
         .reindex(columns=["higher", "lower", "tie"], fill_value=0).reset_index())
    C.columns = ["metric", "n_higher", "n_lower", "n_tie"]
    C["n"] = C.n_higher + C.n_lower + C.n_tie
    C.insert(0, "sample", label)
    return D, C


def _check(C, summary_csv):
    """The count of higher values must equal the registered n_above, metric by metric."""
    S = pd.read_csv(summary_csv).set_index("metric")
    for _, r in C.iterrows():
        if r.metric in S.index and pd.notna(S.loc[r.metric, "n_above"]):
            assert int(S.loc[r.metric, "n_above"]) == int(r.n_higher), r.metric
            assert int(S.loc[r.metric, "n_participants"]) == int(r.n), r.metric


def run(raw_dir, phases_dir, session_dir, out_dir, official_res=None, cycles=None):
    out_dir = pathlib.Path(out_dir); T = out_dir / "tables"
    # cohort, as swallow_rhythm.run
    res = official_res if official_res is not None else official.analyze_all(
        raw_dir, ids=set(int(i) for i in pd.read_csv(out_dir / "master_dataset.csv").ID))
    ctx = [c for c in iv._load_context(raw_dir, phases_dir, res) if c["has_ann"] and len(c["annots"])]
    cycles = cycles if cycles is not None else pd.read_csv(out_dir / "chew_cycles.csv")
    cyc_by = {int(r): g for r, g in cycles.groupby("ID")}
    groups = {}
    for c in ctx:
        if int(c["rid"]) in cyc_by:
            groups.setdefault(int(c["rid"]), []).append(sr._prep(c, cyc_by[int(c["rid"])]))
    D, C = _pairs(groups, "cohort")
    _check(C, T / "SR_summary.csv")
    D.to_csv(T / "SR_pairs.csv", index=False); C.to_csv(T / "SR_direction.csv", index=False)
    # confirmation session, as swallow_rhythm.run_session
    import confirmation
    res_s, ctx_s = confirmation.load(session_dir)
    cyc_s = {int(r): g for r, g in chew_cycles.extract_cycles(res_s).groupby("ID")}
    groups_s = {}
    for c in ctx_s:
        if len(c["annots"]) and int(c["rid"]) in cyc_s:
            groups_s.setdefault(str(c["participant"]), []).append(sr._prep(c, cyc_s[int(c["rid"])]))
    Ds, Cs = _pairs(groups_s, "session")
    _check(Cs, T / "SRS_summary.csv")
    Ds.to_csv(T / "SRS_pairs.csv", index=False); Cs.to_csv(T / "SRS_direction.csv", index=False)
    ties = pd.concat([C, Cs])
    ties = ties[ties.n_tie > 0]
    print("      paired direction counts written; metrics with exact ties: "
          + (", ".join(f"{r.sample} {r.metric} ({r.n_tie})" for _, r in ties.iterrows()) or "none"))
    return C, Cs


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    run(str(base / "dati_raw"), str(base / "phases"), str(base / "validazione-groundtruth"), str(base / "analysis" / "outputs"))
