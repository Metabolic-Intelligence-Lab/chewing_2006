"""End-to-end pipeline (official-algorithm basis).

Focused scope: the phase-end submental event (PSE) detector and chewing<->
swallowing coupling. QC + port validation (all recordings) -> master dataset ->
ANALYSIS COHORT = adults with a database record (one recording per participant)
-> coordination statistics -> swallowing descriptors -> swallow morphology +
within-meal dynamics -> detector characterisation (parameter sensitivity,
protocol-annotation concordance, internal/construct validation, stage-wise
ablation + baselines) -> coupling directionality with surrogates -> confirmation
session (November 2026, unchanged parameters) -> confound checks -> figures ->
manuscript.

Every analysis after the master dataset runs on the same cohort (the IDs of
master_dataset.csv), so that every count in the manuscript refers to one set
of participants.

Run:  python analysis/run_all.py
Outputs under analysis/outputs/. Reproducible (seeds fixed).
"""
import os
import pathlib
import sys

BASE = pathlib.Path(__file__).resolve().parent
ROOT = BASE.parent
SRC = BASE / "src"
OUT = BASE / "outputs"
sys.path.insert(0, str(SRC))

RAW = str(ROOT / "dati_raw")
PHASES = str(ROOT / "phases")
PILOT = str(ROOT / "validazione-algoritmo")   # task-isolated pilot (private, untracked)
CONFIRM = str(ROOT / "validazione-groundtruth")   # confirmation session, November 2026 (private, untracked)
DB = str(ROOT / "database_finale_completo.xlsx")

import official
import qc
import merge
import stats
import swallowing
import swallow_morphology
import event_level
import sensitivity
import annotation_concordance
import internal_validation
import ablation
import directionality
import chew_cycles
import cycles
import phase_end
import rhythm_gaps
import swallow_rhythm
import subgroups
import crosstalk
import confound_checks
import replication
import confirmation
import figures


_STEP = 0


def step(msg):
    """Print a sequentially-numbered pipeline step."""
    global _STEP
    _STEP += 1
    print(f"[{_STEP}] {msg}")


def main():
    OUT.mkdir(exist_ok=True)
    step("QC + official-port validation (all recordings) ...")
    qc.run(RAW, DB, str(OUT))
    step("Official pipeline on every recording (computed once) ...")
    res_all = official.analyze_all(RAW)
    print(f"      {len(res_all)} recordings analysed")
    step("Master dataset (official features + coordination; analysis cohort) ...")
    df = merge.build_master(RAW, DB, res=res_all)
    df.to_csv(OUT / "master_dataset.csv", index=False)
    cohort_ids = set(int(i) for i in df.ID)
    res = {k: v for k, v in res_all.items() if k in cohort_ids}
    print(f"      master {df.shape}; cohort={len(cohort_ids)} participants ({int(df.is_adult.sum())} adults), "
          f"valid_swallow={int(df.valid_swallow.sum())}; "
          f"excluded from the cohort: {len(res_all) - len(res)} recordings "
          f"(minors / no database record)")
    mc = str(OUT / "master_dataset.csv")
    step("Chewing cycles (peak-based) + legacy run-count comparison (cohort) ...")
    cyc, _comp, _csumm, _csens = chew_cycles.run(RAW, str(OUT), official_res=res)
    step("Coordination statistics (chew<->swallow, + partial correlations) ...")
    stats.run(mc, str(OUT))
    step("Swallowing descriptive deep-dive ...")
    swallowing.run(mc, str(OUT))
    step("Swallow morphology (event-level features, cohort) ...")
    ev = swallow_morphology.build_event_table(RAW, official_res=res)
    ev.to_csv(OUT / "swallow_events.csv", index=False)
    print(f"      {len(ev)} PSE events, {ev.ID.nunique()} participants")
    step("Event-level mixed models + within-meal dynamics ...")
    event_level.run(RAW, mc, str(OUT), official_res=res)
    step("Cycle-level within-sequence mixed models + rhythm (cohort) ...")
    cyc, rhythm, ws = cycles.run(RAW, mc, str(OUT), official_res=res, cycles=cyc)
    print(f"       {len(cyc)} chewing cycles modelled")
    step("Detector characterisation - parameter sensitivity (cohort) ...")
    sensitivity.run(RAW, mc, str(OUT), ids=cohort_ids)
    step("Detector characterisation - protocol-annotation concordance (support) ...")
    annotation_concordance.run(RAW, PHASES, str(OUT), official_res=res)
    step("Detector characterisation - internal/construct validation (in-scope, null, "
         "semi-synthetic, plausibility, task-isolated pilot) ...")
    internal_validation.run(RAW, PHASES, PILOT, str(OUT), official_res=res)
    step("Detector characterisation - stage-wise ablation + baseline detectors "
         "(incl. masseter-only bout end) ...")
    ablation.run(RAW, PHASES, str(OUT), official_res=res)
    step("Bout-end timing of the operator marks (masseter only) + what the submental adds ...")
    phase_end.run(RAW, PHASES, str(OUT), official_res=res)
    step("Rhythm gaps inside the bouts and the swallows signalled during chewing (masseter only; exploratory) ...")
    rhythm_gaps.run(RAW, PHASES, str(OUT), official_res=res, cycles=cyc)
    step("Swallow-locked chewing rhythm: cycle profile, start of the pauses, both channels (cohort; "
         "pre-registered for the session in analysis/PREREG_session_tests.md) ...")
    swallow_rhythm.run(RAW, PHASES, str(OUT), official_res=res, cycles=cyc)
    import swallow_rhythm_checks      # weaker cycle after any long interval? detector sensitivity of A1 (exploratory)
    swallow_rhythm_checks.run(RAW, PHASES, str(OUT), official_res=res, cycles=cyc)
    import burst_shape                # does the shape of a submental burst identify the swallow? (exploratory, cohort)
    burst_shape.run(RAW, PHASES, str(OUT), official_res=res)
    step("Oral-health subgroups (bout ends, rhythm gaps) + sequence metrics by dental status ...")
    subgroups.run(RAW, PHASES, mc, str(OUT), official_res=res, cycles=cyc)
    step("Dashboard counts vs peak-based cycles, legacy count and marks ...")
    chew_cycles.device_counts(mc, str(OUT))
    step("In-bout co-activation: phase, lag, coherence, cycle-wise amplitude coupling ...")
    crosstalk.run(RAW, str(OUT), official_res=res, cycles=cyc)
    step("Chew<->swallow directionality (coherence + Granger + surrogates) ...")
    directionality.run(RAW, str(OUT), official_res=res)
    # Internal-only check on an external cohort (NOT part of the manuscript, by
    # decision of the PI): runs only when CHEWING_REPLICATION_RAW points to a
    # folder of device recordings; writes REP_* tables for internal use.
    rep_raw = os.environ.get("CHEWING_REPLICATION_RAW")
    if rep_raw:
        step("Internal replication check on an external cohort (not in the manuscript) ...")
        replication.run(rep_raw, str(OUT))
    step("Confirmation session (November 2026): same event sets, parameters unchanged, logged interval ...")
    confirmation.run(CONFIRM, str(OUT))
    confirmation.demographics(CONFIRM, str(OUT))      # age and sex of the volunteers (aggregates only)
    step("Confirmation session: the pre-registered swallow-locked rhythm tests (analysis/PREREG_session_tests.md) ...")
    swallow_rhythm.run_session(CONFIRM, str(OUT))
    import swallow_rhythm_pairs       # exact higher / lower / tie counts of every paired comparison (cohort and session)
    swallow_rhythm_pairs.run(RAW, PHASES, CONFIRM, str(OUT), official_res=res, cycles=cyc)
    step("Confound checks (zero-swallow selection bias) ...")
    confound_checks.run(mc, str(OUT / "chew_cycles.csv"), str(OUT))
    step("Figures ...")
    figures.run(RAW, mc, str(OUT / "figures"))
    import figures_main
    figures_main.run(RAW, PHASES)
    import figures_rhythm            # Figures 2-4 and the graphical table of contents of the JOR text (revision i)
    figures_rhythm.run(RAW, PHASES)
    step("Consolidated manuscript (main + supporting information) ...")
    import make_article
    make_article.build()
    # the JNER package is frozen at commit c853f00 (84-adult cohort); it is no longer rebuilt
    print("Done ->", OUT)


if __name__ == "__main__":
    main()
