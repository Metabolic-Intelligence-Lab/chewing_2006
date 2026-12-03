# Swallowing reorganises the chewing rhythm: chewing and swallowing sEMG pipeline

Reproducible pipeline built on a **validated line-by-line port of the lab's official
algorithm** (`analisi_chewing.py` → `src/official.py`; legacy chewing features reproduce
`database_finale_completo.xlsx` with r=1.000, 100% exact match; deglutition-event counts
r=0.996, 96% exact). Scope: JOR manuscript, **revision i (2 Dec 2026), rewritten from scratch at the PI's request**
(revision h, "Chewing pauses mark swallows", is archived in `src/make_article_jor_h.py` and `report/frozen_rev_h/`).
Analysis cohort = 84 adults (the 23 minors excluded as a different population); confirmation session of November
2026 = 12 volunteers. The paper describes how the chewing rhythm recorded by a single wearable masseter channel
changes around the swallows that the participants signalled while eating a rice cake.

1. **Where the swallows fall (cohort).** 67% of the signalled swallows fall during chewing, 30% from 1 s before to
   8 s after a bout end (median 1.2 s after it) and 3% elsewhere. 62% of the bout ends have a signal within 3 s before
   or after them vs 30% by chance (×2.09; ×1.70–2.24 in every questionnaire subgroup, denture wearers included).
2. **The chewing cycles around a swallow (cohort; `swallow_rhythm.py`, tables `SR_*`).** The inter-cycle interval that
   contains the signal lasts 2.59× the recording's median interval (other intervals of the recording 0.98; longer in
   67/69 participants; 1.83× with cycles detected at 10% instead of 20% prominence, longer in 62/69); the neighbouring
   intervals 1.22 and 1.11. The last two cycles before the signal reach 0.91 and 0.90 of the median cycle peak and the
   first cycle after it 0.72 (other cycles 1.05; weaker in 59/69, 1 tie); strength recovers by the fourth cycle. A weaker
   cycle also follows long intervals without a signal (`swallow_rhythm_checks.py`: 0.68 vs 0.74 after intervals of
   2–5× the median, p=0.42; 0.63 vs 0.86 between 2 and 3.5×, p=0.032), so the weaker restart is largely a property
   of pauses in chewing. The masseter 0.1–0.3 s after the last peak is higher before pauses with a signal
   (0.32 vs 0.22; 37/48). Both envelopes are lower within 1.5 s of a signal than at random times (72/81): no separate
   swallow burst on either channel.
3. **Confirmation session (tests specified in advance in `analysis/PREREG_session_tests.md`, commit 1c6582e;
   run once with the code unchanged; tables `SRS_*`).** H1 longer interval: 1.69 vs 0.98, 5/7, one-sided p=0.039
   (criterion met; Holm 0.078). H2 masseter closure: not confirmed (0.17 vs 0.13, 4/7, p=0.406). H3 weaker first
   cycle: confirmed (0.93 vs 1.03, 6/7, p=0.016). Bout ends above chance in 12/12 participants (×2.08). The session
   shares the signalled reference of the cohort: a test of the fixed analysis, not a validation.
4. **Chewing cycles per signalled swallow.** 16.5 [13.5–23.0] in the cohort, 17.4 [13.8–31.0] in the session; ICC
   0.98 (0.91–1.00) between the two recordings of 8 participants, vs 0.58 for cycles per bout and 0.59 for bout
   duration. No difference by dental status (all p>0.35).
5. **The submental channel adds little.** During chewing it is locked to the masseter at zero lag (coherence 0.72,
   lag 0 ms in both samples). The phase-end submental event (PSE) detector reaches ×1.30 (cohort) and ×1.57 (session).
6. **Chewing cycles counted as envelope peaks** (1.59 Hz, matching the spectral peak 1.58 Hz). The legacy run-based
   count merged ~2.8 cycles per "chew"; kept only for the comparison in SI S3.

## Run
```
pip install -r requirements.txt
python analysis/run_all.py            # full pipeline -> outputs/ + report/ JOR docx (several minutes)
python analysis/verify_manuscript.py  # 254 numeric claims of the JOR main text (revision i) vs the tables and code
python analysis/verify_manuscript.py --profile jor   # 165 claims of the frozen revision-h text (report/frozen_rev_h)
```
The JNER package (`submission/JNER`, `src/make_article_jner.py`) is frozen at commit `c853f00` (175 checks
passing there); it is no longer rebuilt.
**Analysis cohort = 84 adults with a record in the study database**, one recording each (113 recorded:
23 minors and 6 recordings without a database row are excluded from every participant-level
analysis; `run_all.py` passes the cohort-filtered `official_res` to each module). Weight, BMI and
body fat % are missing in 7, 8 and 10 of the 84; no imputation, available-case analyses (Table 1 has
an n column). PSE-based
analyses use the 64 participants with ≥1 PSE; bout-based sequence metrics exist for all 84.
Sample indices are converted to time with each recording's **effective sampling rate**
(95.7–105.4 Hz from the 1-s timestamps; nominal 100 Hz would drift by up to 5.6 s). Seeds fixed.

## Layout
```
analisi_chewing.py   original lab script (reference algorithm)
analysis/src/
  official.py      faithful port (bouts/"phases", PSE candidates + gates, legacy chew features); analyze_all(ids=...)
  chew_cycles.py   peak-based chewing cycles (0.11-s median envelope, prominence ≥20% of bout p95, ≥0.35 s apart),
                   per-recording sequence descriptors, legacy-vs-peaks comparison, detector sensitivity,
                   device_counts() (dashboard chew/swallow counts from the database vs peaks, legacy count, marks)
  phase_end.py     bout-end timing of the marks: offsets/regions, bout-end marker vs PSE with the same circular-shift
                   null (whole recording + eating period), pause-threshold sensitivity, 2x2 at bout ends with Fisher
                   and GEE, paired timing
  crosstalk.py     in-bout co-activation: cross-spectral phase + coherence at the chewing peak, time-domain lag,
                   cycle-wise amplitude coupling, amplitude ratio
  rhythm_gaps.py   gaps in the chewing rhythm inside bouts vs the marks (exploratory): concordance (whole-recording and
                   eating-period nulls), K sensitivity, chewing-rate profile around in-bout marks, submental inside gaps
  subgroups.py     bout-end / gap concordance by questionnaire subgroup (chewing side, dentures, missing teeth, swallowing
                   difficulty, age >= 50) and sequence metrics by dental status (age-adjusted rank regression)
  ablation.py      stage-wise ablation of the PSE detector + baselines incl. the masseter-only bout end (1000 draws);
                   score_sets() is the shared scorer (optional span-restricted null)
  confirmation.py  confirmation session (validazione-groundtruth/): the same event sets with unchanged parameters,
                   scored inside the interval logged by the operator; subsets (first recordings, flagged recordings),
                   pause and gap thresholds, participant bootstrap, 2x2 at bout ends with a GEE clustered by participant,
                   in-bout co-activation, repeatability between the two recordings (ICC(1) with F-based interval)
  io_raw.py        raw txt parsing, real-time axis, effective fs estimate
  cohort.py        analysis_cohort() / analysis_cohort_valid_swallow() — single cohort definition (adults)
  merge.py         master_dataset.csv = official features + peak cycles + bout metrics + coordination + metadata
                   (swallow_n = PSE count; legacy sub-run count kept as swallow_runs_n)
  coordination.py  coordination_official(): chew<->PSE metrics (cycles per PSE from the peak count)
  stats.py         coupling correlations (Spearman + bootstrap CI, FDR) + partials (BMI, fat %, age, gender)
  swallowing.py    PSE descriptors per participant
  swallow_morphology.py per-event PSE shape (rise/decay/FWHM/sub-peaks)
  event_level.py   PSE morphology vs PSE order (mixed models, FDR, ICC)
  cycles.py        within-episode mixed models on the peak-based cycles (random intercept + slope, FDR, ICC), rhythm
  sensitivity.py   one-at-a-time sweep of the PSE detector params
  annotation_concordance.py  PSE vs marks (wall-clock aligned, effective fs)
  internal_validation.py  context loader (effective fs), in-scope concordance, nulls, semi-synthetic injection,
                   plausibility, pilot
  directionality.py  chew-band coherence + bivariate Granger with 100 circular-shift surrogates
  confound_checks.py  zero-PSE selection-bias check
  segmentation.py / statutil.py  shared helpers
  qc.py            QC report + official-port validation (all 113 recordings)
  swallow_rhythm.py  revision i (frozen at the pre-registration commit 1c6582e): A1 cycle-by-cycle profile around the
                   signals, A2 envelope at the start of the pauses inside a bout, A3 envelopes around the signals; run()
                   on the cohort (SR_*), run_session() on the confirmation session (SRS_*)
  swallow_rhythm_pairs.py  exact direction counts (higher / lower / tie) of every SR/SRS comparison, recomputed with the
                   frozen functions and the same seed (SR_pairs, SR_direction, SRS_pairs, SRS_direction)
  swallow_rhythm_checks.py  exploratory checks added after the session test: next-cycle peak by the length of the
                   preceding interval, long intervals with vs without a signal, A1 with a more sensitive cycle detector
  burst_shape.py   shape of the submental bursts (exploratory, cohort; SI S19): features, cross-validated AUC by
                   participant, selection-matched control
  figures.py       diagnostic figures;  figures_main.py  Figure 1 of the paper, the example recording (SI S12) and the
                   submental summary (SI S10);  figures_rhythm.py  Figures 2-4 and the graphical TOC (revision i);
                   fig3_confirmation (SI S9) is drawn by confirmation.py
  docx_helpers.py  python-docx helpers
  make_article.py  JOR manuscript (revision i): main text, Supporting Information S1–S19 (old sections renumbered,
                   new S5 = swallow rhythm and the pre-specified test, new S19 = shape of the submental bursts), title
                   page, cover letter, graphical TOC, STROBE
  make_article_jor_h.py  builder of revision h (chewing pauses), kept for reference
  make_article_jor_g.py  builder of revision g (confirmation session added to the bout-end framing), kept for reference
  make_article_jner.py  JNER Research article, frozen at commit c853f00 (not rebuilt; JOR was chosen)
  make_article_jor_v2a.py / make_article_jor_v1.py / make_article_bspc_v1.py  previous builders, kept for reference
analysis/run_all.py         end-to-end orchestrator (single cohort)
analysis/verify_manuscript.py  manuscript <-> tables gate (profile jor_i: 254 checks; jor: frozen revision h, 165)
analysis/PREREG_session_tests.md  tests of the confirmation session written down before they were run, with the outcome
analysis/outputs/
  master_dataset.csv, swallow_events.csv (PSEs), chew_cycles.csv (peak cycles), qc_table.csv, qc_report.md
  tables/ CYC_legacy_*, CYC_detector_sensitivity, CYC_within_sequence, PE_* (bout-end timing), XT_* (co-activation),
          ABL_detectors, A_coordination_*, IV_*, ANN_*, SENS_*, DIR_*, EV_within_meal, CONF_selection_bias,
          RG_* (rhythm gaps), SUB_* (subgroups), CYC_device_counts, CS_* (confirmation session),
          SR_* / SRS_* (chewing cycles around the signals, cohort / session, with SR_pairs / SR_direction and the
          checks SR_nextpeak_by_length, SR_long_intervals, SR_detector_sensitivity), BS_* (burst shape),
          CS_demographics (age and sex of the session, aggregates only)
  figures/ fig1_setup_pipeline (set-up, pipeline, schematic of the extracted variables), fig2_swallow_cohort,
          fig3_swallow_session, fig4_cycles_per_swallow, fig_toc (main text, revision i); fig_sr/fig_srs_swallow_rhythm
          (S5), fig3_confirmation (S9), fig_example_recording (S12), fig_submental (S10), fig_rhythm_gaps (S7),
          fig2_boutend (revision h only), fig_burst_shape / fig_burst_examples (S19), fig_within_episode,
          fig_* (SI/diagnostic)
analysis/report/
  JOR_Main_Text.docx, JOR_Supporting_Information.docx, JOR_Title_Page.docx, JOR_Cover_Letter.docx,
  JOR_Graphical_TOC.docx, JOR_STROBE_checklist.docx, Chewing_Swallowing_pipeline_EN.docx (main + figures + SI
  preview); JNER_* (alternative package, not in use)
```

## Data
`dati_raw/` + `phases/` (113 recordings, Oct 2025), `validazione-algoritmo/` (task-isolated
pilot: 2 participants, chew-only / swallow-only sessions) and `validazione-groundtruth/` (confirmation
session, Nov 2026: one folder per participant, `<name>-<trial>.txt` + `<name>-<trial>_phases.txt`; the
pipeline codes the participants P01.. by sorted folder name and writes no name) are subject data and
gitignored. In the confirmation session the stored files run on after the operator stopped the log, so
everything is scored inside the logged interval (START_RECORDING to STOP_RECORDING).

## Key facts (84-adult cohort; every number regenerated by the pipeline)
- **Marks.** 483 signalled swallows (3.2/min, 1.9 per bout end): 67% during ongoing chewing, 30% inside
  a bout-end window (−1 to +8 s), 3% elsewhere; the in-window marks 1.2 s after the bout end (median;
  25% at or before it). 56% of the 258 bout ends have a mark; with a median of 3 bout ends per participant
  the fraction is often 0 (23 participants) or 1 (22), with the same number of bouts.
- **Bout-end marker vs PSE.** Precision 62% vs 30% chance at 3 s (×2.09), 91% vs 73% at 10 s, recall
  33%/48%; PSE detector 34% vs 26% (×1.30) and 66% vs 58%, recall 15%/30%. Inside the window PSEs are
  placed at chance at 3 s (×1.00, p=0.52). Where both exist, the mark is 1.3 s from the bout end and 2.0 s
  from the PSE (p=0.17). P(mark | PSE at bout end) 65% vs 52% (Fisher p=0.048, GEE p=0.082); any
  candidate 64% vs 50% (Fisher p=0.030, GEE p=0.023).
- **Ablation.** No submental rule without the window exceeds ×1.23; the window alone gives ×1.30.
- **Co-activation.** Phase −2° (IQR −12° to 6°), coherence 0.72 (0.38–0.85) at 1.56 Hz, time-domain lag
  0 ms (|lag| ≤50 ms in 92%), amplitude ratio 0.79, cycle-wise ρ 0.37 (>0.8 in 2%). Whole-recording band
  coherence above surrogates in 94%, Granger bidirectional in 89%, no net direction.
- **Cycles.** 8372 peak cycles; 97 [84–115] per recording, 30 per bout, 1.59 [1.43–1.73] Hz; legacy
  0.45 chews/s vs 1.28 cycles/s (ρ=0.26 between the counts; merging factor ρ=0.87 with the envelope floor).
  Within-episode (random intercept + slope, FDR): rise time β=−0.062/SD, burst duration −0.042, peak
  +0.027, rate +0.028 (all pFDR≤0.041, small effects, ICC 0.08–0.74); area ns.
- **Coupling.** Chewing vs submental work rate ρ=0.37 (pFDR=0.014; 0.30 adjusted for BMI+age+gender;
  0.24, p=0.076 for fat % alone); cycle vs PSE counts ρ=0.23 (ns). Cycles per PSE 41 [22–64]; PSEs per
  participant 3 [1–4].
- **Confirmation session.** 87 marks in 28.5 logged minutes (3.1/min); 56% during a bout, 37% in a bout-end
  window. Bout end 67% vs 32% (×2.08 [1.68–2.54]), gaps 37% vs 23% (×1.57), bout ends + gaps recall 77% vs 46%,
  PSE 42% vs 27% (×1.57); pauses of 2–4 s ×1.61–2.08; first recordings ×2.21, second recordings ×1.65 (p=0.068,
  8 recordings), without the 2 flagged recordings ×2.02. Co-activation as in the cohort (coherence 0.72, lag
  0 ms, ratio 0.84, cycle-wise ρ 0.34; 11 participants). Repeatability (8 participants): cycles per signalled
  swallow ICC 0.98, marks per minute 0.94, cycle amplitude 0.98, cycles per bout 0.58, bout duration 0.59,
  chewing frequency −0.09 (little between-participant spread; 4% median difference).
- Amplitude is uncalibrated (arbitrary units); both reference electrodes on the zygomatic arches and a
  shared board ground, so crosstalk cannot be excluded by design (argued from the amplitude relation only).

## License
Code and documentation: [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/) — see `LICENSE`.
