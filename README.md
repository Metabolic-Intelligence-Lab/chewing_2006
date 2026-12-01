# Chewing pauses mark swallows — chewing & swallowing sEMG pipeline

Reproducible pipeline built on a **validated line-by-line port of the lab's official
algorithm** (`analisi_chewing.py` → `src/official.py`; legacy chewing features reproduce
`database_finale_completo.xlsx` with r=1.000, 100% exact match; deglutition-event counts
r=0.996, 96% exact). Scope (JOR manuscript, revision h, 1 Dec 2026; JOR is the target journal; analysis cohort =
84 adults, the 23 minors excluded as a different population; confirmation session of November 2026 = 12 volunteers).
Revision h refocuses the paper on **one message: the pauses of the chewing rhythm recorded by a single masseter
channel mark most of the swallows signalled during eating, in the cohort and, with unchanged parameters, in the
confirmation session**; the submental channel and the correction of the earlier chew count are secondary
(one paragraph each in the main text, detail in the Supporting Information).

1. **Chewing pauses and the signalled swallows (cohort).** Two kinds of pause from the masseter channel alone:
   *bout ends* (long pauses, at least 3 s) and *rhythm gaps* (inter-cycle interval > 2× the recording's median, inside a
   bout). A bout end has a mark (hand raise logged by an operator at 1-s resolution) within 3 s in 62% of cases vs 30%
   by chance (×2.09; ×1.98 against an eating-period null; ×1.97–2.18 with pause thresholds of 2–4 s; ×1.70–2.24 in every
   questionnaire subgroup, denture wearers included); rhythm gaps in 41% vs 26% (×1.60); together they recover 82% of
   the marks (chance 49%). Inside the bouts the chewing rate drops by ~30% around the marks. The marks undercount the
   swallows, so every precision proxy is a lower bound; a hand raise could itself produce a pause (stated limitation).
   The gap rule was defined on the cohort after the bout-end analysis (exploratory there).
2. **Confirmation session.** 12 adult volunteers, eight recorded twice in succession (20 recordings, 87 marks), every
   parameter unchanged, scored inside the interval logged by the operator: bout end 67% vs 32% (×2.08,
   participant-bootstrap 95% CI 1.68–2.54; above chance in 12/12 participants; ×2.21 on the first recordings, ×1.65
   with p=0.068 on the 8 second recordings), rhythm gaps ×1.57 (not above chance alone for K of 2.5 and 3), bout ends +
   gaps recover 77% of the marks (chance 46%). Same signalled reference as the cohort: a test of the fixed parameters,
   not a validation against an instrumental reference.
3. **Chewing cycles per swallow.** One signalled swallow every 16.5 [13.5–23.0] chewing cycles in the cohort; in the
   confirmation session the cycles per signalled swallow are reproducible between the two recordings (ICC 0.98,
   0.91–1.00; n=8; within a session), unlike the bout-based metrics (cycles per bout 0.58, bout duration 0.59). Cycles
   per bout, which need no signal, follow the cycles per signalled swallow only in part (ρ 0.38 cohort, 0.76 session);
   the cycles per signalled swallow do not differ by dental status or swallowing difficulty (all p>0.35).
4. **The submental channel adds little.** During chewing it is locked to the masseter at zero lag (coherence 0.72,
   lag 0 ms in both samples): in-phase co-contraction and/or crosstalk, which the set-up cannot separate. The
   phase-end submental event (PSE) detector gated on the bout ends reaches ×1.30 (cohort) and ×1.57 (session) and
   recovers fewer marks than the bout ends; a PSE at a bout end raises P(mark) from 52% to 65% (Fisher p=0.048,
   clustered p=0.082) and from 33% to 61% (p=0.029, 0.055).
5. **Chewing cycles counted as envelope peaks** (1.59 Hz, matching the spectral peak 1.58 Hz). The legacy run-based
   count merged ~2.8 cycles per "chew"; kept only for the comparison in SI S3.

## Run
```
pip install -r requirements.txt
python analysis/run_all.py            # full pipeline -> outputs/ + report/ JOR docx (several minutes)
python analysis/verify_manuscript.py  # 163 numeric claims of the JOR main text vs the tables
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
  figures.py       diagnostic figures;  figures_main.py  Figures 1–2 of the paper, the submental summary (SI S12) and the
                   graphical TOC; Figure 3 (confirmation session) is drawn by confirmation.py
  docx_helpers.py  python-docx helpers
  make_article.py  JOR manuscript (revision h): main text, Supporting Information S1–S17, title page, cover letter,
                   graphical TOC, STROBE checklist
  make_article_jor_g.py  builder of revision g (confirmation session added to the bout-end framing), kept for reference
  make_article_jner.py  JNER Research article, frozen at commit c853f00 (not rebuilt; JOR was chosen)
  make_article_jor_v2a.py / make_article_jor_v1.py / make_article_bspc_v1.py  previous builders, kept for reference
analysis/run_all.py         end-to-end orchestrator (single cohort)
analysis/verify_manuscript.py  manuscript <-> tables gate (JOR 163 checks)
analysis/outputs/
  master_dataset.csv, swallow_events.csv (PSEs), chew_cycles.csv (peak cycles), qc_table.csv, qc_report.md
  tables/ CYC_legacy_*, CYC_detector_sensitivity, CYC_within_sequence, PE_* (bout-end timing), XT_* (co-activation),
          ABL_detectors, A_coordination_*, IV_*, ANN_*, SENS_*, DIR_*, EV_within_meal, CONF_selection_bias,
          RG_* (rhythm gaps), SUB_* (subgroups), CYC_device_counts, CS_* (confirmation session)
  figures/ fig1_setup_pipeline, fig2_boutend (cohort: bout ends, rhythm gaps), fig3_confirmation (confirmation session),
          fig_toc (main), fig_submental (S12), fig_rhythm_gaps, fig_within_episode, fig_* (SI/diagnostic)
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
