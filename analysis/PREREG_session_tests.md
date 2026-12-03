# Pre-registration: swallow-locked chewing rhythm, confirmation session (November 2026)

Registered on 2 December 2026, before the analyses below were run on the confirmation session. The code that implements
them is `analysis/src/swallow_rhythm.py` as added in the same commit as this file; the session test is run once, with
that code unchanged, by `swallow_rhythm.run_session(<validazione-groundtruth>, analysis/outputs)`.

## What has and has not been seen of the session data
- The session was analysed for the pause and PSE concordance, the repeatability of the sequence metrics and the
  co-activation of the two channels (manuscript revisions g and h, 1 December 2026), and its traces were inspected.
- On 2 December 2026 the envelopes of both channels averaged around the signals (analysis A3 below) were computed on the
  session in an exploratory script. **A3 is therefore descriptive only and is not part of this confirmatory test.**
- Analyses A1 and A2 were defined and computed on the 2025 cohort only; they have not been computed on the session.

## Units and data
Participants are the units (12; the recordings of a participant are pooled). Only the interval logged by the operator is
used (signals and chewing cycles between START and the earlier of STOP and the end of the file). Cycle times are converted
to the clock of the signals (x 100 / effective sampling rate); all quantities are ratios within a recording.

## Parameters (constants of `swallow_rhythm.py`)
| Name | Value | Meaning |
|---|---|---|
| K | 4 | cycles of the same bout required on each side of the interval that contains a signal |
| PAUSE_MIN, PAUSE_MAX | 2.0, 5.0 | A2 pauses: intervals inside a bout of 2-5 times the median inter-cycle interval |
| MARK_PRE, MARK_POST | 0.5 s, 1.5 s | A2: a pause has a signal if one falls from 0.5 s before its start to 1.5 s after its end |
| FAR_S | 4 s | A2: a pause has no signal if none falls within 4 s of its midpoint |
| GUARD_S | 0.15 s | A2: the trace stops 0.15 s before the next chewing peak |
| CLOSURE | 0.1-0.3 s | A2 closure metric: mean masseter envelope after the last chewing peak |
| SILENCE | 0.5-1.0 s | A2 silence metric |
| ML_WIN, ML_CORE, ML_RAND | 6 s, 1.5 s, 20 | A3 window, core and random times per signal (descriptive) |
| MF | 11 samples | 0.11-s median filter of both envelopes |
| Normalisation | | intervals / participant's median within-bout interval; cycle peaks / median cycle peak; envelopes / 95th percentile inside the bouts |
| Aggregation | | median over a participant's events, then comparison across participants |
| SEED | 20261202 | random-time references and bootstrap |

## Hypotheses and tests
Primary (each one-sided Wilcoxon signed-rank test across participants, alpha = 0.05; Holm-adjusted p values are also
reported for the pair):
- **H1 (A1)**: the inter-cycle interval that contains a signal is longer, relative to the participant's median, than the
  other eligible intervals of the same bouts (`interval_+0_vs_other`, `p_greater`).
- **H2 (A2)**: in the pauses inside a bout, the masseter envelope 0.1-0.3 s after the last chewing peak is higher when the
  pause has a signal than when it has none (`masseter_closure`, `p_greater`), in the participants with both kinds of pause.

Secondary (one-sided, alpha = 0.05, not adjusted):
- **H3 (A1)**: the first chewing cycle after a signal is weaker than the other cycles (`cycle_peak_+1_vs_other`, `p_less`).

Everything else in the output tables is descriptive: the neighbouring intervals, the other cycle positions, the
random-time reference, the silence metric, the submental counterparts, the comparison after the bout ends and A3.

A hypothesis is reported as confirmed if its test meets the criterion; otherwise it is reported as not confirmed, with
the estimate and the number of participants in each direction. No parameter is changed after the session has been run.

## Basis: the 2025 cohort (same code, 2 December 2026)
| Metric | Signals | Reference | Participants in the predicted direction | p (one-sided) |
|---|---|---|---|---|
| H1 interval containing the signal / median | 2.59 | 0.98 (other intervals) | 67/69 | 3.7e-13 |
| H2 masseter closure (envelope / bout p95) | 0.32 | 0.22 (pauses without a signal) | 37/48 | 2.0e-5 |
| H3 first cycle after the signal / median peak | 0.72 | 1.05 (other cycles) | 60/69 | 1.4e-8 |
| (descriptive) interval before / after the containing one | 1.22 / 1.11 | 0.98 | 55/69, 51/69 | - |
| (descriptive) A3 masseter within 1.5 s of the signal | 0.18 | 0.28 (random times) | 72/81 lower | - |

With 12 participants and fewer eligible events than in the cohort, the session test has limited power, especially for
H2, which needs participants with both kinds of pause.

## Result of the registered test (run once, 2 December 2026, code unchanged from the registration commit)
Seven of the 12 participants had signals inside a bout with at least 4 cycles of the same bout on each side (18 events);
seven had both kinds of pause for H2 (27 pauses with a signal).

| Hypothesis | Session: signals vs reference | Participants in the predicted direction | p (one-sided) | Holm (H1, H2) | Outcome |
|---|---|---|---|---|---|
| H1 interval containing the signal | 1.69 vs 0.98 | 5/7 | 0.039 | 0.078 | criterion met (p < 0.05); not after Holm adjustment |
| H2 masseter closure | 0.17 vs 0.13 | 4/7 | 0.406 | 0.406 | not confirmed |
| H3 first cycle after the signal (secondary) | 0.93 vs 1.03 | 6/7 weaker | 0.016 | - | confirmed |
| A3 (descriptive) both channels within 1.5 s | masseter 0.18 vs 0.25; submental 0.17 vs 0.30 | 10/12 and 10/12 lower | - | - | descriptive |

Tables: analysis/outputs/tables/SRS_*.csv; figure: analysis/outputs/figures/fig_srs_swallow_rhythm.png.

## Corrections found in the audit of 3 December 2026 (the registered code and tests are unchanged)
- **Count of the Basis table, H3.** "60/69" counted one participant with an exact tie (signal and reference equal) as
  weaker, because the number weaker was derived as n minus the number higher. The exact count is 59 weaker, 1 tie and 9
  higher. In the session there are no ties for H1-H3 (5/7, 4/7 and 6/7 stand). Exact counts are now computed from the
  per-participant pairs by `analysis/src/swallow_rhythm_pairs.py`, which calls the frozen functions with the same seed.
- **Aggregation row.** The code takes the median over a participant's events for A1, as stated, but the mean of the
  participant's traces for A2 and A3 (`np.nanmean` and `np.mean` in `swallow_rhythm.py`). The registered test is the
  code; the text of the manuscript now describes it this way.

## Exploratory checks added after the test (3 December 2026, cohort only; the registered test is unchanged)
`analysis/src/swallow_rhythm_checks.py`, tables `SR_nextpeak_by_length`, `SR_long_intervals`, `SR_detector_sensitivity`.
- **H3 is not specific to the signals.** The cycle after any long interval is weaker, and more so the longer the interval
  (next peak 1.08 of the median after intervals of 0.8-1.2 times the median, 0.78 after 2-3 times, 0.65 after 3-5
  times). Among intervals of 2-5 times the median, the cycle after an interval with a signal is not clearly weaker than
  after one with no signal within 4 s (0.68 vs 0.74; 17/29 weaker; p=0.42), although the intervals with a signal are
  longer (3.25 vs 2.60). Between 2 and 3.5 times (lengths 2.75 vs 2.33) it is weaker (0.63 vs 0.86; 13/19; p=0.032).
- **Detector sensitivity of H1.** With cycles detected at a prominence of 10% instead of 20% of the bout's 95th
  percentile (9330 instead of 8372 cycles), the interval containing the signal is 1.83 times the median (other intervals
  0.98; longer in 62/69 participants): smaller, still present.

