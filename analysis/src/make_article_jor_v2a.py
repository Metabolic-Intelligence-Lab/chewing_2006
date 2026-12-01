"""Manuscript builder, Journal of Oral Rehabilitation format (second JOR version,
October 2026: reframed around the bout-end timing result after the internal
review; the first JOR draft is kept as make_article_jor_v1.py, the BSPC draft as
make_article_bspc_v1.py).

Outputs (analysis/report/):
  JOR_Main_Text.docx               title block, acknowledgments, structured abstract,
                                   sections 1-4, references, tables, figure legends
  JOR_Supporting_Information.docx  S1-S14
  JOR_Title_Page.docx, JOR_Cover_Letter.docx, JOR_Graphical_TOC.docx
  Chewing_Swallowing_pipeline_EN.docx  main + figures + SI (internal preview)

Every number in the prose is read from the pipeline tables (outputs/tables) so
that verify_manuscript.py can recompute it. Detected submental events are
called phase-end submental events (PSEs): submental bursts at the end of a
masticatory bout, compatible with a terminal swallow, never confirmed swallows.
"""
from __future__ import annotations

import pathlib
import re

import numpy as np
import pandas as pd
from docx import Document
from docx.shared import Pt

import cohort
from docx_helpers import (h, para, caption, add_figure, add_table, f2, f3, fp, _nd,
                          TAB, FIG, OUT, REPORT, CENTER)

ROOT = pathlib.Path(__file__).resolve().parents[2]
CODE_URL = "https://github.com/Metabolic-Intelligence-Lab/chewing_2006"

# ============================================================ references
# All Crossref-verified (title/first author/journal/year/DOI).
REFS = {
    "riente2023": "Riente A, Abeltino A, Serantoni C, Bianchetti G, De Spirito M, Capezzone S, et al. Evaluation of the chewing pattern through an electromyographic device. Biosensors. 2023;13(7):749. doi:10.3390/bios13070749",
    "riente2024": "Riente A, Abeltino A, Bianchetti G, Serantoni C, De Spirito M, Pitocco D, et al. Assessment of the influence of chewing pattern on glucose homeostasis through linear regression model. Nutrition. 2024;125:112481. doi:10.1016/j.nut.2024.112481",
    "riente2025": "Riente A, Abeltino A, Serantoni C, De Giulio MM, Bianchetti G, et al. Using quantitative masticatory dysfunction to inform pain management in trigeminal neuralgia through electromyographic monitoring. J Oral Pathol Med. 2025;54:863-871. doi:10.1111/jop.70035",
    "hiiemae1999": "Hiiemae KM, Palmer JB. Food transport and bolus formation during complete feeding sequences on foods of different initial consistency. Dysphagia. 1999;14(1):31-42. doi:10.1007/PL00009582",
    "palmer1992": "Palmer JB, Rudin NJ, Lara G, Crompton AW. Coordination of mastication and swallowing. Dysphagia. 1992;7(4):187-200. doi:10.1007/BF02493469",
    "matsuo2008": "Matsuo K, Palmer JB. Anatomy and physiology of feeding and swallowing: normal and abnormal. Phys Med Rehabil Clin N Am. 2008;19(4):691-707. doi:10.1016/j.pmr.2008.06.001",
    "okada2007": "Okada A, Honma M, Nomura S, Yamada Y. Oral behavior from food intake until terminal swallow. Physiol Behav. 2007;90(1):172-179. doi:10.1016/j.physbeh.2006.09.032",
    "pereira2016": "Pereira LJ, van der Bilt A. The influence of oral processing, food perception and social aspects on food consumption: a review. J Oral Rehabil. 2016;43(8):630-648. doi:10.1111/joor.12395",
    "robinson2014": "Robinson E, Almiron-Roig E, Rutters F, de Graaf C, Forde CG, Tudur Smith C, et al. A systematic review and meta-analysis examining the effect of eating rate on energy intake and hunger. Am J Clin Nutr. 2014;100(1):123-151. doi:10.3945/ajcn.113.081745",
    "zhu2013": "Zhu Y, Hsu WH, Hollis JH. Increasing the number of masticatory cycles is associated with reduced appetite and altered postprandial plasma concentrations of gut hormones, insulin and glucose. Br J Nutr. 2013;110(2):384-390. doi:10.1017/S0007114512005053",
    "baijens2016": "Baijens LW, Clave P, Cras P, Ekberg O, Forster A, Kolb GF, et al. European Society for Swallowing Disorders - European Union Geriatric Medicine Society white paper: oropharyngeal dysphagia as a geriatric syndrome. Clin Interv Aging. 2016;11:1403-1428. doi:10.2147/CIA.S107750",
    "castroflorio2008": "Castroflorio T, Bracco P, Farina D. Surface electromyography in the assessment of jaw elevator muscles. J Oral Rehabil. 2008;35(8):638-645. doi:10.1111/j.1365-2842.2008.01864.x",
    "po2011": "Po JMC, Kieser JA, Gallo LM, Tesenyi AJ, Herbison P, Farella M. Time-frequency analysis of chewing activity in the natural environment. J Dent Res. 2011;90(10):1206-1210. doi:10.1177/0022034511416669",
    "sazonov2008": "Sazonov E, Schuckers S, Lopez-Meyer P, Makeyev O, Sazonova N, Melanson EL, et al. Non-invasive monitoring of chewing and swallowing for objective quantification of ingestive behavior. Physiol Meas. 2008;29(5):525-541. doi:10.1088/0967-3334/29/5/001",
    "palmerpm1999": "Palmer PM, Luschei ES, Jaffe D, McCulloch TM. Contributions of individual muscles to the submental surface electromyogram during swallowing. J Speech Lang Hear Res. 1999;42(6):1378-1391. doi:10.1044/jslhr.4206.1378",
    "vaiman2004": "Vaiman M, Eviatar E, Segal S. Surface electromyographic studies of swallowing in normal subjects: a review of 440 adults. Report 1. Quantitative data: timing measures. Otolaryngol Head Neck Surg. 2004;131(4):548-555. doi:10.1016/j.otohns.2004.03.013",
    "vaiman2009": "Vaiman M, Eviatar E. Surface electromyography as a screening method for evaluation of dysphagia and odynophagia. Head Face Med. 2009;5:9. doi:10.1186/1746-160X-5-9",
    "crary2006": "Crary MA, Carnaby Mann GD, Groher ME. Biomechanical correlates of surface electromyography signals obtained during swallowing by healthy adults. J Speech Lang Hear Res. 2006;49(1):186-193. doi:10.1044/1092-4388(2006/015)",
    "ertekin1996": "Ertekin C, Aydogdu I, Yuceyar N. Piecemeal deglutition and dysphagia limit in normal subjects and in patients with swallowing disorders. J Neurol Neurosurg Psychiatry. 1996;61(5):491-496. doi:10.1136/jnnp.61.5.491",
    "monaco2008": "Monaco A, Cattaneo R, Spadaro A, Giannoni M. Surface electromyography pattern of human swallowing. BMC Oral Health. 2008;8:6. doi:10.1186/1472-6831-8-6",
    "constantinescu2018": "Constantinescu G, Kuffel K, Aalto D, Hodgetts W, Rieger J. Evaluation of an automated swallow-detection algorithm using visual biofeedback in healthy adults and head and neck cancer survivors. Dysphagia. 2018;33(3):345-357. doi:10.1007/s00455-017-9859-2",
    "schultheiss2014": "Schultheiss C, Schauer T, Nahrstaedt H, Seidl RO. Automated detection and evaluation of swallowing using a combined EMG/bioimpedance measurement system. ScientificWorldJournal. 2014;2014:405471. doi:10.1155/2014/405471",
    "mercado2025": "Mercado-Villegas JS, Orozco-Arroyave JR, Orozco-Duque A, et al. Automatic detection of swallowing events based on surface electromyography. J Electromyogr Kinesiol. 2025;85:103081. doi:10.1016/j.jelekin.2025.103081",
    "shin2024": "Shin B, Lee SH, Kwon K, Lee YJ, Crispe N, Ahn SY, et al. Automatic clinical assessment of swallowing behavior and diagnosis of silent aspiration using wireless multimodal wearable electronics. Adv Sci. 2024;11(34):2404211. doi:10.1002/advs.202404211",
    "amft2008": "Amft O, Troster G. Recognition of dietary activity events using on-body sensors. Artif Intell Med. 2008;42(2):121-136. doi:10.1016/j.artmed.2007.11.007",
    "dudik2015": "Dudik JM, Coyle JL, Sejdic E. Dysphagia screening: contributions of cervical auscultation signals and modern signal-processing techniques. IEEE Trans Hum Mach Syst. 2015;45(4):465-477. doi:10.1109/THMS.2015.2408615",
    "kalantarian2015": "Kalantarian H, Alshurafa N, Le T, Sarrafzadeh M. Monitoring eating habits using a piezoelectric sensor-based necklace. Comput Biol Med. 2015;58:46-55. doi:10.1016/j.compbiomed.2015.01.005",
    "inostroza2025": "Inostroza-Allende F, Soto-Fernandez P, Berretin-Felix G. Wearable electronic devices for monitoring mastication and swallowing in adults: a scoping review. Rev CEFAC. 2025;27(4):e4724. doi:10.1590/1982-0216/20252744724",
    "nordander2003": "Nordander C, Willner J, Hansson GA, Larsson B, Unge J, Granquist L, et al. Influence of the subcutaneous fat layer, as measured by ultrasound, skinfold calipers and BMI, on the EMG amplitude. Eur J Appl Physiol. 2003;89(6):514-519. doi:10.1007/s00421-003-0819-1",
    "stepp2012": "Stepp CE. Surface electromyography for speech and swallowing systems: measurement, analysis, and interpretation. J Speech Lang Hear Res. 2012;55(4):1232-1246. doi:10.1044/1092-4388(2011/11-0214)",
}


class _Cites:
    """Numbers references in order of first citation; cite() returns a marker
    rendered by para_cited()."""
    def __init__(self):
        self.order = []

    def __call__(self, keys):
        nums = []
        for k in [k.strip() for k in keys.split(",") if k.strip()]:
            if k not in REFS:
                raise KeyError(f"unknown reference key: {k}")
            if k not in self.order:
                self.order.append(k)
            nums.append(self.order.index(k) + 1)
        return "⟦" + ",".join(str(n) for n in nums) + "⟧"


cite = _Cites()
_WORDS = {"main": 0}


def _fmt_nums(s):
    nums = sorted(set(int(x) for x in s.split(",")))
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(str(nums[i]) if j - i < 2 else f"{nums[i]}-{nums[j]}")
        if j - i == 1:
            out[-1] = f"{nums[i]},{nums[j]}"
        i = j + 1
    return ",".join(out)


def para_cited(doc, text, size=11, count=True, italic=False):
    """Paragraph with ⟦n,m⟧ citation markers rendered as superscript numbers."""
    text = _nd(text)
    p = doc.add_paragraph()
    parts = re.split(r"(⟦[^⟧]*⟧)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("⟦"):
            r = p.add_run(_fmt_nums(part[1:-1])); r.font.superscript = True; r.font.size = Pt(size)
        else:
            r = p.add_run(part); r.font.size = Pt(size); r.italic = italic
    if count:
        _WORDS["main"] += len(re.sub(r"⟦[^⟧]*⟧", "", text).split())
    return p


def _doc():
    d = Document()
    d.styles["Normal"].font.name = "Calibri"
    d.styles["Normal"].font.size = Pt(11)
    return d


def _pct(x, nd=0):
    return f"{100 * float(x):.{nd}f}"


def _s1(x):
    """One decimal, never '-0.0'."""
    v = f"{float(x):.1f}"
    return "0.0" if v == "-0.0" else v


def _iqr(s, nd=1, unit=""):
    s = pd.to_numeric(s, errors="coerce").dropna()
    if not len(s):
        return "-"
    return f"{s.median():.{nd}f} [{s.quantile(.25):.{nd}f}-{s.quantile(.75):.{nd}f}]{unit}"


def P(s):
    return ("p" + s) if s.startswith("<") else ("p=" + s)


def PF(s):
    return ("pFDR" + s) if s.startswith("<") else ("pFDR=" + s)


# ============================================================ numbers
def numbers():
    """Every scalar quoted in the prose, read from the pipeline outputs."""
    N = {}
    M = pd.read_csv(OUT / "master_dataset.csv")
    demo = cohort.adults(M); dvs = demo[demo.valid_swallow]
    Q = pd.read_csv(OUT / "qc_table.csv")
    N.update(n_recorded=len(Q), n_minor=int(Q.minor.sum()), n_nometa=int(Q.age.isna().sum()),
             n_cohort=len(demo), n_valid=int(demo.valid_swallow.sum()))
    N["n_zero"] = N["n_cohort"] - N["n_valid"]
    N["pct_valid"] = _pct(N["n_valid"] / N["n_cohort"])
    N["women"] = int((demo.sex == "Donna").sum()); N["men"] = int((demo.sex == "Uomo").sum())
    N["age_med"] = f"{demo.age.median():.0f}"; N["age_min"] = f"{demo.age.min():.0f}"; N["age_max"] = f"{demo.age.max():.0f}"
    qc = Q[Q.ID.isin(demo.ID)]
    N.update(dur_min=f"{qc.duration_s.min():.0f}", dur_med=f"{qc.duration_s.median():.0f}", dur_max=f"{qc.duration_s.max():.0f}",
             fs_min=f"{qc.fs_hz.min():.1f}", fs_max=f"{qc.fs_hz.max():.1f}", xcorr_ch_med=f"{qc.xcorr_ch1_ch2.median():.2f}")
    PV = pd.read_csv(OUT / "qc_port_validation.csv").set_index("feature")
    N.update(port_n=int(PV.loc["number of chews", "n"]), port_chew_r=f"{PV.loc['number of chews', 'r']:.3f}",
             port_deg_r=f"{PV.loc['number of deglutition events', 'r']:.3f}",
             port_deg_exact=f"{PV.loc['number of deglutition events', 'exact_match_pct']:.0f}",
             port_deg_nmis=int(round((100 - PV.loc['number of deglutition events', 'exact_match_pct']) / 100 * PV.loc['number of deglutition events', 'n'])))
    # ---- chewing cycles and the legacy run count
    CL = pd.read_csv(TAB / "CYC_legacy_summary.csv").iloc[0]
    N.update(leg_per_s=f"{CL.legacy_per_s_median:.2f}", cyc_per_s=f"{CL.cycles_per_s_median:.2f}",
             leg_ratio=f"{CL.ratio_median:.1f}", leg_ratio_q1=f"{CL.ratio_q1:.1f}", leg_ratio_q3=f"{CL.ratio_q3:.1f}",
             leg_floor_pct=_pct(CL.frac_floor_ge_1), leg_rho=f"{CL.rho_legacy_vs_cycles_per_s:.2f}",
             leg_tcyc=f"{CL.legacy_cycle_time_median:.2f}", leg_lt13_pct=_pct(CL.frac_ratio_lt_1p3),
             welch_med=f"{CL.welch_peak_median:.2f}", welch_q1=f"{CL.welch_peak_q1:.2f}", welch_q3=f"{CL.welch_peak_q3:.2f}",
             cycrate_med=f"{CL.cycle_rate_median:.2f}", cycrate_q1=f"{CL.cycle_rate_q1:.2f}", cycrate_q3=f"{CL.cycle_rate_q3:.2f}",
             cyc_welch_rho=f"{CL.rho_cycle_rate_vs_welch:.2f}", cyc_welch_ratio=f"{CL.ratio_cycle_rate_to_welch_median:.2f}",
             cyc_welch_15=_pct(CL.frac_cycle_rate_within_15pct_of_welch))
    CS = pd.read_csv(TAB / "CYC_detector_sensitivity.csv")
    N.update(cycsens_min=f"{CS.rank_corr_vs_default.min():.2f}", cycsens_lo=int(CS.total_cycles.min()), cycsens_hi=int(CS.total_cycles.max()))
    CYC = pd.read_csv(OUT / "chew_cycles.csv"); CYC = CYC[CYC.ID.isin(demo.ID)]
    N.update(n_cycles_tot=len(CYC), cyc_dur_med=f"{CYC.duration_s.median():.2f}", cyc_rise_med=f"{CYC.rise_time_s.median():.2f}")
    N.update(cyc_n=_iqr(demo.chew_n, 0), chew_freq=_iqr(demo.chew_freq_hz, 2), cyc_dur=_iqr(demo.chew_tcyc_s, 2),
             bouts=_iqr(demo.bout_n, 0), bout_dur=_iqr(demo.bout_dur_s, 0), first_bout=_iqr(demo.first_bout_s, 0),
             cyc_per_bout=_iqr(demo.cycles_per_bout, 0), chew_active=_iqr(demo.chew_active_s, 0),
             chew_wr=_iqr(demo.chew_work_rate, 3), sw_wr=_iqr(dvs.swallow_work_rate, 3),
             leg_n=_iqr(demo.chew_n_legacy, 0), leg_tcyc_iqr=_iqr(demo.chew_tcyc_legacy_s, 2),
             cyc_first_bout=_iqr(demo.cycles_first_bout, 0),
             cyc_per_pse=_iqr(dvs.chews_per_swallow, 0), pse_n_med=_iqr(dvs.swallow_n, 0),
             pse_rate=_iqr(dvs.swallow_rate_per_min, 1), frac_phases=_iqr(dvs.frac_phases_with_swallow, 2),
             latency=_iqr(dvs.post_phase_swallow_latency_s, 1), latency_n=int(dvs.post_phase_swallow_latency_s.notna().sum()),
             opt=_iqr(dvs.oral_processing_time_s, 1), xcorr_peak=_iqr(dvs.xcorr_peak, 2),
             bmi=_iqr(demo.bmi, 1), fat=_iqr(demo.fat_pct, 1), height=_iqr(demo.height_cm, 0), weight=_iqr(demo.weight_kg, 1))
    # ---- PSE funnel and events
    EV = pd.read_csv(OUT / "swallow_events.csv")
    N.update(n_pse=len(EV), n_pse_subj=int(EV.ID.nunique()), pse_dur=_iqr(EV.duration_s, 2), pse_rise=_iqr(EV.rise_time_s, 2),
             pse_fwhm=_iqr(EV.fwhm_s, 2), pse_sub=_iqr(EV.n_subpeaks, 0), pse_piecemeal_pct=_pct((EV.n_subpeaks >= 2).mean()))
    RR = pd.read_csv(TAB / "IV_reject_reasons.csv").set_index("reject_reason")["n"]
    g = lambda k: int(RR.get(k, 0))
    N.update(n_cand=int(RR.sum()), n_excl=g("excluded_zone"), n_outwin=g("outside_window"), n_rej_mast=g("masseter"),
             n_rej_dur=g("duration"), n_rej_amp=g("amplitude"))
    N["n_inwin"] = N["n_cand"] - N["n_excl"] - N["n_outwin"]
    N["pct_outwin"] = _pct((N["n_excl"] + N["n_outwin"]) / N["n_cand"])
    CA = pd.read_csv(TAB / "IV_candidates.csv")
    N.update(max_sc=f"{CA.sc_per_s.max():.1f}", max_dar=f"{CA.dar.max():.2f}")
    IS = pd.read_csv(TAB / "IV_inscope_summary.csv").iloc[0]
    N.update(n_marks=int(IS.total_annotated), zero_marks=int(IS.zero_detection_annotations),
             zero_insc=int(IS.zero_detection_in_scope_annotations), react=f"{IS.reaction_offset_s:.1f}",
             marks_per_min=f"{IS.total_annotated / (qc.duration_s.sum() / 60):.1f}", recall_in10_corr=_pct(IS.recall_in_scope_corr_tol10))
    NU = pd.read_csv(TAB / "IV_null_concordance.csv")
    def nu(null, metric, tol):
        return NU[(NU.null == null) & (NU.metric == metric) & (NU.tol_s == tol)].iloc[0]
    for tol in (3, 5, 10):
        r = nu("shift", "specificity", tol)
        N[f"prec{tol}"] = _pct(r.observed); N[f"prec{tol}_null"] = _pct(r.null_mean); N[f"prec{tol}_enr"] = f"{r.enrichment:.2f}"; N[f"prec{tol}_p"] = fp(r.p_value)
        r = nu("in_window", "specificity", tol)
        N[f"inw{tol}_enr"] = f"{r.enrichment:.2f}"; N[f"inw{tol}_p"] = fp(r.p_value)
    AN = pd.read_csv(TAB / "ANN_concordance_summary.csv").iloc[0]
    N.update(offset_med=f"{AN.offset_median_s:.1f}", count_rho=f"{AN.count_spearman_rho:.2f}", count_p=fp(AN.count_spearman_p))
    SM = pd.read_csv(TAB / "IV_semisynthetic_recall.csv").set_index("alpha")
    for a, k in ((0.5, "05"), (1.0, "1"), (2.0, "2")):
        N[f"semi{k}"] = _pct(SM.loc[a, "recall_v1"]); N[f"semi{k}_lo"] = _pct(SM.loc[a, "recall_ci_lo"]); N[f"semi{k}_hi"] = _pct(SM.loc[a, "recall_ci_hi"])
    N.update(semi_n=int(SM.n_injected.iloc[0]), semi_rec=int(SM.n_recordings.iloc[0]))
    FPp = pd.read_csv(TAB / "IV_semisynthetic_fp.csv").set_index("region")
    N.update(fp_win=f"{FPp.loc['phase_end_window', 'events_per_min']:.1f}", fp_out=f"{FPp.loc['outside_window', 'events_per_min']:.1f}")
    PL = pd.read_csv(TAB / "IV_plausibility_summary.csv")
    fr = PL[PL.metric == "fractions"].iloc[0]
    N.update(mast_lt1=_pct(fr.frac_mast_ratio_phase_lt1), fwhm_lit=_pct(fr.frac_fwhm_in_lit_range))
    mr = PL[PL.metric == "mast_ratio_phase"].set_index("group")
    N.update(mr_acc=f"{mr.loc['accepted', 'median']:.2f}", mr_rej=f"{mr.loc['rejected_in_window', 'median']:.2f}",
             mr_p=fp(mr.loc["accepted", "p_mwu_accepted_vs_rejected_in_window"]), n_rej_inwin=int(mr.loc["rejected_in_window", "n"]))
    PP = pd.read_csv(TAB / "IV_pilot_summary.csv"); pp = PP[PP.pair == "POOLED_INCLUDED"].iloc[0]
    N.update(pilot_chew=f"{pp.chew_events_per_min:.1f}", pilot_swal=f"{pp.swal_events_per_min:.1f}",
             pilot_pairs=int(pp.n_pairs_included), pilot_tot=int(pp.n_pairs_total), pilot_subj=int(pp.n_subjects))
    AB = pd.read_csv(TAB / "ABL_detectors.csv"); N["abl"] = AB
    a3 = AB[AB.tol_s == 3.0].set_index("detector"); a10 = AB[AB.tol_s == 10.0].set_index("detector")
    for k in ("boutend", "cand", "excl", "window", "pse", "amp25", "amp50", "mastquiet", "dominance"):
        N[f"abl_{k}_n"] = int(a3.loc[k, "n_events"]); N[f"abl_{k}_rate"] = f"{a3.loc[k, 'events_per_min']:.1f}"
        N[f"abl_{k}_prec"] = _pct(a3.loc[k, "precision"]); N[f"abl_{k}_null"] = _pct(a3.loc[k, "null_precision_mean"])
        N[f"abl_{k}_enr"] = f"{a3.loc[k, 'enrichment']:.2f}"; N[f"abl_{k}_rec"] = _pct(a3.loc[k, "recall"]); N[f"abl_{k}_p"] = fp(a3.loc[k, "p_value"])
        N[f"abl10_{k}_prec"] = _pct(a10.loc[k, "precision"]); N[f"abl10_{k}_null"] = _pct(a10.loc[k, "null_precision_mean"])
        N[f"abl10_{k}_enr"] = f"{a10.loc[k, 'enrichment']:.2f}"; N[f"abl10_{k}_rec"] = _pct(a10.loc[k, "recall"])
    nowin = [a3.loc[k, "enrichment"] for k in ("amp25", "amp50", "mastquiet", "dominance")]
    N["abl_nowin_max_enr"] = f"{max(nowin):.2f}"
    SE = pd.read_csv(TAB / "SENS_swallow_params.csv")
    nd_ = SE[~SE.parameter.isin({"(default)", "min_pause_s", "adaptive_percentile"})]
    N.update(sens_min=f"{nd_.rank_corr_vs_default.min():.2f}", sens_pause=f"{SE[SE.parameter == 'min_pause_s'].rank_corr_vs_default.min():.2f}",
             sens_pct=f"{SE[SE.parameter == 'adaptive_percentile'].rank_corr_vs_default.min():.2f}",
             sens_win_lo=int(SE[SE.parameter == 'post_phase_end_s'].total_events.min()), sens_win_hi=int(SE[SE.parameter == 'post_phase_end_s'].total_events.max()))
    # ---- bout-end timing
    PE = pd.read_csv(TAB / "PE_summary.csv").iloc[0]; N["PE"] = PE
    N.update(pe_marks=int(PE.n_marks), pe_ends=int(PE.n_bout_ends), pe_marks_per_end=f"{PE.marks_per_bout_end:.1f}",
             pe_inwin=_pct(PE.frac_marks_in_window), pe_inbout=_pct(PE.frac_marks_in_bout), pe_before=_pct(PE.frac_marks_before_first_bout),
             pe_off_med=_s1(PE.window_mark_offset_median), pe_off_q1=_s1(PE.window_mark_offset_q1), pe_off_q3=_s1(PE.window_mark_offset_q3),
             pe_none_ends=f"{PE.none_group_bout_ends_median:.0f}", pe_all_ends=f"{PE.all_group_bout_ends_median:.0f}",
             pe_groups_ends=(f"median {PE.all_group_bout_ends_median:.0f} bout ends in both groups"
                             if round(PE.all_group_bout_ends_median) == round(PE.none_group_bout_ends_median)
                             else f"median {PE.all_group_bout_ends_median:.0f} and {PE.none_group_bout_ends_median:.0f} bout ends"),
             pe_ends_mark=_pct(PE.frac_bout_ends_with_mark), pe_ends_pse=_pct(PE.frac_bout_ends_with_pse), pe_ends_cand=_pct(PE.frac_bout_ends_with_cand),
             pe_subj_med=f"{PE.subj_frac_ends_with_mark_median:.2f}", pe_subj_q1=f"{PE.subj_frac_ends_with_mark_q1:.2f}", pe_subj_q3=f"{PE.subj_frac_ends_with_mark_q3:.2f}",
             pe_all=int(PE.n_subjects_all_ends_marked), pe_none=int(PE.n_subjects_no_end_marked))
    PC = pd.read_csv(TAB / "PE_boutend_concordance.csv"); N["PC"] = PC
    for k in ("boutend", "pse", "boutend_p2", "boutend_mid", "boutend_or_pse"):
        for tol in (2, 3, 5, 10):
            r = PC[(PC.detector == k) & (PC.tol_s == tol)].iloc[0]
            N[f"pc_{k}_{tol}_prec"] = _pct(r.precision); N[f"pc_{k}_{tol}_null"] = _pct(r.null_precision_mean)
            N[f"pc_{k}_{tol}_enr"] = f"{r.enrichment:.2f}"; N[f"pc_{k}_{tol}_p"] = fp(r.p_value); N[f"pc_{k}_{tol}_rec"] = _pct(r.recall)
        N[f"pc_{k}_n"] = int(PC[PC.detector == k].n_events.iloc[0])
    TT = pd.read_csv(TAB / "PE_2x2.csv").set_index("rule"); N["TT"] = TT
    for key, lab in (("PSE in window", "pse"), ("any submental candidate in window", "cand")):
        r = TT.loc[key]
        N[f"tt_{lab}_p1"] = _pct(r.p_mark_given_rule); N[f"tt_{lab}_lo1"] = _pct(r.ci_lo_rule); N[f"tt_{lab}_hi1"] = _pct(r.ci_hi_rule)
        N[f"tt_{lab}_p0"] = _pct(r.p_mark_given_norule); N[f"tt_{lab}_lo0"] = _pct(r.ci_lo_norule); N[f"tt_{lab}_hi0"] = _pct(r.ci_hi_norule)
        N[f"tt_{lab}_rr"] = f"{r.risk_ratio:.2f}"; N[f"tt_{lab}_or"] = f"{r.odds_ratio:.2f}"; N[f"tt_{lab}_p"] = fp(r.fisher_p)
        N[f"tt_{lab}_a"] = int(r.a_rule_mark); N[f"tt_{lab}_b"] = int(r.b_rule_nomark); N[f"tt_{lab}_c"] = int(r.c_norule_mark); N[f"tt_{lab}_d"] = int(r.d_norule_nomark)
        N[f"tt_{lab}_npos"] = int(r.n_rule_pos); N[f"tt_{lab}_nneg"] = int(r.n_rule_neg)
    PS = pd.read_csv(TAB / "PE_pairs_summary.csv").iloc[0]
    N.update(pair_n=int(PS.n_pairs), pair_rec=int(PS.n_recordings), pair_end=f"{PS.median_abs_end:.1f}", pair_pse=f"{PS.median_abs_pse:.1f}",
             pair_pse_closer=_pct(PS.frac_pse_closer), pair_p=fp(PS.wilcoxon_p), pair_off_end=f"{PS.median_off_end:.1f}", pair_off_pse=f"{PS.median_off_pse:.1f}")
    PSUB = pd.read_csv(TAB / "PE_subject.csv"); N["PSUB"] = PSUB
    # ---- in-bout co-activation
    XT = pd.read_csv(TAB / "XT_summary.csv").iloc[0]; N["XT"] = XT
    N.update(xt_n=int(XT.n), xt_peak=f"{XT.peak_hz_median:.2f}", xt_coh=f"{XT.coherence_median:.2f}", xt_coh_q1=f"{XT.coherence_q1:.2f}", xt_coh_q3=f"{XT.coherence_q3:.2f}",
             xt_phase=f"{XT.phase_deg_median:.0f}", xt_phase_q1=f"{XT.phase_deg_q1:.0f}", xt_phase_q3=f"{XT.phase_deg_q3:.0f}", xt_phase30=_pct(XT.frac_abs_phase_lt30),
             xt_ilag=f"{XT.implied_lag_ms_median:.0f}", xt_lag=f"{XT.lag_ms_median:.0f}", xt_lag_q1=f"{XT.lag_ms_q1:.0f}", xt_lag_q3=f"{XT.lag_ms_q3:.0f}",
             xt_lag50=_pct(XT.frac_abs_lag_le50), xt_lag200=_pct(XT.frac_abs_lag_ge200), xt_xc=f"{XT.xcorr_hp_median:.2f}",
             xt_ratio=f"{XT.amp_ratio_median:.2f}", xt_ratio_q1=f"{XT.amp_ratio_q1:.2f}", xt_ratio_q3=f"{XT.amp_ratio_q3:.2f}",
             xt_r=f"{XT.r_cycle_median:.2f}", xt_r_q1=f"{XT.r_cycle_q1:.2f}", xt_r_q3=f"{XT.r_cycle_q3:.2f}", xt_r08=_pct(XT.frac_r_gt08), xt_r05=_pct(XT.frac_r_lt05))
    # ---- coupling, directionality, within-meal
    A = pd.read_csv(TAB / "A_coordination_corr.csv"); N["A"] = A
    r = A[(A.x == "chew_work_rate") & (A.y == "swallow_work_rate")].iloc[0]
    N.update(coup_r=f"{r.r:.2f}", coup_lo=f"{r.lo:.2f}", coup_hi=f"{r.hi:.2f}", coup_p=fp(r.p), coup_pfdr=fp(r.p_fdr), coup_n=int(r.n))
    r = A[(A.x == "chew_n") & (A.y == "swallow_n")].iloc[0]
    N.update(cnt_r=f"{r.r:.2f}", cnt_pfdr=fp(r.p_fdr))
    AP = pd.read_csv(TAB / "A_coordination_partials.csv").set_index("covariates"); N["AP"] = AP
    N.update(part_bmi=f"{AP.loc['bmi', 'r']:.2f}", part_bmi_p=fp(AP.loc['bmi', 'p']), part_fat=f"{AP.loc['fat_pct', 'r']:.2f}", part_fat_p=fp(AP.loc['fat_pct', 'p']),
             part_fat_n=int(AP.loc['fat_pct', 'n']), part_all=f"{AP.loc['bmi+age+sex', 'r']:.2f}", part_all_p=fp(AP.loc['bmi+age+sex', 'p']),
             part_fatall=f"{AP.loc['fat_pct+age+sex', 'r']:.2f}", part_fatall_p=fp(AP.loc['fat_pct+age+sex', 'p']))
    DS = pd.read_csv(TAB / "DIR_summary.csv").iloc[0]
    N.update(coh_med=f"{DS.coherence_median:.2f}", coh_q1=f"{DS.coherence_q1:.2f}", coh_q3=f"{DS.coherence_q3:.2f}", coh_sur=f"{DS.coherence_sur_mean:.2f}",
             coh_above=_pct(DS.frac_coherence_above_surrogate), gc_both_sur=_pct(DS.frac_gc_both_sur05), net_med=f"{DS.net_logF_median:.2f}",
             net_pos=_pct(DS.frac_net_positive), net_p=fp(DS.net_wilcoxon_p), dir_n=int(DS.n))
    CY = pd.read_csv(TAB / "CYC_within_sequence.csv").set_index("outcome"); N["CY"] = CY
    N.update(n_cycles=int(CY.n_cycles.max()), icc_lo=f"{CY.icc.min():.2f}", icc_hi=f"{CY.icc.max():.2f}")
    EW = pd.read_csv(TAB / "EV_within_meal.csv"); N["EW"] = EW
    _floor3 = lambda v: f"{np.floor(float(v) * 1000) / 1000:.3f}"   # 'all p>x' must hold after rounding
    N.update(ev_minp=_floor3(EW.p_fdr.min()), ev_n=int(EW.n_events.iloc[0]))
    SB = pd.read_csv(TAB / "CONF_selection_bias.csv")
    N.update(sb_minp=_floor3(SB.p.min()), sb_k=len(SB))
    N["demo"] = demo; N["dvs"] = dvs
    return N


# ============================================================ text
TITLE = ("Masticatory bout ends predict swallows during eating: masseter and submental surface "
         "electromyography in healthy adults")
RUNNING_TITLE = "Masticatory bout ends and swallowing"   # 36 characters, no abbreviation
KEYWORDS = ("Electromyography; Mastication; Deglutition; Masseter Muscle; Feeding Behavior; "
            "Wearable Electronic Devices")   # six MeSH headings

CYLAB = {"rise_time_s": "rise time", "duration_s": "duration", "peak": "peak amplitude",
         "area": "area", "inst_rate_hz": "instantaneous rate"}


def within_meal_sentence(N):
    CY = N["CY"]
    dec, inc, ns = [], [], []
    for k in ["rise_time_s", "duration_s", "peak", "area", "inst_rate_hz"]:
        if k not in CY.index:
            continue
        r = CY.loc[k]
        if r.p_fdr < 0.05:
            (dec if r.beta_per_sd < 0 else inc).append(
                f"{CYLAB[k]} (β={r.beta_per_sd:.3f} SD per SD, 95% CI {r.ci_lo:.3f} to {r.ci_hi:.3f})")
        else:
            ns.append(f"{CYLAB[k]} (β={r.beta_per_sd:.3f}, {PF(fp(r.p_fdr))})")
    sig = CY[CY.p_fdr < 0.05]
    s = f"Across {N['n_cycles']} chewing cycles, "
    if len(sig):
        parts = []
        if dec:
            parts.append(" and ".join(dec) + " decreased")
        if inc:
            parts.append(" and ".join(inc) + " increased")
        s += ", and ".join(parts) + f" with position in the meal (pFDR at most {fp(sig.p_fdr.max())})"
        if ns:
            s += ", whereas " + ", ".join(ns) + " did not change"
        s += f": small effects, with intraclass correlations of {N['icc_lo']}-{N['icc_hi']}"
    else:
        s += "no cycle feature changed with position in the meal after correction: " + ", ".join(ns)
    return s + " (Figure 3d, Table 3)."


def abstract_text(N):
    return [
        ("Background", "Wearable monitors of eating rarely capture swallowing, and submental surface electromyography (sEMG) "
         "swallow detectors are validated on command swallows, not during chewing."),
        ("Objectives", "To test whether the masticatory sequence recorded by a masseter sEMG chewing monitor times the swallows of a "
         "meal, and what a submental channel adds."),
        ("Methods", f"Masseter and submental sEMG envelopes were recorded in {N['n_cohort']} adults eating a food sample while an "
         "operator logged perceived swallows. Bouts and chewing cycles were segmented on the masseter channel; bout ends were "
         "scored against the marks with a circular-shift chance level and compared with a two-channel detector of phase-end "
         "submental events (PSEs) and amplitude rules. In-bout co-activation and within-meal dynamics were also quantified."),
        ("Results", f"{N['pe_inbout']}% of perceived swallows occurred during ongoing chewing and {N['pe_inwin']}% within 1 s before to "
         f"8 s after a bout end. A bout end had a mark within 3 s in {N['pc_boutend_3_prec']}% of cases versus {N['pc_boutend_3_null']}% "
         f"by chance (×{N['pc_boutend_3_enr']}), and within 10 s in {N['pc_boutend_10_prec']}%. During chewing the submental envelope "
         f"was locked to the masseter at zero lag (coherence {N['xt_coh']} at {N['xt_peak']} Hz) with loosely coupled amplitudes "
         f"(r={N['xt_r']}); a PSE raised the probability of a mark at a bout end only from {N['tt_pse_p0']}% to {N['tt_pse_p1']}%. "
         f"Chewing cycles ran at "
         f"{N['chew_freq'].split(' ')[0]} Hz; the earlier run-based count had merged three cycles into one."),
        ("Conclusion", "The masticatory sequence itself times the terminal swallows of a meal: a masseter chewing monitor yields "
         "swallow-timing metrics without a submental channel, whose in-phase co-activation during chewing limits swallow detection "
         "while eating."),
    ]


def build_main(doc, N, with_title=True):
    _WORDS["main"] = 0
    if with_title:
        _title_block(doc)
        _acknowledgments(doc)
    h(doc, "Abstract", 1)
    n_abs = 0
    for head, txt in abstract_text(N):
        p = doc.add_paragraph(); r = p.add_run(head + ": "); r.bold = True; r.font.size = Pt(10.5)
        p.add_run(_nd(txt)).font.size = Pt(10.5)
        n_abs += len(txt.split())
    p = doc.add_paragraph(); r = p.add_run("Keywords: "); r.bold = True; r.font.size = Pt(10)
    p.add_run(KEYWORDS).font.size = Pt(10)
    N["abstract_words"] = n_abs

    # ---------- 1 Introduction ----------
    h(doc, "1. Introduction", 1)
    para_cited(doc,
        "In the process model of feeding, chewed food is transported to the oropharynx and accumulates there while chewing "
        f"continues, so that swallows are embedded in the masticatory sequence rather than appended to it{cite('hiiemae1999,palmer1992,matsuo2008')}. "
        f"A bite needs more than one swallow, the last of which, the terminal swallow, clears the residue{cite('okada2007')}. The number of "
        f"chewing cycles before swallowing depends on the food and on the individual{cite('pereira2016')}; it is linked to eating rate, "
        f"satiation and postprandial metabolism{cite('robinson2014,zhu2013')}, and to the screening of oropharyngeal dysphagia, an "
        f"under-recognised geriatric syndrome{cite('baijens2016')}.")
    para_cited(doc,
        f"Chewing is captured by jaw-elevator sEMG{cite('castroflorio2008,po2011')} "
        f"and by jaw-motion wearables{cite('sazonov2008')}; we previously validated a low-cost masseter sEMG device{cite('riente2023')} and "
        f"applied it to glucose homeostasis{cite('riente2024')} and trigeminal neuralgia{cite('riente2025')}. Swallowing is monitored with "
        f"submental sEMG, a composite of mylohyoid, digastric, geniohyoid and genioglossus activity{cite('palmerpm1999')}, with normative data "
        f"and a screening role in dysphagia{cite('vaiman2004,vaiman2009,crary2006,ertekin1996')}. Automatic sEMG swallow detectors range from "
        f"feature-based rules{cite('constantinescu2018')} and EMG-bioimpedance systems{cite('schultheiss2014')} to deep-learning classifiers "
        f"validated against videofluoroscopy{cite('mercado2025,shin2024')}; alternatives include cervical auscultation and "
        f"accelerometry{cite('dudik2015')} and piezoelectric necklaces{cite('kalantarian2015')}. In multi-sensor dietary monitors, swallow "
        f"detection during free eating remains the least precise task{cite('amft2008')}: most detectors were validated on command swallows "
        f"of liquids, not during chewing, and few wearables integrate oral processing and swallowing{cite('inostroza2025')}.")
    para_cited(doc,
        "A masseter chewing monitor sees the masticatory sequence directly: the bouts of jaw-elevator activity, the pauses between "
        "them and every chewing cycle. If the terminal swallow of a bout follows the last cycle closely, the end of a bout is itself a "
        "swallow marker that needs no second channel. A submental channel, in turn, faces a specific obstacle during eating: the "
        f"suprahyoid muscles under the electrode move the jaw and tongue in every chewing cycle{cite('monaco2008')}, so their amplitude "
        "alone cannot separate a swallow from chewing. We asked, in healthy adults eating a food sample, whether the bout ends "
        "segmented on the masseter channel time the swallows perceived by an operator, and what a submental channel adds, through a "
        "detector of phase-end submental events (PSEs) gated on the bout ends or through simpler rules; we also corrected the "
        "chewing-cycle count of our earlier pipeline and quantified the co-activation of the two channels.")

    # ---------- 2 Methods ----------
    h(doc, "2. Materials and methods", 1)
    h(doc, "2.1 Participants", 2)
    para_cited(doc,
        "Volunteers were enrolled at the Department of Neuroscience, Università Cattolica del Sacro Cuore, Rome, in October 2025 "
        "[TO CONFIRM: recruitment setting and inclusion/exclusion criteria]. The study followed the Declaration of Helsinki and was "
        "approved by the Ethics Committee of Università Cattolica del Sacro Cuore (ID 3147); all participants gave written informed "
        f"consent [TO CONFIRM: consent of the minors recorded]. {N['n_recorded']} individuals were recorded once each; the "
        f"analysis cohort comprised the {N['n_cohort']} adults with a complete questionnaire and body-composition record (Table 1). The "
        f"{N['n_minor']} minors and {N['n_nometa']} recordings without a complete record were excluded from every analysis (Supporting "
        "Information S1).")
    h(doc, "2.2 Recording system and protocol", 2)
    para_cited(doc,
        f"The device{cite('riente2023')} comprises two single-channel EMG amplifier modules with on-board rectification and low-pass "
        "filtering (Muscle Sensor v3, Advancer Technologies, USA), whose envelopes are sampled by a microcontroller board (Nano 33 BLE, "
        "Arduino, Italy; 10-bit converter, 10-ms sampling) and streamed to a PC that stores one file per recording with 1-s "
        "timestamps. Each channel uses three disposable adhesive electrodes [TO CONFIRM: Ag/AgCl, size, inter-electrode distance, skin "
        "preparation]: channel 1 over the left masseter (belly and lower end), channel 2 over the submental region (midline under the "
        "chin and right lateral end), each with a reference electrode on the zygomatic arch. Amplitudes are uncalibrated and attenuated "
        f"by subcutaneous tissue{cite('nordander2003,stepp2012')}, so intensity readings "
        "are relative. Participants sat still, ate a food sample [TO CONFIRM: food type, mass and number of "
        "boluses] as during a normal meal and raised a hand at each swallow; the operator logged each perceived swallow by a button press "
        f"(1-s resolution). Recordings lasted {N['dur_min']}-{N['dur_max']} s (median {N['dur_med']} s; Supporting Information S2).")
    h(doc, "2.3 Masticatory bouts and chewing cycles", 2)
    para_cited(doc,
        "Offline, the mean of the first 0.5 s was subtracted from each channel and negative values clipped. The masseter envelope was "
        "median-filtered (0.51 s) and thresholded at the 25th percentile of its active values; masticatory bouts were above-threshold "
        "periods of at least 3 s separated by pauses of at least 3 s, giving chewing time, work and work rate as "
        f"before{cite('riente2023')} (port reproducing the laboratory output exactly; Supporting Information S4). "
        "Chewing cycles were counted as peaks of the 0.11-s median-filtered masseter envelope inside each bout (prominence at least 20% of "
        "the bout's 95th percentile, at least 0.35 s apart), with onset and offset at 10% of the excursion to the neighbouring valleys, "
        "giving cycle duration, rise time, peak amplitude, area and instantaneous rate. Our earlier pipeline counted contiguous runs of the "
        "envelope above 1 a.u. instead, which merge successive cycles whenever the envelope stays above that floor between chews "
        "(Supporting Information S3); the cycle rate was checked against the spectral peak of the masseter envelope and against "
        "one-at-a-time changes of the two detector parameters.")
    h(doc, "2.4 Operator marks and bout-end timing", 2)
    para_cited(doc,
        "The marks are button presses that can be missed or delayed, so they served as a concordance reference, never as a gold standard, "
        "and were aligned with the recordings in absolute clock time. Each mark was located relative to the nearest bout end and "
        "classified as falling during a bout, inside a phase-end window (1 s before to 8 s after "
        f"a bout end, where the terminal swallow of a bout is expected{cite('palmer1992,okada2007')}), or elsewhere. The bout-end marker, one "
        "event at the end of every bout, uses no submental information. Its concordance with the marks was scored as the fraction of "
        "events with a mark within 2, 3, 5 or 10 s (a precision proxy) and the fraction of marks recovered, each against a chance level "
        "from 1000 circular shifts of each recording's marks (enrichment = observed/chance), the same shifts for every detector. At "
        "each bout end we also asked whether a PSE, or any submental candidate, in the window raised the probability of a mark in the "
        "window (2×2 tables, Fisher's exact test, Wilson intervals) and, when both were present, whether the PSE lay closer to the mark "
        "than the bout end (Wilcoxon signed-rank test).")
    h(doc, "2.5 Submental channel: phase-end submental events and simpler rules", 2)
    para_cited(doc,
        "PSEs were identified on the submental channel in four stages (Figure 1b): candidate peaks of the 1.51-s median-filtered "
        "envelope (height 8 a.u., prominence 5 a.u., spacing 0.8 s); exclusion of the first 3 s of each bout; retention only inside a "
        "phase-end window; and event criteria (duration 0.15-5 s, amplitude at least 10 a.u., smooth waveform, local masseter below 1.5 "
        "times the chewing threshold). All thresholds are fixed constants of the laboratory's "
        "pre-existing script, none fitted to the marks, but the script had been developed on these recordings, so no held-out validation "
        f"exists; the smoothness criteria rejected no candidate (Supporting Information S6). Each stage was scored like the bout-end marker, "
        "together with three rules without the window: amplitude-only detectors (submental envelope above 25% or 50% of its 95th "
        "percentile), the masseter-quiet rule alone, and a dual-channel dominance rule (submental above 1.3 times the masseter over the "
        "event). Semi-synthetic injection of template events, plausibility checks, a task-isolated pilot and parameter sweeps are reported "
        "in Supporting Information S7-S11.")
    h(doc, "2.6 In-bout co-activation of the two channels", 2)
    para_cited(doc,
        "Cross-spectra of the two envelopes were pooled over the bouts of at least 5 s of each recording (Welch, 2.56-s segments, "
        "50% overlap) and read at the masseter spectral peak in the "
        "0.5-3 Hz band: magnitude-squared coherence and phase, converted to a lag. Because antagonist alternation, volume-conducted "
        "crosstalk and in-phase co-contraction predict different lags and amplitude relations (Supporting Information S12), we also "
        "measured the lag of the peak cross-correlation of "
        "the high-passed envelopes (1-s moving average removed, ±0.4 s), the cycle-by-cycle amplitude coupling (Spearman correlation, "
        "within participant, between the masseter peak of each cycle and the submental value within ±0.1 s) and the amplitude ratio of "
        "the channels (95th percentiles inside bouts). Chewing-band coherence and bivariate Granger precedence against 100 circular-shift "
        "surrogates are reported in Supporting Information S13.")
    h(doc, "2.7 Sequence metrics, coupling and within-meal dynamics", 2)
    para_cited(doc,
        "From the masseter channel alone, for every participant: bouts per recording, bout duration, cycles per bout, chewing frequency "
        "(reciprocal of the median inter-cycle interval) and the duration of the first bout, an oral-processing time before the first "
        "terminal event. For participants with at least one PSE: cycles per PSE, PSE morphology, intensity coupling (Spearman correlation "
        "between chewing work rate and submental work rate during PSEs, re-estimated as partial rank correlations adjusted for body mass "
        "index, body-fat percentage, age and gender) and four further pre-specified pairs. Within-meal dynamics were tested with linear "
        "mixed models (random intercept per participant; cycle feature and position in the meal, 0-1 within each recording, z-scored; "
        "Wald tests; false-discovery-rate correction across outcomes).")
    h(doc, "2.8 Statistics", 2)
    para_cited(doc,
        "Descriptives are median [interquartile range]. Correlations are Spearman ρ with 2000-sample bootstrap 95% confidence intervals "
        "and Benjamini-Hochberg correction within each family. Analyses used Python 3.9 (NumPy, SciPy, statsmodels 0.14) with fixed "
        f"seeds. Every number in this article is generated from the pipeline tables and checked by an automated gate; the code is public ({CODE_URL}).")

    # ---------- 3 Results ----------
    h(doc, "3. Results", 1)
    h(doc, "3.1 Cohort, bouts and chewing cycles", 2)
    para_cited(doc,
        f"The cohort comprised {N['n_cohort']} adults ({N['women']} women, {N['men']} men; median age {N['age_med']} years, range "
        f"{N['age_min']}-{N['age_max']}; Table 1). Recordings contained {N['bouts']} masticatory bouts of {N['bout_dur']} s with "
        f"{N['cyc_per_bout']} chewing cycles each, {N['cyc_n']} cycles in total at {N['chew_freq']} Hz; the cycle rate matched the "
        f"spectral peak of the masseter envelope ({N['welch_med']} Hz, ρ={N['cyc_welch_rho']}) and was stable to the detector "
        f"parameters (Spearman at least {N['cycsens_min']}). The earlier run-based "
        f"count gave {N['leg_per_s']} chews per second of chewing against {N['cyc_per_s']} cycles: runs merged a median of {N['leg_ratio']} "
        f"cycles [{N['leg_ratio_q1']}-{N['leg_ratio_q3']}] because in {N['leg_floor_pct']}% of recordings the envelope did not return "
        f"below 1 a.u. between chews, and the two counts correlated only at ρ={N['leg_rho']} (Supporting Information S3). The operator "
        f"logged {N['pe_marks']} marks ({N['marks_per_min']} per minute, {N['pe_marks_per_end']} per bout end).")
    _queue_table(N, cohort_table(N), ["Characteristic", "Median [IQR] or n (%)"], "Table 1.",
                 "Cohort, masticatory sequence and phase-end submental event descriptors.",
                 "PSE, phase-end submental event; IQR, interquartile range; a.u., uncalibrated arbitrary units. Recording duration is "
                 "median [range]. Chewing cycles are masseter-envelope peaks; the legacy count refers to the run-based count of the "
                 "earlier pipeline (Supporting Information S3). PSE descriptors refer to the participants with at least one PSE.")
    h(doc, "3.2 Bout ends time the perceived swallows", 2)
    para_cited(doc,
        f"{N['pe_inbout']}% of the marks fell during ongoing chewing, {N['pe_inwin']}% inside a phase-end window and {N['pe_before']}% "
        f"before the first bout (Figure 2a). The in-window marks followed the bout end by {N['pe_off_med']} s (median; IQR "
        f"{N['pe_off_q1']} to {N['pe_off_q3']} s), consistent with the operator's reaction time, and {N['pe_ends_mark']}% of the "
        f"{N['pe_ends']} bout ends had a mark in their window. The per-participant fraction was bimodal (median {N['pe_subj_med']}, IQR "
        f"{N['pe_subj_q1']}-{N['pe_subj_q3']}): in {N['pe_all']} participants every bout end was followed by a perceived swallow and in "
        f"{N['pe_none']} none was ({N['pe_groups_ends']}), the swallows being perceived while "
        f"chewing continued. Scored as a detector, the bout-end marker had a mark within 3 s in {N['pc_boutend_3_prec']}% of cases "
        f"against {N['pc_boutend_3_null']}% by chance (×{N['pc_boutend_3_enr']}, {P(N['pc_boutend_3_p'])}) and within 10 s in "
        f"{N['pc_boutend_10_prec']}% (×{N['pc_boutend_10_enr']}), recovering {N['pc_boutend_3_rec']}% and {N['pc_boutend_10_rec']}% of "
        f"all marks (Figure 2b, Table 2). The PSE detector, which uses both channels, reached {N['pc_pse_3_prec']}% against "
        f"{N['pc_pse_3_null']}% within 3 s (×{N['pc_pse_3_enr']}) and {N['pc_pse_10_prec']}% against {N['pc_pse_10_null']}% within "
        f"10 s (×{N['pc_pse_10_enr']}), recovering {N['pc_pse_3_rec']}% and {N['pc_pse_10_rec']}% of the marks.")
    h(doc, "3.3 The submental channel during chewing", 2)
    para_cited(doc,
        f"Inside the bouts the submental envelope rose and fell with the masseter at every cycle (Figure 3a; median cross-channel "
        f"correlation {N['xcorr_ch_med']}). At the chewing peak ({N['xt_peak']} Hz) the coherence was {N['xt_coh']} "
        f"(IQR {N['xt_coh_q1']}-{N['xt_coh_q3']}) and the phase {N['xt_phase']}° ({N['xt_phase_q1']}° to {N['xt_phase_q3']}°), a lag of "
        f"{N['xt_ilag']} ms; the cross-correlation of the high-passed envelopes peaked at a lag of {N['xt_lag']} ms (within ±50 ms in "
        f"{N['xt_lag50']}% of participants, at or beyond 200 ms in {N['xt_lag200']}%; Figure 3b). The submental amplitude was "
        f"{N['xt_ratio']} [{N['xt_ratio_q1']}-{N['xt_ratio_q3']}] times the masseter amplitude, but the two were only loosely coupled "
        f"cycle by cycle (within-participant ρ={N['xt_r']} [{N['xt_r_q1']}-{N['xt_r_q3']}]; above 0.8 in {N['xt_r08']}%; Figure 3c). "
        f"Over whole recordings, chewing-band coherence exceeded surrogates in {N['coh_above']}% of participants and Granger "
        f"precedence was bidirectional in {N['gc_both_sur']}%, with no net direction (Wilcoxon {P(N['net_p'])}; Supporting Information S13).")
    h(doc, "3.4 What the submental channel adds", 2)
    para_cited(doc,
        f"Of {N['n_cand']} submental candidates, {N['pct_outwin']}% fell in exclusion zones or outside any window; {N['n_pse']} PSEs "
        f"were accepted in {N['n_valid']}/{N['n_cohort']} participants ({N['pct_valid']}%), the {N['n_zero']} without a PSE all carrying "
        f"marks ({N['zero_marks']}, of which {N['zero_insc']} in a window). In the ablation (Table 2, Figure 2c) all candidates coincided "
        f"with a mark within 3 s at chance (×{N['abl_cand_enr']}); the window raised the enrichment to ×{N['abl_window_enr']} while cutting "
        f"the event rate from {N['abl_cand_rate']} to {N['abl_window_rate']} per minute, the event criteria left it at ×{N['abl_pse_enr']}, "
        f"and no rule without the window exceeded ×{N['abl_nowin_max_enr']}; inside the window PSEs were placed no better "
        f"than random positions (×{N['inw3_enr']}, {P(N['inw3_p'])}; Supporting Information S8). At the bout ends, a PSE in the window "
        f"raised the probability of a mark from {N['tt_pse_p0']}% (95% CI {N['tt_pse_lo0']}-{N['tt_pse_hi0']}) to {N['tt_pse_p1']}% "
        f"({N['tt_pse_lo1']}-{N['tt_pse_hi1']}; risk ratio {N['tt_pse_rr']}, {P(N['tt_pse_p'])}), and any submental candidate from "
        f"{N['tt_cand_p0']}% to {N['tt_cand_p1']}% ({P(N['tt_cand_p'])}; Figure 2d). Where a bout end had both a PSE and a mark "
        f"(n={N['pair_n']}), the mark lay {N['pair_end']} s from the bout end and {N['pair_pse']} s from the PSE (median absolute "
        f"offsets; PSE closer in {N['pair_pse_closer']}%, {P(N['pair_p'])}). PSEs "
        f"lasted {N['pse_dur']} s with {N['pse_sub']} sub-peaks ({N['pse_piecemeal_pct']}% multiple, the piecemeal profile of "
        f"eating-related swallowing{cite('ertekin1996')}).")
    _queue_table(N, detector_table(N), ["Detector or stage", "Events", "Events/min", "Precision proxy %", "Chance %", "Enrichment",
                 "Marks recovered %"], "Table 2.",
                 f"The masseter-only bout-end marker, the stages of the PSE detector and simpler submental rules scored against the "
                 f"operator marks within 3 s ({N['n_marks']} marks, {N['n_cohort']} recordings).",
                 "PSE, phase-end submental event. Precision proxy, percentage of events with a mark within 3 s; chance, mean of 500 "
                 "circular-shift draws of the marks, the same draws for every row; enrichment, observed/chance (p<0.05 for all rows "
                 "except †, p>=0.05); marks recovered, percentage of marks with an event within 3 s. Within 10 s the bout-end marker "
                 f"reached {N['abl10_boutend_prec']}% against {N['abl10_boutend_null']}% (×{N['abl10_boutend_enr']}; marks recovered "
                 f"{N['abl10_boutend_rec']}%) and the PSE detector {N['abl10_pse_prec']}% against {N['abl10_pse_null']}% "
                 f"(×{N['abl10_pse_enr']}; {N['abl10_pse_rec']}%). The marks are button presses, so these are concordance figures, not accuracy.")
    h(doc, "3.5 Sequence metrics, coupling and within-meal dynamics", 2)
    para_cited(doc,
        f"The first bout lasted {N['first_bout']} s and held {N['cyc_first_bout']} cycles (Table 1); participants with a PSE chewed "
        f"{N['cyc_per_pse']} cycles per PSE. Chewing and submental work rates were correlated (ρ={N['coup_r']}, 95% CI {N['coup_lo']} to "
        f"{N['coup_hi']}, {PF(N['coup_pfdr'])}, n={N['coup_n']}), attenuated after adjustment for body mass index, age and gender "
        f"(ρ={N['part_all']}, {P(N['part_all_p'])}) and short of significance after adjustment for body-fat percentage alone "
        f"(ρ={N['part_fat']}, {P(N['part_fat_p'])}); cycle and PSE counts were not correlated (ρ={N['cnt_r']}, {PF(N['cnt_pfdr'])}; "
        f"Table 3). " + within_meal_sentence(N) +
        f" PSE morphology did not change with PSE order (all pFDR>{N['ev_minp']}), and participants without a PSE did "
        f"not differ from the others in age, body composition, handgrip or chewing amplitude (all p>{N['sb_minp']}; Supporting Information S14).")
    _queue_table(N, coupling_table(N), ["Measure", "Estimate", "95% CI or IQR", "p"], "Table 3.",
                 f"In-bout co-activation of the two channels (n={N['xt_n']}), chewing-swallowing coupling in the participants with at "
                 f"least one PSE (n={N['coup_n']}) and within-meal dynamics of the chewing cycle (n={N['n_cohort']}).",
                 "PSE, phase-end submental event; CI, confidence interval; IQR, interquartile range; BMI, body mass index; ICC, "
                 "intraclass correlation coefficient; FDR, false discovery rate; SD, standard deviation. Co-activation statistics are "
                 "medians [IQR] across participants; Spearman ρ with bootstrap 95% CI and FDR-corrected p within the family of five "
                 "coupling pairs; partial rank correlations with t-based raw p; mixed-model slopes in SD of the outcome per SD of meal "
                 "position with Wald 95% CI and FDR-corrected p across outcomes.")

    # ---------- 4 Discussion ----------
    h(doc, "4. Discussion", 1)
    para_cited(doc,
        "The masticatory sequence recorded by a single masseter channel times the swallows of a meal. The end of a bout of jaw-elevator "
        f"activity predicted an operator-perceived swallow within 3 s twice as often as chance, and within 10 s in {N['pc_boutend_10_prec']}% "
        f"of cases; the in-window marks followed the bout end by about a second, the operator's reaction time, so the terminal swallow "
        f"coincides with the last chewing cycle. Two thirds of the perceived swallows, however, occurred while chewing continued, as the "
        f"process model of feeding predicts for solid food{cite('hiiemae1999,palmer1992')}, and in a quarter of the participants no bout end "
        "was followed by a perceived swallow at all. The device therefore sees the terminal swallow of a bout, not the intermediate "
        "swallows of stage II transport, and the bout structure of the masseter channel locates it.")
    para_cited(doc,
        "The submental channel adds little during eating, and the co-activation analysis shows why: inside the bouts it was locked "
        "to the masseter at zero lag at the chewing frequency, not shifted by the fraction of a cycle that the alternation of jaw "
        "openers and closers would produce. Zero lag is also the "
        "signature of volume-conducted crosstalk from the masseter, which our set-up, with a shared reference site, cannot exclude by "
        "design; two observations argue against crosstalk as the main source: the submental amplitude was about four fifths of the "
        "masseter amplitude, far above the usual crosstalk fraction, and the amplitudes of the two channels were only loosely related "
        "cycle by cycle, whereas crosstalk is proportional. In-phase co-contraction of the floor-of-mouth and tongue muscles during the "
        f"closing stroke, which positions the bolus on the occlusal table{cite('matsuo2008,palmerpm1999')}, is the more plausible source; a "
        "dedicated clench and jaw-opening task would settle it. Either way, during chewing the submental amplitude is driven by "
        f"mastication{cite('monaco2008')}, no amplitude or dominance rule separates swallows from chewing, and the sensitivities above "
        f"90% reported for submental detectors on command swallows{cite('constantinescu2018,schultheiss2014,mercado2025')} do not "
        f"transfer to eating{cite('amft2008')}.")
    para_cited(doc,
        "Gated on the bout ends, the PSE detector is a reproducible, scope-limited counter of submental bursts compatible with a "
        "terminal swallow, but it is not a better swallow marker than the bout end itself: it recovered fewer marks, it was not closer to "
        "them, and inside the window its placement was at chance. Its one contribution is a modest increase in the probability that a "
        "bout end was followed by a perceived swallow, which was also obtained from any submental candidate. PSE counts are therefore "
        "lower bounds and their morphology is descriptive; the sequence metrics, in contrast, are available from the masseter channel "
        "for every participant.")
    para_cited(doc,
        "Counting chewing cycles as envelope peaks corrected a flaw of our earlier pipeline, whose run-based count merged about three "
        f"cycles whenever the envelope floor stayed above 1 a.u. The corrected frequency of about 1.6 Hz agrees with jaw-elevator sEMG "
        f"and jaw-tracking studies{cite('castroflorio2008,po2011')}, and cycles per bout and per terminal event now fall in the range of "
        f"the swallowing threshold for solid foods{cite('pereira2016,okada2007')}. Chewing time, work and work rate integrate the envelope "
        f"and were unaffected, so the chewing-pattern findings reported with the earlier pipeline{cite('riente2024,riente2025')} stand, "
        "whereas its count-based quantities should be rescaled.")
    para_cited(doc,
        "For oral rehabilitation the practical interest lies in quantities that a seated meal of a few minutes yields from the masseter "
        "channel alone: cycles per bout, the duration of the first bout before the first terminal event and the fraction of bout ends "
        f"followed by a swallow, related to eating rate, satiation and postprandial metabolism{cite('robinson2014,zhu2013,riente2024')} "
        f"and, in older or dysphagic patients, to bolus clearance{cite('baijens2016,ertekin1996')}. Whether they "
        "discriminate clinical states remains to be tested. The study has limitations. The reference is an operator button press during "
        "natural eating, with 1-s resolution and a reaction delay, so sensitivity and specificity are unknown and only concordance against "
        "chance is reported; a bout end exists only where chewing pauses for at least 3 s, so continuous chewers contribute few terminal "
        "events; amplitudes are uncalibrated, one food was used, and crosstalk was argued from indirect evidence. Future work should "
        f"pair the device with a synchronised instrumental reference such as videofluoroscopy or validated cervical sensing{cite('dudik2015')}, "
        "add clench and jaw-opening tasks to quantify crosstalk, and extend the protocol to several foods and to clinical populations.")
    para_cited(doc,
        "In conclusion, the bout ends of the masseter sEMG sequence time the terminal swallows of a meal, so a chewing monitor already "
        "measures when swallowing happens, whereas a submental channel, dominated by in-phase masticatory co-activation, adds little "
        "during eating. The pipeline is public, so that these claims can be tested against an instrumental reference.")
    return doc


# ============================================================ tables
def cohort_table(N):
    demo, dvs = N["demo"], N["dvs"]
    rows = [("Participants, n", str(len(demo))),
            ("Gender (self-reported), women / men", f"{N['women']} / {N['men']}"),
            ("Age, years", _iqr(demo.age, 0)), ("Height, cm", N["height"]), ("Weight, kg", N["weight"]),
            ("Body mass index, kg/m2", N["bmi"]), ("Body fat, %", N["fat"]),
            ("Recording duration, s", f"{N['dur_med']} [{N['dur_min']}-{N['dur_max']}] (median [range])"),
            ("Masticatory bouts per recording, n", N["bouts"]),
            ("Bout duration, s", N["bout_dur"]),
            ("First bout duration, s", N["first_bout"]),
            ("Chewing cycles per recording, n", N["cyc_n"]),
            ("Chewing frequency, Hz", N["chew_freq"]),
            ("Chewing cycle duration, s", N["cyc_dur"]),
            ("Cycles per bout, n", N["cyc_per_bout"]),
            ("Chewing time, s", N["chew_active"]),
            ("Chewing work rate, a.u.", N["chew_wr"]),
            ("Legacy run-based chew count, n", N["leg_n"]),
            ("Legacy run duration, s", N["leg_tcyc_iqr"]),
            ("Operator marks per recording, n", _iqr(N["PSUB"].n_marks, 0)),
            ("Bout ends followed by a mark, fraction", _iqr(N["PSUB"].frac_bout_ends_with_mark, 2)),
            ("Participants with at least one PSE, n (%)", f"{N['n_valid']} ({N['pct_valid']}%)"),
            ("PSEs per participant, n", N["pse_n_med"]),
            ("Cycles per PSE, n", N["cyc_per_pse"]),
            ("Submental work rate during PSEs, a.u.", N["sw_wr"])]
    if "dysphagia" in demo.columns:
        from stats import _yes
        s = demo.dysphagia.dropna(); k = int(_yes(s).sum())
        rows.append(("Self-reported swallowing difficulty, n (%)", f"{k} ({100 * k / max(1, len(s)):.0f}%)"))
    return pd.DataFrame(rows, columns=["Characteristic", "Value"])


def detector_table(N):
    from ablation import ORDER
    a3 = N["abl"][N["abl"].tol_s == 3.0].set_index("detector")
    lab = dict(ORDER); lab["boutend"] = "Bout end, masseter channel only (no submental information)"
    lab["pse"] = "+ duration/amplitude/smoothness/masseter criteria (PSE detector)"
    rows = []
    for k, _ in ORDER:
        r = a3.loc[k]
        enr = f"{r.enrichment:.2f}" + ("" if r.p_value < 0.05 else "†")
        rows.append((lab[k], f"{int(r.n_events)}", f"{r.events_per_min:.1f}", f"{100 * r.precision:.0f}",
                     f"{100 * r.null_precision_mean:.0f}", enr, f"{100 * r.recall:.0f}"))
    return pd.DataFrame(rows, columns=["Detector or stage", "Events", "Events/min", "Precision %", "Chance %", "Enrichment", "Recall %"])


def coupling_table(N):
    A, AP, CY, EW, XT = N["A"], N["AP"], N["CY"], N["EW"], N["XT"]
    rows = [("Cross-spectral phase at the chewing peak, degrees", f"{XT.phase_deg_median:.0f}", f"{XT.phase_deg_q1:.0f} to {XT.phase_deg_q3:.0f}", f"|phase|<30° in {_pct(XT.frac_abs_phase_lt30)}%"),
            ("Coherence at the chewing peak", f"{XT.coherence_median:.2f}", f"{XT.coherence_q1:.2f}-{XT.coherence_q3:.2f}", "-"),
            ("Lag of the peak cross-correlation inside bouts, ms", f"{XT.lag_ms_median:.0f}", f"{XT.lag_ms_q1:.0f} to {XT.lag_ms_q3:.0f}", f"|lag|<=50 ms in {_pct(XT.frac_abs_lag_le50)}%"),
            ("Amplitude ratio submental / masseter inside bouts", f"{XT.amp_ratio_median:.2f}", f"{XT.amp_ratio_q1:.2f}-{XT.amp_ratio_q3:.2f}", "-"),
            ("Cycle-wise amplitude coupling, within-participant Spearman ρ", f"{XT.r_cycle_median:.2f}", f"{XT.r_cycle_q1:.2f}-{XT.r_cycle_q3:.2f}", f"ρ>0.8 in {_pct(XT.frac_r_gt08)}%"),
            ("Chewing-band coherence, whole recording (surrogate mean)", f"{N['coh_med']} ({N['coh_sur']})", f"{N['coh_q1']}-{N['coh_q3']}", f"above surrogates in {N['coh_above']}%"),
            ("Granger precedence significant in both directions vs surrogates", f"{N['gc_both_sur']}% of participants", "-", f"net direction: Wilcoxon {N['net_p']}")]
    lab = {("chew_work_rate", "swallow_work_rate"): "Chewing vs submental work rate (ρ)",
           ("chew_n", "swallow_n"): "Number of cycles vs number of PSEs (ρ)",
           ("chew_active_s", "swallow_active_s"): "Chewing time vs PSE time (ρ)",
           ("chew_work_rate", "swallow_n"): "Chewing work rate vs number of PSEs (ρ)",
           ("chew_n", "post_phase_swallow_latency_s"): "Number of cycles vs post-bout latency (ρ)"}
    for _, r in A.iterrows():
        rows.append((lab.get((r.x, r.y), f"{r.x} vs {r.y}") + f", n={int(r.n)}", f"{r.r:.2f}", f"{r.lo:.2f} to {r.hi:.2f}", fp(r.p_fdr)))
    for key, label in (("bmi", "Partial ρ, adjusted for BMI"), ("fat_pct", "Partial ρ, adjusted for body fat %"),
                       ("bmi+age+sex", "Partial ρ, adjusted for BMI, age and gender"), ("fat_pct+age+sex", "Partial ρ, adjusted for body fat %, age and gender")):
        r = AP.loc[key]
        rows.append((f"{label}, n={int(r.n)}", f"{r.r:.2f}", "-", fp(r.p) + " (raw)"))
    for k in ["rise_time_s", "duration_s", "peak", "area", "inst_rate_hz"]:
        if k in CY.index:
            r = CY.loc[k]
            rows.append((f"Cycle {CYLAB[k]} vs meal position (β/SD; ICC {r.icc:.2f})", f"{r.beta_per_sd:.3f}", f"{r.ci_lo:.3f} to {r.ci_hi:.3f}", fp(r.p_fdr)))
    rows.append((f"PSE morphology vs PSE order (5 outcomes, n={N['ev_n']})", "none significant", "-", f">{fp(EW.p_fdr.min())}"))
    return pd.DataFrame(rows, columns=["Measure", "Estimate", "95% CI or IQR", "p"])


def _ama(ref):
    ref = re.sub(r"\. (\d{4});(\d+)\(\d+\):([^.]+)\. doi:", r" \1;\2:\3. doi:", ref)
    ref = re.sub(r"\. (\d{4});(\d+):([^.]+)\. doi:", r" \1;\2:\3. doi:", ref)
    return ref


def _references(doc):
    h(doc, "References", 1)
    for i, k in enumerate(cite.order, start=1):
        p = doc.add_paragraph(); p.add_run(f"{i}. ").bold = True
        p.add_run(_nd(_ama(REFS[k]))).font.size = Pt(9)


def _queue_table(N, df, headers, label, title, footnote):
    N.setdefault("_tables", []).append((df, headers, label, title, footnote))


def _tables_section(doc, N):
    h(doc, "Tables", 1)
    for df, headers, label, title, footnote in N.get("_tables", []):
        p = doc.add_paragraph(); r = p.add_run(label + " "); r.bold = True; r.font.size = Pt(10)
        p.add_run(_nd(title)).font.size = Pt(10)
        add_table(doc, df, headers, bold_first=True)
        para(doc, footnote, italic=True, size=8.5)


# ============================================================ figure legends
def _legends(doc, N):
    h(doc, "Figure legends", 1)
    caption(doc, "Figure 1.", "Recording set-up and processing pipeline. (a) Electrode placement (schematic): masseter channel on the "
            "left cheek and submental channel under the chin, each with a reference electrode on the zygomatic arch. (b) Signal chain "
            "from the electrodes to the stored envelopes, and the offline stages: masticatory bouts and chewing cycles on the masseter "
            "channel, phase-end submental events (PSEs) on the submental channel. (c) A representative recording: masseter (blue) and "
            "submental (orange) envelopes, masticatory bouts (green) with their ends (green lines), phase-end windows (yellow), chewing "
            "cycles (dots), submental candidates rejected (grey) and accepted as PSEs (red), and the operator marks (black ticks).")
    caption(doc, "Figure 2.", "Bout ends time the perceived swallows. (a) Offset of every operator mark to the nearest bout end "
            "(pooled over recordings); the phase-end window is shaded. (b) Precision proxy, the percentage of events with a mark within "
            "the tolerance, for the masseter-only bout-end marker and for the PSE detector, against their circular-shift chance levels. "
            "(c) Precision proxy within 3 s for the bout-end marker, each stage of the PSE detector and the rules without the window "
            "(bars) against chance (markers); numbers give the fraction of marks recovered. (d) Percentage of bout ends followed by a "
            "mark in the window when a PSE, or any submental candidate, is present or absent in the window (Wilson 95% intervals).")
    feat = N["CY"].p_fdr.idxmin()
    caption(doc, "Figure 3.", "The submental channel during chewing, and within-meal dynamics. (a) Both envelopes over 8 s inside a "
            f"masticatory bout of participant 11, with the detected chewing cycles. (b) Lag of the peak cross-correlation of the "
            "high-passed envelopes inside bouts, one value per participant (positive: submental after masseter). (c) Cycle-by-cycle "
            "amplitude coupling, the within-participant Spearman correlation between the masseter peak of each cycle and the submental "
            f"value at the same instant. (d) Chewing-cycle {CYLAB[feat]} (z-scored) across deciles of meal position, mean and 95% "
            "confidence interval over cycles, with the mixed-model slope.")


# ============================================================ supporting information
def build_supp(doc, N):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    p = doc.add_paragraph(); r = p.add_run("Supporting Information"); r.bold = True; r.font.size = Pt(14); p.alignment = CENTER
    para(doc, TITLE, italic=True, align=CENTER, size=10)
    # S1
    h(doc, "S1. Participant flow and analysis cohort", 2)
    para(doc, f"{N['n_recorded']} individuals were recorded, one recording each, between 14 and 19 October 2025. {N['n_minor']} were "
              f"under 18 years of age and {N['n_nometa']} had no complete questionnaire/body-composition record in the final database; "
              f"both groups were excluded from every analysis in the article, leaving {N['n_cohort']} adults. Of these, {N['n_valid']} had "
              "at least one PSE and form the subset used for PSE morphology and coupling. All detector-characterisation analyses "
              f"(bout-end timing, concordance, nulls, ablation, semi-synthetic injection, plausibility, sensitivity, co-activation) use "
              f"the same {N['n_cohort']} recordings. The task-isolated pilot used two further participants not part of the cohort.")
    # S2
    h(doc, "S2. Recording system and protocol (full description)", 2)
    para(doc, "Hardware. The acquisition unit is the laboratory's 'Chewing' device (Riente et al., Biosensors 2023): two Muscle Sensor v3 "
              "EMG modules (Advancer Technologies; on-board differential amplification, full-wave rectification by diodes, active "
              "low-pass filtering and output smoothing, producing a positive amplitude envelope), connected through a resistive divider "
              "to an Arduino Nano 33 BLE (nRF52840; 10-bit analogue-to-digital converter, 0-1023 counts; nominal sampling interval 10 ms), "
              "powered by a battery and connected by USB cable to a PC running the acquisition dashboard. The dashboard displays the two "
              "channels live and stores one text file per recording (date, time, two integer values per row). [TO CONFIRM: module gain "
              "setting; battery type used in 2025; dashboard software version.] The module's analogue filter characteristics are those "
              "of the manufacturer's design; they were not modified, and the stored signal is an uncalibrated envelope in arbitrary units.")
    para(doc, "Electrodes and placement. Three disposable adhesive surface electrodes per channel [TO CONFIRM: Ag/AgCl, diameter, "
              "inter-electrode distance]. Channel 1 (masseter, left side): one electrode at the centre of the muscle belly, one at its "
              "lower end, reference electrode on the zygomatic arch. Channel 2 (submental): one electrode at the midline under the chin, "
              "one at the right lateral end of the mylohyoid, reference electrode on the zygomatic arch. Placement followed written "
              "colour-coded instructions and reference photographs; muscle location by palpation during clenching and skin preparation "
              "were [TO CONFIRM]. Both reference electrodes lie on the zygomatic arches and the two modules share the board ground, "
              "which is why crosstalk cannot be excluded by design (S12).")
    para(doc, "Protocol. Participants sat in a comfortable, stable position, were asked not to talk or move during the recording, could "
              "keep their dentures if habitually used, and could drink a glass of water before and/or after the recording. They chewed and "
              "swallowed the food sample [TO CONFIRM: food, mass, number of boluses] as they would during a normal meal and raised a hand "
              "at each swallow. The operator started and stopped the recording and logged each perceived swallow by a button press that "
              "toggles the acquisition software between a 'chewing' and a 'swallow' state; the log stores these events with 1-s "
              f"resolution. Recordings in the cohort lasted {N['dur_min']}-{N['dur_max']} s. Timestamps have 1-s resolution, so the "
              f"effective sampling rate was estimated per recording as (samples - 1)/(elapsed seconds): {N['fs_min']}-{N['fs_max']} Hz; "
              "the pipeline assumes 100 Hz.")
    para(doc, "Questionnaire and body composition. Age, self-reported gender, height, smoking, dominant hand, chewing pain and side "
              "preference, self-reported swallowing difficulty, reflux, dental status, occlusion and recent treatments were collected by "
              "questionnaire; weight, body mass index, body-fat and muscle percentages and visceral fat by bioimpedance; handgrip strength "
              "and estimated VO2max by standard tests.")
    # S3 cycles
    h(doc, "S3. Chewing-cycle detection and comparison with the legacy run count", 2)
    CL = pd.read_csv(TAB / "CYC_legacy_summary.csv"); CS = pd.read_csv(TAB / "CYC_detector_sensitivity.csv")
    para(doc, "Legacy count. The laboratory script counts a 'chew' as a contiguous run of the baseline-clipped masseter envelope at or "
              "above 1 a.u. inside a bout, longer than 6 samples and with an area above 100 a.u. x samples. When the envelope stays above "
              "1 a.u. between successive chews, consecutive cycles merge into one run. Peak-based count. Chewing cycles are peaks of the "
              "11-sample (0.11 s) median-filtered masseter envelope inside each bout with prominence at least 20% of the bout's 95th "
              "percentile and at least 0.35 s apart; onset and offset are the 10% points of the excursion between each peak and the "
              "neighbouring valleys. Checks. (i) The cycle rate (reciprocal of the median inter-cycle interval) is compared with the "
              "spectral peak of the masseter envelope in 0.5-3 Hz (Welch, up to 10.24-s segments, bouts of at least 5 s). (ii) The "
              "prominence fraction (0.1-0.3) and the minimum spacing (0.30-0.40 s) are varied one at a time.")
    s = CL.iloc[0]
    rows = [("Legacy chews per second of chewing", f"{s.legacy_per_s_median:.2f} [{s.legacy_per_s_q1:.2f}-{s.legacy_per_s_q3:.2f}]"),
            ("Peak cycles per second of chewing", f"{s.cycles_per_s_median:.2f} [{s.cycles_per_s_q1:.2f}-{s.cycles_per_s_q3:.2f}]"),
            ("Legacy mean run duration ('cycle time'), s", f"{s.legacy_cycle_time_median:.2f}"),
            ("Cycles per legacy chew (merging factor)", f"{s.ratio_median:.2f} [{s.ratio_q1:.2f}-{s.ratio_q3:.2f}]"),
            ("Recordings with merging factor < 1.3", f"{100 * s.frac_ratio_lt_1p3:.0f}%"),
            ("Recordings with merging factor > 2", f"{100 * s.frac_ratio_gt_2:.0f}%"),
            ("Masseter 10th percentile inside bouts, a.u.", f"{s.floor_p10_median:.1f}"),
            ("Recordings with 10th percentile >= 1 a.u.", f"{100 * s.frac_floor_ge_1:.0f}%"),
            ("Spearman, merging factor vs envelope floor", f"{s.rho_ratio_vs_floor:.2f}"),
            ("Spearman, legacy vs peak count per second", f"{s.rho_legacy_vs_cycles_per_s:.2f}"),
            ("Spearman, legacy 'cycle time' vs merging factor", f"{s.rho_legacy_cycle_time_vs_ratio:.2f}"),
            ("Spectral peak of the masseter envelope, Hz", f"{s.welch_peak_median:.2f} [{s.welch_peak_q1:.2f}-{s.welch_peak_q3:.2f}]"),
            ("Cycle rate from the peak count, Hz", f"{s.cycle_rate_median:.2f} [{s.cycle_rate_q1:.2f}-{s.cycle_rate_q3:.2f}]"),
            ("Spearman, cycle rate vs spectral peak", f"{s.rho_cycle_rate_vs_welch:.2f}"),
            ("Median ratio cycle rate / spectral peak", f"{s.ratio_cycle_rate_to_welch_median:.2f}"),
            ("Recordings with cycle rate within 15% of the spectral peak", f"{100 * s.frac_cycle_rate_within_15pct_of_welch:.0f}%")]
    add_table(doc, pd.DataFrame(rows, columns=["Statistic", "Value"]), ["Statistic", "Value (median [IQR] over recordings)"], bold_first=True)
    caption(doc, "Table S3a.", f"Legacy run count versus peak-based chewing cycles over the {int(s.n)} recordings of the cohort.")
    add_table(doc, CS[["prominence_frac", "min_dist_s", "total_cycles", "rank_corr_vs_default"]],
              ["Prominence fraction", "Minimum spacing s", "Cycles", "Rank corr. vs default"],
              fmt={"prominence_frac": lambda v: f"{v:g}", "min_dist_s": lambda v: f"{v:g}", "total_cycles": lambda v: str(int(v)), "rank_corr_vs_default": f2}, bold_first=True)
    caption(doc, "Table S3b.", "Sensitivity of the cycle count to the two detector parameters (first row: default).")
    add_figure(doc, FIG / "fig_cycle_detector.png", 6.4)
    caption(doc, "Figure S3.", "(a) Cycle detection inside a bout with the legacy 1-a.u. run threshold; (b) legacy versus peak count; "
            "(c) merging factor versus envelope floor; (d) cycle rate versus spectral peak.")
    # S4 port
    h(doc, "S4. Software reproduction of the laboratory output", 2)
    PV = pd.read_csv(OUT / "qc_port_validation.csv")
    para(doc, f"The Python port was compared feature by feature with the laboratory's reference file on the {N['port_n']} recordings "
              "present in both. Pearson r and the percentage of recordings with an identical value (relative tolerance 0.1%) are "
              "reported. The four legacy chewing features match exactly; the deglutition-event counts differ by one or two events in "
              f"{N['port_deg_nmis']} recordings, attributable to a minor revision of the laboratory script between the production of the "
              "reference file and its archiving. This comparison tests software reproduction only; the peak-based cycle count (S3) is "
              "new and has no laboratory reference.")
    add_table(doc, PV, ["Feature", "n", "r", "Exact match %"],
              fmt={"n": lambda v: str(int(v)), "r": lambda v: f"{v:.4f}", "exact_match_pct": lambda v: f"{v:.1f}"}, bold_first=True)
    caption(doc, "Table S4.", "Port validation against the laboratory reference output (legacy features).")
    # S5 bout-end timing
    h(doc, "S5. Operator marks and bout-end timing", 2)
    PC = N["PC"]; TT = N["TT"].reset_index(); PE = N["PE"]
    para(doc, "Alignment. The acquisition log and the raw file have different zero references (the log's start mark can trail the first "
              "stored sample by several seconds), so detected onsets and bout ends were mapped to absolute clock time and compared with "
              "the marks there. Matching is greedy one-to-one by increasing absolute offset within the tolerance. Regions. Each mark is "
              "classified by its position: before the first bout, inside a phase-end window (1 s before to 8 s after a bout end), inside "
              "a bout outside any window, between bouts, or after the last window. Chance level. 1000 circular shifts of each recording's "
              "marks modulo the recording length, the same shifts for every event set, so that the comparison between the bout-end marker "
              f"and the PSE detector is paired. Marks per region: window {_pct(PE.frac_marks_in_window)}%, inside bout "
              f"{_pct(PE.frac_marks_in_bout)}%, before the first bout {_pct(PE.frac_marks_before_first_bout)}%, between bouts "
              f"{_pct(PE.frac_marks_between_bouts)}%, after the last window {_pct(PE.frac_marks_after_last_window)}%. Bout ends with a "
              f"mark, a PSE or any candidate in their window: {_pct(PE.frac_bout_ends_with_mark)}%, {_pct(PE.frac_bout_ends_with_pse)}% "
              f"and {_pct(PE.frac_bout_ends_with_cand)}%.")
    add_table(doc, PC[["label", "tol_s", "n_events", "events_per_min", "precision", "null_precision_mean", "null_precision_hi95", "enrichment", "p_value", "recall", "null_recall_mean"]],
              ["Event set", "Tol. s", "Events", "Ev./min", "Precision", "Chance", "Chance 97.5%", "Enrichment", "p", "Recall", "Chance recall"],
              fmt={"tol_s": lambda v: f"{v:g}", "n_events": lambda v: str(int(v)), "events_per_min": f2, "precision": f2, "null_precision_mean": f2,
                   "null_precision_hi95": f2, "enrichment": f2, "p_value": fp, "recall": f2, "null_recall_mean": f2}, bold_first=True)
    caption(doc, "Table S5a.", "Bout-end marker (at the bout end, 2 s after it, or at the window centre), PSE detector and their union, "
            "scored against the marks at four tolerances.")
    add_table(doc, TT[["rule", "n_rule_pos", "n_rule_neg", "a_rule_mark", "b_rule_nomark", "c_norule_mark", "d_norule_nomark", "p_mark_given_rule", "ci_lo_rule", "ci_hi_rule",
                       "p_mark_given_norule", "ci_lo_norule", "ci_hi_norule", "risk_ratio", "odds_ratio", "fisher_p"]],
              ["Rule", "Rule present", "Rule absent", "present & mark", "present & no mark", "absent & mark", "absent & no mark",
               "P(mark | present)", "CI lo", "CI hi", "P(mark | absent)", "CI lo", "CI hi", "Risk ratio", "Odds ratio", "Fisher p"],
              fmt={c: (lambda v: str(int(v))) for c in ("n_rule_pos", "n_rule_neg", "a_rule_mark", "b_rule_nomark", "c_norule_mark", "d_norule_nomark")} |
                  {c: f2 for c in ("p_mark_given_rule", "ci_lo_rule", "ci_hi_rule", "p_mark_given_norule", "ci_lo_norule", "ci_hi_norule", "risk_ratio", "odds_ratio")} |
                  {"fisher_p": fp}, bold_first=True)
    caption(doc, "Table S5b.", f"Bout ends (n={N['pe_ends']}) cross-classified by the presence of a submental event and of a mark in the window.")
    PS = pd.read_csv(TAB / "PE_pairs_summary.csv")
    add_table(doc, PS, ["Pairs", "Recordings", "Median |mark - bout end| s", "Median |mark - PSE| s", "Median mark - end s", "Q1", "Q3",
                        "Median mark - PSE s", "Q1", "Q3", "PSE closer", "Bout end closer", "Wilcoxon p"],
              fmt={"n_pairs": lambda v: str(int(v)), "n_recordings": lambda v: str(int(v)), "wilcoxon_p": fp} |
                  {c: f2 for c in ("median_abs_end", "median_abs_pse", "median_off_end", "q1_off_end", "q3_off_end", "median_off_pse", "q1_off_pse", "q3_off_pse", "frac_pse_closer", "frac_end_closer")}, bold_first=True)
    caption(doc, "Table S5c.", "Bout ends with both a PSE and a mark in the window: paired timing.")
    add_figure(doc, FIG / "fig_phase_end.png", 6.4)
    caption(doc, "Figure S5.", "(a) Marks relative to the nearest bout end; (b) concordance versus chance by tolerance; (c) 2x2 at the "
            "bout ends; (d) per-participant fraction of bout ends followed by a mark.")
    add_figure(doc, FIG / "fig_annotation_concordance.png", 6.3)
    caption(doc, "Figure S5 (continued).", "PSEs versus marks per recording and distribution of the PSE-to-mark offset "
            f"(median {N['offset_med']} s; per-recording count correlation Spearman {N['count_rho']}, p={N['count_p']}).")
    # S6 PSE parameters
    h(doc, "S6. PSE detector parameters, candidate-to-event logic and rejection funnel", 2)
    para(doc, "All values are fixed constants of the laboratory script (analisi_chewing.py) and of its port (analysis/src/official.py). "
              "None was fitted to the operator marks. Sample counts refer to the nominal 100 Hz.")
    Pd = DEG_DEFAULTS; PH = PHASE_DEFAULTS
    rows = [
        ("Baseline correction", "first 0.5 s mean subtracted, negatives clipped", "both channels"),
        ("Masseter smoothing", f"median filter, {Pd['mast_filter_size']} samples (0.51 s)", "bouts"),
        ("First-peak height for analysis start", "10 a.u.", "bouts"),
        ("Adaptive chewing threshold", f"{Pd['adaptive_percentile']}th percentile of the smoothed masseter > 5 a.u. after the first sustained (>= {Pd['min_sustained_s']} s) burst", "bouts"),
        ("Minimum pause between bouts", f"{PH['min_pause_s']} s", "bouts"),
        ("Minimum bout duration", f"{PH['min_phase_duration_s']} s", "bouts"),
        ("Chewing cycle", "peak of the 0.11-s median masseter envelope, prominence >= 20% of the bout p95, spacing >= 0.35 s (S3)", "cycles"),
        ("Submental candidate envelope", f"median filter, {Pd['env_filter_size']} samples (1.51 s)", "PSE stage i"),
        ("Candidate peak", f"height >= {Pd['env_peak_height']} a.u., prominence >= {Pd['env_prominence']} a.u., spacing >= {Pd['env_peak_distance']} samples (0.8 s)", "PSE stage i"),
        ("Start delay", f"{Pd['min_delay_after_start_s']} s after the analysis start", "PSE stage i"),
        ("Event extent", f"descent to {int(Pd['border_fraction']*100)}% of the envelope peak, bounded by the neighbouring valleys (2 s for the first/last peak); fallback -0.3/+0.5 s", "PSE stage i"),
        ("Exclusion zones", f"pre-analysis region and the first {Pd['phase_start_buffer_s']} s of each bout", "PSE stage ii"),
        ("Phase-end window", f"from {Pd['pre_phase_end_s']} s before to {Pd['post_phase_end_s']} s after each bout end (peak inside, or extent overlapping)", "PSE stage iii"),
        ("Duration", f"{Pd['min_duration_s']}-{Pd['max_duration_s']} s", "PSE stage iv"),
        ("Amplitude", f">= {Pd['min_deg_amplitude']} a.u. (unsmoothed submental)", "PSE stage iv"),
        ("Smoothness", f"<= {Pd['max_derivative_sign_changes_per_s']:.0f} derivative sign changes/s and derivative-activity ratio <= {Pd['max_derivative_activity_ratio']:.0f} on the {Pd['fine_filter_size']}-sample median-filtered segment; never binding on this cohort (maxima {N['max_sc']} and {N['max_dar']})", "PSE stage iv"),
        ("Masseter context", f"mean smoothed masseter over the event < {Pd['mast_relax_factor']} x chewing threshold, or peak inside the window", "PSE stage iv"),
    ]
    add_table(doc, pd.DataFrame(rows, columns=["Parameter", "Value / definition", "Stage"]), ["Parameter", "Value / definition", "Stage"], bold_first=True)
    caption(doc, "Table S6a.", "Segmentation and detector parameters.")
    para(doc, "Candidate-to-event logic. For each candidate peak, in this order: reject if the peak lies in an exclusion zone or the "
              "extent overlaps one; reject if the peak is outside every phase-end window and the extent overlaps none; reject if the "
              "duration is outside 0.15-5 s; reject if the amplitude is below 10 a.u.; reject if the smoothness criteria fail; reject if "
              "the masseter criterion fails; otherwise accept as a PSE whose onset is the start of the extent. The enumeration of every "
              "candidate with its outcome is asserted to reproduce the official events exactly on every recording. Of the in-window "
              f"candidates, {N['n_rej_mast']} failed the masseter criterion, {N['n_rej_dur']} the duration and {N['n_rej_amp']} the amplitude criterion.")
    RR = pd.read_csv(TAB / "IV_reject_reasons.csv")
    add_table(doc, RR, ["Outcome", "Candidates"], fmt={"n": lambda v: str(int(v))}, bold_first=True)
    caption(doc, "Table S6b.", f"Rejection funnel over the {N['n_cand']} submental candidates of the cohort.")
    # S7 nulls
    h(doc, "S7. Chance-level nulls for the PSE detector", 2)
    NU = pd.read_csv(TAB / "IV_null_concordance.csv")
    para(doc, "Two nulls. Circular shift: in each of 1000 draws every recording's marks are shifted by one random offset modulo the "
              "recording length, preserving their number and spacing. Gate-aware (in-window): the PSEs are re-placed uniformly at random "
              "inside the phase-end windows of their own recording, preserving their number; this null asks whether PSEs are placed "
              "better than a random position inside the window. In-window recall is computed against the marks inside the windows, whose "
              f"number is recomputed under each shift. Reaction-corrected variants shift every mark earlier by the median offset ({N['react']} s); "
              "because this offset is estimated from the same PSE-mark pairs, the corrected figures are reported here only "
              f"(in-window recall after correction: {N['recall_in10_corr']}% within 10 s).")
    nu = NU[NU.metric.isin(["specificity", "recall", "recall_in_scope"])][["null", "metric", "tol_s", "observed", "null_mean", "null_ci_lo", "null_ci_hi", "enrichment", "p_value"]]
    add_table(doc, nu, ["Null", "Metric", "Tol. s", "Observed", "Chance", "2.5%", "97.5%", "Enrichment", "p"],
              fmt={"tol_s": lambda v: f"{v:g}", "observed": f2, "null_mean": f2, "null_ci_lo": f2, "null_ci_hi": f2, "enrichment": f2, "p_value": fp,
                   "metric": lambda v: {"specificity": "precision proxy", "recall": "recall (all marks)", "recall_in_scope": "recall (in-window marks)"}.get(v, v)}, bold_first=True)
    caption(doc, "Table S7.", "Observed concordance of the PSE detector versus the two nulls by tolerance.")
    # S8 ablation
    h(doc, "S8. Stage-wise ablation and baseline rules", 2)
    AB = N["abl"]
    para(doc, "The bout-end marker, each stage of the detector and each baseline rule were scored against the operator marks exactly "
              "alike, with 500 circular-shift draws using the same shifts for all rows. Bout-end marker: one event at the end of every "
              "masticatory bout (masseter channel only). Amplitude-only detectors: runs of the 1.51-s submental envelope above 25% or 50% "
              "of its 95th percentile after the start delay, lasting at least 0.15 s, gaps shorter than 0.5 s merged. Masseter-quiet "
              "rule: candidates outside the exclusion zones whose mean smoothed masseter is below 1.5 times the chewing threshold. "
              "Dominance rule: candidates outside the exclusion zones whose mean submental amplitude exceeds 1.3 times the mean masseter "
              "amplitude over the event.")
    add_table(doc, AB[["label", "tol_s", "n_events", "events_per_min", "precision", "null_precision_mean", "null_precision_hi95", "enrichment", "p_value", "recall", "null_recall_mean"]],
              ["Detector", "Tol. s", "Events", "Ev./min", "Precision", "Chance", "Chance 97.5%", "Enrichment", "p", "Recall", "Chance recall"],
              fmt={"tol_s": lambda v: f"{v:g}", "n_events": lambda v: str(int(v)), "events_per_min": f2, "precision": f2, "null_precision_mean": f2,
                   "null_precision_hi95": f2, "enrichment": f2, "p_value": fp, "recall": f2, "null_recall_mean": f2}, bold_first=True)
    caption(doc, "Table S8.", "Ablation and baselines at 3-s and 10-s tolerance.")
    add_figure(doc, FIG / "fig_ablation.png", 6.4)
    caption(doc, "Figure S8.", "Precision proxy versus chance (a) and recall (b) at 3 s for every row.")
    # S9 semi-synthetic + plausibility
    h(doc, "S9. Semi-synthetic injection and plausibility", 2)
    SM = pd.read_csv(TAB / "IV_semisynthetic_recall.csv"); PL = pd.read_csv(TAB / "IV_plausibility_summary.csv")
    para(doc, "Template: raised cosine with 0.85-s rise and 1.05-s decay (1.89 s), peak normalised to 1, shaped after the median accepted "
              "event, so that the test measures recovery of detector-typical bursts inside the window and not the sensitivity to real "
              "contaminated swallows. Injection: three onsets per eligible recording drawn uniformly inside phase-end windows, at least 3 s "
              "from existing PSEs and from the next bout; amplitude alpha x the median positive submental level inside the bouts of that "
              "recording; the unchanged detector is re-run and a hit is a PSE peak within 1 s of the injected peak (Wilson 95% intervals). "
              f"The spontaneous PSE rate is {N['fp_win']} per minute inside the windows and {N['fp_out']} per minute outside.")
    add_table(doc, SM, ["alpha", "Injected", "Recordings", "Recovered", "Recall", "CI lo", "CI hi"],
              fmt={"alpha": lambda v: f"{v:g}", "n_injected": lambda v: str(int(v)), "n_recordings": lambda v: str(int(v)), "n_recovered": lambda v: str(int(v)),
                   "recall_v1": f2, "recall_ci_lo": f2, "recall_ci_hi": f2}, bold_first=True)
    caption(doc, "Table S9a.", "Recovery of injected events by relative amplitude.")
    pl = PL[PL.metric.isin(["dur_s", "fwhm_s", "rise_time_s", "mast_ratio_phase"])]
    add_table(doc, pl[["metric", "group", "n", "median", "q1", "q3", "p_mwu_accepted_vs_rejected_in_window"]],
              ["Metric", "Group", "n", "Median", "Q1", "Q3", "p (accepted vs rejected in window)"],
              fmt={"median": f2, "q1": f2, "q3": f2, "p_mwu_accepted_vs_rejected_in_window": fp, "n": lambda v: str(int(v)),
                   "metric": lambda v: {"dur_s": "duration s", "fwhm_s": "FWHM s", "rise_time_s": "rise time s", "mast_ratio_phase": "masseter during event / preceding bout"}.get(v, v)}, bold_first=True)
    caption(doc, "Table S9b.", f"Plausibility of accepted versus rejected candidates (Mann-Whitney U); masseter ratio below 1 in "
            f"{N['mast_lt1']}% of PSEs, width at half maximum within 0.5-2 s in {N['fwhm_lit']}%.")
    add_figure(doc, FIG / "fig_internal_validation.png", 6.5)
    caption(doc, "Figure S9.", "Internal validation panels: recall of marks with null band, enrichment by tolerance, semi-synthetic recall, masseter context of candidates.")
    # S10 pilot
    h(doc, "S10. Task-isolated pilot", 2)
    PFt = pd.read_csv(TAB / "IV_pilot_files.csv")
    para(doc, "Chew-only and swallow-only sessions from two additional participants, recorded with the same device without a phase log. "
              "Files were processed with a 5th-percentile baseline (robust to recordings that start mid-activity), a 1-s start delay and "
              "the candidate and event-criteria stages but no phase-end window (which needs chewing bouts). Provenance flags are computed "
              "from the data (overlap of the two files of a pair in clock time; flat masseter in a chew-only file; activity at the very "
              f"start); pairs with overlap or a flat chewing file are excluded. Pooled over the {N['pilot_pairs']} included pairs the "
              f"ungated stages fire {N['pilot_chew']} times per minute on chew-only and {N['pilot_swal']} on swallow-only recordings. With "
              "two participants and no per-swallow reference this is a construct check, not an accuracy estimate. Note that the masseter "
              "channel is far from silent in the swallow-only sessions, as expected for jaw stabilisation during swallowing.")
    add_table(doc, PFt[["file", "dur_s", "mast_p95", "sub_p95", "n_events_official", "n_events_ungated_p5", "events_per_min_ungated_p5", "flag", "included"]],
              ["File", "Duration s", "Masseter p95", "Submental p95", "Gated events", "Ungated events", "Ungated ev./min", "Flags", "Included"],
              fmt={"dur_s": lambda v: f"{v:.0f}", "mast_p95": lambda v: f"{v:.0f}", "sub_p95": lambda v: f"{v:.0f}", "events_per_min_ungated_p5": lambda v: f"{v:.1f}",
                   "n_events_official": lambda v: str(int(v)), "n_events_ungated_p5": lambda v: str(int(v)), "flag": lambda v: "" if v != v else str(v),
                   "included": lambda v: "yes" if v else "no"}, bold_first=True)
    caption(doc, "Table S10.", "Pilot files and provenance flags.")
    add_figure(doc, FIG / "fig_pilot_task_isolated.png", 6.4)
    caption(doc, "Figure S10.", "Pilot traces with ungated detections.")
    # S11 sensitivity
    h(doc, "S11. Parameter sensitivity of the PSE detector", 2)
    SE = pd.read_csv(TAB / "SENS_swallow_params.csv")
    para(doc, "One-at-a-time sweeps around the default values. For each setting the number of PSEs, the fraction of participants without "
              f"a PSE and the Spearman correlation of the per-participant counts with the default are reported. The ranking is stable "
              f"(Spearman at least {N['sens_min']}) except for the chewing-pause threshold ({N['sens_pause']}) and the adaptive-threshold "
              f"percentile ({N['sens_pct']}), which rescale absolute counts; widening the window from 4 to 12 s changes the total from "
              f"{N['sens_win_lo']} to {N['sens_win_hi']} events.")
    add_table(doc, SE[["parameter", "value", "total_events", "zero_swallow_frac", "rank_corr_vs_default"]],
              ["Parameter", "Value", "PSEs", "Zero-PSE fraction", "Rank corr. vs default"],
              fmt={"zero_swallow_frac": f2, "rank_corr_vs_default": f2, "total_events": lambda v: str(int(v))}, bold_first=True)
    caption(doc, "Table S11.", "Sensitivity of the PSE counts to the detector parameters.")
    add_figure(doc, FIG / "fig_sensitivity.png", 6.4)
    caption(doc, "Figure S11.", "Event count and rank stability per setting.")
    # S12 co-activation
    h(doc, "S12. In-bout co-activation of the two channels", 2)
    XT = N["XT"]
    para(doc, "Per recording, over the bouts of at least 5 s: (i) Welch auto- and cross-spectra of the baseline-adjusted envelopes "
              "(2.56-s Hann segments, 50% overlap) pooled across bouts weighted by the number of segments; the masseter spectral peak in "
              "0.5-3 Hz; magnitude-squared coherence and cross-spectral phase at that peak, the phase converted to a lag. (ii) Lag of the "
              "peak cross-correlation of the high-passed envelopes (1-s moving average removed, z-scored per bout, pooled across bouts "
              "weighted by bout length, lags within ±0.4 s). (iii) Cycle-by-cycle amplitude coupling: Spearman correlation, within "
              "participant, between the masseter peak of each chewing cycle (S3) and the maximum of the submental envelope within ±0.1 s "
              "of that peak; at least 10 cycles. (iv) Amplitude ratio: 95th percentile of the submental over the 95th percentile of the "
              "masseter inside bouts, median over bouts. Interpretation. Alternation of jaw openers and closers would place the submental "
              "burst in the opening phase, 200-300 ms after the masseter burst at 1.5 Hz; volume-conducted crosstalk gives zero lag and a "
              "proportional, tightly coupled amplitude relation at a ratio typically well below 0.3; in-phase co-contraction of the "
              "floor-of-mouth and tongue muscles gives zero lag with a looser amplitude relation. The observed zero lag with a ratio of "
              f"{N['xt_ratio']} and a cycle-wise correlation of {N['xt_r']} fits the third pattern; a direct crosstalk estimate (clench "
              "without chewing, jaw opening against resistance) was not part of the protocol.")
    rows = [("Recordings", f"{int(XT.n)}"), ("Masseter spectral peak, Hz", f"{XT.peak_hz_median:.2f}"),
            ("Coherence at the peak, median [IQR]", f"{XT.coherence_median:.2f} [{XT.coherence_q1:.2f}-{XT.coherence_q3:.2f}]"),
            ("Cross-spectral phase at the peak, degrees, median [IQR]", f"{XT.phase_deg_median:.0f} [{XT.phase_deg_q1:.0f} to {XT.phase_deg_q3:.0f}]"),
            ("|phase| < 30 degrees / > 120 degrees", f"{_pct(XT.frac_abs_phase_lt30)}% / {_pct(XT.frac_abs_phase_gt120)}%"),
            ("Implied lag, ms, median [IQR]", f"{XT.implied_lag_ms_median:.0f} [{XT.implied_lag_ms_q1:.0f} to {XT.implied_lag_ms_q3:.0f}]"),
            ("Time-domain lag, ms, median [IQR]", f"{XT.lag_ms_median:.0f} [{XT.lag_ms_q1:.0f} to {XT.lag_ms_q3:.0f}]"),
            ("|lag| <= 50 ms / >= 200 ms", f"{_pct(XT.frac_abs_lag_le50)}% / {_pct(XT.frac_abs_lag_ge200)}%"),
            ("Peak cross-correlation of the high-passed envelopes", f"{XT.xcorr_hp_median:.2f}"),
            ("Amplitude ratio submental / masseter, median [IQR]", f"{XT.amp_ratio_median:.2f} [{XT.amp_ratio_q1:.2f}-{XT.amp_ratio_q3:.2f}]"),
            ("Cycle-wise amplitude coupling, Spearman r, median [IQR]", f"{XT.r_cycle_median:.2f} [{XT.r_cycle_q1:.2f}-{XT.r_cycle_q3:.2f}]"),
            ("r > 0.8 / r < 0.5", f"{_pct(XT.frac_r_gt08)}% / {_pct(XT.frac_r_lt05)}%"),
            ("Submental / masseter at the cycle peaks, median", f"{XT.cycle_ratio_median:.2f}"),
            ("Spearman, cycle-wise r vs amplitude ratio (across participants)", f"{XT.rho_r_vs_ratio:.2f}")]
    add_table(doc, pd.DataFrame(rows, columns=["Statistic", "Value"]), ["Statistic", "Value"], bold_first=True)
    caption(doc, "Table S12.", "In-bout co-activation statistics over the cohort.")
    add_figure(doc, FIG / "fig_crosstalk.png", 6.5)
    caption(doc, "Figure S12.", "(a, b) Both envelopes inside a bout in two participants with the detected cycles; (c) time-domain lag; "
            "(d) cross-spectral phase; (e) cycle-wise amplitude coupling; (f) amplitude ratio versus coherence.")
    # S13 directionality
    h(doc, "S13. Chewing-band coherence and Granger precedence over whole recordings", 2)
    DS = pd.read_csv(TAB / "DIR_summary.csv")
    para(doc, "Signals: the baseline-adjusted envelopes decimated from 100 to 20 Hz (zero-phase FIR anti-aliasing). Coherence: Welch "
              "magnitude-squared coherence, 256-sample (12.8 s) Hann segments with 50% overlap, averaged over 0.5-3 Hz over the whole "
              "recording, pauses included. Granger causality: on the first-differenced, z-scored series, one bivariate VAR order selected "
              "by BIC between 1 and 20 lags (0.05-1 s); F test of the driver's lags in an ordinary-least-squares model of the target, "
              "alpha 0.05. Surrogates: 100 circular shifts of the submental series by at least 5 s, with coherence and both F statistics "
              "recomputed at the observed lag; empirical p = (surrogates >= observed + 1)/101. Net precedence: log10 of the ratio of the "
              "two F statistics (positive: the masseter past predicts the submental series better than the reverse), tested against zero "
              "by the Wilcoxon signed-rank test across participants. Interpretation: envelopes co-activated by a common masticatory drive "
              "show high coherence and bidirectional precedence; these statistics quantify the shared rhythm and do not establish a "
              "chew-then-swallow mechanism.")
    add_table(doc, DS.T.reset_index().rename(columns={"index": "statistic", 0: "value"}), ["Statistic", "Value"],
              fmt={"value": lambda v: f"{v:.3f}" if isinstance(v, float) else str(v)}, bold_first=True)
    caption(doc, "Table S13.", f"Directionality summary over the {N['dir_n']} participants of the cohort.")
    add_figure(doc, FIG / "fig_directionality.png", 6.5)
    caption(doc, "Figure S13.", "Coherence versus surrogates, prevalence of significant precedence, net precedence.")
    # S14 morphology, mixed models, zero-PSE
    h(doc, "S14. PSE morphology, mixed models and zero-PSE participants", 2)
    EV = pd.read_csv(OUT / "swallow_events.csv")
    feats = [("duration_s", "Duration s"), ("rise_time_s", "Rise time s"), ("decay_time_s", "Decay time s"), ("fwhm_s", "FWHM s"),
             ("rfd", "Rate of rise a.u./s"), ("rise_decay_ratio", "Rise/decay ratio"), ("n_subpeaks", "Sub-peaks"), ("peak", "Peak amplitude a.u.")]
    rows = [(lab, f"{EV[c].median():.2f}", f"{EV[c].quantile(.25):.2f}-{EV[c].quantile(.75):.2f}") for c, lab in feats if c in EV.columns]
    add_table(doc, pd.DataFrame(rows, columns=["Feature", "Median", "IQR"]), ["Feature", "Median", "IQR"], bold_first=True)
    caption(doc, "Table S14a.", f"Morphology of the {N['n_pse']} PSEs ({N['n_pse_subj']} participants).")
    add_figure(doc, FIG / "fig_swallow_morphology.png", 6.4)
    caption(doc, "Figure S14.", "Distributions of PSE morphology features.")
    CY = N["CY"].reset_index(); EW = N["EW"]
    cols = ["outcome", "n_cycles", "n_subj", "beta_per_sd", "ci_lo", "ci_hi", "p", "p_fdr", "var_subject", "var_resid", "icc"]
    add_table(doc, CY[cols], ["Outcome", "Cycles", "Participants", "beta/SD", "CI lo", "CI hi", "p", "p FDR", "Var. participant", "Var. residual", "ICC"],
              fmt={"n_cycles": lambda v: str(int(v)), "n_subj": lambda v: str(int(v)), "beta_per_sd": f3, "ci_lo": f3, "ci_hi": f3, "p": fp, "p_fdr": fp,
                   "var_subject": f2, "var_resid": f2, "icc": f2}, bold_first=True)
    caption(doc, "Table S14b.", "Cycle-level mixed models (peak-based cycles): z-scored cycle feature ~ z-scored position in the meal, "
            "random intercept per participant (REML, Wald tests, Benjamini-Hochberg across outcomes).")
    cols = ["outcome", "n_events", "n_subj", "beta_per_sd", "ci_lo", "ci_hi", "p", "p_fdr", "var_subject", "var_resid", "icc"]
    add_table(doc, EW[cols], ["Outcome", "PSEs", "Participants", "beta/SD", "CI lo", "CI hi", "p", "p FDR", "Var. participant", "Var. residual", "ICC"],
              fmt={"n_events": lambda v: str(int(v)), "n_subj": lambda v: str(int(v)), "beta_per_sd": f3, "ci_lo": f3, "ci_hi": f3, "p": fp, "p_fdr": fp,
                   "var_subject": f2, "var_resid": f2, "icc": f2}, bold_first=True)
    caption(doc, "Table S14c.", "Event-level mixed models: z-scored PSE feature ~ z-scored PSE order within the meal, random intercept "
            "per participant. Where the participant variance converges to zero the ICC is 0.")
    SB = pd.read_csv(TAB / "CONF_selection_bias.csv")
    add_table(doc, SB, ["Variable", "Median, with PSE", "Median, no PSE", "n with", "n without", "p"],
              fmt={"valid_med": f2, "zero_med": f2, "p": fp, "n_valid": lambda v: str(int(v)), "n_zero": lambda v: str(int(v))}, bold_first=True)
    caption(doc, "Table S14d.", "Participants with versus without a PSE (Mann-Whitney U, uncorrected).")
    return doc


# ============================================================ title block, acknowledgments
AUTHORS = "Alessia Riente1,2, Stefano Capezzone3, Rosita Esposito3, Marco De Spirito1,2, Giuseppe Maulucci1,2,*"
AFFILIATIONS = [
    "1 Metabolic Intelligence Lab, Department of Neuroscience, Università Cattolica del Sacro Cuore, Rome, Italy",
    "2 UOC Fisica per le Scienze della Vita, Fondazione Policlinico Universitario 'A. Gemelli' IRCCS, Rome, Italy",
    "3 Digital Innovation Hub Roma, Chirale S.r.l., Rome, Italy",
]
CORRESPONDING = ("* Corresponding author: Giuseppe Maulucci, Largo Francesco Vito 1, 00168 Rome, Italy; "
                 "giuseppe.maulucci@unicatt.it; ORCID [TO INSERT]")
TOC_SUMMARY = ("A masseter surface-electromyography chewing monitor sees the masticatory sequence: bouts, pauses and every chewing "
               "cycle. In 84 healthy adults the end of a bout predicted an operator-perceived swallow twice as often as chance, so the "
               "device times the terminal swallows of a meal without a submental channel. The submental channel is locked to the "
               "masseter at zero lag during chewing and adds little to swallow timing while eating.")


def _title_block(doc):
    p = doc.add_paragraph(); r = p.add_run(TITLE); r.bold = True; r.font.size = Pt(14); p.alignment = CENTER
    para(doc, f"Running title: {RUNNING_TITLE}", italic=True, align=CENTER, size=10)
    para(doc, AUTHORS, align=CENTER)
    for a in AFFILIATIONS:
        para(doc, a, size=10)
    para(doc, CORRESPONDING, size=10)


def _acknowledgments(doc):
    h(doc, "Acknowledgments", 1)
    para(doc, "Funding. This research did not receive any specific grant from funding agencies in the public, commercial or "
              "not-for-profit sectors [TO CONFIRM: Blu Sistemi co-funding, if applicable].", size=10)
    para(doc, "Conflict of interest. S.C. and R.E. are employed by Chirale S.r.l., which contributed to the development of the acquisition "
              "system. The remaining authors declare no conflict of interest.", size=10)
    para(doc, f"Data accessibility. The analysis code is publicly available at {CODE_URL}. Raw sEMG recordings and acquisition logs are "
              "human-subject data, available from the corresponding author on reasonable request subject to ethics approval.", size=10)
    para(doc, "Author contributions. Alessia Riente: conception and design, data acquisition, analysis, drafting. Stefano Capezzone and "
              "Rosita Esposito: acquisition system, software, data curation. Marco De Spirito: resources, supervision, critical revision. "
              "Giuseppe Maulucci: conception and design, methodology, analysis, supervision, critical revision. All authors approved the "
              "final version and agree to be accountable for the work.", size=10)
    para(doc, "Ethics. Approved by the Ethics Committee of Università Cattolica del Sacro Cuore (ID 3147); all participants gave written "
              "informed consent.", size=10)
    para(doc, "Use of generative artificial intelligence. A generative AI assistant was used to improve language and readability and to "
              "organise the analysis code; the authors reviewed and edited the content and take full responsibility for it.", size=10)


def build_title_page(doc, N):
    _title_block(doc)
    para(doc, f"Keywords: {KEYWORDS}", size=10)
    para(doc, f"Word count: abstract {N['abstract_words']}; main text {N['main_words']} (excluding abstract, references, tables and "
              f"legends); {len(cite.order)} references; three tables; three figures; Supporting Information S1-S14.", size=10)
    _acknowledgments(doc)
    return doc


def build_cover_letter(doc, N):
    para(doc, "Rome, [date]")
    para(doc, "To the Editor-in-Chief, Journal of Oral Rehabilitation")
    para(doc, "Dear Editor,")
    para(doc, f"Please consider the enclosed original research article, \"{TITLE}\", for publication in the Journal of Oral Rehabilitation.")
    para(doc, "Chewing and swallowing are coupled stages of eating, yet they are almost never measured together with a simple device, and "
              "swallow detectors based on submental surface electromyography are validated on command swallows rather than during "
              f"chewing. In {N['n_cohort']} healthy adults eating a food sample we show that the masticatory sequence recorded by a "
              "single masseter channel times the swallows of a meal: the end of a bout of jaw-elevator activity predicted an "
              "operator-perceived swallow twice as often as chance, while two thirds of the perceived swallows occurred during ongoing "
              "chewing, as the process model of feeding predicts. We also show why a submental channel adds little during eating: inside "
              "the bouts it is locked to the masseter at zero lag at the chewing frequency, so that no amplitude rule separates swallows "
              "from chewing, and a detector gated on the bout ends is not a better swallow marker than the bout end itself. Along the "
              "way we corrected the chewing-cycle count of our earlier pipeline, which merged about three cycles into one, and report "
              "cycle-level metrics at a physiological 1.6 Hz.")
    para(doc, "We have kept every claim close to the evidence. No instrumental swallow reference was available, so all detectors are "
              "characterised by concordance against a circular-shift chance level with the operator marks, never as accuracy; the "
              "crosstalk question is argued from the amplitude relation between the channels and flagged as needing a dedicated task. "
              "The complete pipeline is public and every number in the manuscript is regenerated from the analysis tables and checked "
              "automatically.")
    para(doc, "[OPTIONAL: An earlier version of this work was reviewed by another journal; the present version was substantially "
              "reframed in response to that review and to an internal re-analysis.]")
    para(doc, "The manuscript is original, is not under consideration elsewhere, and has been approved by all authors. The study was "
              "approved by the Ethics Committee of Università Cattolica del Sacro Cuore (ID 3147) and all participants gave written "
              "informed consent. S.C. and R.E. are employed by Chirale S.r.l., which contributed to the development of the acquisition "
              "system; the other authors have no conflict of interest.")
    para(doc, "Suggested reviewers: [name, affiliation, e-mail] x 3-5 [TO INSERT].")
    para(doc, "Thank you for considering our work.")
    para(doc, "Sincerely,")
    para(doc, "Giuseppe Maulucci, on behalf of all authors")
    return doc


def build_graphical_toc(doc):
    para(doc, TITLE, size=11)
    para(doc, AUTHORS, size=10)
    para(doc, TOC_SUMMARY, size=10)
    add_figure(doc, FIG / "fig_toc.png", 2.36)
    para(doc, f"({len(TOC_SUMMARY.split())} words; image 60 x 50 mm at 300 dpi)", italic=True, size=8)
    return doc


# ============================================================ build
def build():
    REPORT.mkdir(exist_ok=True)
    N = numbers()
    cite.order.clear()
    main = _doc(); build_main(main, N); N["main_words"] = _WORDS["main"]
    _references(main); _tables_section(main, N); _legends(main, N)
    main.save(str(REPORT / "JOR_Main_Text.docx"))
    si = _doc(); build_supp(si, N); si.save(str(REPORT / "JOR_Supporting_Information.docx"))
    tp = _doc(); build_title_page(tp, N); tp.save(str(REPORT / "JOR_Title_Page.docx"))
    cl = _doc(); build_cover_letter(cl, N); cl.save(str(REPORT / "JOR_Cover_Letter.docx"))
    gt = _doc(); build_graphical_toc(gt); gt.save(str(REPORT / "JOR_Graphical_TOC.docx"))
    cite.order.clear(); N.pop("_tables", None)
    both = _doc(); build_main(both, N); _references(both); _tables_section(both, N); _legends(both, N)
    for fn in ("fig1_setup_pipeline.png", "fig2_boutend.png", "fig3_coactivation.png"):
        add_figure(both, FIG / fn, 6.5)
    both.add_page_break(); build_supp(both, N)
    out = REPORT / "Chewing_Swallowing_pipeline_EN.docx"; both.save(str(out))
    print(f"      main text {N['main_words']} words (limit 3000); abstract {N['abstract_words']} words (limit 250); "
          f"{len(cite.order)} references (limit 30)")
    return out


if __name__ == "__main__":
    out = build()
    print("saved:", out.name)
