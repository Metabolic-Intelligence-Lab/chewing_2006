"""Manuscript builder, Journal of Oral Rehabilitation format (revision after the
BSPC review, October 2026).

Outputs (analysis/report/):
  JOR_Main_Text.docx               main text: structured abstract, 1-4, references
  JOR_Supporting_Information.docx  S1-S12 (full protocol, parameters, validation detail)
  JOR_Title_Page.docx              title page + declarations
  Chewing_Swallowing_pipeline_EN.docx  main + SI in one file (internal preview;
                                   this is what verify_manuscript.py reads)

Every number in the prose is read from the pipeline tables (outputs/tables) so
that verify_manuscript.py can recompute it. Detected events are called
phase-end submental events (PSEs): submental bursts compatible with the terminal
swallow that closes a chewing bout, never confirmed swallows.

Citations: cite("key1,key2") inserts a marker that is rendered as superscript
numbers in order of first appearance (Vancouver / JOR style); the reference
list follows that order. Keys are defined in REFS.
"""
from __future__ import annotations

import pathlib
import re

import numpy as np
import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

import cohort
from docx_helpers import (h, para, caption, add_figure, add_table, f2, f3, fp, _nd,
                          demographics_df, TAB, FIG, OUT, REPORT, CENTER)

ROOT = pathlib.Path(__file__).resolve().parents[2]
CODE_URL = "https://github.com/Metabolic-Intelligence-Lab/chewing_2006"

# ============================================================ references
# 30 references, all Crossref-verified (title/first author/journal/year/DOI).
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


def _csv(name):
    p = TAB / name
    return pd.read_csv(p) if p.exists() else pd.DataFrame()


def _pct(x, nd=0):
    return f"{100 * float(x):.{nd}f}"


# ============================================================ numbers
def _iqr(s, nd=1, unit=""):
    s = pd.to_numeric(s, errors="coerce").dropna()
    if not len(s):
        return "-"
    return f"{s.median():.{nd}f} [{s.quantile(.25):.{nd}f}-{s.quantile(.75):.{nd}f}]{unit}"


def numbers():
    """Every scalar quoted in the prose, read from the pipeline outputs."""
    N = {}
    M = pd.read_csv(OUT / "master_dataset.csv")
    demo = cohort.adults(M); dvs = demo[demo.valid_swallow]
    Q = pd.read_csv(OUT / "qc_table.csv")
    N.update(n_recorded=len(Q), n_minor=int(Q.minor.sum()), n_nometa=int(Q.age.isna().sum()),
             n_cohort=len(demo), n_valid=int(demo.valid_swallow.sum()))
    N["n_zero"] = N["n_cohort"] - N["n_valid"]
    N["pct_valid"] = _pct(N["n_valid"] / N["n_cohort"]); N["pct_zero"] = _pct(N["n_zero"] / N["n_cohort"])
    N["women"] = int((demo.sex == "Donna").sum()); N["men"] = int((demo.sex == "Uomo").sum())
    N["age_med"] = f"{demo.age.median():.0f}"; N["age_min"] = f"{demo.age.min():.0f}"; N["age_max"] = f"{demo.age.max():.0f}"
    qc = Q[Q.ID.isin(demo.ID)]
    N.update(dur_min=f"{qc.duration_s.min():.0f}", dur_med=f"{qc.duration_s.median():.0f}", dur_max=f"{qc.duration_s.max():.0f}",
             fs_min=f"{qc.fs_hz.min():.1f}", fs_max=f"{qc.fs_hz.max():.1f}",
             xcorr_ch_med=f"{qc.xcorr_ch1_ch2.median():.2f}")
    PV = pd.read_csv(OUT / "qc_port_validation.csv").set_index("feature")
    N.update(port_n=int(PV.loc["number of chews", "n"]),
             port_chew_r=f"{PV.loc['number of chews', 'r']:.3f}",
             port_deg_r=f"{PV.loc['number of deglutition events', 'r']:.3f}",
             port_deg_exact=f"{PV.loc['number of deglutition events', 'exact_match_pct']:.0f}",
             port_deg_nmis=int(round((100 - PV.loc['number of deglutition events', 'exact_match_pct']) / 100 * PV.loc['number of deglutition events', 'n'])))
    EV = pd.read_csv(OUT / "swallow_events.csv")
    N.update(n_pse=len(EV), n_pse_subj=int(EV.ID.nunique()),
             pse_dur=_iqr(EV.duration_s, 2), pse_rise=_iqr(EV.rise_time_s, 2), pse_decay=_iqr(EV.decay_time_s, 2),
             pse_fwhm=_iqr(EV.fwhm_s, 2), pse_sub=_iqr(EV.n_subpeaks, 0),
             pse_dur_med=f"{EV.duration_s.median():.1f}", pse_fwhm_med=f"{EV.fwhm_s.median():.2f}",
             pse_rise_med=f"{EV.rise_time_s.median():.2f}", pse_sub_med=f"{EV.n_subpeaks.median():.0f}",
             pse_piecemeal_pct=_pct((EV.n_subpeaks >= 2).mean()))
    RR = pd.read_csv(TAB / "IV_reject_reasons.csv").set_index("reject_reason")["n"]
    g = lambda k: int(RR.get(k, 0))
    N.update(n_cand=int(RR.sum()), n_excl=g("excluded_zone"), n_outwin=g("outside_window"),
             n_rej_mast=g("masseter"), n_rej_dur=g("duration"), n_rej_amp=g("amplitude"),
             n_rej_morph=g("morphology"))
    N["n_inwin"] = N["n_cand"] - N["n_excl"] - N["n_outwin"]
    N["pct_outwin"] = _pct((N["n_excl"] + N["n_outwin"]) / N["n_cand"])
    CA = pd.read_csv(TAB / "IV_candidates.csv")
    N.update(max_sc=f"{CA.sc_per_s.max():.1f}", max_dar=f"{CA.dar.max():.2f}")
    IS = pd.read_csv(TAB / "IV_inscope_summary.csv").iloc[0]
    N.update(n_marks=int(IS.total_annotated), n_insc=int(IS.total_in_scope),
             pct_insc=_pct(IS.frac_annot_in_scope), recall_all10=_pct(IS.recall_all_tol10),
             recall_in10=_pct(IS.recall_in_scope_tol10), recall_in5=_pct(IS.recall_in_scope_tol5),
             recall_in10_corr=_pct(IS.recall_in_scope_corr_tol10), react=f"{IS.reaction_offset_s:.1f}",
             zero_marks=int(IS.zero_detection_annotations), zero_insc=int(IS.zero_detection_in_scope_annotations),
             marks_per_min=f"{IS.total_annotated / (qc.duration_s.sum() / 60):.1f}")
    NU = pd.read_csv(TAB / "IV_null_concordance.csv")
    def nu(null, metric, tol):
        return NU[(NU.null == null) & (NU.metric == metric) & (NU.tol_s == tol)].iloc[0]
    for tol in (3, 5, 10):
        r = nu("shift", "specificity", tol)
        N[f"prec{tol}"] = _pct(r.observed); N[f"prec{tol}_null"] = _pct(r.null_mean)
        N[f"prec{tol}_enr"] = f"{r.enrichment:.2f}"; N[f"prec{tol}_p"] = fp(r.p_value)
        r = nu("shift", "recall_in_scope", tol)
        N[f"rin{tol}_null"] = _pct(r.null_mean); N[f"rin{tol}_enr"] = f"{r.enrichment:.2f}"; N[f"rin{tol}_p"] = fp(r.p_value)
    AN = pd.read_csv(TAB / "ANN_concordance_summary.csv").iloc[0]
    N.update(n_matched10=int(AN.total_matched), offset_med=f"{AN.offset_median_s:.1f}",
             count_rho=f"{AN.count_spearman_rho:.2f}", count_p=fp(AN.count_spearman_p))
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
    AB = pd.read_csv(TAB / "ABL_detectors.csv")
    N["abl"] = AB
    a3 = AB[AB.tol_s == 3.0].set_index("detector")
    for k in ("cand", "excl", "window", "pse", "amp25", "amp50", "mastquiet", "dominance"):
        N[f"abl_{k}_n"] = int(a3.loc[k, "n_events"]); N[f"abl_{k}_rate"] = f"{a3.loc[k, 'events_per_min']:.1f}"
        N[f"abl_{k}_prec"] = _pct(a3.loc[k, "precision"]); N[f"abl_{k}_null"] = _pct(a3.loc[k, "null_precision_mean"])
        N[f"abl_{k}_enr"] = f"{a3.loc[k, 'enrichment']:.2f}"; N[f"abl_{k}_rec"] = _pct(a3.loc[k, "recall"])
        N[f"abl_{k}_p"] = fp(a3.loc[k, "p_value"])
    SE = pd.read_csv(TAB / "SENS_swallow_params.csv")
    resc = {"min_pause_s", "adaptive_percentile"}
    nd_ = SE[~SE.parameter.isin({"(default)"} | resc)]
    N.update(sens_min=f"{nd_.rank_corr_vs_default.min():.2f}",
             sens_pause=f"{SE[SE.parameter == 'min_pause_s'].rank_corr_vs_default.min():.2f}",
             sens_pct=f"{SE[SE.parameter == 'adaptive_percentile'].rank_corr_vs_default.min():.2f}",
             sens_win_lo=int(SE[(SE.parameter == 'post_phase_end_s')].total_events.min()),
             sens_win_hi=int(SE[(SE.parameter == 'post_phase_end_s')].total_events.max()))
    A = pd.read_csv(TAB / "A_coordination_corr.csv")
    N["A"] = A
    r = A[(A.x == "chew_work_rate") & (A.y == "swallow_work_rate")].iloc[0]
    N.update(coup_r=f"{r.r:.2f}", coup_lo=f"{r.lo:.2f}", coup_hi=f"{r.hi:.2f}", coup_p=fp(r.p), coup_pfdr=fp(r.p_fdr), coup_n=int(r.n))
    r = A[(A.x == "chew_n") & (A.y == "swallow_n")].iloc[0]
    N.update(cnt_r=f"{r.r:.2f}", cnt_pfdr=fp(r.p_fdr))
    AP = pd.read_csv(TAB / "A_coordination_partials.csv").set_index("covariates")
    N["AP"] = AP
    N.update(part_bmi=f"{AP.loc['bmi', 'r']:.2f}", part_bmi_p=fp(AP.loc['bmi', 'p']), part_bmi_n=int(AP.loc['bmi', 'n']),
             part_fat=f"{AP.loc['fat_pct', 'r']:.2f}", part_fat_p=fp(AP.loc['fat_pct', 'p']), part_fat_n=int(AP.loc['fat_pct', 'n']),
             part_agesex=f"{AP.loc['age+sex', 'r']:.2f}", part_agesex_p=fp(AP.loc['age+sex', 'p']),
             part_all=f"{AP.loc['bmi+age+sex', 'r']:.2f}", part_all_p=fp(AP.loc['bmi+age+sex', 'p']),
             part_fatall=f"{AP.loc['fat_pct+age+sex', 'r']:.2f}", part_fatall_p=fp(AP.loc['fat_pct+age+sex', 'p']))
    N.update(xcorr_peak=_iqr(dvs.xcorr_peak, 2), xcorr_lag_med=f"{dvs.xcorr_lag_s.median():.2f}",
             lag_within05=_pct((dvs.xcorr_lag_s.abs() <= 0.5).mean()),
             chews_per_pse=_iqr(dvs.chews_per_swallow, 1), pse_per_phase=_iqr(dvs.swallows_per_phase, 2),
             frac_phases=_iqr(dvs.frac_phases_with_swallow, 2), latency=_iqr(dvs.post_phase_swallow_latency_s, 1),
             latency_n=int(dvs.post_phase_swallow_latency_s.notna().sum()),
             opt=_iqr(dvs.oral_processing_time_s, 1) if "oral_processing_time_s" in dvs else "-",
             pse_n_med=_iqr(dvs.swallow_n, 0), pse_rate=_iqr(dvs.swallow_rate_per_min, 1) if "swallow_rate_per_min" in dvs else "-",
             chew_n=_iqr(demo.chew_n, 0), chew_phases=_iqr(demo.chew_phases, 0), chew_active=_iqr(demo.chew_active_s, 0),
             chew_tcyc=_iqr(demo.chew_tcyc_s, 2), chew_wr=_iqr(demo.chew_work_rate, 3), sw_wr=_iqr(dvs.swallow_work_rate, 3),
             bmi=_iqr(demo.bmi, 1), fat=_iqr(demo.fat_pct, 1), height=_iqr(demo.height_cm, 0), weight=_iqr(demo.weight_kg, 1))
    DS = pd.read_csv(TAB / "DIR_summary.csv").iloc[0]
    N.update(coh_med=f"{DS.coherence_median:.2f}", coh_q1=f"{DS.coherence_q1:.2f}", coh_q3=f"{DS.coherence_q3:.2f}",
             coh_sur=f"{DS.coherence_sur_mean:.2f}", coh_above=_pct(DS.frac_coherence_above_surrogate),
             gc_cs=_pct(DS.frac_gc_chew2swallow_p05), gc_sc=_pct(DS.frac_gc_swallow2chew_p05),
             gc_cs_sur=_pct(DS.frac_gc_chew2swallow_sur05), gc_sc_sur=_pct(DS.frac_gc_swallow2chew_sur05),
             gc_both_sur=_pct(DS.frac_gc_both_sur05), net_med=f"{DS.net_logF_median:.2f}",
             net_pos=_pct(DS.frac_net_positive), net_p=fp(DS.net_wilcoxon_p),
             lag_med=f"{DS.lag_median / 20:.2f}", lag_min=f"{DS.lag_min / 20:.2f}", lag_max=f"{DS.lag_max / 20:.2f}",
             dir_n=int(DS.n))
    CY = pd.read_csv(TAB / "CYC_within_sequence.csv").set_index("outcome")
    N["CY"] = CY
    N.update(n_cycles=int(CY.loc["rise_time_s", "n_cycles"]),
             rt_b=f"{CY.loc['rise_time_s', 'beta_per_sd']:.3f}", rt_lo=f"{CY.loc['rise_time_s', 'ci_lo']:.3f}",
             rt_hi=f"{CY.loc['rise_time_s', 'ci_hi']:.3f}", rt_pfdr=fp(CY.loc["rise_time_s", "p_fdr"]),
             rt_icc=f"{CY.loc['rise_time_s', 'icc']:.2f}",
             du_b=f"{CY.loc['duration_s', 'beta_per_sd']:.3f}", du_p=fp(CY.loc["duration_s", "p"]), du_pfdr=fp(CY.loc["duration_s", "p_fdr"]),
             pk_b=f"{CY.loc['peak', 'beta_per_sd']:.3f}", pk_pfdr=fp(CY.loc["peak", "p_fdr"]),
             icc_lo=f"{CY.icc.min():.2f}", icc_hi=f"{CY.icc.max():.2f}")
    EW = pd.read_csv(TAB / "EV_within_meal.csv")
    N["EW"] = EW
    N.update(ev_minp=fp(EW.p_fdr.min()), ev_n=int(EW.n_events.iloc[0]))
    SB = pd.read_csv(TAB / "CONF_selection_bias.csv")
    N.update(sb_minp=fp(SB.p.min()), sb_k=len(SB))
    N["demo"] = demo; N["dvs"] = dvs
    return N


# ============================================================ text
TITLE = ("Phase-end submental events as candidate terminal swallows: dual-channel surface "
         "electromyography of chewing and swallowing during eating in healthy adults")
RUNNING_TITLE = "Chewing and swallowing electromyography"   # 39 characters, no abbreviation
KEYWORDS = ("Electromyography; Mastication; Deglutition; Masseter Muscle; Feeding Behavior; "
            "Wearable Electronic Devices")   # six MeSH headings


def P(s):
    """'p<0.001' or 'p=0.003' from a formatted p string."""
    return ("p" + s) if s.startswith("<") else ("p=" + s)


def PF(s):
    return ("pFDR" + s) if s.startswith("<") else ("pFDR=" + s)


def abstract_text(N):
    return [
        ("Background", "Chewing and swallowing are coupled, yet wearable monitors rarely quantify both. "
         "A validated masseter surface electromyography (sEMG) device measures "
         "chewing but is blind to swallowing."),
        ("Objectives", "To add a submental channel to this device, detect submental bursts compatible "
         "with the terminal swallow that closes a chewing bout, and quantify chewing-swallowing "
         "coupling during eating."),
        ("Methods", f"Two-channel sEMG envelopes (masseter, submental) were recorded in "
         f"{N['n_cohort']} adults eating a food sample; an operator logged perceived swallows. "
         "Phase-end submental events (PSEs) were submental bursts within 1 s before to 8 s after "
         "the end of a masseter-defined chewing phase passing duration, amplitude and "
         "quiet-masseter criteria. Without an instrumental reference, the detector was "
         "characterised by chance-corrected concordance with the marks, ablation against simpler "
         "rules, semi-synthetic injection and a pilot. "
         "Coupling was quantified by adiposity-adjusted intensity correlation, envelope synchrony, "
         "surrogate-tested coherence and Granger precedence, and mixed models."),
        ("Results", f"{N['n_pse']} PSEs were detected in {N['n_valid']}/{N['n_cohort']} participants; "
         f"{N['pct_insc']}% of marks fell inside the operating window. {N['prec3']}% of PSEs had a "
         f"mark within 3 s versus {N['prec3_null']}% by chance (×{N['prec3_enr']}); the window "
         f"alone produced this enrichment, recovering only {N['recall_all10']}% of marks. Chewing and submental work rates were correlated "
         f"(ρ={N['coup_r']}, {PF(N['coup_pfdr'])}; ρ={N['part_all']} adjusted for BMI, age and "
         f"gender). Envelopes were synchronous with bidirectional Granger precedence "
         f"({N['gc_both_sur']}%), indicating common masticatory drive. Chewing cycles "
         f"sharpened across the meal (rise time β={N['rt_b']}/SD, {PF(N['rt_pfdr'])})."),
        ("Conclusion", "A submental channel gated by chewing phases yields a reproducible, "
         "scope-limited count of candidate terminal swallows and makes chewing-swallowing coupling "
         "measurable with a simple device; counts are lower bounds pending instrumental validation."),
    ]


def build_main(doc, N, with_title=True):
    _WORDS["main"] = 0
    if with_title:
        _title_block(doc)
        _acknowledgments(doc)

    # ---------- Abstract ----------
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
        "In the process model of feeding, chewed food is transported to the oropharynx and "
        "accumulates there while chewing continues, so that swallows are embedded within the "
        f"masticatory sequence rather than appended to it{cite('hiiemae1999,palmer1992,matsuo2008')}. "
        "A single bite typically needs more than one swallow, the last of which, the terminal "
        f"swallow, clears the residue aggregated by the tongue{cite('okada2007')}. The number of "
        "chewing cycles before swallowing depends on the food and on the individual and sets the "
        f"swallowing threshold{cite('pereira2016')}; it is linked to eating rate, satiation and "
        f"postprandial metabolism{cite('robinson2014,zhu2013')}, and is relevant to screening for "
        f"oropharyngeal dysphagia, an under-recognised geriatric syndrome{cite('baijens2016')}.")
    para_cited(doc,
        "Objective monitoring of these behaviours has developed along two largely separate lines. "
        f"Chewing is captured reliably by jaw-elevator sEMG{cite('castroflorio2008,po2011')} and by "
        f"jaw-motion or strain wearables{cite('sazonov2008')}; we previously validated a low-cost "
        "masseter sEMG device that derives chewing time, chew count, cycle time, work and work "
        f"rate{cite('riente2023')} and applied it to glucose homeostasis{cite('riente2024')} and to "
        f"trigeminal neuralgia{cite('riente2025')}. Swallowing is monitored with submental sEMG, "
        "which records a composite of mylohyoid, digastric, geniohyoid and genioglossus "
        f"activity{cite('palmerpm1999')}, with normative data and a screening role in "
        f"dysphagia{cite('vaiman2004,vaiman2009,crary2006,ertekin1996')}. Automatic sEMG swallow "
        f"detectors range from feature-based rules{cite('constantinescu2018')} and combined "
        f"EMG-bioimpedance systems{cite('schultheiss2014')} to deep-learning classifiers validated "
        f"against videofluoroscopy{cite('mercado2025,shin2024')}; non-EMG alternatives include "
        f"cervical auscultation and accelerometry{cite('dudik2015')} and piezoelectric "
        f"necklaces{cite('kalantarian2015')}. In multi-sensor dietary monitors, swallow detection "
        f"during free eating remains the least precise task{cite('amft2008')}; most detectors were "
        "validated on command swallows of liquid boluses, not during continuous chewing, "
        f"and few wearables integrate oral processing and swallowing{cite('inostroza2025')}.")
    para_cited(doc,
        "Recording both functions with the same simple device faces a specific obstacle: the "
        "suprahyoid muscles under a submental electrode depress the jaw and move the tongue during "
        f"every chewing cycle{cite('monaco2008')}, so submental amplitude alone cannot separate a "
        "swallow from chewing. We moved our device's second channel from the contralateral masseter "
        "to the submental region and built a "
        "detector that looks for submental bursts only where the terminal swallow of a bout is "
        "expected: at the end of a masticatory phase, when the masseter falls silent. We call the "
        "detected objects phase-end submental events (PSEs), submental bursts compatible with a "
        "terminal swallow, not confirmed swallows. The aims were to describe the pipeline in full, "
        "to characterise what the detector can and cannot see without an instrumental reference, "
        "including a comparison with simpler rules, and to quantify chewing-swallowing coupling and "
        "within-meal dynamics in healthy adults.")

    # ---------- 2 Methods ----------
    h(doc, "2. Materials and methods", 1)
    h(doc, "2.1 Participants", 2)
    para_cited(doc,
        "Volunteers were enrolled at the Department of Neuroscience, Università Cattolica del Sacro "
        "Cuore, Rome, in October 2025 [TO CONFIRM: recruitment setting and inclusion/exclusion "
        "criteria]. The study followed the Declaration of Helsinki, was approved by the Ethics "
        "Committee of Università Cattolica del Sacro Cuore (protocol ID 3147) and all participants "
        f"gave written informed consent [TO CONFIRM: consent of the minors recorded]. {N['n_recorded']} "
        f"individuals were recorded once each; the analysis cohort comprised the {N['n_cohort']} "
        "adults with a complete questionnaire and body-composition record (Table 1). The "
        f"{N['n_minor']} minors and {N['n_nometa']} recordings without a complete record were "
        "excluded from every analysis (Supporting Information S1).")
    h(doc, "2.2 Recording system and protocol", 2)
    para_cited(doc,
        f"The device{cite('riente2023')} comprises two single-channel EMG amplifier modules with "
        "on-board rectification and low-pass filtering (Muscle Sensor v3, Advancer Technologies, "
        "USA), whose amplitude envelopes are sampled by a microcontroller board (Nano 33 BLE, "
        "Arduino, Italy; 10-bit converter, 0-1023 arbitrary units, nominal sampling interval 10 ms) "
        "and streamed by USB to a PC, where a dashboard stores one file per recording with 1-s "
        "timestamps. Each "
        "channel uses three disposable adhesive electrodes [TO CONFIRM: Ag/AgCl, size, "
        "inter-electrode distance, skin preparation]: channel 1 over the left masseter (muscle belly "
        "and lower end; reference on the zygomatic arch); channel 2 over the submental region "
        "(midline under the chin and right lateral end; reference on the zygomatic arch). Amplitudes are uncalibrated and attenuated by the "
        f"subcutaneous tissue{cite('nordander2003,stepp2012')}, so every intensity reading is "
        "relative to the cohort. Participants sat comfortably, were asked not to talk or move, ate "
        "a food sample [TO CONFIRM: food type, mass and number of boluses] as during a normal meal "
        "and raised a hand at each swallow; the operator logged each perceived swallow by a button "
        f"press in the acquisition software (1-s resolution). Recordings lasted {N['dur_min']}-"
        f"{N['dur_max']} s (median {N['dur_med']} s; Supporting Information S2).")
    h(doc, "2.3 Signal processing and chewing-phase segmentation", 2)
    para_cited(doc,
        "Processing was offline in Python. For each channel the mean of the first 0.5 s "
        "was subtracted and negative values were clipped. The masseter envelope was median-filtered "
        "(0.51 s) and thresholded at the 25th percentile of its active values after the first "
        "sustained burst; masticatory phases were above-threshold periods lasting at least 3 s and "
        "separated by pauses of at least 3 s, and chewing cycles were the contiguous active runs "
        "within a phase, giving chewing time, chew count, cycle time, work and work rate as "
        f"before{cite('riente2023')}. The implementation is a line-by-line port of "
        "the laboratory script: it reproduces the reference output exactly for the four chewing "
        f"features (r={N['port_chew_r']}, 100% exact match, n={N['port_n']}) and within one to two "
        f"events for PSE counts (r={N['port_deg_r']}, {N['port_deg_exact']}% exact; Supporting "
        "Information S4), a software-reproduction check that does not validate swallow detection.")
    h(doc, "2.4 Phase-end submental event detector", 2)
    para_cited(doc,
        "PSEs were identified on the submental channel in four stages (Figure 1). (i) Candidates: "
        "peaks of the 1.51-s median-filtered submental envelope (height 8 a.u., prominence 5 a.u., "
        "spacing 0.8 s) after a 5-s start delay, with the event extent set at 10% of the peak. "
        "(ii) Exclusion: candidates in the first 3 s of a masticatory phase were discarded. (iii) "
        "Phase-end window: a candidate was retained only if it fell between 1 s before and 8 s "
        "after the end of a masticatory phase, where the terminal swallow of a bout is "
        f"expected{cite('palmer1992,okada2007')}. (iv) Event criteria: duration 0.15-5 s, amplitude "
        "at least 10 a.u., a smooth waveform (at most 35 derivative sign changes per second and a "
        "derivative-to-amplitude ratio at most 4) and a local masseter below 1.5 times the chewing "
        "threshold. All thresholds are fixed constants inherited unchanged from the laboratory's "
        "pre-existing script; none was fitted to the operator marks or adjusted after the "
        "concordance analysis, but the script had been developed on these recordings, so no "
        "held-out validation exists. On this cohort the smoothness criteria rejected no candidate "
        f"(observed maxima {N['max_sc']} changes/s and {N['max_dar']}), so the specificity of the "
        "detector rests on stages (ii)-(iii) and on the masseter criterion, which we document rather "
        "than retune (parameter table and logic in Supporting Information S3).")
    h(doc, "2.5 Detector characterisation without an instrumental reference", 2)
    para_cited(doc,
        "The operator marks are button presses that can be missed or delayed, so they served as a "
        "concordance reference, never as a gold standard; marks and recordings were aligned in "
        "absolute clock time because their zero references differ. (a) Concordance: the fraction of "
        "PSEs with a mark within 3, 5 or 10 s (a precision proxy) and the fraction of marks "
        "recovered, overall and inside the operating window, each against a chance level from "
        "circular shifts of the marks (1000 draws; enrichment = observed/chance). (b) Stage-wise ablation: each stage was scored the "
        "same way (500 draws), together with three rules that do not use the window: an "
        "amplitude-only detector (submental envelope above 25% or 50% of its 95th percentile), the "
        "masseter-quiet rule alone, and a dual-channel dominance rule (submental amplitude above "
        "1.3 times the masseter amplitude over the event). (c) Semi-synthetic injection: a "
        "raised-cosine template shaped like the median accepted event (rise 0.85 s, decay 1.05 s) "
        "was added inside phase-end windows at 0.3-2 times the local in-phase submental level, three "
        "per recording, and recovery within 1 s by the unchanged detector was measured; mid-phase "
        "injection served as control. (d) Plausibility: masseter level during accepted versus "
        "rejected in-window candidates, and PSE width against the 0.5-2 s submental burst durations "
        f"of swallowing{cite('vaiman2004')}. (e) A task-isolated pilot (two additional participants, "
        "chew-only versus swallow-only sessions) and (f) one-at-a-time parameter sweeps complete "
        "the package (Supporting Information S5-S9).")
    h(doc, "2.6 Chewing-swallowing coupling", 2)
    para_cited(doc,
        "For participants with at least one PSE we computed: intensity coupling, the correlation "
        "between chewing work rate (masseter) and submental work rate during PSEs; envelope "
        "synchrony, the peak normalised cross-correlation of the two envelopes within 2 s and its "
        "lag; sequence organisation (chews per PSE, PSEs per phase, fraction of phases followed by a "
        "PSE, post-phase latency, oral-processing time before the first PSE); and PSE morphology. "
        "Rhythmic coupling was assessed by magnitude-squared coherence in the chewing band (0.5-3 "
        "Hz) and by bivariate Granger causality at a BIC-selected order of up to 1 s on 20-Hz, "
        "first-differenced, z-scored envelopes, each compared with 100 circular-shift surrogates of "
        "the submental series (Supporting Information S11).")
    h(doc, "2.7 Statistics", 2)
    para_cited(doc,
        "Correlations are Spearman ρ with 2000-sample bootstrap 95% confidence intervals and "
        "Benjamini-Hochberg false-discovery-rate correction within the family of five pre-specified "
        "coupling pairs; the intensity coupling was re-estimated as a partial rank correlation "
        "adjusted for body mass index, body-fat percentage, age and gender. Within-meal dynamics "
        "were tested with linear mixed models (random intercept per participant; outcome and "
        "position in the meal, 0-1 within each recording, z-scored; Wald tests; false-discovery-rate "
        "correction across outcomes; intraclass correlation reported). Analyses used Python 3.9 "
        "(NumPy, SciPy, statsmodels 0.14) with fixed seeds. Every number in this article is generated "
        "from the pipeline tables and checked by an automated gate; the code is public "
        f"({CODE_URL}).")

    # ---------- 3 Results ----------
    h(doc, "3. Results", 1)
    h(doc, "3.1 Cohort and candidate funnel", 2)
    para_cited(doc,
        f"The cohort comprised {N['n_cohort']} adults ({N['women']} women, {N['men']} men; median age "
        f"{N['age_med']} years, range {N['age_min']}-{N['age_max']}; Table 1). The two envelopes were "
        f"strongly co-activated (median cross-channel correlation {N['xcorr_ch_med']}). Of "
        f"{N['n_cand']} submental envelope candidates, "
        f"{N['n_excl']} fell in exclusion zones and {N['n_outwin']} outside any phase-end window "
        f"({N['pct_outwin']}% together); of the {N['n_inwin']} in-window candidates, "
        f"{N['n_rej_mast']} failed the masseter criterion, {N['n_rej_dur']} the duration and "
        f"{N['n_rej_amp']} the amplitude criterion, and {N['n_pse']} PSEs were accepted in "
        f"{N['n_valid']}/{N['n_cohort']} participants ({N['pct_valid']}%; Figure 2a). The "
        f"{N['n_zero']} participants without a PSE all carried operator marks ({N['zero_marks']} in "
        f"total), but only {N['zero_insc']} of these marks lay inside a phase-end window: the "
        "operator perceived swallows during ongoing chewing, which the detector excludes by "
        f"construction. Across the cohort, only {N['pct_insc']}% of the {N['n_marks']} marks fell "
        "inside the operating window.")
    _queue_table(N, cohort_table(N), ["Characteristic", "Median [IQR] or n (%)"], "Table 1.",
                 "Cohort, chewing and phase-end submental event descriptors.",
                 "PSE, phase-end submental event; IQR, interquartile range; a.u., uncalibrated arbitrary "
                 "units. Recording duration is given as median [range]. PSE descriptors refer to the "
                 "participants with at least one PSE.")
    h(doc, "3.2 Concordance, chance level and ablation", 2)
    para_cited(doc,
        f"{N['n_matched10']} of {N['n_pse']} PSEs ({N['prec10']}%) had a mark within 10 s, against "
        f"{N['prec10_null']}% expected by chance (×{N['prec10_enr']}, {P(N['prec10_p'])}); the "
        f"enrichment grew at tighter tolerances ({N['prec3']}% versus {N['prec3_null']}% within 3 s, "
        f"×{N['prec3_enr']}, {P(N['prec3_p'])}), as expected if PSEs are placed at the right moment "
        f"(Figure 2c). PSEs preceded the button press by "
        f"{N['offset_med'].lstrip('-')} s (median), consistent with operator reaction time. Because "
        f"the marks are dense ({N['marks_per_min']} per minute), recall figures are weak evidence: "
        f"the detector recovered {N['recall_all10']}% of all marks and {N['recall_in10']}% of the "
        f"in-window marks within 10 s, but the latter equals its chance level (×{N['rin10_enr']}, "
        f"{P(N['rin10_p'])}); within 5 s the in-window recall was {N['recall_in5']}% against "
        f"{N['rin5_null']}% by chance (×{N['rin5_enr']}, {P(N['rin5_p'])}).")
    para_cited(doc,
        "The ablation (Table 2, Figure 2b) shows where this specificity comes from. All submental "
        f"candidates coincided with a mark within 3 s in {N['abl_cand_prec']}% of cases, at chance "
        f"(×{N['abl_cand_enr']}); the exclusion zones changed little; the phase-end window raised "
        f"the precision proxy to {N['abl_window_prec']}% (×{N['abl_window_enr']}) while reducing the "
        f"event rate from {N['abl_cand_rate']} to {N['abl_window_rate']} per minute, and the final "
        f"event criteria left it unchanged (×{N['abl_pse_enr']}). No rule without the window reached "
        f"the same enrichment: the amplitude-only detectors recovered more marks "
        f"({N['abl_amp25_rec']}% within 3 s versus {N['abl_pse_rec']}% for PSEs) but at "
        f"×{N['abl_amp50_enr']}-{N['abl_amp25_enr']} over chance, the masseter-quiet rule alone at "
        f"×{N['abl_mastquiet_enr']} and the submental-dominance rule at ×{N['abl_dominance_enr']}. "
        "The window therefore trades recall for specificity and confines the detector to terminal "
        "events.")
    _queue_table(N, detector_table(N), ["Detector or stage", "Events", "Events/min",
                 "Precision proxy %", "Chance %", "Enrichment", "Marks recovered %"], "Table 2.",
                 "Stage-wise ablation of the PSE detector and baseline rules scored against the "
                 f"operator marks within 3 s ({N['n_marks']} marks, {N['n_cohort']} recordings).",
                 "PSE, phase-end submental event. Precision proxy, percentage of events with a mark "
                 "within 3 s; chance, mean of 500 circular-shift draws of the marks; enrichment, "
                 "observed/chance (p<0.05 for all rows except †, p>=0.05); marks recovered, percentage "
                 "of marks with an event within 3 s. The marks are operator button presses, so these "
                 "are concordance figures, not accuracy.")
    h(doc, "3.3 Semi-synthetic sensitivity, plausibility and pilot", 2)
    para_cited(doc,
        f"Template events injected inside phase-end windows were recovered in {N['semi05']}% "
        f"(95% CI {N['semi05_lo']}-{N['semi05_hi']}), {N['semi1']}% ({N['semi1_lo']}-{N['semi1_hi']}) "
        f"and {N['semi2']}% ({N['semi2_lo']}-{N['semi2_hi']}) of cases at 0.5, 1 and 2 times the "
        f"local chewing level (n={N['semi_n']} injections in {N['semi_rec']} recordings; Figure 2d), "
        "and never when injected mid-phase. Accepted events sat on a quieter masseter "
        f"than the phase they followed (median ratio {N['mr_acc']} versus {N['mr_rej']} for the "
        f"{N['n_rej_inwin']} rejected in-window candidates, {P(N['mr_p'])}; below 1 in "
        f"{N['mast_lt1']}% of PSEs), and {N['fwhm_lit']}% had a width at half maximum within the "
        "0.5-2 s range of submental swallowing bursts. In the task-isolated pilot the candidate and "
        f"event-criteria stages, run without the window, fired {N['pilot_chew']} times per minute on "
        f"chew-only and {N['pilot_swal']} times per minute on swallow-only recordings "
        f"({N['pilot_pairs']}/{N['pilot_tot']} pairs): waveform "
        "criteria alone do not reject chewing. The per-participant PSE ranking was stable to "
        f"one-at-a-time parameter changes (Spearman at least {N['sens_min']} versus the default) "
        f"except for the chewing-pause threshold ({N['sens_pause']}) and the adaptive-threshold "
        f"percentile ({N['sens_pct']}), which rescale absolute counts; widening the window from 4 "
        f"to 12 s changed the total from {N['sens_win_lo']} to {N['sens_win_hi']} events.")
    h(doc, "3.4 PSE morphology and chewing-swallowing coupling", 2)
    para_cited(doc,
        f"PSEs lasted {N['pse_dur']} s, with a rise time of {N['pse_rise']} s, a width at half "
        f"maximum of {N['pse_fwhm']} s and {N['pse_sub']} sub-peaks (median [IQR]; "
        f"{N['pse_piecemeal_pct']}% with multiple sub-peaks, the piecemeal profile of "
        f"eating-related swallowing{cite('ertekin1996')}). Chewing and submental work rates were "
        f"correlated (ρ={N['coup_r']}, 95% CI {N['coup_lo']} to {N['coup_hi']}, {PF(N['coup_pfdr'])}, "
        f"n={N['coup_n']}; Figure 3a), whereas chew and PSE counts were not (ρ={N['cnt_r']}, "
        f"{PF(N['cnt_pfdr'])}; Table 3). The intensity coupling was attenuated but retained after "
        f"adjustment for body mass index (ρ={N['part_bmi']}, {P(N['part_bmi_p'])}), for body mass "
        f"index, age and gender (ρ={N['part_all']}, {P(N['part_all_p'])}) and for body-fat "
        f"percentage, age and gender (ρ={N['part_fatall']}, {P(N['part_fatall_p'])}), and fell short "
        f"of significance when adjusted for body-fat percentage alone (ρ={N['part_fat']}, "
        f"{P(N['part_fat_p'])}, n={N['part_fat_n']}). The two envelopes were synchronous: the "
        f"cross-correlation peaked at {N['xcorr_peak']} with a median lag of {N['xcorr_lag_med']} s "
        f"(within 0.5 s in {N['lag_within05']}% of participants; Figure 3b). Chewing-band coherence "
        f"was {N['coh_med']} (IQR {N['coh_q1']}-{N['coh_q3']}) against {N['coh_sur']} for surrogates, "
        f"exceeding the surrogate 95th percentile in {N['coh_above']}% of participants (Figure 3c). "
        f"Granger precedence was significant in both directions in {N['gc_both_sur']}% of "
        "participants against surrogates, with no net direction (median log10 F ratio "
        f"{N['net_med']}, {N['net_pos']}% positive, Wilcoxon {P(N['net_p'])}): the two channels share "
        "a common rhythmic drive rather than a sequential relation. Sequence "
        f"metrics are given in Table 3 (chews per PSE {N['chews_per_pse']}; phases followed by a "
        f"PSE {N['frac_phases']}; post-phase latency {N['latency']} s).")
    h(doc, "3.5 Within-meal dynamics", 2)
    para_cited(doc,
        f"Across {N['n_cycles']} chewing cycles, individual chews sharpened as the meal progressed: "
        f"rise time decreased with position in the meal (β={N['rt_b']} SD per SD, 95% CI "
        f"{N['rt_lo']} to {N['rt_hi']}, {PF(N['rt_pfdr'])}; intraclass correlation {N['rt_icc']}; "
        f"Figure 3d), cycle duration showed a similar trend that did not survive correction "
        f"(β={N['du_b']}, {P(N['du_p'])}, {PF(N['du_pfdr'])}) and peak amplitude was unchanged "
        f"(β={N['pk_b']}, {PF(N['pk_pfdr'])}; Table 3). PSE morphology did not change with PSE "
        f"order across the meal (all pFDR>{N['ev_minp']}, n={N['ev_n']} events). Participants "
        "without a PSE did not differ from the others in age, body composition, handgrip or "
        f"chewing amplitude (all p>{N['sb_minp']}; Supporting Information S12).")
    _queue_table(N, coupling_table(N), ["Measure", "Estimate", "95% CI", "p"], "Table 3.",
                 "Chewing-swallowing coupling and within-meal dynamics in the participants with at "
                 f"least one PSE (n={N['coup_n']}) and in the whole cohort (cycle models, n={N['n_cohort']}).",
                 "PSE, phase-end submental event; CI, confidence interval; IQR, interquartile range; "
                 "BMI, body mass index; ICC, intraclass correlation coefficient; FDR, false discovery "
                 "rate; SD, standard deviation. Spearman ρ with bootstrap 95% CI and FDR-corrected p "
                 "within the family of five coupling pairs; partial rank correlations with t-based raw "
                 "p; mixed-model slopes in SD of the outcome per SD of meal position with Wald 95% CI and "
                 "FDR-corrected p across outcomes.")

    # ---------- 4 Discussion ----------
    h(doc, "4. Discussion", 1)
    para_cited(doc,
        "Adding a submental channel to a masseter sEMG device and gating it on the chewing phases "
        "yields a reproducible count of phase-end submental events, which we interpret as candidate "
        "terminal swallows, and makes chewing-submental coupling measurable during eating. "
        "The phase-end window is the only stage that raises concordance with the operator marks "
        "above chance, by discarding most submental bursts: only about a quarter of "
        "the marks fall inside the window, and a quarter of participants yield no PSE although they "
        "were seen to swallow. These are the swallows that occur during ongoing chewing, which the "
        f"process model of feeding predicts to be frequent{cite('hiiemae1999,palmer1992')} and which "
        f"a single submental channel cannot isolate from the co-activated suprahyoid complex{cite('monaco2008,palmerpm1999')}. "
        "PSE counts are therefore lower bounds on swallowing, and the per-participant ranking, "
        "which is stable to the detector parameters, is more trustworthy than the count.")
    para_cited(doc,
        "The concordance figures are deliberately modest and cannot be compared with the "
        "sensitivities above 90% reported for sEMG detectors validated on command swallows with "
        f"videofluoroscopic or manual-scoring references{cite('constantinescu2018,schultheiss2014,mercado2025')}. "
        "Our reference is an operator button press during natural eating, with 1-s resolution and a "
        "reaction delay, dense enough that a 10-s tolerance is nearly uninformative; hence chance "
        "levels and tighter tolerances. The ablation "
        "answers whether a simpler rule would do: an amplitude threshold on the submental channel "
        "recovers more marks, because submental bursts are everywhere during eating, but with lower "
        "enrichment over chance; a dominance rule between the two channels performs worst, because "
        "the suprahyoid muscles are active in every chewing cycle; the masseter-quiet rule helps "
        "only together with the window. Swallow detection in free eating is known to be "
        f"difficult{cite('amft2008')}; using the masticatory sequence itself as the timing context "
        "is new, and natural for a chewing monitor.")
    para_cited(doc,
        "The near-zero lag, the coherence "
        "well above surrogates and the bidirectional, symmetric Granger precedence are the "
        "signature of a common rhythmic drive to the jaw elevators and the suprahyoid depressors "
        "during mastication, not of a sequential chew-then-swallow mechanism; the same co-activation "
        "that couples the channels is what hides the swallows. The correlation between chewing and "
        "submental work rates survived adjustment for body mass index, age and gender but weakened "
        "when adjusted for body-fat percentage, so a shared attenuation of both channels by "
        f"subcutaneous tissue{cite('nordander2003')} cannot be excluded and the coupling should be "
        "treated as relative. The within-meal shortening of the chewing-cycle rise time, with "
        "unchanged amplitude, is consistent with progressive bolus reduction and with the "
        f"swallowing-threshold concept{cite('pereira2016')}, whereas the detected submental events "
        "were stable across the meal, as expected for a stereotyped act sampled sparsely.")
    para_cited(doc,
        "For oral rehabilitation the practical interest lies in the sequence metrics: chews per "
        "terminal event, oral-processing time before the first event and the fraction of chewing "
        "bouts closed by a detectable event are behavioural quantities related to eating rate, "
        f"satiation and postprandial metabolism{cite('robinson2014,zhu2013,riente2024')} and, in "
        f"older or dysphagic patients, to the efficiency of bolus clearance{cite('baijens2016,ertekin1996')}. "
        "The device reads them from a seated meal of a few minutes; whether they discriminate "
        "clinical states remains to be tested.")
    para_cited(doc,
        "The study has limitations. Without an instrumental swallow reference, sensitivity and "
        "specificity are unknown and only concordance, enrichment over chance and internal "
        "consistency are reported; the semi-synthetic test measures recovery of detector-typical "
        "bursts, not of real contaminated swallows. The detector was developed on the recordings "
        "used to characterise it, without a held-out set, and its waveform criteria were never "
        "binding. Amplitudes are uncalibrated, a single food sample was used in healthy adults, and "
        "the participants without a PSE limit the generalisability of the PSE-based metrics. Future "
        "work should pair the device with a synchronised instrumental reference, such as "
        f"videofluoroscopy or validated cervical sensing{cite('dudik2015')}, to convert concordance "
        "into accuracy, add amplitude normalisation, and extend the protocol to several foods and to "
        "clinical populations.")
    para_cited(doc,
        "In conclusion, a submental sEMG channel gated by the masticatory sequence provides a "
        "scope-limited, internally consistent detector of phase-end submental events compatible "
        "with terminal swallows, and exposes a chewing-submental coupling dominated by common "
        "drive. The pipeline is fully specified and public, so that its claims can be tested against "
        "an instrumental reference.")
    return doc


# ============================================================ tables
def cohort_table(N):
    demo, dvs = N["demo"], N["dvs"]
    n = len(demo)
    rows = [("Participants, n", str(n)),
            ("Gender (self-reported), women / men", f"{N['women']} / {N['men']}"),
            ("Age, years", _iqr(demo.age, 0)),
            ("Height, cm", N["height"]), ("Weight, kg", N["weight"]),
            ("Body mass index, kg/m2", N["bmi"]), ("Body fat, %", N["fat"]),
            ("Recording duration, s", f"{N['dur_med']} [{N['dur_min']}-{N['dur_max']}] (median [range])"),
            ("Masticatory phases per recording, n", N["chew_phases"]),
            ("Number of chews, n", N["chew_n"]),
            ("Chewing time, s", N["chew_active"]),
            ("Chewing cycle time, s", N["chew_tcyc"]),
            ("Chewing work rate, a.u.", N["chew_wr"]),
            ("Participants with at least one PSE, n (%)", f"{N['n_valid']} ({N['pct_valid']}%)"),
            ("PSEs per participant, n", N["pse_n_med"]),
            ("PSE rate, per min", N["pse_rate"]),
            ("Submental work rate during PSEs, a.u.", N["sw_wr"]),
            ("Chews per PSE, n", N["chews_per_pse"]),
            ("Oral-processing time before the first PSE, s", N["opt"])]
    if "dysphagia" in demo.columns:
        from stats import _yes
        s = demo.dysphagia.dropna(); k = int(_yes(s).sum())
        rows.append(("Self-reported swallowing difficulty, n (%)", f"{k} ({100 * k / max(1, len(s)):.0f}%)"))
    return pd.DataFrame(rows, columns=["Characteristic", "Value"])


def detector_table(N):
    from ablation import ORDER
    a3 = N["abl"][N["abl"].tol_s == 3.0].set_index("detector")
    rows = []
    for k, label in ORDER:
        r = a3.loc[k]
        enr = f"{r.enrichment:.2f}" + ("" if r.p_value < 0.05 else "†")
        rows.append((label, f"{int(r.n_events)}", f"{r.events_per_min:.1f}", f"{100 * r.precision:.0f}",
                     f"{100 * r.null_precision_mean:.0f}", enr, f"{100 * r.recall:.0f}"))
    return pd.DataFrame(rows, columns=["Detector or stage", "Events", "Events/min", "Precision %",
                                       "Chance %", "Enrichment", "Recall %"])


def coupling_table(N):
    A, AP, CY, EW = N["A"], N["AP"], N["CY"], N["EW"]
    lab = {("chew_work_rate", "swallow_work_rate"): "Chewing vs submental work rate (rho)",
           ("chew_n", "swallow_n"): "Number of chews vs number of PSEs (rho)",
           ("chew_active_s", "swallow_active_s"): "Chewing time vs PSE time (rho)",
           ("chew_work_rate", "swallow_n"): "Chewing work rate vs number of PSEs (rho)",
           ("chew_n", "post_phase_swallow_latency_s"): "Number of chews vs post-phase latency (rho)"}
    rows = []
    for _, r in A.iterrows():
        rows.append((lab.get((r.x, r.y), f"{r.x} vs {r.y}") + f", n={int(r.n)}", f"{r.r:.2f}",
                     f"{r.lo:.2f} to {r.hi:.2f}", fp(r.p_fdr)))
    for key, label in (("bmi", "Partial rho, adjusted for BMI"), ("fat_pct", "Partial rho, adjusted for body fat %"),
                       ("age+sex", "Partial rho, adjusted for age and gender"),
                       ("bmi+age+sex", "Partial rho, adjusted for BMI, age and gender"),
                       ("fat_pct+age+sex", "Partial rho, adjusted for body fat %, age and gender")):
        r = AP.loc[key]
        rows.append((f"{label}, n={int(r.n)}", f"{r.r:.2f}", "-", fp(r.p) + " (raw)"))
    rows += [("Cross-correlation peak (median [IQR])", N["xcorr_peak"], "-", "-"),
             ("Cross-correlation lag, s (median)", N["xcorr_lag_med"], "-", "-"),
             ("Chews per PSE (median [IQR])", N["chews_per_pse"], "-", "-"),
             ("PSEs per masticatory phase", N["pse_per_phase"], "-", "-"),
             ("Fraction of phases followed by a PSE", N["frac_phases"], "-", "-"),
             (f"Post-phase latency, s (n={N['latency_n']})", N["latency"], "-", "-"),
             ("Chewing-band coherence (median [IQR]; surrogate mean)", f"{N['coh_med']} [{N['coh_q1']}-{N['coh_q3']}]; {N['coh_sur']}", "-",
              f"above surrogates in {N['coh_above']}%"),
             ("Granger precedence significant in both directions vs surrogates", f"{N['gc_both_sur']}% of participants", "-", "-"),
             ("Net precedence, log10(F masseter-to-submental / F submental-to-masseter)", N["net_med"], "-", f"Wilcoxon {N['net_p']}")]
    labc = {"rise_time_s": "Cycle rise time", "duration_s": "Cycle duration", "peak": "Cycle peak amplitude",
            "area": "Cycle area", "inst_rate_hz": "Instantaneous chewing rate"}
    for k in ["rise_time_s", "duration_s", "peak", "area", "inst_rate_hz"]:
        if k in CY.index:
            r = CY.loc[k]
            rows.append((f"{labc[k]} vs meal position (beta/SD; ICC {r.icc:.2f})", f"{r.beta_per_sd:.3f}",
                         f"{r.ci_lo:.3f} to {r.ci_hi:.3f}", fp(r.p_fdr)))
    rows.append((f"PSE morphology vs PSE order (5 outcomes, n={N['ev_n']})", "none significant", "-", f">{fp(EW.p_fdr.min())}"))
    return pd.DataFrame(rows, columns=["Measure", "Estimate", "95% CI", "p"])


def _ama(ref):
    """Render 'Journal. YYYY;VOL(ISS):pages. doi:' as the JOR/AMA sample
    'Journal YYYY;VOL:pages. doi:' (issue number dropped)."""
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
    """Tables after the references, each with title and footnotes (JOR order)."""
    h(doc, "Tables", 1)
    for df, headers, label, title, footnote in N.get("_tables", []):
        p = doc.add_paragraph(); r = p.add_run(label + " "); r.bold = True; r.font.size = Pt(10)
        p.add_run(_nd(title)).font.size = Pt(10)
        add_table(doc, df, headers, bold_first=True)
        para(doc, footnote, italic=True, size=8.5)


# ============================================================ figure legends
def _legends(doc):
    h(doc, "Figure legends", 1)
    caption(doc, "Figure 1.", "Recording set-up and processing pipeline. (a) Electrode placement "
            "(schematic): masseter channel on the left cheek and submental channel under the chin, "
            "each with a reference electrode on the zygomatic arch. (b) Signal chain from the "
            "electrodes to the stored envelopes and the offline stages that segment masticatory "
            "phases on the masseter channel and phase-end submental events (PSEs) on the submental "
            "channel. (c) A representative recording: masseter (blue) and submental (orange) envelopes, "
            "masticatory phases (green), phase-end windows (yellow), submental candidates rejected "
            "(grey) and accepted as PSEs (red).")
    caption(doc, "Figure 2.", "Characterisation of the PSE detector. (a) Candidate funnel: submental "
            "candidates surviving each stage. (b) Precision proxy within 3 s of an operator mark for "
            "each stage and baseline rule (bars) against the circular-shift chance level (markers); "
            "numbers give the fraction of marks recovered. (c) Enrichment over chance of the precision "
            "proxy and of the in-window recall as a function of the matching tolerance (filled "
            "markers p<0.05). (d) Recovery of semi-synthetic events injected inside phase-end windows "
            "versus injected amplitude relative to the local chewing level (95% Wilson intervals); the "
            "dashed line marks mid-phase injection (not recovered by design).")
    caption(doc, "Figure 3.", "Chewing-swallowing coupling and within-meal dynamics. (a) Chewing versus "
            "submental work rate in the participants with at least one PSE (Spearman rho). (b) Lag of "
            "the peak cross-correlation between the two envelopes. (c) Chewing-band coherence against "
            "the 95th percentile of 100 circular-shift surrogates per participant (dashed: identity). "
            "(d) Chewing-cycle rise time (z-scored) across deciles of meal position, mean and 95% "
            "confidence interval over cycles, with the mixed-model slope.")


# ============================================================ supporting information
def build_supp(doc, N):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    p = doc.add_paragraph(); r = p.add_run("Supporting Information"); r.bold = True; r.font.size = Pt(14); p.alignment = CENTER
    para(doc, TITLE, italic=True, align=CENTER, size=10)
    # S1 flow
    h(doc, "S1. Participant flow and analysis cohort", 2)
    para(doc, f"{N['n_recorded']} individuals were recorded, one recording each, between 14 and 19 "
              f"October 2025. {N['n_minor']} were under 18 years of age and {N['n_nometa']} had no "
              "complete questionnaire/body-composition record in the final database; both groups were "
              f"excluded from every analysis in the article, leaving {N['n_cohort']} adults. Of these, "
              f"{N['n_valid']} had at least one PSE and form the subset used for PSE morphology and "
              "coupling. All detector-characterisation analyses (concordance, nulls, ablation, "
              f"semi-synthetic injection, plausibility, sensitivity) use the same {N['n_cohort']} "
              "recordings. The task-isolated pilot used two further participants not part of the cohort.")
    # S2 protocol
    h(doc, "S2. Recording system and protocol (full description)", 2)
    para(doc, "Hardware. The acquisition unit is the laboratory's 'Chewing' device (Riente et al., "
              "Biosensors 2023): two Muscle Sensor v3 EMG modules (Advancer Technologies; on-board "
              "differential amplification, full-wave rectification by diodes, active low-pass "
              "filtering and output smoothing, producing a positive amplitude envelope), connected "
              "through a resistive divider to an Arduino Nano 33 BLE (nRF52840; 10-bit analogue-to-"
              "digital converter, 0-1023 counts; nominal sampling interval 10 ms), powered by a "
              "battery and connected by USB cable to a PC running the acquisition dashboard. The "
              "dashboard displays the two channels live and stores one text file per recording "
              "(date, time, two integer values per row). [TO CONFIRM: module gain setting; battery "
              "type used in 2025; dashboard software version.] The module's analogue filter "
              "characteristics are those of the manufacturer's design; they were not modified, and "
              "the stored signal is therefore an uncalibrated envelope in arbitrary units.")
    para(doc, "Electrodes and placement. Three disposable adhesive surface electrodes per channel "
              "[TO CONFIRM: Ag/AgCl, diameter, inter-electrode distance]. Channel 1 (masseter, left "
              "side): one electrode at the centre of the muscle belly (centre of the cheek), one at "
              "its lower end, reference electrode on the zygomatic arch. Channel 2 (submental): one "
              "electrode at the midline under the chin, one at the right lateral end of the mylohyoid, "
              "reference electrode on the zygomatic arch. Placement followed written colour-coded "
              "instructions and reference photographs; muscle location by palpation during clenching "
              "and skin preparation were [TO CONFIRM].")
    para(doc, "Protocol. Participants sat in a comfortable, stable position, were asked not to talk "
              "or move during the recording, could keep their dentures if habitually used, and could "
              "drink a glass of water before and/or after the recording. They chewed and swallowed the "
              "food sample [TO CONFIRM: food, mass, number of boluses] as they would during a normal "
              "meal and raised a hand at each swallow. The operator started and stopped the recording "
              "and logged each perceived swallow by a button press that toggles the acquisition "
              "software between a 'chewing' and a 'swallow' state; the log stores these events with "
              f"1-s resolution. Recordings in the cohort lasted {N['dur_min']}-{N['dur_max']} s. "
              "Timestamps have 1-s resolution, so the effective sampling rate was estimated per "
              f"recording as (samples - 1)/(elapsed seconds): {N['fs_min']}-{N['fs_max']} Hz; the "
              "detector assumes 100 Hz.")
    para(doc, "Questionnaire and body composition. Age, self-reported gender, height, smoking, "
              "dominant hand, chewing pain and side preference, self-reported swallowing difficulty, "
              "reflux, dental status, occlusion and recent treatments were collected by questionnaire; "
              "weight, body mass index, body-fat and muscle percentages and visceral fat by "
              "bioimpedance; handgrip strength and estimated VO2max by standard tests.")
    # S3 detector parameters
    h(doc, "S3. Detector parameters, candidate-to-event logic and rejection funnel", 2)
    para(doc, "All values are fixed constants of the laboratory script (analisi_chewing.py) and of its "
              "port (analysis/src/official.py). None was fitted to the operator marks. Sample counts "
              "refer to the nominal 100 Hz.")
    P = DEG_DEFAULTS; PH = PHASE_DEFAULTS
    rows = [
        ("Baseline correction", "first 0.5 s mean subtracted, negatives clipped", "both channels"),
        ("Masseter smoothing", f"median filter, {P['mast_filter_size']} samples (0.51 s)", "chewing"),
        ("First-peak height for analysis start", "10 a.u.", "chewing"),
        ("Adaptive chewing threshold", f"{P['adaptive_percentile']}th percentile of the smoothed masseter > 5 a.u. after the first sustained (>= {P['min_sustained_s']} s) burst", "chewing"),
        ("Minimum pause between phases", f"{PH['min_pause_s']} s", "chewing"),
        ("Minimum phase duration", f"{PH['min_phase_duration_s']} s", "chewing"),
        ("Chewing cycle", "contiguous run of the adjusted masseter >= 1 a.u., > 6 samples and area > 100 a.u. x samples, inside a phase", "chewing"),
        ("Submental candidate envelope", f"median filter, {P['env_filter_size']} samples (1.51 s)", "PSE stage i"),
        ("Candidate peak", f"height >= {P['env_peak_height']} a.u., prominence >= {P['env_prominence']} a.u., spacing >= {P['env_peak_distance']} samples (0.8 s)", "PSE stage i"),
        ("Start delay", f"{P['min_delay_after_start_s']} s after the analysis start", "PSE stage i"),
        ("Event extent", f"descent to {int(P['border_fraction']*100)}% of the envelope peak, bounded by the neighbouring valleys (2 s for the first/last peak); fallback -0.3/+0.5 s", "PSE stage i"),
        ("Exclusion zones", f"pre-analysis region and the first {P['phase_start_buffer_s']} s of each phase", "PSE stage ii"),
        ("Phase-end window", f"from {P['pre_phase_end_s']} s before to {P['post_phase_end_s']} s after each phase end (peak inside, or extent overlapping)", "PSE stage iii"),
        ("Duration", f"{P['min_duration_s']}-{P['max_duration_s']} s", "PSE stage iv"),
        ("Amplitude", f">= {P['min_deg_amplitude']} a.u. (unsmoothed submental)", "PSE stage iv"),
        ("Smoothness", f"<= {P['max_derivative_sign_changes_per_s']:.0f} derivative sign changes/s and derivative-activity ratio <= {P['max_derivative_activity_ratio']:.0f} on the {P['fine_filter_size']}-sample median-filtered segment; never binding on this cohort (maxima {N['max_sc']} and {N['max_dar']})", "PSE stage iv"),
        ("Masseter context", f"mean smoothed masseter over the event < {P['mast_relax_factor']} x chewing threshold, or peak inside the window", "PSE stage iv"),
    ]
    add_table(doc, pd.DataFrame(rows, columns=["Parameter", "Value / definition", "Stage"]),
              ["Parameter", "Value / definition", "Stage"], bold_first=True)
    caption(doc, "Table S3a.", "Detector parameters.")
    para(doc, "Candidate-to-event logic. For each candidate peak, in this order: reject if the peak "
              "lies in an exclusion zone or the extent overlaps one; reject if the peak is outside "
              "every phase-end window and the extent overlaps none; reject if the duration is outside "
              "0.15-5 s; reject if the amplitude is below 10 a.u.; reject if the smoothness criteria "
              "fail; reject if the masseter criterion fails; otherwise accept as a PSE whose onset is "
              "the start of the extent. The enumeration of every candidate with its outcome is "
              "asserted to reproduce the official events exactly on every recording.")
    RR = pd.read_csv(TAB / "IV_reject_reasons.csv")
    add_table(doc, RR, ["Outcome", "Candidates"], fmt={"n": lambda v: str(int(v))}, bold_first=True)
    caption(doc, "Table S3b.", f"Rejection funnel over the {N['n_cand']} submental candidates of the cohort.")
    # S4 port
    h(doc, "S4. Software reproduction of the laboratory output", 2)
    PV = pd.read_csv(OUT / "qc_port_validation.csv")
    para(doc, "The Python port was compared feature by feature with the laboratory's reference file "
              f"on the {N['port_n']} recordings present in both. Pearson r and the percentage of "
              "recordings with an identical value (relative tolerance 0.1%) are reported. The four "
              "chewing features match exactly; the deglutition-event counts differ by one or two "
              f"events in {N['port_deg_nmis']} recordings, attributable to a minor revision of the "
              "laboratory script between the production of the reference file and its archiving. "
              "This comparison tests software reproduction only.")
    add_table(doc, PV, ["Feature", "n", "r", "Exact match %"],
              fmt={"n": lambda v: str(int(v)), "r": lambda v: f"{v:.4f}", "exact_match_pct": lambda v: f"{v:.1f}"}, bold_first=True)
    caption(doc, "Table S4.", "Port validation against the laboratory reference output.")
    # S5 marks
    h(doc, "S5. Operator marks and concordance", 2)
    AN = pd.read_csv(TAB / "ANN_concordance_summary.csv")
    para(doc, "The acquisition log and the raw file have different zero references (the log's start "
              "mark can trail the first stored sample by several seconds), so detected onsets were "
              "mapped to absolute clock time and compared with the marks there. Matching is greedy "
              "one-to-one by increasing absolute offset within the tolerance. The offset is "
              "detected onset minus mark time (negative: the PSE precedes the button press). The "
              "per-recording correlation between the number of marks and the number of PSEs is "
              f"low (Spearman {N['count_rho']}, p={N['count_p']}), as expected when most marks lie "
              "outside the operating window.")
    add_table(doc, AN[["n_recordings", "total_annotated", "total_detected", "total_matched",
                       "pooled_frac_events_matched", "pooled_frac_annot_matched", "offset_median_s",
                       "offset_iqr_lo_s", "offset_iqr_hi_s"]],
              ["Recordings", "Marks", "PSEs", "Matched (10 s)", "PSEs matched", "Marks matched",
               "Offset median s", "Offset Q1", "Offset Q3"],
              fmt={c: (lambda v: str(int(v))) for c in ("n_recordings", "total_annotated", "total_detected", "total_matched")} |
                  {"pooled_frac_events_matched": f2, "pooled_frac_annot_matched": f2, "offset_median_s": f2,
                   "offset_iqr_lo_s": f2, "offset_iqr_hi_s": f2}, bold_first=True)
    caption(doc, "Table S5.", "Pooled concordance between PSEs and operator marks within 10 s.")
    add_figure(doc, FIG / "fig_annotation_concordance.png", 6.3)
    caption(doc, "Figure S5.", "(a) PSEs versus marks per recording; (b) distribution of the "
            "onset-to-mark offset.")
    # S6 nulls
    h(doc, "S6. Chance-level nulls", 2)
    NU = pd.read_csv(TAB / "IV_null_concordance.csv")
    para(doc, "Two nulls were used. Circular shift: in each of 1000 draws every recording's marks are "
              "shifted by one random offset modulo the recording length, preserving their number and "
              "spacing. Gate-aware (in-window): the PSEs are re-placed uniformly at random inside the "
              "phase-end windows of their own recording, preserving their number; this null asks "
              "whether PSEs are placed better than a random position inside the window. In-window "
              "recall is computed against the marks inside the windows, whose number is recomputed "
              "under each shift. Reaction-corrected variants shift every mark earlier by the median "
              f"offset ({N['react']} s); because this offset is estimated from the same PSE-mark pairs, "
              "the corrected figures are reported here only.")
    nu = NU[NU.metric.isin(["specificity", "recall", "recall_in_scope"])][
        ["null", "metric", "tol_s", "observed", "null_mean", "null_ci_lo", "null_ci_hi", "enrichment", "p_value"]]
    add_table(doc, nu, ["Null", "Metric", "Tol. s", "Observed", "Chance", "2.5%", "97.5%", "Enrichment", "p"],
              fmt={"tol_s": lambda v: f"{v:g}", "observed": f2, "null_mean": f2, "null_ci_lo": f2,
                   "null_ci_hi": f2, "enrichment": f2, "p_value": fp,
                   "metric": lambda v: {"specificity": "precision proxy", "recall": "recall (all marks)",
                                        "recall_in_scope": "recall (in-window marks)"}.get(v, v)}, bold_first=True)
    caption(doc, "Table S6.", "Observed concordance versus the two nulls by tolerance. "
            f"In-window recall after reaction-time correction: {N['recall_in10_corr']}% within 10 s.")
    # S7 ablation
    h(doc, "S7. Stage-wise ablation and baseline rules", 2)
    AB = N["abl"]
    para(doc, "Each stage of the detector and each baseline rule was scored against the operator "
              "marks exactly as the full detector, with 500 circular-shift draws using the same "
              "shifts for all detectors. Amplitude-only detectors: runs of the 1.51-s submental "
              "envelope above 25% or 50% of its 95th percentile after the start delay, lasting at "
              "least 0.15 s, gaps shorter than 0.5 s merged. Masseter-quiet rule: candidates outside "
              "the exclusion zones whose mean smoothed masseter is below 1.5 times the chewing "
              "threshold. Dominance rule: candidates outside the exclusion zones whose mean submental "
              "amplitude exceeds 1.3 times the mean masseter amplitude over the event.")
    add_table(doc, AB[["label", "tol_s", "n_events", "events_per_min", "precision", "null_precision_mean",
                       "null_precision_hi95", "enrichment", "p_value", "recall", "null_recall_mean"]],
              ["Detector", "Tol. s", "Events", "Ev./min", "Precision", "Chance", "Chance 97.5%",
               "Enrichment", "p", "Recall", "Chance recall"],
              fmt={"tol_s": lambda v: f"{v:g}", "n_events": lambda v: str(int(v)), "events_per_min": f2,
                   "precision": f2, "null_precision_mean": f2, "null_precision_hi95": f2, "enrichment": f2,
                   "p_value": fp, "recall": f2, "null_recall_mean": f2}, bold_first=True)
    caption(doc, "Table S7.", "Ablation and baselines at 3-s and 10-s tolerance.")
    add_figure(doc, FIG / "fig_ablation.png", 6.4)
    caption(doc, "Figure S7.", "Precision proxy versus chance (a) and recall (b) at 3 s for every detector.")
    # S8 semi-synthetic + plausibility
    h(doc, "S8. Semi-synthetic injection and plausibility", 2)
    SM = pd.read_csv(TAB / "IV_semisynthetic_recall.csv"); PL = pd.read_csv(TAB / "IV_plausibility_summary.csv")
    para(doc, "Template: raised cosine with 0.85-s rise and 1.05-s decay (1.89 s), peak normalised to "
              "1, shaped after the median accepted event, so that the test measures recovery of "
              "detector-typical bursts inside the window and not the sensitivity to real contaminated "
              "swallows. Injection: three onsets per eligible recording drawn uniformly inside "
              "phase-end windows, at least 3 s from existing PSEs and from the next phase; amplitude "
              "alpha x the median positive submental level inside the chewing phases of that "
              "recording; the unchanged detector is re-run and a hit is a PSE peak within 1 s of the "
              "injected peak (Wilson 95% intervals). The spontaneous PSE rate is "
              f"{N['fp_win']} per minute inside the windows and {N['fp_out']} per minute outside.")
    add_table(doc, SM, ["alpha", "Injected", "Recordings", "Recovered", "Recall", "CI lo", "CI hi"],
              fmt={"alpha": lambda v: f"{v:g}", "n_injected": lambda v: str(int(v)), "n_recordings": lambda v: str(int(v)),
                   "n_recovered": lambda v: str(int(v)), "recall_v1": f2, "recall_ci_lo": f2, "recall_ci_hi": f2}, bold_first=True)
    caption(doc, "Table S8a.", "Recovery of injected events by relative amplitude.")
    pl = PL[PL.metric.isin(["dur_s", "fwhm_s", "rise_time_s", "mast_ratio_phase"])]
    add_table(doc, pl[["metric", "group", "n", "median", "q1", "q3", "p_mwu_accepted_vs_rejected_in_window"]],
              ["Metric", "Group", "n", "Median", "Q1", "Q3", "p (accepted vs rejected in window)"],
              fmt={"median": f2, "q1": f2, "q3": f2, "p_mwu_accepted_vs_rejected_in_window": fp, "n": lambda v: str(int(v)),
                   "metric": lambda v: {"dur_s": "duration s", "fwhm_s": "FWHM s", "rise_time_s": "rise time s",
                                        "mast_ratio_phase": "masseter during event / preceding phase"}.get(v, v)}, bold_first=True)
    caption(doc, "Table S8b.", "Plausibility of accepted versus rejected candidates (Mann-Whitney U).")
    add_figure(doc, FIG / "fig_internal_validation.png", 6.5)
    caption(doc, "Figure S8.", "Internal validation panels: recall of marks with null band, enrichment "
            "by tolerance, semi-synthetic recall, masseter context of candidates.")
    # S9 pilot
    h(doc, "S9. Task-isolated pilot", 2)
    PF = pd.read_csv(TAB / "IV_pilot_files.csv")
    para(doc, "Chew-only and swallow-only sessions from two additional participants, recorded with the "
              "same device without a phase log. Files were processed with a 5th-percentile baseline "
              "(robust to recordings that start mid-activity), a 1-s start delay and the candidate "
              "and event-criteria stages but no phase-end window (which needs chewing phases). "
              "Provenance flags are computed from the data (overlap of the two files of a pair in "
              "clock time; flat masseter in a chew-only file; activity at the very start); pairs with "
              f"overlap or a flat chewing file are excluded. Pooled over the {N['pilot_pairs']} "
              f"included pairs the ungated stages fire {N['pilot_chew']} times per minute on chew-only "
              f"and {N['pilot_swal']} on swallow-only recordings. With two participants and no "
              "per-swallow reference this is a construct check, not an accuracy estimate.")
    add_table(doc, PF[["file", "dur_s", "mast_p95", "sub_p95", "n_events_official", "n_events_ungated_p5",
                       "events_per_min_ungated_p5", "flag", "included"]],
              ["File", "Duration s", "Masseter p95", "Submental p95", "Gated events", "Ungated events",
               "Ungated ev./min", "Flags", "Included"],
              fmt={"dur_s": lambda v: f"{v:.0f}", "mast_p95": lambda v: f"{v:.0f}", "sub_p95": lambda v: f"{v:.0f}",
                   "events_per_min_ungated_p5": lambda v: f"{v:.1f}", "n_events_official": lambda v: str(int(v)),
                   "n_events_ungated_p5": lambda v: str(int(v)), "flag": lambda v: "" if v != v else str(v),
                   "included": lambda v: "yes" if v else "no"}, bold_first=True)
    caption(doc, "Table S9.", "Pilot files and provenance flags.")
    add_figure(doc, FIG / "fig_pilot_task_isolated.png", 6.4)
    caption(doc, "Figure S9.", "Pilot traces with ungated detections.")
    # S10 sensitivity
    h(doc, "S10. Parameter sensitivity", 2)
    SE = pd.read_csv(TAB / "SENS_swallow_params.csv")
    para(doc, "One-at-a-time sweeps around the default values. For each setting the number of PSEs, "
              "the fraction of participants without a PSE and the Spearman correlation of the "
              "per-participant counts with the default are reported.")
    add_table(doc, SE[["parameter", "value", "total_events", "zero_swallow_frac", "rank_corr_vs_default"]],
              ["Parameter", "Value", "PSEs", "Zero-PSE fraction", "Rank corr. vs default"],
              fmt={"zero_swallow_frac": f2, "rank_corr_vs_default": f2, "total_events": lambda v: str(int(v))}, bold_first=True)
    caption(doc, "Table S10.", "Sensitivity of the PSE counts to the detector parameters.")
    add_figure(doc, FIG / "fig_sensitivity.png", 6.4)
    caption(doc, "Figure S10.", "Event count and rank stability per setting.")
    # S11 directionality
    h(doc, "S11. Coherence and Granger precedence", 2)
    DS = pd.read_csv(TAB / "DIR_summary.csv")
    para(doc, "Signals: the baseline-adjusted envelopes decimated from 100 to 20 Hz (zero-phase FIR "
              "anti-aliasing). Coherence: Welch magnitude-squared coherence, 256-sample (12.8 s) Hann "
              "segments with 50% overlap, averaged over 0.5-3 Hz. Granger causality: on the "
              "first-differenced, z-scored series, one bivariate VAR order selected by BIC between 1 "
              "and 20 lags (0.05-1 s); F test of the driver's lags in an ordinary-least-squares model "
              "of the target (identical to the ssr F test of statsmodels), alpha 0.05. Surrogates: "
              "100 circular shifts of the submental series by at least 5 s, with coherence and both F "
              "statistics recomputed at the observed lag; empirical p = (surrogates >= observed + 1)/101. "
              "Net precedence: log10 of the ratio of the two F statistics (positive: the masseter past "
              "predicts the submental series better than the reverse), tested against zero by the "
              "Wilcoxon signed-rank test across participants. The earlier difference of log p-values "
              "was abandoned because p-values reach the floating-point floor in most recordings. "
              "Interpretation: envelopes co-activated by a common masticatory drive show high "
              "coherence and bidirectional precedence; these statistics quantify the shared rhythm "
              "and do not establish a chew-then-swallow mechanism.")
    add_table(doc, DS.T.reset_index().rename(columns={"index": "statistic", 0: "value"}),
              ["Statistic", "Value"], fmt={"value": lambda v: f"{v:.3f}" if isinstance(v, float) else str(v)}, bold_first=True)
    caption(doc, "Table S11.", f"Directionality summary over the {N['dir_n']} participants of the cohort.")
    add_figure(doc, FIG / "fig_directionality.png", 6.5)
    caption(doc, "Figure S11.", "Coherence versus surrogates, prevalence of significant precedence, net precedence.")
    # S12 additional tables
    h(doc, "S12. PSE morphology, mixed models and zero-PSE participants", 2)
    EV = pd.read_csv(OUT / "swallow_events.csv")
    feats = [("duration_s", "Duration s"), ("rise_time_s", "Rise time s"), ("decay_time_s", "Decay time s"),
             ("fwhm_s", "FWHM s"), ("rfd", "Rate of rise a.u./s"), ("rise_decay_ratio", "Rise/decay ratio"),
             ("n_subpeaks", "Sub-peaks"), ("peak", "Peak amplitude a.u.")]
    rows = [(lab, f"{EV[c].median():.2f}", f"{EV[c].quantile(.25):.2f}-{EV[c].quantile(.75):.2f}") for c, lab in feats if c in EV.columns]
    add_table(doc, pd.DataFrame(rows, columns=["Feature", "Median", "IQR"]), ["Feature", "Median", "IQR"], bold_first=True)
    caption(doc, "Table S12a.", f"Morphology of the {N['n_pse']} PSEs ({N['n_pse_subj']} participants).")
    add_figure(doc, FIG / "fig_swallow_morphology.png", 6.4)
    caption(doc, "Figure S12.", "Distributions of PSE morphology features.")
    CY = N["CY"].reset_index(); EW = N["EW"]
    cols = ["outcome", "n_cycles", "n_subj", "beta_per_sd", "ci_lo", "ci_hi", "p", "p_fdr", "var_subject", "var_resid", "icc"]
    add_table(doc, CY[cols], ["Outcome", "Cycles", "Participants", "beta/SD", "CI lo", "CI hi", "p", "p FDR",
                              "Var. participant", "Var. residual", "ICC"],
              fmt={"n_cycles": lambda v: str(int(v)), "n_subj": lambda v: str(int(v)), "beta_per_sd": f3, "ci_lo": f3,
                   "ci_hi": f3, "p": fp, "p_fdr": fp, "var_subject": f2, "var_resid": f2, "icc": f2}, bold_first=True)
    caption(doc, "Table S12b.", "Cycle-level mixed models: z-scored cycle feature ~ z-scored position in the "
            "meal, random intercept per participant (REML, Wald tests, Benjamini-Hochberg across outcomes).")
    cols = ["outcome", "n_events", "n_subj", "beta_per_sd", "ci_lo", "ci_hi", "p", "p_fdr", "var_subject", "var_resid", "icc"]
    add_table(doc, EW[cols], ["Outcome", "PSEs", "Participants", "beta/SD", "CI lo", "CI hi", "p", "p FDR",
                              "Var. participant", "Var. residual", "ICC"],
              fmt={"n_events": lambda v: str(int(v)), "n_subj": lambda v: str(int(v)), "beta_per_sd": f3, "ci_lo": f3,
                   "ci_hi": f3, "p": fp, "p_fdr": fp, "var_subject": f2, "var_resid": f2, "icc": f2}, bold_first=True)
    caption(doc, "Table S12c.", "Event-level mixed models: z-scored PSE feature ~ z-scored PSE order within "
            "the meal, random intercept per participant. In four models the participant variance converges to zero.")
    SB = pd.read_csv(TAB / "CONF_selection_bias.csv")
    add_table(doc, SB, ["Variable", "Median, with PSE", "Median, no PSE", "n with", "n without", "p"],
              fmt={"valid_med": f2, "zero_med": f2, "p": fp, "n_valid": lambda v: str(int(v)), "n_zero": lambda v: str(int(v))}, bold_first=True)
    caption(doc, "Table S12d.", "Participants with versus without a PSE (Mann-Whitney U, uncorrected).")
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
TOC_SUMMARY = ("A submental surface-electromyography channel added to a masseter chewing monitor detects "
               "phase-end submental events: bursts at the end of a chewing bout compatible with the terminal "
               "swallow. Gating on the masticatory sequence, not waveform shape, is what raises concordance "
               "with operator-logged swallows above chance. The two channels show a common rhythmic drive "
               "during chewing, an intensity coupling that survives adjustment for adiposity, and chewing "
               "cycles that sharpen across the meal.")


def _title_block(doc):
    p = doc.add_paragraph(); r = p.add_run(TITLE); r.bold = True; r.font.size = Pt(14); p.alignment = CENTER
    para(doc, f"Running title: {RUNNING_TITLE}", italic=True, align=CENTER, size=10)
    para(doc, AUTHORS, align=CENTER)
    for a in AFFILIATIONS:
        para(doc, a, size=10)
    para(doc, CORRESPONDING, size=10)


def _acknowledgments(doc):
    """JOR: acknowledgments precede the abstract and carry funding, the conflict-of-interest
    disclosure and the data accessibility statement."""
    h(doc, "Acknowledgments", 1)
    para(doc, "Funding. This research did not receive any specific grant from funding agencies in the "
              "public, commercial or not-for-profit sectors [TO CONFIRM: Blu Sistemi co-funding, if "
              "applicable].", size=10)
    para(doc, "Conflict of interest. S.C. and R.E. are employed by Chirale S.r.l., which contributed to "
              "the development of the acquisition system. The remaining authors declare no conflict of "
              "interest.", size=10)
    para(doc, f"Data accessibility. The analysis code is publicly available at {CODE_URL}. Raw sEMG "
              "recordings and acquisition logs are human-subject data, available from the corresponding "
              "author on reasonable request subject to ethics approval.", size=10)
    para(doc, "Author contributions. Alessia Riente: conception and design, data acquisition, analysis, "
              "drafting. Stefano Capezzone and Rosita Esposito: acquisition system, software, data "
              "curation. Marco De Spirito: resources, supervision, critical revision. Giuseppe Maulucci: "
              "conception and design, methodology, analysis, supervision, critical revision. All authors "
              "approved the final version and agree to be accountable for the work.", size=10)
    para(doc, "Ethics. Approved by the Ethics Committee of Università Cattolica del Sacro Cuore (ID 3147); "
              "all participants gave written informed consent.", size=10)
    para(doc, "Use of generative artificial intelligence. A generative AI assistant was used to improve "
              "language and readability and to organise the analysis code; the authors reviewed and "
              "edited the content and take full responsibility for it.", size=10)


def build_title_page(doc, N):
    _title_block(doc)
    para(doc, f"Keywords: {KEYWORDS}", size=10)
    para(doc, f"Word count: abstract {N['abstract_words']}; main text {N['main_words']} (excluding abstract, "
              f"references, tables and legends); {len(cite.order)} references; three tables; three figures; "
              "Supporting Information S1-S12.", size=10)
    _acknowledgments(doc)
    return doc


def build_cover_letter(doc, N):
    para(doc, "Rome, [date]")
    para(doc, "To the Editor-in-Chief, Journal of Oral Rehabilitation")
    para(doc, "Dear Editor,")
    para(doc, f"Please consider the enclosed original research article, \"{TITLE}\", for publication in the "
              "Journal of Oral Rehabilitation.")
    para(doc, "Chewing and swallowing are coupled stages of eating, yet they are almost never measured "
              "together with a simple device. Starting from a validated masseter surface-EMG chewing "
              "monitor, we added a submental channel and built a detector for phase-end submental events, "
              "submental bursts at the end of a chewing bout that are compatible with the terminal swallow. "
              f"In {N['n_cohort']} healthy adults we show that gating on the masticatory sequence, rather "
              "than on waveform shape, is what raises concordance with operator-logged swallows above "
              "chance, and that the two channels share a common rhythmic drive during mastication while "
              "chewing cycles sharpen across the meal. The work sits within applied oral physiology: it "
              "yields behavioural quantities, chews per terminal event and oral-processing time, that are "
              "relevant to eating rate, satiation and the assessment of swallowing efficiency in "
              "rehabilitation.")
    para(doc, "We have deliberately kept every claim close to the evidence. No instrumental swallow "
              "reference was available, so the detector is characterised by chance-corrected concordance, "
              "a stage-wise ablation against simpler rules, semi-synthetic injection and a task-isolated "
              "pilot, and the detected events are named for what they are rather than as confirmed "
              "swallows. The complete pipeline is public and every number in the manuscript is regenerated "
              "from the analysis tables and checked automatically.")
    para(doc, "[OPTIONAL: An earlier version of this work was reviewed by another journal; the present "
              "version was substantially revised in response to that review, in particular in the "
              "description of the protocol, the characterisation of the detector and the interpretation of "
              "the coupling analyses.]")
    para(doc, "The manuscript is original, is not under consideration elsewhere, and has been approved by "
              "all authors. The study was approved by the Ethics Committee of Università Cattolica del "
              "Sacro Cuore (ID 3147) and all participants gave written informed consent. S.C. and R.E. are "
              "employed by Chirale S.r.l., which contributed to the development of the acquisition system; "
              "the other authors have no conflict of interest.")
    para(doc, "Suggested reviewers: [name, affiliation, e-mail] x 3-5 [TO INSERT].")
    para(doc, "Thank you for considering our work.")
    para(doc, "Sincerely,")
    para(doc, "Giuseppe Maulucci, on behalf of all authors")
    return doc


def build_graphical_toc(doc):
    para(doc, TITLE, size=11)
    para(doc, AUTHORS.replace("*", "*"), size=10)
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
    _references(main); _tables_section(main, N); _legends(main)
    main.save(str(REPORT / "JOR_Main_Text.docx"))
    si = _doc(); build_supp(si, N); si.save(str(REPORT / "JOR_Supporting_Information.docx"))
    tp = _doc(); build_title_page(tp, N); tp.save(str(REPORT / "JOR_Title_Page.docx"))
    cl = _doc(); build_cover_letter(cl, N); cl.save(str(REPORT / "JOR_Cover_Letter.docx"))
    gt = _doc(); build_graphical_toc(gt); gt.save(str(REPORT / "JOR_Graphical_TOC.docx"))
    # combined preview with the figures embedded after the legends
    cite.order.clear(); N.pop("_tables", None)
    both = _doc(); build_main(both, N); _references(both); _tables_section(both, N); _legends(both)
    for fn in ("fig1_setup_pipeline.png", "fig2_detector.png", "fig3_coupling.png"):
        add_figure(both, FIG / fn, 6.5)
    both.add_page_break(); build_supp(both, N)
    out = REPORT / "Chewing_Swallowing_pipeline_EN.docx"; both.save(str(out))
    print(f"      main text {N['main_words']} words (limit 3000); abstract {N['abstract_words']} words "
          f"(limit 250); {len(cite.order)} references (limit 30)")
    return out


if __name__ == "__main__":
    out = build()
    print("saved:", out.name)
