"""Manuscript builder, Journal of Oral Rehabilitation format (revision h, 1 December
2026: the paper is refocused on one message, chewing pauses mark swallows: bout
ends and rhythm gaps as long and short pauses, the confirmation session in the
main text (2.5, 3.3, Figure 3), sequence metrics and their repeatability in
Table 3, the submental channel reduced to 2.6 and 3.5 with the detail in the
Supporting Information; the builder of revision g is kept as
make_article_jor_g.py. Revision g: confirmation session of November 2026, the
event sets re-scored with unchanged parameters in 12 volunteers, two repeated
recordings in eight. Revision f, 25 October
2026: rhythm gaps inside the bouts as an exploratory analysis, oral-health
subgroups, dashboard counts, coupling and within-episode dynamics moved to the
Supporting Information; the first JOR draft is kept as make_article_jor_v1.py,
the BSPC draft as make_article_bspc_v1.py).

Outputs (analysis/report/):
  JOR_Main_Text.docx               title block, acknowledgments, structured abstract,
                                   sections 1-4, references, tables, figure legends
  JOR_Supporting_Information.docx  S1-S17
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
    "riente2025": "Riente A, Abeltino A, Serantoni C, De Giulio MM, Bianchetti G, Santantonio M, et al. Using quantitative masticatory dysfunction to inform pain management in trigeminal neuralgia through electromyographic monitoring. J Oral Pathol Med. 2025;54:863-871. doi:10.1111/jop.70035",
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
    "mercado2025": "Mercado-Villegas JS, Orozco-Arroyave JR, Orozco-Duque A, Roldan-Vasco S. Automatic detection of swallowing events based on surface electromyography. J Electromyogr Kinesiol. 2025;85:103081. doi:10.1016/j.jelekin.2025.103081",
    "shin2024": "Shin B, Lee SH, Kwon K, Lee YJ, Crispe N, Ahn SY, et al. Automatic clinical assessment of swallowing behavior and diagnosis of silent aspiration using wireless multimodal wearable electronics. Adv Sci. 2024;11(34):2404211. doi:10.1002/advs.202404211",
    "amft2008": "Amft O, Troster G. Recognition of dietary activity events using on-body sensors. Artif Intell Med. 2008;42(2):121-136. doi:10.1016/j.artmed.2007.11.007",
    "dudik2015": "Dudik JM, Coyle JL, Sejdic E. Dysphagia screening: contributions of cervical auscultation signals and modern signal-processing techniques. IEEE Trans Hum Mach Syst. 2015;45(4):465-477. doi:10.1109/THMS.2015.2408615",
    "winter1994": "Winter DA, Fuglevand AJ, Archer SE. Crosstalk in surface electromyography: theoretical and practical estimates. J Electromyogr Kinesiol. 1994;4(1):15-26. doi:10.1016/1050-6411(94)90023-X",
    "inostroza2025": "Inostroza-Allende F, Soto-Fernandez P, Berretin-Felix G. Wearable electronic devices for monitoring mastication and swallowing in adults: a scoping review. Rev CEFAC. 2025;27(4):e4724. doi:10.1590/1982-0216/20252744724",
    "nordander2003": "Nordander C, Willner J, Hansson GA, Larsson B, Unge J, Granquist L, et al. Influence of the subcutaneous fat layer, as measured by ultrasound, skinfold calipers and BMI, on the EMG amplitude. Eur J Appl Physiol. 2003;89(6):514-519. doi:10.1007/s00421-003-0819-1",
    "vanderbilt2011": "van der Bilt A. Assessment of mastication with implications for oral rehabilitation: a review. J Oral Rehabil. 2011;38(10):754-780. doi:10.1111/j.1365-2842.2010.02197.x",
    "stepp2012": "Stepp CE. Surface electromyography for speech and swallowing systems: measurement, analysis, and interpretation. J Speech Lang Hear Res. 2012;55(4):1232-1246. doi:10.1044/1092-4388(2011/11-0214)",
    "lund1991": "Lund JP. Mastication and its control by the brain stem. Crit Rev Oral Biol Med. 1991;2(1):33-64. doi:10.1177/10454411910020010401",
    "jean2001": "Jean A. Brain stem control of swallowing: neuronal network and cellular mechanisms. Physiol Rev. 2001;81(2):929-969. doi:10.1152/physrev.2001.81.2.929",
    "steele2010": "Steele CM, Miller AJ. Sensory input pathways and mechanisms in swallowing: a review. Dysphagia. 2010;25(4):323-333. doi:10.1007/s00455-010-9301-5",
    "dodds1990": "Dodds WJ, Stewart ET, Logemann JA. Physiology and radiology of the normal oral and pharyngeal phases of swallowing. AJR Am J Roentgenol. 1990;154(5):953-963. doi:10.2214/ajr.154.5.2108569",
    "saitoh2007": "Saitoh E, Shibata S, Matsuo K, Baba M, Fujii W, Palmer JB. Chewing and food consistency: effects on bolus transport and swallow initiation. Dysphagia. 2007;22(2):100-107. doi:10.1007/s00455-006-9060-5",
    "prinz1995": "Prinz JF, Lucas PW. Swallow thresholds in human mastication. Arch Oral Biol. 1995;40(5):401-403. doi:10.1016/0003-9969(94)00185-E",
    "fontijn2004": "Fontijn-Tekamp FA, van der Bilt A, Abbink JH, Bosman F. Swallowing threshold and masticatory performance in dentate adults. Physiol Behav. 2004;83(3):431-436. doi:10.1016/j.physbeh.2004.08.026",
    "peyron2004": "Peyron MA, Mishellany A, Woda A. Particle size distribution of food boluses after mastication of six natural foods. J Dent Res. 2004;83(7):578-582. doi:10.1177/154405910408300713",
    "mishellany2006": "Mishellany A, Woda A, Labas R, Peyron MA. The challenge of mastication: preparing a bolus suitable for deglutition. Dysphagia. 2006;21(2):87-94. doi:10.1007/s00455-006-9014-y",
    "woda2006": "Woda A, Foster K, Mishellany A, Peyron MA. Adaptation of healthy mastication to factors pertaining to the individual or to the food. Physiol Behav. 2006;89(1):28-35. doi:10.1016/j.physbeh.2006.02.013",
    "fontijn2000": "Fontijn-Tekamp FA, Slagter AP, Van Der Bilt A, Van 't Hof MA, Witter DJ, Kalk W, et al. Biting and chewing in overdentures, full dentures, and natural dentitions. J Dent Res. 2000;79(7):1519-1524. doi:10.1177/00220345000790071501",
    "lassauzay2000": "Lassauzay C, Peyron MA, Albuisson E, Dransfield E, Woda A. Variability of the masticatory process during chewing of elastic model foods. Eur J Oral Sci. 2000;108(6):484-492. doi:10.1034/j.1600-0722.2000.00866.x",
    "farooq2017": "Farooq M, Sazonov E. Segmentation and characterization of chewing bouts by monitoring temporalis muscle using smart glasses with piezoelectric sensor. IEEE J Biomed Health Inform. 2017;21(6):1495-1503. doi:10.1109/JBHI.2016.2640142",
    "hiiemae1996": "Hiiemae K, Heath MR, Heath G, Kazazoglu E, Murray J, Sapper D, et al. Natural bites, food consistency and feeding behaviour in man. Arch Oral Biol. 1996;41(2):175-189. doi:10.1016/0003-9969(95)00112-3",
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
    # file properties: the template's defaults ("python-docx") are replaced by the manuscript's own
    c = d.core_properties
    c.author = "Riente A, Capezzone S, Esposito R, De Spirito M, Maulucci G"
    c.title = globals().get("TITLE", "")
    c.comments = ""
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
    demo = cohort.analysis_cohort(M); dvs = demo[demo.valid_swallow]
    Q = pd.read_csv(OUT / "qc_table.csv")
    N.update(n_recorded=len(Q), n_minor=int(Q.minor.sum()), n_nometa=int(Q.age.isna().sum()),
             n_cohort=len(demo), n_valid=int(demo.valid_swallow.sum()))
    N.update(miss_w=int(demo.weight_kg.isna().sum()), miss_bmi=int(demo.bmi.isna().sum()),
             miss_fat=int(demo.fat_pct.isna().sum()))
    N["n_zero"] = N["n_cohort"] - N["n_valid"]
    u18 = demo[demo.age < 18]
    N.update(n_adult=int((demo.age >= 18).sum()), n_u18=len(u18), u18_min=f"{u18.age.min():.0f}" if len(u18) else "-",
             u18_max=f"{u18.age.max():.0f}" if len(u18) else "-", pct_u18=_pct(len(u18) / len(demo)))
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
             pe_elsewhere=_pct(PE.frac_marks_elsewhere), pe_le0=_pct(PE.frac_window_marks_at_or_before_end),
             pe_subj_ends=f"{PE.subj_bout_ends_median:.0f}",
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
    PEE = pd.read_csv(TAB / "PE_boutend_concordance_eating.csv")
    for k in ("boutend", "pse"):
        for tol in (3, 10):
            r = PEE[(PEE.detector == k) & (PEE.tol_s == tol)].iloc[0]
            N[f"pe_eat_{k}_{tol}_null"] = _pct(r.null_precision_mean); N[f"pe_eat_{k}_{tol}_enr"] = f"{r.enrichment:.2f}"; N[f"pe_eat_{k}_{tol}_p"] = fp(r.p_value)
    PAU = pd.read_csv(TAB / "PE_pause_sensitivity.csv"); N["PAU"] = PAU
    for pz in (2, 3, 4):
        r = PAU[(PAU.min_pause_s == pz) & (PAU.tol_s == 3.0)].iloc[0]
        N[f"pause{pz}_n"] = int(r.n_events); N[f"pause{pz}_prec"] = _pct(r.precision); N[f"pause{pz}_null"] = _pct(r.null_precision_mean)
        N[f"pause{pz}_enr"] = f"{r.enrichment:.2f}"; N[f"pause{pz}_rec"] = _pct(r.recall)
    N["pause_enr_lo"] = f"{PAU[PAU.tol_s == 3.0].enrichment.min():.2f}"; N["pause_enr_hi"] = f"{PAU[PAU.tol_s == 3.0].enrichment.max():.2f}"
    TT = pd.read_csv(TAB / "PE_2x2.csv").set_index("rule"); N["TT"] = TT
    for key, lab in (("PSE in window", "pse"), ("any submental candidate in window", "cand")):
        r = TT.loc[key]
        N[f"tt_{lab}_p1"] = _pct(r.p_mark_given_rule); N[f"tt_{lab}_lo1"] = _pct(r.ci_lo_rule); N[f"tt_{lab}_hi1"] = _pct(r.ci_hi_rule)
        N[f"tt_{lab}_p0"] = _pct(r.p_mark_given_norule); N[f"tt_{lab}_lo0"] = _pct(r.ci_lo_norule); N[f"tt_{lab}_hi0"] = _pct(r.ci_hi_norule)
        N[f"tt_{lab}_rr"] = f"{r.risk_ratio:.2f}"; N[f"tt_{lab}_or"] = f"{r.odds_ratio:.2f}"; N[f"tt_{lab}_p"] = fp(r.fisher_p)
        N[f"tt_{lab}_gee_p"] = fp(r.gee_p); N[f"tt_{lab}_gee_or"] = f"{r.gee_odds_ratio:.2f}"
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
    N.update(n_cycles=int(CY.n_cycles.max()), n_cycles_rate=int(CY.loc["inst_rate_hz", "n_cycles"]) if "inst_rate_hz" in CY.index else int(CY.n_cycles.min()),
             icc_lo=f"{CY.icc.min():.2f}", icc_hi=f"{CY.icc.max():.2f}", n_slope_models=int(CY.random_slopes.sum()) if "random_slopes" in CY else 0)
    EW = pd.read_csv(TAB / "EV_within_meal.csv"); N["EW"] = EW
    _floor3 = lambda v: f"{np.floor(float(v) * 1000) / 1000:.3f}"   # 'all p>x' must hold after rounding
    N.update(ev_minp=_floor3(EW.p_fdr.min()), ev_n=int(EW.n_events.iloc[0]))
    SB = pd.read_csv(TAB / "CONF_selection_bias.csv")
    N.update(sb_minp=_floor3(SB.p.min()), sb_k=len(SB))
    # ---- revision f: window time, rhythm gaps, subgroups, dashboard counts, dental status
    N["pe_win_time"] = _pct(PE.frac_time_in_windows)
    RC = pd.read_csv(TAB / "RG_concordance.csv"); N["RC"] = RC
    for k in ("boutend", "gaps", "boutend_gaps", "pse"):
        for tol in (2, 3, 5, 10):
            r = RC[(RC.detector == k) & (RC.tol_s == tol)].iloc[0]
            N[f"rg_{k}_{tol}_prec"] = _pct(r.precision); N[f"rg_{k}_{tol}_null"] = _pct(r.null_precision_mean)
            N[f"rg_{k}_{tol}_enr"] = f"{r.enrichment:.2f}"; N[f"rg_{k}_{tol}_p"] = fp(r.p_value)
            N[f"rg_{k}_{tol}_rec"] = _pct(r.recall); N[f"rg_{k}_{tol}_nullrec"] = _pct(r.null_recall_mean)
        N[f"rg_{k}_n"] = int(RC[RC.detector == k].n_events.iloc[0])
        N[f"rg_{k}_rate"] = f"{RC[RC.detector == k].events_per_min.iloc[0]:.1f}"
    RE = pd.read_csv(TAB / "RG_concordance_eating.csv"); N["RE"] = RE
    for k in ("gaps", "boutend_gaps"):
        N[f"rg_eat_{k}_3_enr"] = f"{RE[(RE.detector == k) & (RE.tol_s == 3.0)].enrichment.iloc[0]:.2f}"
    RS = pd.read_csv(TAB / "RG_sensitivity.csv"); N["RS"] = RS
    s3 = RS[(RS.tol_s == 3.0) & (RS.detector == "gaps")]
    N.update(rg_sens_lo=f"{s3.enrichment.min():.2f}", rg_sens_hi=f"{s3.enrichment.max():.2f}")
    RG = pd.read_csv(TAB / "RG_summary.csv").iloc[0]; N["RG"] = RG
    N.update(rg_ngaps=int(RG.n_gaps), rg_per_min=f"{RG.gaps_per_min_chewing:.1f}", rg_subj=int(RG.subj_with_gap),
             rg_gap_s=f"{RG.gap_s_median:.1f}", rg_ratio_med=f"{RG.gap_ratio_median:.1f}", rg_frac_marked=_pct(RG.frac_gaps_marked),
             rg_t_med=_s1(RG.timing_median), rg_t_q1=_s1(RG.timing_q1), rg_t_q3=_s1(RG.timing_q3), rg_t_n=int(RG.timing_n),
             rg_sub_m=f"{RG.sub_marked_median:.2f}", rg_sub_u=f"{RG.sub_unmarked_median:.2f}", rg_sub_p=fp(RG.sub_subj_wilcoxon_p),
             rg_sub_n=int(RG.sub_subj_n), rg_prof_marks=int(RG.profile_marks), rg_prof_subj=int(RG.profile_subjects),
             rg_dip_m=f"{RG.dip_rate_marks:.2f}", rg_dip_r=f"{RG.dip_rate_random:.2f}", rg_dip_ratio=f"{RG.dip_ratio:.2f}",
             rg_dip_lo=f"{RG.dip_ratio_lo:.2f}", rg_dip_hi=f"{RG.dip_ratio_hi:.2f}", rg_dip_subj=_pct(RG.dip_subj_lower),
             rg_dip_p=fp(RG.dip_wilcoxon_p))
    SC = pd.read_csv(TAB / "SUB_concordance.csv"); N["SC"] = SC
    b3 = SC[(SC.detector == "boutend") & (SC.tol_s == 3.0)]; g3 = SC[(SC.detector == "gaps") & (SC.tol_s == 3.0)]
    N.update(sub_be_lo=f"{b3.enrichment.min():.2f}", sub_be_hi=f"{b3.enrichment.max():.2f}", sub_be_pmax=fp(b3.p_value.max()),
             sub_gap_lo=f"{g3.enrichment.min():.2f}", sub_gap_hi=f"{g3.enrichment.max():.2f}")
    nsub = b3.set_index("group").n_participants
    N.update(sub_n_right=int(nsub["side_right"]), sub_n_dent=int(nsub["dent_yes"]), sub_n_occl=int(nsub["occl_yes"]),
             sub_n_dys=int(nsub["dys_yes"]), sub_n_age50=int(nsub["age50"]),
             sub_all_sig=bool((b3.p_value < 0.05).all()))
    p3 = SC[(SC.detector == "pse") & (SC.tol_s == 3.0)].set_index("group")
    N.update(sub_pse_dent=f"{p3.loc['dent_yes', 'enrichment']:.2f}", sub_pse_dys=f"{p3.loc['dys_yes', 'enrichment']:.2f}",
             sub_pse_dent_chance=bool(p3.loc["dent_yes", "p_value"] >= 0.05))
    SQ = pd.read_csv(TAB / "SUB_sequence.csv"); N["SQ"] = SQ
    d = SQ[(SQ.group == "dent") & (SQ.feature == "cycles_per_bout")].iloc[0]
    N.update(dent_cpb_y=f"{d.median_yes:.0f}", dent_cpb_n=f"{d.median_no:.0f}", dent_cpb_p=fp(d.p_mwu), dent_cpb_padj=fp(d.p_age_adjusted),
             dent_age_y=f"{d.age_yes:.0f}", dent_age_n=f"{d.age_no:.0f}")
    DC = pd.read_csv(TAB / "CYC_device_counts.csv").iloc[0]; N["DC"] = DC
    N.update(dev_n=int(DC.n_chews), dev_chews=f"{DC.device_chews_median:.0f} [{DC.device_chews_q1:.0f}-{DC.device_chews_q3:.0f}]",
             dev_rho_pk=f"{DC.rho_peaks_device:.2f}", dev_rho_leg=f"{DC.rho_legacy_device:.2f}",
             dev_sw=f"{DC.device_swallows_median:.0f} [{DC.device_swallows_q1:.0f}-{DC.device_swallows_q3:.0f}]",
             dev_marks=f"{DC.marks_median:.0f}", dev_rho_sw=f"{DC.rho_marks_device:.2f}")
    from stats import _yes
    side = demo.chew_side.astype(str)
    N.update(n_dent=int(_yes(demo.dental_prosthesis.dropna()).sum()), n_occl=int(_yes(demo.occlusion_problem.dropna()).sum()),
             n_right=int(side.str.contains("destra").sum()), n_left=int(side.str.contains("sinistra").sum()),
             n_both=int(side.str.contains("simmetric").sum()), n_side=int(demo.chew_side.notna().sum()),
             n_dent_ans=int(demo.dental_prosthesis.notna().sum()), n_occl_ans=int(demo.occlusion_problem.notna().sum()))
    # ---- revision g: confirmation session (November 2026; confirmation.py)
    CSS = pd.read_csv(TAB / "CS_summary.csv").iloc[0]; N["CSS"] = CSS
    N.update(cs_n=int(CSS.n_participants), cs_rec=int(CSS.n_recordings), cs_two=int(CSS.n_participants_two),
             cs_marks=int(CSS.n_marks), cs_min=f"{CSS.logged_min:.1f}", cs_marks_min=f"{CSS.marks_per_min:.1f}",
             cs_ends=int(CSS.n_bout_ends), cs_gaps=int(CSS.n_gaps), cs_pse=int(CSS.n_pse), cs_cand=int(CSS.n_cand),
             cs_fs_min=f"{CSS.fs_min:.1f}", cs_fs_max=f"{CSS.fs_max:.1f}", cs_tail_max=f"{CSS.raw_after_stop_max:.0f}",
             cs_dur_med=f"{CSS.logged_s_median:.0f}", cs_dur_min=f"{CSS.logged_s_min:.0f}", cs_dur_max=f"{CSS.logged_s_max:.0f}",
             cs_inbout=_pct(CSS.frac_marks_in_bout), cs_inwin=_pct(CSS.frac_marks_in_window), cs_elsewhere=_pct(CSS.frac_marks_elsewhere),
             cs_win_time=_pct(CSS.frac_time_in_windows), cs_off_med=_s1(CSS.window_mark_offset_median),
             cs_off_q1=_s1(CSS.window_mark_offset_q1), cs_off_q3=_s1(CSS.window_mark_offset_q3),
             cs_ends_mark=_pct(CSS.frac_bout_ends_with_mark), cs_marks_per_end=f"{CSS.marks_per_bout_end:.1f}",
             cs_flag_int=int(CSS.n_flag_interrupted), cs_flag_sub=int(CSS.n_flag_sub_drift), cs_flagged=int(CSS.n_flagged),
             cs_be_part=int(CSS.n_boutend_participants), cs_be_above=int(CSS.n_boutend_above_chance), cs_be_sign_p=fp(CSS.boutend_sign_p),
             cs_freq=f"{CSS.chew_freq_median:.2f} [{CSS.chew_freq_q1:.2f}-{CSS.chew_freq_q3:.2f}]")
    CSC = pd.read_csv(TAB / "CS_concordance.csv"); N["CSC"] = CSC
    for k in ("boutend", "gaps", "boutend_gaps", "pse"):
        for tol in (2, 3, 5, 10):
            r = CSC[(CSC.detector == k) & (CSC.tol_s == tol)].iloc[0]
            N[f"cs_{k}_{tol}_prec"] = _pct(r.precision); N[f"cs_{k}_{tol}_null"] = _pct(r.null_precision_mean)
            N[f"cs_{k}_{tol}_enr"] = f"{r.enrichment:.2f}"; N[f"cs_{k}_{tol}_p"] = fp(r.p_value)
            N[f"cs_{k}_{tol}_rec"] = _pct(r.recall); N[f"cs_{k}_{tol}_nullrec"] = _pct(r.null_recall_mean)
    N["cs_main_sig"] = bool((CSC[(CSC.tol_s == 3.0) & CSC.detector.isin(["boutend", "gaps", "boutend_gaps", "pse"])].p_value < 0.05).all())
    CSB = pd.read_csv(TAB / "CS_bootstrap.csv").set_index("detector"); N["CSB"] = CSB
    for k in ("boutend", "gaps", "boutend_gaps", "pse"):
        N[f"cs_{k}_enr_lo"] = f"{CSB.loc[k, 'enrichment_lo']:.2f}"; N[f"cs_{k}_enr_hi"] = f"{CSB.loc[k, 'enrichment_hi']:.2f}"
        N[f"cs_{k}_prec_lo"] = _pct(CSB.loc[k, "precision_lo"]); N[f"cs_{k}_prec_hi"] = _pct(CSB.loc[k, "precision_hi"])
        N[f"cs_{k}_rec_lo"] = _pct(CSB.loc[k, "recall_lo"]); N[f"cs_{k}_rec_hi"] = _pct(CSB.loc[k, "recall_hi"])
    CSU = pd.read_csv(TAB / "CS_subsets.csv"); N["CSU"] = CSU
    for key in ("first", "second", "unflagged"):
        r = CSU[(CSU.subset == key) & (CSU.detector == "boutend")].iloc[0]
        N[f"cs_{key}_enr"] = f"{r.enrichment:.2f}"; N[f"cs_{key}_p"] = fp(r.p_value); N[f"cs_{key}_prec"] = _pct(r.precision)
        N[f"cs_{key}_null"] = _pct(r.null_precision_mean); N[f"cs_{key}_rec"] = int(r.n_recordings); N[f"cs_{key}_marks"] = int(r.n_marks)
    CSP = pd.read_csv(TAB / "CS_pause_sensitivity.csv"); N["CSP"] = CSP
    N.update(cs_pause_lo=f"{CSP[CSP.tol_s == 3.0].enrichment.min():.2f}", cs_pause_hi=f"{CSP[CSP.tol_s == 3.0].enrichment.max():.2f}")
    CSK = pd.read_csv(TAB / "CS_gap_sensitivity.csv"); N["CSK"] = CSK
    k3 = CSK[(CSK.tol_s == 3.0) & (CSK.detector == "gaps")]
    N.update(cs_k_lo=f"{k3.enrichment.min():.2f}", cs_k_hi=f"{k3.enrichment.max():.2f}")
    CST = pd.read_csv(TAB / "CS_2x2.csv").set_index("rule"); N["CST"] = CST
    for key, lab in (("PSE in window", "pse"), ("any submental candidate in window", "cand")):
        r = CST.loc[key]
        N[f"cst_{lab}_p1"] = _pct(r.p_mark_given_rule); N[f"cst_{lab}_p0"] = _pct(r.p_mark_given_norule)
        N[f"cst_{lab}_lo1"] = _pct(r.ci_lo_rule); N[f"cst_{lab}_hi1"] = _pct(r.ci_hi_rule)
        N[f"cst_{lab}_lo0"] = _pct(r.ci_lo_norule); N[f"cst_{lab}_hi0"] = _pct(r.ci_hi_norule)
        N[f"cst_{lab}_rr"] = f"{r.risk_ratio:.2f}"; N[f"cst_{lab}_p"] = fp(r.fisher_p); N[f"cst_{lab}_gee_p"] = fp(r.gee_p)
    CSR = pd.read_csv(TAB / "CS_repeat.csv").set_index("metric"); N["CSR"] = CSR
    r = CSR.loc["cycles_per_mark"]
    N.update(cs_rep_n=int(r.n_participants), cs_rep_icc=f"{r.icc1:.2f}", cs_rep_lo=f"{r.icc_lo:.2f}", cs_rep_hi=f"{r.icc_hi:.2f}",
             cs_rep_first=f"{r.median_first:.0f}", cs_rep_second=f"{r.median_second:.0f}")
    CSX = pd.read_csv(TAB / "CS_coactivation.csv").set_index("measure"); N["CSX"] = CSX
    N.update(csx_n=int(CSX.loc["coherence_at_peak", "n"]), csx_coh=f"{CSX.loc['coherence_at_peak', 'median']:.2f}",
             csx_lag=f"{CSX.loc['lag_ms', 'median']:.0f}", csx_ratio=f"{CSX.loc['amp_ratio_p95', 'median']:.2f}",
             csx_r=f"{CSX.loc['r_cycle_amp', 'median']:.2f}", csx_lag50=_pct(CSX.frac_abs_lag_le50.iloc[0]))
    N["CSREC"] = pd.read_csv(TAB / "CS_recordings.csv"); N["CSPART"] = pd.read_csv(TAB / "CS_participants.csv")
    # audit checks (swallow_rhythm_checks.py): weaker cycle after any long interval; detector sensitivity of A1
    DS = pd.read_csv(TAB / "SR_detector_sensitivity.csv")
    d0, d1 = DS.iloc[0], DS.iloc[1]
    N.update(sr_low_iv0=f"{d1.interval0_signal:.2f}", sr_low_iv0_ref=f"{d1.interval0_other:.2f}", sr_low_dir=int(d1.n_longer),
             sr_low_n=int(d1.n_participants), sr_low_cycles=int(d1.n_cycles), sr_def_cycles=int(d0.n_cycles),
             sr_low_iv0_1=f"{d1.interval0_signal:.1f}",
             sr_low_extra_s=f"{(d1.interval0_signal - d1.interval0_other) / float(N['chew_freq'].split()[0]):.1f}")
    NP = pd.read_csv(TAB / "SR_nextpeak_by_length.csv")
    npk = lambda a: f"{NP[NP.length_from == a].next_peak_median.iloc[0]:.2f}"
    N.update(np_norm=npk(0.8), np_23=npk(2.0), np_35=npk(3.0))
    LI = pd.read_csv(TAB / "SR_long_intervals.csv")
    for tag, (a, b) in (("li", (2.0, 5.0)), ("li2", (2.0, 3.5))):
        r = LI[(LI.length_from == a) & (LI.length_to == b)].iloc[0]
        N.update({f"{tag}_sig": f"{r.next_peak_signal:.2f}", f"{tag}_nosig": f"{r.next_peak_no_signal:.2f}",
                  f"{tag}_n": int(r.n_participants), f"{tag}_weaker": int(r.n_weaker_with_signal), f"{tag}_p": fp(r.p),
                  f"{tag}_pnum": float(r.p), f"{tag}_len_sig": f"{r.length_signal:.2f}",
                  f"{tag}_len_nosig": f"{r.length_no_signal:.2f}"})
    CSRr = pd.read_csv(TAB / "CS_repeat.csv").set_index("metric")
    N.update(cs_rep_sp=f"{CSRr.loc['cycles_per_mark', 'spearman']:.2f}",
             cs_rep_cpb_sp=f"{CSRr.loc['cycles_per_bout', 'spearman']:.2f}",
             cs_rep_bd_sp=f"{CSRr.loc['bout_dur_s', 'spearman']:.2f}")
    # shape of the submental bursts (burst_shape.py, exploratory, cohort)
    BS = pd.read_csv(TAB / "BS_summary.csv").set_index("comparison"); N["BS"] = BS
    for k in ("C1", "C2", "C3", "C4", "C1s", "C3s", "C4b"):
        r = BS.loc[k]
        N.update({f"bs_{k.lower()}": f"{r.auc:.2f}", f"bs_{k.lower()}_lo": f"{r.auc_lo:.2f}", f"bs_{k.lower()}_hi": f"{r.auc_hi:.2f}",
                  f"bs_{k.lower()}_npos": int(r.n_pos), f"bs_{k.lower()}_nneg": int(r.n_neg),
                  f"bs_{k.lower()}_part": int(r.n_participants_pos)})
    BB = pd.read_csv(TAB / "BS_bursts.csv"); med = BB.groupby("group")[["sub_peak", "mas_mean"]].median()
    N.update(bs_sw_peak=f"{med.loc['SW_END', 'sub_peak']:.2f}", bs_chew_peak=f"{med.loc['CHEW', 'sub_peak']:.2f}",
             bs_sw_mas=f"{med.loc['SW_END', 'mas_mean']:.2f}", bs_chew_mas=f"{med.loc['CHEW', 'mas_mean']:.2f}")
    BF = pd.read_csv(TAB / "BS_feature_auc.csv"); N["BSF"] = BF
    f4 = BF[BF.comparison == "C4b"].set_index("feature").auc
    N.update(bs_c4b_peak_auc=float(f4["submental peak"]), bs_c4b_fwhm_auc=float(f4["half-width"]))
    # age and sex of the session volunteers (aggregates of the private register, confirmation.demographics)
    D = pd.read_csv(TAB / "CS_demographics.csv").iloc[0]
    N.update(cs_women=int(D.n_women), cs_men=int(D.n_men), cs_age_med=f"{D.age_median:.1f}",
             cs_age_iqr=f"{D.age_median:.1f} [{D.age_q1:.1f}-{D.age_q3:.1f}]", cs_age_min=f"{D.age_min:.0f}",
             cs_age_max=f"{D.age_max:.0f}", cs_minors=int(D.n_minors))
    # ---- revision h: chewing pauses as the single message; sequence metrics (Table 3)
    from scipy.stats import spearmanr
    seqc = demo.merge(PSUB[["ID", "n_marks", "T_s"]], on="ID", how="left")
    seqc["cycles_per_mark"] = seqc.chew_n / seqc.n_marks.replace(0, np.nan)
    seqc["marks_per_min"] = seqc.n_marks / (seqc.T_s / 60.0)
    N["SEQC"] = seqc
    ok = seqc[["cycles_per_mark", "cycles_per_bout"]].dropna()
    N.update(cyc_per_mark=_iqr(seqc.cycles_per_mark, 1), marks_min_iqr=_iqr(seqc.marks_per_min, 1),
             cpb_cpm_rho=f"{spearmanr(ok.cycles_per_mark, ok.cycles_per_bout).correlation:.2f}", cpb_cpm_n=len(ok),
             cs_cpb_cpm_rho=f"{CSS.rho_cycles_per_bout_vs_per_mark:.2f}", cs_cpb_cpm_n=int(CSS.n_rho_participants))
    for m, key in (("cycles_per_bout", "cpb"), ("bout_dur_s", "bd"), ("chew_freq_hz", "cf"), ("marks_per_min", "mm")):
        r = CSR.loc[m]
        N[f"cs_rep_{key}_icc"] = f"{r.icc1:.2f}"; N[f"cs_rep_{key}_lo"] = f"{r.icc_lo:.2f}"; N[f"cs_rep_{key}_hi"] = f"{r.icc_hi:.2f}"
    from scipy.stats import mannwhitneyu
    cpm_p = {}
    for col in ("dental_prosthesis", "occlusion_problem", "dysphagia"):
        d_ = seqc[seqc[col].notna() & seqc.cycles_per_mark.notna()]
        y_ = _yes(d_[col]).to_numpy(bool)
        cpm_p[col] = float(mannwhitneyu(d_.cycles_per_mark[y_], d_.cycles_per_mark[~y_]).pvalue)
        N[f"cpm_{col}_y"] = f"{d_.cycles_per_mark[y_].median():.1f}"; N[f"cpm_{col}_n"] = f"{d_.cycles_per_mark[~y_].median():.1f}"
        N[f"cpm_{col}_p"] = fp(cpm_p[col])
    N.update(cpm_dental_minp=f"{np.floor(min(cpm_p.values()) * 100) / 100:.2f}", cpm_dental_sig=bool(min(cpm_p.values()) < 0.05))
    N.update(cs_rep_first1=f"{CSR.loc['cycles_per_mark', 'median_first']:.1f}", cs_rep_second1=f"{CSR.loc['cycles_per_mark', 'median_second']:.1f}",
             cs_rep_mad=f"{CSR.loc['cycles_per_mark', 'median_abs_diff_pct']:.0f}")
    N["demo"] = demo; N["dvs"] = dvs
    # ---- revision i: the swallow in the chewing sequence (swallow_rhythm.py; session test pre-registered)
    for pre, lab in (("sr", "SR"), ("srs", "SRS")):
        S = pd.read_csv(TAB / f"{lab}_summary.csv").set_index("metric"); N[f"{lab}_SUMMARY"] = S
        DIR = pd.read_csv(TAB / f"{lab}_direction.csv").set_index("metric"); N[f"{lab}_DIRECTION"] = DIR
        N[f"{lab}_PROFILE"] = pd.read_csv(TAB / f"{lab}_profile.csv")

        def put(key, metric, below=False):
            r = S.loc[metric]
            N[f"{pre}_{key}"] = f"{r.signals:.2f}"; N[f"{pre}_{key}_ref"] = f"{r.reference:.2f}"
            N[f"{pre}_{key}_n"] = int(r.n_participants); N[f"{pre}_{key}_ev"] = int(r.n_events)
            N[f"{pre}_{key}_dir"] = int(DIR.loc[metric, "n_lower" if below else "n_higher"])   # exact: ties not counted
            N[f"{pre}_{key}_tie"] = int(DIR.loc[metric, "n_tie"])
            N[f"{pre}_{key}_p"] = fp(r.p); N[f"{pre}_{key}_p1"] = fp(r.p_less if below else r.p_greater)
            N[f"{pre}_{key}_pnum"] = float(r.p); N[f"{pre}_{key}_p1num"] = float(r.p_less if below else r.p_greater)
        put("iv0", "interval_+0_vs_other"); put("ivm1", "interval_-1_vs_other"); put("ivp1", "interval_+1_vs_other")
        put("ivp3", "interval_+3_vs_other")
        put("iv0t", "interval_+0_vs_random_time")
        for k in range(1, 6):
            put(f"pkm{k}", f"cycle_peak_-{k}_vs_other", below=True); put(f"pkp{k}", f"cycle_peak_+{k}_vs_other", below=True)
        put("close", "masseter_closure"); put("sil", "masseter_silence", below=True); put("dclose", "submental_closure")
        put("a3m", "masseter_within_1.5s", below=True); put("a3d", "submental_within_1.5s", below=True)
        put("lastpk", "masseter_last_peak")
    ph = sorted([("iv0", N["srs_iv0_p1num"]), ("close", N["srs_close_p1num"])], key=lambda x: x[1])
    holm = {ph[0][0]: min(1.0, 2 * ph[0][1])}; holm[ph[1][0]] = min(1.0, max(holm[ph[0][0]], ph[1][1]))
    N.update(srs_iv0_holm=fp(holm["iv0"]), srs_close_holm=fp(holm["close"]),
             srs_iv0_ok=N["srs_iv0_p1num"] < 0.05, srs_iv0_holm_ok=holm["iv0"] < 0.05,
             srs_close_ok=N["srs_close_p1num"] < 0.05, srs_pkp1_ok=N["srs_pkp1_p1num"] < 0.05,
             srs_n_participants=len(pd.read_csv(TAB / "SRS_participants.csv").query("analysis == 'A1'")))
    sr_prof = N["SR_PROFILE"]; pk = sr_prof[sr_prof.measure == "cycle_peak"].set_index("position")
    rec_pos = [p for p in range(1, 6) if abs(pk.loc[p, "signals_median"] - pk.loc[p, "other_median"]) <= 0.05]
    N["sr_amp_recovery"] = _word(min(rec_pos)) if rec_pos else "five"
    N["sr_pkp1_drop"] = f"{100 * (1 - float(N['sr_pkp1'])):.0f}"
    N["sr_pkm_drop"] = f"{100 * (1 - (float(N['sr_pkm1']) + float(N['sr_pkm2'])) / 2):.0f}"
    # extra duration of the interval containing a swallow, in seconds at the cohort's median chewing frequency
    N["sr_extra_s"] = f"{(float(N['sr_iv0']) - float(N['sr_iv0_ref'])) / float(N['chew_freq'].split()[0]):.1f}"
    cpm_part = N["CSREC"].groupby("participant").cycles_per_mark.median()
    N.update(cs_cyc_per_mark=_iqr(cpm_part, 1), cs_cpm_n=int(cpm_part.notna().sum()))
    return N


_SMALL = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five", 6: "six", 7: "seven", 8: "eight", 9: "nine", 10: "ten",
          11: "eleven", 12: "twelve"}


def _word(n):
    """Small integers spelled out (used where a number opens a clause)."""
    return _SMALL.get(int(n), str(int(n)))


# ============================================================ text
TITLE = "Swallowing reorganises the chewing rhythm: a wearable masseter electromyography study during eating"
RUNNING_TITLE = "Swallowing reorganises chewing"   # 30 characters, no abbreviation
KEYWORDS = ("Mastication; Deglutition; Electromyography; Masseter Muscle; Wearable Electronic Devices; "
            "Feeding Behavior")   # six MeSH headings

CYLAB = {"rise_time_s": "rise time", "duration_s": "burst duration", "peak": "peak amplitude",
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
                f"{CYLAB[k]} (β={r.beta_per_sd:.3f}, {r.ci_lo:.3f} to {r.ci_hi:.3f})")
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
        s += ", and ".join(parts) + f" with position in the recording (β in SD per SD with 95% CI; pFDR at most {fp(sig.p_fdr.max())})"
        if ns:
            s += ", whereas " + ", ".join(ns) + " did not change"
        s += f": small effects, with intraclass correlations of {N['icc_lo']}-{N['icc_hi']}"
    else:
        s += "no cycle feature changed with position in the recording after correction: " + ", ".join(ns)
    return s + " (Figure 3d, Table 3)."


def _pse_both_samples(N):
    """A PSE at a bout end and the probability of a mark, in the cohort and in the confirmation
    session: wording from the four p-values (Fisher and clustered, each sample)."""
    f = lambda k: float(N[k].lstrip("<>"))
    fc, gc, fs_, gs = f("tt_pse_p"), f("tt_pse_gee_p"), f("cst_pse_p"), f("cst_pse_gee_p")
    if fc < 0.05 and fs_ < 0.05:
        base = "a PSE at a bout end raised the probability of a signalled swallow in both samples"
        if gc >= 0.05 and gs >= 0.05:
            return base + ", without surviving clustering by participant in either"
        if gc < 0.05 and gs < 0.05:
            return base + ", also after clustering by participant"
        return base + ", surviving clustering by participant only in the " + ("cohort" if gc < 0.05 else "confirmation session")
    if fc < 0.05 or fs_ < 0.05:
        return ("a PSE at a bout end raised the probability of a signalled swallow significantly only in the "
                + ("cohort" if fc < 0.05 else "confirmation session"))
    return "a PSE at a bout end did not raise the probability of a signalled swallow significantly in either sample"


def abstract_text(N):
    return [
        ("Background", "Swallows occur during chewing, but the chewing rhythm around them has rarely been measured outside "
         "the laboratory."),
        ("Objectives", "To describe the chewing rhythm around signalled swallows with a wearable masseter surface "
         "electromyography (sEMG) channel."),
        ("Methods", f"In this cross-sectional study, {N['n_cohort']} adults wore masseter and submental sEMG electrodes, ate a "
         "rice cake and raised a hand at each swallow. We compared the chewing cycles around each signal with the "
         f"participant's other cycles. A confirmation session of {N['cs_n']} volunteers tested three pre-specified "
         "hypotheses: a longer interval containing the signal (H1, primary), higher masseter activity at the start of "
         "pauses with a signal (H2, primary) and a weaker next cycle (H3, secondary)."),
        ("Results", f"Of the signals, {N['pe_inbout']}% fell during chewing and {N['pe_inwin']}% near the end of a bout. "
         f"During chewing, the interval containing a signal lasted {N['sr_iv0']} times the median interval (other "
         f"intervals {N['sr_iv0_ref']}; longer in {N['sr_iv0_dir']} of {N['sr_iv0_n']} participants; {N['sr_low_iv0']} with a "
         f"more sensitive detector). The next cycle was weaker ({N['sr_pkp1']} against {N['sr_pkp1_ref']} of the "
         "median peak), as after other long intervals. In the confirmation session, "
         f"H1 met the pre-specified criterion ({N['srs_iv0_dir']} of {N['srs_iv0_n']} participants, {P(N['srs_iv0_p1'])}) "
         f"but not the correction for two tests, H2 was not confirmed, and H3 was confirmed ({N['srs_pkp1_dir']} of "
         f"{N['srs_pkp1_n']}, {P(N['srs_pkp1_p1'])}). The chewing cycles per signalled swallow (median "
         f"{N['cyc_per_mark'].split()[0]}) were almost identical in the {_word(N['cs_rep_n'])} participants recorded twice "
         f"in one sitting (intraclass correlation {N['cs_rep_icc']})."),
        ("Conclusion", "Around signalled swallows, a wearable masseter channel records a longer chewing interval. An "
         "instrumental swallow reference must confirm it."),
    ]

def _claims_guard(N):
    """The text states these outcomes in words: stop the build if the tables say otherwise."""
    f = lambda k: float(str(N[k]).lstrip("<>"))
    assert N["srs_iv0_ok"] and not N["srs_iv0_holm_ok"], "H1 wording (criterion met, not after Holm)"
    assert not N["srs_close_ok"], "H2 wording (not confirmed)"
    assert N["srs_pkp1_ok"], "H3 wording (confirmed)"
    assert max(N["sr_iv0_p1num"], N["sr_pkp1_p1num"], N["sr_close_p1num"]) < 0.001
    assert 2.3 <= float(N["sr_iv0"]) <= 2.7, "'about two and a half times'"
    assert 64 <= int(N["pe_inbout"]) <= 69, "'two thirds'"
    assert 0.8 <= float(N["pe_off_med"]) <= 1.4 and 0.8 <= float(N["sr_extra_s"]) <= 1.2, "'about a second'"
    assert N["sub_all_sig"] and not N["cpm_dental_sig"]
    assert f("dent_cpb_p") < 0.05 <= f("dent_cpb_padj")
    assert N["sr_a3m_dir"] > N["sr_a3m_n"] / 2 and N["sr_a3d_dir"] > N["sr_a3d_n"] / 2
    assert N["srs_a3m_dir"] > N["srs_a3m_n"] / 2 and N["srs_a3d_dir"] > N["srs_a3d_n"] / 2
    assert f("cs_boutend_enr_lo") > 1 and N["cs_be_above"] == N["cs_be_part"]
    assert f("tt_pse_p") < 0.05 and f("cst_pse_p") < 0.05 and f("tt_pse_gee_p") >= 0.05 and f("cst_pse_gee_p") >= 0.05
    assert int(N["rg_pse_3_rec"]) < int(N["pc_boutend_3_rec"]) and int(N["cs_pse_3_rec"]) < int(N["cs_boutend_3_rec"])
    assert float(N["cs_rep_icc"]) > max(float(N["cs_rep_cpb_icc"]), float(N["cs_rep_bd_icc"]))
    assert N["cs_minors"] == 0, "'adult volunteers'"
    assert float(N["bs_c1"]) >= 0.75 and float(N["bs_c3"]) < 0.65 and float(N["bs_c3_lo"]) < 0.5, "burst-shape wording"
    assert 0.65 <= float(N["bs_c4b"]) < 0.75 and N["bs_c4b_peak_auc"] < 0.5 < N["bs_c4b_fwhm_auc"], "'smaller and broader'"
    assert float(N["bs_sw_peak"]) < float(N["bs_chew_peak"]) and float(N["bs_sw_mas"]) < float(N["bs_chew_mas"])
    assert float(N["cs_age_med"]) < float(N["age_med"]), "'were younger than the cohort'"
    assert N["li_pnum"] >= 0.05, "'not clearly weaker'"
    assert N["li2_pnum"] < 0.05 and N["li2_weaker"] > N["li2_n"] / 2, "'in a narrower range of lengths it was weaker'"
    assert N["srs_ivp3_dir"] == N["srs_ivp3_n"], "'longer in all participants' (session interval +3)"
    assert float(N["cs_off_med"]) > float(N["pe_off_med"]), "'later than in the cohort'"
    assert float(N["np_norm"]) > float(N["np_23"]) > float(N["np_35"]), "'the longer the interval, the weaker the cycle'"
    assert float(N["sr_low_iv0_ref"]) < float(N["sr_low_iv0"]) < float(N["sr_iv0"]), "'smaller but still present'"
    assert N["sr_low_dir"] >= 0.8 * N["sr_low_n"], "'still present'"


def _both(N, pre):
    a, b, n = N[f"{pre}_a3m_dir"], N[f"{pre}_a3d_dir"], N[f"{pre}_a3m_n"]
    return f"{a} of {n} participants for each channel" if a == b else f"{a} and {b} of {n} participants"


def _ord(word):
    return {"two": "second", "three": "third", "four": "fourth", "five": "fifth"}.get(word, word)


def build_main(doc, N, with_title=True):
    import swallow_rhythm as SRM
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
    _claims_guard(N)
    K = SRM.K
    cl = f"{SRM.CLOSURE[0]:.1f}-{SRM.CLOSURE[1]:.1f}"

    # ---------- 1 Introduction ----------
    h(doc, "1. Introduction", 1)
    para_cited(doc,
        "Chewing and swallowing alternate and overlap when a person eats solid food. In the process model of feeding, portions "
        "of the chewed food move into the oropharynx and accumulate there while chewing "
        f"continues{cite('hiiemae1999,palmer1992')}. Swallows therefore occur within the masticatory sequence. A bite needs "
        f"more than one swallow, and the last one, the terminal swallow, clears the residue{cite('okada2007')}. "
        "Videofluoroscopy and jaw tracking have described how the two behaviours are coordinated. A swallow during feeding "
        "begins in the intercuspal phase of a masticatory cycle, with the jaw closed, and prolongs that "
        f"cycle{cite('palmer1992,matsuo2008')}. These imaging studies took place in the laboratory and included few "
        "participants.")
    para_cited(doc,
        "The number of chewing cycles before a swallow is a classical measure in oral rehabilitation. This number, the "
        "swallowing threshold, depends on the food and on the individual, including age and "
        f"dentition{cite('prinz1995,woda2006,vanderbilt2011')}. The amount of chewing per swallow is linked to eating rate, "
        f"satiation and postprandial metabolism{cite('zhu2013,robinson2014,pereira2016')}. Most studies measured it on single "
        f"test portions chewed until the urge to swallow{cite('fontijn2004')}.")
    para_cited(doc,
        f"Surface electromyography (sEMG) of the jaw elevators records chewing{cite('castroflorio2008')}, also outside the "
        f"laboratory{cite('po2011')}, and wearable sensors divide eating into chewing bouts{cite('sazonov2008,farooq2017')}. We developed a low-cost "
        f"wearable masseter sEMG device{cite('riente2023')} and used it in studies of glucose homeostasis{cite('riente2024')} "
        f"and trigeminal neuralgia{cite('riente2025')}. Sensors on the neck, including submental sEMG, record "
        f"swallowing{cite('vaiman2004,crary2006')}. Automatic swallow detectors{cite('constantinescu2018,schultheiss2014,mercado2025')} "
        "were validated on command swallows, not during chewing, when mastication also activates the same "
        f"muscles{cite('amft2008')}. Few wearable devices record both behaviours{cite('inostroza2025')}.")
    para_cited(doc,
        "If a swallow prolongs the cycle that contains it, a channel on a jaw-closing muscle should record a longer interval "
        "between two chewing cycles at each swallow. This study described the chewing rhythm recorded by a single wearable "
        "masseter channel around the swallows that adults signalled while eating a food sample. The study had four aims: to "
        "locate the signalled swallows in the masticatory sequence, to compare the chewing cycles around a signal with the "
        "other cycles of the same participant, to test these differences in a separate confirmation session with tests "
        "specified in advance, and to count the chewing cycles per signalled swallow. We also recorded a submental channel "
        "and report its contribution.")

    # ---------- 2 Methods ----------
    N["intro_words"] = _WORDS["main"]
    h(doc, "2. Materials and methods", 1)
    h(doc, "2.1 Participants", 2)
    para_cited(doc,
        "Volunteers were enrolled at the Università Cattolica del Sacro Cuore in Rome in October 2025, in a project that also "
        "assessed body composition, handgrip strength and cardiorespiratory fitness (Supporting Information S2). Participation "
        "was open to any volunteer. The study followed the Declaration of Helsinki and was approved by the Ethics Committee of "
        "Università Cattolica del Sacro Cuore (ID 3147). All participants gave written informed consent. In all, "
        f"{N['n_recorded']} individuals were recorded once each. The analysis cohort comprised the {N['n_cohort']} adults with a "
        f"record in the study database (Table 1). We excluded from every participant-level analysis the {N['n_minor']} "
        "participants younger than 18 years, whose mastication changes with growth and dental development, and the "
        f"{N['n_nometa']} recordings without a record (Supporting Information S1). We did not calculate a sample size in advance "
        f"and analysed every eligible recording. For the confirmation session, {N['cs_n']} adult volunteers "
        f"({N['cs_women']} women, {N['cs_men']} men; median age {N['cs_age_med']} years, range "
        f"{N['cs_age_min']}-{N['cs_age_max']}) were recorded in November 2026, {_word(N['cs_two'])} of them twice in "
        f"succession ({N['cs_rec']} recordings).")
    h(doc, "2.2 Recording system and protocol", 2)
    para_cited(doc,
        f"The device{cite('riente2023')} has two single-channel EMG amplifier modules with on-board rectification and low-pass "
        "filtering (Muscle Sensor v3, Advancer Technologies, USA). A microcontroller board (Nano 33 BLE, Arduino, Italy) "
        "samples both channels every 10 ms and stores them with 1-s timestamps. Each channel uses three disposable adhesive "
        f"surface electrodes{cite('riente2023')}, over the left masseter (belly and lower end) or over the submental region "
        "(midline and right lateral end), with the reference on the zygomatic arch (Figure 1a-b). The two modules share the "
        "board ground. Amplitudes are uncalibrated arbitrary units (a.u.) and are attenuated by subcutaneous "
        f"tissue{cite('nordander2003')}, so intensities are relative. Participants sat still and ate a standardised food "
        "sample, a rice cake of about 9.5 g, as during a normal meal. They raised a hand at each swallow, and the operator "
        "pressed a key at each signalled swallow. The software logged these signals with 1-s resolution. Participants often "
        f"omitted the signal, so the signals undercount the swallows. Recordings lasted {N['dur_min']}-{N['dur_max']} s (median "
        f"{N['dur_med']} s; Supporting Information S2). The confirmation session used the same device, food sample and "
        "signalling.")
    h(doc, "2.3 Chewing cycles and masticatory bouts", 2)
    para_cited(doc,
        "Offline, the mean of the first 0.5 s was subtracted from each channel and negative values were clipped. The masseter "
        "envelope was median-filtered (0.51 s) and thresholded at the 25th percentile of its active values. Masticatory bouts "
        f"were above-threshold periods of at least 3 s separated by pauses of at least 3 s{cite('riente2023')}. A bout end is "
        "the start of such a pause (Figure 1c; Supporting Information S4, S12). Chewing cycles were counted as peaks of the 0.11-s "
        "median-filtered masseter envelope inside each bout (prominence at least 20% of the bout's 95th percentile, at least "
        "0.35 s apart). We checked this count against the spectral peak of the envelope, against its two parameters and "
        "against the real-time count of the acquisition software. It replaces the run-based count of our earlier pipeline "
        "(Supporting Information S3). The sequence metrics were bouts per recording, bout duration, cycles per bout, chewing "
        "frequency (the reciprocal of the median inter-cycle interval) and chewing cycles per signalled swallow.")
    h(doc, "2.4 The chewing cycles around the signalled swallows", 2)
    para_cited(doc,
        "The signals served as a temporal reference, as the urge to swallow does in studies of the swallowing "
        f"threshold{cite('prinz1995,fontijn2004')}. They were not a gold standard. Sample indices were converted to time with "
        f"each recording's effective sampling rate ({N['fs_min']}-{N['fs_max']} Hz) and compared with the signals in clock time. "
        "The signal follows the swallow by a variable delay, and signals and samples carry 1-s timestamps, so a signal is "
        "located only to within about one chewing cycle. Each signal was assigned to one of three locations: during a bout, in the window from 1 s before to 8 s after a bout "
        f"end where the terminal swallow is expected{cite('palmer1992,okada2007')}, or elsewhere. Three analyses, defined on "
        "the cohort and exploratory there, described the chewing around the signals (Supporting Information S5). The first analysis used each signal "
        f"inside a bout with at least {_word(K)} chewing cycles of the same bout on either side of the inter-cycle interval "
        f"that contained it. The {_word(2 * K + 1)} intervals centred on that interval were divided by the recording's median "
        f"inter-cycle interval, and the {_word(2 * K + 2)} surrounding cycle peaks by its median cycle peak. Because the signal "
        "follows the swallow by a variable delay, the swallow may lie in the interval containing the signal or in an earlier "
        "one, so we also examined the neighbouring intervals. The reference was the same profile centred on every other eligible interval of the recording, away from the "
        "signals. A second reference drew intervals in proportion to their length, as random times do. The second "
        f"analysis used the pauses inside the bouts, defined as intervals of {SRM.PAUSE_MIN:g}-{SRM.PAUSE_MAX:g} times the "
        "median. The masseter envelope, divided by its 95th percentile inside the bouts, was aligned to the last chewing peak "
        f"and averaged {cl} s after it (closure) and {SRM.SILENCE[0]:.1f}-{SRM.SILENCE[1]:.1f} s after it. We compared "
        f"pauses with a signal (from {SRM.MARK_PRE:g} s before the pause to {SRM.MARK_POST:g} s after it) and pauses without "
        f"one within {SRM.FAR_S:g} s. The third analysis averaged both envelopes within {SRM.ML_CORE:g} s of the signals and "
        "of random times of the eating period. After the session test, two checks were added on the cohort: the peak of the cycle after "
        "every eligible interval as a function of the interval's length, with and without a signal, and the first analysis "
        f"repeated with cycles detected at a prominence of 10% instead of 20%. Each bout end was scored as matched or not to "
        "a signal within 3 s before or after it (one-to-one matching), against 1000 circular shifts of each recording's "
        "signals. We recomputed this concordance within questionnaire "
        "subgroups and compared the sequence metrics by dental status with an age-adjusted rank regression (exploratory; "
        "Supporting Information S6, S8).")
    h(doc, "2.5 Confirmation session and pre-specified tests", 2)
    para_cited(doc,
        "In the confirmation session every parameter was left unchanged. Only the interval logged by the operator was "
        "analysed, because the stored files continued after the log was stopped (Supporting Information S9). Before we "
        "computed the first two analyses of section 2.4 on the session, we wrote down the hypotheses, parameters and decision "
        "rules and committed them, with the code, to the project's version-control repository (commit 1c6582e, 2 December "
        "2026, 18:58 CET; Supporting Information S5). "
        "The primary hypotheses were H1 and H2. H1 states that the interval containing the signal is longer, relative to the "
        "median, than the other intervals. H2 states that, at the start of the pauses inside a bout, the "
        f"masseter envelope {cl} s after the last chewing peak is higher when the pause contains a signal. The secondary "
        "hypothesis, H3, states that the first cycle after the signal is weaker than the other cycles. Each hypothesis was "
        "tested once, one-sided, across participants (Wilcoxon signed-rank test, α=0.05). We also report the Holm adjustment "
        "for the two primary tests. Before the tests were written down, we had already analysed the session with the "
        "parameters of the cohort: the concordance of the bout ends and of the PSEs with the signals, the repeatability of "
        "the sequence metrics and the co-activation of the two channels. We had also inspected its traces and computed the "
        "envelopes around its signals. These analyses are therefore not part of the pre-specified test. The intraclass correlation (one-way "
        "random effects, single measurement) summarised the repeatability of the sequence metrics between the two recordings "
        "of a participant, made in one sitting.")
    h(doc, "2.6 Submental channel", 2)
    para_cited(doc,
        "The submental channel was a secondary measure (Supporting Information S10-S18). The coherence and lag of the two "
        "channels at the chewing frequency measured their co-activation inside the bouts. The laboratory's detector of "
        "phase-end submental events (PSEs) selects candidate peaks of the submental envelope after a bout end with fixed "
        "criteria of duration, amplitude, smoothness and masseter context (Figure 1b). We scored the PSEs against the signals "
        "like the bout ends. At each bout end we tested whether a PSE raised the probability of a signal (Fisher's exact test "
        "and a generalised estimating equation clustered by participant). We also compared the shape of the submental "
        "bursts, defined as peaks of the submental envelope: bursts after a bout end with a signal up to 3 s later, bursts "
        "after a bout end without a signal and chewing bursts, and the largest burst around signals during chewing against "
        "the largest burst around random times of chewing. The features were the amplitude, duration, half-width, rise "
        "and decay times, symmetry, area and number of sub-peaks of the burst and the masseter activity during it. A logistic "
        "model, cross-validated by participant, gave the area under the ROC curve (AUC) of each comparison (exploratory; "
        "Supporting Information S19).")
    h(doc, "2.7 Statistics", 2)
    para_cited(doc,
        "Participants were the units of inference. Each participant contributed the median of their events for the cycle "
        "profile and the mean of their traces for the envelopes, and the two recordings of a participant in the "
        "confirmation session were pooled. Paired comparisons used the Wilcoxon "
        "signed-rank test, two-sided in the cohort and one-sided for the pre-specified tests. Descriptive statistics are "
        "median [interquartile range, IQR], correlations are Spearman ρ, and intervals are 95% confidence intervals (CI) from "
        "participant bootstrap. The analyses of the cohort were exploratory, and their p values are not corrected for "
        f"multiple comparisons. Analyses used Python 3.9 with fixed seeds. The public pipeline ({CODE_URL}) produced all "
        "values and checked them automatically against its tables.")
    # Journal of Oral Rehabilitation, author guidelines: the use of AI tools "must be described transparently and in detail
    # in the Methods section"
    h(doc, "2.8 Use of generative artificial intelligence", 2)
    para_cited(doc, AI_STATEMENT)

    # ---------- 3 Results ----------
    h(doc, "3. Results", 1)
    h(doc, "3.1 Participants and masticatory sequence", 2)
    para_cited(doc,
        f"The cohort comprised {N['n_cohort']} adults ({N['women']} women, {N['men']} men; median age {N['age_med']} years, range "
        f"{N['age_min']}-{N['age_max']}). Of these, {N['n_dent']} wore dentures, {N['n_occl']} reported missing teeth or "
        f"occlusion problems and {N['n_right']} chewed mainly on the right (Table 1). Each recording held {N['bouts']} "
        f"masticatory bouts of {N['bout_dur']} s with {N['cyc_per_bout']} chewing cycles, {N['cyc_n']} cycles in all at "
        f"{N['chew_freq']} Hz. The cycle rate matched the spectral peak of the envelope ({N['welch_med']} Hz, "
        f"ρ={N['cyc_welch_rho']}) and was stable to the detector parameters (ρ≥{N['cycsens_min']}). The run-based count of our "
        f"earlier pipeline merged a median of {N['leg_ratio']} cycles into one (Supporting Information S3). The participants "
        f"signalled {N['pe_marks']} swallows ({N['marks_per_min']} per minute), one every {N['cyc_per_mark']} chewing cycles. "
        "The participants of the confirmation session were younger than the cohort and chewed and signalled at similar "
        "rates (Table 1).")
    _queue_table(N, cohort_table(N), ["Characteristic", "Cohort, median [IQR] or n (%)", "n",
                                      f"Confirmation session (n={N['cs_n']}), median [IQR]"], "Table 1.",
                 "Participants, oral status and masticatory sequence in the cohort and in the confirmation session.",
                 "IQR, interquartile range; n, participants of the cohort with the variable available; -, not available for the "
                 "confirmation session, whose age and gender come from the study register. Oral status and swallowing "
                 "difficulty were self-reported. Confirmation session: one value "
                 "per participant, the median of the participant's recordings within the interval logged by the operator; "
                 "recording duration is median [range] over recordings in both samples. Chewing cycles are masseter-envelope "
                 "peaks. The signals undercount the swallows, so the cycles per signalled swallow overestimate the cycles per "
                 "swallow.")
    h(doc, "3.2 Where the signals fell", 2)
    para_cited(doc,
        f"Two thirds of the signals ({N['pe_inbout']}%) fell during chewing (an example in Figure 2a). Another "
        f"{N['pe_inwin']}% fell in the window from 1 s before to 8 s after the end of a bout, and {N['pe_elsewhere']}% fell "
        f"elsewhere (Figure 2b, Table 2). These windows covered {N['pe_win_time']}% of the recording time. The signals near a "
        f"bout end followed it by {N['pe_off_med']} s (median; IQR {N['pe_off_q1']} to {N['pe_off_q3']} s; {N['pe_le0']}% at or "
        "before it). This delay includes the hand raise and its logging. Of the bout ends, "
        f"{N['pc_boutend_3_prec']}% had a signal within 3 s before or after them, against {N['pc_boutend_3_null']}% expected by "
        f"chance (×{N['pc_boutend_3_enr']}, "
        f"{P(N['pc_boutend_3_p'])}). The result held in every oral-health subgroup, including denture wearers "
        f"(×{N['sub_be_lo']}-{N['sub_be_hi']}, all p≤{N['sub_be_pmax']}; Supporting Information S6, S8).")
    h(doc, "3.3 The chewing cycles around a signal", 2)
    para_cited(doc,
        f"In {N['sr_iv0_n']} participants, {N['sr_iv0_ev']} signals fell inside a bout with at least {_word(K)} cycles of the "
        f"same bout on either side. The interval that contained the signal lasted {N['sr_iv0']} times the recording's median "
        f"interval. The other intervals of the recording lasted {N['sr_iv0_ref']} times the median. The containing interval "
        f"was longer in {N['sr_iv0_dir']} of the {N['sr_iv0_n']} participants ({P(N['sr_iv0_p'])}; Figure 2c, Table 2). A "
        "reference of intervals drawn as random times favours long intervals. Against this reference, the containing interval "
        f"was still longer ({N['sr_iv0']} against {N['sr_iv0t_ref']}; longer in {N['sr_iv0t_dir']} participants). With "
        "cycles detected at a prominence of 10%, which also counts weak peaks, the containing interval lasted "
        f"{N['sr_low_iv0']} times the median, against {N['sr_low_iv0_ref']}, and was longer in {N['sr_low_dir']} of "
        f"{N['sr_low_n']} participants (Supporting Information S5). Part of the lengthening therefore depends on the "
        "detection threshold. Chewing "
        f"slowed before the signal and returned to its rate after it. The interval before the signal lasted {N['sr_ivm1']} "
        f"times the median (longer in {N['sr_ivm1_dir']} participants), and the interval after it lasted {N['sr_ivp1']} times "
        f"the median ({N['sr_ivp1_dir']} participants). The strength of the cycles also changed (Figure 2d). The last two "
        f"cycles before the signal reached {N['sr_pkm2']} and {N['sr_pkm1']} of the median cycle peak, against "
        f"{N['sr_pkm1_ref']} for the other cycles. The first cycle after the signal reached {N['sr_pkp1']}, against "
        f"{N['sr_pkp1_ref']}, and was weaker in {N['sr_pkp1_dir']} of {N['sr_pkp1_n']} participants ({P(N['sr_pkp1_p'])}). "
        f"Strength recovered by the {_ord(N['sr_amp_recovery'])} cycle. A weaker cycle, however, followed any long interval. "
        f"Its peak was {N['np_norm']} of the median after intervals of 0.8-1.2 times the median, {N['np_23']} after intervals "
        f"of 2-3 times and {N['np_35']} after intervals of 3-5 times. Among intervals of 2-5 times the median, the cycle after "
        f"an interval with a signal was not clearly weaker than after one without a signal ({N['li_sig']} against "
        f"{N['li_nosig']}; {N['li_n']} participants, {P(N['li_p'])}), although the intervals with a signal were longer "
        f"({N['li_len_sig']} against {N['li_len_nosig']} times the median). Between 2 and 3.5 times the median, where the "
        f"lengths were closer ({N['li2_len_sig']} against {N['li2_len_nosig']}), the cycle after a signal was weaker "
        f"({N['li2_sig']} against {N['li2_nosig']}; {N['li2_weaker']} of {N['li2_n']} participants, {P(N['li2_p'])}). "
        "At the start of the pauses inside the bouts, the "
        f"masseter envelope {cl} s after the last chewing peak was higher when the pause contained a signal ({N['sr_close']} "
        f"against {N['sr_close_ref']} of the bout's 95th percentile; {N['sr_close_dir']} of the {N['sr_close_n']} participants "
        f"with both kinds of pause, {P(N['sr_close_p'])}; Figure 2e). The submental envelope showed the same difference "
        f"({N['sr_dclose']} against {N['sr_dclose_ref']}). In averages aligned to the signals, neither channel showed a "
        "separate burst. Within "
        f"{SRM.ML_CORE:g} s of a signal, both envelopes were lower than at random times of the meal (masseter {N['sr_a3m']} "
        f"against {N['sr_a3m_ref']}, submental {N['sr_a3d']} against {N['sr_a3d_ref']}; lower in {_both(N, 'sr')}; "
        "Supporting Information S5). Intervals longer than twice the median inside the bouts had a signal within 3 s more "
        f"often than chance ({N['rg_gaps_3_prec']}% against {N['rg_gaps_3_null']}%; Supporting "
        "Information S7).")
    h(doc, "3.4 The confirmation session", 2)
    para_cited(doc,
        f"In the confirmation session ({N['cs_n']} participants, {N['cs_rec']} recordings, {N['cs_marks']} signalled swallows; "
        f"Figure 3, Table 2), {N['cs_inbout']}% of the signals fell during chewing and {N['cs_inwin']}% near a bout end, "
        f"{N['cs_off_med']} s after it (median), later than in the cohort ({N['pe_off_med']} s). "
        f"{_word(N['srs_iv0_n']).capitalize()} participants had signals inside a bout "
        f"with {_word(K)} cycles of the same bout on either side ({N['srs_iv0_ev']} signals). "
        f"{_word(N['srs_close_n']).capitalize()} participants had pauses both with and without a signal ({N['srs_close_ev']} "
        "pauses with a signal). H1 met the pre-specified criterion but did not survive the adjustment for two tests. The "
        f"interval containing the signal lasted {N['srs_iv0']} times the median, against {N['srs_iv0_ref']}, and was longer in "
        f"{N['srs_iv0_dir']} of {N['srs_iv0_n']} participants (one-sided {P(N['srs_iv0_p1'])}; Holm {P(N['srs_iv0_holm'])}; "
        f"Figure 3a). The third interval after the signal was also long ({N['srs_ivp3']} against {N['srs_ivp3_ref']}, longer in "
        f"{N['srs_ivp3_dir']} of {N['srs_ivp3_n']} participants; Table S5a). H2 was not confirmed. The masseter envelope {cl} s after the last chewing peak was {N['srs_close']} at "
        f"the start of pauses with a signal and {N['srs_close_ref']} at the start of pauses without one, higher in "
        f"{N['srs_close_dir']} of {N['srs_close_n']} participants ({P(N['srs_close_p1'])}; Figure 3b). H3 was confirmed. The "
        f"first cycle after the signal reached {N['srs_pkp1']} of the median cycle peak, against {N['srs_pkp1_ref']}, and was "
        f"weaker in {N['srs_pkp1_dir']} of {N['srs_pkp1_n']} participants ({P(N['srs_pkp1_p1'])}; Figure 3c). With the "
        f"parameters of the cohort, {N['cs_boutend_3_prec']}% of the bout ends had a signal within 3 s, against "
        f"{N['cs_boutend_3_null']}% by chance (×{N['cs_boutend_3_enr']}; 95% CI {N['cs_boutend_enr_lo']}-{N['cs_boutend_enr_hi']}), "
        f"and each of the {N['cs_be_part']} participants was above chance (Figure 3d). Within {SRM.ML_CORE:g} s of a signal, both envelopes were again lower than at random times (descriptive; "
        f"lower in {_both(N, 'srs')}).")
    h(doc, "3.5 Chewing cycles per swallow", 2)
    para_cited(doc,
        f"The participants of the cohort performed {N['cyc_per_mark']} chewing cycles per signalled swallow, and those of the "
        f"confirmation session performed {N['cs_cyc_per_mark']} (Figure 4a). In the {_word(N['cs_rep_n'])} participants "
        f"recorded twice, this number differed by a median of {N['cs_rep_mad']}% between the two recordings. Its intraclass "
        f"correlation was {N['cs_rep_icc']} (95% CI {N['cs_rep_lo']}-{N['cs_rep_hi']}), against {N['cs_rep_cpb_icc']} for the "
        f"cycles per bout and {N['cs_rep_bd_icc']} for the bout duration, although the three had similar rank correlations "
        f"(Spearman {N['cs_rep_sp']}, {N['cs_rep_cpb_sp']} and {N['cs_rep_bd_sp']}; Figure 4b; Supporting Information S9). "
        "Many swallows were not signalled, so these counts overestimate the cycles per swallow. The count "
        f"did not differ by dental status or swallowing difficulty (all p>{N['cpm_dental_minp']}; dentures "
        f"{N['cpm_dental_prosthesis_y']} against {N['cpm_dental_prosthesis_n']}). Denture wearers chewed more cycles per bout "
        f"({N['dent_cpb_y']} against {N['dent_cpb_n']}; {P(N['dent_cpb_p'])}), but the difference did not survive adjustment "
        f"for their older age ({P(N['dent_cpb_padj'])}; Supporting Information S8).")
    h(doc, "3.6 The submental channel", 2)
    para_cited(doc,
        "Inside the bouts, the submental envelope followed every chewing cycle and was locked to the masseter at zero lag "
        f"(coherence {N['xt_coh']} at the chewing frequency; lag {N['xt_lag']} ms, within ±50 ms in {N['xt_lag50']}% of "
        f"participants). The confirmation session gave the same result (coherence {N['csx_coh']}, lag {N['csx_lag']} ms; "
        f"Supporting Information S9, S10). Of the PSEs, {N['rg_pse_3_prec']}% had a signal within 3 s, against "
        f"{N['rg_pse_3_null']}% by chance, in the cohort, and {N['cs_pse_3_prec']}% against {N['cs_pse_3_null']}% in the "
        f"confirmation session. The PSEs recovered {N['rg_pse_3_rec']}% and {N['cs_pse_3_rec']}% of the signals, fewer "
        f"than the bout ends on which the detector is gated ({N['pc_boutend_3_rec']}% and {N['cs_boutend_3_rec']}%). A PSE at a "
        f"bout end raised the probability of a signalled swallow in both samples (from {N['tt_pse_p0']}% to {N['tt_pse_p1']}% "
        f"and from {N['cst_pse_p0']}% to {N['cst_pse_p1']}%), but the effect did not survive clustering by participant in "
        "either sample (Supporting Information S6, S9, S12-S18). Submental bursts after a bout end with a signal up to 3 s "
        f"later were smaller than chewing bursts (median peak {N['bs_sw_peak']} against {N['bs_chew_peak']} of the bout's "
        f"95th percentile) and occurred while the masseter was silent ({N['bs_sw_mas']} against {N['bs_chew_mas']}). A model "
        f"separated them from all other bursts (AUC {N['bs_c1']}, 95% CI {N['bs_c1_lo']}-{N['bs_c1_hi']}), but not from bursts "
        f"after a bout end without a signal (AUC {N['bs_c3']}, 95% CI {N['bs_c3_lo']}-{N['bs_c3_hi']}). During chewing, the "
        "largest submental burst around a signal was smaller and broader than the largest burst around random times of "
        f"chewing (AUC {N['bs_c4b']}, 95% CI {N['bs_c4b_lo']}-{N['bs_c4b_hi']}; Supporting Information S19).")
    _queue_table(N, swallow_table(N), ["Measure", f"Cohort (n={N['n_cohort']})", f"Confirmation session (n={N['cs_n']})"],
                 "Table 2.", "Signalled swallows in the chewing sequence: cohort and confirmation session.", _table2_footnote_i(N),
                 group_rows=True)

    # ---------- 4 Discussion ----------
    _before_discussion = _WORDS["main"]
    h(doc, "4. Discussion", 1)
    para_cited(doc,
        "In averages aligned to the signals, the masseter channel showed no separate event at the swallow. Instead, the "
        "chewing rhythm changed around it. When a participant signalled a swallow during chewing, the interval containing the "
        f"signal lasted about two and a half times a typical interval, or {N['sr_low_iv0_1']} times with a more sensitive "
        "cycle detector. The neighbouring intervals were slightly longer, and the last cycles before the signal were weaker. The "
        "cycle after the long interval was weaker, but a weaker cycle followed any long interval, with or without a signal. "
        f"Signals fell near bout ends {_times(N['pc_boutend_3_enr'])} as often as chance, mostly about a second after the last "
        "cycle. In the confirmation session, with tests specified in advance, the weaker next cycle was confirmed, the longer "
        "interval met the pre-specified criterion but did not survive the adjustment for two tests, and the higher masseter "
        "activity at the start of the pause was not confirmed. In every participant of the session, signals fell near bout "
        "ends more often than chance.")
    para_cited(doc,
        "These findings agree with the physiology of feeding. Distinct brainstem networks generate mastication and "
        "swallowing. A masticatory central pattern generator produces the chewing rhythm, and oral sensory feedback adjusts "
        f"its output in every cycle{cite('lund1991')}. A swallowing network, triggered by sensory input from the "
        f"bolus{cite('steele2010')}, produces a stereotyped sequence coordinated with mastication and "
        f"breathing{cite('matsuo2008,jean2001')}. In the process model, chewed food moves into the oropharynx during chewing and "
        f"can accumulate there for several seconds before the swallow starts{cite('hiiemae1999,saitoh2007')}. The swallow "
        "begins in the intercuspal phase of a masticatory cycle, with the jaw closed, and prolongs that "
        f"cycle{cite('palmer1992,matsuo2008')}. In our data, the interval containing the signal exceeded a typical interval by "
        f"about {N['sr_extra_s']} s, or {N['sr_low_extra_s']} s with the more sensitive detector. This duration is of the order of "
        f"the pharyngeal swallow{cite('dodds1990')}. The higher masseter activity at the start of the pauses with a signal is "
        "consistent with a jaw held in occlusion at the start "
        "of the swallow. The confirmation session did not reproduce this finding, so it remains provisional. The slower and "
        "weaker cycles before the signal are consistent with the gathering of the bolus before "
        f"swallowing{cite('hiiemae1999,mishellany2006')}.")
    para_cited(doc,
        "The cycle after a long interval was weaker whether or not the interval contained a signal, and the longer the "
        "interval, the weaker the cycle. The weaker restart is therefore largely a property of pauses in chewing. In a "
        "narrower range of lengths it was weaker with a signal than without one, so the swallow may add to it, but this "
        "comparison was exploratory. Some long intervals without a signal may also contain unsignalled swallows. Two "
        "mechanisms, not mutually exclusive, could explain it. The first is peripheral. Periodontal and muscle-spindle feedback "
        f"from the food between the teeth reinforces the activity of the jaw closers in each cycle{cite('lund1991')}, and "
        f"chewing adapts to the properties of the food{cite('woda2006')}. After a pause, the first closing stroke may meet less "
        "food, or food that the tongue has moved, and recruit less masseter activity. The second is central. The masticatory "
        "pattern generator may restart with a submaximal cycle after any interruption. Recordings with jaw tracking and an "
        "instrumental swallow reference could separate the two.")
    para_cited(doc,
        f"The signals near the end of a bout are consistent with the terminal swallow that clears the mouth{cite('okada2007')}. Participants "
        "signalled them about a second after the last cycle, and this delay includes the hand raise. On the masseter channel, "
        "the end of a bout probably marks the moment when the bolus is ready to swallow. The number of chewing cycles before "
        "this moment is the swallowing threshold of prosthodontic research. Healthy subjects adapt it to food hardness and to "
        "individual factors such as age and dentition, and they swallow the bolus when its particle size and cohesion reach a "
        f"threshold{cite('prinz1995,peyron2004,mishellany2006,woda2006')}. The swallowing threshold has characterised "
        "masticatory function in dentate subjects and in denture wearers, whose masticatory performance is "
        f"lower{cite('fontijn2000,fontijn2004,vanderbilt2011')}. The chewing cycles per signalled swallow in this study may "
        "relate to the swallowing threshold. The cycles were counted automatically over a whole food sample, not for a single "
        "test portion, while the swallows were signalled by hand. The count was almost identical between the two recordings "
        f"of the participants recorded twice, in agreement with the reproducibility of individual chewing "
        f"behaviour{cite('lassauzay2000')}. The counts are upper bounds, because many "
        "swallows were not signalled. They did not differ by self-reported dental status. This study used a single brittle "
        "food and self-reported status and was not powered for subgroups, so this null result does not show that dentition "
        "has no effect. The amount of chewing per swallow is linked to eating rate, satiation and postprandial "
        f"metabolism{cite('zhu2013,robinson2014,pereira2016,riente2024')}, so a measure taken while eating may also serve "
        "nutrition research.")
    para_cited(doc,
        f"Automatic monitoring of swallowing has used sensors on the neck, such as microphones and accelerometers{cite('dudik2015')}, "
        f"bioimpedance combined with EMG{cite('schultheiss2014')} and submental EMG{cite('constantinescu2018,mercado2025')}. "
        "These sensors reach high sensitivities on command swallows but perform worse during eating, when mastication also "
        f"activates the same muscles{cite('amft2008')}. EMG of the jaw elevators{cite('castroflorio2008,po2011')} and wearable "
        f"strain or piezoelectric sensors{cite('sazonov2008,farooq2017')} track chewing and divide it into bouts, and few "
        f"devices record both behaviours{cite('inostroza2025')}. Our results show that a sensor placed for chewing also records "
        "information on swallowing, namely the position of signalled swallows in the sequence, the lengthening of the chewing "
        "interval and the number of cycles per signalled swallow. This information is coarse. It locates a swallow within seconds and does not count "
        "swallows. A multimodal monitor could use it to restrict the search for swallows to these moments.")
    para_cited(doc,
        "The submental channel did not detect the swallow. Surface EMG under the chin records the suprahyoid muscles, and "
        f"their activity on command swallows is well described{cite('palmerpm1999,vaiman2004,crary2006,stepp2012')}. The same "
        f"muscles open the jaw and position the tongue and hyoid in every masticatory cycle{cite('matsuo2008')}. During "
        "chewing, the submental envelope was locked to the masseter at zero lag. Co-contraction or crosstalk from the "
        f"masseter{cite('winter1994')} can produce this pattern. Our set-up cannot separate the two, because its modules "
        "share a ground and deliver only a rectified envelope. Around the signals both envelopes decreased, and the "
        "laboratory's detector of submental events after a bout end added little to the bout end itself. The shape of the "
        "submental burst did not identify the swallow either. Bursts after a bout end differed from chewing bursts mainly "
        "because the masseter was silent, and bursts with a signal had the same shape as those without one. "
        "Some of the latter may be unsignalled swallows, and only an instrumental reference can tell. During chewing, the burst "
        "before a signal was smaller and broader, in line with the slower and weaker cycles around the signal. A recording of the "
        "raw signal, with a symmetric submental electrode pair, is needed to test whether this channel carries "
        "swallow-specific information during eating.")
    para_cited(doc,
        "This study has limitations. The reference was a swallow signalled by the participant and logged with 1-s resolution "
        "by a single operator. This reference is incomplete, so many swallows were missed and the counts per swallow are "
        "upper bounds. It is also delayed, and signals and samples carry 1-s timestamps, so a signal is located only to "
        "within about one chewing cycle. The hand raise itself might pause or weaken chewing, and because the hand rises "
        "before the operator logs it, the gesture could contribute to all the changes around the signal. The size of the "
        "lengthening depended on the detection threshold of the cycles: with a more sensitive detector, which also counts "
        "weak peaks, it was smaller but still present. Only a protocol with an instrumental "
        "reference and without signalling can separate these effects, for example videofluoroscopy, fibreoptic endoscopy or "
        f"validated cervical sensing{cite('dudik2015')}. The confirmation session was small, and only "
        f"{_word(N['srs_iv0_n'])} of its participants contributed to the cycle-level tests. Participants ate a single dry "
        f"food, whereas chewing and swallowing vary with food consistency{cite('hiiemae1996')}. We recorded only the left "
        "masseter. Amplitudes were uncalibrated, so we expressed every amplitude relative to the participant's own cycles. The "
        "peak-based count of chewing cycles corrected the run-based count of our earlier studies. Chewing time and work rate "
        f"in those studies integrate the envelope and are not affected{cite('riente2024,riente2025')}. The strengths of this "
        f"study are a cohort of {N['n_cohort']} adults recorded with a standardised protocol, comparisons within each "
        "participant, tests specified in advance for the confirmation session, and public code that regenerates every number "
        "in the text.")
    para_cited(doc,
        "Future studies should time swallows instrumentally during chewing, with foods of different textures and in people "
        "with impaired mastication or swallowing. In these people, piecemeal deglutition and residue change the relation "
        f"between chewing and swallowing{cite('ertekin1996,baijens2016')}. If these studies confirm the pattern, a single "
        "wearable sensor could follow the coordination of chewing and swallowing during meals.")
    N["discussion_words"] = _WORDS["main"] - _before_discussion
    h(doc, "5. Conclusion", 1)
    para_cited(doc,
        "Around signalled swallows, a single wearable masseter channel recorded a longer interval between two chewing cycles, "
        "and signals clustered at the ends of chewing bouts. The cycle after a long interval was weaker whether or not a "
        "swallow was signalled. The number of chewing cycles per signalled swallow was almost identical in participants "
        "recorded twice. An instrumental swallow reference is needed to confirm the timing of these events.")
    return doc


def _table2_footnote(N):
    AB = N["abl"]; a3 = AB[AB.tol_s == 3.0]
    dagger = ("" if (a3.p_value < 0.05).all() else " (p<0.05 for all rows except †, p>=0.05)")
    return ("PSE, phase-end submental event. Precision proxy, percentage of events with a mark within 3 s; chance, mean of 1000 "
            f"circular-shift draws of the marks, the same draws for every row{dagger}; enrichment, observed/chance; marks recovered, "
            "percentage of marks with an event within 3 s. The 50% amplitude rule yields more events than the 25% rule because its "
            f"runs are shorter and fewer gaps are merged. Within 10 s the bout-end marker reached {N['abl10_boutend_prec']}% against "
            f"{N['abl10_boutend_null']}% (×{N['abl10_boutend_enr']}; marks recovered {N['abl10_boutend_rec']}%) and the PSE detector "
            f"{N['abl10_pse_prec']}% against {N['abl10_pse_null']}% (×{N['abl10_pse_enr']}; {N['abl10_pse_rec']}%). The marks are "
            "participant-signalled, operator-logged swallows, so these are concordance figures, not accuracy.")


_PAUSE_ROWS = [("boutend", "Bout ends (long pauses)"), ("gaps", "Rhythm gaps (short pauses)"),
               ("boutend_gaps", "Bout ends + rhythm gaps (all pauses)"), ("pse", "PSE detector (masseter + submental)")]


def _table2_footnote_jor(N):
    rc3 = N["RC"][N["RC"].tol_s == 3.0]; cs3 = N["CSC"][(N["CSC"].tol_s == 3.0) & N["CSC"].detector.isin([k for k, _ in _PAUSE_ROWS])]
    allsig = bool((rc3.p_value < 0.05).all() and (cs3.p_value < 0.05).all())
    dagger = "" if allsig else " (p<0.05 for all rows except †, p>=0.05)"
    return ("PSE, phase-end submental event. Precision proxy, percentage of events with a mark within 3 s, a lower bound because "
            "many swallows were not signalled; chance, mean of 1000 circular shifts of each recording's marks (inside the interval "
            f"logged by the operator in the confirmation session), the same shifts for every row of a sample{dagger}; enrichment, "
            "observed/chance; marks recovered, percentage of marks with an event within 3 s. The rhythm-gap rule was defined on the "
            "cohort after the bout-end analysis, so its cohort rows are exploratory; the confirmation session applied every rule "
            f"unchanged. Within 10 s the bout ends reached {N['rg_boutend_10_prec']}% against {N['rg_boutend_10_null']}% in the cohort "
            f"(×{N['rg_boutend_10_enr']}) and {N['cs_boutend_10_prec']}% against {N['cs_boutend_10_null']}% in the confirmation session "
            f"(×{N['cs_boutend_10_enr']}); the other tolerances are in Supporting Information S15 and S17, the stages of the PSE "
            "detector and the submental rules without the window in S8. The marks are participant-signalled, operator-logged "
            "swallows, so these are concordance figures, not accuracy.")


def pause_table(N):
    """Table 2: bout ends, rhythm gaps, their union and the PSE detector within 3 s, in the cohort
    (RG_concordance) and in the confirmation session (CS_concordance)."""
    rc3 = N["RC"][N["RC"].tol_s == 3.0].set_index("detector")
    cs3 = N["CSC"][N["CSC"].tol_s == 3.0].set_index("detector")

    def row(lab, r):
        enr = f"{r.enrichment:.2f}" + ("" if r.p_value < 0.05 else "†")
        return (lab, f"{int(r.n_events)}", f"{r.events_per_min:.1f}", f"{100 * r.precision:.0f}",
                f"{100 * r.null_precision_mean:.0f}", enr, f"{100 * r.recall:.0f}")
    rows = [(f"Cohort ({N['n_cohort']} participants, {N['n_marks']} marks)", "", "", "", "", "", "")]
    rows += [row(lab, rc3.loc[k]) for k, lab in _PAUSE_ROWS]
    rows += [(f"Confirmation session ({N['cs_n']} participants, {N['cs_marks']} marks)", "", "", "", "", "", "")]
    rows += [row(lab, cs3.loc[k]) for k, lab in _PAUSE_ROWS]
    return pd.DataFrame(rows, columns=["Event set", "Events", "Events/min", "Precision %", "Chance %", "Enrichment", "Recall %"])


def sequence_table(N):
    """Table 3: sequence metrics in the cohort and in the confirmation session (one value per participant)
    and their repeatability between the two recordings of the same participant (CS_repeat)."""
    seqc, rec, CSR = N["SEQC"], N["CSREC"], N["CSR"]
    part = rec.groupby("participant")[["chew_freq_hz", "cycles_per_bout", "bout_dur_s", "marks_per_min", "cycles_per_mark"]].median()
    spec = [("chew_freq_hz", "Chewing frequency, Hz", 2), ("cycles_per_bout", "Chewing cycles per bout, n", 0),
            ("bout_dur_s", "Bout duration, s", 0), ("marks_per_min", "Signalled swallows per minute, n", 1),
            ("cycles_per_mark", "Chewing cycles per signalled swallow, n", 1)]
    rows = []
    for m, lab, nd in spec:
        r = CSR.loc[m]
        rows.append((lab, _iqr(seqc[m], nd), _iqr(part[m], nd), f"{r.icc1:.2f} ({r.icc_lo:.2f} to {r.icc_hi:.2f})",
                     f"{r.median_abs_diff_pct:.0f}"))
    return pd.DataFrame(rows, columns=["Metric", "Cohort", "Session", "ICC", "MAD"])


def coactivation_table(N):
    """Table 3 of the JOR text: in-bout co-activation (the coupling rows moved to S14)."""
    XT = N["XT"]
    rows = [("Cross-spectral phase at the chewing peak, degrees", f"{XT.phase_deg_median:.0f}", f"{XT.phase_deg_q1:.0f} to {XT.phase_deg_q3:.0f}", f"|phase|<30° in {_pct(XT.frac_abs_phase_lt30)}%"),
            ("Coherence at the chewing peak", f"{XT.coherence_median:.2f}", f"{XT.coherence_q1:.2f}-{XT.coherence_q3:.2f}", "-"),
            ("Lag of the peak cross-correlation inside bouts, ms", f"{XT.lag_ms_median:.0f}", f"{XT.lag_ms_q1:.0f} to {XT.lag_ms_q3:.0f}", f"|lag|<=50 ms in {_pct(XT.frac_abs_lag_le50)}%"),
            ("Amplitude ratio submental / masseter inside bouts", f"{XT.amp_ratio_median:.2f}", f"{XT.amp_ratio_q1:.2f}-{XT.amp_ratio_q3:.2f}", "-"),
            ("Cycle-wise amplitude coupling, within-participant Spearman ρ", f"{XT.r_cycle_median:.2f}", f"{XT.r_cycle_q1:.2f}-{XT.r_cycle_q3:.2f}", f"ρ>0.8 in {_pct(XT.frac_r_gt08)}%"),
            ("Chewing-band coherence, whole recording (surrogate mean)", f"{N['coh_med']} ({N['coh_sur']})", f"{N['coh_q1']}-{N['coh_q3']}", f"above surrogates in {N['coh_above']}%"),
            ("Granger precedence significant in both directions vs surrogates", f"{N['gc_both_sur']}% of participants", "-", f"net direction: Wilcoxon {N['net_p']}")]
    return pd.DataFrame(rows, columns=["Measure", "Estimate", "IQR", "Note"])


# ============================================================ tables
def swallow_table(N):
    """Table 2: the swallow in the chewing sequence, cohort and confirmation session (swallow_rhythm.py, phase_end.py,
    confirmation.py)."""
    def cmp(pre, key, p="two", extra=""):
        s = f"{N[f'{pre}_{key}']} vs {N[f'{pre}_{key}_ref']} ({N[f'{pre}_{key}_dir']}/{N[f'{pre}_{key}_n']}"
        if p == "two":
            s += "; " + P(N[f"{pre}_{key}_p"])
        elif p == "one":
            s += "; " + P(N[f"{pre}_{key}_p1"])
        return s + extra + ")"
    rows = [("Where the signals fell", "", ""),
            ("Signalled swallows, n (participants)", f"{N['pe_marks']} ({N['n_cohort']})", f"{N['cs_marks']} ({N['cs_n']})"),
            ("During chewing, %", f"{N['pe_inbout']}", f"{N['cs_inbout']}"),
            ("From 1 s before to 8 s after a bout end, %", f"{N['pe_inwin']}", f"{N['cs_inwin']}"),
            ("Delay from the bout end, s, median [IQR]", f"{N['pe_off_med']} [{N['pe_off_q1']} to {N['pe_off_q3']}]",
             f"{N['cs_off_med']} [{N['cs_off_q1']} to {N['cs_off_q3']}]"),
            ("Signals during chewing: around the signal vs the other cycles of the recording", "", ""),
            ("Interval containing the signal, × median interval", cmp("sr", "iv0"),
             cmp("srs", "iv0", "one", f"; Holm {N['srs_iv0_holm']}; H1")),
            ("Interval before it, × median interval", cmp("sr", "ivm1"), cmp("srs", "ivm1", None)),
            ("Interval after it, × median interval", cmp("sr", "ivp1"), cmp("srs", "ivp1", None)),
            ("Last cycle before the signal, × median cycle peak", cmp("sr", "pkm1"), cmp("srs", "pkm1", None)),
            ("First cycle after the signal, × median cycle peak", cmp("sr", "pkp1"), cmp("srs", "pkp1", "one", "; H3")),
            ("Masseter 0.1-0.3 s after the last chewing peak: pause with vs without a signal", cmp("sr", "close"),
             cmp("srs", "close", "one", f"; Holm {N['srs_close_holm']}; H2")),
            ("Signals near the end of a bout", "", ""),
            ("Bout ends with a signal within 3 s, % (chance %; enrichment)",
             f"{N['pc_boutend_3_prec']} ({N['pc_boutend_3_null']}; ×{N['pc_boutend_3_enr']})",
             f"{N['cs_boutend_3_prec']} ({N['cs_boutend_3_null']}; ×{N['cs_boutend_3_enr']}); above chance in "
             f"{N['cs_be_above']}/{N['cs_be_part']} participants"),
            ("Amount of chewing", "", ""),
            ("Chewing cycles per signalled swallow, median [IQR]", N["cyc_per_mark"],
             f"{N['cs_cyc_per_mark']}; ICC {N['cs_rep_icc']} ({N['cs_rep_lo']}-{N['cs_rep_hi']}) between two recordings, "
             f"n={N['cs_rep_n']}")]
    return pd.DataFrame(rows, columns=["Measure", "Cohort", "Session"])


def _table2_footnote_i(N):
    return ("Signals: swallows signalled by the participant and logged by the operator. The percentages and the delay "
            "pool all signals or bout ends of a sample. The other values are medians over participants of each "
            "participant's median (intervals and cycles) or mean (envelopes). Intervals are divided by the median "
            "inter-cycle interval of the recording and cycle peaks by its median cycle peak; the reference is the other "
            "eligible intervals or cycles of the recording, and for the masseter at the start of the pause, the pauses of "
            "2-5 times the median interval without a signal within 4 s (envelope divided by its 95th percentile "
            "inside the bouts). In parentheses: participants in the direction of the effect / participants analysed, and the "
            "Wilcoxon signed-rank p, two-sided in the cohort and one-sided for the pre-specified tests of the confirmation "
            "session (H1 and H2 primary, with the Holm adjustment for the pair; H3 secondary); the other session rows are "
            "descriptive. Bout ends: percentage with a signal within 3 s before or after them, with the chance level (mean of "
            "1000 circular shifts of each recording's signals) and the enrichment (observed/chance). IQR, interquartile "
            "range; ICC, intraclass correlation between two recordings of the same participant (one-way random effects, "
            "single measurement). The signals undercount the swallows.")


def cohort_table(N):
    """Table 1: the cohort (n column: participants contributing to each row, STROBE item 14b) and the confirmation
    session (one value per participant, the median of the participant's recordings within the logged interval)."""
    demo, PSUB, rec = N["demo"], N["PSUB"], N["CSREC"]
    sp = rec.groupby("participant")[["n_bouts", "bout_dur_s", "cyc_n", "cycles_per_bout", "chew_freq_hz", "n_marks",
                                     "marks_per_min", "cycles_per_mark"]].median()
    lg = rec.logged_s

    def nn(x):
        return str(int(pd.to_numeric(x, errors="coerce").notna().sum()))
    na = "-"
    dys = _dysphagia_row(demo)
    rows = [("Participants, n", str(len(demo)), str(len(demo)), str(N["cs_n"])),
            ("Recordings, n", str(len(demo)), str(len(demo)), f"{N['cs_rec']} ({N['cs_two']} participants recorded twice)"),
            ("Gender (self-reported), women / men", f"{N['women']} / {N['men']}", str(N["women"] + N["men"]),
             f"{N['cs_women']} / {N['cs_men']}"),
            ("Age, years", _iqr(demo.age, 0), nn(demo.age), N["cs_age_iqr"]),
            ("Body mass index, kg/m2", N["bmi"], nn(demo.bmi), na),
            ("Body fat, %", N["fat"], nn(demo.fat_pct), na),
            ("Dentures, n (%)", f"{N['n_dent']} ({100 * N['n_dent'] / max(1, N['n_dent_ans']):.0f}%)", str(N["n_dent_ans"]), na),
            ("Missing teeth or occlusion problem, n (%)", f"{N['n_occl']} ({100 * N['n_occl'] / max(1, N['n_occl_ans']):.0f}%)",
             str(N["n_occl_ans"]), na),
            ("Preferred chewing side, right / left / both, n", f"{N['n_right']} / {N['n_left']} / {N['n_both']}", str(N["n_side"]), na),
            (dys[0], dys[1], dys[2], na),
            ("Recording duration, s, median [range]", f"{N['dur_med']} [{N['dur_min']}-{N['dur_max']}]", str(len(demo)),
             f"{lg.median():.0f} [{lg.min():.0f}-{lg.max():.0f}]"),
            ("Masticatory bouts per recording, n", N["bouts"], nn(demo.bout_n), _iqr(sp.n_bouts, 0)),
            ("Bout duration, s", N["bout_dur"], nn(demo.bout_dur_s), _iqr(sp.bout_dur_s, 0)),
            ("Chewing cycles per recording, n", N["cyc_n"], nn(demo.chew_n), _iqr(sp.cyc_n, 0)),
            ("Chewing cycles per bout, n", N["cyc_per_bout"], nn(demo.cycles_per_bout), _iqr(sp.cycles_per_bout, 0)),
            ("Chewing frequency, Hz", N["chew_freq"], nn(demo.chew_freq_hz), _iqr(sp.chew_freq_hz, 2)),
            ("Signalled swallows per recording, n", _iqr(PSUB.n_marks, 0), nn(PSUB.n_marks), _iqr(sp.n_marks, 0)),
            ("Signalled swallows per minute, n", N["marks_min_iqr"], nn(N["SEQC"].marks_per_min), _iqr(sp.marks_per_min, 1)),
            ("Chewing cycles per signalled swallow, n", N["cyc_per_mark"], nn(N["SEQC"].cycles_per_mark), N["cs_cyc_per_mark"])]
    return pd.DataFrame(rows, columns=["Characteristic", "Value", "n", "Session"])


def _dysphagia_row(demo):
    from stats import _yes
    s = demo.dysphagia.dropna(); k = int(_yes(s).sum())
    return ("Self-reported swallowing difficulty, n (%)", f"{k} ({100 * k / max(1, len(s)):.0f}%)", str(len(s)))


def detector_table(N):
    from ablation import ORDER
    a3 = N["abl"][N["abl"].tol_s == 3.0].set_index("detector")
    lab = dict(ORDER); lab["boutend"] = "Bout end, masseter channel only (no submental information)"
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
           ("chew_n", "post_phase_swallow_latency_s"): "Number of cycles vs latency from bout end to PSE (ρ)"}
    for _, r in A.iterrows():
        rows.append((lab.get((r.x, r.y), f"{r.x} vs {r.y}") + f", n={int(r.n)}", f"{r.r:.2f}", f"{r.lo:.2f} to {r.hi:.2f}", fp(r.p_fdr)))
    for key, label in (("bmi", "Partial ρ, adjusted for BMI"), ("fat_pct", "Partial ρ, adjusted for body fat %"),
                       ("bmi+age+sex", "Partial ρ, adjusted for BMI, age and gender"), ("fat_pct+age+sex", "Partial ρ, adjusted for body fat %, age and gender")):
        r = AP.loc[key]
        rows.append((f"{label}, n={int(r.n)}", f"{r.r:.2f}", "-", fp(r.p) + " (raw)"))
    for k in ["rise_time_s", "duration_s", "peak", "area", "inst_rate_hz"]:
        if k in CY.index:
            r = CY.loc[k]
            rows.append((f"Cycle {CYLAB[k]} vs position in the recording (β/SD; ICC {r.icc:.2f})", f"{r.beta_per_sd:.3f}", f"{r.ci_lo:.3f} to {r.ci_hi:.3f}", fp(r.p_fdr)))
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


def _queue_table(N, df, headers, label, title, footnote, group_rows=False):
    N.setdefault("_tables", []).append((df, headers, label, title, footnote, group_rows))


def _tables_section(doc, N):
    h(doc, "Tables", 1)
    for df, headers, label, title, footnote, group_rows in N.get("_tables", []):
        p = doc.add_paragraph(); r = p.add_run(label + " "); r.bold = True; r.font.size = Pt(10)
        p.add_run(_nd(title)).font.size = Pt(10)
        t = add_table(doc, df, headers, bold_first=not group_rows)
        if group_rows:      # rows with only a first cell are group headings: bold italic; the others plain
            for row in t.rows[1:]:
                if all(not c.text.strip() for c in row.cells[1:]):
                    for par in row.cells[0].paragraphs:
                        for run in par.runs:
                            run.bold = True; run.italic = True
        para(doc, footnote, italic=True, size=8.5)


# ============================================================ figure legends
def _legends(doc, N):
    h(doc, "Figure legends", 1)
    caption(doc, "Figure 1.", "Recording set-up, processing pipeline and extracted variables. (a) Electrode placement (schematic): "
            "masseter channel on the left cheek and submental channel under the chin, each with a reference electrode on the "
            "zygomatic arch. (b) Signal chain from the electrodes to the stored envelopes, and the offline stages: masticatory "
            "bouts and chewing cycles on the masseter channel, phase-end submental events (PSEs) on the submental channel. "
            "(c) The variables extracted from the masseter envelope, drawn on a synthetic envelope (not real data): chewing "
            "cycles (dots, envelope peaks) and the inter-cycle interval, whose median gives the chewing frequency; masticatory "
            "bouts (green bars) with their duration and number of cycles; bout ends (green lines), the start of the pauses of "
            "at least 3 s that close a bout; the swallows signalled by the participant (black ticks); for a signal during "
            "chewing, the interval that contains it (teal bar) and the first cycle after it; for a signal after a bout, its "
            "delay from the bout end. The box lists the variables, the key ones in bold. A real recording with "
            "every detected event, including the submental channel, is shown in Supporting Information Figure S12.")
    caption(doc, "Figure 2.", "The chewing cycles around the signalled swallows in the cohort. (a) A signal during "
            "chewing in one participant, chosen automatically as a clear example (containing interval 2.2-3.2 times the "
            "median, weaker first cycle): masseter (blue) and submental (orange) envelopes scaled to the masseter's 99th "
            "percentile in the window, chewing cycles (dots) and the logged signal (black tick at 0 s); the interval "
            "containing the signal is shaded. (b) Signals that did not fall during chewing, relative to the "
            "nearest bout end (0.5-s bins); the shaded band is the window from 1 s before to 8 s after a bout end, and the "
            "inset gives the share of all signals in each location. (c) Inter-cycle intervals, divided by the "
            "median interval of the recording, from the fourth before to the fourth after the interval containing the "
            f"signal (position 0), around the signals (teal) and around the other eligible intervals of the recording "
            f"(grey); medians over {N['sr_iv0_n']} participants with 95% participant-bootstrap intervals. (d) Peaks of the "
            "five cycles before (negative positions) and after (positive) the signal, divided by the median cycle peak of "
            "the recording. (e) Masseter envelope, divided by its 95th percentile inside the bouts, from the last chewing "
            "peak into the pauses inside a bout (intervals of 2-5 times the median), with (teal) and without (grey) a "
            f"signal, in the {N['sr_close_n']} participants with both kinds of pause; the closure (0.1-0.3 s) and "
            "silence (0.5-1.0 s) windows are shaded.")
    caption(doc, "Figure 3.", "The pre-specified tests in the confirmation session. (a) H1: the interval containing the "
            "signal against the other intervals of the recording, divided by the median interval of the recording; one line "
            "per participant with eligible signals (teal, in the predicted direction; grey, not). (b) H2: the masseter "
            "envelope 0.1-0.3 s after the last chewing peak at the start of pauses with and without a signal. "
            "(c) H3: the first cycle after the signal against the other cycles, divided by the median cycle peak. One-sided "
            "Wilcoxon signed-rank p values, with the Holm adjustment for the two primary tests (H1, H2). (d) Bout ends "
            "with a signal within 3 s in each participant (bars; number of bout ends in white) against that "
            "participant's chance level (black marks, mean of 1000 circular shifts of the signals).")
    caption(doc, "Figure 4.", "Chewing cycles per signalled swallow. (a) Distribution in the cohort and in the confirmation "
            "session (one value per participant; logarithmic axis; boxes, median and interquartile range; whiskers, the "
            "most extreme values within 1.5 times the interquartile range). (b) The same "
            f"quantity in the first and second recording of the {_word(N['cs_rep_n'])} participants recorded twice (filled "
            "teal), with the chewing cycles per bout for comparison (open grey); the line is identity.")


# ============================================================ supporting information
def _supp_swallow_rhythm(doc, N):
    """New SI section S5 (revision i): analyses A1-A3 and the pre-specified session test."""
    import swallow_rhythm as SRM
    K = SRM.K
    h(doc, "S5. The chewing cycles around the signalled swallows and the pre-specified session test", 2)
    para(doc, "Data. The signals are the swallows signalled by the participants and logged by the operator (called marks in "
              "S6-S18). Chewing cycles are the envelope peaks of S3, with their times converted to the clock of the signals "
              "(multiplied by 100 and divided by the effective sampling rate); in the confirmation session only the interval "
              "logged by the operator is used. All quantities are ratios within a recording, so the uncalibrated amplitude and "
              "the nominal clock of the cycle table cancel. Each participant contributes the median over their events for A1 and "
              "the mean of their traces for A2 and A3, and the two recordings of a participant in the confirmation session are pooled; comparisons across participants use the "
              "Wilcoxon signed-rank test. The analyses were defined on the cohort (code: analysis/src/swallow_rhythm.py in "
              "the public repository).", size=10)
    para(doc, f"A1, cycle-by-cycle profile. A signal is eligible when the inter-cycle interval that contains it has {_word(K)} "
              f"cycles of the same bout before and after it ({_word(2 * K + 2)} peaks in one bout). The {_word(2 * K + 1)} "
              "intervals from the fourth before to the fourth after the containing interval (position 0) are divided by the "
              f"recording's median within-bout interval, and the {_word(2 * K + 2)} surrounding peaks, five before (negative "
              "positions) and five after (positive), by the recording's median cycle peak. The reference profile is computed "
              "in the same way around every other eligible interval of the recording, excluding the containing interval of "
              "each signal and its two neighbours; a sensitivity reference samples the eligible intervals in proportion to "
              f"their length, as random times would ({SRM.N_TIME_NULL} per signal of the recording). Each participant contributes the median "
              "profile of their signals and of their reference intervals.", size=10)
    para(doc, f"A2, the start of the pauses inside a bout. Intervals of {SRM.PAUSE_MIN:g}-{SRM.PAUSE_MAX:g} times the median "
              f"within a bout are pauses. A pause has a signal when one falls from {SRM.MARK_PRE:g} s before its first peak to "
              f"{SRM.MARK_POST:g} s after its last, and has none when no signal falls within {SRM.FAR_S:g} s of its midpoint; "
              "the other pauses are not used. Both envelopes (0.11-s median filter, divided by their 95th percentile inside "
              "the bouts) are aligned to the last chewing peak before the pause, from 0.5 s before it to 1.5 s after it, and "
              f"cut {SRM.GUARD_S:g} s before the next peak; each participant's mean traces with and without a signal are "
              f"compared {SRM.CLOSURE[0]:.1f}-{SRM.CLOSURE[1]:.1f} s after the peak (closure), "
              f"{SRM.SILENCE[0]:.1f}-{SRM.SILENCE[1]:.1f} s after it (silence) and at the peak, in the participants with both "
              "kinds of pause. The same comparison is made 0.3-3 s after the bout ends with and without a signal "
              "(descriptive).", size=10)
    para(doc, f"A3, envelopes around the signals. Both envelopes are averaged from {SRM.ML_WIN:g} s before to {SRM.ML_WIN:g} s "
              f"after each signal and around {SRM.ML_RAND} random times per signal drawn uniformly over the eating period (from "
              f"the start of the first bout to the end of the last); the metric is the mean within {SRM.ML_CORE:g} s of the "
              "time. All the signals of a recording were used, including the few outside the eating period. The reference of A1 "
              "included intervals and cycles two to four positions from a signal, which the profile shows are slightly "
              "affected, so the A1 comparisons are conservative.", size=10)
    para(doc, "Two checks added after the session test (3 December 2026, cohort, exploratory; code: "
              "analysis/src/swallow_rhythm_checks.py). (1) The peak of the cycle after every eligible interval was computed "
              "as a function of the interval's length, and among intervals of 2-5 and 2-3.5 times the median it was compared "
              "between intervals that contain a signal and intervals with no signal within 4 s of their midpoint (participant "
              "medians, Wilcoxon signed-rank test). (2) A weak cycle below the detection threshold joins two intervals into "
              "one, so the cycles were detected again with a prominence of 10% instead of 20% of the bout's 95th percentile "
              f"({N['sr_def_cycles']} and {N['sr_low_cycles']} cycles) and A1 was recomputed with its code unchanged (Table "
              "S5d).", size=10)
    para(doc, "Pre-specified session test. On 2 December 2026, before A1 and A2 were computed on the confirmation session, the "
              "hypotheses, the parameters and the decision rules were written down (analysis/PREREG_session_tests.md) and "
              "committed with the code to the project's version-control repository (commit 1c6582e, 18:58 CET; the outcome "
              "was added in commit 7ff6c7c, 19:36 CET); the session was then analysed once, "
              "with the code unchanged, and the outcome was appended to the same document, which is in the public "
              "repository. Primary hypotheses (one-sided Wilcoxon signed-rank test across participants, α=0.05, with the "
              "Holm-adjusted p for the pair): H1, the interval containing the signal is longer, relative to the median, than "
              "the other eligible intervals; H2, the masseter envelope 0.1-0.3 s after the last peak is higher before pauses "
              "with a signal than before pauses without one. Secondary hypothesis: H3, the first cycle after the signal is "
              "weaker than the other cycles. Everything else is descriptive. Before the tests were written down, the session "
              "had been analysed for the concordance of the bout ends and of the PSEs with the signals, the repeatability of "
              "the sequence metrics and the co-activation of the two channels (S9); its traces had been inspected and A3 had "
              "been computed on it, so A3 is descriptive. With twelve participants, and fewer eligible "
              "events than in the cohort, the test had limited power, especially for H2, which needs participants with both "
              f"kinds of pause: {_word(N['srs_iv0_n'])} participants contributed to H1 and H3 ({N['srs_iv0_ev']} signals) and "
              f"{_word(N['srs_close_n'])} to H2 ({N['srs_close_ev']} pauses with a signal).", size=10)
    hdr = ["Position", "Cohort: signal", "Cohort: other", "Cohort: participants", "Cohort: p", "Session: signal",
           "Session: other", "Session: participants", "Session: p"]
    add_table(doc, _si_profile_table(N), hdr, bold_first=True)
    caption(doc, "Table S5a.", "Cycle-by-cycle profile around the signalled swallows (A1): intervals divided by the recording's "
            "median interval and cycle peaks divided by its median peak, around the signals and around the other eligible "
            "intervals of the recording (medians over participants). Participants: longer intervals, or weaker cycles, around "
            "the signals / participants analysed; p, two-sided Wilcoxon signed-rank test (the pre-specified one-sided tests are "
            "in Table S5c).")
    hdr = ["Measure", "Cohort: signal", "Cohort: reference", "Cohort: higher", "Cohort: p", "Session: signal",
           "Session: reference", "Session: higher", "Session: p"]
    add_table(doc, _si_pause_table(N), hdr, bold_first=True)
    caption(doc, "Table S5b.", "The start of the pauses inside a bout (A2) and the envelopes around the signals (A3): envelopes "
            "divided by their 95th percentile inside the bouts; reference, pauses or bout ends without a signal (A2) or random "
            "times of the eating period (A3). Higher: participants with a higher value with the signal / participants "
            "analysed; p, two-sided Wilcoxon signed-rank test.")
    add_table(doc, _si_prereg_table(N), list(_si_prereg_table(N).columns), bold_first=True)
    caption(doc, "Table S5c.", "Outcome of the pre-specified tests in the confirmation session (run once on 2 December 2026 "
            "with the code of commit 1c6582e).")
    add_table(doc, _si_checks_table(N), ["Check", "Signal", "Reference", "Participants", "p"], bold_first=True)
    caption(doc, "Table S5d.", "The two checks of the cohort added after the session test (exploratory). Next cycle: peak of "
            "the cycle after an interval, divided by the median cycle peak, after intervals with a signal against intervals "
            "of the same length range without a signal within 4 s (participants: weaker after a signal / participants with "
            "both). Detector: interval containing the signal against the other intervals (A1) with the default and the more "
            "sensitive cycle detector (participants: longer / participants analysed). Medians over participants; p, "
            "two-sided Wilcoxon signed-rank test.")
    add_figure(doc, FIG / "fig_sr_swallow_rhythm.png", 6.5)
    caption(doc, "Figure S5a.", "The cohort. (a) Inter-cycle intervals around the signalled swallows (teal) and around the "
            "other eligible intervals of the recording (grey), divided by the median interval of the recording (one recording "
            "per participant); (b) masseter envelope from the last chewing peak into pauses with and without a signalled "
            "swallow (closure and silence windows shaded); (c) both envelopes around the signals (solid) and around random "
            "times of the eating period (dotted). Medians over participants with 95% participant-bootstrap intervals.")
    add_figure(doc, FIG / "fig_srs_swallow_rhythm.png", 6.5)
    caption(doc, "Figure S5b.", "The confirmation session, with the code and parameters of the cohort: panels as in Figure S5a "
            "(intervals divided by the median interval of each recording). The per-participant values of the pre-specified "
            "tests are in Figure 3 of the main text.")


def _si_checks_table(N):
    """Table S5d: the two checks added after the session test (swallow_rhythm_checks.py)."""
    LI = pd.read_csv(TAB / "SR_long_intervals.csv"); DS = pd.read_csv(TAB / "SR_detector_sensitivity.csv")
    NP = pd.read_csv(TAB / "SR_nextpeak_by_length.csv")
    rows = []
    for _, r in NP.iterrows():
        hi = "" if not np.isfinite(r.length_to) else f"{r.length_to:g}"
        rng = f"{r.length_from:g}-{hi}" if hi else f"{r.length_from:g} or more"
        rows.append((f"Next cycle after intervals of {rng} times the median (all intervals)", f"{r.next_peak_median:.2f}", "-",
                     str(int(r.n_participants)), "-"))
    for _, r in LI.iterrows():
        rows.append((f"Next cycle after intervals of {r.length_from:g}-{r.length_to:g} times the median, with vs without a "
                     f"signal (lengths {r.length_signal:.2f} vs {r.length_no_signal:.2f})", f"{r.next_peak_signal:.2f}",
                     f"{r.next_peak_no_signal:.2f}", f"{int(r.n_weaker_with_signal)}/{int(r.n_participants)}", fp(r.p)))
    for _, r in DS.iterrows():
        rows.append((f"Interval containing the signal, detector {r.detector} ({int(r.n_cycles)} cycles)",
                     f"{r.interval0_signal:.2f}", f"{r.interval0_other:.2f}", f"{int(r.n_longer)}/{int(r.n_participants)}",
                     fp(r.p_interval0)))
    return pd.DataFrame(rows, columns=["c", "s", "r", "n", "p"])


def _si_prereg_table(N):
    """Table S5c: outcome of the pre-specified session tests."""
    S = N["SRS_SUMMARY"]
    rows = []
    for hyp, metric, lab, below, holm, ok in (
            ("H1 (primary)", "interval_+0_vs_other", "Interval containing the signal / median, longer", False,
             N["srs_iv0_holm"], "criterion met (p<0.05); not after Holm adjustment" if N["srs_iv0_ok"] and not N["srs_iv0_holm_ok"]
             else ("confirmed" if N["srs_iv0_ok"] else "not confirmed")),
            ("H2 (primary)", "masseter_closure", "Masseter closure, higher before pauses with a signal", False,
             N["srs_close_holm"], "confirmed" if N["srs_close_ok"] else "not confirmed"),
            ("H3 (secondary)", "cycle_peak_+1_vs_other", "First cycle after the signal / median peak, weaker", True, "-",
             "confirmed" if N["srs_pkp1_ok"] else "not confirmed")):
        r = S.loc[metric]
        d = int(N["SRS_DIRECTION"].loc[metric, "n_lower" if below else "n_higher"])
        rows.append((hyp, lab, f"{r.signals:.2f} vs {r.reference:.2f}", f"{d}/{int(r.n_participants)}",
                     fp(r.p_less if below else r.p_greater), holm, ok))
    for metric, lab in (("masseter_within_1.5s", "Masseter within 1.5 s of the signal, lower than at random times"),
                        ("submental_within_1.5s", "Submental within 1.5 s of the signal, lower than at random times")):
        r = S.loc[metric]
        rows.append(("A3 (descriptive)", lab, f"{r.signals:.2f} vs {r.reference:.2f}",
                     f"{int(N['SRS_DIRECTION'].loc[metric, 'n_lower'])}/{int(r.n_participants)}", "-", "-",
                     "descriptive (computed before the tests were written down)"))
    return pd.DataFrame(rows, columns=["Hypothesis", "Measure", "Session: signal vs reference", "Participants",
                                       "One-sided p", "Holm", "Outcome"])


def _si_pause_table(N):
    """Table S5b: the start of the pauses inside a bout (A2) and the envelopes around the signals (A3)."""
    SR, SRS = N["SR_SUMMARY"], N["SRS_SUMMARY"]
    lab = [("masseter_closure", "Masseter 0.1-0.3 s after the last peak (closure)"),
           ("masseter_silence", "Masseter 0.5-1.0 s after the last peak (silence)"),
           ("masseter_last_peak", "Masseter at the last peak"),
           ("submental_closure", "Submental 0.1-0.3 s after the last peak"),
           ("submental_silence", "Submental 0.5-1.0 s after the last peak"),
           ("submental_last_peak", "Submental at the last peak"),
           ("masseter_after_bout_end", "Masseter 0.3-3 s after a bout end, with vs without a signal"),
           ("submental_after_bout_end", "Submental 0.3-3 s after a bout end, with vs without a signal"),
           ("masseter_within_1.5s", "Masseter within 1.5 s of the signal vs random times"),
           ("submental_within_1.5s", "Submental within 1.5 s of the signal vs random times")]
    rows = []
    for metric, text in lab:
        cells = [text]
        for S in (SR, SRS):
            r = S.loc[metric]
            if not (r.n_participants >= 3 and pd.notna(r.n_above)):     # too few participants for a paired comparison
                cells += [f"{r.signals:.2f}" if pd.notna(r.signals) else "-", "-", f"{int(r.n_participants)} participants", "-"]
                continue
            cells += [f"{r.signals:.2f}", f"{r.reference:.2f}", f"{int(r.n_above)}/{int(r.n_participants)}", fp(r.p)]
        rows.append(tuple(cells))
    return pd.DataFrame(rows, columns=["Measure", "c_s", "c_r", "c_d", "c_p", "s_s", "s_r", "s_d", "s_p"])


def _si_profile_table(N):
    """Table S5a: the cycle-by-cycle profile around the signals, cohort and session."""
    rows = []
    SR, SRS = N["SR_SUMMARY"], N["SRS_SUMMARY"]
    import swallow_rhythm as SRM
    K = SRM.K
    items = [(f"interval_{p:+d}_vs_other", "Interval " + ("0 (containing the signal)" if p == 0 else f"{p:+d}"), False)
             for p in range(-K, K + 1)]
    items += [(f"cycle_peak_{p:+d}_vs_other", f"Cycle peak {p:+d}", True)
              for p in list(range(-K - 1, 0)) + list(range(1, K + 2))]
    for metric, lab, below in items:
        cells = [lab]
        for S, DIR in ((SR, N["SR_DIRECTION"]), (SRS, N["SRS_DIRECTION"])):
            r = S.loc[metric]
            d = int(DIR.loc[metric, "n_lower" if below else "n_higher"])
            cells += [f"{r.signals:.2f}", f"{r.reference:.2f}", f"{d}/{int(r.n_participants)}", fp(r.p)]
        rows.append(tuple(cells))
    return pd.DataFrame(rows, columns=["Position", "c_s", "c_r", "c_d", "c_p", "s_s", "s_r", "s_d", "s_p"])


def build_supp(doc, N, header="Supporting Information", title=None, cycle_fig_in_main=None, extended=True, order=None,
               renumber=None, new_sections=None):
    """Supporting Information S1-S17. header/title let other journal formats reuse it
    (e.g. 'Additional file 1' for JNER); cycle_fig_in_main names the main-text figure
    that shows the cycle-detector panels, in which case Figure S3 is not repeated.
    extended=False keeps the S1-S14 content of revision e (the parked JNER package):
    no undercount note, dashboard counts, coupling in S14, rhythm gaps or subgroups."""
    """(continued) The sections are built by _sup_s1.._sup_s14, _supp_rhythm_gaps (S15), _supp_subgroups (S16) and
    _supp_confirmation (S17). order lists the old section numbers in the desired order (default: 1..14, then 15-17 when
    extended); renumber maps old numbers to new ones in every heading, caption and cross-reference that the old sections
    write; new_sections maps a position key ("after:<old number>") to a function(doc, N) that writes a new section."""
    p = doc.add_paragraph(); r = p.add_run(header); r.bold = True; r.font.size = Pt(14); p.alignment = CENTER
    para(doc, title or TITLE, italic=True, align=CENTER, size=10)
    builders = {n: globals()[f"_sup_s{n}"] for n in range(1, 15)}
    if extended:
        builders.update({15: lambda d, NN, **k: _supp_rhythm_gaps(d, NN), 16: lambda d, NN, **k: _supp_subgroups(d, NN),
                         17: lambda d, NN, **k: _supp_confirmation(d, NN)})
    order = order or sorted(builders)
    for n in order:
        n0 = len(_body_items(doc))
        builders[n](doc, N, extended=extended, cycle_fig_in_main=cycle_fig_in_main)
        if renumber:
            _renumber_si(doc, n0, renumber)
        if new_sections and f"after:{n}" in new_sections:
            new_sections[f"after:{n}"](doc, N)
    return doc


_SREF = re.compile(r"\bS(\d{1,2})(?=[a-z]?\b)")


def _body_items(doc):
    """Body children without the trailing section properties (new paragraphs are inserted before w:sectPr)."""
    return [el for el in doc.element.body if not el.tag.endswith("}sectPr")]


def _renumber_si(doc, n0, mapping):
    """Rewrite S-numbers (S6, S6a, S12b...) in the body elements added after index n0 (paragraphs and table cells)."""
    from docx.text.paragraph import Paragraph
    from docx.table import Table
    def fix(par):
        for run in par.runs:
            if _SREF.search(run.text):
                run.text = _SREF.sub(lambda m: "S" + str(mapping.get(int(m.group(1)), int(m.group(1)))), run.text)
    for el in _body_items(doc)[n0:]:
        tag = el.tag.split('}')[-1]
        if tag == "p":
            fix(Paragraph(el, doc))
        elif tag == "tbl":
            for row in Table(el, doc).rows:
                for cell in row.cells:
                    for par in cell.paragraphs:
                        fix(par)


def _sup_s1(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    # S1
    h(doc, "S1. Participant flow and analysis cohort", 2)
    para(doc, f"{N['n_recorded']} individuals were recorded, one recording each, between 14 and 19 October 2025. {N['n_minor']} were "
              f"under 18 years of age, a different population for mastication, and {N['n_nometa']} had no record in the final study "
              "database (no questionnaire or body-composition data); both groups were excluded from every analysis in the article, "
              f"leaving {N['n_cohort']} adults. Of these, {N['n_valid']} "
              "had at least one PSE and form the subset used for PSE morphology and coupling. Body weight, body mass index and body-fat "
              f"percentage were missing in {N['miss_w']}, {N['miss_bmi']} and {N['miss_fat']} of the {N['n_cohort']} adults; values were not "
              "imputed and each analysis used the participants with the variable available (Table 1), so the partial correlations adjusted "
              f"for body mass index or body-fat percentage used {int(N['AP'].loc['bmi', 'n'])} and {int(N['AP'].loc['fat_pct', 'n'])} of the "
              f"{N['n_valid']} participants with a PSE. All detector-characterisation analyses "
              f"(bout-end timing, concordance, nulls, ablation, semi-synthetic injection, plausibility, sensitivity, co-activation) use "
              f"the same {N['n_cohort']} recordings; only the software-reproduction check of S4 uses all recordings present in the "
              "laboratory reference file. The task-isolated pilot used two further participants not part of the cohort. The "
              f"confirmation session of November 2026 ({N['cs_n']} adult volunteers, {N['cs_rec']} recordings) is analysed separately "
              "(S17) and enters no analysis of the cohort.")


def _sup_s2(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    # S2
    h(doc, "S2. Recording system and protocol (full description)", 2)
    para(doc, "Hardware. The acquisition unit is the laboratory's 'Chewing' device (Riente et al., Biosensors 2023): two Muscle Sensor v3 "
              "EMG modules (Advancer Technologies; on-board differential amplification, full-wave rectification by diodes, active "
              "low-pass filtering and output smoothing, producing a positive amplitude envelope), connected through a resistive divider "
              "to an Arduino Nano 33 BLE (nRF52840; 10-bit analogue-to-digital converter, 0-1023 counts; nominal sampling interval 10 ms), "
              "powered by a battery and connected by USB cable to a PC running the acquisition dashboard. The dashboard displays the two "
              "channels live and stores one text file per recording (date, time, two integer values per row). The version used here "
              "is the prototype of Riente et al. (J Oral Pathol Med 2025), with a rechargeable 11-V battery and a rigid casing; the gain "
              "of each module is set by an on-board potentiometer. The module's analogue filter characteristics are those "
              "of the manufacturer's design; they were not modified, and the stored signal is an uncalibrated envelope in arbitrary units.")
    para(doc, "Electrodes and placement. Three disposable adhesive surface electrodes per channel, as in the earlier studies with "
              "this device (Riente et al., Biosensors 2023). Channel 1 (masseter, left side): one electrode at the centre of the muscle belly, one at its "
              "lower end, reference electrode on the zygomatic arch. Channel 2 (submental): one electrode at the midline under the chin, "
              "one at the right lateral end of the mylohyoid, reference electrode on the zygomatic arch. Placement followed written "
              "colour-coded instructions and reference photographs. Each channel has its own reference electrode, both on the zygomatic arches close to the origin of the "
              "masseter, and the two single-ended modules share the board ground; volume conduction of masseter activity into the "
              "submental differential therefore cannot be excluded by design (S12).")
    para(doc, "Protocol. Participants sat in a comfortable, stable position, were asked not to talk or move during the recording, could "
              "keep their dentures if habitually used, and could drink a glass of water before and/or after the recording. They chewed and "
              "swallowed the standardised food sample, one organic rice cake (Riso Scotti S.p.A., Italy; about 9.5 g; about 36 kcal; "
              "carbohydrates 7.6 g, of which sugars 0.6 g; protein 0.8 g; fat below 0.1 g; salt 0.1 g), as they would during a normal meal and raised a hand "
              "at each swallow. One operator started and stopped the recording and pressed a key at each signalled swallow; the "
              "acquisition software stores the time of each press with 1-s resolution (the 'swallow' entries of the log), which are the "
              "marks used throughout. " +
              ("According to the operators, the logged marks correspond to signalled swallows, but participants often did not raise a "
               "hand, so the marks undercount the swallows: an event at an unsignalled swallow counts as unmatched and every precision "
               "proxy in this article is a lower bound. " if extended else "") +
              "The operator was not blinded and the marks were not repeated, so their reliability is unknown. "
              f"Recordings in the cohort lasted {N['dur_min']}-{N['dur_max']} s. Timestamps have 1-s resolution, so the effective sampling "
              f"rate was estimated per recording as (samples - 1)/(elapsed seconds): {N['fs_min']}-{N['fs_max']} Hz. The detector works on "
              "sample indices (nominal 100 Hz); every conversion of an index to a time for the comparison with the marks uses the "
              "effective rate of that recording, because at the nominal rate the clock drift reaches several seconds by the end of a "
              "long recording.")
    para(doc, "Questionnaire and body composition. Age, self-reported gender, height, smoking, dominant hand, chewing pain and side "
              "preference, self-reported swallowing difficulty, reflux, dental status, occlusion and recent treatments were collected by "
              "questionnaire; weight, body mass index, body-fat and muscle percentages and visceral fat by bioimpedance (BF511, OMRON "
              "Healthcare, Japan); handgrip strength of both hands with a digital dynamometer (the higher reading retained); estimated "
              "VO2max from the recovery heart rate after a 3-min step test at a fixed cadence.")


def _sup_s3(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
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
              "prominence fraction (0.1-0.3) and the minimum spacing (0.30-0.40 s) are varied one at a time. Over the cohort the "
              f"run-based count was {N['leg_n']} chews per recording and the run duration {N['leg_tcyc_iqr']} s (median [IQR]); the "
              f"two counts per second of chewing correlated at ρ={N['leg_rho']}.")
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
    if extended:
        DC = N["DC"]
        para(doc, "Real-time counts of the acquisition software. The dashboard displays a chew count and a swallow count computed in "
                  "real time by the acquisition software; the operator transcribed them into the study "
                  f"database, where they are available for {N['dev_n']} of the {N['n_cohort']} participants. They are a second algorithm "
                  "applied to the same signal, not an independent reference. The dashboard chew count agreed with the peak count much "
                  "better than with the legacy run count, and the dashboard swallow count was well above the number of marks and only "
                  "loosely related to it, so it was not used as a reference.")
        rows = [("Participants with dashboard counts", f"{int(DC.n_chews)}"),
                ("Dashboard chew count, median [IQR]", f"{DC.device_chews_median:.0f} [{DC.device_chews_q1:.0f}-{DC.device_chews_q3:.0f}]"),
                ("Peak-based cycle count, same participants", f"{DC.peaks_median:.0f} [{DC.peaks_q1:.0f}-{DC.peaks_q3:.0f}]"),
                ("Legacy run count, same participants, median", f"{DC.legacy_median:.0f}"),
                ("Spearman, peak count vs dashboard", f"{DC.rho_peaks_device:.2f} (p={fp(DC.p_peaks_device)})"),
                ("Spearman, legacy count vs dashboard", f"{DC.rho_legacy_device:.2f} (p={fp(DC.p_legacy_device)})"),
                ("Median ratio peak / dashboard", f"{DC.ratio_peaks_device_median:.2f}"),
                ("Median ratio legacy / dashboard", f"{DC.ratio_legacy_device_median:.2f}"),
                ("Dashboard swallow count, median [IQR]", f"{DC.device_swallows_median:.0f} [{DC.device_swallows_q1:.0f}-{DC.device_swallows_q3:.0f}]"),
                ("Marks, same participants, median", f"{DC.marks_median:.0f}"),
                ("Spearman, marks vs dashboard swallow count", f"{DC.rho_marks_device:.2f} (p={fp(DC.p_marks_device)})")]
        add_table(doc, pd.DataFrame(rows, columns=["Statistic", "Value"]), ["Statistic", "Value"], bold_first=True)
        caption(doc, "Table S3c.", "Dashboard counts transcribed by the operator versus the counts of this pipeline and the marks.")
    if cycle_fig_in_main:
        para(doc, f"The corresponding panels (cycle detection inside a bout, legacy versus peak count, merging factor versus "
                  f"envelope floor, cycle rate versus spectral peak) are shown in {cycle_fig_in_main} of the main text.", size=10)
    else:
        add_figure(doc, FIG / "fig_cycle_detector.png", 6.4)
        caption(doc, "Figure S3.", "(a) Cycle detection inside a bout with the legacy 1-a.u. run threshold; (b) legacy versus peak count; "
                "(c) merging factor versus envelope floor; (d) cycle rate versus spectral peak.")


def _sup_s4(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    # S4 port
    h(doc, "S4. Software reproduction of the laboratory output", 2)
    PV = pd.read_csv(OUT / "qc_port_validation.csv")
    para(doc, f"The Python port was compared feature by feature with the laboratory's reference file on the {N['port_n']} recordings "
              "present in both. Pearson r and the percentage of recordings with an identical value (relative tolerance 0.1%) are "
              "reported. The four legacy chewing features match exactly; the deglutition-event counts (PSEs) differ by one or two events in "
              f"{N['port_deg_nmis']} recordings, and the count of active sub-runs inside the events in one more, attributable to a minor "
              "revision of the laboratory script between the production of the reference file and its archiving. This comparison tests "
              "software reproduction only; the peak-based cycle count (S3) is new and has no laboratory reference.")
    add_table(doc, PV, ["Feature", "n", "r", "Exact match %"],
              fmt={"n": lambda v: str(int(v)), "r": lambda v: f"{v:.4f}", "exact_match_pct": lambda v: f"{v:.1f}"}, bold_first=True)
    caption(doc, "Table S4.", "Port validation against the laboratory reference output (legacy features).")


def _sup_s5(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    # S5 bout-end timing
    h(doc, "S5. Marks and bout-end timing", 2)
    PC = N["PC"]; TT = N["TT"].reset_index(); PE = N["PE"]; PAU = N["PAU"]
    PEE = pd.read_csv(TAB / "PE_boutend_concordance_eating.csv")
    para(doc, "Alignment. The acquisition log and the raw file have different zero references (the log's start mark can trail the first "
              "stored sample by several seconds), so detected onsets and bout ends were mapped to absolute clock time, through the "
              "effective sampling rate of each recording, and compared with the marks there. Matching is greedy one-to-one by increasing "
              "absolute offset within the tolerance. Sign convention. Every offset in this article is the mark time minus the event time "
              "(bout end or PSE onset): positive when the mark comes later. The in-window marks follow the bout end by "
              f"{N['pe_off_med']} s (median) and the matched marks follow the PSE onset by {N['offset_med'].lstrip('-')} s; the two differ "
              "because PSE onsets lie within a window that opens 1 s before the bout end and because the pairs are formed differently. "
              "Regions. Each mark is classified by its position: before the first bout, inside a bout-end window (1 s before to 8 s after a "
              "bout end), inside a bout outside any window, between bouts, or after the last window. Chance levels. (i) Whole-recording "
              "null: 1000 circular shifts of each recording's marks modulo the recording length, the same shifts for every event set, so "
              "that the comparison between the bout-end marker and the PSE detector is paired. (ii) Eating-period null: the same, with the "
              "shift restricted to the span from 5 s before the first bout to the end of the last window (marks outside the span fixed), "
              "so that no pseudo-mark is placed in dead time. The p-values of the same statistic differ slightly between S5a, S7 and S8 "
              "because each table draws its own shifts. Pause threshold. The bouts were re-segmented with a minimum pause of 2 and 4 s "
              f"instead of 3 s and the bout-end marker re-scored. Marks per region: window {_pct(PE.frac_marks_in_window)}%, inside bout "
              f"{_pct(PE.frac_marks_in_bout)}%, before the first bout {_pct(PE.frac_marks_before_first_bout)}%, between bouts "
              f"{_pct(PE.frac_marks_between_bouts)}%, after the last window {_pct(PE.frac_marks_after_last_window)}%; "
              f"{N['pe_le0']}% of the in-window marks lie at or before the bout end. Bout ends with a mark, a PSE or any candidate in "
              f"their window: {_pct(PE.frac_bout_ends_with_mark)}%, {_pct(PE.frac_bout_ends_with_pse)}% and {_pct(PE.frac_bout_ends_with_cand)}%. "
              f"Participants have a median of {N['pe_subj_ends']} bout ends, so the per-participant fraction of bout ends with a mark is "
              f"often 0 ({N['pe_none']} participants) or 1 ({N['pe_all']}); the two groups have the same median number of bout ends "
              f"({N['pe_groups_ends']}).")
    fmt_c = {"tol_s": lambda v: f"{v:g}", "n_events": lambda v: str(int(v)), "events_per_min": f2, "precision": f2, "null_precision_mean": f2,
             "null_precision_hi95": f2, "enrichment": f2, "p_value": fp, "recall": f2, "null_recall_mean": f2}
    cols_c = ["label", "tol_s", "n_events", "events_per_min", "precision", "null_precision_mean", "null_precision_hi95", "enrichment", "p_value", "recall", "null_recall_mean"]
    hdr_c = ["Event set", "Tol. s", "Events", "Ev./min", "Precision", "Chance", "Chance 97.5%", "Enrichment", "p", "Recall", "Chance recall"]
    add_table(doc, PC[cols_c], hdr_c, fmt=fmt_c, bold_first=True)
    caption(doc, "Table S5a.", "Bout-end marker (at the bout end, 2 s after it, or at the window centre), PSE detector and their union, "
            "scored against the marks at four tolerances (whole-recording null).")
    add_table(doc, PEE[cols_c], hdr_c, fmt=fmt_c, bold_first=True)
    caption(doc, "Table S5b.", "Bout-end marker and PSE detector against the eating-period null.")
    add_table(doc, PAU[cols_c], hdr_c, fmt=fmt_c, bold_first=True)
    caption(doc, "Table S5c.", "Bout-end marker with the bouts re-segmented at a minimum pause of 2, 3 and 4 s.")
    add_table(doc, TT[["rule", "n_rule_pos", "n_rule_neg", "a_rule_mark", "b_rule_nomark", "c_norule_mark", "d_norule_nomark", "p_mark_given_rule", "ci_lo_rule", "ci_hi_rule",
                       "p_mark_given_norule", "ci_lo_norule", "ci_hi_norule", "risk_ratio", "odds_ratio", "fisher_p", "gee_odds_ratio", "gee_p"]],
              ["Rule", "Rule present", "Rule absent", "present & mark", "present & no mark", "absent & mark", "absent & no mark",
               "P(mark | present)", "CI lo", "CI hi", "P(mark | absent)", "CI lo", "CI hi", "Risk ratio", "Odds ratio", "Fisher p", "GEE odds ratio", "GEE p"],
              fmt={c: (lambda v: str(int(v))) for c in ("n_rule_pos", "n_rule_neg", "a_rule_mark", "b_rule_nomark", "c_norule_mark", "d_norule_nomark")} |
                  {c: f2 for c in ("p_mark_given_rule", "ci_lo_rule", "ci_hi_rule", "p_mark_given_norule", "ci_lo_norule", "ci_hi_norule", "risk_ratio", "odds_ratio", "gee_odds_ratio")} |
                  {"fisher_p": fp, "gee_p": fp}, bold_first=True)
    caption(doc, "Table S5d.", f"Bout ends (n={N['pe_ends']}) cross-classified by the presence of a submental event and of a mark in the "
            "window. GEE: logistic generalised estimating equation with exchangeable correlation within participant.")
    PS = pd.read_csv(TAB / "PE_pairs_summary.csv")
    add_table(doc, PS, ["Pairs", "Recordings", "Median |mark - bout end| s", "Median |mark - PSE| s", "Median mark - end s", "Q1", "Q3",
                        "Median mark - PSE s", "Q1", "Q3", "PSE closer", "Bout end closer", "Wilcoxon p"],
              fmt={"n_pairs": lambda v: str(int(v)), "n_recordings": lambda v: str(int(v)), "wilcoxon_p": fp} |
                  {c: f2 for c in ("median_abs_end", "median_abs_pse", "median_off_end", "q1_off_end", "q3_off_end", "median_off_pse", "q1_off_pse", "q3_off_pse", "frac_pse_closer", "frac_end_closer")}, bold_first=True)
    caption(doc, "Table S5e.", "Bout ends with both a PSE and a mark in the window: paired timing (mark minus event).")
    add_figure(doc, FIG / "fig_phase_end.png", 6.4)
    caption(doc, "Figure S5.", "(a) Marks relative to the nearest bout end; (b) concordance versus chance by tolerance; (c) 2x2 at the "
            "bout ends; (d) per-participant fraction of bout ends followed by a mark.")
    add_figure(doc, FIG / "fig_annotation_concordance.png", 6.3)
    caption(doc, "Figure S5 (continued).", "PSEs versus marks per recording and distribution of the PSE-onset-to-mark offset "
            f"(mark minus PSE onset, median {N['offset_med'].lstrip('-')} s; per-recording count correlation Spearman {N['count_rho']}, p={N['count_p']}).")


def _sup_s6(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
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
        ("Masseter context", f"mean smoothed masseter over the event < {Pd['mast_relax_factor']} x chewing threshold; waived when the candidate peak itself lies inside the window (binding only for candidates whose extent overlaps the window)", "PSE stage iv"),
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
    add_figure(doc, FIG / "fig_example_recording.png", 6.5)
    caption(doc, "Figure S6.", "A recording of the cohort (participant 11) with every detected event: masseter (blue) and "
            "submental (orange) envelopes, masticatory bouts (green shading) with their ends (green lines), bout-end windows "
            "(yellow), chewing cycles (dots), rhythm gaps (teal bars at the bottom), submental candidates rejected (grey triangles) "
            "and accepted as PSEs (red triangles and shading), and the marks (black ticks: swallows signalled by the participant and "
            "logged by the operator). The variables are defined on a schematic in Figure 1c of the main text.")


def _sup_s7(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    # S7 nulls
    h(doc, "S7. Chance-level nulls for the PSE detector (whole-recording shift and gate-aware)", 2)
    NU = pd.read_csv(TAB / "IV_null_concordance.csv")
    para(doc, "Two nulls. Circular shift: in each of 1000 draws every recording's marks are shifted by one random offset modulo the "
              "recording length, preserving their number and spacing. Gate-aware (in-window): the PSEs are re-placed uniformly at random "
              "inside the phase-end windows of their own recording, preserving their number; this null asks whether PSEs are placed "
              "better than a random position inside the window. In-window recall is computed against the marks inside the windows, whose "
              f"number is recomputed under each shift. Reaction-corrected variants shift every mark earlier by the median offset ({N['react']} s); "
              "because this offset is estimated from the same PSE-mark pairs, the corrected figures are reported here only "
              f"(in-window recall after correction: {N['recall_in10_corr']}% within 10 s). Against the gate-aware null the PSEs are "
              f"placed no better than random positions inside their windows at 2-3 s (×{N['inw3_enr']}, p={N['inw3_p']} at 3 s) and "
              f"only slightly better at 5-10 s (×{N['inw5_enr']}, ×{N['inw10_enr']}). This table draws its own 1000 shifts, so its "
              "p-values differ slightly from S5a and S8.")
    nu = NU[NU.metric.isin(["specificity", "recall", "recall_in_scope"])][["null", "metric", "tol_s", "observed", "null_mean", "null_ci_lo", "null_ci_hi", "enrichment", "p_value"]]
    add_table(doc, nu, ["Null", "Metric", "Tol. s", "Observed", "Chance", "2.5%", "97.5%", "Enrichment", "p"],
              fmt={"tol_s": lambda v: f"{v:g}", "observed": f2, "null_mean": f2, "null_ci_lo": f2, "null_ci_hi": f2, "enrichment": f2, "p_value": fp,
                   "metric": lambda v: {"specificity": "precision proxy", "recall": "recall (all marks)", "recall_in_scope": "recall (in-window marks)"}.get(v, v)}, bold_first=True)
    caption(doc, "Table S7.", "Observed concordance of the PSE detector versus the two nulls by tolerance.")


def _sup_s8(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    # S8 ablation
    h(doc, "S8. Stage-wise ablation and baseline rules", 2)
    AB = N["abl"]
    para(doc, "The bout-end marker, each stage of the detector and each baseline rule were scored against the operator marks exactly "
              "alike, with 1000 circular-shift draws using the same shifts for all rows. Bout-end marker: one event at the end of every "
              "masticatory bout (masseter channel only). Amplitude-only detectors: runs of the 1.51-s submental envelope above 25% or 50% "
              "of its 95th percentile after the start delay, lasting at least 0.15 s, gaps shorter than 0.5 s merged. Masseter-quiet "
              "rule: candidates outside the exclusion zones whose mean smoothed masseter is below 1.5 times the chewing threshold. "
              "Dominance rule: candidates outside the exclusion zones whose mean submental amplitude exceeds 1.3 times the mean masseter "
              "amplitude over the event. The 50% amplitude rule yields more events than the 25% rule because its runs are shorter and "
              "fewer sub-threshold gaps are merged.")
    add_table(doc, AB[["label", "tol_s", "n_events", "events_per_min", "precision", "null_precision_mean", "null_precision_hi95", "enrichment", "p_value", "recall", "null_recall_mean"]],
              ["Detector", "Tol. s", "Events", "Ev./min", "Precision", "Chance", "Chance 97.5%", "Enrichment", "p", "Recall", "Chance recall"],
              fmt={"tol_s": lambda v: f"{v:g}", "n_events": lambda v: str(int(v)), "events_per_min": f2, "precision": f2, "null_precision_mean": f2,
                   "null_precision_hi95": f2, "enrichment": f2, "p_value": fp, "recall": f2, "null_recall_mean": f2}, bold_first=True)
    caption(doc, "Table S8.", "Ablation and baselines at 3-s and 10-s tolerance.")
    add_figure(doc, FIG / "fig_ablation.png", 6.4)
    caption(doc, "Figure S8.", "Precision proxy versus chance (a) and recall (b) at 3 s for every row.")


def _sup_s9(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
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
                   "metric": lambda v: {"dur_s": "extent duration s (candidate extent, 10% of peak)", "fwhm_s": "FWHM s", "rise_time_s": "rise time s", "mast_ratio_phase": "masseter during event / preceding bout"}.get(v, v),
                   "group": lambda v: {"accepted": "accepted (PSE)", "rejected_in_window": "rejected, in window", "rejected_out_of_window": "rejected, outside window"}.get(v, v)}, bold_first=True)
    caption(doc, "Table S9b.", f"Plausibility of accepted versus rejected candidates (Mann-Whitney U); masseter ratio below 1 in "
            f"{N['mast_lt1']}% of PSEs, width at half maximum within 0.5-2 s in {N['fwhm_lit']}%. The extent duration differs from the "
            "morphology duration of Table S14a, which is measured on the event segment; the masseter ratio is undefined for candidates "
            "without a preceding bout.")
    add_figure(doc, FIG / "fig_internal_validation.png", 6.5)
    caption(doc, "Figure S9.", "Internal validation panels: recall of marks with null band, enrichment by tolerance, semi-synthetic recall, masseter context of candidates.")


def _sup_s10(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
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


def _sup_s11(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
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


def _sup_s12(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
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
              "burst in the opening phase, 200-300 ms after the masseter burst at 1.5 Hz; volume-conducted crosstalk gives zero lag and, "
              "for the raw signal, a proportional amplitude relation (crosstalk between neighbouring muscles can reach about a fifth of "
              "the signal, Winter et al. 1994); in-phase co-contraction of the floor-of-mouth and tongue muscles gives zero lag with a "
              f"looser amplitude relation. The observed zero lag with a ratio of {N['xt_ratio']} between uncalibrated channels and a "
              f"cycle-wise correlation of {N['xt_r']} argues against the submental envelope being a scaled copy of the masseter, but a "
              "rectified envelope with genuine submental activity superimposed on a crosstalk component would show the same pattern; a "
              "direct crosstalk estimate (clench without chewing, jaw opening against resistance) was not part of the protocol.")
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
    if extended:
        add_figure(doc, FIG / "fig_submental.png", 6.5)
        caption(doc, "Figure S12b.", "The submental channel in the cohort. (a) Both envelopes over 8 s inside a masticatory bout of "
                "participant 11, with the detected chewing cycles. (b) Lag of the peak cross-correlation of the high-passed envelopes "
                "inside bouts, one value per participant (negative: submental after masseter). (c) Cycle-by-cycle amplitude coupling, "
                "the within-participant Spearman correlation between the masseter peak of each cycle and the submental maximum within "
                "±0.1 s. (d) Precision proxy within 3 s for the bout-end marker, each stage of the PSE detector and the submental "
                "rules without the window (bars) against chance (markers), with the percentage of marks recovered (S8). (e) Percentage "
                "of bout ends followed by a mark in the window when a PSE, or any submental candidate, is present or absent in the "
                "window (Wilson 95% intervals; Fisher's exact test and a generalised estimating equation clustered by participant; S5).")


def _sup_s13(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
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
    DLAB = {"n": "participants", "coherence_median": "chewing-band coherence, median", "coherence_q1": "coherence, Q1",
            "coherence_q3": "coherence, Q3", "coherence_sur_mean": "coherence of surrogates, mean",
            "frac_coherence_above_surrogate": "fraction above the surrogate 95th percentile",
            "frac_gc_chew2swallow_p05": "masseter -> submental Granger F significant (parametric p<0.05), fraction",
            "frac_gc_swallow2chew_p05": "submental -> masseter Granger F significant (parametric p<0.05), fraction",
            "frac_gc_chew2swallow_sur05": "masseter -> submental significant vs surrogates, fraction",
            "frac_gc_swallow2chew_sur05": "submental -> masseter significant vs surrogates, fraction",
            "frac_gc_both_sur05": "both directions significant vs surrogates, fraction",
            "lag_median": "VAR order selected by BIC, median (lags of 50 ms)", "lag_min": "VAR order, minimum", "lag_max": "VAR order, maximum",
            "frac_lag_at_cap": "fraction at the 20-lag cap", "F_chew2swallow_median": "F masseter -> submental, median",
            "F_swallow2chew_median": "F submental -> masseter, median", "net_logF_median": "net precedence log10(F ratio), median",
            "net_logF_q1": "net precedence, Q1", "net_logF_q3": "net precedence, Q3", "frac_net_positive": "net precedence > 0, fraction",
            "net_wilcoxon_p": "Wilcoxon p (net precedence vs 0)", "n_surrogates": "surrogates per participant", "maxlag": "maximum VAR order"}
    dsl = DS.T.reset_index().rename(columns={"index": "statistic", 0: "value"})
    dsl["statistic"] = dsl.statistic.map(lambda v: DLAB.get(v, v))
    add_table(doc, dsl, ["Statistic", "Value"],
              fmt={"value": lambda v: (f"{v:.0f}" if float(v).is_integer() else f"{v:.3f}") if isinstance(v, float) else str(v)}, bold_first=True)

    caption(doc, "Table S13.", f"Directionality summary over the {N['dir_n']} participants of the cohort.")
    add_figure(doc, FIG / "fig_directionality.png", 6.5)
    caption(doc, "Figure S13.", "Coherence versus surrogates, prevalence of significant precedence, net precedence.")


def _sup_s14(doc, N, extended=True, cycle_fig_in_main=None):
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    # S14 morphology, mixed models, zero-PSE
    h(doc, "S14. PSE morphology, chewing-submental coupling, within-episode dynamics and zero-PSE participants" if extended
      else "S14. PSE morphology, mixed models and zero-PSE participants", 2)
    if extended:
        para(doc, f"Sequence metrics and coupling. The first bout lasted {N['first_bout']} s and held "
                  f"{N['cyc_first_bout']} cycles. PSEs were found in {N['n_valid']} of the {N['n_cohort']} participants "
                  f"({N['pct_valid']}%): {N['pse_n_med']} per participant, {N['pse_rate']} per minute, with a submental work rate of "
                  f"{N['sw_wr']} a.u. and {N['cyc_per_pse']} chewing cycles per PSE (median [IQR]). Chewing and submental "
                  f"work rates were correlated (Spearman {N['coup_r']}, 95% CI {N['coup_lo']} to {N['coup_hi']}, pFDR={N['coup_pfdr']}, "
                  f"n={N['coup_n']}), {N['part_all']} after adjustment for body mass index, age and gender (p={N['part_all_p']}) "
                  f"and {N['part_fat']} after adjustment for body-fat percentage alone (p={N['part_fat_p']}); both "
                  "amplitudes are uncalibrated and attenuated by subcutaneous tissue, so this between-participant coupling is descriptive "
                  f"(Table S14e). Cycle and PSE counts were not correlated (Spearman {N['cnt_r']}, pFDR={N['cnt_pfdr']}). "
                  + within_meal_sentence(N).replace("(Figure 3d, Table 3).", "(Figure S14b, Table S14b).") +
                  f" PSE morphology did not change with PSE order (all pFDR>{N['ev_minp']}). " + _selection_sentence(N))
    EV = pd.read_csv(OUT / "swallow_events.csv")
    feats = [("duration_s", "Duration s"), ("rise_time_s", "Rise time s"), ("decay_time_s", "Decay time s"), ("fwhm_s", "FWHM s"),
             ("rfd", "Rate of rise a.u./s"), ("rise_decay_ratio", "Rise/decay ratio"), ("n_subpeaks", "Sub-peaks"), ("peak", "Peak amplitude a.u.")]
    rows = [(lab, f"{EV[c].median():.2f}", f"{EV[c].quantile(.25):.2f}-{EV[c].quantile(.75):.2f}") for c, lab in feats if c in EV.columns]
    add_table(doc, pd.DataFrame(rows, columns=["Feature", "Median", "IQR"]), ["Feature", "Median", "IQR"], bold_first=True)
    caption(doc, "Table S14a.", f"Morphology of the {N['n_pse']} PSEs ({N['n_pse_subj']} participants).")
    add_figure(doc, FIG / "fig_swallow_morphology.png", 6.4)
    caption(doc, "Figure S14a." if extended else "Figure S14.", "Distributions of PSE morphology features.")
    CY = N["CY"].reset_index(); EW = N["EW"]
    OLAB = {"peak": "peak amplitude", "duration_s": "burst duration", "area": "area", "inst_rate_hz": "instantaneous rate", "rise_time_s": "rise time"}
    cols = ["outcome", "n_cycles", "n_subj", "beta_per_sd", "ci_lo", "ci_hi", "p", "p_fdr", "var_subject", "var_slope", "var_resid", "icc", "random_slopes"]
    cols = [c for c in cols if c in CY.columns]
    add_table(doc, CY[cols], ["Outcome", "Cycles", "Participants", "beta/SD", "CI lo", "CI hi", "p", "p FDR", "Var. intercept", "Var. slope", "Var. residual", "ICC", "Random slopes"][:len(cols)],
              fmt={"n_cycles": lambda v: str(int(v)), "n_subj": lambda v: str(int(v)), "beta_per_sd": f3, "ci_lo": f3, "ci_hi": f3, "p": fp, "p_fdr": fp,
                   "var_subject": f2, "var_slope": f3, "var_resid": f2, "icc": f2, "random_slopes": lambda v: "yes" if v else "no (fallback)",
                   "outcome": lambda v: OLAB.get(v, v)}, bold_first=True)
    caption(doc, "Table S14b.", "Cycle-level mixed models (peak-based cycles): z-scored cycle feature ~ z-scored position in the recording, "
            "random intercept and random slope per participant (REML, Wald tests, Benjamini-Hochberg across outcomes); where the "
            "slope model did not converge the intercept-only model is reported. Successive cycles are treated as conditionally "
            "independent (no serial-correlation term), so the intervals are anti-conservative.")
    ELAB = {"peak_norm": "peak amplitude (normalised)", "area_norm": "area (normalised)", "duration_s": "duration", "rfd_norm": "rate of rise (normalised)", "n_subpeaks": "sub-peaks"}
    cols = ["outcome", "n_events", "n_subj", "beta_per_sd", "ci_lo", "ci_hi", "p", "p_fdr", "var_subject", "var_resid", "icc"]
    add_table(doc, EW[cols], ["Outcome", "PSEs", "Participants", "beta/SD", "CI lo", "CI hi", "p", "p FDR", "Var. participant", "Var. residual", "ICC"],
              fmt={"n_events": lambda v: str(int(v)), "n_subj": lambda v: str(int(v)), "beta_per_sd": f3, "ci_lo": f3, "ci_hi": f3, "p": fp, "p_fdr": fp,
                   "var_subject": f2, "var_resid": f2, "icc": f2, "outcome": lambda v: ELAB.get(v, v)}, bold_first=True)
    caption(doc, "Table S14c.", "Event-level mixed models: z-scored PSE feature ~ z-scored PSE order within the meal, random intercept "
            "per participant. Where the participant variance converges to zero the ICC is 0.")
    SB = pd.read_csv(TAB / "CONF_selection_bias.csv")
    VLAB = {"muscle_pct": "muscle mass, %", "muscle_index": "muscle-mass index, kg/m2", "fat_pct": "body fat, %", "bmi": "body mass index, kg/m2",
            "visceral_fat": "visceral fat, %", "age": "age, years", "handgrip_max": "handgrip (max), kg", "chew_peak": "chewing-cycle peak amplitude, a.u.",
            "vo2max": "estimated VO2max, mL/kg/min"}
    add_table(doc, SB, ["Variable", "Median, with PSE", "Median, no PSE", "n with", "n without", "p"],
              fmt={"valid_med": f2, "zero_med": f2, "p": fp, "n_valid": lambda v: str(int(v)), "n_zero": lambda v: str(int(v)),
                   "variable": lambda v: VLAB.get(v, v)}, bold_first=True)
    caption(doc, "Table S14d.", "Participants with versus without a PSE (Mann-Whitney U, uncorrected).")
    if extended:
        add_table(doc, coupling_table(N).iloc[7:].reset_index(drop=True), ["Measure", "Estimate", "95% CI", "p"], bold_first=True)
        caption(doc, "Table S14e.", "Chewing-submental coupling in the participants with at least one PSE (Spearman ρ with bootstrap "
                "95% CI, FDR-corrected within the five pre-specified pairs; partial rank correlations with t-based raw p) and the "
                "cycle-level mixed models of Table S14b.")
        add_figure(doc, FIG / "fig_within_episode.png", 4.6)
        caption(doc, "Figure S14b.", "Chewing-cycle rise time (z-scored) across deciles of position in the recording, mean and 95% "
                "confidence interval over cycles (descriptive, cycles treated as independent), with the mixed-model slope.")


def _selection_sentence(N):
    """Participants with versus without a PSE (Table S14d): the variables that differ, if any, by name."""
    SB = pd.read_csv(TAB / "CONF_selection_bias.csv")
    lab = {"muscle_pct": ("muscle mass", "%"), "muscle_index": ("muscle-mass index", " kg/m2"), "fat_pct": ("body fat", "%"),
           "bmi": ("body mass index", " kg/m2"), "visceral_fat": ("visceral fat", "%"), "age": ("age", " years"),
           "handgrip_max": ("handgrip strength", " kg"), "chew_peak": ("chewing-cycle amplitude", " a.u."),
           "vo2max": ("estimated VO2max", " mL/kg/min")}
    sig = SB[SB.p < 0.05]
    if not len(sig):
        return (f"Participants without a PSE did not differ from the others in age, body composition or chewing amplitude "
                f"(all p>{N['sb_minp']}, uncorrected; Table S14d).")
    parts = "; ".join(f"{lab.get(r.variable, (r.variable, ''))[0]} ({r.zero_med:.1f} versus {r.valid_med:.1f}"
                      f"{lab.get(r.variable, ('', ''))[1]}, p={fp(r.p)})" for r in sig.itertuples())
    return (f"Participants without a PSE differed from the others only in {parts}, uncorrected for {len(SB)} comparisons "
            "(Table S14d).")


_FMT_SC = {"tol_s": lambda v: f"{v:g}", "n_events": lambda v: str(int(v)), "events_per_min": lambda v: f"{v:.1f}",
           "precision": lambda v: f"{v:.2f}", "null_precision_mean": lambda v: f"{v:.2f}", "enrichment": lambda v: f"{v:.2f}",
           "p_value": fp, "recall": lambda v: f"{v:.2f}", "null_recall_mean": lambda v: f"{v:.2f}", "k": lambda v: f"{v:g}",
           "n_participants": lambda v: str(int(v))}
_SETLAB = {"boutend": "bout end", "gaps": "rhythm gaps", "boutend_gaps": "bout ends + rhythm gaps", "pse": "PSE detector"}


def _supp_rhythm_gaps(doc, N):
    h(doc, "S15. Rhythm gaps inside the bouts (exploratory)", 2)
    RG = N["RG"]
    para(doc, "Definition. For each recording, the intervals between successive peak-based cycles (S3) inside each bout; a rhythm gap "
              "is an interval longer than K times the recording's median interval, K=2 being the interval left by one missing cycle, "
              "whose midpoint lies inside the bout and more than 1 s before its end, that is outside the bout-end window; the gap is "
              "timed at its midpoint. K of 1.5, 2.5 and 3 form the sensitivity analysis. The rule was defined on the cohort after the "
              "bout-end analysis, so it is exploratory there; the confirmation session (S17) applied it unchanged. Scoring. As for the bout-end marker (S5): precision proxy and marks recovered at 2, 3, 5 and 10 s, "
              "greedy one-to-one matching, 1000 circular shifts of each recording's marks over the whole recording and over the "
              "eating period, the same shifts for every event set of a table. Rate profile. For every mark lying at least 6 s inside a "
              "bout, the number of cycle peaks in 0.5-s bins from 6 s before to 6 s after the mark, divided by 0.5 s; the same around 20 "
              "random times per mark drawn uniformly inside the same bout spans; the dip is summarised from 1 s before to 2 s after the "
              "mark, with a 95% interval from 1000 bootstrap resamples of participants and a Wilcoxon signed-rank test of the "
              "per-participant means. Timing: mark minus the nearest gap midpoint, for the marks within 3 s of a gap. Submental "
              "activity: maximum of the submental envelope inside the gap, more than 0.2 s from either cycle peak, divided by the "
              "recording's median submental maximum within ±0.1 s of the cycle peaks; gaps with and without a mark within 2 s compared "
              "within participant. Interpretation. Swallows during chewing start in the intercuspal phase of a masticatory cycle "
              "(Palmer et al. 1992), with the jaw held closed, so a swallow should prolong that cycle; a hand raise could leave the same gap, and because many swallows were not signalled an unmarked gap may still contain a "
              "swallow, so neither the precision proxy nor the submental comparison separates the two explanations.")
    RC = N["RC"].copy(); RC["label"] = RC.detector.map(_SETLAB)
    cols = ["label", "tol_s", "n_events", "events_per_min", "precision", "null_precision_mean", "enrichment", "p_value", "recall", "null_recall_mean"]
    hdr = ["Event set", "Tol. s", "Events", "Ev./min", "Precision", "Chance", "Enrichment", "p", "Recall", "Chance recall"]
    add_table(doc, RC[cols], hdr, fmt=_FMT_SC, bold_first=True)
    caption(doc, "Table S15a.", "Masseter-only event sets and the PSE detector against the marks (whole-recording null, the same "
            "1000 shifts for every row).")
    RE = N["RE"].copy(); RE["label"] = RE.detector.map(_SETLAB)
    add_table(doc, RE[cols], hdr, fmt=_FMT_SC, bold_first=True)
    caption(doc, "Table S15b.", "The same against the eating-period null.")
    RS = N["RS"].copy(); RS["label"] = RS.detector.map(_SETLAB)
    add_table(doc, RS[["k"] + cols], ["K"] + hdr, fmt=_FMT_SC, bold_first=True)
    caption(doc, "Table S15c.", "Sensitivity to the gap threshold K (multiple of the recording's median inter-cycle interval).")
    rows = [("Rhythm gaps (K=2), n; per minute of chewing", f"{int(RG.n_gaps)}; {RG.gaps_per_min_chewing:.1f}"),
            ("Participants with at least one gap", f"{int(RG.subj_with_gap)}"),
            ("Gap duration, median s; interval / median interval", f"{RG.gap_s_median:.2f}; {RG.gap_ratio_median:.2f}"),
            ("Gaps with a mark within 2 s", f"{100 * RG.frac_gaps_marked:.0f}%"),
            ("Marks in the rate profile (participants)", f"{int(RG.profile_marks)} ({int(RG.profile_subjects)})"),
            ("Chewing rate -1 to +2 s, around marks / random times, cycles/s", f"{RG.dip_rate_marks:.2f} / {RG.dip_rate_random:.2f}"),
            ("Ratio (95% participant-bootstrap interval)", f"{RG.dip_ratio:.2f} ({RG.dip_ratio_lo:.2f}-{RG.dip_ratio_hi:.2f})"),
            ("Participants with a lower rate around the marks; Wilcoxon p", f"{100 * RG.dip_subj_lower:.0f}%; {fp(RG.dip_wilcoxon_p)}"),
            ("Bin of the minimum rate, s from the mark", f"{RG.min_bin_s:.1f} to {RG.min_bin_s + 0.5:.1f}"),
            ("Mark minus nearest gap midpoint, median [IQR] s (n)", f"{RG.timing_median:.2f} [{RG.timing_q1:.2f} to {RG.timing_q3:.2f}] ({int(RG.timing_n)})"),
            ("Submental maximum in the gap, with / without a mark (x cycle level)", f"{RG.sub_marked_median:.2f} / {RG.sub_unmarked_median:.2f}"),
            ("Within-participant comparison, participants; Wilcoxon p", f"{int(RG.sub_subj_n)}; {fp(RG.sub_subj_wilcoxon_p)}")]
    add_table(doc, pd.DataFrame(rows, columns=["Statistic", "Value"]), ["Statistic", "Value"], bold_first=True)
    caption(doc, "Table S15d.", "Rhythm gaps, chewing rate around the marks, timing and submental activity inside the gaps.")
    add_figure(doc, FIG / "fig_rhythm_gaps.png", 6.5)
    caption(doc, "Figure S15.", "(a) A rhythm gap at a signalled swallow (the gap closest to a mark in the example participant); (b) "
            "precision proxy and marks recovered within 2 s by gap threshold, with chance recall (dotted); (c) submental maximum "
            "inside the gaps with and without a mark within 2 s.")


def _supp_subgroups(doc, N):
    h(doc, "S16. Oral-health subgroups and sequence metrics by dental status (exploratory)", 2)
    para(doc, "Subgroups were defined from the questionnaire: preferred chewing side (right versus left or both; the recorded masseter is "
              "the left one, so for right-side chewers it is mostly on the balancing side), denture use, missing teeth or occlusion "
              "problems that hinder spontaneous chewing, self-reported swallowing difficulty, and age (under 18, 18-49, 50 or more). Each subgroup was "
              "scored on its own recordings with the scorer and chance level of S5 and S15 (1000 circular shifts, same seed). Sequence "
              "metrics were compared between participants with and without dentures, missing teeth or occlusion problems, or swallowing "
              "difficulty by Mann-Whitney U tests and by an ordinary least-squares regression of the ranks on the group and the rank of "
              f"age (denture wearers were older: median {N['dent_age_y']} versus {N['dent_age_n']} years). There was no correction for "
              "multiple comparisons, so these comparisons generate hypotheses only. The chewing cycles per signalled swallow, which "
              f"use the marks, were compared in the same groups by Mann-Whitney U tests: dentures {N['cpm_dental_prosthesis_y']} "
              f"versus {N['cpm_dental_prosthesis_n']} (p={N['cpm_dental_prosthesis_p']}), missing teeth or occlusion problems "
              f"{N['cpm_occlusion_problem_y']} versus {N['cpm_occlusion_problem_n']} (p={N['cpm_occlusion_problem_p']}), swallowing "
              f"difficulty {N['cpm_dysphagia_y']} versus {N['cpm_dysphagia_n']} (p={N['cpm_dysphagia_p']}).")
    SC = N["SC"]; SC = SC[SC.tol_s == 3.0].copy(); SC["set"] = SC.detector.map(_SETLAB)
    add_table(doc, SC[["group_label", "n_participants", "set", "n_events", "precision", "null_precision_mean", "enrichment", "p_value", "recall", "null_recall_mean"]],
              ["Subgroup", "n", "Event set", "Events", "Precision", "Chance", "Enrichment", "p", "Recall", "Chance recall"], fmt=_FMT_SC, bold_first=True)
    caption(doc, "Table S16a.", "Concordance with the marks within 3 s by subgroup (whole-recording null).")
    SQ = N["SQ"].copy()
    SQ["yes"] = SQ.apply(lambda r: f"{r.median_yes:.2f} [{r.q1_yes:.2f}-{r.q3_yes:.2f}]" if r.feature == "chew_freq_hz" else f"{r.median_yes:.0f} [{r.q1_yes:.0f}-{r.q3_yes:.0f}]", axis=1)
    SQ["no"] = SQ.apply(lambda r: f"{r.median_no:.2f} [{r.q1_no:.2f}-{r.q3_no:.2f}]" if r.feature == "chew_freq_hz" else f"{r.median_no:.0f} [{r.q1_no:.0f}-{r.q3_no:.0f}]", axis=1)
    add_table(doc, SQ[["group_label", "feature_label", "n_yes", "yes", "n_no", "no", "p_mwu", "p_age_adjusted"]],
              ["Group", "Metric", "n with", "With, median [IQR]", "n without", "Without, median [IQR]", "p", "p, age-adjusted"],
              fmt={"n_yes": lambda v: str(int(v)), "n_no": lambda v: str(int(v)), "p_mwu": fp, "p_age_adjusted": fp}, bold_first=True)
    caption(doc, "Table S16b.", "Masticatory sequence metrics by dental status and swallowing difficulty (exploratory, uncorrected).")


def _supp_confirmation(doc, N):
    h(doc, "S17. Confirmation session (November 2026)", 2)
    CSS, CSC, CSU, CSP, CSK, CSB, CST, CSX, CSR, REC, PART, XT = (N[k] for k in (
        "CSS", "CSC", "CSU", "CSP", "CSK", "CSB", "CST", "CSX", "CSR", "CSREC", "CSPART", "XT"))
    n_single = N["cs_n"] - N["cs_two"]
    d1, d2 = pd.Timestamp(CSS.date_first), pd.Timestamp(CSS.date_last)
    dates = (f"{d1.day} and {d2.day} {d2:%B %Y}" if (d1.year, d1.month) == (d2.year, d2.month) else f"{d1.day} {d1:%B %Y} and {d2.day} {d2:%B %Y}")
    para(doc, f"Participants and protocol. {_word(N['cs_n']).capitalize()} adult volunteers ({N['cs_women']} women, "
              f"{N['cs_men']} men; median age {N['cs_age_med']} years, range {N['cs_age_min']}-{N['cs_age_max']}, from the "
              f"study register) were recorded between {dates} "
              "with the device, electrode placement and signalling procedure of the cohort (S2): "
              "they ate the food sample of the cohort and raised a hand at each swallow, logged by a key "
              f"press of one operator with 1-s resolution. {_word(N['cs_two']).capitalize()} participants were recorded twice in "
              f"succession (two repeated measures) and {_word(n_single)} once (for one of them the first recording was discarded by "
              f"the operator because of noise), {N['cs_rec']} recordings in all. The operator was "
              "not blinded and the marks were not repeated. All gave written informed consent.")
    para(doc, "Logged interval. In this session the acquisition software kept storing samples after the operator had stopped the log "
              f"(for up to {N['cs_tail_max']} s; the two recordings of a participant are consecutive stretches of one stream), whereas "
              "in the cohort the stored files ended within 5 s of the stop mark. Detected events and the chance level were therefore "
              "restricted to the logged interval of each recording, from the start mark to the stop mark of the log, or to the last "
              f"stored sample when the file ended first. The logged intervals lasted {N['cs_dur_min']}-{N['cs_dur_max']} s (median "
              f"{N['cs_dur_med']} s; {N['cs_min']} min in all); the effective sampling rate was {N['cs_fs_min']}-{N['cs_fs_max']} Hz, and "
              "events per minute refer to the logged time.")
    para(doc, "Analysis. Bouts, chewing cycles, rhythm gaps, submental candidates and PSEs were obtained with the code and the "
              "parameters of the main analysis (S3, S6, S15); no threshold was re-tuned. Scoring followed S5 and S15: greedy "
              "one-to-one matching at 2, 3, 5 and 10 s and 1000 circular shifts of each recording's marks inside its logged interval, "
              f"the same shifts for every event set of a table. Because the {N['cs_rec']} recordings come from {N['cs_n']} "
              f"participants, (i) the 95% intervals of the pooled precision proxy, recall and enrichment are percentile intervals over "
              f"{int(CSS.n_boot)} resamples of participants, the chance matches of each recording being the mean of its own 1000 shifts; "
              "(ii) the model at the bout ends is a generalised estimating equation clustered by participant; (iii) the analysis was "
              "repeated on the first recording of each participant. Quality flags were computed from the data, not assigned by "
              "inspection: acquisition interrupted (stored file ending more than 5 s before the stop mark of the log; "
              f"{_word(N['cs_flag_int'])} recording) and submental channel without return to baseline (envelope at zero in less than 2% of the "
              f"logged interval; {_word(N['cs_flag_sub'])} recording). Flagged recordings stay in the primary analysis and are removed in a "
              "sensitivity analysis; the recording with the submental flag is left out of the co-activation measures. Repeatability "
              "between the first and second recording of the participants recorded twice was summarised by the one-way random-effects "
              "intraclass correlation ICC(1) with its F-based 95% interval, the Spearman correlation and the median absolute "
              "difference.")
    c3 = CSC[CSC.tol_s == 3.0].set_index("detector")
    kg = CSK[(CSK.tol_s == 3.0) & (CSK.detector == "gaps")]
    k_ns = kg[kg.p_value >= 0.05]
    k_txt = ("" if not len(k_ns) else
             "; with thresholds of " + " and ".join(f"{v:g}" for v in k_ns.k) + " times the median interval the gaps alone were not above "
             "chance (" + " and ".join(P(fp(v)) for v in k_ns.p_value) + ")")
    sec = CSU[(CSU.subset == "second") & (CSU.detector == "boutend")].iloc[0]
    para(doc, f"Results. The participants signalled {N['cs_marks']} swallows ({N['cs_marks_min']} per minute, {N['cs_marks_per_end']} "
              f"per bout end): {N['cs_inbout']}% fell during a bout, {N['cs_inwin']}% inside a bout-end window (the windows covered "
              f"{N['cs_win_time']}% of the logged time) and {N['cs_elsewhere']}% elsewhere; the in-window marks followed the bout end by "
              f"{N['cs_off_med']} s (median; IQR {N['cs_off_q1']} to {N['cs_off_q3']} s), and {N['cs_ends_mark']}% of the {N['cs_ends']} "
              f"bout ends had a mark in their window. The bout-end marker had a mark within 3 s in {N['cs_boutend_3_prec']}% of cases "
              f"(95% interval {N['cs_boutend_prec_lo']}-{N['cs_boutend_prec_hi']}%) against {N['cs_boutend_3_null']}% by chance "
              f"(enrichment {N['cs_boutend_3_enr']}, interval {N['cs_boutend_enr_lo']}-{N['cs_boutend_enr_hi']}; {P(N['cs_boutend_3_p'])}), "
              f"above the participant's own chance level in {N['cs_be_above']} of {N['cs_be_part']} participants (sign test "
              f"{P(N['cs_be_sign_p'])}); on the first recording of each participant the enrichment was {N['cs_first_enr']} "
              f"({P(N['cs_first_p'])}), on the {_word(int(sec.n_recordings))} second recordings {N['cs_second_enr']} ({P(N['cs_second_p'])}; "
              f"{int(sec.n_marks)} marks), and without the {_word(N['cs_flagged'])} flagged recordings {N['cs_unflagged_enr']} "
              f"({P(N['cs_unflagged_p'])}). Rhythm gaps had a mark within 3 s in {N['cs_gaps_3_prec']}% against {N['cs_gaps_3_null']}% "
              f"(enrichment {N['cs_gaps_3_enr']}, interval {N['cs_gaps_enr_lo']}-{N['cs_gaps_enr_hi']}), and bout ends and gaps together "
              f"recovered {N['cs_boutend_gaps_3_rec']}% of the marks (interval {N['cs_boutend_gaps_rec_lo']}-{N['cs_boutend_gaps_rec_hi']}%) "
              f"against {N['cs_boutend_gaps_3_nullrec']}% by chance. Pauses of 2-4 s gave an enrichment of "
              f"{N['cs_pause_lo']}-{N['cs_pause_hi']} for the bout-end marker and gap thresholds of 1.5-3 times the median interval "
              f"{N['cs_k_lo']}-{N['cs_k_hi']} for the gaps{k_txt}. The PSE detector reached {N['cs_pse_3_prec']}% against "
              f"{N['cs_pse_3_null']}% (enrichment {N['cs_pse_3_enr']}, interval {N['cs_pse_enr_lo']}-{N['cs_pse_enr_hi']}) and recovered "
              f"{N['cs_pse_3_rec']}% of the marks; all submental candidates were enriched {c3.loc['cand', 'enrichment']:.2f} times. At "
              f"the bout ends a PSE in the window raised the probability of a mark from {N['cst_pse_p0']}% (95% CI "
              f"{N['cst_pse_lo0']}-{N['cst_pse_hi0']}) to {N['cst_pse_p1']}% ({N['cst_pse_lo1']}-{N['cst_pse_hi1']}; risk ratio "
              f"{N['cst_pse_rr']}; Fisher {P(N['cst_pse_p'])}, clustered {P(N['cst_pse_gee_p'])}), and any submental candidate from "
              f"{N['cst_cand_p0']}% to {N['cst_cand_p1']}% (Fisher {P(N['cst_cand_p'])}, clustered {P(N['cst_cand_gee_p'])}). Inside the "
              f"bouts the two channels behaved as in the cohort: coherence at the chewing peak {N['csx_coh']} (cohort {N['xt_coh']}), "
              f"lag of the peak cross-correlation {N['csx_lag']} ms (within ±50 ms in {N['csx_lag50']}% of {N['csx_n']} participants), "
              f"amplitude ratio {N['csx_ratio']} ({N['xt_ratio']}) and cycle-wise amplitude coupling {N['csx_r']} ({N['xt_r']}). The "
              f"chewing frequency was {N['cs_freq']} Hz (cohort {N['chew_freq']}).")
    rp = CSR
    para(doc, f"Repeatability. In the {_word(N['cs_rep_n'])} participants recorded twice, the chewing cycles per signalled swallow "
              f"({rp.loc['cycles_per_mark', 'median_first']:.1f} and {rp.loc['cycles_per_mark', 'median_second']:.1f} in the first and "
              "second recording, medians) had an intraclass correlation "
              f"of {N['cs_rep_icc']} (95% CI {N['cs_rep_lo']}-{N['cs_rep_hi']}), the signalled swallows per minute "
              f"{rp.loc['marks_per_min', 'icc1']:.2f} ({rp.loc['marks_per_min', 'icc_lo']:.2f}-{rp.loc['marks_per_min', 'icc_hi']:.2f}) "
              f"and the chewing-cycle amplitude {rp.loc['cycle_peak_med', 'icc1']:.2f} "
              f"({rp.loc['cycle_peak_med', 'icc_lo']:.2f}-{rp.loc['cycle_peak_med', 'icc_hi']:.2f}); the metrics that depend on the "
              f"3-s pause, cycles per bout and bout duration, reached {rp.loc['cycles_per_bout', 'icc1']:.2f} and "
              f"{rp.loc['bout_dur_s', 'icc1']:.2f} with intervals that include zero, and the chewing frequency, which varied little "
              f"between participants, {rp.loc['chew_freq_hz', 'icc1']:.2f} (median absolute difference "
              f"{rp.loc['chew_freq_hz', 'median_abs_diff_pct']:.0f}%). With {_word(N['cs_rep_n'])} participants these figures are descriptive, "
              "and because the two recordings were made in succession without replacing the electrodes they describe repeatability "
              "within a session, not between days. Cycles per bout, which need no signal, and cycles per signalled swallow were "
              f"correlated across participants at ρ={N['cpb_cpm_rho']} in the cohort (n={N['cpb_cpm_n']}) and {N['cs_cpb_cpm_rho']} in the "
              f"confirmation session (n={N['cs_cpb_cpm_n']}, recordings pooled): without the signal the bout structure follows the "
              "number of chewing cycles per swallow only in part.")
    pf_ = float(N["cst_pse_p"].lstrip("<>")); pg_ = float(N["cst_pse_gee_p"].lstrip("<>"))
    pse_txt = ("a PSE at a bout end did not raise the probability of a mark significantly" if pf_ >= 0.05 else
               ("a PSE at a bout end again raised the probability of a mark, without surviving clustering by participant" if pg_ >= 0.05
                else "a PSE at a bout end again raised the probability of a mark"))
    main_txt = ("the bout-end marker, the rhythm gaps, their union and the PSE detector were enriched over chance as in the cohort"
                if N["cs_main_sig"] else "the enrichment over chance of each event set is given in Table S17b")
    para(doc, "Interpretation. The session is an out-of-sample test of rules whose parameters were fixed before it: "
              f"{main_txt}, and {pse_txt}. It is not a validation against an independent reference. The marks are again "
              "swallows signalled by a hand raise and logged by one operator, so the cautions of S2 and S15 apply unchanged: an "
              "unsignalled swallow counts as unmatched, and the hand raise itself may create a pause. The participants were few, and "
              "the second recordings alone were underpowered.")
    lab4 = {"boutend": "bout end", "gaps": "rhythm gaps", "boutend_gaps": "bout ends + rhythm gaps", "pse": "PSE detector"}
    yn = lambda v: "yes" if bool(v) else ""
    add_table(doc, REC[["participant", "order", "logged_s", "n_marks", "n_boutend", "n_gaps", "n_pse", "cyc_n", "chew_freq_hz",
                        "flag_interrupted", "flag_sub_drift"]],
              ["Participant", "Recording", "Logged s", "Marks", "Bout ends", "Rhythm gaps", "PSEs", "Chewing cycles", "Chewing frequency Hz",
               "Acquisition interrupted", "Submental without baseline"],
              fmt={"order": lambda v: str(int(v)), "logged_s": lambda v: f"{v:.0f}", "n_marks": lambda v: str(int(v)),
                   "n_boutend": lambda v: str(int(v)), "n_gaps": lambda v: str(int(v)), "n_pse": lambda v: str(int(v)),
                   "cyc_n": lambda v: str(int(v)), "chew_freq_hz": f2, "flag_interrupted": yn, "flag_sub_drift": yn}, bold_first=True)
    caption(doc, "Table S17a.", "Recordings of the confirmation session (participants coded P01 onwards; recording 1 is the first "
            "available recording of the participant). Counts refer to the logged interval.")
    cols = ["label", "tol_s", "n_events", "events_per_min", "precision", "null_precision_mean", "enrichment", "p_value", "recall", "null_recall_mean"]
    hdr = ["Event set", "Tol. s", "Events", "Ev./min", "Precision", "Chance", "Enrichment", "p", "Recall", "Chance recall"]
    main = CSC[CSC.detector.isin(list(lab4))].copy(); main["label"] = main.detector.map(lab4)
    add_table(doc, main[cols], hdr, fmt=_FMT_SC, bold_first=True)
    caption(doc, "Table S17b.", f"Masseter-only event sets and the PSE detector against the {N['cs_marks']} marks of the confirmation "
            "session (circular shift inside the logged interval, the same 1000 shifts for every row).")
    st = CSC[(~CSC.detector.isin(list(lab4))) & (CSC.tol_s == 3.0)].copy()
    st["label"] = st.label.replace({"+ phase-end window": "+ bout-end window"})
    add_table(doc, st[cols], ["Stage or rule"] + hdr[1:], fmt=_FMT_SC, bold_first=True)
    caption(doc, "Table S17c.", "Submental candidates, the stages of the PSE detector before the event criteria and the rules without "
            "the window, within 3 s (same shifts as Table S17b; definitions in S8).")
    su = CSU.copy(); su["set"] = su.detector.map(lab4)
    add_table(doc, su[["subset_label", "n_recordings", "n_participants", "n_marks", "set", "n_events", "precision", "null_precision_mean",
                       "enrichment", "p_value", "recall", "null_recall_mean"]],
              ["Subset", "Recordings", "Participants", "Marks", "Event set", "Events", "Precision", "Chance", "Enrichment", "p", "Recall",
               "Chance recall"],
              fmt=_FMT_SC | {"n_recordings": lambda v: str(int(v)), "n_marks": lambda v: str(int(v))}, bold_first=True)
    caption(doc, "Table S17d.", "Concordance within 3 s by subset of recordings.")
    add_table(doc, CSP[cols], hdr, fmt=_FMT_SC, bold_first=True)
    caption(doc, "Table S17e.", "Bout-end marker with the bouts re-segmented at a minimum pause of 2, 3 and 4 s.")
    ks = CSK.copy(); ks["label"] = ks.detector.map(lab4)
    add_table(doc, ks[["k"] + cols], ["K"] + hdr, fmt=_FMT_SC, bold_first=True)
    caption(doc, "Table S17f.", "Sensitivity to the gap threshold K (multiple of the recording's median inter-cycle interval).")
    pb = PART[PART.detector == "boutend"].copy()
    add_table(doc, pb[["participant", "n_marks", "n_events", "matched", "precision", "chance_precision", "recall", "chance_recall"]],
              ["Participant", "Marks", "Bout ends", "With a mark within 3 s", "Precision", "Chance", "Recall", "Chance recall"],
              fmt={"n_marks": lambda v: str(int(v)), "n_events": lambda v: str(int(v)), "matched": lambda v: str(int(v)),
                   "precision": f2, "chance_precision": f2, "recall": f2, "chance_recall": f2}, bold_first=True)
    caption(doc, "Table S17g.", "Bout-end marker by participant, recordings pooled (chance: mean of 1000 circular shifts of that "
            "participant's marks inside the logged intervals).")
    bt = CSB.reset_index().copy(); bt["label"] = bt.detector.map(lab4)
    for m in ("precision", "recall", "enrichment"):
        bt[m + "_ci"] = bt.apply(lambda r, m=m: f"{r[m]:.2f} ({r[m + '_lo']:.2f}-{r[m + '_hi']:.2f})", axis=1)
    add_table(doc, bt[["label", "precision_ci", "recall_ci", "enrichment_ci"]],
              ["Event set", "Precision (95% interval)", "Recall (95% interval)", "Enrichment (95% interval)"], bold_first=True)
    caption(doc, "Table S17h.", f"Pooled figures within 3 s with percentile intervals over {int(CSS.n_boot)} resamples of the "
            f"{N['cs_n']} participants. The enrichment is computed here from the per-recording chance matches and can differ in the "
            "second decimal from Table S17b, which draws the shifts jointly.")
    tt = CST.reset_index()
    add_table(doc, tt[["rule", "n_rule_pos", "n_rule_neg", "a_rule_mark", "b_rule_nomark", "c_norule_mark", "d_norule_nomark", "p_mark_given_rule",
                       "ci_lo_rule", "ci_hi_rule", "p_mark_given_norule", "ci_lo_norule", "ci_hi_norule", "risk_ratio", "odds_ratio", "fisher_p",
                       "gee_odds_ratio", "gee_p"]],
              ["Rule", "Rule present", "Rule absent", "present & mark", "present & no mark", "absent & mark", "absent & no mark",
               "P(mark | present)", "CI lo", "CI hi", "P(mark | absent)", "CI lo", "CI hi", "Risk ratio", "Odds ratio", "Fisher p", "GEE odds ratio", "GEE p"],
              fmt={c: (lambda v: str(int(v))) for c in ("n_rule_pos", "n_rule_neg", "a_rule_mark", "b_rule_nomark", "c_norule_mark", "d_norule_nomark")} |
                  {c: f2 for c in ("p_mark_given_rule", "ci_lo_rule", "ci_hi_rule", "p_mark_given_norule", "ci_lo_norule", "ci_hi_norule", "risk_ratio", "odds_ratio", "gee_odds_ratio")} |
                  {"fisher_p": fp, "gee_p": fp}, bold_first=True)
    caption(doc, "Table S17i.", f"Bout ends of the confirmation session (n={N['cs_ends']}) cross-classified by the presence of a submental "
            f"event and of a mark in the window. GEE: logistic generalised estimating equation with exchangeable correlation within "
            f"participant ({int(tt.n_clusters.iloc[0])} clusters).")
    coh = {"coherence_at_peak": (XT.coherence_median, XT.coherence_q1, XT.coherence_q3, 2), "phase_deg": (XT.phase_deg_median, XT.phase_deg_q1, XT.phase_deg_q3, 0),
           "lag_ms": (XT.lag_ms_median, XT.lag_ms_q1, XT.lag_ms_q3, 0), "amp_ratio_p95": (XT.amp_ratio_median, XT.amp_ratio_q1, XT.amp_ratio_q3, 2),
           "r_cycle_amp": (XT.r_cycle_median, XT.r_cycle_q1, XT.r_cycle_q3, 2)}
    rows = []
    for m, r in CSX.iterrows():
        a, b, c_, nd = coh[m]
        rows.append((r.label, f"{r['median']:.{nd}f} [{r.q1:.{nd}f} to {r.q3:.{nd}f}]", str(int(r.n)), f"{a:.{nd}f} [{b:.{nd}f} to {c_:.{nd}f}]"))
    add_table(doc, pd.DataFrame(rows, columns=["Measure", "Session", "n", "Cohort"]),
              ["Measure", "Confirmation session, median [IQR]", "Participants", f"Cohort (n={N['xt_n']}), median [IQR]"], bold_first=True)
    caption(doc, "Table S17j.", "In-bout co-activation of the two channels in the confirmation session (one value per participant, the "
            "median of the participant's recordings; methods in S12) and in the cohort (Table S12).")
    rr = CSR.reset_index()
    rr["icc_ci"] = rr.apply(lambda r: f"{r.icc1:.2f} ({r.icc_lo:.2f} to {r.icc_hi:.2f})", axis=1)
    add_table(doc, rr[["label", "n_participants", "median_first", "median_second", "median_abs_diff", "median_abs_diff_pct", "icc_ci", "spearman"]],
              ["Metric", "Participants", "First recording, median", "Second recording, median", "Median absolute difference", "% of the mean",
               "ICC(1) (95% CI)", "Spearman"],
              fmt={"n_participants": lambda v: str(int(v)), "median_first": f2, "median_second": f2, "median_abs_diff": f2,
                   "median_abs_diff_pct": lambda v: f"{v:.0f}", "spearman": f2}, bold_first=True)
    caption(doc, "Table S17k.", "Repeatability between the two successive recordings of the same participant.")
    add_figure(doc, FIG / "fig3_confirmation.png", 6.5)
    caption(doc, "Figure S17.", "The confirmation session with the parameters of the cohort. (a) A recording: masseter (blue) "
            "and submental (orange) envelopes, masticatory bouts and their ends (green), bout-end windows (yellow), chewing "
            "cycles (dots), rhythm gaps (teal bars), PSEs (red) and marks (black ticks). (b) Precision proxy and (c) marks with "
            "an event within the tolerance, with the circular-shift chance level inside the logged interval (dotted). "
            "(d) Enrichment over chance within 3 s in the cohort and in the confirmation session (95% participant-bootstrap "
            "intervals). (e) Bout ends with a mark within 3 s by participant, with the chance level of that participant; the "
            "numbers are the bout ends of the participant. The pre-specified tests of the chewing cycles around the signals "
            "are in S0 and in Figure 3 of the main text.")


# ============================================================ title block, acknowledgments
AUTHORS = "Alessia Riente1,2, Stefano Capezzone3, Rosita Esposito3, Marco De Spirito1,2, Giuseppe Maulucci1,2,*"
AFFILIATIONS = [
    "1 Metabolic Intelligence Lab, Department of Neuroscience, Università Cattolica del Sacro Cuore, Rome, Italy",
    "2 UOC Fisica per le Scienze della Vita, Fondazione Policlinico Universitario 'A. Gemelli' IRCCS, Rome, Italy",
    "3 Digital Innovation Hub Roma, Chirale S.r.l., Rome, Italy",
]
CORRESPONDING = ("* Corresponding author: Giuseppe Maulucci, Largo Francesco Vito 1, 00168 Rome, Italy; "
                 "giuseppe.maulucci@unicatt.it; ORCID 0000-0002-2154-319X")
TOC_SUMMARY = ("In {n} adults eating a food sample, a wearable masseter electromyography sensor recorded the chewing rhythm "
               "around signalled swallows. The chewing interval that contained a signal lasted {iv0} times a typical "
               "interval. In a separate session with tests specified in advance, this longer interval met the criterion but "
               "not the correction for two tests, and a weaker next cycle was confirmed. A median of {cpm} chewing cycles "
               "accompanied each signalled swallow, almost identically in participants recorded twice.")


def _times(enr):
    """'twice' when the enrichment is about two, else the number."""
    v = float(enr)
    return "twice" if 1.8 <= v <= 2.3 else f"{v:.1f} times"


def toc_summary(N):
    return TOC_SUMMARY.format(n=N["n_cohort"], iv0=N["sr_iv0"], cpm=N["cyc_per_mark"].split()[0])


def _title_block(doc):
    p = doc.add_paragraph(); r = p.add_run(TITLE); r.bold = True; r.font.size = Pt(14); p.alignment = CENTER
    para(doc, f"Running title: {RUNNING_TITLE}", italic=True, align=CENTER, size=10)
    para(doc, AUTHORS, align=CENTER)
    for a in AFFILIATIONS:
        para(doc, a, size=10)
    para(doc, CORRESPONDING, size=10)


# Funding statement. Two versions exist in the laboratory's own documents: the one of the earlier chewing papers
# (J Oral Pathol Med 2025) and "no specific grant" (the BSPC submission of this study). The corresponding author
# chose "no funding" for this study on 1 December 2026.
FUNDING_EARLIER_PAPERS = ("Funding. This research was funded through a competitive call issued by the Lazio Region ('Dottorato "
                          "Internazionale' programme, PO FSE 2014-2020). The grant, awarded to G.M., was administered and disbursed by "
                          "the Lazio Region and included a mandatory co-funding component (20%) provided by Blu Sistemi s.r.l.")
FUNDING_NONE = ("Funding. This research did not receive any specific grant from funding agencies in the public, commercial or "
                "not-for-profit sectors.")
FUNDING = FUNDING_NONE


AI_STATEMENT = ("A large language model (Claude, Anthropic, USA) was used to write and revise the analysis code and to draft and "
                "edit the text of the manuscript under the authors' direction. The authors reviewed all code, results and text and "
                "take full responsibility for them.")


def _acknowledgments(doc):
    h(doc, "Acknowledgments", 1)
    para(doc, FUNDING, size=10)
    para(doc, "Conflict of interest. The authors declare no conflict of interest.", size=10)
    para(doc, f"Data accessibility. The analysis code is publicly available at {CODE_URL}. Raw sEMG recordings and acquisition logs are "
              "human-subject data, available from the corresponding author on reasonable request subject to ethics approval.", size=10)
    para(doc, "Author contributions. Alessia Riente: conception and design, data acquisition, analysis, drafting. Stefano Capezzone and "
              "Rosita Esposito: acquisition system, software, data curation. Marco De Spirito: resources, supervision, critical revision. "
              "Giuseppe Maulucci: conception and design, methodology, analysis, supervision, critical revision. All authors approved the "
              "final version and agree to be accountable for the work.", size=10)
    para(doc, "Ethics. Approved by the Ethics Committee of Università Cattolica del Sacro Cuore (ID 3147); all participants gave written "
              "informed consent.", size=10)


def build_title_page(doc, N):
    _title_block(doc)
    para(doc, f"Keywords: {KEYWORDS}", size=10)
    para(doc, f"Word count: abstract {N['abstract_words']}; main text {N['main_words']} (excluding abstract, references, tables and "
              f"legends); {len(cite.order)} references; two tables; four figures; Supporting Information S1-S19.", size=10)
    _acknowledgments(doc)
    return doc


COVER_DATE = "2 December 2026"


def build_cover_letter(doc, N):
    para(doc, f"Rome, {COVER_DATE}")
    para(doc, "To the Editor-in-Chief, Journal of Oral Rehabilitation")
    para(doc, "Dear Editor,")
    para(doc, f"Please consider the enclosed original research article, \"{TITLE}\", for publication in the Journal of Oral Rehabilitation.")
    para(doc, "Chewing and swallowing are coupled stages of eating. The number of chewing cycles before a swallow, the "
              "swallowing threshold, is a classical measure in oral rehabilitation. Imaging studies with few participants have "
              f"described how a swallow changes the chewing rhythm. We recorded {N['n_cohort']} adults with a wearable masseter "
              "surface electromyography sensor while they ate a food sample and signalled their swallows. The interval that "
              f"contained a signal lasted {N['sr_iv0']} times a typical interval, and the next chewing cycle was weaker, as "
              "after any long interval. Signals clustered about a second after the end of a chewing bout. We tested these "
              f"features again in a separate confirmation session of {N['cs_n']} volunteers, with every parameter fixed and "
              "the tests written down in advance. The longer interval met the pre-specified criterion but did not survive "
              "the adjustment for two tests, the weaker next cycle was confirmed, and a prolonged masseter closure seen in "
              "the cohort was not confirmed. The number of chewing cycles per signalled swallow was almost identical in the "
              f"participants recorded twice (intraclass correlation {N['cs_rep_icc']}).")
    para(doc, "We think the work fits the Journal of Oral Rehabilitation because it measures the coordination of chewing and "
              "swallowing with a single wearable sensor of the type already used in masticatory research. The participants "
              "signalled the swallows, so the signals serve as a temporal reference, not as a gold standard. The manuscript "
              "discusses the limits of this reference, including a possible effect of the hand raise on chewing. The pipeline "
              "is public, and an automatic check compares every number in the manuscript with the analysis tables.")
    para(doc, "The manuscript is original, is not under consideration elsewhere, and has been approved by all authors. The study was "
              "approved by the Ethics Committee of Università Cattolica del Sacro Cuore (ID 3147) and all participants gave written "
              "informed consent. The authors declare no conflict of interest.")
    para(doc, "Thank you for considering our work.")
    para(doc, "Sincerely,")
    para(doc, "Giuseppe Maulucci, on behalf of all authors")
    return doc


STROBE_JOR = [
    ("1a", "Title and abstract", "Indicate the study design with a commonly used term in the title or the abstract", "Abstract, Methods ('cross-sectional study')"),
    ("1b", "Title and abstract", "Provide an informative and balanced summary of what was done and what was found", "Abstract"),
    ("2", "Background/rationale", "Explain the scientific background and rationale", "1. Introduction, paragraphs 1-3"),
    ("3", "Objectives", "State specific objectives, including any prespecified hypotheses", "1. Introduction, last paragraph; 2.5 (hypotheses H1-H3 specified in advance for the confirmation session)"),
    ("4", "Study design", "Present key elements of study design early in the paper", "2.1 Participants; 2.5 Confirmation session and pre-specified tests; Abstract, Methods"),
    ("5", "Setting", "Describe the setting, locations and relevant dates of recruitment and data collection", "2.1 Participants; Supporting Information S1, S2, S9"),
    ("6a", "Participants", "Give the eligibility criteria, and the sources and methods of selection of participants", "2.1 Participants (open to any volunteer; exclusions from the analysis); Supporting Information S1"),
    ("7", "Variables", "Clearly define all outcomes, exposures, predictors, potential confounders and effect modifiers", "2.3-2.6; Figure 1c; Table 1 (oral status)"),
    ("8", "Data sources/measurement", "For each variable of interest, give sources of data and details of methods of assessment", "2.2 Recording system and protocol; 2.3-2.4; Supporting Information S2, S3, S5"),
    ("9", "Bias", "Describe any efforts to address potential sources of bias", "2.4 (comparisons within participants; random-time reference; chance model for the bout ends); 2.5 (tests specified in advance, run once); 4. Discussion, limitations"),
    ("10", "Study size", "Explain how the study size was arrived at", "2.1 Participants (no a priori calculation; all eligible recordings and all recordings of the confirmation session analysed)"),
    ("11", "Quantitative variables", "Explain how quantitative variables were handled in the analyses", "2.3; 2.4 (normalisation within each recording); 2.7"),
    ("12a", "Statistical methods", "Describe all statistical methods, including those used to control for confounding", "2.4; 2.5; 2.7"),
    ("12b", "Statistical methods", "Describe any methods used to examine subgroups and interactions", "2.4 (questionnaire subgroups and dental status, exploratory); Supporting Information S8"),
    ("12c", "Statistical methods", "Explain how missing data were addressed", "2.1; Supporting Information S1 (no imputation, available-case analyses); Table 1 (n per variable)"),
    ("12d", "Statistical methods", "If applicable, describe analytical methods taking account of the sampling strategy", "Convenience sample, unweighted; the two recordings of a participant of the confirmation session pooled within participant (2.7)"),
    ("12e", "Statistical methods", "Describe any sensitivity analyses", "2.4 (random-time reference); Supporting Information S3, S5, S6, S7, S9"),
    ("13a", "Participants", "Report numbers of individuals at each stage of the study", "2.1; 3.3-3.4 (participants with eligible signals); Supporting Information S1, S9"),
    ("13b", "Participants", "Give reasons for non-participation at each stage", "2.1 (minors, recordings without a database record); 3.3-3.4 (participants without eligible signals)"),
    ("13c", "Participants", "Consider use of a flow diagram", "Supporting Information S1 (flow described in text)"),
    ("14a", "Descriptive data", "Give characteristics of study participants", "3.1; Table 1; Supporting Information S9 (recordings of the confirmation session)"),
    ("14b", "Descriptive data", "Indicate number of participants with missing data for each variable of interest", "Table 1 (column n)"),
    ("15", "Outcome data", "Report numbers of outcome events or summary measures", "3.2-3.5; Table 2"),
    ("16a", "Main results", "Give unadjusted estimates and, if applicable, confounder-adjusted estimates and their precision", "3.2-3.5; Table 2; Figures 2-4"),
    ("16b", "Main results", "Report category boundaries when continuous variables were categorised", "Not applicable"),
    ("16c", "Main results", "If relevant, consider translating estimates of relative risk into absolute risk", "3.6 (absolute probabilities); Supporting Information S6, S9"),
    ("17", "Other analyses", "Report other analyses done, e.g. subgroups, interactions and sensitivity analyses", "3.2-3.6; Supporting Information S5-S19"),
    ("18", "Key results", "Summarise key results with reference to study objectives", "4. Discussion, first paragraph"),
    ("19", "Limitations", "Discuss limitations, taking into account sources of potential bias or imprecision", "4. Discussion, limitations"),
    ("20", "Interpretation", "Give a cautious overall interpretation of results", "4. Discussion"),
    ("21", "Generalisability", "Discuss the generalisability (external validity) of the study results", "4. Discussion, limitations"),
    ("22", "Funding", "Give the source of funding and the role of the funders", "Acknowledgments, Funding"),
]


def build_strobe(doc):
    p = doc.add_paragraph(); r = p.add_run("STROBE checklist (cross-sectional studies)"); r.bold = True; r.font.size = Pt(13)
    para(doc, TITLE, italic=True, size=10)
    para(doc, "Items paraphrased from the STROBE statement (von Elm et al., Lancet 2007; doi:10.1016/S0140-6736(07)61602-X); "
              "locations refer to the numbered sections of the main text and to the Supporting Information.", size=10)
    add_table(doc, pd.DataFrame(STROBE_JOR, columns=["Item", "Topic", "Recommendation", "Where reported"]),
              ["Item", "Topic", "Recommendation", "Where reported"], bold_first=True)
    return doc


def build_graphical_toc(doc, N):
    txt = toc_summary(N)
    para(doc, TITLE, size=11)
    para(doc, AUTHORS, size=10)
    para(doc, txt, size=10)
    add_figure(doc, FIG / "fig_toc.png", 2.36)
    para(doc, f"({len(txt.split())} words; image 60 x 50 mm at 300 dpi)", italic=True, size=8)
    return doc


# ============================================================ build
def _build_si(doc, N):
    return build_supp(doc, N, order=SI_ORDER, renumber=SI_MAP,
                      new_sections={"after:4": _supp_swallow_rhythm, "after:14": _supp_burst_shape})


SI_MAP = {0: 5, 1: 1, 2: 2, 3: 3, 4: 4, 5: 6, 15: 7, 16: 8, 17: 9, 12: 10, 13: 11, 6: 12, 7: 13, 8: 14, 9: 15, 10: 16,
          11: 17, 14: 18}


def _supp_burst_shape(doc, N):
    """New SI section S19 (3 December 2026): the shape of the submental bursts (burst_shape.py, exploratory)."""
    import burst_shape as BSM
    h(doc, "S19. The shape of the submental bursts (exploratory)", 2)
    para(doc, "Question. Does the shape of a burst identify the swallow, as it does on command swallows? The analysis was "
              "added after the main analyses and run on the cohort only, because "
              "the confirmation session had already been viewed. The comparisons and the decision rule were written down "
              "before the results were seen (code: analysis/src/burst_shape.py).", size=10)
    para(doc, "Bursts. Peaks of the 0.11-s median-filtered submental envelope, divided by its 95th percentile inside the "
              f"bouts (prominence at least {BSM.PROM:.2f}, at least {BSM.DIST_S:g} s apart). For each burst: amplitude, duration "
              "(width at 10% of the prominence), half-width, rise and decay times, symmetry (rise time over rise plus decay "
              "time), area and number of sub-peaks of the submental burst, and the masseter at the submental peak, its mean "
              "and maximum over the burst and the ratio of the submental peak to the masseter.", size=10)
    para(doc, "Groups. After a bout end (from the end of the bout to 8 s after it, before the next bout): bursts followed by "
              f"a signalled swallow (a signal from {BSM.SIG_PRE:g} s before the peak to {BSM.SIG_POST:g} s after it) and bursts "
              f"with no signal within {BSM.FAR_END:g} s. Inside the bouts: chewing bursts with no signal within "
              f"{BSM.FAR_CHEW:g} s, and the largest burst from {BSM.CHEW_PRE:g} s before to {BSM.CHEW_POST:g} s after each "
              "signal that falls in a bout. Because choosing the largest burst in a window favours larger and longer bursts, "
              "the last group was also compared with the largest burst chosen by the same rule around random times inside "
              "the bouts (three per signal, at least 4 s from any signal; this control was added after the first comparison "
              "had been seen).", size=10)
    para(doc, "Comparisons. Logistic regression on the standardised features, five-fold cross-validation grouped by "
              "participant, out-of-fold area under the ROC curve (AUC) with a participant-bootstrap 95% interval, and the AUC "
              "of each feature alone. Decision rule for the primary comparison (a swallow burst after a bout end against any "
              "other burst), fixed in advance: AUC at least 0.75, the shape distinguishes the swallow; below 0.65, it does not; "
              "in between, partial. Before any result was seen, two further checks were added: a burst after a bout end "
              "differs from a chewing burst also because the masseter is silent there, so the primary comparison was repeated "
              "with the submental features alone, and the comparison specific to the swallow is the one between bursts after "
              "a bout end with and without a signal.", size=10)
    para(doc, f"Result. The primary comparison reached AUC {N['bs_c1']} ({N['bs_c1_lo']}-{N['bs_c1_hi']}), above the threshold of "
              f"the rule, and {N['bs_c1s']} with the submental features alone; the features that separated the groups were the "
              "masseter activity and the amplitude of the burst, not its duration, rise, decay or symmetry (Table S19b). The "
              f"comparison specific to the swallow gave AUC {N['bs_c3']} ({N['bs_c3_lo']}-{N['bs_c3_hi']}): a burst after a bout "
              "end with a signal had the same shape as one without a signal. The bursts after a bout end "
              "therefore differ from chewing bursts because chewing has stopped, not because they are swallows; some bursts "
              "without a signal may be unsignalled swallows, which the reference cannot tell. During chewing, the largest burst "
              f"around a signal was smaller and broader than the selection-matched control (AUC {N['bs_c4b']}, "
              f"{N['bs_c4b_lo']}-{N['bs_c4b_hi']}), in line with the slower and weaker cycles around the swallow (S5).", size=10)
    BS = N["BS"]
    lab = {"C1": "Swallow burst after a bout end vs any other burst (primary)",
           "C1s": "The same, submental features only",
           "C2": "Swallow burst after a bout end vs chewing bursts",
           "C3": "Swallow burst vs burst after a bout end without a signal (specific to the swallow)",
           "C3s": "The same, submental features only",
           "C4": "Largest burst around a signal during chewing vs chewing bursts",
           "C4b": "The same vs the largest burst around random times (selection-matched)"}
    rows = [(lab[k], f"{BS.loc[k, 'auc']:.2f} ({BS.loc[k, 'auc_lo']:.2f}-{BS.loc[k, 'auc_hi']:.2f})", str(int(BS.loc[k, 'n_pos'])),
             str(int(BS.loc[k, 'n_neg'])), str(int(BS.loc[k, 'n_participants_pos']))) for k in ("C1", "C1s", "C2", "C3", "C3s", "C4", "C4b")]
    add_table(doc, pd.DataFrame(rows, columns=["c", "a", "p", "n", "q"]),
              ["Comparison", "AUC (95% CI)", "Bursts in the first group", "Bursts in the second group",
               "Participants in the first group"], bold_first=True)
    caption(doc, "Table S19a.", "Cross-validated separation of the burst groups by their shape (logistic regression, five folds "
            "grouped by participant; participant-bootstrap 95% interval).")
    F = N["BSF"].pivot(index="feature", columns="comparison", values="auc")
    order = ["submental peak", "duration", "half-width", "rise time", "decay time", "symmetry", "area", "sub-peaks",
             "masseter at the peak", "masseter mean", "masseter maximum", "submental / masseter"]
    rows = [(f, f"{F.loc[f, 'C2']:.2f}", f"{F.loc[f, 'C3']:.2f}", f"{F.loc[f, 'C4b']:.2f}") for f in order]
    add_table(doc, pd.DataFrame(rows, columns=["f", "a", "b", "c"]),
              ["Feature", "Swallow burst vs chewing burst", "Swallow vs no signal, after a bout end",
               "During chewing, selection-matched"], bold_first=True)
    caption(doc, "Table S19b.", "AUC of each feature alone (0.5, no separation; above 0.5, larger values in the first group; "
            "below 0.5, smaller values).")
    add_figure(doc, FIG / "fig_burst_shape.png", 6.5)
    caption(doc, "Figure S19a.", "(a, b) Median submental and masseter envelopes aligned to the submental peak for chewing bursts, "
            "bursts after a bout end without a signal and bursts after a bout end with a signal (bands, "
            "interquartile range); (c) AUC of each feature alone; (d) ROC curves of the cross-validated models.")
    add_figure(doc, FIG / "fig_burst_examples.png", 6.5)
    caption(doc, "Figure S19b.", "Examples chosen at random with a fixed seed, one per recording: submental bursts after a "
            "bout end with a signal up to 3 s later (top), after a bout end without a signal (middle) and during chewing "
            "(bottom), aligned to the submental peak (masseter blue, submental orange, both divided by their 95th percentile "
            "inside the bouts); black lines, signals.")


SI_ORDER = [1, 2, 3, 4, 5, 15, 16, 17, 12, 13, 6, 7, 8, 9, 10, 11, 14]


def build():
    REPORT.mkdir(exist_ok=True)
    N = numbers()
    cite.order.clear()
    main = _doc(); build_main(main, N); N["main_words"] = _WORDS["main"]
    _references(main); _tables_section(main, N); _legends(main, N)
    main.save(str(REPORT / "JOR_Main_Text.docx"))
    si = _doc(); _build_si(si, N); si.save(str(REPORT / "JOR_Supporting_Information.docx"))
    tp = _doc(); build_title_page(tp, N); tp.save(str(REPORT / "JOR_Title_Page.docx"))
    cl = _doc(); build_cover_letter(cl, N); cl.save(str(REPORT / "JOR_Cover_Letter.docx"))
    gt = _doc(); build_graphical_toc(gt, N); gt.save(str(REPORT / "JOR_Graphical_TOC.docx"))
    sb = _doc(); build_strobe(sb); sb.save(str(REPORT / "JOR_STROBE_checklist.docx"))
    cite.order.clear(); N.pop("_tables", None)
    both = _doc(); build_main(both, N); _references(both); _tables_section(both, N); _legends(both, N)
    for fn in ("fig1_setup_pipeline.png", "fig2_swallow_cohort.png", "fig3_swallow_session.png", "fig4_cycles_per_swallow.png"):
        add_figure(both, FIG / fn, 6.5)
    both.add_page_break(); _build_si(both, N)
    out = REPORT / "Chewing_Swallowing_pipeline_EN.docx"; both.save(str(out))
    # Journal of Oral Rehabilitation, Original Research (author guidelines read on 1 December 2026): Introduction max 500
    # words, Discussion max 1500, no limit for Materials and Methods; abstract max 250; max 50 references; max 6 figures+tables
    print(f"      main text {N['main_words']} words (Introduction {N['intro_words']}, limit 500; Discussion "
          f"{N['discussion_words']}, limit 1500); abstract {N['abstract_words']} words (limit 250); "
          f"{len(cite.order)} references (limit 50); 2 tables + 4 figures (limit 6)")
    assert N["intro_words"] <= 500 and N["discussion_words"] <= 1500 and N["abstract_words"] <= 250 and len(cite.order) <= 50
    return out


if __name__ == "__main__":
    out = build()
    print("saved:", out.name)
