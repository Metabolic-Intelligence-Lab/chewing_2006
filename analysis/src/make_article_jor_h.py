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
    return N


_SMALL = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five", 6: "six", 7: "seven", 8: "eight", 9: "nine", 10: "ten",
          11: "eleven", 12: "twelve"}


def _word(n):
    """Small integers spelled out (used where a number opens a clause)."""
    return _SMALL.get(int(n), str(int(n)))


# ============================================================ text
TITLE = ("Chewing pauses mark swallows during eating: a masseter surface electromyography study with a "
         "confirmation session")
RUNNING_TITLE = "Chewing pauses mark swallows"   # 28 characters, no abbreviation
KEYWORDS = ("Electromyography; Mastication; Deglutition; Masseter Muscle; Feeding Behavior; "
            "Wearable Electronic Devices")   # six MeSH headings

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
    all_part = N["cs_be_above"] == N["cs_be_part"]
    return [
        ("Background", "Swallows are embedded in the masticatory sequence, but wearable chewing monitors do not report them."),
        ("Objectives", "To test whether pauses in the chewing rhythm recorded by a single masseter surface electromyography (sEMG) "
         "channel mark the swallows of eating."),
        ("Methods", f"In this cross-sectional study {N['n_cohort']} adults ate a food sample while a wearable recorded masseter sEMG, "
         "raising a hand at each swallow (the marks). Chewing cycles were counted as envelope peaks; pauses were bout ends (at "
         "least 3 s) and rhythm gaps (intervals longer than twice the median cycle interval), scored against the marks with a "
         f"circular-shift chance level. The analysis was repeated, with unchanged parameters, in a confirmation session of "
         f"{N['cs_n']} volunteers."),
        ("Results", f"Inside the bouts chewing slowed by {100 * (1 - float(N['rg_dip_ratio'])):.0f}% around the marks. A bout end had "
         f"a mark within 3 s in {N['pc_boutend_3_prec']}% of cases versus {N['pc_boutend_3_null']}% by chance, "
         + ("in every oral-health subgroup including denture wearers, " if N["sub_all_sig"] else "in most oral-health subgroups, ")
         + f"and in {N['cs_boutend_3_prec']}% versus {N['cs_boutend_3_null']}% in the confirmation session"
         + (f", in all {N['cs_be_part']} participants. " if all_part else ". ")
         + f"Bout ends and rhythm gaps together accounted for {N['rg_boutend_gaps_3_rec']}% of the marks (chance "
         f"{N['rg_boutend_gaps_3_nullrec']}%) and for {N['cs_boutend_gaps_3_rec']}% ({N['cs_boutend_gaps_3_nullrec']}%) in the "
         f"confirmation session. Chewing cycles per signalled swallow were reproducible between the two recordings of "
         f"{_word(N['cs_rep_n'])} participants (intraclass correlation {N['cs_rep_icc']}). A submental channel added little."),
        ("Conclusion", "Pauses of the chewing rhythm mark most signalled swallows, so a single masseter channel carries "
         "swallow-timing information."),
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
    all_part = N["cs_be_above"] == N["cs_be_part"]
    cs_ok = float(N["cs_boutend_3_p"].lstrip("<>")) < 0.05 and float(N["cs_boutend_enr_lo"]) > 1
    dip_pct = f"{100 * (1 - float(N['rg_dip_ratio'])):.0f}"

    # ---------- 1 Introduction ----------
    h(doc, "1. Introduction", 1)
    para_cited(doc,
        "In the process model of feeding, chewed food is transported to the oropharynx and accumulates there while chewing "
        f"continues, so that swallows are embedded in the masticatory sequence rather than appended to it{cite('hiiemae1999,palmer1992,matsuo2008')}. "
        f"A bite needs more than one swallow, the last of which, the terminal swallow, clears the residue{cite('okada2007')}. The number of "
        f"chewing cycles before swallowing, the swallowing threshold of prosthodontic research{cite('vanderbilt2011')}, depends on the "
        f"food and the individual{cite('pereira2016')} and is linked to eating rate, satiation and postprandial "
        f"metabolism{cite('robinson2014,zhu2013')} and to the screening of oropharyngeal dysphagia{cite('baijens2016')}.")
    para_cited(doc,
        f"Chewing is captured by surface electromyography (sEMG) of the jaw elevators{cite('castroflorio2008,po2011')} and by jaw-motion "
        f"wearables{cite('sazonov2008')}; we previously introduced a low-cost masseter sEMG device{cite('riente2023')} and applied it to "
        f"glucose homeostasis{cite('riente2024')} and trigeminal neuralgia{cite('riente2025')}. Swallowing is monitored with submental "
        f"sEMG, a composite of mylohyoid, digastric, geniohyoid and genioglossus activity{cite('palmerpm1999')}, with normative data and a "
        f"screening role in dysphagia{cite('vaiman2004,vaiman2009,crary2006,ertekin1996')}. Automatic sEMG swallow detectors, from "
        f"feature-based rules{cite('constantinescu2018')} and EMG-bioimpedance systems{cite('schultheiss2014')} to deep-learning "
        f"classifiers{cite('mercado2025,shin2024')}, and cervical auscultation and accelerometry{cite('dudik2015')} were validated on "
        "discrete command swallows, not during chewing; in multi-sensor dietary monitors swallow detection "
        f"has been the least precise task{cite('amft2008')}, and few wearables integrate oral processing and "
        f"swallowing{cite('inostroza2025')}.")
    para_cited(doc,
        "A swallow during feeding starts in the intercuspal phase of a masticatory cycle, with the jaw held "
        f"closed{cite('palmer1992,matsuo2008')}, so it should interrupt the chewing rhythm: briefly when chewing resumes, and for "
        "longer when the terminal swallow ends a chewing sequence. A masseter monitor records every chewing cycle and therefore "
        "every pause. We asked whether the pauses of the chewing rhythm on a single masseter channel, the ends of the masticatory "
        "bouts and the shorter gaps inside them, coincide with the swallows signalled by adults eating a food sample; whether the "
        "result holds, with unchanged parameters, in a separate confirmation session; how reproducible the number of chewing "
        "cycles per swallow is; and whether a submental channel, whose muscles also move the jaw and tongue in every chewing "
        f"cycle{cite('monaco2008')}, adds information.")

    # ---------- 2 Methods ----------
    N["intro_words"] = _WORDS["main"]
    h(doc, "2. Materials and methods", 1)
    h(doc, "2.1 Participants", 2)
    para_cited(doc,
        "Volunteers were enrolled at the Università Cattolica del Sacro Cuore in Rome in October 2025, in a project that also "
        "assessed body composition, handgrip strength and cardiorespiratory fitness (Supporting Information S2); participation was "
        "open to any volunteer. The study followed the Declaration of Helsinki, was approved by the Ethics Committee of Università "
        "Cattolica del Sacro Cuore (ID 3147) and all participants gave written informed consent. In all, "
        f"{N['n_recorded']} individuals were recorded once each; the analysis cohort comprised the {N['n_cohort']} adults with a record "
        f"in the study database (Table 1); the {N['n_minor']} participants younger than 18 years, whose mastication "
        f"changes with growth and dental development, and the {N['n_nometa']} recordings without a record were excluded from every "
        "participant-level analysis (Supporting Information S1). No sample size was calculated in advance; every eligible recording "
        f"was analysed. For the confirmation session, {N['cs_n']} adult volunteers "
        f"were recorded in November 2026, {_word(N['cs_two'])} of them twice in succession ({N['cs_rec']} recordings).")
    h(doc, "2.2 Recording system and protocol", 2)
    para_cited(doc,
        f"The device{cite('riente2023')} comprises two single-channel EMG amplifier modules with on-board rectification and low-pass "
        "filtering (Muscle Sensor v3, Advancer Technologies, USA), sampled every 10 ms by a microcontroller board (Nano 33 BLE, "
        f"Arduino, Italy) and stored with 1-s timestamps. Each channel uses three disposable adhesive surface "
        f"electrodes{cite('riente2023')}, over the left masseter (belly and lower end) or the submental "
        "region (midline and right lateral end), with the reference on the zygomatic arch (Figure 1a-b); the modules share the "
        "board ground. "
        f"Amplitudes are uncalibrated arbitrary units (a.u.), attenuated by subcutaneous tissue{cite('nordander2003')}, so "
        "intensities are relative. Participants sat still and ate a standardised food sample, a rice cake of about 9.5 g, "
        "as during a normal meal, raising a hand at each swallow; the operator pressed a key at each signalled swallow, "
        "logged with 1-s resolution (the marks). Participants often omitted the signal, so the marks undercount the swallows. "
        f"Recordings lasted {N['dur_min']}-{N['dur_max']} s (median {N['dur_med']} s; Supporting Information S2). The confirmation "
        "session used the same device, food sample and signalling.")
    h(doc, "2.3 Chewing cycles, bouts and pauses", 2)
    para_cited(doc,
        "Offline, the mean of the first 0.5 s was subtracted from each channel and negative values clipped. The masseter envelope was "
        "median-filtered (0.51 s) and thresholded at the 25th percentile of its active values; masticatory bouts were above-threshold "
        f"periods of at least 3 s separated by pauses of at least 3 s{cite('riente2023')} (Figure 1c; Supporting Information S4). "
        "Chewing cycles "
        "were counted as peaks of the 0.11-s median-filtered masseter envelope inside each bout (prominence at least 20% of the "
        "bout's 95th percentile, at least 0.35 s apart); the count was checked against the spectral peak of the envelope, against "
        "its two parameters and against the real-time count of the acquisition software, and replaces the run-based count of our "
        "earlier pipeline (Supporting Information S3). Two kinds of pause were taken from the masseter channel alone: bout ends, "
        "the long pauses that close a bout, and rhythm gaps, inter-cycle intervals longer than twice the recording's median "
        "interval, with their midpoint inside a bout and more than 1 s before its end (1.5, 2.5 and 3 times were tested for "
        "sensitivity; Supporting Information S15). The gap rule was defined on the cohort after the bout-end analysis and is "
        "exploratory there; the confirmation session tested both rules unchanged. Sequence metrics were bouts per recording, bout "
        "duration, cycles per bout, chewing frequency and chewing cycles per signalled swallow.")
    h(doc, "2.4 Pauses and the signalled swallows", 2)
    para_cited(doc,
        "The marks served as a concordance reference, never as a gold standard. Sample indices were "
        f"converted to time with each recording's effective sampling rate ({N['fs_min']}-{N['fs_max']} Hz) and compared with the "
        "marks in clock time. Each mark was classified as falling during a bout, inside a bout-end window "
        f"(the 'phase-end' window, 1 s before to 8 s after a bout end, where the terminal swallow is expected{cite('palmer1992,okada2007')}), "
        "or elsewhere. Bout ends, rhythm gaps and their union were scored as the fraction of events with a mark within 2, 3, 5 or "
        "10 s (a precision proxy, a lower bound because the marks undercount the swallows) and as the fraction of marks with an "
        "event within the same tolerance (marks recovered), against 1000 circular shifts of each recording's marks (enrichment = "
        "observed/chance), against a null restricted to the eating period, and after re-segmenting the bouts with pauses of 2 and "
        "4 s. The chewing rate around the marks lying at least 6 s inside a bout was "
        "compared with that around random times in the same bouts (participant bootstrap; Wilcoxon test). Concordance was "
        "recomputed within questionnaire subgroups, and sequence metrics were compared by dental status with an age-adjusted rank "
        "regression (exploratory; Supporting Information S16).")
    h(doc, "2.5 Confirmation session", 2)
    para_cited(doc,
        "In the confirmation session the same events were computed with every parameter unchanged and scored as above, within the "
        "interval logged by the operator, because the stored files ran on after the log was stopped (Supporting Information S17). "
        "Confidence intervals resampled participants, and the "
        "analysis was repeated on the first recording of each participant. The repeatability of the sequence metrics between the "
        "two recordings of a participant, made in one sitting, was summarised by the intraclass correlation (one-way random "
        "effects, single measurement).")
    h(doc, "2.6 Submental channel", 2)
    para_cited(doc,
        "The submental channel was examined in two ways (Supporting Information S5-S13). First, the laboratory's detector of "
        "phase-end submental events (PSEs), candidate peaks of the submental envelope retained inside a bout-end window and "
        "passing duration, amplitude, smoothness and masseter-context criteria that are fixed constants of the laboratory's "
        "script (Figure 1b), was scored like the pauses, together with its stages and with simpler amplitude rules; at each bout "
        "end we asked whether a PSE in the window raised the probability of a mark (Fisher's exact test and a generalised "
        "estimating equation clustered by participant). Second, the co-activation of the two channels inside the bouts was "
        "measured by their coherence and lag at the chewing frequency and by the cycle-by-cycle coupling of their amplitudes. "
        "PSE morphology and the coupling of chewing and submental intensities are in Supporting Information S14.")
    h(doc, "2.7 Statistics", 2)
    para_cited(doc,
        "Descriptives are median [interquartile range, IQR], correlations Spearman ρ and intervals 95% confidence "
        "intervals (CI). Analyses used Python 3.9 with fixed seeds; all "
        f"values were produced by the public pipeline ({CODE_URL}) and checked automatically against its tables.")
    # Journal of Oral Rehabilitation, author guidelines: the use of AI tools "must be described transparently and in detail
    # in the Methods section"
    h(doc, "2.8 Use of generative artificial intelligence", 2)
    para_cited(doc, AI_STATEMENT)

    # ---------- 3 Results ----------
    h(doc, "3. Results", 1)
    h(doc, "3.1 Cohort, chewing cycles and signalled swallows", 2)
    para_cited(doc,
        f"The cohort comprised {N['n_cohort']} adults ({N['women']} women, {N['men']} men; median age {N['age_med']} years, range "
        f"{N['age_min']}-{N['age_max']}); {N['n_dent']} wore dentures, {N['n_occl']} reported missing teeth or occlusion problems and "
        f"{N['n_right']} chewed mainly on the right (Table 1). Recordings contained {N['bouts']} masticatory bouts of {N['bout_dur']} s with "
        f"{N['cyc_per_bout']} chewing cycles each, {N['cyc_n']} cycles in total at {N['chew_freq']} Hz; the cycle rate matched the "
        f"spectral peak of the envelope ({N['welch_med']} Hz, ρ={N['cyc_welch_rho']}) and was stable to the detector parameters "
        f"(ρ≥{N['cycsens_min']}), whereas the run-based count of our earlier pipeline merged a median of {N['leg_ratio']} cycles "
        f"into one (Supporting Information S3). "
        f"The participants signalled {N['pe_marks']} swallows ({N['marks_per_min']} per minute, {N['pe_marks_per_end']} per bout end), "
        f"one every {N['cyc_per_mark']} chewing cycles.")
    _queue_table(N, cohort_table(N), ["Characteristic", "Median [IQR] or n (%)", "n"], "Table 1.",
                 "Cohort, oral status and masticatory sequence.",
                 "IQR, interquartile range; a.u., uncalibrated arbitrary units; n, participants with "
                 "the variable available. Oral status and swallowing difficulty were self-reported. Recording duration is "
                 "median [range]. Chewing cycles are masseter-envelope peaks; burst duration is measured between the 10% points of "
                 "each cycle. Signalled swallows (marks) undercount the swallows, so the cycles per signalled swallow overestimate "
                 "the cycles per swallow. The run-based counts of the earlier pipeline and the descriptors of the phase-end "
                 "submental events are in Supporting Information S3 and S14.")
    h(doc, "3.2 Chewing pauses and the signalled swallows", 2)
    para_cited(doc,
        f"Of the marks, {N['pe_inbout']}% fell during ongoing chewing, {N['pe_inwin']}% inside a bout-end window (the windows covered "
        f"{N['pe_win_time']}% of the recording time) and {N['pe_elsewhere']}% elsewhere (Figure 2a). "
        f"Inside the bouts, chewing slowed around the marks: from 1 s before to 2 s after a mark the rate was {N['rg_dip_m']} cycles "
        f"per second against {N['rg_dip_r']} around random times in the same bouts (ratio {N['rg_dip_ratio']}, 95% CI "
        f"{N['rg_dip_lo']}-{N['rg_dip_hi']}; lower in {N['rg_dip_subj']}% of {N['rg_prof_subj']} participants, {P(N['rg_dip_p'])}; "
        f"Figure 2d). The in-window marks followed the bout "
        f"end by {N['pe_off_med']} s (median; IQR {N['pe_off_q1']} to {N['pe_off_q3']} s; {N['pe_le0']}% at or before the bout end), and "
        f"{N['pe_ends_mark']}% of the {N['pe_ends']} bout ends had a mark in their window. The bout-end marker had a mark within 3 s in {N['pc_boutend_3_prec']}% of cases against {N['pc_boutend_3_null']}% by chance "
        f"(×{N['pc_boutend_3_enr']}, {P(N['pc_boutend_3_p'])}) and within 10 s in {N['pc_boutend_10_prec']}% against "
        f"{N['pc_boutend_10_null']}% (×{N['pc_boutend_10_enr']}), recovering {N['pc_boutend_3_rec']}% and {N['pc_boutend_10_rec']}% of all "
        f"marks (Figure 2b-c, Table 2). The {N['rg_ngaps']} rhythm gaps ({N['rg_per_min']} per minute of chewing, in {N['rg_subj']} participants; median "
        f"{N['rg_gap_s']} s) had a mark within 3 s in {N['rg_gaps_3_prec']}% of cases against {N['rg_gaps_3_null']}% by chance "
        f"(×{N['rg_gaps_3_enr']}, {P(N['rg_gaps_3_p'])}) and recovered {N['rg_gaps_3_rec']}% of the marks; with the bout ends they "
        f"recovered {N['rg_boutend_gaps_3_rec']}% against {N['rg_boutend_gaps_3_nullrec']}% by chance. The enrichment of the bout "
        f"ends was ×{N['pe_eat_boutend_3_enr']} against the eating-period null, "
        f"×{N['pause_enr_lo']}-{N['pause_enr_hi']} with pauses of 2-4 s and ×{N['sub_be_lo']}-{N['sub_be_hi']} within every "
        f"questionnaire subgroup (all p≤{N['sub_be_pmax']}), including denture wearers and right-side chewers "
        f"(Supporting Information S16); that of the gaps was ×{N['rg_eat_gaps_3_enr']} against the eating-period null, "
        f"×{N['rg_sens_lo']}-{N['rg_sens_hi']} for "
        f"thresholds of 1.5-3 times the median interval and ×{N['sub_gap_lo']}-{N['sub_gap_hi']} within the subgroups.")
    h(doc, "3.3 Confirmation session", 2)
    CSK = N["CSK"]; kg = CSK[(CSK.tol_s == 3.0) & (CSK.detector == "gaps")]; k_ns = kg[kg.p_value >= 0.05]
    k_txt = ("" if not len(k_ns) else
             "; with gap thresholds of " + " and ".join(f"{v:g}" for v in k_ns.k) + " times the median interval the gaps alone "
             "were not above chance")
    para_cited(doc,
        f"In the confirmation session ({N['cs_n']} participants, {N['cs_rec']} recordings, {N['cs_marks']} marks; Figure 3) a bout end had a "
        f"mark within 3 s in {N['cs_boutend_3_prec']}% of cases against {N['cs_boutend_3_null']}% by chance "
        f"(×{N['cs_boutend_3_enr']}; 95% CI {N['cs_boutend_enr_lo']}-{N['cs_boutend_enr_hi']}), above chance in "
        + (f"all {N['cs_be_part']} participants" if all_part else f"{N['cs_be_above']} of {N['cs_be_part']} participants")
        + f"; the enrichment was ×{N['cs_first_enr']} on the first recordings alone and ×{N['cs_second_enr']} on the "
        f"{_word(N['cs_second_rec'])} second recordings ({P(N['cs_second_p'])}). Rhythm gaps had a mark within 3 s in {N['cs_gaps_3_prec']}% "
        f"against {N['cs_gaps_3_null']}% (×{N['cs_gaps_3_enr']}; {N['cs_gaps_enr_lo']}-{N['cs_gaps_enr_hi']}), and bout ends and gaps "
        f"together recovered {N['cs_boutend_gaps_3_rec']}% of the marks ({N['cs_boutend_gaps_rec_lo']}-{N['cs_boutend_gaps_rec_hi']}%) "
        f"against {N['cs_boutend_gaps_3_nullrec']}% by chance (Table 2). The enrichment of the bout ends was "
        f"×{N['cs_pause_lo']}-{N['cs_pause_hi']} with pauses of 2-4 s{k_txt} (Supporting Information S17).")
    h(doc, "3.4 Chewing cycles per swallow", 2)
    para_cited(doc,
        f"Table 3 gives the sequence metrics in the two samples and their repeatability in the {_word(N['cs_rep_n'])} participants "
        f"recorded twice. Between the two recordings the chewing cycles per signalled swallow differed by {N['cs_rep_mad']}% "
        f"(median) and had an intraclass correlation of {N['cs_rep_icc']} (95% CI {N['cs_rep_lo']}-{N['cs_rep_hi']}), against "
        f"{N['cs_rep_cpb_icc']} for the cycles per bout and {N['cs_rep_bd_icc']} for the bout duration, which depend on the 3-s "
        f"pause. The cycles per bout, which need no signal, followed the cycles per signalled swallow only in part "
        f"(ρ={N['cpb_cpm_rho']} in the cohort, {N['cs_cpb_cpm_rho']} in the confirmation session). In the cohort denture wearers "
        + ("tended to chew" if float(N["dent_cpb_p"].lstrip("<>")) >= 0.05 else "chewed")
        + f" more cycles per bout ({N['dent_cpb_y']} against {N['dent_cpb_n']}), "
        + ("a difference that was not significant" if float(N["dent_cpb_p"].lstrip("<>")) >= 0.05
           else ("a difference that did not survive adjustment for their older age" if float(N["dent_cpb_padj"].lstrip("<>")) >= 0.05
                 else "a difference that held after adjustment for their older age"))
        + ("; the cycles per signalled swallow did not differ by dental status or swallowing difficulty "
           f"(all p>{N['cpm_dental_minp']}; dentures {N['cpm_dental_prosthesis_y']} against {N['cpm_dental_prosthesis_n']})"
           if not N["cpm_dental_sig"] else
           "; the cycles per signalled swallow differed in at least one comparison by dental status or swallowing difficulty")
        + " (Supporting Information S16).")
    h(doc, "3.5 The submental channel", 2)
    para_cited(doc,
        f"Inside the bouts the submental envelope was locked to the masseter at zero lag (coherence {N['xt_coh']} at the chewing "
        f"frequency; lag {N['xt_lag']} ms, within ±50 ms in {N['xt_lag50']}% of participants), with loosely coupled amplitudes "
        f"(within-participant ρ={N['xt_r']}); the confirmation session gave the same picture (coherence {N['csx_coh']}, lag "
        f"{N['csx_lag']} ms; Supporting Information S12, S17). The PSE detector had a mark within 3 s in {N['rg_pse_3_prec']}% of "
        f"cases against {N['rg_pse_3_null']}% by chance (×{N['rg_pse_3_enr']}) in the cohort and in {N['cs_pse_3_prec']}% against "
        f"{N['cs_pse_3_null']}% (×{N['cs_pse_3_enr']}) in the confirmation session, and recovered {N['rg_pse_3_rec']}% and "
        f"{N['cs_pse_3_rec']}% of the marks, fewer than the bout ends on which it is gated (Table 2); no submental rule without the "
        f"bout-end window exceeded ×{N['abl_nowin_max_enr']} (Supporting Information S8). At the bout ends a PSE in the window "
        f"raised the probability of a mark from {N['tt_pse_p0']}% to {N['tt_pse_p1']}% in the cohort (Fisher {P(N['tt_pse_p'])}, "
        f"clustered {P(N['tt_pse_gee_p'])}) and from {N['cst_pse_p0']}% to {N['cst_pse_p1']}% in the confirmation session "
        f"({P(N['cst_pse_p'])} and {P(N['cst_pse_gee_p'])}).")
    _queue_table(N, pause_table(N), ["Event set", "Events", "Events/min", "Precision proxy %", "Chance %", "Enrichment",
                 "Marks recovered %"], "Table 2.",
                 "Chewing pauses on the masseter channel and the two-channel PSE detector scored against the marks within 3 s, in "
                 "the cohort and in the confirmation session.",
                 _table2_footnote_jor(N))
    _queue_table(N, sequence_table(N), ["Metric", f"Cohort (n={N['n_cohort']}), median [IQR]",
                 f"Confirmation session (n={N['cs_n']}), median [IQR]", f"ICC (95% CI), n={N['cs_rep_n']}",
                 "Median absolute difference, %"], "Table 3.",
                 "Masticatory sequence metrics in the cohort and in the confirmation session, and their repeatability between the "
                 "two recordings of the same participant.",
                 "IQR, interquartile range; ICC, intraclass correlation (one-way random effects, single measurement) between the "
                 f"first and second recording of the {_word(N['cs_rep_n'])} participants recorded twice, with its F-based 95% "
                 "confidence interval (CI); the two recordings were made in succession in one sitting, so this is repeatability "
                 "within a session. The median absolute difference is given as a percentage of the mean of the two recordings. "
                 "Confirmation session: one value per participant, the median of the participant's recordings, within the logged "
                 "interval. Signalled swallows (marks) undercount the swallows in the cohort.")

    # ---------- 4 Discussion ----------
    _before_discussion = _WORDS["main"]
    h(doc, "4. Discussion", 1)
    para_cited(doc,
        "In adults eating a solid food, the swallows that they signalled fell far more often than chance in the pauses of the "
        "masticatory rhythm recorded from a single masseter channel. Two kinds of pause carried this information. The end of a "
        "masticatory bout, the long pause that closes a train of chewing cycles, had a signalled swallow within 3 s "
        f"{_times(N['pc_boutend_3_enr'])} as often as expected by chance, "
        + ("in every oral-health subgroup" if N["sub_all_sig"] else "in most oral-health subgroups")
        + ((" and, with all parameters fixed in advance, in a separate confirmation session"
            + (" and in each of its participants" if all_part else "")) if cs_ok else "")
        + "; the shorter gaps that interrupt the rhythm inside a bout coincided with the swallows signalled while chewing "
        f"continued. Together the two kinds of pause accounted for {N['rg_boutend_gaps_3_rec']}% and "
        f"{N['cs_boutend_gaps_3_rec']}% of the signalled swallows in the two samples, against "
        f"{N['rg_boutend_gaps_3_nullrec']}% and {N['cs_boutend_gaps_3_nullrec']}% expected by chance. Because many swallows "
        "went unsignalled, these figures measure agreement with a partial reference rather than detection accuracy, a "
        "distinction on which the interpretation below depends.")
    para_cited(doc,
        "This pattern is what current knowledge of the coordination between mastication and swallowing would predict. The two "
        "behaviours are generated by distinct brainstem networks: a masticatory central pattern generator whose rhythm is "
        f"continuously shaped by oral sensory feedback{cite('lund1991')}, and a swallowing network that, once triggered by "
        f"sensory input from the bolus{cite('steele2010')}, runs a stereotyped sequence lasting well under a second and "
        f"coordinated with mastication and breathing{cite('dodds1990,jean2001')}. In the process model of feeding, solid food is "
        "reduced and moistened over successive cycles while portions of it are propelled into the oropharynx, where the bolus "
        f"accumulates, sometimes for several seconds, before the swallow is triggered{cite('hiiemae1999,saitoh2007')}. Swallows "
        "therefore occur in two situations: within the masticatory sequence, where a swallow begins in the intercuspal phase of "
        f"a cycle, with the jaw held closed, and prolongs that cycle{cite('palmer1992,matsuo2008')}, and at its end, as the "
        f"terminal swallow that clears the mouth{cite('okada2007')}. The two kinds of pause correspond to these situations: "
        f"{N['pe_inbout']}% of the signalled swallows occurred while chewing continued, around which the chewing rate fell by "
        f"{dip_pct}%, and most of the others followed the end of a bout by about a second (median {N['pe_off_med']} s), a lag "
        "that includes the hand raise and its logging. Seen from a jaw-closing muscle, a swallow is thus expected to appear "
        "less as an event of its own than as an interruption of the chewing rhythm, and it is this interruption that the "
        "analysis exploits.")
    para_cited(doc,
        "Two properties of the reference limit how far this interpretation can be taken. The reference is incomplete and "
        "temporally coarse: participants signalled only some of their swallows, and one operator logged each signal with a "
        "resolution of one second after a variable reaction time. A pause followed by an unsignalled swallow is scored as a "
        "false event, so every precision figure is a lower bound, and the latency of the signal blurs any timing finer than a "
        "few seconds; agreement was therefore measured against a chance level derived from each participant's own marks rather "
        "than as sensitivity and specificity. Signalling might also interrupt chewing: raising a hand is a voluntary act that "
        "could pause the jaw, so that some pauses would be produced by the reference rather than by the swallow. Pauses of both "
        "kinds also occurred without a signal, so the gesture cannot be their only source, but only a protocol with an "
        "instrumental reference and no signalling can separate the two. Self-reported swallowing is nevertheless the "
        "traditional reference of studies of the swallowing threshold, in which participants chew a test food until they feel "
        f"the urge to swallow{cite('prinz1995,fontijn2004')}, and it remains the most practical reference outside the "
        "radiology suite.")
    para_cited(doc,
        f"Automatic monitoring of swallowing has relied on sensors on the neck: microphones and accelerometers{cite('dudik2015')}, "
        f"bioimpedance combined with surface EMG{cite('schultheiss2014')} and submental EMG{cite('constantinescu2018,mercado2025')}. "
        f"Dietary monitors have paired such sensors with chewing sensors{cite('amft2008,sazonov2008')}, and chewing itself has "
        f"been tracked with EMG of the jaw elevators{cite('castroflorio2008,po2011')} and with wearable strain or piezoelectric "
        f"sensors that already segment it into bouts{cite('farooq2017,inostroza2025')}. Detectors reach sensitivities above 90% "
        f"on command swallows{cite('constantinescu2018,schultheiss2014,mercado2025')}, but perform worse during eating, when the "
        f"same muscles are engaged by mastication{cite('amft2008')}. The present findings point to a complementary route: a "
        "sensor placed for chewing already carries the timing of most swallows, because the swallow reorganises the chewing "
        "rhythm. This information is coarser than that of a dedicated neck sensor, since it places swallows at pauses within a "
        "few seconds and does not by itself count them, but it costs the wearer nothing and could serve as a temporal prior "
        "for multimodal monitors.")
    para_cited(doc,
        "For oral rehabilitation, the interest of locating swallows lies in the masticatory sequence that they delimit. The "
        "number of chewing cycles before a swallow depends on the food and on the individual: healthy subjects adapt the "
        "duration of chewing to food hardness and to individual factors such as age and dentition, so that the bolus is "
        f"swallowed when its particle size and cohesion reach a threshold{cite('prinz1995,peyron2004,mishellany2006,woda2006')}. "
        "This swallowing threshold has been used to characterise masticatory function in dentate subjects and in denture "
        f"wearers, whose masticatory performance is markedly lower{cite('fontijn2000,fontijn2004,vanderbilt2011')}, and the "
        "amount of chewing per swallow is linked to eating rate, satiation and postprandial "
        f"metabolism{cite('zhu2013,robinson2014,pereira2016,riente2024')}. Here the number of chewing cycles per signalled "
        "swallow, counted automatically, was almost identical between successive recordings of the same participant "
        f"(intraclass correlation {N['cs_rep_icc']}), in keeping with the high intra-individual reproducibility of chewing "
        f"behaviour{cite('lassauzay2000')}, whereas the metrics that rely on the bouts alone were less reproducible. "
        + ("These quantities did not differ by self-reported dental status once age was taken into account. With a single "
           "brittle food, self-reported status and a design not powered for subgroups, this says more about the sensitivity of "
           "the present study than about the effect of dentition, and the clinical value of the metrics remains to be "
           "established in patient groups."
           if (not N["cpm_dental_sig"]) and float(N["dent_cpb_padj"].lstrip("<>")) >= 0.05
           else "Whether these quantities discriminate clinical states remains to be established in patient groups."))
    para_cited(doc,
        "The submental channel added little to this picture. Surface EMG under the chin records the suprahyoid muscles, whose "
        f"activity during swallowing is well characterised on command swallows{cite('palmerpm1999,vaiman2004,crary2006,stepp2012')}, "
        "but the same muscles open the jaw and position the tongue and hyoid in every masticatory "
        f"cycle{cite('matsuo2008')}, and during chewing the submental envelope was locked to the masseter at zero lag "
        "(Supporting Information S12). This is the signature either of co-contraction or of crosstalk volume-conducted from "
        f"the masseter{cite('winter1994')}, which a set-up whose modules share a ground and deliver only a rectified envelope "
        "cannot distinguish. Whatever its source, no amplitude rule separated swallows from chewing, the detector of phase-end "
        f"submental events recovered fewer marks than the bout ends alone, and {_pse_both_samples(N)}. Recording the raw "
        "signal, with a submental electrode pair placed symmetrically under the chin, would be needed to establish whether "
        "this channel adds swallow-specific information during eating.")
    para_cited(doc,
        "Counting chewing cycles as envelope peaks also corrected a limitation of our earlier pipeline, which counted runs of "
        "activity rather than cycles: chewing time, work and work rate integrate the envelope and are unaffected, so the "
        f"findings that rest on them{cite('riente2024,riente2025')} stand, whereas the number of chews and the cycle time should "
        "be re-derived with the peak-based count (Supporting Information S3).")
    para_cited(doc,
        f"The study has strengths that bear on the credibility of its central result: a cohort of {N['n_cohort']} adults "
        "recorded with a standardised protocol, a pipeline in which every number of the text is produced by public code and "
        "checked automatically, and a confirmation session analysed with parameters fixed in advance. Its limitations define "
        "what cannot be concluded. Because the reference is a swallow signalled by the participant and logged by a single "
        "unblinded operator, the study establishes concordance, not accuracy; the confirmation session shares that reference "
        "and was small. The rhythm-gap rule was defined on the cohort after the bout-end analysis, and in the confirmation "
        "session its enrichment depended on the threshold. A single dry food was eaten, whereas chewing and swallowing vary "
        f"with food consistency{cite('hiiemae1996')}, so meals with other textures, liquids and conversation remain untested; and "
        "only the left masseter was recorded, which may miss chewing confined to the opposite side. The data therefore do not "
        "show that masseter pauses detect swallows with a known sensitivity, nor that they would do so in oropharyngeal "
        "dysphagia, in which piecemeal deglutition and residue alter the relation between chewing and "
        f"swallowing{cite('ertekin1996,baijens2016')}.")
    para_cited(doc,
        "The decisive test is a protocol in which swallows are timed instrumentally, by videofluoroscopy, fibreoptic endoscopy "
        f"or validated cervical sensing{cite('dudik2015')}, without signalling, across foods of different texture and in "
        "clinical populations. If the association survives that test, swallow timing could be added at no extra cost to the "
        "chewing monitors already used in research on mastication and eating behaviour.")
    N["discussion_words"] = _WORDS["main"] - _before_discussion
    h(doc, "5. Conclusion", 1)
    para_cited(doc,
        "The pauses of the chewing rhythm recorded by a single masseter sEMG channel, bout ends and rhythm gaps, "
        "marked most of the swallows signalled during eating, in a cohort and in a confirmation session with unchanged "
        "parameters, so a chewing monitor already carries swallow-timing information.")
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
def cohort_table(N):
    """Table 1; the n column gives the participants contributing to each row (STROBE item 14b)."""
    demo, dvs, PSUB = N["demo"], N["dvs"], N["PSUB"]

    def nn(x):
        return str(int(pd.to_numeric(x, errors="coerce").notna().sum()))
    rows = [("Participants, n", str(len(demo)), str(len(demo))),
            ("Gender (self-reported), women / men", f"{N['women']} / {N['men']}", str(N["women"] + N["men"])),
            ("Age, years", _iqr(demo.age, 0), nn(demo.age)), ("Height, cm", N["height"], nn(demo.height_cm)),
            ("Weight, kg", N["weight"], nn(demo.weight_kg)),
            ("Body mass index, kg/m2", N["bmi"], nn(demo.bmi)), ("Body fat, %", N["fat"], nn(demo.fat_pct)),
            ("Dentures, n (%)", f"{N['n_dent']} ({100 * N['n_dent'] / max(1, N['n_dent_ans']):.0f}%)", str(N["n_dent_ans"])),
            ("Missing teeth or occlusion problem, n (%)", f"{N['n_occl']} ({100 * N['n_occl'] / max(1, N['n_occl_ans']):.0f}%)", str(N["n_occl_ans"])),
            ("Preferred chewing side, right / left / both, n", f"{N['n_right']} / {N['n_left']} / {N['n_both']}", str(N["n_side"])),
            _dysphagia_row(demo),
            ("Recording duration, s", f"{N['dur_med']} [{N['dur_min']}-{N['dur_max']}] (median [range])", str(len(demo))),
            ("Masticatory bouts per recording, n", N["bouts"], nn(demo.bout_n)),
            ("Bout duration, s", N["bout_dur"], nn(demo.bout_dur_s)),
            ("First bout duration (time to the first pause), s", N["first_bout"], nn(demo.first_bout_s)),
            ("Chewing cycles per recording, n", N["cyc_n"], nn(demo.chew_n)),
            ("Chewing cycles per bout, n", N["cyc_per_bout"], nn(demo.cycles_per_bout)),
            ("Chewing cycles in the first bout, n", N["cyc_first_bout"], nn(demo.cycles_first_bout)),
            ("Chewing frequency, Hz", N["chew_freq"], nn(demo.chew_freq_hz)),
            ("Chewing burst duration (10% to 10%), s", N["cyc_dur"], nn(demo.chew_tcyc_s)),
            ("Chewing time, s", N["chew_active"], nn(demo.chew_active_s)),
            ("Chewing work rate, a.u.", N["chew_wr"], nn(demo.chew_work_rate)),
            ("Signalled swallows (marks) per recording, n", _iqr(PSUB.n_marks, 0), nn(PSUB.n_marks)),
            ("Signalled swallows per minute, n", N["marks_min_iqr"], nn(N["SEQC"].marks_per_min)),
            ("Chewing cycles per signalled swallow, n", N["cyc_per_mark"], nn(N["SEQC"].cycles_per_mark)),
            ("Bout ends followed by a mark, fraction", _iqr(PSUB.frac_bout_ends_with_mark, 2), nn(PSUB.frac_bout_ends_with_mark))]
    return pd.DataFrame(rows, columns=["Characteristic", "Value", "n"])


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
    caption(doc, "Figure 1.", "Recording set-up, processing pipeline and extracted variables. (a) Electrode placement (schematic): "
            "masseter channel on the left cheek and submental channel under the chin, each with a reference electrode on the "
            "zygomatic arch. (b) Signal chain from the electrodes to the stored envelopes, and the offline stages: masticatory bouts, "
            "chewing cycles and rhythm gaps on the masseter channel, phase-end submental events (PSEs) on the submental channel. "
            "(c) The variables extracted from the masseter envelope, drawn on a synthetic envelope (not real data): chewing cycles "
            "(dots, envelope peaks) and the inter-cycle interval, whose median gives the chewing frequency; masticatory bouts (green "
            "bars) with their duration and number of cycles; bout ends (green lines), the long pauses of at least 3 s that close a "
            "bout; rhythm gaps (teal), inter-cycle intervals longer than twice the median; and the marks (black ticks), the swallows "
            "signalled by the participant, matched to a pause when they fall within 3 s of it. The box lists the variables, the key "
            "ones in bold. A real recording with every detected event, including the submental channel, is shown in Supporting "
            "Information Figure S6.")
    caption(doc, "Figure 2.", "Chewing pauses and the signalled swallows in the cohort. (a) Offset of every mark to the nearest "
            "bout end (pooled over recordings); the bout-end window is shaded. (b) Precision proxy, the percentage of events with a "
            "mark within the tolerance, for the bout ends, the rhythm gaps and the two-channel PSE detector; dotted lines with open "
            "markers give the circular-shift chance level. (c) Percentage of marks with an event within the tolerance for the bout "
            "ends, for the bout ends and rhythm gaps together and for the PSE detector, with chance (dotted). (d) Chewing rate in "
            "0.5-s bins around the marks lying at least 6 s inside a bout (teal; band, 95% participant-bootstrap interval) and around "
            "random times inside the same bouts (grey).")
    caption(doc, "Figure 3.", "Confirmation session, with the parameters of the cohort. (a) A recording: masseter (blue) and "
            "submental (orange) envelopes, masticatory bouts and their ends (green), bout-end windows (yellow), chewing cycles "
            "(dots), rhythm gaps (teal bars), PSEs (red) and marks (black ticks). (b) Precision proxy and (c) marks with an event "
            "within the tolerance, with the circular-shift chance level inside the logged interval (dotted). (d) Enrichment over "
            "chance within 3 s in the cohort and in the confirmation session (95% participant-bootstrap intervals). (e) Bout ends "
            "with a mark within 3 s by participant, with the chance level of that participant; the numbers are the bout ends of the "
            "participant.")


# ============================================================ supporting information
def build_supp(doc, N, header="Supporting Information", title=None, cycle_fig_in_main=None, extended=True):
    """Supporting Information S1-S17. header/title let other journal formats reuse it
    (e.g. 'Additional file 1' for JNER); cycle_fig_in_main names the main-text figure
    that shows the cycle-detector panels, in which case Figure S3 is not repeated.
    extended=False keeps the S1-S14 content of revision e (the parked JNER package):
    no undercount note, dashboard counts, coupling in S14, rhythm gaps or subgroups."""
    from sensitivity import DEG_DEFAULTS, PHASE_DEFAULTS
    p = doc.add_paragraph(); r = p.add_run(header); r.bold = True; r.font.size = Pt(14); p.alignment = CENTER
    para(doc, title or TITLE, italic=True, align=CENTER, size=10)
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
                "inside bouts, one value per participant (positive: submental after masseter). (c) Cycle-by-cycle amplitude coupling, "
                "the within-participant Spearman correlation between the masseter peak of each cycle and the submental maximum within "
                "±0.1 s. (d) Precision proxy within 3 s for the bout-end marker, each stage of the PSE detector and the submental "
                "rules without the window (bars) against chance (markers), with the percentage of marks recovered (S8). (e) Percentage "
                "of bout ends followed by a mark in the window when a PSE, or any submental candidate, is present or absent in the "
                "window (Wilson 95% intervals; Fisher's exact test and a generalised estimating equation clustered by participant; S5).")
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
    # S14 morphology, mixed models, zero-PSE
    h(doc, "S14. PSE morphology, chewing-submental coupling, within-episode dynamics and zero-PSE participants" if extended
      else "S14. PSE morphology, mixed models and zero-PSE participants", 2)
    if extended:
        para(doc, f"Sequence metrics and coupling (moved from the main text). The first bout lasted {N['first_bout']} s and held "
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
        _supp_rhythm_gaps(doc, N)
        _supp_subgroups(doc, N)
        _supp_confirmation(doc, N)
    return doc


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
    para(doc, f"Participants and protocol. {_word(N['cs_n']).capitalize()} adult volunteers were recorded between {dates} "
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
    para(doc, "The session is illustrated in Figure 3 of the main text.", size=10)


# ============================================================ title block, acknowledgments
AUTHORS = "Alessia Riente1,2, Stefano Capezzone3, Rosita Esposito3, Marco De Spirito1,2, Giuseppe Maulucci1,2,*"
AFFILIATIONS = [
    "1 Metabolic Intelligence Lab, Department of Neuroscience, Università Cattolica del Sacro Cuore, Rome, Italy",
    "2 UOC Fisica per le Scienze della Vita, Fondazione Policlinico Universitario 'A. Gemelli' IRCCS, Rome, Italy",
    "3 Digital Innovation Hub Roma, Chirale S.r.l., Rome, Italy",
]
CORRESPONDING = ("* Corresponding author: Giuseppe Maulucci, Largo Francesco Vito 1, 00168 Rome, Italy; "
                 "giuseppe.maulucci@unicatt.it; ORCID 0000-0002-2154-319X")
TOC_SUMMARY = ("Swallows interrupt the chewing rhythm. In {n} adults eating a food sample{again}, the pauses recorded by a "
               "single masseter surface-electromyography channel, the ends of the chewing bouts and the shorter gaps inside them, "
               "accounted for {rec} of the signalled swallows, against {chance} expected by chance, so a chewing monitor already "
               "carries swallow-timing information; a submental channel added little.")


def _times(enr):
    """'twice' when the enrichment is about two, else the number."""
    v = float(enr)
    return "twice" if 1.8 <= v <= 2.3 else f"{v:.1f} times"


def toc_summary(N):
    ok = float(N["cs_boutend_3_p"].lstrip("<>")) < 0.05 and float(N["cs_boutend_enr_lo"]) > 1
    again = f", and again in a confirmation session of {N['cs_n']} volunteers" if ok else ""
    rec = (f"{N['rg_boutend_gaps_3_rec']}% and {N['cs_boutend_gaps_3_rec']}%" if ok else f"{N['rg_boutend_gaps_3_rec']}%")
    chance = (f"{N['rg_boutend_gaps_3_nullrec']}% and {N['cs_boutend_gaps_3_nullrec']}%" if ok else f"{N['rg_boutend_gaps_3_nullrec']}%")
    return TOC_SUMMARY.format(n=N["n_cohort"], again=again, rec=rec, chance=chance)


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
              f"legends); {len(cite.order)} references; three tables; three figures; Supporting Information S1-S17.", size=10)
    _acknowledgments(doc)
    return doc


COVER_DATE = "1 December 2026"


def build_cover_letter(doc, N):
    para(doc, f"Rome, {COVER_DATE}")
    para(doc, "To the Editor-in-Chief, Journal of Oral Rehabilitation")
    para(doc, "Dear Editor,")
    para(doc, f"Please consider the enclosed original research article, \"{TITLE}\", for publication in the Journal of Oral Rehabilitation.")
    ok = float(N["cs_boutend_3_p"].lstrip("<>")) < 0.05 and float(N["cs_boutend_enr_lo"]) > 1
    para(doc, "Chewing and swallowing are coupled stages of eating, yet wearable chewing monitors do not report swallows, and swallow "
              "detectors based on submental surface electromyography are validated on command swallows rather than during chewing. "
              f"In {N['n_cohort']} adults eating a food sample we show that the pauses of the chewing rhythm recorded by a single "
              "masseter channel mark most of the swallows signalled by the participants: the end of a bout of jaw-elevator activity "
              f"had a signalled swallow within 3 s {_times(N['pc_boutend_3_enr'])} as often as chance, in denture wearers as in the "
              "others, the shorter gaps inside the bouts coincided with the swallows signalled while chewing continued, and the "
              f"two kinds of pause together accounted for {N['rg_boutend_gaps_3_rec']}% of the signalled swallows against "
              f"{N['rg_boutend_gaps_3_nullrec']}% expected by chance. " + (
              f"The result was reproduced, with every parameter unchanged, in a separate confirmation session of {N['cs_n']} "
              f"volunteers ({N['cs_boutend_3_prec']}% against {N['cs_boutend_3_null']}% by chance for the bout ends, "
              f"{N['cs_boutend_gaps_3_rec']}% against {N['cs_boutend_gaps_3_nullrec']}% for all pauses), in which the number of "
              f"chewing cycles per signalled swallow, a quantity related to the swallowing threshold, was reproducible between "
              f"repeated recordings (intraclass correlation {N['cs_rep_icc']}). " if ok else "") +
              "A submental channel added little: during chewing it is locked to the masseter at zero lag, and a two-channel "
              "detector recovered fewer signalled swallows than the bout ends on which it is gated. We believe the result is of "
              "interest to the readers of the Journal of Oral Rehabilitation because it gives swallow timing and the chewing "
              "cycles per swallow from the jaw-elevator signal that chewing studies already record.")
    para(doc, "We have kept every claim close to the evidence. No instrumental swallow reference was available, so the pauses are "
              "characterised by concordance against circular-shift chance levels with the signalled swallows, never as accuracy, "
              "and because many swallows went unsignalled the precision figures are lower bounds; raising a hand may itself "
              "interrupt chewing, which the manuscript states and cannot exclude; the confirmation session shares this reference "
              "and is presented as a test of the fixed parameters, not as a validation. "
              "The complete pipeline is public and every number in the manuscript is regenerated from the analysis tables and checked "
              "automatically.")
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
    ("2", "Background/rationale", "Explain the scientific background and rationale", "1. Introduction, paragraphs 1-2"),
    ("3", "Objectives", "State specific objectives, including any prespecified hypotheses", "1. Introduction, last paragraph"),
    ("4", "Study design", "Present key elements of study design early in the paper", "2.1 Participants; 2.5 Confirmation session; Abstract, Methods"),
    ("5", "Setting", "Describe the setting, locations and relevant dates of recruitment and data collection", "2.1 Participants; Supporting Information S1, S2, S17"),
    ("6a", "Participants", "Give the eligibility criteria, and the sources and methods of selection of participants", "2.1 Participants (open to any volunteer; exclusions from the analysis); Supporting Information S1"),
    ("7", "Variables", "Clearly define all outcomes, exposures, predictors, potential confounders and effect modifiers", "2.3-2.6; Table 1 (oral status)"),
    ("8", "Data sources/measurement", "For each variable of interest, give sources of data and details of methods of assessment", "2.2 Recording system and protocol; Supporting Information S2, S3, S6"),
    ("9", "Bias", "Describe any efforts to address potential sources of bias", "2.3 (rhythm-gap rule defined on the cohort, tested unchanged in the confirmation session); 2.4 (chance models, eating-period null); 2.6 (detector constants not fitted to the marks); 4. Discussion"),
    ("10", "Study size", "Explain how the study size was arrived at", "2.1 Participants (no a priori calculation; all eligible recordings and all recordings of the confirmation session analysed)"),
    ("11", "Quantitative variables", "Explain how quantitative variables were handled in the analyses", "2.3; 2.7"),
    ("12a", "Statistical methods", "Describe all statistical methods, including those used to control for confounding", "2.4; 2.5; 2.7; Supporting Information S14 (partial correlations)"),
    ("12b", "Statistical methods", "Describe any methods used to examine subgroups and interactions", "2.4 (questionnaire subgroups, exploratory); Supporting Information S16"),
    ("12c", "Statistical methods", "Explain how missing data were addressed", "2.1; Supporting Information S1 (no imputation, available-case analyses); Table 1 (n per variable)"),
    ("12d", "Statistical methods", "If applicable, describe analytical methods taking account of the sampling strategy", "Convenience sample, unweighted; repeated recordings of the confirmation session: 2.5, Supporting Information S17 (participant bootstrap, clustered model)"),
    ("12e", "Statistical methods", "Describe any sensitivity analyses", "2.3-2.5 (eating-period null, pause and gap thresholds, first recordings); Supporting Information S3, S5, S11, S15, S17"),
    ("13a", "Participants", "Report numbers of individuals at each stage of the study", "2.1; Supporting Information S1, S17"),
    ("13b", "Participants", "Give reasons for non-participation at each stage", "2.1 (minors, recordings without a database record)"),
    ("13c", "Participants", "Consider use of a flow diagram", "Supporting Information S1 (flow described in text)"),
    ("14a", "Descriptive data", "Give characteristics of study participants", "3.1; Table 1; Supporting Information S17 (recordings of the confirmation session)"),
    ("14b", "Descriptive data", "Indicate number of participants with missing data for each variable of interest", "Table 1 (column n)"),
    ("15", "Outcome data", "Report numbers of outcome events or summary measures", "3.1-3.5; Tables 2-3"),
    ("16a", "Main results", "Give unadjusted estimates and, if applicable, confounder-adjusted estimates and their precision", "3.2-3.5; Tables 2-3"),
    ("16b", "Main results", "Report category boundaries when continuous variables were categorised", "Not applicable"),
    ("16c", "Main results", "If relevant, consider translating estimates of relative risk into absolute risk", "3.5 (absolute probabilities); Supporting Information S5, S17 (risk ratios)"),
    ("17", "Other analyses", "Report other analyses done, e.g. subgroups, interactions and sensitivity analyses", "3.2-3.5; Supporting Information S5-S17"),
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
    gt = _doc(); build_graphical_toc(gt, N); gt.save(str(REPORT / "JOR_Graphical_TOC.docx"))
    sb = _doc(); build_strobe(sb); sb.save(str(REPORT / "JOR_STROBE_checklist.docx"))
    cite.order.clear(); N.pop("_tables", None)
    both = _doc(); build_main(both, N); _references(both); _tables_section(both, N); _legends(both, N)
    for fn in ("fig1_setup_pipeline.png", "fig2_boutend.png", "fig3_confirmation.png"):
        add_figure(both, FIG / fn, 6.5)
    both.add_page_break(); build_supp(both, N)
    out = REPORT / "Chewing_Swallowing_pipeline_EN.docx"; both.save(str(out))
    # Journal of Oral Rehabilitation, Original Research (author guidelines read on 1 December 2026): Introduction max 500
    # words, Discussion max 1500, no limit for Materials and Methods; abstract max 250; max 50 references; max 6 figures+tables
    print(f"      main text {N['main_words']} words (Introduction {N['intro_words']}, limit 500; Discussion "
          f"{N['discussion_words']}, limit 1500); abstract {N['abstract_words']} words (limit 250); "
          f"{len(cite.order)} references (limit 50)")
    assert N["intro_words"] <= 500 and N["discussion_words"] <= 1500 and N["abstract_words"] <= 250 and len(cite.order) <= 50
    return out


if __name__ == "__main__":
    out = build()
    print("saved:", out.name)
