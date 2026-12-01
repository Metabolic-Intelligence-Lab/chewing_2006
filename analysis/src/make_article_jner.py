"""Manuscript builder, Journal of NeuroEngineering and Rehabilitation (JNER),
Research article (October 2026).

Reuses the numbers, tables and Supporting Information of make_article.py (the
JOR builder) and writes the JNER format:
  - title page with study design, full names and institutional addresses;
  - structured abstract (Background, Methods, Results, Conclusions; <= 350 words,
    no references);
  - Background, Methods, Results, Discussion, Conclusions, List of abbreviations,
    Supplementary Information (additional files), Declarations (all JNER
    subheadings), References (Vancouver, numbered in square brackets);
  - tables in the text (titles <= 15 words above, legends below, no shading);
  - figure titles and legends in the manuscript, figures as separate files;
  - double line spacing, continuous line numbers and page numbers.

Outputs (analysis/report/):
  JNER_Manuscript.docx                 main manuscript (no embedded figures)
  JNER_Additional_file_1.docx          Supplementary methods, tables and figures S1-S14
  JNER_Additional_file_2_STROBE.docx   STROBE checklist (cross-sectional)
  JNER_Cover_Letter.docx
  JNER_preview_with_figures.docx       manuscript with the figures embedded (internal)

Every number in the prose comes from the pipeline tables; verify_manuscript.py
--profile jner checks them. Figure order in this format: 1 set-up, 2 chewing
cycles, 3 bout ends, 4 submental channel and within-recording dynamics.
"""
from __future__ import annotations

import re

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches

import make_article as ma
from make_article import numbers, P, PF, _pct, _iqr, CYLAB
from docx_helpers import f2, f3, fp, _nd, TAB, FIG, OUT, REPORT

CENTER = WD_ALIGN_PARAGRAPH.CENTER

# ============================================================ references
REFS = dict(ma.REFS)
REFS.update({
    "dudik2016": "Dudik JM, Kurosu A, Coyle JL, Sejdić E. A statistical analysis of cervical auscultation signals from adults with unsafe airway protection. J Neuroeng Rehabil. 2016;13:7. doi:10.1186/s12984-015-0110-9",
    "merey2012": "Merey C, Kushki A, Sejdić E, Berall G, Chau T. Quantitative classification of pediatric swallowing through accelerometry. J Neuroeng Rehabil. 2012;9:34. doi:10.1186/1743-0003-9-34",
    "kalantarian2015": "Kalantarian H, Alshurafa N, Le T, Sarrafzadeh M. Monitoring eating habits using a piezoelectric sensor-based necklace. Comput Biol Med. 2015;58:46-55. doi:10.1016/j.compbiomed.2015.01.005",
    "sazonov2010": "Sazonov ES, Makeyev O, Schuckers S, Lopez-Meyer P, Melanson EL, Neuman MR. Automatic detection of swallowing events by acoustical means for applications of monitoring of ingestive behavior. IEEE Trans Biomed Eng. 2010;57:626-33. doi:10.1109/TBME.2009.2033037",
    "farooq2016": "Farooq M, Sazonov E. Automatic measurement of chew count and chewing rate during food intake. Electronics. 2016;5:62. doi:10.3390/electronics5040062",
    "castroflorio2005": "Castroflorio T, Icardi K, Torsello F, Deregibus A, Debernardi C, Bracco P. Reproducibility of surface EMG in the human masseter and anterior temporalis muscle areas. Cranio. 2005;23:130-7. doi:10.1179/crn.2005.018",
    "farina2004": "Farina D, Merletti R, Enoka RM. The extraction of neural strategies from the surface EMG. J Appl Physiol. 2004;96:1486-95. doi:10.1152/japplphysiol.01070.2003",
    "farina2002": "Farina D, Merletti R, Indino B, Nazzaro M, Pozzo M. Surface EMG crosstalk between knee extensor muscles: experimental and model results. Muscle Nerve. 2002;26:681-95. doi:10.1002/mus.10256",
    "deluca1988": "De Luca CJ, Merletti R. Surface myoelectric signal cross-talk among muscles of the leg. Electroencephalogr Clin Neurophysiol. 1988;69:568-75. doi:10.1016/0013-4694(88)90169-1",
    "hermens2000": "Hermens HJ, Freriks B, Disselhorst-Klug C, Rau G. Development of recommendations for SEMG sensors and sensor placement procedures. J Electromyogr Kinesiol. 2000;10:361-74. doi:10.1016/S1050-6411(00)00027-4",
    "crary2004": "Crary MA, Carnaby Mann GD, Groher ME, Helseth E. Functional benefits of dysphagia therapy using adjunctive sEMG biofeedback. Dysphagia. 2004;19:160-4. doi:10.1007/s00455-004-0003-8",
    "zhu2014": "Zhu Y, Hollis JH. Increasing the number of chews before swallowing reduces meal size in normal-weight, overweight, and obese adults. J Acad Nutr Diet. 2014;114:926-31. doi:10.1016/j.jand.2013.08.020",
    "fujishima2019": "Fujishima I, Fujiu-Kurachi M, Arai H, Hyodo M, Kagaya H, Maeda K, et al. Sarcopenia and dysphagia: position paper by four professional organizations. Geriatr Gerontol Int. 2019;19:91-7. doi:10.1111/ggi.13591",
    "clave2015": "Clavé P, Shaker R. Dysphagia: current reality and scope of the problem. Nat Rev Gastroenterol Hepatol. 2015;12:259-70. doi:10.1038/nrgastro.2015.49",
    "martinharris2008": "Martin-Harris B, Brodsky MB, Michel Y, Castell DO, Schleicher M, Sandidge J, et al. MBS measurement tool for swallow impairment - MBSImp: establishing a standard. Dysphagia. 2008;23:392-405. doi:10.1007/s00455-008-9185-9",
    "vonelm2007": "von Elm E, Altman DG, Egger M, Pocock SJ, Gøtzsche PC, Vandenbroucke JP. The Strengthening the Reporting of Observational Studies in Epidemiology (STROBE) statement: guidelines for reporting observational studies. Lancet. 2007;370:1453-7. doi:10.1016/S0140-6736(07)61602-X",
    "liang1986": "Liang KY, Zeger SL. Longitudinal data analysis using generalized linear models. Biometrika. 1986;73:13-22. doi:10.1093/biomet/73.1.13",
    "benjamini1995": "Benjamini Y, Hochberg Y. Controlling the false discovery rate: a practical and powerful approach to multiple testing. J R Stat Soc Series B Stat Methodol. 1995;57:289-300. doi:10.1111/j.2517-6161.1995.tb02031.x",
    "theiler1992": "Theiler J, Eubank S, Longtin A, Galdrikian B, Farmer JD. Testing for nonlinearity in time series: the method of surrogate data. Physica D. 1992;58:77-94. doi:10.1016/0167-2789(92)90102-S",
    "granger1969": "Granger CWJ. Investigating causal relations by econometric models and cross-spectral methods. Econometrica. 1969;37:424-38. doi:10.2307/1912791",
    "welch1967": "Welch P. The use of fast Fourier transform for the estimation of power spectra: a method based on time averaging over short, modified periodograms. IEEE Trans Audio Electroacoust. 1967;15:70-3. doi:10.1109/TAU.1967.1161901",
    "wilson1927": "Wilson EB. Probable inference, the law of succession, and statistical inference. J Am Stat Assoc. 1927;22:209-12. doi:10.1080/01621459.1927.10502953",
    "code": "Metabolic Intelligence Lab. Chewing and swallowing surface electromyography analysis pipeline (source code). https://github.com/Metabolic-Intelligence-Lab/chewing_2006. Accessed 23 Oct 2026.",
})


class _CitesJ:
    """Numbers references in order of first citation (separate from the JOR order)."""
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


cite = _CitesJ()
_WORDS = {"main": 0}


def _fmt_nums(s):
    nums = sorted(set(int(x) for x in s.split(",")))
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        if j - i >= 2:
            out.append(f"{nums[i]}–{nums[j]}")
        else:
            out.extend(str(n) for n in nums[i:j + 1])
        i = j + 1
    return ", ".join(out)


def _vancouver(ref):
    """'Journal. 2008;35(8):638-645. doi:X' -> 'Journal. 2008;35:638-645. https://doi.org/X'."""
    ref = re.sub(r"(\d{4});(\d+)\(\d+\):", r"\1;\2:", ref)
    ref = re.sub(r"\. doi:(\S+)$", r". https://doi.org/\1", ref)
    return ref


# ============================================================ document helpers
def _doc():
    d = Document()
    st = d.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(11)
    st.paragraph_format.line_spacing = 2.0
    st.paragraph_format.space_after = Pt(0)
    for hs in ("Heading 1", "Heading 2", "Heading 3"):
        d.styles[hs].font.color.rgb = RGBColor(0, 0, 0)
        d.styles[hs].paragraph_format.line_spacing = 2.0
    sec = d.sections[0]
    # continuous line numbering (lnNumType must precede cols in sectPr)
    ln = OxmlElement("w:lnNumType"); ln.set(qn("w:countBy"), "1"); ln.set(qn("w:restart"), "continuous")
    cols = sec._sectPr.find(qn("w:cols"))
    if cols is not None:
        cols.addprevious(ln)
    else:
        sec._sectPr.append(ln)
    # page number in the footer
    fp_ = sec.footer.paragraphs[0]; fp_.alignment = CENTER
    run = fp_.add_run()
    for kind, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if kind:
            el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText"); el.set(qn("xml:space"), "preserve"); el.text = txt
        run._r.append(el)
    return d


def H(doc, text, level=1):
    p = doc.add_heading(_nd(text), level=level)
    for r in p.runs:
        r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def para(doc, text, size=11, bold_lead=None, italic=False, count=False, align=None):
    text = _nd(text)
    p = doc.add_paragraph()
    if bold_lead:
        r = p.add_run(bold_lead); r.bold = True; r.font.size = Pt(size)
    for part in re.split(r"(⟦[^⟧]*⟧)", text):
        if not part:
            continue
        if part.startswith("⟦"):
            r = p.add_run(" [" + _fmt_nums(part[1:-1]) + "]"); r.font.size = Pt(size)
        else:
            r = p.add_run(part); r.font.size = Pt(size); r.italic = italic
    if align is not None:
        p.alignment = align
    if count:
        _WORDS["main"] += len(re.sub(r"⟦[^⟧]*⟧", "", text).split())
    return p


def T(doc, text):
    """Main-text paragraph (counted)."""
    return para(doc, text, count=True)


def table(doc, df, headers, number, title, legend, fmt=None):
    fmt = fmt or {}
    p = doc.add_paragraph(); r = p.add_run(f"Table {number} "); r.bold = True
    p.add_run(_nd(title))
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, hd in enumerate(headers):
        c = t.rows[0].cells[j]; c.text = _nd(hd)
        for pp in c.paragraphs:
            pp.paragraph_format.line_spacing = 1.0
            for rr in pp.runs:
                rr.bold = True; rr.font.size = Pt(9)
    for _, row in df.iterrows():
        cells = t.add_row().cells
        for j, key in enumerate(df.columns):
            fn = fmt.get(key)
            cells[j].text = _nd(fn(row[key]) if fn else str(row[key]))
            for pp in cells[j].paragraphs:
                pp.paragraph_format.line_spacing = 1.0
                for rr in pp.runs:
                    rr.font.size = Pt(9)
    para(doc, legend, size=10)
    return t


# ============================================================ numbers specific to this format
def numbers_jner():
    N = numbers()
    demo = N["demo"]
    from stats import _yes
    s = demo.dysphagia.dropna(); k = int(_yes(s).sum())
    N.update(dys_n=k, dys_pct=_pct(k / max(1, len(s))))
    PC = N["PC"]
    def pc(det, tol, col):
        return float(PC[(PC.detector == det) & (PC.tol_s == tol)][col].iloc[0])
    b3 = pc("boutend", 3, "enrichment")
    N["shift_lower"] = (pc("boutend_p2", 3, "enrichment") < b3) and (pc("boutend_mid", 3, "enrichment") < b3)
    N["union_not_better"] = pc("boutend_or_pse", 3, "enrichment") <= b3 + 1e-9
    N["gee_pse_ns"] = float(N["TT"].loc["PSE in window", "gee_p"]) >= 0.05
    N["rep_note"] = None
    return N


TITLE = ("Masticatory bout ends locate terminal swallows during eating: a cross-sectional surface electromyography "
         "study in adults")
KEYWORDS = ("Surface electromyography; Mastication; Deglutition; Swallowing detection; Masseter muscle; Wearable sensors; "
            "Eating behaviour; Dysphagia; Crosstalk")
AUTHORS = [("Alessia Riente", "1,2"), ("Stefano Capezzone", "3"), ("Rosita Esposito", "3"),
           ("Marco De Spirito", "1,2"), ("Giuseppe Maulucci", "1,2,*")]
AFFILIATIONS = [
    "1 Metabolic Intelligence Lab, Department of Neuroscience, Università Cattolica del Sacro Cuore, Largo Francesco Vito 1, 00168 Rome, Italy",
    "2 UOC Fisica per le Scienze della Vita, Fondazione Policlinico Universitario 'A. Gemelli' IRCCS, Largo Agostino Gemelli 8, 00168 Rome, Italy",
    "3 Digital Innovation Hub Roma, Chirale S.r.l., Rome, Italy [TO CONFIRM: street address]",
]
CORRESPONDING = ("*Corresponding author: Giuseppe Maulucci, Metabolic Intelligence Lab, Department of Neuroscience, Università "
                 "Cattolica del Sacro Cuore, Largo Francesco Vito 1, 00168 Rome, Italy. E-mail: giuseppe.maulucci@unicatt.it. "
                 "ORCID: [TO INSERT]")


def abstract_parts(N):
    gee_clause = ("an effect that did not survive clustering by participant" if N["gee_pse_ns"]
                  else "an effect that persisted with clustering by participant")
    return [
        ("Background", "Wearable monitoring of eating could support the rehabilitation of chewing and swallowing, but wearables "
         "rarely capture swallowing, and submental surface electromyography (sEMG) swallow detectors are validated on command "
         "swallows, not during chewing. We tested whether the masticatory sequence recorded by a masseter sEMG chewing monitor "
         "locates the swallows signalled during eating, and what a submental channel adds."),
        ("Methods", f"In this cross-sectional study, masseter and submental sEMG envelopes were recorded in {N['n_cohort']} adults "
         "eating a solid food sample; participants raised a hand at each swallow and an operator logged it (the marks). "
         "Masticatory bouts and chewing cycles were segmented on the masseter channel. One event at every bout end was scored "
         "against the marks with circular-shift chance levels and compared with a two-channel detector of phase-end submental "
         "events (PSEs) and with submental amplitude rules. In-bout co-activation was characterised by cross-spectral phase, "
         "coherence, lag and cycle-by-cycle amplitude coupling."),
        ("Results", f"Of {N['pe_marks']} marks, {N['pe_inbout']}% fell during ongoing chewing and {N['pe_inwin']}% within 1 s "
         f"before to 8 s after a bout end. A bout end had a mark within 3 s in {N['pc_boutend_3_prec']}% of cases versus "
         f"{N['pc_boutend_3_null']}% by chance (×{N['pc_boutend_3_enr']}) and within 10 s in {N['pc_boutend_10_prec']}% versus "
         f"{N['pc_boutend_10_null']}%, robust to the chance model and to the bout definition. During chewing the submental "
         f"envelope was locked to the masseter at zero lag (coherence "
         f"{N['xt_coh']} at {N['xt_peak']} Hz) with loosely coupled cycle amplitudes (ρ={N['xt_r']}); no submental rule without "
         f"the bout-end window exceeded ×{N['abl_nowin_max_enr']} over chance, and a PSE raised the probability of a mark at a "
         f"bout end only from {N['tt_pse_p0']}% to {N['tt_pse_p1']}%, {gee_clause}. Counted as envelope peaks, chewing cycles "
         f"ran at {N['chew_freq'].split(' ')[0]} Hz; the run-based count used previously merged a median of {N['leg_ratio']} "
         "cycles into one."),
        ("Conclusions", "A single masseter channel locates the terminal swallow of each chewing bout, so a wearable chewing "
         "monitor already carries swallow-timing information. During chewing a submental channel is dominated by in-phase "
         "masticatory activity or crosstalk and adds little; submental swallow detectors meant for meals should be validated "
         "during chewing, with a crosstalk check."),
    ]


def within_sentence(N):
    s = ma.within_meal_sentence(N)
    assert "(Figure 3d, Table 3)." in s
    return s.replace("(Figure 3d, Table 3).", "(Figure 4d, Table 4).")


# ============================================================ main text
def build_main(doc, N, title_page=True):
    _WORDS["main"] = 0
    if title_page:
        p = doc.add_paragraph(); r = p.add_run(TITLE); r.bold = True; r.font.size = Pt(14)
        p = doc.add_paragraph()
        for i, (name, aff) in enumerate(AUTHORS):
            p.add_run(name)
            sup = p.add_run(aff); sup.font.superscript = True
            if i < len(AUTHORS) - 1:
                p.add_run(", ")
        for a in AFFILIATIONS:
            para(doc, a, size=10)
        para(doc, CORRESPONDING, size=10)

    # ---------- Abstract ----------
    H(doc, "Abstract", 1)
    n_abs = 0
    for head, txt in abstract_parts(N):
        para(doc, txt, bold_lead=head + ": ")
        n_abs += len(txt.split())
    para(doc, KEYWORDS, bold_lead="Keywords: ")
    N["abstract_words"] = n_abs

    # ---------- Background ----------
    H(doc, "Background", 1)
    T(doc,
      "Chewing and swallowing are the neuromuscular core of eating, and both are targets of rehabilitation. Oropharyngeal "
      f"dysphagia is common in older adults and in people with neurological disease{cite('baijens2016,clave2015')}, sarcopenia "
      f"can impair swallowing{cite('fujishima2019')}, and slowing the rate of eating or increasing the number of chews per bite "
      f"reduces meal size and appetite{cite('robinson2014,zhu2014,zhu2013')}. Programmes that "
      "target these behaviours need measurements taken during real meals rather than during isolated clinical tasks, and "
      f"wearable sensors are the natural candidates{cite('inostroza2025')}.")
    T(doc,
      "In the process model of feeding, chewed food is transported to the oropharynx and accumulates there while chewing "
      f"continues, so that swallows are embedded in the masticatory sequence rather than appended to it{cite('hiiemae1999,palmer1992,matsuo2008')}. "
      f"A bite needs more than one swallow, the last of which, the terminal swallow, clears the residue{cite('okada2007')}. The number "
      f"of chewing cycles before swallowing depends on the food and the individual{cite('pereira2016')} and is linked to eating "
      f"rate, satiation and postprandial metabolism{cite('robinson2014,zhu2013')}.")
    T(doc,
      f"Chewing is captured by surface electromyography (sEMG) of the jaw elevators{cite('castroflorio2008,po2011')} and by "
      f"jaw-motion wearables{cite('sazonov2008,farooq2016')}; we previously introduced a low-cost masseter sEMG device{cite('riente2023')} "
      f"and applied it to glucose homeostasis{cite('riente2024')} and trigeminal neuralgia{cite('riente2025')}. Swallowing is "
      f"monitored with submental sEMG, a composite of suprahyoid and tongue muscle activity{cite('palmerpm1999')}, which has "
      f"normative data, a screening role in dysphagia{cite('vaiman2004,vaiman2009,crary2006,ertekin1996')} and a role as "
      f"biofeedback in dysphagia therapy{cite('crary2004')}. Automatic submental sEMG swallow detectors, from feature-based "
      f"rules{cite('constantinescu2018')} and EMG-bioimpedance systems{cite('schultheiss2014')} to deep-learning "
      f"classifiers{cite('mercado2025,shin2024')}, were validated on discrete command swallows rather than during chewing, as "
      f"were most cervical auscultation and accelerometry methods developed for dysphagia screening{cite('dudik2015,dudik2016,merey2012')}. "
      f"Acoustic and piezoelectric monitors have detected swallows during meals{cite('sazonov2008,sazonov2010,kalantarian2015')}, "
      f"but in multi-sensor dietary monitors swallow detection has been the least precise task{cite('amft2008')}, and few "
      f"wearables integrate oral processing and swallowing{cite('inostroza2025')}.")
    T(doc,
      "A masseter chewing monitor sees the masticatory sequence directly, bouts, pauses and every chewing cycle; if the terminal "
      "swallow of a bout follows the last cycle closely, the bout end is itself a swallow marker that needs no second channel. A "
      "submental channel faces an obstacle during eating: the suprahyoid muscles under the electrode move the jaw and tongue in "
      f"every chewing cycle{cite('monaco2008')}, so their amplitude alone cannot separate a swallow from chewing. We therefore "
      "asked three questions in adults eating a solid food sample: whether the bout ends segmented on the masseter channel locate "
      "the swallows signalled by the participants; what a submental channel adds, through a detector of phase-end submental "
      "events (PSEs) gated on the bout ends or through simpler rules, and what it records during chewing; and which sequence "
      "metrics a masseter channel provides once chewing cycles are counted correctly, since the run-based cycle count of our "
      "earlier pipeline merged successive cycles.")

    # ---------- Methods ----------
    H(doc, "Methods", 1)
    H(doc, "Study design and participants", 2)
    T(doc,
      f"This cross-sectional study is reported according to the STROBE guidelines{cite('vonelm2007')} (Additional file 2). Adult "
      "volunteers were enrolled at our department in October 2025 [TO CONFIRM: recruitment setting and inclusion/exclusion "
      "criteria]; the study followed the Declaration of Helsinki, was approved by the local Ethics Committee (ID 3147) and all "
      f"participants gave written informed consent [TO CONFIRM: consent of the minors recorded]. In all, {N['n_recorded']} "
      f"individuals were recorded once each; the analysis cohort comprised the {N['n_cohort']} adults with a record in the study "
      f"database (Table 1, with n per variable), the {N['n_minor']} minors and {N['n_nometa']} recordings without a record "
      "being excluded from every participant-level analysis (Additional file 1: S1). No sample size was calculated in advance: "
      "every eligible recording was analysed, and the precision of each estimate is conveyed by its confidence interval or "
      "chance distribution.")
    H(doc, "Recording system and protocol", 2)
    T(doc,
      f"The device{cite('riente2023')} comprises two single-channel EMG amplifier modules with on-board differential "
      "amplification, rectification and low-pass filtering (Muscle Sensor v3, Advancer Technologies, USA), sampled every 10 ms by "
      "a 10-bit microcontroller board (Nano 33 BLE, Arduino, Italy) and stored on a PC with 1-s timestamps (Figure 1a, b). Each "
      "channel uses three disposable adhesive electrodes [TO CONFIRM: Ag/AgCl, size, inter-electrode distance, skin preparation], "
      "over the left masseter (belly and lower end) or the submental region (midline and right lateral end), with the reference "
      "on the zygomatic arch; the modules share the board ground. Amplitudes are uncalibrated arbitrary units (a.u.), attenuated "
      f"by subcutaneous tissue{cite('nordander2003,stepp2012')}, so intensity readings are relative. Participants sat still and ate "
      "a food sample [TO CONFIRM: food type, mass and number of boluses] as during a normal meal, raising a hand at each swallow; "
      "one operator pressed a key at each signalled swallow, logged with 1-s resolution. These marks are the reference throughout. "
      f"Recordings lasted {N['dur_min']}-{N['dur_max']} s (median {N['dur_med']} s; Additional file 1: S2).")
    H(doc, "Masticatory bouts and chewing cycles", 2)
    T(doc,
      "Offline, the mean of the first 0.5 s was subtracted from each channel and negative values clipped. The masseter envelope "
      "was median-filtered (0.51 s) and thresholded at the 25th percentile of its active values after the first sustained burst; "
      "masticatory bouts were above-threshold periods of at least 3 s separated by pauses of at least 3 s, giving chewing time, "
      f"work (envelope integral over active time) and work rate (work per second of chewing) as before{cite('riente2023')}, "
      "through a port that reproduces the laboratory output exactly (Additional file 1: S4). Chewing cycles were counted as peaks "
      "of the 0.11-s median-filtered masseter envelope inside each bout (prominence at least 20% of the bout's 95th percentile, at "
      "least 0.35 s apart), with onset and offset at 10% of the excursion to the neighbouring valleys, giving burst duration, rise "
      "time, peak amplitude, area and instantaneous rate. Our earlier pipeline counted contiguous runs of the envelope above "
      "1 a.u. instead, which merge successive cycles whenever the envelope stays above that floor between chews (Figure 2a; "
      "Additional file 1: S3). The cycle rate, the reciprocal of the median inter-cycle interval, was checked against the spectral "
      f"peak of the masseter envelope in the 0.5-3 Hz band (Welch's method{cite('welch1967')}) and against one-at-a-time changes "
      "of the two detector parameters.")
    H(doc, "Marks and bout-end timing", 2)
    T(doc,
      "The marks served as a concordance reference, never as a gold standard. Sample indices were converted to time with each "
      f"recording's effective sampling rate ({N['fs_min']}-{N['fs_max']} Hz, estimated from the timestamps) and compared with the "
      "marks in clock time. Each mark was classified as falling during a bout, inside a bout-end window (1 s before to 8 s after "
      f"a bout end, where the terminal swallow is expected{cite('palmer1992,okada2007')}; 'phase-end' in the laboratory script), or "
      "elsewhere; offsets are reported as mark time minus event time. The bout-end marker, one event at every bout end, uses no "
      "submental information. Its concordance with the marks was scored, after greedy one-to-one matching, as the fraction of "
      "events with a mark within 2, 3, 5 or 10 s (a precision proxy) and the fraction of marks recovered. Chance levels came from "
      "1000 circular shifts of each recording's marks, which preserve their number and spacing, with the same shifts for every "
      "detector compared (enrichment = observed/chance; p = (number of shifts at or above the observed value + 1)/1001). Two "
      "robustness checks followed: a null in which the shift was restricted to the eating period (5 s before the first bout to "
      "the end of the last window), so that no pseudo-mark falls in dead time, and the re-segmentation of the bouts with minimum "
      "pauses of 2 and 4 s. At each bout end we asked whether a PSE, or any submental candidate, in the window raised the "
      f"probability of a mark in the window (Fisher's exact test, Wilson intervals{cite('wilson1927')}, and a logistic generalised "
      f"estimating equation with exchangeable correlation within participant{cite('liang1986')}) and, when both were present, "
      "whether the PSE lay closer to the mark than the bout end (Wilcoxon signed-rank test).")
    H(doc, "Submental channel: phase-end submental events and simpler rules", 2)
    T(doc,
      "PSEs were identified on the submental channel in four stages (Figure 1b, c): candidate peaks of the 1.51-s median-filtered "
      "envelope (height at least 8 a.u., prominence at least 5 a.u., at least 0.8 s apart, after a 5-s start delay), with the "
      "event extent at 10% of the peak; exclusion of the first 3 s of each bout; retention only inside a bout-end window; and "
      "event criteria (duration 0.15-5 s, amplitude at least 10 a.u., a smooth waveform, and a local masseter below 1.5 times the "
      "chewing threshold, waived when the candidate peak lies inside the window). All thresholds are fixed constants of the "
      "laboratory's pre-existing script, not fitted to the marks but developed on these recordings, so no held-out validation "
      "exists; the smoothness criteria rejected no candidate (Additional file 1: S6). Each stage was scored like the bout-end "
      "marker, together with a gate-aware null that re-places the PSEs at random inside their own windows (Additional file 1: "
      "S7), and four rules without the window: two amplitude-only detectors (submental envelope above 25% or 50% of its 95th "
      "percentile), the masseter-quiet rule alone and a dominance rule (submental above 1.3 times the masseter over the event; "
      "Additional file 1: S8). Template events shaped like the median PSE were injected inside the windows at 0.3-2 times the "
      "local in-bout submental level and recovered by the unchanged detector; two further participants performed chew-only and "
      "swallow-only sessions, on which the stages without the window were run; and each detector parameter was varied one at a "
      "time (Additional file 1: S9-S11).")
    H(doc, "In-bout co-activation of the two channels", 2)
    T(doc,
      f"Cross-spectra of the two envelopes were pooled over the bouts of at least 5 s (Welch{cite('welch1967')}, 2.56-s segments, "
      "50% overlap) and read at the masseter spectral peak in the 0.5-3 Hz band: magnitude-squared coherence and phase, converted "
      "to a lag. The three candidate sources of submental activity during chewing make different predictions. Alternation of jaw "
      "openers and closers places the submental burst in the opening phase, 200-300 ms after the masseter burst at 1.5 Hz; "
      f"volume-conducted crosstalk gives zero lag and, for the raw signal, a proportional amplitude relation{cite('deluca1988,winter1994,farina2002')}; "
      "in-phase co-contraction of the floor-of-mouth and tongue muscles gives zero lag with a looser amplitude relation. We "
      "therefore also measured the lag of the peak cross-correlation of the high-passed envelopes (1-s moving average removed, "
      "within ±0.4 s), the cycle-by-cycle amplitude coupling (within-participant Spearman correlation between the masseter peak "
      "of each cycle and the submental maximum within ±0.1 s) and the amplitude ratio of the channels (95th percentiles inside "
      f"bouts; Additional file 1: S12). Chewing-band coherence and bivariate Granger precedence{cite('granger1969')} over whole "
      f"recordings were compared with 100 circular-shift surrogates{cite('theiler1992')} as a check that the channels share one "
      "rhythm (Additional file 1: S13).")
    H(doc, "Sequence metrics, coupling and within-recording dynamics", 2)
    T(doc,
      "From the masseter channel alone, for every participant: bouts per recording, bout duration, cycles per bout, chewing "
      "frequency and the duration of the first bout (time to the first pause). For participants with at least one PSE: cycles per "
      "PSE, PSE morphology, intensity coupling (Spearman correlation between chewing and submental work rates, with partial rank "
      "correlations adjusted for body mass index, body-fat percentage, age and gender in four models) and four further "
      "pre-specified pairs. Within-recording dynamics of the chewing cycle were tested with linear mixed models (random intercept "
      "and slope per participant; z-scored cycle feature and position in the recording, 0-1; Wald tests).")
    H(doc, "Statistical analysis", 2)
    T(doc,
      "Descriptives are median [interquartile range, IQR]. Correlations are Spearman ρ with 2000-sample bootstrap 95% confidence "
      f"intervals (CI); p-values within each family of tests were corrected by the Benjamini-Hochberg procedure{cite('benjamini1995')} "
      "(pFDR). Group comparisons used the Mann-Whitney U test. Two-sided p<0.05 was considered significant.")
    H(doc, "Software, reproducibility and use of artificial intelligence", 2)
    T(doc,
      "Analyses used Python 3.9 (NumPy, SciPy, pandas, statsmodels) with fixed random seeds. The full pipeline is "
      f"public{cite('code')}, and every number reported in the text was generated from its output tables and checked by an "
      "automated script. A large language model (Claude, Anthropic) was used to write and revise analysis code and to draft and "
      "edit the manuscript under the authors' direction; the authors reviewed all code, results and text and take full "
      "responsibility for them [TO CONFIRM: wording agreed by all authors].")

    # ---------- Results ----------
    H(doc, "Results", 1)
    H(doc, "Cohort, bouts and chewing cycles", 2)
    T(doc,
      f"The cohort comprised {N['n_cohort']} adults ({N['women']} women, {N['men']} men; median age {N['age_med']} years, range "
      f"{N['age_min']}-{N['age_max']}; Table 1). Recordings contained {N['bouts']} masticatory bouts of {N['bout_dur']} s with "
      f"{N['cyc_per_bout']} chewing cycles each, {N['cyc_n']} cycles in total at {N['chew_freq']} Hz; the cycle rate matched the "
      f"spectral peak of the envelope ({N['welch_med']} Hz, ρ={N['cyc_welch_rho']}) and was stable to the detector parameters "
      f"(ρ≥{N['cycsens_min']}; Figure 2d). The earlier run-based count gave {N['leg_per_s']} chews per second against "
      f"{N['cyc_per_s']} cycles: runs merged a median of {N['leg_ratio']} cycles [{N['leg_ratio_q1']}-{N['leg_ratio_q3']}], "
      f"because in {N['leg_floor_pct']}% of recordings the envelope stayed above 1 a.u. between chews, and the two counts "
      f"correlated only at ρ={N['leg_rho']} (Figure 2b, c; Additional file 1: S3). The participants signalled {N['pe_marks']} "
      f"swallows ({N['marks_per_min']} per minute, {N['pe_marks_per_end']} per bout end).")
    table(doc, cohort_table_j(N), ["Characteristic", "Median [IQR] or n (%)", "n"], 1,
          "Characteristics of the participants, the masticatory sequence and the phase-end submental events",
          "PSE, phase-end submental event; IQR, interquartile range; a.u., uncalibrated arbitrary units. n, participants with "
          "the variable available. Recording duration is median [range]. Chewing cycles are masseter-envelope peaks; burst "
          "duration is measured between the 10% points of each cycle; the legacy count refers to the run-based count of the "
          "earlier pipeline (Additional file 1: S3). PSE descriptors refer to the participants with at least one PSE.")
    H(doc, "Bout ends and the signalled swallows", 2)
    T(doc,
      f"Of the marks, {N['pe_inbout']}% fell during ongoing chewing, {N['pe_inwin']}% inside a bout-end window and "
      f"{N['pe_elsewhere']}% elsewhere (Figure 3a). The in-window marks followed the bout end by {N['pe_off_med']} s (median; IQR "
      f"{N['pe_off_q1']} to {N['pe_off_q3']} s; {N['pe_le0']}% at or before the bout end), and {N['pe_ends_mark']}% of the "
      f"{N['pe_ends']} bout ends had a mark in their window. With a median of {N['pe_subj_ends']} bout ends per participant, the "
      f"per-participant fraction was often 0 or 1 ({N['pe_none']} and {N['pe_all']} participants, with the same number of bouts). "
      f"The bout-end marker had a mark within 3 s in {N['pc_boutend_3_prec']}% of cases against {N['pc_boutend_3_null']}% by "
      f"chance (×{N['pc_boutend_3_enr']}, {P(N['pc_boutend_3_p'])}) and within 10 s in {N['pc_boutend_10_prec']}% against "
      f"{N['pc_boutend_10_null']}% (×{N['pc_boutend_10_enr']}), recovering {N['pc_boutend_3_rec']}% and "
      f"{N['pc_boutend_10_rec']}% of all marks (Figure 3b, Table 2); the enrichment was ×{N['pe_eat_boutend_3_enr']} against the "
      f"eating-period null and ×{N['pause_enr_lo']}-{N['pause_enr_hi']} with pauses of 2-4 s. The two-channel PSE detector "
      f"reached {N['pc_pse_3_prec']}% against {N['pc_pse_3_null']}% within 3 s (×{N['pc_pse_3_enr']}) and {N['pc_pse_10_prec']}% "
      f"against {N['pc_pse_10_null']}% within 10 s (×{N['pc_pse_10_enr']}), recovering {N['pc_pse_3_rec']}% and "
      f"{N['pc_pse_10_rec']}%.")
    shift_txt = ("lowered the enrichment" if N["shift_lower"] else "did not raise the enrichment")
    union_txt = ("did not improve on the bout end alone" if N["union_not_better"] else "improved on the bout end alone")
    det = ma.detector_table(N)
    det["Detector or stage"] = det["Detector or stage"].str.replace("+ phase-end window", "+ bout-end window", regex=False)
    T(doc,
      f"Against the eating-period null the bout-end marker kept an enrichment of ×{N['pe_eat_boutend_10_enr']} within 10 s, and "
      f"with minimum pauses of 2 and 4 s the masseter channel yielded {N['pause2_n']} and {N['pause4_n']} bout ends with precision "
      f"proxies of {N['pause2_prec']}% and {N['pause4_prec']}% within 3 s (Table 3). Shifting the marker 2 s after the bout end, or "
      f"to the centre of the window, {shift_txt} (×{N['pc_boutend_p2_3_enr']} and ×{N['pc_boutend_mid_3_enr']} within 3 s), "
      "because many marks fall in the seconds just before or after the bout end (Figure 3a); placing the marker on the PSE "
      f"where one was present, and at the window centre otherwise, {union_txt} (×{N['pc_boutend_or_pse_3_enr']}).")
    table(doc, det, ["Detector or stage", "Events", "Events/min", "Precision %", "Chance %", "Enrichment",
                                      "Recall %"], 2,
          "Concordance of the bout-end marker, detector stages and submental rules with the marks",
          f"Scored within 3 s against {N['n_marks']} marks in {N['n_cohort']} recordings. " + ma._table2_footnote(N))
    table(doc, robustness_table(N), ["Event set and chance model", "Events", "Precision 3 s %", "Chance 3 s %",
                                     "Enrichment 3 s", "Precision 10 s %", "Chance 10 s %", "Enrichment 10 s", "Recall 10 s %"], 3,
          "Robustness of the bout-end marker to chance model, pause threshold and timing offset",
          "Precision, percentage of events with a mark within the tolerance; chance, mean over 1000 circular shifts of the "
          "marks (whole recording unless stated; eating period: shifts restricted to the span from 5 s before the first bout to "
          "the end of the last window); enrichment, observed/chance; recall, percentage of marks with an event within 10 s. "
          "Bout ends use a minimum pause of 3 s unless stated; p-values are given in Additional file 1: S5. PSE, phase-end "
          "submental event.")
    H(doc, "The submental channel during chewing", 2)
    T(doc,
      f"Inside the bouts the submental envelope followed the masseter at every cycle (Figure 4a). At the chewing peak "
      f"({N['xt_peak']} Hz with the 2.56-s segments) the coherence was {N['xt_coh']} (IQR {N['xt_coh_q1']}-{N['xt_coh_q3']}) and "
      f"the phase {N['xt_phase']}° ({N['xt_phase_q1']}° to {N['xt_phase_q3']}°), a lag of {N['xt_ilag']} ms; the cross-correlation "
      f"of the high-passed envelopes peaked at a lag of {N['xt_lag']} ms (within ±50 ms in {N['xt_lag50']}% of participants; "
      f"Figure 4b). The submental amplitude was {N['xt_ratio']} [{N['xt_ratio_q1']}-{N['xt_ratio_q3']}] times the masseter "
      f"amplitude, but the two were only loosely coupled cycle by cycle (within-participant ρ={N['xt_r']} "
      f"[{N['xt_r_q1']}-{N['xt_r_q3']}]; above 0.8 in {N['xt_r08']}%; Figure 4c, Table 4). Over whole recordings, chewing-band "
      f"coherence exceeded surrogates in {N['coh_above']}% of participants and Granger precedence was bidirectional in "
      f"{N['gc_both_sur']}%, with no net direction (Wilcoxon {P(N['net_p'])}; Additional file 1: S13).")
    H(doc, "Contribution of the submental channel", 2)
    T(doc,
      f"Of {N['n_cand']} submental candidates, {N['pct_outwin']}% fell in exclusion zones or outside any window; {N['n_pse']} PSEs "
      f"were accepted in {N['n_valid']}/{N['n_cohort']} participants ({N['pct_valid']}%); the {N['n_zero']} without a PSE carried "
      f"{N['zero_marks']} marks, {N['zero_insc']} in a window. In the ablation (Table 2, Figure 3c) all candidates coincided with "
      f"a mark within 3 s barely above chance (×{N['abl_cand_enr']}, {P(N['abl_cand_p'])}); the window raised the enrichment to "
      f"×{N['abl_window_enr']} and cut the event rate from {N['abl_cand_rate']} to {N['abl_window_rate']} per minute, the event "
      f"criteria left it at ×{N['abl_pse_enr']}, and no rule without the window exceeded ×{N['abl_nowin_max_enr']}. Inside the "
      f"window PSEs were placed at chance at 3 s (×{N['inw3_enr']}, {P(N['inw3_p'])}) and barely better at 5-10 s "
      f"(×{N['inw5_enr']}, ×{N['inw10_enr']}; Additional file 1: S7). At the bout ends, a PSE in the window raised the "
      f"probability of a mark from {N['tt_pse_p0']}% (95% CI {N['tt_pse_lo0']}-{N['tt_pse_hi0']}) to {N['tt_pse_p1']}% "
      f"({N['tt_pse_lo1']}-{N['tt_pse_hi1']}; risk ratio {N['tt_pse_rr']}; Fisher {P(N['tt_pse_p'])}, clustered "
      f"{P(N['tt_pse_gee_p'])}), and any submental candidate from {N['tt_cand_p0']}% to {N['tt_cand_p1']}% (Fisher "
      f"{P(N['tt_cand_p'])}, clustered {P(N['tt_cand_gee_p'])}; Figure 3d). Where a bout end had both a PSE and a mark "
      f"(n={N['pair_n']}), the mark lay {N['pair_end']} s from the bout end and {N['pair_pse']} s from the PSE (median absolute "
      f"offsets; PSE closer in {N['pair_pse_closer']}%, {P(N['pair_p'])}). Template events injected inside the windows were "
      f"recovered in {N['semi1']}% of cases, and the ungated stages fired {N['pilot_chew']} times per minute on chew-only and "
      f"{N['pilot_swal']} on swallow-only pilot recordings (Additional file 1: S9-S10). PSEs lasted {N['pse_dur']} s with "
      f"{N['pse_sub']} sub-peaks ({N['pse_piecemeal_pct']}% multiple, compatible with piecemeal deglutition{cite('ertekin1996')}).")
    T(doc,
      f"The recovery of injected events rose from {N['semi05']}% (95% CI {N['semi05_lo']}-{N['semi05_hi']}) at half the local "
      f"chewing level to {N['semi2']}% ({N['semi2_lo']}-{N['semi2_hi']}) at twice that level. Accepted events sat on a quieter "
      f"masseter than the rejected in-window candidates (ratio to the preceding bout {N['mr_acc']} versus {N['mr_rej']}, "
      f"{P(N['mr_p'])}), and the per-participant PSE ranking was stable to the detector parameters (Spearman at least "
      f"{N['sens_min']}) except for the pause threshold ({N['sens_pause']}) and the adaptive-threshold percentile "
      f"({N['sens_pct']}), which rescale the counts (Additional file 1: S9, S11).")
    H(doc, "Sequence metrics, coupling and within-recording dynamics", 2)
    T(doc,
      f"The first bout lasted {N['first_bout']} s and held {N['cyc_first_bout']} cycles (Table 1); participants with a PSE chewed "
      f"{N['cyc_per_pse']} cycles per PSE. Chewing and submental work rates were correlated (ρ={N['coup_r']}, 95% CI "
      f"{N['coup_lo']} to {N['coup_hi']}, {PF(N['coup_pfdr'])}, n={N['coup_n']}), attenuated after adjustment for body mass index, "
      f"age and gender (ρ={N['part_all']}, {P(N['part_all_p'])}) and not significant after adjustment for body-fat percentage "
      f"alone (ρ={N['part_fat']}, {P(N['part_fat_p'])}); cycle and PSE counts were not correlated (ρ={N['cnt_r']}, "
      f"{PF(N['cnt_pfdr'])}; Table 4). " + within_sentence(N) +
      f" PSE morphology did not change with PSE order (all pFDR>{N['ev_minp']}), and participants without a PSE did not differ "
      f"from the others in age, body composition or chewing amplitude (all p>{N['sb_minp']}; Additional file 1: S14).")
    table(doc, ma.coupling_table(N), ["Measure", "Estimate", "95% CI or IQR", "p"], 4,
          "In-bout co-activation, chewing-submental coupling and within-recording dynamics of the chewing cycle",
          f"Co-activation over {N['xt_n']} participants; coupling in the {N['coup_n']} participants with at least one PSE; "
          f"cycle models over {N['n_cohort']} participants. PSE, phase-end submental event; CI, confidence interval; IQR, "
          "interquartile range; BMI, body mass index; ICC, intraclass correlation coefficient; FDR, false discovery rate; SD, "
          "standard deviation. Co-activation statistics are medians [IQR] across participants; Spearman ρ with bootstrap 95% CI "
          "and FDR-corrected p within the family of five coupling pairs; partial rank correlations with t-based raw p; "
          "mixed-model slopes in SD of the outcome per SD of position in the recording, random intercept and slope per "
          f"participant, Wald 95% CI and FDR-corrected p across outcomes ({N['n_cycles']} cycles; {N['n_cycles_rate']} for the "
          "instantaneous rate, undefined for the first cycle of each bout).")

    # ---------- Discussion ----------
    H(doc, "Discussion", 1)
    T(doc,
      "A single masseter channel locates the terminal swallow of a chewing bout. The end of a bout of jaw-elevator activity had "
      f"a signalled swallow within 3 s twice as often as chance and within 10 s in {N['pc_boutend_10_prec']}% of cases against "
      f"{N['pc_boutend_10_null']}% by chance; the in-window marks followed the bout end by about a second, a lag that includes "
      "the hand raise, the key press and the log resolution, so the terminal swallow lies within about a second of the last "
      "chewing cycle. Two thirds of the signalled swallows, however, occurred while chewing continued, as the process model of "
      f"feeding predicts for solid food{cite('hiiemae1999,palmer1992')}, and a quarter of the participants signalled no swallow "
      "at any bout end. The device therefore locates the terminal swallow of a bout, not the swallows that occur while chewing "
      "continues.")
    H(doc, "Bout ends as a swallow-timing marker", 2)
    T(doc,
      "The result does not depend on the chance model or on the bout definition: the enrichment was similar against a null "
      "confined to the eating period and with pause thresholds of 2 to 4 s, and it fell when the marker was moved later in the "
      "window. It places the bout end beside the acoustic and piezoelectric approaches that time swallows during "
      f"eating{cite('sazonov2008,sazonov2010,kalantarian2015')}, with the difference that it needs no sensor beyond the chewing "
      "channel. It was, however, assessed against a swallow signalled by the participant rather than against an instrumental "
      "or annotated reference, so the figures are concordance against chance rather than sensitivity and specificity.")
    H(doc, "What the submental channel records during chewing", 2)
    T(doc,
      "The co-activation analysis shows why the submental channel adds little during eating: inside the bouts it was locked to "
      "the masseter at zero lag at the chewing frequency, not shifted by the fraction of a cycle that antagonist alternation "
      f"would produce. Zero lag is also the signature of volume-conducted crosstalk{cite('deluca1988,winter1994,farina2002')}. In limb "
      f"muscles crosstalk between antagonists recorded at separate sites was negligible{cite('winter1994')}, but this set-up cannot "
      "exclude it: both reference electrodes lie on the zygomatic arch near the masseter origin and the modules share a ground. "
      "Two observations argue against a scaled copy of the masseter, an amplitude ratio of about 0.8 and a "
      "cycle-by-cycle correlation of only 0.4, but neither excludes a substantial crosstalk component, which can reach a fifth "
      f"of the signal between neighbouring muscles{cite('winter1994')}, and envelope amplitudes are further shaped by tissue "
      f"filtering and amplitude cancellation{cite('farina2004')}. In-phase co-contraction of the floor-of-mouth and tongue muscles "
      f"during the closing stroke{cite('matsuo2008,palmerpm1999')} is a plausible physiological source; only a clench and "
      "jaw-opening task without chewing can separate the two. Either way, during chewing the submental amplitude follows "
      f"mastication{cite('monaco2008')}, no amplitude or dominance rule separates swallows from chewing, and the sensitivities "
      f"above 90% of submental detectors on command swallows{cite('constantinescu2018,schultheiss2014,mercado2025')} do not "
      f"transfer to eating{cite('amft2008')}.")
    H(doc, "The phase-end submental event detector", 2)
    T(doc,
      "The PSE detector, gated on the bout ends, is not a better swallow marker than the bout end itself: it recovered fewer "
      "marks, was not closer to them, and inside the window its placement was at chance at 3 s and barely above it at 10 s. Its "
      "one contribution, a modest increase in the probability of a signalled swallow at a bout end, was also obtained from any "
      "submental candidate and did not survive clustering by participant. PSE counts are therefore counts of candidate bursts, "
      "not swallow counts, and their morphology is descriptive.")
    H(doc, "Counting chewing cycles", 2)
    T(doc,
      "Counting chewing cycles as envelope peaks corrected our earlier pipeline, whose run-based count merged about three "
      "cycles whenever the envelope floor stayed above 1 a.u. The corrected frequency of about 1.6 Hz agrees with jaw-elevator "
      f"sEMG and jaw-tracking studies{cite('castroflorio2008,po2011')}, and cycles per bout fall in the range of the swallowing "
      f"threshold for solid foods{cite('pereira2016,okada2007')}. Wearable chew counters are usually validated against video "
      f"annotation{cite('farooq2016')}; the spectral peak used here is a threshold-free check that any device can compute. Across "
      "the recording the cycles became shorter and faster, with slightly larger peaks, as expected while a solid sample is "
      f"reduced{cite('pereira2016')}, although the effects are small and the models ignore the serial correlation of successive "
      "cycles. Chewing time, work and work rate integrate the envelope and were unaffected, so the findings of the earlier "
      f"reports that rest on them{cite('riente2024,riente2025')} stand; the quantities that rest on the run count (number of "
      "chews, cycle time and ratios built on them) vary with the envelope floor by a factor of 1.6 to 4.7, cannot be rescaled by "
      "a constant and should be re-derived with the peak-based count.")
    H(doc, "Implications for wearable monitoring and rehabilitation", 2)
    T(doc,
      "Three practical implications follow. First, a masseter channel alone gives the timing of the terminal swallow of each "
      "bout together with the number of bouts, the cycles per bout, the chewing frequency and the time to the first pause; these "
      f"are the variables targeted by interventions on eating rate and chewing{cite('zhu2014,robinson2014')} and by the "
      f"rehabilitation of chewing and swallowing in older adults and in people with dysphagia{cite('crary2004,fujishima2019')}, "
      "and they can be recorded during a short seated meal without a submental electrode. Second, a submental channel intended "
      "to count swallows during meals must be validated during chewing rather than on command swallows, with a clench and "
      "jaw-opening task to quantify crosstalk and with full reporting of electrode size, inter-electrode distance and reference "
      f"placement, which govern crosstalk pick-up{cite('winter1994,hermens2000,stepp2012')}. Third, chewing-cycle counts should be "
      "derived from envelope peaks and checked against the spectral peak, because threshold-crossing counts depend on the "
      "envelope floor, which varies with the participant, the montage and the device.")
    H(doc, "Limitations", 2)
    T(doc,
      "The reference is a swallow signalled by the participant and logged by one operator at 1-s resolution, without blinding "
      "or repeat marking, so only concordance against chance, not accuracy, is reported; raising a hand may itself create the "
      "pause that defines a bout end; swallows during pauses shorter than 3 s are absorbed into bouts, although the result held "
      "for thresholds of 2 to 4 s; the single solid food sample [TO CONFIRM] leaves meals with bites, talking and drinking "
      "untested; the detector thresholds were developed on these recordings, in device-specific units, without a held-out set; "
      "crosstalk was argued from indirect evidence; each participant was recorded once, so the test-retest reliability of the "
      "sequence metrics is unknown, although masseter sEMG is reproducible across sessions when electrodes are repositioned "
      f"with care{cite('castroflorio2005')}; and {N['dys_n']} participants ({N['dys_pct']}%) reported some swallowing difficulty, so the "
      "cohort is not a strictly healthy one. Future work should add a synchronised instrumental reference such as "
      f"videofluoroscopy or validated cervical sensing{cite('martinharris2008,dudik2015')}, clench and jaw-opening tasks to "
      "quantify crosstalk, repeated sessions, several foods and clinical populations, including people with dysphagia, in whom "
      "the bout structure itself may change.")

    # ---------- Conclusions ----------
    H(doc, "Conclusions", 1)
    T(doc,
      "In adults eating a solid food sample, the bout ends of the masseter sEMG sequence located the terminal swallows of "
      "eating, so a wearable chewing monitor already carries swallow-timing information together with the chewing frequency and "
      "the structure of the masticatory sequence. During chewing, a submental channel was dominated by in-phase masticatory "
      "activity and added little to swallow timing; submental swallow detectors intended for meals should therefore be "
      "validated during chewing, with an explicit crosstalk check. The pipeline is public, so that these claims can be tested "
      "against an instrumental reference.")
    N["main_words"] = _WORDS["main"]

    # ---------- back matter ----------
    H(doc, "List of abbreviations", 1)
    for a in ["a.u.: arbitrary units", "BMI: body mass index", "CI: confidence interval", "FDR: false discovery rate",
              "GEE: generalised estimating equation", "ICC: intraclass correlation coefficient", "IQR: interquartile range",
              "PSE: phase-end submental event", "SD: standard deviation", "sEMG: surface electromyography",
              "STROBE: Strengthening the Reporting of Observational Studies in Epidemiology"]:
        para(doc, a)
    H(doc, "Supplementary Information", 1)
    para(doc, "Additional file 1 (.docx). Supplementary methods, tables and figures. S1 participant flow; S2 recording system and "
              "protocol; S3 chewing-cycle detection and comparison with the legacy run count; S4 software reproduction; S5 marks "
              "and bout-end timing (chance models, pause thresholds, 2x2 tables, paired timing); S6 detector parameters and "
              "rejection funnel; S7 chance-level nulls of the PSE detector; S8 ablation and baseline rules; S9 semi-synthetic "
              "injection and plausibility; S10 task-isolated pilot; S11 parameter sensitivity; S12 in-bout co-activation; S13 "
              "coherence and Granger precedence; S14 PSE morphology, mixed models and participants without a PSE.")
    para(doc, "Additional file 2 (.docx). STROBE checklist for cross-sectional studies, with the location of each item in the manuscript.")
    _declarations(doc)
    _references(doc)
    _figure_legends(doc, N)
    return doc


def cohort_table_j(N):
    """Table 1 with the number of participants contributing to each row (STROBE item 14b)."""
    demo, dvs, PSUB = N["demo"], N["dvs"], N["PSUB"]
    def nn(s):
        return str(int(pd.to_numeric(s, errors="coerce").notna().sum()))
    rows = [("Participants, n", str(len(demo)), str(len(demo))),
            ("Gender (self-reported), women / men", f"{N['women']} / {N['men']}", nn(demo.age)),
            ("Age, years", _iqr(demo.age, 0), nn(demo.age)),
            ("Height, cm", N["height"], nn(demo.height_cm)),
            ("Weight, kg", N["weight"], nn(demo.weight_kg)),
            ("Body mass index, kg/m2", N["bmi"], nn(demo.bmi)),
            ("Body fat, %", N["fat"], nn(demo.fat_pct)),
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
            ("Legacy run-based chew count, n", N["leg_n"], nn(demo.chew_n_legacy)),
            ("Legacy run duration, s", N["leg_tcyc_iqr"], nn(demo.chew_tcyc_legacy_s)),
            ("Signalled swallows (marks) per recording, n", _iqr(PSUB.n_marks, 0), nn(PSUB.n_marks)),
            ("Bout ends followed by a mark, fraction", _iqr(PSUB.frac_bout_ends_with_mark, 2), nn(PSUB.frac_bout_ends_with_mark)),
            ("Participants with at least one PSE, n (%)", f"{N['n_valid']} ({N['pct_valid']}%)", str(len(demo))),
            ("PSEs per participant, n", N["pse_n_med"], nn(dvs.swallow_n)),
            ("PSE rate, per min", N["pse_rate"], nn(dvs.swallow_rate_per_min)),
            ("Chewing cycles per PSE, n", N["cyc_per_pse"], nn(dvs.chews_per_swallow)),
            ("Submental work rate during PSEs, a.u.", N["sw_wr"], nn(dvs.swallow_work_rate)),
            ("Self-reported swallowing difficulty, n (%)", f"{N['dys_n']} ({N['dys_pct']}%)", nn(demo.dysphagia.map(lambda v: 1 if isinstance(v, str) else np.nan)))]
    return pd.DataFrame(rows, columns=["Characteristic", "Value", "n"])


def robustness_table(N):
    PC = N["PC"]; PEE = pd.read_csv(TAB / "PE_boutend_concordance_eating.csv"); PAU = N["PAU"]
    def row(label, df, det, extra=None):
        d = df[df.detector == det].set_index("tol_s")
        r3, r10 = d.loc[3.0], d.loc[10.0]
        return (label, f"{int(r3.n_events)}", _pct(r3.precision), _pct(r3.null_precision_mean), f"{r3.enrichment:.2f}",
                _pct(r10.precision), _pct(r10.null_precision_mean), f"{r10.enrichment:.2f}", _pct(r10.recall))
    rows = [row("Bout end, whole-recording null", PC, "boutend"),
            row("Bout end, eating-period null", PEE, "boutend"),
            row("Bout end, minimum pause 2 s", PAU, "pause2"),
            row("Bout end, minimum pause 4 s", PAU, "pause4"),
            row("Bout end + 2 s", PC, "boutend_p2"),
            row("Bout end + 3.5 s (window centre)", PC, "boutend_mid"),
            row("PSE where present, else bout end + 3.5 s", PC, "boutend_or_pse"),
            row("PSE detector, whole-recording null", PC, "pse"),
            row("PSE detector, eating-period null", PEE, "pse")]
    return pd.DataFrame(rows, columns=["Event set and chance model", "Events", "Precision 3 s %", "Chance 3 s %", "Enrichment 3 s",
                                       "Precision 10 s %", "Chance 10 s %", "Enrichment 10 s", "Recall 10 s %"])


def _declarations(doc):
    H(doc, "Declarations", 1)
    H(doc, "Ethics approval and consent to participate", 2)
    para(doc, "The study was approved by the Ethics Committee of Università Cattolica del Sacro Cuore (ID 3147) [TO CONFIRM: full "
              "name of the committee and date of approval] and conformed to the Declaration of Helsinki. All participants gave "
              "written informed consent [TO CONFIRM: parental consent and assent for the minors who were recorded but excluded "
              "from the analyses].")
    H(doc, "Consent for publication", 2)
    para(doc, "Not applicable.")
    H(doc, "Availability of data and materials", 2)
    para(doc, "The datasets analysed during the current study are not publicly available because they are physiological recordings "
              "of human participants [TO CONFIRM: restriction stated in the ethics approval or consent form], but are available from "
              f"the corresponding author on reasonable request. The analysis code is publicly available{cite('code')}. Project name: "
              "chewing and swallowing sEMG analysis pipeline. Project home page: https://github.com/Metabolic-Intelligence-Lab/"
              "chewing_2006. Archived version: [TO CONFIRM: Zenodo DOI of the release used for this article]. Operating system: "
              "platform independent. Programming language: Python 3.9. Other requirements: NumPy, SciPy, pandas, statsmodels, "
              "matplotlib, python-docx. Licence: CC BY 4.0. Any restrictions to use by non-academics: none.")
    H(doc, "Competing interests", 2)
    para(doc, "The authors declare that they have no competing interests.")
    H(doc, "Funding", 2)
    para(doc, "[TO CONFIRM: funding sources and the role of any funder; otherwise: 'This research received no specific grant from "
              "any funding agency in the public, commercial or not-for-profit sectors.']")
    H(doc, "Authors' contributions", 2)
    para(doc, "AR conceived and designed the study, acquired and analysed the data and drafted the manuscript. SC and RE developed the "
              "acquisition system and software and curated the data. MDS provided resources and supervision and revised the "
              "manuscript critically. GM conceived and designed the study, developed the methodology, analysed the data, supervised "
              "the work and revised the manuscript critically. All authors read and approved the final manuscript.")
    H(doc, "Acknowledgements", 2)
    para(doc, "The authors thank the volunteers who took part in the study. [TO CONFIRM: other contributors who do not meet the "
              "authorship criteria, for example those who ran the acquisitions.]")


def _references(doc):
    H(doc, "References", 1)
    for i, k in enumerate(cite.order, start=1):
        para(doc, f"{i}. " + _vancouver(REFS[k]), size=10)


FIG_FILES = {1: "fig1_setup_pipeline.png", 2: "fig_cycle_detector.png", 3: "fig2_boutend.png", 4: "fig3_coactivation.png"}


def _figure_legends(doc, N):
    H(doc, "Figure titles and legends", 1)
    feat = N["CY"].p_fdr.idxmin()
    legends = [
        (1, "Recording set-up and processing pipeline",
         "(a) Electrode placement (schematic): masseter channel on the left cheek and submental channel under the chin, each with "
         "a reference electrode on the zygomatic arch. (b) Signal chain from the electrodes to the stored envelopes, and the offline "
         "stages: masticatory bouts and chewing cycles on the masseter channel, phase-end submental events (PSEs) on the submental "
         "channel. (c) A representative recording: masseter and submental envelopes, masticatory bouts with their ends, bout-end "
         "windows, chewing cycles, submental candidates rejected and accepted as PSEs, and the marks (swallows signalled by the "
         "participant and logged by the operator)."),
        (2, "Peak-based chewing-cycle count compared with the legacy run count",
         "(a) Masseter envelope over 8 s inside a bout of participant 11 with the detected cycle peaks and their onset-offset "
         "spans; the dotted line marks the 1-a.u. threshold of the legacy run count. (b) Legacy chews per second of chewing versus "
         "peak cycles per second, one point per recording (dashed: identity). (c) Merging factor (cycles per legacy chew) versus "
         "the 10th percentile of the masseter envelope inside bouts (symmetric logarithmic axis; dotted line: 1 a.u.). (d) Cycle "
         "rate, the reciprocal of the median inter-cycle interval, versus the spectral peak of the masseter envelope (dashed: "
         "identity)."),
        (3, "Bout ends and the signalled swallows",
         "(a) Offset of every mark to the nearest bout end, pooled over recordings; the bout-end window is shaded. (b) Precision "
         "proxy, the percentage of events with a mark within the tolerance, for the masseter-only bout-end marker and for the PSE "
         "detector, against their circular-shift chance levels. (c) Precision proxy within 3 s for the bout-end marker, each stage "
         "of the PSE detector and the rules without the window (bars) against chance (markers); numbers give the fraction of marks "
         "recovered. (d) Percentage of bout ends followed by a mark in the window when a PSE, or any submental candidate, is "
         "present or absent in the window (Wilson 95% intervals; Fisher's exact test, uncorrected for clustering by participant)."),
        (4, "The submental channel during chewing, and within-recording dynamics of the chewing cycle",
         "(a) Both envelopes over 8 s inside a masticatory bout of participant 11, with the detected chewing cycles. (b) Lag of the "
         "peak cross-correlation of the high-passed envelopes inside bouts, one value per participant (positive: submental after "
         "masseter). (c) Cycle-by-cycle amplitude coupling, the within-participant Spearman correlation between the masseter peak "
         "of each cycle and the submental maximum within ±0.1 s. (d) Chewing-cycle " + CYLAB[feat] + " (z-scored) across deciles "
         "of position in the recording, mean and 95% confidence interval over cycles (descriptive, cycles treated as "
         "independent), with the mixed-model slope."),
    ]
    for n, title, legend in legends:
        para(doc, legend, bold_lead=f"Figure {n}. {title}. ", size=11)


# ============================================================ STROBE checklist (Additional file 2)
STROBE_ITEMS = [
    ("1a", "Title and abstract", "Indicate the study design with a commonly used term in the title or the abstract", "Title; Abstract, Methods"),
    ("1b", "Title and abstract", "Provide an informative and balanced summary of what was done and what was found", "Abstract"),
    ("2", "Background/rationale", "Explain the scientific background and rationale", "Background, paragraphs 1-3"),
    ("3", "Objectives", "State specific objectives, including any prespecified hypotheses", "Background, last paragraph"),
    ("4", "Study design", "Present key elements of study design early in the paper", "Methods, Study design and participants"),
    ("5", "Setting", "Describe the setting, locations and relevant dates of recruitment and data collection", "Methods, Study design and participants; Additional file 1: S1 [TO CONFIRM: recruitment setting]"),
    ("6a", "Participants", "Give the eligibility criteria, and the sources and methods of selection of participants", "Methods, Study design and participants [TO CONFIRM: inclusion/exclusion criteria]"),
    ("7", "Variables", "Clearly define all outcomes, exposures, predictors, potential confounders and effect modifiers", "Methods, Masticatory bouts and chewing cycles; Marks and bout-end timing; Submental channel; In-bout co-activation; Sequence metrics"),
    ("8", "Data sources/measurement", "For each variable of interest, give sources of data and details of methods of assessment", "Methods, Recording system and protocol; Additional file 1: S2, S3, S6"),
    ("9", "Bias", "Describe any efforts to address potential sources of bias", "Methods, Marks and bout-end timing (chance models, eating-period null); Submental channel (thresholds not fitted to the marks); Discussion, Limitations"),
    ("10", "Study size", "Explain how the study size was arrived at", "Methods, Study design and participants (no a priori calculation; all eligible recordings)"),
    ("11", "Quantitative variables", "Explain how quantitative variables were handled in the analyses", "Methods, Sequence metrics; Statistical analysis"),
    ("12a", "Statistical methods", "Describe all statistical methods, including those used to control for confounding", "Methods, Marks and bout-end timing; Statistical analysis; Sequence metrics (partial correlations)"),
    ("12b", "Statistical methods", "Describe any methods used to examine subgroups and interactions", "Not applicable (no subgroup analyses)"),
    ("12c", "Statistical methods", "Explain how missing data were addressed", "Methods, Study design and participants; Additional file 1: S1 (no imputation, available-case analyses); Table 1 (n per variable)"),
    ("12d", "Statistical methods", "If applicable, describe analytical methods taking account of the sampling strategy", "Not applicable (convenience sample, unweighted)"),
    ("12e", "Statistical methods", "Describe any sensitivity analyses", "Methods, Marks and bout-end timing (eating-period null, pause thresholds); Table 3; Additional file 1: S5, S11"),
    ("13a", "Participants", "Report numbers of individuals at each stage of the study", "Methods, Study design and participants; Additional file 1: S1"),
    ("13b", "Participants", "Give reasons for non-participation at each stage", "Methods, Study design and participants (minors, recordings without a database record)"),
    ("13c", "Participants", "Consider use of a flow diagram", "Additional file 1: S1 (flow described in text)"),
    ("14a", "Descriptive data", "Give characteristics of study participants", "Results, Cohort; Table 1"),
    ("14b", "Descriptive data", "Indicate number of participants with missing data for each variable of interest", "Table 1 (column n)"),
    ("15", "Outcome data", "Report numbers of outcome events or summary measures", "Results; Tables 2-4"),
    ("16a", "Main results", "Give unadjusted estimates and, if applicable, confounder-adjusted estimates and their precision", "Results; Tables 2-4"),
    ("16b", "Main results", "Report category boundaries when continuous variables were categorised", "Not applicable"),
    ("16c", "Main results", "If relevant, consider translating estimates of relative risk into absolute risk", "Results, Contribution of the submental channel (absolute probabilities and risk ratio)"),
    ("17", "Other analyses", "Report other analyses done, e.g. analyses of subgroups and interactions, and sensitivity analyses", "Results, Bout ends; Table 3; Additional file 1: S5-S13"),
    ("18", "Key results", "Summarise key results with reference to study objectives", "Discussion, first paragraph"),
    ("19", "Limitations", "Discuss limitations, taking into account sources of potential bias or imprecision", "Discussion, Limitations"),
    ("20", "Interpretation", "Give a cautious overall interpretation of results", "Discussion; Conclusions"),
    ("21", "Generalisability", "Discuss the generalisability (external validity) of the study results", "Discussion, Limitations; Implications for wearable monitoring and rehabilitation"),
    ("22", "Funding", "Give the source of funding and the role of the funders", "Declarations, Funding [TO CONFIRM]"),
]


def build_strobe(doc):
    p = doc.add_paragraph(); r = p.add_run("Additional file 2. STROBE checklist (cross-sectional studies)"); r.bold = True; r.font.size = Pt(13)
    para(doc, TITLE, italic=True, size=10)
    para(doc, "Items paraphrased from the STROBE statement (von Elm et al., Lancet 2007); location refers to the section headings of "
              "the main manuscript and to Additional file 1.", size=10)
    t = doc.add_table(rows=1, cols=4); t.style = "Table Grid"
    for j, hd in enumerate(["Item", "Topic", "Recommendation", "Where reported"]):
        c = t.rows[0].cells[j]; c.text = hd
        for pp in c.paragraphs:
            pp.paragraph_format.line_spacing = 1.0
            for rr in pp.runs:
                rr.bold = True; rr.font.size = Pt(9)
    for item in STROBE_ITEMS:
        cells = t.add_row().cells
        for j, v in enumerate(item):
            cells[j].text = v
            for pp in cells[j].paragraphs:
                pp.paragraph_format.line_spacing = 1.0
                for rr in pp.runs:
                    rr.font.size = Pt(9)
    return doc


# ============================================================ cover letter
def build_cover(doc, N):
    for s in ["Rome, [date]", "The Editors", "Journal of NeuroEngineering and Rehabilitation", "", "Dear Editors,"]:
        para(doc, s)
    para(doc, f"Please consider the enclosed Research article, \"{TITLE}\", for publication in the Journal of NeuroEngineering and "
              "Rehabilitation.")
    para(doc, "Chewing and swallowing are the neuromuscular core of eating and targets of rehabilitation in older adults, in people "
              "with dysphagia and in interventions on eating rate, yet wearable monitors rarely measure both during real meals, and "
              "submental surface-electromyography swallow detectors are validated on command swallows rather than during chewing. "
              f"In {N['n_cohort']} adults eating a solid food sample we show that the masticatory sequence recorded by a single "
              "masseter channel locates the terminal swallow of each chewing bout: a bout end had a participant-signalled swallow "
              "within 3 s twice as often as chance, a result that holds against a chance model confined to the eating period and "
              "for different bout definitions. We also show why a submental channel adds little during eating: inside the bouts it "
              "is locked to the masseter at zero lag at the chewing frequency, co-activation and/or crosstalk that no amplitude rule "
              "separates from swallows, and a detector gated on the bout ends is not a better swallow marker than the bout end "
              "itself. Finally, we correct the chewing-cycle count of our earlier pipeline, which merged about three cycles into "
              "one, and report cycle-level metrics at a physiological 1.6 Hz.")
    para(doc, "We believe the work fits the journal's scope at the intersection of neuroscience, biomedical engineering and "
              "rehabilitation: it evaluates a wearable neuromuscular monitor of feeding, states what it can and cannot measure, and "
              "draws practical consequences for the design and validation of chewing and swallowing monitors used in "
              "rehabilitation. The journal has published related work on swallowing sensing by cervical auscultation and "
              "accelerometry, which our study complements for the chewing phase.")
    para(doc, "Regarding journal policies: the study is reported according to STROBE (checklist enclosed as Additional file 2); the "
              "analysis code is public and every number in the manuscript is regenerated from the analysis tables and checked "
              "automatically; the raw recordings are available on reasonable request; and the use of a large language model is "
              "documented in the Methods. No instrumental swallow reference was available, so all detectors are characterised by "
              "concordance against circular-shift chance levels, never as accuracy.")
    para(doc, "Competing interests: the authors declare that they have no competing interests.")
    para(doc, "All authors have approved the manuscript for submission. Its content has not been published and is not under "
              "consideration for publication elsewhere. [OPTIONAL: An earlier version was reviewed by another journal; the present "
              "version was substantially re-analysed and reframed.]")
    para(doc, "Suggested reviewers: [name, institution, institutional e-mail, ORCID] x 3-5 [TO INSERT]. Reviewers we would prefer not "
              "to review the manuscript: [optional].")
    para(doc, "Thank you for considering our work.")
    para(doc, "Sincerely,")
    para(doc, "Giuseppe Maulucci, on behalf of all authors")
    return doc


# ============================================================ build
def _plain_doc():
    d = Document(); d.styles["Normal"].font.name = "Calibri"; d.styles["Normal"].font.size = Pt(11)
    return d


def build():
    REPORT.mkdir(exist_ok=True)
    N = numbers_jner()
    cite.order.clear()
    main = _doc(); build_main(main, N)
    main.save(str(REPORT / "JNER_Manuscript.docx"))
    af1 = _plain_doc(); ma.build_supp(af1, N, header="Additional file 1", title=TITLE, cycle_fig_in_main="Figure 2", extended=False)
    af1.save(str(REPORT / "JNER_Additional_file_1.docx"))
    af2 = _plain_doc(); build_strobe(af2); af2.save(str(REPORT / "JNER_Additional_file_2_STROBE.docx"))
    cl = _plain_doc(); build_cover(cl, N); cl.save(str(REPORT / "JNER_Cover_Letter.docx"))
    cite.order.clear()
    prev = _doc(); build_main(prev, N)
    for n in sorted(FIG_FILES):
        p = prev.add_paragraph(); p.add_run(f"Figure {n}").bold = True
        prev.add_picture(str(FIG / FIG_FILES[n]), width=Inches(6.3))
    prev.save(str(REPORT / "JNER_preview_with_figures.docx"))
    print(f"      JNER manuscript: main text {N['main_words']} words; abstract {N['abstract_words']} words (limit 350); "
          f"{len(cite.order)} references")
    return N


if __name__ == "__main__":
    build()
