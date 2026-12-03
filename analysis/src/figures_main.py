"""Composite main-text figures for the JOR manuscript (built from the pipeline
tables and one example recording). Run after run_all.py.

  fig1_setup_pipeline.png  (a) electrode placement schematic, (b) signal chain,
                           (c) schematic of the extracted variables (synthetic envelope) and their list
  fig_example_recording.png  (Supporting Information Figure S6) one real recording with bouts, bout ends,
                           windows, marks, cycle peaks, rhythm gaps, candidates and PSEs
  fig2_boutend.png         chewing pauses in the cohort: (a) marks relative to the nearest
                           bout end, (b) precision proxy vs tolerance (bout ends,
                           rhythm gaps, PSE detector), (c) marks recovered vs
                           tolerance (bout ends, bout ends + gaps, PSE detector),
                           (d) chewing rate around the marks signalled during chewing
  (fig3_confirmation.png   main Figure 3, the confirmation session, is drawn by confirmation.py)
  fig_submental.png        (Supporting Information S12) submental channel: (a) both envelopes
                           inside a bout, (b) time-domain lag, (c) cycle-wise amplitude coupling,
                           (d) ablation at 3 s, (e) P(mark | submental event) at bout ends
  fig_within_episode.png   (Supporting Information S14) within-episode dynamics of the
                           chewing cycle
  (fig_toc.png             graphical table of contents, 60 x 50 mm, is drawn by figures_rhythm.py; fig_toc() here is
                            the revision-h version)
"""
from __future__ import annotations

import pathlib

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Ellipse, FancyBboxPatch, FancyArrowPatch, Circle, Polygon
from matplotlib.ticker import MaxNLocator

import official
import internal_validation as iv
import rhythm_gaps as rg
from ablation import ORDER

OUT = pathlib.Path(__file__).resolve().parents[1] / "outputs"
TAB = OUT / "tables"
FIG = OUT / "figures"
BLUE, ORANGE, GREEN, RED, GREY, NAVY, GOLD, TEAL = "steelblue", "darkorange", "seagreen", "crimson", "0.55", "#1F3A5F", "gold", "teal"
EXAMPLE_ID = 11
PRE_S, POST_S = 1.0, 8.0


def _box(ax, x, y, w, h, title, body, fc="#EAF1F8"):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.03",
                                linewidth=1.2, edgecolor=NAVY, facecolor=fc, transform=ax.transAxes, clip_on=False))
    ax.text(x + w / 2, y + h - 0.06, title, ha="center", va="top", fontsize=8.5, fontweight="bold",
            color=NAVY, transform=ax.transAxes)
    ax.text(x + w / 2, y + 0.04, body, ha="center", va="bottom", fontsize=7.2, transform=ax.transAxes)


def _arrow(ax, x0, y0, x1, y1):
    ax.add_patch(FancyArrowPatch((x0, y0), (x1, y1), arrowstyle="-|>", mutation_scale=12,
                                 linewidth=1.2, color=NAVY, transform=ax.transAxes))


def _example(raw_dir, phases_dir):
    res = official.analyze_all(raw_dir, ids={EXAMPLE_ID})
    ctx = iv._load_context(raw_dir, phases_dir, res)
    return res[EXAMPLE_ID][1], ctx[0]


INK = "#222222"


def _example_axes(ax, raw_dir, phases_dir, title):
    """One real recording of the cohort with every detected event (Supporting Information Figure S6)."""
    ex, c = _example(raw_dir, phases_dir)
    fs = ex["fs"]; mast, deg = ex["mast"], ex["deg"]; t = np.arange(len(mast)) / fs
    cand, _ = iv.enumerate_candidates(deg, mast, ex["phases"])
    allowed = official.build_allowed_zones(ex["phases"], len(deg))
    cyc = pd.read_csv(OUT / "chew_cycles.csv"); cyc = cyc[cyc.ID == EXAMPLE_ID]
    ax.plot(t, mast, lw=.6, color=BLUE, label="masseter envelope")
    ax.plot(t, deg, lw=.6, color=ORANGE, alpha=.9, label="submental envelope")
    for s, e in ex["phases"]:
        ax.axvspan(s / fs, e / fs, color=GREEN, alpha=.10, lw=0)
    for s, e in allowed:
        ax.axvspan(s / fs, e / fs, color=GOLD, alpha=.22, lw=0)
    ymax = max(mast.max(), deg.max()) * 1.18
    for _s, e in ex["phases"]:
        ax.axvline(e / fs, color=GREEN, lw=1.4, ls="-", alpha=.9)
    ax.scatter(cyc.t_peak_s, cyc.peak, s=6, color=NAVY, zorder=4, label="chewing cycle")
    gaps = rg.gap_events(c, cyc.sort_values("t_peak_s"))
    for _mid, tl, tr, _r in gaps:          # effective-rate seconds -> plot axis (index / nominal rate)
        ax.axvspan(tl * float(c["fs"]) / fs, tr * float(c["fs"]) / fs, ymin=0, ymax=0.06, color=TEAL, alpha=.8, lw=0)
    ax.axvspan(0, 0, color=TEAL, alpha=.8, label="rhythm gap (masseter)")
    rej = cand[~cand.accepted]; acc = cand[cand.accepted]
    ax.scatter(rej.peak_idx / fs, deg[rej.peak_idx.astype(int)] + 0.03 * ymax, marker="v", s=20, color=GREY, zorder=4, label="submental candidate rejected")
    ax.scatter(acc.peak_idx / fs, deg[acc.peak_idx.astype(int)] + 0.03 * ymax, marker="v", s=40, color=RED, zorder=5, label="PSE (accepted)")
    for l, r in ex["events"]:
        ax.axvspan(l / fs, r / fs, color=RED, alpha=.25, lw=0)
    # marks are in true seconds; the plot axis is sample index / nominal rate
    mk = np.asarray(c["annots"], float) * float(c["fs"]) / fs
    ax.scatter(mk, np.full(len(mk), 0.95 * ymax), marker="|", s=220, color="k", lw=1.8, zorder=6, label="mark (signalled swallow)")
    ax.plot([], [], color=GREEN, lw=1.4, label="bout end")
    ax.set_xlim(0, t[-1]); ax.set_ylim(0, ymax)
    ax.set_xlabel("time (s)"); ax.set_ylabel("envelope (a.u.)")
    ax.set_title(title, fontsize=9.5, fontweight="bold", loc="left")
    ax.legend(loc="upper right", fontsize=7, ncol=4, frameon=False, bbox_to_anchor=(1.0, 0.93))
    ax.tick_params(labelsize=8)


def fig_example_recording(raw_dir, phases_dir, out):
    fig, ax = plt.subplots(figsize=(13, 4.9))
    fig.subplots_adjust(left=0.05, right=0.99, top=0.90, bottom=0.12)
    _example_axes(ax, raw_dir, phases_dir, "A recording of the cohort with every detected event")
    fig.savefig(out, dpi=300); plt.close(fig)


def _variables_schematic(ax, axb):
    """Panel (c) of Figure 1: an idealised masseter envelope (synthetic, not real data) annotated with the variables
    extracted by the pipeline, and a box listing them (key variables in bold). The definitions are those of Methods 2.3-2.4."""
    fs = 100.0
    t = np.arange(0, 25.5, 1 / fs)
    rng = np.random.default_rng(7)
    p1 = np.r_[np.arange(1.8, 6.0, 0.64), np.arange(7.30, 10.6, 0.64)]     # bout 1, one interval of 2.6 x the median
    p2 = np.arange(15.2, 22.1, 0.62)                                          # bout 2
    peaks = np.r_[p1, p2]
    amp = 70 + 45 * rng.random(peaks.size)
    amp[7] *= 0.55                                                            # first cycle after the swallow: weaker
    amp[8] *= 0.8
    env = 4 + 2.5 * rng.random(t.size)
    for pk, am in zip(peaks, amp):
        env += am * np.exp(-0.5 * ((t - pk) / 0.075) ** 2)
    pk_y = env[np.searchsorted(t, peaks)]
    bouts = [(1.55, 10.75), (14.95, 22.3)]
    gap = (p1[6], p1[7])                                                      # 5.64 -> 7.30 s (1.66 s = 2.6 x 0.64 s)
    marks = [6.9, 12.3, 23.85]
    y_bar, y_mark = 178, 207

    ax.plot(t, env, color=BLUE, lw=1.0, zorder=2)
    ax.scatter(peaks, pk_y, s=18, color=NAVY, zorder=4)
    for s_, e_ in bouts:                                                      # bouts and bout ends
        ax.plot([s_, e_], [y_bar, y_bar], color=GREEN, lw=7, solid_capstyle="butt")
        ax.vlines(e_, 0, y_bar, color=GREEN, lw=2.0, zorder=3)
    n1, n2 = len(p1), len(p2)
    ax.text(np.mean(bouts[0]), y_bar + 7, f"masticatory bout ({bouts[0][1] - bouts[0][0]:.1f} s, {n1} cycles)", ha="center",
            va="bottom", fontsize=9, color=INK, zorder=5, bbox=dict(boxstyle="square,pad=0.15", fc="white", ec="none"))
    ax.text(np.mean(bouts[1]), y_bar + 7, f"bout ({bouts[1][1] - bouts[1][0]:.1f} s, {n2} cycles)", ha="center", va="bottom",
            fontsize=9, color=INK, zorder=5, bbox=dict(boxstyle="square,pad=0.15", fc="white", ec="none"))
    ax.text(bouts[0][1] - 0.15, y_bar - 14, "bout end", ha="right", va="center", fontsize=9, color=INK, fontweight="bold")
    ax.annotate("", xy=(bouts[1][0], 34), xytext=(bouts[0][1], 34), arrowprops=dict(arrowstyle="<->", color=INK, lw=1.0))
    ax.text(np.mean([bouts[0][1], bouts[1][0]]), 40, "pause \u2265 3 s", ha="center", va="bottom", fontsize=9, color=INK)
    # the interval that contains a swallow during chewing, and the weaker first cycle after it
    ax.plot(gap, [-9, -9], color=TEAL, lw=7, solid_capstyle="butt")
    ax.text(np.mean(gap), -19, "interval containing the signal (2.6 \u00d7 the median)", ha="center", va="top",
            fontsize=9, color=INK, fontweight="bold")
    ax.annotate("first cycle after:\nweaker", xy=(p1[7], pk_y[7] + 3), xytext=(p1[7] - 0.3, 132), ha="left", va="bottom",
                fontsize=9, color=INK, arrowprops=dict(arrowstyle="-", color=INK, lw=0.8))
    # chewing cycle and inter-cycle interval
    k = 2
    ax.annotate("chewing cycle\n(envelope peak)", xy=(p1[k], pk_y[k] + 3), xytext=(p1[k] + 0.2, 150), ha="center", va="bottom",
                fontsize=9, color=INK, arrowprops=dict(arrowstyle="-", color=INK, lw=0.8))
    j = 3
    yb = max(pk_y[n1 + j], pk_y[n1 + j + 1]) + 10
    ax.annotate("", xy=(p2[j + 1], yb), xytext=(p2[j], yb), arrowprops=dict(arrowstyle="|-|", color=INK, lw=1.0,
                                                                            mutation_scale=4))
    ax.text(np.mean(p2[j:j + 2]), yb + 6, "inter-cycle interval\n(chewing frequency = 1 / median)", ha="center", va="bottom",
            fontsize=9, color=INK)
    # marks and their matching
    for m in marks:
        ax.vlines(m, -4, y_mark - 9, color="0.55", lw=0.8, ls=":", zorder=1)
    ax.scatter(marks, [y_mark] * len(marks), marker="|", s=320, color="k", lw=2.2, zorder=6)
    ax.text(marks[1] + 0.25, y_mark, "signalled swallow (hand raise logged by the operator)", ha="left", va="center", fontsize=9,
            color=INK)
    ax.annotate("", xy=(marks[1], 96), xytext=(bouts[0][1], 96), arrowprops=dict(arrowstyle="<->", color=INK, lw=1.0))
    ax.text(bouts[0][1] + 0.25, 106, "signal after the bout end\n(matched if within 3 s)", ha="left", va="bottom", fontsize=9,
            color=INK, zorder=5, bbox=dict(boxstyle="square,pad=0.15", fc="white", ec="none"))
    ax.set_xlim(0, 25.5); ax.set_ylim(-34, 222)
    ax.set_yticks([]); ax.set_xlabel("time (s)", fontsize=9.5); ax.set_ylabel("masseter envelope (a.u.)", fontsize=9.5)
    ax.tick_params(labelsize=8.5)
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    ax.set_title("(c) Variables extracted from the masseter envelope (schematic, not real data)", fontsize=9.5,
                 fontweight="bold", loc="left")
    # box: the variables, key ones in bold
    axb.axis("off")
    axb.add_patch(FancyBboxPatch((0.03, 0.0), 0.95, 1.0, boxstyle="round,pad=0.01,rounding_size=0.02", linewidth=1.0,
                                 edgecolor="0.6", facecolor="#F7F7F7", transform=axb.transAxes, clip_on=False))
    rows = [("g", "Signals during chewing"),
            ("k", "$\\mathbf{Interval}$ containing the signal / median"),
            ("k", "$\\mathbf{Strength}$ of the next cycles / median peak"),
            ("i", "Neighbouring intervals; masseter closure"),
            ("g", "Signals after a bout"),
            ("k", "$\\mathbf{Bout\\ end}$: end of a bout, then a pause \u2265 3 s"),
            ("i", "Signal within 3 s of a bout end, vs chance"),
            ("g", "Masticatory sequence"),
            ("i", "Chewing cycles (envelope peaks); frequency"),
            ("i", "Bouts; bout duration; cycles per bout"),
            ("k", "$\\mathbf{Chewing\\ cycles\\ per\\ signalled\\ swallow}$"),
            ("g", "Reference"),
            ("i", "Signalled swallow: hand raise, logged"),
            ("g", "Submental channel (secondary)"),
            ("i", "Co-activation with the masseter; PSEs")]
    axb.text(0.08, 0.965, "Extracted variables", ha="left", va="top", fontsize=10, fontweight="bold", color=INK,
             transform=axb.transAxes)
    axb.text(0.08, 0.915, "key variables in bold", ha="left", va="top", fontsize=8.5, style="italic", color="0.35",
             transform=axb.transAxes)
    y = 0.855
    for kind, txt in rows:
        if kind == "g":
            y -= 0.012
            axb.text(0.08, y, txt, ha="left", va="top", fontsize=9, color=NAVY, fontweight="bold", transform=axb.transAxes)
        else:
            axb.text(0.11, y, "\u2022 " + txt, ha="left", va="top", fontsize=8.8, color=INK, transform=axb.transAxes)
        y -= 0.049


def fig1(raw_dir, phases_dir, out):
    fig = plt.figure(figsize=(13, 10.6))
    gs = fig.add_gridspec(2, 2, height_ratios=[1.0, 1.32], width_ratios=[0.9, 1.6],
                          hspace=0.16, wspace=0.12, left=0.04, right=0.98, top=0.96, bottom=0.06)
    # (a) placement schematic
    ax = fig.add_subplot(gs[0, 0]); ax.set_xlim(-2.7, 1.7); ax.set_ylim(-1.55, 1.5); ax.set_aspect("equal"); ax.axis("off")
    ax.add_patch(Ellipse((0, 0), 1.9, 2.4, facecolor="#FBE9D8", edgecolor="0.4", lw=1.2))
    ax.add_patch(Polygon([[-0.95, -0.25], [-0.55, -1.25], [0.55, -1.25], [0.95, -0.25], [0.95, 0.2], [-0.95, 0.2]],
                         closed=True, facecolor="#FBE9D8", edgecolor="0.4", lw=1.2))
    for x in (-0.38, 0.38):
        ax.add_patch(Ellipse((x, 0.35), 0.28, 0.12, facecolor="white", edgecolor="0.4", lw=0.8))
    ax.plot([-0.12, 0.12], [-0.55, -0.55], color="0.4", lw=1)
    ax.add_patch(Circle((0.62, -0.25), 0.075, color=RED)); ax.add_patch(Circle((0.55, -0.62), 0.075, color=GREEN))
    ax.add_patch(Circle((0.72, 0.28), 0.075, color=GOLD, ec="0.3"))
    ax.text(1.0, -0.42, "Ch1 masseter\n(left)", fontsize=8, color=NAVY, ha="left", va="center")
    ax.add_patch(Circle((0.0, -1.38), 0.075, color=RED)); ax.add_patch(Circle((-0.35, -1.3), 0.075, color=GREEN))
    ax.add_patch(Circle((-0.72, 0.28), 0.075, color=GOLD, ec="0.3"))
    ax.text(0.45, -1.42, "Ch2 submental", fontsize=8, color=NAVY, ha="left", va="center")
    ax.text(-0.5, 1.3, "(a) Electrode placement (schematic)", fontsize=9.5, fontweight="bold", ha="center", va="bottom")
    ax.scatter([], [], color=RED, label="active: muscle belly"); ax.scatter([], [], color=GREEN, label="active: muscle end")
    ax.scatter([], [], color=GOLD, label="reference: zygomatic arch")
    ax.legend(loc="lower left", fontsize=7, frameon=False, bbox_to_anchor=(0.0, 0.0))
    # (b) signal chain
    ax = fig.add_subplot(gs[0, 1]); ax.axis("off")
    ax.text(0, 1.0, "(b) Signal chain and processing stages", fontsize=9.5, fontweight="bold", va="top", transform=ax.transAxes)
    boxes = [("Electrodes", "3 per channel\nmasseter + submental"),
             ("EMG modules", "amplification\nrectification\nlow-pass envelope"),
             ("Microcontroller", "10-bit ADC\n10 ms sampling"),
             ("PC dashboard", "USB stream\n1 file / recording\noperator marks")]
    x0 = 0.03; w = 0.205; gap = 0.043
    x = x0
    for i, (ti, bo) in enumerate(boxes):
        _box(ax, x, 0.55, w, 0.36, ti, bo)
        if i < len(boxes) - 1:
            _arrow(ax, x + w, 0.73, x + w + gap, 0.73)
        x += w + gap
    offline = [("Baseline", "first 0.5 s\nsubtracted, clipped", "#F4F4F4"),
               ("Masseter: bouts", "median 0.51 s\nadaptive threshold\nbouts >= 3 s", "#E8F3EA"),
               ("Masseter: cycles", "envelope peaks >= 0.35 s\napart; intervals and\nstrength per cycle", "#E8F3EA"),
               ("Submental: PSEs", "candidates, exclusion,\nbout-end window,\nevent criteria", "#FDEBD3")]
    x = x0
    for i, (ti, bo, fc) in enumerate(offline):
        _box(ax, x, 0.05, w, 0.38, ti, bo, fc)
        if i < len(offline) - 1:
            _arrow(ax, x + w, 0.24, x + w + gap, 0.24)
        x += w + gap
    ax.text(x0, 0.47, "offline (Python)", fontsize=7.5, color=NAVY, style="italic", transform=ax.transAxes)
    sub = gs[1, :].subgridspec(1, 2, width_ratios=[2.45, 1.0], wspace=0.03)
    _variables_schematic(fig.add_subplot(sub[0, 0]), fig.add_subplot(sub[0, 1]))
    fig.savefig(out, dpi=300); plt.close(fig)


def fig2(out):
    """Masseter channel: bout ends, rhythm gaps and the marks."""
    OFF = pd.read_csv(TAB / "PE_mark_offsets.csv"); RC = pd.read_csv(TAB / "RG_concordance.csv")
    PR = pd.read_csv(TAB / "RG_rate_profile.csv")
    fig, axs = plt.subplots(2, 2, figsize=(12, 8.6))
    # (a) marks relative to bout ends
    ax = axs[0, 0]
    ax.axvspan(-PRE_S, POST_S, color=GOLD, alpha=.3, lw=0, label="bout-end window (-1 to +8 s)")
    lo_, hi_ = -45, 30
    ax.hist(OFF.off_end_s[(OFF.off_end_s >= lo_) & (OFF.off_end_s <= hi_)], bins=np.arange(lo_, hi_ + 0.5, 1), color="0.35")
    ax.axvline(0, color=GREEN, lw=1.5, label="bout end")
    n_lo = int((OFF.off_end_s < lo_).sum()); n_hi = int((OFF.off_end_s > hi_).sum())
    ax.text(0.02, 0.97, f"{n_lo} marks earlier than {lo_} s\n{n_hi} marks later than {hi_} s", transform=ax.transAxes, va="top", fontsize=8, color="0.3")
    ax.set_xlim(lo_, hi_)
    ax.set_xlabel("mark minus nearest bout end (s)"); ax.set_ylabel("marks (signalled swallows)")
    ax.legend(fontsize=8, frameon=False, loc="upper right")
    ax.set_title("(a) Signalled swallows relative to the bout ends", loc="left", fontsize=10, fontweight="bold")
    # (b) precision proxy and (c) marks recovered, by tolerance
    sets_b = (("boutend", "bout ends (long pauses)", GREEN, "o"), ("gaps", "rhythm gaps (short pauses)", TEAL, "D"), ("pse", "PSE detector (two channels)", RED, "s"))
    sets_c = (("boutend", "bout ends", GREEN, "o"), ("boutend_gaps", "bout ends + rhythm gaps (all pauses)", TEAL, "D"), ("pse", "PSE detector (two channels)", RED, "s"))
    for ax, sets, col_obs, col_null, ylab, ttl in (
            (axs[0, 1], sets_b, "precision", "null_precision_mean", "% events with a mark within tolerance", "(b) Pauses with a signalled swallow"),
            (axs[1, 0], sets_c, "recall", "null_recall_mean", "% marks with an event within tolerance", "(c) Signalled swallows found at a pause")):
        for k, lab, col, mk in sets:
            d = RC[RC.detector == k].sort_values("tol_s")
            ax.plot(d.tol_s, 100 * d[col_obs], "-", color=col, marker=mk, ms=6, label=lab)
            ax.plot(d.tol_s, 100 * d[col_null], ":", color=col, marker=mk, ms=6, mfc="white")
        if col_obs == "precision":
            ax.plot([], [], ":", color="0.4", marker="o", mfc="white", label="chance (circular shift)")
            ax.legend(fontsize=7.5, frameon=False, loc="upper left")
        else:
            ax.legend(fontsize=7.5, frameon=False, loc="upper right", bbox_to_anchor=(1.0, 0.66))
        ax.set_xticks([2, 3, 5, 10]); ax.set_xlabel("matching tolerance (s)"); ax.set_ylabel(ylab)
        ax.set_ylim(0, 100)
        ax.set_title(ttl, loc="left", fontsize=10, fontweight="bold")
    # (d) chewing rate around the marks signalled during chewing
    ax = axs[1, 1]
    x = 0.5 * (PR.bin_lo_s + PR.bin_hi_s)
    ax.fill_between(x, PR.rate_marks_lo, PR.rate_marks_hi, color=TEAL, alpha=.2, lw=0)
    ax.plot(x, PR.rate_marks, "-o", color=TEAL, ms=4, label="around a mark inside a bout")
    ax.plot(x, PR.rate_random, "-", color="0.5", label="around random times inside the same bouts")
    ax.axvline(0, color="k", lw=.8, ls=":")
    ax.set_xlabel("time from the mark (s)"); ax.set_ylabel("chewing cycles per second")
    ax.set_ylim(0, max(1.8, float(PR.rate_marks_hi.max()) * 1.1)); ax.legend(fontsize=8, frameon=False, loc="lower left")
    ax.set_title("(d) Chewing rhythm around the swallows signalled during chewing", loc="left", fontsize=10, fontweight="bold")
    for a in axs.ravel():
        a.tick_params(labelsize=8)
    fig.tight_layout(); fig.savefig(out, dpi=300); plt.close(fig)


def fig3(raw_dir, phases_dir, out):
    """Submental channel: co-activation during chewing and what it adds."""
    ex, _c = _example(raw_dir, phases_dir)
    fs = ex["fs"]; mast, deg = np.asarray(ex["mast"], float), np.asarray(ex["deg"], float)
    XT = pd.read_csv(TAB / "XT_subject.csv"); cyc = pd.read_csv(OUT / "chew_cycles.csv")
    TT = pd.read_csv(TAB / "PE_2x2.csv"); AB = pd.read_csv(TAB / "ABL_detectors.csv"); a3 = AB[AB.tol_s == 3.0].set_index("detector")
    fig = plt.figure(figsize=(15, 9.2))
    gs = fig.add_gridspec(2, 3, width_ratios=[1.25, 1, 1], hspace=0.38, wspace=0.28, left=0.12, right=0.98, top=0.95, bottom=0.07)
    # (a) zoom inside a bout
    ax = fig.add_subplot(gs[0, 0])
    ph = [p for p in ex["phases"] if p[1] - p[0] >= 8 * fs] or ex["phases"]
    ps, pe_ = ph[min(1, len(ph) - 1)]
    t0 = ps + int(2 * fs); t1 = min(t0 + int(8 * fs), pe_); t = np.arange(t0, t1) / fs
    ax.plot(t, mast[t0:t1], color=BLUE, lw=1.0, label="masseter")
    ax.plot(t, deg[t0:t1], color=ORANGE, lw=1.0, label="submental")
    c = cyc[(cyc.ID == EXAMPLE_ID) & (cyc.t_peak_s >= t0 / fs) & (cyc.t_peak_s <= t1 / fs)]
    ax.scatter(c.t_peak_s, c.peak, color=NAVY, s=22, zorder=3, label="chewing cycle (masseter peak)")
    ax.set_xlabel("time (s)"); ax.set_ylabel("envelope (a.u.)"); ax.legend(fontsize=8, frameon=False)
    ax.set_title(f"(a) Both channels inside a bout (participant {EXAMPLE_ID})", loc="left", fontsize=10, fontweight="bold")
    # (b) lag
    ax = fig.add_subplot(gs[0, 1])
    ax.hist(XT.lag_ms.dropna(), bins=np.arange(-400, 401, 20), color=ORANGE, alpha=.9)
    ax.axvline(0, color="k", lw=1)
    ax.set_xlabel("lag inside bouts (ms; <0: submental after masseter)"); ax.set_ylabel("participants")
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_title("(b) Submental-masseter lag", loc="left", fontsize=10, fontweight="bold")
    # (c) cycle-wise amplitude coupling
    ax = fig.add_subplot(gs[0, 2])
    ax.hist(XT.r_cycle_amp.dropna(), bins=np.arange(-0.3, 1.01, 0.1), color="purple", alpha=.85)
    ax.axvline(XT.r_cycle_amp.median(), color="k", lw=1, ls="--", label=f"median {XT.r_cycle_amp.median():.2f}")
    ax.set_xlabel("masseter peak vs submental amplitude,\ncycle by cycle (Spearman r within participant)"); ax.set_ylabel("participants")
    ax.legend(fontsize=8, frameon=False); ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_title("(c) Amplitude coupling cycle by cycle", loc="left", fontsize=10, fontweight="bold")
    # (d) ablation at 3 s
    ax = fig.add_subplot(gs[1, 0:2])
    keys = [k for k, _ in ORDER]
    lab = {"boutend": "bout end (masseter only)", "cand": "all submental candidates", "excl": "+ exclusion zones",
           "window": "+ bout-end window", "pse": "PSE detector", "amp25": "amplitude 25%", "amp50": "amplitude 50%",
           "mastquiet": "masseter-quiet", "dominance": "submental dominance"}
    cols = {"boutend": GREEN, "cand": GREY, "excl": GREY, "window": GOLD, "pse": RED, "amp25": BLUE, "amp50": BLUE, "mastquiet": BLUE, "dominance": BLUE}
    y = np.arange(len(keys))[::-1]
    ax.barh(y, 100 * a3.loc[keys, "precision"], color=[cols[k] for k in keys], alpha=.9)
    ax.scatter(100 * a3.loc[keys, "null_precision_mean"], y, color="k", marker="|", s=160, zorder=3, label="chance (circular shift)")
    for yi, k in zip(y, keys):
        ax.text(100 * a3.loc[k, "precision"] + 1, yi, f"marks recovered {100 * a3.loc[k, 'recall']:.0f}%", va="center", fontsize=7.5, color="0.3")
    ax.set_yticks(y); ax.set_yticklabels([lab[k] for k in keys], fontsize=8.5)
    ax.set_xlabel("% events with a mark within 3 s"); ax.set_xlim(0, 85)
    ax.axhline(len(keys) - 1.5, color="0.7", lw=.8, ls=":"); ax.axhline(3.5, color="0.7", lw=.8, ls=":")
    ax.text(84, 3.6, "submental rules without the window", ha="right", va="bottom", fontsize=7, color="0.4")
    ax.legend(fontsize=8, loc="lower right", frameon=False)
    ax.set_title("(d) Stage-wise ablation of the PSE detector and simpler submental rules", loc="left", fontsize=10, fontweight="bold")
    # (e) P(mark | submental event) at bout ends
    ax = fig.add_subplot(gs[1, 2])
    x = np.arange(len(TT)); w = 0.36
    b1 = ax.bar(x - w / 2, 100 * TT.p_mark_given_rule, w, color=RED, alpha=.9)
    ax.errorbar(x - w / 2, 100 * TT.p_mark_given_rule, yerr=[100 * (TT.p_mark_given_rule - TT.ci_lo_rule), 100 * (TT.ci_hi_rule - TT.p_mark_given_rule)], fmt="none", ecolor="k", capsize=3)
    b2 = ax.bar(x + w / 2, 100 * TT.p_mark_given_norule, w, color="0.6")
    ax.errorbar(x + w / 2, 100 * TT.p_mark_given_norule, yerr=[100 * (TT.p_mark_given_norule - TT.ci_lo_norule), 100 * (TT.ci_hi_norule - TT.p_mark_given_norule)], fmt="none", ecolor="k", capsize=3)
    ax.set_xticks(x); ax.set_xticklabels(["PSE in the\nwindow", "any submental\ncandidate in the\nwindow"], fontsize=8.5)
    ax.set_ylabel("% bout ends with a mark in the window"); ax.set_ylim(0, 100)
    for xi, r in zip(x, TT.itertuples()):
        ax.text(xi, 100 * max(r.ci_hi_rule, r.ci_hi_norule) + 3, f"Fisher p = {r.fisher_p:.3f}\nclustered p = {r.gee_p:.3f}", ha="center", fontsize=7.5)
    ax.legend([b1, b2], ["submental event present", "absent"], fontsize=7.5, frameon=False, loc="upper center", ncol=2)
    ax.set_title("(e) Submental events at the bout ends", loc="left", fontsize=10, fontweight="bold")
    for a in fig.axes:
        a.tick_params(labelsize=8)
    fig.savefig(out, dpi=300); plt.close(fig)


def fig_within(out):
    """Within-episode dynamics of the chewing cycle (Supporting Information S14)."""
    CY = pd.read_csv(TAB / "CYC_within_sequence.csv").set_index("outcome"); cyc = pd.read_csv(OUT / "chew_cycles.csv")
    fig, ax = plt.subplots(figsize=(6.2, 4.3))
    feat = CY.p_fdr.idxmin()
    labf = {"rise_time_s": "cycle rise time", "duration_s": "cycle burst duration", "peak": "cycle peak amplitude",
            "area": "cycle area", "inst_rate_hz": "instantaneous chewing rate"}.get(feat, feat)
    d = cyc.dropna(subset=[feat]).copy()
    d["z"] = (d[feat] - d[feat].mean()) / d[feat].std(ddof=0); d["dec"] = np.minimum((d.pos_in_meal * 10).astype(int), 9)
    g = d.groupby("dec")["z"].agg(["mean", "sem", "count"]); xs = (g.index + 0.5) / 10
    ax.errorbar(xs, g["mean"], yerr=1.96 * g["sem"], fmt="o", color=GREEN, capsize=3, label="cycles, mean and 95% CI")
    b = float(CY.loc[feat, "beta_per_sd"]); sd_pos = float(d.pos_in_meal.std(ddof=0)); mu = float(d.pos_in_meal.mean())
    xx = np.linspace(0, 1, 50); ax.plot(xx, b * (xx - mu) / sd_pos, color="k", lw=1.2, label=f"mixed-model slope ({b:+.3f} SD/SD)")
    ax.axhline(0, color="0.6", lw=.8, ls=":")
    ax.set_xlabel("position in the recording (0 = first cycle, 1 = last)"); ax.set_ylabel(f"{labf} (z-score)")
    ax.legend(fontsize=8, frameon=False, loc="upper right"); ax.tick_params(labelsize=8)
    fig.tight_layout(); fig.savefig(out, dpi=200); plt.close(fig)
    return feat


def fig_toc(raw_dir, phases_dir, out):
    """Graphical table-of-contents image: 60 x 50 mm at 300 dpi."""
    ex, c = _example(raw_dir, phases_dir)
    fs = ex["fs"]; mast, deg = ex["mast"], ex["deg"]; t = np.arange(len(mast)) / fs
    fig, ax = plt.subplots(figsize=(60 / 25.4, 50 / 25.4))
    lo, hi = 75, 150
    sel = (t >= lo) & (t <= hi)
    ax.plot(t[sel], mast[sel], lw=.5, color=BLUE, label="masseter")
    ax.plot(t[sel], deg[sel], lw=.5, color=ORANGE, alpha=.9, label="submental")
    for s, e in ex["phases"]:
        ax.axvspan(max(s / fs, lo), min(e / fs, hi), color=GREEN, alpha=.12, lw=0)
        if lo <= e / fs <= hi:
            ax.axvline(e / fs, color=GREEN, lw=1.0)
    ymax = max(mast[sel].max(), deg[sel].max()) * 1.12
    mk = np.asarray(c["annots"], float) * float(c["fs"]) / fs; mk = mk[(mk >= lo) & (mk <= hi)]
    ax.scatter(mk, np.full(len(mk), 0.95 * ymax), marker="|", s=60, color="k", lw=1.2, zorder=5, label="swallow (signalled)")
    ax.set_xlim(lo, hi); ax.set_ylim(0, ymax)
    ax.set_xlabel("time (s)", fontsize=6); ax.set_yticks([])
    ax.tick_params(labelsize=5.5, length=2)
    cyc = pd.read_csv(OUT / "chew_cycles.csv"); cyc = cyc[cyc.ID == EXAMPLE_ID].sort_values("t_peak_s")
    for _mid, tl, tr, _r in rg.gap_events(c, cyc):     # effective-rate seconds -> plot axis
        a, b = tl * float(c["fs"]) / fs, tr * float(c["fs"]) / fs
        if lo <= a and b <= hi:
            ax.plot([a, b], [0.80 * ymax] * 2, color=TEAL, lw=2.4, solid_capstyle="butt", zorder=6)
    ax.set_title("chewing pauses (green, teal) mark swallows", fontsize=6.2)
    ax.legend(fontsize=4.8, frameon=False, loc="upper left", ncol=3, bbox_to_anchor=(0, 0.93))
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    fig.tight_layout(pad=0.4); fig.savefig(out, dpi=300); plt.close(fig)


def run(raw_dir, phases_dir, outdir=None):
    matplotlib.rcdefaults()          # figures.py sets a seaborn theme earlier in run_all; the main figures use the defaults
    outdir = pathlib.Path(outdir or FIG); outdir.mkdir(parents=True, exist_ok=True)
    fig1(raw_dir, phases_dir, outdir / "fig1_setup_pipeline.png")
    fig_example_recording(raw_dir, phases_dir, outdir / "fig_example_recording.png")
    fig2(outdir / "fig2_boutend.png")
    fig3(raw_dir, phases_dir, outdir / "fig_submental.png")
    feat = fig_within(outdir / "fig_within_episode.png")
    # the graphical table of contents of revision i is drawn by figures_rhythm.fig_toc
    print(f"      main figures saved (within-episode SI figure: {feat})")
    return outdir


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    print("saved to", run(str(base / "dati_raw"), str(base / "phases")))
