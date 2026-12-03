"""Main-text Figures 2-4 of revision i (the swallow in the chewing sequence), drawn from the pipeline tables.

  fig2_swallow_cohort.png    cohort: (a) a swallow signalled during chewing, (b) swallows around the end of a bout,
                             (c) inter-cycle intervals and (d) cycle peaks around the swallows, (e) masseter at the
                             start of the pauses
  fig3_swallow_session.png   confirmation session, per participant: the three pre-registered tests (H1 interval, H2
                             closure, H3 first cycle after) and the bout ends with a swallow
  fig4_cycles_per_swallow.png  (a) chewing cycles per signalled swallow in the two samples, (b) repeatability between
                             the two recordings of the participants recorded twice
"""
from __future__ import annotations

import pathlib

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from scipy.ndimage import median_filter

OUT = pathlib.Path(__file__).resolve().parents[1] / "outputs"
TAB = OUT / "tables"
FIG = OUT / "figures"
SIG, REF, MAS, SUB, NAVY, GREEN, GOLD = "#0F7C7A", "0.45", "steelblue", "darkorange", "#1F3A5F", "seagreen", "gold"
INK = "#222222"


def _style(ax):
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    ax.tick_params(labelsize=8.5)


def _profile(ax, prof, measure, ylab, title, legend=True):
    p = prof[prof.measure == measure].sort_values("position")
    x = p.position.to_numpy()
    ax.axhline(1.0, color="0.8", lw=0.8, zorder=0)
    ax.fill_between(x, p.other_lo, p.other_hi, color=REF, alpha=.18, lw=0)
    ax.plot(x, p.other_median, "o--", color=REF, ms=4, lw=1.2,
            label="other intervals of the recording" if measure == "interval" else "other cycles of the recording")
    ax.fill_between(x, p.signals_lo, p.signals_hi, color=SIG, alpha=.22, lw=0)
    ax.plot(x, p.signals_median, "o-", color=SIG, ms=5, lw=1.8, label="around a signalled swallow")
    if measure == "interval":
        ax.axvline(0, color=SIG, lw=0.6, ls=":")
        ax.set_xlabel("inter-cycle interval (0 = the one containing the signal)", fontsize=9)
    else:
        ax.axvline(0, color=SIG, lw=0.6, ls=":")
        ax.set_xticks([t for t in x])
        ax.set_xlabel("chewing cycle (negative: before the signal; positive: after)", fontsize=9)
    ax.set_ylabel(ylab, fontsize=9); ax.set_title(title, loc="left", fontsize=10, fontweight="bold")
    if legend:
        ax.legend(fontsize=7.5, frameon=False, loc="upper left")
    _style(ax)


def _pause_start(ax, sig, title, legend=True):
    s = sig[sig.channel == "masseter"]
    ax.axvspan(0.1, 0.3, color=SIG, alpha=.08, lw=0)
    ax.axvspan(0.5, 1.0, color=MAS, alpha=.06, lw=0)
    ax.fill_between(s.t_s, s.without_lo, s.without_hi, color=REF, alpha=.18, lw=0)
    ax.plot(s.t_s, s.without_median, color=REF, ls="--", lw=1.2, label="pause without a signalled swallow")
    ax.fill_between(s.t_s, s.with_lo, s.with_hi, color=SIG, alpha=.22, lw=0)
    ax.plot(s.t_s, s.with_median, color=SIG, lw=1.8, label="pause with a signalled swallow")
    ax.text(0.2, 0.97, "closure", transform=ax.get_xaxis_transform(), ha="center", va="top", fontsize=7.5, color=INK)
    ax.text(0.75, 0.97, "silence", transform=ax.get_xaxis_transform(), ha="center", va="top", fontsize=7.5, color=INK)
    ax.set_xlabel("time from the last chewing peak (s)", fontsize=9)
    ax.set_ylabel("masseter envelope / bout 95th percentile", fontsize=9)
    ax.set_title(title, loc="left", fontsize=10, fontweight="bold")
    if legend:
        ax.legend(fontsize=7.5, frameon=False, loc="center right")
    _style(ax)


def _example(ax, raw_dir, phases_dir):
    """A clear swallow signalled during chewing: regular cycles before and after, one prolonged interval containing the
    signal (2.2-3.2 x the median) and a weaker first cycle after it; chosen automatically over the cohort."""
    import official
    import internal_validation as iv
    ids = set(int(i) for i in pd.read_csv(TAB / "SR_participants.csv").query("analysis == 'A1'").participant)
    cyc = pd.read_csv(OUT / "chew_cycles.csv")
    res = official.analyze_all(raw_dir, ids=ids)
    best = None
    for c in iv._load_context(raw_dir, phases_dir, res):
        cc = cyc[cyc.ID == c["rid"]].sort_values("t_peak_s")
        if len(cc) < 12:
            continue
        fs = float(c["fs"]); pk_t = cc.t_peak_s.to_numpy() * 100 / fs; bout = cc.phase_idx.to_numpy()
        pk = cc.peak.to_numpy(float); ivl = np.diff(pk_t); same = bout[1:] == bout[:-1]
        medi, medp = np.median(ivl[same]), np.median(pk)
        for t in np.asarray(c["annots"], float):
            j = int(np.searchsorted(pk_t, t) - 1)
            if j - 4 < 0 or j + 5 >= len(pk_t) or len(set(bout[j - 4:j + 6])) != 1:
                continue
            r = ivl[j] / medi
            nb = np.r_[ivl[j - 4:j], ivl[j + 1:j + 5]] / medi
            cv = np.std(nb) / np.mean(nb)
            if 2.2 <= r <= 3.2 and pk[j + 1] < 0.85 * medp and np.min(pk[j - 4:j + 1]) > 0.7 * medp and cv < 0.3:
                score = cv
                if best is None or score < best[0]:
                    best = (score, c, cc, t, j, r)
    if best is None:
        raise RuntimeError("no example found")
    _score, c, cc, t, j, r = best
    rid = int(c["rid"]); fs = float(c["fs"]); pk_t = cc.t_peak_s.to_numpy() * 100 / fs
    m = median_filter(np.asarray(c["mast"], float), size=11); d = median_filter(np.asarray(c["deg"], float), size=11)
    tt = np.arange(len(m)) / fs
    x0, x1 = pk_t[j - 4] - 0.4, pk_t[j + 5] + 0.4
    w = (tt >= x0) & (tt <= x1)
    ref = np.percentile(m[w], 99)
    ax.plot(tt[w] - t, d[w] / ref, color=SUB, lw=0.8, alpha=.55, label="submental envelope")
    ax.plot(tt[w] - t, m[w] / ref, color=MAS, lw=1.3, label="masseter envelope")
    sel = (pk_t >= x0) & (pk_t <= x1)
    ax.scatter(pk_t[sel] - t, m[np.round(cc.t_peak_s.to_numpy()[sel] * 100).astype(int)] / ref, s=18, color=NAVY,
               zorder=4, label="chewing cycle (peak)")
    ax.axvspan(pk_t[j] - t, pk_t[j + 1] - t, color=SIG, alpha=.12, lw=0)
    ax.text((pk_t[j] + pk_t[j + 1]) / 2 - t, 1.06, f"interval containing the signal\n{r:.1f} x the median interval",
            ha="center", va="bottom", fontsize=8, color=INK)
    yk = m[int(round(cc.t_peak_s.iloc[j + 1] * 100))] / ref
    ax.annotate("first cycle after the signal: weaker", xy=(pk_t[j + 1] - t, yk), xytext=(pk_t[j + 1] - t + 0.25, 1.02),
                fontsize=8, color=INK, ha="left", va="bottom", arrowprops=dict(arrowstyle="-", color=INK, lw=0.7))
    ax.plot([0, 0], [0.0, 0.08], color="k", lw=2.4, zorder=5)
    ax.text(0.05, 0.16, "signal logged", fontsize=8, va="center", color=INK)
    ax.set_ylim(0, 1.35); ax.set_xlim(x0 - t, x1 - t)
    ax.set_xlabel("time from the logged signal (s)", fontsize=9); ax.set_ylabel("envelope (scaled)", fontsize=9)
    ax.set_yticks([])
    ax.legend(fontsize=7.5, frameon=False, loc="upper left", ncol=3)
    ax.set_title(f"(a) A swallow signalled during chewing (participant {rid})", loc="left", fontsize=10, fontweight="bold")
    _style(ax)
    return rid


def fig2_cohort(raw_dir, phases_dir, out):
    prof = pd.read_csv(TAB / "SR_profile.csv"); sig = pd.read_csv(TAB / "SR_pause_start.csv")
    off = pd.read_csv(TAB / "PE_mark_offsets.csv")
    fig = plt.figure(figsize=(13, 8.4))
    gs = fig.add_gridspec(2, 3, height_ratios=[1, 1], hspace=0.55, wspace=0.28, left=0.06, right=0.98, top=0.95, bottom=0.08)
    rid = _example(fig.add_subplot(gs[0, :2]), raw_dir, phases_dir)
    _profile(fig.add_subplot(gs[1, 0]), prof, "interval", "interval / median interval", "(c) Inter-cycle intervals")
    _profile(fig.add_subplot(gs[1, 1]), prof, "cycle_peak", "cycle peak / median cycle peak", "(d) Strength of the cycles",
             legend=False)
    _pause_start(fig.add_subplot(gs[1, 2]), sig, "(e) The start of the pauses inside a bout")
    ax = fig.add_subplot(gs[0, 2])
    win = off[(off.off_end_s >= -3) & (off.off_end_s <= 9) & (off.region != "in_bout")]
    ax.axvspan(-1, 8, color=GOLD, alpha=.15, lw=0)
    ax.hist(win.off_end_s, bins=np.arange(-3, 9.01, 0.5), color=NAVY, alpha=.85)
    ax.axvline(0, color=GREEN, lw=1.5)
    shares = off.region.value_counts(normalize=True)
    ax.text(0.98, 0.97, f"during chewing: {100 * shares.get('in_bout', 0):.0f}%\nnear a bout end: {100 * shares.get('window', 0):.0f}%\n"
            f"elsewhere: {100 * (1 - shares.get('in_bout', 0) - shares.get('window', 0)):.0f}%", transform=ax.transAxes,
            ha="right", va="top", fontsize=8, color=INK)
    ax.set_xlabel("signalled swallow relative to the bout end (s)", fontsize=9); ax.set_ylabel("signalled swallows", fontsize=9)
    ax.set_title("(b) Signals near the end of a bout", loc="left", fontsize=10, fontweight="bold")
    ax.text(0.1, 0.97, "bout end", transform=ax.get_xaxis_transform(), color=GREEN, fontsize=8, va="top")
    _style(ax)
    fig.savefig(out, dpi=300); plt.close(fig)
    return rid


def _session_participants():
    """Per-participant values of the pre-registered tests, recomputed with the frozen functions of swallow_rhythm.py."""
    import chew_cycles
    import confirmation
    import swallow_rhythm as sr
    root = pathlib.Path(__file__).resolve().parents[2]
    res, ctx = confirmation.load(str(root / "validazione-groundtruth"))
    cyc_by = {int(r): g for r, g in chew_cycles.extract_cycles(res).groupby("ID")}
    groups = {}
    for c in ctx:
        if len(c["annots"]) and int(c["rid"]) in cyc_by:
            groups.setdefault(str(c["participant"]), []).append(sr._prep(c, cyc_by[int(c["rid"])]))
    rows = sr.cycle_profile(groups, np.random.default_rng(sr.SEED))
    K = sr.K
    A1 = pd.DataFrame([dict(participant=r["participant"], h1_sig=r["iv_marks"][K], h1_ref=r["iv_index"][K],
                            h3_sig=r["pk_marks"][K + 1], h3_ref=r["pk_index"][K + 1], n=r["n_signals"]) for r in rows])
    S = pd.read_csv(TAB / "SRS_summary.csv").set_index("metric")
    assert abs(A1.h1_sig.median() - S.loc["interval_+0_vs_other", "signals"]) < 1e-9
    assert int((A1.h1_sig > A1.h1_ref).sum()) == int(S.loc["interval_+0_vs_other", "n_above"])
    assert abs(A1.h3_sig.median() - S.loc["cycle_peak_+1_vs_other", "signals"]) < 1e-9
    A2 = pd.read_csv(TAB / "SRS_participants.csv").query("analysis == 'A2'")
    return A1, A2, S


def _paired(ax, ref, sig, labels, ylab, title, expect_higher=True):
    for r, s_ in zip(ref, sig):
        ok = (s_ > r) if expect_higher else (s_ < r)
        ax.plot([0, 1], [r, s_], color=SIG if ok else "0.6", lw=1.4, alpha=.9)
        ax.scatter([0, 1], [r, s_], color=[REF, SIG if ok else "0.6"], s=26, zorder=3)
    ax.set_xticks([0, 1]); ax.set_xticklabels(labels, fontsize=8.5); ax.set_xlim(-0.35, 1.35)
    ax.set_ylabel(ylab, fontsize=9); ax.set_title(title, loc="left", fontsize=9.5, fontweight="bold")
    _style(ax)


def fig3_session(out):
    A1, A2, S = _session_participants()
    cp = pd.read_csv(TAB / "CS_participants.csv").query("detector == 'boutend'").sort_values("participant")
    p1 = {m: S.loc[m] for m in ("interval_+0_vs_other", "masseter_closure", "cycle_peak_+1_vs_other")}
    ph = sorted([("h1", p1["interval_+0_vs_other"].p_greater), ("h2", p1["masseter_closure"].p_greater)], key=lambda x: x[1])
    holm = {ph[0][0]: min(1, 2 * ph[0][1])}; holm[ph[1][0]] = min(1, max(holm[ph[0][0]], ph[1][1]))
    fmt = lambda v: "<0.001" if v < 0.001 else f"{v:.3f}"
    fig = plt.figure(figsize=(12.5, 7.8))
    gs = fig.add_gridspec(2, 3, height_ratios=[1, 1], hspace=0.5, wspace=0.42, left=0.07, right=0.98, top=0.93, bottom=0.08)
    r1 = p1["interval_+0_vs_other"]
    _paired(fig.add_subplot(gs[0, 0]), A1.h1_ref, A1.h1_sig, ["other\nintervals", "interval with\nthe signal"],
            "interval / median interval",
            f"(a) H1: longer in {int(r1.n_above)} of {int(r1.n_participants)}\none-sided p={fmt(r1.p_greater)} (Holm {fmt(holm['h1'])})")
    r3 = p1["cycle_peak_+1_vs_other"]
    _paired(fig.add_subplot(gs[0, 2]), A1.h3_ref, A1.h3_sig, ["other\ncycles", "first cycle\nafter the signal"],
            "cycle peak / median cycle peak",
            f"(c) H3: weaker in {int((A1.h3_sig < A1.h3_ref).sum())} of {int(r3.n_participants)}\none-sided p={fmt(r3.p_less)}",
            expect_higher=False)
    r2 = p1["masseter_closure"]
    _paired(fig.add_subplot(gs[0, 1]), A2.closure_without, A2.closure_with, ["pause\nwithout", "pause with\na signal"],
            "masseter 0.1-0.3 s after the last peak",
            f"(b) H2: higher in {int(r2.n_above)} of {int(r2.n_participants)}\none-sided p={fmt(r2.p_greater)} (Holm {fmt(holm['h2'])})")
    ax = fig.add_subplot(gs[1, :])
    x = np.arange(len(cp))
    ax.bar(x, 100 * cp.precision, color=GREEN, alpha=.85, width=0.6, label="bout ends with a signalled swallow within 3 s")
    ax.scatter(x, 100 * cp.chance_precision, marker="_", s=420, color="k", lw=2, label="chance for that participant", zorder=4)
    for xi, n in zip(x, cp.n_events):
        ax.text(xi, 2, str(int(n)), ha="center", va="bottom", fontsize=8, color="white")
    ax.set_xticks(x); ax.set_xticklabels(cp.participant, fontsize=8.5)
    ax.set_ylabel("% of bout ends", fontsize=9); ax.set_ylim(0, 112)
    ax.set_title(f"(d) Bout ends with a signal within 3 s: above chance in {int(cp.above_chance.sum())} of {len(cp)} "
                 "participants (number of bout ends in the bars)", loc="left", fontsize=9.5, fontweight="bold")
    ax.legend(fontsize=8, frameon=False, loc="upper right", ncol=2)
    _style(ax)
    fig.savefig(out, dpi=300); plt.close(fig)


def fig4_sequence(seqc_cohort, out):
    rec = pd.read_csv(TAB / "CS_recordings.csv")
    sess = rec.groupby("participant").cycles_per_mark.median().dropna()
    coh = seqc_cohort.dropna()
    fig, axs = plt.subplots(1, 2, figsize=(11.5, 4.6), gridspec_kw=dict(width_ratios=[1, 1]))
    fig.subplots_adjust(left=0.07, right=0.98, top=0.9, bottom=0.14, wspace=0.28)
    ax = axs[0]
    rng = np.random.default_rng(3)
    for i, (vals, lab, col) in enumerate(((coh, f"cohort (n={len(coh)})", NAVY), (sess, f"confirmation session (n={len(sess)})", SIG))):
        ax.boxplot([vals], positions=[i], widths=0.45, showfliers=False, medianprops=dict(color=col, lw=2),
                   boxprops=dict(color="0.5"), whiskerprops=dict(color="0.5"), capprops=dict(color="0.5"))
        ax.scatter(i + rng.uniform(-0.15, 0.15, len(vals)), vals, s=14, color=col, alpha=.75, zorder=3)
    ax.set_xticks([0, 1]); ax.set_xticklabels([f"cohort\n(n={len(coh)})", f"confirmation session\n(n={len(sess)})"], fontsize=9)
    ax.set_yscale("log"); ax.set_yticks([5, 10, 20, 50, 100]); ax.set_yticklabels(["5", "10", "20", "50", "100"])
    ax.set_ylabel("chewing cycles per signalled swallow", fontsize=9)
    ax.set_title("(a) Chewing cycles per signalled swallow", loc="left", fontsize=10, fontweight="bold")
    _style(ax)
    ax = axs[1]
    two = rec[rec.n_rec_participant == 2].pivot_table(index="participant", columns="order", values=["cycles_per_mark", "cycles_per_bout"])
    a, b = two["cycles_per_mark"][1], two["cycles_per_mark"][2]
    allv = np.r_[a.to_numpy(float), b.to_numpy(float), two["cycles_per_bout"][1].to_numpy(float),
                 two["cycles_per_bout"][2].to_numpy(float)]
    lim = [0, np.nanmax(allv) * 1.08]        # both series, so no point is hidden
    ax.plot(lim, lim, color="0.75", lw=1, zorder=0)
    ax.scatter(two["cycles_per_bout"][1], two["cycles_per_bout"][2], s=36, facecolor="none", edgecolor=REF, label="cycles per bout")
    ax.scatter(a, b, s=40, color=SIG, label="cycles per signalled swallow", zorder=3)
    ax.set_xlim(lim); ax.set_ylim(lim)
    ax.set_xlabel("first recording", fontsize=9); ax.set_ylabel("second recording", fontsize=9)
    ax.set_title("(b) Two successive recordings of the same participant", loc="left", fontsize=10, fontweight="bold")
    ax.legend(fontsize=8, frameon=False, loc="upper left")
    _style(ax)
    fig.savefig(out, dpi=300); plt.close(fig)


def fig_toc(out):
    """Graphical table of contents, 60 x 50 mm at 300 dpi: the cohort's cycle-by-cycle profile around the swallows."""
    prof = pd.read_csv(TAB / "SR_profile.csv")
    fig, axs = plt.subplots(2, 1, figsize=(60 / 25.4, 50 / 25.4), sharex=False)
    for ax, measure, lab in ((axs[0], "interval", "interval"), (axs[1], "cycle_peak", "cycle strength")):
        p = prof[prof.measure == measure].sort_values("position")
        ax.axhline(1.0, color="0.85", lw=0.5, zorder=0)
        ax.plot(p.position, p.other_median, "o--", color=REF, ms=1.8, lw=0.6, label="other cycles")
        ax.fill_between(p.position, p.signals_lo, p.signals_hi, color=SIG, alpha=.22, lw=0)
        ax.plot(p.position, p.signals_median, "o-", color=SIG, ms=2.2, lw=0.9, label="around a signal")
        ax.axvline(0, color=SIG, lw=0.4, ls=":")
        ax.set_ylabel(f"{lab}\n(x median)", fontsize=5)
        ax.tick_params(labelsize=4.5, length=1.5, pad=1)
        for sp in ("top", "right"):
            ax.spines[sp].set_visible(False)
        for sp in ("left", "bottom"):
            ax.spines[sp].set_linewidth(0.5)
    axs[0].set_title("A long chewing interval\naround signalled swallows", fontsize=5.6, pad=2)
    axs[0].legend(fontsize=4.3, frameon=False, loc="upper left", handlelength=1.6)
    axs[1].set_xlabel("chewing cycle relative to the signal", fontsize=5)
    fig.tight_layout(pad=0.3, h_pad=0.4); fig.savefig(out, dpi=300); plt.close(fig)


def run(raw_dir, phases_dir, seqc_cohort=None, outdir=None):
    matplotlib.rcdefaults()
    outdir = pathlib.Path(outdir or FIG); outdir.mkdir(parents=True, exist_ok=True)
    if seqc_cohort is None:
        import make_article
        seqc_cohort = make_article.numbers()["SEQC"].cycles_per_mark
    rid = fig2_cohort(raw_dir, phases_dir, outdir / "fig2_swallow_cohort.png")
    fig3_session(outdir / "fig3_swallow_session.png")
    fig4_sequence(seqc_cohort, outdir / "fig4_cycles_per_swallow.png")
    fig_toc(outdir / "fig_toc.png")
    return rid
