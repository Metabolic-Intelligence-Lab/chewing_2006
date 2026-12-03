"""Does the shape of a burst tell a swallow from a chewing cycle? (revision i, check requested by the PI, 3 Dec 2026)

Exploratory, cohort only (the November 2026 session has already been viewed). Defined before the results were seen:

Units are submental bursts: peaks of the 0.11-s median-filtered submental envelope, divided by its 95th percentile inside
the bouts (prominence >= 0.10, >= 0.35 s apart). For each burst, shape features of both channels:
  submental: peak, duration (width at 10% of the prominence), half-width, rise and decay times, symmetry
             (rise / (rise + decay)), area, number of sub-peaks;
  masseter : value at the submental peak, mean and peak over the burst, ratio submental peak / masseter at the peak.
Groups:
  SW_END   burst after a bout end (after the last chewing cycle, up to 8 s, before the next bout) followed by a
           signalled swallow (signal from 0.5 s before the peak to 3 s after it);
  NOSW_END burst after a bout end with no signal within 6 s of the peak;
  CHEW     burst inside a bout with no signal within 4 s (a chewing burst);
  SW_CHEW  (secondary) the largest burst inside a bout from 2 s before to 0.5 s after a signal that falls in the bout.
Comparisons (logistic regression on the standardised features, 5-fold cross-validation grouped by participant,
out-of-fold AUC with a participant-bootstrap 95% interval; and the AUC of each feature alone):
  C1 (primary) SW_END vs NOSW_END + CHEW; C2 SW_END vs CHEW; C3 SW_END vs NOSW_END; C4 SW_CHEW vs CHEW.
Decision rule for C1, fixed in advance: AUC >= 0.75, the shape distinguishes the swallow; AUC < 0.65, it does not;
in between, partial.
Added before any result was seen: a burst after a bout end differs from a chewing burst also because the masseter is
quiet there (context, not shape). C1 and C3 are therefore also run with the submental shape features alone (C1s, C3s),
and C3 (swallow vs no swallow, both after a bout end) is the comparison specific to the swallow.
Added after C4 was seen, as a correction of its selection bias: choosing the largest burst in a window favours larger and
longer bursts, so C4b compares SW_CHEW with the largest burst chosen by the same rule around random times inside the bouts
(three per signal, at least 4 s from any signal).
"""
from __future__ import annotations

import pathlib
import warnings

import numpy as np
import pandas as pd
from scipy.ndimage import median_filter
from scipy.signal import find_peaks, peak_widths

import official
import internal_validation as iv

MF = 11
PROM, DIST_S = 0.10, 0.35
POST_END_S = 8.0
SIG_PRE, SIG_POST, FAR_END, FAR_CHEW = 0.5, 3.0, 6.0, 4.0
CHEW_PRE, CHEW_POST = 2.0, 0.5
SEED = 20261203
SHAPE = ["sub_peak", "sub_dur_s", "sub_fwhm_s", "sub_rise_s", "sub_decay_s", "sub_symmetry", "sub_area", "sub_nsub"]
FEATURES = SHAPE + ["mas_at_peak", "mas_mean", "mas_max", "ratio_sub_mas"]
LABELS = {"sub_peak": "submental peak", "sub_dur_s": "duration", "sub_fwhm_s": "half-width", "sub_rise_s": "rise time",
          "sub_decay_s": "decay time", "sub_symmetry": "symmetry", "sub_area": "area", "sub_nsub": "sub-peaks",
          "mas_at_peak": "masseter at the peak", "mas_mean": "masseter mean", "mas_max": "masseter maximum",
          "ratio_sub_mas": "submental / masseter"}


def _bursts(c):
    fs = float(c["fs"])
    d = median_filter(np.asarray(c["deg"], float), size=MF)
    m = median_filter(np.asarray(c["mast"], float), size=MF)
    inb = np.zeros(len(d), bool)
    for s, e in c["phases"]:
        inb[int(s):int(e)] = True
    if not inb.any():
        return pd.DataFrame()
    d = d / max(np.percentile(d[inb], 95), 1e-9)
    m = m / max(np.percentile(m[inb], 95), 1e-9)
    pk, pr = find_peaks(d, prominence=PROM, distance=max(1, int(DIST_S * fs)))
    if len(pk) == 0:
        return pd.DataFrame()
    w90 = peak_widths(d, pk, rel_height=0.9, prominence_data=(pr["prominences"], pr["left_bases"], pr["right_bases"]))
    w50 = peak_widths(d, pk, rel_height=0.5, prominence_data=(pr["prominences"], pr["left_bases"], pr["right_bases"]))
    rows = []
    for k, p in enumerate(pk):
        lo, hi = int(np.floor(w90[2][k])), int(np.ceil(w90[3][k]))
        lo, hi = max(lo, 0), min(hi, len(d) - 1)
        seg_d, seg_m = d[lo:hi + 1], m[lo:hi + 1]
        base = d[p] - pr["prominences"][k]
        sub = find_peaks(seg_d, prominence=0.05)[0]
        rise, decay = (p - w90[2][k]) / fs, (w90[3][k] - p) / fs
        rows.append(dict(t_s=p / fs, sub_peak=d[p], sub_dur_s=w90[0][k] / fs, sub_fwhm_s=w50[0][k] / fs, sub_rise_s=rise,
                         sub_decay_s=decay, sub_symmetry=rise / max(rise + decay, 1e-9),
                         sub_area=float(np.clip(seg_d - base, 0, None).sum() / fs), sub_nsub=max(1, len(sub)),
                         mas_at_peak=m[p], mas_mean=float(seg_m.mean()), mas_max=float(seg_m.max()),
                         ratio_sub_mas=d[p] / (m[p] + 0.05), in_bout=bool(inb[p])))
    return pd.DataFrame(rows)


def _rand_picks(b, c, rng, per_signal=3):
    """Largest burst inside a bout from 2 s before to 0.5 s after random times of the bouts, >= 4 s from any signal."""
    fs = float(c["fs"])
    sig = np.asarray(c["annots"], float)
    spans = [(s / fs, e / fs) for s, e in c["phases"] if e > s]
    t = b.t_s.to_numpy(); inb = b.in_bout.to_numpy(); pk = b.sub_peak.to_numpy()
    picks = set()
    n_in = int(sum(np.any([(s0 <= s <= e0) for s0, e0 in spans]) for s in sig)) if spans else 0
    n_want = per_signal * n_in             # three per signal that falls in a bout
    lengths = np.array([e - s for s, e in spans]) if spans else np.array([])
    tries = 0
    while len(picks) < n_want and tries < 50 * max(n_want, 1) and lengths.sum() > 0:
        tries += 1
        k = rng.choice(len(spans), p=lengths / lengths.sum())
        u = rng.uniform(*spans[k])
        if len(sig) and np.min(np.abs(sig - u)) <= FAR_CHEW:
            continue
        cand = np.where(inb & (t >= u - CHEW_PRE) & (t <= u + CHEW_POST))[0]
        if len(cand):
            picks.add(int(cand[np.argmax(pk[cand])]))
    return sorted(picks)


def _label(b, c):
    """Assign each burst of one recording to a group (or none)."""
    fs = float(c["fs"])
    sig = np.asarray(c["annots"], float)
    starts = np.array([s / fs for s, _ in c["phases"]]); ends = np.array([e / fs for _, e in c["phases"]])
    grp = np.array([""] * len(b), dtype=object)
    t = b.t_s.to_numpy()
    for i, ti in enumerate(t):
        near = sig[(sig >= ti - SIG_PRE) & (sig <= ti + SIG_POST)]
        dmin = np.min(np.abs(sig - ti)) if len(sig) else np.inf
        if b.in_bout.iloc[i]:
            if dmin > FAR_CHEW:
                grp[i] = "CHEW"
            continue
        prev_end = ends[ends <= ti]
        if len(prev_end) == 0:
            continue
        e = prev_end.max()
        nxt = starts[starts > e]
        if ti - e > POST_END_S or (len(nxt) and ti >= nxt.min()):
            continue
        if len(near):
            grp[i] = "SW_END"
        elif dmin > FAR_END:
            grp[i] = "NOSW_END"
    # secondary: the largest burst inside the bout around each signal that falls in a bout
    for s in sig:
        if not np.any((starts <= s) & (ends >= s)):
            continue
        cand = np.where(b.in_bout.to_numpy() & (t >= s - CHEW_PRE) & (t <= s + CHEW_POST))[0]
        if len(cand):
            j = cand[np.argmax(b.sub_peak.to_numpy()[cand])]
            grp[j] = "SW_CHEW"
    return grp


def collect(contexts, rng):
    out = []
    for c in contexts:
        if not (c.get("has_ann") and len(c["annots"])):
            continue
        b = _bursts(c)
        if b.empty:
            continue
        b["group"] = _label(b, c)
        b["ID"] = int(c["rid"])
        b["rand_pick"] = False
        b.loc[b.index[_rand_picks(b, c, rng)], "rand_pick"] = True
        out.append(b[(b.group != "") | b.rand_pick])
    return pd.concat(out, ignore_index=True)


def _auc(y, s):
    from sklearn.metrics import roc_auc_score
    return float(roc_auc_score(y, s)) if len(set(y)) == 2 else np.nan


def classify(B, pos, neg, rng, n_boot=1000, feats=None):
    from sklearn.linear_model import LogisticRegression
    from sklearn.model_selection import GroupKFold
    from sklearn.pipeline import make_pipeline
    from sklearn.preprocessing import StandardScaler
    feats = feats or FEATURES
    D = B[B.group.isin([pos] + list(neg))].copy()
    y = (D.group == pos).astype(int).to_numpy()
    X = D[feats].to_numpy(float)
    g = D.ID.to_numpy()
    oof = np.full(len(D), np.nan)
    for tr, te in GroupKFold(n_splits=5).split(X, y, g):
        if len(set(y[tr])) < 2:
            continue
        model = make_pipeline(StandardScaler(), LogisticRegression(class_weight="balanced", max_iter=2000))
        model.fit(X[tr], y[tr])
        oof[te] = model.predict_proba(X[te])[:, 1]
    ok = ~np.isnan(oof)
    auc = _auc(y[ok], oof[ok])
    ids = np.unique(g)
    boots = []
    for _ in range(n_boot):
        pick = rng.choice(ids, size=len(ids), replace=True)
        idx = np.concatenate([np.where((g == i) & ok)[0] for i in pick])
        if len(set(y[idx])) == 2:
            boots.append(_auc(y[idx], oof[idx]))
    feat = {f: _auc(y, D[f].to_numpy(float)) for f in FEATURES}
    used = feats
    return dict(auc=auc, lo=float(np.percentile(boots, 2.5)), hi=float(np.percentile(boots, 97.5)), n_pos=int(y.sum()),
                n_neg=int((1 - y).sum()), n_part_pos=int(D[D.group == pos].ID.nunique()), feat=feat, used=used,
                roc=(y[ok], oof[ok]))


def verdict(auc):
    return "distinguishes" if auc >= 0.75 else ("does not distinguish" if auc < 0.65 else "partial")


def _traces(contexts, B, groups, rng, win=1.5, n_max=400):
    """Median waveform of both envelopes aligned to the submental peak, per group."""
    G = np.round(np.arange(-win, win + 1e-9, 0.02), 2)
    by = {int(c["rid"]): c for c in contexts}
    out = {}
    for grp in groups:
        S = B[B.group == grp]
        if len(S) > n_max:
            S = S.iloc[np.sort(rng.choice(len(S), n_max, replace=False))]
        acc_d, acc_m = [], []
        for _, r in S.iterrows():
            c = by[int(r.ID)]; fs = float(c["fs"])
            d = median_filter(np.asarray(c["deg"], float), size=MF); m = median_filter(np.asarray(c["mast"], float), size=MF)
            inb = np.zeros(len(d), bool)
            for s, e in c["phases"]:
                inb[int(s):int(e)] = True
            d = d / max(np.percentile(d[inb], 95), 1e-9); m = m / max(np.percentile(m[inb], 95), 1e-9)
            tt = np.arange(len(d)) / fs
            if r.t_s - win < 0 or r.t_s + win > tt[-1]:
                continue
            acc_d.append(np.interp(r.t_s + G, tt, d)); acc_m.append(np.interp(r.t_s + G, tt, m))
        out[grp] = (np.array(acc_d), np.array(acc_m))
    return G, out


def figure(B, res, G, tr, out):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    col = {"SW_END": "#0F7C7A", "NOSW_END": "darkorange", "CHEW": "0.45", "SW_CHEW": "steelblue"}
    lab = {"SW_END": "after a bout end, with a signalled swallow", "NOSW_END": "after a bout end, no signal",
           "CHEW": "chewing burst", "SW_CHEW": "largest burst near a signal during chewing"}
    fig, axs = plt.subplots(1, 4, figsize=(17, 4.3))
    for ax, ch, k in ((axs[0], "submental", 0), (axs[1], "masseter", 1)):
        for grp in ("CHEW", "NOSW_END", "SW_END"):
            A = tr[grp][k]
            if len(A) == 0:
                continue
            med, q1, q3 = np.median(A, 0), np.percentile(A, 25, 0), np.percentile(A, 75, 0)
            ax.fill_between(G, q1, q3, color=col[grp], alpha=.15, lw=0)
            ax.plot(G, med, color=col[grp], lw=1.8, label=f"{lab[grp]} (n={len(A)})")
        ax.axvline(0, color="k", lw=.6, ls=":")
        ax.set_xlabel("time from the submental peak (s)"); ax.set_ylabel(f"{ch} envelope / bout p95")
        ax.set_title(f"({'ab'[k]}) {ch} around the submental burst", loc="left", fontsize=10)
        for sp in ("top", "right"):
            ax.spines[sp].set_visible(False)
    axs[0].legend(fontsize=7, frameon=False, loc="upper right")
    ax = axs[2]
    f1 = res["C1"]["feat"]; f2 = res["C2"]["feat"]; f3 = res["C3"]["feat"]
    y = np.arange(len(FEATURES))
    ax.barh(y, [f1[f] - 0.5 for f in FEATURES], left=0.5, color=col["SW_END"], alpha=.8, label="swallow vs any burst (C1)")
    ax.scatter([f2[f] for f in FEATURES], y, marker="|", s=90, color="0.3", label="vs chewing (C2)")
    ax.scatter([f3[f] for f in FEATURES], y, marker="x", s=25, color="darkorange", label="vs no-signal after bout (C3)")
    ax.axvline(0.5, color="k", lw=.6)
    for v in (0.35, 0.65):
        ax.axvline(v, color="0.75", lw=.6, ls="--")
    ax.set_yticks(y); ax.set_yticklabels([LABELS[f] for f in FEATURES], fontsize=8)
    ax.set_xlim(0.2, 0.8); ax.set_xlabel("AUC of the feature alone")
    ax.set_title("(c) each feature", loc="left", fontsize=10); ax.legend(fontsize=7, frameon=False, loc="lower right")
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    ax = axs[3]
    from sklearn.metrics import roc_curve
    for key, name, cc in (("C1", "C1 swallow vs any burst", col["SW_END"]), ("C2", "C2 vs chewing", "0.3"),
                          ("C3", "C3 vs no signal after bout", "darkorange"), ("C4", "C4 during chewing", "steelblue")):
        yy, ss = res[key]["roc"]
        fpr, tpr, _ = roc_curve(yy, ss)
        ax.plot(fpr, tpr, color=cc, lw=1.5, label=f"{name}: AUC {res[key]['auc']:.2f}")
    ax.plot([0, 1], [0, 1], color="0.7", lw=.8, ls=":")
    ax.set_xlabel("false-positive rate"); ax.set_ylabel("true-positive rate")
    ax.set_title("(d) all features together (cross-validated)", loc="left", fontsize=10)
    ax.legend(fontsize=7, frameon=False, loc="lower right")
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    fig.tight_layout(); fig.savefig(out, dpi=200); plt.close(fig)


def examples(contexts, B, out, rng, n=6, pre=2.0, post=3.5):
    """Example bursts for visual inspection: n per group from n different recordings, both envelopes, chosen at random
    with a fixed seed; the window reaches 3.5 s after the peak so that every signal of the group (up to +3 s) is shown."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    by = {int(c["rid"]): c for c in contexts}
    groups = ("SW_END", "NOSW_END", "CHEW")
    titles = {"SW_END": "after a bout end, signalled swallow", "NOSW_END": "after a bout end, no signal",
              "CHEW": "chewing burst"}
    fig, axs = plt.subplots(3, n, figsize=(2.6 * n, 6.6), sharey=True)
    for i, grp in enumerate(groups):
        S = B[B.group == grp]
        ids = rng.choice(np.unique(S.ID), min(n, S.ID.nunique()), replace=False)
        pick = pd.concat([S[S.ID == i].iloc[[rng.integers((S.ID == i).sum())]] for i in np.sort(ids)])
        for j, (_, r) in enumerate(pick.iterrows()):
            c = by[int(r.ID)]; fs = float(c["fs"])
            d = median_filter(np.asarray(c["deg"], float), size=MF); m = median_filter(np.asarray(c["mast"], float), size=MF)
            inb = np.zeros(len(d), bool)
            for s, e in c["phases"]:
                inb[int(s):int(e)] = True
            d = d / max(np.percentile(d[inb], 95), 1e-9); m = m / max(np.percentile(m[inb], 95), 1e-9)
            tt = np.arange(len(d)) / fs; w = (tt >= r.t_s - pre) & (tt <= r.t_s + post)
            ax = axs[i, j]
            ax.plot(tt[w] - r.t_s, m[w], color="steelblue", lw=1, label="masseter")
            ax.plot(tt[w] - r.t_s, d[w], color="darkorange", lw=1.2, label="submental")
            sig = np.asarray(c["annots"], float); sig = sig[(sig >= r.t_s - pre) & (sig <= r.t_s + post)]
            for s in sig:
                ax.axvline(s - r.t_s, color="k", lw=1.2)
            ax.set_xlim(-pre, post)
            if j == 0:
                ax.set_ylabel(titles[grp], fontsize=8)
            ax.set_title(f"recording {int(r.ID)}", fontsize=7)
            for sp in ("top", "right"):
                ax.spines[sp].set_visible(False)
    axs[0, 0].legend(fontsize=6, frameon=False, loc="upper left")
    fig.suptitle("Submental bursts aligned to their peak (0 s); black lines: signalled swallows", fontsize=10, x=0.01,
                 ha="left")
    fig.tight_layout(); fig.savefig(out, dpi=170); plt.close(fig)


def run(raw_dir, phases_dir, out_dir, official_res=None):
    rng = np.random.default_rng(SEED)
    out_dir = pathlib.Path(out_dir)
    if official_res is None:
        ids = set(int(i) for i in pd.read_csv(out_dir / "master_dataset.csv").ID)
        official_res = official.analyze_all(raw_dir, ids=ids)
    ctx = [c for c in iv._load_context(raw_dir, phases_dir, official_res) if c["has_ann"] and len(c["annots"])]
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        B = collect(ctx, rng)
        R = B[B.rand_pick].copy(); R["group"] = "RAND_CHEW"
        B4 = pd.concat([B[B.group == "SW_CHEW"], R], ignore_index=True)
        res = {"C1": classify(B, "SW_END", ["NOSW_END", "CHEW"], rng), "C2": classify(B, "SW_END", ["CHEW"], rng),
               "C3": classify(B, "SW_END", ["NOSW_END"], rng), "C4": classify(B, "SW_CHEW", ["CHEW"], rng),
               "C1s": classify(B, "SW_END", ["NOSW_END", "CHEW"], rng, feats=SHAPE),
               "C3s": classify(B, "SW_END", ["NOSW_END"], rng, feats=SHAPE),
               "C4b": classify(B4, "SW_CHEW", ["RAND_CHEW"], rng)}
    T = out_dir / "tables"; F = out_dir / "figures"
    T.mkdir(parents=True, exist_ok=True); F.mkdir(parents=True, exist_ok=True)
    B[B.group != ""].to_csv(T / "BS_bursts.csv", index=False)
    rows = []
    for k, name in (("C1", "swallow burst after a bout end vs any other burst (primary)"),
                    ("C2", "swallow burst after a bout end vs chewing bursts"),
                    ("C3", "swallow burst after a bout end vs bursts after a bout end without a signal"),
                    ("C4", "largest burst near a signal during chewing vs chewing bursts (secondary)"),
                    ("C1s", "C1 with the submental shape features only"),
                    ("C3s", "C3 with the submental shape features only (swallow-specific shape)"),
                    ("C4b", "C4 against the largest burst around random times inside the bouts (selection-matched)")):
        r = res[k]
        best = max(r["used"], key=lambda f: abs(r["feat"][f] - 0.5))
        rows.append(dict(comparison=k, description=name, auc=r["auc"], auc_lo=r["lo"], auc_hi=r["hi"], n_pos=r["n_pos"],
                         n_neg=r["n_neg"], n_participants_pos=r["n_part_pos"], best_feature=LABELS[best],
                         best_feature_auc=r["feat"][best], verdict=verdict(r["auc"]) if k == "C1" else ""))
    S = pd.DataFrame(rows)
    S.to_csv(T / "BS_summary.csv", index=False)
    pd.DataFrame([dict(comparison=k, feature=LABELS[f], auc=res[k]["feat"][f]) for k in res for f in FEATURES]) \
        .to_csv(T / "BS_feature_auc.csv", index=False)
    G, tr = _traces(ctx, B, ("SW_END", "NOSW_END", "CHEW"), rng)
    figure(B, res, G, tr, F / "fig_burst_shape.png")
    examples(ctx, B, F / "fig_burst_examples.png", np.random.default_rng(SEED))
    for _, r in S.iterrows():
        print(f"      {r.comparison}: AUC {r.auc:.2f} [{r.auc_lo:.2f}-{r.auc_hi:.2f}] (n {r.n_pos} vs {r.n_neg}; "
              f"{r.n_participants_pos} participants; best feature {r.best_feature} {r.best_feature_auc:.2f}) {r.verdict}")
    return S


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parents[2]
    run(str(base / "dati_raw"), str(base / "phases"), str(base / "analysis" / "outputs"))
