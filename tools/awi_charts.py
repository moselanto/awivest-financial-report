"""Chart images in the AWI palette for the 2026 reports (matplotlib)."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from pathlib import Path

P, M, G, L, T, TX, GR = "#702070", "#E00080", "#B7791F", "#E3D6E5", "#F8F4F9", "#2B2B2B", "#6B6B6B"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 9, "text.color": TX, "axes.labelcolor": TX,
                     "xtick.color": TX, "ytick.color": TX, "axes.edgecolor": L})

def _clean(ax):
    for s in ["top", "right", "left"]:
        ax.spines[s].set_visible(False)
    ax.tick_params(axis="y", length=0); ax.grid(axis="y", color=L, linewidth=0.6); ax.set_axisbelow(True)

def _save(fig, path):
    fig.tight_layout(); fig.savefig(path, dpi=200, facecolor="white", bbox_inches="tight", pad_inches=0.1); plt.close(fig); return str(path)

def bars(path, labels, values, highlight_last=False, fmt="{:.2f}", ylabel="KES millions", size=(6.6, 2.8)):
    fig, ax = plt.subplots(figsize=size)
    cols = [P] * len(values)
    if highlight_last: cols[-1] = M
    b = ax.bar(labels, values, color=cols, width=0.62)
    for r, v in zip(b, values):
        ax.text(r.get_x() + r.get_width() / 2, r.get_height(), fmt.format(v), ha="center", va="bottom", fontsize=8, color=TX)
    ax.set_ylabel(ylabel, color=GR); _clean(ax); ax.set_ylim(0, max(values) * 1.18)
    return _save(fig, path)

def hbars(path, labels, values, fmt="{:.2f}", xlabel="KES millions", size=(6.6, 2.4), colors=None):
    fig, ax = plt.subplots(figsize=size)
    cols = colors or [P, M, G, L, GR][:len(values)]
    b = ax.barh(labels[::-1], values[::-1], color=cols[::-1], height=0.55)
    for r, v in zip(b, values[::-1]):
        ax.text(r.get_width(), r.get_y() + r.get_height() / 2, "  " + fmt.format(v), va="center", fontsize=8)
    for s in ["top", "right", "bottom"]: ax.spines[s].set_visible(False)
    ax.tick_params(axis="x", length=0); ax.set_xticks([]); ax.set_xlim(0, max(values) * 1.25)
    ax.set_xlabel(xlabel, color=GR)
    return _save(fig, path)

def donut(path, labels, values, size=(6.6, 2.6)):
    fig, ax = plt.subplots(figsize=size)
    w, _ = ax.pie(values, colors=[P, M, G, L][:len(values)], startangle=90, counterclock=False,
                  wedgeprops=dict(width=0.38, edgecolor="white"))
    tot = sum(values)
    ax.legend(w, [f"{l}  {v:,.2f}M ({v / tot:.1%})" for l, v in zip(labels, values)], loc="center left",
              bbox_to_anchor=(1.0, 0.5), frameon=False, fontsize=8.5)
    ax.set_aspect("equal")
    return _save(fig, path)

def bridge(path, steps, size=(6.6, 2.9)):
    """steps: list of (label, value, kind) kind in start|up|down|end."""
    fig, ax = plt.subplots(figsize=size)
    run = 0; xs = []
    for i, (lab, v, k) in enumerate(steps):
        if k in ("start", "end"):
            ax.bar(i, v, color=P, width=0.6); top = v; run = v
        elif k == "up":
            ax.bar(i, v, bottom=run, color=M, width=0.6); run += v; top = run
        else:
            run -= v; ax.bar(i, v, bottom=run, color=G, width=0.6); top = run + v
        ax.text(i, top, f"{'-' if k == 'down' else ''}{v:,.2f}", ha="center", va="bottom", fontsize=8)
        xs.append(lab)
    ax.set_xticks(range(len(xs))); ax.set_xticklabels(xs, fontsize=7.5)
    lo = min(s[1] for s in steps if s[2] in ("start", "end"))
    ax.set_ylim(lo * 0.9, max(s[1] for s in steps if s[2] == "end") * 1.04)
    ax.set_ylabel("KES millions", color=GR); _clean(ax)
    return _save(fig, path)
