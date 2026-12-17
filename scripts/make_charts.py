#!/usr/bin/env python3
"""Render the five report charts (PNG, 2112x1001 px = 8.55 x 4.05 in @ ~247 dpi, the picture size on slides 8-12).

Usage:  python3 -I make_charts.py <data.json> <out_dir>

House style: AAC red C00000 / light blue 5B9BD5 / gold B8860B, thin grey grid, no box,
value captions on every OTHER year only (collision-checked against lines and each other),
bold end-of-line label at the last year, dashed vertical marker at the Surplus-Note pay-off year
(and at the peak AUK-dividend year when it is material).  Charts are written as
chart_atbv.png, chart_asbv.png, chart_combined.png, chart_capital.png, chart_xs_vs_sn.png
"""
import sys, json, os
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm

for f in ("/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf", "/usr/share/fonts/truetype/crosextra/Carlito-Bold.ttf",
          "/usr/share/fonts/truetype/crosextra/Carlito-Italic.ttf"):
    if os.path.exists(f):
        fm.fontManager.addfont(f)
plt.rcParams["font.family"] = ["Carlito", "DejaVu Sans"]   # Carlito is metric-compatible with Calibri

RED, BLUE, GOLD, GREY, INK = "#C00000", "#5B9BD5", "#B8860B", "#6E6E6E", "#1A1A1A"
W_IN, H_IN, DPI = 8.55, 4.05, 247


def money(v):
    return f"–${abs(v):,.0f}" if v < 0 else f"${v:,.0f}"


def draw(path, years, lines, ylabel, markers, end_fmt="{name}: {val}M"):
    """lines: list of (name, values, colour)."""
    fig, ax = plt.subplots(figsize=(W_IN, H_IN), dpi=DPI)
    fig.subplots_adjust(left=0.085, right=0.80, top=0.96, bottom=0.12)
    x = np.array(years, dtype=float)
    allv = np.concatenate([np.array(v, dtype=float) for _, v, _ in lines])
    lo, hi = min(0, np.nanmin(allv)), np.nanmax(allv)
    pad = (hi - lo) * 0.10
    ax.set_ylim(lo - pad * 0.6 if lo < 0 else -pad * 0.35, hi + pad * 1.2)
    ax.set_xlim(years[0] - 0.6, years[-1] + 0.4)
    ax.grid(axis="y", color="#DDDDDD", lw=0.8)
    ax.set_axisbelow(True)
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color("#BBBBBB")
    ax.tick_params(axis="both", colors=GREY, labelsize=9.5, length=0)
    ax.set_xticks([y for y in years if (y - years[0]) % 2 == 0] if years[0] % 2 == 0 else [y for y in years if y % 2 == 0])
    ax.set_ylabel(ylabel, color=GREY, fontsize=9.5)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:,.0f}"))

    # markers: vertical dashed lines now, italic notes placed later (collision-checked)
    for my, _ in markers:
        ax.axvline(my, color="#808080", ls=(0, (3, 3)), lw=1)

    for name, vals, col in lines:
        ax.plot(x, vals, color=col, lw=2.4, solid_capstyle="round", zorder=3)

    fig.canvas.draw()
    rend = fig.canvas.get_renderer()
    tr = ax.transData

    # collision geometry: sample every line densely in display space
    samples = []
    for _, vals, _ in lines:
        xs = np.linspace(x[0], x[-1], 400)
        ys = np.interp(xs, x, vals)
        samples.append(tr.transform(np.column_stack([xs, ys])))
    for my, _ in markers:                       # dashed marker lines also count as obstacles for text
        yy = np.linspace(ax.get_ylim()[0], ax.get_ylim()[1], 200)
        samples.append(tr.transform(np.column_stack([np.full_like(yy, my), yy])))
    samples = np.vstack(samples)
    placed = [t.get_window_extent(rend) for t in ax.texts]

    def collides(bb, own_pt):
        pts = samples
        inside = (pts[:, 0] > bb.x0 - 2) & (pts[:, 0] < bb.x1 + 2) & (pts[:, 1] > bb.y0 - 2) & (pts[:, 1] < bb.y1 + 2)
        if inside.any():
            return True
        for o in placed:
            if bb.overlaps(o):
                return True
        axbb = ax.get_window_extent(rend)
        return bb.x0 < axbb.x0 or bb.x1 > axbb.x1 or bb.y0 < axbb.y0 - 14 or bb.y1 > axbb.y1
    # marker notes: try top/bottom, right/left of the line, at several heights; keep the first slot free of lines/text
    y0, y1 = ax.get_ylim()
    for my, text in markers:
        done = False
        for yf in (0.97, 0.62, 0.30, 0.08):
            for side in ("right", "left"):
                t = ax.text(my + (0.15 if side == "right" else -0.15), y0 + (y1 - y0) * yf, text, color=GREY, style="italic",
                            fontsize=8.8, ha="left" if side == "right" else "right", va="top", linespacing=1.15)
                bb = t.get_window_extent(rend)
                if not collides(bb, None):
                    placed.append(bb)
                    done = True
                    break
                t.remove()
            if done:
                break
        if not done:
            print("  note: marker text for", my, "had no free slot; omitted")
    # captions on every other year (counting from the first year), plus dot markers
    cap_years = [y for y in years if (y - years[0]) % 2 == 0 and y != years[-1]]
    offsets = [(0, 11), (0, -15), (0, 24), (0, -28), (14, 11), (-14, 11), (14, -15), (-14, -15), (0, 38), (0, -42)]
    for name, vals, col in lines:
        for y in cap_years:
            v = vals[years.index(y)]
            ax.plot([y], [v], "o", ms=3.6, mfc=col, mec="white", mew=0.8, zorder=4)
            px = tr.transform((y, v))
            for dx, dy in offsets:
                t = ax.annotate(money(v), (y, v), xytext=(dx, dy), textcoords="offset points", ha="center", va="center",
                                fontsize=7.8, color=col, zorder=5)
                bb = t.get_window_extent(rend)
                if not collides(bb, px):
                    placed.append(bb)
                    break
                t.remove()          # no collision-free slot found -> omit this caption rather than overprint a line
    # end labels (bold, series colour), de-overlapped vertically
    ends = sorted([(vals[-1], name, col) for name, vals, col in lines])
    ypix = [tr.transform((years[-1], v))[1] for v, _, _ in ends]
    for i in range(1, len(ypix)):
        if ypix[i] - ypix[i - 1] < 26:
            ypix[i] = ypix[i - 1] + 26
    for (v, name, col), yp in zip(ends, ypix):
        dy_px = yp - tr.transform((years[-1], v))[1]          # nudge (pixels) so end labels never overlap
        ax.plot([years[-1]], [v], "o", ms=6.5, mfc=col, mec="white", mew=0.8, zorder=6, clip_on=False)
        ax.annotate(end_fmt.format(name=name.replace(" Balance (P&I)", ""), val=money(v)), (years[-1], v), xytext=(10 * DPI / 72, dy_px),
                    textcoords="offset pixels", va="center", ha="left", fontsize=10.5, fontweight="bold", color=col,
                    annotation_clip=False)
    # legend (top-left, ink text with coloured line key)
    leg = ax.legend([plt.Line2D([0], [0], color=c, lw=2.6) for _, _, c in lines], [n for n, _, _ in lines], loc="upper left",
                    frameon=False, fontsize=10, labelcolor=INK, handlelength=2.0, borderaxespad=0.1)
    fig.savefig(path, dpi=DPI, facecolor="white")
    plt.close(fig)


def main(data_path, out_dir):
    D = json.load(open(data_path))
    os.makedirs(out_dir, exist_ok=True)
    yrs, S = D["years"], D["series"]
    case = D.get("case_name") or "Active case"
    # marker: first year the Surplus-Note balance is zero after having been positive
    sn = S["sn_balance"]
    payoff = next((yrs[i] for i in range(1, len(sn)) if sn[i - 1] > 1 and sn[i] <= 0.5), None)
    mk_sn = [(payoff, f"{case}: Surplus\nNotes repaid at par")] if payoff else []
    # marker: peak AUK dividend year (active row) when material (> 100M)
    div = {int(k): v for k, v in D["vectors"]["auk_dividends_active"].items() if v is not None}
    pk = max(div, key=div.get) if div else None
    mk_div = [(pk, f"Peak AUK dividend:\n{money(div[pk])}M")] if pk and div[pk] > 100 and pk in yrs and pk != payoff else []
    both = sorted(mk_div + mk_sn)
    draw(os.path.join(out_dir, "chart_atbv.png"), yrs, [("AAC", S["atbv_aac"], RED), ("AUK", S["atbv_auk"], BLUE)], "ATBV ($ in millions)", both)
    draw(os.path.join(out_dir, "chart_asbv.png"), yrs, [("AAC", S["asbv_aac"], RED), ("AUK", S["asbv_auk"], BLUE)], "ASBV ($ in millions)", both)
    draw(os.path.join(out_dir, "chart_combined.png"), yrs, [("Total ATBV", S["atbv_total"], RED), ("Total ASBV", S["asbv_total"], BLUE)],
         "$ in millions", mk_sn)
    draw(os.path.join(out_dir, "chart_capital.png"), yrs, [("Total RAA", S["raa"], RED), ("Total RAPL", S["rapl"], GOLD), ("Excess Capital", S["xs_capital"], BLUE)],
         "$ in millions", mk_sn)
    draw(os.path.join(out_dir, "chart_xs_vs_sn.png"), yrs, [("Excess Capital", S["xs_capital"], RED), ("Surplus Notes Balance (P&I)", S["sn_balance"], BLUE)],
         "$ in millions", mk_sn)
    print("charts written to", out_dir)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
