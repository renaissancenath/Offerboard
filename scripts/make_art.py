"""
Draws the little leaf sprigs that sit in the dashboard cards.

Plain matplotlib, transparent png, so they work on both the light and the
dark theme. Run it once, the pngs live in docs/art/.

    python scripts/make_art.py
"""

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.patches import Circle, Ellipse

OUT = Path(__file__).resolve().parents[1] / "docs" / "art"

LEAVES = ["#6f8f5b", "#86a36f", "#9fb889", "#5d7a4b", "#b3c69e"]


def stem(ax, t, bend, color="#6b7f55", lw=1.6):
    # a gentle curve from bottom-right going up-left
    x = 0.72 - 0.4 * t + bend * np.sin(t * np.pi)
    y = 0.04 + 0.82 * t
    ax.plot(x, y, color=color, lw=lw, solid_capstyle="round")
    return x, y


def leaf(ax, x, y, angle, size, color, alpha=0.95):
    ax.add_patch(Ellipse((x, y), size, size * 0.42, angle=angle,
                         facecolor=color, edgecolor="none", alpha=alpha))
    # centre vein, tiny detail but it makes them look drawn rather than blobs
    r = np.radians(angle)
    dx, dy = np.cos(r) * size * 0.42, np.sin(r) * size * 0.42
    ax.plot([x - dx, x + dx], [y - dy, y + dy], color="#ffffff", lw=0.5, alpha=0.35)


def save(fig, name):
    fig.savefig(OUT / name, transparent=True)
    plt.close(fig)
    # stamp it as 96 dpi, otherwise excel shrinks it to a third of the size
    from PIL import Image
    im = Image.open(OUT / name)
    im.save(OUT / name, dpi=(96, 96), optimize=True)


def canvas(w, h):
    fig = plt.figure(figsize=(w, h), dpi=200)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    return fig, ax


def sprig(name, seed, bend=0.08, n=7, flowers=False):
    rng = np.random.default_rng(seed)
    fig, ax = canvas(1, 1)
    t = np.linspace(0, 1, 80)
    x, y = stem(ax, t, bend)
    for k in range(n):
        i = int(14 + k * (62 / n))
        d = np.degrees(np.arctan2(y[i + 1] - y[i], x[i + 1] - x[i]))
        size = 0.2 - k * 0.012
        for side in (-1, 1):
            if k == n - 1 and side == 1:
                continue
            ang = d + side * rng.uniform(38, 52)
            # push the leaf out along its own direction so its base sits on the stem
            lx = x[i] + np.cos(np.radians(ang)) * size * 0.48
            ly = y[i] + np.sin(np.radians(ang)) * size * 0.48
            leaf(ax, lx, ly, ang, size, LEAVES[(k * 2 + side + seed) % len(LEAVES)])
    if flowers:
        for fx, fy in ((x[-1], y[-1]), (x[52] - 0.08, y[52])):
            for a in range(5):
                r = np.radians(a * 72)
                ax.add_patch(Circle((fx + 0.035 * np.cos(r), fy + 0.035 * np.sin(r)), 0.03,
                                    facecolor="#f3e6c6", edgecolor="#d9a93e", lw=0.4))
            ax.add_patch(Circle((fx, fy), 0.018, facecolor="#d9a93e", edgecolor="none"))
    save(fig, name)


def branch(name):
    # taller one for the quote card
    fig, ax = canvas(1.2, 1.6)
    ax.set_xlim(0, 1.2)
    ax.set_ylim(0, 1.6)
    rng = np.random.default_rng(7)
    for base, lean, n in ((0.6, 0.18, 9), (0.55, -0.22, 7), (0.62, 0.02, 8)):
        t = np.linspace(0, 1, 90)
        x = base + lean * t + 0.05 * np.sin(t * 3)
        y = 0.05 + (1.25 if lean == 0.02 else 1.0) * t
        ax.plot(x, y, color="#6b7f55", lw=1.4)
        for k in range(n):
            i = int(12 + k * (70 / n))
            side = 1 if k % 2 else -1
            ang = 90 + side * rng.uniform(40, 60) - lean * 60
            leaf(ax, x[i] + 0.07 * side, y[i] + 0.02, ang, 0.2 - k * 0.012,
                 LEAVES[(k * 3) % len(LEAVES)])
    for fx, fy in ((0.64, 1.3), (0.8, 1.05), (0.33, 1.0)):
        for a in range(5):
            r = np.radians(a * 72 + 18)
            ax.add_patch(Circle((fx + 0.03 * np.cos(r), fy + 0.03 * np.sin(r)), 0.026,
                                facecolor="#fbf3e2", edgecolor="#d9a93e", lw=0.4))
        ax.add_patch(Circle((fx, fy), 0.014, facecolor="#d9a93e", edgecolor="none"))
    save(fig, name)


def vine(name):
    # long thin one for the footer
    fig, ax = canvas(4, 0.5)
    ax.set_xlim(0, 8)
    ax.set_ylim(0, 1)
    rng = np.random.default_rng(11)
    x = np.linspace(0.1, 7.9, 300)
    y = 0.5 + 0.12 * np.sin(x * 2.2)
    ax.plot(x, y, color="#6b7f55", lw=1.2)
    for k, xi in enumerate(np.arange(0.4, 7.8, 0.45)):
        yi = 0.5 + 0.12 * np.sin(xi * 2.2)
        side = 1 if k % 2 else -1
        ang = 90 + side * rng.uniform(40, 60)
        leaf(ax, xi + 0.06 * side, yi + 0.18 * side, ang, 0.34, LEAVES[k % len(LEAVES)])
    save(fig, name)


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    sprig("sprig-1.png", 1, bend=0.06)
    sprig("sprig-2.png", 2, bend=-0.05, n=6)
    sprig("sprig-3.png", 3, bend=0.1, n=8, flowers=True)
    sprig("sprig-4.png", 4, bend=0.0, n=7)
    branch("branch.png")
    vine("vine.png")
    print("art ->", OUT)
