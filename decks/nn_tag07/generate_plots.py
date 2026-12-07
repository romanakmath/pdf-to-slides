"""Generate high-DPI German lecture figures from SLP3 data and Tag 7 PyTorch experiments.

Run with an environment that provides matplotlib, numpy, torch, and scikit-learn
(e.g., ``educx/alle_aufgaben/.venv/bin/python decks/nn_tag07/generate_plots.py``).
"""

from __future__ import annotations

import argparse
import re
from collections import Counter
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.patches as patches
import matplotlib.pyplot as plt
import numpy as np
import torch
import torch.nn as nn
from sklearn.datasets import fetch_20newsgroups
from sklearn.metrics import confusion_matrix, precision_recall_fscore_support
from torch.utils.data import DataLoader, TensorDataset

REPO_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUT_DIR = REPO_ROOT / "build" / "nn_tag07" / "assets"

NAVY = "#003366"
BLUE = "#5B9BD5"
DARK_BLUE = "#2E75B6"
ORANGE = "#ED7D31"
RED = "#C00000"
SLATE = "#44546A"
GREEN = "#548235"
GRAY = "#7F7F7F"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "Arial", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.9,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.titlecolor": NAVY,
    "axes.labelsize": 11,
    "xtick.labelsize": 10,
    "ytick.labelsize": 10,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def clean_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    return ax


def make_heaps_law(out_dir: Path) -> None:
    fig, ax = plt.subplots(figsize=(5.4, 3.6), dpi=300)
    clean_axes(ax)
    N = np.logspace(1.4, 9, 300)
    V_curve = np.where(N < 1e3, 0.85 * N, 16.5 * (N ** 0.57))
    ax.loglog(N, V_curve, color=NAVY, lw=2.5, label=r"Heaps-Verlauf ($|V| = k\,N^\beta$)")
    N_lin = np.logspace(1.4, 3.5, 100)
    ax.loglog(N_lin, 0.85 * N_lin, "--", color=GREEN, lw=1.6, label=r"Anfangsphase ($\gamma \approx 1$, Funktionswörter)")

    pts = [
        (38, 30, "Tag 7 Mini\n(38 / 30)", (18, 22)),
        (148556, 14755, "20 Newsgroups\n(149k / 14,8k)", (-96, 20)),
        (884000, 29000, "Shakespeare\n(884k / 29k)", (14, -24)),
        (440_000_000, 2_000_000, "COCA\n(440M / 2M)", (-88, -28)),
    ]
    for x, y, lbl, off in pts:
        ax.scatter([x], [y], color=RED if "Newsgroups" in lbl or "Mini" in lbl else ORANGE, s=55, zorder=5)
        ax.annotate(
            lbl, (x, y), xytext=off, textcoords="offset points",
            fontsize=8.5, color="#222222",
            arrowprops=dict(arrowstyle="-", color="#999999", lw=0.7),
        )

    ax.set_xlabel("Korpusgröße in Wortinstanzen $N$ (log)")
    ax.set_ylabel("Vokabulargröße $|V|$ in Types (log)")
    ax.set_title("Wortschatzwachstum nach Herdan / Heaps (SLP3 Abb. 2.2)")
    ax.set_xlim(18, 1.5e9)
    ax.set_ylim(10, 1.5e7)
    ax.grid(True, which="major", ls=":", alpha=0.35)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.3)
    fig.tight_layout()
    fig.savefig(out_dir / "fig_heaps_law.png", dpi=300)
    plt.close(fig)


def make_greenberg_scale(out_dir: Path) -> None:
    fig, ax = plt.subplots(figsize=(8.6, 2.45), dpi=300)
    ax.set_xlim(0.88, 3.98)
    ax.set_ylim(-0.92, 0.95)
    ax.axis("off")

    ax.plot([1.0, 3.8], [0.0, 0.0], color=SLATE, lw=2.5, zorder=1)
    for x0, x1, col, lbl in [
        (1.0, 1.55, BLUE, "Analytisch / Isolierend"),
        (1.55, 2.85, DARK_BLUE, "Synthetisch"),
        (2.85, 3.8, RED, "Polysynthetisch"),
    ]:
        ax.plot([x0, x1], [0.0, 0.0], color=col, lw=6, solid_capstyle="butt", zorder=2)
        ax.text((x0 + x1) / 2, -0.74, lbl, ha="center", va="center", fontsize=10, fontweight="bold", color=col)

    langs = [
        (1.06, "Vietnamesisch\n(1,1)", 0.44, 0.0),
        (1.52, "Farsi\n(1,5)", 0.44, -0.05),
        (1.68, "Englisch\n(1,7)", -0.26, 0.02),
        (2.12, "Altenglisch\n(2,1)", 0.44, -0.04),
        (2.17, "Yakut\n(2,2)", -0.26, 0.02),
        (2.55, "Swahili\n(2,5)", 0.44, -0.04),
        (2.59, "Sanskrit\n(2,6)", -0.26, 0.04),
        (3.72, "Grönländisch\n(Inuit, 3,7)", 0.44, -0.04),
    ]
    for x, lbl, y_off, dx in langs:
        ax.scatter([x], [0.0], color="white", edgecolor=NAVY, linewidth=2.0, s=60, zorder=4)
        ax.plot([x, x + dx], [0.0, y_off * 0.62], color="#888888", lw=0.9, zorder=3)
        va = "bottom" if y_off > 0 else "top"
        ax.text(x + dx, y_off * 0.68, lbl, ha="center", va=va, fontsize=8.8, color="#111111")

    ax.set_title("Morpheme pro Wort über Sprachen hinweg (Greenberg 1960 / SLP3 Abb. 2.3)", fontsize=11.5, pad=6)
    fig.tight_layout()
    fig.savefig(out_dir / "fig_greenberg_scale.png", dpi=300)
    plt.close(fig)


def make_shakespeare_2d(out_dir: Path) -> None:
    fig, ax = plt.subplots(figsize=(5.0, 3.7), dpi=300)
    clean_axes(ax)
    plays = [
        ("As You Like It", 36, 1, DARK_BLUE, (-2, 10)),
        ("Twelfth Night", 58, 0, DARK_BLUE, (-38, 12)),
        ("Julius Caesar", 1, 7, RED, (8, -4)),
        ("Henry V", 4, 13, RED, (8, -2)),
    ]
    for name, x, y, col, off in plays:
        ax.annotate("", xy=(x, y), xytext=(0, 0), arrowprops=dict(arrowstyle="->", color=col, lw=1.8, alpha=0.75))
        ax.scatter([x], [y], color=col, s=65, zorder=5)
        ax.annotate(
            f"{name}\n[{x}, {y}]", (x, y), xytext=off, textcoords="offset points",
            fontsize=9, fontweight="bold", color=col,
        )

    ax.set_xlim(-2, 66)
    ax.set_ylim(-1.2, 15.5)
    ax.set_xlabel("Häufigkeit von „fool“")
    ax.set_ylabel("Häufigkeit von „battle“")
    ax.set_title("Dokumentvektoren in 2D (SLP3 Abb. 11.5)")
    ax.grid(True, ls=":", alpha=0.35)
    fig.tight_layout()
    fig.savefig(out_dir / "fig_shakespeare_2d.png", dpi=300)
    plt.close(fig)


def make_cosine_slp3(out_dir: Path) -> None:
    fig, ax = plt.subplots(figsize=(5.1, 3.7), dpi=300)
    clean_axes(ax)
    pts = [
        ("cherry", 2, 442, ORANGE, (14, -4)),
        ("digital", 1670, 5, DARK_BLUE, (-35, 36)),
        ("information", 3325, 5, NAVY, (-86, 48)),
    ]
    for name, x, y, col, off in pts:
        ax.annotate("", xy=(x, y), xytext=(0, 0), arrowprops=dict(arrowstyle="->", color=col, lw=2.2))
        ax.scatter([x], [y], color=col, s=65, zorder=5)
        ax.annotate(
            f"{name}\n({x}, {y})", (x, y), xytext=off, textcoords="offset points",
            fontsize=9.2, fontweight="bold", color=col,
            arrowprops=dict(arrowstyle="-", color=col, lw=0.7, alpha=0.6),
        )

    ax.text(
        1650, 210, "Kleiner Winkel zwischen\ndigital & information\n→ cos = 0,996",
        fontsize=9, color=NAVY, bbox=dict(boxstyle="round,pad=0.35", fc="#EEF4FB", ec=BLUE),
    )
    ax.text(
        460, 265, "Großer Winkel zu cherry\n→ cos = 0,018",
        fontsize=9, color=RED, bbox=dict(boxstyle="round,pad=0.35", fc="#FDF2F2", ec=RED),
    )

    ax.set_xlim(-80, 3580)
    ax.set_ylim(-25, 535)
    ax.set_xlabel("Kontextwort „computer“")
    ax.set_ylabel("Kontextwort „pie“")
    ax.set_title("Wortvektoren & Winkel (SLP3 Abb. 5.5)")
    ax.grid(True, ls=":", alpha=0.35)
    fig.tight_layout()
    fig.savefig(out_dir / "fig_cosine_slp3.png", dpi=300)
    plt.close(fig)


def make_analogy_parallelogram(out_dir: Path) -> None:
    fig, ax = plt.subplots(figsize=(4.9, 3.6), dpi=300)
    clean_axes(ax)
    pts = {
        "man": np.array([1.2, 1.3]),
        "woman": np.array([3.5, 1.8]),
        "king": np.array([2.1, 3.3]),
        "queen": np.array([4.4, 3.8]),
    }
    ax.annotate("", xy=pts["woman"], xytext=pts["man"], arrowprops=dict(arrowstyle="->", color=ORANGE, lw=2.3))
    ax.annotate("", xy=pts["queen"], xytext=pts["king"], arrowprops=dict(arrowstyle="->", color=ORANGE, lw=2.3, ls="--"))
    ax.annotate("", xy=pts["king"], xytext=pts["man"], arrowprops=dict(arrowstyle="->", color=BLUE, lw=1.8, alpha=0.8))
    ax.annotate("", xy=pts["queen"], xytext=pts["woman"], arrowprops=dict(arrowstyle="->", color=BLUE, lw=1.8, alpha=0.8))

    for k, p in pts.items():
        col = RED if k == "queen" else NAVY
        ax.scatter([p[0]], [p[1]], color=col, s=75, zorder=5)
        dy = -16 if k in ("man", "woman") else 10
        dx = -16 if k in ("man", "king") else 8
        ax.annotate(k, p, xytext=(dx, dy), textcoords="offset points", fontsize=11, fontweight="bold", color=col)

    ax.text(2.35, 1.10, r"$\vec{v}_{\mathrm{woman}} - \vec{v}_{\mathrm{man}}$", fontsize=9.5, color=ORANGE, ha="center")
    ax.text(3.15, 3.88, r"$\vec{v}_{\mathrm{queen}} - \vec{v}_{\mathrm{king}}$", fontsize=9.0, color=ORANGE, ha="center")
    ax.text(
        2.85, 4.50,
        r"$\vec{v}_{\mathrm{king}} - \vec{v}_{\mathrm{man}} + \vec{v}_{\mathrm{woman}} \approx \vec{v}_{\mathrm{queen}}$",
        fontsize=9.5, color=RED, ha="center", bbox=dict(boxstyle="round,pad=0.25", fc="#FDF2F2", ec=RED, lw=0.8),
    )

    ax.set_xlim(0.5, 5.2)
    ax.set_ylim(0.45, 5.05)
    ax.set_xticks([])
    ax.set_yticks([])
    ax.set_xlabel("Semantische Dimension 1 (z. B. Geschlecht)")
    ax.set_ylabel("Semantische Dimension 2 (z. B. Adel)")
    ax.set_title("Parallelogramm-Modell für Analogien (SLP3 Abb. 5.8/5.9)")
    fig.tight_layout()
    fig.savefig(out_dir / "fig_analogy_parallelogram.png", dpi=300)
    plt.close(fig)


def make_activations(out_dir: Path) -> None:
    fig, axes = plt.subplots(1, 2, figsize=(7.6, 3.05), dpi=300)
    z = np.linspace(-5, 5, 300)
    sig = 1 / (1 + np.exp(-z))
    th = np.tanh(z)
    relu = np.maximum(0, z)

    clean_axes(axes[0])
    axes[0].plot(z, sig, color=NAVY, lw=2.3, label=r"Sigmoid $\sigma(z)$")
    axes[0].plot(z, th, color=ORANGE, lw=2.0, ls="--", label=r"$\tanh(z)$")
    axes[0].axhline(0, color="#CCCCCC", lw=0.8)
    axes[0].axvline(0, color="#CCCCCC", lw=0.8)
    axes[0].set_title("Sigmoid & Tanh (SLP3 6.1/6.3a)", fontsize=10.8)
    axes[0].set_xlabel("Logit $z$")
    axes[0].set_ylabel("Aktivierung")
    axes[0].legend(fontsize=8.5, frameon=False)

    clean_axes(axes[1])
    axes[1].plot(z, relu, color=RED, lw=2.5, label=r"$\mathrm{ReLU}(z) = \max(0, z)$")
    axes[1].axhline(0, color="#CCCCCC", lw=0.8)
    axes[1].axvline(0, color="#CCCCCC", lw=0.8)
    axes[1].annotate(
        "Ableitung = 1\n(kein Vanishing Gradient)",
        xy=(2.2, 2.2), xytext=(-4.6, 2.55),
        fontsize=8.4, color=NAVY, arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
    )
    axes[1].set_title("ReLU im Hidden Layer (SLP3 6.3b)", fontsize=10.8)
    axes[1].set_xlabel("Logit $z$")
    axes[1].set_ylim(-0.4, 5.2)
    axes[1].legend(fontsize=8.4, loc="upper left", frameon=False)

    fig.tight_layout(w_pad=2.2)
    fig.savefig(out_dir / "fig_activations.png", dpi=300)
    plt.close(fig)


def tokenize(text: str) -> list[str]:
    return re.findall(r"[a-z]+", text.lower())


def bag_of_words(tokens: list[str], index: dict[str, int], length: int) -> np.ndarray:
    v = np.zeros(length, dtype=np.float32)
    for t in tokens:
        if t in index:
            v[index[t]] += 1.0
    return v


def kosinus(v: np.ndarray, w: np.ndarray) -> float:
    return float(np.dot(v, w) / (np.linalg.norm(v) * np.linalg.norm(w)))


def run_tag7_experiments_and_plots(out_dir: Path) -> None:
    # 1. Mini-Corpus heatmap
    MINI_KORPUS = [
        ("sci.space", "The rocket lifts off in the morning."),
        ("sci.space", "NASA launches a rocket at night."),
        ("rec.autos", "My car needs new tires."),
        ("rec.autos", "An old car makes a strange noise."),
        ("comp.graphics", "The graphics card renders the scene."),
        ("comp.graphics", "How do I render a 3D scene?"),
    ]
    labels = [l for l, _ in MINI_KORPUS]
    toks = [tokenize(t) for _, t in MINI_KORPUS]
    vocab = sorted({w for ts in toks for w in ts})
    idx = {w: i for i, w in enumerate(vocab)}
    X_mini = np.stack([bag_of_words(ts, idx, len(vocab)) for ts in toks])
    n = len(X_mini)
    K = np.array([[kosinus(X_mini[i], X_mini[j]) for j in range(n)] for i in range(n)])
    print("Mini-Corpus K matrix:\n", np.round(K, 3))

    fig, ax = plt.subplots(figsize=(4.8, 3.8), dpi=300)
    im = ax.imshow(K, cmap="Blues", vmin=0, vmax=1)
    short = [f"{i+1} {l.split('.')[-1]}" for i, l in enumerate(labels)]
    ax.set_xticks(range(n))
    ax.set_xticklabels(short, rotation=32, ha="right", fontsize=8.8)
    ax.set_yticks(range(n))
    ax.set_yticklabels(short, fontsize=8.8)
    for i in range(n):
        for j in range(n):
            col = "white" if K[i, j] > 0.5 else "#111111"
            ax.text(j, i, f"{K[i, j]:.2f}", ha="center", va="center", color=col, fontsize=8.2)
    for r, c in [(0, 4), (4, 0)]:
        rect = patches.Rectangle((c - 0.5, r - 0.5), 1, 1, fill=False, edgecolor=RED, lw=2.2)
        ax.add_patch(rect)
    ax.set_title("Kosinus zwischen Mini-Sätzen (rot: „the“-Falle = 0,47)", fontsize=10.5, pad=8)
    fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    fig.tight_layout()
    fig.savefig(out_dir / "fig_mini_cosine_heatmap.png", dpi=300)
    plt.close(fig)

    # 2. 20 Newsgroups exact Tag 7 dataset
    KATEGORIEN = ["comp.graphics", "rec.autos", "sci.space", "soc.religion.christian"]

    def lade_teilmenge(teil: str, pro_kategorie: int):
        daten = fetch_20newsgroups(
            subset=teil, categories=KATEGORIEN,
            remove=("headers", "footers", "quotes"), random_state=42,
        )
        texte, ys = [], []
        for k in range(len(KATEGORIEN)):
            for i in np.where(daten.target == k)[0][:pro_kategorie]:
                texte.append(daten.data[i])
                ys.append(k)
        return texte, np.array(ys)

    train_texte, train_labels = lade_teilmenge("train", 200)
    test_texte, test_labels = lade_teilmenge("test", 80)
    train_tokens = [tokenize(t) for t in train_texte]
    test_tokens = [tokenize(t) for t in test_texte]

    zaehler: Counter[str] = Counter()
    for ts in train_tokens:
        zaehler.update(ts)
    vokabular = sorted([w for w, c in zaehler.items() if c >= 3])
    index = {w: i for i, w in enumerate(vokabular)}
    X_train = torch.tensor(np.stack([bag_of_words(ts, index, len(vokabular)) for ts in train_tokens]))
    X_test = torch.tensor(np.stack([bag_of_words(ts, index, len(vokabular)) for ts in test_tokens]))
    y_train = torch.tensor(train_labels)
    y_test = torch.tensor(test_labels)

    lengths = [len(ts) for ts in train_tokens]
    fig, ax = plt.subplots(figsize=(5.1, 3.5), dpi=300)
    clean_axes(ax)
    clipped = [min(L, 600) for L in lengths]
    ax.hist(clipped, bins=30, color=BLUE, edgecolor="white")
    ax.axvline(np.median(lengths), color=RED, ls="--", lw=1.8, label=f"Median: {int(np.median(lengths))} Tokens")
    ax.set_xlabel("Tokens pro Trainingsbeitrag (ab 600 gebündelt)")
    ax.set_ylabel("Anzahl Beiträge")
    ax.set_title("20 Newsgroups: Beitragslängen (n = 800)")
    ax.legend(frameon=False, fontsize=9)
    fig.tight_layout()
    fig.savefig(out_dir / "fig_token_hist.png", dpi=300)
    plt.close(fig)

    # 3. Train TextMLP (10 epochs for Tutorial curve, checkpoint at epoch 5 for Solutions CM)
    class TextMLP(nn.Module):
        def __init__(self, eingaenge: int, hidden: int = 64, klassen: int = 4):
            super().__init__()
            self.fc1 = nn.Linear(eingaenge, hidden)
            self.fc2 = nn.Linear(hidden, klassen)

        def forward(self, x):
            return self.fc2(torch.relu(self.fc1(x)))

    torch.manual_seed(42)
    modell = TextMLP(len(vokabular))
    criterion = nn.CrossEntropyLoss()
    optimizer = torch.optim.Adam(modell.parameters(), lr=0.001)
    loader = DataLoader(
        TensorDataset(X_train, y_train), batch_size=32, shuffle=True,
        generator=torch.Generator().manual_seed(42),
    )
    test_loader = DataLoader(TensorDataset(X_test, y_test), batch_size=64)

    def bewerte(ldr):
        modell.eval()
        tl, c, n = 0.0, 0, 0
        with torch.no_grad():
            for xb, yb in ldr:
                lg = modell(xb)
                tl += criterion(lg, yb).item() * len(yb)
                c += int((lg.argmax(dim=1) == yb).sum())
                n += len(yb)
        return tl / n, c / n

    hist: dict[str, list[float]] = {"tr_l": [], "tr_a": [], "te_l": [], "te_a": []}
    cm_ep5 = None
    for ep in range(1, 11):
        modell.train()
        tl, c, n = 0.0, 0, 0
        for xb, yb in loader:
            optimizer.zero_grad()
            lg = modell(xb)
            loss = criterion(lg, yb)
            loss.backward()
            optimizer.step()
            tl += loss.item() * len(yb)
            c += int((lg.argmax(dim=1) == yb).sum())
            n += len(yb)
        tel, tea = bewerte(test_loader)
        hist["tr_l"].append(tl / n)
        hist["tr_a"].append(c / n)
        hist["te_l"].append(tel)
        hist["te_a"].append(tea)
        print(f"Ep {ep:2d}: tr_loss={tl/n:.3f} tr_acc={c/n:.3f} | te_loss={tel:.3f} te_acc={tea:.3f}")
        if ep == 5:
            modell.eval()
            with torch.no_grad():
                pred5 = modell(X_test).argmax(dim=1).numpy()
            cm_ep5 = confusion_matrix(y_test.numpy(), pred5)
            p, r, f1, _ = precision_recall_fscore_support(y_test.numpy(), pred5, average=None)
            p_mac, r_mac, f1_mac, _ = precision_recall_fscore_support(y_test.numpy(), pred5, average="macro")
            p_mic, r_mic, f1_mic, _ = precision_recall_fscore_support(y_test.numpy(), pred5, average="micro")
            print("Epoch 5 CM:\n", cm_ep5)
            for k, name in enumerate(KATEGORIEN):
                print(f"  {name:25s}: P={p[k]:.3f} R={r[k]:.3f} F1={f1[k]:.3f}")
            print(f"  Macro: P={p_mac:.3f} R={r_mac:.3f} F1={f1_mac:.3f}")
            print(f"  Micro: P={p_mic:.3f} R={r_mic:.3f} F1={f1_mic:.3f}")

    epochen = range(1, 11)
    fig, axes = plt.subplots(1, 2, figsize=(8.8, 3.4), dpi=300)
    clean_axes(axes[0])
    axes[0].plot(epochen, hist["tr_l"], "o-", color=NAVY, lw=2, label="Training")
    axes[0].plot(epochen, hist["te_l"], "s-", color=ORANGE, lw=2, label="Test")
    axes[0].axhline(np.log(4), color=GRAY, ls=":", lw=1.3, label=r"Zufall ($\log 4 \approx 1{,}39$)")
    axes[0].set_xlabel("Epoche")
    axes[0].set_ylabel("Cross-Entropy-Loss")
    axes[0].set_title("Verlustkurve (TextMLP)")
    axes[0].legend(frameon=False, fontsize=8.8)

    clean_axes(axes[1])
    axes[1].plot(epochen, hist["tr_a"], "o-", color=NAVY, lw=2, label="Training")
    axes[1].plot(epochen, hist["te_a"], "s-", color=ORANGE, lw=2, label="Test")
    axes[1].axhline(0.25, color=GRAY, ls=":", lw=1.3, label="Zufall (25 %)")
    axes[1].annotate(
        "Overfitting-Lücke", xy=(8.5, 0.99), xytext=(5.5, 0.68),
        fontsize=8.8, color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.1),
    )
    axes[1].set_xlabel("Epoche")
    axes[1].set_ylabel("Accuracy")
    axes[1].set_ylim(0.15, 1.05)
    axes[1].set_title("Accuracy-Kurve (Test ≈ 83–85 %)")
    axes[1].legend(frameon=False, fontsize=8.8, loc="lower right")
    fig.tight_layout()
    fig.savefig(out_dir / "fig_tag7_learning_curves.png", dpi=300)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(4.9, 3.8), dpi=300)
    ax.imshow(cm_ep5, cmap="Blues")
    short_k = ["graphics", "autos", "space", "christian"]
    ax.set_xticks(range(4))
    ax.set_xticklabels(short_k, rotation=25, ha="right", fontsize=9.5)
    ax.set_yticks(range(4))
    ax.set_yticklabels(short_k, fontsize=9.5)
    for i in range(4):
        for j in range(4):
            col = "white" if cm_ep5[i, j] > 35 else "#111111"
            ax.text(j, i, str(cm_ep5[i, j]), ha="center", va="center", color=col, fontsize=11, fontweight="bold")
    ax.set_xlabel("Vorhersage")
    ax.set_ylabel("Wahre Kategorie")
    ax.set_title("Confusion Matrix (Test, 271/320 = 84,7 %)", fontsize=10.5, pad=8)
    fig.tight_layout()
    fig.savefig(out_dir / "fig_tag7_confusion_matrix.png", dpi=300)
    plt.close(fig)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=DEFAULT_OUT_DIR)
    args = ap.parse_args()
    out_dir: Path = args.out_dir
    out_dir.mkdir(parents=True, exist_ok=True)

    make_heaps_law(out_dir)
    make_greenberg_scale(out_dir)
    make_shakespeare_2d(out_dir)
    make_cosine_slp3(out_dir)
    make_analogy_parallelogram(out_dir)
    make_activations(out_dir)
    run_tag7_experiments_and_plots(out_dir)
    print("All plots saved to", out_dir)


if __name__ == "__main__":
    main()
