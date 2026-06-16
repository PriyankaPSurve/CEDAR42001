"""
build_meridian_figures.py  —  publication-quality figures for the CyberICPS 2026 paper.

Reads the recoded Meridian / AeonMove assessment results
(MR_AeonMove_demo_report.xlsx, sheet "Assessment Results") and writes three
vector PDF figures to figures/ at the repo root:

  figures/fig_audit_vs_assurance.pdf   (Fig 1: Stage-A conformity vs Stage-B assurance)
  figures/fig_maturity_heatmap.pdf     (Fig 2: 8 layers x 5 maturity dimensions)
  figures/fig_risk_heatmap.pdf         (Fig 3: non-conformity by CPS impact x safety)

Standalone and READ-ONLY with respect to the engine: nothing in cedar_42001/ is
imported or modified. Everything is computed from the spreadsheet. The script is
deterministic — running it twice produces byte-identical PDFs (the matplotlib PDF
/CreationDate timestamp is suppressed via savefig metadata).

Usage:
    python scripts/build_meridian_figures.py
"""
from __future__ import annotations

import hashlib
import json
import pathlib
import subprocess
import sys

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.patches import Patch

# ── deterministic, LNCS-friendly rcParams ────────────────────────────────────
matplotlib.rcParams.update({
    "pdf.fonttype": 42,          # embed TrueType (required by LNCS)
    "ps.fonttype": 42,
    "svg.fonttype": "none",
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans"],   # pin face so glyph subset is reproducible
    "font.size": 8,
    "axes.linewidth": 0.6,
    "figure.dpi": 300,
})

ROOT = pathlib.Path(__file__).resolve().parent.parent
REPORT = ROOT / "MR_AeonMove_demo_report.xlsx"
SHEET = "Assessment Results"
FIG_DIR = ROOT / "figures"
ENGINE_HASHES = ROOT / "scripts" / "_engine_hashes_baseline.json"

SCORE_COLS = [
    "Traceability Score",
    "Operationalization Score",
    "Monitoring Score",
    "Improvement Score",
    "Cross-layer Integration Score",
]
REQUIRED_COLS = ["Finding", "CPS Layer", "CPS Impact", "Safety/Security Critical?"] + SCORE_COLS

LAYER_ORDER = ["G", "L1", "L2", "L3", "L4", "L5", "L6", "L7"]
SCORE_SHORT = ["Trace", "OpZn", "Mon", "Impr", "Cross"]
IMPACT_ORDER = ["Low", "Medium", "High", "Critical"]
SAFETY_ORDER = ["No", "Yes"]

# PDF metadata: drop the timestamp so re-runs are byte-identical; keep the rest fixed.
PDF_METADATA = {"CreationDate": None, "Creator": "build_meridian_figures.py", "Producer": ""}

# colour palette (Conformity ≠ High-assurance, so the Stage-A/Stage-B contrast lands)
C_CONFORMITY = "#3b78b0"   # blue
C_MINOR = "#f4a261"        # orange
C_MAJOR = "#c0392b"        # dark red
C_OFI = "#f4d35e"          # yellow
C_LOW = "#fdd0a2"          # pale orange
C_MEDIUM = "#fdae6b"       # mid orange
C_HIGH = "#2ca25f"         # green  (assured — distinct from conformity blue)
C_NONCONF = "#9e9e9e"      # grey


def fail(msg: str) -> "None":
    print(f"ERROR: {msg}", file=sys.stderr)
    raise SystemExit(1)


# ── data load + schema/contract checks ───────────────────────────────────────
def load_data() -> pd.DataFrame:
    if not REPORT.exists():
        fail(f"input file not found: {REPORT}")
    try:
        df = pd.read_excel(REPORT, sheet_name=SHEET)
    except Exception as exc:  # missing sheet, corrupt file, etc.
        fail(f"could not read sheet '{SHEET}' from {REPORT.name}: {exc}")
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        fail(f"schema mismatch — missing columns: {missing}")
    if len(df) != 159:
        fail(f"expected 159 rows, found {len(df)}")
    for col in SCORE_COLS:
        df[col] = pd.to_numeric(df[col], errors="coerce")
        if df[col].isna().any():
            fail(f"non-numeric maturity score in column '{col}'")
    print(f"input : {REPORT}")
    print(f"rows  : {len(df)}  (assert 159: OK)")
    fc = df["Finding"].value_counts().to_dict()
    print(f"findings: {fc}")
    for cls, exp in [("Conformity", 143), ("Minor NC", 8), ("Major NC", 7), ("OFI", 1)]:
        got = int(fc.get(cls, 0))
        if got != exp:
            fail(f"finding-class count mismatch: {cls} = {got}, expected {exp}")
    print("finding-class counts assert 143 / 8 / 7 / 1: OK")
    return df


def layer_code(value: object) -> str:
    """'L2 - Sensing and perception' -> 'L2'; 'G - Governance / AIMS layer' -> 'G'."""
    return str(value).split(" - ")[0].strip()


def save(fig: "plt.Figure", path: pathlib.Path) -> None:
    fig.savefig(path, format="pdf", bbox_inches="tight", pad_inches=0.05, metadata=PDF_METADATA)
    plt.close(fig)


def text_colour_for(rgba: tuple) -> str:
    """Black on light cells, white on dark cells (Rec. 601 luma)."""
    r, g, b = rgba[0], rgba[1], rgba[2]
    luma = 0.299 * r + 0.587 * g + 0.114 * b
    return "black" if luma > 0.55 else "white"


# ── FIGURE 1 ──────────────────────────────────────────────────────────────────
def figure1_audit_vs_assurance(df: pd.DataFrame) -> None:
    conf = df[df["Finding"] == "Conformity"]
    avg = conf[["Monitoring Score", "Improvement Score", "Cross-layer Integration Score"]].mean(axis=1)
    low = int((avg < 1.5).sum())
    medium = int(((avg >= 1.5) & (avg < 2.5)).sum())
    high = int((avg >= 2.5).sum())
    print(f"\nFigure 1 assurance bins: Low={low}  Medium={medium}  High={high}  (sum={low + medium + high})")
    if low + medium + high != 143:
        fail(f"assurance bins sum to {low + medium + high}, expected 143")

    n_total = 159
    nonconf = 16  # 8 Minor + 7 Major + 1 OFI

    top = [("Conformity", 143, C_CONFORMITY),
           ("Minor NC", 8, C_MINOR),
           ("Major NC", 7, C_MAJOR),
           ("OFI", 1, C_OFI)]
    bottom = [("Low assurance", low, C_LOW),
              ("Medium assurance", medium, C_MEDIUM),
              ("High assurance", high, C_HIGH),
              ("Non-conformant", nonconf, C_NONCONF)]

    fig, ax = plt.subplots(figsize=(4.5, 2.5))
    bar_h = 0.5
    y_top, y_bottom = 1.0, 0.0

    for y, segments, pct_label, pct_idx in [
        (y_top, top, "89.9 %", 0),       # annotate Conformity
        (y_bottom, bottom, "34.3 %", 2),  # annotate High assurance
    ]:
        left = 0.0
        for i, (_, value, colour) in enumerate(segments):
            ax.barh(y, value, height=bar_h, left=left, color=colour,
                    edgecolor="white", linewidth=0.6, zorder=3)
            if i == pct_idx:
                ax.text(left + value / 2.0, y, pct_label, ha="center", va="center",
                        fontsize=8, fontweight="bold",
                        color=text_colour_for(matplotlib.colors.to_rgba(colour)))
            left += value

    ax.text(0, y_top + bar_h / 2 + 0.06,
            "Stage A: Conformity audit (143 / 159 = 89.9 % conformant)",
            fontsize=8, fontweight="bold", va="bottom", ha="left")
    ax.text(0, y_bottom + bar_h / 2 + 0.06,
            "Stage B: Operational assurance (49 / 143 = 34.3 % assured)",
            fontsize=8, fontweight="bold", va="bottom", ha="left")

    ax.set_xlim(0, n_total)
    ax.set_ylim(-0.55, y_top + 0.75)
    ax.set_yticks([])
    ax.set_xlabel("Assessment items (n = 159)", fontsize=8)
    ax.tick_params(axis="x", labelsize=7)
    ax.set_xticks([0, 25, 50, 75, 100, 125, 143, 159])
    for spine in ("top", "left", "right"):
        ax.spines[spine].set_visible(False)

    handles = [Patch(facecolor=c, edgecolor="white", label=lbl)
               for lbl, _, c in top] + \
              [Patch(facecolor=c, edgecolor="white", label=lbl)
               for lbl, _, c in bottom]
    ax.legend(handles=handles, loc="upper center", bbox_to_anchor=(0.5, -0.32),
              ncol=4, fontsize=6.5, frameon=False, handlelength=1.2,
              columnspacing=1.0, handletextpad=0.4)

    save(fig, FIG_DIR / "fig_audit_vs_assurance.pdf")


# ── FIGURE 2 ──────────────────────────────────────────────────────────────────
def figure2_maturity_heatmap(df: pd.DataFrame) -> None:
    codes = df["CPS Layer"].map(layer_code)
    matrix = np.full((len(LAYER_ORDER), len(SCORE_COLS)), np.nan)
    for r, code in enumerate(LAYER_ORDER):
        rows = df[codes == code]
        if len(rows):
            for c, col in enumerate(SCORE_COLS):
                matrix[r, c] = rows[col].mean()

    frame = pd.DataFrame(np.round(matrix, 1), index=LAYER_ORDER, columns=SCORE_SHORT)
    print("\nFigure 2 mean-maturity matrix (8 x 5):")
    print(frame.to_string())

    fig, ax = plt.subplots(figsize=(4.5, 3.4))
    cmap = matplotlib.colormaps["viridis"]
    norm = matplotlib.colors.Normalize(vmin=0, vmax=4)
    im = ax.imshow(matrix, cmap=cmap, norm=norm, aspect="auto")

    ax.set_xticks(range(len(SCORE_SHORT)))
    ax.set_xticklabels(SCORE_SHORT, fontsize=7)
    ax.set_yticks(range(len(LAYER_ORDER)))
    ax.set_yticklabels(LAYER_ORDER, fontsize=7)
    ax.set_xlabel("Maturity dimension", fontsize=8)
    ax.set_ylabel("AI-CPS layer", fontsize=8)
    ax.tick_params(length=0)

    for r in range(len(LAYER_ORDER)):
        for c in range(len(SCORE_COLS)):
            val = matrix[r, c]
            if np.isnan(val):
                continue
            ax.text(c, r, f"{val:.1f}", ha="center", va="center", fontsize=7,
                    color=text_colour_for(cmap(norm(val))))

    cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.03)
    cbar.set_label("Mean maturity (0 = absent, 4 = optimized)", fontsize=7)
    cbar.ax.tick_params(labelsize=7)
    cbar.outline.set_linewidth(0.6)

    save(fig, FIG_DIR / "fig_maturity_heatmap.pdf")


# ── FIGURE 3 ──────────────────────────────────────────────────────────────────
def figure3_risk_heatmap(df: pd.DataFrame) -> None:
    nc = df[df["Finding"].isin(["Minor NC", "Major NC", "OFI"])]
    counts = np.zeros((len(IMPACT_ORDER), len(SAFETY_ORDER)), dtype=int)
    for r, impact in enumerate(IMPACT_ORDER):
        for c, safety in enumerate(SAFETY_ORDER):
            counts[r, c] = int(((nc["CPS Impact"] == impact) &
                                (nc["Safety/Security Critical?"] == safety)).sum())

    frame = pd.DataFrame(counts, index=IMPACT_ORDER, columns=SAFETY_ORDER)
    print("\nFigure 3 non-conformity count matrix (4 x 2):")
    print(frame.to_string())

    total = int(counts.sum())
    expected = {("total", None): (total, 16),
                ("High", "Yes"): (frame.loc["High", "Yes"], 5),
                ("High", "No"): (frame.loc["High", "No"], 2),
                ("Medium", "No"): (frame.loc["Medium", "No"], 8),
                ("Low", "No"): (frame.loc["Low", "No"], 1)}
    print("Figure 3 assertions:")
    for (impact, safety), (got, exp) in expected.items():
        cell = "total non-conformant + OFI" if safety is None else f"{impact} x {safety}"
        ok = int(got) == exp
        print(f"  {cell} = {int(got)} (expect {exp}) {'OK' if ok else 'MISMATCH'}")
        if not ok:
            fail(f"Figure 3 cell '{cell}' = {int(got)}, expected {exp}")

    fig, ax = plt.subplots(figsize=(3.5, 2.6))
    cmap = matplotlib.colormaps["Reds"]
    vmax = max(1, int(counts.max()))
    norm = matplotlib.colors.Normalize(vmin=0, vmax=vmax)
    im = ax.imshow(counts, cmap=cmap, norm=norm, aspect="auto")

    ax.set_xticks(range(len(SAFETY_ORDER)))
    ax.set_xticklabels(SAFETY_ORDER, fontsize=7)
    ax.set_yticks(range(len(IMPACT_ORDER)))
    ax.set_yticklabels(IMPACT_ORDER, fontsize=7)
    ax.set_xlabel("Safety / security critical", fontsize=8)
    ax.set_ylabel("CPS impact", fontsize=8)
    ax.tick_params(length=0)

    for r in range(len(IMPACT_ORDER)):
        for c in range(len(SAFETY_ORDER)):
            ax.text(c, r, str(counts[r, c]), ha="center", va="center", fontsize=8,
                    color=text_colour_for(cmap(norm(counts[r, c]))))

    cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    cbar.set_label("Non-conformant findings", fontsize=7)
    cbar.ax.tick_params(labelsize=7)
    cbar.outline.set_linewidth(0.6)

    save(fig, FIG_DIR / "fig_risk_heatmap.pdf")


# ── engine read-only check (git diff --stat, with hash fallback for non-git) ──
def check_engine_untouched() -> None:
    print("\n`git diff --stat` (no cedar_42001/ file may change):")
    try:
        out = subprocess.run(["git", "diff", "--stat"], cwd=ROOT,
                             capture_output=True, text=True, timeout=30)
        if out.returncode == 0:
            body = out.stdout.strip()
            print(body or "  (clean working tree)")
            offending = [ln for ln in body.splitlines() if "cedar_42001/" in ln]
            if offending:
                fail(f"cedar_42001/ files changed: {offending}")
            print("assert no cedar_42001/ file changed: OK (git)")
            return
    except (FileNotFoundError, subprocess.SubprocessError):
        pass
    # fallback: not a git repo here — compare engine hashes to the pre-recode snapshot.
    print("  git unavailable / not a repo — using SHA-256 snapshot fallback.")
    if not ENGINE_HASHES.exists():
        print("  (no baseline snapshot; this script imports nothing from cedar_42001/)")
        return
    baseline = json.loads(ENGINE_HASHES.read_text())
    changed = []
    for mod, old_hash in baseline.items():
        if not mod.startswith("cedar_42001/"):
            continue
        p = ROOT / mod
        cur = hashlib.sha256(p.read_bytes()).hexdigest() if p.exists() else None
        if cur != old_hash:
            changed.append(mod)
    if changed:
        fail(f"cedar_42001/ files changed vs baseline: {changed}")
    print("assert no cedar_42001/ file changed: OK (sha-256 vs baseline snapshot)")


def main() -> None:
    FIG_DIR.mkdir(exist_ok=True)
    df = load_data()
    figure1_audit_vs_assurance(df)
    figure2_maturity_heatmap(df)
    figure3_risk_heatmap(df)

    print("\nOutput PDFs:")
    for name in ("fig_audit_vs_assurance.pdf", "fig_maturity_heatmap.pdf", "fig_risk_heatmap.pdf"):
        p = FIG_DIR / name
        size = p.stat().st_size
        flag = "OK" if size < 200_000 else "TOO BIG"
        print(f"  {p}  ({size} bytes, < 200 KB: {flag})")
        if size >= 200_000:
            fail(f"{name} is {size} bytes (>= 200 KB)")

    check_engine_untouched()
    print("\nDONE.")


if __name__ == "__main__":
    main()
