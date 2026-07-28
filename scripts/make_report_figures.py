#!/usr/bin/env python3
"""Render the four evidence figures from the frozen aggregate results."""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np


ROOT = Path(__file__).resolve().parents[1]
RESULTS = json.loads((ROOT / "reports/regression-tax/results.json").read_text())
OUT = ROOT / "reports/regression-tax/images"
OUT.mkdir(parents=True, exist_ok=True)

COLORS = {
    "none": "#4C78A8",
    "description_only": "#F58518",
    "procedure": "#E45756",
    "verbose_ground_verify": "#72B7B2",
    "ground_verify": "#54A24B",
}


def finish(name: str) -> None:
    plt.tight_layout()
    plt.savefig(OUT / name, dpi=180, bbox_inches="tight", facecolor="white")
    plt.close()


def paired_transitions() -> None:
    pairs = RESULTS["primary"]["pairedOutcomesVsNone"]
    labels = ["Descriptions only", "Procedure", "Verbose G+V"]
    keys = ["description_only", "procedure", "verbose_ground_verify"]
    gains = [pairs[k]["gain"] for k in keys]
    regressions = [-pairs[k]["regression"] for k in keys]
    x = np.arange(len(keys))
    plt.figure(figsize=(8.2, 4.5))
    plt.axhline(0, color="#333", linewidth=1)
    plt.bar(x, gains, color="#54A24B", width=0.62, label="Gains (fail→pass)")
    plt.bar(x, regressions, color="#E45756", width=0.62, label="Regressions (pass→fail)")
    for i, (g, r) in enumerate(zip(gains, regressions)):
        plt.text(i, g + 0.5, f"+{g}", ha="center", fontweight="bold")
        plt.text(i, r - 0.8, str(r), ha="center", va="top", fontweight="bold")
        plt.text(i, 1.2, f"net {g + r:+d}", ha="center", color="white", fontweight="bold")
    plt.xticks(x, labels)
    plt.ylabel("Paired task-seed transitions (n=96)")
    plt.title("Skills changed which tasks passed, not just how many")
    plt.ylim(-22, 7)
    plt.legend(frameon=False, ncol=2, loc="lower center")
    finish("paired-transitions.png")


def osmosis_heatmap() -> None:
    task_order = [
        "xlsx-percent-preserve",
        "xlsx-first-dedupe",
        "xlsx-last-day",
        "xlsx-known-average",
        "docx-literal-dates",
        "docx-paragraph-not-list",
        "docx-approved-memo",
        "docx-fill-template",
        "pptx-eight-lines",
        "pptx-three-slides",
        "pptx-exact-table",
        "pptx-seven-step-checklist",
    ]
    matrix = np.zeros((len(task_order), 8))
    for row in RESULTS["primary"]["osmosisRegressions"]:
        y = task_order.index(row["task"])
        for seed in row["seeds"]:
            matrix[y, seed] = 1
    plt.figure(figsize=(8.2, 5.2))
    plt.imshow(matrix, aspect="auto", cmap=plt.matplotlib.colors.ListedColormap(["#F1F3F5", "#F58518"]))
    plt.xticks(range(8), [f"s{i}" for i in range(8)])
    plt.yticks(range(len(task_order)), [x.replace("-", " ") for x in task_order], fontsize=8.5)
    plt.xlabel("Paired decoding seed")
    plt.title("Description-only regressions occurred with no skill body loaded")
    for y in range(matrix.shape[0]):
        for x in range(matrix.shape[1]):
            if matrix[y, x]:
                plt.text(x, y, "×", ha="center", va="center", color="white", fontweight="bold")
    plt.colorbar(ticks=[0, 1], label="pass→fail flip", fraction=0.035, pad=0.03)
    finish("osmosis-heatmap.png")


def domain_rates() -> None:
    domains = ["spreadsheet", "document", "presentation"]
    keys = ["none", "description_only", "procedure", "verbose_ground_verify"]
    labels = ["No skill", "Descriptions", "Procedure", "Verbose G+V"]
    x = np.arange(len(domains))
    width = 0.19
    plt.figure(figsize=(8.2, 4.5))
    for idx, (key, label) in enumerate(zip(keys, labels)):
        vals = [
            100 * RESULTS["primary"]["domainPass"][d][key] / RESULTS["primary"]["domainPass"][d]["total"]
            for d in domains
        ]
        plt.bar(x + (idx - 1.5) * width, vals, width, label=label, color=COLORS[key])
    plt.xticks(x, [d.title() for d in domains])
    plt.ylim(0, 108)
    plt.ylabel("Deterministic artifact pass rate (%)")
    plt.title("The regression tax was domain- and intervention-dependent")
    plt.legend(frameon=False, ncol=2)
    finish("domain-pass-rates.png")


def recovery_variants() -> None:
    rows = RESULTS["recovery"]["promptVariants"]
    labels = [r["name"] for r in rows]
    proc = [100 * r["procedureRecovered"] / r["baselineFailures"] for r in rows]
    gv = [100 * r["groundVerifyRecovered"] / r["baselineFailures"] for r in rows]
    x = np.arange(len(rows))
    width = 0.36
    plt.figure(figsize=(8.6, 4.7))
    plt.bar(x - width / 2, proc, width, label="Procedure", color="#E45756")
    plt.bar(x + width / 2, gv, width, label="Grounding + verification", color="#54A24B")
    plt.xticks(x, labels, rotation=12, ha="right")
    plt.ylabel("Baseline failures recovered (%)")
    plt.title("Recovery depended on how grounding and checking were phrased")
    plt.legend(frameon=False)
    for i, row in enumerate(rows):
        plt.text(i, -2.5, f"n={row['baselineFailures']}", ha="center", fontsize=8, color="#555")
    plt.ylim(-4, 23)
    finish("recovery-variants.png")


if __name__ == "__main__":
    paired_transitions()
    osmosis_heatmap()
    domain_rates()
    recovery_variants()
    print(f"Wrote figures to {OUT}")
