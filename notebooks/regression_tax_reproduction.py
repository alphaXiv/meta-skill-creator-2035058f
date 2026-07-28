import marimo

__generated_with = "0.23.15"
app = marimo.App(width="medium")


@app.cell(hide_code=True)
def _():
    import marimo as mo
    import matplotlib.pyplot as plt
    import numpy as np

    return mo, np, plt


@app.cell(hide_code=True)
def _():
    results = {
        "primary": {
            "paired_units": 96,
            "passes": {
                "No skill": 70,
                "Descriptions only": 61,
                "Procedure": 62,
                "Verbose grounding + verification": 54,
            },
            "transitions": {
                "Descriptions only": {"gain": 3, "regression": 12, "persistent": 58, "residual": 23},
                "Procedure": {"gain": 2, "regression": 10, "persistent": 60, "residual": 24},
                "Verbose grounding + verification": {"gain": 3, "regression": 19, "persistent": 51, "residual": 23},
            },
            "domain_passes": {
                "Spreadsheet": {"No skill": 18, "Descriptions only": 9, "Procedure": 12, "Verbose grounding + verification": 13},
                "Document": {"No skill": 20, "Descriptions only": 20, "Procedure": 18, "Verbose grounding + verification": 17},
                "Presentation": {"No skill": 32, "Descriptions only": 32, "Procedure": 32, "Verbose grounding + verification": 24},
            },
            "osmosis": {
                "xlsx-percent-preserve": [0, 2, 3, 4, 5, 6, 7],
                "xlsx-first-dedupe": [2, 3],
                "docx-literal-dates": [5, 7],
                "docx-paragraph-not-list": [3],
            },
        },
        "recovery": {
            "baseline_failures": 28,
            "procedure_recovered": 2,
            "concise_ground_verify_recovered": 5,
            "procedure_passes": 61,
            "concise_ground_verify_passes": 61,
        },
        "compute": {
            "backend": "Kubernetes",
            "gpu": "NVIDIA RTX PRO 6000 Blackwell",
            "peak_gpus": 16,
            "wall_hours": 0.38,
        },
    }
    return (results,)


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    # The regression tax, reproduced on office artifacts

    A procedural skill can help an agent solve new tasks while quietly breaking tasks it already solved. We tested that claim with agents that generated real spreadsheets, Word documents, and presentations, pairing every skill condition with the same task and decoding seed.

    **Verdict: partially reproduced.** Paired evaluation exposed substantial regressions, and descriptions alone caused failures with no skill body loaded. Concise grounding-plus-review guidance recovered more baseline failures than procedure alone, but it did not raise total accuracy and other verification prompts were negative.
    """)
    return


@app.cell(hide_code=True)
def _(np, plt, results):
    _transitions = results["primary"]["transitions"]
    _labels = list(_transitions)
    _gains = [_transitions[_name]["gain"] for _name in _labels]
    _regressions = [-_transitions[_name]["regression"] for _name in _labels]
    _short = ["Descriptions", "Procedure", "Verbose G+V"]
    _x = np.arange(len(_labels))
    _fig, _ax = plt.subplots(figsize=(8.2, 4.3))
    _ax.axhline(0, color="#333", linewidth=1)
    _ax.bar(_x, _gains, color="#54A24B", width=0.62, label="Gains")
    _ax.bar(_x, _regressions, color="#E45756", width=0.62, label="Regressions")
    for _i, (_g, _r) in enumerate(zip(_gains, _regressions)):
        _ax.text(_i, _g + 0.4, f"+{_g}", ha="center", fontweight="bold")
        _ax.text(_i, _r - 0.7, str(_r), ha="center", va="top", fontweight="bold")
        _ax.text(_i, 1.1, f"net {_g + _r:+d}", ha="center", color="white", fontweight="bold")
    _ax.set_xticks(_x, _short)
    _ax.set_ylabel("Paired task-seed transitions (n=96)")
    _ax.set_title("A net score hides both newly solved and newly broken work")
    _ax.set_ylim(-22, 7)
    _ax.legend(frameon=False, ncol=2, loc="lower center")
    _fig.tight_layout()
    _fig
    return


@app.cell(hide_code=True)
def _(mo):
    mo.md(r"""
    ## How to read the experiment

    The public suite contains 12 deterministic fixtures—four `.xlsx`, four `.docx`, and four `.pptx` tasks—repeated over eight paired seeds. The model wrote Python using `openpyxl`, `python-docx`, or `python-pptx`; validators reopened the artifacts and checked exact values, formulas, ordering, styles, and preservation constraints.

    The paper used 486 unreleased OfficeQA-Pro and SpreadsheetBench tasks across proprietary model–harness stacks. This notebook therefore reproduces the proposed mechanisms, not the paper's absolute regression rate.
    """)
    return


@app.cell(hide_code=True)
def _(mo, results):
    condition = mo.ui.dropdown(
        options=list(results["primary"]["transitions"]),
        value="Descriptions only",
        label="Inspect paired outcomes",
    )
    condition
    return (condition,)


@app.cell(hide_code=True)
def _(condition, mo, results):
    row = results["primary"]["transitions"][condition.value]
    mo.md(
        f"""
        **{condition.value}:** {row["gain"]} gains, {row["regression"]} regressions,
        {row["persistent"]} persistent successes, and {row["residual"]} residual failures.
        The aggregate net is **{row["gain"] - row["regression"]:+d}/96**, but the paired
        decomposition shows the much larger exchange underneath it.
        """
    )
    return


@app.cell(hide_code=True)
def _(np, plt, results):
    _domains = list(results["primary"]["domain_passes"])
    _conditions = ["No skill", "Descriptions only", "Procedure", "Verbose grounding + verification"]
    _colors = ["#4C78A8", "#F58518", "#E45756", "#72B7B2"]
    _x2 = np.arange(len(_domains))
    _width = 0.19
    _fig2, _ax2 = plt.subplots(figsize=(8.2, 4.2))
    for _i2, (_condition_name, _color) in enumerate(zip(_conditions, _colors)):
        _values = [100 * results["primary"]["domain_passes"][_d][_condition_name] / 32 for _d in _domains]
        _ax2.bar(_x2 + (_i2 - 1.5) * _width, _values, _width, label=_condition_name, color=_color)
    _ax2.set_xticks(_x2, _domains)
    _ax2.set_ylim(0, 108)
    _ax2.set_ylabel("Artifact pass rate (%)")
    _ax2.set_title("Context effects depended on the office domain")
    _ax2.legend(frameon=False, ncol=2)
    _fig2.tight_layout()
    _fig2
    return


@app.cell(hide_code=True)
def _(mo, results):
    recovery = results["recovery"]
    mo.md(
        f"""
        ## Grounding and verification: targeted recovery, not a universal win

        A concise overlay made task-specific strings, ordering rules, exceptions, and
        preservation constraints authoritative over generic skill heuristics. It recovered
        **{recovery["concise_ground_verify_recovered"]}/{recovery["baseline_failures"]}**
        baseline failures, compared with
        **{recovery["procedure_recovered"]}/{recovery["baseline_failures"]}** for procedure
        alone. Yet both passed **{recovery["procedure_passes"]}/96** overall, because the
        added context also traded away prior successes. Verbose assertions, nonblocking
        executable checks, and grounding-only wording were mixed or negative.

        This is why the verdict is partial: the recovery mechanism appears in a controlled
        prompt, but “add verification guidance” is not by itself a reliable recipe.
        """
    )
    return


@app.cell(hide_code=True)
def _(mo, results):
    compute = results["compute"]
    mo.md(
        f"""
        ## Reproducibility boundary

        Every formal run used OpenResearch **{compute["backend"]}** on
        **{compute["gpu"]}** GPUs, with a peak concurrent allocation of
        **{compute["peak_gpus"]} GPUs** and **{compute["wall_hours"]:.2f} hours**
        of elapsed wall time. The expensive model outputs are not required to read this
        notebook: all reported aggregates are embedded above, and the repository contains
        the fixtures, harness, deterministic validators, exact Kubernetes manifest, and
        experiment-branch provenance.
        """
    )
    return


if __name__ == "__main__":
    app.run()
