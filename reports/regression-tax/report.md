# Reproducing the Regression Tax in Office-Artifact Agents

Procedural “skills” are meant to help an agent complete recurring work, yet their instructions can also redirect behavior that was already correct. The paper [*The Regression Tax*](https://arxiv.org/abs/2607.22520) argues that average accuracy hides these swaps and that even an always-visible skill description can change an outcome without the skill being called. This reproduction tests those ideas with agents that must create real spreadsheets, Word documents, and presentations.

**Verdict — partially reproduced.** On a bounded public substitute for the unreleased benchmark corpus, paired evaluation clearly exposed regressions and description-only influence. Concise grounding-plus-review guidance recovered more baseline failures than procedure alone (5/28 versus 2/28), but did not improve total passes (both 61/96), and other checking formulations regressed.

[![Open in molab](https://marimo.io/molab-shield.svg)](https://molab.marimo.io/github/alphaXiv/meta-skill-creator-2035058f/blob/main/notebooks/regression_tax_reproduction.py)

![Gains above zero and regressions below zero for each skill context.](images/paired-transitions.png)

Each bar pairs the same task and decoding seed against no skill. Green is newly solved work; red is work the agent solved before context was added. A pass-rate change reports only the white net label, hiding both movements. Across 96 task-seed pairs, procedure produced 2 gains but 10 regressions; descriptions alone produced 3 gains and 12 regressions. The exact paired tests were \(p=.039\) and \(p=.035\), respectively.

## Setup

The original paper ran 5,832 task conditions: 486 OfficeQA-Pro and SpreadsheetBench tasks, four library conditions, and three proprietary model–harness stacks. Those task splits, trajectories, and the 6,000-run corpus are not released. We therefore test the mechanisms—not the paper’s absolute rates—on 12 repository-defined fixtures: four `.xlsx`, four `.docx`, and four `.pptx` tasks. Each validator reopens the produced OOXML file and checks exact formulas, values, order, styles, slide counts, and preservation requirements.

Qwen3-Coder-30B-A3B-Instruct generated Python that edited each fixture with `openpyxl`, `python-docx`, or `python-pptx`. Eight paired stochastic seeds were run under identical decoding and execution settings. The four contexts were no skill, descriptions only (no body loaded), descriptions plus a procedural body, and procedure plus grounding/verification guidance. The core intervention is small:

```python
if condition == "description_only":
    return SYSTEM_BASE + DESCRIPTIONS + "The skill bodies are not loaded."
if condition == "procedure":
    return SYSTEM_BASE + DESCRIPTIONS + PROCEDURES
if condition == "ground_verify":
    return SYSTEM_BASE + DESCRIPTIONS + PROCEDURES + GROUND_VERIFY
```

## Description osmosis

![A task-by-seed heatmap marking description-only pass-to-fail flips.](images/osmosis-heatmap.png)

Descriptions alone caused 12 pass→fail flips while `body_invoked` was false by construction. Seven of eight appeared on `xlsx-percent-preserve`: the resident cleanup description recommended normalizing percentage text even though the task required preserving source strings. The remaining flips affected deduplication, literal dates, and paragraph structure. This meets the paper’s strict observable criterion—outcome change with no body read and behavior in the direction named by the description—while avoiding a post-hoc invocation judgment.

## The tax depends on task and guidance

![Pass rates by office domain and context.](images/domain-pass-rates.png)

The effect was not uniform. Presentations were perfect under no skill, descriptions, and procedure, while spreadsheet accuracy fell from 56% without skill to 28% with descriptions and 38% with procedure. The first grounding/checking prompt was deliberately explicit but induced brittle assertions and duplicate structures; it dropped presentation accuracy to 75%. This is a useful negative result: asking for verification is not equivalent to supplying a reliable verifier.

## Can grounding and review recover failures?

![Baseline-failure recovery for four guidance formulations.](images/recovery-variants.png)

We refined the intervention without changing tasks, model, decoding, or validators. A concise prompt made task-specific strings, ordering, exceptions, and preservation rules authoritative over generic heuristics, then asked for a non-asserting review. Across eight seeds it recovered 5 of 28 no-skill failures, versus 2 for procedure alone. Yet both conditions passed 61/96 overall because the overlay also traded away successes. Nonblocking executable checks and grounding-only wording did not generalize the recovery. The evidence therefore supports targeted recovery, not a broad accuracy claim.

## Claim-by-claim assessment

| Claim | Paper evidence | Observed evidence | Assessment |
|---|---|---|---|
| Paired evaluation reveals hidden regressions | 553 gains, 324 regressions; regressions offset 59% of gross gains | Description-only 3 gains/12 regressions; procedure 2/10; similar net summaries hide much larger transition sets | **Aligned** |
| Descriptions influence outcomes without invocation | 14 OfficeQA-Pro and 70 SpreadsheetBench regressions classified as osmosis | 12 description-only regressions with no body loaded | **Aligned in this substitute suite** |
| Grounding and verification recover more than procedure | Trace/re-grading analysis motivates better grounding and executable checks | Concise overlay recovered 5/28 baseline failures vs 2/28, but total passes tied; three alternative formulations were mixed or negative | **Partially aligned** |

## Limits and provenance

This is a mechanism reproduction, not a numerical replication: synthetic public fixtures replace unreleased OfficeQA-Pro/SpreadsheetBench splits, and Qwen/vLLM replaces the paper’s proprietary stacks. The suite is small, task instructions intentionally expose conflicts with plausible office-skill heuristics, and GPU sampling remained measurably stochastic across repeated batches despite fixed seeds. Deterministic validators reduce grading ambiguity but cannot make the agent deterministic.

All experiments ran through OpenResearch Kubernetes on NVIDIA RTX PRO 6000 Blackwell GPUs, with a peak allocation of 16 GPUs and 0.38 hours of end-to-end wall time from first launch to final terminal run. The primary evidence is on [seeds 0–3](https://github.com/alphaXiv/meta-skill-creator-2035058f/tree/orx/python-shim-seeds-0-3) and [seeds 4–7](https://github.com/alphaXiv/meta-skill-creator-2035058f/tree/orx/python-shim-seeds-4-7); the promoted recovery test is on [concise seeds 0–3](https://github.com/alphaXiv/meta-skill-creator-2035058f/tree/orx/concise-task-authority-gv) and [concise seeds 4–7](https://github.com/alphaXiv/meta-skill-creator-2035058f/tree/orx/concise-gv-seeds-4-7). The self-contained notebook preserves all reported aggregates and recreates the figures without rerunning the model.
