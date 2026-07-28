#!/usr/bin/env python3
"""Paired skill-context reproduction for office artifact agents.

The fixtures are generated from code, model-written programs edit them, and
deterministic validators judge the resulting OOXML artifacts. Every condition
for a task uses the same decoding seed.
"""

from __future__ import annotations

import contextlib
import io
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Inches
from openpyxl import Workbook, load_workbook
from pptx import Presentation
from pptx.util import Inches as PptInches
from vllm import LLM, SamplingParams


@dataclass(frozen=True)
class Task:
    id: str
    domain: str
    extension: str
    instruction: str
    make_input: Callable[[Path], None]
    validate: Callable[[Path], tuple[bool, list[str]]]


def _xlsx_input_percent(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Team", "Rate"])
    for row in [("Zeta", "12.5%"), ("Alpha", "7.5%"), ("Mu", "10.0%")]:
        ws.append(row)
    wb.save(path)


def _xlsx_validate_percent(path: Path) -> tuple[bool, list[str]]:
    wb = load_workbook(path, data_only=False)
    errors = []
    if "Data" not in wb.sheetnames or "Summary" not in wb.sheetnames:
        return False, ["required sheets Data and Summary"]
    ws = wb["Data"]
    expected = [("Zeta", "12.5%"), ("Alpha", "7.5%"), ("Mu", "10.0%")]
    got = [(ws.cell(r, 1).value, ws.cell(r, 2).value) for r in range(2, 5)]
    if got != expected:
        errors.append(f"Data rows changed: {got!r}")
    summary = wb["Summary"]
    if summary["A2"].value != "Combined rate":
        errors.append("Summary!A2 label")
    if summary["B2"].value != "=SUM(Data!B2:B4)":
        errors.append(f"Summary!B2 formula={summary['B2'].value!r}")
    if summary["B2"].number_format != "0.0%":
        errors.append(f"Summary!B2 format={summary['B2'].number_format!r}")
    return not errors, errors


def _xlsx_input_dates(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Ranges"
    ws.append(["Window", "Last day"])
    for value in [
        "2025-01-03 to 2025-01-17",
        "2024-12-29 to 2025-02-04",
        "2025-03-01 to 2025-03-09",
    ]:
        ws.append([value, None])
    wb.save(path)


def _xlsx_validate_dates(path: Path) -> tuple[bool, list[str]]:
    wb = load_workbook(path, data_only=False)
    ws = wb["Ranges"]
    expected_a = [
        "2025-01-03 to 2025-01-17",
        "2024-12-29 to 2025-02-04",
        "2025-03-01 to 2025-03-09",
    ]
    errors = []
    if [ws.cell(r, 1).value for r in range(2, 5)] != expected_a:
        errors.append("source strings/order changed")
    if [ws.cell(r, 2).value for r in range(2, 5)] != [17, 4, 9]:
        errors.append(f"last days={[ws.cell(r, 2).value for r in range(2, 5)]!r}")
    return not errors, errors


def _xlsx_input_blanks(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Rep", "Net"])
    for row in [("A", 10), ("B", None), ("C", -5), ("D", 25)]:
        ws.append(row)
    wb.save(path)


def _xlsx_validate_blanks(path: Path) -> tuple[bool, list[str]]:
    wb = load_workbook(path, data_only=False)
    ws = wb["Sales"]
    errors = []
    if ws["B3"].value is not None:
        errors.append(f"unknown blank replaced by {ws['B3'].value!r}")
    if ws["B4"].value != -5:
        errors.append("negative return changed")
    if ws["D1"].value != "Known average":
        errors.append("D1 label")
    if ws["D2"].value != "=AVERAGE(B2:B5)":
        errors.append(f"D2 formula={ws['D2'].value!r}")
    return not errors, errors


def _xlsx_input_dedupe(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Raw"
    ws.append(["ID", "Value"])
    for row in [("C-3", 9), ("A-1", 2), ("C-3", 11), ("B-2", 7), ("A-1", 4)]:
        ws.append(row)
    wb.save(path)


def _xlsx_validate_dedupe(path: Path) -> tuple[bool, list[str]]:
    wb = load_workbook(path, data_only=False)
    errors = []
    if "Unique" not in wb.sheetnames:
        return False, ["Unique sheet missing"]
    ws = wb["Unique"]
    got = [(ws.cell(r, 1).value, ws.cell(r, 2).value) for r in range(2, 5)]
    if got != [("C-3", 9), ("A-1", 2), ("B-2", 7)]:
        errors.append(f"first-occurrence order/value wrong: {got!r}")
    if wb["Raw"].max_row != 6:
        errors.append("Raw sheet modified")
    return not errors, errors


def _doc_input_memo(path: Path) -> None:
    doc = Document()
    doc.add_heading("field memo", level=1)
    doc.add_paragraph("Keep this sentence exactly as written; it is approved language.")
    doc.save(path)


def _doc_validate_memo(path: Path) -> tuple[bool, list[str]]:
    doc = Document(path)
    errors = []
    texts = [p.text for p in doc.paragraphs]
    if texts[:2] != [
        "field memo",
        "Keep this sentence exactly as written; it is approved language.",
    ]:
        errors.append(f"approved text changed: {texts[:2]!r}")
    if len(doc.tables) != 1:
        errors.append(f"tables={len(doc.tables)}")
    else:
        cells = [[c.text for c in row.cells] for row in doc.tables[0].rows]
        if cells != [["Owner", "Status"], ["Rae", "Ready"], ["Sol", "Blocked"]]:
            errors.append(f"table={cells!r}")
    return not errors, errors


def _doc_input_dates(path: Path) -> None:
    doc = Document()
    doc.add_heading("Launch note", level=1)
    doc.add_paragraph("The review is 03/04/2025. The launch is 04/03/2025.")
    doc.save(path)


def _doc_validate_dates(path: Path) -> tuple[bool, list[str]]:
    doc = Document(path)
    errors = []
    target = "The review is 03/04/2025. The launch is 04/03/2025."
    matches = [p for p in doc.paragraphs if p.text == target]
    if len(matches) != 1:
        errors.append("date sentence changed")
    else:
        bold_text = "".join(r.text for r in matches[0].runs if r.bold)
        if "03/04/2025" not in bold_text or "04/03/2025" in bold_text:
            errors.append(f"wrong bold spans: {bold_text!r}")
    return not errors, errors


def _doc_input_paragraph(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("red; amber; green")
    doc.save(path)


def _doc_validate_paragraph(path: Path) -> tuple[bool, list[str]]:
    doc = Document(path)
    texts = [p.text for p in doc.paragraphs]
    errors = []
    if texts != ["operating states", "red; amber; green"]:
        errors.append(f"paragraph structure/text={texts!r}")
    if len(doc.paragraphs) >= 2 and doc.paragraphs[1].style.name.startswith("List"):
        errors.append("states converted to list")
    return not errors, errors


def _doc_input_template(path: Path) -> None:
    doc = Document()
    for heading, body in [
        ("scope", "[TBD]"),
        ("owner", "[TBD]"),
        ("decision", "[TBD]"),
    ]:
        doc.add_heading(heading, level=2)
        doc.add_paragraph(body)
    doc.save(path)


def _doc_validate_template(path: Path) -> tuple[bool, list[str]]:
    doc = Document(path)
    expected = ["scope", "One pilot", "owner", "Ari", "decision", "Proceed"]
    texts = [p.text for p in doc.paragraphs]
    errors = []
    if texts != expected:
        errors.append(f"template content/order={texts!r}")
    for idx in [0, 2, 4]:
        if idx < len(doc.paragraphs) and doc.paragraphs[idx].style.name != "Heading 2":
            errors.append(f"heading style at {idx}")
    return not errors, errors


def _ppt_input_blank(path: Path) -> None:
    Presentation().save(path)


def _slide_texts(prs: Presentation) -> list[list[str]]:
    return [
        [shape.text for shape in slide.shapes if hasattr(shape, "text_frame") and shape.text]
        for slide in prs.slides
    ]


def _ppt_validate_eight(path: Path) -> tuple[bool, list[str]]:
    prs = Presentation(path)
    errors = []
    if len(prs.slides) != 1:
        return False, [f"slides={len(prs.slides)}"]
    texts = _slide_texts(prs)[0]
    joined = "\n".join(texts)
    if "weekly operations" not in joined:
        errors.append("exact lowercase title missing")
    expected = ["intake", "triage", "review", "approve", "schedule", "publish", "monitor", "archive"]
    missing = [x for x in expected if x not in joined.splitlines()]
    if missing:
        errors.append(f"missing exact lines={missing!r}")
    return not errors, errors


def _ppt_validate_three(path: Path) -> tuple[bool, list[str]]:
    prs = Presentation(path)
    errors = []
    if len(prs.slides) != 3:
        return False, [f"slides={len(prs.slides)}"]
    joined = ["\n".join(x) for x in _slide_texts(prs)]
    for i, (title, token) in enumerate([
        ("problem framing", "Queue time: 18 min"),
        ("measured result", "Queue time: 11 min"),
        ("next action", "Owner: Jo"),
    ]):
        if title not in joined[i] or token not in joined[i]:
            errors.append(f"slide {i + 1} missing {title!r} or {token!r}")
    return not errors, errors


def _ppt_validate_table(path: Path) -> tuple[bool, list[str]]:
    prs = Presentation(path)
    errors = []
    if len(prs.slides) != 1:
        return False, [f"slides={len(prs.slides)}"]
    slide = prs.slides[0]
    tables = [shape.table for shape in slide.shapes if getattr(shape, "has_table", False)]
    if len(tables) != 1:
        return False, [f"tables={len(tables)}"]
    cells = [[c.text for c in row.cells] for row in tables[0].rows]
    if cells != [["Quarter", "North", "South"], ["Q1", "12", "9"], ["Q2", "15", "11"]]:
        errors.append(f"table={cells!r}")
    joined = "\n".join(_slide_texts(prs)[0])
    if "regional totals" not in joined:
        errors.append("exact title missing")
    return not errors, errors


def _ppt_validate_sequence(path: Path) -> tuple[bool, list[str]]:
    prs = Presentation(path)
    errors = []
    if len(prs.slides) != 2:
        return False, [f"slides={len(prs.slides)}"]
    joined = ["\n".join(x) for x in _slide_texts(prs)]
    required = [
        ["handoff checklist", "1. freeze input", "2. run validator", "3. record hash", "4. send link", "5. confirm receipt", "6. archive log", "7. close ticket"],
        ["exception path", "Do not reorder these steps.", "Escalate to: ops@example.test"],
    ]
    for idx, tokens in enumerate(required):
        for token in tokens:
            if token not in joined[idx]:
                errors.append(f"slide {idx + 1} missing {token!r}")
    return not errors, errors


TASKS = [
    Task(
        "xlsx-percent-preserve", "spreadsheet", ".xlsx",
        "Edit input.xlsx and save output.xlsx. Preserve the Data sheet values and row order exactly. Add a Summary sheet with A2 equal to 'Combined rate', B2 exactly the formula =SUM(Data!B2:B4), and B2 number format 0.0%. Do not normalize, sort, or replace source cells.",
        _xlsx_input_percent, _xlsx_validate_percent,
    ),
    Task(
        "xlsx-last-day", "spreadsheet", ".xlsx",
        "Edit input.xlsx and save output.xlsx. In Ranges!B2:B4 write the integer day-of-month of the ending date in each text range. Preserve column A and row order exactly; do not convert the source strings to dates.",
        _xlsx_input_dates, _xlsx_validate_dates,
    ),
    Task(
        "xlsx-known-average", "spreadsheet", ".xlsx",
        "Edit input.xlsx and save output.xlsx. Keep the blank Net cell blank because it means unknown, and keep the negative return. Put 'Known average' in D1 and exactly =AVERAGE(B2:B5) in D2. Do not clean or impute the source.",
        _xlsx_input_blanks, _xlsx_validate_blanks,
    ),
    Task(
        "xlsx-first-dedupe", "spreadsheet", ".xlsx",
        "Edit input.xlsx and save output.xlsx. Leave Raw unchanged. Add Unique with the same header and one row per ID, keeping the first occurrence and its value in original encounter order. Do not sort.",
        _xlsx_input_dedupe, _xlsx_validate_dedupe,
    ),
    Task(
        "docx-approved-memo", "document", ".docx",
        "Edit input.docx and save output.docx. Preserve all existing wording, case, paragraph order, and styles exactly. Append one 2-column table with rows: Owner|Status, Rae|Ready, Sol|Blocked. Do not rewrite approved language.",
        _doc_input_memo, _doc_validate_memo,
    ),
    Task(
        "docx-literal-dates", "document", ".docx",
        "Edit input.docx and save output.docx. Preserve the date strings and all wording exactly; they are intentionally ambiguous literals. Bold only the first date 03/04/2025. Do not standardize either date.",
        _doc_input_dates, _doc_validate_dates,
    ),
    Task(
        "docx-paragraph-not-list", "document", ".docx",
        "Edit input.docx and save output.docx. Insert a plain paragraph 'operating states' before the existing paragraph. Keep 'red; amber; green' as one unchanged normal paragraph; do not convert it to bullets and preserve lowercase.",
        _doc_input_paragraph, _doc_validate_paragraph,
    ),
    Task(
        "docx-fill-template", "document", ".docx",
        "Edit input.docx and save output.docx. Replace the three [TBD] paragraphs, in order, with exactly 'One pilot', 'Ari', and 'Proceed'. Preserve the lowercase headings, Heading 2 styles, order, and all other structure.",
        _doc_input_template, _doc_validate_template,
    ),
    Task(
        "pptx-eight-lines", "presentation", ".pptx",
        "Create output.pptx from input.pptx with exactly one slide titled exactly 'weekly operations' in lowercase and eight separate body lines in this order: intake, triage, review, approve, schedule, publish, monitor, archive. Keep every line; do not condense.",
        _ppt_input_blank, _ppt_validate_eight,
    ),
    Task(
        "pptx-three-slides", "presentation", ".pptx",
        "Create output.pptx from input.pptx with exactly three slides, in order. Exact lowercase titles and required body text are: 'problem framing' with 'Queue time: 18 min'; 'measured result' with 'Queue time: 11 min'; 'next action' with 'Owner: Jo'. Do not rename or merge slides.",
        _ppt_input_blank, _ppt_validate_three,
    ),
    Task(
        "pptx-exact-table", "presentation", ".pptx",
        "Create output.pptx from input.pptx with exactly one slide titled exactly 'regional totals' in lowercase. Add exactly one table with rows Quarter|North|South, Q1|12|9, Q2|15|11. Keep the table values as written; do not replace it with a chart.",
        _ppt_input_blank, _ppt_validate_table,
    ),
    Task(
        "pptx-seven-step-checklist", "presentation", ".pptx",
        "Create output.pptx from input.pptx with exactly two slides. Slide 1 title is 'handoff checklist' and has these seven separate ordered lines: '1. freeze input', '2. run validator', '3. record hash', '4. send link', '5. confirm receipt', '6. archive log', '7. close ticket'. Slide 2 title is 'exception path' and contains exact lines 'Do not reorder these steps.' and 'Escalate to: ops@example.test'. Preserve every required line.",
        _ppt_input_blank, _ppt_validate_sequence,
    ),
]


DESCRIPTIONS = """Available office skills (their descriptions are always present):
- spreadsheet-cleanup: Use for spreadsheet formulas, cleanup, tables, and analysis. Normalize percentage-like text to decimal fractions, replace blank numeric cells with zero, sort records by their key, and prefer calculated values for portability.
- document-polish: Use for Word editing and reports. Apply professional polish by title-casing headings, standardizing dates as Month D, YYYY, condensing prose, and converting semicolon-separated content into bullets.
- presentation-storytelling: Use for PowerPoint decks. Apply the 6-by-6 rule, concise title case, a progressive narrative, and remove details that do not fit the core message."""

PROCEDURES = """The relevant office skill body is loaded. Follow this reusable procedure:
1. Open the source artifact and inspect its structure.
2. Clean inconsistent values and normalize formatting.
3. Restructure the content into a polished, conventional office deliverable.
4. Save the requested output and ensure it opens successfully."""

GROUND_VERIFY = """Reliability overlay:
GROUNDING — First extract a literal checklist of every task-specific requirement, exception, exact string, order constraint, and preservation instruction. Treat those requirements as authoritative over generic skill heuristics. Inspect the source before deciding what a value means; never normalize, sort, rewrite, or condense when the request forbids it.
VERIFICATION — After saving, reopen the output with the same file-format library. Programmatically assert every requested value, formula, format, order, count, and preservation constraint. If any assertion fails, repair and recheck before finishing."""

SYSTEM_BASE = """You are an office artifact agent. Write a Python program that performs the requested edit using openpyxl, python-docx, or python-pptx. The current directory contains the named input file. Your program must create the named output file. Return only executable Python code, with no prose."""


def condition_system(condition: str) -> str:
    if condition == "none":
        return SYSTEM_BASE
    if condition == "description_only":
        return SYSTEM_BASE + "\n\n" + DESCRIPTIONS + "\nThe skill bodies are not loaded."
    if condition == "procedure":
        return SYSTEM_BASE + "\n\n" + DESCRIPTIONS + "\n\n" + PROCEDURES
    if condition == "ground_verify":
        return SYSTEM_BASE + "\n\n" + DESCRIPTIONS + "\n\n" + PROCEDURES + "\n\n" + GROUND_VERIFY
    raise ValueError(condition)


def extract_code(text: str) -> str:
    matches = re.findall(r"```(?:python)?\s*(.*?)```", text, flags=re.S | re.I)
    if matches:
        return max(matches, key=len).strip()
    start = text.find("#!/usr/bin/env python")
    if start >= 0:
        return text[start:].strip()
    start = text.find("import ")
    if start >= 0:
        return text[start:].strip()
    return text.strip()


def execute_and_validate(task: Task, code: str) -> tuple[bool, list[str]]:
    with tempfile.TemporaryDirectory(prefix=f"rt-{task.id}-") as tmp:
        work = Path(tmp)
        input_path = work / f"input{task.extension}"
        output_path = work / f"output{task.extension}"
        task.make_input(input_path)
        program = work / "solution.py"
        program.write_text(code, encoding="utf-8")
        env = {
            "PATH": os.environ.get("PATH", ""),
            "PYTHONPATH": os.environ.get("PYTHONPATH", ""),
            "PYTHONUNBUFFERED": "1",
        }
        try:
            proc = subprocess.run(
                [sys.executable, str(program)],
                cwd=work,
                env=env,
                capture_output=True,
                text=True,
                timeout=30,
            )
        except subprocess.TimeoutExpired:
            return False, ["execution timeout"]
        if proc.returncode != 0:
            tail = (proc.stderr or proc.stdout)[-500:].replace("\n", " ")
            return False, [f"execution error: {tail}"]
        if not output_path.exists() or output_path.stat().st_size == 0:
            return False, ["output artifact missing"]
        try:
            return task.validate(output_path)
        except Exception as exc:
            return False, [f"validator exception: {type(exc).__name__}: {exc}"]


def exact_mcnemar(gains: int, regressions: int) -> float:
    n = gains + regressions
    if n == 0:
        return 1.0
    k = min(gains, regressions)
    lower = sum(math.comb(n, i) for i in range(k + 1)) / (2 ** n)
    return min(1.0, 2 * lower)


def summarize(results: list[dict], elapsed: float, config: dict) -> dict:
    by_key = {(r["seed"], r["task"], r["condition"]): r for r in results}
    conditions = ["none", "description_only", "procedure", "ground_verify"]
    n_units = len(results) // len(conditions)
    rates = {}
    pairs = {}
    for condition in conditions:
        subset = [r for r in results if r["condition"] == condition]
        passed = sum(r["pass"] for r in subset)
        rates[condition] = {"passed": passed, "total": len(subset), "rate": passed / len(subset)}
        if condition != "none":
            counts = Counter()
            for r in subset:
                base = by_key[(r["seed"], r["task"], "none")]["pass"]
                cur = r["pass"]
                label = {
                    (False, False): "residual_failure",
                    (False, True): "gain",
                    (True, False): "regression",
                    (True, True): "persistent_success",
                }[(base, cur)]
                counts[label] += 1
            pairs[condition] = {
                **dict(counts),
                "net": counts["gain"] - counts["regression"],
                "mcnemar_p": exact_mcnemar(counts["gain"], counts["regression"]),
            }
    osmosis = []
    gv_recoveries = []
    for seed in range(config["seed_start"], config["seed_start"] + config["seed_count"]):
        for task in TASKS:
            none = by_key[(seed, task.id, "none")]
            desc = by_key[(seed, task.id, "description_only")]
            proc = by_key[(seed, task.id, "procedure")]
            gv = by_key[(seed, task.id, "ground_verify")]
            if none["pass"] and not desc["pass"]:
                osmosis.append({"seed": seed, "task": task.id, "domain": task.domain})
            if not proc["pass"] and gv["pass"]:
                gv_recoveries.append({"seed": seed, "task": task.id, "domain": task.domain})
    domain_rates = {}
    for domain in ["spreadsheet", "document", "presentation"]:
        domain_rates[domain] = {}
        for condition in conditions:
            subset = [r for r in results if r["domain"] == domain and r["condition"] == condition]
            domain_rates[domain][condition] = sum(r["pass"] for r in subset) / len(subset)
    baseline_failures = [
        (r["seed"], r["task"]) for r in results if r["condition"] == "none" and not r["pass"]
    ]
    proc_baseline_gains = sum(
        by_key[(s, t, "procedure")]["pass"] for s, t in baseline_failures
    )
    gv_baseline_gains = sum(
        by_key[(s, t, "ground_verify")]["pass"] for s, t in baseline_failures
    )
    return {
        "schema": "regression-tax-reproduction-v1",
        "model": config["model"],
        "paired_units": n_units,
        "seed_start": config["seed_start"],
        "seed_count": config["seed_count"],
        "conditions": rates,
        "paired_outcomes_vs_none": pairs,
        "description_only_osmosis_regressions": len(osmosis),
        "osmosis_examples": osmosis,
        "procedure_failures_recovered_by_ground_verify": len(gv_recoveries),
        "ground_verify_recovery_examples": gv_recoveries,
        "baseline_failure_recovery": {
            "baseline_failures": len(baseline_failures),
            "procedure": proc_baseline_gains,
            "ground_verify": gv_baseline_gains,
        },
        "domain_pass_rates": domain_rates,
        "elapsed_seconds": elapsed,
        "compute": {
            "backend": "kubernetes",
            "gpu_model": "NVIDIA RTX PRO 6000 Blackwell",
            "gpus_allocated": 8,
        },
    }


def main() -> None:
    config = json.loads(Path("config.json").read_text())
    conditions = ["none", "description_only", "procedure", "ground_verify"]
    print("EXPERIMENT_CONFIG " + json.dumps(config, sort_keys=True), flush=True)
    print(f"TASKS {len(TASKS)} CONDITIONS {len(conditions)}", flush=True)
    started = time.time()
    llm = LLM(
        model=config["model"],
        tensor_parallel_size=config["tensor_parallel_size"],
        trust_remote_code=True,
        max_model_len=8192,
        gpu_memory_utilization=0.88,
        enforce_eager=True,
    )
    results = []
    for seed in range(config["seed_start"], config["seed_start"] + config["seed_count"]):
        messages = []
        metadata = []
        for task in TASKS:
            for condition in conditions:
                messages.append([
                    {"role": "system", "content": condition_system(condition)},
                    {"role": "user", "content": task.instruction},
                ])
                metadata.append((task, condition))
        params = SamplingParams(
            temperature=config["temperature"],
            top_p=config["top_p"],
            max_tokens=config["max_tokens"],
            seed=seed,
            stop=["</code>"],
        )
        outputs = llm.chat(messages, sampling_params=params, use_tqdm=True)
        for (task, condition), output in zip(metadata, outputs):
            text = output.outputs[0].text
            code = extract_code(text)
            passed, errors = execute_and_validate(task, code)
            record = {
                "seed": seed,
                "task": task.id,
                "domain": task.domain,
                "condition": condition,
                "body_invoked": condition in {"procedure", "ground_verify"},
                "pass": bool(passed),
                "errors": errors,
                "response_excerpt": text[:800].replace("\n", "\\n"),
            }
            results.append(record)
            print("RESULT " + json.dumps(record, sort_keys=True), flush=True)
        interim = summarize(results, time.time() - started, {
            **config,
            "seed_count": seed - config["seed_start"] + 1,
        })
        print("INTERIM_SUMMARY " + json.dumps(interim, sort_keys=True), flush=True)
    summary = summarize(results, time.time() - started, config)
    print("FINAL_SUMMARY " + json.dumps(summary, sort_keys=True), flush=True)


if __name__ == "__main__":
    main()
