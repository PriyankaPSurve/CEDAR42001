"""
recode_meridian.py  —  DATA-ONLY recode of the Meridian / AeonMove synthetic CEDAR-42001 case.

Loads MR_AeonMove_demo.cedar, applies two data edits, and saves the bundle back:

  TASK 1 (CPS-layer re-attribution): bind a curated set of Question IDs to AI-CPS
          strata L1..L7 (everything else stays "G - Governance / AIMS layer"), so
          governance no longer absorbs ~95% of findings.
  TASK 2 (maturity-score variance): replace the uniform conformity coding
          (T3/Op3/Mon2/Imp3/Cross2 on every conformant row) with seeded, correlated,
          varied integer scores in [0,4] for ALL 159 rows, so the engine re-derives a
          real IRDMO spread and a genuine Low/Medium/High operational-assurance
          distribution.

Why recode the .cedar rather than edit build_demo_cedar.py
----------------------------------------------------------
build_demo_cedar.py still authors the case, but its KEY has drifted from the saved
session: its current Q3 entry maps Q3 to "Not assessed", whereas the saved
MR_AeonMove_demo.cedar carries Q3 as Conformity. Re-running that script would change
the finding counts to 142 Conformity / 1 Not-assessed, which violates the hard
constraint that finding counts stay fixed at 143 / 8 / 7 / 1 / 0 — and the only way to
"fix" Q3 in the script is to modify a finding-driver input, which is forbidden. The
saved .cedar is therefore the authoritative case. This recoder edits that artifact in
place: it preserves every finding-driver input verbatim, re-supplies the one finding
driver the schema does not persist ("Improvement Desirable?", needed by the single OFI
row Q68), overlays the new CPS Layer + new scores, and re-runs the UNMODIFIED engine
(cedar_42001.assessment_engine.run_assessment) so every IRDMO / target / corrective
action is engine-derived. It then asserts the re-derived Finding equals the saved
Finding for all 159 rows, guaranteeing 143 / 8 / 7 / 1 / 0 is preserved.

No engine module is modified. "Assessor-selected IRDMO" is never set by the assessor —
run_assessment is called without assessor_irdmo, so it equals the engine's suggestion.
"""
from __future__ import annotations

import csv
import io
import json
import math
import pathlib
import re
import sys
import zipfile
from datetime import datetime, timezone

import numpy as np
import pandas as pd

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from cedar_42001.assessment_engine import run_assessment
from cedar_42001.data_model import normalize_core_table
from cedar_42001.defaults import ASSESSMENT_COLUMNS, CPS_LAYERS
from cedar_42001.maturity import SCORE_KEYS
from cedar_42001.rulebook import load_controls_library
from cedar_42001 import export as cedar_export

CEDAR = ROOT / "MR_AeonMove_demo.cedar"
REPORT_XLSX = ROOT / "MR_AeonMove_demo_report.xlsx"
CORE = ROOT / "cedar_42001" / "core_table.xlsx"
CTRL = ROOT / "cedar_42001" / "Controls_Library.xlsx"
SCRIPTS = ROOT / "scripts"
BASELINE_JSON = SCRIPTS / "recode_meridian_baseline.json"
MANIFEST_CSV = SCRIPTS / "recode_meridian_manifest.csv"
EXEC_DOCX = ROOT / "MR_AeonMove_demo_executive_report.docx"
AUDITOR_DOCX = ROOT / "MR_AeonMove_demo_auditor_report.docx"
CAPA_XLSX = ROOT / "MR_AeonMove_demo_capa_register.xlsx"

SEED = 42001

# ---- TASK 1: CPS-layer bindings (exact strings from defaults.CPS_LAYERS) ----
G = "G - Governance / AIMS layer"
L1 = "L1 - Physical process and actuation"
L2 = "L2 - Sensing and perception"
L3 = "L3 - Data processing and state estimation"
L4 = "L4 - Middleware and communication"
L5 = "L5 - AI decision-making and control"
L6 = "L6 - Application and mission logic"
L7 = "L7 - Human oversight and interaction"

LAYER_BIND: dict[str, str] = {}
for _layer, _qids in {
    L1: ["Q107", "Q110", "Q111", "Q113"],
    L2: ["Q114", "Q116", "Q124", "Q126"],
    L3: ["Q102", "Q118", "Q119", "Q123"],
    L4: ["Q10", "Q99", "Q112"],
    L5: ["Q108", "Q109", "Q120", "Q122", "Q128", "Q129", "Q132", "Q150"],
    L6: ["Q74", "Q104", "Q105", "Q106"],
    L7: ["Q79", "Q80", "Q83", "Q84", "Q85"],
}.items():
    for _q in _qids:
        LAYER_BIND[_q] = _layer

# every bound layer string must be a recognized CPS layer
assert set(LAYER_BIND.values()) <= set(CPS_LAYERS), "unknown CPS layer string in LAYER_BIND"

# ---- TASK 2: seeded maturity-score generator ----
# Weak-AI-governance profile: Monitoring and Cross-layer are the systematic binding
# constraints, so they carry the lowest base means. A single latent control-health h
# per row is added to every dimension, correlating the five scores within a row (some
# controls are uniformly strong, some uniformly weak) rather than independent noise.
BASE_MEANS = {
    "Traceability Score": 2.9,
    "Operationalization Score": 2.8,
    "Monitoring Score": 1.8,
    "Improvement Score": 2.6,
    "Cross-layer Integration Score": 1.6,
}
# per-dimension base-draw spread (the only free knob; h is fixed at N(0,1) per the task)
BASE_SIGMA = 1.0


def generate_scores(question_ids: list[str]) -> dict[str, dict[str, int]]:
    """Deterministic per-row scores. Draws in question_ids order; this is the ONLY
    random step and is seeded, so the recode is reproducible on the saved case."""
    rng = np.random.default_rng(SEED)
    scores: dict[str, dict[str, int]] = {}
    for qid in question_ids:
        h = rng.normal(0.0, 1.0)  # latent control-health, shared across dimensions
        row_scores: dict[str, int] = {}
        for key in SCORE_KEYS:
            base = rng.normal(BASE_MEANS[key], BASE_SIGMA)
            row_scores[key] = int(np.clip(round(base + h), 0, 4))
        scores[qid] = row_scores
    return scores


# ---- bundle / instrument helpers ----
def load_instrument(core_path: pathlib.Path) -> pd.DataFrame:
    """Flatten the human-formatted 'Clauses' sheet into the loader's long format
    (identical logic to build_demo_cedar.py)."""
    raw = pd.read_excel(core_path, sheet_name="Clauses", header=None)
    sub_re = re.compile(r"^\d+(\.\d+)+$")
    recs = []
    for i in range(len(raw)):
        c = str(raw.iloc[i, 1]).strip()
        sub = str(raw.iloc[i, 2]).strip()
        qid = str(raw.iloc[i, 3]).strip()
        aq = str(raw.iloc[i, 4]).strip()
        ird = str(raw.iloc[i, 5]).strip()
        desc = str(raw.iloc[i, 6]).strip()
        if sub_re.match(sub) and qid and qid != "nan":
            recs.append({"Question ID": qid, "Clause": c, "Subclause": sub,
                         "Audit Question": aq, "IRDMO": ird, "IRDMO Description": desc})
    return pd.DataFrame(recs)


def _san(v):
    if v is None:
        return None
    if isinstance(v, float):
        return None if math.isnan(v) else v
    if isinstance(v, (int, str, bool)):
        return v
    return str(v)


def read_bundle(path: pathlib.Path):
    with zipfile.ZipFile(path) as zf:
        manifest = json.loads(zf.read("manifest.json"))
        rows = json.loads(zf.read("assessment_rows.json"))
        core_bytes = zf.read("core_table.xlsx")
        ctrl_bytes = zf.read("controls_library.xlsx")
    return manifest, rows, core_bytes, ctrl_bytes


# finding-driver input columns that the engine reads (untouchable values).
FINDING_DRIVER_COLS = [
    "Applicable?", "Control Established?", "Requirement Exists?",
    "Required Evidence Exists?", "Implemented?", "Scope Adequate?",
    "Systemic Issue?", "Repeated Issue?", "CPS Impact", "Safety/Security Critical?",
]


def main() -> None:
    print(f"Recoding {CEDAR.name}  (seed={SEED}, base_sigma={BASE_SIGMA})\n")
    manifest, old_rows, core_bytes, ctrl_bytes = read_bundle(CEDAR)
    old_by_id = {r["Question ID"]: r for r in old_rows}

    # frozen pre-recode baseline (old layer + old scores) for the audit manifest.
    if not BASELINE_JSON.exists():
        baseline = {
            r["Question ID"]: {
                "CPS Layer": r.get("CPS Layer"),
                "scores": [r.get(k) for k in SCORE_KEYS],
            }
            for r in old_rows
        }
        BASELINE_JSON.write_text(json.dumps(baseline, indent=2))
        print(f"baseline snapshot written -> {BASELINE_JSON.name}")
    baseline = json.loads(BASELINE_JSON.read_text())

    # instrument + rulebook (the engine inputs build_demo_cedar.py uses)
    qlib, mrub, _warn = normalize_core_table(load_instrument(CORE))
    rulebook = load_controls_library(CTRL)

    order = list(qlib["Question ID"])
    gen_scores = generate_scores(order)

    # ---- recode every row through the UNMODIFIED engine ----
    new_rows: list[dict] = []
    finding_mismatches: list[tuple] = []
    for _, q in qlib.iterrows():
        qid = q["Question ID"]
        src = old_by_id.get(qid, {})
        qd = {k: q.get(k, "") for k in ["Question ID", "Clause", "Subclause", "Audit Question", "CPS Layer"]}

        # preserve every finding-driver input verbatim from the saved row
        inputs = {col: src.get(col, "") for col in FINDING_DRIVER_COLS}
        inputs["Observation"] = src.get("Observation", "")
        inputs["Owner"] = src.get("Owner", "")
        inputs["Status"] = src.get("Status", "Open")
        # re-supply the one finding driver the schema does not persist: the single OFI
        # row (Q68) needs Improvement Desirable? = Yes to re-classify as OFI rather than
        # Conformity. For every other row it is irrelevant (NC/Conformity gates fire first).
        inputs["Improvement Desirable?"] = "Yes" if src.get("Finding") == "OFI" else "No"

        # TASK 1: new CPS layer (bound rows -> stratum; all others keep their layer = G)
        inputs["CPS Layer"] = LAYER_BIND.get(qid, src.get("CPS Layer", G))

        # TASK 2: new seeded scores
        scd = gen_scores[qid]

        out = run_assessment(qd, inputs, scd, rulebook, maturity_rubric=None)
        # do NOT populate Assessor-selected IRDMO from an assessor choice — leave it
        # engine-derived (run_assessment already sets it = Suggested IRDMO).

        if out.get("Finding") != src.get("Finding"):
            finding_mismatches.append((qid, src.get("Finding"), out.get("Finding")))
        new_rows.append(out)

    # HARD GATE: findings must be byte-identical to the saved case.
    if finding_mismatches:
        print("FINDING MISMATCHES (recode changed a finding!):")
        for m in finding_mismatches:
            print("   qid=%s saved=%s recoded=%s" % m)
        raise SystemExit("Aborting: recode altered a finding; finding-driver inputs were not preserved.")

    df = pd.DataFrame(new_rows, columns=ASSESSMENT_COLUMNS)
    fc = df["Finding"].value_counts().to_dict()
    print("findings (preserved):", fc)
    print("layers:", df["CPS Layer"].map(lambda x: str(x).split(" - ")[0]).value_counts().to_dict())
    print("suggested IRDMO:", df["Suggested IRDMO"].value_counts().to_dict())

    # ---- write recoded .cedar (preserve embedded spreadsheets verbatim) ----
    manifest = dict(manifest)
    manifest["saved_at_utc"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
    manifest["row_count"] = len(new_rows)
    manifest["notes"] = (
        "Meridian Robotics AeonMove synthetic demonstration "
        f"(data-only recode: CPS-layer re-attribution + seeded maturity variance, seed={SEED})"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("manifest.json", json.dumps(manifest, indent=2))
        zf.writestr("assessment_rows.json",
                    json.dumps([{c: _san(r.get(c)) for c in ASSESSMENT_COLUMNS} for r in new_rows],
                               indent=2, default=str))
        zf.writestr("core_table.xlsx", core_bytes)
        zf.writestr("controls_library.xlsx", ctrl_bytes)
    CEDAR.write_bytes(buf.getvalue())
    print(f"\n.cedar written: {CEDAR.name}  | bytes: {CEDAR.stat().st_size}")

    # ---- regenerate report.xlsx via the existing export path ----
    summary = cedar_export.create_dashboard_summary(df, qlib, mrub)
    xlsx = cedar_export.export_to_excel(df, summary, qlib, mrub, parsing_warnings=[], controls_rulebook=rulebook)
    REPORT_XLSX.write_bytes(xlsx)
    print(f"report written: {REPORT_XLSX.name}")

    # ---- regenerate the app.py report artifacts (same builders app.py uses) ----
    from cedar_42001.reporting import (
        build_auditor_report_docx,
        build_capa_register_xlsx,
        build_executive_report_docx,
    )
    EXEC_DOCX.write_bytes(build_executive_report_docx(new_rows, manifest, qlib, "recode-meridian"))
    AUDITOR_DOCX.write_bytes(build_auditor_report_docx(new_rows, manifest, qlib, "recode-meridian"))
    CAPA_XLSX.write_bytes(build_capa_register_xlsx(new_rows, manifest=manifest))
    print(f"reports written: {EXEC_DOCX.name}, {AUDITOR_DOCX.name}, {CAPA_XLSX.name}")
    print("note: the four dashboard figures are rendered in-app (plotly) by app.py; the "
          "repo has no standalone figure-file export path, so none is invented here.")

    # ---- emit the audit manifest: one row per changed Question ID ----
    new_by_id = {r["Question ID"]: r for r in new_rows}
    n_changed = 0
    with open(MANIFEST_CSV, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow([
            "Question ID", "old CPS Layer", "new CPS Layer",
            "old (T,Op,Mon,Imp,Cross)", "new (T,Op,Mon,Imp,Cross)", "generator seed",
        ])
        for qid in order:
            old_layer = baseline.get(qid, {}).get("CPS Layer")
            old_scores = [baseline.get(qid, {}).get("scores", [None] * 5)[i] for i in range(5)]
            new_layer = new_by_id[qid]["CPS Layer"]
            new_scores = [new_by_id[qid][k] for k in SCORE_KEYS]
            if old_layer == new_layer and old_scores == new_scores:
                continue
            n_changed += 1
            w.writerow([
                qid, old_layer, new_layer,
                "(" + ",".join(str(x) for x in old_scores) + ")",
                "(" + ",".join(str(x) for x in new_scores) + ")",
                SEED,
            ])
    print(f"\naudit manifest written: {MANIFEST_CSV.name}  ({n_changed} changed Question IDs)")


if __name__ == "__main__":
    main()
