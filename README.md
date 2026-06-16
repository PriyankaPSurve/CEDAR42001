# CEDAR-42001

**Control–Evidence Decision and Action Reasoning for ISO/IEC 42001**

CEDAR-42001 is a reference implementation of the method described in the paper
*"CEDAR-42001: From ISO/IEC 42001 Conformity to Architecture-Aware, Audit-Visible
Assurance Posture for AI Cyber-Physical Systems"* (Surve, Shabtai, and Elovici,
Ben-Gurion University of the Negev).

It is a two-stage assessment engine that converts coded ISO/IEC 42001 audit
evidence into an **architecture-aware assurance posture** that remains traceable
to the original audit record:

- **Stage A — Conformity.** A priority-ordered hierarchy of rules maps each coded
  audit row to one of *Conformity, OFI, Minor NC, Major NC,* or *Not assessed*.
  This preserves the standard ISO/IEC 42001 conformity determination.
- **Stage B — Audit-visible assurance diagnosis.** Each row is enriched with four
  diagnostic fields:
  1. **Architectural attribution** to the governance stratum (G) or one of seven
     AI-CPS layers (L1–L7), or a *Cross-layer* reporting category.
  2. **A five-dimension maturity profile** (Traceability, Operationalization,
     Monitoring, Improvement, Cross-layer Integration), mapped through IRDMO gates
     to a level (*Initial, Repeatable, Defined, Managed, Optimized*) with its
     **binding constraint**.
  3. **A risk-proportionate target maturity** derived from CPS impact and
     safety/security criticality, with the resulting **target gap**.
  4. **A rulebook-derived action recommendation** (corrective, improvement,
     assurance-strengthening, evidence-acquisition, or sustainment).

Enriched rows are aggregated into **strategic, operational, and tactical** decision
products, every one of which decomposes back to an individual obligation, evidence
note, coded judgment, and triggered rule.

> **Scope.** CEDAR-42001 is a governance-to-assurance handoff. It identifies *where*
> audit evidence warrants deeper technical assurance, organizational improvement, or
> remediation. It does **not** estimate exploitability, evaluate runtime behavior, or
> replace technical CPS-security or safety testing.

---

## Repository layout

```
.
├── app.py                          # Streamlit assessment-runner UI (entry point)
├── build_demo_cedar.py             # Authors the Meridian/AeonMove synthetic case
├── assurance_sensitivity_rules.yaml# Threshold/aggregation manifest for the R8 study
│
├── cedar_42001/                    # The assessment engine (pure Python, no Streamlit)
│   ├── data_model.py               #   Core-table loading & normalization
│   ├── conformity.py               #   Stage A: rule-based conformity engine
│   ├── maturity.py                 #   Stage B: maturity engine + action defaults
│   ├── rulebook.py                 #   Executable Controls Library rulebook
│   ├── assessment_engine.py        #   run_assessment(): one fully-derived row
│   ├── export.py                   #   Dashboard summaries + XLSX export
│   ├── reporting.py                #   Executive / Auditor DOCX + CAPA register
│   ├── reporting_insights.py       #   Deterministic insight & data-quality detectors
│   ├── defaults.py                 #   Shared constants (layers, IRDMO, scoring)
│   ├── core_table.xlsx             #   159-question audit instrument
│   └── Controls_Library.xlsx       #   Rulebook (finding / maturity / target / action)
│
├── scripts/                        # Reproducibility tooling for the paper
│   ├── recode_meridian.py          #   Data-only recode of the Meridian case
│   ├── verify_recode.py            #   Acceptance gate (engine-hash + bin checks)
│   ├── cedar_assurance_sensitivity.py  # R8 threshold/aggregation sensitivity study
│   └── build_meridian_figures.py   #   Publication figures (Fig 1–3, vector PDF)
│
├── sample_data/                    # Minimal long/wide core-table CSV examples
├── MR_AeonMove_demo.cedar          # Saved Meridian session bundle (loads in the app)
├── MR_AeonMove_demo_*.xlsx/.docx   # Generated reports for the demo case
└── Demo document.pdf               # Walkthrough of the tool
```

The **assessment instrument** (audit questions, rubrics, vocabulary) and the
**assessment engine** (conformity / maturity / target / action rules) are kept
separate so the instrument and its rulebook can be reviewed or revised independently
of the execution pipeline.

---

## Requirements

- Python 3.11+ (developed against 3.13)
- Dependencies:

```bash
pip install streamlit pandas openpyxl python-docx matplotlib numpy plotly pyyaml
```

| Package         | Used for                                             |
| --------------- | ---------------------------------------------------- |
| `streamlit`     | The interactive assessment-runner UI (`app.py`)      |
| `pandas`        | Core-table and rulebook data handling (engine-wide)  |
| `openpyxl`      | Reading/writing the `.xlsx` instrument and reports   |
| `python-docx`   | Executive and Auditor DOCX report generation         |
| `matplotlib` / `numpy` | Publication figures (`scripts/`)              |
| `plotly`        | Optional dashboard charts in the UI (degrades gracefully) |
| `pyyaml`        | Sensitivity-study rule manifest                      |

---

## Quick start

### Run the assessment runner (UI)

```bash
streamlit run app.py
```

The app provides tabs for **Assessment** (a four-step wizard: Context → Stage A →
Stage B → Corrective Action → Save), **Dashboard**, **Reports** (Executive Summary,
Auditor Record, CAPA Register), **Core Table**, **Controls Library**, **Rules
Reference**, and **Export**. Sessions are saved as a `.cedar` bundle (a zip of
`manifest.json`, `assessment_rows.json`, and the source spreadsheets) and reload in
read-only review mode.

### Use the engine programmatically

The engine is independent of Streamlit:

```python
from cedar_42001.assessment_engine import run_assessment
from cedar_42001.rulebook import load_controls_library

rulebook = load_controls_library("cedar_42001/Controls_Library.xlsx")

row = run_assessment(
    question={"Question ID": "Q113", "Subclause": "8.1"},
    finding_inputs={
        "Applicable?": "Yes", "Control Established?": "Yes",
        "Required Evidence Exists?": "No", "Implemented?": "Partial",
        "Scope Adequate?": "No", "Systemic Issue?": "Yes",
        "Safety/Security Critical?": "Yes", "CPS Impact": "High",
    },
    scores={
        "Traceability Score": 2, "Operationalization Score": 1,
        "Monitoring Score": 1, "Improvement Score": 0,
        "Cross-layer Integration Score": 1,
    },
    rulebook=rulebook,
)
# -> dict with Finding, Suggested IRDMO, binding constraint, target, gap, action
```

Given identical coded inputs, the engine is **deterministic** — the same rules fire
and produce the same findings, levels, constraints, gaps, and recommendations. (This
is computational reproducibility for fixed inputs; it does not imply agreement among
independent assessors.)

---

## Reproducing the paper artifacts

The `scripts/` directory regenerates the synthetic **Meridian Robotics / AeonMove**
case study and the figures used in the paper. The engine modules are never modified
by these scripts; `verify_recode.py` enforces this with a SHA-256 hash comparison
against `scripts/_engine_hashes_baseline.json`.

```bash
# 1. (Re)author the synthetic case from the instrument coding
python build_demo_cedar.py
#    -> MR_AeonMove_demo.cedar, MR_AeonMove_demo_report.xlsx

# 2. Data-only recode (CPS-layer attribution + maturity-score variance)
python scripts/recode_meridian.py

# 3. Acceptance gate — finding counts, assurance bins, engine integrity
python scripts/verify_recode.py

# 4. Threshold/aggregation sensitivity study (Table 3)
python scripts/cedar_assurance_sensitivity.py
#    -> meridian_sensitivity_rows.csv, meridian_sensitivity_summary.csv

# 5. Publication figures (Fig 1–3, deterministic vector PDFs)
python scripts/build_meridian_figures.py
#    -> figures/*.pdf
```

The sensitivity study (`assurance_sensitivity_rules.yaml`) recomputes the
High-assurance proportion under five specifications — baseline, lower/higher
thresholds, a floor-constrained rule, and a five-dimension mean — showing the
conformity–assurance gap persists across operationalizations rather than depending
on a single modeling choice.

---

## Key concepts

**The conformity–assurance gap.** A conforming control is not necessarily a mature
one. In the synthetic Meridian fixture, 89.9% of rows were conforming, yet only
34.3% of conforming rows reached the baseline High-assurance category (Monitoring,
Improvement, and Cross-layer Integration mean ≥ 2.5) — a CEDAR-42001 analytical
rule, **not** an ISO/IEC 42001 requirement.

**Architectural attribution.** The layer where harm becomes observable may differ
from the layer where the governed weakness resides. Attribution locates the
weakness; portfolio statistics use a single primary category to avoid double
counting.

**Bounded claim.** The synthetic case demonstrates end-to-end pipeline and
representational coverage. It does not establish real-world prevalence, inter-assessor
reliability, or the effectiveness of the recommendations.

---

## Citation

If you use CEDAR-42001, please cite:

> P. P. Surve, A. Shabtai, and Y. Elovici. *CEDAR-42001: From ISO/IEC 42001
> Conformity to Architecture-Aware, Audit-Visible Assurance Posture for AI
> Cyber-Physical Systems.* Ben-Gurion University of the Negev.

---

## License

See the accompanying artifact distribution for the applicable license and version.
