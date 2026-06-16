from __future__ import annotations

# Reorganized sections (logic and data flow unchanged):
# 1. Assessment tab: single-column scroll → 3-col wizard (left rail navigator,
#    center step tabs, right rail live results).
# 2. Sidebar: flat list → two collapsible expanders (Data sources / Export & reset).
# 3. Dashboard tab: stacked dataframes → st.tabs (By Clause / By CPS Layer / Avg Maturity).
# 4. Controls Library tab: 6 stacked sheets → st.tabs; test expander uses proper 3-col grid.
# 5. Core Table tab: 4 stacked sections → st.tabs; top-level Question Library and
#    Maturity Rubric tabs removed (content accessible inside Core Table nested tabs).
#
# Milestone 2: CAPA recommendation enhancements — gap-emphasis preamble, maturity uplift
# ladder, why-this-recommendation explainer. No engine, schema, or rulebook changes.
#
# Milestone 4a: Session persistence (.cedar bundle save/load with review mode)
# plus Executive Report tab and DOCX export. The .cedar bundle is a zip
# containing manifest.json, assessment_rows.json, and the source spreadsheets.
# Auditor and engineer (CAPA-by-owner) reports are deferred to milestone 4b.
#
# Milestone 4b: Auditor Report (insight diagnostics, not per-question dump) and
# CAPA Register (filterable view, master XLSX, per-owner DOCX). Pattern
# narratives are deterministic and templated.
#
# Milestone 4b-fix: Auditor Report narrative layer reworked with insight
# extractor and data-quality flagging. Computations unchanged; narratives are
# selective and integrate across sections.
#
# Milestone 5: Audit-vs-assurance diagnostic surfaced as the Auditor Report's
# spine. Stage A conformity vs Stage B operational-assurance maturity
# (Monitoring + Improvement + Cross-layer Integration scores, 0-4 scale)
# cross-tabulated as the framework's primary diagnostic. Demonstrates the
# paper claim that governance compliance ≠ operational assurance.

__version__ = "0.5.0"

import io
import json
import math
import uuid
import zipfile
from datetime import date, datetime, timezone
from pathlib import Path

import pandas as pd
import streamlit as st

try:
    import plotly.express as px
except Exception:  # pragma: no cover - optional UI enhancement
    px = None

from cedar_42001.conformity import classify_finding
from cedar_42001.data_model import (
    get_irdmo_description,
    get_question_rubric,
    load_core_table,
    load_core_table_from_path,
    normalize_core_table,
)
from cedar_42001.defaults import (
    ASSESSMENT_COLUMNS,
    CPS_IMPACTS,
    CPS_LAYER_DEFINITIONS,
    CPS_LAYERS,
    IRDMO_LEVELS,
    MATURITY_DEFINITIONS,
    SCORE_DEFINITIONS,
    STATUSES,
    YES_NO_DISPLAY,
    YES_NO_NOT_ASSESSED,
    YES_PARTIAL_NO,
)
from cedar_42001.export import (
    answer_sheet_to_xlsx,
    build_full_answer_sheet,
    create_dashboard_summary,
    export_to_excel,
    rules_reference_dataframe,
)
from cedar_42001.maturity import SCORE_KEYS, generate_corrective_action, suggest_maturity
from cedar_42001.reporting import (
    GAP_DIMENSION_THEMES,
    HEATMAP_IMPACTS,
    HEATMAP_SAFETY,
    MATURITY_AXIS_LABELS,
    MATURITY_SCORE_KEYS,
    POSITIVELY_PHRASED_GAP_DIMENSIONS,
    SEVERITY_DUE_OFFSETS,
    SEVERITY_WEIGHT,
    SUBCLAUSE_THEMES,
    build_auditor_report_docx,
    build_capa_pack_docx,
    build_capa_register_xlsx,
    build_executive_report_docx,
    compute_coverage_gaps,
    compute_executive_metrics,
    compute_fallback_rates,
    compute_findings_by_clause,
    compute_findings_by_cps_layer,
    compute_gap_dimension_counts,
    compute_override_summary,
    compute_rule_firing_distribution,
    compute_risk_posture,
    compute_suggested_due_date,
    generate_clause_pattern_sentence,
    generate_cps_layer_pattern_sentence,
    generate_focus_areas,
    irdmo_to_numeric,
)
from cedar_42001.reporting_insights import (
    AUDIT_ASSURANCE_LOCKED_PARAGRAPH,
    MATRIX_ASSURANCE_COL_ORDER,
    MATRIX_CELL_KEY,
    MATRIX_FINDING_ROW_ORDER,
    build_audit_assurance_paragraph,
    build_data_quality_notes,
    build_executive_insight_paragraph,
    classify_closure_evidence,
    compute_assurance_posture,
    compute_compliance_assurance_matrix,
    extract_insights,
)
from cedar_42001.rulebook import (
    evaluate_finding_rules,
    evaluate_maturity_rules,
    generate_action_from_rulebook,
    get_requirement_mapping,
    get_requirement_rows,
    get_target_maturity,
    load_controls_library,
)


APP_DIR = Path(__file__).resolve().parent
SAMPLE_WIDE = APP_DIR / "sample_data" / "sample_core_table_wide.csv"
SAMPLE_CONTROLS_CANDIDATES = [
    APP_DIR / "sample_data" / "Controls Library.xlsx",
    APP_DIR / "Controls Library.xlsx",
    APP_DIR.parent / "Controls Library.xlsx",
]

st.set_page_config(
    page_title="CEDAR-42001 Assessment Runner",
    page_icon="C",
    layout="wide",
)

# Single small CSS block: color badges only — no layout overrides.
st.markdown(
    "<style>.cedar-badge{font-size:1.2em;font-weight:700}</style>",
    unsafe_allow_html=True,
)

_FINDING_COLORS = {
    "Conformity": "#1a8a3c",
    "OFI": "#b07800",
    "Minor NC": "#c45400",
    "Major NC": "#c0001a",
    "Not assessed": "#666666",
}


def _finding_badge(finding: str) -> str:
    color = _FINDING_COLORS.get(finding, "#666666")
    return f'<span class="cedar-badge" style="color:{color}">{finding}</span>'


_IRDMO_CHIP_COLORS = {
    "Initial": "#c0001a",
    "Repeatable": "#c45400",
    "Defined": "#b07800",
    "Managed": "#1a6aa0",
    "Optimized": "#1a8a3c",
}


def derive_gap_emphasis(finding_inputs: dict) -> list[str]:
    """Return ordered emphasis tags derived from Stage A gap dimensions.

    Multiple tags can accumulate; the list is empty for fully-conformant rows.
    """
    ctrl = finding_inputs.get("Control Established?", "")
    evid = finding_inputs.get("Required Evidence Exists?", "")
    impl = finding_inputs.get("Implemented?", "")
    scope = finding_inputs.get("Scope Adequate?", "")
    systemic = finding_inputs.get("Systemic Issue?", "")
    repeated = finding_inputs.get("Repeated Issue?", "")

    tags: list[str] = []
    if systemic == "Yes":
        tags.append("Root-cause analysis and process-level fix required (not a point fix)")
    if repeated == "Yes":
        tags.append("Recurrence: investigate why the previous corrective action did not hold")
    if ctrl in ("No", "Partial"):
        tags.append("Establish or formalize the control itself before pursuing evidence or scope work")
    if evid in ("No", "Partial") and impl == "Yes":
        tags.append("Evidence collection and documentation are the primary gap")
    if impl in ("No", "Partial") and ctrl == "Yes":
        tags.append("Operational implementation of the established control is the primary gap")
    if scope in ("No", "Partial") and impl == "Yes":
        tags.append("Rollout to additional scopes / assets / teams is the primary gap")
    return tags


def apply_emphasis_to_action_text(base_text: str, emphasis: list[str]) -> str:
    """Prepend a Priority-focus preamble to base corrective-action text when emphasis is non-empty."""
    if not emphasis:
        return base_text
    preamble = "Priority focus: " + " — ".join(emphasis) + " — "
    return preamble + base_text


def render_maturity_ladder(
    qid: str,
    assessor_irdmo: str,
    min_target: str,
    maturity_rubric: pd.DataFrame,
) -> None:
    """Render per-level rubric cards from assessor_irdmo up to (and including) min_target."""
    if not maturity_below(assessor_irdmo, min_target):
        return
    if assessor_irdmo not in IRDMO_LEVELS or min_target not in IRDMO_LEVELS:
        return

    idx_current = IRDMO_LEVELS.index(assessor_irdmo)
    idx_target = IRDMO_LEVELS.index(min_target)
    ladder_levels = IRDMO_LEVELS[idx_current + 1 : idx_target + 1]
    if not ladder_levels:
        return

    rubric = get_question_rubric(qid, maturity_rubric)
    rubric_map = dict(zip(rubric["IRDMO"], rubric["IRDMO Description"]))

    with st.container(border=True):
        st.markdown(
            f"**Maturity uplift path** — You are at **{assessor_irdmo}**. "
            f"Target is **{min_target}**. To close the gap, achieve the following in order:"
        )
        for level in ladder_levels:
            color = _IRDMO_CHIP_COLORS.get(level, "#444")
            desc = rubric_map.get(level, "No rubric text available for this level.")
            chip = (
                f'<span style="background:{color};color:white;padding:2px 10px;'
                f'border-radius:12px;font-weight:700;font-size:0.85em">{level}</span>'
            )
            st.markdown(f"{chip} &nbsp; {desc}", unsafe_allow_html=True)


def render_recommendation_explainer(
    *,
    generated: dict,
    matched_finding_rule_id: str,
    matched_maturity_rule_id: str,
    engine_target_rule_id: str,
    subclause_id: str,
    finding: str,
    cps_layer: str,
    cps_impact: str,
    safety_security_critical: str,
    finding_inputs: dict,
    emphasis: list[str],
    suggested_irdmo: str,
    assessor_irdmo: str,
    override_rationale: str,
    min_target: str,
    qid: str,
    maturity_rubric: pd.DataFrame,
) -> None:
    """Collapsible explainer showing full provenance for the recommended CAPA."""
    _GAP_PILL = {"Yes": "🟢", "Partial": "🟡", "No": "🔴"}
    _gap_dims = [
        ("Control Established?", finding_inputs.get("Control Established?", "")),
        ("Required Evidence Exists?", finding_inputs.get("Required Evidence Exists?", "")),
        ("Implemented?", finding_inputs.get("Implemented?", "")),
        ("Scope Adequate?", finding_inputs.get("Scope Adequate?", "")),
        ("Systemic Issue?", finding_inputs.get("Systemic Issue?", "")),
        ("Repeated Issue?", finding_inputs.get("Repeated Issue?", "")),
    ]
    rubric_df = get_question_rubric(qid, maturity_rubric)
    rubric_map = dict(zip(rubric_df["IRDMO"], rubric_df["IRDMO Description"]))

    def _row(label: str, value: str, code: bool = False) -> None:
        c1, c2 = st.columns([1, 2])
        c1.markdown(f"**{label}**")
        if code:
            c2.code(value or "—", language=None)
        else:
            c2.write(value or "—")

    with st.expander("Why this recommendation?", expanded=False):
        _row("Matched Action Template ID", generated.get("Matched Action Template ID", "Fallback"), code=True)
        _row("Matched Finding Rule ID", matched_finding_rule_id or "None", code=True)
        _row("Matched Maturity Rule ID", matched_maturity_rule_id or "None", code=True)
        _row("Matched Target Rule ID", engine_target_rule_id or "None", code=True)

        st.divider()

        _row("Subclause", subclause_id)
        cf1, cf2 = st.columns([1, 2])
        cf1.markdown("**Finding**")
        cf2.markdown(_finding_badge(finding), unsafe_allow_html=True)
        _row("CPS Layer", cps_layer)
        _row("CPS Impact", cps_impact)
        _row("Safety / Security Critical?", safety_security_critical)

        st.divider()

        st.markdown("**Gap fingerprint**")
        pills = " &nbsp;|&nbsp; ".join(
            f"{_GAP_PILL.get(v, '⚪')} **{lbl.rstrip('?')}:** {v}"
            for lbl, v in _gap_dims
        )
        st.markdown(pills, unsafe_allow_html=True)

        st.divider()

        st.markdown("**Derived emphasis**")
        if emphasis:
            for tag in emphasis:
                st.markdown(f"- {tag}")
        else:
            st.caption(
                "No specific gap emphasis (Stage A answers do not indicate "
                "a focused remediation direction)."
            )

        st.divider()

        irdmo_arrow = f"{suggested_irdmo} → {assessor_irdmo}"
        if assessor_irdmo != suggested_irdmo:
            irdmo_arrow += " *(assessor override)*"
        _row("Suggested → Assessor IRDMO", irdmo_arrow)
        if assessor_irdmo != suggested_irdmo and override_rationale.strip():
            st.caption(f"Override rationale: {override_rationale}")

        target_arrow = f"{assessor_irdmo} → {min_target or 'N/A'}"
        if maturity_below(assessor_irdmo, min_target):
            target_arrow += " ⚠️"
        _row("Current → Minimum Target", target_arrow)
        if maturity_below(assessor_irdmo, min_target):
            st.caption("Maturity uplift required.")

        st.divider()

        _row(f"Rubric: {assessor_irdmo} (current)", rubric_map.get(assessor_irdmo, "No rubric text available."))
        _row(
            f"Rubric: {min_target or 'N/A'} (target)",
            rubric_map.get(min_target, "No rubric text available.") if min_target else "—",
        )

        st.caption(
            "This panel summarizes how the engine arrived at the suggested corrective action. "
            "The assessor may override any field above before saving. "
            "Overrides are not flagged in this milestone."
        )


def _preprocess_cedar_format(raw: pd.DataFrame) -> pd.DataFrame:
    """Fix the CEDAR core table xlsx dual-header format.

    The file has a sparse Excel row-1 header (no Question ID, no IRDMO Description
    column names) and a complete row-3 header that has all fields.  This function
    detects that pattern, re-promotes the dense header as column names, and drops
    section-title rows so that normalize_core_table receives clean input.
    Returns the DataFrame unchanged if the format is not detected.
    """
    cols_lower = {str(c).strip().lower() for c in raw.columns}
    if any(c in {'question id', 'questionid'} for c in cols_lower):
        return raw  # already clean

    # Scan the first 8 rows for one that contains 'Question ID' as a cell value
    dense_idx = None
    for i in range(min(8, len(raw))):
        row_vals = {str(v).strip() for v in raw.iloc[i].tolist() if pd.notna(v)}
        if 'Question ID' in row_vals:
            dense_idx = i
            break
    if dense_idx is None:
        return raw

    # Build column names from the dense header row
    raw_vals = raw.iloc[dense_idx].tolist()
    new_cols: list[str] = []
    seen: dict[str, int] = {}
    for j, v in enumerate(raw_vals):
        name = str(v).strip() if (pd.notna(v) and str(v).strip()) else f'_col{j}'
        count = seen.get(name, 0)
        seen[name] = count + 1
        new_cols.append(name if count == 0 else f'{name}.{count}')

    df = raw.iloc[dense_idx + 1:].copy()
    df.columns = new_cols
    df = df.reset_index(drop=True)

    # Drop non-data rows: keep only rows where Clause is a plain number (4-10)
    clause_col = next((c for c in new_cols if c.strip().lower() == 'clause'), None)
    if clause_col:
        def _numeric_clause(val: object) -> bool:
            if pd.isna(val):
                return False
            try:
                float(str(val).strip())
                return True
            except ValueError:
                return False
        df = df[df[clause_col].apply(_numeric_clause)].reset_index(drop=True)

    return df


# ── Milestone 4a: session-bundle (.cedar) save / load helpers ────────────────

SESSION_SCHEMA_VERSION = "1.0"


def _sanitize_for_json(value: object) -> object:
    """Convert pandas/numpy values into JSON-serializable primitives."""
    if value is None:
        return None
    if isinstance(value, float):
        if math.isnan(value):
            return None
        return value
    if isinstance(value, (pd.Timestamp, )):
        return value.isoformat()
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(value, (int, str, bool)):
        return value
    # Numpy scalar fallback
    if hasattr(value, "item") and not isinstance(value, (list, dict, tuple)):
        try:
            return value.item()
        except Exception:  # pragma: no cover - defensive
            return str(value)
    if isinstance(value, (list, tuple)):
        return [_sanitize_for_json(v) for v in value]
    if isinstance(value, dict):
        return {str(k): _sanitize_for_json(v) for k, v in value.items()}
    return str(value)


def build_session_bundle() -> bytes:
    """Pack the current assessment + source workbooks into a .cedar zip blob."""
    rows = st.session_state.assessment_rows
    sanitized_rows = [
        {col: _sanitize_for_json(row.get(col)) for col in ASSESSMENT_COLUMNS}
        for row in rows
    ]
    manifest = {
        "schema_version": SESSION_SCHEMA_VERSION,
        "app_version": __version__,
        "saved_at_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "saved_by": "",
        "row_count": len(rows),
        "core_table_source": st.session_state.loaded_source or "",
        "controls_library_source": st.session_state.controls_library_source or "",
        "session_id": str(uuid.uuid4()),
        "notes": "",
    }
    parsing_warnings = list(st.session_state.parsing_warnings or [])

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("manifest.json", json.dumps(manifest, indent=2))
        zf.writestr("assessment_rows.json", json.dumps(sanitized_rows, indent=2, default=str))
        core_bytes = st.session_state.core_table_bytes
        if core_bytes:
            zf.writestr("core_table.xlsx", core_bytes)
        ctrl_bytes = st.session_state.controls_library_bytes
        if ctrl_bytes:
            zf.writestr("controls_library.xlsx", ctrl_bytes)
        if parsing_warnings:
            zf.writestr("parsing_warnings.json", json.dumps(parsing_warnings, indent=2))
    return buffer.getvalue()


def read_session_bundle(file_bytes: bytes) -> dict:
    """Parse a .cedar zip blob and return its contents — no state changes here."""
    bundle: dict = {}
    with zipfile.ZipFile(io.BytesIO(file_bytes), mode="r") as zf:
        names = set(zf.namelist())
        if "manifest.json" not in names or "assessment_rows.json" not in names:
            raise ValueError("Bundle is missing manifest.json or assessment_rows.json.")
        bundle["manifest"] = json.loads(zf.read("manifest.json").decode("utf-8"))
        bundle["rows"] = json.loads(zf.read("assessment_rows.json").decode("utf-8"))
        bundle["core_bytes"] = zf.read("core_table.xlsx") if "core_table.xlsx" in names else None
        bundle["controls_bytes"] = zf.read("controls_library.xlsx") if "controls_library.xlsx" in names else None
        if "parsing_warnings.json" in names:
            bundle["parsing_warnings"] = json.loads(zf.read("parsing_warnings.json").decode("utf-8"))
        else:
            bundle["parsing_warnings"] = []
    return bundle


def apply_session_bundle(bundle: dict, filename: str) -> None:
    """Replace session state with a loaded bundle and enter review mode."""
    manifest = bundle.get("manifest", {})
    if manifest.get("schema_version") != SESSION_SCHEMA_VERSION:
        raise ValueError(
            f"This session was saved with schema version "
            f"{manifest.get('schema_version', '?')}, which is not supported by this app "
            f"version. Upgrade the app or open in the originating version."
        )
    rows = bundle.get("rows", [])
    rebuilt_rows = []
    for row in rows:
        rebuilt = {col: row.get(col, "") for col in ASSESSMENT_COLUMNS}
        rebuilt_rows.append(rebuilt)

    # Restore core table from bundled bytes (if present)
    core_bytes = bundle.get("core_bytes")
    if core_bytes:
        try:
            raw = pd.read_excel(io.BytesIO(core_bytes), engine="openpyxl")
            processed = _preprocess_cedar_format(raw)
            question_library, maturity_rubric, warnings = normalize_core_table(processed)
            st.session_state.raw_core_table = raw
            st.session_state.question_library = question_library
            st.session_state.maturity_rubric = maturity_rubric
            st.session_state.parsing_warnings = warnings
            st.session_state.core_table_bytes = core_bytes
        except Exception:
            # Bundle's core table failed to parse — keep prior state
            pass
    st.session_state.loaded_source = manifest.get("core_table_source", "") or filename

    # Restore controls library from bundled bytes (if present)
    ctrl_bytes = bundle.get("controls_bytes")
    if ctrl_bytes:
        try:
            rulebook = load_controls_library(io.BytesIO(ctrl_bytes))
            st.session_state.controls_rulebook = rulebook
            st.session_state.controls_library_warnings = rulebook.get("warnings", [])
            st.session_state.controls_library_raw = rulebook.get(
                "requirement_mapping_library", pd.DataFrame()
            )
            st.session_state.controls_library_bytes = ctrl_bytes
        except Exception:
            pass
    st.session_state.controls_library_source = manifest.get("controls_library_source", "")

    st.session_state.assessment_rows = rebuilt_rows
    st.session_state.review_mode = True
    st.session_state.review_manifest = {**manifest, "_filename": filename}


def exit_review_mode() -> None:
    """Clear loaded session and return to a blank in-progress state."""
    st.session_state.review_mode = False
    st.session_state.review_manifest = None
    st.session_state.assessment_rows = []


# ── Preserved helper functions (bodies unchanged) ────────────────────────────

def init_state() -> None:
    defaults = {
        "raw_core_table": pd.DataFrame(),
        "question_library": pd.DataFrame(),
        "maturity_rubric": pd.DataFrame(),
        "parsing_warnings": [],
        "assessment_rows": [],
        "loaded_source": "",
        "controls_library_raw": pd.DataFrame(),
        "controls_rulebook": {},
        "controls_library_warnings": [],
        "controls_library_source": "",
        # UI-only state keys (safe additions — not part of row schema)
        "active_qid": None,
        # Milestone 4a: raw source bytes are kept so .cedar bundles can re-emit them
        "core_table_bytes": None,
        "controls_library_bytes": None,
        # Milestone 4a: review mode (loaded saved session, frozen)
        "review_mode": False,
        "review_manifest": None,
        # Transient flags for the load-session conflict dialog
        "pending_session_bundle": None,
        "pending_session_filename": "",
        # Nonce used to reset the .cedar file_uploader after a successful load,
        # preventing the widget's sticky value from re-triggering apply on
        # every rerun.
        "session_upload_nonce": 0,
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def load_sample_core_table() -> None:
    raw = load_core_table_from_path(SAMPLE_WIDE)
    processed = _preprocess_cedar_format(raw)
    question_library, maturity_rubric, warnings = normalize_core_table(processed)
    st.session_state.raw_core_table = raw
    st.session_state.question_library = question_library
    st.session_state.maturity_rubric = maturity_rubric
    st.session_state.parsing_warnings = warnings
    st.session_state.loaded_source = "Sample wide core table"
    # Milestone 4a: snapshot the source bytes for .cedar bundling.
    try:
        st.session_state.core_table_bytes = SAMPLE_WIDE.read_bytes()
    except Exception:
        st.session_state.core_table_bytes = None


def load_uploaded_core_table(uploaded_file) -> None:
    # Capture bytes before reading; pd.read_excel may consume the buffer.
    payload = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
    raw = load_core_table(io.BytesIO(payload))
    processed = _preprocess_cedar_format(raw)
    question_library, maturity_rubric, warnings = normalize_core_table(processed)
    st.session_state.raw_core_table = raw
    st.session_state.question_library = question_library
    st.session_state.maturity_rubric = maturity_rubric
    st.session_state.parsing_warnings = warnings
    st.session_state.loaded_source = getattr(uploaded_file, "name", "Uploaded file")
    st.session_state.core_table_bytes = payload


def load_controls_library_source(uploaded_file_or_path, source_label: str) -> None:
    # Capture raw bytes for .cedar bundling (Milestone 4a).
    payload = None
    if hasattr(uploaded_file_or_path, "getvalue"):
        payload = uploaded_file_or_path.getvalue()
        source = io.BytesIO(payload)
    elif isinstance(uploaded_file_or_path, (str, Path)):
        path = Path(uploaded_file_or_path)
        try:
            payload = path.read_bytes()
        except Exception:
            payload = None
        source = uploaded_file_or_path
    else:
        source = uploaded_file_or_path
    rulebook = load_controls_library(source)
    st.session_state.controls_rulebook = rulebook
    st.session_state.controls_library_warnings = rulebook.get("warnings", [])
    st.session_state.controls_library_source = source_label
    st.session_state.controls_library_raw = rulebook.get("requirement_mapping_library", pd.DataFrame())
    st.session_state.controls_library_bytes = payload


def controls_library_loaded() -> bool:
    rulebook = st.session_state.get("controls_rulebook", {})
    required = [
        "requirement_mapping_library",
        "finding_decision_rules",
        "maturity_decision_rules",
        "score_definitions",
        "target_maturity_rules",
        "action_templates",
    ]
    return isinstance(rulebook, dict) and all(isinstance(rulebook.get(sheet), pd.DataFrame) for sheet in required)


def rulebook_df(sheet: str) -> pd.DataFrame:
    table = st.session_state.get("controls_rulebook", {}).get(sheet)
    return table if isinstance(table, pd.DataFrame) else pd.DataFrame()


def maturity_below(selected: str, target: str) -> bool:
    if selected not in IRDMO_LEVELS or target not in IRDMO_LEVELS:
        return False
    return IRDMO_LEVELS.index(selected) < IRDMO_LEVELS.index(target)


def first_available_controls_library() -> Path | None:
    for path in SAMPLE_CONTROLS_CANDIDATES:
        if path.exists():
            return path
    return None


def assessments_df() -> pd.DataFrame:
    return pd.DataFrame(st.session_state.assessment_rows, columns=ASSESSMENT_COLUMNS)


def unique_questions(question_library: pd.DataFrame) -> pd.DataFrame:
    if question_library.empty:
        return question_library
    return question_library.drop_duplicates(
        subset=["Question ID", "Clause", "Subclause", "Audit Question"],
        keep="first",
    ).reset_index(drop=True)


def question_label(row: pd.Series) -> str:
    return f"{row['Question ID']} | Clause {row['Clause']} | {row['Audit Question']}"


def clean_display(value: object) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def legacy_requirement_value(applicable: str, control_established: str) -> str:
    if applicable in {"No", "Not assessed"}:
        return "Not assessed"
    return "Yes"


def show_metric_chart(df: pd.DataFrame, x_col: str, y_col: str, title: str) -> None:
    if df.empty:
        st.info(f"No data yet for {title.lower()}.")
        return
    if px is None:
        st.dataframe(df, use_container_width=True)
        return
    fig = px.bar(df, x=x_col, y=y_col, title=title, text_auto=True)
    fig.update_layout(height=320, margin=dict(l=10, r=10, t=45, b=10))
    st.plotly_chart(fig, use_container_width=True)


# ── Sidebar: two collapsible expanders ───────────────────────────────────────

def render_sidebar() -> None:
    review_mode = bool(st.session_state.get("review_mode"))

    with st.sidebar.expander("📥 Data sources", expanded=True):
        core_src = st.session_state.loaded_source
        st.caption(f"{'✅' if core_src else '⚪'} Core table: {core_src or 'not loaded'}")

        if not review_mode:
            uploaded_file = st.file_uploader(
                "Upload core table (Excel/CSV)",
                type=["xlsx", "xls", "xlsm", "csv"],
                key="core_table_upload",
            )
            if uploaded_file is not None:
                try:
                    load_uploaded_core_table(uploaded_file)
                    st.success(f"Loaded {st.session_state.loaded_source}")
                except Exception as exc:
                    st.error(f"Upload failed: {exc}")

            if st.button("Load sample core table", use_container_width=True, key="btn_sample_core"):
                load_sample_core_table()
                st.success("Sample core table loaded")

            if st.session_state.parsing_warnings:
                with st.expander(f"⚠️ {len(st.session_state.parsing_warnings)} parsing warning(s)"):
                    for w in st.session_state.parsing_warnings:
                        st.warning(w)

            st.divider()

            ctrl_src = st.session_state.controls_library_source
            if ctrl_src and controls_library_loaded():
                st.caption(f"✅ Controls Library: {ctrl_src}")
            elif ctrl_src:
                st.caption(f"⚠️ Controls Library: {ctrl_src} (warnings)")
            else:
                st.caption("⚪ Controls Library: not loaded")

            controls_upload = st.file_uploader(
                "Upload Controls Library (Excel)",
                type=["xlsx", "xls", "xlsm"],
                key="controls_library_upload",
            )
            if controls_upload is not None:
                load_controls_library_source(
                    controls_upload,
                    getattr(controls_upload, "name", "Uploaded Controls Library"),
                )
                st.success(f"Loaded {st.session_state.controls_library_source}")

            sample_controls = first_available_controls_library()
            if st.button(
                "Load sample controls library",
                use_container_width=True,
                disabled=sample_controls is None,
                key="btn_sample_controls",
            ):
                load_controls_library_source(sample_controls, sample_controls.name)
                st.success("Sample controls library loaded")

            if st.session_state.controls_library_warnings:
                with st.expander(f"⚠️ {len(st.session_state.controls_library_warnings)} rulebook warning(s)"):
                    for w in st.session_state.controls_library_warnings:
                        st.warning(w)
            elif controls_library_loaded():
                st.success("Controls Library validation passed.")

            st.divider()
        else:
            st.caption(f"📂 Source: {core_src or '(snapshot)'}")
            st.caption(f"📂 Controls: {st.session_state.controls_library_source or '(snapshot)'}")
            st.divider()

        # Load saved session (.cedar) — available in both modes.
        # The widget key includes a nonce so we can reset it after a successful
        # load (otherwise the file stays in the uploader and re-triggers apply
        # on every rerun).
        st.markdown("**📂 Load session (.cedar)**")
        upload_key = f"session_upload_{st.session_state.get('session_upload_nonce', 0)}"
        session_upload = st.file_uploader(
            "Load .cedar session",
            type=["cedar", "zip"],
            key=upload_key,
            label_visibility="collapsed",
        )
        if session_upload is not None:
            file_bytes = session_upload.getvalue()
            try:
                bundle = read_session_bundle(file_bytes)
            except Exception as exc:
                st.error(f"Could not read session bundle: {exc}")
                bundle = None
            if bundle is not None:
                manifest = bundle.get("manifest", {})
                if manifest.get("schema_version") != SESSION_SCHEMA_VERSION:
                    st.error(
                        f"This session was saved with schema version "
                        f"{manifest.get('schema_version', '?')}, which is not supported by this "
                        f"app version. Upgrade the app or open in the originating version."
                    )
                else:
                    in_progress = len(st.session_state.assessment_rows or [])
                    if in_progress and not st.session_state.get("review_mode"):
                        # Stash the pending bundle; the conflict dialog
                        # (rendered in main) decides whether to apply it.
                        st.session_state.pending_session_bundle = bundle
                        st.session_state.pending_session_filename = session_upload.name
                        st.warning(
                            f"You have {in_progress} unsaved assessment rows. Loading a saved "
                            "session will replace them. A confirmation will appear."
                        )
                    else:
                        apply_session_bundle(bundle, session_upload.name)
                        # Reset the file-uploader widget so the load is not
                        # re-applied on the next rerun.
                        st.session_state.session_upload_nonce = (
                            st.session_state.get("session_upload_nonce", 0) + 1
                        )
                        st.success(f"Loaded saved session: {session_upload.name}")
                        st.rerun()

    with st.sidebar.expander("💾 Export & reset", expanded=False):
        current = assessments_df()
        st.caption(f"{len(current)} assessment row(s) {'in loaded session' if review_mode else 'saved'}")

        st.download_button(
            "Download CSV",
            data=current.to_csv(index=False).encode("utf-8"),
            file_name="cedar42001_assessment_results.csv",
            mime="text/csv",
            use_container_width=True,
        )

        dashboard_summary = create_dashboard_summary(
            current,
            st.session_state.question_library,
            st.session_state.maturity_rubric,
        )
        xlsx_bytes = export_to_excel(
            current,
            dashboard_summary,
            st.session_state.question_library,
            st.session_state.maturity_rubric,
            st.session_state.parsing_warnings,
            st.session_state.controls_library_warnings,
            st.session_state.controls_rulebook,
        )
        st.download_button(
            "Export XLSX",
            data=xlsx_bytes,
            file_name="cedar42001_assessment_results.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        full_sheet = build_full_answer_sheet(st.session_state.question_library, current)
        st.download_button(
            "📋 Download full answer sheet (all 159)",
            data=answer_sheet_to_xlsx(full_sheet),
            file_name="cedar42001_full_answer_sheet.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            help="Every question in the loaded instrument with your answers; unassessed "
                 "questions are marked Not assessed.",
        )

        # Milestone 4a: save current session as .cedar — hidden in review mode.
        if not review_mode:
            has_rows = len(current) > 0
            session_ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
            session_filename = f"cedar_session_{session_ts}.cedar"
            session_bytes = build_session_bundle() if has_rows else b""
            st.download_button(
                "💾 Save session as .cedar",
                data=session_bytes,
                file_name=session_filename,
                mime="application/zip",
                use_container_width=True,
                disabled=not has_rows,
                help=(
                    None
                    if has_rows
                    else "Nothing to save — assess at least one question first."
                ),
            )

        if not review_mode and st.button("Reset assessment", use_container_width=True, key="btn_reset"):
            st.session_state.assessment_rows = []
            st.success("Assessment rows cleared")


# ── Review-mode browser (read-only viewer for a loaded .cedar session) ─────

_REVIEW_FINDING_PILL = {
    "Conformity": "🟢",
    "OFI": "🟡",
    "Minor NC": "🟠",
    "Major NC": "🔴",
    "Critical NC": "🟣",
    "Not assessed": "⚪",
}


def _is_open(status: object) -> bool:
    """An assessment row is 'open' unless its Status is literally 'Closed'."""
    text = str(status or "").strip()
    return text == "" or text.lower() != "closed"


def _review_kv(label: str, value: object) -> None:
    """Render a read-only label/value pair, normalizing blanks to em-dash."""
    try:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            text = "—"
        else:
            text = str(value).strip() or "—"
    except Exception:
        text = "—"
    c1, c2 = st.columns([1, 2])
    c1.markdown(f"**{label}**")
    c2.write(text)


def render_review_browser() -> None:
    """Read-only navigator + tabs for the saved rows of a loaded .cedar session."""
    rows = st.session_state.assessment_rows or []
    if not rows:
        st.info("This saved session contains no assessment rows.")
        return

    left, center = st.columns([2, 7], gap="medium")

    # ── Left rail: clause filter, search, row picker ────────────────────
    with left:
        raw_clauses = sorted(
            {str(r.get("Clause", "")).strip() for r in rows if str(r.get("Clause", "")).strip()},
            key=lambda c: float(c) if c.replace(".", "", 1).isdigit() else 999.0,
        )
        clause_options = ["All clauses"] + [f"Clause {c}" for c in raw_clauses]
        sel_clause = st.selectbox(
            "Clause",
            clause_options,
            key="review_clause_filter",
            label_visibility="collapsed",
        )
        if sel_clause != "All clauses":
            clause_num = sel_clause.replace("Clause ", "").strip()
            filtered = [r for r in rows if str(r.get("Clause", "")).strip() == clause_num]
        else:
            filtered = list(rows)
        st.caption(f"**{len(filtered)} of {len(rows)} rows**")

        search = st.text_input(
            "Search",
            placeholder="ID, subclause, or text…",
            key="review_search",
            label_visibility="collapsed",
        )
        if search.strip():
            s = search.lower()
            filtered = [
                r for r in filtered
                if s in str(r.get("Question ID", "")).lower()
                or s in str(r.get("Subclause", "")).lower()
                or s in str(r.get("Audit Question", "")).lower()
            ]
        if not filtered:
            st.info("No rows match.")
            return

        labels = [
            f"{_REVIEW_FINDING_PILL.get(str(r.get('Finding','')).strip(), '⚪')} "
            f"{r.get('Question ID', '?')} | §{r.get('Subclause', '?')}"
            for r in filtered
        ]
        active = st.session_state.get("review_active_idx", 0)
        if active >= len(labels):
            active = 0
        sel = st.radio(
            "Rows",
            labels,
            index=active,
            label_visibility="collapsed",
            key="review_radio",
        )
        sel_idx = labels.index(sel)
        st.session_state["review_active_idx"] = sel_idx
        row = filtered[sel_idx]

    # ── Center column: summary card + read-only tabs ────────────────────
    with center:
        with st.container(border=True):
            sc1, sc2, sc3 = st.columns(3)
            sc1.markdown(
                f"**{row.get('Question ID','')}** &nbsp; · &nbsp; "
                f"Clause {row.get('Clause','')} / §{row.get('Subclause','')}"
            )
            sc2.markdown(
                f"Finding: {_finding_badge(str(row.get('Finding','')).strip())}",
                unsafe_allow_html=True,
            )
            sc3.markdown(
                f"IRDMO: **{row.get('Assessor-selected IRDMO','')}** &nbsp; · &nbsp; "
                f"Target: **{row.get('Minimum Target Maturity','N/A') or 'N/A'}**"
            )
            audit_q = row.get("Audit Question", "")
            if audit_q:
                st.write(audit_q)

        tabs_view = st.tabs([
            "Context",
            "Stage A: Conformity",
            "Stage B: Maturity",
            "Corrective Action",
            "Owner / Status",
        ])

        # Context
        with tabs_view[0]:
            _review_kv("CPS Layer", row.get("CPS Layer"))
            st.markdown("**Observation**")
            st.write(row.get("Observation") or "—")

        # Stage A
        with tabs_view[1]:
            sa1, sa2 = st.columns(2)
            with sa1:
                _review_kv("CPS Impact", row.get("CPS Impact"))
                _review_kv("Safety/Security Critical?", row.get("Safety/Security Critical?"))
                _review_kv("Applicable?", row.get("Applicable?"))
                _review_kv("Control Established?", row.get("Control Established?"))
                _review_kv("Required Evidence Exists?", row.get("Required Evidence Exists?"))
                _review_kv("Implemented?", row.get("Implemented?"))
            with sa2:
                _review_kv("Scope Adequate?", row.get("Scope Adequate?"))
                _review_kv("Systemic Issue?", row.get("Systemic Issue?"))
                _review_kv("Repeated Issue?", row.get("Repeated Issue?"))
                _review_kv("Requirement Exists?", row.get("Requirement Exists?"))
            st.divider()
            st.markdown(
                f"**Finding:** {_finding_badge(str(row.get('Finding','')).strip())}",
                unsafe_allow_html=True,
            )
            st.caption(f"Rule: `{row.get('Matched Finding Rule ID') or 'None'}`")
            if row.get("Finding Rationale"):
                st.write(row.get("Finding Rationale"))
            if row.get("Finding Rule Explanation"):
                st.caption(row.get("Finding Rule Explanation"))

        # Stage B
        with tabs_view[2]:
            sb_cols = st.columns(5)
            for idx, key in enumerate(SCORE_KEYS):
                short = MATURITY_AXIS_LABELS.get(key, key.replace(" Score", ""))
                try:
                    val = int(row.get(key, 0) or 0)
                except (TypeError, ValueError):
                    val = row.get(key, 0)
                sb_cols[idx].metric(short, val)

            st.divider()
            sb1, sb2 = st.columns(2)
            with sb1:
                _review_kv("Suggested IRDMO", row.get("Suggested IRDMO"))
                _review_kv("Assessor-selected IRDMO", row.get("Assessor-selected IRDMO"))
                _review_kv("Minimum Target", row.get("Minimum Target Maturity"))
                _review_kv("Stretch Target", row.get("Stretch Target Maturity"))
                _review_kv("Improvement needed?", row.get("Maturity Improvement Needed"))
            with sb2:
                _review_kv("Matched Maturity Rule ID", row.get("Matched Maturity Rule ID"))
                _review_kv("Matched Target Rule ID", row.get("Matched Target Rule ID"))

            if row.get("IRDMO Description"):
                st.markdown("**IRDMO Description**")
                st.write(row["IRDMO Description"])
            if row.get("Maturity Rationale"):
                st.markdown("**Maturity Rationale**")
                st.write(row["Maturity Rationale"])
            if row.get("Maturity Rule Explanation"):
                st.caption(f"Rule explanation: {row['Maturity Rule Explanation']}")
            if row.get("Maturity Override Rationale"):
                st.markdown("**Override Rationale**")
                st.write(row["Maturity Override Rationale"])

        # CAPA
        with tabs_view[3]:
            ca1, ca2 = st.columns(2)
            with ca1:
                _review_kv("Action Type", row.get("Action Type"))
                _review_kv("Gap Type", row.get("Gap Type"))
            with ca2:
                _review_kv("Matched Action Template ID", row.get("Matched Action Template ID"))
                _review_kv("Key Chain", row.get("Key Chain"))
            for field in (
                "Missing Capability",
                "Corrective Action",
                "Evidence Required",
                "Required Action Sections",
                "Closure Evidence",
            ):
                value = row.get(field)
                if value and str(value).strip():
                    st.markdown(f"**{field}**")
                    st.write(value)

        # Owner / Status
        with tabs_view[4]:
            os1, os2 = st.columns(2)
            with os1:
                _review_kv("Owner", row.get("Owner"))
            with os2:
                _review_kv("Status", row.get("Status"))
            if row.get("Remarks"):
                st.markdown("**Remarks**")
                st.write(row["Remarks"])


# ── Assessment tab: 3-column wizard ─────────────────────────────────────────

def render_assessment_tab() -> None:
    question_library = st.session_state.question_library
    maturity_rubric = st.session_state.maturity_rubric
    has_rulebook = controls_library_loaded()

    if question_library.empty:
        st.warning("No question library is available. Load a core table to begin.")
        return
    if not has_rulebook:
        st.info("Controls Library not loaded — using fallback logic.", icon="ℹ️")

    questions = unique_questions(question_library)
    saved_qids = {row["Question ID"] for row in st.session_state.assessment_rows}
    total = len(questions)
    assessed = len(saved_qids)

    left_rail, center_col, right_rail = st.columns([2, 5, 2], gap="medium")

    # ── LEFT RAIL ────────────────────────────────────────────────────────────
    with left_rail:
        # Build sorted clause list from the library
        raw_clauses = questions["Clause"].dropna().unique().tolist()
        def _clause_sort_key(c: object) -> float:
            try:
                return float(str(c).strip())
            except ValueError:
                return 999.0
        sorted_clauses = sorted(raw_clauses, key=_clause_sort_key)
        clause_labels = ["All clauses"] + [f"Clause {c}" for c in sorted_clauses]

        sel_clause_label = st.selectbox(
            "Clause",
            clause_labels,
            key="clause_filter",
            label_visibility="collapsed",
        )

        # Apply clause filter first
        if sel_clause_label != "All clauses":
            clause_num = sel_clause_label.replace("Clause ", "").strip()
            clause_qs = questions[questions["Clause"].astype(str).str.strip() == clause_num].reset_index(drop=True)
        else:
            clause_qs = questions

        # Progress counter scoped to the chosen clause
        clause_assessed = sum(1 for qid in saved_qids if qid in set(clause_qs["Question ID"]))
        st.caption(f"**{clause_assessed} of {len(clause_qs)} assessed**" +
                   (f" · {assessed}/{total} total" if sel_clause_label != "All clauses" else ""))

        search = st.text_input(
            "Search",
            placeholder="ID, subclause, or text…",
            key="q_search",
            label_visibility="collapsed",
        )

        if search.strip():
            sl = search.lower()
            mask = clause_qs.apply(
                lambda r: (
                    sl in str(r.get("Question ID", "")).lower()
                    or sl in str(r.get("Subclause", "")).lower()
                    or sl in str(r.get("Audit Question", "")).lower()
                ),
                axis=1,
            )
            filtered = clause_qs[mask].reset_index(drop=True)
        else:
            filtered = clause_qs

        if filtered.empty:
            st.info("No questions match.")
            return

        active_qid = st.session_state.get("active_qid")
        default_idx = 0
        if active_qid is not None:
            for i, (_, r) in enumerate(filtered.iterrows()):
                if r["Question ID"] == active_qid:
                    default_idx = i
                    break

        def _pill(qid: str) -> str:
            if qid in saved_qids:
                return "🟢"
            if qid == active_qid:
                return "🟡"
            return "⚪"

        radio_labels = [
            f"{_pill(r['Question ID'])} {r['Question ID']} | §{r['Subclause']}"
            for _, r in filtered.iterrows()
        ]

        selected_label = st.radio(
            "Questions",
            radio_labels,
            index=default_idx,
            label_visibility="collapsed",
            key="q_radio",
        )
        sel_idx = radio_labels.index(selected_label)
        question = filtered.iloc[sel_idx]
        st.session_state["active_qid"] = question["Question ID"]

    # Shared question metadata (used by both center and right rail)
    qid = question["Question ID"]
    subclause_id = question["Subclause"]
    predefined_cps_layer = clean_display(question.get("CPS Layer", ""))
    cps_layer_default = (
        CPS_LAYERS.index(predefined_cps_layer)
        if predefined_cps_layer in CPS_LAYERS
        else CPS_LAYERS.index("Cross-layer")
    )
    evidence_object = clean_display(question.get("Evidence Object", ""))
    evidence_object_type = clean_display(question.get("Evidence Object Type", ""))
    evidence_notes = clean_display(question.get("Evidence Notes", ""))

    # ── CENTER COLUMN: wizard steps ──────────────────────────────────────────
    with center_col:
        if predefined_cps_layer and predefined_cps_layer not in CPS_LAYERS:
            st.warning(
                f"Core table CPS Layer '{predefined_cps_layer}' is not recognized. Defaulting to Cross-layer."
            )

        step_tabs = st.tabs(["Context", "Stage A: Conformity", "Stage B: Maturity", "Corrective Action", "Save"])

        # ── Step 1: Context ──────────────────────────────────────────────────
        with step_tabs[0]:
            with st.container(border=True):
                m1, m2 = st.columns(2)
                m1.metric("Clause", question["Clause"])
                m2.metric("Subclause", question["Subclause"])
                st.write(f"**{question['Audit Question']}**")
                cps_layer = st.selectbox(
                    "CPS Layer", CPS_LAYERS, index=cps_layer_default, key=f"cps_layer_{qid}"
                )

            with st.container(border=True):
                observation = st.text_area("Observation", height=90, key=f"observation_{qid}")

            if has_rulebook:
                with st.expander("Requirement Mapping", expanded=False):
                    requirement_rows = get_requirement_rows(st.session_state.controls_rulebook, subclause_id)
                    if requirement_rows.empty:
                        st.info("No requirement mapping found for this subclause.")
                    else:
                        fm = requirement_rows.iloc[0]
                        rc1, rc2 = st.columns(2)
                        rc1.write("**Requirement Intent**")
                        rc1.write(fm.get("Requirement Intent", ""))
                        rc2.write("**Expected Evidence**")
                        rc2.write(fm.get("Expected Evidence", ""))
                        rc1.write("**Common Gap Types**")
                        rc1.write(fm.get("Common Gap Types", ""))
                        rc2.write("**Related Annex A Controls**")
                        rc2.write(fm.get("Related Annex A Controls", ""))
                        st.write("**Key Chain**")
                        st.write(fm.get("Key Chain", ""))
                    if evidence_object or evidence_object_type or evidence_notes:
                        st.divider()
                        ec1, ec2 = st.columns(2)
                        ec1.write("**Evidence Object**")
                        ec1.write(evidence_object or "Not specified")
                        ec2.write("**Evidence Object Type**")
                        ec2.write(evidence_object_type or "Not specified")
                        st.write("**Evidence Notes**")
                        st.write(evidence_notes or "Not specified")
            elif evidence_object or evidence_object_type or evidence_notes:
                with st.expander("Requirement Mapping", expanded=False):
                    ec1, ec2 = st.columns(2)
                    ec1.write("**Evidence Object**")
                    ec1.write(evidence_object or "Not specified")
                    ec2.write("**Evidence Object Type**")
                    ec2.write(evidence_object_type or "Not specified")
                    st.write("**Evidence Notes**")
                    st.write(evidence_notes or "Not specified")

            with st.expander("IRDMO maturity rubric for this question", expanded=False):
                rubric = get_question_rubric(qid, maturity_rubric)
                st.dataframe(rubric[["IRDMO", "IRDMO Description"]], use_container_width=True, hide_index=True)
                st.caption(
                    "Rubric guidance does not raise or lower nonconformity. "
                    "Finding classification comes only from the Conformity Engine."
                )

        # ── Step 2: Stage A ──────────────────────────────────────────────────
        with step_tabs[1]:
            with st.container(border=True):
                a1, a2 = st.columns(2)
                cps_impact = a1.selectbox("CPS Impact", CPS_IMPACTS, index=1, key=f"cps_impact_{qid}")
                safety_security_critical = a2.selectbox(
                    "Safety/Security Critical?", YES_NO_DISPLAY, index=1, key=f"safety_{qid}"
                )
                applicable = a1.selectbox("Applicable?", YES_NO_NOT_ASSESSED, index=0, key=f"applicable_{qid}")
                control_established = a2.selectbox(
                    "Control Established?", YES_PARTIAL_NO, index=0, key=f"ctrl_est_{qid}"
                )
                evidence_exists = a1.selectbox(
                    "Required Evidence Exists?", YES_PARTIAL_NO, index=0, key=f"evidence_{qid}"
                )
                implemented = a2.selectbox("Implemented?", YES_PARTIAL_NO, index=0, key=f"implemented_{qid}")
                scope_adequate = a1.selectbox("Scope Adequate?", YES_PARTIAL_NO, index=0, key=f"scope_{qid}")
                systemic_issue = a2.selectbox("Systemic Issue?", YES_NO_DISPLAY, index=1, key=f"systemic_{qid}")
                repeated_issue = a1.selectbox("Repeated Issue?", YES_NO_DISPLAY, index=1, key=f"repeated_{qid}")
                improvement_desirable = a2.checkbox(
                    "Improvement desirable but no requirement violation?", key=f"improvement_{qid}"
                )

        # Build finding_inputs once — used by Step 3, Step 5, and right rail
        requirement_exists = legacy_requirement_value(applicable, control_established)
        finding_inputs = {
            "Applicable?": applicable,
            "Control Established?": control_established,
            "Requirement Exists?": requirement_exists,
            "Required Evidence Exists?": evidence_exists,
            "Implemented?": implemented,
            "Scope Adequate?": scope_adequate,
            "Systemic Issue?": systemic_issue,
            "Repeated Issue?": repeated_issue,
            "CPS Impact": cps_impact,
            "Safety/Security Critical?": safety_security_critical,
            "Improvement Desirable?": "Yes" if improvement_desirable else "No",
            "Improvement desirable but no requirement violation?": improvement_desirable,
            "Observation": observation,
        }
        # Derived from Stage A — used in CAPA preamble and explainer (display-only, not saved)
        emphasis = derive_gap_emphasis(finding_inputs)

        if has_rulebook:
            finding, finding_rationale, matched_finding_rule_id = evaluate_finding_rules(
                finding_inputs, rulebook_df("finding_decision_rules")
            )
            finding_rule_explanation = finding_rationale
        else:
            finding, finding_rationale = classify_finding(finding_inputs)
            matched_finding_rule_id = "Fallback"
            finding_rule_explanation = finding_rationale

        finding_mapping = (
            get_requirement_mapping(st.session_state.controls_rulebook, subclause_id, finding)
            if has_rulebook
            else {}
        )

        # ── Step 3: Stage B ──────────────────────────────────────────────────
        with step_tabs[2]:
            with st.container(border=True):
                score_cols = st.columns(5)
                scores = {}
                for idx, key in enumerate(SCORE_KEYS):
                    scores[key] = score_cols[idx].selectbox(
                        key,
                        list(SCORE_DEFINITIONS.keys()),
                        format_func=lambda x: f"{x} — {SCORE_DEFINITIONS[x]}",
                        key=f"score_{key}_{qid}",
                    )

            if has_rulebook:
                suggested_irdmo, maturity_rationale, matched_maturity_rule_id = evaluate_maturity_rules(
                    scores, finding, rulebook_df("maturity_decision_rules")
                )
                maturity_rule_explanation = maturity_rationale
            else:
                suggested_irdmo, maturity_rationale = suggest_maturity(scores, finding)
                matched_maturity_rule_id = "Fallback"
                maturity_rule_explanation = maturity_rationale

            with st.container(border=True):
                suggested_index = IRDMO_LEVELS.index(suggested_irdmo) if suggested_irdmo in IRDMO_LEVELS else 0
                assessor_irdmo = st.selectbox(
                    "Assessor-selected IRDMO",
                    IRDMO_LEVELS,
                    index=suggested_index,
                    key=f"assessor_irdmo_{qid}",
                )
                override_needed = assessor_irdmo != suggested_irdmo
                override_rationale = st.text_area(
                    "Maturity Override Rationale",
                    disabled=not override_needed,
                    placeholder="Required when assessor-selected IRDMO differs from the suggested IRDMO.",
                    height=80,
                    key=f"override_rationale_{qid}",
                )
                if override_needed and not override_rationale.strip():
                    st.warning("Override rationale is required before saving this row.")

                irdmo_description = get_irdmo_description(qid, assessor_irdmo, maturity_rubric)
                st.text_area(
                    "IRDMO Description",
                    value=irdmo_description,
                    height=80,
                    disabled=True,
                    key=f"irdmo_desc_{qid}",
                )

            with st.container(border=True):
                if has_rulebook:
                    min_target, stretch_target, target_rationale, matched_target_rule_id = get_target_maturity(
                        cps_impact, safety_security_critical, rulebook_df("target_maturity_rules")
                    )
                else:
                    min_target, stretch_target, target_rationale = "", "", "No Controls Library target rules loaded."
                    matched_target_rule_id = "Fallback"

                maturity_improvement_needed = "Yes" if maturity_below(assessor_irdmo, min_target) else "No"
                tc1, tc2, tc3 = st.columns(3)
                tc1.metric("Minimum Target Maturity", min_target or "N/A")
                tc2.metric("Stretch Target Maturity", stretch_target or "N/A")
                tc3.metric("Maturity Improvement Needed", maturity_improvement_needed)
                st.caption(target_rationale)
                st.write(f"**Matched Target Rule ID:** {matched_target_rule_id or 'None'}")
                if maturity_improvement_needed == "Yes":
                    st.warning(
                        "Assessor-selected IRDMO is below Minimum Target Maturity. "
                        "Maturity improvement is recommended; finding classification is unchanged."
                    )

        # ── Step 4: Corrective Action ────────────────────────────────────────
        with step_tabs[3]:
            if has_rulebook:
                generated = generate_action_from_rulebook(
                    st.session_state.controls_rulebook,
                    subclause_id,
                    finding,
                    assessor_irdmo,
                    cps_impact,
                    cps_layer,
                    safety_security_critical,
                )
            else:
                fallback_action = generate_corrective_action(finding, assessor_irdmo, cps_impact, cps_layer)
                generated = {
                    **fallback_action,
                    "Action Type": "Maintain / Maturity Improvement" if finding == "Conformity" else "Targeted CAPA",
                    "Required Action Sections": "",
                    "Closure Evidence": fallback_action.get("Evidence Required", ""),
                    "Target Maturity": min_target,
                    "Stretch Target Maturity": stretch_target,
                    "Matched Target Rule ID": matched_target_rule_id,
                    "Matched Action Template ID": "Fallback",
                    "Key Chain": "",
                }

            # Save the engine-derived target rule ID before the text_input reassigns the variable
            _engine_target_rule_id = generated.get("Matched Target Rule ID", matched_target_rule_id)

            # Feature 2: maturity uplift ladder (only when below min target)
            render_maturity_ladder(qid, assessor_irdmo, min_target, maturity_rubric)

            # Feature 1: gap-emphasis preamble applied to default corrective-action text
            _ca_default = apply_emphasis_to_action_text(generated.get("Corrective Action", ""), emphasis)

            with st.container(border=True):
                ca1, ca2 = st.columns(2)
                action_type = ca1.text_input(
                    "Action Type", value=generated.get("Action Type", ""), key=f"action_type_{qid}"
                )
                gap_type = ca2.text_input(
                    "Gap Type", value=generated.get("Gap Type", ""), key=f"gap_type_{qid}"
                )
                missing_capability = st.text_area(
                    "Missing Capability",
                    value=generated.get("Missing Capability", ""),
                    height=70,
                    key=f"missing_cap_{qid}",
                )
                corrective_action = st.text_area(
                    "Corrective Action",
                    value=_ca_default,
                    height=100,
                    key=f"corrective_action_{qid}",
                )
                evidence_required = st.text_area(
                    "Evidence Required",
                    value=generated.get("Evidence Required", ""),
                    height=80,
                    key=f"evidence_required_{qid}",
                )

            with st.container(border=True):
                cb1, cb2 = st.columns(2)
                required_action_sections = cb1.text_area(
                    "Required Action Sections",
                    value=generated.get("Required Action Sections", ""),
                    height=80,
                    key=f"req_action_sections_{qid}",
                )
                closure_evidence = cb2.text_area(
                    "Closure Evidence",
                    value=generated.get("Closure Evidence", ""),
                    height=80,
                    key=f"closure_evidence_{qid}",
                )

            with st.container(border=True):
                cc1, cc2 = st.columns(2)
                target_maturity = cc1.text_input(
                    "Target Maturity",
                    value=generated.get("Target Maturity", min_target),
                    key=f"target_maturity_{qid}",
                )
                stretch_target_maturity = cc2.text_input(
                    "Stretch Target Maturity",
                    value=generated.get("Stretch Target Maturity", stretch_target),
                    key=f"stretch_target_{qid}",
                )
                key_chain = st.text_area(
                    "Key Chain",
                    value=generated.get("Key Chain", ""),
                    height=70,
                    key=f"key_chain_{qid}",
                )
                cd1, cd2 = st.columns(2)
                matched_target_rule_id = cd1.text_input(
                    "Matched Target Rule ID",
                    value=generated.get("Matched Target Rule ID", matched_target_rule_id),
                    key=f"matched_target_rule_{qid}",
                )
                matched_action_template_id = cd2.text_input(
                    "Matched Action Template ID",
                    value=generated.get("Matched Action Template ID", ""),
                    key=f"matched_action_template_{qid}",
                )

            # Feature 3: recommendation provenance explainer
            render_recommendation_explainer(
                generated=generated,
                matched_finding_rule_id=matched_finding_rule_id,
                matched_maturity_rule_id=matched_maturity_rule_id,
                engine_target_rule_id=_engine_target_rule_id,
                subclause_id=subclause_id,
                finding=finding,
                cps_layer=cps_layer,
                cps_impact=cps_impact,
                safety_security_critical=safety_security_critical,
                finding_inputs=finding_inputs,
                emphasis=emphasis,
                suggested_irdmo=suggested_irdmo,
                assessor_irdmo=assessor_irdmo,
                override_rationale=override_rationale,
                min_target=min_target,
                qid=qid,
                maturity_rubric=maturity_rubric,
            )

        # ── Step 5: Save ─────────────────────────────────────────────────────
        with step_tabs[4]:
            with st.container(border=True):
                md1, md2 = st.columns(2)
                owner = md1.text_input("Owner", key=f"owner_{qid}")
                status = md2.selectbox("Status", STATUSES, key=f"status_{qid}")
                remarks = st.text_area("Remarks", height=80, key=f"remarks_{qid}")

            with st.container(border=True):
                sc1, sc2 = st.columns(2)
                sc1.write(f"**Question:** {qid}")
                sc1.write(f"**Clause:** {question['Clause']} / {subclause_id}")
                sc1.markdown(f"**Finding:** {_finding_badge(finding)}", unsafe_allow_html=True)
                sc2.write(f"**Suggested IRDMO:** {suggested_irdmo}")
                sc2.write(f"**Assessor IRDMO:** {assessor_irdmo}")
                sc2.write(f"**Min Target:** {min_target or 'N/A'}")

            if override_needed and not override_rationale.strip():
                st.warning("Override rationale is required before saving this row.")

            if st.button("Save assessment row", type="primary", key=f"save_{qid}"):
                if override_needed and not override_rationale.strip():
                    st.error("Add a Maturity Override Rationale before saving.")
                else:
                    saved_maturity_improvement_needed = (
                        "Yes" if maturity_below(assessor_irdmo, target_maturity) else "No"
                    )
                    row = {
                        "Question ID": question["Question ID"],
                        "Clause": question["Clause"],
                        "Subclause": question["Subclause"],
                        "Audit Question": question["Audit Question"],
                        "CPS Layer": cps_layer,
                        "Observation": observation,
                        "Applicable?": applicable,
                        "Control Established?": control_established,
                        "Requirement Exists?": requirement_exists,
                        "Required Evidence Exists?": evidence_exists,
                        "Implemented?": implemented,
                        "Scope Adequate?": scope_adequate,
                        "Systemic Issue?": systemic_issue,
                        "Repeated Issue?": repeated_issue,
                        "CPS Impact": cps_impact,
                        "Safety/Security Critical?": safety_security_critical,
                        "Finding": finding,
                        "Finding Rationale": finding_rationale,
                        "Matched Finding Rule ID": matched_finding_rule_id,
                        "Finding Rule Explanation": finding_rule_explanation,
                        "Traceability Score": scores["Traceability Score"],
                        "Operationalization Score": scores["Operationalization Score"],
                        "Monitoring Score": scores["Monitoring Score"],
                        "Improvement Score": scores["Improvement Score"],
                        "Cross-layer Integration Score": scores["Cross-layer Integration Score"],
                        "Suggested IRDMO": suggested_irdmo,
                        "Assessor-selected IRDMO": assessor_irdmo,
                        "IRDMO Description": irdmo_description,
                        "Maturity Rationale": maturity_rationale,
                        "Matched Maturity Rule ID": matched_maturity_rule_id,
                        "Maturity Rule Explanation": maturity_rule_explanation,
                        "Maturity Override Rationale": override_rationale,
                        "Matched Target Rule ID": matched_target_rule_id,
                        "Minimum Target Maturity": target_maturity,
                        "Stretch Target Maturity": stretch_target_maturity,
                        "Maturity Improvement Needed": saved_maturity_improvement_needed,
                        "Matched Action Template ID": matched_action_template_id,
                        "Action Type": action_type,
                        "Gap Type": gap_type,
                        "Missing Capability": missing_capability,
                        "Corrective Action": corrective_action,
                        "Evidence Required": evidence_required,
                        "Required Action Sections": required_action_sections,
                        "Closure Evidence": closure_evidence,
                        "Key Chain": key_chain,
                        "Owner": owner,
                        "Status": status,
                        "Remarks": remarks,
                    }
                    st.session_state.assessment_rows.append(row)
                    st.toast("Assessment row saved")
                    st.success("Assessment row saved.")

    # ── RIGHT RAIL: live results (recomputed every rerun) ────────────────────
    with right_rail:
        if has_rulebook:
            rail_finding, rail_finding_rationale, rail_matched_finding_rule_id = evaluate_finding_rules(
                finding_inputs, rulebook_df("finding_decision_rules")
            )
            rail_suggested_irdmo, rail_maturity_rationale, rail_matched_maturity_rule_id = evaluate_maturity_rules(
                scores, rail_finding, rulebook_df("maturity_decision_rules")
            )
            rail_min_target, rail_stretch_target, _, _ = get_target_maturity(
                cps_impact, safety_security_critical, rulebook_df("target_maturity_rules")
            )
        else:
            rail_finding, rail_finding_rationale = classify_finding(finding_inputs)
            rail_matched_finding_rule_id = "Fallback"
            rail_suggested_irdmo, rail_maturity_rationale = suggest_maturity(scores, rail_finding)
            rail_matched_maturity_rule_id = "Fallback"
            rail_min_target, rail_stretch_target = min_target, stretch_target

        rail_finding_mapping = (
            get_requirement_mapping(st.session_state.controls_rulebook, subclause_id, rail_finding)
            if has_rulebook
            else {}
        )

        with st.container(border=True):
            st.markdown("**Finding**")
            st.markdown(_finding_badge(rail_finding), unsafe_allow_html=True)
            st.caption(f"Rule: {rail_matched_finding_rule_id or 'None'}")
            st.caption(rail_finding_rationale)
            if rail_finding_mapping.get("Finding Logic"):
                st.caption(f"Logic: {rail_finding_mapping['Finding Logic']}")

        with st.container(border=True):
            st.markdown("**Maturity**")
            # Right rail is narrow; stack values vertically so full IRDMO names
            # ("Optimized", "Repeatable", …) are not truncated to "Opt…".
            st.metric("Suggested", rail_suggested_irdmo)
            st.metric("Assessor", assessor_irdmo)
            st.caption(f"Rule: {rail_matched_maturity_rule_id or 'None'}")

        with st.container(border=True):
            st.markdown("**Target**")
            st.metric("Min", rail_min_target or "N/A")
            st.metric("Stretch", rail_stretch_target or "N/A")
            rail_impr = "Yes" if maturity_below(assessor_irdmo, rail_min_target) else "No"
            st.metric("Improvement needed?", rail_impr)

        if override_needed and not override_rationale.strip():
            st.warning("Override rationale required.")
        if maturity_below(assessor_irdmo, rail_min_target):
            st.warning("Below min target maturity.")


# ── Dashboard tab ─────────────────────────────────────────────────────────────

def render_dashboard_tab() -> None:
    current = assessments_df()
    summary = create_dashboard_summary(
        current,
        st.session_state.question_library,
        st.session_state.maturity_rubric,
    )

    coverage = summary["Assessment Coverage"]
    metric_cols = st.columns(5)
    for idx, row in coverage.iterrows():
        metric_cols[idx % 5].metric(row["Metric"], row["Value"])

    c1, c2, c3 = st.columns(3)
    with c1:
        show_metric_chart(summary["Finding Counts"], "Value", "Count", "Findings")
    with c2:
        show_metric_chart(summary["Suggested IRDMO Counts"], "Value", "Count", "Suggested IRDMO")
    with c3:
        show_metric_chart(summary["Assessor IRDMO Counts"], "Value", "Count", "Assessor-selected IRDMO")

    dash_tabs = st.tabs(["By Clause", "By CPS Layer", "Avg Maturity by Layer"])
    with dash_tabs[0]:
        st.dataframe(summary["Findings by Clause"], use_container_width=True, hide_index=True)
    with dash_tabs[1]:
        st.dataframe(summary["Findings by CPS Layer"], use_container_width=True, hide_index=True)
    with dash_tabs[2]:
        st.dataframe(summary["Average Maturity Score by CPS Layer"], use_container_width=True, hide_index=True)


# ── Core Table tab ─────────────────────────────────────────────────────────────

def render_core_table_tab() -> None:
    st.write(f"Loaded source: **{st.session_state.loaded_source or 'None'}**")
    ct_tabs = st.tabs(["Raw upload", "Question library", "Maturity rubric", "Parsing warnings"])
    with ct_tabs[0]:
        st.dataframe(st.session_state.raw_core_table.head(100), use_container_width=True)
    with ct_tabs[1]:
        st.dataframe(st.session_state.question_library, use_container_width=True, hide_index=True)
    with ct_tabs[2]:
        st.dataframe(st.session_state.maturity_rubric, use_container_width=True, hide_index=True)
    with ct_tabs[3]:
        if st.session_state.parsing_warnings:
            for w in st.session_state.parsing_warnings:
                st.warning(w)
        else:
            st.success("No parsing warnings.")


# ── Rules Reference tab ────────────────────────────────────────────────────────

def render_rules_tab() -> None:
    st.warning(
        "Important: Nonconformity is based on unmet requirements, not on maturity score. "
        "Maturity describes implementation capability after or alongside conformity assessment."
    )
    st.write("**Finding Classification Rules**")
    for rule in rules_reference_dataframe().query("Section == 'Conformity'")["Rule"]:
        st.write(f"- {rule}")

    rr_tabs = st.tabs(["Maturity Definitions", "Scoring Scale", "CPS Layer Definitions"])
    with rr_tabs[0]:
        st.dataframe(
            pd.DataFrame(
                {"IRDMO": list(MATURITY_DEFINITIONS.keys()), "Definition": list(MATURITY_DEFINITIONS.values())}
            ),
            use_container_width=True,
            hide_index=True,
        )
    with rr_tabs[1]:
        st.dataframe(
            pd.DataFrame(
                {"Score": list(SCORE_DEFINITIONS.keys()), "Meaning": list(SCORE_DEFINITIONS.values())}
            ),
            use_container_width=True,
            hide_index=True,
        )
    with rr_tabs[2]:
        st.dataframe(
            pd.DataFrame(
                {
                    "CPS Layer": list(CPS_LAYER_DEFINITIONS.keys()),
                    "Definition": list(CPS_LAYER_DEFINITIONS.values()),
                }
            ),
            use_container_width=True,
            hide_index=True,
        )


# ── Controls Library tab ───────────────────────────────────────────────────────

def render_controls_library_tab() -> None:
    has_rulebook = controls_library_loaded()
    src = st.session_state.controls_library_source or "None"
    if has_rulebook:
        st.success(f"✅ Controls Library loaded: {src}")
    else:
        st.warning(f"⚠️ Controls Library not loaded: {src}")

    if st.session_state.controls_library_warnings:
        with st.expander(f"Validation warnings ({len(st.session_state.controls_library_warnings)})"):
            for w in st.session_state.controls_library_warnings:
                st.warning(w)

    mapping = rulebook_df("requirement_mapping_library")
    metrics = [
        ("Requirement mapping rows", len(mapping)),
        ("Unique subclauses", mapping["Subclause ID"].nunique() if "Subclause ID" in mapping else 0),
        ("Finding decision rules", len(rulebook_df("finding_decision_rules"))),
        ("Maturity decision rules", len(rulebook_df("maturity_decision_rules"))),
        ("Score definition rows", len(rulebook_df("score_definitions"))),
        ("Target maturity rules", len(rulebook_df("target_maturity_rules"))),
        ("Action templates", len(rulebook_df("action_templates"))),
    ]
    metric_cols = st.columns(4)
    for idx, (label, value) in enumerate(metrics):
        metric_cols[idx % 4].metric(label, value)

    sheet_tabs = st.tabs([
        "Requirement Mapping",
        "Finding Rules",
        "Maturity Rules",
        "Score Definitions",
        "Target Maturity",
        "Action Templates",
    ])
    sheets = [
        "requirement_mapping_library",
        "finding_decision_rules",
        "maturity_decision_rules",
        "score_definitions",
        "target_maturity_rules",
        "action_templates",
    ]
    for tab, sheet in zip(sheet_tabs, sheets):
        with tab:
            st.dataframe(rulebook_df(sheet), use_container_width=True, hide_index=True)

    with st.expander("Test finding rule"):
        t1, t2, t3 = st.columns(3)
        test_applicable = t1.selectbox("Test Applicable?", YES_NO_NOT_ASSESSED, key="test_applicable")
        test_control_established = t2.selectbox(
            "Test Control Established?", YES_PARTIAL_NO, key="test_control_established"
        )
        test_evidence = t3.selectbox("Test Required Evidence Exists?", YES_PARTIAL_NO, key="test_evidence")
        test_implemented = t1.selectbox("Test Implemented?", YES_PARTIAL_NO, key="test_implemented")
        test_scope = t2.selectbox("Test Scope Adequate?", YES_PARTIAL_NO, key="test_scope")
        test_systemic = t3.selectbox("Test Systemic Issue?", YES_NO_DISPLAY, key="test_systemic")
        test_repeated = t1.selectbox("Test Repeated Issue?", YES_NO_DISPLAY, key="test_repeated")
        test_cps_impact = t2.selectbox("Test CPS Impact", CPS_IMPACTS, index=1, key="test_cps_impact")
        test_safety_security = t3.selectbox(
            "Test Safety/Security Critical?", YES_NO_DISPLAY, index=1, key="test_safety_security"
        )
        test_improvement = t1.checkbox("Test Improvement Desirable?", key="test_improvement")

        test_inputs = {
            "Applicable?": test_applicable,
            "Control Established?": test_control_established,
            "Requirement Exists?": legacy_requirement_value(test_applicable, test_control_established),
            "Required Evidence Exists?": test_evidence,
            "Implemented?": test_implemented,
            "Scope Adequate?": test_scope,
            "Systemic Issue?": test_systemic,
            "Repeated Issue?": test_repeated,
            "CPS Impact": test_cps_impact,
            "Safety/Security Critical?": test_safety_security,
            "Improvement Desirable?": "Yes" if test_improvement else "No",
        }
        test_finding, test_explanation, test_rule_id = evaluate_finding_rules(
            test_inputs, rulebook_df("finding_decision_rules")
        )
        res1, res2, res3 = st.columns(3)
        res1.metric("Matched Rule ID", test_rule_id or "None")
        res2.metric("Finding", test_finding)
        res3.write("**Explanation**")
        res3.write(test_explanation)


# ── Export tab ─────────────────────────────────────────────────────────────────

def render_export_tab() -> None:
    current = assessments_df()
    st.write("**Saved assessment rows**")
    st.dataframe(current, use_container_width=True, hide_index=True)

    dl1, dl2 = st.columns(2)
    dl1.download_button(
        "Download CSV",
        data=current.to_csv(index=False).encode("utf-8"),
        file_name="cedar42001_assessment_results.csv",
        mime="text/csv",
        use_container_width=True,
    )
    summary = create_dashboard_summary(
        current,
        st.session_state.question_library,
        st.session_state.maturity_rubric,
    )
    xlsx_bytes = export_to_excel(
        current,
        summary,
        st.session_state.question_library,
        st.session_state.maturity_rubric,
        st.session_state.parsing_warnings,
        st.session_state.controls_library_warnings,
        st.session_state.controls_rulebook,
    )
    dl2.download_button(
        "Download XLSX",
        data=xlsx_bytes,
        file_name="cedar42001_assessment_results.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )


# ── Review-mode banner + conflict / close-session dialogs ─────────────────────

def render_review_banner() -> None:
    if not st.session_state.get("review_mode"):
        return
    manifest = st.session_state.review_manifest or {}
    filename = manifest.get("_filename", "(unknown)")
    saved_at = manifest.get("saved_at_utc", "")
    row_count = manifest.get("row_count", len(st.session_state.assessment_rows or []))
    banner_html = (
        "<div style='background:#FFF7C2;border:1px solid #E0C300;padding:10px 14px;"
        "border-radius:6px;margin-bottom:10px;'>"
        f"📂 <b>Reviewing saved session:</b> {filename} · saved {saved_at} · "
        f"{row_count} rows"
        "</div>"
    )
    st.markdown(banner_html, unsafe_allow_html=True)
    if st.button("Close session", key="btn_close_session"):
        st.session_state["_confirm_close_session"] = True
    if st.session_state.get("_confirm_close_session"):
        with st.container(border=True):
            st.warning("Close the saved session? Loaded rows will be cleared from view.")
            cc1, cc2 = st.columns(2)
            if cc1.button("Yes, close", type="primary", key="btn_close_yes"):
                exit_review_mode()
                st.session_state.pop("_confirm_close_session", None)
                st.rerun()
            if cc2.button("Cancel", key="btn_close_cancel"):
                st.session_state.pop("_confirm_close_session", None)
                st.rerun()


def render_conflict_dialog() -> None:
    """Show conflict dialog when a session upload would overwrite in-progress work."""
    pending = st.session_state.get("pending_session_bundle")
    if not pending:
        return
    filename = st.session_state.get("pending_session_filename", "(uploaded file)")
    n_inprogress = len(st.session_state.assessment_rows or [])
    with st.container(border=True):
        st.error(
            f"⚠️ You have {n_inprogress} unsaved assessment rows. "
            "Loading a saved session will replace them. Continue?"
        )
        cc1, cc2 = st.columns(2)
        if cc1.button("Discard and load", type="primary", key="btn_conflict_load"):
            try:
                apply_session_bundle(pending, filename)
                st.session_state.pending_session_bundle = None
                st.session_state.pending_session_filename = ""
                st.session_state.session_upload_nonce = (
                    st.session_state.get("session_upload_nonce", 0) + 1
                )
                st.success(f"Loaded saved session: {filename}")
                st.rerun()
            except Exception as exc:
                st.error(f"Could not load: {exc}")
        if cc2.button("Cancel", key="btn_conflict_cancel"):
            st.session_state.pending_session_bundle = None
            st.session_state.pending_session_filename = ""
            st.session_state.session_upload_nonce = (
                st.session_state.get("session_upload_nonce", 0) + 1
            )
            st.rerun()


# ── Reports tab (Milestone 4a) ────────────────────────────────────────────────

def render_executive_summary_subtab() -> None:
    rows = st.session_state.assessment_rows or []
    if not rows:
        st.info(
            "No assessment data to report on. Start an assessment or load a saved session.",
            icon="📊",
        )
        return

    review_mode = bool(st.session_state.get("review_mode"))
    manifest = st.session_state.review_manifest if review_mode else None
    if review_mode and manifest:
        filename = manifest.get("_filename", "(saved session)")
        saved_at = manifest.get("saved_at_utc", "")
        st.caption(f"Reporting on: saved session ({filename}, saved {saved_at})")
    else:
        st.caption(f"Reporting on: in-progress assessment ({len(rows)} rows)")

    qlib = st.session_state.question_library
    metrics = compute_executive_metrics(rows, qlib)
    # Milestone 5: matrix-derived counts for the new sentence + tile.
    matrix_data = compute_compliance_assurance_matrix(pd.DataFrame(rows))
    n_compliant_unassured = int(matrix_data.get("n_compliant_unassured", 0))
    n_conformity_assessed = int(matrix_data.get("n_conformity_assessed", 0))
    n_conformity_with_high_assurance = int(matrix_data.get("n_conformity_with_high_assurance", 0))

    # 1. Headline verdict (Milestone 5: append compliant-but-unassured sentence)
    verdict_text = metrics["verdict"]
    if n_compliant_unassured > 0:
        verdict_text += (
            f" {n_compliant_unassured} of {n_conformity_assessed} conformity findings "
            "have operational-assurance maturity below threshold — controls that "
            "pass the audit but lack the monitoring and improvement maturity for "
            "sustained conformity."
        )
    with st.container(border=True):
        st.markdown(
            f"<div style='font-size:1.05em;line-height:1.5'>{verdict_text}</div>",
            unsafe_allow_html=True,
        )

    # 2. Posture tiles (Milestone 5: fifth tile — Assured Conformity)
    pt1, pt2, pt3, pt4, pt5 = st.columns(5)
    avg_mat = metrics["avg_maturity"]
    avg_tgt = metrics["avg_target"]
    pt1.metric(
        "Conformity rate",
        f"{metrics['pct_conform']}%",
        delta=f"{metrics['pct_conform'] - 100:.1f} vs 100%",
        delta_color="inverse",
    )
    if avg_mat is not None and avg_tgt is not None:
        pt2.metric(
            "Avg maturity",
            f"{avg_mat:.1f}",
            delta=f"{avg_mat - avg_tgt:+.1f} vs target {avg_tgt:.1f}",
            delta_color="normal",
        )
    else:
        pt2.metric("Avg maturity", "N/A")
    pt3.metric("Open CAPAs", metrics["n_open_capa"])
    pt4.metric("Coverage", f"{metrics['pct_coverage']}%")
    if n_conformity_assessed > 0:
        assured_pct = round(100.0 * n_conformity_with_high_assurance / n_conformity_assessed, 1)
        pt5.metric("Assured Conformity", f"{assured_pct}%")
    else:
        pt5.metric("Assured Conformity", "—")

    # 3. Top weaknesses (two side-by-side bar charts)
    w1, w2 = st.columns(2)
    with w1:
        st.markdown("**Top 5 Clauses (severity-weighted)**")
        if metrics["top_clauses"].empty:
            st.caption("(no data)")
        elif px is not None:
            df_c = metrics["top_clauses"].copy()
            df_c["Clause"] = df_c["Clause"].astype(str)
            fig = px.bar(
                df_c.sort_values("Weighted Score"),
                x="Weighted Score",
                y="Clause",
                orientation="h",
                text="Weighted Score",
            )
            fig.update_layout(height=240, margin=dict(l=10, r=10, t=10, b=10))
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.dataframe(metrics["top_clauses"], hide_index=True, use_container_width=True)
        st.caption("Severity-weighted: Critical=4, Major=3, Minor=2, OFI=1, Conformity=0.")
    with w2:
        st.markdown("**Top 5 CPS Layers (severity-weighted)**")
        if metrics["top_layers"].empty:
            st.caption("(no data)")
        elif px is not None:
            df_l = metrics["top_layers"].copy()
            df_l["CPS Layer"] = df_l["CPS Layer"].astype(str).apply(
                lambda x: x if len(x) <= 30 else x[:27] + "…"
            )
            fig = px.bar(
                df_l.sort_values("Weighted Score"),
                x="Weighted Score",
                y="CPS Layer",
                orientation="h",
                text="Weighted Score",
            )
            fig.update_layout(height=240, margin=dict(l=10, r=10, t=10, b=10))
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.dataframe(metrics["top_layers"], hide_index=True, use_container_width=True)
        st.caption("Severity-weighted: Critical=4, Major=3, Minor=2, OFI=1, Conformity=0.")

    # 4. Risk heatmap
    st.markdown("**Risk heatmap — non-conformant findings by CPS Impact × Safety/Security Critical**")
    heat = metrics["heatmap"]
    max_val = int(heat.values.max()) if heat.size else 0
    if max_val > 0:
        styled = heat.style.background_gradient(cmap="Reds", axis=None, vmin=0, vmax=max(max_val, 1))
        st.dataframe(styled, use_container_width=True)
    else:
        st.dataframe(heat, use_container_width=True)
        st.caption("No non-conformant findings in current data.")

    # 4b. Capability profile (maturity radar) — shows which of the 5 maturity
    # dimensions are pulling the overall score down.  Five axes are scored 0-4.
    profile = metrics.get("maturity_profile") or {}
    if profile and any(v is not None for v in profile.values()):
        st.markdown("**Capability profile (average maturity score, 0–4)**")
        labels = [MATURITY_AXIS_LABELS.get(k, k) for k in MATURITY_SCORE_KEYS]
        values = [(profile.get(k) or 0.0) for k in MATURITY_SCORE_KEYS]
        # Close the loop for a clean polygon
        radar_labels = labels + [labels[0]]
        radar_values = values + [values[0]]
        try:
            import plotly.graph_objects as go  # local import — px is the only top-level dep
            fig = go.Figure()
            fig.add_trace(go.Scatterpolar(
                r=radar_values,
                theta=radar_labels,
                fill="toself",
                line=dict(color="#1a6aa0"),
                fillcolor="rgba(26,106,160,0.25)",
                name="Average score",
            ))
            fig.update_layout(
                polar=dict(
                    radialaxis=dict(visible=True, range=[0, 4], tickvals=[0, 1, 2, 3, 4]),
                ),
                showlegend=False,
                height=360,
                margin=dict(l=40, r=40, t=20, b=20),
            )
            st.plotly_chart(fig, use_container_width=True)
        except Exception:
            # Fall back to a small table if plotly fails
            st.dataframe(
                pd.DataFrame({"Dimension": labels, "Average": [round(v, 2) for v in values]}),
                hide_index=True, use_container_width=True,
            )
        weakest = min(
            ((k, v) for k, v in profile.items() if v is not None),
            key=lambda kv: kv[1],
            default=None,
        )
        if weakest:
            wkey, wval = weakest
            st.caption(
                f"Weakest dimension: **{MATURITY_AXIS_LABELS.get(wkey, wkey)}** "
                f"({wval:.2f}). Lifting this score is usually the cheapest path to "
                f"higher overall maturity."
            )

    # 5. Open corrective actions summary
    st.markdown("**Open corrective actions**")
    oc1, oc2, oc3 = st.columns(3)
    oc1.metric("Total open CAPAs", metrics["n_open_capa"])
    oc2.metric("Owners with open CAPAs", metrics["n_open_owners"])
    oc3.metric("Open Major / Critical", metrics["open_major_critical"])
    if not metrics["top_open"].empty:
        st.dataframe(metrics["top_open"], hide_index=True, use_container_width=True)
    else:
        st.caption("No open corrective actions.")

    # 6. Download executive report (DOCX)
    docx_bytes = build_executive_report_docx(
        rows,
        manifest=manifest,
        question_library=qlib,
        app_version=__version__,
    )
    date_str = datetime.now(timezone.utc).strftime("%Y%m%d")
    st.download_button(
        "Download Executive Report (DOCX)",
        data=docx_bytes,
        file_name=f"CEDAR42001_Executive_Report_{date_str}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True,
    )


def _current_report_manifest() -> dict | None:
    """Return manifest dict if a saved session is loaded, else None."""
    if st.session_state.get("review_mode"):
        return st.session_state.get("review_manifest")
    return None


def _report_source_caption() -> str:
    if st.session_state.get("review_mode") and st.session_state.get("review_manifest"):
        m = st.session_state.review_manifest
        return (
            f"Reporting on: saved session ({m.get('_filename', '(loaded)')}, "
            f"saved {m.get('saved_at_utc', '')})"
        )
    n = len(st.session_state.assessment_rows or [])
    return f"Reporting on: in-progress assessment ({n} rows)"


# ── Reports → Auditor Record (Milestone 4b) ───────────────────────────────────

def render_auditor_record_subtab() -> None:
    rows = st.session_state.assessment_rows or []
    if not rows:
        st.info(
            "No assessment data to report on. Start an assessment or load a saved session.",
            icon="📊",
        )
        return
    st.caption(_report_source_caption())

    rows_df = pd.DataFrame(rows)
    qlib = st.session_state.question_library

    n_rows = len(rows_df)
    n_total = len(qlib) if isinstance(qlib, pd.DataFrame) else n_rows
    manifest = _current_report_manifest() or {}
    session_id = manifest.get("session_id", "") or "in-progress"
    saved_at = manifest.get("saved_at_utc", "") or "N/A — in-progress"
    core_src = manifest.get("core_table_source", "") or "(unspecified)"
    ctrl_src = manifest.get("controls_library_source", "") or "(unspecified)"

    # Insight extraction (Milestone 4b-fix) — computed once, used by the
    # headline paragraph, the per-section narratives, the Focus Areas, and the
    # Data Quality Notes panel.
    insights = extract_insights(rows_df, qlib)
    # Milestone 5 — compliance/assurance matrix drives Section 2.5 + Focus
    # Areas Rules 0/0b.
    matrix_data = compute_compliance_assurance_matrix(rows_df)

    # ── Audit vs Assurance — milestone 5 headline (replaces 4b-fix block) ─
    with st.container(border=True):
        st.markdown("### Audit vs Assurance: the framework's lens")
        st.markdown(
            f"<div style='font-size:0.9em;line-height:1.5;color:#444'>{AUDIT_ASSURANCE_LOCKED_PARAGRAPH}</div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<div style='background:#F2EEDD;border-radius:6px;padding:10px 14px;"
            "margin-top:10px;font-size:1.0em;line-height:1.5'>"
            f"{build_audit_assurance_paragraph(matrix_data, len(rows_df))}"
            "</div>",
            unsafe_allow_html=True,
        )

    # ── Section 1 ──────────────────────────────────────────────────────
    with st.expander("1. Assessment Methodology Statement", expanded=False):
        st.write(
            f"This report covers **{n_rows} of {n_total}** audit questions from the "
            "CEDAR-42001 framework against ISO/IEC 42001."
        )
        st.write(
            f"Audit questions sourced from **{core_src}**. "
            f"Decision rules and corrective-action templates sourced from **{ctrl_src}**."
        )
        st.write(f"Schema version **1.0**. App version **{__version__}**.")
        st.write(f"Session `{session_id}`, saved at `{saved_at}`.")
        st.caption(
            "Pattern observations in Section 3 are generated from a committed templated "
            "mapping (see `cedar_42001/reporting.py :: SUBCLAUSE_THEMES` and `GAP_DIMENSION_THEMES`). "
            "Narratives are deterministic — same inputs produce same outputs — and the "
            "mapping is a reviewable artifact reproduced in Appendix A of the DOCX. The "
            "mapping is a coarse starter set and will be refined based on assessment "
            "experience; coarseness is intentional in this version."
        )
        st.caption(
            "Executive Insight (top of report) and Section 6 (Data Quality Notes) are "
            "generated by a separate insight extractor module "
            "(`cedar_42001/reporting_insights.py`) whose detection thresholds are committed "
            "as module-level constants. The extractor identifies cross-section patterns "
            "and data-quality artifacts that single-section narratives cannot surface."
        )

    # ── Section 2 ──────────────────────────────────────────────────────
    with st.expander("2. Framework Behavior Diagnostics", expanded=False):
        st.markdown("**2.1 Rule firing distribution**")
        rule_dist = compute_rule_firing_distribution(rows_df)
        st.dataframe(rule_dist, hide_index=True, use_container_width=True)
        if not rule_dist.empty:
            top = rule_dist.iloc[0]
            top_pct = round(100 * top["Times Fired"] / n_rows, 1) if n_rows else 0.0
            line = (
                f"{len(rule_dist)} distinct finding rules fired across {n_rows} assessed rows. "
                f"The top rule fired {int(top['Times Fired'])} times ({top_pct}% of rows)."
            )
            if top_pct > 50:
                line += (
                    f" Rule concentration suggests **{top['Matched Finding Rule ID']}** "
                    "may be over-broad; review rule specificity."
                )
            else:
                line += " Rule distribution appears reasonable."
            st.caption(line)

        st.markdown("**2.2 Fallback rate by engine layer**")
        fb = compute_fallback_rates(rows_df)
        st.dataframe(fb, hide_index=True, use_container_width=True)
        st.caption(
            "Fallback indicates the rulebook did not match the row's inputs and a default "
            "behavior was used. Fallback rate above 20% in any layer suggests rulebook gaps."
        )

        st.markdown("**2.3 Override frequency**")
        overrides = compute_override_summary(rows_df)
        oc1, oc2 = st.columns(2)
        with oc1:
            st.markdown("_Maturity overrides_")
            st.dataframe(overrides["maturity_overrides"], hide_index=True, use_container_width=True)
            n_over = len(overrides["maturity_overrides"])
            pct = round(100 * n_over / n_rows, 1) if n_rows else 0
            st.caption(f"{n_over} of {n_rows} rows had a maturity override ({pct}%).")
        with oc2:
            st.markdown("_CPS Layer manual overrides_")
            if overrides["cps_overrides"].empty:
                st.caption(
                    "No CPS layer overrides recorded. CPS-layer binding milestone has not "
                    "yet been applied."
                )
            else:
                st.dataframe(overrides["cps_overrides"], hide_index=True, use_container_width=True)

        st.markdown("**2.4 Coverage gaps**")
        coverage = compute_coverage_gaps(rows_df, qlib)
        if coverage["n_unassessed"] == 0:
            st.caption("All questions in the library were assessed in this session.")
        else:
            st.caption(
                f"{coverage['n_unassessed']} of {coverage['n_total']} questions were not "
                "assessed in this session."
            )
            for clause in sorted(
                coverage["by_clause"].keys(),
                key=lambda c: float(c) if str(c).replace(".", "", 1).isdigit() else 999,
            ):
                st.markdown(f"**Clause {clause}**")
                for qid, audit_q in coverage["by_clause"][clause]:
                    st.markdown(f"- {qid} — {audit_q}")

    # ── 2.5 Compliance vs Assurance Diagnostic (Milestone 5) ───────────
    with st.expander("2.5 Compliance vs Assurance Diagnostic", expanded=True):
        st.markdown("**Compliance / Assurance matrix**")
        matrix = matrix_data["matrix"]
        # Build a styled view that paints each cell using MATRIX_CELL_KEY.
        def _cell_style(value: int, finding: str, bin_label: str) -> str:
            key = (finding, bin_label)
            if value <= 0 or key not in MATRIX_CELL_KEY:
                return ""
            _, fill = MATRIX_CELL_KEY[key]
            return f"background-color: #{fill}; font-weight: 700;"

        def _style_matrix(df: pd.DataFrame) -> pd.DataFrame:
            styles = pd.DataFrame("", index=df.index, columns=df.columns)
            for finding in df.index:
                for bin_label in df.columns:
                    styles.loc[finding, bin_label] = _cell_style(
                        int(df.loc[finding, bin_label]), str(finding), str(bin_label)
                    )
            return styles

        try:
            styled = matrix.style.apply(_style_matrix, axis=None)
            st.dataframe(styled, use_container_width=True)
        except Exception:
            st.dataframe(matrix, use_container_width=True)

        st.caption(
            "The **yellow** cells ('Compliant but unassured') represent the "
            "audit/assurance gap — controls that conform to the standard but "
            "lack the operational monitoring and improvement maturity to "
            "provide assurance over time. The **red** cells ('Fully exposed') "
            "represent acute risk — non-conformities without the operational "
            "machinery to detect or remediate them. Both cells require "
            "continuous mitigation; a traditional audit would surface only "
            "the red cells."
        )

        st.markdown("**'Compliant but Unassured' rows**")
        cu = matrix_data["compliant_unassured"]
        if cu.empty:
            st.info(
                "No 'compliant but unassured' rows in this assessment — every "
                "conformity finding is backed by adequate operational-assurance "
                "maturity.",
                icon="✅",
            )
        else:
            display_cu = cu.copy()
            if "Operational-Assurance Average" in display_cu.columns:
                display_cu["Operational-Assurance Average"] = display_cu[
                    "Operational-Assurance Average"
                ].apply(lambda v: round(float(v), 1) if pd.notna(v) else None)
            st.dataframe(display_cu, hide_index=True, use_container_width=True)
            st.caption(
                "These rows would pass a traditional governance audit. "
                "CEDAR-42001 surfaces them as continuous-mitigation priorities "
                "because their operational-assurance maturity (average of "
                "Monitoring, Improvement, and Cross-layer Integration scores) "
                "is below the threshold for sustained conformity. Where "
                "Closure Evidence is 'Document-only' or 'Absent', even the "
                "corrective action mechanism is unassured."
            )

        st.markdown("**'Mature Monitoring Caught It' rows (inverse story)**")
        mm = matrix_data["mature_monitoring"]
        if mm.empty:
            st.info(
                "No non-conformities in this assessment were paired with high "
                "operational-assurance maturity. Either the assessment's "
                "non-conformities are all in immature areas (a workload "
                "concentration risk) or operational-assurance maturity is "
                "generally low across non-conforming controls.",
                icon="ℹ️",
            )
        else:
            display_mm = mm.copy()
            if "Operational-Assurance Average" in display_mm.columns:
                display_mm["Operational-Assurance Average"] = display_mm[
                    "Operational-Assurance Average"
                ].apply(lambda v: round(float(v), 1) if pd.notna(v) else None)
            st.dataframe(display_mm, hide_index=True, use_container_width=True)
            st.caption(
                "These rows are non-conformities where the organization's "
                "monitoring and improvement maturity is high. The framework "
                "rates these as system success cases on the assurance "
                "dimension — mature monitoring detected what governance "
                "documents alone would have missed. This is the operating "
                "mode CEDAR-42001 recommends as the target state."
            )

    # ── Section 3 ──────────────────────────────────────────────────────
    with st.expander("3. Findings Pattern Analysis", expanded=False):
        st.markdown("**3.1 Findings clustered by Clause**")
        fc = compute_findings_by_clause(rows_df)
        st.dataframe(fc, hide_index=True, use_container_width=True)
        # New narrative: at most one objective sentence about the severity-weighted
        # worst clause; or a "no dominant concentration" sentence if all clauses
        # are close.
        if not fc.empty:
            scores = fc["Severity-Weighted Score"].tolist()
            max_score = max(scores) if scores else 0
            sorted_scores = sorted(scores, reverse=True)
            second = sorted_scores[1] if len(sorted_scores) > 1 else 0
            if max_score >= 3 and max_score >= 1.2 * second:
                top = fc.iloc[0]
                st.write(
                    f"**Clause {top['Clause']}** concentrates the most severity-weighted "
                    f"findings ({int(top['Severity-Weighted Score'])}), with "
                    f"{int(top['Major NC'])} Major NCs and {int(top['Minor NC'])} Minor NCs."
                )
            else:
                st.write("Findings are distributed across clauses without a dominant concentration.")

        st.markdown("**3.2 Findings clustered by CPS Layer**")
        fl = compute_findings_by_cps_layer(rows_df)
        st.dataframe(fl, hide_index=True, use_container_width=True)
        # New narrative: cite severity-weighted worst layer; bail out if mostly
        # unbound / Cross-layer.
        if "CPS Layer" in rows_df.columns and not rows_df.empty:
            layer_values = rows_df["CPS Layer"].astype(str).str.strip()
            unbound_share = (
                layer_values.isin(["Cross-layer", "Unbound", "", "(unset)"]).sum() / len(rows_df)
            )
        else:
            unbound_share = 1.0
        wl = insights.worst_layer_with_severity
        if unbound_share >= 0.9 or wl is None:
            st.write(
                "CPS-layer breakdown is not informative — most rows are not bound to a "
                "specific layer (see CPS-binding milestone)."
            )
        else:
            sentence = (
                f"The **{wl['layer']}** layer carries the highest severity-weighted score "
                f"({wl['weighted_score']}), driven by {wl['major_count']} Major NCs."
            )
            hic = insights.high_impact_concentration
            if hic and hic.get("axis") == "CPS Layer" and hic.get("value") == wl["layer"]:
                pct = round(hic["share"] * 100)
                sentence += f" Layer accounts for {pct}% of High-impact non-conformant findings."
            st.write(sentence)

        st.markdown("**3.3 Recurring gap types**")
        gc = compute_gap_dimension_counts(rows_df)
        st.dataframe(gc, hide_index=True, use_container_width=True)
        # Two-narrative case: common-gap-dimension (≥10% No-or-Partial) AND
        # uniform-answer dimensions can both fire.
        if not gc.empty:
            eligible = gc[gc["Dimension"].isin(POSITIVELY_PHRASED_GAP_DIMENSIONS)]
            if not eligible.empty:
                worst = eligible.sort_values("% No-or-Partial", ascending=False).iloc[0]
                if worst["% No-or-Partial"] >= 10:
                    theme = GAP_DIMENSION_THEMES.get(worst["Dimension"], "framework-wide weakness")
                    st.write(
                        f"The most common gap dimension is **{worst['Dimension']}** "
                        f"({worst['% No-or-Partial']}% of rows reported No or Partial), suggesting "
                        f"framework-wide weakness in {theme}."
                    )
        if insights.uniform_answer_dimensions:
            dims = ", ".join(d["dimension"] for d in insights.uniform_answer_dimensions)
            pct = max(int(d["share"] * 100) for d in insights.uniform_answer_dimensions)
            st.write(
                f"Dimensions **{dims}** show uniform answers (≥{pct}% identical) — "
                "verify this reflects assessed reality rather than default values."
            )

    # ── Section 4 ──────────────────────────────────────────────────────
    with st.expander("4. Risk Posture", expanded=False):
        posture = compute_risk_posture(rows_df)
        heat = posture["heatmap"]
        max_val = int(heat.values.max()) if heat.size else 0
        if max_val > 0:
            styled = heat.style.background_gradient(cmap="Reds", axis=None, vmin=0, vmax=max(max_val, 1))
            st.dataframe(styled, use_container_width=True)
        else:
            st.dataframe(heat, use_container_width=True)
        # New narrative: count the full High/Critical row of the heatmap,
        # regardless of Safety/Security Critical?, then append the localized
        # concentration sentence if the extractor flagged one.
        if heat.size:
            high_rows = [r for r in ["High", "Critical"] if r in heat.index]
            n_high_yes = int(sum(heat.loc[r, "Yes"] for r in high_rows if "Yes" in heat.columns))
            n_high_no = int(sum(heat.loc[r, "No"] for r in high_rows if "No" in heat.columns))
            n_high_total = n_high_yes + n_high_no
        else:
            n_high_yes = n_high_no = n_high_total = 0

        if n_high_total == 0 and posture["high_safety_count"] == 0:
            st.write("No High-Impact non-conformities recorded in this session.")
        elif n_high_total > 0:
            sentence = (
                f"**{n_high_total}** non-conformant findings sit at High or Critical CPS Impact. "
                f"Of these, **{n_high_yes}** are also Safety/Security Critical and "
                f"**{n_high_no}** are not."
            )
            hic = insights.high_impact_concentration
            if hic:
                sentence += (
                    f" These cluster in {hic['axis']} = **{hic['value']}** "
                    f"({int(hic['share'] * 100)}% of High/Critical-impact findings), "
                    "suggesting localized rather than diffuse risk."
                )
            st.write(sentence)
        else:
            st.write("No High-Impact non-conformities in this session.")

    # ── Section 5 ──────────────────────────────────────────────────────
    with st.expander("5. Recommended Audit Focus Areas", expanded=False):
        focus = generate_focus_areas(rows_df, qlib, insights=insights, matrix_data=matrix_data)
        for i, item in enumerate(focus, start=1):
            st.markdown(f"{i}. {item}")

    # ── Section 6 (Milestone 4b-fix): Data Quality Notes ───────────────
    with st.expander("6. Data Quality Notes", expanded=False):
        notes = build_data_quality_notes(insights)
        if notes:
            for i, note in enumerate(notes, start=1):
                st.warning(f"{i}. {note}", icon="⚠️")
        else:
            st.info("No data-quality concerns detected in this assessment.", icon="✅")

    # ── Download button ────────────────────────────────────────────────
    docx_bytes = build_auditor_report_docx(
        rows, manifest=_current_report_manifest(), question_library=qlib, app_version=__version__
    )
    date_str = datetime.now(timezone.utc).strftime("%Y%m%d")
    st.download_button(
        "Download Auditor Report (DOCX)",
        data=docx_bytes,
        file_name=f"CEDAR42001_Auditor_Report_{date_str}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True,
    )


# ── Reports → CAPA Register (Milestone 4b) ────────────────────────────────────

def _capa_severity_pill(finding: str) -> str:
    return _REVIEW_FINDING_PILL.get(str(finding).strip(), "⚪") + " " + str(finding).strip()


def render_capa_register_subtab() -> None:
    rows = st.session_state.assessment_rows or []
    if not rows:
        st.info(
            "No assessment data to report on. Start an assessment or load a saved session.",
            icon="📊",
        )
        return
    st.caption(_report_source_caption())

    rows_df = pd.DataFrame(rows).copy()
    manifest = _current_report_manifest()
    from cedar_42001.reporting import _coerce_saved_at  # local import — private helper
    saved_at = _coerce_saved_at(manifest) if manifest else None

    # Derive due-date columns
    today = date.today()
    rows_df["Suggested Due Date"] = rows_df["Finding"].apply(
        lambda f: compute_suggested_due_date(f, saved_at)
    )
    rows_df["Days Until Due"] = rows_df["Suggested Due Date"].apply(
        lambda d: (d - today).days if isinstance(d, date) else None
    )

    # ── Filter bar ─────────────────────────────────────────────────────
    f1, f2, f3, f4 = st.columns([1, 1, 1, 1])
    owners_all = sorted(
        {str(o).strip() for o in rows_df.get("Owner", pd.Series(dtype=str)).tolist() if str(o).strip()}
    )
    statuses_all = sorted(
        {str(s).strip() or "(blank)" for s in rows_df.get("Status", pd.Series(dtype=str)).fillna("").tolist()}
    )
    findings_all = sorted(
        {str(f).strip() for f in rows_df.get("Finding", pd.Series(dtype=str)).tolist() if str(f).strip()}
    )
    sel_owners = f1.multiselect("Owner", owners_all, default=owners_all, key="capa_owner_filter")
    sel_statuses = f2.multiselect("Status", statuses_all, default=statuses_all, key="capa_status_filter")
    sel_findings = f3.multiselect("Severity", findings_all, default=findings_all, key="capa_finding_filter")
    sort_by = f4.selectbox(
        "Sort by",
        ["Severity", "Suggested Due Date", "Owner", "Subclause"],
        index=0,
        key="capa_sort_by",
    )

    # ── Apply filters ──────────────────────────────────────────────────
    filt = rows_df.copy()
    if "Owner" in filt.columns:
        filt = filt[filt["Owner"].astype(str).str.strip().isin(sel_owners)]
    if "Status" in filt.columns:
        norm_status = filt["Status"].astype(str).str.strip().replace({"": "(blank)"})
        filt = filt[norm_status.isin(sel_statuses)]
    if "Finding" in filt.columns:
        filt = filt[filt["Finding"].astype(str).str.strip().isin(sel_findings)]

    # ── Sort ───────────────────────────────────────────────────────────
    severity_order = {"Critical NC": 0, "Critical": 0, "Major NC": 1, "Minor NC": 2, "OFI": 3, "Conformity": 4}
    if sort_by == "Severity" and not filt.empty:
        filt = filt.assign(_sev=filt["Finding"].apply(lambda f: severity_order.get(str(f).strip(), 9))).sort_values("_sev").drop(columns="_sev")
    elif sort_by == "Suggested Due Date" and not filt.empty:
        filt = filt.assign(_d=filt["Suggested Due Date"].apply(lambda d: d.isoformat() if isinstance(d, date) else "9999-12-31")).sort_values("_d").drop(columns="_d")
    elif sort_by == "Owner" and "Owner" in filt.columns:
        filt = filt.sort_values("Owner")
    elif sort_by == "Subclause" and "Subclause" in filt.columns:
        filt = filt.sort_values("Subclause")

    # ── Summary tiles ──────────────────────────────────────────────────
    n_total = len(filt)
    open_mask = filt.get("Status", pd.Series(dtype=str)).apply(_is_open) if "Status" in filt.columns else pd.Series([True] * n_total, index=filt.index)
    n_open = int(open_mask.sum())
    n_major_open = int((open_mask & filt.get("Finding", pd.Series(dtype=str)).isin(["Major NC", "Critical NC", "Critical"])).sum()) if "Finding" in filt.columns else 0
    n_owners = int(filt.get("Owner", pd.Series(dtype=str)).astype(str).str.strip().replace({"": pd.NA}).dropna().nunique()) if "Owner" in filt.columns else 0
    t1, t2, t3, t4 = st.columns(4)
    t1.metric("Total CAPAs in filter", n_total)
    t2.metric("Open CAPAs", n_open)
    t3.metric("Major + Critical open", n_major_open)
    t4.metric("Distinct owners", n_owners)

    # ── Main table ─────────────────────────────────────────────────────
    if filt.empty:
        st.info("No CAPAs match the current filter.")
    else:
        # Milestone 5: derive Closure Evidence Type + Operational-Assurance
        # Average per row at render time.
        closure_types = filt.get("Closure Evidence", pd.Series(dtype=str)).apply(classify_closure_evidence)
        oaa_pairs = filt.apply(compute_assurance_posture, axis=1)
        oaa_avg = oaa_pairs.apply(lambda p: round(float(p[0]), 1) if not pd.isna(p[0]) else None)
        display = pd.DataFrame({
            "Subclause": filt.get("Subclause", "").astype(str),
            "Finding": filt.get("Finding", "").astype(str).apply(_capa_severity_pill),
            "Action": filt.get("Corrective Action", "").astype(str).apply(lambda x: x[:120] + ("…" if len(x) > 120 else "")),
            "Owner": filt.get("Owner", "").astype(str),
            "Status": filt.get("Status", "").astype(str),
            "Suggested Due Date": filt["Suggested Due Date"].apply(lambda d: d.strftime("%Y-%m-%d") if isinstance(d, date) else "—"),
            "Days Until Due": filt["Days Until Due"].apply(lambda d: d if isinstance(d, int) else "—"),
            "Evidence Required": filt.get("Evidence Required", "").astype(str).apply(lambda x: x[:100] + ("…" if len(x) > 100 else "")),
            "Closure Evidence Type": closure_types.values,
            "Operational-Assurance Average": oaa_avg.values,
        })

        def _style_row(r: pd.Series) -> list[str]:
            styles = [""] * len(r)
            days = r["Days Until Due"]
            if isinstance(days, (int, float)) and days < 0:
                styles = ["color: #c0001a; font-weight: bold"] * len(r)
            return styles

        # Milestone 5: extra column-wise highlighting for the audit-vs-assurance
        # columns.  Yellow on Document-only / Absent in the Closure Evidence Type
        # column; red where Operational-Assurance Average < 1.5; yellow when
        # 1.5 ≤ avg < 2.5.
        def _style_cell(value: object, col_name: str) -> str:
            if col_name == "Closure Evidence Type":
                if value in {"Document-only", "Absent"}:
                    return "background-color: #F4D35E; font-weight: 600;"
            if col_name == "Operational-Assurance Average":
                if value is None or (isinstance(value, float) and pd.isna(value)):
                    return ""
                try:
                    v = float(value)
                except (TypeError, ValueError):
                    return ""
                if v < 1.5:
                    return "background-color: #F08080; font-weight: 700;"
                if v < 2.5:
                    return "background-color: #F4D35E; font-weight: 600;"
            return ""

        def _style_table(df: pd.DataFrame) -> pd.DataFrame:
            return pd.DataFrame(
                {
                    col: [_style_cell(v, col) for v in df[col]]
                    for col in df.columns
                },
                index=df.index,
            )

        try:
            styled = display.style.apply(_style_row, axis=1).apply(_style_table, axis=None)
            st.dataframe(styled, hide_index=True, use_container_width=True, height=420)
        except Exception:
            st.dataframe(display, hide_index=True, use_container_width=True, height=420)

        st.caption(
            "OFI and Conformity entries have no suggested due date. "
            "**Closure Evidence Type** and **Operational-Assurance Average** "
            "are derived columns: yellow cells indicate document-only/absent "
            "closure evidence or partial operational-assurance; red cells "
            "indicate operational-assurance maturity below the threshold for "
            "sustained conformity."
        )

    # ── Downloads ──────────────────────────────────────────────────────
    d1, d2 = st.columns(2)
    date_str = datetime.now(timezone.utc).strftime("%Y%m%d")
    with d1:
        xlsx_bytes = build_capa_register_xlsx(rows, manifest=manifest)
        st.download_button(
            "Download CAPA Register (XLSX)",
            data=xlsx_bytes,
            file_name=f"CEDAR42001_CAPA_Register_{date_str}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )

    with d2:
        filtered_owners = sorted(
            {str(o).strip() for o in filt.get("Owner", pd.Series(dtype=str)).tolist() if str(o).strip()}
        )
        sel_pack_owner = st.selectbox(
            "Select owner",
            ["(choose owner)"] + filtered_owners,
            key="capa_pack_owner",
        )
        pack_disabled = sel_pack_owner == "(choose owner)"
        if not pack_disabled:
            pack_bytes = build_capa_pack_docx(rows, sel_pack_owner, manifest, __version__)
            slug = "".join(ch if ch.isalnum() else "_" for ch in sel_pack_owner).strip("_")[:40] or "unassigned"
            st.download_button(
                f"Download CAPA Pack for {sel_pack_owner}",
                data=pack_bytes,
                file_name=f"CEDAR42001_CAPA_Pack_{slug}_{date_str}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
        else:
            st.button(
                "Download CAPA Pack for ...",
                disabled=True,
                use_container_width=True,
                key="capa_pack_disabled",
            )


# ── Reports tab dispatcher ────────────────────────────────────────────────────

def render_reports_tab() -> None:
    sub_tabs = st.tabs(["Executive Summary", "Auditor Record", "CAPA Register"])
    with sub_tabs[0]:
        render_executive_summary_subtab()
    with sub_tabs[1]:
        render_auditor_record_subtab()
    with sub_tabs[2]:
        render_capa_register_subtab()


# ── Main ───────────────────────────────────────────────────────────────────────

def main() -> None:
    init_state()
    if st.session_state.question_library.empty and not st.session_state.get("review_mode"):
        load_sample_core_table()

    render_sidebar()

    st.title("CEDAR-42001 Assessment Runner")
    st.caption("Control-Evidence Decision and Action Reasoning under ISO/IEC 42001 for AI-CPS assurance.")

    render_review_banner()
    render_conflict_dialog()

    review_mode = bool(st.session_state.get("review_mode"))

    tabs = st.tabs([
        "Assessment",
        "Dashboard",
        "Reports",
        "Core Table",
        "Controls Library",
        "Rules Reference",
        "Export",
    ])
    with tabs[0]:
        if review_mode:
            st.caption(
                "📖 Read-only view — pick any question on the left to inspect its "
                "saved answers. Close the session (banner above) to start new work."
            )
            render_review_browser()
        else:
            render_assessment_tab()
    with tabs[1]:
        render_dashboard_tab()
    with tabs[2]:
        render_reports_tab()
    with tabs[3]:
        render_core_table_tab()
    with tabs[4]:
        render_controls_library_tab()
    with tabs[5]:
        render_rules_tab()
    with tabs[6]:
        render_export_tab()


if __name__ == "__main__":
    main()
