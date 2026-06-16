"""Report generation for CEDAR-42001 (Milestones 4a + 4b).

Milestone 4a — Executive Report
    Builds a 1-2 page DOCX summary intended for management/leadership.  All
    numeric content is rendered as Word tables (no embedded chart images) so the
    file prints cleanly and does not require kaleido or any external assets.

Milestone 4b — Auditor Report + CAPA Register
    Auditor Report: a five-section insight DOCX that diagnoses how the
    assessment was conducted, what patterns the findings reveal, and where
    audit focus should next go.  All pattern narratives are deterministic and
    templated from the SUBCLAUSE_THEMES / GAP_DIMENSION_THEMES mappings below.
    CAPA Register: an XLSX (cover + register + by-owner sheets) and per-owner
    DOCX packs for corrective-action owners.  Suggested due dates are derived
    at report time from severity + saved-at; they are never persisted.
"""

from __future__ import annotations

from datetime import datetime, date, timedelta, timezone
from io import BytesIO
from typing import Any, Iterable

import pandas as pd

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, RGBColor, Cm


# ─────────────────────────────────────────────────────────────────────────
# Methodology constants — these are reviewable artifacts.
#
# Pattern narratives in the Auditor Report read like prose but are produced
# entirely by template lookups against these two dictionaries.  Refining the
# mappings is the way to refine the narratives — no editorial layer.
# ─────────────────────────────────────────────────────────────────────────

SUBCLAUSE_THEMES: dict[str, str] = {
    "4.1": "context and AI-CPS operating-environment scoping",
    "4.2": "interested-party requirements and stakeholder mapping",
    "4.3": "AIMS scope definition",
    "4.4": "AIMS process establishment",
    "5.1": "leadership commitment and accountability",
    "5.2": "AI policy",
    "5.3": "roles, responsibilities, and authorities",
    "6.1": "risk and opportunity planning",
    "6.1.1": "risk and opportunity planning",
    "6.1.2": "AI risk assessment process",
    "6.1.3": "AI risk treatment",
    "6.1.4": "AI system impact assessment",
    "6.2": "AI objectives and planning",
    "6.3": "change planning",
    "7.1": "resource provision",
    "7.2": "competence",
    "7.3": "awareness",
    "7.4": "communication",
    "7.5": "documented information",
    "7.5.1": "documented information",
    "7.5.2": "documented information",
    "7.5.3": "documented information",
    "8.1": "operational planning and control",
    "8.2": "risk treatment implementation",
    "8.3": "impact assessment execution",
    "8.4": "AI system impact assessment execution",
    "9.1": "monitoring, measurement, analysis, and evaluation",
    "9.2": "internal audit",
    "9.3": "management review",
    "9.3.1": "management review",
    "9.3.2": "management review",
    "9.3.3": "management review",
    "10.1": "continual improvement",
    "10.2": "nonconformity and corrective action",
}
"""Coarse subclause → theme mapping used by templated narratives in the
Auditor Report.  Intentionally starter-grade; refine based on assessment
experience.  Reviewable methodology artifact, not internal lookup detail."""


GAP_DIMENSION_THEMES: dict[str, str] = {
    "Control Established?": "formalization of controls — controls are absent or only partially defined",
    "Required Evidence Exists?": "evidence collection and documentation discipline",
    "Implemented?": "operational implementation of established controls",
    "Scope Adequate?": "rollout completeness — controls exist but not at sufficient scope",
    "Systemic Issue?": "systemic process weaknesses",
    "Repeated Issue?": "ineffective prior corrective actions",
}
"""Stage A dimension → theme mapping for the Auditor Report's recurring-gap
narrative.  Reviewable methodology artifact."""


GAP_DIMENSIONS: list[str] = list(GAP_DIMENSION_THEMES.keys())

# Subset of dimensions where "No"/"Partial" actually indicates a gap.
# Systemic Issue? and Repeated Issue? have inverted polarity ("No" is good),
# so they appear in the diagnostic table but are excluded from the
# "most common gap dimension" narrative selection.
POSITIVELY_PHRASED_GAP_DIMENSIONS: list[str] = [
    "Control Established?",
    "Required Evidence Exists?",
    "Implemented?",
    "Scope Adequate?",
]


# CAPA due-date offsets in days, keyed by Finding label.  Critical = 30 day,
# Major = 90 day, Minor = 180 day, OFI/Conformity = no date (recommendation
# only).  Used by compute_suggested_due_date().
SEVERITY_DUE_OFFSETS: dict[str, int | None] = {
    "Critical NC": 30,
    "Critical": 30,
    "Major NC": 90,
    "Minor NC": 180,
    "OFI": None,
    "Conformity": None,
    "Not assessed": None,
}


# Cell shading used by the CAPA Register XLSX severity column.
SEVERITY_FILL_HEX: dict[str, str] = {
    "Critical NC": "C0001A",
    "Critical": "C0001A",
    "Major NC": "F0A04B",
    "Minor NC": "F4D35E",
    "OFI": "9EC5E8",
    "Conformity": "9BD49A",
    "Not assessed": "DDDDDD",
}


IRDMO_NUMERIC = {"Initial": 1, "Repeatable": 2, "Defined": 3, "Managed": 4, "Optimized": 5}
IRDMO_NUMERIC_INV = {v: k for k, v in IRDMO_NUMERIC.items()}

SEVERITY_WEIGHT = {
    "Critical NC": 4,
    "Critical": 4,
    "Major NC": 3,
    "Minor NC": 2,
    "OFI": 1,
    "Conformity": 0,
    "Not assessed": 0,
}

# Plural alias used by the Auditor Report narrative layer (Milestone 4b-fix).
# Same dict; the alias just reads more naturally where multiple weights are
# being looked up.
SEVERITY_WEIGHTS = SEVERITY_WEIGHT


def severity_weighted_score(rows_subset: pd.DataFrame | Iterable[dict]) -> int:
    """Sum severity weights for an arbitrary subset of assessment rows."""
    df = rows_subset if isinstance(rows_subset, pd.DataFrame) else pd.DataFrame(list(rows_subset))
    if df.empty or "Finding" not in df.columns:
        return 0
    return int(df["Finding"].apply(lambda f: SEVERITY_WEIGHTS.get(str(f).strip(), 0)).sum())

HEATMAP_IMPACTS = ["Low", "Medium", "High", "Critical"]
HEATMAP_SAFETY = ["Yes", "No"]

# Five capability dimensions used by the maturity radar.  Each is scored 0-4
# on every assessed row (see cedar_42001/maturity.py SCORE_KEYS).
MATURITY_SCORE_KEYS = [
    "Traceability Score",
    "Operationalization Score",
    "Monitoring Score",
    "Improvement Score",
    "Cross-layer Integration Score",
]
MATURITY_AXIS_LABELS = {
    "Traceability Score": "Traceability",
    "Operationalization Score": "Operationalization",
    "Monitoring Score": "Monitoring",
    "Improvement Score": "Improvement",
    "Cross-layer Integration Score": "Cross-layer Integration",
}


def irdmo_to_numeric(value: Any) -> float | None:
    """Map an IRDMO level name to a 1-5 numeric score, returns None if unknown."""
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    if text in IRDMO_NUMERIC:
        return float(IRDMO_NUMERIC[text])
    if text.title() in IRDMO_NUMERIC:
        return float(IRDMO_NUMERIC[text.title()])
    return None


def _avg_numeric(series: pd.Series) -> float | None:
    nums = [irdmo_to_numeric(v) for v in series.tolist()]
    nums = [n for n in nums if n is not None]
    if not nums:
        return None
    return sum(nums) / len(nums)


def _is_open(status: Any) -> bool:
    text = str(status or "").strip()
    return text == "" or text.lower() != "closed"


def compute_executive_metrics(
    rows: list[dict],
    question_library: pd.DataFrame | None,
) -> dict[str, Any]:
    """Compute every metric the executive report needs.  Pure function — testable."""
    df = pd.DataFrame(rows)
    n_assessed = len(df)
    n_total = len(question_library) if isinstance(question_library, pd.DataFrame) else n_assessed
    n_total = max(n_total, n_assessed)
    pct_coverage = round(100.0 * n_assessed / n_total, 1) if n_total else 0.0

    finding_col = df["Finding"] if "Finding" in df.columns else pd.Series(dtype=str)
    finding_counts = finding_col.value_counts().to_dict()
    n_conform = int(finding_counts.get("Conformity", 0))
    n_minor = int(finding_counts.get("Minor NC", 0))
    n_major = int(finding_counts.get("Major NC", 0))
    n_critical = int(finding_counts.get("Critical NC", 0) + finding_counts.get("Critical", 0))
    n_ofi = int(finding_counts.get("OFI", 0))

    if "Assessor-selected IRDMO" in df.columns:
        avg_maturity = _avg_numeric(df["Assessor-selected IRDMO"])
    else:
        avg_maturity = None
    if "Minimum Target Maturity" in df.columns:
        avg_target = _avg_numeric(df["Minimum Target Maturity"])
    else:
        avg_target = None

    if "Status" in df.columns:
        open_mask = df["Status"].apply(_is_open)
    else:
        open_mask = pd.Series([True] * len(df))
    n_open_capa = int(open_mask.sum())

    pct_conform = round(100.0 * n_conform / n_assessed, 1) if n_assessed else 0.0

    # Severity-weighted scores by Clause and CPS Layer
    def _weight(finding: Any) -> int:
        return SEVERITY_WEIGHT.get(str(finding).strip(), 0)

    if "Finding" in df.columns:
        df = df.copy()
        df["_weight"] = df["Finding"].apply(_weight)
    else:
        df["_weight"] = 0

    def _top5(group_col: str) -> pd.DataFrame:
        if group_col not in df.columns or df.empty:
            return pd.DataFrame(columns=[group_col, "Weighted Score", "Findings Count"])
        agg = (
            df.groupby(group_col)
            .agg(**{
                "Weighted Score": ("_weight", "sum"),
                "Findings Count": ("_weight", "count"),
            })
            .reset_index()
            .sort_values("Weighted Score", ascending=False)
            .head(5)
        )
        return agg

    top_clauses = _top5("Clause")
    top_layers = _top5("CPS Layer")

    # Heatmap: CPS Impact x Safety/Security Critical?, count of non-conformant rows
    nonconform_mask = df.get("Finding", pd.Series(dtype=str)).isin(
        ["Minor NC", "Major NC", "Critical NC", "Critical", "OFI"]
    )
    nc_df = df[nonconform_mask] if "Finding" in df.columns else df.iloc[0:0]
    heatmap = pd.DataFrame(0, index=HEATMAP_IMPACTS, columns=HEATMAP_SAFETY)
    if not nc_df.empty and "CPS Impact" in nc_df.columns and "Safety/Security Critical?" in nc_df.columns:
        for _, r in nc_df.iterrows():
            impact = str(r["CPS Impact"]).strip()
            safety = str(r["Safety/Security Critical?"]).strip()
            if impact in HEATMAP_IMPACTS and safety in HEATMAP_SAFETY:
                heatmap.loc[impact, safety] += 1

    # Open-CAPA distinct owners + open major/critical count
    if "Owner" in df.columns:
        open_owners = df.loc[open_mask, "Owner"].astype(str).str.strip()
        n_open_owners = int(open_owners[open_owners != ""].nunique())
    else:
        n_open_owners = 0
    open_major_critical = int(
        df.loc[open_mask & df.get("Finding", pd.Series(dtype=str)).isin(
            ["Major NC", "Critical NC", "Critical"]
        )].shape[0]
    ) if "Finding" in df.columns else 0

    # Top 5 open CAPAs by severity weight
    if open_mask.any():
        open_df = df[open_mask].copy()
        open_df["_open_weight"] = open_df.get("Finding", pd.Series(dtype=str)).apply(_weight)
        open_df = open_df.sort_values("_open_weight", ascending=False).head(5)
        cols = ["Subclause", "Finding", "Corrective Action", "Owner", "Status"]
        top_open = open_df[[c for c in cols if c in open_df.columns]].copy()
        if "Corrective Action" in top_open.columns:
            top_open["Corrective Action"] = top_open["Corrective Action"].astype(str).apply(
                lambda x: x[:80] + ("…" if len(x) > 80 else "")
            )
    else:
        top_open = pd.DataFrame(columns=["Subclause", "Finding", "Corrective Action", "Owner", "Status"])

    verdict = (
        f"{n_assessed} of {n_total} audit questions assessed ({pct_coverage}% coverage). "
        f"{n_conform} conformant, {n_minor} minor non-conformities, "
        f"{n_major} major non-conformities, {n_critical} critical. "
        f"Average maturity IRDMO "
        f"{(f'{avg_maturity:.1f}' if avg_maturity is not None else 'N/A')} "
        f"against target "
        f"{(f'{avg_target:.1f}' if avg_target is not None else 'N/A')}. "
        f"{n_open_capa} open corrective actions."
    )

    # Capability profile: average of each maturity score dimension (0-4 scale).
    # Used by the in-app radar and the DOCX capability-profile table.
    maturity_profile: dict[str, float | None] = {}
    for key in MATURITY_SCORE_KEYS:
        if key in df.columns and not df.empty:
            numeric = pd.to_numeric(df[key], errors="coerce")
            numeric = numeric.dropna()
            maturity_profile[key] = float(numeric.mean()) if len(numeric) else None
        else:
            maturity_profile[key] = None

    return {
        "n_assessed": n_assessed,
        "n_total": n_total,
        "pct_coverage": pct_coverage,
        "n_conform": n_conform,
        "n_minor": n_minor,
        "n_major": n_major,
        "n_critical": n_critical,
        "n_ofi": n_ofi,
        "avg_maturity": avg_maturity,
        "avg_target": avg_target,
        "pct_conform": pct_conform,
        "n_open_capa": n_open_capa,
        "n_open_owners": n_open_owners,
        "open_major_critical": open_major_critical,
        "top_clauses": top_clauses,
        "top_layers": top_layers,
        "heatmap": heatmap,
        "top_open": top_open,
        "verdict": verdict,
        "maturity_profile": maturity_profile,
    }


# ─────────────────────────────────────────────────────────────────────────
# DOCX builder
# ─────────────────────────────────────────────────────────────────────────

def _shade_cell(cell, fill_hex: str) -> None:
    """Apply a background fill (hex without #) to a python-docx table cell."""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


def _heatmap_color(value: int, max_value: int) -> str:
    """Map a non-conformity count to a red-scale hex fill (lighter -> darker)."""
    if value <= 0:
        return "FFFFFF"
    if max_value <= 0:
        return "FFFFFF"
    ratio = min(1.0, value / max_value)
    # White (FFFFFF) -> deep red (B30000)
    r = 255
    g = int(255 - (255 - 0x00) * ratio)
    b = int(255 - (255 - 0x00) * ratio)
    # Bias toward red end
    return f"FF{g:02X}{b:02X}"


def _set_run_bold(cell, bold: bool = True) -> None:
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.bold = bold


def _write_cell_text(cell, text: str, bold: bool = False, size_pt: float | None = None) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    run = paragraph.add_run(text)
    run.bold = bold
    if size_pt is not None:
        run.font.size = Pt(size_pt)


def _add_header_row(table, labels: list[str], shade_hex: str = "1F3A5F", font_color_white: bool = True) -> None:
    header_cells = table.rows[0].cells
    for i, label in enumerate(labels):
        _write_cell_text(header_cells[i], label, bold=True, size_pt=10)
        _shade_cell(header_cells[i], shade_hex)
        if font_color_white:
            for paragraph in header_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def build_executive_report_docx(
    rows: list[dict],
    manifest: dict | None,
    question_library: pd.DataFrame,
    app_version: str,
) -> bytes:
    """Build the executive-summary DOCX and return its raw bytes."""
    from .reporting_insights import compute_compliance_assurance_matrix

    metrics = compute_executive_metrics(rows, question_library)
    # Milestone 5: compliance/assurance matrix surfaces the audit-vs-assurance
    # gap in the headline verdict + a new posture tile.
    matrix_data = compute_compliance_assurance_matrix(_rows_to_df(rows))
    n_compliant_unassured = int(matrix_data.get("n_compliant_unassured", 0))
    n_conformity_assessed = int(matrix_data.get("n_conformity_assessed", 0))
    n_conformity_with_high_assurance = int(matrix_data.get("n_conformity_with_high_assurance", 0))

    document = Document()

    # Tighten page margins so the report fits on 1-2 pages
    for section in document.sections:
        section.top_margin = Cm(1.6)
        section.bottom_margin = Cm(1.6)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)

    # ── 1. Title block ───────────────────────────────────────────────────
    title = document.add_heading("CEDAR-42001 Assessment — Executive Summary", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    subtitle = document.add_paragraph()
    sub_run = subtitle.add_run("AI Management System Audit · ISO/IEC 42001 framework")
    sub_run.italic = True
    sub_run.font.size = Pt(10)
    gen_p = document.add_paragraph()
    gen_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    gen_run = gen_p.add_run(f"Generated: {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}")
    gen_run.font.size = Pt(9)

    # ── 2. Scope line ────────────────────────────────────────────────────
    core_src = (manifest or {}).get("core_table_source", "") or "(unknown core table)"
    cl_src = (manifest or {}).get("controls_library_source", "") or "(unknown controls library)"
    scope_p = document.add_paragraph()
    scope_p.add_run(f"Source: {core_src}. Controls Library: {cl_src}. ").italic = True
    scope_p.add_run(
        f"{metrics['n_assessed']} of {metrics['n_total']} questions assessed."
    ).italic = True

    # ── 3. Verdict paragraph (shaded one-cell table for emphasis) ────────
    # Milestone 5: append a sentence about compliant-but-unassured findings.
    verdict_text = metrics["verdict"]
    if n_compliant_unassured > 0:
        verdict_text = (
            verdict_text
            + f" {n_compliant_unassured} of {n_conformity_assessed} conformity findings "
            "have operational-assurance maturity below threshold — controls that "
            "pass the audit but lack the monitoring and improvement maturity for "
            "sustained conformity."
        )
    verdict_tbl = document.add_table(rows=1, cols=1)
    verdict_tbl.autofit = True
    vcell = verdict_tbl.rows[0].cells[0]
    _write_cell_text(vcell, verdict_text, bold=True, size_pt=11)
    _shade_cell(vcell, "F2EEDD")
    vcell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    document.add_paragraph()  # spacer

    # ── 4. Posture metrics table (Milestone 5: 5 tiles) ──────────────────
    document.add_heading("Posture", level=2)
    tile_tbl = document.add_table(rows=2, cols=5)
    tile_tbl.style = "Table Grid"
    _add_header_row(tile_tbl, [
        "Conformity rate", "Avg maturity (target)", "Open CAPAs", "Coverage", "Assured Conformity",
    ])

    avg_mat = metrics["avg_maturity"]
    avg_tgt = metrics["avg_target"]
    mat_str = (
        f"{avg_mat:.1f} ({avg_tgt:.1f})" if avg_mat is not None and avg_tgt is not None
        else (f"{avg_mat:.1f}" if avg_mat is not None else "N/A")
    )
    if n_conformity_assessed > 0:
        assured_pct = round(100.0 * n_conformity_with_high_assurance / n_conformity_assessed, 1)
        assured_str = f"{assured_pct}%"
    else:
        assured_str = "—"
    tile_values = [
        f"{metrics['pct_conform']}%",
        mat_str,
        f"{metrics['n_open_capa']}",
        f"{metrics['pct_coverage']}%",
        assured_str,
    ]
    for i, val in enumerate(tile_values):
        _write_cell_text(tile_tbl.rows[1].cells[i], val, bold=True, size_pt=12)

    document.add_paragraph()  # spacer

    # ── 5. Top weaknesses (side-by-side via 2-col outer table) ───────────
    document.add_heading("Top weaknesses", level=2)
    outer = document.add_table(rows=1, cols=2)
    outer.autofit = True

    def _fill_top_weakness(host_cell, title: str, frame: pd.DataFrame, name_col: str) -> None:
        host_cell.text = ""
        p = host_cell.paragraphs[0]
        run = p.add_run(title)
        run.bold = True
        run.font.size = Pt(11)
        inner = host_cell.add_table(rows=1, cols=3)
        inner.style = "Table Grid"
        _add_header_row(inner, [name_col, "Weighted", "Findings"], shade_hex="2A4D74")
        if frame is None or frame.empty:
            row = inner.add_row().cells
            _write_cell_text(row[0], "(no data)", size_pt=9)
            _write_cell_text(row[1], "0", size_pt=9)
            _write_cell_text(row[2], "0", size_pt=9)
        else:
            for _, r in frame.iterrows():
                row = inner.add_row().cells
                _write_cell_text(row[0], str(r[name_col]), size_pt=9)
                _write_cell_text(row[1], str(int(r["Weighted Score"])), size_pt=9)
                _write_cell_text(row[2], str(int(r["Findings Count"])), size_pt=9)

    _fill_top_weakness(outer.rows[0].cells[0], "Top 5 Clauses", metrics["top_clauses"], "Clause")
    _fill_top_weakness(outer.rows[0].cells[1], "Top 5 CPS Layers", metrics["top_layers"], "CPS Layer")

    cap_p = document.add_paragraph()
    cap_run = cap_p.add_run("Severity-weighted: Critical=4, Major=3, Minor=2, OFI=1, Conformity=0.")
    cap_run.italic = True
    cap_run.font.size = Pt(8)

    # ── 6. Risk heatmap ─────────────────────────────────────────────────
    document.add_heading("Risk heatmap (non-conformant findings)", level=2)
    heat = metrics["heatmap"]
    max_val = int(heat.values.max()) if heat.size else 0
    heat_tbl = document.add_table(rows=heat.shape[0] + 1, cols=heat.shape[1] + 1)
    heat_tbl.style = "Table Grid"
    # Header row
    _write_cell_text(heat_tbl.rows[0].cells[0], "CPS Impact \\ Safety", bold=True, size_pt=9)
    _shade_cell(heat_tbl.rows[0].cells[0], "1F3A5F")
    for paragraph in heat_tbl.rows[0].cells[0].paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for j, safety in enumerate(heat.columns, start=1):
        _write_cell_text(heat_tbl.rows[0].cells[j], f"Safety: {safety}", bold=True, size_pt=9)
        _shade_cell(heat_tbl.rows[0].cells[j], "1F3A5F")
        for paragraph in heat_tbl.rows[0].cells[j].paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    # Data rows
    for i, impact in enumerate(heat.index, start=1):
        _write_cell_text(heat_tbl.rows[i].cells[0], impact, bold=True, size_pt=9)
        for j, safety in enumerate(heat.columns, start=1):
            v = int(heat.loc[impact, safety])
            _write_cell_text(heat_tbl.rows[i].cells[j], str(v), bold=(v > 0), size_pt=10)
            _shade_cell(heat_tbl.rows[i].cells[j], _heatmap_color(v, max_val))

    if max_val == 0:
        cap2 = document.add_paragraph()
        cap2_run = cap2.add_run("No non-conformant findings in current data.")
        cap2_run.italic = True
        cap2_run.font.size = Pt(8)

    # ── 6b. Capability profile (radar data as table) ────────────────────
    profile = metrics.get("maturity_profile") or {}
    if profile and any(v is not None for v in profile.values()):
        document.add_heading("Capability profile (0–4 average score)", level=2)
        cap_tbl = document.add_table(rows=len(MATURITY_SCORE_KEYS) + 1, cols=2)
        cap_tbl.style = "Table Grid"
        _add_header_row(cap_tbl, ["Dimension", "Average"], shade_hex="2A4D74")
        for i, key in enumerate(MATURITY_SCORE_KEYS, start=1):
            value = profile.get(key)
            cells = cap_tbl.rows[i].cells
            _write_cell_text(cells[0], MATURITY_AXIS_LABELS.get(key, key), size_pt=9)
            value_text = f"{value:.2f}" if value is not None else "N/A"
            _write_cell_text(cells[1], value_text, bold=True, size_pt=9)
        cap_note = document.add_paragraph()
        cap_note_run = cap_note.add_run(
            "Lower-scoring dimensions are typically the cheapest place to lift overall maturity."
        )
        cap_note_run.italic = True
        cap_note_run.font.size = Pt(8)

    # ── 7. Open actions table ───────────────────────────────────────────
    document.add_heading("Open corrective actions", level=2)
    metrics_p = document.add_paragraph()
    metrics_p.add_run(
        f"Total open CAPAs: {metrics['n_open_capa']}  ·  "
        f"Owners with open CAPAs: {metrics['n_open_owners']}  ·  "
        f"Open Major / Critical: {metrics['open_major_critical']}"
    ).font.size = Pt(10)

    top_open = metrics["top_open"]
    cols = ["Subclause", "Finding", "Corrective Action", "Owner", "Status"]
    open_tbl = document.add_table(rows=1, cols=len(cols))
    open_tbl.style = "Table Grid"
    _add_header_row(open_tbl, cols, shade_hex="2A4D74")
    if top_open.empty:
        row = open_tbl.add_row().cells
        _write_cell_text(row[0], "(no open corrective actions)", size_pt=9)
        for k in range(1, len(cols)):
            _write_cell_text(row[k], "—", size_pt=9)
    else:
        for _, r in top_open.iterrows():
            row = open_tbl.add_row().cells
            for k, col in enumerate(cols):
                _write_cell_text(row[k], str(r.get(col, "")) if col in top_open.columns else "—", size_pt=9)

    # ── 8. Footer ───────────────────────────────────────────────────────
    document.add_paragraph()
    session_id = (manifest or {}).get("session_id", "") or "in-progress"
    footer_p = document.add_paragraph()
    footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer_run = footer_p.add_run(
        f"Generated by CEDAR-42001 Assessment Runner v{app_version} · session_id {session_id}"
    )
    footer_run.italic = True
    footer_run.font.size = Pt(8)
    footer_run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    # Stream to bytes
    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


# =========================================================================
# Milestone 4b — Auditor Report diagnostics
# =========================================================================

_FALLBACK_MARKERS = {"", "none", "fallback", "n/a"}


def _is_fallback(value: Any) -> bool:
    return str(value or "").strip().casefold() in _FALLBACK_MARKERS


def _rows_to_df(rows: Iterable[dict]) -> pd.DataFrame:
    if isinstance(rows, pd.DataFrame):
        return rows.copy()
    return pd.DataFrame(list(rows))


def _severity_weight(finding: Any) -> int:
    return SEVERITY_WEIGHT.get(str(finding).strip(), 0)


def compute_rule_firing_distribution(rows_df: pd.DataFrame) -> pd.DataFrame:
    """Return rule-firing distribution sorted descending by Times Fired."""
    if rows_df.empty or "Matched Finding Rule ID" not in rows_df.columns:
        return pd.DataFrame(columns=["Matched Finding Rule ID", "Times Fired", "Subclauses (count)", "Subclauses (list)"])
    work = rows_df.copy()
    work["_rule"] = work["Matched Finding Rule ID"].apply(
        lambda v: "(fallback)" if _is_fallback(v) else str(v).strip()
    )
    grouped = work.groupby("_rule")
    out_rows = []
    for rule, group in grouped:
        subclauses = sorted({str(s).strip() for s in group.get("Subclause", []) if str(s).strip()})
        if len(subclauses) > 5:
            sub_list = ", ".join(subclauses[:5]) + f", … and {len(subclauses) - 5} more"
        else:
            sub_list = ", ".join(subclauses)
        out_rows.append({
            "Matched Finding Rule ID": rule,
            "Times Fired": int(len(group)),
            "Subclauses (count)": int(len(subclauses)),
            "Subclauses (list)": sub_list,
        })
    return pd.DataFrame(out_rows).sort_values("Times Fired", ascending=False).reset_index(drop=True)


def compute_fallback_rates(rows_df: pd.DataFrame) -> pd.DataFrame:
    """Per-engine-layer fallback rate (rows with empty/fallback rule ID)."""
    layers = [
        ("Finding rule", "Matched Finding Rule ID"),
        ("Maturity rule", "Matched Maturity Rule ID"),
        ("Target rule", "Matched Target Rule ID"),
        ("Action template", "Matched Action Template ID"),
    ]
    n = len(rows_df) if not rows_df.empty else 0
    out: list[dict[str, Any]] = []
    for label, col in layers:
        if col in rows_df.columns and n:
            fallback_count = int(rows_df[col].apply(_is_fallback).sum())
        else:
            fallback_count = n  # column missing → 100% fallback
        rate = round(100.0 * fallback_count / n, 1) if n else 0.0
        out.append({
            "Engine Layer": label,
            "Rows With Fallback": fallback_count,
            "Fallback Rate (%)": rate,
        })
    return pd.DataFrame(out)


def fallback_subclauses(rows_df: pd.DataFrame, column: str, top_n: int = 3) -> list[str]:
    """Return up to top_n subclauses with the most fallbacks on the given column."""
    if rows_df.empty or column not in rows_df.columns or "Subclause" not in rows_df.columns:
        return []
    mask = rows_df[column].apply(_is_fallback)
    if not mask.any():
        return []
    counts = (
        rows_df.loc[mask, "Subclause"].astype(str).str.strip().value_counts().head(top_n)
    )
    return [s for s in counts.index.tolist() if s]


def compute_override_summary(rows_df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Return maturity-override and CPS-layer-override tables."""
    if rows_df.empty:
        return {
            "maturity_overrides": pd.DataFrame(
                columns=["Subclause", "Suggested IRDMO", "Assessor IRDMO", "Override Rationale"]
            ),
            "cps_overrides": pd.DataFrame(
                columns=["Subclause", "CPS Layer", "Binding Source", "Note"]
            ),
        }

    work = rows_df.copy()
    if {"Suggested IRDMO", "Assessor-selected IRDMO"}.issubset(work.columns):
        mask = work["Suggested IRDMO"].astype(str).str.strip() != work["Assessor-selected IRDMO"].astype(str).str.strip()
        mat = work[mask].copy()
        mat = mat[[c for c in ["Subclause", "Suggested IRDMO", "Assessor-selected IRDMO", "Maturity Override Rationale"] if c in mat.columns]]
        mat = mat.rename(columns={
            "Assessor-selected IRDMO": "Assessor IRDMO",
            "Maturity Override Rationale": "Override Rationale",
        })
        if "Override Rationale" in mat.columns:
            mat["Override Rationale"] = mat["Override Rationale"].astype(str).apply(
                lambda x: x[:100] + ("…" if len(x) > 100 else "")
            )
    else:
        mat = pd.DataFrame(columns=["Subclause", "Suggested IRDMO", "Assessor IRDMO", "Override Rationale"])

    # CPS layer manual overrides — column "CPS Binding Source" does not yet
    # exist in ASSESSMENT_COLUMNS; render empty table when absent.
    if "CPS Binding Source" in work.columns:
        cps_mask = work["CPS Binding Source"].astype(str).str.strip().str.casefold() == "manual override"
        cps = work[cps_mask].copy()
        cps = cps[[c for c in ["Subclause", "CPS Layer", "CPS Binding Source"] if c in cps.columns]]
        cps = cps.rename(columns={"CPS Binding Source": "Binding Source"})
        cps["Note"] = ""
    else:
        cps = pd.DataFrame(columns=["Subclause", "CPS Layer", "Binding Source", "Note"])

    return {"maturity_overrides": mat.reset_index(drop=True), "cps_overrides": cps.reset_index(drop=True)}


def compute_coverage_gaps(rows_df: pd.DataFrame, question_library: pd.DataFrame) -> dict[str, Any]:
    """Return unassessed questions grouped by clause + total counts."""
    if not isinstance(question_library, pd.DataFrame) or question_library.empty:
        return {"by_clause": {}, "n_unassessed": 0, "n_total": len(rows_df)}
    assessed_qids = set()
    if not rows_df.empty and "Question ID" in rows_df.columns:
        assessed_qids = {str(q).strip() for q in rows_df["Question ID"].tolist() if str(q).strip()}
    by_clause: dict[str, list[tuple[str, str]]] = {}
    n_unassessed = 0
    n_total = 0
    for _, q in question_library.iterrows():
        qid = str(q.get("Question ID", "")).strip()
        if not qid:
            continue
        n_total += 1
        if qid in assessed_qids:
            continue
        clause = str(q.get("Clause", "")).strip() or "(no clause)"
        audit_q = str(q.get("Audit Question", "")).strip()
        if len(audit_q) > 80:
            audit_q = audit_q[:77] + "…"
        by_clause.setdefault(clause, []).append((qid, audit_q))
        n_unassessed += 1
    return {"by_clause": by_clause, "n_unassessed": n_unassessed, "n_total": n_total}


def _findings_breakdown(group: pd.DataFrame) -> dict[str, int]:
    counts = group.get("Finding", pd.Series(dtype=str)).value_counts().to_dict()
    return {
        "Total": int(len(group)),
        "Major NC": int(counts.get("Major NC", 0)) + int(counts.get("Major", 0)),
        "Minor NC": int(counts.get("Minor NC", 0)) + int(counts.get("Minor", 0)),
        "OFI": int(counts.get("OFI", 0)),
        "Conformity": int(counts.get("Conformity", 0)),
        "Critical NC": int(counts.get("Critical NC", 0)) + int(counts.get("Critical", 0)),
    }


def _grouped_findings(rows_df: pd.DataFrame, group_col: str) -> pd.DataFrame:
    cols = ["Group", "Total Findings", "Major NC", "Minor NC", "OFI", "Conformity", "Severity-Weighted Score"]
    if rows_df.empty or group_col not in rows_df.columns:
        return pd.DataFrame(columns=cols)
    out = []
    for value, group in rows_df.groupby(group_col, dropna=False):
        breakdown = _findings_breakdown(group)
        weighted = sum(_severity_weight(f) for f in group.get("Finding", []))
        out.append({
            "Group": str(value).strip() or "(unset)",
            "Total Findings": breakdown["Total"],
            "Major NC": breakdown["Major NC"] + breakdown["Critical NC"],
            "Minor NC": breakdown["Minor NC"],
            "OFI": breakdown["OFI"],
            "Conformity": breakdown["Conformity"],
            "Severity-Weighted Score": int(weighted),
        })
    return pd.DataFrame(out).sort_values("Severity-Weighted Score", ascending=False).reset_index(drop=True)


def compute_findings_by_clause(rows_df: pd.DataFrame) -> pd.DataFrame:
    df = _grouped_findings(rows_df, "Clause")
    return df.rename(columns={"Group": "Clause"}) if not df.empty else df.rename(columns={"Group": "Clause"})


def compute_findings_by_cps_layer(rows_df: pd.DataFrame) -> pd.DataFrame:
    df = _grouped_findings(rows_df, "CPS Layer")
    return df.rename(columns={"Group": "CPS Layer"}) if not df.empty else df.rename(columns={"Group": "CPS Layer"})


def compute_gap_dimension_counts(rows_df: pd.DataFrame) -> pd.DataFrame:
    """Count No/Partial/Yes for each Stage A dimension across all rows."""
    cols = ["Dimension", "No", "Partial", "Yes", "% No-or-Partial"]
    if rows_df.empty:
        return pd.DataFrame(columns=cols)
    n = len(rows_df)
    out = []
    for dim in GAP_DIMENSIONS:
        if dim not in rows_df.columns:
            out.append({"Dimension": dim, "No": 0, "Partial": 0, "Yes": 0, "% No-or-Partial": 0.0})
            continue
        col = rows_df[dim].astype(str).str.strip()
        counts = col.value_counts().to_dict()
        no_count = int(counts.get("No", 0))
        partial_count = int(counts.get("Partial", 0))
        yes_count = int(counts.get("Yes", 0))
        pct = round(100.0 * (no_count + partial_count) / n, 1) if n else 0.0
        out.append({
            "Dimension": dim,
            "No": no_count,
            "Partial": partial_count,
            "Yes": yes_count,
            "% No-or-Partial": pct,
        })
    return pd.DataFrame(out)


def compute_risk_posture(rows_df: pd.DataFrame) -> dict[str, Any]:
    """Heatmap + counts focused on the High-Impact / Safety-Critical quadrant."""
    heatmap = pd.DataFrame(0, index=HEATMAP_IMPACTS, columns=HEATMAP_SAFETY)
    if rows_df.empty or "Finding" not in rows_df.columns:
        return {"heatmap": heatmap, "high_safety_count": 0, "high_safety_major_critical": 0, "high_safety_subclauses": []}
    nc_mask = rows_df["Finding"].isin(["Minor NC", "Major NC", "Critical NC", "Critical", "OFI"])
    nc = rows_df[nc_mask].copy()
    if not nc.empty and "CPS Impact" in nc.columns and "Safety/Security Critical?" in nc.columns:
        for _, r in nc.iterrows():
            impact = str(r["CPS Impact"]).strip()
            safety = str(r["Safety/Security Critical?"]).strip()
            if impact in HEATMAP_IMPACTS and safety in HEATMAP_SAFETY:
                heatmap.loc[impact, safety] += 1
    high_safety = (
        nc[(nc.get("CPS Impact", pd.Series(dtype=str)).astype(str).str.strip().isin(["High", "Critical"]))
            & (nc.get("Safety/Security Critical?", pd.Series(dtype=str)).astype(str).str.strip() == "Yes")]
        if not nc.empty else nc
    )
    n_quadrant = int(len(high_safety))
    n_major_or_critical = 0
    subclauses: list[str] = []
    if n_quadrant:
        sev_mask = high_safety["Finding"].isin(["Major NC", "Critical NC", "Critical"])
        n_major_or_critical = int(sev_mask.sum())
        subclauses = sorted({str(s).strip() for s in high_safety.get("Subclause", []) if str(s).strip()})
    return {
        "heatmap": heatmap,
        "high_safety_count": n_quadrant,
        "high_safety_major_critical": n_major_or_critical,
        "high_safety_subclauses": subclauses,
    }


# ─────────────────────────────────────────────────────────────────────────
# Pattern-sentence generators (deterministic templated narratives)
# ─────────────────────────────────────────────────────────────────────────

def _subclause_theme(subclause: str) -> str:
    key = str(subclause).strip()
    if key in SUBCLAUSE_THEMES:
        return SUBCLAUSE_THEMES[key]
    # Try parent prefix (e.g. "9.3.2" -> "9.3" -> "9")
    parts = key.split(".")
    while len(parts) > 1:
        parts = parts[:-1]
        prefix = ".".join(parts)
        if prefix in SUBCLAUSE_THEMES:
            return SUBCLAUSE_THEMES[prefix]
    return "(no theme mapped)"


def generate_clause_pattern_sentence(clause: Any, findings_df: pd.DataFrame) -> str:
    """Return a templated narrative for the worst-clause findings."""
    if findings_df.empty:
        return "No findings recorded in this clause."
    n = len(findings_df)
    if "Subclause" not in findings_df.columns:
        return "Findings recorded but subclause attribution unavailable."
    sub_counts = findings_df["Subclause"].astype(str).str.strip().value_counts()
    top_sub = sub_counts.index[0]
    top_share = sub_counts.iloc[0] / n
    distinct = sub_counts[sub_counts > 0].count()

    if top_share >= 0.7:
        pct = round(top_share * 100)
        return (
            f"{pct}% of these cluster in subclause {top_sub} "
            f"({_subclause_theme(top_sub)}) — pattern suggests a focused root cause."
        )
    if distinct >= 4:
        return (
            f"Findings are spread across {int(distinct)} subclauses with no "
            "dominant cluster — suggests systemic rather than localized weakness."
        )
    top_two = sub_counts.head(2).index.tolist()
    themes = ", ".join(f"{s} ({_subclause_theme(s)})" for s in top_two)
    return f"Findings cluster in {' and '.join(top_two)}, primarily concerning {themes}."


def generate_cps_layer_pattern_sentence(rows_df: pd.DataFrame) -> str:
    """Return a templated narrative for layer-distribution patterns."""
    if rows_df.empty or "CPS Layer" not in rows_df.columns or "Finding" not in rows_df.columns:
        return "CPS-layer breakdown is not informative in this session because layer attribution is not available."
    nc_mask = rows_df["Finding"].isin(["Minor NC", "Major NC", "Critical NC", "Critical", "OFI"])
    nc = rows_df[nc_mask]
    if nc.empty:
        return "No non-conformant findings to analyze by layer."
    layer_counts = nc["CPS Layer"].astype(str).str.strip().value_counts()
    layers = [layer for layer in layer_counts.index.tolist() if layer]
    if not layers:
        return "CPS-layer breakdown is not informative in this session because layer attribution is missing."
    top_layer = layers[0]
    top_share = layer_counts.iloc[0] / len(nc)
    # If everything is Cross-layer or Unbound, narrative degrades gracefully.
    if top_share >= 0.9 and top_layer.lower() in {"cross-layer", "unbound", "g - governance / aims layer"}:
        return (
            f"CPS-layer breakdown is not informative in this session: "
            f"{round(top_share * 100)}% of non-conformant findings map to {top_layer}. "
            "See CPS-binding milestone."
        )
    if top_share >= 0.5:
        return (
            f"{round(top_share * 100)}% of non-conformant findings concentrate in the "
            f"{top_layer} layer — operational posture is weakest at this layer."
        )
    top3 = layers[:3]
    return (
        f"Non-conformant findings are distributed across {', '.join(top3)} "
        "with no single weak point."
    )


# ─────────────────────────────────────────────────────────────────────────
# Recommended audit focus areas
# ─────────────────────────────────────────────────────────────────────────

def _open_capa_mask(df: pd.DataFrame) -> pd.Series:
    if "Status" not in df.columns:
        return pd.Series([True] * len(df), index=df.index)
    return df["Status"].apply(_is_open)


def generate_focus_areas(
    rows_df: pd.DataFrame,
    question_library: pd.DataFrame | None = None,
    insights: Any = None,
    matrix_data: dict | None = None,
) -> list[str]:
    """Return up to 7 templated audit-focus recommendations.

    Rule order (Milestone 5):
      0.  Continuous-mitigation — ≥COMPLIANT_UNASSURED_MIN_FOR_FOCUS_AREA
          compliant-but-unassured rows in the compliance/assurance matrix
      0b. Acute risk — ≥FULLY_EXPOSED_MIN_FOR_FOCUS_AREA fully-exposed rows
          (Major NC + Low assurance)
      1.  Clause priority (severity-weighted score ≥10 OR ≥2 Major NCs)
      2.  Layer-level severity (worst layer with score ≥10) — fires once
      3.  Operational-assurance gap cluster (preferred wording when set)
          otherwise the legacy IRDMO-level maturity_gap_cluster narrative
      4.  Rulebook gaps (action template OR finding rule fallback present)
      5.  Owner workload — suppressed if single_owner_artifact is flagged
      6.  Rule concentration (>80% on a single rule)
      7.  Padding sentence if fewer than 3 items fire.
    """
    items: list[str] = []
    if rows_df is None or rows_df.empty:
        return ["Maintain current assessment cadence; no immediate audit deep-dive areas identified."]

    # Lazy import to avoid a circular dependency at module load time.
    from .reporting_insights import (
        CLAUSE_DOMINANCE_MIN_SEVERITY,
        COMPLIANT_UNASSURED_MIN_FOR_FOCUS_AREA,
        FULLY_EXPOSED_MIN_FOR_FOCUS_AREA,
        SINGLE_OWNER_THRESHOLD,
        compute_compliance_assurance_matrix,
        extract_insights,
    )

    if insights is None:
        insights = extract_insights(rows_df, question_library)
    if matrix_data is None:
        matrix_data = compute_compliance_assurance_matrix(rows_df)

    # ── Rule 0: continuous-mitigation priority (compliant but unassured) ─
    n_compliant_unassured = int(matrix_data.get("n_compliant_unassured", 0))
    if n_compliant_unassured >= COMPLIANT_UNASSURED_MIN_FOR_FOCUS_AREA:
        items.append(
            f"Continuous-mitigation priority — {n_compliant_unassured} controls "
            "conform to the standard but have operational-assurance maturity "
            "below the threshold for sustained conformity. These are not "
            "currently failing; without monitoring and improvement uplift "
            "they are likely to fail. See Section 2.5."
        )

    # ── Rule 0b: acute risk (fully exposed Major NCs) ────────────────────
    n_fully_exposed = int(matrix_data.get("n_fully_exposed", 0))
    if n_fully_exposed >= FULLY_EXPOSED_MIN_FOR_FOCUS_AREA:
        items.append(
            f"Acute risk — {n_fully_exposed} Major non-conformities have low "
            "operational-assurance maturity, meaning the organization neither "
            "passed the audit nor has the monitoring machinery to detect "
            "future occurrences. Immediate compounded remediation: address "
            "the non-conformity AND uplift Monitoring/Improvement maturity "
            "for these controls."
        )

    # ── Rule 1: clause priority (severity-weighted) ───────────────────
    if "Clause" in rows_df.columns and "Finding" in rows_df.columns:
        work = rows_df.copy()
        work["_w"] = work["Finding"].apply(lambda f: SEVERITY_WEIGHTS.get(str(f).strip(), 0))
        weighted = work.groupby("Clause")["_w"].sum().sort_values(ascending=False)
        severe_per_clause = work[work["Finding"].apply(_is_severe := lambda f: str(f).strip() in {"Major NC", "Critical NC", "Critical"})]
        severe_counts = severe_per_clause.groupby("Clause").size() if not severe_per_clause.empty else pd.Series(dtype=int)
        total_per_clause = work.groupby("Clause").size()
        seen_clauses: set[str] = set()
        for clause, score in weighted.items():
            if score < CLAUSE_DOMINANCE_MIN_SEVERITY and int(severe_counts.get(clause, 0)) < 2:
                continue
            n_severe = int(severe_counts.get(clause, 0))
            total = int(total_per_clause.get(clause, 0))
            pct = round(100 * n_severe / total) if total else 0
            seen_clauses.add(str(clause))
            items.append(
                f"Deep-dive Clause {clause} — severity-weighted score {int(score)} "
                f"from {n_severe} Major/Critical NCs ({pct}% of clause findings). See Section 3.1."
            )
            if len(items) >= 7:
                return items[:7]

    # ── Rule 2: layer-level severity (single item) ────────────────────
    wl = getattr(insights, "worst_layer_with_severity", None)
    if wl and wl.get("weighted_score", 0) >= CLAUSE_DOMINANCE_MIN_SEVERITY:
        items.append(
            f"Layer-level remediation for {wl['layer']} — {wl['weighted_score']} "
            f"severity-weighted score from {wl.get('major_count', 0)} Major and "
            f"{wl.get('high_impact_count', 0)} High-Impact findings. See Section 3.2."
        )
        if len(items) >= 7:
            return items[:7]

    # ── Rule 3: cluster narrative — prefer the operational-assurance gap
    # cluster (Monitoring + Improvement) when set; otherwise fall back to
    # the IRDMO-level maturity_gap_cluster narrative.
    op_cluster = getattr(insights, "operational_assurance_gap_cluster", None)
    cluster = getattr(insights, "maturity_gap_cluster", None)
    if op_cluster:
        qids = op_cluster.get("question_ids", [])
        if len(qids) <= 4:
            qid_text = ", ".join(qids)
        else:
            qid_text = ", ".join(qids[:4]) + f" and {len(qids) - 4} more"
        items.append(
            f"Operational-assurance gap cluster in Clause {op_cluster['clause']} — "
            f"{op_cluster['n']} questions ({qid_text}) have Monitoring + "
            f"Improvement scores below {op_cluster['threshold']}. Even where "
            "Stage A conformity is met, these controls lack the continuous-"
            "mitigation backbone. See Section 2.5."
        )
        if len(items) >= 7:
            return items[:7]
    elif cluster:
        qids = cluster.get("question_ids", [])
        if len(qids) <= 4:
            qid_text = ", ".join(qids)
        else:
            qid_text = ", ".join(qids[:4]) + f" and {len(qids) - 4} more"
        items.append(
            f"Maturity gap cluster in Clause {cluster['clause']} — "
            f"{cluster['n']} questions ({qid_text}) at IRDMO "
            f"{cluster['current']} against target {cluster['target']}. "
            "Treat as a single phenomenon for remediation planning."
        )
        if len(items) >= 7:
            return items[:7]

    # ── Rule 4: rulebook gaps (action template OR finding rule fallback) ─
    seen_rulebook_subs: set[str] = set()
    if "Subclause" in rows_df.columns:
        for layer_name, col in [
            ("Action Template", "Matched Action Template ID"),
            ("Finding Rule", "Matched Finding Rule ID"),
        ]:
            if col not in rows_df.columns:
                continue
            mask = rows_df[col].apply(_is_fallback)
            if not mask.any():
                continue
            sub_counts = rows_df.loc[mask, "Subclause"].astype(str).str.strip().value_counts()
            for sc, n in sub_counts.items():
                if not sc or sc in seen_rulebook_subs:
                    continue
                seen_rulebook_subs.add(sc)
                items.append(
                    f"Investigate rulebook gap for subclause {sc} — {layer_name} "
                    f"fallback occurred on {int(n)} rows. See Section 2.2."
                )
                if len(items) >= 7:
                    return items[:7]

    # ── Rule 5: owner workload — suppressed if single-owner artifact ──
    if "Owner" in rows_df.columns and getattr(insights, "single_owner_artifact", None) is None:
        open_mask = _open_capa_mask(rows_df)
        open_rows = rows_df[open_mask]
        if not open_rows.empty:
            owner_counts = (
                open_rows["Owner"].astype(str).str.strip()
                .replace({"": pd.NA}).dropna().value_counts()
            )
            total_open = int(open_mask.sum())
            for owner, n in owner_counts.items():
                if n < 3:
                    continue
                if total_open and n / total_open >= SINGLE_OWNER_THRESHOLD:
                    continue
                n_sc = int(open_rows.loc[
                    open_rows["Owner"].astype(str).str.strip() == owner, "Subclause"
                ].nunique()) if "Subclause" in open_rows.columns else 0
                items.append(
                    f"Review workload for {owner} — {int(n)} open corrective actions "
                    f"across {n_sc} subclauses."
                )
                if len(items) >= 7:
                    return items[:7]

    # ── Rule 6: rule concentration (>80% on one rule) ────────────────
    sfd = getattr(insights, "sparse_finding_distribution", None)
    if sfd:
        items.append(
            f"Rulebook concentration — {sfd['rule_id']} fired on "
            f"{sfd['pct']}% of rows; review for over-breadth."
        )
        if len(items) >= 7:
            return items[:7]

    if len(items) < 3:
        items.append(
            "Maintain current assessment cadence; no immediate audit deep-dive areas identified."
        )
    return items[:7]


# =========================================================================
# Milestone 4b — CAPA Register helpers
# =========================================================================

def _coerce_saved_at(manifest: dict | None) -> datetime | None:
    if not manifest:
        return None
    raw = manifest.get("saved_at_utc")
    if not raw:
        return None
    try:
        # Handle "2026-05-23T12:34:56+00:00" or trailing "Z"
        text = str(raw).strip().replace("Z", "+00:00")
        return datetime.fromisoformat(text)
    except (TypeError, ValueError):
        return None


def compute_suggested_due_date(finding: Any, saved_at: datetime | None) -> date | None:
    """Suggested CAPA due date = saved_at + severity offset.  None for OFI/Conformity."""
    base = saved_at.date() if saved_at else date.today()
    days = SEVERITY_DUE_OFFSETS.get(str(finding).strip())
    if days is None:
        return None
    return base + timedelta(days=days)


def _owner_slug(owner: str) -> str:
    safe = "".join(ch if ch.isalnum() else "_" for ch in str(owner or "").strip())
    return safe[:40].strip("_") or "unassigned"


# =========================================================================
# Milestone 4b — Auditor Report DOCX builder
# =========================================================================

def _add_para(document: Document, text: str, italic: bool = False, size_pt: float | None = None) -> None:
    p = document.add_paragraph()
    run = p.add_run(text)
    run.italic = italic
    if size_pt:
        run.font.size = Pt(size_pt)


def _add_simple_table(document: Document, frame: pd.DataFrame, header_shade: str = "1F3A5F") -> None:
    cols = list(frame.columns)
    n_rows = max(1, len(frame))
    tbl = document.add_table(rows=n_rows + 1, cols=len(cols))
    tbl.style = "Table Grid"
    _add_header_row(tbl, cols, shade_hex=header_shade)
    if frame.empty:
        for j in range(len(cols)):
            _write_cell_text(tbl.rows[1].cells[j], "(no data)", size_pt=9)
        return
    for i, (_, row) in enumerate(frame.iterrows(), start=1):
        for j, col in enumerate(cols):
            value = row.get(col, "")
            text = "" if value is None else str(value)
            _write_cell_text(tbl.rows[i].cells[j], text, size_pt=9)


def _bullet(document: Document, text: str) -> None:
    p = document.add_paragraph(text, style="List Bullet")
    for run in p.runs:
        run.font.size = Pt(9)


def _numbered(document: Document, text: str) -> None:
    p = document.add_paragraph(text, style="List Number")
    for run in p.runs:
        run.font.size = Pt(10)


def build_auditor_report_docx(
    rows: Iterable[dict],
    manifest: dict | None,
    question_library: pd.DataFrame,
    app_version: str,
) -> bytes:
    """Build the Auditor Report DOCX and return raw bytes."""
    from .reporting_insights import (
        AUDIT_ASSURANCE_LOCKED_PARAGRAPH,
        AUDIT_ASSURANCE_THRESHOLDS,
        INSIGHT_THRESHOLDS,
        MATRIX_ASSURANCE_COL_ORDER,
        MATRIX_CELL_KEY,
        MATRIX_FINDING_ROW_ORDER,
        build_audit_assurance_paragraph,
        build_data_quality_notes,
        compute_compliance_assurance_matrix,
        extract_insights,
    )

    rows_df = _rows_to_df(rows)
    n_rows = len(rows_df)
    n_total = len(question_library) if isinstance(question_library, pd.DataFrame) else n_rows

    manifest = manifest or {}
    session_id = manifest.get("session_id", "") or "in-progress"
    saved_at = manifest.get("saved_at_utc", "") or "N/A — in-progress"
    core_src = manifest.get("core_table_source", "") or "(unspecified)"
    ctrl_src = manifest.get("controls_library_source", "") or "(unspecified)"

    rule_dist = compute_rule_firing_distribution(rows_df)
    fallback = compute_fallback_rates(rows_df)
    overrides = compute_override_summary(rows_df)
    coverage = compute_coverage_gaps(rows_df, question_library)
    findings_clause = compute_findings_by_clause(rows_df)
    findings_layer = compute_findings_by_cps_layer(rows_df)
    gap_counts = compute_gap_dimension_counts(rows_df)
    posture = compute_risk_posture(rows_df)
    insights = extract_insights(rows_df, question_library)
    # Milestone 5 — compliance/assurance matrix used by Section 2.5 + Section 5.
    matrix_data = compute_compliance_assurance_matrix(rows_df)
    focus_areas = generate_focus_areas(
        rows_df, question_library, insights=insights, matrix_data=matrix_data,
    )
    audit_assurance_paragraph = build_audit_assurance_paragraph(matrix_data, n_rows)
    dq_notes = build_data_quality_notes(insights)

    document = Document()
    for section in document.sections:
        section.top_margin = Cm(1.6)
        section.bottom_margin = Cm(1.6)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)

    # ── Title block ─────────────────────────────────────────────────────
    document.add_heading("CEDAR-42001 Assessment — Auditor Report", level=1)
    sub = document.add_paragraph()
    sub_run = sub.add_run("Insight diagnostics for ISO/IEC 42001 conformity assessment")
    sub_run.italic = True
    sub_run.font.size = Pt(10)
    gen = document.add_paragraph()
    gen.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    gen.add_run(f"Generated: {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}").font.size = Pt(9)

    # ── Audit vs Assurance (Milestone 5 — the framework's lens) ─────────
    document.add_heading("Audit vs Assurance: the framework's lens", level=2)
    av_tbl = document.add_table(rows=2, cols=1)
    av_tbl.autofit = True
    locked_cell = av_tbl.rows[0].cells[0]
    _write_cell_text(locked_cell, AUDIT_ASSURANCE_LOCKED_PARAGRAPH, bold=False, size_pt=10)
    _shade_cell(locked_cell, "EEF1F7")
    locked_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    story_cell = av_tbl.rows[1].cells[0]
    _write_cell_text(story_cell, audit_assurance_paragraph, bold=False, size_pt=11)
    _shade_cell(story_cell, "F2EEDD")
    story_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    document.add_paragraph()  # spacer

    # ── Table of contents (static fallback list) ────────────────────────
    document.add_heading("Contents", level=2)
    for item in [
        "Audit vs Assurance: the framework's lens",
        "1. Assessment Methodology Statement",
        "2. Framework Behavior Diagnostics",
        "  2.1 Rule firing distribution",
        "  2.2 Fallback rate by engine layer",
        "  2.3 Override frequency",
        "  2.4 Coverage gaps",
        "  2.5 Compliance vs Assurance Diagnostic",
        "3. Findings Pattern Analysis",
        "4. Risk Posture",
        "5. Recommended Audit Focus Areas",
        "6. Data Quality Notes",
        "Appendix A. Pattern Mapping Reference",
    ]:
        _bullet(document, item)

    # ── Section 1: Methodology Statement ────────────────────────────────
    document.add_heading("1. Assessment Methodology Statement", level=2)
    _add_para(document,
        f"This report covers {n_rows} of {n_total} audit questions from the CEDAR-42001 "
        f"framework against ISO/IEC 42001."
    )
    _add_para(document,
        f"Audit questions sourced from {core_src}. "
        f"Decision rules and corrective-action templates sourced from {ctrl_src}."
    )
    _add_para(document, f"Schema version 1.0. App version {app_version}.")
    _add_para(document, f"Session {session_id}, saved at {saved_at}.")
    methodology_note = document.add_paragraph()
    note_run = methodology_note.add_run(
        "Pattern observations in Section 3 are generated from a committed templated "
        "mapping (see cedar_42001/reporting.py :: SUBCLAUSE_THEMES and GAP_DIMENSION_THEMES). "
        "Narratives are deterministic — same inputs produce same outputs — and the mapping "
        "is a reviewable artifact reproduced in Appendix A. The mapping is a coarse starter "
        "set and will be refined based on assessment experience; coarseness is intentional "
        "in this version."
    )
    note_run.italic = True
    note_run.font.size = Pt(9)
    methodology_extra = document.add_paragraph()
    extra_run = methodology_extra.add_run(
        "Executive Insight (top of report) and Section 6 (Data Quality Notes) are "
        "generated by a separate insight extractor module "
        "(cedar_42001/reporting_insights.py) whose detection thresholds are committed "
        "as module-level constants. The extractor identifies cross-section patterns "
        "and data-quality artifacts that single-section narratives cannot surface."
    )
    extra_run.italic = True
    extra_run.font.size = Pt(9)

    # ── Section 2: Diagnostics ──────────────────────────────────────────
    document.add_heading("2. Framework Behavior Diagnostics", level=2)

    # 2.1 Rule firing
    document.add_heading("2.1 Rule firing distribution", level=3)
    _add_simple_table(document, rule_dist)
    n_rules_fired = len(rule_dist)
    top_rule_text = ""
    if not rule_dist.empty:
        top = rule_dist.iloc[0]
        top_pct = round(100 * top["Times Fired"] / n_rows, 1) if n_rows else 0.0
        top_rule_text = (
            f"{n_rules_fired} distinct finding rules fired across {n_rows} assessed rows. "
            f"The top rule fired {int(top['Times Fired'])} times ({top_pct}% of rows)."
        )
        if top_pct > 50:
            top_rule_text += (
                f" Rule concentration suggests {top['Matched Finding Rule ID']} may be "
                "over-broad; review rule specificity."
            )
        else:
            top_rule_text += " Rule distribution appears reasonable."
    else:
        top_rule_text = "No finding rules fired in this session."
    _add_para(document, top_rule_text, italic=True, size_pt=9)

    # 2.2 Fallback rate
    document.add_heading("2.2 Fallback rate by engine layer", level=3)
    _add_simple_table(document, fallback)
    fb_caption = (
        "Fallback indicates the rulebook did not match the row's inputs and a default "
        "behavior was used. Fallback rate above 20% in any layer suggests rulebook gaps."
    )
    layer_to_column = {
        "Finding rule": "Matched Finding Rule ID",
        "Maturity rule": "Matched Maturity Rule ID",
        "Target rule": "Matched Target Rule ID",
        "Action template": "Matched Action Template ID",
    }
    for _, r in fallback.iterrows():
        if r["Fallback Rate (%)"] > 20:
            col = layer_to_column.get(r["Engine Layer"])
            subs = fallback_subclauses(rows_df, col) if col else []
            sub_text = ", ".join(subs) if subs else "no dominant subclause"
            fb_caption += (
                f" {r['Engine Layer']} fallback rate is {r['Fallback Rate (%)']}% — "
                f"investigate rulebook coverage for {sub_text}."
            )
    _add_para(document, fb_caption, italic=True, size_pt=9)

    # 2.3 Overrides
    document.add_heading("2.3 Override frequency", level=3)
    document.add_paragraph().add_run("Maturity overrides").bold = True
    _add_simple_table(document, overrides["maturity_overrides"])
    n_over = len(overrides["maturity_overrides"])
    pct_over = round(100 * n_over / n_rows, 1) if n_rows else 0.0
    _add_para(document,
        f"{n_over} of {n_rows} rows had a maturity override ({pct_over}%).",
        italic=True, size_pt=9,
    )
    document.add_paragraph().add_run("CPS Layer manual overrides").bold = True
    _add_simple_table(document, overrides["cps_overrides"])
    if overrides["cps_overrides"].empty:
        _add_para(document,
            "No CPS layer overrides recorded. CPS-layer binding milestone has not yet been applied.",
            italic=True, size_pt=9,
        )

    # 2.4 Coverage gaps
    document.add_heading("2.4 Coverage gaps", level=3)
    n_unassessed = coverage["n_unassessed"]
    if n_unassessed == 0:
        _add_para(document, "All questions in the library were assessed in this session.")
    else:
        _add_para(document,
            f"{n_unassessed} of {coverage['n_total']} questions were not assessed in this session.",
            italic=True, size_pt=9,
        )
        for clause in sorted(coverage["by_clause"].keys(),
                              key=lambda c: float(c) if str(c).replace(".", "", 1).isdigit() else 999):
            p = document.add_paragraph()
            p.add_run(f"Clause {clause}").bold = True
            for qid, audit_q in coverage["by_clause"][clause]:
                _bullet(document, f"{qid} — {audit_q}")

    # ── 2.5 Compliance vs Assurance Diagnostic (Milestone 5) ────────────
    document.add_heading("2.5 Compliance vs Assurance Diagnostic", level=3)

    # 2.5.1 — Matrix
    document.add_paragraph().add_run("Compliance/Assurance Matrix").bold = True
    matrix = matrix_data["matrix"]
    matrix_tbl = document.add_table(rows=matrix.shape[0] + 1, cols=matrix.shape[1] + 1)
    matrix_tbl.style = "Table Grid"
    # Header row
    _write_cell_text(matrix_tbl.rows[0].cells[0], "Finding \\ Assurance", bold=True, size_pt=9)
    _shade_cell(matrix_tbl.rows[0].cells[0], "1F3A5F")
    for paragraph in matrix_tbl.rows[0].cells[0].paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for j, col in enumerate(MATRIX_ASSURANCE_COL_ORDER, start=1):
        _write_cell_text(matrix_tbl.rows[0].cells[j], col, bold=True, size_pt=9)
        _shade_cell(matrix_tbl.rows[0].cells[j], "1F3A5F")
        for paragraph in matrix_tbl.rows[0].cells[j].paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    # Data rows
    for i, finding in enumerate(MATRIX_FINDING_ROW_ORDER, start=1):
        _write_cell_text(matrix_tbl.rows[i].cells[0], finding, bold=True, size_pt=9)
        for j, bin_label in enumerate(MATRIX_ASSURANCE_COL_ORDER, start=1):
            count = int(matrix.loc[finding, bin_label]) if finding in matrix.index else 0
            cell = matrix_tbl.rows[i].cells[j]
            _write_cell_text(cell, str(count), bold=(count > 0), size_pt=10)
            key = (finding, bin_label)
            if count > 0 and key in MATRIX_CELL_KEY:
                _, fill = MATRIX_CELL_KEY[key]
                _shade_cell(cell, fill)

    _add_para(document,
        "The yellow cells ('Compliant but unassured') represent the audit/"
        "assurance gap — controls that conform to the standard but lack the "
        "operational monitoring and improvement maturity to provide assurance "
        "over time. The red cells ('Fully exposed') represent acute risk — "
        "non-conformities without the operational machinery to detect or "
        "remediate them. Both cells require continuous mitigation; a "
        "traditional audit would surface only the red cells.",
        italic=True, size_pt=9,
    )

    # 2.5.2 — Compliant but Unassured list
    document.add_paragraph().add_run("'Compliant but Unassured' rows").bold = True
    cu = matrix_data["compliant_unassured"]
    if cu.empty:
        _add_para(document,
            "No 'compliant but unassured' rows in this assessment — every "
            "conformity finding is backed by adequate operational-assurance "
            "maturity.",
            italic=True, size_pt=10,
        )
    else:
        display = cu.copy()
        if "Operational-Assurance Average" in display.columns:
            display["Operational-Assurance Average"] = display["Operational-Assurance Average"].apply(
                lambda v: f"{float(v):.1f}" if isinstance(v, (int, float)) and not pd.isna(v) else "—"
            )
        _add_simple_table(document, display)
        _add_para(document,
            "These rows would pass a traditional governance audit. CEDAR-42001 "
            "surfaces them as continuous-mitigation priorities because their "
            "operational-assurance maturity (average of Monitoring, Improvement, "
            "and Cross-layer Integration scores) is below the threshold for "
            "sustained conformity. Where Closure Evidence is 'Document-only' or "
            "'Absent', even the corrective action mechanism is unassured.",
            italic=True, size_pt=9,
        )

    # 2.5.3 — Mature Monitoring Caught It list
    document.add_paragraph().add_run("'Mature Monitoring Caught It' rows (inverse story)").bold = True
    mm = matrix_data["mature_monitoring"]
    if mm.empty:
        _add_para(document,
            "No non-conformities in this assessment were paired with high "
            "operational-assurance maturity. Either the assessment's "
            "non-conformities are all in immature areas (a workload "
            "concentration risk) or operational-assurance maturity is "
            "generally low across non-conforming controls.",
            italic=True, size_pt=10,
        )
    else:
        display = mm.copy()
        if "Operational-Assurance Average" in display.columns:
            display["Operational-Assurance Average"] = display["Operational-Assurance Average"].apply(
                lambda v: f"{float(v):.1f}" if isinstance(v, (int, float)) and not pd.isna(v) else "—"
            )
        _add_simple_table(document, display)
        _add_para(document,
            "These rows are non-conformities where the organization's "
            "monitoring and improvement maturity is high. The framework rates "
            "these as system success cases on the assurance dimension — mature "
            "monitoring detected what governance documents alone would have "
            "missed. This is the operating mode CEDAR-42001 recommends as the "
            "target state.",
            italic=True, size_pt=9,
        )

    # ── Section 3: Patterns ─────────────────────────────────────────────
    document.add_heading("3. Findings Pattern Analysis", level=2)

    document.add_heading("3.1 Findings clustered by Clause", level=3)
    _add_simple_table(document, findings_clause)
    # New narrative: at most one objective sentence based on severity-weighted score.
    if not findings_clause.empty:
        scores = findings_clause["Severity-Weighted Score"].tolist()
        max_score = max(scores) if scores else 0
        # Dominant clause check: score must be at least 1.2× the second-highest
        # AND ≥ 3 (otherwise we have a tie or no signal).
        sorted_scores = sorted(scores, reverse=True)
        second = sorted_scores[1] if len(sorted_scores) > 1 else 0
        dominant = (max_score >= 3) and (max_score >= 1.2 * second)
        if dominant:
            top = findings_clause.iloc[0]
            _add_para(document,
                f"Clause {top['Clause']} concentrates the most severity-weighted findings "
                f"({int(top['Severity-Weighted Score'])}), with {int(top['Major NC'])} "
                f"Major NCs and {int(top['Minor NC'])} Minor NCs.",
                size_pt=10,
            )
        else:
            _add_para(document,
                "Findings are distributed across clauses without a dominant concentration.",
                size_pt=10,
            )

    document.add_heading("3.2 Findings clustered by CPS Layer", level=3)
    _add_simple_table(document, findings_layer)
    # New narrative: cite severity-weighted worst layer (insight.worst_layer_with_severity),
    # not the count leader; degrade gracefully if layer attribution is missing.
    if "CPS Layer" in rows_df.columns and not rows_df.empty:
        layer_values = rows_df["CPS Layer"].astype(str).str.strip()
        unbound_share = (
            layer_values.isin(["Cross-layer", "Unbound", "", "(unset)"]).sum() / len(rows_df)
            if len(rows_df) else 0
        )
    else:
        unbound_share = 1.0
    wl = insights.worst_layer_with_severity
    if unbound_share >= 0.9 or wl is None:
        _add_para(document,
            "CPS-layer breakdown is not informative — most rows are not bound to a "
            "specific layer (see CPS-binding milestone).",
            size_pt=10,
        )
    else:
        sentence = (
            f"The {wl['layer']} layer carries the highest severity-weighted score "
            f"({wl['weighted_score']}), driven by {wl['major_count']} Major NCs."
        )
        hic = insights.high_impact_concentration
        if hic and hic.get("axis") == "CPS Layer" and hic.get("value") == wl["layer"]:
            pct = round(hic["share"] * 100)
            sentence += f" Layer accounts for {pct}% of High-impact non-conformant findings."
        _add_para(document, sentence, size_pt=10)

    document.add_heading("3.3 Recurring gap types", level=3)
    _add_simple_table(document, gap_counts)
    # New narrative: two cases can fire — common-gap-dimension sentence (≥10%
    # No-or-Partial threshold) AND uniform-answer sentence (from insights).
    if not gap_counts.empty:
        eligible = gap_counts[gap_counts["Dimension"].isin(POSITIVELY_PHRASED_GAP_DIMENSIONS)]
        if not eligible.empty:
            worst = eligible.sort_values("% No-or-Partial", ascending=False).iloc[0]
            if worst["% No-or-Partial"] >= 10:
                theme = GAP_DIMENSION_THEMES.get(worst["Dimension"], "framework-wide weakness")
                _add_para(document,
                    f"The most common gap dimension is {worst['Dimension']} "
                    f"({worst['% No-or-Partial']}% of rows reported No or Partial), suggesting "
                    f"framework-wide weakness in {theme}.",
                    size_pt=10,
                )
    if insights.uniform_answer_dimensions:
        dims = ", ".join(d["dimension"] for d in insights.uniform_answer_dimensions)
        pct = max(int(d["share"] * 100) for d in insights.uniform_answer_dimensions)
        _add_para(document,
            f"Dimensions {dims} show uniform answers (≥{pct}% identical) — verify "
            "this reflects assessed reality rather than default values.",
            size_pt=10,
        )

    # ── Section 4: Risk Posture ────────────────────────────────────────
    document.add_heading("4. Risk Posture", level=2)
    heat = posture["heatmap"]
    max_val = int(heat.values.max()) if heat.size else 0
    heat_tbl = document.add_table(rows=heat.shape[0] + 1, cols=heat.shape[1] + 1)
    heat_tbl.style = "Table Grid"
    _write_cell_text(heat_tbl.rows[0].cells[0], "CPS Impact \\ Safety", bold=True, size_pt=9)
    _shade_cell(heat_tbl.rows[0].cells[0], "1F3A5F")
    for paragraph in heat_tbl.rows[0].cells[0].paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for j, safety in enumerate(heat.columns, start=1):
        _write_cell_text(heat_tbl.rows[0].cells[j], f"Safety: {safety}", bold=True, size_pt=9)
        _shade_cell(heat_tbl.rows[0].cells[j], "1F3A5F")
        for paragraph in heat_tbl.rows[0].cells[j].paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for i, impact in enumerate(heat.index, start=1):
        _write_cell_text(heat_tbl.rows[i].cells[0], impact, bold=True, size_pt=9)
        for j, safety in enumerate(heat.columns, start=1):
            v = int(heat.loc[impact, safety])
            _write_cell_text(heat_tbl.rows[i].cells[j], str(v), bold=(v > 0), size_pt=10)
            _shade_cell(heat_tbl.rows[i].cells[j], _heatmap_color(v, max_val))

    # New narrative (Milestone 4b-fix): focus on the High/Critical-impact row
    # of the heatmap regardless of safety-criticality, rather than only the
    # High-Impact-AND-Safety-Critical quadrant.
    if heat.size:
        high_rows = []
        if "High" in heat.index:
            high_rows.append("High")
        if "Critical" in heat.index:
            high_rows.append("Critical")
        n_high_yes = int(sum(heat.loc[r, "Yes"] for r in high_rows if "Yes" in heat.columns))
        n_high_no = int(sum(heat.loc[r, "No"] for r in high_rows if "No" in heat.columns))
        n_high_total = n_high_yes + n_high_no
    else:
        n_high_yes = n_high_no = n_high_total = 0

    if n_high_total == 0 and posture["high_safety_count"] == 0:
        _add_para(document,
            "No High-Impact non-conformities recorded in this session.",
            size_pt=10,
        )
    elif n_high_total > 0:
        sentence = (
            f"{n_high_total} non-conformant findings sit at High or Critical CPS Impact. "
            f"Of these, {n_high_yes} are also Safety/Security Critical and "
            f"{n_high_no} are not."
        )
        hic = insights.high_impact_concentration
        if hic:
            sentence += (
                f" These cluster in {hic['axis']} = {hic['value']} "
                f"({int(hic['share'] * 100)}% of High/Critical-impact findings), "
                "suggesting localized rather than diffuse risk."
            )
        _add_para(document, sentence, size_pt=10)
    else:
        _add_para(document, "No High-Impact non-conformities in this session.", size_pt=10)

    # ── Section 5: Focus Areas ──────────────────────────────────────────
    document.add_heading("5. Recommended Audit Focus Areas", level=2)
    for item in focus_areas:
        _numbered(document, item)

    # ── Section 6: Data Quality Notes (Milestone 4b-fix) ───────────────
    document.add_heading("6. Data Quality Notes", level=2)
    if dq_notes:
        for note in dq_notes:
            _numbered(document, note)
    else:
        _add_para(document,
            "No data-quality concerns detected in this assessment.",
            size_pt=10,
        )

    # ── Appendix A: Pattern Mapping Reference ──────────────────────────
    document.add_heading("Appendix A. Pattern Mapping Reference", level=2)
    _add_para(document,
        "These mappings drive the templated narratives above. They are intentionally "
        "starter-grade; refine based on assessment experience.",
        italic=True, size_pt=9,
    )
    document.add_heading("Subclause themes", level=3)
    sc_tbl = document.add_table(rows=len(SUBCLAUSE_THEMES) + 1, cols=2)
    sc_tbl.style = "Table Grid"
    _add_header_row(sc_tbl, ["Subclause", "Theme"], shade_hex="2A4D74")
    for i, (k, v) in enumerate(SUBCLAUSE_THEMES.items(), start=1):
        _write_cell_text(sc_tbl.rows[i].cells[0], k, bold=True, size_pt=9)
        _write_cell_text(sc_tbl.rows[i].cells[1], v, size_pt=9)
    document.add_heading("Gap dimension themes", level=3)
    gd_tbl = document.add_table(rows=len(GAP_DIMENSION_THEMES) + 1, cols=2)
    gd_tbl.style = "Table Grid"
    _add_header_row(gd_tbl, ["Dimension", "Theme"], shade_hex="2A4D74")
    for i, (k, v) in enumerate(GAP_DIMENSION_THEMES.items(), start=1):
        _write_cell_text(gd_tbl.rows[i].cells[0], k, bold=True, size_pt=9)
        _write_cell_text(gd_tbl.rows[i].cells[1], v, size_pt=9)

    document.add_heading("Insight extractor thresholds", level=3)
    _add_para(document,
        "These thresholds drive the Executive Insight paragraph, Section 6 "
        "(Data Quality Notes), and the cross-section narratives in Sections 3 "
        "and 5. They are committed in cedar_42001/reporting_insights.py and are "
        "tunable.",
        italic=True, size_pt=9,
    )
    th_tbl = document.add_table(rows=len(INSIGHT_THRESHOLDS) + 1, cols=2)
    th_tbl.style = "Table Grid"
    _add_header_row(th_tbl, ["Constant", "Value / meaning"], shade_hex="2A4D74")
    for i, (k, v) in enumerate(INSIGHT_THRESHOLDS.items(), start=1):
        _write_cell_text(th_tbl.rows[i].cells[0], k, bold=True, size_pt=9)
        _write_cell_text(th_tbl.rows[i].cells[1], v, size_pt=9)

    # Milestone 5: Compliance/Assurance Diagnostic Thresholds
    document.add_heading("Compliance/Assurance Diagnostic Thresholds", level=3)
    _add_para(document,
        "These constants drive Section 2.5 (Compliance vs Assurance Diagnostic) "
        "and the Audit-vs-Assurance opening paragraph. They define the bins "
        "for the operational-assurance posture, the closure-evidence "
        "classifier keyword sets, and the matrix-cell labels.",
        italic=True, size_pt=9,
    )
    aa_tbl = document.add_table(rows=len(AUDIT_ASSURANCE_THRESHOLDS) + 1, cols=2)
    aa_tbl.style = "Table Grid"
    _add_header_row(aa_tbl, ["Constant", "Value / meaning"], shade_hex="2A4D74")
    for i, (k, v) in enumerate(AUDIT_ASSURANCE_THRESHOLDS.items(), start=1):
        _write_cell_text(aa_tbl.rows[i].cells[0], k, bold=True, size_pt=9)
        _write_cell_text(aa_tbl.rows[i].cells[1], v, size_pt=9)

    # ── Footer ──────────────────────────────────────────────────────────
    document.add_paragraph()
    footer = document.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer_run = footer.add_run(
        f"Generated by CEDAR-42001 Assessment Runner v{app_version} · session_id {session_id}"
    )
    footer_run.italic = True
    footer_run.font.size = Pt(8)
    footer_run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


# =========================================================================
# Milestone 4b — CAPA Register XLSX builder
# =========================================================================

def build_capa_register_xlsx(
    rows: Iterable[dict],
    manifest: dict | None,
) -> bytes:
    """Build the master CAPA Register XLSX (3 sheets: Cover, Register, By Owner)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    from .reporting_insights import (
        ASSURANCE_HIGH_THRESHOLD,
        ASSURANCE_LOW_THRESHOLD,
        classify_closure_evidence,
        compute_assurance_posture,
    )

    rows_df = _rows_to_df(rows)
    saved_at = _coerce_saved_at(manifest)
    source = (manifest or {}).get("core_table_source", "") if manifest else ""
    session_label = (
        f"saved session ({(manifest or {}).get('_filename', source)})"
        if manifest else "in-progress assessment"
    )

    wb = Workbook()

    # ── Sheet 1: Cover ─────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Cover"
    bold = Font(bold=True, size=12)
    title_font = Font(bold=True, size=16)
    ws["A1"] = "CEDAR-42001 CAPA Register"
    ws["A1"].font = title_font
    ws["A2"] = f"Generated: {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}"
    ws["A3"] = f"Source: {session_label}"

    ws["A5"] = "Totals"
    ws["A5"].font = bold
    ws["A6"] = "CAPAs in register"
    ws["B6"] = int(len(rows_df))
    sev_counts = (
        rows_df.get("Finding", pd.Series(dtype=str)).value_counts().to_dict()
        if not rows_df.empty else {}
    )
    severities = ["Critical NC", "Major NC", "Minor NC", "OFI", "Conformity", "Not assessed"]
    for i, sev in enumerate(severities, start=7):
        ws.cell(row=i, column=1, value=sev)
        ws.cell(row=i, column=2, value=int(sev_counts.get(sev, 0)))
    next_row = 7 + len(severities) + 1

    ws.cell(row=next_row, column=1, value="Statuses").font = bold
    status_counts = (
        rows_df.get("Status", pd.Series(dtype=str)).fillna("(blank)").astype(str)
        .replace({"": "(blank)"}).value_counts().to_dict()
        if not rows_df.empty else {}
    )
    cursor = next_row + 1
    for status, count in status_counts.items():
        ws.cell(row=cursor, column=1, value=status)
        ws.cell(row=cursor, column=2, value=int(count))
        cursor += 1
    cursor += 1
    note_cell = ws.cell(row=cursor, column=1, value=(
        "Suggested due dates are derived from severity (Critical=30d, Major=90d, "
        "Minor=180d) and the session save date. They are recommendations, not commitments."
    ))
    note_cell.font = Font(italic=True, size=10)
    note_cell.alignment = Alignment(wrap_text=True)
    cursor += 2
    # Milestone 5: caption naming the audit-vs-assurance continuous-mitigation rule.
    m5_note = ws.cell(row=cursor, column=1, value=(
        "CAPAs with Document-only or Absent closure evidence and low "
        "Operational-Assurance Average should be treated as continuous-"
        "mitigation priorities, even if Status is 'Closed'."
    ))
    m5_note.font = Font(italic=True, size=10)
    m5_note.alignment = Alignment(wrap_text=True)
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 14

    # ── Sheet 2: CAPA Register ─────────────────────────────────────────
    # Milestone 5: two new columns surface the audit-vs-assurance dimension
    # alongside the original CAPA fields.
    register_cols = [
        "Subclause", "Finding", "Severity", "Action", "Owner", "Status",
        "Suggested Due Date", "Days Until Due", "Evidence Required",
        "Closure Evidence Type", "Operational-Assurance Average",
        "Target Maturity", "Stretch Target Maturity",
        "Matched Action Template ID", "Question ID", "Saved At",
    ]
    reg = wb.create_sheet("CAPA Register")
    for j, col in enumerate(register_cols, start=1):
        cell = reg.cell(row=1, column=j, value=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1F3A5F", end_color="1F3A5F", fill_type="solid")

    today = date.today()
    saved_at_str = saved_at.strftime("%Y-%m-%d") if saved_at else ""
    # Milestone 5: conditional-fill colors for the two new columns.
    yellow_fill = PatternFill(start_color="F4D35E", end_color="F4D35E", fill_type="solid")
    red_fill = PatternFill(start_color="F08080", end_color="F08080", fill_type="solid")
    # Locate the two new columns by name (1-indexed).
    closure_col = register_cols.index("Closure Evidence Type") + 1
    oaa_col = register_cols.index("Operational-Assurance Average") + 1
    severity_col = register_cols.index("Severity") + 1

    for i, (_, r) in enumerate(rows_df.iterrows(), start=2):
        finding = str(r.get("Finding", "")).strip()
        due = compute_suggested_due_date(finding, saved_at)
        days_until_due = (due - today).days if due else None
        closure_type = classify_closure_evidence(r.get("Closure Evidence"))
        oaa_avg, oaa_bin = compute_assurance_posture(r)
        if oaa_bin == "Unknown":
            oaa_display: object = ""
        else:
            oaa_display = round(float(oaa_avg), 1)
        values = [
            r.get("Subclause", ""),
            finding,
            finding,
            r.get("Corrective Action", ""),
            r.get("Owner", ""),
            r.get("Status", ""),
            due.strftime("%Y-%m-%d") if due else "",
            days_until_due if days_until_due is not None else "",
            r.get("Evidence Required", ""),
            closure_type,
            oaa_display,
            r.get("Minimum Target Maturity", ""),
            r.get("Stretch Target Maturity", ""),
            r.get("Matched Action Template ID", ""),
            r.get("Question ID", ""),
            saved_at_str,
        ]
        for j, val in enumerate(values, start=1):
            cell = reg.cell(row=i, column=j, value=val)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        # Severity cell coloring
        fill = SEVERITY_FILL_HEX.get(finding)
        if fill:
            reg.cell(row=i, column=severity_col).fill = PatternFill(
                start_color=fill, end_color=fill, fill_type="solid"
            )
            reg.cell(row=i, column=severity_col).font = Font(bold=True)
        # Milestone 5: yellow on Document-only / Absent in the closure-type column
        if closure_type in {"Document-only", "Absent"}:
            reg.cell(row=i, column=closure_col).fill = yellow_fill
        # Milestone 5: shade the Operational-Assurance Average column.
        if oaa_bin == "Low":
            reg.cell(row=i, column=oaa_col).fill = red_fill
        elif oaa_bin == "Medium":
            reg.cell(row=i, column=oaa_col).fill = yellow_fill
        # Days-until-due red text when overdue
        if isinstance(days_until_due, int) and days_until_due < 0:
            for j in range(1, len(register_cols) + 1):
                existing = reg.cell(row=i, column=j).font
                reg.cell(row=i, column=j).font = Font(
                    bold=existing.bold, italic=existing.italic, color="C0001A",
                    size=existing.size, name=existing.name,
                )

    # Column widths — extended for the two new columns.
    widths = [10, 12, 12, 60, 18, 12, 16, 12, 50, 18, 14, 16, 16, 22, 12, 12]
    for j, w in enumerate(widths, start=1):
        reg.column_dimensions[get_column_letter(j)].width = w
    reg.freeze_panes = "A2"
    last_col_letter = get_column_letter(len(register_cols))
    reg.auto_filter.ref = f"A1:{last_col_letter}{max(len(rows_df) + 1, 2)}"

    # ── Sheet 3: By Owner ──────────────────────────────────────────────
    pivot = wb.create_sheet("By Owner")
    if rows_df.empty or "Owner" not in rows_df.columns:
        pivot["A1"] = "No CAPA data."
    else:
        sev_order = ["Critical NC", "Major NC", "Minor NC", "OFI", "Conformity"]
        owners = (
            rows_df["Owner"].fillna("(unassigned)").astype(str).replace({"": "(unassigned)"})
        )
        pivot_df = pd.crosstab(owners, rows_df.get("Finding", pd.Series(dtype=str)))
        for sev in sev_order:
            if sev not in pivot_df.columns:
                pivot_df[sev] = 0
        pivot_df = pivot_df[sev_order].copy()
        pivot_df["Total"] = pivot_df.sum(axis=1)
        pivot_df = pivot_df.sort_values("Total", ascending=False)
        # Write header
        pivot.cell(row=1, column=1, value="Owner")
        for j, sev in enumerate(sev_order + ["Total"], start=2):
            cell = pivot.cell(row=1, column=j, value=sev)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="2A4D74", end_color="2A4D74", fill_type="solid")
        pivot.cell(row=1, column=1).font = Font(bold=True, color="FFFFFF")
        pivot.cell(row=1, column=1).fill = PatternFill(start_color="2A4D74", end_color="2A4D74", fill_type="solid")
        for i, (owner, row) in enumerate(pivot_df.iterrows(), start=2):
            pivot.cell(row=i, column=1, value=str(owner))
            for j, sev in enumerate(sev_order + ["Total"], start=2):
                pivot.cell(row=i, column=j, value=int(row[sev]))
        pivot.column_dimensions["A"].width = 28
        for j in range(2, 2 + len(sev_order) + 1):
            pivot.column_dimensions[get_column_letter(j)].width = 14
        pivot.freeze_panes = "B2"

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# =========================================================================
# Milestone 4b — Per-owner CAPA pack DOCX
# =========================================================================

def build_capa_pack_docx(
    rows: Iterable[dict],
    owner: str,
    manifest: dict | None,
    app_version: str,
) -> bytes:
    """Build a per-owner CAPA pack DOCX listing only that owner's actions."""
    rows_df = _rows_to_df(rows)
    saved_at = _coerce_saved_at(manifest)
    today = date.today()

    if not rows_df.empty and "Owner" in rows_df.columns:
        own_df = rows_df[rows_df["Owner"].astype(str).str.strip() == str(owner).strip()].copy()
    else:
        own_df = rows_df.iloc[0:0]

    # Sort by severity then suggested due date
    severity_priority = {"Critical NC": 0, "Critical": 0, "Major NC": 1, "Minor NC": 2, "OFI": 3, "Conformity": 4, "": 5}
    def _sort_key(r: pd.Series) -> tuple[int, str]:
        sev = severity_priority.get(str(r.get("Finding", "")).strip(), 5)
        due = compute_suggested_due_date(r.get("Finding", ""), saved_at)
        return (sev, due.isoformat() if due else "9999-12-31")

    if not own_df.empty:
        own_df["_key"] = own_df.apply(_sort_key, axis=1)
        own_df = own_df.sort_values("_key").drop(columns="_key").reset_index(drop=True)

    n_total = len(own_df)
    n_severe = int(own_df.get("Finding", pd.Series(dtype=str)).isin(
        ["Major NC", "Critical NC", "Critical"]
    ).sum()) if not own_df.empty else 0
    open_mask = _open_capa_mask(own_df) if not own_df.empty else pd.Series([], dtype=bool)
    n_open = int(open_mask.sum())
    n_closed = n_total - n_open
    session_id = (manifest or {}).get("session_id", "") or "in-progress"

    document = Document()
    for section in document.sections:
        section.top_margin = Cm(1.6)
        section.bottom_margin = Cm(1.6)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)

    document.add_heading(f"Corrective Action Pack — {owner}", level=1)
    sub = document.add_paragraph()
    sr = sub.add_run(f"CEDAR-42001 Assessment, generated {datetime.now(timezone.utc).strftime('%Y-%m-%d')}")
    sr.italic = True
    sr.font.size = Pt(10)

    _add_para(document,
        f"This pack lists {n_total} corrective actions assigned to {owner}. "
        f"Suggested due dates are derived from severity (Critical=30d, Major=90d, Minor=180d) "
        f"and the assessment save date. They are recommendations to support prioritization; "
        f"final commitments should be agreed with the assessment lead."
    )

    # Summary table
    sum_tbl = document.add_table(rows=2, cols=4)
    sum_tbl.style = "Table Grid"
    _add_header_row(sum_tbl, ["Total", "Critical + Major", "Open", "Closed"])
    values = [n_total, n_severe, n_open, n_closed]
    for j, val in enumerate(values):
        _write_cell_text(sum_tbl.rows[1].cells[j], str(val), bold=True, size_pt=12)

    if own_df.empty:
        _add_para(document, f"No corrective actions found for owner '{owner}'.", italic=True, size_pt=10)
    else:
        for idx, (_, r) in enumerate(own_df.iterrows(), start=1):
            subclause = str(r.get("Subclause", "")).strip()
            finding = str(r.get("Finding", "")).strip()
            document.add_heading(f"Action {idx} — Subclause {subclause}, {finding}", level=2)

            due = compute_suggested_due_date(finding, saved_at)
            days_until = (due - today).days if due else None
            qid = str(r.get("Question ID", "")).strip()
            audit_q = str(r.get("Audit Question", "")).strip()
            if len(audit_q) > 100:
                audit_q = audit_q[:97] + "…"
            kv_pairs = [
                ("Suggested Due Date", due.strftime("%Y-%m-%d") if due else "—"),
                ("Days Until Due", str(days_until) if days_until is not None else "—"),
                ("Status", r.get("Status", "") or "(blank)"),
                ("Target Maturity", r.get("Minimum Target Maturity", "") or "—"),
                ("Originating Question", f"{qid} — {audit_q}" if qid else "—"),
            ]
            kv_tbl = document.add_table(rows=len(kv_pairs), cols=2)
            kv_tbl.style = "Table Grid"
            for i, (k, v) in enumerate(kv_pairs):
                _write_cell_text(kv_tbl.rows[i].cells[0], k, bold=True, size_pt=9)
                _write_cell_text(kv_tbl.rows[i].cells[1], str(v), size_pt=9)

            for label, field in [
                ("Corrective Action", "Corrective Action"),
                ("Evidence Required", "Evidence Required"),
                ("Closure Evidence Expected", "Closure Evidence"),
            ]:
                value = r.get(field, "")
                if not value or not str(value).strip():
                    if label == "Closure Evidence Expected":
                        continue  # may be blank — skip per spec
                    value = "—"
                p = document.add_paragraph()
                p.add_run(label + ": ").bold = True
                p.add_run(str(value))

    document.add_paragraph()
    footer = document.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fr = footer.add_run(
        f"Generated by CEDAR-42001 Assessment Runner v{app_version} · session_id {session_id}"
    )
    fr.italic = True
    fr.font.size = Pt(8)
    fr.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()
