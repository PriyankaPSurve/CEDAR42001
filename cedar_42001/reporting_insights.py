"""Insight extractor for the CEDAR-42001 Auditor Report (Milestones 4b-fix + 5).

THIS FILE IS METHODOLOGY ARTIFACT.

It generates the headline narrative and the data-quality notes that surround
the Auditor Report's data tables.  Detection is rule-based and deterministic
— identical inputs always produce identical outputs, with no LLM calls.

The detection thresholds at the top of this module are the only knobs that
change the report's editorial behavior; they are committed source for review
and refinement, exposed in Appendix A of the generated report.

Milestone 5 adds the audit-vs-assurance diagnostic at the bottom of the file:
the compliance/assurance matrix, the compliant-but-unassured and
mature-monitoring lists, the closure-evidence classifier, and the
audit-vs-assurance opening-paragraph generator.  These surface the framework's
core claim — that governance compliance ≠ operational assurance — as the
Auditor Report's spine.

The module exposes:

    extract_insights(rows_df, question_library) -> InsightSet
        Run every detector against the assessment data; return a structured
        bundle of findings (some optional, some lists) that downstream
        builders can render.

    build_executive_insight_paragraph(insights) -> str
        Produce the 2-4 sentence headline paragraph that opens the Auditor
        Report.  Selection priority is the priority order documented in the
        function docstring.

    build_data_quality_notes(insights) -> list[str]
        Produce the numbered notes for the new Section 6 (Data Quality Notes).
        Returns an empty list when nothing is flagged.

    classify_closure_evidence(text) -> str
        Bucket the Closure Evidence field into Document-only / Operational-
        signal / Mixed / Absent / Unclassified.

    compute_assurance_posture(row) -> (avg, bin_label)
        Average the three operational-assurance subdimensions and bin to
        Low / Medium / High / Unknown.

    compute_compliance_assurance_matrix(rows_df) -> dict
        Cross-tabulate Stage A finding against the assurance bin and return
        the matrix, the two list views, and the counts the audit-vs-assurance
        paragraph generator needs.

    build_audit_assurance_paragraph(matrix_data, n_assessed) -> str
        Pick the templated narrative for this assessment's audit-vs-assurance
        story.

The InsightSet dataclass is intentionally a thin data carrier with `None`
fields when nothing was detected — callers should treat absence of an
insight as "do not render" rather than "render with placeholder."
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

import pandas as pd


# ─────────────────────────────────────────────────────────────────────────
# Detection thresholds — explicit, reviewable, tunable
# ─────────────────────────────────────────────────────────────────────────

SINGLE_OWNER_THRESHOLD = 0.80
"""If a single owner has ≥80% of CAPAs, flag as a data-quality artifact
(ownership likely not actually assigned)."""

UNIFORM_ANSWER_THRESHOLD = 0.95
"""Stage A dimensions where ≥95% of rows share the same answer are flagged —
typically a sign of default values rather than assessed reality."""

RULE_CONCENTRATION_THRESHOLD = 0.80
"""If a single finding rule fires on >80% of rows it indicates either highly
uniform outcomes or rulebook over-breadth.  Surface as a data-quality note."""

MATURITY_GAP_CLUSTER_MIN_QUESTIONS = 3
"""At least N questions must share a large IRDMO gap in the same clause for
the cluster detector to fire."""

MATURITY_GAP_LEVELS_THRESHOLD = 2
"""A 'large' IRDMO gap means the assessor IRDMO is ≥2 levels below the
minimum target maturity."""

HIGH_IMPACT_CONCENTRATION_THRESHOLD = 0.60
"""If ≥60% of High/Critical-impact non-conformant findings concentrate in a
single layer or clause, flag as localized rather than diffuse risk."""

LAYER_CLAUSE_OVERLAP_THRESHOLD = 0.70
"""If ≥70% of the worst layer's rows fall inside the worst clause's rows the
two findings are the same phenomenon viewed from two axes — useful for the
integration paragraph."""

CLAUSE_DOMINANCE_RATIO = 1.5
"""Used by the governance-vs-operational characterization — ratio between
operational-side and governance-side severity-weighted scores beyond which
one side is called out."""

MIN_GOV_OPS_TOTAL_SCORE = 5
"""Below this combined severity-weighted score, the governance-vs-operational
characterization is suppressed entirely (not enough signal)."""

CLAUSE_DOMINANCE_MIN_SEVERITY = 10
"""For the focus-area generator: a clause must have at least this much
severity-weighted score to qualify for a layer/clause priority focus item."""

UNIFORM_DIMENSION_MIN_ROWS = 20
"""Skipped-override detector requires at least this many rows before its
'unusual' verdict applies (5 rows with no overrides is not unusual)."""


# Clause assignments for the governance-vs-operational characterization.
# These reflect the ISO 42001 clause structure: 8 is the only purely
# operational clause; everything else is governance, planning, support, or
# oversight.  Tunable.
OPERATIONAL_CLAUSES: set[str] = {"8"}
GOVERNANCE_CLAUSES: set[str] = {"4", "5", "6", "7", "9", "10"}


# Severity weights mirror those in cedar_42001.reporting.SEVERITY_WEIGHT.
# Duplicated here so this module remains testable without importing the rest
# of the reporting module.
_SEVERITY_WEIGHTS: dict[str, int] = {
    "Critical NC": 4,
    "Critical": 4,
    "Major NC": 3,
    "Minor NC": 2,
    "OFI": 1,
    "Conformity": 0,
    "Not assessed": 0,
}

# IRDMO level → numeric, for maturity-gap detection.
_IRDMO_NUMERIC: dict[str, int] = {
    "Initial": 1,
    "Repeatable": 2,
    "Defined": 3,
    "Managed": 4,
    "Optimized": 5,
}

# Stage A dimensions covered by the uniform-answer detector.  Includes the
# inverted-polarity dimensions because uniformity is the signal regardless of
# polarity.
_STAGE_A_DIMENSIONS: list[str] = [
    "Control Established?",
    "Required Evidence Exists?",
    "Implemented?",
    "Scope Adequate?",
    "Systemic Issue?",
    "Repeated Issue?",
]


# ─────────────────────────────────────────────────────────────────────────
# InsightSet dataclass
# ─────────────────────────────────────────────────────────────────────────

@dataclass
class InsightSet:
    """Bundle of cross-section insights and data-quality flags.

    Optional fields hold either ``None`` (nothing detected) or a small dict
    of detected detail; list fields are empty when nothing is flagged.
    Callers treat absence as 'do not render', never as 'render placeholder'.
    """

    # Cross-section insights
    worst_layer_with_severity: dict | None = None
    worst_clause_with_severity: dict | None = None
    layer_vs_clause_overlap: dict | None = None
    high_impact_concentration: dict | None = None
    maturity_gap_cluster: dict | None = None
    governance_vs_operational: str | None = None
    # Milestone 5: 3+ Conformity rows in the same clause with low
    # Monitoring+Improvement scores — the explicit operational-assurance gap.
    operational_assurance_gap_cluster: dict | None = None

    # Data-quality flags
    single_owner_artifact: dict | None = None
    uniform_answer_dimensions: list[dict] = field(default_factory=list)
    skipped_override_pattern: dict | None = None
    sparse_finding_distribution: dict | None = None

    # Sections where nothing notable was found
    silent_sections: list[str] = field(default_factory=list)


# ─────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────

def _severity_weight(finding: Any) -> int:
    return _SEVERITY_WEIGHTS.get(str(finding).strip(), 0)


def _severity_weighted_score(df: pd.DataFrame) -> int:
    if df is None or df.empty or "Finding" not in df.columns:
        return 0
    return int(df["Finding"].apply(_severity_weight).sum())


def _irdmo_to_numeric(label: Any) -> int | None:
    if label is None:
        return None
    text = str(label).strip()
    return _IRDMO_NUMERIC.get(text) or _IRDMO_NUMERIC.get(text.title())


def _is_severe(finding: Any) -> bool:
    return str(finding).strip() in {"Major NC", "Critical NC", "Critical"}


def _norm_str(value: Any) -> str:
    return str(value if value is not None else "").strip()


def _safe_str(value: Any, default: str = "") -> str:
    text = _norm_str(value)
    return text or default


# ─────────────────────────────────────────────────────────────────────────
# Detectors
# ─────────────────────────────────────────────────────────────────────────

def _detect_worst_layer_with_severity(rows_df: pd.DataFrame) -> dict | None:
    """Return the CPS layer with the highest severity-weighted score."""
    if rows_df.empty or "CPS Layer" not in rows_df.columns or "Finding" not in rows_df.columns:
        return None
    work = rows_df.copy()
    work["_w"] = work["Finding"].apply(_severity_weight)
    weighted = work.groupby("CPS Layer")["_w"].sum().sort_values(ascending=False)
    if weighted.empty:
        return None
    layer = weighted.index[0]
    score = int(weighted.iloc[0])
    if score == 0:
        return None
    layer_rows = work[work["CPS Layer"].astype(str) == str(layer)]
    major = int(layer_rows["Finding"].apply(_is_severe).sum())
    impact_col = layer_rows.get("CPS Impact", pd.Series(dtype=str)).astype(str).str.strip()
    high_impact = int(impact_col.isin(["High", "Critical"]).sum())
    return {
        "layer": str(layer),
        "weighted_score": score,
        "major_count": major,
        "high_impact_count": high_impact,
        "n_rows": int(len(layer_rows)),
    }


def _detect_worst_clause_with_severity(rows_df: pd.DataFrame) -> dict | None:
    if rows_df.empty or "Clause" not in rows_df.columns or "Finding" not in rows_df.columns:
        return None
    work = rows_df.copy()
    work["_w"] = work["Finding"].apply(_severity_weight)
    weighted = work.groupby("Clause")["_w"].sum().sort_values(ascending=False)
    if weighted.empty:
        return None
    clause = weighted.index[0]
    score = int(weighted.iloc[0])
    if score == 0:
        return None
    clause_rows = work[work["Clause"].astype(str) == str(clause)]
    major = int(clause_rows["Finding"].apply(_is_severe).sum())
    minor = int((clause_rows["Finding"].astype(str).str.strip() == "Minor NC").sum())
    return {
        "clause": str(clause),
        "weighted_score": score,
        "major_count": major,
        "minor_count": minor,
        "n_rows": int(len(clause_rows)),
    }


def _detect_layer_vs_clause_overlap(
    rows_df: pd.DataFrame,
    worst_layer: dict | None,
    worst_clause: dict | None,
) -> dict | None:
    if (
        rows_df.empty
        or worst_layer is None
        or worst_clause is None
        or "CPS Layer" not in rows_df.columns
        or "Clause" not in rows_df.columns
    ):
        return None
    layer_mask = rows_df["CPS Layer"].astype(str) == worst_layer["layer"]
    clause_mask = rows_df["Clause"].astype(str) == worst_clause["clause"]
    layer_rows = int(layer_mask.sum())
    overlap = int((layer_mask & clause_mask).sum())
    if layer_rows == 0:
        return None
    overlap_share = overlap / layer_rows
    if overlap_share < LAYER_CLAUSE_OVERLAP_THRESHOLD:
        return None
    return {
        "layer": worst_layer["layer"],
        "clause": worst_clause["clause"],
        "overlap_rows": overlap,
        "layer_rows": layer_rows,
        "overlap_share": round(overlap_share, 2),
    }


def _detect_high_impact_concentration(rows_df: pd.DataFrame) -> dict | None:
    if rows_df.empty or "Finding" not in rows_df.columns or "CPS Impact" not in rows_df.columns:
        return None
    nc_mask = rows_df["Finding"].isin(["Minor NC", "Major NC", "Critical NC", "Critical", "OFI"])
    impact_mask = rows_df["CPS Impact"].astype(str).str.strip().isin(["High", "Critical"])
    target = rows_df[nc_mask & impact_mask]
    n = len(target)
    if n == 0:
        return None
    by_layer = target.groupby("CPS Layer").size().sort_values(ascending=False) if "CPS Layer" in target.columns else pd.Series(dtype=int)
    by_clause = target.groupby("Clause").size().sort_values(ascending=False) if "Clause" in target.columns else pd.Series(dtype=int)
    candidates: list[dict] = []
    if not by_layer.empty:
        top = by_layer.iloc[0]
        share = top / n
        if share >= HIGH_IMPACT_CONCENTRATION_THRESHOLD:
            candidates.append({
                "axis": "CPS Layer",
                "value": str(by_layer.index[0]),
                "count": int(top),
                "total": n,
                "share": round(share, 2),
            })
    if not by_clause.empty:
        top = by_clause.iloc[0]
        share = top / n
        if share >= HIGH_IMPACT_CONCENTRATION_THRESHOLD:
            candidates.append({
                "axis": "Clause",
                "value": str(by_clause.index[0]),
                "count": int(top),
                "total": n,
                "share": round(share, 2),
            })
    if not candidates:
        return None
    candidates.sort(key=lambda c: -c["share"])
    return candidates[0]


def _detect_maturity_gap_cluster(rows_df: pd.DataFrame) -> dict | None:
    if rows_df.empty:
        return None
    required = {"Clause", "Question ID", "Assessor-selected IRDMO", "Minimum Target Maturity"}
    if not required.issubset(rows_df.columns):
        return None
    work = rows_df.copy()
    work["_assessor_n"] = work["Assessor-selected IRDMO"].apply(_irdmo_to_numeric)
    work["_target_n"] = work["Minimum Target Maturity"].apply(_irdmo_to_numeric)
    work = work.dropna(subset=["_assessor_n", "_target_n"])
    if work.empty:
        return None
    work["_gap"] = work["_target_n"] - work["_assessor_n"]
    large_gap = work[work["_gap"] >= MATURITY_GAP_LEVELS_THRESHOLD]
    if large_gap.empty:
        return None
    by_clause = large_gap.groupby("Clause")
    candidates: list[dict] = []
    for clause, group in by_clause:
        if len(group) < MATURITY_GAP_CLUSTER_MIN_QUESTIONS:
            continue
        # Use the most common assessor/target pair in the cluster.
        assessor_mode = group["Assessor-selected IRDMO"].mode()
        target_mode = group["Minimum Target Maturity"].mode()
        gap_levels = int(group["_gap"].max())
        candidates.append({
            "clause": str(clause),
            "n": int(len(group)),
            "question_ids": [str(q).strip() for q in group["Question ID"].tolist()],
            "current": str(assessor_mode.iloc[0]) if not assessor_mode.empty else "Initial",
            "target": str(target_mode.iloc[0]) if not target_mode.empty else "Managed",
            "levels": gap_levels,
        })
    if not candidates:
        return None
    candidates.sort(key=lambda c: -c["n"])
    return candidates[0]


def _detect_governance_vs_operational(rows_df: pd.DataFrame) -> str | None:
    if rows_df.empty or "Clause" not in rows_df.columns or "Finding" not in rows_df.columns:
        return None
    # Require at least one severe (Major/Critical) finding before
    # characterizing a weakness side.  A clean assessment with only OFIs has
    # no "weakness side" to talk about.
    severe = rows_df["Finding"].apply(_is_severe).sum()
    if severe == 0:
        return None
    work = rows_df.copy()
    work["_clause"] = work["Clause"].astype(str).str.strip()
    work["_w"] = work["Finding"].apply(_severity_weight)
    gov_score = int(work[work["_clause"].isin(GOVERNANCE_CLAUSES)]["_w"].sum())
    ops_score = int(work[work["_clause"].isin(OPERATIONAL_CLAUSES)]["_w"].sum())
    total = gov_score + ops_score
    if total < MIN_GOV_OPS_TOTAL_SCORE:
        return None
    if gov_score == 0 and ops_score > 0:
        return "operational"
    if ops_score == 0 and gov_score > 0:
        return "governance"
    if ops_score >= CLAUSE_DOMINANCE_RATIO * gov_score:
        return "operational"
    if gov_score >= CLAUSE_DOMINANCE_RATIO * ops_score:
        return "governance"
    return "both"


def _detect_single_owner_artifact(rows_df: pd.DataFrame) -> dict | None:
    if rows_df.empty or "Owner" not in rows_df.columns:
        return None
    owners = rows_df["Owner"].astype(str).str.strip().replace({"": "(unassigned)"})
    counts = owners.value_counts()
    if counts.empty:
        return None
    top_owner = counts.index[0]
    top_count = int(counts.iloc[0])
    total = int(counts.sum())
    if total == 0:
        return None
    share = top_count / total
    if share < SINGLE_OWNER_THRESHOLD:
        return None
    return {
        "owner": str(top_owner),
        "count": top_count,
        "total": total,
        "share": round(share, 2),
    }


def _detect_uniform_answer_dimensions(rows_df: pd.DataFrame) -> list[dict]:
    if rows_df.empty:
        return []
    n = len(rows_df)
    out: list[dict] = []
    for dim in _STAGE_A_DIMENSIONS:
        if dim not in rows_df.columns:
            continue
        col = rows_df[dim].astype(str).str.strip()
        counts = col.value_counts()
        if counts.empty:
            continue
        top_value = str(counts.index[0])
        top_count = int(counts.iloc[0])
        share = top_count / n
        if share >= UNIFORM_ANSWER_THRESHOLD:
            out.append({
                "dimension": dim,
                "uniform_answer": top_value,
                "count": top_count,
                "total": n,
                "share": round(share, 2),
            })
    return out


def _detect_skipped_override_pattern(rows_df: pd.DataFrame) -> dict | None:
    if rows_df.empty or len(rows_df) < UNIFORM_DIMENSION_MIN_ROWS:
        return None
    if "Suggested IRDMO" not in rows_df.columns or "Assessor-selected IRDMO" not in rows_df.columns:
        return None
    suggested = rows_df["Suggested IRDMO"].astype(str).str.strip()
    assessor = rows_df["Assessor-selected IRDMO"].astype(str).str.strip()
    diff = (suggested != assessor).sum()
    if diff > 0:
        return None
    return {"n_rows": int(len(rows_df))}


def _detect_operational_assurance_gap_cluster(rows_df: pd.DataFrame) -> dict | None:
    """Milestone 5: 3+ Conformity rows in the same clause with operational-
    assurance average below ASSURANCE_LOW_THRESHOLD.  This is the
    audit-vs-assurance cluster — questions that pass the audit but lack the
    monitoring/improvement maturity for sustained conformity.
    """
    if rows_df is None or rows_df.empty:
        return None
    if "Clause" not in rows_df.columns or "Finding" not in rows_df.columns:
        return None
    conformity = rows_df[rows_df["Finding"].astype(str).str.strip() == "Conformity"].copy()
    if conformity.empty:
        return None
    # Compute Monitoring+Improvement average (the audit-vs-assurance pair).
    sub_cols = ["Monitoring Score", "Improvement Score"]
    present_cols = [c for c in sub_cols if c in conformity.columns]
    if not present_cols:
        return None
    avgs: list[float | None] = []
    for _, r in conformity.iterrows():
        scores: list[float] = []
        for c in present_cols:
            v = r.get(c)
            try:
                if v is None or (isinstance(v, float) and pd.isna(v)):
                    continue
                scores.append(float(v))
            except (TypeError, ValueError):
                continue
        avgs.append(sum(scores) / len(scores) if scores else None)
    conformity = conformity.assign(_mi_avg=avgs)
    weak = conformity[conformity["_mi_avg"].apply(
        lambda v: v is not None and v < ASSURANCE_LOW_THRESHOLD
    )]
    if weak.empty:
        return None
    by_clause = weak.groupby("Clause")
    candidates: list[dict] = []
    for clause, group in by_clause:
        if len(group) < MATURITY_GAP_CLUSTER_MIN_QUESTIONS:
            continue
        qids = [str(q).strip() for q in group.get("Question ID", []).tolist() if str(q).strip()]
        candidates.append({
            "clause": str(clause),
            "n": int(len(group)),
            "question_ids": qids,
            "threshold": ASSURANCE_LOW_THRESHOLD,
            "avg_mi": float(group["_mi_avg"].mean()),
        })
    if not candidates:
        return None
    candidates.sort(key=lambda c: -c["n"])
    return candidates[0]


def _detect_sparse_finding_distribution(rows_df: pd.DataFrame) -> dict | None:
    if rows_df.empty or "Matched Finding Rule ID" not in rows_df.columns:
        return None
    rules = rows_df["Matched Finding Rule ID"].apply(
        lambda v: "(fallback)"
        if str(v or "").strip().casefold() in {"", "none", "fallback", "n/a"}
        else str(v).strip()
    )
    counts = rules.value_counts()
    if counts.empty:
        return None
    total = int(counts.sum())
    top_rule = str(counts.index[0])
    top_count = int(counts.iloc[0])
    share = top_count / total
    if share <= RULE_CONCENTRATION_THRESHOLD:
        return None
    return {
        "rule_id": top_rule,
        "count": top_count,
        "total": total,
        "share": round(share, 2),
        "pct": round(share * 100, 1),
    }


# ─────────────────────────────────────────────────────────────────────────
# Public API
# ─────────────────────────────────────────────────────────────────────────

def extract_insights(
    rows_df: pd.DataFrame,
    question_library: pd.DataFrame | None = None,
) -> InsightSet:
    """Run every detector against the assessment data and return an InsightSet."""
    insights = InsightSet()
    if rows_df is None or rows_df.empty:
        return insights

    worst_layer = _detect_worst_layer_with_severity(rows_df)
    worst_clause = _detect_worst_clause_with_severity(rows_df)
    insights.worst_layer_with_severity = worst_layer
    insights.worst_clause_with_severity = worst_clause
    insights.layer_vs_clause_overlap = _detect_layer_vs_clause_overlap(
        rows_df, worst_layer, worst_clause
    )
    insights.high_impact_concentration = _detect_high_impact_concentration(rows_df)
    insights.maturity_gap_cluster = _detect_maturity_gap_cluster(rows_df)
    insights.operational_assurance_gap_cluster = _detect_operational_assurance_gap_cluster(rows_df)
    insights.governance_vs_operational = _detect_governance_vs_operational(rows_df)

    insights.single_owner_artifact = _detect_single_owner_artifact(rows_df)
    insights.uniform_answer_dimensions = _detect_uniform_answer_dimensions(rows_df)
    insights.skipped_override_pattern = _detect_skipped_override_pattern(rows_df)
    insights.sparse_finding_distribution = _detect_sparse_finding_distribution(rows_df)
    return insights


def _truncate_list(items: list[str], max_show: int = 4) -> str:
    if not items:
        return ""
    if len(items) <= max_show:
        return ", ".join(items)
    return ", ".join(items[:max_show]) + f" and {len(items) - max_show} more"


def build_executive_insight_paragraph(insights: InsightSet) -> str:
    """Return a 2-4 sentence integration paragraph that opens the report.

    Selection priority:
      1. Governance/operational characterization, if set.
      2. Worst layer with severity weighting, if it adds information beyond
         the count-based view.
      3. Maturity gap cluster, if present.
      4. Up to one consolidated data-quality sentence at the end.
    """
    sentences: list[str] = []

    char = insights.governance_vs_operational
    if char == "operational":
        sentences.append(
            "This assessment surfaces operational weakness rather than governance weakness."
        )
    elif char == "governance":
        sentences.append(
            "This assessment surfaces governance weakness rather than operational weakness."
        )
    elif char == "both":
        sentences.append(
            "This assessment surfaces weakness across both governance and operational clauses."
        )

    wl = insights.worst_layer_with_severity
    # Include the layer sentence only when the worst layer has meaningful
    # severity — otherwise a clean assessment shows a misleading "weak point".
    # Threshold: severity-weighted score ≥10 OR at least one Major/Critical
    # OR at least two High-CPS-Impact findings.
    wl_meaningful = (
        wl is not None
        and (
            wl.get("weighted_score", 0) >= CLAUSE_DOMINANCE_MIN_SEVERITY
            or wl.get("major_count", 0) >= 1
            or wl.get("high_impact_count", 0) >= 2
        )
    )
    if wl_meaningful:
        layer_name = wl["layer"]
        # Use "operational weak point" only when the layer is actually an
        # operational layer (L1..L7).  Governance and Cross-layer get neutral
        # phrasing.
        is_operational = layer_name.strip().upper().startswith(("L1", "L2", "L3", "L4", "L5", "L6", "L7"))
        if is_operational:
            lead = f"The {layer_name} layer is the operational weak point with a severity-weighted score of {wl['weighted_score']}"
        else:
            lead = f"The {layer_name} layer carries the heaviest severity-weighted score ({wl['weighted_score']})"
        extras = []
        if wl.get("major_count"):
            extras.append(f"{wl['major_count']} Major non-conformities")
        if wl.get("high_impact_count"):
            extras.append(f"{wl['high_impact_count']} at High CPS Impact")
        sentence = lead
        if extras:
            sentence += ", including " + " and ".join(extras)
        sentences.append(sentence + ".")

    cluster = insights.maturity_gap_cluster
    if cluster:
        qid_text = _truncate_list(cluster.get("question_ids", []))
        sentences.append(
            f"A cluster of {cluster['n']} questions in Clause {cluster['clause']} "
            f"({qid_text}) sits at IRDMO {cluster['current']} against a target of "
            f"{cluster['target']} — a {cluster['levels']}-level gap that warrants "
            "prioritized remediation."
        )

    dq_bits: list[str] = []
    if insights.single_owner_artifact:
        soa = insights.single_owner_artifact
        dq_bits.append(
            f"all {soa['count']} CAPAs are assigned to a single owner "
            f"({soa['owner']}), suggesting ownership has not yet been individually allocated"
        )
    if insights.uniform_answer_dimensions:
        dims = ", ".join(d["dimension"] for d in insights.uniform_answer_dimensions)
        dq_bits.append(
            f"Stage A dimensions ({dims}) show uniform answers across all rows"
        )
    if insights.skipped_override_pattern:
        n = insights.skipped_override_pattern["n_rows"]
        dq_bits.append(f"zero maturity overrides across {n} rows is unusual")
    if insights.sparse_finding_distribution:
        sfd = insights.sparse_finding_distribution
        dq_bits.append(
            f"{sfd['rule_id']} fired on {sfd['pct']}% of rows, suggesting rulebook concentration"
        )

    if dq_bits:
        prefix = "One data-quality note: " if len(dq_bits) == 1 else "Data-quality notes: "
        sentences.append(prefix + "; ".join(dq_bits) + ".")

    if not sentences:
        return (
            "This assessment shows broad conformity with no concentrated weakness. "
            "See section tables for distributions."
        )

    # Trim to the top 3 substantive sentences + the optional data-quality
    # sentence; keep total between 2 and 4 sentences.
    return " ".join(sentences[:4])


def build_data_quality_notes(insights: InsightSet) -> list[str]:
    """Return the numbered notes for Section 6 (Data Quality Notes).

    Empty list means 'no concerns detected' — callers render an explicit
    'no concerns' line in that case rather than rendering nothing at all.
    """
    notes: list[str] = []

    if insights.single_owner_artifact:
        soa = insights.single_owner_artifact
        notes.append(
            f"All {soa['count']} corrective actions are assigned to a single owner "
            f"({soa['owner']}). This is unusual at scale and likely indicates that "
            "ownership has not yet been individually allocated. Owner assignment "
            "should be reviewed before treating CAPAs as actionable."
        )

    if insights.uniform_answer_dimensions:
        dims = ", ".join(f"{d['dimension']} ({d['uniform_answer']} on {d['count']} of {d['total']} rows)" for d in insights.uniform_answer_dimensions)
        notes.append(
            "The following Stage A dimensions show uniform answers across all "
            f"assessed rows: {dims}. Verify these reflect actual assessed "
            "conditions rather than default or skipped inputs."
        )

    if insights.skipped_override_pattern:
        n = insights.skipped_override_pattern["n_rows"]
        notes.append(
            f"No maturity overrides were recorded across {n} assessed rows. Either "
            "the engine's IRDMO suggestions aligned perfectly with assessor "
            "judgment (rare in practice) or the override mechanism was not "
            "exercised. Review."
        )

    if insights.sparse_finding_distribution:
        sfd = insights.sparse_finding_distribution
        notes.append(
            f"A single finding rule ({sfd['rule_id']}) fired on {sfd['pct']}% of "
            "rows. This suggests either highly consistent assessment outcomes or "
            "an over-broad rule. Review Section 2.1."
        )

    return notes


# ─────────────────────────────────────────────────────────────────────────
# Threshold reference (used by Appendix A in the DOCX)
# ─────────────────────────────────────────────────────────────────────────

INSIGHT_THRESHOLDS: dict[str, str] = {
    "SINGLE_OWNER_THRESHOLD": f"{int(SINGLE_OWNER_THRESHOLD * 100)}% — share of CAPAs held by one owner that triggers the data-quality flag",
    "UNIFORM_ANSWER_THRESHOLD": f"{int(UNIFORM_ANSWER_THRESHOLD * 100)}% — share of identical answers in a Stage A dimension that triggers the uniform-answer note",
    "RULE_CONCENTRATION_THRESHOLD": f"{int(RULE_CONCENTRATION_THRESHOLD * 100)}% — share of rows on a single finding rule that triggers the rulebook-concentration note",
    "MATURITY_GAP_CLUSTER_MIN_QUESTIONS": f"{MATURITY_GAP_CLUSTER_MIN_QUESTIONS} — minimum questions sharing a large IRDMO gap in the same clause for the cluster narrative",
    "MATURITY_GAP_LEVELS_THRESHOLD": f"{MATURITY_GAP_LEVELS_THRESHOLD} — minimum IRDMO levels of gap (target − assessor) to count as 'large'",
    "HIGH_IMPACT_CONCENTRATION_THRESHOLD": f"{int(HIGH_IMPACT_CONCENTRATION_THRESHOLD * 100)}% — share of High/Critical-impact findings in one layer/clause that flags a localized risk",
    "LAYER_CLAUSE_OVERLAP_THRESHOLD": f"{int(LAYER_CLAUSE_OVERLAP_THRESHOLD * 100)}% — share of worst-layer rows that must fall in the worst-clause for the overlap insight",
    "CLAUSE_DOMINANCE_RATIO": f"{CLAUSE_DOMINANCE_RATIO}× — ratio between operational and governance severity-weighted scores beyond which one side is named",
    "MIN_GOV_OPS_TOTAL_SCORE": f"{MIN_GOV_OPS_TOTAL_SCORE} — minimum combined severity-weighted score before the governance-vs-operational characterization is attempted",
    "CLAUSE_DOMINANCE_MIN_SEVERITY": f"{CLAUSE_DOMINANCE_MIN_SEVERITY} — minimum severity-weighted score for a clause to enter the Focus Areas list",
    "UNIFORM_DIMENSION_MIN_ROWS": f"{UNIFORM_DIMENSION_MIN_ROWS} — minimum rows before the skipped-override note is meaningful",
}


# =========================================================================
# Milestone 5 — Audit-vs-Assurance diagnostic
# =========================================================================
#
# CEDAR-42001 produces two judgments per assessed question:
#   - Stage A : a Finding (Conformity / OFI / Minor NC / Major NC)
#   - Stage B : a 0-4 score on each of five maturity subdimensions
#
# The three subdimensions that constitute "operational assurance" are
# Monitoring, Improvement, and Cross-layer Integration.  Traceability and
# Operationalization are upstream / structural and are not part of the
# operational-assurance diagnostic.
#
# Score scale (from defaults.SCORE_DEFINITIONS):
#   0 = absent / not demonstrated
#   1 = ad hoc or informal
#   2 = partially implemented / repeatable but inconsistent
#   3 = defined and consistently applied
#   4 = measured, improved, and operationally used
#
# Threshold rationale:
#   < 1.5  → "Low"     : the operational machinery is ad hoc or absent
#   1.5 – 2.5 → "Medium"  : partial / repeatable but inconsistent
#   ≥ 2.5  → "High"    : defined and consistently applied or better

ASSURANCE_LOW_THRESHOLD = 1.5
ASSURANCE_HIGH_THRESHOLD = 2.5
COMPLIANT_UNASSURED_MIN_FOR_FOCUS_AREA = 3
FULLY_EXPOSED_MIN_FOR_FOCUS_AREA = 1

# Stage B subdimension columns that form the operational-assurance view.
# These names match ASSESSMENT_COLUMNS in defaults.py exactly.
OPERATIONAL_ASSURANCE_SUBDIMENSIONS = [
    "Monitoring Score",
    "Improvement Score",
    "Cross-layer Integration Score",
]

# Finding category groupings for matrix construction.  Match FINDINGS in
# defaults.py exactly — note the schema does NOT include "Critical NC".
NON_CONFORMITY_FINDINGS = ["Minor NC", "Major NC"]
CONFORMITY_FINDINGS = ["Conformity"]
OFI_FINDINGS = ["OFI"]
EXCLUDED_FROM_MATRIX = ["Not assessed"]

# Matrix row/column order (top→bottom, left→right).
MATRIX_FINDING_ROW_ORDER = ["Major NC", "Minor NC", "OFI", "Conformity"]
MATRIX_ASSURANCE_COL_ORDER = ["Low", "Medium", "High"]

# Closure Evidence classification keyword sets.  Starter sets; tune based on
# assessment experience.  Reviewable methodology artifact.
DOCUMENT_EVIDENCE_KEYWORDS = [
    "policy", "procedure", "document", "register", "soa",
    "standard operating", "manual", "guideline", "charter",
    "approval record", "approval", "sign-off", "sign off",
]
OPERATIONAL_EVIDENCE_KEYWORDS = [
    "log", "telemetry", "monitoring", "audit trail", "metric",
    "indicator", "drill", "test report", "observation", "exercise",
    "dashboard", "alert", "incident report", "review record",
]

# Color key for the matrix cells.  Each entry maps (Finding, AssuranceBin)
# to (label, hex_fill).  Used by both the in-app rendering and the DOCX
# table-cell shading.
MATRIX_CELL_KEY: dict[tuple[str, str], tuple[str, str]] = {
    ("Conformity", "High"):   ("Genuine assurance",                  "9BD49A"),
    ("Conformity", "Medium"): ("Adequate",                           "CFE9CF"),
    ("Conformity", "Low"):    ("Compliant but unassured",            "F4D35E"),
    ("OFI", "High"):          ("Improvement opportunities",          "9EC5E8"),
    ("OFI", "Medium"):        ("Improvement opportunities",          "9EC5E8"),
    ("OFI", "Low"):           ("Improvement opportunities",          "9EC5E8"),
    ("Minor NC", "High"):     ("Detected by mature monitoring",      "F0A04B"),
    ("Minor NC", "Medium"):   ("Exposed non-conformity",             "F0A04B"),
    ("Minor NC", "Low"):      ("Exposed non-conformity",             "F0A04B"),
    ("Major NC", "High"):     ("Mature monitoring caught it",        "E59B9B"),
    ("Major NC", "Medium"):   ("Major non-conformity, partial assurance", "C0001A"),
    ("Major NC", "Low"):      ("Fully exposed",                      "C0001A"),
}


# ─────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────

def classify_closure_evidence(text: Any) -> str:
    """Bucket a Closure Evidence cell into one of five categories."""
    if text is None:
        return "Absent"
    try:
        if isinstance(text, float) and pd.isna(text):
            return "Absent"
    except Exception:
        pass
    body = str(text).strip()
    if not body:
        return "Absent"
    text_lc = body.lower()
    has_doc = any(kw in text_lc for kw in DOCUMENT_EVIDENCE_KEYWORDS)
    has_op = any(kw in text_lc for kw in OPERATIONAL_EVIDENCE_KEYWORDS)
    if has_doc and has_op:
        return "Mixed"
    if has_op:
        return "Operational-signal"
    if has_doc:
        return "Document-only"
    return "Unclassified"


def compute_assurance_posture(row: Any) -> tuple[float, str]:
    """Average the three operational-assurance subscores and bin to Low/Medium/High.

    Accepts either a dict-like row or a pandas Series.  Rows with all three
    subscores missing return (nan, "Unknown") and are excluded from the matrix.
    """
    scores: list[float] = []
    for col in OPERATIONAL_ASSURANCE_SUBDIMENSIONS:
        try:
            v = row.get(col) if hasattr(row, "get") else row[col]
        except (KeyError, IndexError):
            continue
        if v is None:
            continue
        try:
            if isinstance(v, float) and pd.isna(v):
                continue
        except Exception:
            pass
        try:
            scores.append(float(v))
        except (TypeError, ValueError):
            continue
    if not scores:
        return float("nan"), "Unknown"
    avg = sum(scores) / len(scores)
    if avg < ASSURANCE_LOW_THRESHOLD:
        return avg, "Low"
    if avg < ASSURANCE_HIGH_THRESHOLD:
        return avg, "Medium"
    return avg, "High"


def _label_assurance_columns(rows_df: pd.DataFrame) -> pd.DataFrame:
    """Add internal _assurance_avg / _assurance_bin / _closure_type columns."""
    work = rows_df.copy() if isinstance(rows_df, pd.DataFrame) else pd.DataFrame(rows_df)
    avgs = []
    bins = []
    for _, r in work.iterrows():
        avg, bin_label = compute_assurance_posture(r)
        avgs.append(avg)
        bins.append(bin_label)
    work["_assurance_avg"] = avgs
    work["_assurance_bin"] = bins
    if "Closure Evidence" in work.columns:
        work["_closure_type"] = work["Closure Evidence"].apply(classify_closure_evidence)
    else:
        work["_closure_type"] = "Absent"
    return work


def compute_compliance_assurance_matrix(rows_df: pd.DataFrame) -> dict[str, Any]:
    """Cross-tabulate Stage A finding vs Stage B operational-assurance bin.

    Returns a dict with:
      - matrix : pd.DataFrame indexed by MATRIX_FINDING_ROW_ORDER with
        columns MATRIX_ASSURANCE_COL_ORDER; cell value = count.
      - compliant_unassured : DataFrame of rows where Finding == "Conformity"
        AND bin in {"Low", "Medium"}, sorted by ascending assurance average.
      - mature_monitoring   : DataFrame of rows where Finding in {"Minor NC",
        "Major NC"} AND bin == "High", sorted by descending assurance average.
      - fully_exposed       : DataFrame of rows where Finding == "Major NC"
        AND bin == "Low".
      - n_assessed          : count of rows after excluding Finding ==
        "Not assessed" and rows with assurance bin "Unknown".
      - n_conformity_assessed, n_compliant_unassured, n_nc_total,
        n_nc_with_high_assurance, n_fully_exposed : scalar counts.
      - excluded_unknown    : count of rows excluded because all three
        operational-assurance subscores were missing (debug-only).
    """
    if rows_df is None or rows_df.empty:
        empty_matrix = pd.DataFrame(
            0,
            index=MATRIX_FINDING_ROW_ORDER,
            columns=MATRIX_ASSURANCE_COL_ORDER,
        )
        empty_list = pd.DataFrame(columns=[
            "Question ID", "Subclause", "Audit Question", "Finding",
            "Monitoring Score", "Improvement Score", "Cross-layer Integration Score",
            "Operational-Assurance Average", "Closure Evidence Type",
        ])
        return {
            "matrix": empty_matrix,
            "compliant_unassured": empty_list,
            "mature_monitoring": empty_list,
            "fully_exposed": empty_list,
            "n_assessed": 0,
            "n_conformity_assessed": 0,
            "n_compliant_unassured": 0,
            "n_conformity_with_high_assurance": 0,
            "n_nc_total": 0,
            "n_nc_with_high_assurance": 0,
            "n_fully_exposed": 0,
            "excluded_unknown": 0,
        }

    labelled = _label_assurance_columns(rows_df)
    # Exclude "Not assessed" rows from every count in this diagnostic.
    excluded_na = labelled[labelled.get("Finding", pd.Series(dtype=str)).astype(str).isin(EXCLUDED_FROM_MATRIX)]
    in_scope = labelled[~labelled.get("Finding", pd.Series(dtype=str)).astype(str).isin(EXCLUDED_FROM_MATRIX)]
    excluded_unknown = int((in_scope["_assurance_bin"] == "Unknown").sum())
    if excluded_unknown:
        # Debug-only signal for renderers; not visible to users.
        import sys
        print(
            f"[reporting_insights] {excluded_unknown} rows excluded from "
            f"compliance/assurance matrix (all three operational-assurance "
            f"subscores missing).",
            file=sys.stderr,
        )

    matrix_rows = in_scope[in_scope["_assurance_bin"].isin(MATRIX_ASSURANCE_COL_ORDER)]
    matrix = pd.DataFrame(0, index=MATRIX_FINDING_ROW_ORDER, columns=MATRIX_ASSURANCE_COL_ORDER)
    for finding, group in matrix_rows.groupby("Finding"):
        if finding not in MATRIX_FINDING_ROW_ORDER:
            continue
        bin_counts = group["_assurance_bin"].value_counts()
        for bin_label, count in bin_counts.items():
            if bin_label in MATRIX_ASSURANCE_COL_ORDER:
                matrix.loc[finding, bin_label] = int(count)

    def _project(df: pd.DataFrame) -> pd.DataFrame:
        cols = [
            "Question ID", "Subclause", "Audit Question", "Finding",
            "Monitoring Score", "Improvement Score", "Cross-layer Integration Score",
            "_assurance_avg", "_closure_type",
        ]
        keep = [c for c in cols if c in df.columns]
        out = df[keep].rename(columns={
            "_assurance_avg": "Operational-Assurance Average",
            "_closure_type": "Closure Evidence Type",
        }).copy()
        if "Audit Question" in out.columns:
            out["Audit Question"] = out["Audit Question"].astype(str).apply(
                lambda x: x if len(x) <= 80 else x[:77] + "…"
            )
        return out

    compliant_unassured = _project(
        matrix_rows[
            (matrix_rows["Finding"] == "Conformity")
            & (matrix_rows["_assurance_bin"].isin(["Low", "Medium"]))
        ].sort_values("_assurance_avg", ascending=True)
    )
    mature_monitoring = _project(
        matrix_rows[
            (matrix_rows["Finding"].isin(NON_CONFORMITY_FINDINGS))
            & (matrix_rows["_assurance_bin"] == "High")
        ].sort_values("_assurance_avg", ascending=False)
    )
    fully_exposed = _project(
        matrix_rows[
            (matrix_rows["Finding"] == "Major NC")
            & (matrix_rows["_assurance_bin"] == "Low")
        ]
    )

    n_assessed = int(len(matrix_rows))
    n_conformity_assessed = int(matrix.loc["Conformity"].sum()) if "Conformity" in matrix.index else 0
    n_compliant_unassured = int(matrix.loc["Conformity", "Low"] + matrix.loc["Conformity", "Medium"]) if "Conformity" in matrix.index else 0
    n_conformity_with_high_assurance = int(matrix.loc["Conformity", "High"]) if "Conformity" in matrix.index else 0
    n_nc_total = int(matrix.loc["Major NC"].sum() + matrix.loc["Minor NC"].sum())
    n_nc_with_high_assurance = int(matrix.loc["Major NC", "High"] + matrix.loc["Minor NC", "High"])
    n_fully_exposed = int(matrix.loc["Major NC", "Low"])

    return {
        "matrix": matrix,
        "compliant_unassured": compliant_unassured.reset_index(drop=True),
        "mature_monitoring": mature_monitoring.reset_index(drop=True),
        "fully_exposed": fully_exposed.reset_index(drop=True),
        "n_assessed": n_assessed,
        "n_conformity_assessed": n_conformity_assessed,
        "n_compliant_unassured": n_compliant_unassured,
        "n_conformity_with_high_assurance": n_conformity_with_high_assurance,
        "n_nc_total": n_nc_total,
        "n_nc_with_high_assurance": n_nc_with_high_assurance,
        "n_fully_exposed": n_fully_exposed,
        "excluded_unknown": excluded_unknown,
    }


# ─────────────────────────────────────────────────────────────────────────
# Audit-vs-assurance opening paragraph (templated, deterministic)
# ─────────────────────────────────────────────────────────────────────────

AUDIT_ASSURANCE_LOCKED_PARAGRAPH = (
    "A traditional audit asks: does the documented control exist and conform "
    "to the standard? CEDAR-42001 asks two questions. Stage A applies "
    "prioritized conformity rules to determine whether the requirement is "
    "met. Stage B applies a CMMI-inspired maturity rubric across five "
    "dimensions — Traceability, Operationalization, Monitoring, Improvement, "
    "and Cross-layer Integration — to determine whether the requirement is "
    "operationally assured. A control that passes Stage A but scores low on "
    "Monitoring and Improvement is compliant on paper but unassured in "
    "operation. This is the gap between governance and assurance, and it is "
    "the framework's primary diagnostic surface."
)


def build_audit_assurance_paragraph(matrix_data: dict[str, Any], n_assessed: int | None = None) -> str:
    """Return the templated story paragraph for this assessment.

    Selection priority (first match wins):
      1. "primary gap detected"
      2. "acute exposure"
      3. "monitoring-mature"
      4. "balanced"
      5. "insufficient data"
      6. default fallback
    """
    if n_assessed is None:
        n_assessed = int(matrix_data.get("n_assessed", 0))
    n_compliant_unassured = int(matrix_data.get("n_compliant_unassured", 0))
    n_conformity_assessed = int(matrix_data.get("n_conformity_assessed", 0))
    n_fully_exposed = int(matrix_data.get("n_fully_exposed", 0))
    n_nc_total = int(matrix_data.get("n_nc_total", 0))
    n_nc_with_high_assurance = int(matrix_data.get("n_nc_with_high_assurance", 0))

    # Template 1: primary gap detected
    if (
        n_compliant_unassured >= 3
        and n_conformity_assessed > 0
        and n_compliant_unassured >= 0.30 * n_conformity_assessed
    ):
        pct = round(100.0 * n_compliant_unassured / n_conformity_assessed)
        sentence = (
            f"This assessment surfaces a substantive audit/assurance gap: "
            f"{n_compliant_unassured} of {n_conformity_assessed} conformity findings "
            f"({pct}%) have operational-assurance maturity below threshold. "
            "The organization would likely pass a traditional governance audit on "
            "these controls; CEDAR-42001 flags them as continuous-mitigation priorities."
        )
        if n_fully_exposed > 0:
            sentence += (
                f" Additionally, {n_fully_exposed} Major non-conformities sit in the "
                "'fully exposed' quadrant — neither passing the audit nor backed by "
                "mature monitoring."
            )
        return sentence

    # Template 2: acute exposure
    if n_fully_exposed >= 3:
        return (
            f"This assessment surfaces acute residual risk: {n_fully_exposed} Major "
            "non-conformities have low operational-assurance maturity, meaning "
            "monitoring and improvement machinery is absent in the very controls "
            "that already failed. These compound risks require remediation of the "
            "non-conformity AND uplift of the operational-assurance dimensions."
        )

    # Template 3: monitoring-mature
    if n_nc_total >= 3 and n_nc_with_high_assurance >= 0.50 * n_nc_total:
        pct = round(100.0 * n_nc_with_high_assurance / n_nc_total)
        return (
            f"This assessment surfaces a notable strength: {pct}% of non-conformities "
            "sit in the 'mature monitoring caught it' quadrant — the organization's "
            "monitoring and improvement maturity is detecting issues that governance "
            "documents alone would have missed. This is the operating mode "
            "CEDAR-42001 recommends as the target state."
        )

    # Template 4: balanced
    if n_compliant_unassured < 3 and n_fully_exposed == 0 and n_assessed >= 10:
        return (
            "The compliance/assurance picture in this assessment is balanced: "
            "conformity findings are predominantly backed by adequate operational-"
            "assurance maturity, and non-conformities are largely paired with "
            "monitoring infrastructure capable of detecting and improving them."
        )

    # Template 5: insufficient data
    if n_assessed < 10:
        return (
            f"The compliance/assurance picture in this assessment is preliminary: "
            f"with only {n_assessed} questions assessed, distribution across the "
            "diagnostic matrix is sparse. Expand assessment coverage before drawing "
            "programmatic conclusions."
        )

    return "See Section 2.5 for the assessment's full compliance/assurance distribution."


# Surface the milestone-5 thresholds for inclusion in Appendix A.
AUDIT_ASSURANCE_THRESHOLDS: dict[str, str] = {
    "ASSURANCE_LOW_THRESHOLD": f"avg < {ASSURANCE_LOW_THRESHOLD} → Low — operational machinery is ad hoc or absent",
    "ASSURANCE_HIGH_THRESHOLD": f"avg ≥ {ASSURANCE_HIGH_THRESHOLD} → High — defined and consistently applied or better",
    "COMPLIANT_UNASSURED_MIN_FOR_FOCUS_AREA": f"{COMPLIANT_UNASSURED_MIN_FOR_FOCUS_AREA} — minimum compliant-but-unassured rows for the Section 5 continuous-mitigation focus area",
    "FULLY_EXPOSED_MIN_FOR_FOCUS_AREA": f"{FULLY_EXPOSED_MIN_FOR_FOCUS_AREA} — minimum fully-exposed rows (Major NC + Low) for the acute-risk focus area",
    "OPERATIONAL_ASSURANCE_SUBDIMENSIONS": ", ".join(OPERATIONAL_ASSURANCE_SUBDIMENSIONS),
    "DOCUMENT_EVIDENCE_KEYWORDS": ", ".join(DOCUMENT_EVIDENCE_KEYWORDS),
    "OPERATIONAL_EVIDENCE_KEYWORDS": ", ".join(OPERATIONAL_EVIDENCE_KEYWORDS),
    "Compliant but Unassured": "Finding == 'Conformity' AND assurance bin in {'Low', 'Medium'}",
    "Fully Exposed": "Finding == 'Major NC' AND assurance bin == 'Low'",
}
