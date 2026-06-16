"""Stage B: maturity engine and corrective-action defaults."""

from __future__ import annotations

from statistics import mean


SCORE_KEYS = [
    "Traceability Score",
    "Operationalization Score",
    "Monitoring Score",
    "Improvement Score",
    "Cross-layer Integration Score",
]


def _score_values(scores: dict) -> list[int]:
    values = []
    for key in SCORE_KEYS:
        try:
            values.append(int(scores.get(key, 0)))
        except (TypeError, ValueError):
            values.append(0)
    return values


def suggest_maturity(scores: dict, finding: str) -> tuple[str, str]:
    """Suggest IRDMO using numeric maturity scores and finding gates."""
    values = _score_values(scores)
    avg = mean(values) if values else 0
    score_map = dict(zip(SCORE_KEYS, values))
    monitoring = score_map["Monitoring Score"]
    improvement = score_map["Improvement Score"]
    cross_layer = score_map["Cross-layer Integration Score"]
    low_scores = sum(1 for value in values if value <= 1)

    if finding == "Major NC":
        if low_scores >= 3:
            return "Initial", "Major NC caps maturity at Initial or Repeatable; most scores are absent or ad hoc."
        return "Repeatable", "Major NC caps maturity at Repeatable despite some demonstrated practices."

    if finding == "Minor NC":
        if avg < 1.5:
            return "Initial", "Minor NC caps maturity at Defined; the average score indicates ad hoc or absent practice."
        if avg < 2.5:
            return "Repeatable", "Minor NC caps maturity at Defined; practice is repeated but inconsistent or weakly evidenced."
        return "Defined", "Minor NC caps maturity at Defined; the process is mostly documented or standardized but has a requirement weakness."

    if finding in {"OFI", "Conformity"}:
        if avg < 1.5:
            return "Initial", "Average maturity score is below 1.5, indicating ad hoc or weakly demonstrated practice."
        if avg < 2.5:
            return "Repeatable", "Average maturity score is between 1.5 and 2.5, indicating repeated but inconsistent practice."
        if avg >= 2.5 and monitoring < 3:
            return "Defined", "The process appears defined, but Managed requires Monitoring Score of at least 3."
        if monitoring >= 3 and improvement < 3:
            return "Managed", "Monitoring is demonstrated, but Optimized requires stronger continual improvement."
        if monitoring >= 3 and improvement >= 3 and cross_layer >= 3:
            return "Optimized", "Monitoring, improvement, and cross-layer integration meet the Optimized gates."
        return "Managed", "Monitoring is demonstrated; Optimization gates are not fully met."

    return "Initial", "No conformity finding supports a higher maturity suggestion."


def generate_corrective_action(
    finding: str,
    selected_irdmo: str,
    cps_impact: str,
    cps_layer: str,
) -> dict[str, str]:
    """Generate editable placeholder corrective-action fields."""
    generic_evidence = (
        "documented procedure or register; approval record; responsible owner; "
        "implementation evidence; monitoring or review record; link to risks, controls, "
        "incidents, or CPS layers where applicable"
    )
    missing_capability = f"Capability related to {cps_layer or 'the assessed scope'} with {cps_impact or 'unspecified'} CPS impact."

    rules = {
        ("Major NC", "Initial"): (
            "Required capability absent or ineffective",
            "Establish the required process/control, assign ownership, define minimum evidence, perform immediate risk treatment, and verify implementation.",
        ),
        ("Major NC", "Repeatable"): (
            "Systemic implementation weakness",
            "Standardize the process, close evidence gaps, expand scope, and verify effectiveness across affected AI-CPS layers.",
        ),
        ("Minor NC", "Repeatable"): (
            "Partial or inconsistent implementation",
            "Complete the required evidence, standardize execution, and ensure the requirement is applied consistently.",
        ),
        ("Minor NC", "Defined"): (
            "Scope or evidence weakness",
            "Strengthen traceability, expand scope coverage, and add review records.",
        ),
        ("OFI", "Defined"): (
            "Improvement opportunity",
            "Add operational metrics, clearer traceability, review cadence, or stronger evidence linkage.",
        ),
        ("OFI", "Managed"): (
            "Optimization opportunity",
            "Improve feedback loops, thresholds, trend analysis, and continual improvement mechanisms.",
        ),
    }

    if finding == "Conformity":
        gap_type = "None"
        action = "Maintain periodic review and evidence retention."
    else:
        gap_type, action = rules.get(
            (finding, selected_irdmo),
            (
                "Assessment gap",
                "Review the requirement, close evidence gaps, assign ownership, and verify implementation effectiveness.",
            ),
        )

    return {
        "Gap Type": gap_type,
        "Missing Capability": missing_capability,
        "Corrective Action": action,
        "Evidence Required": generic_evidence,
    }

