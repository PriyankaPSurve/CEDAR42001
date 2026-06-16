"""Pure Python CEDAR-42001 assessment runner."""

from __future__ import annotations

from typing import Any

import pandas as pd

from .conformity import classify_finding
from .data_model import get_irdmo_description
from .defaults import ASSESSMENT_COLUMNS, IRDMO_LEVELS
from .maturity import SCORE_KEYS, generate_corrective_action, suggest_maturity
from .rulebook import (
    evaluate_finding_rules,
    evaluate_maturity_rules,
    generate_action_from_rulebook,
    get_target_maturity,
)


def run_assessment(
    question: dict | pd.Series,
    finding_inputs: dict,
    scores: dict,
    rulebook: dict,
    maturity_rubric: pd.DataFrame | None = None,
    assessor_irdmo: str | None = None,
    override_rationale: str = "",
) -> dict:
    """Run one CEDAR-42001 assessment row without Streamlit."""
    q = question.to_dict() if isinstance(question, pd.Series) else dict(question or {})
    inputs = dict(finding_inputs or {})
    resolved_scores = {key: scores.get(key, 0) for key in SCORE_KEYS}

    applicable = _clean(inputs.get("Applicable?"))
    control_established = _clean(inputs.get("Control Established?"))
    legacy_requirement = _clean(inputs.get("Requirement Exists?"))
    if not applicable:
        applicable, control_established = _from_legacy_requirement(legacy_requirement, control_established)
    if not legacy_requirement:
        legacy_requirement = _legacy_requirement_value(applicable, control_established)
    inputs["Applicable?"] = applicable
    inputs["Control Established?"] = control_established
    inputs["Requirement Exists?"] = legacy_requirement

    if _has_table(rulebook, "finding_decision_rules"):
        finding, finding_rationale, matched_finding_rule_id = evaluate_finding_rules(
            inputs,
            _table(rulebook, "finding_decision_rules"),
        )
        finding_rule_explanation = finding_rationale
    else:
        finding, finding_rationale = classify_finding(inputs)
        matched_finding_rule_id = "Fallback"
        finding_rule_explanation = finding_rationale

    if _has_table(rulebook, "maturity_decision_rules"):
        suggested_irdmo, maturity_rationale, matched_maturity_rule_id = evaluate_maturity_rules(
            resolved_scores,
            finding,
            _table(rulebook, "maturity_decision_rules"),
        )
        maturity_rule_explanation = maturity_rationale
    else:
        suggested_irdmo, maturity_rationale = suggest_maturity(resolved_scores, finding)
        matched_maturity_rule_id = "Fallback"
        maturity_rule_explanation = maturity_rationale

    selected_irdmo = assessor_irdmo or suggested_irdmo
    applied_override_rationale = override_rationale if assessor_irdmo and assessor_irdmo != suggested_irdmo else ""
    maturity_rubric = maturity_rubric if isinstance(maturity_rubric, pd.DataFrame) else pd.DataFrame()
    irdmo_description = get_irdmo_description(_clean(q.get("Question ID")), selected_irdmo, maturity_rubric)

    cps_impact = _clean(inputs.get("CPS Impact"))
    safety_security_critical = _clean(inputs.get("Safety/Security Critical?"))
    cps_layer = _clean(inputs.get("CPS Layer") or q.get("CPS Layer"))
    if _has_table(rulebook, "target_maturity_rules"):
        min_target, stretch_target, target_rationale, matched_target_rule_id = get_target_maturity(
            cps_impact,
            safety_security_critical,
            _table(rulebook, "target_maturity_rules"),
        )
    else:
        min_target, stretch_target, target_rationale, matched_target_rule_id = (
            "",
            "",
            "No Controls Library target rules loaded.",
            "Fallback",
        )

    maturity_improvement_needed = "Yes" if _maturity_below(selected_irdmo, min_target) else "No"

    if _has_table(rulebook, "action_templates") or _has_table(rulebook, "requirement_mapping_library"):
        generated = generate_action_from_rulebook(
            rulebook,
            q.get("Subclause", ""),
            finding,
            selected_irdmo,
            cps_impact,
            cps_layer,
            safety_security_critical,
        )
    else:
        generated = generate_corrective_action(finding, selected_irdmo, cps_impact, cps_layer)
        generated.update(
            {
                "Action Type": "Maintain / Maturity Improvement" if finding == "Conformity" else "Targeted CAPA",
                "Required Action Sections": "",
                "Closure Evidence": generated.get("Evidence Required", ""),
                "Target Maturity": min_target,
                "Stretch Target Maturity": stretch_target,
                "Matched Target Rule ID": matched_target_rule_id,
                "Matched Action Template ID": "Fallback",
                "Key Chain": "",
            }
        )

    row = {
        "Question ID": q.get("Question ID", ""),
        "Clause": q.get("Clause", ""),
        "Subclause": q.get("Subclause", ""),
        "Audit Question": q.get("Audit Question", ""),
        "CPS Layer": cps_layer,
        "Observation": inputs.get("Observation", ""),
        "Applicable?": applicable,
        "Control Established?": control_established,
        "Requirement Exists?": legacy_requirement,
        "Required Evidence Exists?": inputs.get("Required Evidence Exists?", ""),
        "Implemented?": inputs.get("Implemented?", ""),
        "Scope Adequate?": inputs.get("Scope Adequate?", ""),
        "Systemic Issue?": inputs.get("Systemic Issue?", ""),
        "Repeated Issue?": inputs.get("Repeated Issue?", ""),
        "CPS Impact": cps_impact,
        "Safety/Security Critical?": safety_security_critical,
        "Finding": finding,
        "Finding Rationale": finding_rationale,
        "Matched Finding Rule ID": matched_finding_rule_id,
        "Finding Rule Explanation": finding_rule_explanation,
        "Traceability Score": resolved_scores["Traceability Score"],
        "Operationalization Score": resolved_scores["Operationalization Score"],
        "Monitoring Score": resolved_scores["Monitoring Score"],
        "Improvement Score": resolved_scores["Improvement Score"],
        "Cross-layer Integration Score": resolved_scores["Cross-layer Integration Score"],
        "Suggested IRDMO": suggested_irdmo,
        "Assessor-selected IRDMO": selected_irdmo,
        "IRDMO Description": irdmo_description,
        "Maturity Rationale": maturity_rationale,
        "Matched Maturity Rule ID": matched_maturity_rule_id,
        "Maturity Rule Explanation": maturity_rule_explanation,
        "Maturity Override Rationale": applied_override_rationale,
        "Matched Target Rule ID": generated.get("Matched Target Rule ID", matched_target_rule_id),
        "Minimum Target Maturity": generated.get("Target Maturity", min_target),
        "Stretch Target Maturity": generated.get("Stretch Target Maturity", stretch_target),
        "Maturity Improvement Needed": maturity_improvement_needed,
        "Matched Action Template ID": generated.get("Matched Action Template ID", ""),
        "Action Type": generated.get("Action Type", ""),
        "Gap Type": generated.get("Gap Type", ""),
        "Missing Capability": generated.get("Missing Capability", ""),
        "Corrective Action": generated.get("Corrective Action", ""),
        "Evidence Required": generated.get("Evidence Required", ""),
        "Required Action Sections": generated.get("Required Action Sections", ""),
        "Closure Evidence": generated.get("Closure Evidence", ""),
        "Key Chain": generated.get("Key Chain", ""),
        "Owner": inputs.get("Owner", ""),
        "Status": inputs.get("Status", "Open"),
        "Remarks": inputs.get("Remarks", target_rationale),
    }
    return {column: row.get(column, "") for column in ASSESSMENT_COLUMNS}


def _has_table(rulebook: dict, sheet: str) -> bool:
    table = _table(rulebook, sheet)
    return not table.empty


def _table(rulebook: dict, sheet: str) -> pd.DataFrame:
    value = rulebook.get(sheet) if isinstance(rulebook, dict) else None
    return value if isinstance(value, pd.DataFrame) else pd.DataFrame()


def _maturity_below(selected: str, target: str) -> bool:
    if selected not in IRDMO_LEVELS or target not in IRDMO_LEVELS:
        return False
    return IRDMO_LEVELS.index(selected) < IRDMO_LEVELS.index(target)


def _from_legacy_requirement(requirement_exists: str, control_established: str) -> tuple[str, str]:
    if requirement_exists == "No":
        return "Yes", control_established or "No"
    if requirement_exists == "Not assessed":
        return "Not assessed", control_established or "No"
    if requirement_exists == "Yes":
        return "Yes", control_established or "Yes"
    return "Not assessed", control_established or "No"


def _legacy_requirement_value(applicable: str, control_established: str) -> str:
    if applicable in {"No", "Not assessed"}:
        return "Not assessed"
    return "Yes"


def _clean(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()
