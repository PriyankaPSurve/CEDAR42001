"""Stage A: rule-based conformity engine."""

from __future__ import annotations


def _norm(value: object) -> str:
    return str(value or "").strip().lower()


def _resolve_applicability(inputs: dict) -> tuple[str, str]:
    applicable = _norm(inputs.get("Applicable?"))
    established = _norm(inputs.get("Control Established?"))
    legacy_requirement = _norm(inputs.get("Requirement Exists?"))

    if not applicable and legacy_requirement:
        if legacy_requirement == "not assessed":
            applicable = "not assessed"
        elif legacy_requirement == "no":
            applicable = "yes"
            established = established or "no"
        elif legacy_requirement == "yes":
            applicable = "yes"
            established = established or "yes"
        elif legacy_requirement == "partial":
            applicable = "yes"
            established = established or "partial"

    return applicable or "not assessed", established or "yes"


def classify_finding(inputs: dict) -> tuple[str, str]:
    """Classify finding from requirement satisfaction logic only."""
    applicable, control_established = _resolve_applicability(inputs)
    evidence_exists = _norm(inputs.get("Required Evidence Exists?"))
    implemented = _norm(inputs.get("Implemented?"))
    scope_adequate = _norm(inputs.get("Scope Adequate?"))
    systemic_issue = _norm(inputs.get("Systemic Issue?"))
    repeated_issue = _norm(inputs.get("Repeated Issue?"))
    safety_security_critical = _norm(inputs.get("Safety/Security Critical?"))
    cps_impact = str(inputs.get("CPS Impact") or "").strip()
    improvement_desirable = bool(inputs.get("Improvement desirable but no requirement violation?"))

    high_or_systemic_or_critical = (
        cps_impact == "High" or systemic_issue == "yes" or safety_security_critical == "yes"
    )
    severe_partial_context = (
        (cps_impact == "High" and (systemic_issue == "yes" or repeated_issue == "yes" or safety_security_critical == "yes"))
        or (safety_security_critical == "yes" and (systemic_issue == "yes" or repeated_issue == "yes"))
    )

    if applicable in {"no", "not assessed"}:
        return "Not assessed", "The audit question/control is not applicable or was not assessed for this scope."

    if control_established == "no":
        if high_or_systemic_or_critical:
            return "Major NC", "The required process/control is not established and the issue is high impact, systemic, or safety/security critical."
        return "Minor NC", "The required process/control is not established, but the deficiency is not clearly systemic, high impact, or safety/security critical."

    if evidence_exists == "no" and applicable == "yes":
        if high_or_systemic_or_critical:
            return "Major NC", "Required evidence is absent and the issue is systemic, safety/security critical, or linked to high AI-CPS impact."
        return "Minor NC", "Required evidence is absent, but the deficiency is not clearly systemic or high impact."

    if implemented == "no":
        if high_or_systemic_or_critical:
            return "Major NC", "The required process/control is not implemented and the issue is systemic, safety/security critical, or high impact."
        return "Minor NC", "The required process/control is not implemented locally or in a limited scope."

    if "partial" in {control_established, evidence_exists, implemented, scope_adequate}:
        if severe_partial_context:
            return "Major NC", "The requirement is only partially satisfied in a high-impact, repeated, systemic, or safety/security-critical context."
        return "Minor NC", "The requirement is partially implemented, weakly evidenced, or incomplete in scope."

    if evidence_exists == "yes" and implemented == "yes" and scope_adequate == "yes":
        if improvement_desirable:
            return "OFI", "The requirement is met, but implementation could be strengthened."
        return "Conformity", "The requirement is satisfied for the assessed scope."

    return "Not assessed", "Inputs are incomplete or inconsistent; the requirement could not be classified."
