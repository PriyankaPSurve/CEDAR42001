"""Executable Controls Library rulebook for CEDAR-42001."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from statistics import mean
from typing import Any

import pandas as pd


REQUIRED_SHEETS = [
    "requirement_mapping_library",
    "finding_decision_rules",
    "maturity_decision_rules",
    "score_definitions",
    "target_maturity_rules",
    "action_templates",
]

SHEET_ALIASES = {
    "score_definition": "score_definitions",
}
_SHEET_ALIAS_LOOKUP = {key.casefold(): value for key, value in SHEET_ALIASES.items()}

FINDING_VALUES = {"Major NC", "Minor NC", "OFI", "Conformity", "Not assessed"}
ACTION_TYPES = {
    "Full CAPA",
    "Targeted CAPA",
    "Improvement Action",
    "Maintain / Maturity Improvement",
}

REQUIREMENT_MAPPING_RETURN_FIELDS = [
    "Requirement Intent",
    "Expected Evidence",
    "Common Gap Types",
    "Related Annex A Controls",
    "Finding Logic",
    "Action Type",
    "Action",
    "Closure Evidence",
    "Key Chain",
]

FINDING_RULE_COLUMNS = [
    "Rule Priority",
    "Rule ID",
    "Applicable?",
    "Control Established?",
    "Requirement Exists?",
    "Required Evidence Exists?",
    "Implemented?",
    "Scope Adequate?",
    "Systemic Issue?",
    "Repeated Issue?",
    "CPS Impact",
    "Safety/Security Critical?",
    "Improvement Desirable?",
    "Finding",
    "Rule Explanation",
]
FINDING_RULE_REQUIRED_COLUMNS = [
    "Rule Priority",
    "Rule ID",
    "Required Evidence Exists?",
    "Implemented?",
    "Scope Adequate?",
    "Systemic Issue?",
    "Repeated Issue?",
    "CPS Impact",
    "Improvement Desirable?",
    "Finding",
    "Rule Explanation",
]

MATURITY_GATE_COLUMNS = [
    "Average Score Min",
    "Average Score Max",
    "Monitoring Score Min",
    "Monitoring Score Max",
    "Improvement Score Min",
    "Improvement Score Max",
    "Cross-layer Score Min",
    "Cross-layer Score Max",
]

SCORE_KEYS = [
    "Traceability Score",
    "Operationalization Score",
    "Monitoring Score",
    "Improvement Score",
    "Cross-layer Integration Score",
]


COLUMN_ALIASES = {
    "Applicability": "Applicable?",
    "Applicable": "Applicable?",
    "Control Established": "Control Established?",
    "Safety Critical?": "Safety/Security Critical?",
    "Security Critical?": "Safety/Security Critical?",
    "Safety Security Critical?": "Safety/Security Critical?",
    "Avg Min": "Average Score Min",
    "Avg Max": "Average Score Max",
    "Average Min": "Average Score Min",
    "Average Max": "Average Score Max",
    "Average Score Minimum": "Average Score Min",
    "Average Score Maximum": "Average Score Max",
    "Mon Min": "Monitoring Score Min",
    "Mon Max": "Monitoring Score Max",
    "Monitoring Min": "Monitoring Score Min",
    "Monitoring Max": "Monitoring Score Max",
    "Imp Min": "Improvement Score Min",
    "Imp Max": "Improvement Score Max",
    "Improvement Min": "Improvement Score Min",
    "Improvement Max": "Improvement Score Max",
    "Cross Min": "Cross-layer Score Min",
    "Cross Max": "Cross-layer Score Max",
    "Cross-layer Min": "Cross-layer Score Min",
    "Cross-layer Max": "Cross-layer Score Max",
    "Cross-layer Integration Min": "Cross-layer Score Min",
    "Cross-layer Integration Max": "Cross-layer Score Max",
}
_COLUMN_ALIAS_LOOKUP = {key.casefold(): value for key, value in COLUMN_ALIASES.items()}


def load_controls_library(uploaded_file_or_path: Any) -> dict[str, Any]:
    """Load and normalize a Controls Library workbook."""
    warnings: list[str] = []
    if uploaded_file_or_path is None:
        return {"warnings": ["No Controls Library supplied."]}

    try:
        source = Path(uploaded_file_or_path)
        payload: Any = source
    except TypeError:
        source = None
        payload = uploaded_file_or_path

    if source is None and hasattr(uploaded_file_or_path, "getvalue"):
        payload = BytesIO(uploaded_file_or_path.getvalue())

    try:
        workbook = pd.read_excel(payload, sheet_name=None, engine="openpyxl")
    except Exception as exc:
        return {"warnings": [f"Controls Library could not be loaded: {exc}"]}

    rulebook: dict[str, Any] = {"warnings": warnings}
    seen: set[str] = set()
    for sheet_name, df in workbook.items():
        clean_sheet = _clean_text(sheet_name)
        canonical_sheet = _SHEET_ALIAS_LOOKUP.get(clean_sheet.casefold(), clean_sheet)
        if canonical_sheet in seen:
            warnings.append(f"Duplicate sheet '{canonical_sheet}' found. Using the first occurrence.")
            continue
        seen.add(canonical_sheet)

        clean_df = df.copy()
        clean_df.columns = [_canonical_column(_clean_text(col)) for col in clean_df.columns]
        rulebook[canonical_sheet] = clean_df

    validation_warnings = validate_controls_library(rulebook)
    warnings.extend(validation_warnings)
    return rulebook


def validate_controls_library(rulebook: dict[str, Any]) -> list[str]:
    """Validate required Controls Library sheets, columns, and controlled values."""
    warnings: list[str] = []
    if not isinstance(rulebook, dict):
        return ["Controls Library is not a valid rulebook object."]

    for sheet in REQUIRED_SHEETS:
        if sheet not in rulebook or not isinstance(rulebook.get(sheet), pd.DataFrame):
            warnings.append(f"Missing required sheet: {sheet}.")

    _require_columns(
        rulebook,
        "requirement_mapping_library",
        ["Subclause ID", "Finding"],
        warnings,
    )
    _require_columns(rulebook, "finding_decision_rules", FINDING_RULE_REQUIRED_COLUMNS, warnings)
    finding_rules = _df(rulebook, "finding_decision_rules")
    if not finding_rules.empty and not (
        "Requirement Exists?" in finding_rules.columns
        or {"Applicable?", "Control Established?"}.issubset(finding_rules.columns)
    ):
        warnings.append(
            "finding_decision_rules should contain either legacy Requirement Exists? "
            "or the CEDAR-42001 Applicable? and Control Established? columns."
        )
    _require_columns(
        rulebook,
        "maturity_decision_rules",
        ["Rule Priority", "Rule ID", "Finding", *MATURITY_GATE_COLUMNS, "Suggested IRDMO"],
        warnings,
    )
    _require_columns(
        rulebook,
        "target_maturity_rules",
        ["CPS Impact", "Safety/Security Critical?", "Minimum Target Maturity", "Stretch Target Maturity"],
        warnings,
    )
    target_rules = _df(rulebook, "target_maturity_rules")
    if not target_rules.empty and "Rule ID" not in target_rules.columns:
        warnings.append("target_maturity_rules has no Rule ID column; target-rule trace IDs will be blank.")
    _require_columns(
        rulebook,
        "action_templates",
        ["Finding", "Action Type", "Required Action Sections"],
        warnings,
    )
    action_templates = _df(rulebook, "action_templates")
    if not action_templates.empty and "Rule ID" not in action_templates.columns and "Template ID" not in action_templates.columns:
        warnings.append("action_templates has no Rule ID or Template ID column; action-template trace IDs will be blank.")
    _require_columns(
        rulebook,
        "score_definitions",
        ["Score Dimension", "Score", "Meaning"],
        warnings,
    )

    mapping = _df(rulebook, "requirement_mapping_library")
    if not mapping.empty and {"Subclause ID", "Finding"}.issubset(mapping.columns):
        dup_cols = ["Subclause ID", "Finding"]
        keys = mapping.copy()
        keys["Subclause ID"] = keys["Subclause ID"].apply(_normalize_id)
        keys["Finding"] = keys["Finding"].apply(_clean_text)
        if "CPS Layer" in keys.columns:
            keys["CPS Layer"] = keys["CPS Layer"].apply(_layer_code)
            dup_cols.append("CPS Layer")
        if "Risk Context Key" in keys.columns:
            keys["Risk Context Key"] = keys["Risk Context Key"].apply(_norm)
            dup_cols.append("Risk Context Key")
        duplicate_count = int(keys.duplicated(subset=dup_cols).sum())
        if duplicate_count:
            warnings.append(
                "requirement_mapping_library contains duplicate "
                f"{' + '.join(dup_cols)} rows ({duplicate_count} duplicate rows)."
            )
        _warn_unrecognized(mapping, "Finding", FINDING_VALUES, "requirement_mapping_library", warnings)
        _warn_unrecognized(mapping, "Action Type", ACTION_TYPES, "requirement_mapping_library", warnings)

    _warn_unrecognized(_df(rulebook, "finding_decision_rules"), "Finding", FINDING_VALUES, "finding_decision_rules", warnings)
    _warn_unrecognized(_df(rulebook, "maturity_decision_rules"), "Finding", FINDING_VALUES, "maturity_decision_rules", warnings)
    _warn_unrecognized(_df(rulebook, "action_templates"), "Finding", FINDING_VALUES, "action_templates", warnings)
    _warn_unrecognized(_df(rulebook, "action_templates"), "Action Type", ACTION_TYPES, "action_templates", warnings)
    return warnings


def get_requirement_mapping(
    rulebook: dict[str, Any],
    subclause_id: Any,
    finding: Any,
    cps_layer: Any = "",
    risk_context_key: Any = "",
) -> dict[str, str]:
    """Return the most specific requirement mapping row for the given keys.

    Specificity order (most specific first):
      1. Subclause x Finding x Layer x Risk
      2. Subclause x Finding x Layer            (row Risk blank)
      3. Subclause x Finding x Risk             (row Layer blank)
      4. Subclause x Finding                    (row Layer and Risk blank; generic fallback)
    A blank Layer or Risk cell in a row is a wildcard for that dimension.
    Backward compatible: if the CPS Layer / Risk Context Key columns are absent,
    every lookup resolves to the generic tier (identical to prior behavior).
    """
    empty = {field: "" for field in REQUIREMENT_MAPPING_RETURN_FIELDS}
    mapping = _df(rulebook, "requirement_mapping_library")
    if mapping.empty or "Subclause ID" not in mapping or "Finding" not in mapping:
        return empty

    subclause_key = _normalize_id(subclause_id)
    finding_key = _norm(finding)
    in_layer = _layer_code(cps_layer)
    in_risk = _norm(risk_context_key)

    work = mapping.copy()
    work["_subclause_key"] = work["Subclause ID"].apply(_normalize_id)
    work["_finding_key"] = work["Finding"].apply(_norm)
    work["_layer_key"] = work["CPS Layer"].apply(_layer_code) if "CPS Layer" in work.columns else ""
    work["_risk_key"] = work["Risk Context Key"].apply(_norm) if "Risk Context Key" in work.columns else ""

    base = work[(work["_subclause_key"] == subclause_key) & (work["_finding_key"] == finding_key)]
    if base.empty:
        return empty

    tiers = []
    if in_layer and in_risk:
        tiers.append(base[(base["_layer_key"] == in_layer) & (base["_risk_key"] == in_risk)])
    if in_layer:
        tiers.append(base[(base["_layer_key"] == in_layer) & (base["_risk_key"] == "")])
    if in_risk:
        tiers.append(base[(base["_layer_key"] == "") & (base["_risk_key"] == in_risk)])
    tiers.append(base[(base["_layer_key"] == "") & (base["_risk_key"] == "")])  # generic
    tiers.append(base)  # absolute fallback: any matching subclause+finding

    for tier in tiers:
        if not tier.empty:
            row = tier.iloc[0]
            return {field: _clean_text(row.get(field, "")) for field in REQUIREMENT_MAPPING_RETURN_FIELDS}
    return empty


def get_requirement_rows(rulebook: dict[str, Any], subclause_id: Any) -> pd.DataFrame:
    """Return all requirement mapping rows for a subclause."""
    mapping = _df(rulebook, "requirement_mapping_library")
    if mapping.empty or "Subclause ID" not in mapping:
        return pd.DataFrame()

    subclause_key = _normalize_id(subclause_id)
    work = mapping.copy()
    work["_subclause_key"] = work["Subclause ID"].apply(_normalize_id)
    return work[work["_subclause_key"] == subclause_key].drop(columns=["_subclause_key"])


def evaluate_finding_rules(inputs: dict[str, Any], finding_rules: pd.DataFrame) -> tuple[str, str, str]:
    """Evaluate finding decision rules in priority order."""
    rules = _sort_rules(finding_rules)
    if rules.empty:
        return "Not assessed", "No finding decision rules are available.", ""

    for _, rule in rules.iterrows():
        if _rule_matches_inputs(rule, inputs):
            return (
                _clean_text(rule.get("Finding", "Not assessed")) or "Not assessed",
                _clean_text(rule.get("Rule Explanation", "")),
                _clean_text(rule.get("Rule ID", "")),
            )
    return "Not assessed", "No finding decision rule matched the provided inputs.", ""


def evaluate_maturity_rules(
    scores: dict[str, Any],
    finding: Any,
    maturity_rules: pd.DataFrame,
) -> tuple[str, str, str]:
    """Evaluate maturity rules separately from finding classification."""
    values = [_to_float(scores.get(key), 0.0) for key in SCORE_KEYS]
    avg = mean(values) if values else 0.0
    monitoring = _to_float(scores.get("Monitoring Score"), 0.0)
    improvement = _to_float(scores.get("Improvement Score"), 0.0)
    cross_layer = _to_float(scores.get("Cross-layer Integration Score"), 0.0)

    rules = _sort_rules(maturity_rules)
    if rules.empty:
        return "Initial", "No maturity decision rules are available.", ""

    for _, rule in rules.iterrows():
        if not _value_matches(rule.get("Finding"), finding):
            continue
        if not _within_gate(avg, rule.get("Average Score Min"), rule.get("Average Score Max")):
            continue
        # "Not gated" means the score dimension is deliberately ignored by that rule.
        if not _within_gate(monitoring, rule.get("Monitoring Score Min"), rule.get("Monitoring Score Max")):
            continue
        if not _within_gate(improvement, rule.get("Improvement Score Min"), rule.get("Improvement Score Max")):
            continue
        if not _within_gate(cross_layer, rule.get("Cross-layer Score Min"), rule.get("Cross-layer Score Max")):
            continue

        explanation = _clean_text(rule.get("Rule Explanation", ""))
        if not explanation:
            explanation = (
                f"Matched maturity rule using average score {avg:.2f}, finding {finding}, "
                "and applicable score gates."
            )
        return (
            _clean_text(rule.get("Suggested IRDMO", "Initial")) or "Initial",
            explanation,
            _clean_text(rule.get("Rule ID", "")),
        )

    return "Initial", "No maturity decision rule matched; defaulted to Initial.", ""


def get_target_maturity(
    cps_impact: Any,
    safety_security_critical: Any,
    target_rules: pd.DataFrame,
) -> tuple[str, str, str, str]:
    """Return minimum and stretch target maturity for CPS risk context."""
    if target_rules is None or target_rules.empty:
        return "", "", "No target maturity rules are available.", ""

    for _, row in target_rules.iterrows():
        if _value_matches(row.get("CPS Impact"), cps_impact) and _value_matches(
            row.get("Safety/Security Critical?"), safety_security_critical
        ):
            minimum = _clean_text(row.get("Minimum Target Maturity", ""))
            stretch = _clean_text(row.get("Stretch Target Maturity", ""))
            matched_rule_id = _clean_text(row.get("Rule ID", "")) if "Rule ID" in target_rules.columns else ""
            rationale = (
                f"Target maturity matched CPS Impact '{_clean_text(cps_impact)}' and "
                f"Safety/Security Critical? '{_clean_text(safety_security_critical)}'."
            )
            return minimum, stretch, rationale, matched_rule_id
    return "", "", "No target maturity rule matched the selected CPS context.", ""


def get_action_template(finding: Any, action_templates: pd.DataFrame) -> dict[str, str]:
    """Return the generic action template for a finding."""
    empty = {"Action Type": "", "Required Action Sections": "", "Matched Action Template ID": ""}
    if action_templates is None or action_templates.empty or "Finding" not in action_templates:
        return empty
    id_col = "Rule ID" if "Rule ID" in action_templates.columns else "Template ID" if "Template ID" in action_templates.columns else ""

    for _, row in action_templates.iterrows():
        if _value_matches(row.get("Finding"), finding):
            return {
                "Action Type": _clean_text(row.get("Action Type", "")),
                "Required Action Sections": _clean_text(row.get("Required Action Sections", "")),
                "Matched Action Template ID": _clean_text(row.get(id_col, "")) if id_col else "",
            }
    return empty


def generate_action_from_rulebook(
    rulebook: dict[str, Any],
    subclause_id: Any,
    finding: Any,
    selected_irdmo: Any,
    cps_impact: Any,
    cps_layer: Any,
    safety_security_critical: Any,
) -> dict[str, str]:
    """Generate editable action text from subclause rules and generic templates."""
    risk_context_key = _risk_context_key(cps_impact, safety_security_critical)
    mapping = get_requirement_mapping(rulebook, subclause_id, finding, cps_layer, risk_context_key)
    template = get_action_template(finding, _df(rulebook, "action_templates"))
    min_target, stretch_target, _, matched_target_rule_id = get_target_maturity(
        cps_impact,
        safety_security_critical,
        _df(rulebook, "target_maturity_rules"),
    )

    action_type = template.get("Action Type") or mapping.get("Action Type")
    requirement_intent = mapping.get("Requirement Intent", "")
    layer_text = _clean_text(cps_layer)
    if requirement_intent and layer_text:
        missing_capability = f"{requirement_intent} Applicable CPS layer: {layer_text}."
    elif requirement_intent:
        missing_capability = requirement_intent
    else:
        missing_capability = f"Capability associated with maturity level {_clean_text(selected_irdmo) or 'the selected IRDMO'}."

    action = mapping.get("Action", "")
    if _norm(finding) == "conformity":
        if action:
            action = f"Maintain conformity and continue maturity improvement: {action}"
        else:
            action = "Maintain conformity, retain evidence, and improve maturity where target maturity is not yet met."
        action_type = action_type or "Maintain / Maturity Improvement"
    elif not action:
        action = "Close the mapped requirement gap, assign ownership, and verify implementation effectiveness."

    expected_evidence = mapping.get("Expected Evidence", "")
    closure_evidence = mapping.get("Closure Evidence") or expected_evidence

    return {
        "Gap Type": mapping.get("Common Gap Types", ""),
        "Missing Capability": missing_capability,
        "Corrective Action": action,
        "Evidence Required": expected_evidence,
        "Action Type": action_type,
        "Required Action Sections": template.get("Required Action Sections", ""),
        "Closure Evidence": closure_evidence,
        "Target Maturity": min_target,
        "Stretch Target Maturity": stretch_target,
        "Matched Target Rule ID": matched_target_rule_id,
        "Matched Action Template ID": template.get("Matched Action Template ID", ""),
        "Key Chain": mapping.get("Key Chain", ""),
    }


def _require_columns(rulebook: dict[str, Any], sheet: str, columns: list[str], warnings: list[str]) -> None:
    df = _df(rulebook, sheet)
    if df.empty and sheet not in rulebook:
        return
    missing = [col for col in columns if col not in df.columns]
    if missing:
        warnings.append(f"{sheet} missing required columns: {', '.join(missing)}.")


def _warn_unrecognized(
    df: pd.DataFrame,
    column: str,
    recognized: set[str],
    sheet: str,
    warnings: list[str],
) -> None:
    if df.empty or column not in df:
        return
    lookup = {_norm(value): value for value in recognized}
    values = sorted(
        {
            _clean_text(value)
            for value in df[column].dropna().tolist()
            if _clean_text(value) and _norm(value) not in lookup
        }
    )
    if values:
        warnings.append(f"{sheet}.{column} contains unrecognized values: {', '.join(values)}.")


def _sort_rules(rules: pd.DataFrame | None) -> pd.DataFrame:
    if rules is None or rules.empty:
        return pd.DataFrame()
    work = rules.copy()
    if "Rule Priority" in work:
        work["_priority"] = pd.to_numeric(work["Rule Priority"], errors="coerce").fillna(999999)
        return work.sort_values("_priority", kind="stable")
    return work


def _rule_matches_inputs(rule: pd.Series, inputs: dict[str, Any]) -> bool:
    for column in FINDING_RULE_COLUMNS:
        if column in {"Rule Priority", "Rule ID", "Finding", "Rule Explanation"}:
            continue
        if column not in rule.index:
            continue
        # "Any" is a wildcard, and Low/Medium in a rule matches Low or Medium input.
        if not _value_matches(rule.get(column), inputs.get(column)):
            return False
    return True


def _value_matches(rule_value: Any, input_value: Any) -> bool:
    rule_text = _norm(rule_value)
    input_text = _norm(input_value)
    if rule_text in {"", "any"}:
        return True
    if rule_text == "low/medium":
        return input_text in {"low", "medium", "low/medium"}
    return rule_text == input_text


def _within_gate(value: float, minimum: Any, maximum: Any) -> bool:
    min_text = _norm(minimum)
    max_text = _norm(maximum)
    if min_text in {"", "any", "not gated"} and max_text in {"", "any", "not gated"}:
        return True
    min_value = None if min_text in {"", "any", "not gated"} else _to_float(minimum, None)
    max_value = None if max_text in {"", "any", "not gated"} else _to_float(maximum, None)
    if min_value is not None and value < min_value:
        return False
    if max_value is not None and value > max_value:
        return False
    return True


def _df(rulebook: dict[str, Any], sheet: str) -> pd.DataFrame:
    value = rulebook.get(sheet) if isinstance(rulebook, dict) else None
    return value if isinstance(value, pd.DataFrame) else pd.DataFrame()


def _canonical_column(column: str) -> str:
    return _COLUMN_ALIAS_LOOKUP.get(column.casefold(), column)


def _clean_text(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""
    return " ".join(str(value).strip().split())


def _norm(value: Any) -> str:
    return _clean_text(value).casefold()


def _layer_code(value: Any) -> str:
    """Normalize a CPS layer value to a short code for matching.

    Accepts both the full defaults.py string ("L5 - AI decision-making and control")
    and the short code ("L5"); returns a casefolded short code ("l5", "g", "cross-layer").
    Blank input returns "" (wildcard).
    """
    text = _clean_text(value).casefold()
    if not text:
        return ""
    if text.startswith("cross"):
        return "cross-layer"
    head = text.split(" ")[0].strip(" -")
    return head or text


def _risk_context_key(cps_impact: Any, safety_security_critical: Any) -> str:
    """Build an 'Impact/Critical' risk-context key, e.g. 'High/Yes'.

    Returns "" (wildcard) if either component is missing.
    """
    impact = _clean_text(cps_impact)
    critical = _clean_text(safety_security_critical)
    if not impact or not critical:
        return ""
    return f"{impact}/{critical}"


def _normalize_id(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f"{float(value):.10g}".rstrip("0").rstrip(".")
    return _clean_text(value)


def _to_float(value: Any, default: float | None = 0.0) -> float | None:
    if value is None or pd.isna(value):
        return default
    text = _clean_text(value)
    if _norm(text) in {"", "any", "not gated"}:
        return default
    try:
        return float(text)
    except (TypeError, ValueError):
        return default
