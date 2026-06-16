"""Shared constants and display text for CEDAR-42001."""

IRDMO_LEVELS = ["Initial", "Repeatable", "Defined", "Managed", "Optimized"]
IRDMO_SHORT_FORMS = {
    "I": "Initial",
    "R": "Repeatable",
    "D": "Defined",
    "M": "Managed",
    "O": "Optimized",
}

YES_NO_PARTIAL = ["yes", "partial", "no"]
YES_NO = ["no", "yes"]
YES_NO_NOT_ASSESSED = ["Yes", "No", "Not assessed"]
YES_PARTIAL_NO = ["Yes", "Partial", "No"]
YES_NO_DISPLAY = ["Yes", "No"]

CPS_LAYERS = [
    "G - Governance / AIMS layer",
    "L1 - Physical process and actuation",
    "L2 - Sensing and perception",
    "L3 - Data processing and state estimation",
    "L4 - Middleware and communication",
    "L5 - AI decision-making and control",
    "L6 - Application and mission logic",
    "L7 - Human oversight and interaction",
    "Cross-layer",
]

CPS_LAYER_DEFINITIONS = {
    "G - Governance / AIMS layer": "Governance, accountability, policy, AIMS processes, roles, audit, and management review.",
    "L1 - Physical process and actuation": "Physical process, actuators, plant behavior, and direct safety or mission effects.",
    "L2 - Sensing and perception": "Sensors, perception models, signal quality, calibration, and environment observation.",
    "L3 - Data processing and state estimation": "Data pipelines, fusion, preprocessing, state estimation, and data quality controls.",
    "L4 - Middleware and communication": "Interfaces, networks, middleware, message transport, timing, and integration controls.",
    "L5 - AI decision-making and control": "AI model behavior, decisions, control policies, validation, drift, and runtime constraints.",
    "L6 - Application and mission logic": "Application workflow, mission rules, business logic, and operational deployment context.",
    "L7 - Human oversight and interaction": "Human roles, interfaces, override paths, escalation, training, and supervision.",
    "Cross-layer": "Controls or evidence spanning more than one AI-CPS layer.",
}

CPS_IMPACTS = ["Low", "Medium", "High"]
STATUSES = ["Open", "In Progress", "Closed", "Not Started"]
FINDINGS = ["Conformity", "OFI", "Minor NC", "Major NC", "Not assessed"]

ASSESSMENT_COLUMNS = [
    "Question ID",
    "Clause",
    "Subclause",
    "Audit Question",
    "CPS Layer",
    "Observation",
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
    "Finding",
    "Finding Rationale",
    "Matched Finding Rule ID",
    "Finding Rule Explanation",
    "Traceability Score",
    "Operationalization Score",
    "Monitoring Score",
    "Improvement Score",
    "Cross-layer Integration Score",
    "Suggested IRDMO",
    "Assessor-selected IRDMO",
    "IRDMO Description",
    "Maturity Rationale",
    "Matched Maturity Rule ID",
    "Maturity Rule Explanation",
    "Maturity Override Rationale",
    "Matched Target Rule ID",
    "Minimum Target Maturity",
    "Stretch Target Maturity",
    "Maturity Improvement Needed",
    "Matched Action Template ID",
    "Action Type",
    "Gap Type",
    "Missing Capability",
    "Corrective Action",
    "Evidence Required",
    "Required Action Sections",
    "Closure Evidence",
    "Key Chain",
    "Owner",
    "Status",
    "Remarks",
]

SCORE_DEFINITIONS = {
    0: "absent / not demonstrated",
    1: "ad hoc or informal",
    2: "partially implemented / repeatable but inconsistent",
    3: "defined and consistently applied",
    4: "measured, improved, and operationally used",
}

MATURITY_DEFINITIONS = {
    "Initial": "ad hoc, reactive, undocumented, or not implemented",
    "Repeatable": "some repeated practice exists but is inconsistent or weakly evidenced",
    "Defined": "process is documented, assigned, standardized, and consistently followed",
    "Managed": "process is monitored using operational evidence, metrics, thresholds, or review mechanisms",
    "Optimized": "process is continuously improved using incidents, audit findings, drift signals, monitoring feedback, or deployment changes",
}

RULES_REFERENCE = {
    "conformity": [
        "If Applicable? is no or not assessed, return Not assessed.",
        "If Control Established? is no for an applicable requirement, return Major NC for high CPS impact, systemic issue, or safety/security criticality; otherwise Minor NC.",
        "If required evidence is absent and the requirement is applicable, return Major NC for high CPS impact, systemic issue, or safety/security criticality; otherwise Minor NC.",
        "If implementation is absent, return Major NC for high CPS impact, systemic issue, or safety/security criticality; otherwise Minor NC.",
        "If control establishment, evidence, implementation, or scope is partial, return Major NC for high-impact systemic or repeated safety/security-critical weakness; otherwise Minor NC.",
        "If evidence, implementation, and scope are yes, return OFI when improvement is desirable without a requirement violation; otherwise Conformity.",
    ],
    "note": "Nonconformity is based on unmet ISO/IEC 42001 requirements, not on maturity score. Maturity describes implementation capability after or alongside conformity assessment.",
}
