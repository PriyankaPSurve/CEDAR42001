"""Dashboard summaries and XLSX export."""

from __future__ import annotations

from io import BytesIO

import pandas as pd

from .defaults import ASSESSMENT_COLUMNS, FINDINGS, IRDMO_LEVELS, RULES_REFERENCE

CONTROL_LIBRARY_SHEETS = [
    "requirement_mapping_library",
    "finding_decision_rules",
    "maturity_decision_rules",
    "score_definitions",
    "target_maturity_rules",
    "action_templates",
]


def create_dashboard_summary(
    assessments: pd.DataFrame,
    question_library: pd.DataFrame | None = None,
    maturity_rubric: pd.DataFrame | None = None,
) -> dict[str, pd.DataFrame]:
    """Create dashboard summary tables for display and export."""
    if assessments is None or assessments.empty:
        assessments = pd.DataFrame(columns=ASSESSMENT_COLUMNS)

    total_questions = 0 if question_library is None else len(question_library)
    assessed_questions = assessments["Question ID"].nunique() if "Question ID" in assessments else 0

    missing_full_rubric = 0
    if question_library is not None and maturity_rubric is not None and not question_library.empty:
        counts = maturity_rubric.groupby("Question ID")["IRDMO"].nunique() if not maturity_rubric.empty else pd.Series(dtype=int)
        missing_full_rubric = int((~question_library["Question ID"].isin(counts[counts == 5].index)).sum())

    summary = {
        "Finding Counts": _value_counts(assessments, "Finding", FINDINGS),
        "Suggested IRDMO Counts": _value_counts(assessments, "Suggested IRDMO", IRDMO_LEVELS),
        "Assessor IRDMO Counts": _value_counts(assessments, "Assessor-selected IRDMO", IRDMO_LEVELS),
        "Findings by Clause": _cross_counts(assessments, "Clause", "Finding"),
        "Findings by CPS Layer": _cross_counts(assessments, "CPS Layer", "Finding"),
        "Average Maturity Score by CPS Layer": _average_scores_by_layer(assessments),
        "Assessment Coverage": pd.DataFrame(
            [
                {"Metric": "Total questions", "Value": total_questions},
                {"Metric": "Questions assessed", "Value": assessed_questions},
                {"Metric": "Questions remaining", "Value": max(total_questions - assessed_questions, 0)},
                {"Metric": "Open corrective actions", "Value": _open_actions(assessments)},
                {"Metric": "Questions missing full IRDMO rubric", "Value": missing_full_rubric},
            ]
        ),
    }
    return summary


def _value_counts(df: pd.DataFrame, column: str, order: list[str]) -> pd.DataFrame:
    counts = df[column].value_counts() if column in df else pd.Series(dtype=int)
    return pd.DataFrame({"Value": order, "Count": [int(counts.get(item, 0)) for item in order]})


def _cross_counts(df: pd.DataFrame, index_col: str, count_col: str) -> pd.DataFrame:
    if df.empty or index_col not in df or count_col not in df:
        return pd.DataFrame()
    return pd.crosstab(df[index_col], df[count_col]).reset_index()


def _average_scores_by_layer(df: pd.DataFrame) -> pd.DataFrame:
    score_cols = [
        "Traceability Score",
        "Operationalization Score",
        "Monitoring Score",
        "Improvement Score",
        "Cross-layer Integration Score",
    ]
    if df.empty or "CPS Layer" not in df:
        return pd.DataFrame(columns=["CPS Layer", "Average Maturity Score"])
    work = df.copy()
    if "Finding" in work.columns:
        work = work[work["Finding"] != "Not assessed"]
    if work.empty:
        return pd.DataFrame(columns=["CPS Layer", "Average Maturity Score"])
    for col in score_cols:
        work[col] = pd.to_numeric(work.get(col, 0), errors="coerce")
    work["Average Maturity Score"] = work[score_cols].mean(axis=1)
    return work.groupby("CPS Layer", as_index=False)["Average Maturity Score"].mean()


def _open_actions(df: pd.DataFrame) -> int:
    if df.empty or "Status" not in df:
        return 0
    return int(df["Status"].isin(["Open", "In Progress", "Not Started"]).sum())


def rules_reference_dataframe() -> pd.DataFrame:
    rows = [{"Section": "Important Note", "Rule": RULES_REFERENCE["note"]}]
    rows.extend({"Section": "Conformity", "Rule": rule} for rule in RULES_REFERENCE["conformity"])
    return pd.DataFrame(rows)


def export_to_excel(
    assessments: pd.DataFrame,
    dashboard_summary: dict[str, pd.DataFrame],
    question_library: pd.DataFrame,
    maturity_rubric: pd.DataFrame,
    parsing_warnings: list[str],
    controls_library_warnings: list[str] | None = None,
    controls_rulebook: dict | None = None,
) -> bytes:
    """Return an XLSX workbook as bytes."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        assessments.to_excel(writer, sheet_name="Assessment Results", index=False)

        row = 0
        dashboard_sheet = "Dashboard Summary"
        for title, table in dashboard_summary.items():
            pd.DataFrame([{"Summary": title}]).to_excel(writer, sheet_name=dashboard_sheet, index=False, startrow=row)
            row += 2
            table.to_excel(writer, sheet_name=dashboard_sheet, index=False, startrow=row)
            row += len(table) + 3

        question_library.to_excel(writer, sheet_name="Question Library", index=False)
        maturity_rubric.to_excel(writer, sheet_name="Maturity Rubric", index=False)
        rules_reference_dataframe().to_excel(writer, sheet_name="Rules Reference", index=False)
        pd.DataFrame({"Warning": parsing_warnings}).to_excel(writer, sheet_name="Parsing Warnings", index=False)
        pd.DataFrame({"Warning": controls_library_warnings or []}).to_excel(
            writer,
            sheet_name="Controls Library Warnings",
            index=False,
        )
        controls_rulebook = controls_rulebook or {}
        for sheet in CONTROL_LIBRARY_SHEETS:
            table = controls_rulebook.get(sheet)
            if not isinstance(table, pd.DataFrame):
                table = pd.DataFrame()
            table.to_excel(writer, sheet_name=sheet, index=False)
    return output.getvalue()


def build_full_answer_sheet(
    question_library: pd.DataFrame,
    assessments: pd.DataFrame,
) -> pd.DataFrame:
    """All instrument questions x ASSESSMENT_COLUMNS, with answers merged in.

    Assessed questions are populated from `assessments` (authoritative, including any
    assessor layer override and engine outputs); unassessed questions keep their
    instrument identity fields and are marked Finding = "Not assessed".
    Returns exactly one row per unique Question ID, columns == ASSESSMENT_COLUMNS,
    in the instrument's natural order.
    """
    ql = question_library.drop_duplicates(subset=["Question ID"], keep="first").copy()

    base = pd.DataFrame("", index=range(len(ql)), columns=ASSESSMENT_COLUMNS)
    base["Question ID"] = ql["Question ID"].values
    for col in ("Clause", "Subclause", "Audit Question", "CPS Layer"):
        if col in ql.columns:
            base[col] = ql[col].values
    base["Finding"] = FINDINGS[-1]  # "Not assessed" default

    if assessments is not None and not assessments.empty:
        a = assessments.drop_duplicates(subset=["Question ID"], keep="last").set_index("Question ID")
        common = [c for c in ASSESSMENT_COLUMNS if c in a.columns and c != "Question ID"]
        base = base.set_index("Question ID")
        base.update(a[common])      # index-aligned; only assessed Question IDs touched
        base = base.reset_index()

    return base[ASSESSMENT_COLUMNS]


def answer_sheet_to_xlsx(answer_sheet: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        answer_sheet.to_excel(writer, sheet_name="Full Answer Sheet", index=False)
    return output.getvalue()
