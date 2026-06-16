"""Core table loading and normalization."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd

from .defaults import IRDMO_LEVELS, IRDMO_SHORT_FORMS


OPTIONAL_QUESTION_COLUMNS = ["CPS Layer", "Evidence Object", "Evidence Object Type", "Evidence Notes"]
QUESTION_COLUMNS = ["Question ID", "Clause", "Subclause", "Audit Question", *OPTIONAL_QUESTION_COLUMNS]
RUBRIC_COLUMNS = ["Question ID", "IRDMO", "IRDMO Description"]

QUESTION_ID_ALIASES = ["Question ID", "QuestionID", "ID"]
CLAUSE_ALIASES = ["Clause"]
SUBCLAUSE_ALIASES = ["Subclause", "Sub-clause", "Subclause ID", "Subclause Number"]
QUESTION_ALIASES = ["Audit Question", "Question"]
CPS_LAYER_ALIASES = ["CPS Layer", "CPS-Layer", "AI-CPS Layer", "Layer"]
EVIDENCE_OBJECT_ALIASES = ["Evidence Object", "Expected Evidence Object", "Evidence"]
EVIDENCE_OBJECT_TYPE_ALIASES = ["Evidence Object Type", "Evidence Type"]
EVIDENCE_NOTES_ALIASES = ["Evidence Notes", "Evidence Guidance", "Evidence Description"]
OPTIONAL_QUESTION_ALIASES = {
    "CPS Layer": CPS_LAYER_ALIASES,
    "Evidence Object": EVIDENCE_OBJECT_ALIASES,
    "Evidence Object Type": EVIDENCE_OBJECT_TYPE_ALIASES,
    "Evidence Notes": EVIDENCE_NOTES_ALIASES,
}
IRDMO_DESCRIPTION_ALIASES = [
    "IRDMO / CMM-style Description",
    "IRDMO/CMM-style Description",
    "IRDMO CMM Description",
    "CMM-style Description",
    "Maturity Description",
    "IRDMO Description",
    "Description",
]


def _clean_column_name(name: Any) -> str:
    return " ".join(str(name).strip().split())


def _first_present(columns: list[str], candidates: list[str]) -> str | None:
    lookup = {col.lower(): col for col in columns}
    for candidate in candidates:
        if candidate.lower() in lookup:
            return lookup[candidate.lower()]
    return None


def _looks_like_header_row(values: list[Any]) -> bool:
    cleaned = [_clean_column_name(value).lower() for value in values]
    aliases = [
        QUESTION_ID_ALIASES,
        CLAUSE_ALIASES,
        SUBCLAUSE_ALIASES,
        QUESTION_ALIASES,
        ["IRDMO", "IRDMO Level", "Maturity Level"],
        IRDMO_DESCRIPTION_ALIASES,
    ]
    score = 0
    for group in aliases:
        group_values = {item.lower() for item in group}
        if any(value in group_values for value in cleaned):
            score += 1
    return score >= 3 or (
        any(value in {item.lower() for item in QUESTION_ALIASES} for value in cleaned)
        and any(value in {item.lower() for item in SUBCLAUSE_ALIASES} for value in cleaned)
    )


def _dedupe_columns(columns: list[str]) -> list[str]:
    counts: dict[str, int] = {}
    output: list[str] = []
    for idx, column in enumerate(columns):
        clean = _clean_column_name(column)
        if not clean or clean.lower() == "nan":
            clean = f"Unnamed {idx + 1}"
        count = counts.get(clean, 0)
        counts[clean] = count + 1
        output.append(clean if count == 0 else f"{clean}.{count}")
    return output


def _detect_embedded_header(df: pd.DataFrame) -> tuple[pd.DataFrame, str | None]:
    """Promote an embedded table header when title rows precede the data."""
    if df.empty:
        return df, None
    current_columns = [_clean_column_name(col) for col in df.columns]
    if _looks_like_header_row(current_columns):
        out = df.copy()
        out.columns = _dedupe_columns(current_columns)
        return out, None

    scan_limit = min(len(df), 25)
    for row_idx in range(scan_limit):
        values = df.iloc[row_idx].tolist()
        if _looks_like_header_row(values):
            out = df.iloc[row_idx + 1 :].copy()
            out.columns = _dedupe_columns([_clean_column_name(value) for value in values])
            out = out.dropna(how="all").reset_index(drop=True)
            return out, f"Detected table header at uploaded row {row_idx + 2}; skipped earlier title/header rows."
    out = df.copy()
    out.columns = _dedupe_columns(current_columns)
    return out, None


def normalize_irdmo_label(label: Any) -> str | None:
    """Normalize IRDMO labels and short forms to canonical level names."""
    if pd.isna(label):
        return None
    text = str(label).strip()
    if not text:
        return None
    upper = text.upper()
    if upper in IRDMO_SHORT_FORMS:
        return IRDMO_SHORT_FORMS[upper]
    for level in IRDMO_LEVELS:
        if text.lower() == level.lower():
            return level
    return None


def load_core_table(uploaded_file: Any) -> pd.DataFrame:
    """Load a CSV or Excel CEDAR-42001 core table into a raw dataframe."""
    if uploaded_file is None:
        raise ValueError("No file supplied.")

    name = getattr(uploaded_file, "name", "")
    suffix = Path(name).suffix.lower()
    if suffix in [".xlsx", ".xlsm", ".xls"]:
        return pd.read_excel(uploaded_file, engine="openpyxl")
    if suffix == ".csv":
        return pd.read_csv(uploaded_file)

    # Streamlit upload objects sometimes do not expose a useful name. Try Excel,
    # then CSV before raising a format error.
    payload = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
    try:
        return pd.read_excel(BytesIO(payload), engine="openpyxl")
    except Exception:
        try:
            return pd.read_csv(BytesIO(payload))
        except Exception as exc:
            raise ValueError("Unsupported upload. Please provide CSV or XLSX.") from exc


def load_core_table_from_path(path: str | Path) -> pd.DataFrame:
    path = Path(path)
    if path.suffix.lower() in [".xlsx", ".xlsm", ".xls"]:
        return pd.read_excel(path, engine="openpyxl")
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path)
    raise ValueError(f"Unsupported file type: {path.suffix}")


def normalize_core_table(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Normalize long or wide core tables into question and maturity dataframes."""
    warnings: list[str] = []
    if raw_df is None or raw_df.empty:
        warnings.append("Core table is empty.")
        return (
            pd.DataFrame(columns=QUESTION_COLUMNS),
            pd.DataFrame(columns=RUBRIC_COLUMNS),
            warnings,
        )

    df, header_warning = _detect_embedded_header(raw_df.copy())
    if header_warning:
        warnings.append(header_warning)
    df.columns = [_clean_column_name(col) for col in df.columns]
    columns = list(df.columns)

    qid_col = _first_present(columns, QUESTION_ID_ALIASES)
    clause_col = _first_present(columns, CLAUSE_ALIASES)
    subclause_col = _first_present(columns, SUBCLAUSE_ALIASES)
    question_col = _first_present(columns, QUESTION_ALIASES)
    optional_cols = {
        target: _first_present(columns, aliases)
        for target, aliases in OPTIONAL_QUESTION_ALIASES.items()
    }

    missing_required = [
        label
        for label, col in {
            "Clause": clause_col,
            "Subclause": subclause_col,
            "Audit Question": question_col,
        }.items()
        if col is None
    ]
    if missing_required:
        warnings.append(f"Missing required columns: {', '.join(missing_required)}.")

    if question_col is None:
        question_col = "__missing_question__"
        df[question_col] = ""
    if clause_col is None:
        clause_col = "__missing_clause__"
        df[clause_col] = ""
    if subclause_col is None:
        subclause_col = "__missing_subclause__"
        df[subclause_col] = ""

    if qid_col is None:
        qid_col = "Question ID"
        df[qid_col] = _generate_question_ids(df, clause_col, subclause_col, question_col)
        warnings.append("Question ID column missing. Generated IDs Q1, Q2, Q3, ...")
    else:
        missing_qids = df[qid_col].isna() | (df[qid_col].astype(str).str.strip() == "")
        if missing_qids.any():
            existing_numbers = [
                int(text[1:])
                for text in df.loc[~missing_qids, qid_col].astype(str).str.strip()
                if text.upper().startswith("Q") and text[1:].isdigit()
            ]
            next_number = max(existing_numbers, default=0) + 1
            generated = _generate_question_ids(
                df.loc[missing_qids],
                clause_col,
                subclause_col,
                question_col,
                start=next_number,
            )
            df.loc[missing_qids, qid_col] = generated
            warnings.append("Some Question ID values were missing. Generated sequential Q IDs for those questions.")

    for target, source in optional_cols.items():
        if source is None:
            source = f"__missing_{target.lower().replace(' ', '_')}__"
            df[source] = ""
            optional_cols[target] = source

    question_source_columns = [
        qid_col,
        clause_col,
        subclause_col,
        question_col,
        *[optional_cols[target] for target in OPTIONAL_QUESTION_COLUMNS],
    ]
    question_library = (
        df[question_source_columns]
        .rename(
            columns={
                qid_col: "Question ID",
                clause_col: "Clause",
                subclause_col: "Subclause",
                question_col: "Audit Question",
                **{optional_cols[target]: target for target in OPTIONAL_QUESTION_COLUMNS},
            }
        )
        .drop_duplicates(subset=["Question ID", "Audit Question"])
        .reset_index(drop=True)
    )
    question_library = question_library[QUESTION_COLUMNS]

    duplicated_ids = question_library["Question ID"][question_library["Question ID"].duplicated()].unique().tolist()
    if duplicated_ids:
        warnings.append(f"Duplicate Question IDs mapped to multiple question rows: {', '.join(map(str, duplicated_ids))}.")

    maturity_rubric = _normalize_long(df, qid_col, columns)
    if maturity_rubric.empty:
        maturity_rubric = _normalize_wide(df, qid_col, columns)

    if maturity_rubric.empty:
        warnings.append("No recognizable IRDMO maturity descriptions found.")
        maturity_rubric = pd.DataFrame(columns=RUBRIC_COLUMNS)
    else:
        unknown_labels = maturity_rubric[maturity_rubric["IRDMO"].isna()]
        if not unknown_labels.empty:
            warnings.append("Unknown maturity labels were found and removed.")
        maturity_rubric = maturity_rubric.dropna(subset=["IRDMO"])
        maturity_rubric = maturity_rubric.drop_duplicates(subset=["Question ID", "IRDMO"], keep="first")
        maturity_rubric = maturity_rubric[RUBRIC_COLUMNS].reset_index(drop=True)

    missing_descriptions = maturity_rubric["IRDMO Description"].isna() | (
        maturity_rubric["IRDMO Description"].astype(str).str.strip() == ""
    )
    if missing_descriptions.any():
        warnings.append(f"Missing maturity descriptions: {int(missing_descriptions.sum())} rubric rows.")

    full_counts = maturity_rubric.groupby("Question ID")["IRDMO"].nunique()
    incomplete = question_library[
        ~question_library["Question ID"].isin(full_counts[full_counts == 5].index)
    ]["Question ID"].tolist()
    if incomplete:
        warnings.append(f"Questions without all five IRDMO levels: {', '.join(map(str, incomplete))}.")

    return question_library, maturity_rubric, warnings


def _generate_question_ids(
    df: pd.DataFrame,
    clause_col: str,
    subclause_col: str,
    question_col: str,
    start: int = 1,
) -> list[str]:
    unique_questions = (
        df[[clause_col, subclause_col, question_col]]
        .drop_duplicates()
        .reset_index(drop=True)
    )
    generated = {
        tuple(row): f"Q{idx + start}"
        for idx, row in enumerate(unique_questions[[clause_col, subclause_col, question_col]].to_numpy())
    }
    return [
        generated[(row[clause_col], row[subclause_col], row[question_col])]
        for _, row in df.iterrows()
    ]


def _normalize_long(df: pd.DataFrame, qid_col: str, columns: list[str]) -> pd.DataFrame:
    irdmo_col = _first_present(columns, ["IRDMO", "IRDMO Level", "Maturity Level"])
    description_col = _first_present(
        columns,
        IRDMO_DESCRIPTION_ALIASES,
    )
    if irdmo_col is None or description_col is None:
        return pd.DataFrame(columns=RUBRIC_COLUMNS)
    out = df[[qid_col, irdmo_col, description_col]].rename(
        columns={
            qid_col: "Question ID",
            irdmo_col: "IRDMO",
            description_col: "IRDMO Description",
        }
    )
    out["IRDMO"] = out["IRDMO"].apply(normalize_irdmo_label)
    return out


def _normalize_wide(df: pd.DataFrame, qid_col: str, columns: list[str]) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        for level in IRDMO_LEVELS:
            col = _first_present(columns, [level, f"{level} Description"])
            if col is not None:
                rows.append(
                    {
                        "Question ID": row[qid_col],
                        "IRDMO": level,
                        "IRDMO Description": row.get(col, ""),
                    }
                )
    return pd.DataFrame(rows, columns=RUBRIC_COLUMNS)


def get_question_rubric(question_id: str, maturity_rubric: pd.DataFrame) -> pd.DataFrame:
    rubric = maturity_rubric[maturity_rubric["Question ID"].astype(str) == str(question_id)].copy()
    if rubric.empty:
        return pd.DataFrame({"IRDMO": IRDMO_LEVELS, "IRDMO Description": [""] * len(IRDMO_LEVELS)})
    rubric["order"] = rubric["IRDMO"].apply(lambda x: IRDMO_LEVELS.index(x) if x in IRDMO_LEVELS else 99)
    return rubric.sort_values("order").drop(columns=["order"])


def get_irdmo_description(question_id: str, selected_irdmo: str, maturity_rubric: pd.DataFrame) -> str:
    selected = normalize_irdmo_label(selected_irdmo)
    if selected is None or maturity_rubric.empty:
        return ""
    match = maturity_rubric[
        (maturity_rubric["Question ID"].astype(str) == str(question_id))
        & (maturity_rubric["IRDMO"] == selected)
    ]
    if match.empty:
        return ""
    value = match.iloc[0]["IRDMO Description"]
    return "" if pd.isna(value) else str(value)
