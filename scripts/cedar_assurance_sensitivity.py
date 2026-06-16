"""
cedar_assurance_sensitivity.py  —  Sensitivity / robustness study (R8) for the
Meridian / AeonMove synthetic CEDAR-42001 conformity--assurance gap.

PURPOSE
-------
A deterministic robustness check (NOT a statistical hypothesis test). It asks one
question only:

    Does a substantial conformity--assurance gap remain when reasonable alternative
    definitions of "High assurance" are applied to the same set of Stage-A
    Conformity rows?

It does NOT claim 2.5 is the objectively correct threshold, nor that the three
baseline dimensions are the only valid assurance dimensions. It tests whether the
headline result depends on a single modelling choice.

BASELINE
--------
    A_r = mean(Monitoring, Improvement, Cross-layer Integration)
    Row is "High assurance"  <=>  A_r >= 2.50
On the recoded Meridian case this reproduces 49 / 143 = 34.3% High among the 143
Stage-A Conformity rows.

SPECIFICATIONS
--------------
    S0  baseline       mean(M,I,X) >= 2.50
    S1  lower thresh    mean(M,I,X) >= 2.25
    S2  higher thresh   mean(M,I,X) >= 2.75
    S3  floor-constr.   mean(M,I,X) >= 2.50  AND  min(M,I,X) >= 2
    S4  five-dim mean   mean(T,Op,M,I,X) >= 2.50

DENOMINATORS (kept explicit, because the manuscript mixes them)
    P_s = H_s / 143   High among conforming           (the 34.3% figure)
    Q_s = H_s / 159   High over the full audit set     (same denom as 89.9%)

INPUT
-----
Defaults to the engine-derived report MR_AeonMove_demo_report.xlsx
(sheet "Assessment Results"). Pass a different path on the command line.

OUTPUTS (written next to the input file, or to --outdir)
    meridian_sensitivity_rows.csv      one row per conforming Q, class under every spec
    meridian_sensitivity_summary.csv   counts, percentages, both denominators
    assurance_sensitivity_rules.yaml   machine-readable rule manifest

This script READS the report only; it never mutates the .cedar case.
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Dict, Tuple

import pandas as pd

# --- Real column names in MR_AeonMove_demo_report.xlsx / "Assessment Results" ---
COL_QID = "Question ID"
COL_FINDING = "Finding"
COL_LAYER = "CPS Layer"
COL_TRACE = "Traceability Score"
COL_OPER = "Operationalization Score"
COL_MON = "Monitoring Score"
COL_IMP = "Improvement Score"
COL_CROSS = "Cross-layer Integration Score"

DIMENSIONS = [COL_TRACE, COL_OPER, COL_MON, COL_IMP, COL_CROSS]
ASSURANCE_DIMS = [COL_MON, COL_IMP, COL_CROSS]  # baseline triad: M, I, X

CONFORMITY_LABEL = "conformity"  # matched case-insensitively after strip

# Specification id -> human-readable High-assurance criterion (for the manifest/table)
SPEC_LABELS = {
    "S0_baseline_mean_2.50": "Mean of Monitoring, Improvement, Cross-layer Integration >= 2.50",
    "S1_lower_threshold_2.25": "Three-dimension mean (M, I, X) >= 2.25",
    "S2_higher_threshold_2.75": "Three-dimension mean (M, I, X) >= 2.75",
    "S3_floor_constrained": "Three-dimension mean >= 2.50 AND each of M, I, X >= 2",
    "S4_five_dimension_mean_2.50": "Mean of all five maturity dimensions >= 2.50",
}


def _load(input_path: Path) -> pd.DataFrame:
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    suffix = input_path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(input_path)
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(input_path, sheet_name="Assessment Results")
    raise ValueError("Input must be a CSV or Excel (.xlsx/.xls) file.")


def run_assurance_sensitivity(
    input_path: str | Path,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Return (row_results, summary) for the assurance sensitivity study."""
    input_path = Path(input_path)
    df = _load(input_path)

    required = {COL_QID, COL_FINDING, *DIMENSIONS}
    missing = required.difference(df.columns)
    if missing:
        raise ValueError(f"Missing required columns: {sorted(missing)}")

    # Validate maturity scores are integers in 0..4.
    for column in DIMENSIONS:
        df[column] = pd.to_numeric(df[column], errors="coerce")
        invalid = df[column].notna() & ~df[column].between(0, 4)
        if invalid.any():
            bad = df.loc[invalid, COL_QID].tolist()
            raise ValueError(f"{column} has scores outside 0-4 for rows: {bad}")

    conforming = df[
        df[COL_FINDING].astype(str).str.strip().str.casefold() == CONFORMITY_LABEL
    ].copy()
    if conforming.empty:
        raise ValueError("No conforming rows were found.")
    if conforming[DIMENSIONS].isna().any().any():
        affected = conforming.loc[
            conforming[DIMENSIONS].isna().any(axis=1), COL_QID
        ].tolist()
        raise ValueError(f"Missing maturity scores in conforming rows: {affected}")

    total_questions = len(df)
    total_conforming = len(conforming)

    conforming["three_dim_mean"] = conforming[ASSURANCE_DIMS].mean(axis=1)
    conforming["three_dim_min"] = conforming[ASSURANCE_DIMS].min(axis=1)
    conforming["five_dim_mean"] = conforming[DIMENSIONS].mean(axis=1)

    specs: Dict[str, pd.Series] = {
        "S0_baseline_mean_2.50": conforming["three_dim_mean"] >= 2.50,
        "S1_lower_threshold_2.25": conforming["three_dim_mean"] >= 2.25,
        "S2_higher_threshold_2.75": conforming["three_dim_mean"] >= 2.75,
        "S3_floor_constrained": (
            (conforming["three_dim_mean"] >= 2.50)
            & (conforming["three_dim_min"] >= 2.00)
        ),
        "S4_five_dimension_mean_2.50": conforming["five_dim_mean"] >= 2.50,
    }

    # --- Row-level classification table ---
    keep = [COL_QID, COL_FINDING, *( [COL_LAYER] if COL_LAYER in conforming else [] ), *DIMENSIONS]
    row_results = conforming[keep].copy()
    row_results["three_dim_mean"] = conforming["three_dim_mean"].round(4)
    row_results["three_dim_min"] = conforming["three_dim_min"]
    row_results["five_dim_mean"] = conforming["five_dim_mean"].round(4)
    for spec, mask in specs.items():
        row_results[spec] = mask.map({True: "High", False: "Below High"})

    # "Mean-masked" rows: High at baseline only because a strong dimension
    # compensates for a weak one (fail the floor constraint S3).
    row_results["mean_masked"] = (
        specs["S0_baseline_mean_2.50"] & ~specs["S3_floor_constrained"]
    )
    # Threshold-sensitive rows: classification flips across S1 (>=2.25) vs S2 (>=2.75).
    row_results["threshold_sensitive"] = (
        specs["S1_lower_threshold_2.25"] != specs["S2_higher_threshold_2.75"]
    )

    # --- Summary table ---
    summary_rows = []
    baseline_mask = specs["S0_baseline_mean_2.50"]
    for spec, mask in specs.items():
        high = int(mask.sum())
        changed_vs_baseline = int((mask != baseline_mask).sum())
        summary_rows.append(
            {
                "Specification": spec,
                "Criterion": SPEC_LABELS[spec],
                "High_Count": high,
                "Conforming_Count": total_conforming,
                "High_Pct_Among_Conforming": round(100 * high / total_conforming, 1),
                "Below_High_Count": total_conforming - high,
                "Below_High_Pct": round(100 * (total_conforming - high) / total_conforming, 1),
                "High_Pct_All_Questions": round(100 * high / total_questions, 1),
                "Rows_Changed_vs_Baseline": changed_vs_baseline,
            }
        )
    summary = pd.DataFrame(summary_rows)

    return row_results, summary


def write_rules_manifest(path: Path) -> None:
    """Emit a machine-readable rule manifest (no PyYAML dependency)."""
    lines = [
        "# Assurance sensitivity rule manifest (R8).",
        "# Scores are integers in [0,4]; all specs applied to Stage-A Conformity rows.",
        "dimensions:",
        "  baseline_triad: [Monitoring, Improvement, Cross-layer Integration]",
        "  all_five: [Traceability, Operationalization, Monitoring, Improvement, Cross-layer Integration]",
        "specifications:",
        "  S0_baseline:",
        "    dimensions: baseline_triad",
        "    aggregation: mean",
        "    threshold: 2.50",
        "  S1_lower_threshold:",
        "    dimensions: baseline_triad",
        "    aggregation: mean",
        "    threshold: 2.25",
        "  S2_higher_threshold:",
        "    dimensions: baseline_triad",
        "    aggregation: mean",
        "    threshold: 2.75",
        "  S3_floor_constrained:",
        "    dimensions: baseline_triad",
        "    aggregation: mean",
        "    threshold: 2.50",
        "    floor: 2          # additionally require min(dimensions) >= floor",
        "  S4_five_dimension_mean:",
        "    dimensions: all_five",
        "    aggregation: mean",
        "    threshold: 2.50",
    ]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "input",
        nargs="?",
        default="MR_AeonMove_demo_report.xlsx",
        help="Path to the engine-derived report (.xlsx) or a row-level .csv.",
    )
    parser.add_argument(
        "--outdir",
        default=None,
        help="Directory for output artifacts (default: alongside the input file).",
    )
    args = parser.parse_args()

    input_path = Path(args.input)
    outdir = Path(args.outdir) if args.outdir else input_path.resolve().parent

    rows, summary = run_assurance_sensitivity(input_path)

    rows_path = outdir / "meridian_sensitivity_rows.csv"
    summary_path = outdir / "meridian_sensitivity_summary.csv"
    rules_path = outdir / "assurance_sensitivity_rules.yaml"

    rows.to_csv(rows_path, index=False)
    summary.to_csv(summary_path, index=False)
    write_rules_manifest(rules_path)

    print(summary.to_string(index=False))
    print()
    print(f"Mean-masked rows (High at baseline, fail floor): {int(rows['mean_masked'].sum())}")
    print(f"Threshold-sensitive rows (flip 2.25 vs 2.75):    {int(rows['threshold_sensitive'].sum())}")
    if COL_LAYER in rows.columns:
        unstable = rows.loc[rows["threshold_sensitive"] | rows["mean_masked"], COL_LAYER]
        print("Unstable rows by CPS layer:")
        print(unstable.value_counts().to_string())
    print()
    print(f"Wrote: {rows_path}")
    print(f"Wrote: {summary_path}")
    print(f"Wrote: {rules_path}")


if __name__ == "__main__":
    main()
