"""
verify_recode.py  —  acceptance gate for the Meridian / AeonMove data-only recode.

Loads the recoded MR_AeonMove_demo.cedar and prints + asserts the six checks the task
requires. The CPS-layer table and assurance bins are computed with the SAME engine
functions the reports use (cedar_42001.reporting / reporting_insights), so this verifies
the artifact the reports are built from.

Check 6 ("git diff --stat") has no git repository in this environment, so it is
substituted with a SHA-256 comparison of every engine module against the snapshot
captured before the recode (scripts/_engine_hashes_baseline.json).
"""
from __future__ import annotations

import hashlib
import json
import pathlib
import sys
import zipfile

import pandas as pd

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from cedar_42001.reporting import compute_findings_by_cps_layer
from cedar_42001.reporting_insights import compute_assurance_posture
from cedar_42001.maturity import SCORE_KEYS

CEDAR = ROOT / "MR_AeonMove_demo.cedar"
HASHES = ROOT / "scripts" / "_engine_hashes_baseline.json"

IRDMO_RUNGS = {"Initial", "Repeatable", "Defined", "Managed", "Optimized"}
EXPECTED_FINDINGS = {"Conformity": 143, "Minor NC": 8, "Major NC": 7, "OFI": 1, "Not assessed": 0}

failures: list[str] = []


def check(label: str, ok: bool, detail: str = "") -> None:
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}" + (f" — {detail}" if detail else ""))
    if not ok:
        failures.append(label)


def main() -> None:
    with zipfile.ZipFile(CEDAR) as zf:
        rows = json.loads(zf.read("assessment_rows.json"))
    df = pd.DataFrame(rows)
    n = len(df)
    print(f"Loaded {CEDAR.name}: {n} rows\n")

    # ── 1. Finding-class counts ───────────────────────────────────────────
    print("1) Finding-class counts")
    fc = df["Finding"].value_counts().to_dict()
    for cls, exp in EXPECTED_FINDINGS.items():
        got = int(fc.get(cls, 0))
        check(f"{cls} == {exp}", got == exp, f"got {got}")
    check("total == 159", n == 159, f"got {n}")
    print()

    # ── 2. CPS-layer findings table (computed via the report function) ─────
    print("2) CPS-layer findings distribution")
    layer_tbl = compute_findings_by_cps_layer(df)
    df["_code"] = df["CPS Layer"].map(lambda x: str(x).split(" - ")[0].strip())
    per_layer = df["_code"].value_counts().to_dict()
    print("   report table:")
    print("   " + layer_tbl.to_string(index=False).replace("\n", "\n   "))
    g_count = int(per_layer.get("G", 0))
    g_pct = 100.0 * g_count / n
    check("G <= ~82% of findings", g_pct <= 82.0, f"G = {g_count}/{n} = {g_pct:.1f}%")
    for code in ["L1", "L2", "L3", "L4", "L5", "L6", "L7"]:
        c = int(per_layer.get(code, 0))
        check(f"{code} >= 3 findings", c >= 3, f"{c}")
    nc_mask = df["Finding"].isin(["Minor NC", "Major NC"])
    nc_layers = sorted(set(df.loc[nc_mask, "_code"]) - {"G"})
    nc_layers_all = sorted(set(df.loc[nc_mask, "_code"]))
    check("NC spread >= 4 layers", len(nc_layers_all) >= 4,
          f"NC layers = {nc_layers_all} (non-G: {nc_layers})")
    print()

    # ── 3. IRDMO distribution ─────────────────────────────────────────────
    print("3) IRDMO distribution")
    sugg = df["Suggested IRDMO"].value_counts().to_dict()
    sel = df["Assessor-selected IRDMO"].value_counts().to_dict()
    print(f"   Suggested:        {sugg}")
    print(f"   Assessor-selected:{sel}")
    check("all 5 rungs present (Suggested)", IRDMO_RUNGS <= set(df["Suggested IRDMO"].dropna()),
          f"missing {IRDMO_RUNGS - set(df['Suggested IRDMO'].dropna())}")
    conf = df[df["Finding"] == "Conformity"]
    conf_rungs = conf["Suggested IRDMO"].value_counts().to_dict()
    print(f"   Conformity rungs: {conf_rungs}")
    check("Conformity rows not all 'Defined'",
          set(conf["Suggested IRDMO"].dropna()) != {"Defined"} and conf["Suggested IRDMO"].nunique() > 1,
          f"{conf['Suggested IRDMO'].nunique()} distinct rungs among conformity rows")
    print()

    # ── 4. Conformity operational-assurance bins ──────────────────────────
    print("4) Conformity operational-assurance bins (mean of Mon/Imp/Cross)")
    conf_bins = conf.apply(lambda r: compute_assurance_posture(r)[1], axis=1)
    bin_counts = conf_bins.value_counts().to_dict()
    n_conf = len(conf)
    print(f"   bins: {bin_counts}  (n_conformity = {n_conf})")
    max_bin = max(bin_counts.values())
    check("no single bin holds 100% of conformity rows", max_bin < n_conf,
          f"largest bin = {max_bin}/{n_conf} = {100.0 * max_bin / n_conf:.0f}%")
    # informational: triple concentration
    triples = conf.apply(lambda r: (r["Monitoring Score"], r["Improvement Score"],
                                    r["Cross-layer Integration Score"]), axis=1)
    tv = triples.value_counts()
    print(f"   distinct (Mon,Imp,Cross) triples among conformity: {len(tv)}; "
          f"largest triple {tuple(tv.index[0])} holds {int(tv.iloc[0])} rows "
          f"(~{100.0 * int(tv.iloc[0]) / n_conf:.1f}% of conformity)")
    print()

    # ── 5. New assured-conformity % (informational) ───────────────────────
    print("5) Assured-conformity share (informational — no target)")
    n_high = int((conf_bins == "High").sum())
    n_low = int((conf_bins == "Low").sum())
    n_med = int((conf_bins == "Medium").sum())
    print(f"   High (assured) = {n_high}/{n_conf} = {100.0 * n_high / n_conf:.1f}%")
    print(f"   Medium = {n_med} ({100.0 * n_med / n_conf:.1f}%) | Low = {n_low} ({100.0 * n_low / n_conf:.1f}%)")
    print(f"   => {n_low + n_med} of {n_conf} conformity rows are compliant-but-not-operationally-assured.")
    print()

    # ── 6. Engine modules unchanged (git-diff substitute) ─────────────────
    print("6) Engine modules unchanged (SHA-256 vs pre-recode snapshot; no git repo here)")
    baseline_hashes = json.loads(HASHES.read_text())
    changed = []
    for mod, old_hash in baseline_hashes.items():
        p = ROOT / mod
        cur = hashlib.sha256(p.read_bytes()).hexdigest() if p.exists() else None
        if cur != old_hash:
            changed.append(mod)
    cedar_changed = [m for m in changed if m.startswith("cedar_42001/")]
    check("no cedar_42001/ module changed", not cedar_changed, f"changed: {cedar_changed or 'none'}")
    check("app.py unchanged", "app.py" not in changed)
    check("build_demo_cedar.py unchanged", "build_demo_cedar.py" not in changed)
    print()

    # ── summary ───────────────────────────────────────────────────────────
    if failures:
        print(f"RESULT: FAIL ({len(failures)} check(s)): {failures}")
        raise SystemExit(1)
    print("RESULT: ALL CHECKS PASS")


if __name__ == "__main__":
    main()
