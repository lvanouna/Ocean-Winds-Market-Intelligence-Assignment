
import pandas as pd
from pathlib import Path

# ==================================================
# 1. FILE SETTINGS
# ==================================================

folder = Path(r"C:\Users\lucas\Downloads\Ocean Winds project")

input_file = folder / "20260127_eww_opendatabasewerror.xlsx"
output_file = folder / "error_analysis_results.xlsx"

sheet_name = "error capturing analysis"

# ==================================================
# 2. LOAD DATA
# ==================================================

df = pd.read_excel(input_file, sheet_name=sheet_name)

# Original agent's findings
original = df[
    ["record_id_original", "issue", "Column1"]
].copy()

original.columns = [
    "record_id",
    "original_agent_issue",
    "lookup_level"
]

# Counteragent's planted errors
planted = df[
    ["original_operation_id", "level", "error_type"]
].copy()

planted.columns = [
    "record_id",
    "counteragent_level",
    "counteragent_error"
]

# Remove empty rows
original = original.dropna(subset=["record_id"])
planted = planted.dropna(subset=["record_id"])

# ==================================================
# 3. NORMALISE IDS
# ==================================================

def normalise_id(value):
    if pd.isna(value):
        return None

    value = str(value).strip()

    # Avoid mismatches such as 123.0 vs 123
    if value.endswith(".0"):
        value = value[:-2]

    return value.upper()


original["record_id"] = original["record_id"].apply(normalise_id)
planted["record_id"] = planted["record_id"].apply(normalise_id)

# Remove any IDs that became empty
original = original.dropna(subset=["record_id"])
planted = planted.dropna(subset=["record_id"])

# ==================================================
# 4. MATCH FINDINGS AGAINST PLANTED ERRORS
# ==================================================

comparison = original.merge(
    planted,
    on="record_id",
    how="left",
    indicator=True
)

comparison["match_status"] = comparison["_merge"].map({
    "both": "Matched planted error",
    "left_only": "Not found in counteragent log"
})

comparison = comparison.drop(columns=["_merge"])

# ==================================================
# 5. INITIAL ASSESSMENT
# ==================================================

def assess_match(row):

    if row["match_status"] == "Not found in counteragent log":
        return "Unmatched - investigate possible false positive"

    if str(row["counteragent_level"]).lower() == "severe":
        return "Severe - verify against the moderate dataset"

    return "Matched - manually review diagnosis"


comparison["initial_assessment"] = comparison.apply(
    assess_match,
    axis=1
)

# Leave this column for your manual assessment
comparison["diagnosis_assessment"] = "Needs review"

# ==================================================
# 6. IDENTIFY PLANTED ERRORS MISSED BY THE AGENT
# ==================================================

original_ids = set(original["record_id"])

missed = planted[
    ~planted["record_id"].isin(original_ids)
].copy()

missed["assessment"] = "Planted error not identified by original agent"

# ==================================================
# 7. PRINT RESULTS
# ==================================================

print("\n========== MATCHED FINDINGS ==========\n")

print(
    comparison[
        [
            "record_id",
            "original_agent_issue",
            "counteragent_error",
            "lookup_level",
            "match_status",
            "initial_assessment"
        ]
    ].to_string(index=False)
)

print("\n========== SUMMARY ==========\n")

print(f"Original agent findings: {len(original)}")
print(f"Counteragent planted error entries: {len(planted)}")
print(f"Matched findings: {(comparison['match_status'] == 'Matched planted error').sum()}")
print(f"Unmatched original findings: {(comparison['match_status'] == 'Not found in counteragent log').sum()}")
print(f"Planted errors missed by original agent: {len(missed)}")

print("\n========== MISSED PLANTED ERRORS ==========\n")

print(
    missed[
        ["record_id", "counteragent_level", "counteragent_error"]
    ].to_string(index=False)
)

# ==================================================
# 8. EXPORT RESULTS
# ==================================================

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

    comparison.to_excel(
        writer,
        sheet_name="Diagnosis Comparison",
        index=False
    )

    missed.to_excel(
        writer,
        sheet_name="Missed Errors",
        index=False
    )

    planted.to_excel(
        writer,
        sheet_name="All Planted Errors",
        index=False
    )

print(f"\nAnalysis exported successfully to:\n{output_file}")
