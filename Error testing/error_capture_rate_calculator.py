{\rtf1\ansi\ansicpg1252\cocoartf2908
\cocoatextscaling0\cocoaplatform0{\fonttbl\f0\fswiss\fcharset0 Helvetica;}
{\colortbl;\red255\green255\blue255;}
{\*\expandedcolortbl;;}
\paperw11900\paperh16840\margl1440\margr1440\vieww11520\viewh8400\viewkind0
\pard\tx720\tx1440\tx2160\tx2880\tx3600\tx4320\tx5040\tx5760\tx6480\tx7200\tx7920\tx8640\pardirnatural\partightenfactor0

\f0\fs24 \cf0 import openpyxl\
import pandas as pd\
\
# 1. File paths\
MOD_FILE = "Offshore_Wind_Named_Moderate (1).xlsx"\
LOG_FILE = "Offshore_Wind_Named_Private_Error_Log (1).xlsx"\
AGENT_FILE = "20260127_eww_opendatabasewerror.xlsx"\
\
# 2. Load Private Error Log & filter to Moderate tier\
error_log = pd.read_excel(LOG_FILE, sheet_name="Error_Log")\
mod_log = error_log[error_log["level"] == "Moderate"].copy()\
\
# 3. Verify cell-by-cell which logged errors exist in the Moderate workbook\
wb_mod = openpyxl.load_workbook(MOD_FILE, data_only=False)\
\
\
def values_match(expected, actual):\
  if pd.isna(expected) and (actual is None or str(actual).strip() == ""):\
    return True\
  if pd.isna(expected) or actual is None:\
    return False\
  try:\
    if abs(float(expected) - float(actual)) < 1e-6:\
      return True\
  except (ValueError, TypeError):\
    pass\
  return str(expected).strip() == str(actual).strip()\
\
\
verified_flags = []\
for _, row in mod_log.iterrows():\
  ws = wb_mod[row["worksheet"]]\
  actual_val = ws[str(row["cell"]).strip()].value\
  verified_flags.append(values_match(row["modified_value"], actual_val))\
\
mod_log["present_in_moderate"] = verified_flags\
planted_errors = mod_log[mod_log["present_in_moderate"]].copy()\
\
# 4. Load Original Agent Findings\
agent_df = pd.read_excel(AGENT_FILE, sheet_name="error capturing analysis")\
agent_findings = agent_df[agent_df["record_id_original"].notna()][\
    ["record_id_original", "issue"]\
].copy()\
\
agent_ids = set(agent_findings["record_id_original"].str.strip())\
\
# 5. Match planted errors against agent findings\
# Direct match on original_operation_id\
direct_mask = planted_errors["original_operation_id"].isin(agent_ids)\
\
# Secondary match for duplicate_operation_id (where operation_id was overwritten with modified_value)\
dup_mask = (~direct_mask) & (\
    planted_errors["error_type"] == "duplicate_operation_id"\
)\
dup_detected_count = 0\
if dup_mask.any():\
  # Count how many duplicate key rows the agent flagged on the target duplicate ID (minus 1 for the original row)\
  target_dup_ids = planted_errors.loc[dup_mask, "modified_value"].unique()\
  for dup_id in target_dup_ids:\
    flagged_dups = agent_findings[\
        (agent_findings["record_id_original"] == dup_id)\
        & (\
            agent_findings["issue"].str.contains(\
                "Duplicate key", case=False, na=False\
            )\
        )\
    ]\
    # 41 rows share the ID -> 40 planted duplicates\
    dup_detected_count += min(\
        len(flagged_dups) - 1,\
        (planted_errors.loc[dup_mask, "modified_value"] == dup_id).sum(),\
    )\
\
total_planted = len(planted_errors)\
direct_captured = int(direct_mask.sum())\
total_captured = direct_captured + dup_detected_count\
missed = total_planted - total_captured\
\
# 6. Calculate False Positives (issues flagged on IDs not in Moderate planted set or duplicate target)\
valid_target_ids = set(planted_errors["original_operation_id"]).union(\
    set(\
        planted_errors.loc[\
            planted_errors["error_type"] == "duplicate_operation_id",\
            "modified_value",\
        ]\
    )\
)\
false_positive_rows = agent_findings[\
    ~agent_findings["record_id_original"].isin(valid_target_ids)\
]\
\
# 7. Output Summary Metrics\
recall = (total_captured / total_planted) * 100\
precision_by_id = (\
    total_captured / (total_captured + false_positive_rows["record_id_original"].nunique())\
) * 100\
\
print(f"Total Moderate Logged Errors:       \{len(mod_log)\}")\
print(f"Verified Present in Moderate File:  \{total_planted\}")\
print(f"Captured (Direct ID Match):         \{direct_captured\}")\
print(f"Captured (Duplicate ID Overwrite):  \{dup_detected_count\}")\
print(f"Total Captured Planted Errors:      \{total_captured\}")\
print(f"Missed Planted Errors:              \{missed\}")\
print(f"Error Capture Rate (Recall):        \{recall:.2f\}%")\
print(\
    f"False Positive Unique Record IDs:   \{false_positive_rows['record_id_original'].nunique()\}"\
)\
print(f"Record-Level Precision:             \{precision_by_id:.2f\}%")}
