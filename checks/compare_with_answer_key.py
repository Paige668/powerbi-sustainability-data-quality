"""Re-implement the report's data quality rules in Python and score them against the answer key.

Mirrors the Power Query logic in snippets/powerquery_snippets.txt (2.5-2.10):
keep the latest file version per site and quarter, clean text numbers, convert MWh to kWh,
then flag R1 non-numeric, R2 negative, R4 outlier vs the site+metric median, R0 text number,
R6 missing submission and R7 late submission.

Run from the repo root:  python3 -I checks/compare_with_answer_key.py   (needs pandas, openpyxl)
"""

import re
from pathlib import Path

import openpyxl
import pandas as pd

DATA = Path(__file__).resolve().parent.parent / "data"

# ---- measurements from the latest file version per site and quarter ----
latest = {}
for f in sorted((DATA / "raw" / "site_submissions").glob("*.xlsx")):
    site, period, ver = re.match(r"(\w+)_(\d{4}Q\d)(?:_v(\d))?\.xlsx", f.name).groups()
    ver = int(ver or 1)
    if latest.get((site, period), (0, None))[0] < ver:
        latest[(site, period)] = (ver, f)

rows = []
for (site, period), (_, f) in latest.items():
    sheet = openpyxl.load_workbook(f, data_only=True)["Submission"]
    for metric_id, _, raw, unit, _ in list(sheet.iter_rows(values_only=True))[8:]:
        if metric_id is None:
            continue
        if isinstance(raw, (int, float)):
            value, status = float(raw), "ok"
        else:
            try:
                value, status = float(str(raw).replace(" ", "").replace(",", ".")), "text_converted"
            except ValueError:
                value, status = None, "non_numeric"
        if value is not None and unit == "MWh":
            value *= 1000
        rows.append({"site_id": site, "period": period, "metric_id": metric_id, "value": value, "status": status})

m = pd.DataFrame(rows)
m = m.merge(m.groupby(["site_id", "metric_id"])["value"].median().rename("site_median").reset_index(),
            on=["site_id", "metric_id"])


def value_rule(r):
    if r.status == "non_numeric":
        return "R1"
    if pd.notna(r.value) and r.value < 0:
        return "R2"
    if pd.notna(r.value) and r.site_median > 0 and not 0.33 <= r.value / r.site_median <= 3:
        return "R4"
    if r.status == "text_converted":
        return "R0"
    return None


m["rule_id"] = m.apply(value_rule, axis=1)
flags = m.loc[m.rule_id.notna(), ["site_id", "period", "metric_id", "rule_id"]]

# ---- submission-level rules ----
log = pd.read_csv(DATA / "reference" / "submission_log.csv")
days_late = (pd.to_datetime(log.submitted_date) - pd.to_datetime(log.due_date)).dt.days
log["rule_id"] = None
log.loc[days_late > 0, "rule_id"] = "R7"
log.loc[log.submitted_date.isna(), "rule_id"] = "R6"
flags = pd.concat([flags, log.loc[log.rule_id.notna(), ["site_id", "period", "rule_id"]]], ignore_index=True)
print("Flags raised by rule:\n", flags.rule_id.value_counts().to_string(), "\n")

# ---- score against the answer key ----
key = pd.read_csv(DATA / "_answer_key" / "dq_issues_injected.csv")
RULE_FOR = {"non_numeric": "R1", "negative_value": "R2", "typo_spike": "R4", "unit_error": "R4",
            "text_number_format": "R0", "late_submission": "R7", "missing_submission": "R6"}
VALUE_LEVEL = {"non_numeric", "negative_value", "typo_spike", "unit_error"}


def outcome(r):
    if r.issue_type == "resubmission":
        return "handled by keep-latest-version step"
    rule = RULE_FOR.get(r.issue_type)
    if rule is None:
        return "not caught (no rule yet)"
    hit = flags[(flags.site_id == r.site_id) & (flags.period == r.period) & (flags.rule_id == rule)]
    if r.issue_type in VALUE_LEVEL:
        hit = hit[hit.metric_id == r.metric_id]
    return "caught" if len(hit) else "missed"


key["outcome"] = key.apply(outcome, axis=1)
print(pd.crosstab(key.issue_type, key.outcome, margins=True).to_string(), "\n")

# ---- false positives: blocking flags (R1/R2/R4) that match no planted issue ----
planted = set(zip(key.site_id, key.period, key.metric_id))
blocking = flags[flags.rule_id.isin(["R1", "R2", "R4"])]
false_pos = blocking[[(s, p, mt) not in planted for s, p, mt in zip(blocking.site_id, blocking.period, blocking.metric_id)]]
print(f"R1/R2/R4 flags with no planted issue behind them: {len(false_pos)}")
