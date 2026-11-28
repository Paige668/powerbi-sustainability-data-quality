"""Generate a SYNTHETIC multi-site sustainability reporting dataset for a Power BI portfolio project.

Fictional company: "Nordpolymer Group" (12 polymer manufacturing sites, 2023 Q1 - 2025 Q4).
Nothing here is real company data. The only real input is Our World in Data's electricity
carbon intensity (gCO2/kWh by country and year), read from ../data/reference.

Output (all under ../data):
  raw/site_submissions/<SITE>_<YYYY>Q<n>[_v2].xlsx   one reporting template per site and quarter, as sites send them
  reference/sites.csv, metrics.csv, fuel_emission_factors.csv, targets.csv, submission_log.csv,
  reference/grid_carbon_intensity.csv                 OWID rows for the 10 countries, 2023-2025
  _answer_key/dq_issues_injected.csv                  every data quality problem planted on purpose
                                                      (do NOT load into Power BI; use it to check your rules)

Run:  python3 -I generate_data.py        (needs openpyxl; same seed gives the same data every time)
"""

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

SEED = 20261124
random.seed(SEED)

ROOT = Path(__file__).resolve().parent.parent / "data"
RAW = ROOT / "raw" / "site_submissions"
REF = ROOT / "reference"
KEY = ROOT / "_answer_key"

YEARS = [2023, 2024, 2025]
QUARTERS = [(y, q) for y in YEARS for q in (1, 2, 3, 4)]

# site_id, name, country (OWID entity), region, business_unit, base production t/quarter, gas-heavy?
SITES = [
    ("SE01", "Nordpolymer Halmstad", "Sweden", "Nordics", "Sealing Solutions", 2400, False),
    ("SE02", "Nordpolymer Värnamo", "Sweden", "Nordics", "Industrial Hoses", 1500, False),
    ("PL01", "Nordpolymer Kraków", "Poland", "Central Europe", "Industrial Hoses", 3100, True),
    ("PL02", "Nordpolymer Łódź", "Poland", "Central Europe", "Antivibration", 2200, True),
    ("DE01", "Nordpolymer Hannover", "Germany", "Western Europe", "Sealing Solutions", 2800, True),
    ("CZ01", "Nordpolymer Brno", "Czechia", "Central Europe", "Antivibration", 1900, True),
    ("IT01", "Nordpolymer Bergamo", "Italy", "Southern Europe", "Coated Fabrics", 1600, True),
    ("FR01", "Nordpolymer Lyon", "France", "Western Europe", "Coated Fabrics", 1300, False),
    ("CN01", "Nordpolymer Suzhou", "China", "Asia", "Sealing Solutions", 3600, True),
    ("IN01", "Nordpolymer Pune", "India", "Asia", "Industrial Hoses", 2100, True),
    ("MX01", "Nordpolymer Querétaro", "Mexico", "Americas", "Antivibration", 1800, True),
    ("BR01", "Nordpolymer Curitiba", "Brazil", "Americas", "Coated Fabrics", 1400, False),
]

# metric_id, label, reporting unit, category, ESRS topic (illustrative mapping), lower-is-better
METRICS = [
    ("PROD", "Production output", "t", "Activity", "", False),
    ("ELEC", "Purchased electricity", "kWh", "Energy", "E1 Climate change", True),
    ("ELEC_REN", "Renewable electricity with certificates", "kWh", "Energy", "E1 Climate change", False),
    ("GAS", "Natural gas", "kWh", "Energy", "E1 Climate change", True),
    ("DIESEL", "Diesel (site vehicles, generators)", "l", "Energy", "E1 Climate change", True),
    ("WATER", "Water withdrawal", "m3", "Water", "E3 Water and marine resources", True),
    ("WASTE_TOT", "Total waste", "t", "Waste", "E5 Resource use and circular economy", True),
    ("WASTE_REC", "Waste sent to recycling", "t", "Waste", "E5 Resource use and circular economy", False),
    ("WASTE_HAZ", "Hazardous waste", "t", "Waste", "E5 Resource use and circular economy", True),
    ("HOURS", "Hours worked", "h", "Social", "S1 Own workforce", False),
    ("LTI", "Lost-time injuries", "count", "Social", "S1 Own workforce", True),
]

# Illustrative fuel factors (kg CO2e per unit). Placeholders: check the current DEFRA / IPCC values
# before you quote any number in an interview, and replace them here if they differ.
FUEL_FACTORS = [
    ("GAS", "kWh", 0.183, "Illustrative, close to UK DEFRA conversion factors for natural gas (gross CV). Verify before quoting."),
    ("DIESEL", "l", 2.51, "Illustrative, close to UK DEFRA conversion factors for diesel (average biofuel blend). Verify before quoting."),
]

issues = []  # rows for the answer key


def log_issue(site, year, q, metric, issue_type, detail):
    issues.append({"site_id": site, "period": f"{year}Q{q}", "metric_id": metric,
                   "issue_type": issue_type, "detail": detail})


def season(q, metric):
    """Gas and electricity higher in winter quarters for northern sites; mild effect elsewhere."""
    if metric == "GAS":
        return {1: 1.35, 2: 0.85, 3: 0.65, 4: 1.15}[q]
    if metric == "ELEC":
        return {1: 1.08, 2: 0.97, 3: 0.95, 4: 1.0}[q]
    return 1.0


def true_values(site, year, q):
    """Clean 'true' values for one site and quarter, with a slow efficiency trend over time."""
    sid, _, country, _, _, base_prod, gas_heavy = site
    t = (year - 2023) * 4 + (q - 1)  # 0..11
    prod = base_prod * random.uniform(0.9, 1.1) * (1 + 0.01 * t)
    eff = 1 - 0.012 * t  # energy intensity improves ~1.2 % per quarter
    elec = prod * random.uniform(950, 1150) * eff * season(q, "ELEC")
    ren_share = {"Sweden": 0.95, "France": 0.6, "Germany": 0.45, "Italy": 0.35, "Brazil": 0.7}.get(country, 0.1)
    ren_share = min(1.0, ren_share + 0.02 * t)
    gas = prod * random.uniform(600, 800) * (1.5 if gas_heavy else 0.6) * eff * season(q, "GAS")
    diesel = prod * random.uniform(0.6, 1.0)
    water = prod * random.uniform(2.0, 3.5) * (1 - 0.008 * t)
    waste_tot = prod * random.uniform(0.045, 0.07)
    rec_rate = min(0.92, random.uniform(0.45, 0.65) + 0.015 * t)
    waste_rec = waste_tot * rec_rate
    waste_haz = waste_tot * random.uniform(0.04, 0.09)
    fte = prod / 12
    hours = fte * 1650 / 4 * random.uniform(0.95, 1.05)
    lti = max(0, int(random.gauss(hours / 400_000, 0.8)))
    return {
        "PROD": round(prod, 1), "ELEC": round(elec), "ELEC_REN": round(elec * ren_share), "GAS": round(gas),
        "DIESEL": round(diesel), "WATER": round(water), "WASTE_TOT": round(waste_tot, 2),
        "WASTE_REC": round(waste_rec, 2), "WASTE_HAZ": round(waste_haz, 2), "HOURS": round(hours), "LTI": lti,
    }


def write_template(path, site, year, q, rows, version):
    """One site's quarterly reporting template, the way a site controller would fill it in."""
    sid, name, country, *_ = site
    wb = Workbook()
    ws = wb.active
    ws.title = "Submission"
    ws["A1"] = "Nordpolymer Group (FICTIONAL) - Quarterly sustainability reporting template"
    ws["A1"].font = Font(bold=True)
    ws["A2"], ws["B2"] = "Site ID", sid
    ws["A3"], ws["B3"] = "Site name", name
    ws["A4"], ws["B4"] = "Country", country
    ws["A5"], ws["B5"] = "Reporting period", f"{year}Q{q}"
    ws["A6"], ws["B6"] = "Template version", version
    header = ["Metric ID", "Metric", "Value", "Unit", "Comment"]
    for col, h in enumerate(header, start=1):
        c = ws.cell(row=8, column=col, value=h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
    for i, r in enumerate(rows, start=9):
        for col, key in enumerate(["metric_id", "label", "value", "unit", "comment"], start=1):
            ws.cell(row=i, column=col, value=r[key])
    ws.column_dimensions["B"].width = 42
    ws.column_dimensions["E"].width = 40
    wb.save(path)


def main():
    for d in (RAW, REF, KEY):
        d.mkdir(parents=True, exist_ok=True)
    for old in RAW.glob("*.xlsx"):
        old.unlink()

    metric_meta = {m[0]: m for m in METRICS}
    submission_log = []

    # Pick which defects go where, up front, so the answer key is complete.
    all_cells = [(s, y, q) for s in SITES for (y, q) in QUARTERS]
    missing_files = {("IN01", 2024, 3), ("MX01", 2025, 2)}
    late = set(random.sample([(s[0], y, q) for s, y, q in all_cells], 14))
    v2_cells = set(random.sample([(s[0], y, q) for s, y, q in all_cells if (s[0], y, q) not in missing_files], 6))
    mwh_reporters = {"PL01", "CN01"}  # legitimately report electricity in MWh (unit column says MWh)
    european_decimal = {"DE01", "IT01", "FR01"}  # write numbers as text like "1 234,5" in some quarters

    for site in SITES:
        sid = site[0]
        for (y, q) in QUARTERS:
            due = date(y, {1: 4, 2: 7, 3: 10, 4: 1}[q], 30) if q != 4 else date(y + 1, 1, 30)
            if (sid, y, q) in missing_files:
                submission_log.append({"site_id": sid, "period": f"{y}Q{q}", "due_date": due.isoformat(),
                                       "submitted_date": "", "file_version": ""})
                log_issue(sid, y, q, "", "missing_submission", "No file received for this quarter")
                continue

            vals = true_values(site, y, q)
            rows = []
            for mid, label, unit, *_ in METRICS:
                v = vals[mid]
                u = unit
                comment = ""
                if mid in ("ELEC", "ELEC_REN") and sid in mwh_reporters:
                    v, u = round(v / 1000, 2), "MWh"
                rows.append({"metric_id": mid, "label": label, "value": v, "unit": u, "comment": comment})

            def row(mid):
                return next(r for r in rows if r["metric_id"] == mid)

            # --- planted defects (each logged in the answer key) ---
            r = random.random()
            if r < 0.06:
                rr = row("ELEC")
                if rr["unit"] == "kWh":
                    rr["value"] = round(rr["value"] / 1000, 2)  # MWh number, still labelled kWh
                    log_issue(sid, y, q, "ELEC", "unit_error", "Value entered in MWh but unit says kWh (~1000x too low)")
            elif r < 0.12:
                rr = row(random.choice(["WATER", "GAS", "DIESEL"]))
                rr["value"] = rr["value"] * 10
                log_issue(sid, y, q, rr["metric_id"], "typo_spike", "Value 10x the true value (extra digit)")
            elif r < 0.16:
                mid = random.choice(["WATER", "WASTE_HAZ", "HOURS"])
                rows = [x for x in rows if x["metric_id"] != mid]
                log_issue(sid, y, q, mid, "missing_metric", "Metric row left out of the template")
            elif r < 0.19:
                rr = row("WASTE_REC")
                rr["value"] = round(row("WASTE_TOT")["value"] * random.uniform(1.05, 1.3), 2)
                log_issue(sid, y, q, "WASTE_REC", "logic_error", "Recycled waste greater than total waste")
            elif r < 0.21:
                rr = row("DIESEL")
                rr["value"] = -abs(rr["value"])
                log_issue(sid, y, q, "DIESEL", "negative_value", "Negative consumption")
            elif r < 0.24:
                rr = row("WASTE_HAZ")
                rr["value"], rr["comment"] = "n/a", "Waste contractor invoice not received yet"
                log_issue(sid, y, q, "WASTE_HAZ", "non_numeric", "Text 'n/a' in a numeric field")

            if sid in european_decimal and q in (2, 4):
                for rr in rows:
                    if isinstance(rr["value"], (int, float)) and rr["metric_id"] in ("GAS", "WATER"):
                        s = f"{rr['value']:,.1f}".replace(",", " ").replace(".", ",")
                        rr["value"] = s
                log_issue(sid, y, q, "GAS;WATER", "text_number_format", "Numbers stored as text with space thousands separator and decimal comma")

            submitted = due + timedelta(days=random.randint(-12, -1))
            if (sid, y, q) in late:
                submitted = due + timedelta(days=random.randint(3, 25))
                log_issue(sid, y, q, "", "late_submission", f"Submitted {submitted.isoformat()}, due {due.isoformat()}")

            fname = RAW / f"{sid}_{y}Q{q}.xlsx"
            write_template(fname, site, y, q, rows, "v1")
            version = "v1"

            if (sid, y, q) in v2_cells:
                # Resubmission: corrects production, overwrites v1. Only the latest version should count.
                rows2 = [dict(x) for x in rows]
                p = next(x for x in rows2 if x["metric_id"] == "PROD")
                if isinstance(p["value"], (int, float)):
                    p["value"] = round(p["value"] * random.uniform(1.02, 1.08), 1)
                p["comment"] = "Corrected after month-end close (resubmission)"
                write_template(RAW / f"{sid}_{y}Q{q}_v2.xlsx", site, y, q, rows2, "v2")
                version = "v2"
                submitted = submitted + timedelta(days=random.randint(5, 15))
                log_issue(sid, y, q, "PROD", "resubmission", "v1 and v2 files both present; keep v2 only")

            submission_log.append({"site_id": sid, "period": f"{y}Q{q}", "due_date": due.isoformat(),
                                   "submitted_date": submitted.isoformat(), "file_version": version})

    # --- reference tables ---
    with open(REF / "sites.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["site_id", "site_name", "country", "region", "business_unit"])
        for s in SITES:
            w.writerow(s[:5])

    with open(REF / "metrics.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["metric_id", "metric", "standard_unit", "category", "esrs_topic", "lower_is_better"])
        for m in METRICS:
            w.writerow(m)

    with open(REF / "fuel_emission_factors.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["metric_id", "unit", "kg_co2e_per_unit", "source_note"])
        w.writerows(FUEL_FACTORS)

    with open(REF / "targets.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["kpi", "baseline_year", "target_year", "target_change_vs_baseline", "note"])
        w.writerow(["Scope 1+2 emissions (location-based)", 2023, 2030, -0.42, "Fictional target, linear path"])
        w.writerow(["Waste recycling rate", 2023, 2030, 0.80, "Fictional absolute target (80 %)"])
        w.writerow(["Water intensity (m3 per t)", 2023, 2030, -0.20, "Fictional target"])

    with open(REF / "submission_log.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["site_id", "period", "due_date", "submitted_date", "file_version"])
        w.writeheader()
        w.writerows(submission_log)

    countries = {s[2] for s in SITES}
    src = REF / "owid_carbon_intensity_electricity_full.csv"
    with open(src, encoding="utf-8") as fin, open(REF / "grid_carbon_intensity.csv", "w", newline="", encoding="utf-8") as fout:
        r = csv.DictReader(fin)
        w = csv.writer(fout)
        w.writerow(["country", "year", "g_co2_per_kwh", "source"])
        for row in r:
            if row["entity"] in countries and int(row["year"]) in YEARS:
                w.writerow([row["entity"], row["year"], row["co2_intensity__gco2_kwh"],
                            "Our World in Data (Ember / Energy Institute), carbon-intensity-electricity"])

    with open(KEY / "dq_issues_injected.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["site_id", "period", "metric_id", "issue_type", "detail"])
        w.writeheader()
        w.writerows(issues)

    files = len(list(RAW.glob("*.xlsx")))
    by_type = {}
    for i in issues:
        by_type[i["issue_type"]] = by_type.get(i["issue_type"], 0) + 1
    print(f"{files} template files in {RAW}")
    print("planted issues:", dict(sorted(by_type.items())))


if __name__ == "__main__":
    main()
