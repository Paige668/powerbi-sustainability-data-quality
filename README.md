# Multi-site sustainability reporting and data quality control (Power BI)

> **All company data in this project is synthetic.** "Nordpolymer Group" is a fictional polymer manufacturer with 12 sites.
> The only real input is the electricity grid carbon intensity by country and year from Our World in Data.

A Power BI report that takes the quarterly sustainability templates sent in by 12 sites, cleans and validates them,
and reports Scope 1 and Scope 2 emissions against a 2030 target. Values that fail validation are kept out of the
totals and listed in an issue log, so every number in the report can be traced back to a site and a quarter.

![Executive overview](docs/executive_overview.png)
![Data quality](docs/data_quality.png)

Full report as PDF: [docs/Nordpolymer_Sustainability.pdf](docs/Nordpolymer_Sustainability.pdf) ·
Power BI file: [Nordpolymer_Sustainability.pbix](Nordpolymer_Sustainability.pbix)

## Key findings and actions

1. **Unvalidated data would have reversed the 2024 trend.** As reported, 2024 Scope 1+2 emissions were 73,425 t,
   up 15% on 2023 (63,857 t). After validation they are 54,377 t, a fall of 10%. Almost all of the difference
   (18,951 t) comes from four natural gas readings (Suzhou, Querétaro, Pune, Curitiba) at 6 to 16 times the site's usual level.
   *Action: check gas readings against each site's own history when the template is submitted, not at year end.*
2. **The group is about 3% behind its 2030 path.** 2025 Scope 1+2 is 55,000 t: 9.3% below 2023, but 1.1% above 2024
   and 1,647 t above the linear path to −42% by 2030 (53,353 t).
3. **The grid mix, not the process, drives the gap between sites.** Emission intensity in 2025 ranges from
   about 100 kg CO2e per tonne at the Swedish sites and Lyon (France) to 748–774 kg at Łódź and Kraków (Poland) and Pune (India).
   Kraków is the largest emitter (10,557 t, 77% of it purchased electricity) and has cut only 1.9% since 2023.
   Pune (+5.9%) and Curitiba (+9.0%) have increased.
   *Action: put renewable electricity contracts at Kraków, Łódź, Pune and Suzhou first. These sites buy about 29% renewable
   electricity, against 52% for the group.*
4. **Recycling is well short of target.** The 2025 recycling rate is 68.7% against an 80% target. Curitiba (62.3%),
   Hannover (63.7%) and Lyon (64.5%) are lowest.
5. **Reporting discipline.** Across 2023–2025, 84.7% of submissions arrived on time and 98.0% of expected values were received.
   Pune has the most open issues (8). Six of the 20 late submissions were corrected files (v2) sent after the deadline.

## Data quality rules

Each rule writes one row per issue into the `DQ_Issues` table. Values flagged by R1, R2 or R4 are excluded from all
"validated" measures (24 values). They are not estimated or filled in.

| Rule | Checks | Severity | Issues |
|---|---|---|---|
| R0 | Number stored as text, e.g. `2 460 017,0` (converted automatically) | Info | 35 |
| R1 | Value is not a number, e.g. `n/a` | High | 4 |
| R2 | Negative value | High | 4 |
| R4 | Value above 3× or below 0.33× the median for the same site and metric | High | 16 |
| R6 | Quarterly file not received | High | 2 |
| R7 | File received after the due date | Medium | 20 |

The latest file version is used when a site sends a correction (v2 replaces v1).

### How many planted issues the rules catch

The data generator plants 72 issues of 10 types and writes them to an answer key
(`data/_answer_key/`, never loaded into Power BI).
[`checks/compare_with_answer_key.py`](checks/compare_with_answer_key.py) re-implements the rules in Python and
scores them against that key.

| | Planted | Result |
|---|---|---|
| Typo spikes (×10), unit errors (MWh entered as kWh) | 16 | 16 caught by R4 |
| Non-numeric, negative values | 8 | 8 caught by R1, R2 |
| Numbers stored as text | 18 | 18 caught and converted (R0) |
| Late, missing submissions | 16 | 16 caught by R7, R6 |
| Corrected files sent as v2 | 6 | handled by keeping the latest version |
| Metric row missing from the template | 6 | **not caught**: rule R5 not built yet |
| Recycled waste greater than total waste | 2 | **not caught**: rule R3 not built yet |

**58 of 72 caught by a rule, 64 of 72 handled, 0 false positives** among the blocking rules (R1, R2, R4).
The 8 misses are the two rule types that are not built yet.

## How it is built

**Power Query**
- A `DataFolder` parameter and the Folder connector read all 148 Excel templates at once.
- The site and quarter come from the file name. Group By (Max of version, All Rows) keeps only the latest version.
  This leaves 142 files, because 2 quarterly files were never sent.
- For each workbook, skip the 7 header rows and promote the column headers.
- Clean text numbers (space as thousands separator, comma as decimal sign). Values that cannot be parsed become null
  and are flagged rather than dropped. Convert MWh to kWh.
- Merge the grid carbon intensity on **country and year**, and the fuel emission factors on metric.
- `DQ_Issues` is a separate query built from the cleaned measurements and the submission log.

**Model**
- Star schema with two fact tables, `FactMeasurement` (one row per site, quarter and metric) and `FactSubmission`
  (one row per site and quarter), plus `DQ_Issues`.
- Dimensions: `DimSite`, `DimMetric` and a DAX `DimDate` marked as the date table. `Targets` is a reference table.

**DAX** (17 measures). Validated totals use a calculated column `dq_excluded`. Ratios and comparisons
(YoY, vs 2023, target path) return blank on multi-year total rows instead of summing percentages:

```DAX
Scope 1+2 YoY % =
VAR cur = [Scope 1+2 (t)]
VAR py  = CALCULATE ( [Scope 1+2 (t)], SAMEPERIODLASTYEAR ( DimDate[Date] ) )
RETURN IF ( HASONEVALUE ( DimDate[Year] ) && NOT ISBLANK ( py ), DIVIDE ( cur - py, py ) )
```

**Emission method**
- Scope 2 (location-based): electricity kWh × grid intensity for the site's country and year (Our World in Data).
- Scope 1: natural gas kWh × 0.183 kg and diesel litres × 2.51 kg CO2e. These are illustrative factors close to the
  UK DEFRA values and should be checked before use.
- Intensity: Scope 1+2 kg CO2e per tonne of production.

Every KPI on both pages was recalculated in Python from the raw files and matches the report.

## Limitations and next steps

- Excluded values are left out, not replaced, so quarters with excluded values are understated. A next step is to
  estimate them from the site's history and label them as estimates.
- Rules R3 (recycled waste must not exceed total waste) and R5 (every metric present in every file) are still to be built.
- Market-based Scope 2, a site drill-down page and row-level security (site managers see only their site) are planned.
- The fuel factors and all targets are illustrative.

## Repository

| Path | Contents |
|---|---|
| `Nordpolymer_Sustainability.pbix` | The Power BI report |
| `docs/` | Screenshots and PDF export |
| `data/raw/site_submissions/` | 148 synthetic Excel templates as sites send them |
| `data/reference/` | Sites, metrics, emission factors, targets, submission log, grid intensity |
| `data/_answer_key/` | The planted issues (for scoring only) |
| `generator/generate_data.py` | Generates the synthetic data (fixed seed) |
| `snippets/` | The Power Query and DAX code used in the report, and the report theme |
| `checks/compare_with_answer_key.py` | Scores the data quality rules against the answer key |

## Data source

Electricity carbon intensity: Our World in Data, based on Ember and the Energy Institute, licensed under CC BY 4.0.
All other data is synthetic.
