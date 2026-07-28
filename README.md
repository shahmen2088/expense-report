# Expense Reporting Data Quality Case

> **Data notice:** all transactions, counterparties, projects, exchange rates and
> classifications in this repository are **synthetic sample data**. They do not
> represent real people, companies or business activity.

## Business Question

How much reportable expense did each project incur in June 2026, by management
report line, after currency conversion and explicit data-quality controls?

The case models a month-end analyst workflow in which an expense extract cannot
be aggregated safely until transaction and reference-data exceptions have been
isolated. The deliverable is a reviewable Excel workbook rather than an opaque
cleaned dataset.

## Reporting Rules

- The reporting period is fixed to `2026-06-01` through `2026-06-30`.
- The reporting currency is EUR.
- EUR transactions use a conversion rate of `1.0`.
- Every non-EUR currency uses the matching `month + currency` rate from
  `rates.csv`; the logic is currency-agnostic, not hard-coded to USD.
- Converted transaction amounts are rounded to two decimals with `ROUND_HALF_UP`.
- Both occurrences of a duplicated `bill_id` are rejected.
- A transaction is reportable only when every validation rule passes.
- The final report is aggregated by `project + report_line`.
- Detail-to-report reconciliation passes when the absolute EUR difference is at
  most `0.01`.

Lookup joins use pandas `merge(validate="many_to_one")`. Duplicate lookup keys
are removed from the joinable reference set and surfaced as control exceptions,
preventing accidental row multiplication.

## Data Quality

The pipeline keeps four distinct logical layers in the output workbook:

| Layer | Purpose |
|---|---|
| Raw Data | Source transaction rows exactly as loaded |
| Validated | Normalized and enriched rows with status and rejection reasons |
| Reportable Detail | Rows that pass every rule and feed the report |
| Rejected | Non-reportable rows retained for remediation |

Transaction controls cover duplicate or missing IDs, missing projects, invalid
dates and amounts, unknown or missing categories, dates outside the reporting
period, nonpositive amounts, and missing or ambiguous exchange rates. Reference
controls cover missing fields, nonpositive rates, duplicate `month + currency`
rates and duplicate classifier keys.

Rejected-row counts by reason are non-additive: one row can fail more than one
rule. The row-partition control independently proves that
`raw rows = reportable rows + rejected rows`.

## Result

Running the supplied synthetic sample produces:

| KPI | Result |
|---|---:|
| Raw transaction rows | 102 |
| Reportable rows | 44 |
| Rejected rows | 58 |
| Projects reported | 5 |
| Report lines reported | 9 |
| Reportable expense | EUR 111,769.96 |

The generated workbook is `outputs/expense_report_june_2026.xlsx` and contains:

- `Summary`: period, population, acceptance rate, financial total and status;
- `Expense Report`: the actual `project + report_line` aggregate;
- `Control Summary` and `Reconciliation`: row and financial controls;
- `DQ Summary`, `Rate Issues`, `Classifier Issues`: exception metrics;
- `Raw Data`, `Validated`, `Reportable Detail`, `Rejected`: auditable layers.

The workbook is generated and intentionally ignored by Git. Source samples
remain versioned under their actual names: `bills.csv`, `rates.csv` and
`Классификатор.xlsx`.

## Limitations

- Rates are monthly averages supplied in the synthetic lookup, not daily market
  rates or accounting-system rates.
- The model treats nonpositive amounts as exceptions; a production workflow may
  need a separate, approved credit-note policy.
- The classifier and reporting period are local controlled inputs, with no
  source-system lineage or approval metadata.
- The sample demonstrates deterministic controls, not incremental ingestion,
  access control or personally identifiable information handling.

## Run

Python 3.10+ is required.

```bash
python -m venv .venv
# Windows
.venv\Scripts\python -m pip install -r requirements-dev.txt
.venv\Scripts\python main.py
```

The default input and output paths are anchored to the script directory, so the
same command can be invoked from any current working directory:

```bash
python C:\path\to\expense-report\main.py
```

Optional explicit paths:

```bash
python main.py --input-dir . --output outputs/expense_report_june_2026.xlsx
```

Run tests:

```bash
python -m pytest
```
