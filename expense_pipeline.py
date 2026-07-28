from __future__ import annotations

import argparse
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Sequence

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
BILLS_FILE = "bills.csv"
RATES_FILE = "rates.csv"
CLASSIFIER_FILE = "Классификатор.xlsx"
DEFAULT_OUTPUT = BASE_DIR / "outputs" / "expense_report_june_2026.xlsx"

REPORT_START = pd.Timestamp("2026-06-01")
REPORT_END_EXCLUSIVE = pd.Timestamp("2026-07-01")
REPORT_PERIOD_LABEL = "2026-06-01 to 2026-06-30"
RECONCILIATION_TOLERANCE_EUR = 0.01
MONEY_QUANTUM = Decimal("0.01")

BILLS_REQUIRED_COLUMNS = {
    "bill_id",
    "date",
    "vendor",
    "project",
    "category_code",
    "currency",
    "amount",
    "description",
}
RATES_REQUIRED_COLUMNS = {"month", "currency", "rate_to_EUR"}
CLASSIFIER_REQUIRED_COLUMNS = {"category_code", "category_name", "report_line"}

TRANSACTION_CHECKS = (
    "missing_bill_id",
    "duplicate_bill_id",
    "invalid_date",
    "outside_reporting_period",
    "missing_project",
    "missing_category_code",
    "unknown_category",
    "missing_classifier",
    "duplicate_classifier",
    "missing_currency",
    "invalid_amount",
    "nonpositive_amount",
    "missing_rate",
    "duplicate_rate",
)
RATE_CHECKS = (
    "missing_rate_month",
    "missing_rate_currency",
    "missing_rate_value",
    "nonpositive_rate",
    "duplicate_rate",
)
CLASSIFIER_CHECKS = (
    "missing_classifier_code",
    "missing_classifier_name",
    "missing_report_line",
    "duplicate_classifier",
)


@dataclass(frozen=True)
class PipelineResult:
    raw: pd.DataFrame
    validated: pd.DataFrame
    reportable: pd.DataFrame
    rejected: pd.DataFrame
    report: pd.DataFrame
    reconciliation: pd.DataFrame
    dq_summary: pd.DataFrame
    rate_issues: pd.DataFrame
    classifier_issues: pd.DataFrame


def validate_columns(
    dataframe: pd.DataFrame, required_columns: set[str], file_name: str
) -> None:
    missing_columns = sorted(required_columns - set(dataframe.columns))
    if missing_columns:
        raise ValueError(
            f"{file_name}: missing required columns: {', '.join(missing_columns)}"
        )


def load_inputs(input_dir: Path = BASE_DIR) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    input_dir = Path(input_dir).resolve()
    bills = pd.read_csv(input_dir / BILLS_FILE)
    rates = pd.read_csv(input_dir / RATES_FILE)
    classifier = pd.read_excel(input_dir / CLASSIFIER_FILE)

    validate_columns(bills, BILLS_REQUIRED_COLUMNS, BILLS_FILE)
    validate_columns(rates, RATES_REQUIRED_COLUMNS, RATES_FILE)
    validate_columns(classifier, CLASSIFIER_REQUIRED_COLUMNS, CLASSIFIER_FILE)
    return bills, rates, classifier


def _text(series: pd.Series) -> pd.Series:
    return series.astype("string").str.strip().replace("", pd.NA)


def _add_reason(reasons: list[list[str]], mask: pd.Series, reason: str) -> None:
    for position in mask.fillna(False).to_numpy().nonzero()[0]:
        reasons[position].append(reason)


def _money(amount: object, rate: object) -> float:
    if pd.isna(amount) or pd.isna(rate):
        return float("nan")
    converted = Decimal(str(amount)) * Decimal(str(rate))
    return float(converted.quantize(MONEY_QUANTUM, rounding=ROUND_HALF_UP))


def _issue_frame(
    dataframe: pd.DataFrame, reasons: list[list[str]], original_columns: Sequence[str]
) -> pd.DataFrame:
    issue_mask = pd.Series(
        [bool(row_reasons) for row_reasons in reasons], dtype="bool"
    )
    issues = dataframe.loc[issue_mask, list(original_columns)].copy()
    issues.insert(
        0,
        "source_row",
        (pd.RangeIndex(start=2, stop=len(dataframe) + 2))[issue_mask.to_numpy()],
    )
    issues["issue"] = [
        "; ".join(row_reasons) for row_reasons in reasons if row_reasons
    ]
    return issues.reset_index(drop=True)


def build_pipeline(
    bills: pd.DataFrame, rates: pd.DataFrame, classifier: pd.DataFrame
) -> PipelineResult:
    raw = bills.reset_index(drop=True).copy(deep=True)

    normalized_rates = rates.reset_index(drop=True).copy(deep=True)
    normalized_rates["month"] = (
        pd.to_datetime(normalized_rates["month"], errors="coerce")
        .dt.to_period("M")
        .astype("string")
    )
    normalized_rates["currency"] = _text(normalized_rates["currency"]).str.upper()
    normalized_rates["rate_to_EUR"] = pd.to_numeric(
        normalized_rates["rate_to_EUR"], errors="coerce"
    )
    rate_reasons: list[list[str]] = [[] for _ in range(len(normalized_rates))]
    _add_reason(rate_reasons, normalized_rates["month"].isna(), "missing_rate_month")
    _add_reason(
        rate_reasons, normalized_rates["currency"].isna(), "missing_rate_currency"
    )
    _add_reason(
        rate_reasons, normalized_rates["rate_to_EUR"].isna(), "missing_rate_value"
    )
    _add_reason(
        rate_reasons,
        normalized_rates["rate_to_EUR"].notna()
        & normalized_rates["rate_to_EUR"].le(0),
        "nonpositive_rate",
    )
    complete_rate_key = normalized_rates[["month", "currency"]].notna().all(axis=1)
    duplicate_rate = complete_rate_key & normalized_rates.duplicated(
        ["month", "currency"], keep=False
    )
    _add_reason(rate_reasons, duplicate_rate, "duplicate_rate")
    duplicate_rate_keys = set(
        normalized_rates.loc[duplicate_rate, ["month", "currency"]].itertuples(
            index=False, name=None
        )
    )
    valid_rate_mask = pd.Series([not row for row in rate_reasons])
    valid_rates = normalized_rates.loc[
        valid_rate_mask, ["month", "currency", "rate_to_EUR"]
    ].copy()
    rate_issues = _issue_frame(normalized_rates, rate_reasons, rates.columns)

    normalized_classifier = classifier.reset_index(drop=True).copy(deep=True)
    for column in CLASSIFIER_REQUIRED_COLUMNS:
        normalized_classifier[column] = _text(normalized_classifier[column])
    classifier_reasons: list[list[str]] = [
        [] for _ in range(len(normalized_classifier))
    ]
    _add_reason(
        classifier_reasons,
        normalized_classifier["category_code"].isna(),
        "missing_classifier_code",
    )
    _add_reason(
        classifier_reasons,
        normalized_classifier["category_name"].isna(),
        "missing_classifier_name",
    )
    _add_reason(
        classifier_reasons,
        normalized_classifier["report_line"].isna(),
        "missing_report_line",
    )
    duplicate_classifier = normalized_classifier["category_code"].notna() & (
        normalized_classifier.duplicated("category_code", keep=False)
    )
    _add_reason(classifier_reasons, duplicate_classifier, "duplicate_classifier")
    duplicate_classifier_keys = set(
        normalized_classifier.loc[duplicate_classifier, "category_code"]
    )
    invalid_classifier_keys = set(
        normalized_classifier.loc[
            pd.Series([bool(row) for row in classifier_reasons])
            & ~duplicate_classifier
            & normalized_classifier["category_code"].notna(),
            "category_code",
        ]
    )
    all_classifier_keys = set(normalized_classifier["category_code"].dropna())
    valid_classifier_mask = pd.Series([not row for row in classifier_reasons])
    valid_classifier = normalized_classifier.loc[
        valid_classifier_mask,
        ["category_code", "category_name", "report_line"],
    ].copy()
    classifier_issues = _issue_frame(
        normalized_classifier, classifier_reasons, classifier.columns
    )

    validated = raw.copy(deep=True)
    validated.insert(0, "source_row", range(2, len(validated) + 2))
    for column in [
        "bill_id",
        "vendor",
        "project",
        "category_code",
        "currency",
        "description",
    ]:
        validated[column] = _text(validated[column])
    validated["currency"] = validated["currency"].str.upper()
    validated["date"] = pd.to_datetime(validated["date"], errors="coerce")
    validated["amount"] = pd.to_numeric(validated["amount"], errors="coerce")
    validated["report_month"] = validated["date"].dt.to_period("M").astype("string")

    validated = validated.merge(
        valid_classifier,
        on="category_code",
        how="left",
        validate="many_to_one",
        indicator="_classifier_merge",
    )
    validated = validated.merge(
        valid_rates,
        left_on=["report_month", "currency"],
        right_on=["month", "currency"],
        how="left",
        validate="many_to_one",
        indicator="_rate_merge",
    ).drop(columns="month")
    validated["conversion_rate_to_eur"] = validated["rate_to_EUR"]
    validated.loc[
        validated["currency"].eq("EUR"), "conversion_rate_to_eur"
    ] = 1.0
    validated["amount_eur"] = [
        _money(amount, rate)
        for amount, rate in zip(
            validated["amount"], validated["conversion_rate_to_eur"], strict=True
        )
    ]

    reasons: list[list[str]] = [[] for _ in range(len(validated))]
    missing_bill_id = validated["bill_id"].isna()
    _add_reason(reasons, missing_bill_id, "missing_bill_id")
    _add_reason(
        reasons,
        validated["bill_id"].notna()
        & validated["bill_id"].duplicated(keep=False),
        "duplicate_bill_id",
    )
    invalid_date = validated["date"].isna()
    _add_reason(reasons, invalid_date, "invalid_date")
    _add_reason(
        reasons,
        ~invalid_date
        & (
            validated["date"].lt(REPORT_START)
            | validated["date"].ge(REPORT_END_EXCLUSIVE)
        ),
        "outside_reporting_period",
    )
    _add_reason(reasons, validated["project"].isna(), "missing_project")
    missing_category = validated["category_code"].isna()
    _add_reason(reasons, missing_category, "missing_category_code")
    _add_reason(
        reasons,
        validated["category_code"].notna()
        & ~validated["category_code"].isin(all_classifier_keys),
        "unknown_category",
    )
    _add_reason(
        reasons,
        validated["category_code"].isin(invalid_classifier_keys),
        "missing_classifier",
    )
    _add_reason(
        reasons,
        validated["category_code"].isin(duplicate_classifier_keys),
        "duplicate_classifier",
    )
    _add_reason(reasons, validated["currency"].isna(), "missing_currency")
    invalid_amount = validated["amount"].isna()
    _add_reason(reasons, invalid_amount, "invalid_amount")
    _add_reason(
        reasons,
        ~invalid_amount & validated["amount"].le(0),
        "nonpositive_amount",
    )
    duplicate_rate_for_bill = pd.Series(
        [
            (month, currency) in duplicate_rate_keys
            for month, currency in zip(
                validated["report_month"], validated["currency"], strict=True
            )
        ]
    )
    non_eur = validated["currency"].notna() & ~validated["currency"].eq("EUR")
    _add_reason(reasons, non_eur & duplicate_rate_for_bill, "duplicate_rate")
    _add_reason(
        reasons,
        non_eur
        & ~duplicate_rate_for_bill
        & validated["conversion_rate_to_eur"].isna(),
        "missing_rate",
    )

    validated["validation_status"] = [
        "REJECTED" if row_reasons else "REPORTABLE" for row_reasons in reasons
    ]
    validated["rejection_reasons"] = [
        "; ".join(row_reasons) for row_reasons in reasons
    ]
    validated = validated.drop(columns=["_classifier_merge", "_rate_merge"])
    validated = validated.rename(columns={"rate_to_EUR": "source_rate_to_eur"})

    reportable = validated.loc[
        validated["validation_status"].eq("REPORTABLE")
    ].copy()
    rejected = validated.loc[validated["validation_status"].eq("REJECTED")].copy()

    report = (
        reportable.groupby(["project", "report_line"], as_index=False, sort=True)
        .agg(bill_count=("bill_id", "size"), amount_eur=("amount_eur", "sum"))
        .sort_values(["project", "report_line"], ignore_index=True)
    )
    report["amount_eur"] = report["amount_eur"].round(2)

    detail_by_project = (
        reportable.groupby("project", as_index=False)["amount_eur"]
        .sum()
        .rename(columns={"amount_eur": "detail_amount_eur"})
    )
    report_by_project = (
        report.groupby("project", as_index=False)["amount_eur"]
        .sum()
        .rename(columns={"amount_eur": "report_amount_eur"})
    )
    reconciliation = detail_by_project.merge(
        report_by_project, on="project", how="outer", validate="one_to_one"
    ).fillna(0)
    reconciliation["detail_amount_eur"] = reconciliation[
        "detail_amount_eur"
    ].round(2)
    reconciliation["report_amount_eur"] = reconciliation[
        "report_amount_eur"
    ].round(2)
    reconciliation["difference_eur"] = (
        reconciliation["detail_amount_eur"]
        - reconciliation["report_amount_eur"]
    ).round(2)
    reconciliation["tolerance_eur"] = RECONCILIATION_TOLERANCE_EUR
    reconciliation["status"] = reconciliation["difference_eur"].abs().le(
        RECONCILIATION_TOLERANCE_EUR
    ).map({True: "PASS", False: "FAIL"})
    total_detail = round(reportable["amount_eur"].sum(), 2)
    total_report = round(report["amount_eur"].sum(), 2)
    total_difference = round(total_detail - total_report, 2)
    reconciliation = pd.concat(
        [
            reconciliation,
            pd.DataFrame(
                [
                    {
                        "project": "TOTAL",
                        "detail_amount_eur": total_detail,
                        "report_amount_eur": total_report,
                        "difference_eur": total_difference,
                        "tolerance_eur": RECONCILIATION_TOLERANCE_EUR,
                        "status": (
                            "PASS"
                            if abs(total_difference) <= RECONCILIATION_TOLERANCE_EUR
                            else "FAIL"
                        ),
                    }
                ]
            ),
        ],
        ignore_index=True,
    )

    exploded_reasons = (
        validated.loc[validated["rejection_reasons"].ne(""), "rejection_reasons"]
        .str.split("; ")
        .explode()
        .value_counts()
    )
    rate_issue_counts = rate_issues.get(
        "issue", pd.Series(dtype="string")
    ).astype("string")
    rate_issue_counts = rate_issue_counts.str.split("; ").explode().value_counts()
    classifier_issue_counts = classifier_issues.get(
        "issue", pd.Series(dtype="string")
    ).astype("string")
    classifier_issue_counts = (
        classifier_issue_counts.str.split("; ").explode().value_counts()
    )
    dq_summary = pd.DataFrame(
        [
            *(
                {
                    "layer": "transactions",
                    "check": check,
                    "affected_rows": int(exploded_reasons.get(check, 0)),
                }
                for check in TRANSACTION_CHECKS
            ),
            *(
                {
                    "layer": "rates",
                    "check": check,
                    "affected_rows": int(rate_issue_counts.get(check, 0)),
                }
                for check in RATE_CHECKS
            ),
            *(
                {
                    "layer": "classifier",
                    "check": check,
                    "affected_rows": int(classifier_issue_counts.get(check, 0)),
                }
                for check in CLASSIFIER_CHECKS
            ),
        ]
    )

    return PipelineResult(
        raw=raw,
        validated=validated,
        reportable=reportable,
        rejected=rejected,
        report=report,
        reconciliation=reconciliation,
        dq_summary=dq_summary,
        rate_issues=rate_issues,
        classifier_issues=classifier_issues,
    )


def _control_summary(result: PipelineResult) -> pd.DataFrame:
    total_detail = round(result.reportable["amount_eur"].sum(), 2)
    total_report = round(result.report["amount_eur"].sum(), 2)
    return pd.DataFrame(
        [
            {
                "control": "row_partition",
                "left_value": len(result.raw),
                "right_value": len(result.reportable) + len(result.rejected),
                "difference": len(result.raw)
                - len(result.reportable)
                - len(result.rejected),
                "tolerance": 0,
                "status": (
                    "PASS"
                    if len(result.raw) == len(result.reportable) + len(result.rejected)
                    else "FAIL"
                ),
            },
            {
                "control": "financial_reconciliation_eur",
                "left_value": total_detail,
                "right_value": total_report,
                "difference": round(total_detail - total_report, 2),
                "tolerance": RECONCILIATION_TOLERANCE_EUR,
                "status": (
                    "PASS"
                    if abs(total_detail - total_report)
                    <= RECONCILIATION_TOLERANCE_EUR
                    else "FAIL"
                ),
            },
        ]
    )


def _excel_ready(dataframe: pd.DataFrame) -> pd.DataFrame:
    ready = dataframe.copy()
    for column in ready.columns:
        if isinstance(ready[column].dtype, pd.PeriodDtype):
            ready[column] = ready[column].astype("string")
    return ready


def write_workbook(result: PipelineResult, output_path: Path = DEFAULT_OUTPUT) -> Path:
    output_path = Path(output_path).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    total_amount = round(result.report["amount_eur"].sum(), 2)
    acceptance_rate = (
        round(len(result.reportable) / len(result.raw) * 100, 1)
        if len(result.raw)
        else 0.0
    )
    summary = pd.DataFrame(
        {
            "metric": [
                "data_notice",
                "reporting_period",
                "reporting_currency",
                "raw_rows",
                "reportable_rows",
                "rejected_rows",
                "acceptance_rate_pct",
                "projects_reported",
                "report_lines_reported",
                "reportable_amount_eur",
                "reconciliation_status",
                "reconciliation_tolerance_eur",
            ],
            "value": [
                "SYNTHETIC SAMPLE DATA - NOT REAL BUSINESS TRANSACTIONS",
                REPORT_PERIOD_LABEL,
                "EUR",
                len(result.raw),
                len(result.reportable),
                len(result.rejected),
                acceptance_rate,
                result.reportable["project"].nunique(),
                result.report["report_line"].nunique(),
                total_amount,
                (
                    "PASS"
                    if result.reconciliation["status"].eq("PASS").all()
                    else "FAIL"
                ),
                RECONCILIATION_TOLERANCE_EUR,
            ],
        }
    )
    sheets = {
        "Summary": summary,
        "Expense Report": result.report,
        "Control Summary": _control_summary(result),
        "Reconciliation": result.reconciliation,
        "DQ Summary": result.dq_summary,
        "Rejected": result.rejected,
        "Reportable Detail": result.reportable,
        "Validated": result.validated,
        "Raw Data": result.raw,
        "Rate Issues": result.rate_issues,
        "Classifier Issues": result.classifier_issues,
    }

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, dataframe in sheets.items():
            _excel_ready(dataframe).to_excel(
                writer, sheet_name=sheet_name, index=False
            )

        workbook = writer.book
        header_fill = PatternFill("solid", fgColor="17365D")
        pass_fill = PatternFill("solid", fgColor="E2F0D9")
        fail_fill = PatternFill("solid", fgColor="FCE4D6")
        synthetic_fill = PatternFill("solid", fgColor="FFF2CC")
        for sheet_name, dataframe in sheets.items():
            worksheet = workbook[sheet_name]
            worksheet.freeze_panes = "A2"
            if worksheet.max_row > 1 and worksheet.max_column > 0:
                worksheet.auto_filter.ref = worksheet.dimensions
            for cell in worksheet[1]:
                cell.fill = header_fill
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(horizontal="center")
            for column_number, column_name in enumerate(dataframe.columns, start=1):
                values = [str(column_name)] + [
                    "" if pd.isna(value) else str(value)
                    for value in dataframe[column_name]
                ]
                width = min(max(len(value) for value in values) + 2, 45)
                worksheet.column_dimensions[get_column_letter(column_number)].width = width
                if "amount" in str(column_name).lower() or str(column_name).endswith(
                    "_eur"
                ):
                    for cell in worksheet.iter_cols(
                        min_col=column_number,
                        max_col=column_number,
                        min_row=2,
                    ):
                        for value_cell in cell:
                            value_cell.number_format = '#,##0.00;[Red]-#,##0.00'
            status_columns = {
                cell.value: cell.column for cell in worksheet[1]
            }
            for status_name in ["status", "validation_status"]:
                if status_name not in status_columns:
                    continue
                for row in range(2, worksheet.max_row + 1):
                    cell = worksheet.cell(row=row, column=status_columns[status_name])
                    cell.fill = pass_fill if cell.value in {"PASS", "REPORTABLE"} else fail_fill
            if sheet_name == "Summary":
                worksheet["A2"].fill = synthetic_fill
                worksheet["B2"].fill = synthetic_fill
                worksheet["A2"].font = Font(bold=True)
                worksheet["B2"].font = Font(bold=True)

    return output_path


def run_pipeline(
    input_dir: Path = BASE_DIR, output_path: Path = DEFAULT_OUTPUT
) -> PipelineResult:
    bills, rates, classifier = load_inputs(input_dir)
    result = build_pipeline(bills, rates, classifier)
    write_workbook(result, output_path)
    return result


def cli(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Build the fixed June 2026 synthetic expense report."
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=BASE_DIR,
        help="Directory containing bills.csv, rates.csv and Классификатор.xlsx.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help="Output Excel workbook path.",
    )
    args = parser.parse_args(argv)
    result = run_pipeline(args.input_dir, args.output)
    print(f"Report period: {REPORT_PERIOD_LABEL}")
    print(
        f"Rows: raw={len(result.raw)}, reportable={len(result.reportable)}, "
        f"rejected={len(result.rejected)}"
    )
    print(f"Report total: EUR {result.report['amount_eur'].sum():,.2f}")
    print(f"Workbook: {args.output.resolve()}")
    return 0
