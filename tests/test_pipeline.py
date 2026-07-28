from pathlib import Path
import subprocess
import sys

import pandas as pd

from expense_pipeline import (
    BASE_DIR,
    RECONCILIATION_TOLERANCE_EUR,
    build_pipeline,
    load_inputs,
    write_workbook,
)


def _valid_classifier() -> pd.DataFrame:
    return pd.DataFrame(
        [{"category_code": "OPS", "category_name": "Operations", "report_line": "Opex"}]
    )


def _bill(**overrides: object) -> dict[str, object]:
    row: dict[str, object] = {
        "bill_id": "B-1",
        "date": "2026-06-15",
        "vendor": "Synthetic Vendor",
        "project": "PROJECT-1",
        "category_code": "OPS",
        "currency": "EUR",
        "amount": 100,
        "description": "Synthetic expense",
    }
    row.update(overrides)
    return row


def test_supplied_sample_is_partitioned_and_reconciled() -> None:
    bills, rates, classifier = load_inputs(BASE_DIR)
    result = build_pipeline(bills, rates, classifier)

    assert len(result.raw) == 102
    assert len(result.reportable) == 44
    assert len(result.rejected) == 58
    assert len(result.raw) == len(result.reportable) + len(result.rejected)
    assert result.reportable["project"].nunique() == 5
    assert result.report["report_line"].nunique() == 9
    assert result.reconciliation["status"].eq("PASS").all()
    assert result.reconciliation["difference_eur"].abs().max() <= RECONCILIATION_TOLERANCE_EUR

    rejected_reasons = result.rejected.set_index("source_row")["rejection_reasons"]
    assert rejected_reasons.str.contains("outside_reporting_period").sum() == 46
    assert rejected_reasons.str.contains("missing_project").sum() == 6
    assert rejected_reasons.str.contains("unknown_category").sum() == 3
    assert rejected_reasons.str.contains("nonpositive_amount").sum() == 1
    assert rejected_reasons.str.contains("duplicate_bill_id").sum() == 2


def test_every_non_eur_currency_uses_its_rate_and_rounds_half_up() -> None:
    bills = pd.DataFrame(
        [
            _bill(bill_id="GBP-1", currency="GBP", amount=10.005),
            _bill(bill_id="USD-1", currency="USD", amount=10.005),
            _bill(bill_id="EUR-1", currency="EUR", amount=10.005),
        ]
    )
    rates = pd.DataFrame(
        [
            {"month": "2026-06", "currency": "GBP", "rate_to_EUR": 1.0},
            {"month": "2026-06", "currency": "USD", "rate_to_EUR": 0.9},
        ]
    )

    result = build_pipeline(bills, rates, _valid_classifier())
    amounts = result.reportable.set_index("bill_id")["amount_eur"].to_dict()

    assert amounts == {"GBP-1": 10.01, "USD-1": 9.0, "EUR-1": 10.01}


def test_duplicate_references_are_rejected_without_multiplying_rows() -> None:
    bills = pd.DataFrame([_bill(currency="GBP")])
    rates = pd.DataFrame(
        [
            {"month": "2026-06", "currency": "GBP", "rate_to_EUR": 1.1},
            {"month": "2026-06", "currency": "GBP", "rate_to_EUR": 1.2},
        ]
    )
    classifier = pd.concat([_valid_classifier(), _valid_classifier()], ignore_index=True)

    result = build_pipeline(bills, rates, classifier)

    assert len(result.validated) == len(bills)
    assert len(result.rejected) == 1
    assert result.rejected.iloc[0]["rejection_reasons"] == (
        "duplicate_classifier; duplicate_rate"
    )
    assert len(result.rate_issues) == 2
    assert len(result.classifier_issues) == 2


def test_missing_rate_rejects_non_eur_but_eur_is_implicit() -> None:
    bills = pd.DataFrame(
        [
            _bill(bill_id="EUR-1", currency="EUR"),
            _bill(bill_id="CAD-1", currency="CAD"),
        ]
    )
    empty_rates = pd.DataFrame(columns=["month", "currency", "rate_to_EUR"])

    result = build_pipeline(bills, empty_rates, _valid_classifier())

    assert result.reportable["bill_id"].tolist() == ["EUR-1"]
    assert result.rejected.iloc[0]["rejection_reasons"] == "missing_rate"


def test_incomplete_classifier_mapping_is_controlled_and_rejected() -> None:
    classifier = _valid_classifier()
    classifier.loc[0, "report_line"] = pd.NA
    rates = pd.DataFrame(columns=["month", "currency", "rate_to_EUR"])

    result = build_pipeline(pd.DataFrame([_bill()]), rates, classifier)

    assert result.rejected.iloc[0]["rejection_reasons"] == "missing_classifier"
    assert result.classifier_issues.iloc[0]["issue"] == "missing_report_line"


def test_workbook_contains_business_and_control_sheets(tmp_path: Path) -> None:
    result = build_pipeline(*load_inputs(BASE_DIR))
    output = write_workbook(result, tmp_path / "report.xlsx")

    workbook = pd.ExcelFile(output)
    assert workbook.sheet_names == [
        "Summary",
        "Expense Report",
        "Control Summary",
        "Reconciliation",
        "DQ Summary",
        "Rejected",
        "Reportable Detail",
        "Validated",
        "Raw Data",
        "Rate Issues",
        "Classifier Issues",
    ]
    summary = pd.read_excel(output, sheet_name="Summary")
    assert "SYNTHETIC SAMPLE DATA" in summary.loc[0, "value"]


def test_cli_default_inputs_do_not_depend_on_current_working_directory(
    tmp_path: Path,
) -> None:
    output = tmp_path / "from-another-cwd.xlsx"
    completed = subprocess.run(
        [sys.executable, str(BASE_DIR / "main.py"), "--output", str(output)],
        cwd=tmp_path,
        capture_output=True,
        text=True,
        check=False,
    )

    assert completed.returncode == 0, completed.stderr
    assert output.exists()
    assert "raw=102, reportable=44, rejected=58" in completed.stdout
