from pathlib import Path

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent

BILLS_FILE = BASE_DIR / "bills.csv"
RATES_FILE = BASE_DIR / "rates.csv"
CLASSFIER_FILE = BASE_DIR / "Классификатор.xlsx"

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

RATES_REQUIRED_COLUMNS = {
    "month",
    "currency",
    "rate_to_EUR",
}

CLASSIFIER_REQUIRED_COLUMNS = {
    "category_code",
    "category_name",
    "report_line",
}

def validate_columns(dataframe, required_columns, file_name):
    actual_columns = set(dataframe.columns)

    missing_columns = required_columns - actual_columns

    if missing_columns:
        raise ValueError(f"В файле {file_name} отсутствуют столбцы:{missing_columns}")
                         


def load_date():
    bills = pd.read_csv(BILLS_FILE)
    rates = pd.read_csv(RATES_FILE)
    classifier = pd.read_excel(CLASSFIER_FILE)

    validate_columns(
        bills,
        BILLS_REQUIRED_COLUMNS,
        "bills.csv",
    )

    validate_columns(
        rates,
        RATES_REQUIRED_COLUMNS,
        "rates.csv",
    )

    validate_columns(
        classifier,
        CLASSIFIER_REQUIRED_COLUMNS,
        "Классификатор.xlsx",
    )


    return bills, rates, classifier


def main():
    bills, rates, classifier = load_date()


    bills["date"] = pd.to_datetime(bills["date"]) 
    bills["month"] = bills["date"].dt.to_period("M")
    rates["month"] = pd.to_datetime(rates["month"]).dt.to_period("M")

    missing_project = bills[
        bills["project"].isna()
    ]
    outside_period = bills[
        bills["month"] != pd.Period("2026-06", freq="M")
    ]
    unknown_category = bills[
        ~bills['category_code'].isin(classifier["category_code"])
        ]
    negative_amount = bills[
        bills["amount"] <= 0
    ]
    duplicate_bill = bills[
        bills["bill_id"].duplicated(keep=False)
    ]
    merged = bills.merge(
        rates,
        on=["currency", "month"],
        how="left"
    )
    merged["amount_eur"] = merged["amount"]

    merged.loc[
        merged["currency"] == "USD",
        "amount_eur"
        ] = (
        merged["amount"] * merged["rate_to_EUR"]
    )

    merged.to_excel(
        "report.xlsx",
        index=False
    )

    report_rows = merged[
        merged['category_code'].isin(classifier["category_code"])
    ]
    unclassifiled_row = merged[
        ~merged["category_code"].isin(classifier["category_code"])
    ]
   

    source_by_project = merged.groupby('project')['amount_eur'].sum().reset_index(name="source_by_project")
    report_by_project = report_rows.groupby("project")['amount_eur'].sum().reset_index(name="report_by_project")
    unclassified_by_project = unclassifiled_row.groupby("project")['amount_eur'].sum().reset_index(name="unclassified_by_project")

    reconciliation = source_by_project.merge(
        report_by_project,
        on="project",
        how="left"
    ).merge(
        unclassified_by_project,
        on="project",
        how="left" 
    )
    reconciliation[
        ["report_by_project", "unclassified_by_project"]
    ] = reconciliation[
        ["report_by_project", "unclassified_by_project"]
    ].fillna(0)
    reconciliation['difference'] = reconciliation['source_by_project'] - (reconciliation['report_by_project'] + reconciliation['unclassified_by_project'])


    


    with pd.ExcelWriter("control_report.xlsx", engine="openpyxl") as writer:
        reconciliation.to_excel(
                writer,
                sheet_name="Reconciliation",
                index=False
            )
        
        missing_project.to_excel(
            writer,
            sheet_name="Missing project",
            index=False
        )

        unknown_category.to_excel(
            writer,
            sheet_name="Unknown category",
            index=False
        )

        duplicate_bill.to_excel(
            writer,
            sheet_name="Duplicate bill_id",
            index=False
        )

        outside_period.to_excel(
            writer,
            sheet_name="Outside period",
            index=False
        )

    print("Файлы успешно загружены.")
    print(f"Строк в bills: {len(bills)}")
    print(f"Строк в rates: {len(rates)}")
    print(f"Строк в классификаторе: {len(classifier)}")

if __name__ == "__main__":
    main()